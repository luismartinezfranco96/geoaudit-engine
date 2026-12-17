"""Topological QA/QC and massive spatial overlay auditing engine.

Implements ``SpatialAuditor`` and ``AuditResult`` to execute a four-stage
geospatial compliance pipeline strictly in metric UTM Zone 18N projection
(``EPSG:32618``) before exporting web-ready WGS 84 (``EPSG:4326``) outputs:

1. **Topological QA/QC & Controlled Repair (``topology_check``):** Captures
   exact invalidity reasons, repairs invalid polygons (e.g., bow-ties) via
   ``shapely.make_valid``, computes exact metric areas, and compares against
   reported Excel areas.
2. **Inter-Parcel Overlap Detection (``parcel_overlap_check``):** Uses an
   ``STRtree`` spatial index to detect all distinct overlapping parcel pairs
   exceeding the configurable area threshold (default ``10 m²`` / ``0.001 ha``).
3. **Massive Environmental Restriction Overlay (``restriction_overlay``):**
   Overlays audited parcels against thousands of environmental restriction
   polygons using ``STRtree``, computing both per-pair intersections and exact
   non-double-counted unioned restricted footprints per parcel.
4. **Compliance Classification (``classify_compliance``):** Assigns each parcel
   ``NON_COMPLIANT``, ``REVIEW_REQUIRED``, or ``COMPLIANT`` according to
   deterministic business rules.
"""

from __future__ import annotations

import math
import sys
import time
from collections import defaultdict
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import geopandas as gpd
import pandas as pd
import shapely
from shapely import unary_union
from shapely.geometry import GeometryCollection, MultiPolygon, Polygon
from shapely.geometry.base import BaseGeometry
from shapely.strtree import STRtree

if __package__ is None or __package__ == "":
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from src.config import (
    AUDITED_PARCELS_PATH,
    COMPLIANCE_COMPLIANT,
    COMPLIANCE_NON_COMPLIANT,
    COMPLIANCE_REVIEW_REQUIRED,
    COORD_STATUS_AUTO_FIXED,
    CRS_METRIC,
    CRS_WGS84,
    GEOPANDAS_ENGINE,
    MIN_OVERLAP_AREA_M2,
    NON_COMPLIANT_RESTRICTED_PCT_THRESHOLD,
    PARCELS_BATCH_A_PATH,
    PARCELS_BATCH_B_PATH,
    PROCESSED_DATA_DIR,
    REFERENCE_RESTRICTIONS_PATH,
    SEVERITY_RANK,
    SQ_METERS_PER_HECTARE,
    TOPO_STATUS_AUTO_REPAIRED,
    TOPO_STATUS_INVALID_UNREPAIRABLE,
    TOPO_STATUS_VALID,
)

OVERLAPS_COLUMNS: tuple[str, ...] = (
    "parcel_id_a",
    "parcel_id_b",
    "overlap_area_ha",
    "overlap_pct_a",
    "overlap_pct_b",
)

INTERSECTIONS_COLUMNS: tuple[str, ...] = (
    "parcel_id",
    "zone_id",
    "restriction_type",
    "severity",
    "intersection_area_ha",
    "pct_of_parcel",
)


@dataclass
class AuditResult:
    """Consolidated output produced by ``SpatialAuditor``.

    Attributes:
        audited_gdf: Audited parcel GeoDataFrame projected in ``EPSG:4326``.
        overlaps_df: Pairwise inter-parcel overlap report DataFrame.
        intersections_df: Detailed parcel-vs-restriction intersection DataFrame.
        metrics: Aggregated KPIs, area totals, execution timings, and compliance
            status distribution.
    """

    audited_gdf: gpd.GeoDataFrame
    overlaps_df: pd.DataFrame
    intersections_df: pd.DataFrame
    metrics: dict[str, Any] = field(default_factory=dict)


def _extract_polygonal_geometry(geom: BaseGeometry | None) -> Polygon | MultiPolygon | None:
    """Extract a valid polygonal geometry from ``shapely.make_valid`` output.

    Discards degenerate ``Point`` or ``LineString`` artifacts that can occur
    inside a ``GeometryCollection`` when splitting self-intersecting rings.

    Args:
        geom: Arbitrary Shapely geometry returned by ``make_valid``.

    Returns:
        A non-empty ``Polygon`` or ``MultiPolygon`` with positive area, or
        ``None`` if no polygonal component exists.
    """
    if geom is None or geom.is_empty:
        return None

    polygons: list[Polygon] = []

    def _collect(part: BaseGeometry) -> None:
        if part.is_empty:
            return
        if isinstance(part, Polygon):
            if part.area > 0.0:
                polygons.append(part)
        elif isinstance(part, (MultiPolygon, GeometryCollection)):
            for sub in part.geoms:
                _collect(sub)

    _collect(geom)

    if not polygons:
        return None
    if len(polygons) == 1:
        return polygons[0]
    return MultiPolygon(polygons)


class SpatialAuditor:
    """Four-stage topological QA/QC and spatial compliance auditing engine.

    Performs all geometric validation, repair, overlap detection, and
    environmental restriction overlay strictly in ``EPSG:32618`` (UTM Zone 18N)
    before exporting ``audited_gdf`` in ``EPSG:4326`` (WGS 84).
    """

    def __init__(
        self,
        valid_gdf: gpd.GeoDataFrame,
        restrictions_gdf: gpd.GeoDataFrame,
        min_overlap_area_m2: float = MIN_OVERLAP_AREA_M2,
        non_compliant_pct_threshold: float = NON_COMPLIANT_RESTRICTED_PCT_THRESHOLD,
    ) -> None:
        """Initialize the spatial auditor with parcel and reference layers.

        Args:
            valid_gdf: Ingested parcel GeoDataFrame (typically in ``EPSG:4326``).
            restrictions_gdf: Reference environmental restrictions GeoDataFrame.
            min_overlap_area_m2: Minimum inter-parcel intersection area in m²
                required to flag an overlap (default ``10.0`` m² = ``0.001`` ha).
            non_compliant_pct_threshold: Minimum restricted percentage of a
                parcel that triggers ``NON_COMPLIANT`` status (default ``5.0``%).
        """
        if valid_gdf.crs is None:
            raise ValueError("valid_gdf must have a defined CRS.")
        if restrictions_gdf.crs is None:
            raise ValueError("restrictions_gdf must have a defined CRS.")

        required_parcel_cols = {"parcel_id"}
        missing_parcel = required_parcel_cols - set(valid_gdf.columns)
        if missing_parcel:
            raise KeyError(f"valid_gdf missing required column(s): {sorted(missing_parcel)}")

        required_restr_cols = {"zone_id", "restriction_type", "severity"}
        missing_restr = required_restr_cols - set(restrictions_gdf.columns)
        if missing_restr:
            raise KeyError(
                f"restrictions_gdf missing required column(s): {sorted(missing_restr)}"
            )

        self.valid_gdf = valid_gdf.copy()
        self.restrictions_gdf = restrictions_gdf.copy()
        self.min_overlap_area_m2 = float(min_overlap_area_m2)
        self.non_compliant_pct_threshold = float(non_compliant_pct_threshold)

    def topology_check(
        self,
        gdf: gpd.GeoDataFrame | None = None,
    ) -> gpd.GeoDataFrame:
        """Stage 1: Audit and repair polygon topology in metric projection.

        Reprojects parcels to ``EPSG:32618``, records invalidity reasons via
        ``shapely.is_valid_reason``, repairs invalid geometries using
        ``shapely.make_valid``, calculates exact ``area_ha_calc``, and computes
        ``area_diff_pct`` against ``area_ha_reported`` where available.

        Args:
            gdf: Optional parcel GeoDataFrame; defaults to ``self.valid_gdf``.

        Returns:
            Metric GeoDataFrame in ``EPSG:32618`` enriched with
            ``_topology_status``, ``_topology_reason``, ``area_ha_calc``, and
            ``area_diff_pct``.
        """
        source_gdf = self.valid_gdf.copy() if gdf is None else gdf.copy()
        gdf_metric = (
            source_gdf.to_crs(CRS_METRIC)
            if source_gdf.crs.to_string() != CRS_METRIC
            else source_gdf
        ).reset_index(drop=True)

        repaired_geoms: list[BaseGeometry | None] = []
        topo_statuses: list[str] = []
        topo_reasons: list[str] = []
        areas_ha_calc: list[float] = []
        area_diffs_pct: list[float] = []

        has_reported_col = "area_ha_reported" in gdf_metric.columns

        for idx, row in gdf_metric.iterrows():
            geom: BaseGeometry | None = row.geometry

            if geom is None or geom.is_empty:
                repaired_geoms.append(geom)
                topo_statuses.append(TOPO_STATUS_INVALID_UNREPAIRABLE)
                topo_reasons.append("Empty or null geometry")
                areas_ha_calc.append(0.0)
                area_diffs_pct.append(float("nan"))
                continue

            reason = str(shapely.is_valid_reason(geom))

            if geom.is_valid:
                polygonal = _extract_polygonal_geometry(geom)
                if polygonal is not None and polygonal.is_valid and polygonal.area > 0.0:
                    final_geom: BaseGeometry | None = polygonal
                    status = TOPO_STATUS_VALID
                else:
                    final_geom = geom
                    status = TOPO_STATUS_INVALID_UNREPAIRABLE
                    reason = "Non-polygonal or zero-area geometry"
            else:
                candidate = shapely.make_valid(geom)
                polygonal = _extract_polygonal_geometry(candidate)
                if polygonal is not None and polygonal.is_valid and polygonal.area > 0.0:
                    final_geom = polygonal
                    status = TOPO_STATUS_AUTO_REPAIRED
                else:
                    final_geom = geom
                    status = TOPO_STATUS_INVALID_UNREPAIRABLE

            repaired_geoms.append(final_geom)
            topo_statuses.append(status)
            topo_reasons.append(reason)

            area_ha = (
                float(final_geom.area / SQ_METERS_PER_HECTARE)
                if final_geom is not None and not final_geom.is_empty
                else 0.0
            )
            areas_ha_calc.append(round(area_ha, 4))

            if has_reported_col:
                raw_rep = row["area_ha_reported"]
                if raw_rep is not None and not pd.isna(raw_rep):
                    rep_val = float(raw_rep)
                    if math.isfinite(rep_val) and rep_val > 0.0:
                        diff_pct = ((area_ha - rep_val) / rep_val) * 100.0
                        area_diffs_pct.append(round(diff_pct, 2))
                    else:
                        area_diffs_pct.append(float("nan"))
                else:
                    area_diffs_pct.append(float("nan"))
            else:
                area_diffs_pct.append(float("nan"))

        gdf_metric["geometry"] = gpd.GeoSeries(repaired_geoms, crs=CRS_METRIC)
        gdf_metric["_topology_status"] = topo_statuses
        gdf_metric["_topology_reason"] = topo_reasons
        gdf_metric["area_ha_calc"] = areas_ha_calc
        gdf_metric["area_diff_pct"] = area_diffs_pct

        return gdf_metric

    def parcel_overlap_check(
        self,
        gdf_metric: gpd.GeoDataFrame,
    ) -> tuple[gpd.GeoDataFrame, pd.DataFrame]:
        """Stage 2: Detect pairwise overlaps between distinct audited parcels.

        Uses ``shapely.STRtree`` to identify intersecting parcel pairs whose
        intersection area exceeds ``self.min_overlap_area_m2`` (default
        ``10 m²`` = ``0.001 ha``) to suppress boundary-touch false positives.

        Args:
            gdf_metric: Metric parcel GeoDataFrame from Stage 1 (``EPSG:32618``).

        Returns:
            Tuple of ``(updated_gdf_metric, overlaps_df)``.
        """
        gdf = gdf_metric.copy().reset_index(drop=True)
        if gdf.empty:
            gdf["has_parcel_overlap"] = pd.Series(dtype=bool)
            gdf["overlapping_parcels"] = pd.Series(dtype=str)
            return gdf, pd.DataFrame(columns=list(OVERLAPS_COLUMNS))

        geoms = list(gdf.geometry)
        parcel_ids = [str(pid) for pid in gdf["parcel_id"]]
        valid_mask = [
            (g is not None and not g.is_empty and g.is_valid and g.area > 0.0)
            for g in geoms
        ]

        # Map original positional indices into the valid subset for STRtree
        valid_indices = [i for i, ok in enumerate(valid_mask) if ok]
        valid_geoms = [geoms[i] for i in valid_indices]

        overlap_records: list[dict[str, Any]] = []
        neighbors_map: dict[str, set[str]] = defaultdict(set)

        if len(valid_geoms) >= 2:
            tree = STRtree(valid_geoms)
            # Bulk vectorized spatial index query: returns shape (2, k)
            left_idx, right_idx = tree.query(valid_geoms, predicate="intersects")

            for pos_a, pos_b in zip(left_idx.tolist(), right_idx.tolist()):
                if pos_a >= pos_b:
                    continue

                orig_a = valid_indices[pos_a]
                orig_b = valid_indices[pos_b]
                pid_a = parcel_ids[orig_a]
                pid_b = parcel_ids[orig_b]
                if pid_a == pid_b:
                    continue

                geom_a = geoms[orig_a]
                geom_b = geoms[orig_b]

                inter = geom_a.intersection(geom_b)
                inter_area_m2 = float(inter.area)
                if inter_area_m2 <= self.min_overlap_area_m2:
                    continue

                # Canonical ordering: parcel_id_a < parcel_id_b
                if pid_a > pid_b:
                    pid_a, pid_b = pid_b, pid_a
                    geom_a, geom_b = geom_b, geom_a

                area_ha = inter_area_m2 / SQ_METERS_PER_HECTARE
                pct_a = min((inter_area_m2 / float(geom_a.area)) * 100.0, 100.0)
                pct_b = min((inter_area_m2 / float(geom_b.area)) * 100.0, 100.0)

                overlap_records.append(
                    {
                        "parcel_id_a": pid_a,
                        "parcel_id_b": pid_b,
                        "overlap_area_ha": round(area_ha, 4),
                        "overlap_pct_a": round(pct_a, 2),
                        "overlap_pct_b": round(pct_b, 2),
                    }
                )
                neighbors_map[pid_a].add(pid_b)
                neighbors_map[pid_b].add(pid_a)

        overlaps_df = (
            pd.DataFrame(overlap_records, columns=list(OVERLAPS_COLUMNS))
            .sort_values(
                by=["overlap_area_ha", "parcel_id_a", "parcel_id_b"],
                ascending=[False, True, True],
            )
            .reset_index(drop=True)
            if overlap_records
            else pd.DataFrame(columns=list(OVERLAPS_COLUMNS))
        )

        gdf["has_parcel_overlap"] = [pid in neighbors_map for pid in parcel_ids]
        gdf["overlapping_parcels"] = [
            ", ".join(sorted(neighbors_map[pid])) if pid in neighbors_map else ""
            for pid in parcel_ids
        ]

        return gdf, overlaps_df

    def restriction_overlay(
        self,
        gdf_metric: gpd.GeoDataFrame,
        restrictions_metric: gpd.GeoDataFrame | None = None,
    ) -> tuple[gpd.GeoDataFrame, pd.DataFrame, float]:
        """Stage 3: High-speed spatial overlay against environmental restrictions.

        Uses ``shapely.STRtree`` to intersect all repaired parcels against the
        5,000+ environmental restriction polygons in ``EPSG:32618``. Computes
        both pairwise intersection records and exact non-double-counted unioned
        restricted areas per parcel.

        Args:
            gdf_metric: Metric parcel GeoDataFrame (``EPSG:32618``).
            restrictions_metric: Optional metric restrictions GeoDataFrame. If
                omitted, reprojects ``self.restrictions_gdf`` to ``CRS_METRIC``.

        Returns:
            Tuple of ``(updated_gdf_metric, intersections_df, overlay_time_sec)``.
        """
        gdf = gdf_metric.copy().reset_index(drop=True)
        restr_gdf = (
            self.restrictions_gdf.to_crs(CRS_METRIC)
            if restrictions_metric is None
            else (
                restrictions_metric.to_crs(CRS_METRIC)
                if restrictions_metric.crs.to_string() != CRS_METRIC
                else restrictions_metric
            )
        ).reset_index(drop=True)

        if gdf.empty or restr_gdf.empty:
            gdf["restriction_count"] = 0
            gdf["restriction_types"] = ""
            gdf["max_severity"] = "None"
            gdf["total_restricted_ha"] = 0.0
            gdf["total_restricted_pct"] = 0.0
            return gdf, pd.DataFrame(columns=list(INTERSECTIONS_COLUMNS)), 0.0

        parcel_geoms = list(gdf.geometry)
        parcel_ids = [str(pid) for pid in gdf["parcel_id"]]
        parcel_areas_m2 = [
            float(g.area) if (g is not None and not g.is_empty and g.is_valid) else 0.0
            for g in parcel_geoms
        ]

        restr_geoms = list(restr_gdf.geometry)
        zone_ids = [str(z) for z in restr_gdf["zone_id"]]
        restr_types = [str(t) for t in restr_gdf["restriction_type"]]
        restr_severities = [str(s) for s in restr_gdf["severity"]]

        # Measure STRtree build + spatial query + exact geometric overlay
        t_start = time.perf_counter()

        restr_tree = STRtree(restr_geoms)

        valid_parcel_indices = [
            i
            for i, g in enumerate(parcel_geoms)
            if g is not None and not g.is_empty and g.is_valid and parcel_areas_m2[i] > 0.0
        ]
        valid_parcel_geoms = [parcel_geoms[i] for i in valid_parcel_indices]

        inter_records: list[dict[str, Any]] = []
        parcel_inter_geoms: dict[int, list[BaseGeometry]] = defaultdict(list)
        parcel_restr_types: dict[int, set[str]] = defaultdict(set)
        parcel_max_sev: dict[int, str] = {}

        if valid_parcel_geoms:
            q_parcel_pos, q_restr_idx = restr_tree.query(
                valid_parcel_geoms, predicate="intersects"
            )

            for p_pos, r_idx in zip(q_parcel_pos.tolist(), q_restr_idx.tolist()):
                orig_p_idx = valid_parcel_indices[p_pos]
                p_geom = parcel_geoms[orig_p_idx]
                r_geom = restr_geoms[r_idx]

                inter = p_geom.intersection(r_geom)
                inter_area_m2 = float(inter.area)
                # Exclude zero-area point/line boundary touches
                if inter_area_m2 <= 1e-4:
                    continue

                p_area_m2 = parcel_areas_m2[orig_p_idx]
                inter_area_ha = inter_area_m2 / SQ_METERS_PER_HECTARE
                pct_of_parcel = min((inter_area_m2 / p_area_m2) * 100.0, 100.0)

                r_type = restr_types[r_idx]
                r_sev = restr_severities[r_idx]

                inter_records.append(
                    {
                        "parcel_id": parcel_ids[orig_p_idx],
                        "zone_id": zone_ids[r_idx],
                        "restriction_type": r_type,
                        "severity": r_sev,
                        "intersection_area_ha": round(inter_area_ha, 4),
                        "pct_of_parcel": round(pct_of_parcel, 2),
                    }
                )

                parcel_inter_geoms[orig_p_idx].append(inter)
                parcel_restr_types[orig_p_idx].add(r_type)

                current_sev = parcel_max_sev.get(orig_p_idx, "None")
                if SEVERITY_RANK.get(r_sev, 0) > SEVERITY_RANK.get(current_sev, 0):
                    parcel_max_sev[orig_p_idx] = r_sev

        # Aggregate per-parcel metrics using geometric union to prevent double-counting
        restr_counts: list[int] = []
        restr_types_col: list[str] = []
        max_sev_col: list[str] = []
        total_restr_ha_col: list[float] = []
        total_restr_pct_col: list[float] = []

        for idx in range(len(gdf)):
            geoms_hit = parcel_inter_geoms.get(idx)
            if not geoms_hit:
                restr_counts.append(0)
                restr_types_col.append("")
                max_sev_col.append("None")
                total_restr_ha_col.append(0.0)
                total_restr_pct_col.append(0.0)
                continue

            unioned = geoms_hit[0] if len(geoms_hit) == 1 else unary_union(geoms_hit)
            unioned_area_m2 = float(unioned.area)
            p_area_m2 = parcel_areas_m2[idx]

            unioned_ha = unioned_area_m2 / SQ_METERS_PER_HECTARE
            unioned_pct = (
                min((unioned_area_m2 / p_area_m2) * 100.0, 100.0)
                if p_area_m2 > 0.0
                else 0.0
            )

            restr_counts.append(len(geoms_hit))
            restr_types_col.append(", ".join(sorted(parcel_restr_types[idx])))
            max_sev_col.append(parcel_max_sev.get(idx, "None"))
            total_restr_ha_col.append(round(unioned_ha, 4))
            total_restr_pct_col.append(round(unioned_pct, 2))

        overlay_time_sec = time.perf_counter() - t_start

        gdf["restriction_count"] = restr_counts
        gdf["restriction_types"] = restr_types_col
        gdf["max_severity"] = max_sev_col
        gdf["total_restricted_ha"] = total_restr_ha_col
        gdf["total_restricted_pct"] = total_restr_pct_col

        intersections_df = (
            pd.DataFrame(inter_records, columns=list(INTERSECTIONS_COLUMNS))
            .sort_values(
                by=["intersection_area_ha", "parcel_id", "zone_id"],
                ascending=[False, True, True],
            )
            .reset_index(drop=True)
            if inter_records
            else pd.DataFrame(columns=list(INTERSECTIONS_COLUMNS))
        )

        return gdf, intersections_df, overlay_time_sec

    def classify_compliance(self, gdf_metric: gpd.GeoDataFrame) -> gpd.GeoDataFrame:
        """Stage 4: Assign deterministic compliance status to every parcel.

        Business rules:
        - ``NON_COMPLIANT``: Any ``High`` severity restriction intersection, OR
          ``total_restricted_pct >= 5.0%``, OR ``INVALID_UNREPAIRABLE`` geometry.
        - ``REVIEW_REQUIRED``: ``Medium`` restriction (< 5.0%), OR
          ``has_parcel_overlap == True``, OR ``_topology_status == "AUTO_REPAIRED"``,
          OR ``_coord_status == "AUTO_FIXED"``.
        - ``COMPLIANT``: 0 restrictions, 0 overlaps, valid topology, and valid
          raw coordinates.

        Args:
            gdf_metric: GeoDataFrame enriched by Stages 1-3.

        Returns:
            GeoDataFrame with ``compliance_status`` and ``compliance_reasons``.
        """
        gdf = gdf_metric.copy()
        statuses: list[str] = []
        reasons_col: list[str] = []

        has_coord_status = "_coord_status" in gdf.columns

        for _, row in gdf.iterrows():
            max_sev = str(row["max_severity"])
            restr_pct = float(row["total_restricted_pct"])
            restr_cnt = int(row["restriction_count"])
            has_overlap = bool(row["has_parcel_overlap"])
            topo_status = str(row["_topology_status"])
            coord_status = str(row["_coord_status"]) if has_coord_status else ""

            non_compliant_reasons: list[str] = []
            review_reasons: list[str] = []

            if topo_status == TOPO_STATUS_INVALID_UNREPAIRABLE:
                non_compliant_reasons.append("Unrepairable geometry")
            if max_sev == "High":
                non_compliant_reasons.append("High-severity environmental restriction")
            if restr_pct >= self.non_compliant_pct_threshold:
                non_compliant_reasons.append(
                    f"Restricted area >= {self.non_compliant_pct_threshold:.1f}% ({restr_pct:.2f}%)"
                )

            if restr_cnt > 0 and max_sev == "Medium" and restr_pct < self.non_compliant_pct_threshold:
                review_reasons.append(f"Medium-severity restriction ({restr_pct:.2f}%)")
            if has_overlap:
                review_reasons.append(f"Parcel overlap ({row['overlapping_parcels']})")
            if topo_status == TOPO_STATUS_AUTO_REPAIRED:
                review_reasons.append("Topology auto-repaired")
            if coord_status == COORD_STATUS_AUTO_FIXED:
                review_reasons.append("Coordinates auto-fixed")

            if non_compliant_reasons:
                statuses.append(COMPLIANCE_NON_COMPLIANT)
                all_reasons = non_compliant_reasons + review_reasons
                reasons_col.append("; ".join(all_reasons))
            elif review_reasons:
                statuses.append(COMPLIANCE_REVIEW_REQUIRED)
                reasons_col.append("; ".join(review_reasons))
            else:
                statuses.append(COMPLIANCE_COMPLIANT)
                reasons_col.append("All QA/QC and compliance checks passed")

        gdf["compliance_status"] = statuses
        gdf["compliance_reasons"] = reasons_col
        return gdf

    def run_audit(self) -> AuditResult:
        """Execute all four audit stages and return a consolidated ``AuditResult``.

        Returns:
            ``AuditResult`` containing ``audited_gdf`` in ``EPSG:4326``,
            ``overlaps_df``, ``intersections_df``, and aggregated ``metrics``.
        """
        total_start = time.perf_counter()

        # Pre-project reference restrictions once to metric CRS
        restrictions_metric = (
            self.restrictions_gdf.to_crs(CRS_METRIC)
            if self.restrictions_gdf.crs.to_string() != CRS_METRIC
            else self.restrictions_gdf
        )

        # Stage 1: Topology QA/QC & Repair (EPSG:32618)
        gdf_metric = self.topology_check(self.valid_gdf)

        # Stage 2: Inter-parcel overlap detection (EPSG:32618)
        gdf_metric, overlaps_df = self.parcel_overlap_check(gdf_metric)

        # Stage 3: Massive restriction overlay via STRtree (EPSG:32618)
        gdf_metric, intersections_df, overlay_time_sec = self.restriction_overlay(
            gdf_metric, restrictions_metric=restrictions_metric
        )

        # Stage 4: Compliance classification
        gdf_metric = self.classify_compliance(gdf_metric)

        # Reproject final geospatial output to WGS 84 (EPSG:4326) for web/GIS export
        audited_gdf = gdf_metric.to_crs(CRS_WGS84)

        total_audit_time_sec = time.perf_counter() - total_start

        # Compile executive audit metrics
        total_area_ha = float(audited_gdf["area_ha_calc"].sum())
        total_restricted_ha = float(audited_gdf["total_restricted_ha"].sum())
        restricted_pct_portfolio = (
            (total_restricted_ha / total_area_ha) * 100.0 if total_area_ha > 0.0 else 0.0
        )

        topo_counts = {
            TOPO_STATUS_VALID: int((audited_gdf["_topology_status"] == TOPO_STATUS_VALID).sum()),
            TOPO_STATUS_AUTO_REPAIRED: int(
                (audited_gdf["_topology_status"] == TOPO_STATUS_AUTO_REPAIRED).sum()
            ),
            TOPO_STATUS_INVALID_UNREPAIRABLE: int(
                (audited_gdf["_topology_status"] == TOPO_STATUS_INVALID_UNREPAIRABLE).sum()
            ),
        }

        compliance_dist = {
            COMPLIANCE_COMPLIANT: int(
                (audited_gdf["compliance_status"] == COMPLIANCE_COMPLIANT).sum()
            ),
            COMPLIANCE_REVIEW_REQUIRED: int(
                (audited_gdf["compliance_status"] == COMPLIANCE_REVIEW_REQUIRED).sum()
            ),
            COMPLIANCE_NON_COMPLIANT: int(
                (audited_gdf["compliance_status"] == COMPLIANCE_NON_COMPLIANT).sum()
            ),
        }

        restriction_breakdown: dict[str, dict[str, int | float]] = {}
        if not intersections_df.empty:
            for r_type, grp in intersections_df.groupby("restriction_type"):
                restriction_breakdown[str(r_type)] = {
                    "intersections": int(len(grp)),
                    "affected_parcels": int(grp["parcel_id"].nunique()),
                    "total_intersection_ha": round(float(grp["intersection_area_ha"].sum()), 4),
                }

        metrics: dict[str, Any] = {
            "total_parcels_audited": int(len(audited_gdf)),
            "total_restrictions_checked": int(len(self.restrictions_gdf)),
            "total_area_audited_ha": round(total_area_ha, 4),
            "total_restricted_area_ha": round(total_restricted_ha, 4),
            "restricted_pct_of_portfolio": round(restricted_pct_portfolio, 2),
            "topology_counts": topo_counts,
            "overlap_pairs_count": int(len(overlaps_df)),
            "parcels_with_overlap_count": int(audited_gdf["has_parcel_overlap"].sum()),
            "total_overlap_area_ha": round(
                float(overlaps_df["overlap_area_ha"].sum()) if not overlaps_df.empty else 0.0,
                4,
            ),
            "parcels_with_restrictions_count": int(
                (audited_gdf["restriction_count"] > 0).sum()
            ),
            "total_restriction_intersections": int(len(intersections_df)),
            "restriction_type_breakdown": restriction_breakdown,
            "compliance_distribution": compliance_dist,
            "overlay_execution_time_sec": round(overlay_time_sec, 6),
            "total_audit_time_sec": round(total_audit_time_sec, 6),
        }

        return AuditResult(
            audited_gdf=audited_gdf,
            overlaps_df=overlaps_df,
            intersections_df=intersections_df,
            metrics=metrics,
        )


if __name__ == "__main__":
    from src.geo_ingestor import SmartGeoIngestor

    pd.set_option("display.max_columns", None)
    pd.set_option("display.width", 160)
    pd.set_option("display.max_colwidth", 80)

    # 1. Run Phase 1 ingestion + load reference environmental restrictions
    ingestor = SmartGeoIngestor()
    ingestion_res = ingestor.ingest_batch([PARCELS_BATCH_A_PATH, PARCELS_BATCH_B_PATH])
    restrictions_gdf = gpd.read_file(REFERENCE_RESTRICTIONS_PATH, engine=GEOPANDAS_ENGINE)

    # 2. Run Phase 2 spatial audit
    auditor = SpatialAuditor(
        valid_gdf=ingestion_res.valid_gdf,
        restrictions_gdf=restrictions_gdf,
    )
    audit_res = auditor.run_audit()
    m = audit_res.metrics

    # 3. Export temporary audited GeoPackage and validate readability via pyogrio
    PROCESSED_DATA_DIR.mkdir(parents=True, exist_ok=True)
    audit_res.audited_gdf.to_file(
        AUDITED_PARCELS_PATH,
        driver="GPKG",
        engine=GEOPANDAS_ENGINE,
    )
    verified_gpkg = gpd.read_file(AUDITED_PARCELS_PATH, engine=GEOPANDAS_ENGINE)
    gpkg_size_kb = AUDITED_PARCELS_PATH.stat().st_size / 1024.0

    print("=" * 84)
    print("GeoAudit-Engine | Phase 2 Spatial QA/QC & Environmental Overlay Audit Report")
    print("=" * 84)

    print("\n[1] Spatial Overlay Performance (STRtree on EPSG:32618)")
    print("-" * 84)
    print(
        f"Parcels audited          : {m['total_parcels_audited']:,} "
        f"(total area: {m['total_area_audited_ha']:,.2f} ha)"
    )
    print(f"Restriction polygons     : {m['total_restrictions_checked']:,}")
    print(f"Overlay execution time   : {m['overlay_execution_time_sec']:.4f} s")
    print(f"Total 4-stage audit time : {m['total_audit_time_sec']:.4f} s")

    print("\n[2] Topological QA/QC Summary")
    print("-" * 84)
    topo = m["topology_counts"]
    print(f"  - VALID                : {topo[TOPO_STATUS_VALID]}")
    print(f"  - AUTO_REPAIRED        : {topo[TOPO_STATUS_AUTO_REPAIRED]}")
    print(f"  - INVALID_UNREPAIRABLE : {topo[TOPO_STATUS_INVALID_UNREPAIRABLE]}")
    excel_diffs = audit_res.audited_gdf["area_diff_pct"].dropna()
    if not excel_diffs.empty:
        print(
            f"  - Excel calc vs reported area diff (%): "
            f"mean={excel_diffs.mean():+.3f}%, max_abs={excel_diffs.abs().max():.3f}%"
        )

    print("\n[3] Inter-Parcel Overlap Detection (> 10 m² / 0.001 ha)")
    print("-" * 84)
    print(f"Overlap pairs detected   : {m['overlap_pairs_count']}")
    print(f"Parcels with overlaps    : {m['parcels_with_overlap_count']}")
    print(f"Total overlap area       : {m['total_overlap_area_ha']:.4f} ha")
    print("\nSample of 5 rows from overlaps_df:")
    if not audit_res.overlaps_df.empty:
        print(audit_res.overlaps_df.head(5).to_string(index=False))
    else:
        print("  (No overlaps detected)")

    print("\n[4] Environmental Restriction Overlay Summary")
    print("-" * 84)
    print(f"Parcels affected         : {m['parcels_with_restrictions_count']}")
    print(f"Total intersection pairs : {m['total_restriction_intersections']}")
    print(
        f"Total restricted area    : {m['total_restricted_area_ha']:.4f} ha "
        f"({m['restricted_pct_of_portfolio']:.2f}% of audited portfolio)"
    )
    print("\nBreakdown by restriction_type:")
    for r_type, stats in sorted(m["restriction_type_breakdown"].items()):
        print(
            f"  * {r_type:<26} | intersections={stats['intersections']:>3} | "
            f"affected_parcels={stats['affected_parcels']:>3} | "
            f"intersection_area={stats['total_intersection_ha']:.4f} ha"
        )

    print("\n[5] Final Compliance Status Distribution")
    print("-" * 84)
    comp = m["compliance_distribution"]
    total_p = m["total_parcels_audited"] or 1
    for label in (COMPLIANCE_COMPLIANT, COMPLIANCE_REVIEW_REQUIRED, COMPLIANCE_NON_COMPLIANT):
        cnt = comp[label]
        print(f"  - {label:<18} : {cnt:>3} ({cnt / total_p * 100:5.1f}%)")

    print("\n[6] Exported GeoPackage Verification")
    print("-" * 84)
    print(f"Output path              : {AUDITED_PARCELS_PATH}")
    print(f"File size                : {gpkg_size_kb:.2f} KB")
    print(f"Verified rows read back  : {len(verified_gpkg)}")
    print(f"Verified CRS             : {verified_gpkg.crs}")
    print(f"All geometries valid     : {bool(verified_gpkg.geometry.is_valid.all())}")
    print(f"Geometry types           : {verified_gpkg.geometry.geom_type.value_counts().to_dict()}")
    print("=" * 84)
