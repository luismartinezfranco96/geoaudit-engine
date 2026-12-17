"""Intelligent geospatial data ingestion engine for GeoAudit-Engine.

Provides ``SmartGeoIngestor``, a license-free, GDAL-KML-independent ingestion
component that unifies heterogeneous field deliverables into a standardized
WGS 84 polygon GeoDataFrame with full coordinate-healing traceability and
quarantine handling:

- **Native XML KMZ/KML Parser:** Extracts ``<Placemark>`` geometries and
  ``<ExtendedData>`` / ``<description>`` attributes using Python's standard
  ``zipfile`` and ``xml.etree.ElementTree`` modules (preserving topological
  defects such as self-intersecting bow-ties for downstream QA/QC auditing).
- **Self-Healing Tabular Coordinate Parser (Excel/CSV):** Parses DMS notation,
  normalizes decimal commas, repairs missing negative longitude signs within
  Colombia's western hemisphere bounds, swaps inverted latitude/longitude pairs,
  quarantines unrecoverable rows, and builds metric equivalent-area polygons in
  ``EPSG:32618`` before reprojecting to ``EPSG:4326``.
"""

from __future__ import annotations

import html
import math
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Literal, Sequence

import geopandas as gpd
import pandas as pd
from shapely.geometry import MultiPolygon, Point, Polygon, box

if __package__ is None or __package__ == "":
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from src.config import (
    ANTIOQUIA_BBOX,
    BoundingBox,
    COORD_STATUS_AUTO_FIXED,
    COORD_STATUS_UNRECOVERABLE,
    COORD_STATUS_VALID_RAW,
    CRS_METRIC,
    CRS_WGS84,
    DEFAULT_FALLBACK_AREA_HA,
    PARCELS_BATCH_A_PATH,
    PARCELS_BATCH_B_PATH,
    SQ_METERS_PER_HECTARE,
    UNIFIED_PARCEL_COLUMNS,
)

# Regex for Degrees-Minutes-Seconds (DMS) and Degrees-Decimal-Minutes (DM)
_DMS_PATTERN: re.Pattern[str] = re.compile(
    r"""
    ^\s*
    (?P<hemi_pre>[NSEWO])?\s*
    (?P<sign>[+-])?\s*
    (?P<deg>\d{1,3})\s*[°ºd]\s*
    (?P<min>\d{1,2}(?:[.,]\d+)?)\s*(?:['′’m])\s*
    (?:(?P<sec>\d{1,2}(?:[.,]\d+)?)\s*(?:["″”s]|'')?)?\s*
    (?P<hemi_post>[NSEWO])?
    \s*$
    """,
    re.IGNORECASE | re.VERBOSE,
)

# Regex for decimal degrees with comma separator (optionally with hemisphere)
_COMMA_DECIMAL_PATTERN: re.Pattern[str] = re.compile(
    r"""
    ^\s*
    (?P<hemi_pre>[NSEWO])?\s*
    (?P<sign>[+-])?\s*
    (?P<int_part>\d{1,3}),(?P<frac_part>\d+)\s*
    (?P<hemi_post>[NSEWO])?
    \s*$
    """,
    re.IGNORECASE | re.VERBOSE,
)

# Regex for standard dot-decimal degrees (optionally with hemisphere)
_DOT_DECIMAL_PATTERN: re.Pattern[str] = re.compile(
    r"""
    ^\s*
    (?P<hemi_pre>[NSEWO])?\s*
    (?P<sign>[+-])?\s*
    (?P<value>\d{1,3}(?:\.\d+)?)\s*
    (?P<hemi_post>[NSEWO])?
    \s*$
    """,
    re.IGNORECASE | re.VERBOSE,
)

_NULL_TOKENS: frozenset[str] = frozenset(
    {"", "n/a", "na", "null", "none", "nan", "-", "--", "unknown", "sin dato"}
)

_HTML_TAG_PATTERN: re.Pattern[str] = re.compile(r"<[^>]+>")


@dataclass
class IngestionResult:
    """Consolidated output returned by ``SmartGeoIngestor``.

    Attributes:
        valid_gdf: Unified GeoDataFrame of valid and auto-repaired parcels in
            ``EPSG:4326`` with traceability columns.
        rejected_df: DataFrame of quarantined records whose coordinates or
            geometries could not be recovered.
        source_summaries: Per-file ingestion counts keyed by source filename.
    """

    valid_gdf: gpd.GeoDataFrame
    rejected_df: pd.DataFrame
    source_summaries: dict[str, dict[str, int]] = field(default_factory=dict)


def _local_tag(tag: str) -> str:
    """Strip any XML namespace prefix from an ElementTree tag name."""
    if "}" in tag:
        return tag.split("}", 1)[1]
    return tag


def _find_child(element: ET.Element, local_name: str) -> ET.Element | None:
    """Find the first direct child element matching ``local_name``."""
    for child in element:
        if _local_tag(child.tag) == local_name:
            return child
    return None


def _iter_descendants(element: ET.Element, local_name: str) -> list[ET.Element]:
    """Return all descendant elements matching ``local_name``."""
    return [el for el in element.iter() if _local_tag(el.tag) == local_name]


def _parse_description_kv(description_text: str) -> dict[str, str]:
    """Extract fallback ``key: value`` metadata pairs from a KML description."""
    cleaned = html.unescape(_HTML_TAG_PATTERN.sub("\n", description_text))
    attributes: dict[str, str] = {}
    for chunk in re.split(r"[\n;|]+", cleaned):
        part = chunk.strip()
        if not part:
            continue
        match = re.match(r"^([A-Za-z0-9_ -]{1,40})\s*[:=]\s*(.+)$", part)
        if match:
            key = match.group(1).strip().lower().replace(" ", "_")
            value = match.group(2).strip()
            if key and value:
                attributes[key] = value
    return attributes


def _parse_kml_coord_ring(coord_text: str) -> tuple[list[tuple[float, float]], bool]:
    """Parse a KML ``<coordinates>`` string into 2D ``(lon, lat)`` vertices.

    Args:
        coord_text: Whitespace-delimited ``lon,lat[,alt]`` coordinate string.

    Returns:
        Tuple of ``(coords, was_auto_closed)``.
    """
    coords: list[tuple[float, float]] = []
    for token in coord_text.strip().split():
        parts = token.split(",")
        if len(parts) < 2:
            raise ValueError(f"Malformed KML coordinate tuple: '{token}'")
        lon = float(parts[0])
        lat = float(parts[1])
        if not (math.isfinite(lon) and math.isfinite(lat)):
            raise ValueError(f"Non-finite KML coordinate tuple: '{token}'")
        coords.append((lon, lat))

    if len(coords) < 3:
        raise ValueError(f"LinearRing requires at least 3 vertices, got {len(coords)}.")

    was_auto_closed = False
    if coords[0] != coords[-1]:
        coords.append(coords[0])
        was_auto_closed = True

    return coords, was_auto_closed


def _extract_polygon_from_element(
    poly_el: ET.Element,
) -> tuple[Polygon, bool]:
    """Construct a Shapely ``Polygon`` from a KML ``<Polygon>`` element."""
    outer_el = _find_child(poly_el, "outerBoundaryIs")
    if outer_el is None:
        raise ValueError("KML <Polygon> is missing <outerBoundaryIs>.")

    outer_coords_els = _iter_descendants(outer_el, "coordinates")
    if not outer_coords_els or not (outer_coords_els[0].text or "").strip():
        raise ValueError("KML <outerBoundaryIs> is missing <coordinates>.")

    shell, auto_closed = _parse_kml_coord_ring(outer_coords_els[0].text or "")

    holes: list[list[tuple[float, float]]] = []
    for child in poly_el:
        if _local_tag(child.tag) == "innerBoundaryIs":
            inner_coords_els = _iter_descendants(child, "coordinates")
            for inner_c in inner_coords_els:
                if (inner_c.text or "").strip():
                    hole_ring, hole_closed = _parse_kml_coord_ring(inner_c.text or "")
                    holes.append(hole_ring)
                    auto_closed = auto_closed or hole_closed

    return Polygon(shell=shell, holes=holes or None), auto_closed


def _parse_single_coordinate(
    raw_value: Any,
) -> tuple[float | None, list[str], str | None]:
    """Parse a raw latitude or longitude cell into decimal degrees.

    Supports numeric values, DMS/DM strings, comma-decimal strings, and
    hemisphere suffixes/prefixes (N, S, E, W, O).

    Args:
        raw_value: Raw cell value from Excel or CSV.

    Returns:
        Tuple of ``(decimal_degrees_or_None, fix_notes, hemisphere_or_None)``.
    """
    if raw_value is None or (isinstance(raw_value, float) and math.isnan(raw_value)):
        return None, [], None

    if isinstance(raw_value, bool):
        return None, [], None

    if isinstance(raw_value, (int, float)):
        val = float(raw_value)
        if not math.isfinite(val):
            return None, [], None
        return val, [], None

    if pd.isna(raw_value):
        return None, [], None

    text = str(raw_value).strip()
    if text.lower() in _NULL_TOKENS:
        return None, [], None

    # 1. Try DMS / DM notation
    dms_match = _DMS_PATTERN.match(text)
    if dms_match:
        hemi = (dms_match.group("hemi_pre") or dms_match.group("hemi_post") or "").upper() or None
        sign = dms_match.group("sign")
        deg = float(dms_match.group("deg"))
        minutes = float(dms_match.group("min").replace(",", "."))
        sec_str = dms_match.group("sec")
        seconds = float(sec_str.replace(",", ".")) if sec_str is not None else 0.0

        if minutes >= 60.0 or seconds >= 60.0:
            return None, [], None

        dd = deg + (minutes / 60.0) + (seconds / 3600.0)
        if hemi in ("S", "W", "O") or sign == "-":
            dd = -abs(dd)
        return dd, ["Parsed DMS coordinate"], hemi

    # 2. Try decimal comma format (e.g., "6,1842" or "-75,3821")
    comma_match = _COMMA_DECIMAL_PATTERN.match(text)
    if comma_match:
        hemi = (comma_match.group("hemi_pre") or comma_match.group("hemi_post") or "").upper() or None
        sign = comma_match.group("sign")
        dd = float(f"{comma_match.group('int_part')}.{comma_match.group('frac_part')}")
        if hemi in ("S", "W", "O") or sign == "-":
            dd = -abs(dd)
        return dd, ["Normalized decimal comma"], hemi

    # 3. Try clean dot-decimal string (with optional hemisphere)
    dot_match = _DOT_DECIMAL_PATTERN.match(text)
    if dot_match:
        hemi = (dot_match.group("hemi_pre") or dot_match.group("hemi_post") or "").upper() or None
        sign = dot_match.group("sign")
        dd = float(dot_match.group("value"))
        notes: list[str] = []
        if hemi in ("S", "W", "O") or sign == "-":
            dd = -abs(dd)
        if hemi is not None:
            notes.append(f"Resolved hemisphere suffix '{hemi}'")
        return dd, notes, hemi

    return None, [], None


class SmartGeoIngestor:
    """Self-healing multi-format geospatial ingestion engine.

    Consolidates KMZ/KML polygon layers and broken tabular Excel/CSV centroid
    files into a unified WGS 84 polygon GeoDataFrame with full audit
    traceability and quarantine separation.
    """

    def __init__(
        self,
        bbox: BoundingBox = ANTIOQUIA_BBOX,
        buffer_shape: Literal["circle", "square"] = "circle",
        buffer_quad_segs: int = 16,
    ) -> None:
        """Initialize the ingestor with geographic validation parameters.

        Args:
            bbox: Geographic bounding box used to validate and repair
                coordinates (defaults to Antioquia, Colombia).
            buffer_shape: Polygon geometry shape constructed around tabular
                centroids (``"circle"`` or ``"square"``).
            buffer_quad_segs: Number of segments per quarter-circle when
                ``buffer_shape == "circle"``.
        """
        if buffer_shape not in ("circle", "square"):
            raise ValueError("buffer_shape must be 'circle' or 'square'.")
        self.bbox = bbox
        self.buffer_shape = buffer_shape
        self.buffer_quad_segs = buffer_quad_segs

    def _is_valid_lat(self, value: float) -> bool:
        """Check whether ``value`` falls within the configured latitude band."""
        return self.bbox.lat_min <= value <= self.bbox.lat_max

    def _is_valid_lon(self, value: float) -> bool:
        """Check whether ``value`` falls within the configured longitude band."""
        return self.bbox.lon_min <= value <= self.bbox.lon_max

    def _is_missing_neg_lon(self, value: float) -> bool:
        """Check if a positive longitude becomes valid when negated."""
        if self.bbox.lon_max >= 0.0:
            return False
        return abs(self.bbox.lon_max) <= value <= abs(self.bbox.lon_min)

    def _repair_coordinate_pair(
        self,
        raw_lat: Any,
        raw_lon: Any,
    ) -> tuple[float | None, float | None, str, str]:
        """Parse, validate, and auto-repair a raw ``(latitude, longitude)`` pair.

        Args:
            raw_lat: Raw latitude value from tabular input.
            raw_lon: Raw longitude value from tabular input.

        Returns:
            Tuple of ``(fixed_lat, fixed_lon, coord_status, fix_notes)``.
        """
        lat, lat_notes, _ = _parse_single_coordinate(raw_lat)
        lon, lon_notes, _ = _parse_single_coordinate(raw_lon)

        if lat is None or lon is None:
            return (
                None,
                None,
                COORD_STATUS_UNRECOVERABLE,
                f"Unparseable or missing coordinate(s): raw=({raw_lat!r}, {raw_lon!r})",
            )

        if lat == 0.0 and lon == 0.0:
            return (
                None,
                None,
                COORD_STATUS_UNRECOVERABLE,
                "Rejected Null Island coordinate (0, 0)",
            )

        notes: list[str] = []
        # Deduplicate format notes while preserving order
        for note in (*lat_notes, *lon_notes):
            if note not in notes:
                notes.append(note)

        # Pair-level geographic consistency checks and repairs
        if self._is_valid_lat(lat) and self._is_valid_lon(lon):
            pass
        elif self._is_valid_lat(lat) and self._is_missing_neg_lon(lon):
            lon = -lon
            notes.append("Added missing negative sign to longitude")
        elif self._is_valid_lon(lat) and self._is_valid_lat(lon):
            lat, lon = lon, lat
            notes.append("Swapped inverted latitude/longitude")
        elif self._is_missing_neg_lon(lat) and self._is_valid_lat(lon):
            lat, lon = lon, -lat
            notes.append("Swapped inverted latitude/longitude")
            notes.append("Added missing negative sign to longitude")
        else:
            return (
                None,
                None,
                COORD_STATUS_UNRECOVERABLE,
                (
                    f"Coordinates ({lat:.6f}, {lon:.6f}) outside valid bounds "
                    f"[lat {self.bbox.lat_min}..{self.bbox.lat_max}, "
                    f"lon {self.bbox.lon_min}..{self.bbox.lon_max}]"
                ),
            )

        if notes:
            detail = (
                f"{'; '.join(notes)} "
                f"[raw=({raw_lat!r}, {raw_lon!r}) -> fixed=({lat:.6f}, {lon:.6f})]"
            )
            return lat, lon, COORD_STATUS_AUTO_FIXED, detail

        return lat, lon, COORD_STATUS_VALID_RAW, ""

    def _build_metric_polygons(
        self,
        latitudes: list[float],
        longitudes: list[float],
        areas_ha: list[float],
    ) -> list[Polygon]:
        """Convert WGS 84 centroids and areas (ha) into equivalent WGS 84 polygons.

        Projects centroids to ``CRS_METRIC`` (EPSG:32618), buffers each point to
        match ``area_ha`` accurately, and reprojects the polygons back to
        ``CRS_WGS84``.
        """
        if not latitudes:
            return []

        points_wgs84 = gpd.GeoSeries(
            [Point(lon, lat) for lat, lon in zip(latitudes, longitudes)],
            crs=CRS_WGS84,
        )
        points_utm = points_wgs84.to_crs(CRS_METRIC)

        polys_utm: list[Polygon] = []
        for pt, area_ha in zip(points_utm, areas_ha):
            area_m2 = area_ha * SQ_METERS_PER_HECTARE
            if self.buffer_shape == "circle":
                radius_m = math.sqrt(area_m2 / math.pi)
                polys_utm.append(pt.buffer(radius_m, quad_segs=self.buffer_quad_segs))
            else:
                half_side_m = math.sqrt(area_m2) / 2.0
                polys_utm.append(
                    box(
                        pt.x - half_side_m,
                        pt.y - half_side_m,
                        pt.x + half_side_m,
                        pt.y + half_side_m,
                    )
                )

        polys_wgs84 = gpd.GeoSeries(polys_utm, crs=CRS_METRIC).to_crs(CRS_WGS84)
        return list(polys_wgs84)

    def _parse_kml_bytes(
        self,
        kml_bytes: bytes,
        source_file: str,
        raw_format: str,
    ) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
        """Parse raw KML XML bytes into valid polygon records and rejected records."""
        root = ET.fromstring(kml_bytes)
        placemarks = _iter_descendants(root, "Placemark")

        valid_records: list[dict[str, Any]] = []
        rejected_records: list[dict[str, Any]] = []

        for idx, pm in enumerate(placemarks, start=1):
            attrs: dict[str, Any] = {}

            # 1. Extract <description> fallback metadata
            desc_el = _find_child(pm, "description")
            if desc_el is not None and desc_el.text:
                attrs.update(_parse_description_kv(desc_el.text))

            # 2. Extract <ExtendedData> (overrides description keys)
            ext_el = _find_child(pm, "ExtendedData")
            if ext_el is not None:
                for data_el in _iter_descendants(ext_el, "Data"):
                    key = data_el.attrib.get("name")
                    val_el = _find_child(data_el, "value")
                    if key and val_el is not None and val_el.text is not None:
                        attrs[key] = val_el.text.strip()
                for simple_el in _iter_descendants(ext_el, "SimpleData"):
                    key = simple_el.attrib.get("name")
                    if key and simple_el.text is not None:
                        attrs[key] = simple_el.text.strip()

            # 3. Extract <name> fallback for parcel_id
            name_el = _find_child(pm, "name")
            if "parcel_id" not in attrs:
                if name_el is not None and name_el.text and name_el.text.strip():
                    attrs["parcel_id"] = name_el.text.strip()
                else:
                    attrs["parcel_id"] = f"KML-PM-{idx:04d}"

            attrs.setdefault("owner_name", None)
            attrs.setdefault("municipality", None)
            attrs.setdefault("crop_type", None)
            attrs.setdefault("area_ha_reported", None)

            # 4. Extract Polygon / MultiGeometry polygons without altering topological errors
            polygon_els = _iter_descendants(pm, "Polygon")
            if not polygon_els:
                rejected_records.append(
                    {
                        **attrs,
                        "_source_file": source_file,
                        "_raw_format": raw_format,
                        "_coord_status": COORD_STATUS_UNRECOVERABLE,
                        "_fix_notes": "Placemark contains no <Polygon> geometry",
                    }
                )
                continue

            try:
                parsed_polys: list[Polygon] = []
                any_auto_closed = False
                for p_el in polygon_els:
                    poly, was_closed = _extract_polygon_from_element(p_el)
                    parsed_polys.append(poly)
                    any_auto_closed = any_auto_closed or was_closed

                geom: Polygon | MultiPolygon = (
                    parsed_polys[0]
                    if len(parsed_polys) == 1
                    else MultiPolygon(parsed_polys)
                )

                # Validate centroid lies inside Antioquia validation bounds
                probe_centroid = geom.convex_hull.centroid
                if not self.bbox.contains(probe_centroid.y, probe_centroid.x):
                    raise ValueError(
                        f"Polygon centroid ({probe_centroid.y:.6f}, {probe_centroid.x:.6f}) "
                        f"outside Antioquia bounds"
                    )

                status = COORD_STATUS_AUTO_FIXED if any_auto_closed else COORD_STATUS_VALID_RAW
                fix_notes = "Auto-closed unclosed KML LinearRing" if any_auto_closed else ""

                valid_records.append(
                    {
                        **attrs,
                        "_source_file": source_file,
                        "_raw_format": raw_format,
                        "_coord_status": status,
                        "_fix_notes": fix_notes,
                        "geometry": geom,
                    }
                )
            except Exception as exc:
                rejected_records.append(
                    {
                        **attrs,
                        "_source_file": source_file,
                        "_raw_format": raw_format,
                        "_coord_status": COORD_STATUS_UNRECOVERABLE,
                        "_fix_notes": f"KML geometry error: {exc}",
                    }
                )

        return valid_records, rejected_records

    def ingest_kmz(self, filepath: Path | str) -> IngestionResult:
        """Ingest a ``.kmz`` or ``.kml`` file via native XML parsing.

        Does not rely on GDAL/Fiona KML drivers and preserves invalid polygon
        topologies (such as bow-tie self-intersections) for downstream QA/QC.

        Args:
            filepath: Path to a ``.kmz`` or ``.kml`` file.

        Returns:
            ``IngestionResult`` with valid WGS 84 polygons and any rejected rows.
        """
        path = Path(filepath)
        if not path.exists():
            raise FileNotFoundError(f"KMZ/KML file not found: {path}")

        suffix = path.suffix.lower()
        raw_format = "KMZ" if suffix == ".kmz" else "KML"

        valid_records: list[dict[str, Any]] = []
        rejected_records: list[dict[str, Any]] = []

        if suffix == ".kmz":
            with zipfile.ZipFile(path, mode="r") as zf:
                kml_members = [
                    name for name in zf.namelist() if name.lower().endswith(".kml")
                ]
                if not kml_members:
                    raise ValueError(f"No .kml entry found inside KMZ archive: {path}")
                # Prioritize doc.kml first if present
                kml_members.sort(key=lambda n: (Path(n).name.lower() != "doc.kml", n))
                for member in kml_members:
                    v_recs, r_recs = self._parse_kml_bytes(
                        zf.read(member),
                        source_file=path.name,
                        raw_format=raw_format,
                    )
                    valid_records.extend(v_recs)
                    rejected_records.extend(r_recs)
        elif suffix == ".kml":
            valid_records, rejected_records = self._parse_kml_bytes(
                path.read_bytes(),
                source_file=path.name,
                raw_format=raw_format,
            )
        else:
            raise ValueError(f"Expected .kmz or .kml file, got: {path.suffix}")

        valid_gdf = self._records_to_geodataframe(valid_records)
        rejected_df = pd.DataFrame(rejected_records)
        summary = self._build_source_summary(valid_gdf, rejected_df)

        return IngestionResult(
            valid_gdf=valid_gdf,
            rejected_df=rejected_df,
            source_summaries={path.name: summary},
        )

    def ingest_tabular(
        self,
        filepath: Path | str,
        lat_col: str = "latitude",
        lon_col: str = "longitude",
        area_col: str = "area_ha_reported",
    ) -> IngestionResult:
        """Ingest an Excel (``.xlsx``/``.xls``) or ``.csv`` centroid file.

        Parses and repairs broken coordinates (DMS, decimal commas, missing
        negative longitude signs, swapped lat/lon), quarantines unrecoverable
        records, and constructs equivalent-area metric polygons reprojected to
        ``EPSG:4326``.

        Args:
            filepath: Path to the tabular input file.
            lat_col: Column name containing raw latitude values.
            lon_col: Column name containing raw longitude values.
            area_col: Column name containing reported area in hectares.

        Returns:
            ``IngestionResult`` with unified polygon ``valid_gdf`` and
            quarantined ``rejected_df``.
        """
        path = Path(filepath)
        if not path.exists():
            raise FileNotFoundError(f"Tabular file not found: {path}")

        suffix = path.suffix.lower()
        if suffix in (".xlsx", ".xls"):
            df = pd.read_excel(path, engine="openpyxl", keep_default_na=False)
            raw_format = "XLSX" if suffix == ".xlsx" else "XLS"
        elif suffix == ".csv":
            df = pd.read_csv(path, keep_default_na=False)
            raw_format = "CSV"
        else:
            raise ValueError(f"Unsupported tabular file extension: {path.suffix}")

        required_cols = {lat_col, lon_col}
        missing = required_cols - set(df.columns)
        if missing:
            raise KeyError(f"Missing required coordinate column(s) in {path.name}: {sorted(missing)}")

        valid_rows: list[dict[str, Any]] = []
        valid_lats: list[float] = []
        valid_lons: list[float] = []
        valid_areas: list[float] = []
        rejected_rows: list[dict[str, Any]] = []

        for row_idx, row in df.iterrows():
            raw_lat = row[lat_col]
            raw_lon = row[lon_col]
            fixed_lat, fixed_lon, status, notes = self._repair_coordinate_pair(
                raw_lat, raw_lon
            )

            base_record: dict[str, Any] = {
                "parcel_id": row.get("parcel_id", f"TAB-{int(row_idx) + 1:04d}"),
                "owner_name": row.get("owner_name"),
                "municipality": row.get("municipality"),
                "crop_type": row.get("crop_type"),
                "area_ha_reported": row.get(area_col),
            }

            if status == COORD_STATUS_UNRECOVERABLE or fixed_lat is None or fixed_lon is None:
                rejected_rows.append(
                    {
                        **row.to_dict(),
                        "_source_file": path.name,
                        "_raw_format": raw_format,
                        "_coord_status": COORD_STATUS_UNRECOVERABLE,
                        "_fix_notes": notes,
                    }
                )
                continue

            # Validate reported area for metric polygon buffering
            raw_area = row.get(area_col)
            try:
                area_val = float(raw_area) if raw_area is not None and not pd.isna(raw_area) else float("nan")
            except (TypeError, ValueError):
                area_val = float("nan")

            if not math.isfinite(area_val) or area_val <= 0.0:
                area_val = DEFAULT_FALLBACK_AREA_HA
                fallback_note = f"Fallback area ({DEFAULT_FALLBACK_AREA_HA:.1f} ha) used for buffering"
                notes = f"{notes}; {fallback_note}" if notes else fallback_note
                status = COORD_STATUS_AUTO_FIXED

            base_record["area_ha_reported"] = area_val
            base_record["_source_file"] = path.name
            base_record["_raw_format"] = raw_format
            base_record["_coord_status"] = status
            base_record["_fix_notes"] = notes

            valid_rows.append(base_record)
            valid_lats.append(fixed_lat)
            valid_lons.append(fixed_lon)
            valid_areas.append(area_val)

        polygons = self._build_metric_polygons(valid_lats, valid_lons, valid_areas)
        for rec, poly in zip(valid_rows, polygons):
            rec["geometry"] = poly

        valid_gdf = self._records_to_geodataframe(valid_rows)
        rejected_df = pd.DataFrame(rejected_rows)
        summary = self._build_source_summary(valid_gdf, rejected_df)

        return IngestionResult(
            valid_gdf=valid_gdf,
            rejected_df=rejected_df,
            source_summaries={path.name: summary},
        )

    def ingest_file(self, filepath: Path | str) -> IngestionResult:
        """Automatically dispatch ingestion based on file extension.

        Args:
            filepath: Path to a ``.kmz``, ``.kml``, ``.xlsx``, ``.xls``, or ``.csv`` file.

        Returns:
            ``IngestionResult`` for the ingested file.
        """
        path = Path(filepath)
        suffix = path.suffix.lower()
        if suffix in (".kmz", ".kml"):
            return self.ingest_kmz(path)
        if suffix in (".xlsx", ".xls", ".csv"):
            return self.ingest_tabular(path)
        raise ValueError(f"Unsupported geospatial source format: '{suffix}'")

    def ingest_batch(self, filepaths: Sequence[Path | str]) -> IngestionResult:
        """Ingest and consolidate multiple heterogeneous files into one output.

        Args:
            filepaths: Sequence of KMZ/KML/Excel/CSV paths to unify.

        Returns:
            Consolidated ``IngestionResult`` with unified ``valid_gdf`` in
            ``EPSG:4326`` and combined ``rejected_df``.
        """
        valid_frames: list[gpd.GeoDataFrame] = []
        rejected_frames: list[pd.DataFrame] = []
        summaries: dict[str, dict[str, int]] = {}

        for fp in filepaths:
            res = self.ingest_file(fp)
            if not res.valid_gdf.empty:
                valid_frames.append(res.valid_gdf)
            if not res.rejected_df.empty:
                rejected_frames.append(res.rejected_df)
            summaries.update(res.source_summaries)

        if valid_frames:
            combined_valid = gpd.GeoDataFrame(
                pd.concat(valid_frames, ignore_index=True),
                geometry="geometry",
                crs=CRS_WGS84,
            )
        else:
            combined_valid = self._records_to_geodataframe([])

        if rejected_frames:
            combined_rejected = pd.concat(rejected_frames, ignore_index=True)
        else:
            combined_rejected = pd.DataFrame()

        return IngestionResult(
            valid_gdf=combined_valid,
            rejected_df=combined_rejected,
            source_summaries=summaries,
        )

    @staticmethod
    def _records_to_geodataframe(records: list[dict[str, Any]]) -> gpd.GeoDataFrame:
        """Convert normalized parcel records into a standardized WGS 84 GeoDataFrame."""
        if not records:
            empty_df = pd.DataFrame(columns=list(UNIFIED_PARCEL_COLUMNS))
            return gpd.GeoDataFrame(empty_df, geometry="geometry", crs=CRS_WGS84)

        df = pd.DataFrame(records)
        for col in UNIFIED_PARCEL_COLUMNS:
            if col not in df.columns:
                df[col] = None

        ordered_cols = list(UNIFIED_PARCEL_COLUMNS) + [
            c for c in df.columns if c not in UNIFIED_PARCEL_COLUMNS
        ]
        df = df[ordered_cols]
        df["area_ha_reported"] = pd.to_numeric(df["area_ha_reported"], errors="coerce")
        return gpd.GeoDataFrame(df, geometry="geometry", crs=CRS_WGS84)

    @staticmethod
    def _build_source_summary(
        valid_gdf: gpd.GeoDataFrame,
        rejected_df: pd.DataFrame,
    ) -> dict[str, int]:
        """Compute per-source ingestion counts by coordinate status."""
        valid_raw = int((valid_gdf["_coord_status"] == COORD_STATUS_VALID_RAW).sum())
        auto_fixed = int((valid_gdf["_coord_status"] == COORD_STATUS_AUTO_FIXED).sum())
        unrecoverable = int(len(rejected_df))
        return {
            "total_read": valid_raw + auto_fixed + unrecoverable,
            "valid_raw": valid_raw,
            "auto_fixed": auto_fixed,
            "unrecoverable": unrecoverable,
        }


if __name__ == "__main__":
    pd.set_option("display.max_columns", None)
    pd.set_option("display.width", 160)
    pd.set_option("display.max_colwidth", 85)

    ingestor = SmartGeoIngestor()
    result = ingestor.ingest_batch([PARCELS_BATCH_A_PATH, PARCELS_BATCH_B_PATH])

    kmz_stats = result.source_summaries.get(PARCELS_BATCH_A_PATH.name, {})
    xlsx_stats = result.source_summaries.get(PARCELS_BATCH_B_PATH.name, {})

    kmz_valid_count = kmz_stats.get("valid_raw", 0) + kmz_stats.get("auto_fixed", 0)
    kmz_invalid_geoms = int(
        (~result.valid_gdf.loc[
            result.valid_gdf["_source_file"] == PARCELS_BATCH_A_PATH.name, "geometry"
        ].is_valid).sum()
    )

    print("=" * 80)
    print("GeoAudit-Engine | SmartGeoIngestor Consolidated Ingestion Report")
    print("=" * 80)

    print("\n[1] KMZ Ingestion Summary (field_parcels_batch_a.kmz)")
    print("-" * 80)
    print(f"Total polygons extracted : {kmz_valid_count}")
    print(f"  - VALID_RAW            : {kmz_stats.get('valid_raw', 0)}")
    print(f"  - AUTO_FIXED           : {kmz_stats.get('auto_fixed', 0)}")
    print(f"  - UNRECOVERABLE        : {kmz_stats.get('unrecoverable', 0)}")
    print(f"  - Preserved invalid topologies (for Phase 2 QA/QC): {kmz_invalid_geoms}")

    print("\n[2] Excel Ingestion Summary (field_parcels_batch_b.xlsx)")
    print("-" * 80)
    print(f"Total rows processed     : {xlsx_stats.get('total_read', 0)}")
    print(f"  - VALID_RAW            : {xlsx_stats.get('valid_raw', 0)}")
    print(f"  - AUTO_FIXED           : {xlsx_stats.get('auto_fixed', 0)}")
    print(f"  - UNRECOVERABLE        : {xlsx_stats.get('unrecoverable', 0)}")

    auto_fixed_excel = result.valid_gdf.loc[
        (result.valid_gdf["_source_file"] == PARCELS_BATCH_B_PATH.name)
        & (result.valid_gdf["_coord_status"] == COORD_STATUS_AUTO_FIXED),
        ["parcel_id", "municipality", "_coord_status", "_fix_notes"],
    ]
    # Pick one representative per repair category first, then fill up to 5 samples
    selected_indices: list[int] = []
    seen_categories: set[str] = set()
    for row_idx, fix_row in auto_fixed_excel.iterrows():
        category = str(fix_row["_fix_notes"]).split(" [", 1)[0]
        if category not in seen_categories:
            seen_categories.add(category)
            selected_indices.append(int(row_idx))
        if len(selected_indices) == 5:
            break
    for row_idx in auto_fixed_excel.index:
        if len(selected_indices) >= 5:
            break
        if int(row_idx) not in selected_indices:
            selected_indices.append(int(row_idx))

    print("\nSample of 5 AUTO_FIXED Excel coordinate corrections:")
    for _, fix_row in auto_fixed_excel.loc[selected_indices].iterrows():
        print(f"  * {fix_row['parcel_id']} ({fix_row['municipality']}): {fix_row['_fix_notes']}")

    print("\nQuarantined UNRECOVERABLE Excel records:")
    for _, rej_row in result.rejected_df.iterrows():
        print(
            f"  * {rej_row['parcel_id']} | raw=({rej_row.get('latitude')!r}, "
            f"{rej_row.get('longitude')!r}) | reason: {rej_row['_fix_notes']}"
        )

    print("\n[3] Consolidated Output (valid_gdf)")
    print("-" * 80)
    print(f"Total valid records      : {len(result.valid_gdf)}")
    print(f"Total rejected records   : {len(result.rejected_df)}")
    print(f"Resulting CRS            : {result.valid_gdf.crs}")
    print(f"Geometry types           : {result.valid_gdf.geometry.geom_type.value_counts().to_dict()}")
    print("\nSample of 5 rows from consolidated valid_gdf:")
    preview_cols = [
        "parcel_id",
        "owner_name",
        "municipality",
        "crop_type",
        "area_ha_reported",
        "_source_file",
        "_raw_format",
        "_coord_status",
    ]
    # Show a mix of KMZ and Excel rows (first 3 KMZ + first 2 Excel)
    kmz_sample = result.valid_gdf[result.valid_gdf["_raw_format"] == "KMZ"].head(3)
    xlsx_sample = result.valid_gdf[result.valid_gdf["_raw_format"] == "XLSX"].head(2)
    sample_df = pd.concat([kmz_sample, xlsx_sample], ignore_index=True)
    print(sample_df[preview_cols].to_string(index=False))
    print("=" * 80)
