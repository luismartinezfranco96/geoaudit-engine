"""Synthetic geospatial data generator for GeoAudit-Engine.

Generates 100% reproducible (seed=42) benchmark datasets located in Antioquia,
Colombia for end-to-end ingestion, topological QA/QC, and spatial overlay
testing:

1. ``data/raw/reference_restrictions.gpkg``: 5,000 synthetic environmental
   restriction polygons (Protected_Forest, Water_Buffer,
   Deforestation_Alert_2020).
2. ``data/raw/field_parcels_batch_a.kmz``: Real KMZ archive with 120 rural
   parcel polygons containing intentional topological defects (8 bow-tie
   self-intersections, 10 overlapping pairs, and 25 restriction intersections).
3. ``data/raw/field_parcels_batch_b.xlsx``: Excel file with 80 centroid-based
   rural parcels where ~30% contain broken coordinate formats (DMS, decimal
   commas, missing longitude negative sign, swapped lat/lon, and 4
   unrecoverable quarantine records).
"""

from __future__ import annotations

import math
import sys
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import geopandas as gpd
import numpy as np
import openpyxl
from pyproj import Transformer
from shapely.geometry import Point, Polygon
from shapely.strtree import STRtree

if __package__ is None or __package__ == "":
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from src.config import (
    CRS_METRIC,
    CRS_WGS84,
    GEOPANDAS_ENGINE,
    PARCELS_BATCH_A_PATH,
    PARCELS_BATCH_B_PATH,
    RANDOM_SEED,
    RAW_DATA_DIR,
    REFERENCE_RESTRICTIONS_PATH,
    RESTRICTION_PROTECTED_FOREST,
    RESTRICTION_WATER_BUFFER,
    STUDY_LAT_MAX,
    STUDY_LAT_MIN,
    STUDY_LON_MAX,
    STUDY_LON_MIN,
    VALID_RESTRICTION_TYPES,
)

# Real Antioquia municipality reference coordinates (lat, lon) inside the study area
ANTIOQUIA_MUNICIPALITIES: dict[str, tuple[float, float]] = {
    "Rionegro": (6.1552, -75.3737),
    "La Ceja": (6.0289, -75.4314),
    "El Retiro": (6.0586, -75.5031),
    "Marinilla": (6.1736, -75.3361),
    "Guarne": (6.2800, -75.4425),
    "El Carmen de Viboral": (6.0825, -75.3350),
    "San Vicente Ferrer": (6.2817, -75.3322),
    "Medellin": (6.2442, -75.5812),
    "Envigado": (6.1719, -75.5861),
    "Caldas": (6.0911, -75.6358),
    "Amaga": (6.0394, -75.7028),
    "Fredonia": (5.9258, -75.6725),
    "Santa Barbara": (5.8744, -75.5658),
    "Abejorral": (5.8889, -75.4281),
    "Barbosa": (6.4381, -75.3314),
    "Girardota": (6.3775, -75.4481),
    "Copacabana": (6.3464, -75.5089),
    "San Jeronimo": (6.4436, -75.7281),
    "Sopetran": (6.5017, -75.7433),
    "Donmatias": (6.4894, -75.3944),
    "San Pedro de los Milagros": (6.4622, -75.5572),
    "El Santuario": (6.1372, -75.2633),
    "Granada": (6.1436, -75.1856),
    "Cocorna": (6.0578, -75.1858),
    "San Rafael": (6.2944, -75.0278),
    "Guatape": (6.2325, -75.1586),
    "El Penol": (6.2189, -75.2436),
    "Concepcion": (6.3944, -75.2583),
    "Santo Domingo": (6.4719, -75.1661),
}

FIRST_NAMES: tuple[str, ...] = (
    "Carlos",
    "Maria",
    "Jorge",
    "Luz",
    "Andres",
    "Diana",
    "Hernan",
    "Claudia",
    "Gabriel",
    "Patricia",
    "Fernando",
    "Beatriz",
    "Hector",
    "Martha",
    "Oscar",
    "Sandra",
    "Ramiro",
    "Gloria",
    "Jairo",
    "Liliana",
    "Alvaro",
    "Rosa",
    "Fabio",
    "Elena",
)

LAST_NAMES: tuple[str, ...] = (
    "Restrepo",
    "Gomez",
    "Ospina",
    "Montoya",
    "Cardona",
    "Betancur",
    "Jaramillo",
    "Mejia",
    "Salazar",
    "Valencia",
    "Giraldo",
    "Arango",
    "Zuluaga",
    "Echeverri",
    "Henao",
    "Londoño",
    "Castaño",
    "Botero",
    "Velez",
    "Alvarez",
)

CROP_TYPES: tuple[str, ...] = (
    "Coffee",
    "Avocado_Hass",
    "Plantain",
    "Cacao",
    "Citrus",
    "Pasture",
    "Flowers",
    "Sugarcane",
)

KML_NS: str = "http://www.opengis.net/kml/2.2"


@dataclass(frozen=True)
class GenerationSummary:
    """Summary metadata produced after generating all synthetic datasets."""

    restrictions_path: Path
    restrictions_count: int
    batch_a_path: Path
    batch_a_count: int
    batch_a_bowties: int
    batch_a_overlap_pairs: int
    batch_a_restriction_hits: int
    batch_b_path: Path
    batch_b_count: int
    batch_b_dirty_count: int
    batch_b_unrecoverable_count: int


def _study_bounds_utm() -> tuple[float, float, float, float]:
    """Compute the metric UTM Zone 18N bounding box for the study area."""
    transformer = Transformer.from_crs(CRS_WGS84, CRS_METRIC, always_xy=True)
    corners = [
        transformer.transform(STUDY_LON_MIN, STUDY_LAT_MIN),
        transformer.transform(STUDY_LON_MIN, STUDY_LAT_MAX),
        transformer.transform(STUDY_LON_MAX, STUDY_LAT_MIN),
        transformer.transform(STUDY_LON_MAX, STUDY_LAT_MAX),
    ]
    xs = [pt[0] for pt in corners]
    ys = [pt[1] for pt in corners]
    return min(xs), max(xs), min(ys), max(ys)


def _nearest_municipality(lat: float, lon: float) -> str:
    """Return the closest real Antioquia municipality to a WGS 84 point."""
    best_name = "Rionegro"
    best_dist_sq = float("inf")
    for name, (m_lat, m_lon) in ANTIOQUIA_MUNICIPALITIES.items():
        dist_sq = (lat - m_lat) ** 2 + (lon - m_lon) ** 2
        if dist_sq < best_dist_sq:
            best_dist_sq = dist_sq
            best_name = name
    return best_name


def _random_owner_name(rng: np.random.Generator) -> str:
    """Generate a realistic Colombian rural parcel owner name."""
    first = str(rng.choice(FIRST_NAMES))
    last_1 = str(rng.choice(LAST_NAMES))
    last_2 = str(rng.choice(LAST_NAMES))
    return f"{first} {last_1} {last_2}"


def _make_organic_polygon(
    cx: float,
    cy: float,
    mean_radius_m: float,
    rng: np.random.Generator,
    n_vertices: int | None = None,
    jitter: float = 0.25,
) -> Polygon:
    """Create a guaranteed-valid star-shaped organic polygon in metric units.

    Args:
        cx: Centroid Easting in meters.
        cy: Centroid Northing in meters.
        mean_radius_m: Approximate polygon radius in meters.
        rng: Seeded NumPy random generator.
        n_vertices: Optional vertex count; defaults to random integer in [5, 8].
        jitter: Fractional radial perturbation in (0, 0.5).

    Returns:
        A valid, closed Shapely ``Polygon`` in metric coordinates.
    """
    k = int(n_vertices) if n_vertices is not None else int(rng.integers(5, 9))
    base_angles = np.linspace(0.0, 2.0 * math.pi, k, endpoint=False)
    angle_step = (2.0 * math.pi) / k
    angle_offsets = rng.uniform(-0.22 * angle_step, 0.22 * angle_step, size=k)
    angles = np.sort((base_angles + angle_offsets + rng.uniform(0.0, 2.0 * math.pi)) % (2.0 * math.pi))
    radii = mean_radius_m * rng.uniform(1.0 - jitter, 1.0 + jitter, size=k)

    coords = [
        (float(cx + r * math.cos(a)), float(cy + r * math.sin(a)))
        for a, r in zip(angles, radii)
    ]
    coords.append(coords[0])
    return Polygon(coords)


def _make_corridor_polygon(
    cx: float,
    cy: float,
    length_m: float,
    width_m: float,
    rng: np.random.Generator,
) -> Polygon:
    """Create an elongated rotated corridor polygon simulating a water buffer."""
    angle = float(rng.uniform(0.0, math.pi))
    cos_a = math.cos(angle)
    sin_a = math.sin(angle)
    half_l = length_m / 2.0
    half_w = width_m / 2.0

    # Add gentle midpoint bend for a natural riparian look while staying valid
    bend = float(rng.uniform(-half_w * 0.45, half_w * 0.45))
    local_pts = [
        (-half_l, -half_w),
        (0.0, -half_w + bend),
        (half_l, -half_w),
        (half_l, half_w),
        (0.0, half_w + bend),
        (-half_l, half_w),
    ]
    coords = [
        (float(cx + lx * cos_a - ly * sin_a), float(cy + lx * sin_a + ly * cos_a))
        for lx, ly in local_pts
    ]
    coords.append(coords[0])
    return Polygon(coords)


def _make_bowtie_polygon(
    cx: float,
    cy: float,
    radius_m: float,
    rng: np.random.Generator,
) -> Polygon:
    """Create a deliberate self-intersecting bow-tie (moño) invalid polygon."""
    angle = float(rng.uniform(0.0, math.pi))
    cos_a = math.cos(angle)
    sin_a = math.sin(angle)
    dx = radius_m * float(rng.uniform(0.85, 1.15))
    dy = radius_m * float(rng.uniform(0.65, 0.95))

    # Swapping vertices 1 and 2 produces a figure-8 self-intersection
    local_pts = [
        (-dx, -dy),
        (dx, dy),
        (dx, -dy),
        (-dx, dy),
    ]
    coords = [
        (float(cx + lx * cos_a - ly * sin_a), float(cy + lx * sin_a + ly * cos_a))
        for lx, ly in local_pts
    ]
    coords.append(coords[0])
    poly = Polygon(coords)
    if poly.is_valid:
        raise RuntimeError("Bow-tie polygon unexpectedly validated as topologically valid.")
    return poly


def _dd_to_dms(value: float, is_latitude: bool) -> str:
    """Format a decimal degree coordinate into DMS notation (e.g. 6°14'25.3\"N)."""
    if is_latitude:
        hemisphere = "N" if value >= 0.0 else "S"
    else:
        hemisphere = "E" if value >= 0.0 else "W"

    abs_val = abs(value)
    degrees = int(abs_val)
    minutes_float = (abs_val - degrees) * 60.0
    minutes = int(minutes_float)
    seconds = (minutes_float - minutes) * 60.0

    if seconds >= 59.95:
        seconds = 0.0
        minutes += 1
        if minutes == 60:
            minutes = 0
            degrees += 1

    return f"{degrees}°{minutes:02d}'{seconds:04.1f}\"{hemisphere}"


def generate_reference_restrictions(
    rng: np.random.Generator,
    n_polygons: int = 5_000,
    output_path: Path = REFERENCE_RESTRICTIONS_PATH,
) -> gpd.GeoDataFrame:
    """Generate 5,000 synthetic environmental restriction polygons in GeoPackage.

    Args:
        rng: Seeded NumPy random generator.
        n_polygons: Number of synthetic restriction polygons to create.
        output_path: Destination ``.gpkg`` file path.

    Returns:
        GeoDataFrame in ``CRS_METRIC`` (EPSG:32618) for downstream placement
        checks; the persisted ``.gpkg`` file is stored in ``CRS_WGS84``.
    """
    x_min, x_max, y_min, y_max = _study_bounds_utm()
    margin_m = 600.0

    xs = rng.uniform(x_min + margin_m, x_max - margin_m, size=n_polygons)
    ys = rng.uniform(y_min + margin_m, y_max - margin_m, size=n_polygons)

    type_probs = [0.45, 0.30, 0.25]
    restriction_types = rng.choice(VALID_RESTRICTION_TYPES, size=n_polygons, p=type_probs)

    zone_ids: list[str] = []
    severities: list[str] = []
    geometries: list[Polygon] = []

    for idx in range(n_polygons):
        r_type = str(restriction_types[idx])
        cx = float(xs[idx])
        cy = float(ys[idx])

        if r_type == RESTRICTION_PROTECTED_FOREST:
            radius = float(rng.uniform(110.0, 230.0))
            poly = _make_organic_polygon(cx, cy, radius, rng, jitter=0.28)
            severity = "High" if rng.random() < 0.75 else "Medium"
        elif r_type == RESTRICTION_WATER_BUFFER:
            length = float(rng.uniform(220.0, 560.0))
            width = float(rng.uniform(35.0, 85.0))
            poly = _make_corridor_polygon(cx, cy, length, width, rng)
            severity = "High" if rng.random() < 0.55 else "Medium"
        else:
            # Deforestation_Alert_2020
            radius = float(rng.uniform(75.0, 175.0))
            poly = _make_organic_polygon(cx, cy, radius, rng, jitter=0.30)
            severity = "High" if rng.random() < 0.80 else "Medium"

        zone_ids.append(f"RESTR-{idx + 1:05d}")
        severities.append(severity)
        geometries.append(poly)

    gdf_utm = gpd.GeoDataFrame(
        {
            "zone_id": zone_ids,
            "restriction_type": [str(t) for t in restriction_types],
            "severity": severities,
        },
        geometry=geometries,
        crs=CRS_METRIC,
    )

    gdf_wgs84 = gdf_utm.to_crs(CRS_WGS84)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    gdf_wgs84.to_file(output_path, driver="GPKG", engine=GEOPANDAS_ENGINE)
    return gdf_utm


def _write_parcels_kmz(
    records: list[dict[str, Any]],
    output_path: Path,
) -> None:
    """Serialize WGS 84 parcel polygons into a KML 2.2 document zipped as KMZ."""
    ET.register_namespace("", KML_NS)
    kml_root = ET.Element(f"{{{KML_NS}}}kml")
    document = ET.SubElement(kml_root, f"{{{KML_NS}}}Document")

    doc_name = ET.SubElement(document, f"{{{KML_NS}}}name")
    doc_name.text = "GeoAudit-Engine Field Parcels Batch A (Antioquia)"

    folder = ET.SubElement(document, f"{{{KML_NS}}}Folder")
    folder_name = ET.SubElement(folder, f"{{{KML_NS}}}name")
    folder_name.text = "Rural_Parcels"

    for rec in records:
        placemark = ET.SubElement(folder, f"{{{KML_NS}}}Placemark")

        pm_name = ET.SubElement(placemark, f"{{{KML_NS}}}name")
        pm_name.text = str(rec["parcel_id"])

        desc = ET.SubElement(placemark, f"{{{KML_NS}}}description")
        desc.text = (
            f"parcel_id: {rec['parcel_id']}; "
            f"owner_name: {rec['owner_name']}; "
            f"municipality: {rec['municipality']}; "
            f"crop_type: {rec['crop_type']}"
        )

        ext_data = ET.SubElement(placemark, f"{{{KML_NS}}}ExtendedData")
        for field in ("parcel_id", "owner_name", "municipality", "crop_type"):
            data_el = ET.SubElement(ext_data, f"{{{KML_NS}}}Data", {"name": field})
            val_el = ET.SubElement(data_el, f"{{{KML_NS}}}value")
            val_el.text = str(rec[field])

        poly_el = ET.SubElement(placemark, f"{{{KML_NS}}}Polygon")
        outer_el = ET.SubElement(poly_el, f"{{{KML_NS}}}outerBoundaryIs")
        ring_el = ET.SubElement(outer_el, f"{{{KML_NS}}}LinearRing")
        coords_el = ET.SubElement(ring_el, f"{{{KML_NS}}}coordinates")

        geom: Polygon = rec["geometry"]
        coord_tokens = [f"{x:.6f},{y:.6f},0" for x, y in geom.exterior.coords]
        coords_el.text = " ".join(coord_tokens)

    xml_bytes = ET.tostring(kml_root, encoding="utf-8", xml_declaration=True)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(output_path, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("doc.kml", xml_bytes)


def _intersects_any(candidate: Polygon, geoms: list[Polygon]) -> bool:
    """Return True if candidate intersects any polygon in ``geoms``."""
    return any(candidate.intersects(g) for g in geoms)


def generate_field_parcels_batch_a(
    rng: np.random.Generator,
    restrictions_utm: gpd.GeoDataFrame,
    n_total: int = 120,
    n_bowties: int = 8,
    n_overlap_pairs: int = 10,
    n_restriction_hits: int = 25,
    output_path: Path = PARCELS_BATCH_A_PATH,
) -> tuple[int, int, int, int]:
    """Generate ``field_parcels_batch_a.kmz`` with injected spatial defects.

    Args:
        rng: Seeded NumPy random generator.
        restrictions_utm: Reference restrictions GeoDataFrame in ``CRS_METRIC``.
        n_total: Total number of rural parcel polygons (default 120).
        n_bowties: Number of self-intersecting bow-tie polygons (default 8).
        n_overlap_pairs: Number of deliberately overlapping neighbor pairs (default 10).
        n_restriction_hits: Number of parcels deliberately overlapping restrictions (default 25).
        output_path: Destination ``.kmz`` path.

    Returns:
        Tuple of ``(total, bowties, overlap_pairs, restriction_hits)`` generated.
    """
    n_clean = n_total - n_bowties - (2 * n_overlap_pairs) - n_restriction_hits
    if n_clean < 0:
        raise ValueError("Sum of defect categories exceeds n_total.")

    x_min, x_max, y_min, y_max = _study_bounds_utm()
    margin_m = 1_200.0
    restr_geoms = list(restrictions_utm.geometry)
    restr_tree = STRtree(restr_geoms)

    placed_geoms_utm: list[Polygon] = []
    parcel_specs: list[dict[str, Any]] = []

    def _hits_restriction(poly: Polygon) -> bool:
        """Check whether a polygon intersects any reference restriction."""
        if not poly.is_valid:
            # Use convex hull for safe spatial check on intentional bow-ties
            probe = poly.convex_hull
        else:
            probe = poly
        cand_indices = restr_tree.query(probe, predicate="intersects")
        return len(cand_indices) > 0

    def _sample_clear_center(radius_m: float, extra_buffer: float = 80.0) -> tuple[float, float]:
        """Sample a UTM coordinate clear of restrictions and placed parcels."""
        for _ in range(500):
            cx = float(rng.uniform(x_min + margin_m, x_max - margin_m))
            cy = float(rng.uniform(y_min + margin_m, y_max - margin_m))
            probe = Point(cx, cy).buffer(radius_m + extra_buffer)
            if _hits_restriction(probe):
                continue
            if _intersects_any(probe, placed_geoms_utm):
                continue
            return cx, cy
        raise RuntimeError("Failed to sample a non-overlapping UTM center.")

    # 1. Inject 8 self-intersecting bow-tie polygons (disjoint from restrictions/neighbors)
    for _ in range(n_bowties):
        radius = float(rng.uniform(130.0, 220.0))
        cx, cy = _sample_clear_center(radius)
        poly = _make_bowtie_polygon(cx, cy, radius, rng)
        placed_geoms_utm.append(poly.convex_hull)
        parcel_specs.append({"geometry_utm": poly, "defect_tag": "bowtie"})

    # 2. Inject 10 overlapping pairs (= 20 valid parcels, each pair overlapping 20-35%)
    for _ in range(n_overlap_pairs):
        r_a = float(rng.uniform(140.0, 220.0))
        r_b = float(rng.uniform(140.0, 220.0))
        cx_a, cy_a = _sample_clear_center(r_a + r_b)

        poly_a = _make_organic_polygon(cx_a, cy_a, r_a, rng, n_vertices=6, jitter=0.15)
        for _attempt in range(50):
            angle = float(rng.uniform(0.0, 2.0 * math.pi))
            dist = float(rng.uniform(0.65, 0.90) * (r_a + r_b) * 0.65)
            cx_b = cx_a + dist * math.cos(angle)
            cy_b = cy_a + dist * math.sin(angle)
            poly_b = _make_organic_polygon(cx_b, cy_b, r_b, rng, n_vertices=6, jitter=0.15)

            if (
                poly_a.is_valid
                and poly_b.is_valid
                and poly_a.intersection(poly_b).area > 0.10 * min(poly_a.area, poly_b.area)
                and not _hits_restriction(poly_a)
                and not _hits_restriction(poly_b)
                and not _intersects_any(poly_b, placed_geoms_utm)
            ):
                placed_geoms_utm.extend([poly_a, poly_b])
                parcel_specs.append({"geometry_utm": poly_a, "defect_tag": "overlap_pair"})
                parcel_specs.append({"geometry_utm": poly_b, "defect_tag": "overlap_pair"})
                break
        else:
            raise RuntimeError("Failed to place a valid overlapping parcel pair.")

    # 3. Inject 25 valid parcels deliberately intersecting reference restrictions
    # Spread selections across all three environmental restriction types
    restr_indices_by_type: dict[str, list[int]] = {
        r_type: list(restrictions_utm.index[restrictions_utm["restriction_type"] == r_type])
        for r_type in VALID_RESTRICTION_TYPES
    }
    for idx_list in restr_indices_by_type.values():
        rng.shuffle(idx_list)

    hits_placed = 0
    cursor = 0
    while hits_placed < n_restriction_hits:
        r_type = VALID_RESTRICTION_TYPES[hits_placed % len(VALID_RESTRICTION_TYPES)]
        candidates = restr_indices_by_type[r_type]
        if cursor >= len(candidates):
            raise RuntimeError("Exhausted restriction candidates while placing hits.")
        restr_geom: Polygon = restr_geoms[candidates[cursor]]
        cursor += 1

        # Anchor parcel near restriction centroid with partial offset
        rc = restr_geom.centroid
        radius = float(rng.uniform(135.0, 230.0))
        angle = float(rng.uniform(0.0, 2.0 * math.pi))
        offset = float(rng.uniform(0.25, 0.70) * radius)
        cx = rc.x + offset * math.cos(angle)
        cy = rc.y + offset * math.sin(angle)

        poly = _make_organic_polygon(cx, cy, radius, rng, jitter=0.22)
        if (
            poly.is_valid
            and poly.intersection(restr_geom).area > 0.05 * poly.area
            and not _intersects_any(poly, placed_geoms_utm)
        ):
            placed_geoms_utm.append(poly)
            parcel_specs.append({"geometry_utm": poly, "defect_tag": "restriction_hit"})
            hits_placed += 1

    # 4. Fill remaining 67 clean parcels (valid, non-overlapping, restriction-free)
    for _ in range(n_clean):
        radius = float(rng.uniform(115.0, 240.0))
        cx, cy = _sample_clear_center(radius)
        poly = _make_organic_polygon(cx, cy, radius, rng, jitter=0.22)
        placed_geoms_utm.append(poly)
        parcel_specs.append({"geometry_utm": poly, "defect_tag": "clean"})

    # Shuffle order so defects are realistically distributed throughout the KMZ
    order = rng.permutation(len(parcel_specs))
    ordered_specs = [parcel_specs[int(i)] for i in order]

    # Reproject all polygons from UTM 18N to WGS 84 in one vectorized pass
    utm_series = gpd.GeoSeries(
        [spec["geometry_utm"] for spec in ordered_specs],
        crs=CRS_METRIC,
    )
    wgs84_series = utm_series.to_crs(CRS_WGS84)

    records: list[dict[str, Any]] = []
    for idx, geom_wgs84 in enumerate(wgs84_series, start=1):
        centroid = geom_wgs84.convex_hull.centroid
        records.append(
            {
                "parcel_id": f"PARC-A-{idx:03d}",
                "owner_name": _random_owner_name(rng),
                "municipality": _nearest_municipality(centroid.y, centroid.x),
                "crop_type": str(rng.choice(CROP_TYPES)),
                "geometry": geom_wgs84,
            }
        )

    _write_parcels_kmz(records, output_path)
    return len(records), n_bowties, n_overlap_pairs, n_restriction_hits


def generate_field_parcels_batch_b(
    rng: np.random.Generator,
    restrictions_utm: gpd.GeoDataFrame,
    n_total: int = 80,
    output_path: Path = PARCELS_BATCH_B_PATH,
) -> tuple[int, int, int]:
    """Generate ``field_parcels_batch_b.xlsx`` with ~30% broken coordinates.

    Error injection breakdown (24 dirty rows out of 80 = 30.0%):
    - 5 records in DMS format (e.g. ``6°14'25.3"N``, ``75°22'10.8"W``).
    - 5 records with comma decimal separator (e.g. ``6,184231``).
    - 5 records missing negative sign on longitude (e.g. ``75.3821``).
    - 5 records with swapped latitude and longitude (e.g. ``lat=-75.41``, ``lon=6.21``).
    - 4 unrecoverable records (Null Island ``0, 0``, text ``"N/A"``,
      out-of-Colombia coordinates, and corrupt/missing values).

    Args:
        rng: Seeded NumPy random generator.
        restrictions_utm: Reference restrictions GeoDataFrame in ``CRS_METRIC``.
        n_total: Total number of parcels to write (default 80).
        output_path: Destination ``.xlsx`` path.

    Returns:
        Tuple of ``(total_rows, total_dirty_rows, unrecoverable_rows)``.
    """
    n_dms = 5
    n_comma = 5
    n_missing_sign = 5
    n_swapped = 5
    n_unrecoverable = 4
    n_dirty = n_dms + n_comma + n_missing_sign + n_swapped + n_unrecoverable
    n_clean = n_total - n_dirty

    error_tags: list[str] = (
        ["clean"] * n_clean
        + ["dms"] * n_dms
        + ["comma_decimal"] * n_comma
        + ["missing_neg_lon"] * n_missing_sign
        + ["swapped_lat_lon"] * n_swapped
        + ["unrecoverable_null_island", "unrecoverable_na", "unrecoverable_outside", "unrecoverable_corrupt"]
    )
    rng.shuffle(error_tags)

    # Sample ~12 centroids near reference restrictions so Batch B also tests overlay hits
    to_wgs84 = Transformer.from_crs(CRS_METRIC, CRS_WGS84, always_xy=True)
    restr_sample_idx = rng.choice(len(restrictions_utm), size=12, replace=False)
    restr_centroids_wgs84: list[tuple[float, float]] = []
    for idx in restr_sample_idx:
        c = restrictions_utm.geometry.iloc[int(idx)].centroid
        lon, lat = to_wgs84.transform(c.x, c.y)
        restr_centroids_wgs84.append((float(lat), float(lon)))

    rows: list[dict[str, Any]] = []
    restr_cursor = 0

    for idx, tag in enumerate(error_tags, start=1):
        # Generate authentic base coordinates inside Antioquia study area
        if not tag.startswith("unrecoverable") and restr_cursor < len(restr_centroids_wgs84) and idx % 6 == 0:
            base_lat, base_lon = restr_centroids_wgs84[restr_cursor]
            restr_cursor += 1
        else:
            base_lat = float(rng.uniform(STUDY_LAT_MIN + 0.02, STUDY_LAT_MAX - 0.02))
            base_lon = float(rng.uniform(STUDY_LON_MIN + 0.02, STUDY_LON_MAX - 0.02))

        base_lat = round(base_lat, 6)
        base_lon = round(base_lon, 6)
        municipality = _nearest_municipality(base_lat, base_lon)
        area_ha = round(float(rng.uniform(1.8, 24.5)), 2)

        raw_lat: Any
        raw_lon: Any

        if tag == "clean":
            raw_lat = base_lat
            raw_lon = base_lon
        elif tag == "dms":
            raw_lat = _dd_to_dms(base_lat, is_latitude=True)
            raw_lon = _dd_to_dms(base_lon, is_latitude=False)
        elif tag == "comma_decimal":
            raw_lat = f"{base_lat:.6f}".replace(".", ",")
            raw_lon = f"{base_lon:.6f}".replace(".", ",")
        elif tag == "missing_neg_lon":
            raw_lat = base_lat
            raw_lon = abs(base_lon)
        elif tag == "swapped_lat_lon":
            raw_lat = base_lon
            raw_lon = base_lat
        elif tag == "unrecoverable_null_island":
            raw_lat = 0
            raw_lon = 0
        elif tag == "unrecoverable_na":
            raw_lat = "N/A"
            raw_lon = "N/A"
        elif tag == "unrecoverable_outside":
            # Valid geographic coordinates in Madrid, Spain (outside Colombia)
            raw_lat = 40.4168
            raw_lon = -3.7038
        elif tag == "unrecoverable_corrupt":
            raw_lat = "INVALID_COORD"
            raw_lon = None
        else:
            raise ValueError(f"Unsupported error tag: {tag}")

        rows.append(
            {
                "parcel_id": f"PARC-B-{idx:03d}",
                "owner_name": _random_owner_name(rng),
                "municipality": municipality,
                "crop_type": str(rng.choice(CROP_TYPES)),
                "latitude": raw_lat,
                "longitude": raw_lon,
                "area_ha_reported": area_ha,
            }
        )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Field_Parcels_Batch_B"

    headers = [
        "parcel_id",
        "owner_name",
        "municipality",
        "crop_type",
        "latitude",
        "longitude",
        "area_ha_reported",
    ]
    ws.append(headers)
    for row in rows:
        ws.append([row[col] for col in headers])

    wb.save(output_path)
    return len(rows), n_dirty, n_unrecoverable


def generate_all_datasets(seed: int = RANDOM_SEED) -> GenerationSummary:
    """Run the full synthetic geospatial dataset generation pipeline.

    Args:
        seed: Random seed ensuring full reproducibility (default ``42``).

    Returns:
        ``GenerationSummary`` describing all created artifacts and defect counts.
    """
    RAW_DATA_DIR.mkdir(parents=True, exist_ok=True)
    rng = np.random.default_rng(seed)

    restrictions_utm = generate_reference_restrictions(
        rng=rng,
        n_polygons=5_000,
        output_path=REFERENCE_RESTRICTIONS_PATH,
    )
    a_total, a_bowties, a_overlaps, a_hits = generate_field_parcels_batch_a(
        rng=rng,
        restrictions_utm=restrictions_utm,
        output_path=PARCELS_BATCH_A_PATH,
    )
    b_total, b_dirty, b_unrecoverable = generate_field_parcels_batch_b(
        rng=rng,
        restrictions_utm=restrictions_utm,
        output_path=PARCELS_BATCH_B_PATH,
    )

    return GenerationSummary(
        restrictions_path=REFERENCE_RESTRICTIONS_PATH,
        restrictions_count=len(restrictions_utm),
        batch_a_path=PARCELS_BATCH_A_PATH,
        batch_a_count=a_total,
        batch_a_bowties=a_bowties,
        batch_a_overlap_pairs=a_overlaps,
        batch_a_restriction_hits=a_hits,
        batch_b_path=PARCELS_BATCH_B_PATH,
        batch_b_count=b_total,
        batch_b_dirty_count=b_dirty,
        batch_b_unrecoverable_count=b_unrecoverable,
    )


def _format_size(path: Path) -> str:
    """Format a file's size in human-readable KB / MB."""
    size_bytes = path.stat().st_size
    if size_bytes >= 1_048_576:
        return f"{size_bytes / 1_048_576:.2f} MB ({size_bytes:,} bytes)"
    return f"{size_bytes / 1024:.2f} KB ({size_bytes:,} bytes)"


if __name__ == "__main__":
    summary = generate_all_datasets(seed=RANDOM_SEED)
    print("=" * 72)
    print("GeoAudit-Engine | Synthetic Geospatial Data Generation Complete")
    print("=" * 72)
    print(f"Random Seed : {RANDOM_SEED}")
    print(f"Study Area  : Antioquia, Colombia (lat {STUDY_LAT_MIN}..{STUDY_LAT_MAX}, lon {STUDY_LON_MIN}..{STUDY_LON_MAX})")
    print("-" * 72)
    print(
        f"[1] {summary.restrictions_path.name:<32} | "
        f"{summary.restrictions_count:>5,} polygons | {_format_size(summary.restrictions_path)}"
    )
    print(
        f"[2] {summary.batch_a_path.name:<32} | "
        f"{summary.batch_a_count:>5,} parcels  | {_format_size(summary.batch_a_path)}"
    )
    print(
        f"    -> Injected KMZ defects: {summary.batch_a_bowties} bow-ties, "
        f"{summary.batch_a_overlap_pairs} overlapping pairs, "
        f"{summary.batch_a_restriction_hits} restriction intersections"
    )
    print(
        f"[3] {summary.batch_b_path.name:<32} | "
        f"{summary.batch_b_count:>5,} parcels  | {_format_size(summary.batch_b_path)}"
    )
    print(
        f"    -> Injected Excel errors: {summary.batch_b_dirty_count}/{summary.batch_b_count} "
        f"({summary.batch_b_dirty_count / summary.batch_b_count * 100:.1f}%) dirty coordinates "
        f"({summary.batch_b_dirty_count - summary.batch_b_unrecoverable_count} auto-recoverable, "
        f"{summary.batch_b_unrecoverable_count} unrecoverable)"
    )
    print("=" * 72)
