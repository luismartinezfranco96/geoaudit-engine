"""Centralized configuration constants for GeoAudit-Engine.

Defines coordinate reference systems (CRS), geographic validation boundaries
for Antioquia (Colombia), environmental restriction domains, ingestion status
codes, and canonical project filesystem paths.
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

# ---------------------------------------------------------------------------
# Filesystem Paths
# ---------------------------------------------------------------------------
PROJECT_ROOT: Path = Path(__file__).resolve().parent.parent
DATA_DIR: Path = PROJECT_ROOT / "data"
RAW_DATA_DIR: Path = DATA_DIR / "raw"
PROCESSED_DATA_DIR: Path = DATA_DIR / "processed"

REFERENCE_RESTRICTIONS_PATH: Path = RAW_DATA_DIR / "reference_restrictions.gpkg"
PARCELS_BATCH_A_PATH: Path = RAW_DATA_DIR / "field_parcels_batch_a.kmz"
PARCELS_BATCH_B_PATH: Path = RAW_DATA_DIR / "field_parcels_batch_b.xlsx"
AUDITED_PARCELS_PATH: Path = PROCESSED_DATA_DIR / "audited_parcels.gpkg"
PDF_REPORTS_DIR: Path = PROCESSED_DATA_DIR / "pdf_reports"
EXECUTIVE_EXCEL_REPORT_PATH: Path = PROCESSED_DATA_DIR / "geoaudit_executive_report.xlsx"

# ---------------------------------------------------------------------------
# Coordinate Reference Systems & Engine Defaults
# ---------------------------------------------------------------------------
CRS_WGS84: str = "EPSG:4326"
"""Geographic CRS (WGS 84) used for storage, interchange, and web mapping."""

CRS_METRIC: str = "EPSG:32618"
"""Projected metric CRS (WGS 84 / UTM Zone 18N) for exact area calculations."""

GEOPANDAS_ENGINE: str = "pyogrio"
"""High-performance vector I/O backend for GeoPandas."""

RANDOM_SEED: int = 42
"""Global random seed guaranteeing 100% reproducible synthetic datasets."""

SQ_METERS_PER_HECTARE: float = 10_000.0
DEFAULT_FALLBACK_AREA_HA: float = 1.0

# ---------------------------------------------------------------------------
# Geographic Boundaries (Antioquia, Colombia)
# ---------------------------------------------------------------------------
LAT_MIN: float = 5.0
LAT_MAX: float = 8.5
LON_MIN: float = -77.5
LON_MAX: float = -73.5

# Focused study region within Antioquia for synthetic dataset placement
STUDY_LAT_MIN: float = 5.85
STUDY_LAT_MAX: float = 6.55
STUDY_LON_MIN: float = -75.75
STUDY_LON_MAX: float = -75.05


@dataclass(frozen=True)
class BoundingBox:
    """Immutable geographic bounding box in WGS 84 decimal degrees.

    Attributes:
        lat_min: Minimum valid latitude (South).
        lat_max: Maximum valid latitude (North).
        lon_min: Minimum valid longitude (West).
        lon_max: Maximum valid longitude (East).
    """

    lat_min: float
    lat_max: float
    lon_min: float
    lon_max: float

    def contains(self, lat: float, lon: float) -> bool:
        """Check whether a (lat, lon) coordinate falls inside the bounding box.

        Args:
            lat: Latitude in decimal degrees.
            lon: Longitude in decimal degrees.

        Returns:
            True if the point lies within [lat_min, lat_max] x [lon_min, lon_max].
        """
        return (self.lat_min <= lat <= self.lat_max) and (
            self.lon_min <= lon <= self.lon_max
        )


ANTIOQUIA_BBOX: BoundingBox = BoundingBox(
    lat_min=LAT_MIN,
    lat_max=LAT_MAX,
    lon_min=LON_MIN,
    lon_max=LON_MAX,
)

STUDY_AREA_BBOX: BoundingBox = BoundingBox(
    lat_min=STUDY_LAT_MIN,
    lat_max=STUDY_LAT_MAX,
    lon_min=STUDY_LON_MIN,
    lon_max=STUDY_LON_MAX,
)

# ---------------------------------------------------------------------------
# Environmental Restriction Domains
# ---------------------------------------------------------------------------
RESTRICTION_PROTECTED_FOREST: str = "Protected_Forest"
RESTRICTION_WATER_BUFFER: str = "Water_Buffer"
RESTRICTION_DEFORESTATION_2020: str = "Deforestation_Alert_2020"

VALID_RESTRICTION_TYPES: tuple[str, ...] = (
    RESTRICTION_PROTECTED_FOREST,
    RESTRICTION_WATER_BUFFER,
    RESTRICTION_DEFORESTATION_2020,
)

VALID_SEVERITIES: tuple[str, ...] = ("High", "Medium")

# ---------------------------------------------------------------------------
# Ingestion Traceability Status Codes & Columns
# ---------------------------------------------------------------------------
COORD_STATUS_VALID_RAW: str = "VALID_RAW"
COORD_STATUS_AUTO_FIXED: str = "AUTO_FIXED"
COORD_STATUS_UNRECOVERABLE: str = "UNRECOVERABLE"

TRACEABILITY_COLUMNS: tuple[str, ...] = (
    "_source_file",
    "_raw_format",
    "_coord_status",
    "_fix_notes",
)

UNIFIED_PARCEL_COLUMNS: tuple[str, ...] = (
    "parcel_id",
    "owner_name",
    "municipality",
    "crop_type",
    "area_ha_reported",
    *TRACEABILITY_COLUMNS,
    "geometry",
)

# ---------------------------------------------------------------------------
# Phase 2: Topological QA/QC, Spatial Overlay & Compliance Thresholds
# ---------------------------------------------------------------------------
TOPO_STATUS_VALID: str = "VALID"
TOPO_STATUS_AUTO_REPAIRED: str = "AUTO_REPAIRED"
TOPO_STATUS_INVALID_UNREPAIRABLE: str = "INVALID_UNREPAIRABLE"

COMPLIANCE_COMPLIANT: str = "COMPLIANT"
COMPLIANCE_REVIEW_REQUIRED: str = "REVIEW_REQUIRED"
COMPLIANCE_NON_COMPLIANT: str = "NON_COMPLIANT"

MIN_OVERLAP_AREA_M2: float = 10.0
"""Minimum intersection area in square meters (0.001 ha) to flag a parcel overlap."""

NON_COMPLIANT_RESTRICTED_PCT_THRESHOLD: float = 5.0
"""Minimum restricted percentage of a parcel that triggers NON_COMPLIANT status."""

SEVERITY_RANK: dict[str, int] = {
    "None": 0,
    "Medium": 1,
    "High": 2,
}

# ---------------------------------------------------------------------------
# Phase 3: Corporate Palette & Executive Reporting Constants
# ---------------------------------------------------------------------------
CORPORATE_NAVY: str = "#1B365D"
CORPORATE_SLATE: str = "#0F172A"
CORPORATE_BG: str = "#F8FAFC"
CORPORATE_SURFACE: str = "#FFFFFF"
CORPORATE_BORDER: str = "#CBD5E1"

COMPLIANCE_COLORS: dict[str, str] = {
    COMPLIANCE_COMPLIANT: "#15803D",
    COMPLIANCE_REVIEW_REQUIRED: "#B45309",
    COMPLIANCE_NON_COMPLIANT: "#B91C1C",
}

RESTRICTION_COLORS: dict[str, str] = {
    RESTRICTION_DEFORESTATION_2020: "#DC2626",
    RESTRICTION_PROTECTED_FOREST: "#166534",
    RESTRICTION_WATER_BUFFER: "#1D4ED8",
}


