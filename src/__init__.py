"""GeoAudit-Engine core geospatial ingestion, auditing, and reporting package."""

from src.geo_auditor import AuditResult, SpatialAuditor
from src.geo_ingestor import IngestionResult, SmartGeoIngestor
from src.geo_report_builder import GeoReportBuilder

__version__ = "0.3.0"

__all__ = [
    "AuditResult",
    "GeoReportBuilder",
    "IngestionResult",
    "SmartGeoIngestor",
    "SpatialAuditor",
    "__version__",
]
