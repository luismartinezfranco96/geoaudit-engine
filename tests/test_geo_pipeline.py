"""End-to-end pytest unit test suite for GeoAudit-Engine core geospatial modules.

Validates:
- ``SmartGeoIngestor`` native XML KMZ parsing and heuristic Excel coordinate
  auto-healing / quarantine logic.
- ``SpatialAuditor`` topological bow-tie repair, inter-parcel overlap detection,
  high-speed 5,000-polygon restriction overlay, and compliance classification.
- ``GeoReportBuilder`` single-page PDF dossier generation and 4-tab Master Excel
  workbook creation with relative hyperlinks.
"""

from __future__ import annotations

import io
import sys
from pathlib import Path

import geopandas as gpd
import openpyxl
import pytest

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from src import AuditResult, GeoReportBuilder, IngestionResult, SmartGeoIngestor, SpatialAuditor
from src.config import (
    COMPLIANCE_COMPLIANT,
    COMPLIANCE_NON_COMPLIANT,
    COMPLIANCE_REVIEW_REQUIRED,
    COORD_STATUS_AUTO_FIXED,
    COORD_STATUS_UNRECOVERABLE,
    COORD_STATUS_VALID_RAW,
    CRS_WGS84,
    GEOPANDAS_ENGINE,
    PARCELS_BATCH_A_PATH,
    PARCELS_BATCH_B_PATH,
    REFERENCE_RESTRICTIONS_PATH,
    TOPO_STATUS_AUTO_REPAIRED,
    TOPO_STATUS_INVALID_UNREPAIRABLE,
    TOPO_STATUS_VALID,
    VALID_RESTRICTION_TYPES,
)


@pytest.fixture(scope="module")
def restrictions_gdf() -> gpd.GeoDataFrame:
    """Load the 5,000-polygon Antioquia reference environmental restrictions layer."""
    return gpd.read_file(REFERENCE_RESTRICTIONS_PATH, engine=GEOPANDAS_ENGINE)


@pytest.fixture(scope="module")
def ingestion_result() -> IngestionResult:
    """Run consolidated SmartGeoIngestor ingestion on Batch A (KMZ) and Batch B (Excel)."""
    ingestor = SmartGeoIngestor()
    return ingestor.ingest_batch([PARCELS_BATCH_A_PATH, PARCELS_BATCH_B_PATH])


@pytest.fixture(scope="module")
def audit_result(
    ingestion_result: IngestionResult,
    restrictions_gdf: gpd.GeoDataFrame,
) -> AuditResult:
    """Run full four-stage SpatialAuditor pipeline on the ingested parcel portfolio."""
    auditor = SpatialAuditor(
        valid_gdf=ingestion_result.valid_gdf,
        restrictions_gdf=restrictions_gdf,
    )
    return auditor.run_audit()


def test_kmz_native_xml_ingestion() -> None:
    """SmartGeoIngestor extracts 120 KMZ polygons via native XML while preserving 8 bow-ties."""
    ingestor = SmartGeoIngestor()
    kmz_res = ingestor.ingest_kmz(PARCELS_BATCH_A_PATH)

    assert len(kmz_res.valid_gdf) == 120
    assert kmz_res.rejected_df.empty
    assert kmz_res.valid_gdf.crs is not None
    assert kmz_res.valid_gdf.crs.to_string() == CRS_WGS84
    assert (kmz_res.valid_gdf["_raw_format"] == "KMZ").all()
    assert (kmz_res.valid_gdf["_coord_status"] == COORD_STATUS_VALID_RAW).all()
    assert kmz_res.valid_gdf["parcel_id"].nunique() == 120
    # Intentional bow-tie topological defects must survive ingestion for Phase 2 QA/QC
    assert int((~kmz_res.valid_gdf.geometry.is_valid).sum()) == 8


def test_excel_coordinate_auto_fixer_and_quarantine(
    ingestion_result: IngestionResult,
) -> None:
    """SmartGeoIngestor repairs 20 broken Excel coordinates and quarantines 4 unrecoverable rows."""
    ingestor = SmartGeoIngestor()
    xlsx_res = ingestor.ingest_tabular(PARCELS_BATCH_B_PATH)

    stats = xlsx_res.source_summaries[PARCELS_BATCH_B_PATH.name]
    assert stats["total_read"] == 80
    assert stats["valid_raw"] == 56
    assert stats["auto_fixed"] == 20
    assert stats["unrecoverable"] == 4
    assert len(xlsx_res.valid_gdf) == 76
    assert len(xlsx_res.rejected_df) == 4
    assert (xlsx_res.rejected_df["_coord_status"] == COORD_STATUS_UNRECOVERABLE).all()

    # Verify all four distinct coordinate self-healing rules triggered (5 rows each)
    fix_categories = (
        xlsx_res.valid_gdf.loc[
            xlsx_res.valid_gdf["_coord_status"] == COORD_STATUS_AUTO_FIXED,
            "_fix_notes",
        ]
        .str.split(" [", regex=False)
        .str[0]
        .value_counts()
        .to_dict()
    )
    assert fix_categories == {
        "Parsed DMS coordinate": 5,
        "Normalized decimal comma": 5,
        "Added missing negative sign to longitude": 5,
        "Swapped inverted latitude/longitude": 5,
    }

    # Verify consolidated batch output
    assert len(ingestion_result.valid_gdf) == 196
    assert len(ingestion_result.rejected_df) == 4
    assert ingestion_result.valid_gdf.crs.to_string() == CRS_WGS84


def test_topology_repair_and_geometry_validity(audit_result: AuditResult) -> None:
    """SpatialAuditor repairs all 8 bow-ties and produces 100% valid WGS 84 geometries."""
    gdf = audit_result.audited_gdf
    topo_counts = audit_result.metrics["topology_counts"]

    assert len(gdf) == 196
    assert gdf.crs is not None
    assert gdf.crs.to_string() == CRS_WGS84
    assert topo_counts[TOPO_STATUS_VALID] == 188
    assert topo_counts[TOPO_STATUS_AUTO_REPAIRED] == 8
    assert topo_counts[TOPO_STATUS_INVALID_UNREPAIRABLE] == 0
    assert bool(gdf.geometry.is_valid.all()) is True

    # Excel circular metric buffers should match reported areas within < 0.5%
    excel_diffs = gdf["area_diff_pct"].dropna()
    assert len(excel_diffs) == 76
    assert float(excel_diffs.abs().max()) < 0.5


def test_inter_parcel_overlap_detection(audit_result: AuditResult) -> None:
    """SpatialAuditor detects exactly 10 overlapping parcel pairs (> 10 m² / 0.001 ha)."""
    overlaps = audit_result.overlaps_df
    gdf = audit_result.audited_gdf

    assert len(overlaps) == 10
    assert int(gdf["has_parcel_overlap"].sum()) == 20
    assert list(overlaps.columns) == [
        "parcel_id_a",
        "parcel_id_b",
        "overlap_area_ha",
        "overlap_pct_a",
        "overlap_pct_b",
    ]
    assert bool((overlaps["parcel_id_a"] < overlaps["parcel_id_b"]).all()) is True
    assert bool((overlaps["overlap_area_ha"] > 0.001).all()) is True
    assert bool(((overlaps["overlap_pct_a"] > 0) & (overlaps["overlap_pct_a"] <= 100)).all()) is True
    assert bool(((overlaps["overlap_pct_b"] > 0) & (overlaps["overlap_pct_b"] <= 100)).all()) is True


def test_restriction_overlay_and_compliance_classification(
    audit_result: AuditResult,
    restrictions_gdf: gpd.GeoDataFrame,
) -> None:
    """SpatialAuditor overlays 5,000 restrictions accurately and classifies compliance statuses."""
    gdf = audit_result.audited_gdf
    inters = audit_result.intersections_df
    metrics = audit_result.metrics

    assert len(restrictions_gdf) == 5_000
    assert metrics["parcels_with_restrictions_count"] == 53
    assert len(inters) == 65
    assert set(inters["restriction_type"].unique()) == set(VALID_RESTRICTION_TYPES)
    assert bool((gdf["total_restricted_pct"] <= 100.0).all()) is True

    # Verify exact compliance classification distribution
    assert metrics["compliance_distribution"] == {
        COMPLIANCE_COMPLIANT: 102,
        COMPLIANCE_REVIEW_REQUIRED: 42,
        COMPLIANCE_NON_COMPLIANT: 52,
    }

    # Verify business rules hold strictly for every audited parcel
    for _, row in gdf.iterrows():
        if row["max_severity"] == "High" or row["total_restricted_pct"] >= 5.0:
            assert row["compliance_status"] == COMPLIANCE_NON_COMPLIANT
        elif (
            row["restriction_count"] > 0
            or bool(row["has_parcel_overlap"])
            or row["_topology_status"] == TOPO_STATUS_AUTO_REPAIRED
            or row["_coord_status"] == COORD_STATUS_AUTO_FIXED
        ):
            assert row["compliance_status"] == COMPLIANCE_REVIEW_REQUIRED
        else:
            assert row["compliance_status"] == COMPLIANCE_COMPLIANT


def test_generate_parcel_pdf_returns_valid_pdf_bytes(
    audit_result: AuditResult,
    restrictions_gdf: gpd.GeoDataFrame,
) -> None:
    """GeoReportBuilder generates a non-empty in-memory PDF with valid %PDF header."""
    builder = GeoReportBuilder()
    top_non_compliant_id = str(
        audit_result.audited_gdf.sort_values("total_restricted_ha", ascending=False)["parcel_id"].iloc[0]
    )

    pdf_buf = builder.generate_parcel_pdf(
        parcel_id=top_non_compliant_id,
        audited_gdf=audit_result.audited_gdf,
        restrictions_gdf=restrictions_gdf,
        overlaps_df=audit_result.overlaps_df,
        intersections_df=audit_result.intersections_df,
    )

    assert isinstance(pdf_buf, io.BytesIO)
    pdf_bytes = pdf_buf.getvalue()
    assert len(pdf_bytes) > 10_000
    assert pdf_bytes.startswith(b"%PDF-")
    assert b"%%EOF" in pdf_bytes[-1024:]


def test_build_excel_report_has_four_tabs_and_hyperlinks(
    ingestion_result: IngestionResult,
    audit_result: AuditResult,
) -> None:
    """GeoReportBuilder produces an in-memory Excel workbook with all 4 expected sheets."""
    builder = GeoReportBuilder()
    sample_pid = str(audit_result.audited_gdf["parcel_id"].iloc[0])
    sample_links = {sample_pid: f"pdf_reports/{sample_pid}_audit_dossier.pdf"}

    excel_buf = builder.build_excel_report(
        audited_gdf=audit_result.audited_gdf,
        overlaps_df=audit_result.overlaps_df,
        intersections_df=audit_result.intersections_df,
        rejected_df=ingestion_result.rejected_df,
        metrics=audit_result.metrics,
        pdf_links=sample_links,
    )

    assert isinstance(excel_buf, io.BytesIO)
    assert len(excel_buf.getvalue()) > 10_000

    wb = openpyxl.load_workbook(excel_buf)
    assert wb.sheetnames == [
        "Executive_Summary",
        "Audited_Parcels",
        "Restriction_Intersections",
        "Overlaps_and_Quarantine",
    ]
    assert wb["Audited_Parcels"].max_row == 197  # 1 header + 196 parcels
    assert wb["Restriction_Intersections"].max_row == 66  # 1 header + 65 intersections

    # Verify clickable relative PDF hyperlink exists for sample_pid
    ws_p = wb["Audited_Parcels"]
    headers = [ws_p.cell(1, c).value for c in range(1, ws_p.max_column + 1)]
    pdf_col = headers.index("PDF_Dossier") + 1
    found_targets = [
        ws_p.cell(r, pdf_col).hyperlink.target
        for r in range(2, ws_p.max_row + 1)
        if ws_p.cell(r, pdf_col).hyperlink is not None
    ]
    assert found_targets == [f"pdf_reports/{sample_pid}_audit_dossier.pdf"]
