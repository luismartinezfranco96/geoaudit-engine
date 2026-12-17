"""Interactive Web GIS Executive Dashboard for GeoAudit-Engine.

Runs the end-to-end geospatial compliance pipeline (``SmartGeoIngestor`` ->
``SpatialAuditor`` -> ``GeoReportBuilder``) with Streamlit caching, global
filtering, Folium Web GIS mapping, Plotly corporate-white analytics, on-demand
single-page PDF compliance dossiers, and downloadable Excel / GeoPackage
deliverables.
"""

from __future__ import annotations

import json
import sys
import tempfile
from pathlib import Path
from typing import Any

import folium
import geopandas as gpd
import pandas as pd
import plotly.express as px
import streamlit as st
from streamlit_folium import st_folium

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from src.config import (
    COMPLIANCE_COLORS,
    COMPLIANCE_COMPLIANT,
    COMPLIANCE_NON_COMPLIANT,
    COMPLIANCE_REVIEW_REQUIRED,
    CORPORATE_NAVY,
    CORPORATE_SLATE,
    CRS_METRIC,
    CRS_WGS84,
    GEOPANDAS_ENGINE,
    PARCELS_BATCH_A_PATH,
    PARCELS_BATCH_B_PATH,
    REFERENCE_RESTRICTIONS_PATH,
    RESTRICTION_COLORS,
    TOPO_STATUS_AUTO_REPAIRED,
)
from src.geo_auditor import SpatialAuditor
from src.geo_ingestor import SmartGeoIngestor
from src.geo_report_builder import GeoReportBuilder

st.set_page_config(
    page_title="GeoAudit-Engine",
    page_icon=":material/public:",
    layout="wide",
    initial_sidebar_state="expanded",
)

DEMO_MODE_LABEL = "Use Built-in Antioquia Demo"
UPLOAD_MODE_LABEL = "Upload Custom Files (.kmz / .xlsx)"

PLOTLY_LAYOUT_DEFAULTS: dict[str, Any] = {
    "template": "plotly_white",
    "paper_bgcolor": "rgba(0,0,0,0)",
    "plot_bgcolor": "#FFFFFF",
    "font": {"color": CORPORATE_SLATE, "size": 12},
    "margin": {"l": 20, "r": 20, "t": 44, "b": 20},
}


# ---------------------------------------------------------------------------
# Cached Data & Export Pipelines
# ---------------------------------------------------------------------------
@st.cache_data(show_spinner="Loading Antioquia reference restriction layer...")
def load_reference_restrictions() -> gpd.GeoDataFrame:
    """Load the 5,000-polygon reference environmental restrictions GeoPackage."""
    return gpd.read_file(REFERENCE_RESTRICTIONS_PATH, engine=GEOPANDAS_ENGINE)


@st.cache_data(show_spinner="Running geospatial ingestion & 5,000-polygon spatial audit...")
def run_demo_pipeline() -> dict[str, Any]:
    """Execute the full built-in Antioquia demo pipeline with caching."""
    ingestor = SmartGeoIngestor()
    ingestion_res = ingestor.ingest_batch([PARCELS_BATCH_A_PATH, PARCELS_BATCH_B_PATH])
    restrictions_gdf = load_reference_restrictions()

    auditor = SpatialAuditor(
        valid_gdf=ingestion_res.valid_gdf,
        restrictions_gdf=restrictions_gdf,
    )
    audit_res = auditor.run_audit()

    return {
        "audited_gdf": audit_res.audited_gdf,
        "overlaps_df": audit_res.overlaps_df,
        "intersections_df": audit_res.intersections_df,
        "rejected_df": ingestion_res.rejected_df,
        "metrics": audit_res.metrics,
        "source_summaries": ingestion_res.source_summaries,
    }


@st.cache_data(show_spinner="Ingesting & auditing uploaded field deliverables...")
def run_custom_pipeline(files_payload: tuple[tuple[str, bytes], ...]) -> dict[str, Any]:
    """Ingest user-uploaded KMZ/KML/Excel/CSV files and run the spatial audit."""
    with tempfile.TemporaryDirectory() as tmpdir:
        tmp_paths: list[Path] = []
        for filename, content in files_payload:
            dest = Path(tmpdir) / Path(filename).name
            dest.write_bytes(content)
            tmp_paths.append(dest)

        ingestor = SmartGeoIngestor()
        ingestion_res = ingestor.ingest_batch(tmp_paths)

    restrictions_gdf = load_reference_restrictions()
    auditor = SpatialAuditor(
        valid_gdf=ingestion_res.valid_gdf,
        restrictions_gdf=restrictions_gdf,
    )
    audit_res = auditor.run_audit()

    return {
        "audited_gdf": audit_res.audited_gdf,
        "overlaps_df": audit_res.overlaps_df,
        "intersections_df": audit_res.intersections_df,
        "rejected_df": ingestion_res.rejected_df,
        "metrics": audit_res.metrics,
        "source_summaries": ingestion_res.source_summaries,
    }


def build_excel_download_bytes(pipeline_data: dict[str, Any]) -> bytes:
    """Build the Master Executive Excel workbook on demand in memory."""
    builder = GeoReportBuilder()
    buf = builder.build_excel_report(
        audited_gdf=pipeline_data["audited_gdf"],
        overlaps_df=pipeline_data["overlaps_df"],
        intersections_df=pipeline_data["intersections_df"],
        rejected_df=pipeline_data["rejected_df"],
        metrics=pipeline_data["metrics"],
    )
    return buf.getvalue()


def build_gpkg_download_bytes(audited_gdf: gpd.GeoDataFrame) -> bytes:
    """Serialize the audited GeoDataFrame to a WGS 84 GeoPackage in memory."""
    with tempfile.TemporaryDirectory() as tmpdir:
        out_path = Path(tmpdir) / "audited_parcels.gpkg"
        audited_gdf.to_file(out_path, driver="GPKG", engine=GEOPANDAS_ENGINE)
        return out_path.read_bytes()


def build_parcel_pdf_bytes(
    parcel_id: str,
    pipeline_data: dict[str, Any],
    restrictions_gdf: gpd.GeoDataFrame,
) -> bytes:
    """Generate an on-demand single-page compliance PDF dossier in memory."""
    builder = GeoReportBuilder()
    buf = builder.generate_parcel_pdf(
        parcel_id=parcel_id,
        audited_gdf=pipeline_data["audited_gdf"],
        restrictions_gdf=restrictions_gdf,
        overlaps_df=pipeline_data["overlaps_df"],
        intersections_df=pipeline_data["intersections_df"],
    )
    return buf.getvalue()


def build_web_gis_map(
    filtered_gdf: gpd.GeoDataFrame,
    relevant_restrictions: gpd.GeoDataFrame,
) -> folium.Map:
    """Construct a fast Folium Web GIS map with compliance & restriction layers."""
    if not filtered_gdf.empty:
        centroids = filtered_gdf.to_crs(CRS_METRIC).geometry.centroid.to_crs(CRS_WGS84)
        center_lat = float(centroids.y.mean())
        center_lon = float(centroids.x.mean())
        zoom = 10
    else:
        center_lat, center_lon, zoom = 6.20, -75.40, 10

    fmap = folium.Map(
        location=[center_lat, center_lon],
        zoom_start=zoom,
        tiles=None,
        control_scale=True,
    )
    folium.TileLayer(
        tiles="OpenStreetMap",
        name="OpenStreetMap",
        show=True,
    ).add_to(fmap)
    folium.TileLayer(
        tiles="https://{s}.basemaps.cartocdn.com/light_all/{z}/{x}/{y}{r}.png",
        attr="&copy; OpenStreetMap contributors &copy; CARTO",
        name="CartoDB Positron (Corporate Light)",
        show=False,
    ).add_to(fmap)

    # Layer 1: Relevant intersected environmental restrictions (toggleable)
    if not relevant_restrictions.empty:
        restr_group = folium.FeatureGroup(
            name=f"Intersected Environmental Restrictions ({len(relevant_restrictions)})",
            show=True,
        )
        restr_export = relevant_restrictions[
            ["zone_id", "restriction_type", "severity", "geometry"]
        ].copy()
        restr_geojson = json.loads(restr_export.to_json())

        def _style_restriction(feature: dict[str, Any]) -> dict[str, Any]:
            r_type = str(feature["properties"].get("restriction_type", ""))
            color = RESTRICTION_COLORS.get(r_type, "#475569")
            return {
                "fillColor": color,
                "color": color,
                "weight": 1.3,
                "fillOpacity": 0.35,
            }

        folium.GeoJson(
            data=restr_geojson,
            style_function=_style_restriction,
            tooltip=folium.GeoJsonTooltip(
                fields=["zone_id", "restriction_type", "severity"],
                aliases=["Zone ID:", "Restriction Type:", "Severity:"],
                sticky=False,
            ),
        ).add_to(restr_group)
        restr_group.add_to(fmap)

    # Layer 2: Audited parcels colored by compliance_status
    if not filtered_gdf.empty:
        parcels_group = folium.FeatureGroup(
            name=f"Audited Rural Parcels ({len(filtered_gdf)})",
            show=True,
        )
        map_cols = [
            "parcel_id",
            "owner_name",
            "municipality",
            "crop_type",
            "area_ha_calc",
            "compliance_status",
            "total_restricted_pct",
            "max_severity",
            "has_parcel_overlap",
            "geometry",
        ]
        parcels_export = filtered_gdf[map_cols].copy()
        parcels_export["area_ha_calc"] = parcels_export["area_ha_calc"].round(2)
        parcels_export["total_restricted_pct"] = parcels_export["total_restricted_pct"].round(2)
        parcels_geojson = json.loads(parcels_export.to_json())

        def _style_parcel(feature: dict[str, Any]) -> dict[str, Any]:
            status = str(feature["properties"].get("compliance_status", ""))
            color = COMPLIANCE_COLORS.get(status, CORPORATE_NAVY)
            return {
                "fillColor": color,
                "color": color,
                "weight": 2.0,
                "fillOpacity": 0.42,
            }

        folium.GeoJson(
            data=parcels_geojson,
            style_function=_style_parcel,
            highlight_function=lambda _feat: {"weight": 3.2, "fillOpacity": 0.62},
            tooltip=folium.GeoJsonTooltip(
                fields=[
                    "parcel_id",
                    "owner_name",
                    "municipality",
                    "crop_type",
                    "area_ha_calc",
                    "compliance_status",
                    "total_restricted_pct",
                    "max_severity",
                ],
                aliases=[
                    "Parcel ID:",
                    "Owner:",
                    "Municipality:",
                    "Crop:",
                    "Area (ha):",
                    "Compliance Status:",
                    "Restricted (%):",
                    "Max Severity:",
                ],
                sticky=False,
            ),
        ).add_to(parcels_group)
        parcels_group.add_to(fmap)

        minx, miny, maxx, maxy = filtered_gdf.total_bounds
        fmap.fit_bounds([[float(miny), float(minx)], [float(maxy), float(maxx)]])

    folium.LayerControl(collapsed=False).add_to(fmap)
    return fmap


def _status_badge_markdown(status: str) -> str:
    """Render a native Streamlit colored badge paired with text status."""
    if status == COMPLIANCE_COMPLIANT:
        return ":green-badge[:material/check_circle: COMPLIANT]"
    if status == COMPLIANCE_REVIEW_REQUIRED:
        return ":orange-badge[:material/warning: REVIEW REQUIRED]"
    return ":red-badge[:material/error: NON-COMPLIANT]"


def _reset_sidebar_filters() -> None:
    """Reset all interactive sidebar filter keys to their defaults."""
    st.session_state["filter_municipalities"] = []
    st.session_state["filter_statuses"] = [
        COMPLIANCE_COMPLIANT,
        COMPLIANCE_REVIEW_REQUIRED,
        COMPLIANCE_NON_COMPLIANT,
    ]
    st.session_state["filter_crops"] = []


# ---------------------------------------------------------------------------
# Sidebar: Control Panel, Global Filters & Deliverables
# ---------------------------------------------------------------------------
with st.sidebar:
    st.header("Control panel", anchor=False)
    st.caption("GeoAudit-Engine  |  Open-Source Geospatial QA/QC")

    mode = st.radio(
        "Audit data source",
        options=[DEMO_MODE_LABEL, UPLOAD_MODE_LABEL],
        index=0,
        key="data_source_mode",
    )

    uploaded_files = None
    if mode == UPLOAD_MODE_LABEL:
        uploaded_files = st.file_uploader(
            "Upload field deliverables (.kmz, .kml, .xlsx, .csv)",
            type=["kmz", "kml", "xlsx", "xls", "csv"],
            accept_multiple_files=True,
            key="custom_file_uploader",
        )

# Load active dataset
restrictions_gdf = load_reference_restrictions()

if mode == UPLOAD_MODE_LABEL:
    if not uploaded_files:
        st.title("GeoAudit-Engine", anchor=False)
        st.info(
            "Upload one or more `.kmz`, `.kml`, `.xlsx`, or `.csv` field files in the "
            "sidebar to run the spatial QA/QC and environmental compliance audit.",
            title="Awaiting field deliverables",
            icon=":material/upload_file:",
        )
        st.stop()
    payload = tuple((uf.name, uf.getvalue()) for uf in uploaded_files)
    pipeline_data = run_custom_pipeline(payload)
else:
    pipeline_data = run_demo_pipeline()

audited_gdf: gpd.GeoDataFrame = pipeline_data["audited_gdf"]
overlaps_df: pd.DataFrame = pipeline_data["overlaps_df"]
intersections_df: pd.DataFrame = pipeline_data["intersections_df"]
rejected_df: pd.DataFrame = pipeline_data["rejected_df"]
metrics: dict[str, Any] = pipeline_data["metrics"]

all_municipalities = sorted(audited_gdf["municipality"].dropna().astype(str).unique().tolist())
all_crops = sorted(audited_gdf["crop_type"].dropna().astype(str).unique().tolist())
all_statuses = [COMPLIANCE_COMPLIANT, COMPLIANCE_REVIEW_REQUIRED, COMPLIANCE_NON_COMPLIANT]

with st.sidebar:
    st.divider()
    st.subheader("Global filters", anchor=False)

    selected_municipalities = st.multiselect(
        "Municipality",
        options=all_municipalities,
        default=[],
        placeholder="All municipalities",
        key="filter_municipalities",
    )
    selected_statuses = st.multiselect(
        "Compliance status",
        options=all_statuses,
        default=all_statuses,
        key="filter_statuses",
    )
    selected_crops = st.multiselect(
        "Crop type",
        options=all_crops,
        default=[],
        placeholder="All crop types",
        key="filter_crops",
    )
    st.button(
        "Reset filters",
        icon=":material/restart_alt:",
        on_click=_reset_sidebar_filters,
        width="stretch",
        key="btn_reset_filters",
    )

    st.divider()
    st.subheader("Executive exports", anchor=False)
    st.download_button(
        label="Download Executive Excel Report (.xlsx)",
        data=lambda: build_excel_download_bytes(pipeline_data),
        file_name="geoaudit_executive_report.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        icon=":material/table_view:",
        type="primary",
        width="stretch",
        key="download_excel_report",
    )
    st.download_button(
        label="Download Audited GeoPackage (.gpkg)",
        data=lambda: build_gpkg_download_bytes(audited_gdf),
        file_name="audited_parcels.gpkg",
        mime="application/geopackage+sqlite3",
        icon=":material/layers:",
        width="stretch",
        key="download_gpkg",
    )

# Apply global filters outside cached pipeline for instantaneous responsiveness
filtered_gdf = audited_gdf.copy()
if selected_municipalities:
    filtered_gdf = filtered_gdf[filtered_gdf["municipality"].isin(selected_municipalities)]
if selected_statuses:
    filtered_gdf = filtered_gdf[filtered_gdf["compliance_status"].isin(selected_statuses)]
else:
    filtered_gdf = filtered_gdf.iloc[0:0]
if selected_crops:
    filtered_gdf = filtered_gdf[filtered_gdf["crop_type"].isin(selected_crops)]

active_parcel_ids = set(filtered_gdf["parcel_id"].astype(str).tolist())
filtered_intersections = (
    intersections_df[intersections_df["parcel_id"].isin(active_parcel_ids)]
    if not intersections_df.empty
    else intersections_df
)
filtered_overlaps = (
    overlaps_df[
        overlaps_df["parcel_id_a"].isin(active_parcel_ids)
        | overlaps_df["parcel_id_b"].isin(active_parcel_ids)
    ]
    if not overlaps_df.empty
    else overlaps_df
)

# ---------------------------------------------------------------------------
# Main Page Header & Top KPI Row
# ---------------------------------------------------------------------------
st.title("GeoAudit-Engine — Spatial Compliance Dashboard", anchor=False)
st.caption(
    f"Antioquia, Colombia  |  Showing {len(filtered_gdf):,} of {len(audited_gdf):,} audited parcels  |  "
    f"Quarantined coordinates: {len(rejected_df)}  |  Metric CRS: {CRS_METRIC}  |  Web CRS: {CRS_WGS84}"
)

filtered_area_ha = float(filtered_gdf["area_ha_calc"].sum()) if not filtered_gdf.empty else 0.0
filtered_restricted_ha = (
    float(filtered_gdf["total_restricted_ha"].sum()) if not filtered_gdf.empty else 0.0
)
filtered_restricted_pct = (
    (filtered_restricted_ha / filtered_area_ha * 100.0) if filtered_area_ha > 0.0 else 0.0
)
compliant_cnt = (
    int((filtered_gdf["compliance_status"] == COMPLIANCE_COMPLIANT).sum())
    if not filtered_gdf.empty
    else 0
)
compliance_rate = (compliant_cnt / len(filtered_gdf) * 100.0) if len(filtered_gdf) > 0 else 0.0
repaired_cnt = (
    int((filtered_gdf["_topology_status"] == TOPO_STATUS_AUTO_REPAIRED).sum())
    if not filtered_gdf.empty
    else 0
)
overlay_sec = float(metrics.get("overlay_execution_time_sec", 0.0))

kpi_cols = st.columns(4, gap="medium")
with kpi_cols[0]:
    st.metric(
        label="Total Audited Area (ha)",
        value=f"{filtered_area_ha:,.1f} ha",
        delta=f"{len(filtered_gdf):,} parcels",
        delta_color="off",
        border=True,
        height="stretch",
        help="Sum of exact metric parcel areas calculated in EPSG:32618 (UTM Zone 18N).",
    )
with kpi_cols[1]:
    st.metric(
        label="Compliance Rate",
        value=f"{compliance_rate:.1f}%",
        delta=f"{compliant_cnt:,} COMPLIANT",
        delta_color="off",
        border=True,
        height="stretch",
        help="Share of filtered parcels with 0 restrictions, 0 overlaps, valid topology, and valid raw coordinates.",
    )
with kpi_cols[2]:
    st.metric(
        label="Restricted Area Detected",
        value=f"{filtered_restricted_ha:,.1f} ha",
        delta=f"{filtered_restricted_pct:.2f}% of selection",
        delta_color="off",
        border=True,
        height="stretch",
        help="Union-deduplicated area intersecting environmental restriction layers in EPSG:32618.",
    )
with kpi_cols[3]:
    st.metric(
        label="Spatial Overlay Speed",
        value=f"{overlay_sec:.4f} s",
        delta=f"{repaired_cnt} topologies repaired",
        delta_color="off",
        border=True,
        height="stretch",
        help=f"STRtree spatial index overlay against {metrics.get('total_restrictions_checked', 0):,} environmental restriction polygons.",
    )

# ---------------------------------------------------------------------------
# Main Interactive Tabs
# ---------------------------------------------------------------------------
tab_map, tab_analytics, tab_dossier, tab_tables = st.tabs(
    [
        ":material/map: Interactive Web GIS Map",
        ":material/analytics: Analytics & Compliance Breakdown",
        ":material/picture_as_pdf: Parcel Dossier & On-Demand PDF",
        ":material/fact_check: QA/QC Audit Tables",
    ]
)

# ---------------------------------------------------------------------------
# TAB 1: Interactive Web GIS Map (Folium)
# ---------------------------------------------------------------------------
with tab_map:
    with st.container(border=True):
        st.subheader("Interactive Web GIS compliance map", anchor=False)
        st.caption(
            "Parcels are colored by compliance status (Green = COMPLIANT, Amber = REVIEW_REQUIRED, "
            "Red = NON_COMPLIANT). Only restriction polygons intersecting the filtered parcels are "
            "rendered for smooth browser performance."
        )

        if filtered_gdf.empty:
            st.warning(
                "No parcels match the active sidebar filters. Clear or broaden your filters to display the map.",
                icon=":material/filter_alt_off:",
            )
        else:
            hit_zone_ids = (
                set(filtered_intersections["zone_id"].astype(str).unique().tolist())
                if not filtered_intersections.empty
                else set()
            )
            relevant_restrictions = (
                restrictions_gdf[restrictions_gdf["zone_id"].isin(hit_zone_ids)]
                if hit_zone_ids
                else restrictions_gdf.iloc[0:0]
            )
            web_map = build_web_gis_map(filtered_gdf, relevant_restrictions)
            st_folium(
                web_map,
                use_container_width=True,
                height=560,
                returned_objects=[],
                key="geoaudit_folium_map",
            )
            st.caption(
                f"Displayed layers: {len(filtered_gdf):,} audited parcels and "
                f"{len(relevant_restrictions):,} intersected restriction polygons (out of "
                f"{len(restrictions_gdf):,} indexed in reference_restrictions.gpkg). "
                "Legend: Green = COMPLIANT | Amber = REVIEW_REQUIRED | Red = NON_COMPLIANT | "
                "Dark Green = Protected Forest | Blue = Water Buffer | Crimson = Deforestation Alert 2020."
            )

# ---------------------------------------------------------------------------
# TAB 2: Analytics & Compliance Breakdown (Plotly)
# ---------------------------------------------------------------------------
with tab_analytics:
    if filtered_gdf.empty:
        st.warning(
            "No parcels match the active sidebar filters. Adjust filters to inspect analytics.",
            icon=":material/analytics:",
        )
    else:
        chart_col1, chart_col2 = st.columns(2, gap="medium")

        # Chart 1: Compliance status distribution
        with chart_col1:
            with st.container(border=True):
                status_counts = (
                    filtered_gdf["compliance_status"]
                    .value_counts()
                    .reindex(all_statuses, fill_value=0)
                    .reset_index()
                )
                status_counts.columns = ["compliance_status", "parcel_count"]
                fig_status = px.bar(
                    status_counts,
                    x="compliance_status",
                    y="parcel_count",
                    color="compliance_status",
                    text="parcel_count",
                    color_discrete_map=COMPLIANCE_COLORS,
                    title="Compliance status distribution (parcel count)",
                    labels={
                        "compliance_status": "Compliance Status",
                        "parcel_count": "Parcels",
                    },
                )
                fig_status.update_traces(textposition="outside", cliponaxis=False)
                fig_status.update_layout(
                    **PLOTLY_LAYOUT_DEFAULTS,
                    showlegend=False,
                    yaxis_title="Parcel Count",
                    xaxis_title="",
                )
                st.plotly_chart(
                    fig_status,
                    width="stretch",
                    theme=None,
                    alt="Parcel count breakdown across COMPLIANT, REVIEW_REQUIRED, and NON_COMPLIANT statuses",
                )

        # Chart 2: Restricted hectares by environmental restriction type
        with chart_col2:
            with st.container(border=True):
                if not filtered_intersections.empty:
                    restr_summary = (
                        filtered_intersections.groupby("restriction_type", as_index=False)
                        .agg(
                            intersection_ha=("intersection_area_ha", "sum"),
                            affected_parcels=("parcel_id", "nunique"),
                        )
                        .sort_values("intersection_ha", ascending=False)
                    )
                    fig_restr = px.bar(
                        restr_summary,
                        x="restriction_type",
                        y="intersection_ha",
                        color="restriction_type",
                        text=restr_summary["intersection_ha"].map(lambda v: f"{v:.1f} ha"),
                        color_discrete_map=RESTRICTION_COLORS,
                        hover_data={"affected_parcels": True, "intersection_ha": ":.2f"},
                        title="Restricted area by environmental restriction type (ha)",
                        labels={
                            "restriction_type": "Restriction Type",
                            "intersection_ha": "Intersected Area (ha)",
                            "affected_parcels": "Affected Parcels",
                        },
                    )
                    fig_restr.update_traces(textposition="outside", cliponaxis=False)
                    fig_restr.update_layout(
                        **PLOTLY_LAYOUT_DEFAULTS,
                        showlegend=False,
                        xaxis_title="",
                        yaxis_title="Area (ha)",
                    )
                    st.plotly_chart(
                        fig_restr,
                        width="stretch",
                        theme=None,
                        alt="Intersected hectares by environmental restriction type showing Protected Forest, Deforestation Alert 2020, and Water Buffer",
                    )
                else:
                    st.info(
                        "No environmental restriction intersections exist in the current filtered selection.",
                        icon=":material/verified:",
                    )

        # Chart 3: Compliance & restricted area summary by municipality
        with st.container(border=True):
            muni_status = (
                filtered_gdf.groupby(["municipality", "compliance_status"], as_index=False)
                .agg(parcel_count=("parcel_id", "count"))
            )
            muni_order = (
                filtered_gdf.groupby("municipality")["total_restricted_ha"]
                .sum()
                .sort_values(ascending=False)
                .head(15)
                .index.tolist()
            )
            muni_status_top = muni_status[muni_status["municipality"].isin(muni_order)]

            fig_muni = px.bar(
                muni_status_top,
                x="municipality",
                y="parcel_count",
                color="compliance_status",
                barmode="stack",
                color_discrete_map=COMPLIANCE_COLORS,
                category_orders={
                    "municipality": muni_order,
                    "compliance_status": all_statuses,
                },
                title="Top 15 Antioquia municipalities by restricted area — parcel compliance mix",
                labels={
                    "municipality": "Municipality",
                    "parcel_count": "Parcels",
                    "compliance_status": "Compliance Status",
                },
            )
            fig_muni.update_layout(
                **PLOTLY_LAYOUT_DEFAULTS,
                legend_title_text="Compliance Status",
                xaxis_tickangle=-30,
                xaxis_title="",
                yaxis_title="Parcel Count",
            )
            st.plotly_chart(
                fig_muni,
                width="stretch",
                theme=None,
                alt="Stacked bar chart of parcel compliance counts across top 15 Antioquia municipalities ordered by restricted area",
            )

            # Secondary municipality numeric table
            muni_table = (
                filtered_gdf.groupby("municipality", as_index=False)
                .agg(
                    parcels=("parcel_id", "count"),
                    audited_ha=("area_ha_calc", "sum"),
                    restricted_ha=("total_restricted_ha", "sum"),
                    non_compliant=(
                        "compliance_status",
                        lambda s: int((s == COMPLIANCE_NON_COMPLIANT).sum()),
                    ),
                )
                .sort_values("restricted_ha", ascending=False)
            )
            muni_table["restricted_pct"] = (
                (muni_table["restricted_ha"] / muni_table["audited_ha"].replace(0, pd.NA)) * 100.0
            ).fillna(0.0)
            st.dataframe(
                muni_table,
                hide_index=True,
                column_config={
                    "municipality": st.column_config.TextColumn("Municipality"),
                    "parcels": st.column_config.NumberColumn("Parcels", format="%d"),
                    "audited_ha": st.column_config.NumberColumn("Audited Area (ha)", format="%.2f"),
                    "restricted_ha": st.column_config.NumberColumn("Restricted Area (ha)", format="%.2f"),
                    "restricted_pct": st.column_config.NumberColumn("Restricted (%)", format="%.2f%%"),
                    "non_compliant": st.column_config.NumberColumn("Non-Compliant", format="%d"),
                },
                alt="Municipality-level summary of audited hectares, restricted hectares, and non-compliant parcel counts",
            )

# ---------------------------------------------------------------------------
# TAB 3: Parcel Dossier & On-Demand PDF
# ---------------------------------------------------------------------------
with tab_dossier:
    if filtered_gdf.empty:
        st.warning(
            "No parcels match the active sidebar filters. Select at least one parcel to inspect its dossier.",
            icon=":material/description:",
        )
    else:
        # Order selector so highest-risk NON_COMPLIANT parcels appear first
        ordered_parcels = filtered_gdf.sort_values(
            by=["total_restricted_ha", "parcel_id"], ascending=[False, True]
        )["parcel_id"].astype(str).tolist()

        select_col, btn_col = st.columns([3, 2], vertical_alignment="bottom")
        with select_col:
            selected_parcel_id = st.selectbox(
                "Select parcel ID for technical compliance dossier",
                options=ordered_parcels,
                index=0,
                key="dossier_parcel_selector",
            )
        with btn_col:
            st.download_button(
                label="Generate & Download PDF Dossier",
                data=lambda: build_parcel_pdf_bytes(
                    selected_parcel_id, pipeline_data, restrictions_gdf
                ),
                file_name=f"{selected_parcel_id}_audit_dossier.pdf",
                mime="application/pdf",
                icon=":material/picture_as_pdf:",
                type="primary",
                width="stretch",
                key="download_parcel_pdf",
            )

        prow = filtered_gdf[filtered_gdf["parcel_id"] == selected_parcel_id].iloc[0]
        p_status = str(prow["compliance_status"])

        with st.container(border=True):
            st.markdown(
                f"### Parcel `{selected_parcel_id}`  {_status_badge_markdown(p_status)}"
            )
            st.markdown(f"**Compliance rationale:** {prow['compliance_reasons']}")

            meta_col1, meta_col2 = st.columns(2, gap="medium")
            rep_area = prow.get("area_ha_reported")
            rep_str = (
                f"{float(rep_area):.2f} ha ({float(prow['area_diff_pct']):+.2f}% diff)"
                if rep_area is not None and not pd.isna(rep_area)
                else "N/A (Polygon Source)"
            )
            with meta_col1:
                st.table(
                    {
                        "Owner Name": str(prow.get("owner_name", "N/A")),
                        "Municipality": str(prow.get("municipality", "N/A")),
                        "Crop Type": str(prow.get("crop_type", "N/A")),
                        "Source File": f"{prow.get('_source_file', 'N/A')} ({prow.get('_raw_format', '')})",
                    },
                    border="horizontal",
                    alt=f"Ownership and source metadata for parcel {selected_parcel_id}",
                )
            with meta_col2:
                st.table(
                    {
                        "Calculated Area (UTM 18N)": f"{float(prow['area_ha_calc']):.4f} ha",
                        "Reported Area": rep_str,
                        "Coordinate / Topology Status": (
                            f"{prow.get('_coord_status', 'N/A')} / {prow.get('_topology_status', 'N/A')}"
                        ),
                        "Restricted Footprint": (
                            f"{float(prow['total_restricted_ha']):.4f} ha "
                            f"({float(prow['total_restricted_pct']):.2f}%) — Max Severity: {prow['max_severity']}"
                        ),
                    },
                    border="horizontal",
                    alt=f"Area, QA/QC status, and restriction summary for parcel {selected_parcel_id}",
                )

            fix_notes = str(prow.get("_fix_notes", "") or "").strip()
            if fix_notes:
                st.info(fix_notes, title="Coordinate self-healing audit note", icon=":material/build:")

        # Findings sub-tables for selected parcel
        find_col1, find_col2 = st.columns(2, gap="medium")
        with find_col1:
            with st.container(border=True):
                st.markdown("**Intersected environmental restrictions**")
                parcel_inters = (
                    intersections_df[intersections_df["parcel_id"] == selected_parcel_id]
                    if not intersections_df.empty
                    else pd.DataFrame()
                )
                if not parcel_inters.empty:
                    st.dataframe(
                        parcel_inters[
                            ["zone_id", "restriction_type", "severity", "intersection_area_ha", "pct_of_parcel"]
                        ],
                        hide_index=True,
                        column_config={
                            "zone_id": st.column_config.TextColumn("Zone ID"),
                            "restriction_type": st.column_config.TextColumn("Restriction Type"),
                            "severity": st.column_config.TextColumn("Severity"),
                            "intersection_area_ha": st.column_config.NumberColumn("Area (ha)", format="%.4f"),
                            "pct_of_parcel": st.column_config.NumberColumn("% of Parcel", format="%.2f%%"),
                        },
                        alt=f"Environmental restrictions intersecting parcel {selected_parcel_id}",
                    )
                else:
                    st.success(
                        "No environmental restrictions intersect this parcel.",
                        icon=":material/check_circle:",
                    )

        with find_col2:
            with st.container(border=True):
                st.markdown("**Neighboring parcel overlaps (> 10 m²)**")
                parcel_ovs = (
                    overlaps_df[
                        (overlaps_df["parcel_id_a"] == selected_parcel_id)
                        | (overlaps_df["parcel_id_b"] == selected_parcel_id)
                    ]
                    if not overlaps_df.empty
                    else pd.DataFrame()
                )
                if not parcel_ovs.empty:
                    st.dataframe(
                        parcel_ovs,
                        hide_index=True,
                        column_config={
                            "parcel_id_a": st.column_config.TextColumn("Parcel A"),
                            "parcel_id_b": st.column_config.TextColumn("Parcel B"),
                            "overlap_area_ha": st.column_config.NumberColumn("Overlap (ha)", format="%.4f"),
                            "overlap_pct_a": st.column_config.NumberColumn("% of A", format="%.2f%%"),
                            "overlap_pct_b": st.column_config.NumberColumn("% of B", format="%.2f%%"),
                        },
                        alt=f"Neighboring parcel overlaps involving {selected_parcel_id}",
                    )
                else:
                    st.success(
                        "No inter-parcel topological overlaps detected for this parcel.",
                        icon=":material/check_circle:",
                    )

# ---------------------------------------------------------------------------
# TAB 4: QA/QC Audit Tables
# ---------------------------------------------------------------------------
with tab_tables:
    # 1. Restriction Intersections
    with st.container(border=True):
        st.subheader(
            f"Environmental restriction intersections ({len(filtered_intersections)})",
            anchor=False,
        )
        if not filtered_intersections.empty:
            sev_filter = st.pills(
                "Filter intersections by severity",
                options=["High", "Medium"],
                default=["High", "Medium"],
                selection_mode="multi",
                key="table_severity_filter",
            )
            display_inters = (
                filtered_intersections[filtered_intersections["severity"].isin(sev_filter)]
                if sev_filter
                else filtered_intersections.iloc[0:0]
            )
            st.dataframe(
                display_inters,
                hide_index=True,
                column_config={
                    "parcel_id": st.column_config.TextColumn("Parcel ID"),
                    "zone_id": st.column_config.TextColumn("Zone ID"),
                    "restriction_type": st.column_config.TextColumn("Restriction Type"),
                    "severity": st.column_config.TextColumn("Severity"),
                    "intersection_area_ha": st.column_config.NumberColumn(
                        "Intersection Area (ha)", format="%.4f"
                    ),
                    "pct_of_parcel": st.column_config.NumberColumn("% of Parcel", format="%.2f%%"),
                },
                alt="Detailed parcel-versus-restriction spatial intersections table",
            )
        else:
            st.info("No restriction intersections match the current filters.")

    # 2. Inter-Parcel Overlaps
    with st.container(border=True):
        st.subheader(
            f"Inter-parcel topological overlaps ({len(filtered_overlaps)} pairs)",
            anchor=False,
        )
        if not filtered_overlaps.empty:
            st.dataframe(
                filtered_overlaps,
                hide_index=True,
                column_config={
                    "parcel_id_a": st.column_config.TextColumn("Parcel A"),
                    "parcel_id_b": st.column_config.TextColumn("Parcel B"),
                    "overlap_area_ha": st.column_config.NumberColumn("Overlap Area (ha)", format="%.4f"),
                    "overlap_pct_a": st.column_config.NumberColumn("% of Parcel A", format="%.2f%%"),
                    "overlap_pct_b": st.column_config.NumberColumn("% of Parcel B", format="%.2f%%"),
                },
                alt="Pairwise inter-parcel topological overlaps exceeding 10 square meters",
            )
        else:
            st.info("No inter-parcel overlaps match the current filters.")

    # 3. Coordinate Quarantine
    with st.container(border=True):
        st.subheader(
            f"Coordinate quarantine — unrecoverable records ({len(rejected_df)})",
            anchor=False,
        )
        if not rejected_df.empty:
            quarantine_cols = [
                c
                for c in (
                    "parcel_id",
                    "owner_name",
                    "municipality",
                    "crop_type",
                    "latitude",
                    "longitude",
                    "area_ha_reported",
                    "_source_file",
                    "_coord_status",
                    "_fix_notes",
                )
                if c in rejected_df.columns
            ]
            # Cast raw coordinate columns to str so Arrow serializes mixed int/str cells cleanly
            display_rejected = rejected_df[quarantine_cols].copy()
            for col in ("latitude", "longitude"):
                if col in display_rejected.columns:
                    display_rejected[col] = display_rejected[col].astype(str)

            st.dataframe(
                display_rejected,
                hide_index=True,
                column_config={
                    "parcel_id": st.column_config.TextColumn("Parcel ID"),
                    "owner_name": st.column_config.TextColumn("Owner"),
                    "municipality": st.column_config.TextColumn("Municipality"),
                    "crop_type": st.column_config.TextColumn("Crop"),
                    "latitude": st.column_config.TextColumn("Raw Latitude"),
                    "longitude": st.column_config.TextColumn("Raw Longitude"),
                    "area_ha_reported": st.column_config.NumberColumn("Reported (ha)", format="%.2f"),
                    "_source_file": st.column_config.TextColumn("Source File"),
                    "_coord_status": st.column_config.TextColumn("Status"),
                    "_fix_notes": st.column_config.TextColumn("Rejection Reason"),
                },
                alt="Quarantined field records rejected due to unrecoverable coordinates",
            )
        else:
            st.success(
                "Zero unrecoverable records in quarantine.",
                icon=":material/check_circle:",
            )
