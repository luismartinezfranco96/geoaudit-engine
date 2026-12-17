"""Executive PDF dossier and Master Excel report builder for GeoAudit-Engine.

Provides ``GeoReportBuilder``, a 100% pure-Python reporting module powered by
``matplotlib`` (non-interactive ``Agg`` backend), ``reportlab``, and
``openpyxl``—requiring zero OS-level binaries for seamless compatibility on
Windows and Streamlit Community Cloud:

- **Individual Parcel Compliance Dossiers (PDF):** Single-page US Letter
  technical sheets combining a corporate Navy header with status badge, a
  high-resolution cartographic map (parcel, environmental restrictions,
  neighbor overlaps, coordinate grid, north arrow, scale bar, legend),
  structured parcel attributes, and detailed audit findings.
- **Master Executive Excel Workbook (``.xlsx``):** Four formatted tabs
  (``Executive_Summary``, ``Audited_Parcels`` with clickable relative PDF
  hyperlinks, ``Restriction_Intersections``, and ``Overlaps_and_Quarantine``)
  with corporate Navy headers, frozen panes, auto-filters, auto-fitted column
  widths, and status conditional formatting.
"""

from __future__ import annotations

import io
import math
import sys
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import matplotlib

matplotlib.use("Agg")  # Non-interactive backend safe for headless servers & Streamlit

import geopandas as gpd
import matplotlib.patches as mpatches
import matplotlib.pyplot as plt
import openpyxl
import pandas as pd
from matplotlib.ticker import FuncFormatter
from PIL import Image as PILImage
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import inch
from reportlab.platypus import (
    HRFlowable,
    Image,
    Paragraph,
    SimpleDocTemplate,
    Spacer,
    Table,
    TableStyle,
)

if __package__ is None or __package__ == "":
    sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

from src.config import (
    COMPLIANCE_COLORS,
    COMPLIANCE_COMPLIANT,
    COMPLIANCE_NON_COMPLIANT,
    COMPLIANCE_REVIEW_REQUIRED,
    CORPORATE_BORDER,
    CORPORATE_NAVY,
    CORPORATE_SLATE,
    CRS_METRIC,
    CRS_WGS84,
    EXECUTIVE_EXCEL_REPORT_PATH,
    GEOPANDAS_ENGINE,
    PARCELS_BATCH_A_PATH,
    PARCELS_BATCH_B_PATH,
    PDF_REPORTS_DIR,
    PROCESSED_DATA_DIR,
    REFERENCE_RESTRICTIONS_PATH,
    RESTRICTION_COLORS,
    RESTRICTION_DEFORESTATION_2020,
    RESTRICTION_PROTECTED_FOREST,
    RESTRICTION_WATER_BUFFER,
)

# Corporate palette constants for openpyxl (hex without leading '#')
_XL_NAVY = "1B365D"
_XL_SUBHEADER = "E2E8F0"
_XL_ZEBRA = "F8FAFC"
_XL_WHITE = "FFFFFF"
_XL_BORDER = "CBD5E1"
_XL_TEXT_DARK = "0F172A"
_XL_TEXT_MUTED = "475569"
_XL_LINK_BLUE = "1D4ED8"

_XL_GREEN_BG = "DCFCE7"
_XL_GREEN_FG = "166534"
_XL_AMBER_BG = "FEF3C7"
_XL_AMBER_FG = "92400E"
_XL_RED_BG = "FEE2E2"
_XL_RED_FG = "991B1B"


def _nice_scale_length_m(span_m: float) -> float:
    """Choose a clean round metric scale-bar length (~20% of map width)."""
    target = max(span_m * 0.22, 25.0)
    candidates = [25, 50, 100, 200, 250, 500, 1000, 2000, 5000]
    best = candidates[0]
    for c in candidates:
        if c <= target * 1.25:
            best = c
    return float(best)


def _format_lat(value: float, _pos: Any = None) -> str:
    """Format latitude ticks as decimal degrees with N/S suffix."""
    hemi = "N" if value >= 0 else "S"
    return f"{abs(value):.3f}°{hemi}"


def _format_lon(value: float, _pos: Any = None) -> str:
    """Format longitude ticks as decimal degrees with E/W suffix."""
    hemi = "E" if value >= 0 else "W"
    return f"{abs(value):.3f}°{hemi}"


def _xml_escape(text: Any) -> str:
    """Escape XML special characters for ReportLab Paragraph markup."""
    s = "" if text is None or (isinstance(text, float) and math.isnan(text)) else str(text)
    return (
        s.replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
    )


class GeoReportBuilder:
    """Executive geospatial report builder producing PDF dossiers and Excel workbooks.

    Attributes:
        output_dir: Root directory for processed report artifacts.
        pdf_dir: Directory where individual parcel PDF dossiers are persisted.
    """

    def __init__(
        self,
        output_dir: Path = PROCESSED_DATA_DIR,
        pdf_dir: Path = PDF_REPORTS_DIR,
    ) -> None:
        """Initialize report builder paths.

        Args:
            output_dir: Directory for Excel and processed outputs.
            pdf_dir: Subdirectory for generated PDF parcel dossiers.
        """
        self.output_dir = Path(output_dir)
        self.pdf_dir = Path(pdf_dir)

    def _render_parcel_map_png(
        self,
        parcel_row: pd.Series,
        audited_gdf: gpd.GeoDataFrame,
        restrictions_gdf: gpd.GeoDataFrame,
        neighbor_ids: list[str],
    ) -> io.BytesIO:
        """Render a high-resolution cartographic map for a single audited parcel.

        Plots the target parcel, nearby/intersected environmental restrictions,
        overlapping neighbor parcels (if any), coordinate grid, north arrow,
        approximate metric scale bar, and a clean external legend.

        Args:
            parcel_row: Single row from ``audited_gdf`` (in ``EPSG:4326``).
            audited_gdf: Full audited parcel GeoDataFrame (in ``EPSG:4326``).
            restrictions_gdf: Reference environmental restrictions GeoDataFrame.
            neighbor_ids: List of overlapping neighbor ``parcel_id`` strings.

        Returns:
            ``io.BytesIO`` containing the rendered PNG image bytes.
        """
        geom = parcel_row.geometry
        status = str(parcel_row.get("compliance_status", COMPLIANCE_COMPLIANT))
        parcel_id = str(parcel_row["parcel_id"])

        neighbors_gdf = (
            audited_gdf[audited_gdf["parcel_id"].isin(neighbor_ids)]
            if neighbor_ids
            else audited_gdf.iloc[0:0]
        )

        # Compute framing bounds including target parcel + overlapping neighbors
        frame_geoms = [geom, *list(neighbors_gdf.geometry)]
        minx = min(g.bounds[0] for g in frame_geoms)
        miny = min(g.bounds[1] for g in frame_geoms)
        maxx = max(g.bounds[2] for g in frame_geoms)
        maxy = max(g.bounds[3] for g in frame_geoms)

        span_x = max(maxx - minx, 0.0025)
        span_y = max(maxy - miny, 0.0025)
        pad_x = max(span_x * 0.55, 0.0022)
        pad_y = max(span_y * 0.55, 0.0022)

        view_minx, view_maxx = minx - pad_x, maxx + pad_x
        view_miny, view_maxy = miny - pad_y, maxy + pad_y
        center_lat = (view_miny + view_maxy) / 2.0

        # Ensure CRS is WGS84 for consistent geographic grid display
        restr_wgs = (
            restrictions_gdf.to_crs(CRS_WGS84)
            if restrictions_gdf.crs is not None and restrictions_gdf.crs.to_string() != CRS_WGS84
            else restrictions_gdf
        )
        nearby_restr = restr_wgs.cx[view_minx:view_maxx, view_miny:view_maxy]

        fig, ax = plt.subplots(figsize=(7.5, 3.55), dpi=180)
        try:
            fig.patch.set_facecolor("#FFFFFF")
            ax.set_facecolor("#F8FAFC")

            legend_handles: list[mpatches.Patch] = []

            # 1. Plot nearby / intersected environmental restriction layers
            restr_style = [
                (RESTRICTION_PROTECTED_FOREST, "Protected Forest", RESTRICTION_COLORS[RESTRICTION_PROTECTED_FOREST], None),
                (RESTRICTION_WATER_BUFFER, "Water Buffer", RESTRICTION_COLORS[RESTRICTION_WATER_BUFFER], None),
                (RESTRICTION_DEFORESTATION_2020, "Deforestation Alert 2020", RESTRICTION_COLORS[RESTRICTION_DEFORESTATION_2020], "///"),
            ]
            for r_type, r_label, r_color, hatch in restr_style:
                subset = nearby_restr[nearby_restr["restriction_type"] == r_type]
                if not subset.empty:
                    subset.plot(
                        ax=ax,
                        facecolor=r_color,
                        edgecolor=r_color,
                        alpha=0.34,
                        linewidth=1.1,
                        hatch=hatch,
                        zorder=2,
                    )
                    legend_handles.append(
                        mpatches.Patch(
                            facecolor=r_color,
                            edgecolor=r_color,
                            alpha=0.45,
                            hatch=hatch,
                            label=r_label,
                        )
                    )

            # 2. Plot overlapping neighbor parcels if present
            if not neighbors_gdf.empty:
                neighbors_gdf.plot(
                    ax=ax,
                    facecolor="#7C3AED",
                    edgecolor="#5B21B6",
                    alpha=0.22,
                    linewidth=1.4,
                    linestyle="--",
                    zorder=3,
                )
                for _, nrow in neighbors_gdf.iterrows():
                    nc = nrow.geometry.centroid
                    ax.annotate(
                        str(nrow["parcel_id"]),
                        xy=(nc.x, nc.y),
                        fontsize=6.5,
                        fontweight="bold",
                        color="#4C1D95",
                        ha="center",
                        va="center",
                        bbox=dict(
                            boxstyle="round,pad=0.18",
                            facecolor="#FFFFFF",
                            edgecolor="#7C3AED",
                            alpha=0.85,
                            linewidth=0.6,
                        ),
                        zorder=6,
                    )
                legend_handles.append(
                    mpatches.Patch(
                        facecolor="#7C3AED",
                        edgecolor="#5B21B6",
                        alpha=0.30,
                        linestyle="--",
                        label="Overlapping Neighbor",
                    )
                )

            # 3. Plot audited parcel on top with bold outline and subtle status tint
            status_color = COMPLIANCE_COLORS.get(status, CORPORATE_NAVY)
            gpd.GeoSeries([geom], crs=CRS_WGS84).plot(
                ax=ax,
                facecolor=status_color,
                edgecolor=CORPORATE_NAVY,
                alpha=0.25,
                linewidth=0.0,
                zorder=4,
            )
            gpd.GeoSeries([geom], crs=CRS_WGS84).boundary.plot(
                ax=ax,
                color=CORPORATE_NAVY,
                linewidth=2.2,
                zorder=5,
            )

            pc = geom.centroid
            ax.scatter(
                [pc.x],
                [pc.y],
                s=22,
                color=CORPORATE_NAVY,
                edgecolors="#FFFFFF",
                linewidths=0.8,
                zorder=6,
            )
            legend_handles.insert(
                0,
                mpatches.Patch(
                    facecolor=status_color,
                    edgecolor=CORPORATE_NAVY,
                    linewidth=1.8,
                    alpha=0.45,
                    label=f"Audited Parcel ({parcel_id})",
                ),
            )

            # Apply geographic framing & equirectangular latitude aspect correction
            # Adjust bounding box to match axes box cleanly without matplotlib aspect warnings
            aspect = 1.0 / max(math.cos(math.radians(center_lat)), 0.1)
            ax.set_aspect(aspect, adjustable="box")
            ax.set_xlim(view_minx, view_maxx)
            ax.set_ylim(view_miny, view_maxy)

            # Coordinate grid and clean WGS 84 labels
            ax.grid(True, linestyle=":", linewidth=0.6, color="#94A3B8", alpha=0.85, zorder=1)
            ax.xaxis.set_major_locator(plt.MaxNLocator(4))
            ax.yaxis.set_major_locator(plt.MaxNLocator(4))
            ax.xaxis.set_major_formatter(FuncFormatter(_format_lon))
            ax.yaxis.set_major_formatter(FuncFormatter(_format_lat))
            ax.set_xlabel("Longitude (WGS 84)", fontsize=7.5, color="#334155", labelpad=3)
            ax.set_ylabel("Latitude (WGS 84)", fontsize=7.5, color="#334155", labelpad=3)
            ax.tick_params(axis="both", labelsize=7.0, colors="#334155")

            for spine in ax.spines.values():
                spine.set_edgecolor(CORPORATE_BORDER)
                spine.set_linewidth(0.9)

            ax.set_title(
                f"Spatial Context Map — {parcel_id} ({parcel_row.get('municipality', 'Antioquia')}, WGS 84)",
                fontsize=8.5,
                fontweight="bold",
                color=CORPORATE_NAVY,
                pad=6,
                loc="left",
            )

            # Draw approximate metric scale bar in lower-left corner
            cur_minx, cur_maxx = ax.get_xlim()
            cur_miny, cur_maxy = ax.get_ylim()
            meters_per_deg_lon = 111_320.0 * math.cos(math.radians(center_lat))
            width_m = (cur_maxx - cur_minx) * meters_per_deg_lon
            bar_m = _nice_scale_length_m(width_m)
            bar_deg = bar_m / meters_per_deg_lon

            x0 = cur_minx + (cur_maxx - cur_minx) * 0.04
            y0 = cur_miny + (cur_maxy - cur_miny) * 0.07
            bar_label = f"{int(bar_m)} m" if bar_m < 1000 else f"{bar_m / 1000:.1f} km"

            ax.plot(
                [x0, x0 + bar_deg],
                [y0, y0],
                color=CORPORATE_SLATE,
                linewidth=2.8,
                solid_capstyle="butt",
                zorder=8,
            )
            ax.plot(
                [x0, x0],
                [y0 - (cur_maxy - cur_miny) * 0.012, y0 + (cur_maxy - cur_miny) * 0.012],
                color=CORPORATE_SLATE,
                linewidth=1.5,
                zorder=8,
            )
            ax.plot(
                [x0 + bar_deg, x0 + bar_deg],
                [y0 - (cur_maxy - cur_miny) * 0.012, y0 + (cur_maxy - cur_miny) * 0.012],
                color=CORPORATE_SLATE,
                linewidth=1.5,
                zorder=8,
            )
            ax.text(
                x0 + bar_deg / 2.0,
                y0 + (cur_maxy - cur_miny) * 0.026,
                bar_label,
                ha="center",
                va="bottom",
                fontsize=7.0,
                fontweight="bold",
                color=CORPORATE_SLATE,
                bbox=dict(
                    boxstyle="round,pad=0.18",
                    facecolor="#FFFFFF",
                    edgecolor="#CBD5E1",
                    alpha=0.92,
                    linewidth=0.6,
                ),
                zorder=9,
            )

            # North arrow in upper-right corner
            ax.annotate(
                "N",
                xy=(0.955, 0.94),
                xytext=(0.955, 0.78),
                xycoords="axes fraction",
                textcoords="axes fraction",
                ha="center",
                va="center",
                fontsize=8.0,
                fontweight="bold",
                color=CORPORATE_NAVY,
                arrowprops=dict(
                    arrowstyle="-|>",
                    color=CORPORATE_NAVY,
                    linewidth=1.5,
                    mutation_scale=11,
                ),
                bbox=dict(
                    boxstyle="circle,pad=0.18",
                    facecolor="#FFFFFF",
                    edgecolor=CORPORATE_BORDER,
                    alpha=0.9,
                    linewidth=0.6,
                ),
                zorder=9,
            )

            # External legend on the right so map features are never occluded
            ax.legend(
                handles=legend_handles,
                loc="upper left",
                bbox_to_anchor=(1.02, 1.0),
                frameon=True,
                facecolor="#FFFFFF",
                edgecolor=CORPORATE_BORDER,
                fontsize=7.0,
                title="Map Legend",
                title_fontsize=7.5,
            )

            fig.tight_layout()
            img_buf = io.BytesIO()
            fig.savefig(img_buf, format="png", dpi=180, bbox_inches="tight")
            img_buf.seek(0)
            return img_buf
        finally:
            plt.close(fig)

    def generate_parcel_pdf(
        self,
        parcel_id: str,
        audited_gdf: gpd.GeoDataFrame,
        restrictions_gdf: gpd.GeoDataFrame,
        overlaps_df: pd.DataFrame,
        intersections_df: pd.DataFrame,
        save_path: Path | str | None = None,
        save_to_disk: bool = False,
    ) -> io.BytesIO:
        """Generate a single-page executive compliance PDF dossier for a parcel.

        Args:
            parcel_id: Target parcel identifier present in ``audited_gdf``.
            audited_gdf: Audited parcel GeoDataFrame in ``EPSG:4326``.
            restrictions_gdf: Reference environmental restriction GeoDataFrame.
            overlaps_df: Pairwise parcel overlaps DataFrame from Stage 2.
            intersections_df: Detailed parcel-restriction intersections DataFrame.
            save_path: Optional explicit filesystem destination for the PDF.
            save_to_disk: If True and ``save_path`` is omitted, writes to
                ``self.pdf_dir / f"{parcel_id}_audit_dossier.pdf"``.

        Returns:
            ``io.BytesIO`` containing the complete PDF document bytes.
        """
        matches = audited_gdf[audited_gdf["parcel_id"] == parcel_id]
        if matches.empty:
            raise KeyError(f"Parcel ID '{parcel_id}' not found in audited_gdf.")

        row = matches.iloc[0]
        status = str(row["compliance_status"])
        status_hex = COMPLIANCE_COLORS.get(status, CORPORATE_NAVY)

        # Gather parcel-specific intersections and overlaps
        p_inters = (
            intersections_df[intersections_df["parcel_id"] == parcel_id]
            .sort_values(by="intersection_area_ha", ascending=False)
            if not intersections_df.empty
            else pd.DataFrame()
        )
        p_overlaps = (
            overlaps_df[
                (overlaps_df["parcel_id_a"] == parcel_id)
                | (overlaps_df["parcel_id_b"] == parcel_id)
            ]
            if not overlaps_df.empty
            else pd.DataFrame()
        )

        neighbor_ids: list[str] = []
        for _, ov in p_overlaps.iterrows():
            other = (
                str(ov["parcel_id_b"])
                if str(ov["parcel_id_a"]) == parcel_id
                else str(ov["parcel_id_a"])
            )
            if other not in neighbor_ids:
                neighbor_ids.append(other)

        map_png = self._render_parcel_map_png(
            parcel_row=row,
            audited_gdf=audited_gdf,
            restrictions_gdf=restrictions_gdf,
            neighbor_ids=neighbor_ids,
        )

        # Build 1-page Letter PDF using ReportLab Platypus
        pdf_buf = io.BytesIO()
        doc = SimpleDocTemplate(
            pdf_buf,
            pagesize=letter,
            leftMargin=0.45 * inch,
            rightMargin=0.45 * inch,
            topMargin=0.40 * inch,
            bottomMargin=0.38 * inch,
            title=f"GeoAudit-Engine Compliance Dossier - {parcel_id}",
            author="GeoAudit-Engine",
        )
        usable_w = letter[0] - doc.leftMargin - doc.rightMargin  # 547.2 pt

        base_styles = getSampleStyleSheet()
        title_style = ParagraphStyle(
            "BannerTitle",
            parent=base_styles["Normal"],
            fontName="Helvetica-Bold",
            fontSize=13,
            leading=16,
            textColor=colors.white,
        )
        subtitle_style = ParagraphStyle(
            "BannerSubtitle",
            parent=base_styles["Normal"],
            fontName="Helvetica",
            fontSize=8.2,
            leading=11,
            textColor=colors.HexColor("#CBD5E1"),
        )
        badge_style = ParagraphStyle(
            "StatusBadge",
            parent=base_styles["Normal"],
            fontName="Helvetica-Bold",
            fontSize=9.2,
            leading=12,
            alignment=1,  # Center
            textColor=colors.white,
        )
        section_style = ParagraphStyle(
            "SectionHeading",
            parent=base_styles["Normal"],
            fontName="Helvetica-Bold",
            fontSize=9.5,
            leading=12,
            textColor=colors.HexColor(CORPORATE_NAVY),
            spaceBefore=4,
            spaceAfter=3,
        )
        cell_label_style = ParagraphStyle(
            "CellLabel",
            parent=base_styles["Normal"],
            fontName="Helvetica-Bold",
            fontSize=7.8,
            leading=10,
            textColor=colors.HexColor("#334155"),
        )
        cell_val_style = ParagraphStyle(
            "CellValue",
            parent=base_styles["Normal"],
            fontName="Helvetica",
            fontSize=7.8,
            leading=10,
            textColor=colors.HexColor(CORPORATE_SLATE),
        )
        note_style = ParagraphStyle(
            "NoteText",
            parent=base_styles["Normal"],
            fontName="Helvetica",
            fontSize=7.8,
            leading=10.5,
            textColor=colors.HexColor("#334155"),
        )
        footer_style = ParagraphStyle(
            "FooterText",
            parent=base_styles["Normal"],
            fontName="Helvetica",
            fontSize=7.0,
            leading=9,
            textColor=colors.HexColor("#64748B"),
            alignment=1,
        )

        elements: list[Any] = []
        generated_utc = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC")

        # 1. Corporate Navy Header + Status Badge
        badge_table = Table(
            [[Paragraph(_xml_escape(status.replace("_", " ")), badge_style)]],
            colWidths=[132],
        )
        badge_table.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor(status_hex)),
                    ("BOX", (0, 0), (-1, -1), 0.8, colors.white),
                    ("TOPPADDING", (0, 0), (-1, -1), 6),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
                    ("LEFTPADDING", (0, 0), (-1, -1), 6),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 6),
                ]
            )
        )

        header_left = [
            Paragraph("GeoAudit-Engine | Parcel Compliance Dossier", title_style),
            Paragraph(
                _xml_escape(
                    f"Parcel ID: {parcel_id}   |   Municipality: {row.get('municipality', 'N/A')}   |   Audited: {generated_utc}"
                ),
                subtitle_style,
            ),
        ]
        header_table = Table(
            [[header_left, badge_table]],
            colWidths=[usable_w - 144, 144],
        )
        header_table.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor(CORPORATE_NAVY)),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("ALIGN", (1, 0), (1, 0), "RIGHT"),
                    ("TOPPADDING", (0, 0), (-1, -1), 9),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 9),
                    ("LEFTPADDING", (0, 0), (0, 0), 12),
                    ("RIGHTPADDING", (1, 0), (1, 0), 10),
                ]
            )
        )
        elements.append(header_table)
        elements.append(Spacer(1, 7))

        # 2. High-Resolution Static Cartographic Map (exact aspect ratio preserved)
        with PILImage.open(map_png) as pil_im:
            px_w, px_h = pil_im.size
        map_png.seek(0)
        max_img_w = usable_w - 6.0
        max_img_h = 3.35 * inch
        scale = min(max_img_w / px_w, max_img_h / px_h)
        map_img = Image(map_png, width=px_w * scale, height=px_h * scale)
        map_img.hAlign = "CENTER"
        map_frame = Table([[map_img]], colWidths=[usable_w])
        map_frame.setStyle(
            TableStyle(
                [
                    ("BOX", (0, 0), (-1, -1), 0.75, colors.HexColor(CORPORATE_BORDER)),
                    ("TOPPADDING", (0, 0), (-1, -1), 2),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 2),
                    ("LEFTPADDING", (0, 0), (-1, -1), 2),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 2),
                ]
            )
        )
        elements.append(map_frame)
        elements.append(Spacer(1, 6))

        # 3. Parcel Attributes Table
        elements.append(Paragraph("1. Parcel Attributes & QA/QC Metadata", section_style))

        rep_area = row.get("area_ha_reported")
        rep_area_str = (
            f"{float(rep_area):.2f} ha (diff: {float(row['area_diff_pct']):+.2f}%)"
            if rep_area is not None and not pd.isna(rep_area)
            else "N/A (Polygon Source)"
        )
        overlap_str = (
            f"Yes ({row['overlapping_parcels']})"
            if bool(row.get("has_parcel_overlap", False))
            else "No"
        )
        centroid = row.geometry.centroid

        attr_rows = [
            [
                Paragraph("Parcel ID", cell_label_style),
                Paragraph(_xml_escape(parcel_id), cell_val_style),
                Paragraph("Owner Name", cell_label_style),
                Paragraph(_xml_escape(row.get("owner_name", "N/A")), cell_val_style),
            ],
            [
                Paragraph("Municipality", cell_label_style),
                Paragraph(_xml_escape(row.get("municipality", "N/A")), cell_val_style),
                Paragraph("Crop Type", cell_label_style),
                Paragraph(_xml_escape(row.get("crop_type", "N/A")), cell_val_style),
            ],
            [
                Paragraph("Calculated Area (UTM 18N)", cell_label_style),
                Paragraph(f"{float(row['area_ha_calc']):.4f} ha", cell_val_style),
                Paragraph("Reported Area", cell_label_style),
                Paragraph(_xml_escape(rep_area_str), cell_val_style),
            ],
            [
                Paragraph("Centroid (WGS 84)", cell_label_style),
                Paragraph(f"{centroid.y:.6f}, {centroid.x:.6f}", cell_val_style),
                Paragraph("Source File", cell_label_style),
                Paragraph(
                    _xml_escape(f"{row.get('_source_file', 'N/A')} ({row.get('_raw_format', '')})"),
                    cell_val_style,
                ),
            ],
            [
                Paragraph("Coordinate Status", cell_label_style),
                Paragraph(_xml_escape(row.get("_coord_status", "N/A")), cell_val_style),
                Paragraph("Topology Status", cell_label_style),
                Paragraph(_xml_escape(row.get("_topology_status", "N/A")), cell_val_style),
            ],
            [
                Paragraph("Restricted Area (%)", cell_label_style),
                Paragraph(
                    f"{float(row['total_restricted_ha']):.4f} ha ({float(row['total_restricted_pct']):.2f}%)",
                    cell_val_style,
                ),
                Paragraph("Max Severity / Overlap", cell_label_style),
                Paragraph(
                    _xml_escape(f"{row.get('max_severity', 'None')}  |  Overlap: {overlap_str}"),
                    cell_val_style,
                ),
            ],
        ]

        attr_table = Table(
            attr_rows,
            colWidths=[118, usable_w / 2 - 118, 118, usable_w / 2 - 118],
        )
        attr_table.setStyle(
            TableStyle(
                [
                    ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#F1F5F9")),
                    ("BACKGROUND", (2, 0), (2, -1), colors.HexColor("#F1F5F9")),
                    ("BACKGROUND", (1, 0), (1, -1), colors.white),
                    ("BACKGROUND", (3, 0), (3, -1), colors.white),
                    ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor(CORPORATE_BORDER)),
                    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                    ("TOPPADDING", (0, 0), (-1, -1), 3.5),
                    ("BOTTOMPADDING", (0, 0), (-1, -1), 3.5),
                    ("LEFTPADDING", (0, 0), (-1, -1), 5),
                    ("RIGHTPADDING", (0, 0), (-1, -1), 5),
                ]
            )
        )
        elements.append(attr_table)
        elements.append(Spacer(1, 5))

        # 4. Compliance Determination & Audit Findings
        elements.append(Paragraph("2. Compliance Determination & Spatial Findings", section_style))

        verdict_lines = [
            f"<b>Compliance Rationale:</b> {_xml_escape(row.get('compliance_reasons', 'N/A'))}"
        ]
        fix_notes = str(row.get("_fix_notes", "") or "").strip()
        if fix_notes:
            verdict_lines.append(f"<b>Coordinate Healing Note:</b> {_xml_escape(fix_notes)}")
        if str(row.get("_topology_status", "")) != "VALID":
            verdict_lines.append(
                f"<b>Topology Audit Note:</b> {_xml_escape(row.get('_topology_reason', ''))}"
            )
        elements.append(Paragraph("<br/>".join(verdict_lines), note_style))
        elements.append(Spacer(1, 5))

        # 4a. Environmental Restrictions Table
        if not p_inters.empty:
            tbl_hdr_style = ParagraphStyle(
                "TblHdr",
                parent=base_styles["Normal"],
                fontName="Helvetica-Bold",
                fontSize=7.6,
                leading=9.5,
                textColor=colors.white,
            )
            r_data: list[list[Any]] = [
                [
                    Paragraph("Zone ID", tbl_hdr_style),
                    Paragraph("Restriction Type", tbl_hdr_style),
                    Paragraph("Severity", tbl_hdr_style),
                    Paragraph("Intersection (ha)", tbl_hdr_style),
                    Paragraph("% of Parcel", tbl_hdr_style),
                ]
            ]
            max_rows = 5
            for _, r_row in p_inters.head(max_rows).iterrows():
                r_data.append(
                    [
                        Paragraph(_xml_escape(r_row["zone_id"]), cell_val_style),
                        Paragraph(_xml_escape(r_row["restriction_type"]), cell_val_style),
                        Paragraph(_xml_escape(r_row["severity"]), cell_val_style),
                        Paragraph(f"{float(r_row['intersection_area_ha']):.4f}", cell_val_style),
                        Paragraph(f"{float(r_row['pct_of_parcel']):.2f}%", cell_val_style),
                    ]
                )
            if len(p_inters) > max_rows:
                extra = len(p_inters) - max_rows
                r_data.append(
                    [
                        Paragraph(f"+ {extra} additional restriction(s) — see Master Excel", cell_label_style),
                        "",
                        "",
                        "",
                        "",
                    ]
                )

            restr_table = Table(r_data, colWidths=[105, 195, 72, 95, usable_w - 467])
            restr_table.setStyle(
                TableStyle(
                    [
                        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(CORPORATE_NAVY)),
                        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
                        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor(CORPORATE_BORDER)),
                        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                        ("TOPPADDING", (0, 0), (-1, -1), 3),
                        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
                        ("LEFTPADDING", (0, 0), (-1, -1), 5),
                        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
                    ]
                )
            )
            elements.append(restr_table)
        else:
            elements.append(
                Paragraph(
                    "<b>Environmental Restrictions:</b> No environmental restrictions intersected this parcel.",
                    note_style,
                )
            )

        elements.append(Spacer(1, 5))

        # 4b. Inter-Parcel Overlaps Table
        if not p_overlaps.empty:
            tbl_hdr_style = ParagraphStyle(
                "TblHdrOv",
                parent=base_styles["Normal"],
                fontName="Helvetica-Bold",
                fontSize=7.6,
                leading=9.5,
                textColor=colors.white,
            )
            ov_data: list[list[Any]] = [
                [
                    Paragraph("Overlapping Neighbor ID", tbl_hdr_style),
                    Paragraph("Overlap Area (ha)", tbl_hdr_style),
                    Paragraph("% of Audited Parcel", tbl_hdr_style),
                    Paragraph("% of Neighbor Parcel", tbl_hdr_style),
                ]
            ]
            for _, ov_row in p_overlaps.head(3).iterrows():
                if str(ov_row["parcel_id_a"]) == parcel_id:
                    other_id = str(ov_row["parcel_id_b"])
                    pct_self = float(ov_row["overlap_pct_a"])
                    pct_other = float(ov_row["overlap_pct_b"])
                else:
                    other_id = str(ov_row["parcel_id_a"])
                    pct_self = float(ov_row["overlap_pct_b"])
                    pct_other = float(ov_row["overlap_pct_a"])

                ov_data.append(
                    [
                        Paragraph(_xml_escape(other_id), cell_val_style),
                        Paragraph(f"{float(ov_row['overlap_area_ha']):.4f}", cell_val_style),
                        Paragraph(f"{pct_self:.2f}%", cell_val_style),
                        Paragraph(f"{pct_other:.2f}%", cell_val_style),
                    ]
                )

            ov_table = Table(ov_data, colWidths=[165, 125, 130, usable_w - 420])
            ov_table.setStyle(
                TableStyle(
                    [
                        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#334155")),
                        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
                        ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor(CORPORATE_BORDER)),
                        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
                        ("TOPPADDING", (0, 0), (-1, -1), 3),
                        ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
                        ("LEFTPADDING", (0, 0), (-1, -1), 5),
                        ("RIGHTPADDING", (0, 0), (-1, -1), 5),
                    ]
                )
            )
            elements.append(ov_table)
        else:
            elements.append(
                Paragraph(
                    "<b>Neighboring Parcel Overlaps:</b> No inter-parcel topological overlaps (&gt; 10 m²) detected.",
                    note_style,
                )
            )

        elements.append(Spacer(1, 8))
        elements.append(
            HRFlowable(width="100%", thickness=0.6, color=colors.HexColor(CORPORATE_BORDER))
        )
        elements.append(Spacer(1, 3))
        elements.append(
            Paragraph(
                "GeoAudit-Engine Open-Source Spatial QA/QC Pipeline  |  "
                "Metric Calculations: EPSG:32618 (UTM 18N)  |  Map & Export CRS: EPSG:4326 (WGS 84)",
                footer_style,
            )
        )

        doc.build(elements)
        pdf_buf.seek(0)

        target_path: Path | None = None
        if save_path is not None:
            target_path = Path(save_path)
        elif save_to_disk:
            target_path = self.pdf_dir / f"{parcel_id}_audit_dossier.pdf"

        if target_path is not None:
            target_path.parent.mkdir(parents=True, exist_ok=True)
            target_path.write_bytes(pdf_buf.getvalue())
            pdf_buf.seek(0)

        return pdf_buf

    def generate_top_non_compliant_pdfs(
        self,
        audited_gdf: gpd.GeoDataFrame,
        restrictions_gdf: gpd.GeoDataFrame,
        overlaps_df: pd.DataFrame,
        intersections_df: pd.DataFrame,
        top_n: int = 10,
    ) -> dict[str, str]:
        """Generate PDF dossiers for the top ``N`` ``NON_COMPLIANT`` parcels by restricted area.

        Args:
            audited_gdf: Audited parcel GeoDataFrame in ``EPSG:4326``.
            restrictions_gdf: Reference environmental restrictions GeoDataFrame.
            overlaps_df: Pairwise overlaps DataFrame.
            intersections_df: Detailed parcel-restriction intersections DataFrame.
            top_n: Number of highest-impact non-compliant parcels to render.

        Returns:
            Mapping of ``{parcel_id: "pdf_reports/{parcel_id}_audit_dossier.pdf"}``.
        """
        non_compliant = audited_gdf[
            audited_gdf["compliance_status"] == COMPLIANCE_NON_COMPLIANT
        ].sort_values(by=["total_restricted_ha", "parcel_id"], ascending=[False, True])

        self.pdf_dir.mkdir(parents=True, exist_ok=True)
        relative_links: dict[str, str] = {}

        for parcel_id in non_compliant["parcel_id"].head(top_n).tolist():
            filename = f"{parcel_id}_audit_dossier.pdf"
            out_path = self.pdf_dir / filename
            self.generate_parcel_pdf(
                parcel_id=str(parcel_id),
                audited_gdf=audited_gdf,
                restrictions_gdf=restrictions_gdf,
                overlaps_df=overlaps_df,
                intersections_df=intersections_df,
                save_path=out_path,
            )
            relative_links[str(parcel_id)] = f"{self.pdf_dir.name}/{filename}"

        return relative_links

    @staticmethod
    def _style_header_row(ws: Any, row_idx: int, n_cols: int, fill_hex: str = _XL_NAVY) -> None:
        """Apply corporate Navy bold white header styling across a row."""
        header_fill = PatternFill(start_color=fill_hex, end_color=fill_hex, fill_type="solid")
        header_font = Font(name="Calibri", size=10, bold=True, color=_XL_WHITE)
        thin_side = Side(border_style="thin", color=_XL_BORDER)
        border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

        for col_idx in range(1, n_cols + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            cell.border = border
        ws.row_dimensions[row_idx].height = 24

    @staticmethod
    def _autofit_columns(ws: Any, min_width: int = 11, max_width: int = 44) -> None:
        """Auto-fit worksheet column widths based on cell text length."""
        for col in ws.columns:
            col_letter = get_column_letter(col[0].column)
            best_len = min_width
            for cell in col:
                if cell.value is None:
                    continue
                text = str(cell.value)
                # Ignore long merged banner titles on row 1 of Executive_Summary
                if cell.row == 1 and ws.title == "Executive_Summary":
                    continue
                best_len = max(best_len, min(len(text) + 3, max_width))
            ws.column_dimensions[col_letter].width = best_len

    @staticmethod
    def _apply_status_conditional_formatting(ws: Any, col_letter: str, start_row: int, end_row: int) -> None:
        """Apply Excel conditional formatting rules for compliance status values."""
        if end_row < start_row:
            return
        cell_range = f"{col_letter}{start_row}:{col_letter}{end_row}"
        rules = [
            (COMPLIANCE_COMPLIANT, _XL_GREEN_BG, _XL_GREEN_FG),
            (COMPLIANCE_REVIEW_REQUIRED, _XL_AMBER_BG, _XL_AMBER_FG),
            (COMPLIANCE_NON_COMPLIANT, _XL_RED_BG, _XL_RED_FG),
        ]
        for label, bg, fg in rules:
            ws.conditional_formatting.add(
                cell_range,
                CellIsRule(
                    operator="equal",
                    formula=[f'"{label}"'],
                    stopIfTrue=True,
                    fill=PatternFill(start_color=bg, end_color=bg, fill_type="solid"),
                    font=Font(name="Calibri", size=10, bold=True, color=fg),
                ),
            )

    @staticmethod
    def _apply_severity_conditional_formatting(ws: Any, col_letter: str, start_row: int, end_row: int) -> None:
        """Apply Excel conditional formatting rules for High/Medium severity."""
        if end_row < start_row:
            return
        cell_range = f"{col_letter}{start_row}:{col_letter}{end_row}"
        for label, bg, fg in (
            ("High", _XL_RED_BG, _XL_RED_FG),
            ("Medium", _XL_AMBER_BG, _XL_AMBER_FG),
        ):
            ws.conditional_formatting.add(
                cell_range,
                CellIsRule(
                    operator="equal",
                    formula=[f'"{label}"'],
                    stopIfTrue=True,
                    fill=PatternFill(start_color=bg, end_color=bg, fill_type="solid"),
                    font=Font(name="Calibri", size=10, bold=True, color=fg),
                ),
            )

    def build_excel_report(
        self,
        audited_gdf: gpd.GeoDataFrame,
        overlaps_df: pd.DataFrame,
        intersections_df: pd.DataFrame,
        rejected_df: pd.DataFrame,
        metrics: dict[str, Any],
        pdf_links: dict[str, str] | None = None,
        save_path: Path | str | None = None,
    ) -> io.BytesIO:
        """Build the 4-tab Master Executive Excel Report with relative PDF links.

        Tabs created:
        1. ``Executive_Summary``: Audit KPIs, restriction breakdown, municipality breakdown.
        2. ``Audited_Parcels``: All audited parcels with ``PDF_Dossier`` relative links.
        3. ``Restriction_Intersections``: Detailed parcel-vs-restriction intersections.
        4. ``Overlaps_and_Quarantine``: Parcel overlaps and quarantined rejected rows.

        Args:
            audited_gdf: Audited parcel GeoDataFrame in ``EPSG:4326``.
            overlaps_df: Inter-parcel overlap DataFrame.
            intersections_df: Detailed parcel-restriction intersections DataFrame.
            rejected_df: Quarantined unrecoverable coordinate records DataFrame.
            metrics: Aggregated metrics dictionary from ``AuditResult``.
            pdf_links: Optional mapping ``{parcel_id: relative_pdf_path}``.
            save_path: Optional file path where the ``.xlsx`` workbook is saved.

        Returns:
            ``io.BytesIO`` positioned at byte 0 containing the Excel workbook.
        """
        wb = openpyxl.Workbook()
        links = pdf_links or {}

        thin_side = Side(border_style="thin", color=_XL_BORDER)
        cell_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
        body_font = Font(name="Calibri", size=10, color=_XL_TEXT_DARK)
        bold_font = Font(name="Calibri", size=10, bold=True, color=_XL_TEXT_DARK)
        muted_font = Font(name="Calibri", size=9, italic=True, color=_XL_TEXT_MUTED)
        link_font = Font(name="Calibri", size=10, bold=True, color=_XL_LINK_BLUE, underline="single")
        zebra_fill = PatternFill(start_color=_XL_ZEBRA, end_color=_XL_ZEBRA, fill_type="solid")
        sub_fill = PatternFill(start_color=_XL_SUBHEADER, end_color=_XL_SUBHEADER, fill_type="solid")

        # -------------------------------------------------------------------
        # TAB 1: Executive_Summary
        # -------------------------------------------------------------------
        ws_sum = wb.active
        ws_sum.title = "Executive_Summary"
        ws_sum.views.sheetView[0].showGridLines = True

        ws_sum.merge_cells("A1:H1")
        ws_sum["A1"] = "GeoAudit-Engine  |  Executive Spatial Compliance Audit Report"
        ws_sum["A1"].fill = PatternFill(start_color=_XL_NAVY, end_color=_XL_NAVY, fill_type="solid")
        ws_sum["A1"].font = Font(name="Calibri", size=14, bold=True, color=_XL_WHITE)
        ws_sum["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws_sum.row_dimensions[1].height = 30

        ws_sum.merge_cells("A2:H2")
        ws_sum["A2"] = (
            f"Study Area: Antioquia, Colombia  |  Metric CRS: EPSG:32618  |  Output CRS: EPSG:4326  |  "
            f"Generated: {datetime.now(timezone.utc).strftime('%Y-%m-%d %H:%M UTC')}"
        )
        ws_sum["A2"].fill = sub_fill
        ws_sum["A2"].font = Font(name="Calibri", size=9.5, italic=True, color=_XL_TEXT_DARK)
        ws_sum["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws_sum.row_dimensions[2].height = 20

        # Section 1A: Executive KPIs
        ws_sum["A4"] = "1. Executive Audit KPIs"
        ws_sum["A4"].font = Font(name="Calibri", size=11, bold=True, color=_XL_NAVY)

        comp = metrics.get("compliance_distribution", {})
        topo = metrics.get("topology_counts", {})
        total_p = int(metrics.get("total_parcels_audited", len(audited_gdf)))
        compliant_cnt = int(comp.get(COMPLIANCE_COMPLIANT, 0))
        review_cnt = int(comp.get(COMPLIANCE_REVIEW_REQUIRED, 0))
        non_comp_cnt = int(comp.get(COMPLIANCE_NON_COMPLIANT, 0))
        compliance_rate = (compliant_cnt / total_p * 100.0) if total_p > 0 else 0.0

        kpi_headers = ["Metric", "Value", "Notes"]
        for c_i, h in enumerate(kpi_headers, start=1):
            ws_sum.cell(row=5, column=c_i, value=h)
        self._style_header_row(ws_sum, 5, len(kpi_headers))

        kpi_rows = [
            ("Total Parcels Audited", total_p, "Consolidated valid & auto-healed polygons (KMZ + Excel)"),
            ("Quarantined Records (Unrecoverable)", int(len(rejected_df)), "Rejected during smart coordinate ingestion"),
            ("Total Area Audited (ha)", round(float(metrics.get("total_area_audited_ha", 0.0)), 4), "Exact metric area in EPSG:32618"),
            ("Compliance Rate (%)", round(compliance_rate, 2), f"{compliant_cnt} COMPLIANT of {total_p} audited parcels"),
            ("COMPLIANT Parcels", compliant_cnt, "0 restrictions, 0 overlaps, valid topology & raw coords"),
            ("REVIEW_REQUIRED Parcels", review_cnt, "Medium restriction (<5%), overlap, repaired topo, or fixed coords"),
            ("NON_COMPLIANT Parcels", non_comp_cnt, "High-severity restriction or >= 5% restricted area"),
            ("Total Restricted Area (ha)", round(float(metrics.get("total_restricted_area_ha", 0.0)), 4), f"{metrics.get('restricted_pct_of_portfolio', 0.0):.2f}% of audited portfolio (union-deduplicated)"),
            ("Parcels Intersecting Restrictions", int(metrics.get("parcels_with_restrictions_count", 0)), f"{metrics.get('total_restriction_intersections', 0)} pairwise parcel-restriction intersections"),
            ("Topology Auto-Repaired Parcels", int(topo.get("AUTO_REPAIRED", 0)), "Invalid bow-tie rings repaired via shapely.make_valid"),
            ("Inter-Parcel Overlap Pairs (> 10 m²)", int(metrics.get("overlap_pairs_count", 0)), f"{metrics.get('total_overlap_area_ha', 0.0):.4f} ha total overlapping area"),
            ("Spatial Overlay Speed (s)", float(metrics.get("overlay_execution_time_sec", 0.0)), f"STRtree overlay against {metrics.get('total_restrictions_checked', 0):,} restriction polygons"),
            ("Total 4-Stage Audit Time (s)", float(metrics.get("total_audit_time_sec", 0.0)), "End-to-end QA/QC, overlap, overlay & classification"),
        ]

        for offset, (label, val, note) in enumerate(kpi_rows, start=6):
            ws_sum.cell(row=offset, column=1, value=label).font = bold_font
            v_cell = ws_sum.cell(row=offset, column=2, value=val)
            v_cell.font = body_font
            v_cell.alignment = Alignment(horizontal="right", vertical="center")
            if isinstance(val, float):
                v_cell.number_format = "0.0000" if "(s)" in label or "(ha)" in label else "0.00"
            elif isinstance(val, int):
                v_cell.number_format = "#,##0"
            ws_sum.cell(row=offset, column=3, value=note).font = body_font
            for c_i in range(1, 4):
                c = ws_sum.cell(row=offset, column=c_i)
                c.border = cell_border
                if offset % 2 == 1:
                    c.fill = zebra_fill

        # Section 1B: Breakdown by Restriction Type
        r_start = 6 + len(kpi_rows) + 2
        ws_sum.cell(row=r_start - 1, column=1, value="2. Environmental Restriction Breakdown").font = Font(
            name="Calibri", size=11, bold=True, color=_XL_NAVY
        )
        r_headers = ["Restriction Type", "Intersections", "Affected Parcels", "Total Intersection Area (ha)"]
        for c_i, h in enumerate(r_headers, start=1):
            ws_sum.cell(row=r_start, column=c_i, value=h)
        self._style_header_row(ws_sum, r_start, len(r_headers))

        breakdown = metrics.get("restriction_type_breakdown", {})
        cur_row = r_start + 1
        for r_type, stats in sorted(breakdown.items()):
            vals = [
                r_type,
                int(stats["intersections"]),
                int(stats["affected_parcels"]),
                round(float(stats["total_intersection_ha"]), 4),
            ]
            for c_i, val in enumerate(vals, start=1):
                c = ws_sum.cell(row=cur_row, column=c_i, value=val)
                c.font = bold_font if c_i == 1 else body_font
                c.border = cell_border
                if c_i in (2, 3):
                    c.number_format = "#,##0"
                    c.alignment = Alignment(horizontal="right")
                elif c_i == 4:
                    c.number_format = "#,##0.0000"
                    c.alignment = Alignment(horizontal="right")
            cur_row += 1

        # Section 1C: Breakdown by Municipality
        m_start = cur_row + 2
        ws_sum.cell(row=m_start - 1, column=1, value="3. Compliance Summary by Municipality").font = Font(
            name="Calibri", size=11, bold=True, color=_XL_NAVY
        )
        m_headers = [
            "Municipality",
            "Total Parcels",
            "COMPLIANT",
            "REVIEW_REQUIRED",
            "NON_COMPLIANT",
            "Audited Area (ha)",
            "Restricted Area (ha)",
            "Restricted (%)",
        ]
        for c_i, h in enumerate(m_headers, start=1):
            ws_sum.cell(row=m_start, column=c_i, value=h)
        self._style_header_row(ws_sum, m_start, len(m_headers))

        if not audited_gdf.empty:
            muni_agg = (
                audited_gdf.groupby("municipality", dropna=False)
                .agg(
                    total_parcels=("parcel_id", "count"),
                    compliant=("compliance_status", lambda s: int((s == COMPLIANCE_COMPLIANT).sum())),
                    review=("compliance_status", lambda s: int((s == COMPLIANCE_REVIEW_REQUIRED).sum())),
                    non_compliant=("compliance_status", lambda s: int((s == COMPLIANCE_NON_COMPLIANT).sum())),
                    audited_ha=("area_ha_calc", "sum"),
                    restricted_ha=("total_restricted_ha", "sum"),
                )
                .reset_index()
                .sort_values(by=["restricted_ha", "total_parcels"], ascending=[False, False])
            )
            m_row = m_start + 1
            for _, mr in muni_agg.iterrows():
                aud_ha = float(mr["audited_ha"])
                res_ha = float(mr["restricted_ha"])
                res_pct = (res_ha / aud_ha * 100.0) if aud_ha > 0 else 0.0
                row_vals = [
                    str(mr["municipality"]),
                    int(mr["total_parcels"]),
                    int(mr["compliant"]),
                    int(mr["review"]),
                    int(mr["non_compliant"]),
                    round(aud_ha, 4),
                    round(res_ha, 4),
                    round(res_pct, 2),
                ]
                for c_i, val in enumerate(row_vals, start=1):
                    c = ws_sum.cell(row=m_row, column=c_i, value=val)
                    c.font = bold_font if c_i == 1 else body_font
                    c.border = cell_border
                    if m_row % 2 == 1:
                        c.fill = zebra_fill
                    if c_i in (2, 3, 4, 5):
                        c.number_format = "#,##0"
                        c.alignment = Alignment(horizontal="right")
                    elif c_i in (6, 7):
                        c.number_format = "#,##0.0000"
                        c.alignment = Alignment(horizontal="right")
                    elif c_i == 8:
                        c.number_format = "0.00"
                        c.alignment = Alignment(horizontal="right")
                m_row += 1

        ws_sum.freeze_panes = "A4"
        self._autofit_columns(ws_sum, min_width=14, max_width=52)

        # -------------------------------------------------------------------
        # TAB 2: Audited_Parcels (with relative PDF hyperlinks)
        # -------------------------------------------------------------------
        ws_parcels = wb.create_sheet(title="Audited_Parcels")
        parcel_cols = [
            "parcel_id",
            "owner_name",
            "municipality",
            "crop_type",
            "area_ha_calc",
            "area_ha_reported",
            "area_diff_pct",
            "centroid_lat",
            "centroid_lon",
            "_source_file",
            "_raw_format",
            "_coord_status",
            "_topology_status",
            "has_parcel_overlap",
            "overlapping_parcels",
            "restriction_count",
            "restriction_types",
            "max_severity",
            "total_restricted_ha",
            "total_restricted_pct",
            "compliance_status",
            "compliance_reasons",
            "PDF_Dossier",
        ]
        ws_parcels.append(parcel_cols)
        self._style_header_row(ws_parcels, 1, len(parcel_cols))

        centroids_wgs = audited_gdf.to_crs(CRS_METRIC).geometry.centroid.to_crs(CRS_WGS84)
        for idx, (_, prow) in enumerate(audited_gdf.iterrows(), start=2):
            pid = str(prow["parcel_id"])
            c_pt = centroids_wgs.iloc[idx - 2]
            rep_area = prow.get("area_ha_reported")
            diff_pct = prow.get("area_diff_pct")

            values = [
                pid,
                prow.get("owner_name"),
                prow.get("municipality"),
                prow.get("crop_type"),
                round(float(prow["area_ha_calc"]), 4),
                None if rep_area is None or pd.isna(rep_area) else round(float(rep_area), 2),
                None if diff_pct is None or pd.isna(diff_pct) else round(float(diff_pct), 2),
                round(float(c_pt.y), 6),
                round(float(c_pt.x), 6),
                prow.get("_source_file"),
                prow.get("_raw_format"),
                prow.get("_coord_status"),
                prow.get("_topology_status"),
                bool(prow.get("has_parcel_overlap", False)),
                prow.get("overlapping_parcels", ""),
                int(prow.get("restriction_count", 0)),
                prow.get("restriction_types", ""),
                prow.get("max_severity", "None"),
                round(float(prow.get("total_restricted_ha", 0.0)), 4),
                round(float(prow.get("total_restricted_pct", 0.0)), 2),
                prow.get("compliance_status"),
                prow.get("compliance_reasons", ""),
                f"Open PDF ({pid})" if pid in links else "On-demand in Dashboard",
            ]

            for c_i, val in enumerate(values, start=1):
                cell = ws_parcels.cell(row=idx, column=c_i, value=val)
                cell.font = body_font
                cell.border = cell_border
                if idx % 2 == 1:
                    cell.fill = zebra_fill

                col_name = parcel_cols[c_i - 1]
                if col_name in ("area_ha_calc", "total_restricted_ha"):
                    cell.number_format = "#,##0.0000"
                elif col_name in ("area_ha_reported", "area_diff_pct", "total_restricted_pct"):
                    cell.number_format = "0.00"
                elif col_name in ("centroid_lat", "centroid_lon"):
                    cell.number_format = "0.000000"
                elif col_name == "PDF_Dossier":
                    if pid in links:
                        cell.hyperlink = links[pid]
                        cell.font = link_font
                    else:
                        cell.font = muted_font

        last_p_row = len(audited_gdf) + 1
        ws_parcels.freeze_panes = "A2"
        ws_parcels.auto_filter.ref = f"A1:{get_column_letter(len(parcel_cols))}{last_p_row}"
        comp_col_letter = get_column_letter(parcel_cols.index("compliance_status") + 1)
        sev_col_letter = get_column_letter(parcel_cols.index("max_severity") + 1)
        self._apply_status_conditional_formatting(ws_parcels, comp_col_letter, 2, last_p_row)
        self._apply_severity_conditional_formatting(ws_parcels, sev_col_letter, 2, last_p_row)
        self._autofit_columns(ws_parcels, min_width=12, max_width=40)

        # -------------------------------------------------------------------
        # TAB 3: Restriction_Intersections
        # -------------------------------------------------------------------
        ws_inter = wb.create_sheet(title="Restriction_Intersections")
        inter_cols = [
            "parcel_id",
            "municipality",
            "owner_name",
            "zone_id",
            "restriction_type",
            "severity",
            "intersection_area_ha",
            "pct_of_parcel",
        ]
        ws_inter.append(inter_cols)
        self._style_header_row(ws_inter, 1, len(inter_cols))

        parcel_lookup = (
            audited_gdf.set_index("parcel_id")[["municipality", "owner_name"]].to_dict("index")
            if not audited_gdf.empty
            else {}
        )

        for idx, (_, irow) in enumerate(intersections_df.iterrows(), start=2):
            pid = str(irow["parcel_id"])
            meta = parcel_lookup.get(pid, {})
            vals = [
                pid,
                meta.get("municipality", ""),
                meta.get("owner_name", ""),
                str(irow["zone_id"]),
                str(irow["restriction_type"]),
                str(irow["severity"]),
                round(float(irow["intersection_area_ha"]), 4),
                round(float(irow["pct_of_parcel"]), 2),
            ]
            for c_i, val in enumerate(vals, start=1):
                cell = ws_inter.cell(row=idx, column=c_i, value=val)
                cell.font = body_font
                cell.border = cell_border
                if idx % 2 == 1:
                    cell.fill = zebra_fill
                if c_i == 7:
                    cell.number_format = "#,##0.0000"
                elif c_i == 8:
                    cell.number_format = "0.00"

        last_i_row = len(intersections_df) + 1
        ws_inter.freeze_panes = "A2"
        ws_inter.auto_filter.ref = f"A1:{get_column_letter(len(inter_cols))}{max(last_i_row, 2)}"
        self._apply_severity_conditional_formatting(ws_inter, "F", 2, last_i_row)
        self._autofit_columns(ws_inter, min_width=13, max_width=36)

        # -------------------------------------------------------------------
        # TAB 4: Overlaps_and_Quarantine
        # -------------------------------------------------------------------
        ws_qa = wb.create_sheet(title="Overlaps_and_Quarantine")

        # Section A: Inter-Parcel Overlaps
        ws_qa["A1"] = "Section A: Inter-Parcel Topological Overlaps (> 10 m² / 0.001 ha)"
        ws_qa["A1"].font = Font(name="Calibri", size=11, bold=True, color=_XL_NAVY)
        ws_qa.row_dimensions[1].height = 22

        ov_headers = ["parcel_id_a", "parcel_id_b", "overlap_area_ha", "overlap_pct_a", "overlap_pct_b"]
        for c_i, h in enumerate(ov_headers, start=1):
            ws_qa.cell(row=2, column=c_i, value=h)
        self._style_header_row(ws_qa, 2, len(ov_headers))

        qa_row = 3
        if not overlaps_df.empty:
            for _, ov in overlaps_df.iterrows():
                vals = [
                    str(ov["parcel_id_a"]),
                    str(ov["parcel_id_b"]),
                    round(float(ov["overlap_area_ha"]), 4),
                    round(float(ov["overlap_pct_a"]), 2),
                    round(float(ov["overlap_pct_b"]), 2),
                ]
                for c_i, val in enumerate(vals, start=1):
                    cell = ws_qa.cell(row=qa_row, column=c_i, value=val)
                    cell.font = body_font
                    cell.border = cell_border
                    if qa_row % 2 == 0:
                        cell.fill = zebra_fill
                    if c_i == 3:
                        cell.number_format = "#,##0.0000"
                    elif c_i in (4, 5):
                        cell.number_format = "0.00"
                qa_row += 1
        else:
            ws_qa.cell(row=qa_row, column=1, value="No inter-parcel overlaps detected.").font = muted_font
            qa_row += 1

        # Section B: Coordinate Quarantine
        q_title_row = qa_row + 2
        ws_qa.cell(
            row=q_title_row,
            column=1,
            value="Section B: Coordinate Quarantine (Unrecoverable Field Records)",
        ).font = Font(name="Calibri", size=11, bold=True, color=_XL_RED_FG)
        ws_qa.row_dimensions[q_title_row].height = 22

        q_header_row = q_title_row + 1
        q_headers = [
            "parcel_id",
            "owner_name",
            "municipality",
            "crop_type",
            "latitude",
            "longitude",
            "area_ha_reported",
            "_source_file",
            "_raw_format",
            "_coord_status",
            "_fix_notes",
        ]
        for c_i, h in enumerate(q_headers, start=1):
            ws_qa.cell(row=q_header_row, column=c_i, value=h)
        self._style_header_row(ws_qa, q_header_row, len(q_headers), fill_hex="7F1D1D")

        q_row = q_header_row + 1
        if not rejected_df.empty:
            for _, rej in rejected_df.iterrows():
                for c_i, col_name in enumerate(q_headers, start=1):
                    raw_v = rej.get(col_name, "")
                    if raw_v is None or (isinstance(raw_v, float) and math.isnan(raw_v)):
                        raw_v = ""
                    cell = ws_qa.cell(row=q_row, column=c_i, value=raw_v)
                    cell.font = body_font
                    cell.border = cell_border
                    if col_name == "_coord_status":
                        cell.fill = PatternFill(start_color=_XL_RED_BG, end_color=_XL_RED_BG, fill_type="solid")
                        cell.font = Font(name="Calibri", size=10, bold=True, color=_XL_RED_FG)
                    elif q_row % 2 == 0:
                        cell.fill = zebra_fill
                q_row += 1
        else:
            ws_qa.cell(row=q_row, column=1, value="No unrecoverable records quarantined.").font = muted_font

        ws_qa.freeze_panes = "A3"
        self._autofit_columns(ws_qa, min_width=13, max_width=54)

        excel_buf = io.BytesIO()
        wb.save(excel_buf)
        excel_buf.seek(0)

        if save_path is not None:
            target = Path(save_path)
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_bytes(excel_buf.getvalue())
            excel_buf.seek(0)

        return excel_buf


if __name__ == "__main__":
    from src.geo_auditor import SpatialAuditor
    from src.geo_ingestor import SmartGeoIngestor

    # 1. Execute Phase 1 ingestion + Phase 2 spatial audit
    ingestor = SmartGeoIngestor()
    ingestion_res = ingestor.ingest_batch([PARCELS_BATCH_A_PATH, PARCELS_BATCH_B_PATH])
    restrictions_gdf = gpd.read_file(REFERENCE_RESTRICTIONS_PATH, engine=GEOPANDAS_ENGINE)

    auditor = SpatialAuditor(
        valid_gdf=ingestion_res.valid_gdf,
        restrictions_gdf=restrictions_gdf,
    )
    audit_res = auditor.run_audit()

    # 2. Generate top 10 NON_COMPLIANT parcel PDF dossiers + Master Excel report
    builder = GeoReportBuilder()
    pdf_links = builder.generate_top_non_compliant_pdfs(
        audited_gdf=audit_res.audited_gdf,
        restrictions_gdf=restrictions_gdf,
        overlaps_df=audit_res.overlaps_df,
        intersections_df=audit_res.intersections_df,
        top_n=10,
    )

    builder.build_excel_report(
        audited_gdf=audit_res.audited_gdf,
        overlaps_df=audit_res.overlaps_df,
        intersections_df=audit_res.intersections_df,
        rejected_df=ingestion_res.rejected_df,
        metrics=audit_res.metrics,
        pdf_links=pdf_links,
        save_path=EXECUTIVE_EXCEL_REPORT_PATH,
    )

    # 3. Verify workbook sheets and relative hyperlinks on disk
    wb_check = openpyxl.load_workbook(EXECUTIVE_EXCEL_REPORT_PATH)
    ws_p = wb_check["Audited_Parcels"]
    pdf_col_idx = [ws_p.cell(1, c).value for c in range(1, ws_p.max_column + 1)].index("PDF_Dossier") + 1
    verified_links = [
        ws_p.cell(r, pdf_col_idx).hyperlink.target
        for r in range(2, ws_p.max_row + 1)
        if ws_p.cell(r, pdf_col_idx).hyperlink is not None
    ]
    excel_size_kb = EXECUTIVE_EXCEL_REPORT_PATH.stat().st_size / 1024.0

    print("=" * 84)
    print("GeoAudit-Engine | Phase 3 Executive Report Generation Complete")
    print("=" * 84)
    print(f"Master Excel Report : {EXECUTIVE_EXCEL_REPORT_PATH}")
    print(f"Excel File Size     : {excel_size_kb:.2f} KB")
    print(f"Workbook Sheets     : {wb_check.sheetnames}")
    print(f"Verified PDF Links  : {len(verified_links)} relative hyperlinks in Audited_Parcels")
    print("-" * 84)
    print(f"Generated {len(pdf_links)} Sample PDF Dossiers in {PDF_REPORTS_DIR}:")
    for pid, rel_path in pdf_links.items():
        full_pdf = PROCESSED_DATA_DIR / rel_path
        size_kb = full_pdf.stat().st_size / 1024.0
        row_info = audit_res.audited_gdf.loc[audit_res.audited_gdf["parcel_id"] == pid].iloc[0]
        print(
            f"  * {full_pdf.name:<34} | {size_kb:6.2f} KB | "
            f"restricted={float(row_info['total_restricted_ha']):6.2f} ha "
            f"({float(row_info['total_restricted_pct']):5.1f}%) | {row_info['municipality']}"
        )
    print("=" * 84)
