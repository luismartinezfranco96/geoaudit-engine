# GeoAudit-Engine

**License-Free Open-Source Geospatial QA/QC, Environmental Compliance Overlay & Executive Reporting Engine**

[![Python 3.11+](https://img.shields.io/badge/Python-3.11%2B-1B365D?logo=python&logoColor=white)](https://www.python.org/)
[![GeoPandas](https://img.shields.io/badge/GeoPandas-pyogrio-2E7D32)](https://geopandas.org/)
[![Shapely 2.x](https://img.shields.io/badge/Shapely-STRtree%20%7C%20make__valid-0277BD)](https://shapely.readthedocs.io/)
[![OpenPyXL](https://img.shields.io/badge/OpenPyXL-Linked%20Excel-15803D)](https://openpyxl.readthedocs.io/)
[![ReportLab](https://img.shields.io/badge/ReportLab-PDF%20Dossiers-B91C1C)](https://www.reportlab.com/)
[![Folium](https://img.shields.io/badge/Folium-Web%20GIS-0F766E)](https://python-visualization.github.io/folium/)
[![Streamlit](https://img.shields.io/badge/Streamlit-Interactive%20App-FF4B4B?logo=streamlit&logoColor=white)](https://streamlit.io/)
[![Pytest](https://img.shields.io/badge/Pytest-Verified%20Suite-0A7EA4?logo=pytest&logoColor=white)](https://docs.pytest.org/)

🚀 **[Live Interactive Web GIS Demo](https://geoaudit-engine.streamlit.app/)**

---

## Business Problem

Agribusiness, sustainability (EUDR zero-deforestation compliance), cadastre, and infrastructure teams routinely receive rural parcel portfolios from field technicians as a messy mix of **Google Earth `.kmz`/`.kml` files** and **broken Excel spreadsheets** containing mixed DMS coordinates, European decimal commas, missing western-hemisphere minus signs, swapped latitude/longitude pairs, self-intersecting polygons (*bow-ties*), and overlapping neighbor boundaries.

Auditing these portfolios against thousands of official environmental restriction polygons (protected forests, riparian water buffers, post-2020 deforestation alerts) typically creates three bottlenecks:
1. **Proprietary Licensing Costs:** Dependence on expensive desktop GIS seats (e.g., ArcGIS / ArcPy) for routine compliance screening.
2. **Brittle Manual Workflows:** Hours spent cleaning spreadsheets, fixing invalid rings by hand, and screenshotting individual parcels into Word/PDF compliance sheets.
3. **Unreproducible Audit Trails:** Lack of structured traceability showing which coordinates were repaired, which records were quarantined, and exact metric areas affected.

**GeoAudit-Engine** eliminates all three bottlenecks in a 100% pure open-source Python pipeline—zero proprietary licenses, zero GDAL/libkml driver friction, and instant cloud deployment on Windows, Linux, or Streamlit Community Cloud.

---

## Key Features

- **Native XML KMZ/KML Parser (`zipfile` + `xml.etree.ElementTree`):** Extracts `<Placemark>` polygons and `<ExtendedData>` / `<description>` attributes directly from compressed `.kmz` and `.kml` files without relying on Fiona/GDAL KML drivers, intentionally preserving invalid topologies for downstream QA/QC.
- **Heuristic Coordinate Auto-Fixer & Quarantine:** Parses DMS notation (`6°14'50.8"N`), normalizes decimal commas (`6,008547`), restores missing negative signs on western longitudes (`75.2058` -> `-75.2058`), detects and swaps inverted `lat`/`lon` pairs, projects equivalent-area metric buffers in `EPSG:32618`, and quarantines unrecoverable records (`0, 0`, `"N/A"`, out-of-bounds) with full `_coord_status` and `_fix_notes` traceability.
- **Topological QA/QC & Controlled Repair:** Reprojects all parcels to **UTM Zone 18N (`EPSG:32618`)**, captures exact `shapely.is_valid_reason` diagnostics, repairs self-intersecting *bow-tie* polygons via `shapely.make_valid`, validates calculated vs. reported areas, and detects all inter-parcel overlaps `> 10 m²` (`0.001 ha`) via `STRtree`.
- **High-Speed Spatial Overlay (`STRtree` + Anti-Double-Counting):** Intersects the parcel portfolio against **5,000 environmental restriction polygons** in under **10 milliseconds** (`0.0087 s`), computing both per-pair intersections and true unioned restricted footprints per parcel (`shapely.unary_union`) to prevent double-counting overlapping restriction layers.
- **On-Demand Single-Page PDF Compliance Dossiers (`ReportLab` + `Matplotlib`):** Renders executive US Letter technical dossiers completely in pure Python (no WeasyPrint/OS binaries) with high-resolution cartographic maps (coordinate grid, north arrow, metric scale bar, external legend), structured attribute grids, and restriction/overlap findings.
- **Linked Master Excel Workbook (`OpenPyXL`):** Builds a 4-tab corporate workbook (`Executive_Summary`, `Audited_Parcels`, `Restriction_Intersections`, `Overlaps_and_Quarantine`) with frozen panes, auto-filters, conditional formatting, and **clickable relative hyperlinks** to individual PDF dossiers.
- **Interactive Web GIS Dashboard (`Streamlit` + `Folium` + `Plotly`):** Provides built-in demo mode and custom `.kmz`/`.xlsx` upload, global municipality/status/crop filtering, interactive Folium maps with toggleable restriction layers, corporate-white Plotly analytics, and one-click on-demand PDF/Excel/GeoPackage exports.

---

## Architecture Diagram

```mermaid
flowchart LR
    subgraph Inputs["1. Heterogeneous Field Inputs (Antioquia, Colombia)"]
        KMZ["field_parcels_batch_a.kmz<br/>120 Rural Polygons + Defects"]
        XLSX["field_parcels_batch_b.xlsx<br/>80 Centroids (30% Dirty Coords)"]
        GPKG["reference_restrictions.gpkg<br/>5,000 Restriction Polygons"]
    end

    subgraph Ingestion["2. SmartGeoIngestor (src/geo_ingestor.py)"]
        XML["Native XML KMZ/KML Parser<br/>zipfile + ElementTree"]
        HEAL["Coordinate Auto-Fixer<br/>DMS / Comma / Sign / Swap<br/>+ Metric Buffer (EPSG:32618)"]
        QUAR["Quarantine Table<br/>4 Unrecoverable Records"]
    end

    subgraph Audit["3. SpatialAuditor in EPSG:32618 (src/geo_auditor.py)"]
        TOPO["Stage 1: Topology QA/QC<br/>make_valid + Area Diff"]
        OVLP["Stage 2: Parcel Overlaps<br/>STRtree (> 10 m²)"]
        OVLY["Stage 3: Restriction Overlay<br/>STRtree + unary_union"]
        COMP["Stage 4: Compliance Engine<br/>COMPLIANT / REVIEW / NON_COMPLIANT"]
    end

    subgraph Outputs["4. Executive Deliverables (EPSG:4326)"]
        XL["Master Excel Report (.xlsx)<br/>4 Tabs + Relative PDF Links"]
        PDF["Parcel Compliance Dossiers (.pdf)<br/>ReportLab + Matplotlib Agg"]
        GIS["Interactive Web GIS Dashboard<br/>Streamlit + Folium + Plotly"]
        OUTGPKG["Audited GeoPackage (.gpkg)<br/>pyogrio Validated"]
    end

    KMZ --> XML
    XLSX --> HEAL
    HEAL --> QUAR
    XML --> TOPO
    HEAL --> TOPO
    TOPO --> OVLP
    OVLP --> OVLY
    GPKG --> OVLY
    OVLY --> COMP
    COMP --> XL
    COMP --> PDF
    COMP --> GIS
    COMP --> OUTGPKG
    QUAR --> XL
    QUAR --> GIS
```

---

## Verified Benchmark & Demo Results

All synthetic benchmark datasets are 100% reproducible (`RANDOM_SEED = 42`) and georeferenced in **Antioquia, Colombia** (`lat 5.85..6.55`, `lon -75.75..-75.05`) using `EPSG:32618` for metric calculations and `EPSG:4326` for web/GIS visualization.

| Audit Metric | Verified Result | Engineering Detail |
| :--- | ---: | :--- |
| **Audited Parcels (Unified Portfolio)** | **196 parcels** | `120` KMZ polygons + `76` valid/repaired Excel centroid buffers |
| **Total Audited Area (UTM 18N)** | **1,982.22 ha** | Exact metric area in `EPSG:32618` (Excel buffer diff `<= 0.16%`) |
| **Reference Restrictions Indexed** | **5,000 polygons** | `2,238` Protected Forest, `1,521` Water Buffer, `1,241` Deforestation Alert 2020 |
| **Spatial Overlay Execution Speed** | **0.0087 s** | `< 10 ms` vectorized `shapely.STRtree` overlay (`0.13 s` full 4-stage audit) |
| **Auto-Fixed Coordinates (`AUTO_FIXED`)** | **20 / 80 rows** | `5` DMS, `5` decimal commas, `5` missing minus sign, `5` swapped lat/lon |
| **Quarantined Records (`UNRECOVERABLE`)** | **4 / 80 rows** | Null Island `(0,0)`, `"N/A"`, out-of-Colombia `(40.42, -3.70)`, corrupt text |
| **Topologies Auto-Repaired** | **8 bow-ties** | Repaired via `shapely.make_valid` -> `100%` valid final geometries |
| **Inter-Parcel Overlap Pairs (> 10 m²)** | **10 pairs** | `20` parcels affected, `25.6623 ha` overlapping area |
| **Environmental Restriction Footprint** | **167.95 ha (8.47%)** | `53` parcels affected across `65` intersections (union-deduplicated) |
| **Compliance Status Split** | **102 / 42 / 52** | `52.0%` `COMPLIANT` \| `21.4%` `REVIEW_REQUIRED` \| `26.5%` `NON_COMPLIANT` |

---

## Project Structure

```text
geoaudit-engine/
├── .streamlit/
│   └── config.toml                 # Corporate light theme (Navy #1B365D / Slate #0F172A)
├── app/
│   └── dashboard.py                # Interactive Streamlit + Folium + Plotly Web GIS app
├── data/
│   ├── raw/                        # Reproducible benchmark files tracked for Demo Mode
│   │   ├── reference_restrictions.gpkg
│   │   ├── field_parcels_batch_a.kmz
│   │   └── field_parcels_batch_b.xlsx
│   └── processed/                  # Generated audit outputs (gitignored except .gitkeep)
├── src/
│   ├── __init__.py                 # Public package exports
│   ├── config.py                   # CRS constants, Antioquia bounds, thresholds & palettes
│   ├── geo_data_generator.py       # Reproducible synthetic dataset generator (seed=42)
│   ├── geo_ingestor.py             # SmartGeoIngestor (native XML KMZ + Excel auto-fixer)
│   ├── geo_auditor.py              # SpatialAuditor (4-stage metric QA/QC + STRtree overlay)
│   └── geo_report_builder.py       # GeoReportBuilder (ReportLab PDF + linked OpenPyXL)
├── tests/
│   └── test_geo_pipeline.py        # Pytest unit test suite validating all core modules
├── .gitignore
├── requirements.txt
└── README.md
```

---

## Quickstart

### 1. Clone & Set Up Environment

```bash
git clone https://github.com/luismartinezfranco96/geoaudit-engine.git
cd geoaudit-engine

python -m venv .venv
# Windows (PowerShell):
.\.venv\Scripts\Activate.ps1
# macOS / Linux:
# source .venv/bin/activate

pip install -r requirements.txt
```

### 2. Regenerate Synthetic Benchmark Data (Optional — Pre-Included in `data/raw/`)

```bash
python src/geo_data_generator.py
```

### 3. Run the CLI Pipeline & Batch Executive Reports

```bash
python src/geo_ingestor.py        # Phase 1: Native KMZ + self-healing Excel ingestion
python src/geo_auditor.py         # Phase 2: Topology QA/QC, overlaps & 5,000-polygon overlay
python src/geo_report_builder.py  # Phase 3: Master Excel (.xlsx) + 10 sample PDF dossiers
```

### 4. Run Automated Unit Tests

```bash
pytest -v
```

### 5. Launch the Interactive Web GIS Dashboard

```bash
streamlit run app/dashboard.py
```

For **Streamlit Community Cloud** deployment, connect this repository and set the main file path to `app/dashboard.py`. The pre-generated Antioquia datasets in `data/raw/` enable zero-configuration demo mode immediately upon deploy.
