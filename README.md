<div align="center">

# 📊 SAD Analytics & Power BI Star Schema Studio

**From any raw CSV / Excel file to statistical insights, forecasts, multi-format executive reports, and self-contained Power BI Star Schema dashboards — in one Python desktop workbench.**

[![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)](https://www.python.org/)
[![Power BI](https://img.shields.io/badge/Power%20BI-PBIR%20v2.0%20%7C%20TOM%201606-F2C811?logo=powerbi&logoColor=black)](#star-schema--46-dax-measures)
[![DAX Measures](https://img.shields.io/badge/DAX%20Measures-46-0D9488)](#complete-46-dax-measure-catalog)
[![Modules](https://img.shields.io/badge/Workspace%20Tabs-13-0F4C81)](#13-tab-analytics--bi-workbench)
[![LOC](https://img.shields.io/badge/Python%20LOC-10%2C803-486581)](#project-structure)
[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)

[Highlights](#-engineering-highlights) ·
[Architecture](#%EF%B8%8F-architecture-pipeline) ·
[13-Tab Workbench](#-13-tab-analytics--bi-workbench) ·
[Star Schema & 46 DAX](#-star-schema--46-dax-measures) ·
[Demos (`bi_exports/`)](#-ready-to-show-demos-bi_exports) ·
[Samples (`samples/`)](#-included-sample-datasets-samples) ·
[Quickstart](#-quickstart)

</div>

---

## ✨ Engineering Highlights

Most Python data tools stop at static `matplotlib` PNGs. **SAD Analytics Studio** acts as a full **BI Compiler & Decision Support System** (`10,803` lines of Python across 4 modules):

- **Programmatic `.pbit` Synthesis (`PBIR v2.0` / `TOM 1606`)**: Compiles a complete Power BI Desktop template directly from Python without proprietary Windows SDKs — compressing each generated Star Schema CSV with raw RFC 1951 Deflate (`zlib wbits=-15`) + Base64 inside Power Query M partitions, paired with 9 pre-wired report pages (`Overview`, `Time and trends`, `Products`, `Customers`, `Stores and channels`, `Online orders`, `Scenarios and currency`, `Details products`, `Tooltip`).
- **Zero-Prompt, Zero-Path-Loss Loading**: Power Query partitions inspect `DataFolder` null-safely (`if DataFolder = null ...`) and fall back eagerly via `try Binary.Buffer(File.Contents(...)) otherwise EmbeddedBin` — so `.pbit` files open immediately ready to show on any machine, even offline.
- **Dependency-Free OpenXML `.xlsx` Compiler**: Builds valid Excel workbooks from scratch using Python's standard library — emitting 6 formal OpenXML `<tablePart>` objects with native Excel date serials (`yyyy-mm-dd`) for one-click upload to **`app.powerbi.com`** or Excel PowerPivot.
- **Single-File Offline Web BI (`.html`)**: Bundles the compacted Star Schema into an interactive 7-page HTML5/SVG dashboard (live slicers, `SUM`/`AVERAGE` KPI toggle, Pareto ABC, decomposition tree, choropleth/bubble maps, What-If sliders) that works straight from disk or GitHub Pages.
- **Geo Canonicalization & OLAP Cleanliness**: Automatically deduplicates case/whitespace noise in geographic labels (`AUSTRIA`/`austria` → `Austria`, `IASI`/`BucureSti` → canonical Title Case) and enforces direct `1 -> *` dimension-to-fact relationships so matrix hierarchies never repeat grand totals across rows.

---

## ⚙️ Architecture Pipeline

```mermaid
flowchart LR
    A["Raw Dataset<br/>(CSV / TSV / Excel)"] --> B["Ingestion & Type Coercion<br/>(UTF-8/CP1252 + Day-First + Currency)"]
    B --> C["Semantic Role Guesser &<br/>Geo Canonicalizer"]
    C --> D["13-Tab Desktop Workbench<br/>(EDA, Holt-Winters, Apriori, SQL, AI)"]
    C --> E["Star Schema Engine<br/>(Fact + 4 Dims + FX + 46 DAX)"]

    D --> F["Analytical Exports<br/>(PDF / DOCX / PPTX / XLSX / SQLite)"]
    D --> G["Geo Maps<br/>(Leaflet Cluster & Heatmaps)"]
    E --> H["Power BI Desktop (.pbit)<br/>(Base64+Deflate M + PBIR v2.0)"]
    E --> I["Power BI Web / PowerPivot (.xlsx)<br/>(OpenXML Tables + Serial Dates)"]
    E --> J["Standalone Web BI (.html)<br/>(7 Interactive Pages + What-If)"]
```

---

## 🧭 13-Tab Analytics & BI Workbench

Built in Tkinter (`proiect_sad.py`) with live chart pinning so visuals from any analytical tab can be curated into final multi-format reports:

| # | Tab | What It Does | Core Stack |
|---:|---|---|---|
| 1 | **Data** | Multi-encoding CSV/Excel loader (`utf-8-sig`, `utf-16`, `cp1252`, `latin-1`), schema inspection, missing-value & KPI profiling | `pandas`, `numpy` |
| 2 | **Charts** | Interactive exploratory plotting + automatic gallery generation based on semantic column roles | `matplotlib` |
| 3 | **Mapping** | Semantic role overrides (date, delivery date, revenue, cost, profit, quantity, category, customer, region, city, country) | Custom profiler |
| 4 | **Time Series** | Temporal aggregation, YoY / MoM / rolling dynamics, and event-marker overlays (e.g., [evenimente_vinuri.csv](samples/evenimente_vinuri.csv)) | `pandas`, `matplotlib` |
| 5 | **Forecast** | Forward demand/revenue forecasting using **Holt-Winters** (`ExponentialSmoothing` damped trend + additive seasonality) & Linear trend | `statsmodels` |
| 6 | **Pivot** | Dynamic multi-dimensional pivot tables (`SUM`, `AVG`, `COUNT`, `MIN`, `MAX`) with one-click export | `pandas` |
| 7 | **Associations** | Market Basket Analysis generating frequent itemsets and association rules (support, confidence, lift) | `mlxtend` (`apriori`) |
| 8 | **What-if** | Sensitivity modeling, price/volume scenario testing, and break-even simulations | `numpy` |
| 9 | **Ask AI** | Natural-language dataset Q&A and automated executive narrative drafting via local **Ollama** or any OpenAI-compatible endpoint | HTTP REST (`/api/chat`, `/v1/chat/completions`) |
| 10 | **SQL** | Execute arbitrary `SELECT` queries directly against the active DataFrame inside an ephemeral in-memory database | `sqlite3` (`:memory:`) |
| 11 | **Export & Report** | Assemble pinned charts, tables, and AI narrative into styled **PDF**, **DOCX**, **PPTX**, **HTML**, **Markdown**, **XLSX**, **JSON**, and **SQLite** | `reportlab`, `python-docx`, `python-pptx`, `openpyxl` |
| 12 | **Filtered Exports & Map** | Interactive slicing + styled Excel exports with native charts & trendline $R^2$ + offline geo cache + Leaflet HTML maps | `filtered_exports.py`, `geopy`, `Leaflet` |
| 13 | **BI Dashboard** | Live Star Schema inspector, 6 KPI cards (`SUM`/`AVERAGE`), 7 interactive pages, and `.pbit` / `.xlsx` / `.html` exporters | `bi_dashboard.py` |

---

## ⭐ Star Schema & 46 DAX Measures

Every dataset (including wide time-series tables like [`AusWineSales.csv`](samples/AusWineSales.csv), which is automatically melted into fact lines) is compiled into a clean **1-to-Many (`1 -> *`) Star Schema**:

```mermaid
erDiagram
    Dim_Customers ||--o{ Fact_Sales : "CustomerKey"
    Dim_Products ||--o{ Fact_Sales : "ProductKey"
    Dim_Stores ||--o{ Fact_Sales : "StoreKey"
    Dim_Date ||--o{ Fact_Sales : "Order Date (Active)"
    Dim_Date ||..o{ Fact_Sales : "Delivery Date (USERELATIONSHIP)"

    Fact_Sales {
        int Order_Number
        int Line_Item
        date Order_Date FK
        date Delivery_Date FK
        int CustomerKey FK
        int StoreKey FK
        int ProductKey FK
        int Quantity
        string Currency_Code
        double Revenue_USD
        double Cost_USD
        double Profit_USD "DAX"
        string Channel "DAX"
        int Delivery_Days "DAX"
        string Delivery_Bucket "DAX"
    }
    Dim_Customers {
        int CustomerKey PK
        string Name
        string Gender
        string Continent "Continent"
        string Country "Country"
        string State "StateOrProvince"
        string City "City"
        int Age "DAX"
        string Customer_Segment "DAX (RFM/VIP)"
    }
    Dim_Products {
        int ProductKey PK
        string Category
        string Subcategory
        string Brand
        string Product_Name
        double Unit_Price_USD
        double Unit_Cost_USD
        string Price_Tier "DAX"
        double Unit_Margin_Pct "DAX"
    }
    Dim_Stores {
        int StoreKey PK "0 = Online"
        string Country "Country"
        string State "StateOrProvince"
        int Square_Meters
        string Store_Label "DAX"
    }
    Dim_Date {
        date Date PK "Full Years Jan1-Dec31"
        int Year
        string Quarter
        string Month
        string Year_Month
        string Weekday
    }
```

> **Model Support Tables**: `Exchange_Rates` (daily rates for `USD`, `EUR`, `RON`, `GBP`, `CAD`, `AUD`), `Currency Selector`, `Growth Target` (`GENERATESERIES(0, 0.5, 0.01)`), `Metric` (field parameter), and `_Measures`.
>
> **OLAP Design Integrity**: Geographic (`Continent Hierarchy`: `Continent → Country → State → City`), product (`Category Ierarhie`), store (`State Ierarhie`), and calendar (`Year Ierarhie`) hierarchies all sit on dimensions with direct `1 -> *` relationships to `Fact_Sales` — preventing Cartesian total repetition when expanding Matrix `+/-` levels.

<details>
<summary><b>📐 Null-Safe Embedded Power Query M Partition Pattern (inside generated <code>.pbit</code>)</b></summary>

```powerquery
let
  EmbeddedBin = Binary.Decompress(Binary.FromText("...", BinaryEncoding.Base64), Compression.Deflate),
  FolderRaw = if DataFolder = null then "" else Text.Trim(Text.From(DataFolder)),
  CleanFolder = Text.TrimEnd(Text.Trim(FolderRaw, Character.FromNumber(34)), {"\", "/"}),
  SursăBin = if CleanFolder <> "" then (try Binary.Buffer(File.Contents(CleanFolder & "\Sales.csv")) otherwise EmbeddedBin) else EmbeddedBin,
  Sursă = Csv.Document(SursăBin, [Delimiter = ",", Columns = 11, Encoding = 65001, QuoteStyle = QuoteStyle.Csv]),
  #"Anteturi promovate" = Table.PromoteHeaders(Sursă, [PromoteAllScalars = true]),
  #"Tipuri setate" = Table.TransformColumnTypes(#"Anteturi promovate", {...}, "en-US")
in
  #"Tipuri setate"
```

</details>

<details>
<summary><b>📊 Complete 46 DAX Measure Catalog (<code>_Measures</code>)</b></summary>

| Group | Measures |
|---|---|
| **Core & Cascade KPIs (SUM)** | `Total Revenue`, `Total Cost`, `Total Profit`, `Profit Margin %`, `Units`, `Orders`, `Order Lines`, `Active Customers`, `Avg Order Value`, `Avg Units per Order`, `Avg Revenue per Customer`, `Largest Order`, `Smallest Order`, `Customers in Selection`, `VIP Customers` |
| **KPI Verification & AVERAGE Mode** | `Avg Revenue per Line`, `Avg Cost per Line`, `Avg Profit per Line`, `Avg Revenue Target (AVG)`, `KPI Status (AVG)`, `Profit Verification Diff` (`[Total Profit] - SUM(Fact_Sales[Profit USD])`) |
| **Time Intelligence** | `Revenue YTD`, `Revenue PY`, `Revenue YoY %`, `Revenue Delta vs PY`, `Revenue Prev Month`, `Revenue MoM %`, `Revenue Rolling 3M`, `Revenue by Delivery Date` |
| **Channels & Logistics** | `Online Revenue`, `In-store Revenue`, `Online Share %`, `Revenue per m2`, `Active Stores`, `Avg Delivery Days`, `Max Delivery Days`, `On-time Delivery %` |
| **Pareto ABC, Targets & Currency** | `Cumulative Revenue %`, `ABC Class`, `Revenue Target`, `Target Gap`, `KPI Color`, `KPI Status`, `Selected Currency`, `Revenue (Selected Currency)`, `Overview Title` (+ `Growth Target[Valoarea Growth Target]`) |

</details>

---

## 🎯 Ready-to-Show Demos (`bi_exports/`)

Open any deliverable directly without needing to run Python first:

| Dataset Demo | Power BI Desktop | Power BI Web / Excel | Browser BI (Offline) | Verified Control KPIs (`SUM` / `AVERAGE`) |
|---|---|---|---|---|
| **Superstore Retail** (`9,994` lines, `2014–2018`, `USD`) | [Superstore_BI_Dashboard.pbit](bi_exports/Superstore_BI_Dashboard.pbit) ([Star Schema CSVs + DAX](bi_exports/Superstore_BI_Dashboard_star_schema/README_PowerBI_StarSchema_DAX.md)) | [Superstore_PowerBI_Web_StarSchema.xlsx](bi_exports/Superstore_PowerBI_Web_StarSchema.xlsx) | [Superstore_BI_Dashboard.html](bi_exports/Superstore_BI_Dashboard.html) | Revenue: `$2,297,200.86` (`$229.86`/line) · Profit: `$286,397.02` (`12.5%`) · Orders: `5,009` |
| **Vânzări Vinuri (RO)** (`446` lines, `2024–2026`, `RON`) | [Vanzari_Vinuri_BI_Dashboard.pbit](bi_exports/Vanzari_Vinuri_BI_Dashboard.pbit) ([Star Schema CSVs + DAX](bi_exports/Vanzari_Vinuri_BI_Dashboard_star_schema/README_PowerBI_StarSchema_DAX.md)) | [Vanzari_Vinuri_PowerBI_Web_StarSchema.xlsx](bi_exports/Vanzari_Vinuri_PowerBI_Web_StarSchema.xlsx) | [Vanzari_Vinuri_BI_Dashboard.html](bi_exports/Vanzari_Vinuri_BI_Dashboard.html) | Revenue: `106,988.58 RON` (`239.88 RON`/line) · Profit: `40,789.85 RON` (`38.1%`) · Orders: `220` |
| **Executive PDF Report** | — | — | — | [Data_Analysis_Report_Vanzari_Vinuri.pdf](bi_exports/Data_Analysis_Report_Vanzari_Vinuri.pdf) (multi-chart PDF export) |

> **💡 Live Interactive Demo Tip**: Enable **GitHub Pages** (`Settings -> Pages -> Deploy from branch: main / root`) to open `https://<your-username>.github.io/<repo>/bi_exports/Superstore_BI_Dashboard.html` and `.../Vanzari_Vinuri_BI_Dashboard.html` live in any browser.

---

## 📂 Included Sample Datasets (`samples/`)

| File | Shape | Ideal For Testing |
|---|---:|---|
| [samples/Superstore sales dataset.csv](samples/Superstore%20sales%20dataset.csv) | `9,994 × 21` | Full retail Star Schema, multi-year YoY/YTD (`2014–2017`), Pareto ABC, ship-date logistics, US regional maps |
| [samples/vanzari_vinuri_tema2.csv](samples/vanzari_vinuri_tema2.csv) | `446 × 9` | Romanian wine sales (`RON`), synthetic customer profiles, regional RO hubs, PDF/HTML/Power BI showcase |
| [samples/AusWineSales.csv](samples/AusWineSales.csv) | `187 × 4` | **Forecast** (Holt-Winters seasonality) + automatic wide-to-long Star Schema melting (`Red`, `Sparkling`, `Sweetwhite`) |
| [samples/evenimente_vinuri.csv](samples/evenimente_vinuri.csv) | `7 × 2` | Time-series event annotations overlay (`2024–2025` campaign milestones) |
| [samples/EU27_2023_Merged_Data.xlsx](samples/EU27_2023_Merged_Data.xlsx) | `27 × 8` | Macroeconomic clustering, EU-27 choropleth / geo mapping (`HDI`, inflation, poverty risk, welfare regimes) |

---

## 🚀 Quickstart

### Prerequisites
- **Python 3.10+** (verified on Python 3.13 / Windows, Tkinter included in standard Windows/macOS installers; on Debian/Ubuntu install `python3-tk`)
- Optional: **Microsoft Power BI Desktop** (to open `.pbit` templates interactively and save `.pbix` snapshots)
- Optional: **Ollama** running locally on `http://localhost:11434` (for the **Ask AI** tab & automated narrative summaries)

### Install & Launch

```bash
git clone https://github.com/<your-username>/<your-repo>.git
cd <your-repo>

python -m venv .venv
# Windows:
.venv\Scripts\activate
# Linux / macOS:
# source .venv/bin/activate

pip install -r requirements.txt
python proiect_sad.py
```

1. Click **Open file...** and pick any dataset in [`samples/`](samples/).
2. Explore **Charts**, **Time Series**, **Forecast**, **Pivot**, **Associations**, **What-if**, **SQL**, or **Filtered Exports & Map**.
3. Switch to the **BI Dashboard** tab to slice KPIs (`SUM` vs. `AVERAGE`, currency conversion, What-If growth) and export `.pbit`, `.xlsx`, or `.html`.

---

## 📁 Project Structure

```text
.
├── proiect_sad.py              # 3,807 LOC — Tkinter GUI & 13 analytical/BI workspace tabs
├── bi_dashboard.py             # 3,774 LOC — Star Schema builder, 46 DAX engine, .pbit / .xlsx / .html compilers
├── exporters.py                # 1,958 LOC — Multi-format report engine (PDF, DOCX, PPTX, XLSX, HTML, MD, JSON, SQLite)
├── filtered_exports.py         # 1,264 LOC — Filtered Excel chart/trendline exporter + Leaflet geo maps & RO geo cache
├── requirements.txt            # Core & optional Python dependencies
├── LICENSE                     # MIT License
├── assets/
│   └── base_template.pbit      # Sanitized PBIR v2.0 / TOM 1606 template shell
├── samples/                    # 5 curated datasets (CSV & XLSX)
└── bi_exports/                 # Ready-to-show .pbit, .xlsx, .html, Star Schema CSVs & PDF report
```

---

## 📄 License

Distributed under the [MIT License](LICENSE).
