# SAD Analytics & Automated Power BI Star Schema Studio

A desktop **Decision Support System (DSS / SAD)** and **Business Intelligence Workbench** built in Python (Tkinter, pandas, matplotlib, OpenXML/TOM). It turns any tabular CSV/Excel dataset into statistical diagnostics, time-series forecasts, Market Basket rules, geospatial maps, formatted executive reports, and **self-contained Power BI Desktop (`.pbit`), Power BI Service/PowerPivot (`.xlsx`), and offline interactive Web BI (`.html`) dashboards**.

---

## Key Capabilities

### 1. Automated Star Schema & Power BI Engine (`bi_dashboard.py`)
- **Semantic Auto-Mapping & Cleaning**: Detects order dates, delivery dates, revenue, cost, profit, price, quantity, product hierarchies, customer segments, and geo columns (`Country`, `State`, `City`) with automatic case/whitespace canonicalization.
- **Clean OLAP Star Schema (`1 -> *`)**: Builds `Fact_Sales`, `Dim_Customers`, `Dim_Products`, `Dim_Stores`, `Dim_Date` (full calendar years `Jan 1 – Dec 31`), and `Exchange_Rates` with direct `1 -> *` relationships to `Fact_Sales` and 4 drill-down hierarchies (`Continent Hierarchy`, `Category Ierarhie`, `State Ierarhie`, `Year Ierarhie`).
- **46 DAX Measures (`_Measures`)**:
  - Cascaded KPIs (`Total Revenue` / `Total Cost` -> `Total Profit` -> `Profit Margin %`), tutorial verification checks (`Profit Verification Diff`), and `SUM` vs. `AVERAGE` KPI comparison (`Avg Revenue per Line`, `Avg Profit per Line`, `Avg Revenue Target (AVG)`).
  - Time Intelligence (`TOTALYTD`, `SAMEPERIODLASTYEAR`, MoM %, Rolling 3M, `USERELATIONSHIP` on `Delivery Date`).
  - Pareto ABC analysis, Online vs. Store logistics, What-If (`Growth Target`), and multi-currency conversion (`USD`, `EUR`, `RON`, `GBP`, `CAD`, `AUD`).
- **Multi-Target BI Exporters**:
  - **Power BI Desktop Template (`.pbit`, PBIR v2.0 / TOM 1606)**: Embeds Base64+Deflate CSV payloads directly inside the Power Query M partitions (`EmbeddedBin` with automatic `try Binary.Buffer(...) otherwise EmbeddedBin` fallback and zero parameter dialogs on open) + 9 pre-wired report pages (`Overview`, `Time and trends`, `Products`, `Customers`, `Stores and channels`, `Online orders`, `Scenarios and currency`, `Details products`, `Tooltip`).
  - **Power BI Web & Excel PowerPivot (`.xlsx`)**: Dependency-free OpenXML generator producing 6 formal Excel Tables with native Excel serial date columns (`yyyy-mm-dd`) and a guided DAX reference sheet for direct upload to `app.powerbi.com`.
  - **Offline Single-File Web BI Dashboard (`.html`)**: 7 interactive pages, live slicers, `SUM`/`AVERAGE` toggle, Pareto ABC, decomposition tree, and choropleth/geo distribution.

### 2. Exploratory Analytics, Forecasting & Document Automation (`proiect_sad.py`, `exporters.py`, `filtered_exports.py`)
- Interactive GUI (`Tkinter` + `Matplotlib`): Descriptive EDA, Pivot/Summary matrices, Hypothesis Testing, Forecasting, Apriori Market Basket analysis, and Local AI Assistant integration (`Ollama` / OpenAI-compatible endpoints — bring your own endpoint/key).
- Exports: Conditional-formatted Excel workbooks (`.xlsx`), geospatial cluster/heatmap HTML (`Leaflet` / `Plotly`), and publication-ready multi-chart **PDF / DOCX / PPTX** analytical reports.

---

## Project Structure

```text
.
├── proiect_sad.py              # Main Tkinter Desktop Application (EDA, Analytics, BI UI)
├── bi_dashboard.py             # Star Schema Builder, 46 DAX Engine, PBIT/XLSX/HTML Generators
├── exporters.py                # PDF / DOCX / PPTX / Analytical Excel Report Exporters
├── filtered_exports.py         # Filtered Tabular Exports & Geospatial Maps (Leaflet / Geo Cache)
├── requirements.txt            # Python Dependencies
├── assets/
│   └── base_template.pbit      # Sanitized PBIR v2.0 / TOM 1606 Power BI Template Base
├── samples/                    # Sample Datasets ready to load in the app
│   ├── Superstore sales dataset.csv
│   ├── vanzari_vinuri_tema2.csv
│   ├── AusWineSales.csv
│   ├── evenimente_vinuri.csv
│   └── EU27_2023_Merged_Data.xlsx
└── bi_exports/                 # Ready-to-Show Standalone Demos
    ├── Superstore_BI_Dashboard.pbit
    ├── Superstore_PowerBI_Web_StarSchema.xlsx
    ├── Superstore_BI_Dashboard.html
    ├── Superstore_BI_Dashboard_star_schema/
    ├── Vanzari_Vinuri_BI_Dashboard.pbit
    ├── Vanzari_Vinuri_PowerBI_Web_StarSchema.xlsx
    ├── Vanzari_Vinuri_BI_Dashboard.html
    ├── Vanzari_Vinuri_BI_Dashboard_star_schema/
    └── Data_Analysis_Report_Vanzari_Vinuri.pdf
```

---

## Quickstart

### Prerequisites
- Python **3.10+** (tested on Windows / Python 3.13)

### Install & Run
```bash
pip install -r requirements.txt
python proiect_sad.py
```

1. Click **Open file...** and select any dataset from [`samples/`](samples/).
2. Explore statistics, pivots, forecasts, or switch directly to the **BI Dashboard** tab.
3. Click **Export Power BI (.pbit)...**, **Power BI Web (.xlsx)...**, or **Export Web BI (.html)...** to generate self-contained dashboards for your dataset.

---

## Ready-to-Show Demos (`bi_exports/`)

- **Power BI Desktop**: Double-click [`bi_exports/Superstore_BI_Dashboard.pbit`](bi_exports/Superstore_BI_Dashboard.pbit) or [`bi_exports/Vanzari_Vinuri_BI_Dashboard.pbit`](bi_exports/Vanzari_Vinuri_BI_Dashboard.pbit) — embedded Star Schema tables load automatically with zero file-path prompts (`File -> Save As (.pbix)` to save a cached `.pbix` snapshot).
- **Power BI Service / Excel PowerPivot**: Upload [`bi_exports/Superstore_PowerBI_Web_StarSchema.xlsx`](bi_exports/Superstore_PowerBI_Web_StarSchema.xlsx) or [`bi_exports/Vanzari_Vinuri_PowerBI_Web_StarSchema.xlsx`](bi_exports/Vanzari_Vinuri_PowerBI_Web_StarSchema.xlsx) directly to [`app.powerbi.com`](https://app.powerbi.com).
- **Zero-Install Browser Demo**: Open [`bi_exports/Superstore_BI_Dashboard.html`](bi_exports/Superstore_BI_Dashboard.html) or [`bi_exports/Vanzari_Vinuri_BI_Dashboard.html`](bi_exports/Vanzari_Vinuri_BI_Dashboard.html) in any browser (tip: enable **GitHub Pages** on this repository to preview both HTML dashboards live!).
- **Executive PDF Report**: See [`bi_exports/Data_Analysis_Report_Vanzari_Vinuri.pdf`](bi_exports/Data_Analysis_Report_Vanzari_Vinuri.pdf).

---

## License

Released under the [MIT License](LICENSE).
