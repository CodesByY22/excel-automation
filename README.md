# SheetFlow

**From scattered spreadsheets to actionable insights.**

SheetFlow is a lightweight, client-ready Excel and business data automation platform built with **Python, Streamlit, Pandas, OpenPyXL, and Altair**. It helps small businesses and freelancers combine spreadsheets, validate columns, clean inconsistent data safely, uncover deterministic business insights, and export polished multi-sheet Excel reports — with zero paid AI APIs or external data transmission.

---

## Product Features

- **Modern Multi-Page Workspace** — Clean light and dark design system with sidebar navigation (`Overview`, `New Workspace`, `Data Preview`, `Data Cleaning`, `Analytics`, `Export Report`, `Help & Documentation`).
- **Safe Multi-File Ingestion** — Upload multiple `.xlsx`, `.xlsm` (data-only; macros never run), and `.csv` files with:
  - Configurable size and file limits (`config.py`)
  - SHA-256 duplicate-upload prevention and ZIP decompression safety checks
  - Worksheet selection and automatic Excel header-row detection for formatted/banner sheets
  - CSV encoding and delimiter auto-detection with manual override
  - Leading-zero identifier preservation (`Order ID`, `SKU`, `ZIP`, `Phone`, etc.)
  - Original source file and worksheet tracking on every row
- **Intelligent Column Mapping** — Suggests role matches (e.g., `Client → Customer Name`, `Total Amount → Revenue`) with confidence ratings and ambiguity notes. Users always confirm or override mappings.
- **Data Preview & Profiling** — Searchable, sortable, paginated explorer with column data types, missing-value percentages, unique counts, and numeric summaries.
- **Non-Destructive Data Cleaning** — Every operation is opt-in, shows an impact preview before applying, requires confirmation for destructive actions, records a full **Transformation History**, and supports **Undo Last Step** and **Reset to Original**:
  - Exact duplicate removal (ignores source-file metadata so cross-file copies are detected)
  - Key-column duplicate removal (warns when only `Order ID` is selected to protect multi-line orders)
  - Missing-value handling (never silently replaces missing financial values with zero)
  - Whitespace trimming, case normalization, numeric/date standardization
  - Column renaming, data type conversion, column removal, row filtering, and invalid-value/refund inspection
- **Truthful Business Analytics & Insights** — Dynamic filters (`Date Range`, `Product`, `Category`, `Customer`, `Branch`, `Payment Method`, `Source File`), accurate KPIs (Revenue, Orders, Quantity, AOV, Unique Customers, Best-Selling Product, Gross Profit, Gross Margin %, Net Profit when expenses exist, Outstanding Payments, Low-Stock Products), interactive Altair charts, and deterministic traceable insights. Unavailable metrics are clearly labeled rather than fabricated.
- **Executive-Grade Excel Export** — Generates validated multi-sheet `.xlsx` workbooks (`Executive Summary`, `Detailed Data` as native Excel Tables, `Sales Analysis`, `Product Performance`, `Customer Analysis`, `Sales Trends`, `Data Quality`, `Duplicate Review`, `Cleaning History`, `Validation Log`) with INR (`₹`) and multi-currency formatting, live `=SUM(...)` formulas, conditional formatting, native charts, print layout setup, and formula-injection protection.

---

## Screenshots

Add screenshots captured from your running app into a `docs/screenshots/` folder and uncomment the image links below:

| Screen | Description |
| :--- | :--- |
| **Overview & Landing** | Clean welcome screen, 5-step workflow bar, and one-click demo launcher |
| **New Workspace** | Multi-file upload table, sheet/CSV controls, and intelligent column mapping |
| **Data Cleaning** | Exact duplicates vs multi-line orders, impact preview, undo & audit trail |
| **Analytics Dashboard** | INR KPI grid, interactive charts, profitability & actionable insights (Light & Dark mode) |
| **Export Report Center** | Customizable worksheets, currency options, and verified `.xlsx` download |

```markdown
<!-- Once you add PNGs to docs/screenshots/, uncomment to display on GitHub:
![SheetFlow Overview](docs/screenshots/overview.png)
![SheetFlow Data Cleaning](docs/screenshots/cleaning.png)
![SheetFlow Analytics](docs/screenshots/analytics.png)
![SheetFlow Dark Mode](docs/screenshots/dark-mode.png)
-->
```

---

## Technology Stack

| Layer | Technology |
| :--- | :--- |
| **Language** | Python 3.10+ (tested on Python 3.13) |
| **Web Interface** | Streamlit (`>=1.50.0,<2.0.0`) |
| **Data Processing** | Pandas (`>=2.2.0,<4.0.0`) |
| **Excel Generation & Parsing** | OpenPyXL (`>=3.1.2,<4.0.0`) |
| **Interactive Charts** | Altair (`>=5.0.0,<7.0.0`) |
| **Testing** | Python `unittest` & Streamlit `AppTest` |

---

## Project Structure

```text
excel-automation/
├── app.py                   # Entry point, session state & sidebar navigation
├── config.py                # Centralized branding, theme tokens, currencies & limits
├── processor.py             # Backward-compatible facade
├── report_builder.py        # Backward-compatible facade
├── generate_samples.py      # Starter sample generator (sample_data/)
├── run_local.bat            # Windows one-click local launcher
├── requirements.txt         # Reproducible runtime dependencies
├── .gitignore               # Excludes venv, secrets, root spreadsheets, media & temp files
├── .streamlit/
│   └── config.toml          # Light theme default, minimal toolbar, telemetry disabled
├── sheetflow/
│   ├── utils.py             # Formula-injection protection, SHA-256, INR formatting & parsing
│   ├── ingestion.py         # XLSX/XLSM/CSV ingestion, header detection & leading-zero protection
│   ├── mapping.py           # Intelligent column mapping & confidence scoring
│   ├── validation.py        # Schema validation, profiling, duplicate & invalid-value checks
│   ├── cleaning.py          # Non-destructive cleaning engine & history records
│   ├── analytics.py         # Filtered KPIs, profitability, period comparisons & breakdowns
│   ├── insights.py          # Deterministic, traceable business insights
│   ├── reports.py           # OpenPyXL executive report & dataset exporter
│   ├── demo.py              # Fictional Verdant Home & Supply Co. demo generator
│   └── ui/
│       ├── styles.py        # Light/Dark CSS tokens & inline SVG icons
│       ├── components.py    # Brand lockup, topbar, stepper, KPI cards & privacy notice
│       └── pages.py         # All 7 workspace pages
├── demo_data/               # Pre-generated fictional demo spreadsheets + expected_metrics.json
├── sample_data/             # Starter sample spreadsheets
├── tests/
│   └── test_sheetflow.py    # Comprehensive QA test suite
└── test_core.py             # Backward-compatibility regression suite
```

---

## Local Installation & Running

### 1. Clone and create a virtual environment

**Windows PowerShell:**
```powershell
git clone <your-repo-url>
cd excel-automation
python -m venv venv
.\venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

**macOS / Linux:**
```bash
git clone <your-repo-url>
cd excel-automation
python3 -m venv venv
source venv/bin/activate
pip install -r requirements.txt
```

### 2. Start SheetFlow

**Windows (one-click):** Double-click `run_local.bat`.

**Windows PowerShell (direct without activating):**
```powershell
.\venv\Scripts\python.exe -m streamlit run app.py
```

**Activated environment:**
```bash
streamlit run app.py
```

*(Note: Running plain `streamlit run app.py` without activating `venv` may invoke a global Python installation missing `openpyxl`.)*

---

## Built-in Fictional Demo Dataset

No setup or external download is required. Click **Try Demo Dataset** on the Overview page (or **Load Demo Dataset** inside **New Workspace**) to load **Verdant Home & Supply Co.** from `demo_data/`:

- `verdant_mumbai_oct_2026.xlsx` — Multi-sheet Excel workbook, leading-zero IDs, blank customer, whitespace/case quirks, 1 exact duplicate
- `verdant_bengaluru_nov_2026.csv` — `DD-MM-YYYY` dates, blank revenue, 1 refund, 1 exact duplicate
- `verdant_delhi_dec_2026.xlsx` — Renamed columns (`Client`, `Total Amount`, `Invoice Date`), 1 cross-file duplicate
- `verdant_operating_expenses_q4.xlsx` — Separate expenses file enabling **Net Profit**
- `verdant_inventory_snapshot.xlsx` — Separate inventory file enabling **Low-Stock Products**

Expected metrics after removing exact duplicates (`demo_data/expected_metrics.json`):
- Raw rows: **112** → Exact duplicates: **3** → Clean rows: **109** across **85** unique orders
- Total Revenue: **₹6,09,047.00**
- Gross Profit: **₹2,53,857.00** (paired revenue + cost rows)
- Operating Expenses: **₹94,500.00**
- Net Profit: **₹1,59,357.00**
- Low-stock products (`≤ 15` units): **5**

---

## Deploying to Streamlit Community Cloud

1. Push this project to a **GitHub** repository (`.gitignore` already excludes `venv/`, `.env`, `.streamlit/secrets.toml`, root-level ad-hoc spreadsheets, and large `.mp4`/`.webm` recordings).
2. Go to [share.streamlit.io](https://share.streamlit.io) and sign in with GitHub.
3. Click **Create app** (or **New app**).
4. Select your **Repository**, **Branch** (`main`), and set **Main file path** to `app.py`.
5. Click **Deploy**. Streamlit Community Cloud automatically installs `requirements.txt` and applies `.streamlit/config.toml`.

*(No secrets, API keys, or environment variables are required.)*

---

## Running Tests

```powershell
.\venv\Scripts\python.exe -m unittest discover -s tests -v
.\venv\Scripts\python.exe -m unittest -v test_core.py
```

---

## Privacy, Security & Limitations

- **Local vs. Cloud Processing:** When run **locally**, files never leave your machine. When hosted on a **public Streamlit Community Cloud** URL, spreadsheets are processed inside temporary session memory on shared cloud infrastructure — do **not** upload confidential customer data to public demo links.
- **No external APIs or telemetry:** `gatherUsageStats = false` is set in `.streamlit/config.toml`, and all analytics/insights are deterministic.
- **Untrusted inputs:** Macro-enabled `.xlsm` files are read strictly in data-only mode (macros never execute), ZIP containers are checked against extreme decompression ratios, and spreadsheet formula injection is neutralized on CSV/Excel export.
- **Legacy `.xls` files:** Binary `.xls` format is unsupported without extra drivers; re-save as `.xlsx` or `.csv`.
- **Resource limits:** Default limits are **25 MB/file** and **20 files/workspace** (configurable in `config.py`).

---

## Customizing for Clients

Edit [config.py](config.py) to update the product name, tagline, default currency (`INR`, `USD`, `EUR`, `GBP`), color palette, or file limits in one place.
