# Offline Bank Statement Extractor

A **100% offline** Python tool that parses, categorizes, reconciles (to `$0.00` / `€0.00` / `US$0.00`), and exports multi-bank account statements into formula-driven Excel workbooks (`.xlsx`), CSVs, and JSON — with built-in **End-of-Year (Dec 31) multi-currency FX conversion**.

Zero cloud APIs, zero network calls at runtime: your statements never leave your machine.

---

## Supported Banks & Formats

| Bank | Formats | Accounts Supported |
| :--- | :--- | :--- |
| **Banque Scotia (CAD)** | Digital PDFs | Checking & Credit Card statements (multi-cardholder, duplex page shifts, foreign currency lines) |
| **Société Générale (EUR)** | Digital PDFs + Scanned PDFs (offline RapidOCR) | Checking (`Compte de Particulier`), Savings (`LDD`), embedded card detection (`CARTE X####`), automatic skipping of `Récapitulatif Annuel` & `N°2561` tax forms |
| **Caisse d'Épargne (EUR)** | Digital PDFs (all 3 layout generations, 2017–2026+) | Multi-account PDFs (`Compte de Dépôt`, `Livret A`, `Livret Jeune`, `LDDS`, `PEL`), automatic skipping of `Relevé de frais`, `FGDR` notices & `Courrier` pre-notices |
| **BoursoBank / Boursorama (EUR)** | Digital PDFs | Checking (`Compte Courant`) & Savings (`Livret A`, `LDDS`, `CSL`), embedded card detection (`CB*####`), automatic deduplication & fee/tax recap skipping |
| **Wealthsimple (CAD & USD)** | Monthly statement transaction `.csv` files | Checking (`WK*`), Savings (`WK*`), and Investing (`HQ*` — FHSA/CELIAPP, TFSA, RRSP, CRI/LIRA, Non-Registered), including multi-currency CAD/USD cash ledgers and non-cash corporate events |

---

## Installation & Setup

### Prerequisites
- **Python 3.10+** (tested with Python 3.12)

### 1. Clone the repository
```bash
git clone https://github.com/squirlito23/bank-statement-extractor.git
cd bank-statement-extractor
```

### 2. Create a virtual environment and install dependencies
**Windows (PowerShell):**
```powershell
python -m venv .venv
.\.venv\Scripts\pip install -r requirements.txt
```

**macOS / Linux:**
```bash
python3 -m venv .venv
./.venv/bin/pip install -r requirements.txt
```

> **Offline OCR Note:** `rapidocr-onnxruntime` bundles its ONNX OCR models locally inside `.venv`. Once installed, the tool runs **100% offline** with no internet connection required.

---

## How to Run

You can pass **any combination** of folders, individual `.pdf` / `.csv` files, and `.zip` archives. Duplicate statements across folders/zips are automatically deduplicated.

### Option 1 — Drag & Drop (Windows Explorer)
Drag any statement folder, `.pdf`, `.csv`, or `.zip` directly onto **`extract.bat`**.

### Option 2 — PowerShell Wrapper (Windows)
```powershell
# Single bank folder (e.g., Banque Scotia or Wealthsimple CSVs)
.\extract.ps1 "C:\path\to\Scotia_Statements"
.\extract.ps1 "C:\path\to\Wealthsimple_CSVs"

# Multiple folders / archives together (auto-generates per-bank + Regrouped EOY-FX view)
.\extract.ps1 `
    "C:\path\to\Scotia_Statements" `
    "C:\path\to\SG_Statements.zip" `
    "C:\path\to\Caisse_Epargne_Statements" `
    "C:\path\to\Wealthsimple_CSVs" `
    -BaseCurrency CAD

# Digital PDFs & CSVs only (skip offline OCR on scanned PDFs for faster runs)
.\extract.ps1 "C:\path\to\statements" -NoOcr

# Custom output directory
.\extract.ps1 "C:\path\to\statements" -Output "C:\path\to\BankExports"

# Convert to EUR / USD / GBP with an optional EOY FX rate override
.\extract.ps1 "C:\path\to\statements" -BaseCurrency EUR -FxRate "2026:EUR/CAD=1.62"
```

### Option 3 — Python CLI (Windows / macOS / Linux)
```bash
# Single folder or archive
.venv/bin/python extract_statements.py /path/to/statements

# Multi-bank regrouped run converted to CAD at Dec 31 EOY FX rates
.venv/bin/python extract_statements.py \
    /path/to/scotia \
    /path/to/sg_archive.zip \
    /path/to/caisse_epargne \
    /path/to/wealthsimple \
    --base-currency CAD \
    --output ./output/all_banks

# Skip scanned-PDF OCR
.venv/bin/python extract_statements.py /path/to/statements --no-ocr

# Override specific EOY FX rate(s) or provide a custom fx_rates.json
.venv/bin/python extract_statements.py /path/to/statements \
    --base-currency USD \
    --fx-rate 2026:EUR/CAD=1.6250 \
    --fx-file ./my_fx_rates.json
```

### CLI Options Reference
| Python CLI Flag | PowerShell Flag | Description |
| :--- | :--- | :--- |
| `inputs` (positional) | `Inputs` | One or more folders, `.pdf`, `.csv`, or `.zip` paths |
| `-o, --output <DIR>` | `-Output <DIR>` | Output folder (default: `output/run_<timestamp>/`) |
| `-b, --base-currency <CCY>` | `-BaseCurrency <CCY>` | Target currency (`CAD`, `EUR`, `USD`, `GBP`) for the Regrouped EOY-FX workbook |
| `--no-ocr` | `-NoOcr` | Skip scanned image PDFs (digital PDFs & CSVs only) |
| `--fx-file <PATH>` | `-FxFile <PATH>` | Custom EOY FX rates JSON file (defaults to bundled `fx_rates.json`) |
| `--fx-rate <YR:PAIR=VAL>` | `-FxRate <...>` | Override an EOY FX rate (repeatable), e.g. `2026:EUR/CAD=1.62` |

---

## Multi-Currency Regrouped View & Offline EOY FX

- Whenever **`--base-currency`** is provided — or whenever **2+ banks/currencies** are imported together — the tool generates **`Regrouped_All_Accounts_<BASE>_<Years>.xlsx`** and **`regrouped_combined_<BASE>.csv`**.
- **Interactive Base-Currency Switcher:** Open `Regrouped Summary` in Excel or Google Sheets and change cell **`B3`** (`CAD`, `EUR`, `USD`, or `GBP`). Every transaction, bank summary, yearly table, and category breakdown recalculates live using the editable **`FX Rates`** tab (`2010–2026` Dec 31 closing rates bundled in `fx_rates.json`).

---

## Outputs Generated

Inside `output/run_<timestamp>/` (or your `--output` folder):
- **`<Bank>_Statements_<Years>.xlsx`** — Multi-tab Excel workbook with live formulas (`SUMIF`/`SUMIFS`/`COUNTIF`/`SUM`):
  - `Summary`: Dashboard by Channel/Card, Year, and Category
  - `Combined`: All transactions chronologically with frozen headers & AutoFilter
  - Per-account tabs (`Checking`, `Card Account`, `Savings`, `Investing`) with dedicated breakdowns
  - Per-card tabs (`Card *1234`, `Card X1234`, etc.)
  - `Reconciliation`: Statement-by-statement `$0.00` / `€0.00` / `US$0.00` audit table (`OK`, `GAP NOTE`, or `REVIEW`)
- **`csv/`** — `combined.csv` plus one CSV per account/channel
- **`reconciliation_report.csv`** — Machine-readable audit report
- **`extracted.json`** — Complete structured JSON backup

> **Google Sheets Tip:** Upload any generated `.xlsx` to Google Drive and open with Google Sheets — all tabs, live formulas, and formatting import cleanly.

---

## Customizing Categories

Copy `custom_categories.example.json` to `custom_categories.json` (gitignored so your personal rules stay local) and add keyword rules:

```json
{
  "My Custom Category": [
    "EXAMPLE MERCHANT 1",
    "EXAMPLE MERCHANT 2"
  ]
}
```

Custom rules are matched case-insensitively and take priority over built-in rules.
