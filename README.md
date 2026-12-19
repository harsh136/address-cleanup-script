# Address Cleanup Script (Python + pandas)

A production-style data cleaning utility that ingests messy Indian addresses from CSV or Excel files, normalizes formatting and casing, splits records into structured columns, validates and standardizes 6-digit PIN codes, flags anomalies for manual review, and exports a formatted multi-sheet Excel report with an executive summary dashboard.

## Features

- **Smart Normalization & Casing** — Fixes inconsistent capitalization, collapses duplicate spaces/commas, expands common abbreviations (`Rd` → `Road`, `Apts` → `Apartments`, `Opp.` → `Opposite`, `H.No.` → `H. No.`), and preserves acronyms (`MG`, `DLF`, `MIDC`, `SG`), unit codes (`12/B`, `B-204`), and ordinals (`1st`, `3rd`).
- **Structured Field Parsing** — Splits raw addresses into `Street / Building`, `Landmark`, `Locality`, `City`, `State`, `PIN Code`, and `Country`.
- **Entity Canonicalization** — Resolves state abbreviations (`MH`, `KA`, `DL`, `TN`, `TS`, etc.), common typos (`Maharastra` → `Maharashtra`), and legacy/short city names (`Bombay` → `Mumbai`, `Bangalore`/`Blr` → `Bengaluru`, `Gurgaon` → `Gurugram`, `Madras` → `Chennai`, `Cal` → `Kolkata`).
- **PIN Code Standardization & Cross-Validation** — Extracts 6-digit Indian PIN codes from formats like `560 038`, `380-015`, or `PIN: 411004`, catches invalid lengths (`40005`, `5000339`, `000000`) and missing PINs, and checks 2-digit India Post prefix consistency against the parsed state.
- **Exception Handling & Review Flagging** — Per-row error boundaries ensure blank rows, `NaN` values, placeholders (`TBD / same as above`), and malformed records never crash the pipeline. Every row receives a `Needs Review` flag, exact `Review Reasons`, and a `0–100%` `Confidence` score.
- **Formatted Excel Output** — Generates a 3-sheet workbook via `openpyxl`:
  1. **Summary** — KPI cards (Total, Resolved, Needs Review, Resolution Rate, Valid PINs, Avg Confidence), Review Issue Breakdown, and State/UT distribution.
  2. **Cleaned Addresses** — Full dataset with color-coded status badges, frozen header, auto-filter, and auto-fitted columns.
  3. **Needs Review** — Pre-filtered exception queue for fast manual remediation.

## Project Structure

```text
Project1/
├── clean_addresses.py        # Convenience CLI runner
├── requirements.txt          # Python dependencies (pandas, openpyxl)
├── data/
│   └── messy_addresses.csv   # Sample dataset (48 messy Indian addresses)
├── src/
│   ├── __init__.py
│   ├── reference_data.py     # States, city aliases, PIN prefix map, abbreviations
│   ├── parser.py             # Core parsing, normalization, validation & exception handling
│   ├── exporter.py           # Styled multi-sheet Excel report generator
│   └── cli.py                # Command-line interface & terminal summary
├── tests/
│   └── test_parser.py        # Unit tests covering parsing, edge cases & Excel export
└── output/                   # Generated Excel reports (gitignored)
```

## Setup

```bash
python -m venv .venv
# Windows PowerShell
.venv\Scripts\Activate.ps1
# macOS / Linux
# source .venv/bin/activate

pip install -r requirements.txt
```

## Usage

Run on the included sample dataset:

```bash
python clean_addresses.py
```

Run on your own CSV or Excel file:

```bash
python clean_addresses.py -i path/to/your_file.csv -o output/my_report.xlsx -c address_column_name
```

Run the unit tests:

```bash
python -m unittest discover -s tests -v
```

### CLI Options

| Flag | Default | Description |
|---|---|---|
| `-i`, `--input` | `data/messy_addresses.csv` | Input `.csv` or `.xlsx` file path |
| `-o`, `--output` | `output/cleaned_addresses.xlsx` | Output Excel workbook path |
| `-c`, `--column` | `raw_address` | Column name containing raw addresses |
| `--log-level` | `WARNING` | Logging level (`DEBUG`, `INFO`, `WARNING`, `ERROR`) |

## Example Input vs. Output

| Raw Address | Cleaned Address | Status | Review Reasons |
|---|---|---|---|
| `12/B,  LAKSHMI  NAGAR,,  1ST CROSS ST.,  INDIRANAGAR,  BANGALORE,  KA - 560 038` | `12/B, Lakshmi Nagar, 1st Cross Street, Indiranagar, Bengaluru, Karnataka 560038` | Resolved | — |
| `b-204 shivam residency opp. city mall sg highway ahmedabad gujarat 380-015` | `B-204 Shivam Residency Opposite City Mall SG Highway, Ahmedabad, Gujarat 380015` | Resolved | — |
| `45, Linking Rd, Bandra (W), Mumbai, Maharashtra, 40005` | `45, Linking Road, Bandra (W), Mumbai, Maharashtra` | Needs Review | `Invalid PIN code length '40005' (5 digits; expected 6)` |
| `210, MG Road, Mumbai, KA 400001` | `210, MG Road, Mumbai, Karnataka 400001` | Needs Review | `PIN/State mismatch: PIN 400001 maps to Goa/Maharashtra, found Karnataka` |

## What This Project Demonstrates (CV Highlights)

- **Address resolution & text normalization** using regex pipelines and domain reference lookups (India Post PIN prefixes, state/city aliases, abbreviation expansion).
- **Defensive exception handling** with per-row error isolation, placeholder detection, confidence scoring, and structured audit trails for manual review.
- **Automated Excel reporting** with `pandas` + `openpyxl` featuring summary KPI dashboards, conditional styling, text-formatted PIN codes, and dedicated review queues.
