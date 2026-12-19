# Address Cleanup Script

Python script using `pandas` and `openpyxl` to clean messy Indian addresses from a CSV or Excel file. It fixes casing and spacing, expands common abbreviations, splits addresses into separate columns, validates 6-digit PIN codes, flags anything that looks broken or incomplete, and saves the result to a formatted Excel file with a summary sheet.

## What it does

- Fixes casing, extra spaces, repeated commas, and abbreviations (`Rd`, `St`, `Apts`, `Opp.`, `Bldg`, etc.) while keeping acronyms (`MG`, `SG`, `DLF`, `MIDC`), unit codes (`12/B`, `B-204`), and ordinals (`1st`, `3rd`).
- Splits each address into `Street / Building`, `Landmark`, `Locality`, `City`, `State`, `PIN Code`, and `Country`.
- Normalizes state abbreviations (`MH`, `KA`, `DL`, `TN`, etc.), common typos like `Maharastra`, and older/short city names (`Bombay`, `Bangalore`, `Blr`, `Gurgaon`, `Madras`, `Cal`).
- Extracts 6-digit PIN codes from messy formats (`560 038`, `380-015`, `PIN: 411004`), flags missing or invalid PINs, and checks the first 2 digits against the state prefix map.
- Catches blank rows, `NaN`, placeholders (`TBD / same as above`), and unexpected row errors without stopping the run.
- Writes 3 sheets to Excel:
  - `Summary`: total rows, resolved count, needs review count, valid PINs, average confidence, flagged reasons, and state breakdown.
  - `Cleaned Addresses`: full output with filters, frozen header, and highlighted review rows.
  - `Needs Review`: filtered list of only the rows that need a manual check.

## Setup

```bash
python -m venv .venv
# Windows
.venv\Scripts\Activate.ps1
# macOS / Linux
# source .venv/bin/activate

pip install -r requirements.txt
```

## Usage

Run on the sample file (`data/messy_addresses.csv`):

```bash
python clean_addresses.py
```

Run on your own CSV or Excel file:

```bash
python clean_addresses.py -i path/to/file.csv -o output/report.xlsx -c your_address_column
```

Flags:
- `-i`, `--input`: input `.csv` or `.xlsx` file (default: `data/messy_addresses.csv`)
- `-o`, `--output`: output Excel file (default: `output/cleaned_addresses.xlsx`)
- `-c`, `--column`: column containing the raw address (default: `raw_address`)

Run tests:

```bash
python -m unittest discover -s tests -v
```

## Sample output

| Raw | Cleaned | Status | Review Reasons |
| --- | --- | --- | --- |
| `12/B,  LAKSHMI  NAGAR,,  1ST CROSS ST.,  INDIRANAGAR,  BANGALORE,  KA - 560 038` | `12/B, Lakshmi Nagar, 1st Cross Street, Indiranagar, Bengaluru, Karnataka 560038` | Resolved | |
| `b-204 shivam residency opp. city mall sg highway ahmedabad gujarat 380-015` | `B-204 Shivam Residency Opposite City Mall SG Highway, Ahmedabad, Gujarat 380015` | Resolved | |
| `45, Linking Rd, Bandra (W), Mumbai, Maharashtra, 40005` | `45, Linking Road, Bandra (W), Mumbai, Maharashtra` | Needs Review | `Invalid PIN code length '40005' (5 digits, expected 6)` |
| `210, MG Road, Mumbai, KA 400001` | `210, MG Road, Mumbai, Karnataka 400001` | Needs Review | `PIN/State mismatch: PIN 400001 maps to Goa/Maharashtra, found Karnataka` |

Running on `data/messy_addresses.csv` (48 rows) resolves 39 cleanly (81.2%) and flags 9 for review.

## Limitations

This uses regex rules and a static lookup table in `src/lookups.py` rather than a full geocoding API or India Post PIN database. Smaller towns or unlisted localities are flagged for review instead of guessed, and PIN validation checks only the 2-digit sorting prefix.
