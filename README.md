# address-cleanup-script

Small Python tool I put together using `pandas` and `openpyxl` to clean up messy Indian address spreadsheets. You feed it a CSV or Excel file with ugly address strings, and it gives back a formatted workbook with separate columns, standardized 6-digit PIN codes, a review flag on anything sketchy, and a summary tab.

## What it handles

- Fixes casing, double commas, stray spaces, and common abbreviations (`Rd`, `Apts`, `Opp.`, `Bldg`, `Flr`). Leaves acronyms like `MG`, `DLF`, `MIDC`, unit numbers like `B-204` or `12/B`, and ordinals like `1st` alone.
- Splits rows into Street/Building, Landmark, Locality, City, State, PIN Code, and Country.
- Maps state codes (`MH`, `KA`, `DL`, `TN`, etc.), frequent misspellings like `Maharastra`, and old/short city names (`Bombay`, `Bangalore`, `Blr`, `Gurgaon`, `Madras`, `Cal`).
- Pulls 6-digit PIN codes out of formats like `560 038`, `380-015`, or `PIN: 411004`, flags bad lengths or missing PINs, and checks the first 2 digits against the state prefix.
- Flags garbage rows instead of crashing: blanks, `#REF!`, `#N/A`, scientific notation (`1.23E+10`), phone numbers accidentally pasted in the address column, and placeholders like `same as billing address` or `Call before delivery`.
- Exports 3 Excel tabs: `Summary` (counts, issue breakdown, state totals), `Cleaned Addresses`, and `Needs Review` (filtered queue for manual fixes).

## Setup and usage

```bash
python -m venv .venv
.venv\Scripts\Activate.ps1   # Windows PowerShell (source .venv/bin/activate on macOS/Linux)
pip install -r requirements.txt
```

Run on the included sample file (`data/messy_addresses.csv`):

```bash
python clean_addresses.py
```

Or pass your own file and address column:

```bash
python clean_addresses.py -i path/to/file.csv -o output/report.xlsx -c address
```

Flags:
- `-i`, `--input` (default `data/messy_addresses.csv`)
- `-o`, `--output` (default `output/cleaned_addresses.xlsx`)
- `-c`, `--column` (default `raw_address`)

Run tests:

```bash
python -m unittest discover -s tests -v
```

## Example rows

| Raw | Cleaned | Status | Why flagged |
| --- | --- | --- | --- |
| `12/B,  LAKSHMI  NAGAR,,  1ST CROSS ST.,  INDIRANAGAR,  BANGALORE,  KA - 560 038` | `12/B, Lakshmi Nagar, 1st Cross Street, Indiranagar, Bengaluru, Karnataka 560038` | Resolved | |
| `b-204 shivam residency opp. city mall sg highway ahmedabad gujarat 380-015` | `B-204 Shivam Residency Opposite City Mall SG Highway, Ahmedabad, Gujarat 380015` | Resolved | |
| `#REF!` | | Needs Review | `Excel error value (#REF!)` |
| `+91 98201 12345` | | Needs Review | `Phone number instead of address` |
| `210, MG Road, Mumbai, KA 400001` | `210, MG Road, Mumbai, Karnataka 400001` | Needs Review | `PIN/State mismatch: PIN 400001 maps to Goa/Maharashtra, found Karnataka` |

On the sample 64-row CSV, it resolves 47 rows and flags 17 for review.

## Known rough edges

- `St.` expands to `Street` everywhere right now, which breaks names like `St. Mary Road`. Needs a context check.
- Lookups live in `src/lookups.py` rather than a full India Post PIN database, so smaller towns not in the list get flagged for review instead of guessed.
- PIN prefix `79` covers 7 North-East states, so swaps between them won't be caught.
- Duplicate orders/addresses aren't deduplicated yet (you'll see repeated rows in the sample data left as-is).

## License

MIT. See [LICENSE](LICENSE).
