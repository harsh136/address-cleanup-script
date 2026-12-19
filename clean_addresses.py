import argparse
import sys
from pathlib import Path

import pandas as pd

from src.excel_export import export_excel
from src.parser import clean_dataframe


def read_input(path):
    if not path.exists():
        raise FileNotFoundError(f"File not found: {path}")

    ext = path.suffix.lower()
    if ext == ".csv":
        return pd.read_csv(path, dtype=str, keep_default_na=False)
    if ext in {".xlsx", ".xls"}:
        return pd.read_excel(path, dtype=str, keep_default_na=False)
    raise ValueError(f"Unsupported file type '{ext}'. Use .csv or .xlsx.")


def print_summary(summary, out_path):
    print(f"\nProcessed {summary['total_records']} rows from input")
    print(f"  Resolved      : {summary['resolved_count']} ({summary['resolution_rate_pct']:.1f}%)")
    print(f"  Needs review  : {summary['needs_review_count']}")
    print(f"  Valid PINs    : {summary['valid_pin_count']}")
    print(f"  Avg confidence: {summary['avg_confidence_score']:.1f}%")

    issues = summary.get("issue_breakdown", {})
    if issues:
        print("\nFlagged issues:")
        for reason, count in issues.items():
            print(f"  {count:>3}  {reason}")

    print(f"\nSaved Excel report to {out_path}\n")


def main():
    p = argparse.ArgumentParser(description="Clean messy Indian addresses and export to Excel.")
    p.add_argument("-i", "--input", type=Path, default=Path("data/messy_addresses.csv"), help="Input CSV or Excel file")
    p.add_argument("-o", "--output", type=Path, default=Path("output/cleaned_addresses.xlsx"), help="Output Excel file")
    p.add_argument("-c", "--column", default="raw_address", help="Address column name")
    args = p.parse_args()

    try:
        raw_df = read_input(args.input)
        cleaned_df, summary = clean_dataframe(raw_df, address_column=args.column)
        out_path = export_excel(cleaned_df, summary, args.output, source_name=str(args.input))
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    print_summary(summary, out_path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
