"""Command-line interface for the Address Cleanup Script."""

from __future__ import annotations

import argparse
import logging
import sys
from pathlib import Path

import pandas as pd

from .exporter import export_to_excel
from .parser import clean_dataframe


def load_input_file(input_path: Path) -> pd.DataFrame:
    """Load CSV or Excel input file into a DataFrame."""
    if not input_path.exists():
        raise FileNotFoundError(f"Input file not found: {input_path}")

    suffix = input_path.suffix.lower()
    if suffix == ".csv":
        return pd.read_csv(input_path, dtype=str, keep_default_na=False)
    if suffix in {".xlsx", ".xls"}:
        return pd.read_excel(input_path, dtype=str, keep_default_na=False)

    raise ValueError(
        f"Unsupported input format '{suffix}'. Please provide a .csv or .xlsx file."
    )


def print_summary(summary: dict, output_path: Path) -> None:
    """Print a concise summary report to stdout."""
    print("\n" + "=" * 56)
    print("  ADDRESS CLEANUP SUMMARY")
    print("=" * 56)
    print(f"  Total records       : {summary['total_records']}")
    print(f"  Resolved cleanly    : {summary['resolved_count']} ({summary['resolution_rate_pct']:.1f}%)")
    print(f"  Needs review        : {summary['needs_review_count']}")
    print(f"  Valid 6-digit PINs  : {summary['valid_pin_count']}")
    print(f"  Avg confidence      : {summary['avg_confidence_score']:.1f}%")

    issues = summary.get("issue_breakdown", {})
    if issues:
        print("\n  Review Issue Breakdown:")
        for reason, count in issues.items():
            print(f"    - {reason:<30} : {count}")

    print("-" * 56)
    print(f"  Excel report saved  : {output_path}")
    print("=" * 56 + "\n")


def build_arg_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description=(
            "Clean messy Indian addresses (fix casing, split into fields, "
            "standardize 6-digit PIN codes), flag rows needing review, and "
            "export a formatted Excel workbook with a summary dashboard."
        )
    )
    parser.add_argument(
        "-i",
        "--input",
        type=Path,
        default=Path("data/messy_addresses.csv"),
        help="Path to input CSV or Excel file (default: data/messy_addresses.csv)",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=Path("output/cleaned_addresses.xlsx"),
        help="Path to output Excel file (default: output/cleaned_addresses.xlsx)",
    )
    parser.add_argument(
        "-c",
        "--column",
        type=str,
        default="raw_address",
        help="Name of the column containing raw addresses (default: raw_address)",
    )
    parser.add_argument(
        "--log-level",
        type=str,
        default="WARNING",
        choices=["DEBUG", "INFO", "WARNING", "ERROR"],
        help="Logging verbosity level (default: WARNING)",
    )
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_arg_parser()
    args = parser.parse_args(argv)

    logging.basicConfig(
        level=getattr(logging, args.log_level),
        format="%(levelname)s | %(name)s | %(message)s",
    )

    try:
        raw_df = load_input_file(args.input)
        cleaned_df, summary = clean_dataframe(raw_df, address_column=args.column)
        saved_path = export_to_excel(
            cleaned_df,
            summary,
            output_path=args.output,
            source_label=str(args.input),
        )
    except Exception as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    print_summary(summary, saved_path)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
