"""Excel report generator with executive summary, styling, and review sheet."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows

# Visual palette (calm slate/navy theme with clear status accents)
NAVY = "1E3A5F"
SLATE_HEADER = "2C5282"
LIGHT_BG = "F4F7FA"
BORDER_COLOR = "CBD5E1"
WHITE = "FFFFFF"
GREEN_BG = "DCFCE7"
GREEN_TEXT = "166534"
AMBER_BG = "FEF3C7"
AMBER_TEXT = "92400E"
RED_BG = "FEE2E2"
RED_TEXT = "991B1B"
MUTED_TEXT = "475569"

THIN_BORDER = Border(
    left=Side(style="thin", color=BORDER_COLOR),
    right=Side(style="thin", color=BORDER_COLOR),
    top=Side(style="thin", color=BORDER_COLOR),
    bottom=Side(style="thin", color=BORDER_COLOR),
)

HEADER_FONT = Font(name="Calibri", size=11, bold=True, color=WHITE)
HEADER_FILL = PatternFill(start_color=SLATE_HEADER, end_color=SLATE_HEADER, fill_type="solid")
BODY_FONT = Font(name="Calibri", size=10, color="0F172A")
ZEBRA_FILL = PatternFill(start_color=LIGHT_BG, end_color=LIGHT_BG, fill_type="solid")
RESOLVED_FILL = PatternFill(start_color=GREEN_BG, end_color=GREEN_BG, fill_type="solid")
RESOLVED_FONT = Font(name="Calibri", size=10, bold=True, color=GREEN_TEXT)
REVIEW_FILL = PatternFill(start_color=AMBER_BG, end_color=AMBER_BG, fill_type="solid")
REVIEW_FONT = Font(name="Calibri", size=10, bold=True, color=AMBER_TEXT)
ALERT_ROW_FILL = PatternFill(start_color="FFFBEB", end_color="FFFBEB", fill_type="solid")

# Friendly Excel column labels
COLUMN_LABELS: dict[str, str] = {
    "record_id": "Record ID",
    "customer_name": "Customer Name",
    "raw_address": "Raw Address",
    "cleaned_address": "Cleaned Address",
    "street_line": "Street / Building",
    "landmark": "Landmark",
    "locality": "Locality",
    "city": "City",
    "state": "State",
    "pin_code": "PIN Code",
    "country": "Country",
    "status": "Status",
    "needs_review": "Needs Review",
    "confidence_score": "Confidence (%)",
    "review_reasons": "Review Reasons",
}

ORDERED_PARSED_COLS = [
    "raw_address",
    "cleaned_address",
    "street_line",
    "landmark",
    "locality",
    "city",
    "state",
    "pin_code",
    "country",
    "status",
    "needs_review",
    "confidence_score",
    "review_reasons",
]


def _order_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Place metadata columns first, followed by standardized output columns."""
    meta_cols = [c for c in df.columns if c not in ORDERED_PARSED_COLS]
    tail_cols = [c for c in ORDERED_PARSED_COLS if c in df.columns]
    return df[meta_cols + tail_cols]


def _auto_fit_columns(ws: Any, min_width: int = 12, max_width: int = 52) -> None:
    """Auto-adjust column widths based on content length."""
    for col_idx in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col_idx)
        max_len = 0
        for row in ws.iter_rows(min_col=col_idx, max_col=col_idx, values_only=True):
            cell_val = row[0]
            if cell_val is not None:
                # Handle multi-line values by taking the longest line
                longest_line = max((len(line) for line in str(cell_val).splitlines()), default=0)
                if longest_line > max_len:
                    max_len = longest_line
        ws.column_dimensions[col_letter].width = max(min_width, min(max_width, max_len + 4))


def _write_summary_sheet(ws: Any, summary: dict[str, Any], source_label: str) -> None:
    """Build an executive summary sheet with KPI cards and breakdown tables."""
    ws.views.sheetView[0].showGridLines = False

    # Title banner
    ws.merge_cells("B2:G2")
    title = ws["B2"]
    title.value = "Address Cleanup Summary Report"
    title.font = Font(name="Calibri", size=18, bold=True, color=WHITE)
    title.fill = PatternFill(start_color=NAVY, end_color=NAVY, fill_type="solid")
    title.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 38

    ws.merge_cells("B3:G3")
    subtitle = ws["B3"]
    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    subtitle.value = f"Source: {source_label}   |   Generated: {timestamp}"
    subtitle.font = Font(name="Calibri", size=10, italic=True, color=MUTED_TEXT)
    subtitle.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[3].height = 20

    # KPI Cards
    kpis = [
        ("B", "C", "Total Records", summary["total_records"], NAVY, LIGHT_BG),
        ("D", "E", "Resolved Cleanly", summary["resolved_count"], GREEN_TEXT, GREEN_BG),
        ("F", "G", "Needs Review", summary["needs_review_count"], AMBER_TEXT, AMBER_BG),
    ]
    for start_col, end_col, label, value, accent, bg in kpis:
        ws.merge_cells(f"{start_col}5:{end_col}5")
        ws.merge_cells(f"{start_col}6:{end_col}6")
        lbl_cell = ws[f"{start_col}5"]
        val_cell = ws[f"{start_col}6"]
        lbl_cell.value = label
        lbl_cell.font = Font(name="Calibri", size=10, bold=True, color=MUTED_TEXT)
        lbl_cell.alignment = Alignment(horizontal="center", vertical="bottom")
        val_cell.value = value
        val_cell.font = Font(name="Calibri", size=24, bold=True, color=accent)
        val_cell.alignment = Alignment(horizontal="center", vertical="center")
        fill = PatternFill(start_color=bg, end_color=bg, fill_type="solid")
        for col in (start_col, end_col):
            for r in (5, 6):
                c = ws[f"{col}{r}"]
                c.fill = fill
                c.border = Border(
                    left=Side(style="thin", color=BORDER_COLOR) if col == start_col else None,
                    right=Side(style="thin", color=BORDER_COLOR) if col == end_col else None,
                    top=Side(style="medium", color=accent) if r == 5 else None,
                    bottom=Side(style="thin", color=BORDER_COLOR) if r == 6 else None,
                )
    ws.row_dimensions[5].height = 22
    ws.row_dimensions[6].height = 40

    # Secondary metrics row
    metrics = [
        ("B", "C", "Resolution Rate", f"{summary['resolution_rate_pct']:.1f}%"),
        ("D", "E", "Valid 6-Digit PINs", summary["valid_pin_count"]),
        ("F", "G", "Avg Confidence Score", f"{summary['avg_confidence_score']:.1f}%"),
    ]
    for start_col, end_col, label, value in metrics:
        ws.merge_cells(f"{start_col}8:{end_col}8")
        cell = ws[f"{start_col}8"]
        cell.value = f"{label}:  {value}"
        cell.font = Font(name="Calibri", size=11, bold=True, color=NAVY)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.fill = PatternFill(start_color=LIGHT_BG, end_color=LIGHT_BG, fill_type="solid")
        for col in (start_col, end_col):
            ws[f"{col}8"].border = THIN_BORDER
    ws.row_dimensions[8].height = 26

    # Review Issue Breakdown table (Left: B-D)
    row_cursor = 10
    ws.merge_cells(f"B{row_cursor}:D{row_cursor}")
    hdr = ws[f"B{row_cursor}"]
    hdr.value = "Review Issue Breakdown"
    hdr.font = HEADER_FONT
    hdr.fill = HEADER_FILL
    hdr.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[row_cursor].height = 24

    row_cursor += 1
    ws.merge_cells(f"B{row_cursor}:C{row_cursor}")
    ws[f"B{row_cursor}"] = "Issue Category"
    ws[f"D{row_cursor}"] = "Count"
    for col in ("B", "C", "D"):
        c = ws[f"{col}{row_cursor}"]
        c.font = Font(name="Calibri", size=10, bold=True, color=NAVY)
        c.fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
        c.border = THIN_BORDER
        c.alignment = Alignment(horizontal="center" if col == "D" else "left", indent=0 if col == "D" else 1)

    issues = summary.get("issue_breakdown", {})
    if issues:
        for i, (reason, count) in enumerate(issues.items(), start=1):
            r = row_cursor + i
            ws.merge_cells(f"B{r}:C{r}")
            ws[f"B{r}"] = reason
            ws[f"D{r}"] = count
            row_fill = ZEBRA_FILL if i % 2 == 0 else PatternFill(start_color=WHITE, end_color=WHITE, fill_type="solid")
            for col in ("B", "C", "D"):
                c = ws[f"{col}{r}"]
                c.font = BODY_FONT
                c.fill = row_fill
                c.border = THIN_BORDER
                c.alignment = Alignment(horizontal="center" if col == "D" else "left", indent=0 if col == "D" else 1)
            ws.row_dimensions[r].height = 20
    else:
        r = row_cursor + 1
        ws.merge_cells(f"B{r}:D{r}")
        ws[f"B{r}"] = "No review issues detected!"
        ws[f"B{r}"].font = RESOLVED_FONT
        ws[f"B{r}"].fill = RESOLVED_FILL
        ws[f"B{r}"].alignment = Alignment(horizontal="center")

    # State Breakdown table (Right: F-G)
    s_row = 10
    ws.merge_cells(f"F{s_row}:G{s_row}")
    s_hdr = ws[f"F{s_row}"]
    s_hdr.value = "Records by State / UT"
    s_hdr.font = HEADER_FONT
    s_hdr.fill = HEADER_FILL
    s_hdr.alignment = Alignment(horizontal="left", vertical="center", indent=1)

    s_row += 1
    ws[f"F{s_row}"] = "State / UT"
    ws[f"G{s_row}"] = "Records"
    for col in ("F", "G"):
        c = ws[f"{col}{s_row}"]
        c.font = Font(name="Calibri", size=10, bold=True, color=NAVY)
        c.fill = PatternFill(start_color="E2E8F0", end_color="E2E8F0", fill_type="solid")
        c.border = THIN_BORDER
        c.alignment = Alignment(horizontal="center" if col == "G" else "left", indent=0 if col == "G" else 1)

    states = summary.get("state_breakdown", {})
    for i, (state_name, count) in enumerate(states.items(), start=1):
        r = s_row + i
        ws[f"F{r}"] = state_name
        ws[f"G{r}"] = count
        row_fill = ZEBRA_FILL if i % 2 == 0 else PatternFill(start_color=WHITE, end_color=WHITE, fill_type="solid")
        for col in ("F", "G"):
            c = ws[f"{col}{r}"]
            c.font = BODY_FONT
            c.fill = row_fill
            c.border = THIN_BORDER
            c.alignment = Alignment(horizontal="center" if col == "G" else "left", indent=0 if col == "G" else 1)
        ws.row_dimensions[r].height = 20

    # Set clean fixed widths for the Summary dashboard layout
    col_widths = {"A": 3, "B": 24, "C": 16, "D": 10, "E": 4, "F": 28, "G": 12}
    for col, width in col_widths.items():
        ws.column_dimensions[col].width = width


def _write_data_sheet(ws: Any, df: pd.DataFrame, empty_message: str | None = None) -> None:
    """Write a formatted DataFrame table with frozen header, filters, and status badges."""
    ordered = _order_columns(df).rename(columns=COLUMN_LABELS)

    if ordered.empty and empty_message:
        ws["A1"] = empty_message
        ws["A1"].font = RESOLVED_FONT
        ws["A1"].fill = RESOLVED_FILL
        ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.column_dimensions["A"].width = 48
        ws.row_dimensions[1].height = 28
        return

    for row in dataframe_to_rows(ordered, index=False, header=True):
        ws.append(row)

    headers = [cell.value for cell in ws[1]]
    status_col_idx = headers.index("Status") + 1 if "Status" in headers else None
    review_col_idx = headers.index("Needs Review") + 1 if "Needs Review" in headers else None
    pin_col_idx = headers.index("PIN Code") + 1 if "PIN Code" in headers else None
    conf_col_idx = headers.index("Confidence (%)") + 1 if "Confidence (%)" in headers else None

    # Style header row
    ws.row_dimensions[1].height = 26
    for cell in ws[1]:
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER

    # Style body rows
    for row_idx in range(2, ws.max_row + 1):
        is_review_row = (
            review_col_idx is not None and ws.cell(row=row_idx, column=review_col_idx).value == "Yes"
        )
        base_fill = (
            ALERT_ROW_FILL
            if is_review_row
            else (ZEBRA_FILL if row_idx % 2 == 0 else PatternFill(start_color=WHITE, end_color=WHITE, fill_type="solid"))
        )
        ws.row_dimensions[row_idx].height = 22

        for col_idx in range(1, ws.max_column + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = BODY_FONT
            cell.fill = base_fill
            cell.border = THIN_BORDER
            cell.alignment = Alignment(vertical="center", wrap_text=False)

            if col_idx == pin_col_idx:
                cell.number_format = "@"  # Preserve leading digits/text format for PIN codes
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_idx == conf_col_idx:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_idx == status_col_idx:
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if cell.value == "Resolved":
                    cell.fill = RESOLVED_FILL
                    cell.font = RESOLVED_FONT
                else:
                    cell.fill = REVIEW_FILL
                    cell.font = REVIEW_FONT
            elif col_idx == review_col_idx:
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if cell.value == "Yes":
                    cell.font = Font(name="Calibri", size=10, bold=True, color=RED_TEXT)
                    cell.fill = PatternFill(start_color=RED_BG, end_color=RED_BG, fill_type="solid")
                else:
                    cell.font = RESOLVED_FONT
                    cell.fill = RESOLVED_FILL

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    _auto_fit_columns(ws)


def export_to_excel(
    cleaned_df: pd.DataFrame,
    summary: dict[str, Any],
    output_path: str | Path,
    source_label: str = "input",
) -> Path:
    """Export cleaned addresses and summary dashboard to a styled Excel workbook."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()

    # Sheet 1: Executive Summary
    summary_ws = wb.active
    summary_ws.title = "Summary"
    _write_summary_sheet(summary_ws, summary, source_label=source_label)

    # Sheet 2: All Cleaned Addresses
    all_ws = wb.create_sheet(title="Cleaned Addresses")
    _write_data_sheet(all_ws, cleaned_df)

    # Sheet 3: Filtered Needs Review Queue
    review_df = cleaned_df[cleaned_df["needs_review"] == "Yes"].copy()
    review_ws = wb.create_sheet(title="Needs Review")
    _write_data_sheet(
        review_ws,
        review_df,
        empty_message="All addresses resolved cleanly. No manual review required!",
    )

    wb.save(out)
    return out
