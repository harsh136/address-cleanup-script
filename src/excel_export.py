from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows

HEADER_FILL = PatternFill("solid", fgColor="EAEAEA")
FLAG_FILL = PatternFill("solid", fgColor="FFF2CC")
BOLD = Font(bold=True)

PARSED_ORDER = [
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
    "review_reasons",
]


def _fit_columns(ws, max_w=55):
    for col in range(1, ws.max_column + 1):
        widest = 0
        for (val,) in ws.iter_rows(min_col=col, max_col=col, values_only=True):
            if val is not None:
                widest = max(widest, len(str(val)))
        ws.column_dimensions[get_column_letter(col)].width = max(12, min(max_w, widest + 3))


def _write_summary(ws, summary, source_name):
    ws.append(["Address Cleanup Summary"])
    ws["A1"].font = Font(size=14, bold=True)
    ws.append([f"Source: {source_name}", f"Run: {datetime.now().strftime('%Y-%m-%d %H:%M')}"])
    ws.append([])

    ws.append(["Metric", "Value"])
    for cell in ws[4]:
        cell.font = BOLD
        cell.fill = HEADER_FILL
    ws.append(["Total rows", summary["total_records"]])
    ws.append(["Resolved", f"{summary['resolved_count']} ({summary['resolution_rate_pct']:.1f}%)"])
    ws.append(["Needs review", summary["needs_review_count"]])
    ws.append(["Valid 6-digit PINs", summary["valid_pin_count"]])
    ws.append([])

    ws.append(["Flagged issue", "Count"])
    hdr = ws.max_row
    for cell in ws[hdr]:
        cell.font = BOLD
        cell.fill = HEADER_FILL
    for reason, count in summary.get("issue_breakdown", {}).items():
        ws.append([reason, count])
    ws.append([])

    ws.append(["State / UT", "Rows"])
    hdr = ws.max_row
    for cell in ws[hdr]:
        cell.font = BOLD
        cell.fill = HEADER_FILL
    for state, count in summary.get("state_breakdown", {}).items():
        ws.append([state, count])

    _fit_columns(ws)


def _write_table(ws, df, empty_msg=None):
    meta = [c for c in df.columns if c not in PARSED_ORDER]
    tail = [c for c in PARSED_ORDER if c in df.columns]
    ordered = df[meta + tail]

    if ordered.empty and empty_msg:
        ws["A1"] = empty_msg
        ws.column_dimensions["A"].width = 40
        return

    for row in dataframe_to_rows(ordered, index=False, header=True):
        ws.append(row)

    headers = [c.value for c in ws[1]]
    review_col = headers.index("needs_review") + 1 if "needs_review" in headers else None
    pin_col = headers.index("pin_code") + 1 if "pin_code" in headers else None

    for cell in ws[1]:
        cell.font = BOLD
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="left")

    for r in range(2, ws.max_row + 1):
        flagged = review_col is not None and ws.cell(r, review_col).value == "Yes"
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(r, c)
            if flagged:
                cell.fill = FLAG_FILL
            if c == pin_col:
                cell.number_format = "@"

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    _fit_columns(ws)


def export_excel(df, summary, output_path, source_name="input"):
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    summary_ws = wb.active
    summary_ws.title = "Summary"
    _write_summary(summary_ws, summary, source_name)

    _write_table(wb.create_sheet("Cleaned Addresses"), df)

    review_df = df[df["needs_review"] == "Yes"].copy()
    _write_table(wb.create_sheet("Needs Review"), review_df, empty_msg="All rows parsed cleanly.")

    wb.save(out)
    return out
