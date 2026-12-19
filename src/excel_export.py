from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows

NAVY = "1E3A5F"
HEADER_BG = "2C5282"
ROW_ALT = "F4F7FA"
BORDER_HEX = "CBD5E1"
WHITE = "FFFFFF"
GREEN_BG = "DCFCE7"
GREEN_FG = "166534"
AMBER_BG = "FEF3C7"
AMBER_FG = "92400E"
RED_BG = "FEE2E2"
RED_FG = "991B1B"
MUTED = "475569"

BORDER = Border(
    left=Side(style="thin", color=BORDER_HEX),
    right=Side(style="thin", color=BORDER_HEX),
    top=Side(style="thin", color=BORDER_HEX),
    bottom=Side(style="thin", color=BORDER_HEX),
)

HEADER_FONT = Font(name="Calibri", size=11, bold=True, color=WHITE)
HEADER_FILL = PatternFill("solid", fgColor=HEADER_BG)
BODY_FONT = Font(name="Calibri", size=10, color="0F172A")
ALT_FILL = PatternFill("solid", fgColor=ROW_ALT)
WHITE_FILL = PatternFill("solid", fgColor=WHITE)
OK_FILL = PatternFill("solid", fgColor=GREEN_BG)
OK_FONT = Font(name="Calibri", size=10, bold=True, color=GREEN_FG)
WARN_FILL = PatternFill("solid", fgColor=AMBER_BG)
WARN_FONT = Font(name="Calibri", size=10, bold=True, color=AMBER_FG)
FLAG_ROW_FILL = PatternFill("solid", fgColor="FFFBEB")

COL_NAMES = {
    "order_id": "Order ID",
    "record_id": "Record ID",
    "name": "Customer",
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
    "confidence_score",
    "review_reasons",
]


def _fit_columns(ws, min_w=12, max_w=52):
    for i in range(1, ws.max_column + 1):
        letter = get_column_letter(i)
        widest = 0
        for (val,) in ws.iter_rows(min_col=i, max_col=i, values_only=True):
            if val is not None:
                line_len = max((len(line) for line in str(val).splitlines()), default=0)
                widest = max(widest, line_len)
        ws.column_dimensions[letter].width = max(min_w, min(max_w, widest + 4))


def _build_summary(ws, summary, source_name):
    ws.views.sheetView[0].showGridLines = False

    ws.merge_cells("B2:G2")
    title = ws["B2"]
    title.value = "Address Cleanup Summary"
    title.font = Font(name="Calibri", size=18, bold=True, color=WHITE)
    title.fill = PatternFill("solid", fgColor=NAVY)
    title.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 38

    ws.merge_cells("B3:G3")
    sub = ws["B3"]
    sub.value = f"Source: {source_name}   |   Run: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
    sub.font = Font(name="Calibri", size=10, italic=True, color=MUTED)
    sub.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[3].height = 20

    cards = [
        ("B", "C", "Total Rows", summary["total_records"], NAVY, ROW_ALT),
        ("D", "E", "Resolved", summary["resolved_count"], GREEN_FG, GREEN_BG),
        ("F", "G", "Needs Review", summary["needs_review_count"], AMBER_FG, AMBER_BG),
    ]
    for c1, c2, label, val, fg, bg in cards:
        ws.merge_cells(f"{c1}5:{c2}5")
        ws.merge_cells(f"{c1}6:{c2}6")
        ws[f"{c1}5"] = label
        ws[f"{c1}5"].font = Font(name="Calibri", size=10, bold=True, color=MUTED)
        ws[f"{c1}5"].alignment = Alignment(horizontal="center", vertical="bottom")
        ws[f"{c1}6"] = val
        ws[f"{c1}6"].font = Font(name="Calibri", size=24, bold=True, color=fg)
        ws[f"{c1}6"].alignment = Alignment(horizontal="center", vertical="center")
        fill = PatternFill("solid", fgColor=bg)
        for col in (c1, c2):
            for row in (5, 6):
                cell = ws[f"{col}{row}"]
                cell.fill = fill
                cell.border = Border(
                    left=Side(style="thin", color=BORDER_HEX) if col == c1 else None,
                    right=Side(style="thin", color=BORDER_HEX) if col == c2 else None,
                    top=Side(style="medium", color=fg) if row == 5 else None,
                    bottom=Side(style="thin", color=BORDER_HEX) if row == 6 else None,
                )
    ws.row_dimensions[5].height = 22
    ws.row_dimensions[6].height = 40

    stats = [
        ("B", "C", f"Resolution Rate:  {summary['resolution_rate_pct']:.1f}%"),
        ("D", "E", f"Valid 6-Digit PINs:  {summary['valid_pin_count']}"),
        ("F", "G", f"Avg Confidence:  {summary['avg_confidence_score']:.1f}%"),
    ]
    for c1, c2, text in stats:
        ws.merge_cells(f"{c1}8:{c2}8")
        cell = ws[f"{c1}8"]
        cell.value = text
        cell.font = Font(name="Calibri", size=11, bold=True, color=NAVY)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.fill = ALT_FILL
        for col in (c1, c2):
            ws[f"{col}8"].border = BORDER
    ws.row_dimensions[8].height = 26

    # left table: issue counts
    r = 10
    ws.merge_cells(f"B{r}:D{r}")
    ws[f"B{r}"] = "Issues Flagged"
    ws[f"B{r}"].font = HEADER_FONT
    ws[f"B{r}"].fill = HEADER_FILL
    ws[f"B{r}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[r].height = 24

    r += 1
    ws.merge_cells(f"B{r}:C{r}")
    ws[f"B{r}"] = "Reason"
    ws[f"D{r}"] = "Count"
    for col in ("B", "C", "D"):
        c = ws[f"{col}{r}"]
        c.font = Font(name="Calibri", size=10, bold=True, color=NAVY)
        c.fill = PatternFill("solid", fgColor="E2E8F0")
        c.border = BORDER
        c.alignment = Alignment(horizontal="center" if col == "D" else "left", indent=0 if col == "D" else 1)

    issues = summary.get("issue_breakdown", {})
    if issues:
        for i, (reason, count) in enumerate(issues.items(), start=1):
            rr = r + i
            ws.merge_cells(f"B{rr}:C{rr}")
            ws[f"B{rr}"] = reason
            ws[f"D{rr}"] = count
            fill = ALT_FILL if i % 2 == 0 else WHITE_FILL
            for col in ("B", "C", "D"):
                c = ws[f"{col}{rr}"]
                c.font = BODY_FONT
                c.fill = fill
                c.border = BORDER
                c.alignment = Alignment(horizontal="center" if col == "D" else "left", indent=0 if col == "D" else 1)
            ws.row_dimensions[rr].height = 20
    else:
        rr = r + 1
        ws.merge_cells(f"B{rr}:D{rr}")
        ws[f"B{rr}"] = "No issues found"
        ws[f"B{rr}"].font = OK_FONT
        ws[f"B{rr}"].fill = OK_FILL
        ws[f"B{rr}"].alignment = Alignment(horizontal="center")

    # right table: state counts
    sr = 10
    ws.merge_cells(f"F{sr}:G{sr}")
    ws[f"F{sr}"] = "By State / UT"
    ws[f"F{sr}"].font = HEADER_FONT
    ws[f"F{sr}"].fill = HEADER_FILL
    ws[f"F{sr}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

    sr += 1
    ws[f"F{sr}"] = "State / UT"
    ws[f"G{sr}"] = "Rows"
    for col in ("F", "G"):
        c = ws[f"{col}{sr}"]
        c.font = Font(name="Calibri", size=10, bold=True, color=NAVY)
        c.fill = PatternFill("solid", fgColor="E2E8F0")
        c.border = BORDER
        c.alignment = Alignment(horizontal="center" if col == "G" else "left", indent=0 if col == "G" else 1)

    for i, (state, count) in enumerate(summary.get("state_breakdown", {}).items(), start=1):
        rr = sr + i
        ws[f"F{rr}"] = state
        ws[f"G{rr}"] = count
        fill = ALT_FILL if i % 2 == 0 else WHITE_FILL
        for col in ("F", "G"):
            c = ws[f"{col}{rr}"]
            c.font = BODY_FONT
            c.fill = fill
            c.border = BORDER
            c.alignment = Alignment(horizontal="center" if col == "G" else "left", indent=0 if col == "G" else 1)
        ws.row_dimensions[rr].height = 20

    for col, width in {"A": 3, "B": 24, "C": 16, "D": 10, "E": 4, "F": 28, "G": 12}.items():
        ws.column_dimensions[col].width = width


def _build_table(ws, df, empty_msg=None):
    meta = [c for c in df.columns if c not in PARSED_ORDER]
    tail = [c for c in PARSED_ORDER if c in df.columns]
    ordered = df[meta + tail].rename(columns=COL_NAMES)

    if ordered.empty and empty_msg:
        ws["A1"] = empty_msg
        ws["A1"].font = OK_FONT
        ws["A1"].fill = OK_FILL
        ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.column_dimensions["A"].width = 44
        ws.row_dimensions[1].height = 28
        return

    for row in dataframe_to_rows(ordered, index=False, header=True):
        ws.append(row)

    headers = [c.value for c in ws[1]]
    status_col = headers.index("Status") + 1 if "Status" in headers else None
    review_col = headers.index("Needs Review") + 1 if "Needs Review" in headers else None
    pin_col = headers.index("PIN Code") + 1 if "PIN Code" in headers else None
    conf_col = headers.index("Confidence (%)") + 1 if "Confidence (%)" in headers else None

    ws.row_dimensions[1].height = 26
    for cell in ws[1]:
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER

    for r in range(2, ws.max_row + 1):
        flagged = review_col is not None and ws.cell(r, review_col).value == "Yes"
        row_fill = FLAG_ROW_FILL if flagged else (ALT_FILL if r % 2 == 0 else WHITE_FILL)
        ws.row_dimensions[r].height = 22

        for c in range(1, ws.max_column + 1):
            cell = ws.cell(r, c)
            cell.font = BODY_FONT
            cell.fill = row_fill
            cell.border = BORDER
            cell.alignment = Alignment(vertical="center")

            if c == pin_col:
                cell.number_format = "@"  # keep PINs as text in Excel
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c == conf_col:
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c == status_col:
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.fill = OK_FILL if cell.value == "Resolved" else WARN_FILL
                cell.font = OK_FONT if cell.value == "Resolved" else WARN_FONT
            elif c == review_col:
                cell.alignment = Alignment(horizontal="center", vertical="center")
                if cell.value == "Yes":
                    cell.font = Font(name="Calibri", size=10, bold=True, color=RED_FG)
                    cell.fill = PatternFill("solid", fgColor=RED_BG)
                else:
                    cell.font = OK_FONT
                    cell.fill = OK_FILL

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    _fit_columns(ws)


def export_excel(df, summary, output_path, source_name="input"):
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    summary_ws = wb.active
    summary_ws.title = "Summary"
    _build_summary(summary_ws, summary, source_name)

    _build_table(wb.create_sheet("Cleaned Addresses"), df)

    review_df = df[df["needs_review"] == "Yes"].copy()
    _build_table(
        wb.create_sheet("Needs Review"),
        review_df,
        empty_msg="All rows parsed cleanly.",
    )

    wb.save(out)
    return out
