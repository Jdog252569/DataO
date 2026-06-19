"""Build the daily T-5 snapshot workbook from collected snapshots.

A "snapshot" is one reading per class, taken ~5 minutes before that class
started: how many spots were open and the class's total capacity at that
moment. One row per class.
"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

FONT = "Arial"
INK = "1A1A1A"
HEADER_BG = "2B3A55"      # deep slate
HEADER_INK = "FFFFFF"
ACCENT_BG = "EEF1F6"      # light slate for the meta block
MISSED_BG = "FBE9E7"      # soft red for missed captures
RULE = Side(style="thin", color="D9DEE7")
BORDER = Border(left=RULE, right=RULE, top=RULE, bottom=RULE)

COLUMNS = [
    ("Class", 30),
    ("Start (ET)", 14),
    ("Snapshot taken (ET)", 20),
    ("Open spots", 12),
    ("Total spots", 12),
    ("Booked", 11),
    ("Fill rate", 11),
    ("Note", 30),
]


def write_excel(rows, meta, path):
    """rows: list of dicts with keys name, start_str, snap_str, open, total, note.
    meta: dict with location, day, generated_str.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "T-5 Snapshot"

    # ---- Title + meta block ----
    ws["A1"] = f"Othership {meta['location']} — class availability 5 min before start"
    ws["A1"].font = Font(name=FONT, size=14, bold=True, color=INK)
    ws.merge_cells("A1:H1")

    ws["A2"] = f"Date: {meta['day']}"
    ws["D2"] = f"Generated: {meta['generated_str']}"
    for c in ("A2", "D2"):
        ws[c].font = Font(name=FONT, size=10, italic=True, color=INK)
    ws.merge_cells("A2:C2")
    ws.merge_cells("D2:H2")
    for r in (1, 2):
        for col in range(1, 9):
            ws.cell(row=r, column=col).fill = PatternFill("solid", fgColor=ACCENT_BG)

    # ---- Header row ----
    header_row = 4
    for i, (label, width) in enumerate(COLUMNS, start=1):
        cell = ws.cell(row=header_row, column=i, value=label)
        cell.font = Font(name=FONT, size=10, bold=True, color=HEADER_INK)
        cell.fill = PatternFill("solid", fgColor=HEADER_BG)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
        ws.column_dimensions[get_column_letter(i)].width = width

    # ---- Data rows ----
    first_data = header_row + 1
    rows_sorted = sorted(rows, key=lambda x: x.get("start_str", ""))
    r = first_data
    for row in rows_sorted:
        ws.cell(row=r, column=1, value=row["name"]).alignment = Alignment(horizontal="left")
        ws.cell(row=r, column=2, value=row.get("start_str", "")).alignment = Alignment(horizontal="center")
        ws.cell(row=r, column=3, value=row.get("snap_str", "")).alignment = Alignment(horizontal="center")

        open_cell = ws.cell(row=r, column=4, value=row.get("open"))
        total_cell = ws.cell(row=r, column=5, value=row.get("total"))
        open_cell.alignment = total_cell.alignment = Alignment(horizontal="center")

        # Booked and Fill rate are derived -> Excel formulas, not hardcoded.
        # Blank when the open reading is missing (e.g. a missed capture), so we
        # never imply a fill rate we didn't actually observe.
        booked = ws.cell(row=r, column=6, value=f'=IF(OR(D{r}="",E{r}=""),"",E{r}-D{r})')
        fill = ws.cell(row=r, column=7, value=f'=IF(OR(D{r}="",E{r}="",E{r}=0),"",(E{r}-D{r})/E{r})')
        booked.alignment = fill.alignment = Alignment(horizontal="center")
        fill.number_format = "0.0%"

        note = ws.cell(row=r, column=8, value=row.get("note", ""))
        note.alignment = Alignment(horizontal="left", wrap_text=True)

        for col in range(1, 9):
            cc = ws.cell(row=r, column=col)
            cc.font = Font(name=FONT, size=10, color=INK)
            cc.border = BORDER
            if row.get("missed"):
                cc.fill = PatternFill("solid", fgColor=MISSED_BG)
        r += 1

    last_data = r - 1

    # ---- Totals row (formulas; counts only captured classes) ----
    if last_data >= first_data:
        ws.cell(row=r, column=1, value="All classes (captured)").font = Font(name=FONT, size=10, bold=True, color=INK)
        dr, er = f"D{first_data}:D{last_data}", f"E{first_data}:E{last_data}"
        t_open = ws.cell(row=r, column=4, value=f"=SUM({dr})")
        # total capacity of rows that actually have an open reading
        t_total = ws.cell(row=r, column=5, value=f'=SUMIF({dr},"<>",{er})')
        t_booked = ws.cell(row=r, column=6, value=f'=IF(E{r}=0,"",E{r}-D{r})')
        t_fill = ws.cell(row=r, column=7, value=f'=IF(E{r}=0,"",(E{r}-D{r})/E{r})')
        t_fill.number_format = "0.0%"
        for col in range(1, 9):
            cc = ws.cell(row=r, column=col)
            cc.font = Font(name=FONT, size=10, bold=True, color=INK)
            cc.fill = PatternFill("solid", fgColor=ACCENT_BG)
            cc.border = BORDER
            if col in (4, 5, 6, 7):
                cc.alignment = Alignment(horizontal="center")

    ws.freeze_panes = f"A{first_data}"
    wb.save(path)
    return path
