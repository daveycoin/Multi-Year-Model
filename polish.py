"""Presentation polish for the Summary and Inputs tabs (applied after the sheets are built; formulas are untouched)."""
from copy import copy
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule, CellIsRule
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.utils import get_column_letter as L

FONT = "Arial"
NAVY = "1F3864"
hair = Side(style="hair", color="BFBFBF")
thin_g = Side(style="thin", color="BFBFBF")
thin_d = Side(style="thin", color="808080")
dbl = Side(style="double", color="808080")
F_BUD = PatternFill("solid", fgColor="F3F7FC")        # approved-budget column tint
F_SEC = PatternFill("solid", fgColor="D9E1F2")
F_NET = PatternFill("solid", fgColor="DDEBF7")
F_TOT = PatternFill("solid", fgColor="F2F2F2")
F_GRP_B = PatternFill("solid", fgColor="8EA9DB")
F_GRP_F = PatternFill("solid", fgColor="B4C6E7")


def _border(c, **kw):
    b = c.border
    c.border = Border(left=kw.get("left", b.left), right=kw.get("right", b.right), top=kw.get("top", b.top), bottom=kw.get("bottom", b.bottom))


def _has_fill(c):
    return c.fill is not None and c.fill.fill_type == "solid"


def polish_summary(ws, last_col=8):
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 100
    ws.column_dimensions["A"].width = 48
    for c in range(2, 8):
        ws.column_dimensions[L(c)].width = 14.5
    ws.column_dimensions["H"].width = 11
    # title block
    ws["A1"].font = Font(name=FONT, size=16, bold=True, color=NAVY)
    ws.row_dimensions[1].height = 24
    ws["A2"].font = Font(name=FONT, size=11, bold=True, color="404040")
    ws["A3"].font = Font(name=FONT, size=9, bold=True, color="00803C")
    ws.conditional_formatting.add("A3", FormulaRule(formula=['ISNUMBER(FIND("CHECK -",A3))'], font=Font(name=FONT, size=9, bold=True, color="C00000")))
    for c in range(1, last_col + 1):
        _border(ws.cell(3, c), bottom=Side(style="medium", color=NAVY))
    # group header: approved budget vs forecast
    ws["B4"].value = "BUDGET"
    ws.merge_cells("C4:G4")
    ws["C4"].value = "FORECAST"
    for ref, fill in (("B4", F_GRP_B), ("C4", F_GRP_F)):
        ws[ref].font = Font(name=FONT, size=8, bold=True, color="FFFFFF" if fill is F_GRP_B else NAVY)
        ws[ref].alignment = Alignment(horizontal="center", vertical="center")
    for c in range(2, 8):
        ws.cell(4, c).fill = F_GRP_B if c == 2 else F_GRP_F
    ws.row_dimensions[4].height = 14
    ws.row_dimensions[5].height = 20
    for c in range(1, last_col + 1):
        ws.cell(5, c).alignment = Alignment(horizontal="left" if c == 1 else "center", vertical="center")
    # assumption rows
    for r, fm in ((6, "#,##0"), (7, "0.00%"), (8, "0.00%")):
        for c in range(2, 8):
            ws.cell(r, c).number_format = fm
            ws.cell(r, c).font = Font(name=FONT, size=10, italic=(r != 6), color="595959" if r != 6 else "000000")
        ws.cell(r, 1).font = Font(name=FONT, size=10, italic=(r != 6), color="595959" if r != 6 else "000000")
    for c in range(1, last_col + 1):
        _border(ws.cell(8, c), bottom=thin_g)
    # sections
    for r in (10, 17, 32):
        for c in range(1, last_col + 1):
            ws.cell(r, c).fill = F_SEC
        ws.cell(r, 1).font = Font(name=FONT, size=10, bold=True, color=NAVY)
        ws.row_dimensions[r].height = 18
        for c in range(1, last_col + 1):
            ws.cell(r, c).alignment = Alignment(vertical="center")
    # detail rows: hairline separators, indent labels
    detail = list(range(11, 15)) + list(range(18, 24)) + [27, 28, 29] + list(range(33, 40))
    for r in detail:
        ws.cell(r, 1).alignment = Alignment(indent=1)
        for c in range(1, last_col + 1):
            _border(ws.cell(r, c), bottom=hair)
    # totals
    for r in (15, 24, 26):
        for c in range(1, last_col + 1):
            cell = ws.cell(r, c)
            cell.fill = F_TOT
            _border(cell, top=thin_d)
            if c == 1:
                cell.font = Font(name=FONT, size=10, bold=True)
        ws.row_dimensions[r].height = 17
    for c in range(1, last_col + 1):          # net revenue band
        cell = ws.cell(30, c)
        cell.fill = F_NET
        _border(cell, top=thin_d, bottom=dbl)
    ws.cell(30, 1).font = Font(name=FONT, size=11, bold=True, color=NAVY)
    for c in range(2, 8):
        ws.cell(30, c).font = Font(name=FONT, size=11, bold=True, color=NAVY)
    ws.row_dimensions[30].height = 20
    # approved-budget column tint on plain cells
    for r in list(range(6, 9)) + detail:
        c = ws.cell(r, 2)
        if not _has_fill(c):
            c.fill = F_BUD
    # CAGR column
    for r in range(6, 40):
        c = ws.cell(r, 8)
        if c.value is not None:
            c.font = Font(name=FONT, size=9, italic=True, color="595959")
            c.alignment = Alignment(horizontal="right")
    # footnotes
    for r in (40, 41):
        ws.cell(r, 1).alignment = Alignment(wrap_text=False, vertical="center")
    ws.cell(41, 1).font = Font(name=FONT, size=8, italic=True, color="7F7F7F")
    ws.row_dimensions[40].height = 18
    # model-check block (not printed): readable table
    for c in range(1, 4):
        ws.cell(43, c).fill = F_SEC
    ws.cell(43, 1).font = Font(name=FONT, size=10, bold=True, color=NAVY)
    for r in range(44, 61):
        for c in (1, 2):
            _border(ws.cell(r, c), bottom=hair)
    ws.column_dimensions["A"].width = 48
    ws.conditional_formatting.add("B44:B53", FormulaRule(formula=["AND(ISNUMBER(B44),ROW(B44)<>51,ABS(B44)>=1)"], font=Font(name=FONT, bold=True, color="C00000")))
    # print
    ws.print_area = "A1:H41"
    ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.5
    ws.page_margins.top = ws.page_margins.bottom = 0.6
    ws.oddFooter.left.text = "&F  |  &A"; ws.oddFooter.left.size = 8
    ws.oddFooter.right.text = "Printed &D"; ws.oddFooter.right.size = 8
    ws.freeze_panes = "B6"


def polish_inputs(ws, year_last_col=8, table_last_col=16):
    """Consistent bands, input cell borders, note column, alignment and print setup for the Inputs tab."""
    ws.sheet_view.showGridLines = False
    in_fill = ("00FFF2CC", "FFFFF2CC")
    ws.column_dimensions["A"].width = 54
    ws.column_dimensions["B"].width = 13
    for c in range(3, table_last_col + 1):
        ws.column_dimensions[L(c)].width = 12.5
    ws["A1"].font = Font(name=FONT, size=16, bold=True, color=NAVY)
    ws.row_dimensions[1].height = 24
    ws["A2"].font = Font(name=FONT, size=9, italic=True, color="595959")
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
        a = row[0]
        # section bands: full width, taller, vertically centred
        if _has_fill(a) and a.fill.fgColor.rgb == "00D9E1F2":
            width = max(year_last_col, max((c.column for c in row if c.value is not None), default=year_last_col))
            width = table_last_col if a.value and any(k in str(a.value) for k in ("Strategic", "payment plans", "Payment", "Tuition payment", "Cash timing")) else max(year_last_col, min(width, table_last_col))
            for c in range(1, width + 1):
                ws.cell(a.row, c).fill = F_SEC
            a.font = Font(name=FONT, size=10, bold=True, color=NAVY)
            for c in range(1, width + 1):
                ws.cell(a.row, c).alignment = Alignment(vertical="center")
            ws.row_dimensions[a.row].height = 20
        for c in row:
            if c.fill is not None and c.fill.fill_type == "solid" and c.fill.fgColor.rgb in in_fill:
                c.border = Border(left=thin_g, right=thin_g, top=thin_g, bottom=thin_g)
                if isinstance(c.value, str) and c.value in ("Y", "N"):
                    c.alignment = Alignment(horizontal="center")
                elif isinstance(c.value, str) and not c.value.startswith("="):
                    c.alignment = Alignment(horizontal="left")
                else:
                    c.alignment = Alignment(horizontal="right")
        # notes: text sitting right after the year columns moves one column over so it no longer touches the numbers
        n = ws.cell(a.row, year_last_col + 1)
        if isinstance(n.value, str) and a.row < 40 and ws.cell(a.row, year_last_col).value is not None and ws.cell(a.row, year_last_col + 2).value is None:
            m = ws.cell(a.row, year_last_col + 2)
            m.value, m.font = n.value, Font(name=FONT, size=9, italic=True, color="7F7F7F")
            n.value = None
    # assumption percentages to two decimals (2.75% must not show as 2.8%); notes for those rows all start in the same column
    keys = ("Tuition rate", "Salary increase", "Benefits cost", "General inflation", "Yield on")
    for row in ws.iter_rows(min_row=5, max_row=45):
        lab = str(row[0].value or "")
        if lab.startswith(keys):
            for c in range(3, year_last_col + 1):
                if ws.cell(row[0].row, c).value is not None and not isinstance(ws.cell(row[0].row, c).value, str):
                    ws.cell(row[0].row, c).number_format = "0.00%"
                elif isinstance(ws.cell(row[0].row, c).value, str) and ws.cell(row[0].row, c).value.startswith("="):
                    ws.cell(row[0].row, c).number_format = "0.00%"
        if lab.startswith(keys + ("Final mortgage", "Months of debt", "Interest-earning balance", "Sensitivity", "Board target")):
            for c in range(4, year_last_col + 2):
                cell = ws.cell(row[0].row, c)
                if isinstance(cell.value, str) and not cell.value.startswith("=") and len(cell.value) > 14 and not (cell.fill.fill_type == "solid"):
                    t = ws.cell(row[0].row, year_last_col + 2)
                    t.value, t.font = cell.value, Font(name=FONT, size=9, italic=True, color="7F7F7F")
                    cell.value = None
    # header rows: centre the year headings
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row):
        for c in row:
            if c.fill is not None and c.fill.fill_type == "solid" and c.fill.fgColor.rgb == "001F3864" and c.column > 1:
                c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_title_rows = "1:6"
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.oddFooter.left.text = "&F  |  &A"; ws.oddFooter.left.size = 8
    ws.oddFooter.right.text = "Page &P of &N"; ws.oddFooter.right.size = 8
