"""Shared styles and helpers for the workbook builders."""
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.formatting.rule import FormulaRule

FONT = "Arial"
f_norm = Font(name=FONT, size=10)
f_bold = Font(name=FONT, size=10, bold=True)
f_in = Font(name=FONT, size=10, color="0000FF")
f_title = Font(name=FONT, size=14, bold=True, color="1F3864")
f_sub = Font(name=FONT, size=10, italic=True, color="595959")
f_hdr = Font(name=FONT, size=10, bold=True, color="FFFFFF")
f_link = Font(name=FONT, size=10, color="008000")
f_grey = Font(name=FONT, size=10, italic=True, color="808080")
fill_hdr = PatternFill("solid", fgColor="1F3864")
fill_sec = PatternFill("solid", fgColor="D9E1F2")
fill_in = PatternFill("solid", fgColor="FFF2CC")
fill_tot = PatternFill("solid", fgColor="F2F2F2")
thin = Side(style="thin", color="808080")
top = Border(top=thin)
topbot = Border(top=thin, bottom=Side(style="double", color="808080"))
NUM = '#,##0;(#,##0);"-"'
PCT = '0.0%'
DATE = 'mmm-yy'


def put(ws, ref, v, font=f_norm, fmt=None, fill=None, al=None, border=None):
    c = ws[ref]
    c.value = v
    c.font = font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if al:
        c.alignment = al
    if border:
        c.border = border
    return c


def inp(ws, ref, v=None, fmt=None):
    return put(ws, ref, v, f_in, fmt, fill_in)


def hdr_row(ws, row, c1, c2):
    for c in range(c1, c2 + 1):
        x = ws.cell(row=row, column=c)
        x.font, x.fill = f_hdr, fill_hdr
        x.alignment = Alignment(horizontal="center" if c > c1 else "left", vertical="center", wrap_text=True)


def section(ws, row, text, c2):
    for c in range(1, c2 + 1):
        ws.cell(row=row, column=c).fill = fill_sec
    put(ws, f"A{row}", text, f_bold, fill=fill_sec)


# ---------------------------------------------------------------- year labels that follow the model's dates
import re as _re
_YTOK = _re.compile(r"FY(2[7-9]|3[0-2])")
_YCOL = {27: "C", 28: "D", 29: "E", 30: "F", 31: "G", 32: "H"}


def _lit(s):
    """Excel string literals are limited to 255 characters: split long text into joined chunks."""
    s = s.replace('"', '""')
    parts = [s[i:i + 240] for i in range(0, len(s), 240)] or [""]
    return "&".join('"' + p + '"' for p in parts)


def dynamize(wb, skip_sheets=(), skip_text=()):
    """Turn static text that names the model's own years (FY27 = first/budget year ... FY32 = fifth forecast year) into formulas
    that read the labels on Inputs row 4, so the text stays right when the first fiscal year-end changes."""
    n = 0
    for ws in wb:
        if ws.title in skip_sheets:
            continue
        for row in ws.iter_rows():
            for c in row:
                v = c.value
                if not isinstance(v, str) or v.startswith("=") or not _YTOK.search(v):
                    continue
                if any(t in v for t in skip_text):
                    continue
                out, pos = [], 0
                for m in _YTOK.finditer(v):
                    out.append(_lit(v[pos:m.start()]) if m.start() > pos else None)
                    out.append(f"Inputs!${_YCOL[int(m.group(1))]}$4")
                    pos = m.end()
                if pos < len(v):
                    out.append(_lit(v[pos:]))
                c.value = "=" + "&".join(x for x in out if x)
                n += 1
    return n


def stamp_expr(sheet, col, rows=6):
    """Fiscal year (the last 4 digits of the report-period text, e.g. 'July, 2026-June, 2027') found in the first rows of an export."""
    return "MAX(" + ",".join(f"IFERROR(VALUE(RIGHT(TRIM('{sheet}'!{col}{r}),4)),0)" for r in range(1, rows + 1)) + ")"


def make_rollover(ws, spec):
    """Year-end roll-forward tab: live checks that catch a stale budget, actuals, enrollment history or balance date."""
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 62
    for c, w in zip("BCDE", (16, 16, 30, 4)):
        ws.column_dimensions[c].width = w
    put(ws, "A1", "YEAR-END ROLL-FORWARD", f_title)
    put(ws, "A2", "Checks that the data pasted into the model matches the fiscal year set on Inputs, plus the steps for rolling to the next budget year.", f_sub)
    put(ws, "A3", "Checks needing attention", f_bold)
    hdr = ["Check", "Expected", "Found", "Status"]
    for i, t in enumerate(hdr):
        put(ws, f"{L(i+1)}6", t)
    hdr_row(ws, 6, 1, 4)
    r = 7
    first = r
    def line(label, expected, found, status, fmt="0"):
        nonlocal r
        put(ws, f"A{r}", label); put(ws, f"B{r}", expected, fmt=fmt, al=Alignment(horizontal="right"))
        put(ws, f"C{r}", found, fmt=fmt, al=Alignment(horizontal="right")); put(ws, f"D{r}", status)
        r += 1
    fy = spec["fy_end"]
    line("QuickBooks budget export is for the budget year", f"={fy}", "=" + spec["budget_stamp"],
         f'=IF(C{r}=0,"Not found - verify manually",IF(C{r}=B{r},"OK","CHECK"))')
    for k, (yr, st) in enumerate(spec["slots"]):
        line(f"Actuals slot {k+1}: export matches the year entered on Inputs", f'=IF(ISNUMBER({yr}),{yr},"-")', "=" + st,
             f'=IF(AND(NOT(ISNUMBER({yr})),C{r}=0),"Unused",IF(NOT(ISNUMBER({yr})),"CHECK",IF(C{r}=0,"Not found - verify manually",IF(C{r}=B{r},"OK","CHECK"))))')
    ys = ",".join(y for y, _ in spec["slots"])
    line("Newest actuals are the year just ended", f"={fy}-1", f"=MAX({ys})", f'=IF(C{r}=0,"No actuals loaded",IF(C{r}=B{r},"OK","CHECK"))')
    line("Enrollment history ends with the budget year", f"={fy}", "=" + spec["enr_latest"], f'=IF(C{r}=B{r},"OK","CHECK")')
    bd = spec["bal_date"]
    line("Cash balances dated within the budget year (or just before it)", f"={spec['fy_start']}-1", f"={bd}",
         f'=IF(AND({bd}>={spec["fy_start"]}-62,{bd}<={spec["fy_end_date"]}),"OK","CHECK")', fmt="m/d/yyyy")
    last = r - 1
    put(ws, "C3", f'=COUNTIF(D{first}:D{last},"CHECK")', f_bold, "0")
    put(ws, "D3", '=IF(C3=0,"OK","CHECK - see rows below")', f_bold)
    ws.conditional_formatting.add(f"D{first}:D{last}", FormulaRule(formula=[f'D{first}="CHECK"'], font=Font(name=FONT, bold=True, color="C00000")))
    ws.conditional_formatting.add(f"D{first}:D{last}", FormulaRule(formula=[f'D{first}="OK"'], font=Font(name=FONT, bold=True, color="00803C")))
    ws.conditional_formatting.add("D3", FormulaRule(formula=['D3="OK"'], font=Font(name=FONT, bold=True, color="00803C")))
    ws.conditional_formatting.add("D3", FormulaRule(formula=['LEFT(D3,5)="CHECK"'], font=Font(name=FONT, bold=True, color="C00000")))
    put(ws, "A4", spec.get("model_check", ""), f_sub)
    r += 1
    for t in spec["steps"]:
        put(ws, f"A{r}", t, f_bold if t.isupper() or t.endswith(":") else f_norm)
        r += 1
    ws.freeze_panes = "A7"
    return "$C$3"
