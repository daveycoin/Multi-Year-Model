"""Shared styles and helpers for the workbook builders."""
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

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
