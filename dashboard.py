"""One-page board dashboard, shared by the detailed and the simplified workbooks.

make_dashboard(ws, src) writes a portrait one-pager. `src` gives, as Excel expressions (no leading '='),
everything the page shows. A hidden-from-print data block in columns N:X links to the model and feeds the charts.
"""
from openpyxl.chart import BarChart, LineChart, ScatterChart, Reference, Series
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter as L
from xl_common import *

NAVY, RED, GREEN, GREY = "1F3864", "C00000", "2E7D32", "7F7F7F"
MONEY = '$#,##0;[Red]($#,##0);"-"'
TILE_FILL = PatternFill("solid", fgColor="F2F5FA")
box = Side(style="thin", color="B4C0D8")


def make_dashboard(ws, src):
    ws.sheet_view.showGridLines = False
    for c in range(1, 13):
        ws.column_dimensions[L(c)].width = 10.6
    ws.column_dimensions["M"].width = 3
    ws.column_dimensions["N"].width = 34
    for c in range(15, 25):
        ws.column_dimensions[L(c)].width = 12
    n = len(src["labels"])                                    # year columns: approved budget year + forecast years
    LAST = L(14 + n)                                          # helper column of the last year
    hc = lambda row, i: f"{L(15 + i)}{row}"                  # helper cell: row, year index
    hr = lambda row: f"$O${row}:${LAST}${row}"                # helper row range over all years

    # ------------------------------------------------------------ helper data block (not printed)
    put(ws, "N1", "Dashboard data (links to the model - not printed)", f_bold)
    rows = [(3, "Fiscal year", src["labels"]), (4, "Fiscal year ending (year)", src["years"]), (5, "Enrollment", src["enroll"]),
            (6, "Total revenue", src["rev"]), (7, "Total expenses", src["exp"]), (8, "Net revenue", src["net"]),
            (9, "Ending cash & reserves", src["cash"]), (10, "Lowest month-end operating cash", src["low"]),
            (11, "Days cash on hand", src["days"]), (12, "Salaries & benefits % of revenue", src["salpct"]),
            (13, "Net tuition per student", src["nettuit"]), (14, "Cost per student", src["cost"]),
            (15, "Financial aid % of gross tuition", src["aid"]), (16, "Month of lowest operating cash", src["low_month"]),
            (17, "Ending operating cash (excl. reserves & restricted)", src["opcash"])]
    fmts = {3: None, 4: "0", 5: "#,##0", 6: NUM, 7: NUM, 8: NUM, 9: NUM, 10: NUM, 11: "0", 12: PCT, 13: NUM, 14: NUM, 15: PCT, 16: DATE, 17: NUM}
    for r, lab, exprs in rows:
        put(ws, f"N{r}", lab, f_grey)
        for i, e in enumerate(exprs):
            put(ws, hc(r, i), "=" + e, f_grey, fmts[r])
    put(ws, "N18", "Enrollment history: year ending", f_grey); put(ws, "N19", "Enrollment history: students", f_grey)
    for i, (x, y) in enumerate(zip(src["hist_x"], src["hist_y"])):
        put(ws, hc(18, i), "=" + x, f_grey, "0"); put(ws, hc(19, i), "=" + y, f_grey, "#,##0")
    names = list(src["scen"])
    blocks = [("Net revenue", "net", 21), ("Ending cash & reserves", "cash", 25), ("Enrollment", "enroll", 29), ("Lowest operating cash", "low", 33)]
    for title, key, r0 in blocks:
        put(ws, f"N{r0-1}", title + " by scenario", f_grey)
        for j, nm in enumerate(names):
            put(ws, f"N{r0+j}", nm, f_grey)
            for i, e in enumerate(src["scen"][nm][key]):
                put(ws, hc(r0 + j, i), "=" + e, f_grey, NUM)

    # ------------------------------------------------------------ title + alerts
    put(ws, "A1", f'=UPPER({src["school"]})&" - FINANCIAL DASHBOARD"', Font(name=FONT, size=16, bold=True, color=NAVY))
    put(ws, "A2", f'="Scenario: "&{src["scenario"]}&"   |   "&O3&" budget, "&P3&"-"&{LAST}3&" forecast   |   Prepared "&TEXT(TODAY(),"mmm d, yyyy")',
        Font(name=FONT, size=10, italic=True, color="595959"))
    for c in range(1, 13):
        ws.cell(row=2, column=c).border = Border(bottom=Side(style="medium", color=NAVY))
    put(ws, "A4", "WATCH LIST", Font(name=FONT, size=9, bold=True, color=RED))
    tgt = src["days_target"]
    net, low, days, enr, lab, lowm = hr(8), hr(10), hr(11), hr(5), hr(3), hr(16)
    alerts = [
        f'=IF(COUNTIF({net},"<0")=0,"","Net deficit in "&INDEX({lab},MATCH(TRUE,INDEX({net}<0,0),0))&" ("&TEXT(INDEX({net},MATCH(TRUE,INDEX({net}<0,0),0)),"$#,##0")&"); "&COUNTIF({net},"<0")&" of {n} years show a deficit")',
        f'=IF(MIN({low})>=0,"","Operating cash goes negative: low of "&TEXT(MIN({low}),"$#,##0")&" in "&TEXT(INDEX({lowm},MATCH(MIN({low}),{low},0)),"mmm yyyy"))',
        f'=IF(MIN({days})>={tgt},"","Days cash on hand falls below the "&{tgt}&"-day target: low of "&TEXT(MIN({days}),"0")&" days in "&INDEX({lab},MATCH(MIN({days}),{days},0)))',
        f'=IF(${LAST}$5>=$O$5,"","Enrollment declines from "&TEXT($O$5,"#,##0")&" to "&TEXT(${LAST}$5,"#,##0")&" ("&TEXT(${LAST}$5/$O$5-1,"0.0%")&") by "&${LAST}$3)']
    for i, f in enumerate(alerts):
        put(ws, f"A{5+i}", f, Font(name=FONT, size=9, color=RED))
        ws.row_dimensions[5 + i].height = 13
    put(ws, "A9", f'=IF(AND(A5="",A6="",A7="",A8=""),"No watch-list items in this scenario.","")', Font(name=FONT, size=9, color=GREEN))
    ws.conditional_formatting.add("A5:A8", FormulaRule(formula=['LEN(A5)>0'], font=Font(name=FONT, size=9, bold=True, color=RED)))

    # ------------------------------------------------------------ KPI tiles (2 rows x 4)
    def tile(c0, r0, label, value, vfmt, sub):
        for rr in range(r0, r0 + 3):
            for cc in range(c0, c0 + 3):
                cell = ws.cell(row=rr, column=cc)
                cell.fill = TILE_FILL
                cell.border = Border(left=box if cc == c0 else None, right=box if cc == c0 + 2 else None,
                                     top=box if rr == r0 else None, bottom=box if rr == r0 + 2 else None)
        put(ws, f"{L(c0)}{r0}", label, Font(name=FONT, size=8, bold=True, color=GREY), fill=TILE_FILL)
        put(ws, f"{L(c0)}{r0+1}", value, Font(name=FONT, size=16, bold=True, color=NAVY), vfmt, TILE_FILL, Alignment(horizontal="left"))
        put(ws, f"{L(c0)}{r0+2}", sub, Font(name=FONT, size=8, color="595959"), fill=TILE_FILL)
        ws.row_dimensions[r0 + 1].height = 26
        for rr in range(r0, r0 + 3):
            ws.merge_cells(start_row=rr, start_column=c0, end_row=rr, end_column=c0 + 2)
    cum = f"SUM($P$8:${LAST}$8)"
    tile(1, 11, f'="Enrollment "&${LAST}$3', f"=${LAST}$5", "#,##0", f'=$O$3&": "&TEXT($O$5,"#,##0")&" ("&TEXT(${LAST}$5/$O$5-1,"+0.0%;-0.0%")&")"')
    tile(4, 11, '="Net revenue "&$P$3', "=$P$8", MONEY, '=$O$3&" budget: "&TEXT($O$8,"$#,##0;($#,##0)")')
    tile(7, 11, f'="Cumulative net revenue "&$P$3&"-"&${LAST}$3', f"={cum}", MONEY, f'="Avg per year: "&TEXT({cum}/{n-1},"$#,##0;($#,##0)")')
    tile(10, 11, '="Days cash on hand "&$P$3', "=$P$11", "0", f'="Target "&{tgt}&" | forecast low "&TEXT(MIN({days}),"0")')
    tile(1, 15, "Lowest month-end operating cash", f"=MIN({low})", MONEY, f'="In "&TEXT(INDEX({lowm},MATCH(MIN({low}),{low},0)),"mmm yyyy")')
    tile(4, 15, '="Salaries & benefits % revenue "&$P$3', "=$P$12", PCT, '=$O$3&": "&TEXT($O$12,"0.0%")')
    tile(7, 15, '="Cost per student "&$P$3', "=$P$14", MONEY, '="Net tuition per student: "&TEXT($P$13,"$#,##0")&" (gap "&TEXT($P$14-$P$13,"$#,##0;($#,##0)")&")"')
    tile(10, 15, '="Financial aid % of gross tuition "&$P$3', "=$P$15", PCT, '=$O$3&": "&TEXT($O$15,"0.0%")')

    # ------------------------------------------------------------ charts
    def style_series(s, color, dash=None, marker=True):
        s.smooth = False
        s.graphicalProperties.line.solidFill = color
        s.graphicalProperties.line.width = 22000
        if dash:
            s.graphicalProperties.line.dashStyle = dash
        if marker:
            s.marker.symbol = "circle"; s.marker.size = 5
            s.marker.graphicalProperties.solidFill = color
            s.marker.graphicalProperties.line.solidFill = color

    W, H = 11.6, 7.4
    # 1 enrollment history + forecast (scatter)
    c1 = ScatterChart(); c1.title = "Enrollment"; c1.style = 2; c1.scatterStyle = "lineMarker"
    hs = Series(Reference(ws, min_col=15, max_col=24, min_row=19), Reference(ws, min_col=15, max_col=24, min_row=18), title="Actual")
    fs = Series(Reference(ws, min_col=15, max_col=14 + n, min_row=5), Reference(ws, min_col=15, max_col=14 + n, min_row=4), title="Forecast")
    style_series(hs, NAVY); style_series(fs, RED, "dash")
    c1.series.append(hs); c1.series.append(fs)
    c1.x_axis.number_format = "0"; c1.x_axis.majorUnit = 2; c1.y_axis.number_format = "#,##0"
    # 2 revenue vs expenses
    c2 = BarChart(); c2.type = "col"; c2.grouping = "clustered"; c2.title = "Revenue vs expenses"
    for r, nm, col in ((6, "Revenue", NAVY), (7, "Expenses", RED)):
        s = Series(Reference(ws, min_col=15, max_col=14 + n, min_row=r), title=nm)
        s.graphicalProperties.solidFill = col
        c2.series.append(s)
    c2.set_categories(Reference(ws, min_col=15, max_col=14 + n, min_row=3))
    c2.y_axis.number_format = '$#,##0,"K"'; c2.gapWidth = 60
    # 3 cash
    c3 = LineChart(); c3.title = "Operating cash (excludes reserves & restricted)"
    for r, nm, col, dash in ((17, "Ending operating cash", NAVY, None), (10, "Lowest month-end operating cash", RED, "dash")):
        s = Series(Reference(ws, min_col=15, max_col=14 + n, min_row=r), title=nm); style_series(s, col, dash); c3.series.append(s)
    c3.set_categories(Reference(ws, min_col=15, max_col=14 + n, min_row=3)); c3.y_axis.number_format = '$#,##0,"K"'
    # 4 scenario comparison of net revenue
    c4 = LineChart(); c4.title = "Net revenue by scenario"
    cols = {"Base": NAVY, "Downside": RED, "Upside": GREEN}
    for j, nm in enumerate(names):
        s = Series(Reference(ws, min_col=15, max_col=14 + n, min_row=21 + j), title=nm); style_series(s, cols.get(nm, GREY)); c4.series.append(s)
    c4.set_categories(Reference(ws, min_col=15, max_col=14 + n, min_row=3)); c4.y_axis.number_format = '$#,##0,"K"'
    for ch, anchor in ((c1, "A19"), (c2, "G19"), (c3, "A35"), (c4, "G35")):
        ch.width, ch.height = W, H
        ch.legend.position = "b"
        ch.y_axis.delete = False; ch.x_axis.delete = False
        ch.visible_cells_only = False
        ws.add_chart(ch, anchor)

    # ------------------------------------------------------------ tables
    r0 = 51
    put(ws, f"A{r0}", "OUTLOOK: APPROVED BUDGET AND FIVE FORECAST YEARS (selected scenario)", Font(name=FONT, size=9, bold=True, color=NAVY))
    put(ws, f"A{r0+1}", "")
    for i in range(n):
        put(ws, f"{L(4+i)}{r0+1}", f"={hc(3, i)}")
    hdr_row(ws, r0 + 1, 1, 3 + n)
    lines = [("Enrollment (students)", 5, "#,##0"), ("Total revenue", 6, NUM), ("Total expenses", 7, NUM), ("Net revenue", 8, NUM),
             ("Ending cash & reserves", 9, NUM), ("Days cash on hand", 11, "0")]
    for k, (lab, hrow, fm) in enumerate(lines):
        rr = r0 + 2 + k
        bold = lab == "Net revenue"
        put(ws, f"A{rr}", lab, f_bold if bold else f_norm)
        for i in range(n):
            put(ws, f"{L(4+i)}{rr}", f"={hc(hrow, i)}", f_bold if bold else f_norm, fm, fill_tot if bold else None, border=top if bold else None)
    ws.conditional_formatting.add(f"D{r0+5}:{L(3+n)}{r0+5}", FormulaRule(formula=[f"D{r0+5}<0"], font=Font(name=FONT, bold=True, color=RED)))
    r1 = r0 + 9
    put(ws, f"A{r1}", "SCENARIO COMPARISON", Font(name=FONT, size=9, bold=True, color=NAVY))
    heads = ["Scenario", None, None, '=$P$3&" net"', f'=${LAST}$3&" net"', "Cumulative net", f'=${LAST}$3&" cash"', "Lowest op. cash", f'=${LAST}$3&" enrollment"']
    for i, h in enumerate(heads):
        if h is not None:
            put(ws, f"{L(1+i)}{r1+1}", h)
    hdr_row(ws, r1 + 1, 1, 9)
    ws.row_dimensions[r1 + 1].height = 26
    for j, nm in enumerate(names):
        rr = r1 + 2 + j
        put(ws, f"A{rr}", nm, f_bold)
        put(ws, f"D{rr}", f"={hc(21+j, 1)}", fmt=NUM); put(ws, f"E{rr}", f"={hc(21+j, n-1)}", fmt=NUM)
        put(ws, f"F{rr}", f"=SUM({hc(21+j,1)}:{hc(21+j,n-1)})", fmt=NUM)
        put(ws, f"G{rr}", f"={hc(25+j, n-1)}", fmt=NUM); put(ws, f"H{rr}", f"=MIN({hc(33+j,0)}:{hc(33+j,n-1)})", fmt=NUM)
        put(ws, f"I{rr}", f"={hc(29+j, n-1)}", fmt="#,##0")
    ws.conditional_formatting.add(f"D{r1+2}:H{r1+1+len(names)}", FormulaRule(formula=[f"D{r1+2}<0"], font=Font(name=FONT, color=RED)))
    if src.get("sens"):
        put(ws, f"A{r1+2+len(names)}", "=" + src["sens"], Font(name=FONT, size=8, bold=True, color=NAVY))
    put(ws, f"A{r1+3+len(names)}", src.get("foot", ""), Font(name=FONT, size=8, italic=True, color="595959"))
    last = r1 + 3 + len(names)
    ws.print_area = f"A1:L{last}"
    ws.page_setup.orientation = "portrait"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_options.horizontalCentered = True
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5
