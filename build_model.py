"""Builds the 5-year forecast + cash flow workbook driven by a QuickBooks budget export.

Usage: python3 build_model.py <quickbooks_export.xlsx> <output.xlsx>
"""
import sys
import datetime as dt
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule
import json
from dashboard import make_dashboard
from xl_common import dynamize, stamp_expr, make_rollover
import polish as _polish

SRC, OUT = sys.argv[1], sys.argv[2]
ACTUALS, ENR_PATH = {}, None      # optional: --actuals 2024=file ... --enrollment history.xlsx
ACTIVE_SCEN, SNAP_PATH, CARRY, FYE_ARG = "Base", None, None, None   # optional: --scenario Downside --snapshots snapshots.json
_a, _i = sys.argv[3:], 0
while _i < len(_a):
    if _a[_i] == "--actuals":
        _i += 1
        while _i < len(_a) and not _a[_i].startswith("--"):
            _y, _p = _a[_i].split("=", 1)
            ACTUALS[int(_y)] = _p
            _i += 1
    elif _a[_i] == "--enrollment":
        ENR_PATH = _a[_i + 1]
        _i += 2
    elif _a[_i] == "--scenario":
        ACTIVE_SCEN = _a[_i + 1]
        _i += 2
    elif _a[_i] == "--snapshots":
        SNAP_PATH = _a[_i + 1]
        _i += 2
    elif _a[_i] == "--carry":
        CARRY = _a[_i + 1]
        _i += 2
    elif _a[_i] == "--first-year-end":
        FYE_ARG = dt.date.fromisoformat(_a[_i + 1])
        _i += 2
    else:
        _i += 1
import carry as _carry
# first fiscal year-end: --first-year-end, else the budget export's report period, else the old workbook's date, else 6/30/2027
FYE = dt.date(2027, 6, 30)
OLDWB, SHIFT = None, 0
if CARRY:
    OLDWB = _carry.load_old(CARRY)
    _o = OLDWB["Inputs"]["C5"].value
    FYE = dt.date(_o.year, _o.month, _o.day)
FYE = FYE_ARG or _carry.detect_fy_end(SRC, FYE)
if OLDWB:
    SHIFT = max(0, FYE.year - OLDWB["Inputs"]["C5"].value.year)
NY = 5  # forecast years (FY28-FY32)
NYR = NY + 1  # year columns: the approved current budget (FY27) + the forecast years
SW = 17  # columns per actuals slot on Actuals Import
SLOT_L = [L(1 + SW * k) for k in range(5)]

# ---------------------------------------------------------------- styles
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


# ---------------------------------------------------------------- parse QB export
src_wb = openpyxl.load_workbook(SRC)
src = src_wb.active
SECT = {"Revenue": "Revenue", "Cost of Goods Sold": "COGS", "Expenditures": "Expense",
        "Other Revenue": "Other Revenue", "Other Expenditures": "Other Expense"}
NET_ROWS = {"Gross Profit", "Net Operating Revenue", "Net Other Revenue", "Net Revenue", "Net Income"}
lines, section_now, cat_now = [], "", ""
for r in range(1, src.max_row + 1):
    lab = src.cell(r, 1).value
    lab = (lab or "").strip() if isinstance(lab, str) else ("" if lab is None else str(lab))
    val = src.cell(r, 2).value
    if lab in SECT:
        section_now, cat_now = SECT[lab], SECT[lab]
        continue
    if len(lab) > 2 and lab[1] == " " and lab[0].isdigit():
        cat_now = lab
    is_num = isinstance(val, (int, float)) or (isinstance(val, str) and val.startswith("="))
    if lab and is_num and not lab.startswith("Total ") and lab not in NET_ROWS:
        acct = lab[:6] if len(lab) > 7 and lab[:6].isdigit() and lab[6] == " " else None
        key = acct or lab
        base = val if isinstance(val, (int, float)) else 0
        lines.append(dict(type="Revenue" if "Revenue" in section_now else "Expense",
                          cat=cat_now, key=key, desc=lab, base=base))
keys = [l["key"] for l in lines]
assert len(keys) == len(set(keys)), "duplicate keys in export"

# ---------------------------------------------------------------- default drivers
AID_KEYS = {"400193", "400194", "400195", "400196", "400199", "400201"}      # financial aid & discount lines (scenario group "Aid")
GIVING_KEYS = {"400080", "400081", "400084", "400191", "400192"}             # giving lines (scenario group "Giving")
MAN = {  # key -> manual FY28..FY31
    "400187": [380000, 360000, 360000, 360000],
    "400180": [0, 0, 0, 0],
    "400126": [3000, 3000, 3000, 3000],
    "400194": [-325000, -325000, -325000, -325000],
    "400191": [50000, 0, 0, 0],
}
METHOD = {
    "400186": "Tuition Index", "400188": "Flat", "400181": "Enrollment", "400183": "Enrollment",
    "400124": "Reserve Yield", "500267": "% of Salaries", "500274": "% of Salaries",
    "500273": "% of Salaries", "500268": "Benefits", "500269": "Benefits", "500270": "Tuition Index",
    "500272": "Flat", "500275": "Salary", "500276": "Salary", "500277": "Salary", "500278": "Salary",
    "500279": "Salary", "500280": "Salary", "Food Service": "Per Student",
    "500123": "Debt", "500125": "Debt", "500393": "Enrollment",
}
FLAT_REV = {"400193", "400195", "400196", "400133", "400134", "400197", "400198", "400080", "400081",
            "400084", "400192"}
TUITION_PLAN = {"400186", "400187", "400188", "400189", "400193", "400194", "400195", "400196", "400183"}
JUL_LUMP = {"400180", "400181", "400184", "400185", "400199", "400201", "400080", "400081", "400084",
            "400191", "400192"}
for l in lines:
    k = l["key"]
    if k in MAN:
        l["method"] = "Manual"
    elif k in METHOD:
        l["method"] = METHOD[k]
    elif l["type"] == "Revenue" or l["base"] == 0:
        l["method"] = "Flat"
    else:
        l["method"] = "Inflation"
    l["profile"] = "Tuition Plan" if k in TUITION_PLAN else ("Jul Lump" if k in JUL_LUMP else "Even")
    l["manual"] = MAN.get(k)

METHODS = ["Flat", "Inflation", "Salary", "Benefits", "Per Student", "Enrollment", "Tuition Index",
           "% of Salaries", "Debt", "Reserve Yield", "Trend", "Manual"]
PROFILES = ["Tuition Plan", "Even", "Jul Lump", "Custom A", "Custom B"]

wb = openpyxl.Workbook()
wsS = wb.active
wsS.title = "Summary"
wsD = wb.create_sheet("Dashboard", 0)
wsMV = wb.create_sheet("Multi-Year View", 2)
wsI = wb.create_sheet("Inputs")
wsE = wb.create_sheet("Enrollment")
wsF = wb.create_sheet("Forecast Detail")
wsT = wb.create_sheet("Trend")
wsC = wb.create_sheet("Cash Flow")
wsCS = wb.create_sheet("CF Summary")
wsSc = wb.create_sheet("Scenarios")
wsQ = wb.create_sheet("QB Import")
wsA = wb.create_sheet("Actuals Import")
wsM = wb.create_sheet("Actuals Map")
wsRO = wb.create_sheet("Rollover")
wsR = wb.create_sheet("Read Me")
for ws in wb:
    ws.sheet_view.showGridLines = False
YC = ["C", "D", "E", "F", "G", "H"]     # Inputs year columns (FY27 budget + 5 forecast years)
FY = ["G", "H", "I", "J", "K", "L"]     # Forecast Detail year columns
FD_MAN = ["M", "N", "O", "P", "Q"]       # Forecast Detail manual amounts FY28-FY32
FD_OVR, FD_QB, FD_GRP = "R", "S", "T"    # FY27 override, FY27 per QuickBooks, scenario group
SC = ["B", "C", "D", "E", "F", "G"]     # Summary / Enrollment / CF Summary year columns
AC = ["B", "C", "D", "E", "F"]           # prior-year actual slots (Trend)

# ================================================================= QB IMPORT
QN = 600
TR1 = 54   # first detail row on Trend (mirrors Forecast Detail row 8)
for r in range(1, src.max_row + 1):
    for c in (1, 2, 3):
        v = src.cell(r, c).value
        if v is not None:
            wsQ.cell(r, c).value = v
            wsQ.cell(r, c).font = f_norm
            if c > 1:
                wsQ.cell(r, c).number_format = NUM
for r in range(1, QN + 1):
    prevE = f"E{r-1}" if r > 1 else '""'
    prevF = f"F{r-1}" if r > 1 else '""'
    put(wsQ, f"D{r}", f'=TRIM(A{r})', f_link)
    put(wsQ, f"E{r}", f'=IF(D{r}="Revenue","Revenue",IF(D{r}="Cost of Goods Sold","COGS",IF(D{r}="Expenditures","Expense",'
        f'IF(D{r}="Other Revenue","Other Revenue",IF(D{r}="Other Expenditures","Other Expense",{prevE})))))', f_link)
    put(wsQ, f"F{r}", f'=IF(OR(D{r}="Revenue",D{r}="Cost of Goods Sold",D{r}="Expenditures",D{r}="Other Revenue",D{r}="Other Expenditures"),E{r},'
        f'IF(AND(LEN(D{r})>2,MID(D{r},2,1)=" ",ISNUMBER(VALUE(LEFT(D{r},1)))),D{r},{prevF}))', f_link)
    put(wsQ, f"G{r}", f'=IF(AND(D{r}<>"",ISNUMBER(B{r}),LEFT(D{r},6)<>"Total ",D{r}<>"Net Income",D{r}<>"Gross Profit",D{r}<>"Net Operating Revenue",'
        f'D{r}<>"Net Other Revenue",D{r}<>"Net Revenue"),1,0)', f_link)
    put(wsQ, f"H{r}", f'=IF(G{r}=1,IF(AND(LEN(D{r})>7,ISNUMBER(VALUE(LEFT(D{r},6))),MID(D{r},7,1)=" "),LEFT(D{r},6),D{r}),"")', f_link)
    put(wsQ, f"I{r}", f"=IF(G{r}=1,IF(COUNTIF('Forecast Detail'!$C$8:$C$400,H{r})=0,\"UNMAPPED\",\"OK\"),\"\")", f_link)
for c, w in zip("ABCDEFGHI", [52, 16, 14, 4, 16, 34, 9, 40, 12]):
    wsQ.column_dimensions[c].width = w
# instructions box to the right
put(wsQ, "K1", "HOW TO IMPORT", f_bold)
for i, t in enumerate(["1. In QuickBooks, export the Budget Overview P&L report to Excel.",
                       "2. Clear columns A:C on this tab (do NOT touch columns D:I).",
                       "3. Paste the whole export so its first row lands in A1.",
                       "4. Check the status line at the top of the Summary tab.",
                       "Columns D:I (green) are helper formulas that read the pasted data.",
                       "Any account flagged UNMAPPED in column I is held flat in the forecast",
                       "under its Major Category; add it to Forecast Detail to forecast it."], start=2):
    put(wsQ, f"K{i}", t)
wsQ.column_dimensions["K"].width = 70
wsQ.freeze_panes = "A2"

# ================================================================= INPUTS
ws = wsI
put(ws, "A1", "INPUTS & ASSUMPTIONS", f_title)
put(ws, "A2", "Blue-on-yellow cells are inputs. Everything else is calculated. FY27 = the QuickBooks budget (adjust lines on Forecast Detail column P); growth assumptions apply to FY28 onward.", f_sub)
put(ws, "A3", "School name", f_bold); inp(ws, "C3", "Trinity Presbyterian School")
ws.column_dimensions["A"].width = 50
for c in range(2, 17):
    ws.column_dimensions[L(c)].width = 12.5
R_LBL, R_END, R_START = 4, 5, 6
put(ws, f"A{R_LBL}", "Fiscal year", f_hdr)
hdr_row(ws, R_LBL, 1, 2 + NYR)
put(ws, f"A{R_END}", "Fiscal year ending")
put(ws, f"A{R_START}", "Fiscal year starting")
for i, c in enumerate(YC):
    if i == 0:
        inp(ws, f"{c}{R_END}", FYE, "m/d/yyyy")
    else:
        put(ws, f"{c}{R_END}", f"=EOMONTH({YC[i-1]}{R_END},12)", fmt="m/d/yyyy")
    put(ws, f"{c}{R_LBL}", f'="FY"&TEXT({c}{R_END},"yy")', f_hdr, fill=fill_hdr, al=Alignment(horizontal="center"))
    put(ws, f"{c}{R_START}", f"=EOMONTH({c}{R_END},-12)+1", fmt="m/d/yyyy")
R_TUIT, R_SAL, R_BEN, R_INFL, R_YLD, R_DEBTEND, R_DEBTMO, R_INTBASE = 9, 10, 11, 12, 13, 14, 15, 16
section(ws, 8, "Growth assumptions  (FY27 is the approved budget; assumptions drive FY28-FY32)", 2 + NYR)
rows = [(R_TUIT, "Tuition rate increase %", [0.04, 0.05, 0.045, 0.045, 0.04, 0.04], "Raises the grade rates on Enrollment (FY28+). FY27 is already in the budget: grey = reference only"),
        (R_SAL, "Salary increase %", [0.025, 0.03, 0.03, 0.03, 0.03, 0.03], "Lines using the 'Salary' method (FY28+; FY27 grey = reference only)"),
        (R_BEN, "Benefits cost increase % (medical, dental)", [None, 0.03, 0.03, 0.03, 0.03, 0.03], "Lines using the 'Benefits' method"),
        (R_INFL, "General inflation %", [None, 0.03, 0.03, 0.03, 0.03, 0.03], "Lines using 'Inflation' and 'Per Student'"),
        (R_YLD, "Yield on interest-earning balances %", [None, 0.014, 0.014, 0.014, 0.014, 0.014], "Applied to prior year-end balances; 'Reserve Yield' method")]
for r, lab, vals, note in rows:
    put(ws, f"A{r}", lab)
    for c, v in zip(YC, vals):
        if v is not None:
            if c == YC[0]:      # FY27 is the QuickBooks budget: growth % is shown for reference and drives nothing
                put(ws, f"{c}{r}", v, Font(name=FONT, size=10, italic=True, color="808080"), PCT)
            else:
                inp(ws, f"{c}{r}", v, PCT)
    put(ws, f"{L(3 + NYR)}{r}", note, f_sub)
put(ws, f"A{R_DEBTEND}", "Final mortgage payment date")
inp(ws, f"C{R_DEBTEND}", dt.date(2029, 10, 31), "m/d/yyyy")
put(ws, f"{L(3 + NYR)}{R_DEBTEND}", "Lines using the 'Debt' method stop after this month", f_sub)
put(ws, f"A{R_DEBTMO}", "Months of debt service paid in fiscal year")
for c in YC:
    put(ws, f"{c}{R_DEBTMO}", f"=MAX(0,MIN(12,(YEAR($C${R_DEBTEND})-YEAR({c}{R_START}))*12+MONTH($C${R_DEBTEND})-MONTH({c}{R_START})+1))", fmt="0")
put(ws, f"A{R_INTBASE}", "Interest-earning balance at prior year-end")

# --- scenarios
R_SC = 18
SCEN = ["Base", "Downside", "Upside"]
section(ws, R_SC, "Scenarios  (levers shift the base assumptions above and the enrollment roll-forward; pick the active one here)", 2 + NYR)
put(ws, f"A{R_SC+1}", "Active scenario", f_bold); inp(ws, f"C{R_SC+1}", ACTIVE_SCEN)
put(ws, f"D{R_SC+1}", f"=MATCH(C{R_SC+1},C{R_SC+2}:E{R_SC+2},0)", f_grey, "0")
put(ws, f"E{R_SC+1}", "<- scenario # (1 = Base)", f_grey)
dvs = DataValidation(type="list", formula1='"Base,Downside,Upside"', allow_blank=False)
ws.add_data_validation(dvs); dvs.add(f"C{R_SC+1}")
for i, t in enumerate(["Lever", "Unit"] + SCEN + ["Active"]):
    put(ws, f"{L(i+1)}{R_SC+2}", t)
hdr_row(ws, R_SC + 2, 1, 6)
levers = [("ret", "Retention adjustment (all grades, capped at 100%)", "pts", PCT, [0, -0.015, 0.01]),
          ("new", "New-student adjustment", "%", PCT, [0, -0.20, 0.15]),
          ("tui", "Tuition increase adjustment (each year)", "pts", PCT, [0, -0.005, 0.005]),
          ("sal", "Salary increase adjustment (each year)", "pts", PCT, [0, 0.0025, 0]),
          ("ben", "Benefits cost adjustment (each year)", "pts", PCT, [0, 0.015, 0]),
          ("inf", "General inflation adjustment (each year)", "pts", PCT, [0, 0.005, -0.005]),
          ("aid", "Financial aid & discounts (level change)", "%", PCT, [0, 0.10, -0.05]),
          ("giv", "Giving & contributions (level change)", "%", PCT, [0, -0.10, 0.10]),
          ("yld", "Interest yield adjustment", "pts", PCT, [0, -0.005, 0.005])]
SL = {}
for k, (code, lab, unit, fm, vals) in enumerate(levers):
    r = R_SC + 3 + k
    SL[code] = f"Inputs!$F${r}"
    put(ws, f"A{r}", lab); put(ws, f"B{r}", unit, f_grey, al=Alignment(horizontal="center"))
    for j, v in enumerate(vals):
        inp(ws, f"{L(3+j)}{r}", v, fm)
    put(ws, f"F{r}", f"=INDEX(C{r}:E{r},$D${R_SC+1})", f_bold, fm)
R_DAYS = R_SC + 3 + len(levers)          # 30
put(ws, f"A{R_DAYS}", "Board target: days cash on hand"); inp(ws, f"C{R_DAYS}", 90, "0")
put(ws, f"H{R_DAYS}", "Used for the dashboard watch list (set by the board)", f_sub)
R_EFF = R_DAYS + 1                         # 31 header
put(ws, f"A{R_EFF}", "Effective growth assumptions (base + active scenario) - used by the model")
for i, c in enumerate(YC):
    put(ws, f"{c}{R_EFF}", f"={c}${R_LBL}")
hdr_row(ws, R_EFF, 1, 2 + NYR)
eff = [("Tuition rate increase %", R_TUIT, "tui"), ("Salary increase %", R_SAL, "sal"), ("Benefits cost increase %", R_BEN, "ben"),
       ("General inflation %", R_INFL, "inf"), ("Yield on interest-earning balances %", R_YLD, "yld")]
EFFROW = {}
for k, (lab, base_r, code) in enumerate(eff):
    r = R_EFF + 1 + k
    EFFROW[base_r] = r
    put(ws, f"A{r}", lab)
    for i, c in enumerate(YC):
        if i == 0:
            if base_r in (R_TUIT, R_SAL):
                put(ws, f"{c}{r}", f"={c}{base_r}", f_grey, PCT)
        else:
            put(ws, f"{c}{r}", f"={c}{base_r}+{SL[code]}", fmt=PCT)
# the rest of the model reads the effective rows
R_TUIT, R_SAL, R_BEN, R_INFL, R_YLD = (EFFROW[x] for x in (R_TUIT, R_SAL, R_BEN, R_INFL, R_YLD))

# --- strategic plan initiatives
R_IT = R_EFF + 7
section(ws, R_IT, "Strategic plan initiatives  (Operating = flows through the P&L; Capital = cash only, no P&L)", 4 + 2 * NYR)
h = ["Initiative", "Type", "On? (Y/N)", "Spend month (0=even, 1=Jul)"] + \
    [f'="Cost "&{c}${R_LBL}' for c in YC] + [f'="Offset "&{c}${R_LBL}' for c in YC]
for i, t in enumerate(h):
    put(ws, f"{L(i+1)}{R_IT+1}", t)
hdr_row(ws, R_IT + 1, 1, 4 + 2 * NYR)
ws.row_dimensions[R_IT + 1].height = 40
IT1, IT2 = R_IT + 2, R_IT + 11      # rows 20..29
seed = {0: ("Additional LS teacher (prior model: +$50k/yr)", "Operating", "Y", 0, [0, 50000, 100000, 150000, 200000, 250000], [0] * NYR),
        1: ("Lower School reconfiguration (enter cost)", "Capital", "Y", 0, [0] * NYR, [0] * NYR)}
for i, r in enumerate(range(IT1, IT2 + 1)):
    s = seed.get(i)
    inp(ws, f"A{r}", s[0] if s else None)
    inp(ws, f"B{r}", s[1] if s else None)
    inp(ws, f"C{r}", s[2] if s else None)
    inp(ws, f"D{r}", s[3] if s else None, "0")
    for j in range(NYR):
        inp(ws, f"{L(5+j)}{r}", s[4][j] if s else None, NUM)
        inp(ws, f"{L(5+NYR+j)}{r}", s[5][j] if s else None, NUM)
R_ITOP, R_ITCAP = IT2 + 2, IT2 + 3   # 31, 32
put(ws, f"A{R_ITOP}", "Operating initiatives - net cost to P&L", f_bold)
put(ws, f"A{R_ITCAP}", "Capital initiatives - net cash cost", f_bold)
for j in range(NYR):
    c, o = L(5 + j), L(5 + NYR + j)
    put(ws, f"{c}{R_ITOP}", f'=SUMPRODUCT(($B${IT1}:$B${IT2}="Operating")*($C${IT1}:$C${IT2}="Y")*({c}${IT1}:{c}${IT2}-{o}${IT1}:{o}${IT2}))', f_bold, NUM, fill_tot, border=top)
    put(ws, f"{c}{R_ITCAP}", f'=SUMPRODUCT(($B${IT1}:$B${IT2}="Capital")*($C${IT1}:$C${IT2}="Y")*({c}${IT1}:{c}${IT2}-{o}${IT1}:{o}${IT2}))', f_bold, NUM, fill_tot)
dv = DataValidation(type="list", formula1='"Operating,Capital"', allow_blank=True)
dv2 = DataValidation(type="list", formula1='"Y,N"', allow_blank=True)
ws.add_data_validation(dv); ws.add_data_validation(dv2)
dv.add(f"B{IT1}:B{IT2}"); dv2.add(f"C{IT1}:C{IT2}")

# --- capital projects
R_CP = R_ITCAP + 2   # 34
section(ws, R_CP, "Capital projects & equipment (cash only; outside the operating P&L)", 2 + NYR)
put(ws, f"A{R_CP+1}", "Project"); put(ws, f"B{R_CP+1}", "Spend month (0=even, 1=Jul)")
for c in YC:
    put(ws, f"{c}{R_CP+1}", f"={c}${R_LBL}")
hdr_row(ws, R_CP + 1, 1, 2 + NYR)
ws.row_dimensions[R_CP + 1].height = 40
CP1, CP2 = R_CP + 2, R_CP + 7
for r in range(CP1, CP2 + 1):
    inp(ws, f"A{r}"); inp(ws, f"B{r}", 0 if r > CP1 else 0, "0")
    for c in YC:
        inp(ws, f"{c}{r}", None, NUM)
ws[f"A{CP1}"].value = "Example: roof replacement"
R_CPT = CP2 + 1
put(ws, f"A{R_CPT}", "Total capital projects", f_bold)
for c in YC:
    put(ws, f"{c}{R_CPT}", f"=SUM({c}{CP1}:{c}{CP2})", f_bold, NUM, fill_tot, border=top)

# --- reserve funding
R_RF = R_CPT + 2
section(ws, R_RF, "Reserve funding (transfer from operating cash to reserves; cash-neutral overall)", 2 + NYR)
put(ws, f"A{R_RF+1}", "Transfer"); put(ws, f"B{R_RF+1}", "Month (0=even, 1=Jul)")
for c in YC:
    put(ws, f"{c}{R_RF+1}", f"={c}${R_LBL}")
hdr_row(ws, R_RF + 1, 1, 2 + NYR)
ws.row_dimensions[R_RF + 1].height = 40
RF1, RF2 = R_RF + 2, R_RF + 3
for r, t in [(RF1, "Operating reserve funding"), (RF2, "Repair & replacement (R&R) reserve funding")]:
    put(ws, f"A{r}", t); inp(ws, f"B{r}", 12, "0")
    for c in YC:
        inp(ws, f"{c}{r}", 0, NUM)
R_RFT = RF2 + 1
put(ws, f"A{R_RFT}", "Total reserve funding", f_bold)
for c in YC:
    put(ws, f"{c}{R_RFT}", f"=SUM({c}{RF1}:{c}{RF2})", f_bold, NUM, fill_tot, border=top)

# --- opening balances
R_OB = R_RFT + 2
section(ws, R_OB, "Opening cash & reserve balances", 2 + NYR)
put(ws, f"A{R_OB+1}", "Cash balances below are as of (month-end date)", f_bold)
inp(ws, f"B{R_OB+1}", dt.date(2026, 6, 30), "m/d/yyyy")
R_OBK = R_OB + 1                                     # months of the budget year already closed at the balance date
put(ws, f"C{R_OBK}", f"=EOMONTH(B{R_OBK},0)", f_grey, "m/d/yyyy")
put(ws, f"D{R_OBK}", f"=MAX(0,MIN({12*NYR},(YEAR(C{R_OBK})-YEAR($C${R_START}))*12+MONTH(C{R_OBK})-MONTH($C${R_START})+1))", f_grey, "0")
put(ws, f"E{R_OBK}", f'="<- balance month-end, and fiscal months of "&$C${R_LBL}&" on or before it. The cash flow is anchored here: earlier months are budget-based estimates."', f_sub)
for i, t in enumerate(["Account", "Available for operations? (Y/N)", "Earns interest? (Y/N)", "Balance"]):
    put(ws, f"{L(i+1)}{R_OB+2}", t)
hdr_row(ws, R_OB + 2, 1, 4)
ws.row_dimensions[R_OB + 2].height = 40
acc = [("Operating Account", "Y", "N", 134596.05), ("Contingency", "N", "Y", 441027.78), ("S4K", "N", "Y", 167658.20),
       ("PPP Reserve Account", "Y", "Y", 1029181.76), ("Development Account", "N", "Y", 433920.19)]
OB1 = R_OB + 3
for i, (n, a, e, b) in enumerate(acc):
    r = OB1 + i
    inp(ws, f"A{r}", n); inp(ws, f"B{r}", a); inp(ws, f"C{r}", e); inp(ws, f"D{r}", b, NUM)
OB2 = OB1 + len(acc) - 1
dv2.add(f"B{OB1}:C{OB2}")
R_OBA, R_OBR, R_OBE = OB2 + 1, OB2 + 2, OB2 + 3
put(ws, f"A{R_OBA}", "Operating cash available (at the balance date)", f_bold)
put(ws, f"D{R_OBA}", f'=SUMIF(B{OB1}:B{OB2},"Y",D{OB1}:D{OB2})', f_bold, NUM, fill_tot, border=top)
put(ws, f"A{R_OBR}", "Reserves & restricted (at the balance date)", f_bold)
put(ws, f"D{R_OBR}", f'=SUMIF(B{OB1}:B{OB2},"N",D{OB1}:D{OB2})', f_bold, NUM, fill_tot)
put(ws, f"A{R_OBE}", "Interest-earning balances (at the balance date)", f_bold)
put(ws, f"D{R_OBE}", f'=SUMIF(C{OB1}:C{OB2},"Y",D{OB1}:D{OB2})', f_bold, NUM, fill_tot)
put(ws, f"E{OB1}", "Enter the latest bank and reserve balances and set the date above.", f_sub)
# interest base row
for i, c in enumerate(YC):
    if i == 0:
        continue
    put(ws, f"{c}{R_INTBASE}", f"=$D${R_OBE}+SUM($C${R_RFT}:{YC[i-1]}{R_RFT})", fmt=NUM)
put(ws, f"{L(3 + NYR)}{R_INTBASE}", "Opening earning balances + reserve funding to date", f_sub)

# --- payment plans
R_PP = R_OBE + 2
section(ws, R_PP, "Tuition payment plans (drives monthly cash receipts)", 16)
for i, t in enumerate(["Plan", "Students", "% of tuition"]):
    put(ws, f"{L(i+1)}{R_PP+1}", t)
hdr_row(ws, R_PP + 1, 1, 3)
PP1 = R_PP + 2
plans = [("Plan A - 1 annual payment (June 30)", 94), ("Plan B - 4 payments (May/Aug/Nov/Feb)", 96),
         ("Plan C - 12 monthly payments (May-April), incl. S4K & employees", 385)]
for i, (n, cnt) in enumerate(plans):
    r = PP1 + i
    put(ws, f"A{r}", n); inp(ws, f"B{r}", cnt, "0")
    put(ws, f"C{r}", f"=B{r}/SUM($B${PP1}:$B${PP1+2})", fmt=PCT)
R_PT = PP1 + 3
put(ws, f"A{R_PT}", "Total students in plans", f_bold)
put(ws, f"B{R_PT}", f"=SUM(B{PP1}:B{PP1+2})", f_bold, "0", fill_tot, border=top)
R_SCH = R_PT + 2
put(ws, f"A{R_SCH}", "Payment schedule: % of a plan's annual tuition received in each period", f_bold)
periods = ["Prior May", "Prior Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec", "Jan", "Feb", "Mar", "Apr", "May", "Jun"]
def period_hdr(row, first):
    put(ws, f"A{row}", first)
    for i, p in enumerate(periods):
        put(ws, f"{L(2+i)}{row}", p)
    put(ws, f"P{row}", "Total")
    hdr_row(ws, row, 1, 16)
period_hdr(R_SCH + 1, "Plan")
SCH1 = R_SCH + 2
# share of a plan's annual tuition received in each period (index into `periods`: 0 = prior May, 1 = prior Jun, 2 = Jul ... 13 = Jun)
sched = {0: {1: 1.0},                                    # Plan A: one payment by June 30
         1: {0: .25, 3: .25, 6: .25, 9: .25},            # Plan B: May (prior year), Aug, Nov, Feb
         2: {i: 1 / 12 for i in range(0, 12)}}           # Plan C: 12 payments, May (prior year) through April
for i in range(3):
    r = SCH1 + i
    put(ws, f"A{r}", plans[i][0].split(" - ")[0])
    for p in range(14):
        v = sched[i].get(p, 0)
        inp(ws, f"{L(2+p)}{r}", v, PCT)
    put(ws, f"P{r}", f"=SUM(B{r}:O{r})", fmt=PCT)
R_PR = SCH1 + 4
put(ws, f"A{R_PR-1}", "Cash timing profiles: % of a fiscal year's amount received/paid in each period (used by Forecast Detail column F)", f_bold)
period_hdr(R_PR, "Profile")
PR1 = R_PR + 1
prof_rows = {}
for i, p in enumerate(PROFILES):
    r = PR1 + i
    prof_rows[p] = r
    put(ws, f"A{r}", p)
    if p == "Tuition Plan":
        for k in range(14):
            col = L(2 + k)
            put(ws, f"{col}{r}", f"=SUMPRODUCT($C${PP1}:$C${PP1+2},{col}{SCH1}:{col}{SCH1+2})", fmt=PCT)
    else:
        vals = [0] * 14
        if p == "Even":
            vals = [0, 0] + [1 / 12] * 12
        elif p == "Jul Lump":
            vals[2] = 1
        elif p == "Custom A":
            vals[5] = .5; vals[10] = .5
        elif p == "Custom B":
            vals[13] = 1
        for k in range(14):
            inp(ws, f"{L(2+k)}{r}", vals[k], PCT)
    put(ws, f"P{r}", f"=SUM(B{r}:O{r})", fmt=PCT)
R_PRCHK = PR1 + 5
put(ws, f"A{R_PRCHK}", "Profile rows must total 100%", f_sub)
ws.conditional_formatting.add(f"P{PR1}:P{PR1+4}", FormulaRule(formula=[f"ABS(P{PR1}-1)>0.0001"], fill=PatternFill("solid", bgColor="FFC7CE")))
ws.conditional_formatting.add(f"P{SCH1}:P{SCH1+2}", FormulaRule(formula=[f"ABS(P{SCH1}-1)>0.0001"], fill=PatternFill("solid", bgColor="FFC7CE")))

# --- trend analysis settings
R_TR = R_PRCHK + 2
section(ws, R_TR, "Prior-year actuals & trend recommendation (see Actuals Import and Trend tabs)", 7)
put(ws, f"A{R_TR+1}", "Actuals slot (paste export on Actuals Import)", f_bold)
put(ws, f"C{R_TR+1}", "FY ending (e.g. 2026)", f_bold)
AY1 = R_TR + 2
slot_cols = SLOT_L
for k in range(5):
    put(ws, f"A{AY1+k}", f"Slot {k+1} ({'oldest' if k == 0 else 'newest' if k == 4 else 'next'}): paste at {slot_cols[k]}1 on Actuals Import")
    inp(ws, f"C{AY1+k}", None, "0")
put(ws, f"H{AY1}", "Enter the fiscal year (ending June 30) of each pasted export, oldest to newest. Blank = slot unused.", f_sub)
R_TRM, R_TRR, R_TRT = AY1 + 5, AY1 + 6, AY1 + 7
put(ws, f"A{R_TRM}", "Default recommendation method"); inp(ws, f"C{R_TRM}", "Linear Trend")
put(ws, f"H{R_TRM}", "Last Actual / Average / Linear Trend / Growth (override per line on Trend tab)", f_sub)
put(ws, f"A{R_TRR}", "Round recommendation to nearest $"); inp(ws, f"C{R_TRR}", 100, NUM)
put(ws, f"A{R_TRT}", "Flag lines that differ from FY27 budget by more than"); inp(ws, f"C{R_TRT}", 0.10, PCT)
dvt = DataValidation(type="list", formula1='"Last Actual,Average,Linear Trend,Growth"', allow_blank=True)
ws.add_data_validation(dvt); dvt.add(f"C{R_TRM}")
ws.freeze_panes = "B7"

# ================================================================= ENROLLMENT
ws = wsE
put(ws, "A1", "ENROLLMENT & TUITION RATES", f_title)
put(ws, "A2", "FY27 enrollment and rates are inputs. Later years roll each grade forward: prior grade x retention + new students. History below suggests the assumptions.", f_sub)
ws.column_dimensions["A"].width = 44
for c in range(2, 17):
    ws.column_dimensions[L(c)].width = 13
grades = ["K-3 (5 day)", "K-3 (3 day)", "K-4", "K5", "1st", "2nd", "3rd", "4th", "5th", "6th", "7th", "8th", "9th", "10th", "11th", "12th"]
hgrades = ["K3", "K4", "K5", "1st", "2nd", "3rd", "4th", "5th", "6th", "7th", "8th", "9th", "10th", "11th", "12th"]
enr27 = [21, 4, 44, 53, 45, 37, 33, 36, 36, 40, 34, 37, 45, 44, 43, 30]
rate27 = [8958.56, 5400, 10510.24, 13198.64, 15895.36, 15895.36, 15895.36, 16672.24, 16672.24, 17899.44, 17899.44, 17899.44, 18075.2, 18075.2, 18075.2, 18075.2]
ret_seed = [None, None] + [0.96] * 14
new_seed = [20, 4, 13, 3, 2, 1, 1, 1, 1, 4, 2, 2, 4, 1, 1, 0]
HY = ["2017-18", "2018-19", "2019-20", "2020-21", "2021-22", "2022-23", "2023-24", "2024-25", "2025-26", "2026-27"]
hist = None
if ENR_PATH:
    _hw = openpyxl.load_workbook(ENR_PATH)["Sheet1 (2)"]
    hist, k3_split, k4_total = [], None, None
    for r in range(6, 21):
        row = []
        for c in range(2, 12):
            v = _hw.cell(r, c).value
            if isinstance(v, str) and v.startswith("="):
                parts = [int(x) for x in v[1:].split("+")]
                if r == 6 and c == 11:
                    k3_split = parts
                v = sum(parts)
            row.append(v)
        hist.append(row)
    # FY27 enrollment from the 2026-27 column
    cur = [h[9] for h in hist]
    k3a, k3b = (k3_split[1], k3_split[0]) if k3_split and len(k3_split) == 2 else (cur[0], 0)
    enr27 = [k3a, k3b] + cur[1:]
    # history-based seeds (net progression: retention capped at 100%, surplus = new students)
    for j in range(1, 15):
        ratios = [hist[j][t] / hist[j - 1][t - 1] for t in range(1, 10) if hist[j - 1][t - 1]]
        r5 = sum(ratios[-5:]) / len(ratios[-5:])
        prevavg = sum(hist[j - 1][t - 1] for t in range(5, 10)) / 5
        gi = j + 1
        ret_seed[gi] = round(min(1, r5), 2)
        new_seed[gi] = round(max(0, r5 - 1) * prevavg)
# the user's own edits to the original model (kept as-is)
USER_RET = {2: 1.0, 3: 1.0}
USER_NEW = {0: 20, 1: 0, 2: 20, 3: 8}
for k, v in USER_RET.items():
    ret_seed[k] = v
for k, v in USER_NEW.items():
    new_seed[k] = v
# One retention rate now applies to every grade and year. Grade-specific retention from earlier versions is folded into
# the new-student inputs so the FY28 starting point is preserved (negative differences are floored at zero students).
RET_ALL = min(v for v in ret_seed[2:])      # lowest grade rate: no grade needs negative new students, so the earlier forecast is preserved
for gi in range(2, 16):
    prev = (enr27[0] + enr27[1]) if gi == 2 else enr27[gi - 1]
    new_seed[gi] = max(0, round(new_seed[gi] + (ret_seed[gi] - RET_ALL) * prev))
E_H, E1 = 4, 5
E_TOT = E1 + 16      # 21
R_EG, R_EI, R_EA = E_TOT + 2, E_TOT + 3, E_TOT + 4       # 23,24,25
RT_H, RT1 = 28, 29
AS_H, AS1 = 48, 49
R_RET = 46            # the single retention input (applies to every grade and forecast year)
HR_T, HR_H, HR1 = 70, 71, 72
HR_TOT, HR_LS, HR_MS, HR_US = HR1 + 15, HR1 + 16, HR1 + 17, HR1 + 18
HR_YOY = HR_US + 1
PR_T, PR_H, NPR1 = HR_YOY + 5, HR_YOY + 6, HR_YOY + 7      # progression block
def yr_hdr(row, first):
    put(ws, f"A{row}", first)
    for i, c in enumerate(SC):
        put(ws, f"{c}{row}", f"=Inputs!{YC[i]}${R_LBL}")
    hdr_row(ws, row, 1, 1 + NYR)
put(ws, f"A{E_H-1}", "Enrollment by grade", f_bold)
yr_hdr(E_H, "Grade")
for gi, g in enumerate(grades):
    r = E1 + gi
    ar = AS1 + gi
    put(ws, f"A{r}", g)
    if gi == 0:
        put(ws, f"B{r}", f"=K{HR1}-B{E1+1}", fmt="#,##0")          # K-3 total (history) less the 3-day program
    elif gi == 1:
        inp(ws, f"B{r}", enr27[1], "#,##0")                          # K-3 3-day headcount (part of the K3 total)
    else:
        put(ws, f"B{r}", f"=K{HR1+gi-1}", fmt="#,##0")               # latest history column
    for i in range(1, NYR):
        X, P = SC[i], SC[i - 1]
        if gi in (0, 1):
            f = f"=ROUND({X}{ar}*(1+{SL['new']}),0)"
        elif gi == 2:
            f = f"=ROUND(({P}{E1}+{P}{E1+1})*MIN(1,$B${R_RET}+{SL['ret']})+{X}{ar}*(1+{SL['new']}),0)"
        else:
            f = f"=ROUND({P}{r-1}*MIN(1,$B${R_RET}+{SL['ret']})+{X}{ar}*(1+{SL['new']}),0)"
        put(ws, f"{X}{r}", f, fmt="#,##0")
put(ws, f"A{E_TOT}", "Total enrollment", f_bold)
put(ws, f"A{E_TOT+1}", "  Change vs prior year")
put(ws, f"A{R_EG}", "Tuition potential (enrollment x rate)")
put(ws, f"A{R_EI}", f'="Tuition index ("&Inputs!{YC[0]}${R_LBL}&" = 1.000)"', f_bold)
put(ws, f"A{R_EA}", "Average rate per student")
for i, c in enumerate(SC):
    put(ws, f"{c}{E_TOT}", f"=SUM({c}{E1}:{c}{E1+15})", f_bold, "#,##0", fill_tot, border=top)
    if i:
        put(ws, f"{c}{E_TOT+1}", f"={c}{E_TOT}-{SC[i-1]}{E_TOT}", fmt='#,##0;(#,##0);"-"')
    put(ws, f"{c}{R_EG}", f"=SUMPRODUCT({c}{E1}:{c}{E1+15},{c}{RT1}:{c}{RT1+15})", fmt=NUM)
    put(ws, f"{c}{R_EI}", f"={c}{R_EG}/$B${R_EG}", f_bold, "0.0000")
    put(ws, f"{c}{R_EA}", f"={c}{R_EG}/{c}{E_TOT}", fmt=NUM)
put(ws, f"A{RT_H-1}", "Tuition rate by grade (before discounts)", f_bold)
yr_hdr(RT_H, "Grade")
for gi, g in enumerate(grades):
    r = RT1 + gi
    put(ws, f"A{r}", g + (" (rate not in old model - enter)" if gi == 1 else ""))
    inp(ws, f"B{r}", rate27[gi], NUM)
    for i in range(1, NYR):
        put(ws, f"{SC[i]}{r}", f"={SC[i-1]}{r}*(1+Inputs!{YC[i]}${R_TUIT})", fmt=NUM)
put(ws, f"A{R_RET}", "RETENTION: share of each grade that advances to the next grade (one rate, all grades, all forecast years)", f_bold)
inp(ws, f"B{R_RET}", RET_ALL, PCT)
put(ws, f"C{R_RET}", "<- the only retention input; the scenario lever adds to it", f_sub)
put(ws, f"A{AS_H-1}", "New students by grade and forecast year (additions to the roll-forward)", f_bold)
put(ws, f"A{AS_H}", "Grade")
put(ws, f"B{AS_H}", "Retention (from above)")
for i in range(1, NYR):
    put(ws, f"{SC[i]}{AS_H}", f'="New students "&Inputs!{YC[i]}${R_LBL}')
put(ws, f"{L(2 + NYR)}{AS_H}", "History: 5-yr avg net progression")
put(ws, f"{L(3 + NYR)}{AS_H}", "History-suggested new students (at the retention above)")
hdr_row(ws, AS_H, 1, 3 + NYR)
ws.row_dimensions[AS_H].height = 52
for gi, g in enumerate(grades):
    r = AS1 + gi
    put(ws, f"A{r}", g)
    if gi >= 2:
        put(ws, f"B{r}", f"=$B${R_RET}", f_grey, PCT)
    else:
        put(ws, f"B{r}", "n/a", f_sub, al=Alignment(horizontal="right"))
    for i in range(1, NYR):
        inp(ws, f"{SC[i]}{r}", new_seed[gi], "0")
    if gi >= 2:
        j = gi - 1                       # history grade index (K4 = 1)
        gP, sP = L(2 + NYR), L(3 + NYR)
        put(ws, f"{gP}{r}", f"=L{NPR1 + j - 1}", fmt="0.000")
        put(ws, f"{sP}{r}", f'=IF(ISNUMBER({gP}{r}),ROUND(MAX(0,{gP}{r}-$B${R_RET})*AVERAGE(F{HR1+j-1}:J{HR1+j-1}),0),"")', fmt="0")
    elif gi == 0:
        put(ws, f"{L(3 + NYR)}{r}", f'=IFERROR(ROUND(AVERAGE(I{HR1}:K{HR1}),0),"")', fmt="0")
put(ws, f"A{AS1+16}", "K-4 is fed by both K-3 programs. New students are additions to the roll-forward; where a grade historically lost fewer students than the retention rate, enter fewer (zero is the minimum).", f_sub)
put(ws, f"A{AS1+17}", "History suggestions (right) show the new-student count that reproduces each grade's 5-yr average net progression at the retention rate above. K-3 suggestion = last-3-yr average K3 headcount (both programs).", f_sub)
# --- history
put(ws, f"A{HR_T}", "Enrollment history by grade (actual headcount) - the latest column drives FY27 enrollment above", f_bold)
put(ws, f"A{HR_H}", "Grade")
for c in range(10):
    inp(ws, f"{L(2+c)}{HR_H}", HY[c])
    ws[f"{L(2+c)}{HR_H}"].font = f_hdr
    ws[f"{L(2+c)}{HR_H}"].alignment = Alignment(horizontal="center")
hdr_row(ws, HR_H, 1, 11)
HC = [L(2 + c) for c in range(10)]     # B..K
for j, g in enumerate(hgrades):
    r = HR1 + j
    put(ws, f"A{r}", g)
    for c in range(10):
        inp(ws, f"{HC[c]}{r}", hist[j][c] if hist else ((enr27[0] + enr27[1] if j == 0 else enr27[j + 1]) if c == 9 else None), "#,##0")
for rr, lab, a, b in ((HR_LS, "Lower school (K3-5th)", HR1, HR1 + 7), (HR_MS, "Middle school (6th-8th)", HR1 + 8, HR1 + 10),
                      (HR_US, "Upper school (9th-12th)", HR1 + 11, HR1 + 14)):
    put(ws, f"A{rr}", lab)
    for c in HC:
        put(ws, f"{c}{rr}", f"=SUM({c}{a}:{c}{b})", fmt="#,##0")
put(ws, f"A{HR_TOT}", "Total enrollment", f_bold)
for c in HC:
    put(ws, f"{c}{HR_TOT}", f"=SUM({c}{HR1}:{c}{HR1+14})", f_bold, "#,##0", fill_tot, border=top)
for k, (rr, lab) in enumerate(((HR_TOT, "Total change %"), (HR_LS, "Lower school change %"), (HR_MS, "Middle school change %"), (HR_US, "Upper school change %"))):
    put(ws, f"A{HR_YOY+k}", lab, f_sub)
    for c in range(1, 10):
        put(ws, f"{HC[c]}{HR_YOY+k}", f'=IFERROR({HC[c]}{rr}/{HC[c-1]}{rr}-1,"")', fmt=PCT)
# --- net progression
put(ws, f"A{PR_T}", "Net progression: grade enrollment / prior grade the year before (>100% = students added)", f_bold)
put(ws, f"A{PR_H}", "Grade")
for c in range(1, 10):
    put(ws, f"{HC[c]}{PR_H}", f"={HC[c]}{HR_H}")
put(ws, f"L{PR_H}", "Last 5 avg"); put(ws, f"M{PR_H}", "Last 3 avg")
hdr_row(ws, PR_H, 1, 13)
for j in range(1, 15):
    r = NPR1 + j - 1
    put(ws, f"A{r}", hgrades[j])
    for c in range(1, 10):
        put(ws, f"{HC[c]}{r}", f'=IFERROR({HC[c]}{HR1+j}/{HC[c-1]}{HR1+j-1},"")', fmt="0.00")
    put(ws, f"L{r}", f'=IFERROR(AVERAGE(G{r}:K{r}),"")', f_bold, "0.000")
    put(ws, f"M{r}", f'=IFERROR(AVERAGE(I{r}:K{r}),"")', fmt="0.000")
# --- chart: history + model forecast (scatter so each series keeps its own x range)
CH0 = NPR1 + 16
grey = Font(name=FONT, size=8, color="808080")
put(ws, f"A{CH0}", "Chart data (do not edit)", grey)
put(ws, f"A{CH0+1}", "Fiscal year ending", grey); put(ws, f"A{CH0+2}", "Actual enrollment", grey); put(ws, f"A{CH0+3}", "Model forecast", grey)
for c in range(10):
    put(ws, f"{HC[c]}{CH0+1}", f'=IFERROR(VALUE(LEFT({HC[c]}{HR_H},4))+1,{c})', grey, "0")
    put(ws, f"{HC[c]}{CH0+2}", f"={HC[c]}{HR_TOT}", grey, "#,##0")
put(ws, f"K{CH0+3}", f"=K{HR_TOT}", grey, "#,##0")
for k in range(NY):
    col = L(12 + k)
    put(ws, f"{col}{CH0+1}", f"=YEAR(Inputs!{YC[k+1]}${R_END})", grey, "0")
    put(ws, f"{col}{CH0+3}", f"={SC[k+1]}{E_TOT}", grey, "#,##0")
from openpyxl.chart import ScatterChart, Reference, Series
ech = ScatterChart()
ech.title = "Total enrollment: history and model forecast"
ech.style = 2
ech.scatterStyle = "lineMarker"
ech.height, ech.width = 8.5, 22
s1 = Series(Reference(ws, min_col=2, max_col=11, min_row=CH0 + 2), Reference(ws, min_col=2, max_col=11, min_row=CH0 + 1), title="Actual")
s2 = Series(Reference(ws, min_col=11, max_col=11 + NY, min_row=CH0 + 3), Reference(ws, min_col=11, max_col=11 + NY, min_row=CH0 + 1), title="Model forecast")
for sr, col, dash in ((s1, "1F3864", None), (s2, "C00000", "dash")):
    sr.smooth = False
    sr.marker.symbol = "circle"; sr.marker.size = 5
    sr.graphicalProperties.line.solidFill = col
    sr.marker.graphicalProperties.solidFill = col
    sr.marker.graphicalProperties.line.solidFill = col
    if dash:
        sr.graphicalProperties.line.dashStyle = dash
    ech.series.append(sr)
ech.x_axis.number_format = "0"; ech.x_axis.majorUnit = 1
ech.y_axis.number_format = "#,##0"
ech.y_axis.delete = False; ech.x_axis.delete = False
ech.legend.position = "b"
ech.visible_cells_only = False
ws.add_chart(ech, f"A{CH0+5}")
ws.freeze_panes = "B5"


# ================================================================= FORECAST DETAIL
ws = wsF
put(ws, "A1", "FORECAST DETAIL - by QuickBooks account", f_title)
put(ws, "A2", "FY27 = the approved budget (QuickBooks, column S) unless you type an override in column R; it is not a forecast. FY28-FY32 use the method in column E ('Manual' uses columns M:Q; 'Trend' uses the Trend tab).", f_sub)
put(ws, "A3", "To add an account, type its key (account number or label exactly as on the import) in the first blank row at the bottom and fill columns A:F. Orange FY27 cells have an override.", f_sub)
hd = ["Type", "Major Category", "Key", "Description", "Method", "Cash Timing"] + [f"=Inputs!{c}${R_LBL}" for c in YC] + \
     [f'="Manual "&Inputs!{c}${R_LBL}' for c in YC[1:]] + [f'=Inputs!{YC[0]}${R_LBL}&" override"', f'=Inputs!{YC[0]}${R_LBL}&" per QuickBooks"', "Scenario group"]
for i, t in enumerate(hd):
    put(ws, f"{L(i+1)}7", t)
hdr_row(ws, 7, 1, 20)
ws.row_dimensions[7].height = 30
put(ws, "F3", "Forecast year #", Font(name=FONT, size=8, color="808080"))
for _i, _c in enumerate(FY):
    put(ws, f"{_c}3", _i, Font(name=FONT, size=8, color="808080"), "0")
put(ws, "D4", "Total enrollment", f_bold); put(ws, "D5", "Tuition index", f_bold); put(ws, "D6", "Salary-method lines total", f_bold)
D1 = 8
SPARE = 25
DN = D1 + len(lines) + SPARE - 1       # last row of the table (includes blank rows for new accounts)
DL = 400
for i, c in enumerate(FY):
    put(ws, f"{c}4", f"=Enrollment!{SC[i]}{E_TOT}", fmt="#,##0")
    put(ws, f"{c}5", f"=Enrollment!{SC[i]}{R_EI}", fmt="0.0000")
    if i == 0:
        put(ws, f"{c}6", f'=SUMIF($E${D1}:$E${DL},"Salary",{c}${D1}:{c}${DL})', fmt=NUM)
    else:  # all 'Salary' lines grow at the same %, so no need to re-sum the column (avoids a circular reference)
        put(ws, f"{c}6", f"={FY[i-1]}6*(1+Inputs!{YC[i]}${R_SAL})", fmt=NUM)

def trend_expr(r, i, P, IC):
    """Same formula in every year: forecast year 1 (row 3) = Trend tab recommendation looked up by key (falls back to flat);
    later years = prior x (1 + inflation)."""
    X = FY[i]
    look = f"INDEX(Trend!$Q${TR1}:$Q${DL + 200},MATCH($C{r},Trend!$C${TR1}:$C${DL + 200},0))"
    return (f'IF($E{r}="Trend",IF({X}$3=1,IFERROR(IF(ISNUMBER({look}),{look},{P}{r}),{P}{r}),{P}{r}*(1+Inputs!{IC}${R_INFL})),{P}{r})')

for n in range(len(lines) + SPARE):
    r = D1 + n
    l = lines[n] if n < len(lines) else None
    if l:
        put(ws, f"A{r}", l["type"]); put(ws, f"B{r}", l["cat"])
        put(ws, f"C{r}", l["key"], al=Alignment(horizontal="left"))
        put(ws, f"D{r}", l["desc"])
        inp(ws, f"E{r}", l["method"]); inp(ws, f"F{r}", l["profile"])
        inp(ws, f"{FD_GRP}{r}", "Aid" if l["key"] in AID_KEYS else ("Giving" if l["key"] in GIVING_KEYS else None))
    else:
        for col in "ABCDEF" + FD_GRP:
            inp(ws, f"{col}{r}")
    ws[f"C{r}"].number_format = "@"
    put(ws, f"{FD_QB}{r}", f"=IF($C{r}=\"\",0,SUMIFS('QB Import'!$B$1:$B${QN},'QB Import'!$H$1:$H${QN},$C{r},'QB Import'!$G$1:$G${QN},1))", f_link, NUM)
    inp(ws, f"{FD_OVR}{r}", None, NUM)
    put(ws, f"G{r}", f'=IF($C{r}="",0,IF(ISNUMBER(${FD_OVR}{r}),${FD_OVR}{r},${FD_QB}{r}))', fmt=NUM)
    for i in range(1, NYR):
        X, P, IC, M = FY[i], FY[i - 1], YC[i], FD_MAN[i - 1]
        core = (f'IF($E{r}="Manual",{M}{r},IF($E{r}="Flat",{P}{r},IF($E{r}="Inflation",{P}{r}*(1+Inputs!{IC}${R_INFL}),'
             f'IF($E{r}="Salary",{P}{r}*(1+Inputs!{IC}${R_SAL}),IF($E{r}="Benefits",{P}{r}*(1+Inputs!{IC}${R_BEN}),'
             f'IF($E{r}="Per Student",{P}{r}*{X}$4/{P}$4*(1+Inputs!{IC}${R_INFL}),IF($E{r}="Enrollment",{P}{r}*{X}$4/{P}$4,'
             f'IF($E{r}="Tuition Index",{P}{r}*{X}$5/{P}$5,IF($E{r}="% of Salaries",IF($G$6=0,0,$G{r}/$G$6*{X}$6),'
             f'IF($E{r}="Debt",$G{r}*Inputs!{IC}${R_DEBTMO}/12,IF($E{r}="Reserve Yield",Inputs!{IC}${R_YLD}*Inputs!{IC}${R_INTBASE},'
             + trend_expr(r, i, P, IC) + ')))))))))))')
        # scenario level change for giving / financial-aid lines: once in forecast year 1 for formula lines (it then carries forward); every year for Manual lines (typed amounts do not compound); never for Trend lines
        lev = f'IF(${FD_GRP}{r}="Giving",{SL["giv"]},{SL["aid"]})'
        fac = (f'IF(OR(${FD_GRP}{r}="",$E{r}="Trend"),1,IF($E{r}="Manual",1+{lev},IF({X}$3=1,1+{lev},1)))')
        f = f'=IF($C{r}="",0,({core})*{fac})'
        put(ws, f"{X}{r}", f, fmt=NUM)
        mv = (l["manual"] + [l["manual"][-1]])[i - 1] if (l and l["manual"]) else None
        inp(ws, f"{M}{r}", mv, NUM)
# validations (whole editable block through row 400 so new accounts can be added)
dvm = DataValidation(type="list", formula1='"' + ",".join(METHODS) + '"', allow_blank=True)
dvp = DataValidation(type="list", formula1='"' + ",".join(PROFILES) + '"', allow_blank=True)
dvt = DataValidation(type="list", formula1='"Revenue,Expense"', allow_blank=True)
ws.add_data_validation(dvm); ws.add_data_validation(dvp); ws.add_data_validation(dvt)
dvg = DataValidation(type="list", formula1='"Giving,Aid"', allow_blank=True)
ws.add_data_validation(dvg); dvg.add(f"{FD_GRP}{D1}:{FD_GRP}{DN}")
dvm.add(f"E{D1}:E{DN}"); dvp.add(f"F{D1}:F{DN}"); dvt.add(f"A{D1}:A{DN}")
ws.conditional_formatting.add(f"G{D1}:G{DN}", FormulaRule(formula=[f"ISNUMBER(${FD_OVR}{D1})"], fill=PatternFill("solid", bgColor="FCE4D6")))
widths = dict(A=9, B=30, C=13, D=44, E=15, F=13, R=14, S=14, T=14)
for k, v in widths.items():
    ws.column_dimensions[k].width = v
for c in "GHIJKLMNOPQ":
    ws.column_dimensions[c].width = 13
ws.freeze_panes = "E8"
ws.auto_filter.ref = f"A7:{FD_GRP}{DN}"

# ================================================================= CASH FLOW
ws = wsC
put(ws, "A1", "MONTHLY CASH FLOW - FY27 (approved budget, bridge year) + 5 forecast years", f_title)
put(ws, "A2", "Month ending", f_bold)
put(ws, "A3", "Fiscal year #"); put(ws, "A4", "Fiscal month # (1 = July)"); put(ws, "A5", "Fiscal year", f_bold)
NC = 12 * NYR
CF = [L(2 + i) for i in range(NC)]
ws.column_dimensions["A"].width = 44
for c in CF:
    ws.column_dimensions[c].width = 11.5
# CF Summary row map (defined here because Cash Flow reads the profile block)
CS_H = 3
S_BEG, S_REC, S_DIS, S_NET, S_CAP, S_TRF, S_END, S_RES, S_TOT, S_LOW, S_LOWM, S_DAYS = range(4, 16)
SUP_H = 28
SUP_REV1 = SUP_H + 2       # 22..26
SUP_EXP1 = SUP_H + 9       # 29..33
# rows
R_D, R_FY, R_FM, R_FL = 2, 3, 4, 5
R_RECH = 7
RC1 = 8                   # 8..12 receipt rows (5 profiles)
R_RECT = 13
R_DISH = 15
DS1 = 16                  # 16..20
R_STR = 21
R_DIST = 22
R_OPN = 23
R_CAP = 25
R_TRN = 26
R_OBEG, R_ONET, R_OTRF, R_OEND = 28, 29, 30, 31
R_RBEG, R_RIN, R_REND = 33, 34, 35
R_TOTC, R_FLAG = 37, 38
R_PRE, R_OMIN = 6, 40                # row 6: 1 = month is on/before the balance date; row 40: ending cash for months after it
KREF = f"Inputs!$D${R_OBK}"
IDX = f"(($B${R_FY}:${CF[-1]}${R_FY}-1)*12+$B${R_FM}:${CF[-1]}${R_FM})"
put(ws, f"A{R_PRE}", "1 = month is on or before the cash balance date (budget-based estimate)", Font(name=FONT, size=8, color="808080"))
put(ws, f"A{R_OMIN}", "Operating cash - ending, months after the balance date only (used for the lowest-cash tests)", f_sub)
for i, c in enumerate(CF):
    fyi, fm = i // 12 + 1, i % 12 + 1
    put(ws, f"{c}{R_D}", f"=EOMONTH(Inputs!$C${R_START},0)" if i == 0 else f"=EOMONTH({CF[i-1]}{R_D},1)", f_bold, DATE)
    put(ws, f"{c}{R_FY}", fyi); put(ws, f"{c}{R_FM}", fm)
    put(ws, f"{c}{R_FL}", f'="FY"&TEXT(INDEX(Inputs!$C${R_END}:$H${R_END},{c}${R_FY}),"yy")', f_bold)
    ws[f"{c}{R_FL}"].alignment = Alignment(horizontal="right")
hdr_row(ws, R_D, 1, 1 + NC)
for c in CF:
    ws[f"{c}{R_D}"].number_format = DATE
    ws[f"{c}{R_D}"].alignment = Alignment(horizontal="right")
section(ws, R_RECH, "CASH RECEIPTS (by timing profile)", 1 + NC)
section(ws, R_DISH, "CASH DISBURSEMENTS (by timing profile)", 1 + NC)
def prof_formula(c, prow, sup_row):
    pr = f"Inputs!$B${prow}:$O${prow}"
    sup = f"'CF Summary'!$B${sup_row}:$H${sup_row}"
    return (f"=INDEX({sup},{c}${R_FY})*INDEX({pr},{c}${R_FM}+2)"
            f"+IF({c}${R_FM}=11,INDEX({sup},{c}${R_FY}+1)*INDEX({pr},1),0)"
            f"+IF({c}${R_FM}=12,INDEX({sup},{c}${R_FY}+1)*INDEX({pr},2),0)")
for pi, p in enumerate(PROFILES):
    put(ws, f"A{RC1+pi}", f"  {p}")
    put(ws, f"A{DS1+pi}", f"  {p}")
    for c in CF:
        put(ws, f"{c}{RC1+pi}", prof_formula(c, prof_rows[p], SUP_REV1 + pi), fmt=NUM)
        put(ws, f"{c}{DS1+pi}", "=-(" + prof_formula(c, prof_rows[p], SUP_EXP1 + pi)[1:] + ")", fmt=NUM)
put(ws, f"A{R_RECT}", "Total receipts", f_bold)
put(ws, f"A{R_STR}", "  Strategic plan initiatives - operating, net")
put(ws, f"A{R_DIST}", "Total operating disbursements", f_bold)
put(ws, f"A{R_OPN}", "NET OPERATING CASH FLOW", f_bold)
put(ws, f"A{R_CAP}", "Capital projects & capital initiatives")
put(ws, f"A{R_TRN}", "Transfers to reserves")
put(ws, f"A{R_OBEG}", "Operating cash - beginning"); put(ws, f"A{R_ONET}", "  Net operating cash flow"); put(ws, f"A{R_OTRF}", "  Capital & reserve transfers")
put(ws, f"A{R_OEND}", "Operating cash - ending", f_bold)
put(ws, f"A{R_RBEG}", "Reserves & restricted - beginning"); put(ws, f"A{R_RIN}", "  Transfers in"); put(ws, f"A{R_REND}", "Reserves & restricted - ending", f_bold)
put(ws, f"A{R_TOTC}", "TOTAL CASH & RESERVES - ending", f_bold)
put(ws, f"A{R_FLAG}", "Operating cash below zero?", f_sub)
IB = f"Inputs!$B${IT1}:$B${IT2}"
for i, c in enumerate(CF):
    prev = CF[i - 1] if i else None
    put(ws, f"{c}{R_RECT}", f"=SUM({c}{RC1}:{c}{RC1+4})", f_bold, NUM, fill_tot, border=top)
    put(ws, f"{c}{R_STR}", f"=-INDEX(Inputs!$E${R_ITOP}:$J${R_ITOP},{c}${R_FY})/12", fmt=NUM)
    put(ws, f"{c}{R_DIST}", f"=SUM({c}{DS1}:{c}{R_STR})", f_bold, NUM, fill_tot, border=top)
    put(ws, f"{c}{R_OPN}", f"={c}{R_RECT}+{c}{R_DIST}", f_bold, NUM, fill_tot)
    cap_init = (f"SUMPRODUCT(({IB}=\"Capital\")*(Inputs!$C${IT1}:$C${IT2}=\"Y\")*(INDEX(Inputs!$E${IT1}:$J${IT2},0,{c}${R_FY})-INDEX(Inputs!$K${IT1}:$P${IT2},0,{c}${R_FY}))"
                f"*((Inputs!$D${IT1}:$D${IT2}={c}${R_FM})+(Inputs!$D${IT1}:$D${IT2}=0)/12))")
    cap_proj = (f"SUMPRODUCT(INDEX(Inputs!$C${CP1}:$H${CP2},0,{c}${R_FY})*((Inputs!$B${CP1}:$B${CP2}={c}${R_FM})+(Inputs!$B${CP1}:$B${CP2}=0)/12))")
    put(ws, f"{c}{R_CAP}", f"=-({cap_init}+{cap_proj})", fmt=NUM)
    trf = "+".join(f"INDEX(Inputs!$C${r}:$H${r},{c}${R_FY})*((Inputs!$B${r}={c}${R_FM})+(Inputs!$B${r}=0)/12)" for r in (RF1, RF2))
    put(ws, f"{c}{R_TRN}", f"=-({trf})", fmt=NUM)
    if i == 0:   # opening balance implied by the balance entered at the balance date, less the estimated flows up to it
        put(ws, f"{c}{R_OBEG}", f"=Inputs!$D${R_OBA}-SUMPRODUCT(({IDX}<={KREF})*($B${R_ONET}:${CF[-1]}${R_ONET}+$B${R_OTRF}:${CF[-1]}${R_OTRF}))", fmt=NUM)
    else:
        put(ws, f"{c}{R_OBEG}", f"={prev}{R_OEND}", fmt=NUM)
    put(ws, f"{c}{R_PRE}", f"=IF(({c}${R_FY}-1)*12+{c}${R_FM}<={KREF},1,0)", Font(name=FONT, size=8, color="808080"), "0")
    put(ws, f"{c}{R_OMIN}", f'=IF({c}${R_PRE}=1,"",{c}{R_OEND})', f_sub, NUM)
    put(ws, f"{c}{R_ONET}", f"={c}{R_OPN}", fmt=NUM)
    put(ws, f"{c}{R_OTRF}", f"={c}{R_CAP}+{c}{R_TRN}", fmt=NUM)
    put(ws, f"{c}{R_OEND}", f"={c}{R_OBEG}+{c}{R_ONET}+{c}{R_OTRF}", f_bold, NUM, fill_tot, border=top)
    if i == 0:
        put(ws, f"{c}{R_RBEG}", f"=Inputs!$D${R_OBR}-SUMPRODUCT(({IDX}<={KREF})*($B${R_RIN}:${CF[-1]}${R_RIN}))", fmt=NUM)
    else:
        put(ws, f"{c}{R_RBEG}", f"={prev}{R_REND}", fmt=NUM)
    put(ws, f"{c}{R_RIN}", f"=-{c}{R_TRN}", fmt=NUM)
    put(ws, f"{c}{R_REND}", f"={c}{R_RBEG}+{c}{R_RIN}", f_bold, NUM, fill_tot, border=top)
    put(ws, f"{c}{R_TOTC}", f"={c}{R_OEND}+{c}{R_REND}", f_bold, NUM, fill_tot, border=topbot)
    put(ws, f"{c}{R_FLAG}", f'=IF({c}{R_OEND}<0,"SHORTFALL","")', Font(name=FONT, size=9, bold=True, color="C00000"))
ws.conditional_formatting.add(f"B{R_OEND}:{CF[-1]}{R_OEND}", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=FONT, bold=True, color="C00000")))
ws.conditional_formatting.add(f"B{R_RECH}:{CF[-1]}{R_FLAG}", FormulaRule(formula=[f"B${R_PRE}=1"], fill=PatternFill("solid", bgColor="DDEBF7")))
ws.freeze_panes = "B7"

# ================================================================= CF SUMMARY
ws = wsCS
put(ws, "A1", "CASH FLOW SUMMARY (annual)", f_title)
ws.column_dimensions["A"].width = 52
for c in "BCDEFGH":
    ws.column_dimensions[c].width = 14
put(ws, f"A{CS_H}", "Fiscal year")
for i, c in enumerate(SC):
    put(ws, f"{c}{CS_H}", f"=Inputs!{YC[i]}${R_LBL}" + ('&" budget"' if i == 0 else ""))
hdr_row(ws, CS_H, 1, 1 + NYR)
labels = {S_BEG: "Operating cash - beginning of year", S_REC: "Cash receipts", S_DIS: "Operating disbursements (incl. strategic plan)",
          S_NET: "Net operating cash flow", S_CAP: "Capital projects & capital initiatives", S_TRF: "Transfers to reserves",
          S_END: "Operating cash - end of year", S_RES: "Reserves & restricted - end of year", S_TOT: "Total cash & reserves - end of year",
          S_LOW: "Lowest month-end operating cash (months after the balance date)", S_LOWM: "  Month of low point", S_DAYS: "Days cash on hand (total cash / daily expenses)"}
for r, t in labels.items():
    put(ws, f"A{r}", t, f_bold if r in (S_NET, S_END, S_TOT) else f_norm)
CFR = lambda row: f"'Cash Flow'!$B${row}:${CF[-1]}${row}"
put(ws, "A2", "Fiscal year #", Font(name=FONT, size=8, color="808080"))
for i, c in enumerate(SC):
    put(ws, f"{c}2", i + 1, Font(name=FONT, size=8, color="808080"), "0")
def yr_slice(row, c):  # the 12 months of the fiscal year number in {c}$2
    return f"INDEX({CFR(row)},({c}$2-1)*12+1):INDEX({CFR(row)},{c}$2*12)"
for i, c in enumerate(SC):
    put(ws, f"{c}{S_BEG}", f"=INDEX({CFR(R_OBEG)},({c}$2-1)*12+1)", fmt=NUM)
    put(ws, f"{c}{S_REC}", f"=SUM({yr_slice(R_RECT, c)})", fmt=NUM)
    put(ws, f"{c}{S_DIS}", f"=SUM({yr_slice(R_DIST, c)})", fmt=NUM)
    put(ws, f"{c}{S_NET}", f"={c}{S_REC}+{c}{S_DIS}", f_bold, NUM, fill_tot, border=top)
    put(ws, f"{c}{S_CAP}", f"=SUM({yr_slice(R_CAP, c)})", fmt=NUM)
    put(ws, f"{c}{S_TRF}", f"=SUM({yr_slice(R_TRN, c)})", fmt=NUM)
    put(ws, f"{c}{S_END}", f"=INDEX({CFR(R_OEND)},{c}$2*12)", f_bold, NUM, fill_tot, border=top)
    put(ws, f"{c}{S_RES}", f"=INDEX({CFR(R_REND)},{c}$2*12)", fmt=NUM)
    put(ws, f"{c}{S_TOT}", f"={c}{S_END}+{c}{S_RES}", f_bold, NUM, fill_tot, border=topbot)
    put(ws, f"{c}{S_LOW}", f'=IF(COUNT({yr_slice(R_OMIN, c)})=0,"",MIN({yr_slice(R_OMIN, c)}))', fmt=NUM)
    put(ws, f"{c}{S_LOWM}", f'=IF({c}{S_LOW}="","",INDEX({CFR(R_D)},({c}$2-1)*12+MATCH({c}{S_LOW},{yr_slice(R_OMIN, c)},0)))', fmt=DATE, al=Alignment(horizontal="right"))
    put(ws, f"{c}{S_DAYS}", f"=IF(Summary!{c}$24=0,0,{c}{S_TOT}/(Summary!{c}$24/365))", fmt="0")
# --- bridge from P&L to cash
S_BR = S_DAYS + 2
put(ws, f"A{S_BR}", "Reconciliation: P&L net revenue to operating cash flow", f_bold)
put(ws, f"A{S_BR+1}", "Net revenue (Summary)"); put(ws, f"A{S_BR+2}", "Cash timing (prepaid tuition & fees)")
put(ws, f"A{S_BR+3}", "Net operating cash flow"); put(ws, f"A{S_BR+4}", "Check (should be 0)", f_sub)
for i, c in enumerate(SC):
    put(ws, f"{c}{S_BR+1}", f"=Summary!{c}30", fmt=NUM)
    put(ws, f"{c}{S_BR+2}", f"={c}{S_REC}-(Summary!{c}15+Summary!{c}27)", fmt=NUM)   # Summary row 15 = Total Revenue, row 27 = Other Revenue
    put(ws, f"{c}{S_BR+3}", f"={c}{S_NET}", f_bold, NUM, fill_tot, border=top)
    put(ws, f"{c}{S_BR+4}", f"=ROUND({c}{S_BR+1}+{c}{S_BR+2}-{c}{S_BR+3},0)", f_sub, NUM)
ws.conditional_formatting.add(f"B{S_LOW}:G{S_LOW}", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=FONT, bold=True, color="C00000")))
put(ws, f"A{S_BR+6}", "Cash flow is on a cash basis: tuition follows the payment-plan profile; May/June collections for the next year are included.", f_sub)
# supporting block
put(ws, f"A{SUP_H-1}", "Supporting calculation: annual amounts by cash-timing profile (feeds the monthly Cash Flow tab)", f_bold)
put(ws, f"A{SUP_H}", "Revenue lines")
for i, c in enumerate(SC):
    put(ws, f"{c}{SUP_H}", f"={c}{CS_H}")
put(ws, f"H{SUP_H}", "Next FY (est.)")
hdr_row(ws, SUP_H, 1, 2 + NYR)
put(ws, f"A{SUP_H+1}", "  (the year after the last forecast year is estimated from it x growth; only used for May/June prepayments in the final year)", f_sub)
put(ws, f"A{SUP_EXP1-1}", "Expense lines", f_bold)
for pi, p in enumerate(PROFILES):
    for base_row, typ, gr in ((SUP_REV1, "Revenue", R_TUIT), (SUP_EXP1, "Expense", R_INFL)):
        r = base_row + pi
        put(ws, f"A{r}", f"  {p}")
        for i, c in enumerate(SC):
            f = f"=SUMIFS('Forecast Detail'!{FY[i]}${D1}:{FY[i]}${DL},'Forecast Detail'!$A${D1}:$A${DL},\"{typ}\",'Forecast Detail'!$F${D1}:$F${DL},\"{p}\")"
            if p == "Even":   # import accounts not yet in Forecast Detail are held flat (same treatment as the Summary)
                secs = ("Revenue", "Other Revenue") if typ == "Revenue" else ("Expense", "Other Expense")
                f += "".join(f"+SUMIFS('QB Import'!$B$1:$B${QN},'QB Import'!$I$1:$I${QN},\"UNMAPPED\",'QB Import'!$E$1:$E${QN},\"{sc}\")" for sc in secs)
            put(ws, f"{c}{r}", f, fmt=NUM)
        put(ws, f"H{r}", f"=G{r}*(1+Inputs!$H${gr})", fmt=NUM)
ws.freeze_panes = "B4"

# ================================================================= SUMMARY
ws = wsS
ws.column_dimensions["A"].width = 46
for c in "BCDEFG":
    ws.column_dimensions[c].width = 14
ws.column_dimensions["H"].width = 11
put(ws, "A1", "=UPPER(Inputs!$C$3)", f_title)
put(ws, "A2", '="Five-Year Financial Forecast - "&Inputs!$C$19&" scenario - Summary by Major Category"', Font(name=FONT, size=11, bold=True))
put(ws, "A3", '="Model check: "&B46', f_sub)
put(ws, "A5", "")
for i, c in enumerate(SC):
    put(ws, f"{c}5", f"=Inputs!{YC[i]}${R_LBL}")
put(ws, "H5", "5-yr CAGR")
put(ws, "A5", "Fiscal year ending June 30")
put(ws, "B4", "Approved budget", f_sub, al=Alignment(horizontal="center"))
for _c in "CDEFG":
    put(ws, f"{_c}4", "Forecast" if _c == "C" else None, f_sub, al=Alignment(horizontal="left"))
hdr_row(ws, 5, 1, 2 + NYR)
put(ws, "A6", "Enrollment (students)"); put(ws, "A7", "Tuition rate increase"); put(ws, "A8", "Salary increase")
for i, c in enumerate(SC):
    put(ws, f"{c}6", f"=Enrollment!{c}{E_TOT}", fmt="#,##0")
    put(ws, f"{c}7", f"=Inputs!{YC[i]}{R_TUIT}", fmt=PCT)
    put(ws, f"{c}8", f"=Inputs!{YC[i]}{R_SAL}", fmt=PCT)
rev_cats = ["1 Tuition and Fees", "2 Interest and Other Income", "4 Other Miscellaneous Income", "5 Athletic Income"]
exp_cats = ["1 Salaries and Benefits", "2 Instructional Expenses", "3 Operations", "4 Administrative", "5 Athletic Expenses"]
def cat_sum(c, i, r):
    return (f"=SUMIFS('Forecast Detail'!{FY[i]}${D1}:{FY[i]}${DL},'Forecast Detail'!$B${D1}:$B${DL},$A{r})"
            f"+SUMIFS('QB Import'!$B$1:$B${QN},'QB Import'!$F$1:$F${QN},$A{r},'QB Import'!$I$1:$I${QN},\"UNMAPPED\")")
def cagr(r):
    put(ws, f"H{r}", f'=IF(AND(B{r}>0,G{r}>0),(G{r}/B{r})^(1/{NY})-1,"")', fmt=PCT)
section(ws, 10, "REVENUE", 2 + NYR)
r = 11
for cat in rev_cats:
    put(ws, f"A{r}", cat)
    for i, c in enumerate(SC):
        put(ws, f"{c}{r}", cat_sum(c, i, r), fmt=NUM)
    cagr(r); r += 1
R_REV = r   # 15
put(ws, f"A{R_REV}", "Total Revenue", f_bold)
for c in SC:
    put(ws, f"{c}{R_REV}", f"=SUM({c}11:{c}{R_REV-1})", f_bold, NUM, fill_tot, border=top)
cagr(R_REV)
section(ws, 17, "EXPENSES", 2 + NYR)
r = 18
for cat in exp_cats:
    put(ws, f"A{r}", cat)
    for i, c in enumerate(SC):
        put(ws, f"{c}{r}", cat_sum(c, i, r), fmt=NUM)
    cagr(r); r += 1
R_STRAT = r  # 23
put(ws, f"A{R_STRAT}", "Strategic Plan Initiatives (operating, net)")
for i, c in enumerate(SC):
    put(ws, f"{c}{R_STRAT}", f"=Inputs!{L(5+i)}{R_ITOP}", fmt=NUM)
R_EXP = R_STRAT + 1  # 24
put(ws, f"A{R_EXP}", "Total Expenses", f_bold)
for c in SC:
    put(ws, f"{c}{R_EXP}", f"=SUM({c}18:{c}{R_STRAT})", f_bold, NUM, fill_tot, border=top)
cagr(R_EXP)
R_NOP = 26
put(ws, f"A{R_NOP}", "Net Operating Revenue", f_bold)
put(ws, "A27", "Other Revenue (Development)"); put(ws, "A28", "Other Expenditures (Development)")
put(ws, "A29", "Net Other Revenue"); put(ws, "A30", "NET REVENUE (SURPLUS / DEFICIT)", f_bold)
# hidden lookup keys for other cats
for i, c in enumerate(SC):
    put(ws, f"{c}{R_NOP}", f"={c}{R_REV}-{c}{R_EXP}", f_bold, NUM, fill_tot, border=top)
    for rr, cat in ((27, "Other Revenue"), (28, "Other Expense")):
        put(ws, f"{c}{rr}", f"=SUMIFS('Forecast Detail'!{FY[i]}${D1}:{FY[i]}${DL},'Forecast Detail'!$B${D1}:$B${DL},\"{cat}\")"
            f"+SUMIFS('QB Import'!$B$1:$B${QN},'QB Import'!$F$1:$F${QN},\"{cat}\",'QB Import'!$I$1:$I${QN},\"UNMAPPED\")", fmt=NUM)
    put(ws, f"{c}29", f"={c}27-{c}28", fmt=NUM)
    put(ws, f"{c}30", f"={c}{R_NOP}+{c}29", f_bold, NUM, fill_tot, border=topbot)
section(ws, 32, "KEY METRICS", 2 + NYR)
mets = [(33, "Salaries & benefits % of total revenue", lambda c: f"=IF({c}{R_REV}=0,0,{c}18/{c}{R_REV})", PCT),
        (34, "Net tuition & fees per student", lambda c: f"=IF({c}6=0,0,{c}11/{c}6)", NUM),
        (35, "Net revenue margin (% of revenue)", lambda c: f"=IF({c}{R_REV}=0,0,{c}30/{c}{R_REV})", PCT),
        (36, "Capital projects & initiatives (cash)", lambda c: f"=-'CF Summary'!{c}{S_CAP}", NUM),
        (37, "Ending cash & reserves", lambda c: f"='CF Summary'!{c}{S_TOT}", NUM),
        (38, "Lowest month-end operating cash", lambda c: f"='CF Summary'!{c}{S_LOW}", NUM),
        (39, "Days cash on hand", lambda c: f"='CF Summary'!{c}{S_DAYS}", "0")]
for rr, lab, fn, fmt in mets:
    put(ws, f"A{rr}", lab)
    for c in SC:
        put(ws, f"{c}{rr}", fn(c), fmt=fmt)
ws.conditional_formatting.add("B30:G30", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=FONT, bold=True, color="C00000")))
ws.conditional_formatting.add("B38:G38", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=FONT, color="C00000")))
put(ws, "A41", "Source: FY27 = approved budget (QuickBooks import); FY28-FY32 = forecast per Inputs and Forecast Detail. Cash on a cash basis.", f_sub)
# ---- checks (outside print area)
put(ws, "A43", "MODEL CHECKS (not printed)", f_bold)
Q = lambda col: f"'QB Import'!${col}$1:${col}${QN}"
FDr = lambda col: f"'Forecast Detail'!${col}${D1}:${col}${DL}"
imp = lambda sec: f'SUMIFS({Q("B")},{Q("E")},"{sec}",{Q("G")},1)'
chk = [(44, "Revenue: QuickBooks import vs Summary FY27 (excl. overrides)", f'={imp("Revenue")}+{imp("COGS")}-(SUM(B11:B{R_REV-1})-B54)'),
       (45, "Expenses: QuickBooks import vs Summary FY27 (excl. overrides)", f'={imp("Expense")}-(SUM(B18:B{R_STRAT-1})-B55)'),
       (47, "Other net: QuickBooks import vs Summary FY27 (excl. overrides)", f'={imp("Other Revenue")}-{imp("Other Expense")}-(B29-(B56-B57))'),
       (48, "Net Revenue: Summary FY27 (before strategic plan & overrides) vs QuickBooks 'Net Revenue'",
        f'=IF(COUNTIF({Q("D")},"Net Revenue")=0,0,SUMIFS({Q("B")},{Q("D")},"Net Revenue")-(B30+B{R_STRAT}-(B54-B55+B56-B57)))'),
       (49, "Accounts on import not in Forecast Detail (count)", f'=COUNTIF({Q("I")},"UNMAPPED")'),
       (50, "Forecast Detail rows with a key but no method (count)", f"=COUNTA({FDr('C')})-COUNTA({FDr('E')})"),
       (51, "FY27 overrides in use (count, informational)", f"=COUNT({FDr(FD_OVR)})"),
       (52, "Cash flow vs P&L reconciliation (sum of absolute differences)", f"=SUMPRODUCT(ABS('CF Summary'!B{S_BR+4}:G{S_BR+4}))"),
       (53, "Cash-timing rows on Inputs not totalling 100% (count)",
        f"=SUMPRODUCT(--(ABS(Inputs!P{PR1}:P{PR1+4}-1)>0.0001))+SUMPRODUCT(--(ABS(Inputs!P{SCH1}:P{SCH1+2}-1)>0.0001))"),
       (54, "  FY27 override impact: operating revenue", f'=SUMPRODUCT(({FDr("A")}="Revenue")*({FDr("B")}<>"Other Revenue")*({FDr("G")}-{FDr(FD_QB)}))'),
       (55, "  FY27 override impact: operating expenses", f'=SUMPRODUCT(({FDr("A")}="Expense")*({FDr("B")}<>"Other Expense")*({FDr("G")}-{FDr(FD_QB)}))'),
       (56, "  FY27 override impact: other revenue", f'=SUMPRODUCT(({FDr("B")}="Other Revenue")*({FDr("G")}-{FDr(FD_QB)}))'),
       (57, "  FY27 override impact: other expense", f'=SUMPRODUCT(({FDr("B")}="Other Expense")*({FDr("G")}-{FDr(FD_QB)}))')]
for rr, lab, f in chk:
    put(ws, f"A{rr}", lab); put(ws, f"B{rr}", f, fmt=NUM)
# ---- one-line sensitivity on the first forecast year (approximate, first-order)
put(wsI, "A17", "Sensitivity: fully loaded cost of +1 FTE (salary + taxes + benefits)"); inp(wsI, "C17", 85000, NUM)
put(wsI, "H17", "Assumption - confirm. Used by the sensitivity line on the Summary", f_sub)
_m = lambda meth, typ: f'SUMIFS({FDr(FY[1])},{FDr("E")},"{meth}",{FDr("A")},"{typ}")'
put(ws, "A58", "Sensitivity: +1% tuition (net revenue, first forecast year)")
put(ws, "B58", f'=0.01*({_m("Tuition Index","Revenue")}-{_m("Tuition Index","Expense")})', fmt=NUM)
put(ws, "A59", "Sensitivity: net revenue per additional student (first forecast year)")
put(ws, "B59", "=(" + "+".join(_m(x, "Revenue") for x in ("Tuition Index", "Enrollment", "Per Student")) + "-(" + "+".join(_m(x, "Expense") for x in ("Tuition Index", "Enrollment", "Per Student")) + "))/C6", fmt=NUM)
put(ws, "A60", "Sensitivity: +1 FTE (net revenue, first forecast year)"); put(ws, "B60", "=-Inputs!$C$17", fmt=NUM)
_k = lambda c: f'TEXT({c}/1000,"+$#,##0;-$#,##0")&"k"'
put(ws, "A40", '="Sensitivity of "&C5&" net revenue (approx.):  +1% tuition "&' + _k("B58") + '&"   |   +10 students "&' + _k("B59*10") + '&"   |   -10 students "&' + _k("-B59*10") + '&"   |   +1 FTE "&' + _k("B60"),
    Font(name=FONT, size=9, bold=True, color="1F3864"))
put(ws, "A46", "Overall status", f_bold)
put(ws, "B46", '=IF(AND(ABS(B44)<1,ABS(B45)<1,ABS(B47)<1,ABS(B48)<1,B49=0,B50=0,B52=0,B53=0,Rollover!$C$3=0),"OK - ties to QuickBooks"&IF(B51>0," ("&B51&" FY27 override(s) in use)",""),"CHECK - see rows 44-53 on this tab and the Rollover tab")', f_bold)
ws.conditional_formatting.add("B46", FormulaRule(formula=['LEFT(B46,2)="OK"'], font=Font(name=FONT, bold=True, color="00803C")))
ws.conditional_formatting.add("B46", FormulaRule(formula=['LEFT(B46,5)="CHECK"'], font=Font(name=FONT, bold=True, color="C00000")))
ws.print_area = "A1:H41"
ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 1
ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
ws.print_options.horizontalCentered = True
ws.freeze_panes = "B6"

# ================================================================= ACTUALS IMPORT (5 slots) + ACTUALS MAP
from openpyxl.formula.translate import Translator
FDK = f"'Forecast Detail'!$C${D1}:$C${DL}"
FDB = f"'Forecast Detail'!${FD_QB}${D1}:${FD_QB}${DL}"   # QuickBooks budget (not the FY27 override) drives the actuals mapping
MAP1, MAPN = 6, 105
MAPS, MAPT = f"'Actuals Map'!$A${MAP1}:$A${MAPN}", f"'Actuals Map'!$D${MAP1}:$D${MAPN}"
MAPF = f"'Actuals Map'!$E${MAP1}:$E${MAPN}"
FDCAT = f"'Forecast Detail'!$B${D1}:$B${DL}"
FDTYP = f"'Forecast Detail'!$A${D1}:$A${DL}"
ws = wsA
ABASE = [1 + SW * k for k in range(5)]
slot = []
for k in range(5):
    cA, cB, cC, cD, cE, cF, cG, cH, cI, cJ, cK, cL, cM, cN, cO, cP, cSp = [L(ABASE[k] + o) for o in range(SW)]
    slot.append(dict(B=cB, E=cE, F=cF, G=cG, H=cH, I=cI, J=cL, N=cN, O=cO, P=cP))
    for r in range(1, QN + 1):
        pE = f"{cE}{r-1}" if r > 1 else '""'
        pF = f"{cF}{r-1}" if r > 1 else '""'
        pI = f"{cI}{r-1}" if r > 1 else '""'
        D_ = f"{cD}{r}"
        major = f'AND(LEN({D_})>2,MID({D_},2,1)=" ",ISNUMBER(VALUE(LEFT({D_},1))))'
        acct = f'AND(LEN({D_})>7,ISNUMBER(VALUE(LEFT({D_},6))),MID({D_},7,1)=" ")'
        sect = f'OR({D_}="Revenue",{D_}="Cost of Goods Sold",{D_}="Expenditures",{D_}="Other Revenue",{D_}="Other Expenditures")'
        put(ws, D_, f"=TRIM({cA}{r})", f_link)
        put(ws, f"{cE}{r}", f'=IF({D_}="Revenue","Revenue",IF({D_}="Cost of Goods Sold","COGS",IF({D_}="Expenditures","Expense",'
            f'IF({D_}="Other Revenue","Other Revenue",IF({D_}="Other Expenditures","Other Expense",{pE})))))', f_link)
        put(ws, f"{cF}{r}", f'=IF({sect},{cE}{r},IF({major},{D_},{pF}))', f_link)
        put(ws, f"{cG}{r}", f'=IF(AND({D_}<>"",ISNUMBER({cB}{r}),LEFT({D_},6)<>"Total ",{D_}<>"Gross Profit",{D_}<>"Net Operating Revenue",'
            f'{D_}<>"Net Other Revenue",{D_}<>"Net Revenue",{D_}<>"Net Income"),1,0)', f_link)
        put(ws, f"{cH}{r}", f'=IF({cG}{r}=1,IF({acct},LEFT({D_},6),{D_}),"")', f_link)
        put(ws, f"{cI}{r}", f'=IF(OR({sect},{major}),"",IF(AND({D_}<>"",{cB}{r}="",LEFT({D_},6)<>"Total ",NOT({acct})),{D_},{pI}))', f_link)
        H_, I_, F_ = f"{cH}{r}", f"{cI}{r}", f"{cF}{r}"
        put(ws, f"{cJ}{r}", f'=IF({cG}{r}<>1,"",IFERROR(INDEX({MAPT},MATCH({H_},{MAPS},0))&"",""))', f_link)
        put(ws, f"{cK}{r}", f'=IF(OR({cG}{r}<>1,{I_}=""),"",IFERROR(INDEX({MAPT},MATCH({I_},{MAPS},0))&"",""))', f_link)
        nz = f"IFERROR(INDEX({FDB},MATCH({H_},{FDK},0))<>0,FALSE)"
        lumpg = f'AND({I_}<>"",COUNTIF({FDK},{I_})>0)'
        put(ws, f"{cL}{r}", f'=IF({cG}{r}<>1,"",IF({cJ}{r}<>"",{cJ}{r},IF({nz},{H_},IF({cK}{r}<>"",{cK}{r},'
            f'IF({lumpg},{I_},IF(COUNTIF({FDK},{F_})>0,{F_},{H_}))))))', f_link)
        flipA = f'IFERROR(INDEX({MAPF},MATCH({H_},{MAPS},0))="Y",FALSE)'
        flipG = f'IFERROR(INDEX({MAPF},MATCH({I_},{MAPS},0))="Y",FALSE)'
        put(ws, f"{cM}{r}", f'=IF({cG}{r}<>1,"",IF({cJ}{r}<>"",IF({flipA},-1,1),IF({nz},1,IF({cK}{r}<>"",IF({flipG},-1,1),1))))', f_link)
        put(ws, f"{cN}{r}", f'=IF({cG}{r}=1,{cB}{r}*{cM}{r},"")', f_link, NUM)
        put(ws, f"{cO}{r}", f'=IF({cG}{r}<>1,"",IF(COUNTIF({FDK},{cL}{r})>0,INDEX({FDCAT},MATCH({cL}{r},{FDK},0)),{F_}))', f_link)
        put(ws, f"{cP}{r}", f'=IF({cG}{r}<>1,"",IF(COUNTIF({FDK},{cL}{r})>0,INDEX({FDTYP},MATCH({cL}{r},{FDK},0)),IF(OR({cE}{r}="Revenue",{cE}{r}="Other Revenue"),"Revenue","Expense")))', f_link)
    for c, w in zip((cA, cB, cC, cD, cE, cF, cG, cH, cI, cJ, cK, cL, cM, cN, cO, cP, cSp), (40, 14, 12, 4, 12, 26, 8, 22, 26, 16, 16, 30, 6, 14, 26, 10, 3)):
        ws.column_dimensions[c].width = w
ic = L(ABASE[4] + SW + 1)
put(ws, f"{ic}1", "HOW TO LOAD PRIOR-YEAR ACTUALS", f_bold)
for i, t in enumerate(["Each block of columns holds one prior-year QuickBooks P&L export (same layout as the budget export).",
                       f"Slot 1 = paste at {SLOT_L[0]}1, slot 2 = {SLOT_L[1]}1, slot 3 = {SLOT_L[2]}1, slot 4 = {SLOT_L[3]}1, slot 5 = {SLOT_L[4]}1 (oldest to newest).",
                       "Set the fiscal year of each slot on the Inputs tab (leave blank to skip a slot).",
                       "Only paste into the first three columns of each block; the green columns beside them are helper formulas.",
                       "Helper columns: Label, Section, Major Category, Detail?, Key, Group (sub-heading), account rule, group rule, Maps to (the Forecast Detail line), sign, adjusted amount, budget category, budget type.",
                       "Rules (see Actuals Map tab): own budget line if it has a budget; else the Actuals Map; else the budget's lump line for its group or category."], start=2):
    put(ws, f"{ic}{i}", t)
ws.column_dimensions[ic].width = 100
if ACTUALS:
    yrs = sorted(ACTUALS)
    off = 5 - len(yrs)
    for idx, y in enumerate(yrs):
        k = off + idx
        sw = openpyxl.load_workbook(ACTUALS[y]).active
        b = ABASE[k]
        for r in range(1, sw.max_row + 1):
            for c in (1, 2, 3):
                v = sw.cell(r, c).value
                if v is None:
                    continue
                if isinstance(v, str) and v.startswith("="):
                    v = Translator(v, origin=f"{L(c)}{r}").translate_formula(f"{L(b-1+c)}{r}")
                cell = ws.cell(r, b - 1 + c)
                cell.value = v
                cell.font = f_norm
                if c > 1:
                    cell.number_format = NUM
        wsI[f"C{AY1+k}"].value = y
# --- Actuals Map
ws = wsM
put(ws, "A1", "ACTUALS MAP - how prior-year accounts roll into Forecast Detail lines", f_title)
put(ws, "A2", "Actual accounts are matched automatically: (1) an account that has its own budget line keeps it; (2) otherwise the rules below; (3) otherwise the budget's lump line for the account's sub-group "
              "(e.g. 'Band Activities') or major category (e.g. '5 Athletic Expenses'). Anything left over shows as 'Unassigned' on the Trend tab.", f_sub)
put(ws, "A3", "Add a row to send an account number or a sub-group name to a specific Forecast Detail key, or type EXCLUDE to leave it out of the trend (e.g. non-cash depreciation).", f_sub)
for i, t in enumerate(["Source (account # or sub-group name)", "Type", "Note", "Target: Forecast Detail key, or EXCLUDE", "Flip sign? (Y)", "Seen in actuals?"]):
    put(ws, f"{L(i+1)}5", t)
hdr_row(ws, 5, 1, 6)
ws.row_dimensions[5].height = 30
defaults = [("500372", "Account", "Grace Based Assistance booked as an expense (retired account); budget shows it as negative tuition", "400194", "Y"),
            ("500373", "Account", "Military Discount booked as an expense (retired account)", "400196", "Y"),
            ("500375", "Account", "Multi-Child Discount booked as an expense (retired account)", "400195", "Y"),
            ("500369", "Account", "Referral Fee - Tuition Discount booked as an expense (retired account)", "400201", "Y"),
            ("500374", "Account", "Financial Incentive Discount (retired) - ASSUMED to belong with 400199 Fee - Tuition Discount; change if wrong", "400199", "Y"),
            ("Maintenance/Grounds/Utilities Expenses", "Group", "Budget carries these in the lump line 'Maintenance-Budget Only'", "Maintenance-Budget Only", None),
            ("Utilities", "Group", "Same lump line", "Maintenance-Budget Only", None),
            ("Depreciation expense ADJ", "Group", "Non-cash; in FY24/FY25 athletic expenses only (about $0.9M a year)", "EXCLUDE", None),
            ("Cheer", "Group", "No budget line - assign (e.g. to Clubs or Student Activities Expenses) or leave unassigned", None, None),
            ("Dance Team", "Group", "No budget line - assign or leave", None, None),
            ("Junior Class Activities", "Group", "No budget line - assign or leave", None, None),
            ("PTO Activities", "Group", "No budget line - assign or leave", None, None),
            ("Paw Place and Cat Closet", "Group", "No budget line - assign or leave", None, None),
            ("Senior Activity Expense (deleted)", "Group", "Retired QuickBooks group", None, None),
            ("Yearbook Activities", "Group", "No budget line - assign or leave", None, None),
            ("Child Care Expenses (deleted)", "Group", "Retired QuickBooks group", None, None)]
for i in range(MAPN - MAP1 + 1):
    r = MAP1 + i
    d = defaults[i] if i < len(defaults) else (None, None, None, None, None)
    inp(ws, f"A{r}", d[0]); inp(ws, f"B{r}", d[1]); inp(ws, f"C{r}", d[2]); inp(ws, f"D{r}", d[3]); inp(ws, f"E{r}", d[4])
    ws[f"A{r}"].number_format = "@"
    seen = "+".join(f"COUNTIF('Actuals Import'!${slot[k]['I']}$1:${slot[k]['I']}${QN},$A{r})+COUNTIF('Actuals Import'!${slot[k]['H']}$1:${slot[k]['H']}${QN},$A{r})" for k in range(5))
    put(ws, f"F{r}", f'=IF(A{r}="","",IF({seen}>0,"yes","not found"))', f_sub)
for c, w in zip("ABCDEF", (42, 10, 70, 38, 14, 16)):
    ws.column_dimensions[c].width = w

# ================================================================= TREND
ws = wsT
put(ws, "A1", "PRIOR-YEAR TRENDS & RECOMMENDED BUDGET", f_title)
put(ws, "A2", "Load up to 5 years of actuals on Actuals Import. Four trend methods are computed for every account; the selected one becomes the recommendation.", f_sub)
ws.column_dimensions["A"].width = 44
for c in range(2, 21):
    ws.column_dimensions[L(c)].width = 13
ws.column_dimensions["D"].width = 18
put(ws, "A3", "Years of actuals loaded", f_bold); put(ws, "B3", "=COUNT(B4:F4)", f_bold, "0")
put(ws, "C3", "First year", f_bold); put(ws, "D3", '=IF(B3=0,"",MIN(B4:F4))', f_bold, "0", al=Alignment(horizontal="left"))
put(ws, "E3", "Latest year", f_bold); put(ws, "F3", '=IF(B3=0,"",MAX(B4:F4))', f_bold, "0")
put(ws, "G3", "Target year", f_bold); put(ws, "H3", f"=YEAR(Inputs!$D${R_END})", f_bold, "0")
put(ws, "A4", "Fiscal year ending (from Inputs)")
for k, c in enumerate(AC):
    put(ws, f"{c}4", f'=IF(ISNUMBER(Inputs!$C${AY1+k}),Inputs!$C${AY1+k},"")', fmt="0")
hdrs = ["Major category"] + [f'=IF(ISNUMBER({c}$4),"FY"&RIGHT({c}$4,2)&" Actual","(unused)")' for c in AC] + \
       [f'=Inputs!{YC[0]}${R_LBL}&" Budget"'] + [f'=Inputs!{c}${R_LBL}&" Fcst"' for c in YC[1:]] + ["Avg annual growth (actuals)", "FY27 budget vs last actual"]
for i, t in enumerate(hdrs):
    put(ws, f"{L(i+1)}5", t)
hdr_row(ws, 5, 1, 14)
ws.row_dimensions[5].height = 30
FC = ["G", "H", "I", "J", "K", "L"]
def sq(k, col):
    return f"'Actuals Import'!${slot[k][col]}$1:${slot[k][col]}${QN}"
def cat_formula(k, cat_ref=None, section=None, cat_lit=None):
    crit = f"{sq(k,'O')},{cat_ref}" if cat_ref else (f"{sq(k,'O')},\"{cat_lit}\"" if cat_lit else f"{sq(k,'P')},\"{section}\"")
    return f"SUMIFS({sq(k,'N')},{crit},{sq(k,'G')},1,{sq(k,'J')},\"<>EXCLUDE\")"
R_REV1, R_OREV, R_TREV = 6, 10, 11
R_EXP1, R_OEXP, R_TSTR, R_TEXP, R_TNOP, R_ODEV, R_XDEV, R_TNET = 12, 17, 18, 19, 20, 21, 22, 23
spec = {}
for i, cat in enumerate(rev_cats):
    spec[R_REV1 + i] = (cat, 11 + i)
for i, cat in enumerate(exp_cats):
    spec[R_EXP1 + i] = (cat, 18 + i)
for r, (cat, srow) in spec.items():
    put(ws, f"A{r}", cat)
    for k, c in enumerate(AC):
        put(ws, f"{c}{r}", f'=IF(ISNUMBER({c}$4),{cat_formula(k, cat_ref=f"$A{r}")},"")', fmt=NUM)
    for j, c in enumerate(FC):
        put(ws, f"{c}{r}", f"=Summary!{SC[j]}{srow}", f_link, NUM)
labels = {R_OREV: "Other revenue categories (not in budget)", R_TREV: "Total Revenue", R_OEXP: "Other expense categories (not in budget)",
          R_TSTR: "Strategic Plan Initiatives", R_TEXP: "Total Expenses", R_TNOP: "Net Operating Revenue",
          R_ODEV: "Other Revenue (Development)", R_XDEV: "Other Expenditures (Development)", R_TNET: "NET REVENUE (SURPLUS / DEFICIT)"}
for r, t in labels.items():
    put(ws, f"A{r}", t, f_bold if r in (R_TREV, R_TEXP, R_TNOP, R_TNET) else f_norm)
for k, c in enumerate(AC):
    y = f"ISNUMBER({c}$4)"
    put(ws, f"{c}{R_OREV}", f'=IF({y},{cat_formula(k, section="Revenue")}-SUM({c}{R_REV1}:{c}{R_REV1+3})-{c}{R_ODEV},"")', fmt=NUM)
    put(ws, f"{c}{R_OEXP}", f'=IF({y},{cat_formula(k, section="Expense")}-SUM({c}{R_EXP1}:{c}{R_EXP1+4})-{c}{R_XDEV},"")', fmt=NUM)
    put(ws, f"{c}{R_TREV}", f'=IF({y},SUM({c}{R_REV1}:{c}{R_OREV}),"")', f_bold, NUM, fill_tot, border=top)
    put(ws, f"{c}{R_TEXP}", f'=IF({y},SUM({c}{R_EXP1}:{c}{R_OEXP}),"")', f_bold, NUM, fill_tot, border=top)
    put(ws, f"{c}{R_TNOP}", f'=IF({y},{c}{R_TREV}-{c}{R_TEXP},"")', f_bold, NUM, fill_tot)
    put(ws, f"{c}{R_ODEV}", f'=IF({y},{cat_formula(k, cat_lit="Other Revenue")},"")', fmt=NUM)
    put(ws, f"{c}{R_XDEV}", f'=IF({y},{cat_formula(k, cat_lit="Other Expense")},"")', fmt=NUM)
    put(ws, f"{c}{R_TNET}", f'=IF({y},{c}{R_TNOP}+{c}{R_ODEV}-{c}{R_XDEV},"")', f_bold, NUM, fill_tot, border=topbot)
for j, c in enumerate(FC):
    put(ws, f"{c}{R_OREV}", 0, f_link, NUM); put(ws, f"{c}{R_OEXP}", 0, f_link, NUM)
    put(ws, f"{c}{R_TSTR}", f"=Summary!{SC[j]}{R_STRAT}", f_link, NUM)
    put(ws, f"{c}{R_TREV}", f"=Summary!{SC[j]}{R_REV}", f_bold, NUM, fill_tot, border=top)
    put(ws, f"{c}{R_TEXP}", f"=Summary!{SC[j]}{R_EXP}", f_bold, NUM, fill_tot, border=top)
    put(ws, f"{c}{R_TNOP}", f"=Summary!{SC[j]}{R_NOP}", f_bold, NUM, fill_tot)
    put(ws, f"{c}{R_ODEV}", f"=Summary!{SC[j]}27", f_link, NUM)
    put(ws, f"{c}{R_XDEV}", f"=Summary!{SC[j]}28", f_link, NUM)
    put(ws, f"{c}{R_TNET}", f"=Summary!{SC[j]}30", f_bold, NUM, fill_tot, border=topbot)
for r in list(spec) + [R_TREV, R_TEXP]:
    first = f"INDEX($B{r}:$F{r},MATCH($D$3,$B$4:$F$4,0))"
    last = f"INDEX($B{r}:$F{r},MATCH($F$3,$B$4:$F$4,0))"
    put(ws, f"M{r}", f'=IF(OR($B$3<2,$F$3=$D$3),"",IFERROR(IF({first}*{last}>0,({last}/{first})^(1/($F$3-$D$3))-1,""),""))', fmt=PCT)
    put(ws, f"N{r}", f'=IF($B$3=0,"",IF({last}=0,"",$G{r}/{last}-1))', fmt=PCT)
R_UNC = 24
put(ws, f"A{R_UNC}", "Actual accounts with no budget line (count)", f_sub)
for k, c in enumerate(AC):
    put(ws, f"{c}{R_UNC}", f'=IF(ISNUMBER({c}$4),SUMPRODUCT(({sq(k,"G")}=1)*({sq(k,"J")}<>"EXCLUDE")*(COUNTIF({FDK},{sq(k,"J")})=0)),"")', f_sub, "0")
put(ws, "A25", "Forecast columns come from the Summary tab (forecast totals include Strategic Plan Initiatives). Actuals are as reported in QuickBooks; accounts set to EXCLUDE on Actuals Map are left out.", f_sub)
# --- chart data (helper) + chart (scatter: unused slots repeat the first real point so nothing is drawn for them)
CHR = 46
gfont = Font(name=FONT, size=8, color="808080")
put(ws, f"A{CHR}", "Chart data (do not edit)", gfont)
put(ws, f"A{CHR+1}", "Fiscal year ending", gfont); put(ws, f"A{CHR+2}", "Total revenue", gfont); put(ws, f"A{CHR+3}", "Total expenses", gfont)
for k, c in enumerate(AC):
    put(ws, f"{c}{CHR+1}", f"=IF(ISNUMBER({c}$4),{c}$4,IF($B$3>0,$D$3,YEAR(Inputs!$C${R_END})))", gfont, "0")
    for rr, src_r in ((CHR + 2, R_TREV), (CHR + 3, R_TEXP)):
        put(ws, f"{c}{rr}", f"=IF(ISNUMBER({c}$4),{c}{src_r},IF($B$3>0,INDEX($B{src_r}:$F{src_r},MATCH($D$3,$B$4:$F$4,0)),$G{src_r}))", gfont, NUM)
for j, c in enumerate(FC):
    put(ws, f"{c}{CHR+1}", f"=YEAR(Inputs!{YC[j]}${R_END})", gfont, "0")
    put(ws, f"{c}{CHR+2}", f"={c}{R_TREV}", gfont, NUM)
    put(ws, f"{c}{CHR+3}", f"={c}{R_TEXP}", gfont, NUM)
from openpyxl.chart import ScatterChart, Reference, Series
ch = ScatterChart()
ch.title = "Revenue vs expenses: actuals, current budget and forecast"
ch.style = 2
ch.scatterStyle = "lineMarker"
ch.height, ch.width = 8.5, 26
specs = [("Revenue (actual)", 2, 6, CHR + 2, "1F3864", None), ("Expenses (actual)", 2, 6, CHR + 3, "C00000", None),
         ("Revenue (budget/forecast)", 7, 12, CHR + 2, "1F3864", "dash"), ("Expenses (budget/forecast)", 7, 12, CHR + 3, "C00000", "dash")]
for name, c1, c2, yr, col, dash in specs:
    sr = Series(Reference(ws, min_col=c1, max_col=c2, min_row=yr), Reference(ws, min_col=c1, max_col=c2, min_row=CHR + 1), title=name)
    sr.smooth = False
    sr.marker.symbol = "circle"; sr.marker.size = 5
    sr.graphicalProperties.line.solidFill = col
    sr.marker.graphicalProperties.solidFill = col
    sr.marker.graphicalProperties.line.solidFill = col
    if dash:
        sr.graphicalProperties.line.dashStyle = dash
    ch.series.append(sr)
ch.x_axis.number_format = "0"; ch.x_axis.majorUnit = 1
ch.y_axis.number_format = "#,##0"
ch.y_axis.delete = False; ch.x_axis.delete = False
ch.legend.position = "b"
ch.visible_cells_only = False
ws.add_chart(ch, "A27")
# --- detail table
TR_Y = TR1 - 2
put(ws, f"A{TR_Y}", "Account-level trend and recommendation", f_bold)
dh = ["Description", "Type", "Key", "Major category"] + [f"={c}$5" for c in AC] + \
     [f'=Inputs!{YC[0]}${R_LBL}&" Budget"', "Last actual", "Average", "Linear trend", "Growth-based", "Override method",
      "Method used", f'="Recommended "&Inputs!{YC[1]}${R_LBL}', f'="Model "&Inputs!{YC[1]}${R_LBL}', f'="Rec "&Inputs!{YC[1]}${R_LBL}&" vs "&Inputs!{YC[0]}${R_LBL}&" budget"', "Flag"]
for i, t in enumerate(dh):
    put(ws, f"{L(i+1)}{TR1-1}", t)
hdr_row(ws, TR1 - 1, 1, 20)
ws.row_dimensions[TR1 - 1].height = 30
ECOLS = ["E", "F", "G", "H", "I"]
rnd, thr, defm = f"Inputs!$C${R_TRR}", f"Inputs!$C${R_TRT}", f"Inputs!$C${R_TRM}"
for n in range(len(lines) + SPARE):
    t, r = TR1 + n, D1 + n
    for col, src_c in (("A", "D"), ("B", "A"), ("C", "C"), ("D", "B")):
        put(ws, f"{col}{t}", f'=IF(\'Forecast Detail\'!$C{r}="","",\'Forecast Detail\'!{src_c}{r})', f_link)
    for k, c in enumerate(ECOLS):
        put(ws, f"{c}{t}", f'=IF(OR($C{t}="",NOT(ISNUMBER({AC[k]}$4))),"",SUMIFS({sq(k,"N")},{sq(k,"J")},$C{t},{sq(k,"G")},1))', fmt=NUM)
    put(ws, f"J{t}", f'=IF($C{t}="","",\'Forecast Detail\'!G{r})', f_link, NUM)
    rng = f"$E{t}:$I{t}"
    firstv = f"INDEX({rng},MATCH($D$3,$B$4:$F$4,0))"
    put(ws, f"K{t}", f'=IF(OR($C{t}="",$B$3=0),"",INDEX({rng},MATCH($F$3,$B$4:$F$4,0)))', fmt=NUM)
    put(ws, f"L{t}", f'=IF(OR($C{t}="",$B$3=0),"",AVERAGE({rng}))', fmt=NUM)
    put(ws, f"M{t}", f'=IF(OR($C{t}="",$B$3<3),"",IFERROR(FORECAST($H$3,{rng},$B$4:$F$4),""))', fmt=NUM)
    put(ws, f"N{t}", f'=IF(OR($C{t}="",$B$3<2),"",IFERROR(IF({firstv}*K{t}>0,K{t}*(K{t}/{firstv})^(($H$3-$F$3)/($F$3-$D$3)),K{t}),K{t}))', fmt=NUM)
    inp(ws, f"O{t}", None)
    put(ws, f"P{t}", f'=IF($C{t}="","",IF(O{t}<>"",O{t},{defm}))')
    x = f'IF(P{t}="Last Actual",K{t},IF(P{t}="Average",L{t},IF(P{t}="Linear Trend",M{t},N{t})))'
    x2 = f"IF(ISNUMBER({x}),{x},K{t})"
    put(ws, f"Q{t}", f'=IF(OR($C{t}="",$B$3=0),"",IF({rnd}>0,ROUND({x2}/{rnd},0)*{rnd},{x2}))', f_bold, NUM)
    put(ws, f"R{t}", f'=IF($C{t}="","",\'Forecast Detail\'!H{r})', f_link, NUM)
    put(ws, f"S{t}", f'=IF(Q{t}="","",IF(J{t}=0,"",Q{t}/J{t}-1))', fmt=PCT)
    put(ws, f"T{t}", f'=IF(S{t}="","",IF(ABS(S{t})>{thr},"REVIEW",""))', Font(name=FONT, size=10, bold=True, color="C00000"))
TN = TR1 + len(lines) + SPARE - 1
dvo = DataValidation(type="list", formula1='"Last Actual,Average,Linear Trend,Growth"', allow_blank=True)
ws.add_data_validation(dvo); dvo.add(f"O{TR1}:O{TN}")
ws.auto_filter.ref = f"A{TR1-1}:T{TN}"
# --- unassigned actuals (so the detail table reconciles to the category table)
UR = TN + 2
put(ws, f"A{UR}", "Unassigned actuals (accounts with no budget line; included in the category totals above)", f_bold)
ucats = rev_cats + exp_cats + ["Other Revenue", "Other Expense"]
for i, cat in enumerate(ucats):
    r = UR + 1 + i
    put(ws, f"A{r}", f"Unassigned - {cat}", f_norm)
    put(ws, f"B{r}", "Revenue" if cat in rev_cats or cat == "Other Revenue" else "Expense")
    put(ws, f"D{r}", cat)
    for k, c in enumerate(ECOLS):
        put(ws, f"{c}{r}", f'=IF(ISNUMBER({AC[k]}$4),{cat_formula(k, cat_ref=f"$D{r}")}-SUMIFS({c}${TR1}:{c}${TN},$D${TR1}:$D${TN},$D{r}),"")', fmt=NUM)
ws.freeze_panes = "E6"
ws.page_setup.fitToHeight = 0

for w, ori in ((wsCS, "landscape"), (wsC, "landscape"), (wsF, "landscape"), (wsT, "landscape"), (wsI, "landscape"), (wsE, "portrait")):
    w.page_setup.orientation = ori
    w.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
    w.page_setup.fitToWidth = 1
    w.page_setup.fitToHeight = 0
wsC.print_title_cols = "A:A"
wsC.page_setup.fitToWidth = 0

# ================================================================= MULTI-YEAR VIEW
ws = wsMV
ws.sheet_view.showGridLines = False
ws.column_dimensions["A"].width = 46
for c in range(2, 13):
    ws.column_dimensions[L(c)].width = 13
ws.column_dimensions["M"].width = 28
put(ws, "A1", "=UPPER(Inputs!$C$3)&\" - MULTI-YEAR VIEW\"", f_title)
put(ws, "A2", '="Prior-year actuals, the approved "&Inputs!$C$4&" budget and five forecast years ("&Inputs!$C$19&" scenario). Actuals come from Actuals Import; the forecast starts the year after the approved budget."', f_sub)
put(ws, "B4", "Actuals (as reported in QuickBooks)", f_sub); put(ws, "G4", "Approved budget", f_sub); put(ws, "H4", "Forecast", f_sub)
put(ws, "A5", "Fiscal year ending June 30")
for c in AC:
    put(ws, f"{c}5", f"=Trend!{c}5")
for j in range(NYR):
    put(ws, f"{L(7+j)}5", f"=Inputs!{YC[j]}${R_LBL}" + ('&" budget"' if j == 0 else '&" forecast"'))
put(ws, "M5", "Major category")
hdr_row(ws, 5, 1, 13)
ws.row_dimensions[5].height = 30
def mv_cell(row, trow, bold=False, fmt=NUM, fill=None, border=None):
    for c in range(2, 13):
        col = L(c)
        put(ws, f"{col}{row}", f"=Trend!{col}{trow}", f_bold if bold else f_norm, fmt, fill, border=border)
section(ws, 6, "BY MAJOR CATEGORY", 13)
mrows = [(R_REV1 + i, cat, False) for i, cat in enumerate(rev_cats)] + [(R_OREV, "Other revenue categories (not in budget)", False), (R_TREV, "Total Revenue", True)] + \
        [(R_EXP1 + i, cat, False) for i, cat in enumerate(exp_cats)] + [(R_OEXP, "Other expense categories (not in budget)", False), (R_TSTR, "Strategic Plan Initiatives", False),
         (R_TEXP, "Total Expenses", True), (R_TNOP, "Net Operating Revenue", True), (R_ODEV, "Other Revenue (Development)", False),
         (R_XDEV, "Other Expenditures (Development)", False), (R_TNET, "NET REVENUE (SURPLUS / DEFICIT)", True)]
r = 7
for trow, lab, bold in mrows:
    put(ws, f"A{r}", lab, f_bold if bold else f_norm)
    mv_cell(r, trow, bold, NUM, fill_tot if bold else None, top if bold else None)
    r += 1
R_MVNET = r - 1
ws.conditional_formatting.add(f"B{R_MVNET}:L{R_MVNET}", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=FONT, bold=True, color="C00000")))
r += 1
section(ws, r, "KEY METRICS", 13); r += 1
# enrollment actuals: matched to the enrollment history by fiscal year
put(ws, f"A{r}", "Enrollment (students)")
for c in AC:
    put(ws, f"{c}{r}", f'=IF(ISNUMBER(Trend!{c}$4),IFERROR(INDEX(Enrollment!$B${HR_TOT}:$K${HR_TOT},MATCH(Trend!{c}$4,Enrollment!$B${CH0+1}:$K${CH0+1},0)),""),"")', fmt="#,##0")
for j in range(NYR):
    put(ws, f"{L(7+j)}{r}", f"=Summary!{SC[j]}6", fmt="#,##0")
R_MVENR = r; r += 1
put(ws, f"A{r}", "Salaries & benefits % of total revenue")
for c in AC:
    put(ws, f"{c}{r}", f'=IF(AND(ISNUMBER(Trend!{c}$4),N(Trend!{c}{R_TREV})<>0),Trend!{c}{R_EXP1}/Trend!{c}{R_TREV},"")', fmt=PCT)
for j in range(NYR):
    put(ws, f"{L(7+j)}{r}", f"=Summary!{SC[j]}33", fmt=PCT)
r += 1
put(ws, f"A{r}", "Net tuition & fees per student")
for c in AC:
    put(ws, f"{c}{r}", f'=IF(AND(ISNUMBER({c}{R_MVENR}),N({c}{R_MVENR})<>0),Trend!{c}{R_REV1}/{c}{R_MVENR},"")', fmt=NUM)
for j in range(NYR):
    put(ws, f"{L(7+j)}{r}", f"=Summary!{SC[j]}34", fmt=NUM)
r += 1
put(ws, f"A{r}", "Net revenue margin (% of revenue)")
for c in AC:
    put(ws, f"{c}{r}", f'=IF(AND(ISNUMBER(Trend!{c}$4),N(Trend!{c}{R_TREV})<>0),Trend!{c}{R_TNET}/Trend!{c}{R_TREV},"")', fmt=PCT)
for j in range(NYR):
    put(ws, f"{L(7+j)}{r}", f"=Summary!{SC[j]}35", fmt=PCT)
r += 1
put(ws, f"A{r}", "Ending cash & reserves (model)")
for j in range(NYR):
    put(ws, f"{L(7+j)}{r}", f"=Summary!{SC[j]}37", fmt=NUM)
r += 1
put(ws, f"A{r}", "Days cash on hand (model)")
for j in range(NYR):
    put(ws, f"{L(7+j)}{r}", f"=Summary!{SC[j]}39", fmt="0")
r += 2
section(ws, r, "BY ACCOUNT  (prior-year actuals are rolled into the budget lines through the Actuals Map)", 13)
r += 1
MV_DH = r
for i, t in enumerate(["Account"]):
    put(ws, f"A{r}", t)
for c in AC:
    put(ws, f"{c}{r}", f"={c}$5")
for j in range(NYR):
    put(ws, f"{L(7+j)}{r}", f"={L(7+j)}$5")
put(ws, f"M{r}", "Major category")
hdr_row(ws, r, 1, 13)
ws.row_dimensions[r].height = 30
r += 1
MV_D1 = r
for n in range(len(lines) + SPARE):
    t, fr = TR1 + n, D1 + n
    put(ws, f"A{r}", f'=IF(Trend!$C{t}="","",Trend!A{t})', f_link)
    for k, c in enumerate(AC):
        put(ws, f"{c}{r}", f'=IF(Trend!$C{t}="","",Trend!{ECOLS[k]}{t})', f_link, NUM)
    for j in range(NYR):
        put(ws, f"{L(7+j)}{r}", f"=IF(Trend!$C{t}=\"\",\"\",'Forecast Detail'!{FY[j]}{fr})", f_link, NUM)
    put(ws, f"M{r}", f'=IF(Trend!$C{t}="","",Trend!D{t})', f_link)
    r += 1
MV_DN = r - 1
put(ws, f"A{r}", "Unassigned actuals (accounts with no budget line; included in the category totals above)", f_bold)
r += 1
for i, cat in enumerate(ucats):
    ur = UR + 1 + i
    put(ws, f"A{r}", f"=Trend!A{ur}", f_link)
    for k, c in enumerate(AC):
        put(ws, f"{c}{r}", f"=Trend!{ECOLS[k]}{ur}", f_link, NUM)
    put(ws, f"M{r}", f"=Trend!D{ur}", f_link)
    r += 1
ws.freeze_panes = "B6"
ws.auto_filter.ref = f"A{MV_DH}:M{MV_DN}"
ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
ws.print_title_rows = "4:5"

# ================================================================= SCENARIOS (live results + saved snapshots)
ws = wsSc
ws.sheet_view.showGridLines = False
put(ws, "A1", "SCENARIOS - live results and saved snapshots", f_title)
put(ws, "A2", "The model calculates one scenario at a time (Inputs: Active scenario). To compare all three on the Dashboard, save a snapshot of each:", f_sub)
put(ws, "A3", "select a scenario on Inputs, copy the LIVE block below (B6:G13), then Paste Special > Values into that scenario's SAVED block. Repeat for the other two.", f_sub)
ws.column_dimensions["A"].width = 40
for c in "BCDEFG":
    ws.column_dimensions[c].width = 15
ws.column_dimensions["H"].width = 28
SMET = [("Enrollment (students)", "Summary!{c}6", "#,##0"), ("Total revenue", "Summary!{c}15", NUM), ("Total expenses", "Summary!{c}24", NUM),
        ("Net revenue", "Summary!{c}30", NUM), ("Ending cash & reserves", f"'CF Summary'!{{c}}{S_TOT}", NUM),
        ("Lowest month-end operating cash", f"'CF Summary'!{{c}}{S_LOW}", NUM), ("Days cash on hand", f"'CF Summary'!{{c}}{S_DAYS}", "0"),
        ("Salaries & benefits % of revenue", "Summary!{c}33", PCT)]
def sc_header(row, text):
    put(ws, f"A{row}", text)
    for i, c in enumerate(SC):
        put(ws, f"{c}{row}", f"=Inputs!{YC[i]}${R_LBL}")
    hdr_row(ws, row, 1, 1 + NYR)
sc_header(5, '="LIVE RESULTS - active scenario: "&Inputs!$C$19')
for m, (lab, ref, fm) in enumerate(SMET):
    put(ws, f"A{6+m}", lab, f_bold if lab == "Net revenue" else f_norm)
    for i, c in enumerate(SC):
        put(ws, f"{c}{6+m}", "=" + ref.format(c=SC[i]), f_link, fm)
SNAP_ROWS = [17, 27, 37]
snaps = json.load(open(SNAP_PATH)) if SNAP_PATH else {}
import datetime as _dt
for j, nm in enumerate(SCEN):
    b = SNAP_ROWS[j]
    sc_header(b, f"SAVED - {nm} scenario")
    put(ws, f"H{b}", f"Saved {_dt.date.today():%b %d, %Y}" if nm in snaps else "not saved yet", f_grey)
    for m, (lab, ref, fm) in enumerate(SMET):
        put(ws, f"A{b+1+m}", lab)
        for i, c in enumerate(SC):
            v = snaps.get(nm, {}).get(str(m), [None] * NYR)[i]
            inp(ws, f"{c}{b+1+m}", v, fm)
put(ws, "A15", f'=IF(COUNT(B18:G25,B28:G35,B38:G45)=0,"No snapshots saved yet - see the instructions above",IF(SUMPRODUCT(ABS(B6:G13-CHOOSE(Inputs!$D$19,B18:G25,B28:G35,B38:G45)))<5,"OK: the saved snapshot of the active scenario matches the live model","REFRESH: the saved snapshot of the active scenario differs from the live model"))', f_bold)
ws.conditional_formatting.add("A15", FormulaRule(formula=['LEFT(A15,2)="OK"'], font=Font(name=FONT, bold=True, color="00803C")))
ws.conditional_formatting.add("A15", FormulaRule(formula=['LEFT(A15,7)="REFRESH"'], font=Font(name=FONT, bold=True, color="C00000")))
ws.freeze_panes = "B6"

# ================================================================= DASHBOARD
def srow(j, m, c):       # saved-snapshot cell: scenario j, metric m, year column c
    return f"Scenarios!{c}{SNAP_ROWS[j] + 1 + m}"
aid_expr = lambda i: (f"-SUMIFS('Forecast Detail'!{FY[i]}${D1}:{FY[i]}${DL},'Forecast Detail'!${FD_GRP}${D1}:${FD_GRP}${DL},\"Aid\")"
                      f"/SUMIFS('Forecast Detail'!{FY[i]}${D1}:{FY[i]}${DL},'Forecast Detail'!$C${D1}:$C${DL},\"400186\")")
dsrc = dict(
    school="Inputs!$C$3", scenario="Inputs!$C$19", days_target=f"Inputs!$C${R_DAYS}",
    labels=[f"Inputs!{c}${R_LBL}" for c in YC], years=[f"YEAR(Inputs!{c}${R_END})" for c in YC],
    hist_x=[f"Enrollment!{c}{CH0+1}" for c in HC], hist_y=[f"Enrollment!{c}{HR_TOT}" for c in HC],
    enroll=[f"Summary!{c}6" for c in SC], rev=[f"Summary!{c}15" for c in SC], exp=[f"Summary!{c}24" for c in SC], net=[f"Summary!{c}30" for c in SC],
    cash=[f"'CF Summary'!{c}{S_TOT}" for c in SC], low=[f"'CF Summary'!{c}{S_LOW}" for c in SC], opcash=[f"'CF Summary'!{c}{S_END}" for c in SC], days=[f"'CF Summary'!{c}{S_DAYS}" for c in SC],
    salpct=[f"Summary!{c}33" for c in SC], nettuit=[f"Summary!{c}34" for c in SC],
    cost=[f"Summary!{c}24/Summary!{c}6" for c in SC], aid=[aid_expr(i) for i in range(NYR)],
    low_month=[f"'CF Summary'!{c}{S_LOWM}" for c in SC],
    scen={nm: dict(net=[srow(j, 3, c) for c in SC], cash=[srow(j, 4, c) for c in SC], enroll=[srow(j, 0, c) for c in SC],
                   low=[srow(j, 5, c) for c in SC]) for j, nm in enumerate(SCEN)},
    sens="Summary!A40",
    foot="Shows the active scenario (set on Inputs); saved scenario comparisons are on the Scenarios tab. Net revenue includes any strategic plan initiatives.")
make_dashboard(wsD, dsrc)
wb.active = 0

# ================================================================= READ ME
ws = wsR
ws.column_dimensions["A"].width = 150
slot_txt = ", ".join(c + "1" for c in SLOT_L)
txt = ["FIVE-YEAR FORECAST MODEL - READ ME", "",
       "TABS",
       "  Dashboard        One-page board summary: watch list, key metrics, four charts, five-year outlook and scenario comparison (prints on one portrait page).",
       "  Scenarios        Live results for the active scenario plus saved snapshots of Base / Downside / Upside for side-by-side comparison (the Dashboard shows the active scenario only).",
       "  Rollover         Live checks that the pasted budget, actuals, enrollment history and cash-balance date match the fiscal year on Inputs, plus the roll-forward steps.",
       "  Summary row 40   One-line sensitivity of first-forecast-year net revenue: +1% tuition, +/-10 students, +1 FTE (first-order estimates; the FTE cost is an Inputs assumption - confirm it).",
       "  Summary          One-page print view by QuickBooks Major Category, key metrics, and the model checks (rows 43-57, not printed). FY27 is the approved budget; FY28-FY32 are the forecast.",
       "  Multi-Year View Prior-year actuals, the approved current budget and the five forecast years side by side: by major category, key metrics, and by account.",
       "  Inputs           All assumptions: school name, growth %, strategic plan initiatives, capital projects, reserve funding, opening cash, payment plans, cash timing, actuals years.",
       "  Enrollment       FY27 enrollment comes from the latest history column. One retention rate (all grades, all forecast years) plus five columns of new students by grade drive FY28-FY32. Includes history, net progression and suggestions.",
       "  Forecast Detail  One row per QuickBooks account: FY27 (QuickBooks budget or your override), a forecast method for FY28+, and cash timing.",
       "  Trend            Prior-year actuals by category and by account, four trend methods, and a recommended next-year budget per line.",
       "  Cash Flow        Monthly cash flow, 72 months (six fiscal years, July-June). Cash balances are anchored at the balance date set on Inputs; earlier months are shaded budget estimates.",
       "  CF Summary       Annual cash flow, low-point cash, days cash on hand and the bridge from P&L net revenue to cash flow.",
       "  QB Import        Paste the QuickBooks budget export here (A1). Helper formulas in D:I map every account to its Major Category.",
       "  Actuals Import   Five paste slots (" + slot_txt + ") for prior-year QuickBooks exports; the fiscal year of each slot is set on Inputs.",
       "  Actuals Map      Rules that roll detailed actual accounts into the budget's lines (also sign flips and EXCLUDE).", "",
       "SCENARIOS",
       "  Inputs > Scenarios holds nine levers (retention, new students, tuition increase, salary, benefits, inflation, financial aid, giving, interest yield) for Base / Downside / Upside.",
       "  Pick the active scenario on Inputs; the whole model recalculates. The lever table is yours to change. To refresh the Dashboard comparison, save a snapshot of each scenario (see the Scenarios tab).", "",
       "COLOUR CODE",
       "  Blue text on yellow = input.  Black = formula.  Green = link or import.  Grey italic = reference only.  Orange FY27 cell on Forecast Detail = override in use.", "",
       "FY27 (APPROVED BUDGET) VERSUS THE FY28-FY32 FORECAST",
       "  FY27 has been approved, so it is shown as the current budget and is not forecast: growth assumptions, methods and trends do not apply to it. To change an FY27 line, type an amount in Forecast Detail column R (blank = QuickBooks);",
       "  the override flows to the Summary, the forecast base for FY28+, and the cash flow. The QuickBooks tie-out checks exclude overrides. FY27 enrollment comes from the history. The monthly cash flow still runs through FY27 as a bridge from the opening balances to FY28.", "",
       "HOW MAJOR CATEGORIES ARE FOUND",
       "  Any row whose label begins with a single digit and a space (e.g. '1 Tuition and Fees') starts a Major Category. Every account beneath it, including",
       "  subgroups such as 'Gross Tuition' or 'Tuition Discounts', rolls up into it until the next such row or the next section (Revenue / Expenditures / Other Revenue / Other Expenditures).",
       "  Rows that carry an amount but have no account number (e.g. 'Food Service') are treated as their own detail line.", "",
       "UPDATING FROM A NEW QUICKBOOKS EXPORT",
       "  1. Clear QB Import columns A:C, paste the new export at A1.  2. Read the model check on Summary!A3.  3. If accounts show as UNMAPPED, add each to the first blank row of Forecast Detail.",
       "  Unmapped accounts are still counted (held flat, in both the Summary and the cash flow) so totals never drop out. New major categories need a row on the Summary and in the Trend category table.", "",
       "USING PRIOR-YEAR ACTUALS",
       "  1. Inputs: enter the fiscal year of each actuals export (slots 1-5, oldest to newest).  2. Actuals Import: paste each export at its slot (" + slot_txt + ").",
       "  3. Actuals Map: check how accounts roll into budget lines (own budget line first, then the map, then the budget's lump line for the sub-group or category).",
       "  4. Trend: review the category trends and the four methods per account (Last Actual, Average, Linear Trend, Growth); pick a default on Inputs or override per line.",
       "  5. To budget from the recommendation, set a line's method on Forecast Detail to Trend. Actuals must use the same account numbers / category headers as the budget export.", "",
       "ROLLING FORWARD TO THE NEXT YEAR",
       "  Fastest: build_model.py <new budget export> <new workbook> --carry <this workbook> --actuals ... --enrollment ... carries every assumption forward and shifts by-year inputs left (see the Rollover tab).",
       "  By hand: 1. Inputs: change the first fiscal year-end date (all labels follow; the first column is always the approved budget year).  2. QB Import: paste the new budget.  3. Actuals: paste the year just ended into the newest slot and set its year.",
       "  4. Enrollment: add the new year to the history (shift the columns left) and re-enter rates.  5. Update opening balances and review the methods and manual amounts on Forecast Detail.", "",
       "FORECAST METHODS (Forecast Detail column E)",
       "  Flat              Same as prior year.",
       "  Inflation         Prior year x (1 + general inflation).",
       "  Salary            Prior year x (1 + salary increase).",
       "  Benefits          Prior year x (1 + benefits increase).",
       "  Per Student       Prior year x enrollment change x (1 + inflation).",
       "  Enrollment        Prior year x enrollment change.",
       "  Tuition Index     Prior year x change in the tuition index (enrollment by grade x rate by grade). Calibrated to the FY27 budget.",
       "  % of Salaries     Keeps the FY27 ratio to total 'Salary' lines (payroll taxes, 401K).",
       "  Debt              FY27 amount x months of payments remaining (see final mortgage payment date).",
       "  Reserve Yield     Yield % x prior year-end interest-earning balances (Inputs).",
       "  Trend             FY28 = recommendation from the Trend tab; later years grow with inflation.",
       "  Manual            Type the amount for each forecast year in Forecast Detail columns M:Q.", "",
       "DEFAULTS CARRIED OVER FROM THE PRIOR MODEL (review them)",
       "  Building fees drop to $0 after FY27; corporate sponsors 100k / 50k / 0; tuition assistance held at $325k; S4K scholarships 380k then 360k; late fees $3k; tuition increases 5% / 4.5% / 4.5% / 4%; salary raises 3%.", "",
       "SIMPLIFICATIONS TO KNOW ABOUT",
       "  - Mortgage principal and interest are kept as expenses exactly as in QuickBooks; interest is not stepped down as principal is repaid.",
       "  - Interest income is based on prior year-end balances (opening balances + reserve funding), not the monthly cash flow, to avoid circularity.",
       "  - The cash flow starts in the first month of FY27 from the opening balances on Inputs; May/June collections for FY27 tuition are assumed to be in those balances.",
       "  - Scholarship programs (S4K, Choose Act, AOSF) are driven by the method chosen on their own lines, not by student counts.",
       "  - Strategic Plan Initiatives are incremental to the QuickBooks account '500265 Strategic Plan Expenses'."]
heads = ("TABS", "SCENARIOS", "COLOUR", "FY27", "HOW", "UPDATING", "USING", "ROLLING", "FORECAST", "DEFAULTS", "SIMPLIF")
for i, t in enumerate(txt, start=1):
    put(ws, f"A{i}", t, f_title if i == 1 else (f_bold if t.startswith(heads) else f_norm))

if OLDWB:
    _spec = dict(s=SHIFT, year_cols=YC, tuit_row=9,
                 skip=[f"C{R_END}", "C19"] + [f"C{AY1+k}" for k in range(5)],
                 shift=[([9, 10, 11, 12, 13], YC),   # the input rows (R_TUIT.. now point at the effective rows)
                        (list(range(IT1, IT2 + 1)), [L(5 + j) for j in range(NYR)]), (list(range(IT1, IT2 + 1)), [L(5 + NYR + j) for j in range(NYR)]),
                        (list(range(CP1, CP2 + 1)), YC), ([RF1, RF2], YC)],
                 enr=dict(ret=f"B{R_RET}", new_rows=range(AS1, AS1 + 16), new_cols=SC[1:], rate_rows=range(RT1, RT1 + 16), rate_col="B",
                          hist_hdr=HR_H, hist_rows=range(HR1, HR1 + 15), hist_cols=[L(2 + c) for c in range(10)]),
                 fd=dict(r1=D1, r2=DL, copy=["E", "F", FD_GRP] + ([FD_OVR] if SHIFT == 0 else []), manual=FD_MAN), have_hist=bool(ENR_PATH))
    for _l in _carry.apply(wb, OLDWB, _spec):
        print("carry:", _l)
make_rollover(wsRO, dict(
    fy_end=f"YEAR(Inputs!$C${R_END})", fy_end_date=f"Inputs!$C${R_END}", fy_start=f"Inputs!$C${R_START}", bal_date=f"Inputs!$B${R_OBK}",
    budget_stamp=stamp_expr("QB Import", "A"),
    slots=[(f"Inputs!$C${AY1+k}", stamp_expr("Actuals Import", SLOT_L[k])) for k in range(5)],
    enr_latest=f"IFERROR(VALUE(LEFT(Enrollment!K{HR_H},4))+1,0)",
    steps=["ROLLING TO THE NEXT BUDGET YEAR (when the new budget is approved):",
           "  1. Easiest: regenerate with the roll-forward tool (keeps your assumptions, shifts every by-year input one year left):",
           "       python3 build_model.py <new budget export> <new workbook> --carry <this workbook> --actuals <year>=<file> ... --enrollment <history file>",
           "  2. Or by hand: Inputs C5 = new first fiscal year-end; paste the new budget on QB Import; paste the year just ended into the newest actuals slot (set its year);",
           "       add the new year to the Enrollment history (shift the columns left, enter the new latest column); update the cash balances and their date.",
           "  3. By-year inputs do NOT move on their own. Shift them left one column (the old second year becomes the first): growth rates, strategic initiatives, capital projects,",
           "       reserve funding, new students by grade, Manual amounts on Forecast Detail, tuition rates by grade (enter the approved rates); clear FY27-style overrides.",
           "  4. Every check above should read OK and Summary A3 should read 'OK - ties to QuickBooks'.", "",
           "DURING THE YEAR: enter the latest bank/reserve balances and their month-end date on Inputs (Opening cash & reserve balances). Months up to that date stay on the",
           "Cash Flow tab as budget-based estimates (shaded); the balance you enter is exact at that date and every later month rolls forward from it."]))
wsRO["F1"] = _carry.LAYOUT
wsRO["F1"].font = Font(name=FONT, size=8, color="BFBFBF")
_polish.polish_summary(wsS)
_polish.polish_inputs(wsI)
skip_ro = ("Building fees drop", "tuition increases 5%", "corporate sponsors")
dynamize(wb, skip_sheets=("QB Import", "Actuals Import", "Actuals Map", "Rollover"), skip_text=skip_ro)
wb.save(OUT)
print("saved", OUT, "lines:", len(lines))
