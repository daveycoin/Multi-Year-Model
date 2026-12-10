"""Simplified 15-driver forecast workbook (three scenarios computed side by side) + board dashboard.

usage: python3 build_simple.py <budget_export.xlsx> <output.xlsx>
           [--actuals 2024=<file> 2025=<file> 2026=<file>] [--enrollment <history.xlsx>] [--scenario Base|Downside|Upside]

QuickBooks exports are pasted on 'QB Data'; 'Account Map' assigns every account to one of the drivers;
'Drivers' shows each driver's history and FY27 budget; 'Multi-Year View' lays actuals, budget and forecast side by side; 'Base' / 'Downside' / 'Upside' forecast FY28-FY32 and 72 months of cash.
"""
import sys
import datetime as dt
import openpyxl
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.formatting.rule import FormulaRule, CellIsRule
from xl_common import *
from dashboard import make_dashboard
from xl_common import dynamize, stamp_expr, make_rollover
import polish as _polish
import driver_rules as dr

SRC, OUT = sys.argv[1], sys.argv[2]
ACTUALS, ENR_PATH, ACTIVE, CARRY, FYE_ARG, MATCH = {}, None, "Base", None, None, None
_a, _i = sys.argv[3:], 0
while _i < len(_a):
    if _a[_i] == "--actuals":
        _i += 1
        while _i < len(_a) and not _a[_i].startswith("--"):
            _y, _p = _a[_i].split("=", 1)
            ACTUALS[int(_y)] = _p
            _i += 1
    elif _a[_i] == "--enrollment":
        ENR_PATH = _a[_i + 1]; _i += 2
    elif _a[_i] == "--scenario":
        ACTIVE = _a[_i + 1]; _i += 2
    elif _a[_i] == "--carry":
        CARRY = _a[_i + 1]; _i += 2
    elif _a[_i] == "--match":
        MATCH = _a[_i + 1]; _i += 2
    elif _a[_i] == "--first-year-end":
        FYE_ARG = dt.date.fromisoformat(_a[_i + 1]); _i += 2
    else:
        _i += 1

import carry as _carry
FYE = dt.date(2027, 6, 30)
OLDWB, SHIFT = None, 0
if CARRY:
    OLDWB = _carry.load_old(CARRY)
    _o = OLDWB["Inputs"]["C5"].value
    FYE = dt.date(_o.year, _o.month, _o.day)
FYE = FYE_ARG or _carry.detect_fy_end(SRC, FYE)
if OLDWB:
    SHIFT = max(0, FYE.year - OLDWB["Inputs"]["C5"].value.year)
YC = ["C", "D", "E", "F", "G", "H"]   # Inputs year columns: FY27 (approved budget) + FY28..FY32 forecast
SCOL = ["B", "C", "D", "E", "F", "G"] # scenario-sheet year columns
NY = 5                                 # forecast years
NYR = NY + 1
SCEN = ["Base", "Downside", "Upside"]
LEVC = {"Base": "C", "Downside": "D", "Upside": "E"}   # lever columns on Inputs
QN = 600
NSLOT = 6                              # slot 0 = FY27 budget, slots 1..5 = prior-year actuals (oldest..newest)

# ------------------------------------------------------------------ data preparation (account -> driver map)
data = {"budget": dr.parse(SRC)}
for y, p in ACTUALS.items():
    data[y] = dr.parse(p)
keymap = {}
for srcname, rows in data.items():
    for x in rows:
        code, sign, note = dr.assign(x)
        keymap.setdefault(x["key"], dict(desc=x["desc"], code=code, sign=sign, note=note))
ORDER = {c: i for i, c in enumerate(dr.ORDER)}
map_rows = sorted(keymap.items(), key=lambda kv: (ORDER[kv[1]["code"]], kv[0]))
CODE_LIST = ",".join(dr.ORDER)

wb = openpyxl.Workbook()
wsD = wb.active; wsD.title = "Dashboard"
wsMV = wb.create_sheet("Multi-Year View")
wsI = wb.create_sheet("Inputs")
wsE = wb.create_sheet("Enrollment")
wsR_ = wb.create_sheet("Drivers")
wsS = {nm: wb.create_sheet(nm) for nm in SCEN}
wsQ = wb.create_sheet("QB Data")
wsM = wb.create_sheet("Account Map")
wsRO = wb.create_sheet("Rollover")
wsH = wb.create_sheet("Read Me")
for w in wb:
    w.sheet_view.showGridLines = False

# ================================================================== INPUTS
ws = wsI
put(ws, "A1", "INPUTS & ASSUMPTIONS - 15-driver model", f_title)
put(ws, "A2", "Blue-on-yellow cells are inputs. FY27 = the approved QuickBooks budget (not forecast); the five forecast years are FY28-FY32. All three scenarios calculate at once.", f_sub)
put(ws, "A3", "School name", f_bold); inp(ws, "C3", "Trinity Presbyterian School")
ws.column_dimensions["A"].width = 52
for c in range(2, 17):
    ws.column_dimensions[L(c)].width = 12.5
R_LBL, R_END, R_START = 4, 5, 6
put(ws, "A4", "Fiscal year"); hdr_row(ws, 4, 1, 8)
put(ws, "A5", "Fiscal year ending"); put(ws, "A6", "Fiscal year starting")
for i, c in enumerate(YC):
    if i == 0:
        inp(ws, f"{c}5", FYE, "m/d/yyyy")
    else:
        put(ws, f"{c}5", f"=EOMONTH({YC[i-1]}5,12)", fmt="m/d/yyyy")
    put(ws, f"{c}4", f'="FY"&TEXT({c}5,"yy")', f_hdr, fill=fill_hdr, al=Alignment(horizontal="center"))
    put(ws, f"{c}6", f"=EOMONTH({c}5,-12)+1", fmt="m/d/yyyy")
# --- scenarios
section(ws, 8, "Scenarios  (all three calculate at once; the dashboard shows the one selected here)", 8)
put(ws, "A9", "Dashboard scenario", f_bold); inp(ws, "C9", ACTIVE)
put(ws, "D9", "=MATCH(C9,C10:E10,0)", f_grey, "0"); put(ws, "E9", "<- scenario # (1 = Base)", f_grey)
dvs = DataValidation(type="list", formula1='"Base,Downside,Upside"', allow_blank=False); ws.add_data_validation(dvs); dvs.add("C9")
for i, t in enumerate(["Lever", "Unit"] + SCEN + ["Selected"]):
    put(ws, f"{L(i+1)}10", t)
hdr_row(ws, 10, 1, 6)
levers = [("ret", "Retention adjustment (all grades, capped at 100%)", "pts", [0, -0.015, 0.01]),
          ("new", "New-student adjustment", "%", [0, -0.20, 0.15]),
          ("tui", "Tuition increase adjustment (each year)", "pts", [0, -0.005, 0.005]),
          ("sal", "Salary increase adjustment (each year)", "pts", [0, 0.0025, 0]),
          ("ben", "Benefits cost adjustment (each year)", "pts", [0, 0.015, 0]),
          ("inf", "General inflation adjustment (each year)", "pts", [0, 0.005, -0.005]),
          ("aid", "Financial aid & discounts (level change)", "%", [0, 0.10, -0.05]),
          ("giv", "Giving & contributions (level change)", "%", [0, -0.10, 0.10]),
          ("yld", "Interest yield adjustment", "pts", [0, -0.005, 0.005])]
LR = {}
for k, (code, lab, unit, vals) in enumerate(levers):
    r = 11 + k
    LR[code] = r
    put(ws, f"A{r}", lab); put(ws, f"B{r}", unit, f_grey, al=Alignment(horizontal="center"))
    for j, v in enumerate(vals):
        inp(ws, f"{L(3+j)}{r}", v, PCT)
    put(ws, f"F{r}", f"=INDEX(C{r}:E{r},$D$9)", f_bold, PCT)
R_DAYS = 20
put(ws, "A21", "Sensitivity: fully loaded cost of +1 FTE (salary + taxes + benefits)"); inp(ws, "C21", 85000, NUM)
put(ws, "J21", "Assumption - confirm. Used by the sensitivity line on the Dashboard", f_sub)
put(ws, f"A{R_DAYS}", "Board target: days cash on hand"); inp(ws, f"C{R_DAYS}", 90, "0")
put(ws, f"J{R_DAYS}", "Used for the dashboard watch list (set by the board)", f_sub)
# --- driver assumptions
section(ws, 22, "Driver assumptions (base case; scenario levers are added on top)", 8)
put(ws, "A23", "Assumption")
for i, c in enumerate(YC):
    put(ws, f"{c}23", f"={c}$4")
hdr_row(ws, 23, 1, 8)
R_TUIT, R_SAL, R_BEN, R_INFL, R_YLD, R_STATE, R_FEES, R_GIVG, R_GIVD, R_OTH = range(24, 34)
arows = [(R_TUIT, "Tuition rate increase %", [None, 0.05, 0.045, 0.045, 0.04, 0.04], PCT, "Driver 2"),
         (R_SAL, "Salary increase % (instructional and administrative)", [None, 0.03, 0.03, 0.03, 0.03, 0.03], PCT, "Drivers 8, 9"),
         (R_BEN, "Benefits cost increase % (medical, dental, retirement)", [None, 0.03, 0.03, 0.03, 0.03, 0.03], PCT, "Driver 10"),
         (R_INFL, "General inflation %", [None, 0.03, 0.03, 0.03, 0.03, 0.03], PCT, "Drivers 11-14"),
         (R_YLD, "Yield on interest-earning balances %", [None, 0.014, 0.014, 0.014, 0.014, 0.014], PCT, "Driver 7 (interest)"),
         (R_STATE, "State scholarship programs: change %", [None, 0, 0, 0, 0, 0], PCT, "Driver 4 (S4K, Choose Act, AOSF)"),
         (R_FEES, "Fees & tuition insurance per student: change %", [None, 0, 0, 0, 0, 0], PCT, "Driver 5"),
         (R_GIVG, "Giving: growth %", [None, 0, 0, 0, 0, 0], PCT, "Driver 6"),
         (R_GIVD, "Giving: one-time change $ (e.g. sponsorship ending)", [None, -50000, -50000, 0, 0, 0], NUM, "Driver 6; prior model: corporate sponsors 100k, 50k, 0"),
         (R_OTH, "Other income: growth %", [None, 0, 0, 0, 0, 0], PCT, "Driver 7 (auxiliary, misc, athletics)")]
for r, lab, vals, fm, note in arows:
    put(ws, f"A{r}", lab)
    for c, v in zip(YC, vals):
        if v is not None:
            inp(ws, f"{c}{r}", v, fm)
    put(ws, f"J{r}", note, f_sub)
R_DEBTEND, R_DEBTMO, R_PTAX, R_INTBASE = 34, 35, 36, 37
put(ws, f"A{R_DEBTEND}", "Final mortgage payment date"); inp(ws, f"C{R_DEBTEND}", dt.date(2029, 10, 31), "m/d/yyyy")
put(ws, f"J{R_DEBTEND}", "Driver 15 stops after this month", f_sub)
put(ws, f"A{R_DEBTMO}", "Months of debt service paid in fiscal year")
for c in YC:
    put(ws, f"{c}{R_DEBTMO}", f"=MAX(0,MIN(12,(YEAR($C${R_DEBTEND})-YEAR({c}6))*12+MONTH($C${R_DEBTEND})-MONTH({c}6)+1))", fmt="0")
put(ws, f"A{R_PTAX}", "Payroll taxes as % of salaries")
put(ws, f"J{R_PTAX}", "FY27 budget ratio (edit D:H to change)", f_sub)
put(ws, f"A{R_INTBASE}", "Interest-earning balance at prior year-end")
put(ws, f"J{R_INTBASE}", "Opening earning balances + reserve funding to date", f_sub)
# --- strategic plan initiatives
R_IT = 39
section(ws, R_IT, "Strategic plan initiatives  (Operating = flows through the P&L; Capital = cash only, no P&L)", 16)
h = ["Initiative", "Type", "On? (Y/N)", "Spend month (0=even, 1=Jul)"] + [f'="Cost "&{c}$4' for c in YC] + [f'="Offset "&{c}$4' for c in YC]
for i, t in enumerate(h):
    put(ws, f"{L(i+1)}{R_IT+1}", t)
hdr_row(ws, R_IT + 1, 1, 16); ws.row_dimensions[R_IT + 1].height = 40
IT1, IT2 = R_IT + 2, R_IT + 11
seed = {0: ("Additional LS teacher (prior model: +$50k/yr)", "Operating", "Y", 0, [0, 50000, 100000, 150000, 200000, 200000]),
        1: ("Lower School reconfiguration (enter cost)", "Capital", "Y", 0, [0, 0, 0, 0, 0, 0])}
for i, r in enumerate(range(IT1, IT2 + 1)):
    sd = seed.get(i)
    inp(ws, f"A{r}", sd[0] if sd else None); inp(ws, f"B{r}", sd[1] if sd else None)
    inp(ws, f"C{r}", sd[2] if sd else None); inp(ws, f"D{r}", sd[3] if sd else None, "0")
    for j in range(NYR):
        inp(ws, f"{L(5+j)}{r}", sd[4][j] if sd else None, NUM)
        inp(ws, f"{L(5+NYR+j)}{r}", 0 if sd else None, NUM)
R_ITOP, R_ITCAP = IT2 + 2, IT2 + 3
put(ws, f"A{R_ITOP}", "Operating initiatives - net cost to P&L", f_bold); put(ws, f"A{R_ITCAP}", "Capital initiatives - net cash cost", f_bold)
for j in range(NYR):
    c, o = L(5 + j), L(5 + NYR + j)
    put(ws, f"{c}{R_ITOP}", f'=SUMPRODUCT(($B${IT1}:$B${IT2}="Operating")*($C${IT1}:$C${IT2}="Y")*({c}${IT1}:{c}${IT2}-{o}${IT1}:{o}${IT2}))', f_bold, NUM, fill_tot, border=top)
    put(ws, f"{c}{R_ITCAP}", f'=SUMPRODUCT(($B${IT1}:$B${IT2}="Capital")*($C${IT1}:$C${IT2}="Y")*({c}${IT1}:{c}${IT2}-{o}${IT1}:{o}${IT2}))', f_bold, NUM, fill_tot)
dvo = DataValidation(type="list", formula1='"Operating,Capital"', allow_blank=True); dvy = DataValidation(type="list", formula1='"Y,N"', allow_blank=True)
ws.add_data_validation(dvo); ws.add_data_validation(dvy); dvo.add(f"B{IT1}:B{IT2}"); dvy.add(f"C{IT1}:C{IT2}")
# --- capital projects
R_CP = R_ITCAP + 2
section(ws, R_CP, "Capital projects & equipment (cash only; outside the operating P&L)", 8)
put(ws, f"A{R_CP+1}", "Project"); put(ws, f"B{R_CP+1}", "Spend month (0=even, 1=Jul)")
for c in YC:
    put(ws, f"{c}{R_CP+1}", f"={c}$4")
hdr_row(ws, R_CP + 1, 1, 8); ws.row_dimensions[R_CP + 1].height = 40
CP1, CP2 = R_CP + 2, R_CP + 7
for r in range(CP1, CP2 + 1):
    inp(ws, f"A{r}"); inp(ws, f"B{r}", 0, "0")
    for c in YC:
        inp(ws, f"{c}{r}", None, NUM)
ws[f"A{CP1}"].value = "Example: roof replacement"
R_CPT = CP2 + 1
put(ws, f"A{R_CPT}", "Total capital projects", f_bold)
for c in YC:
    put(ws, f"{c}{R_CPT}", f"=SUM({c}{CP1}:{c}{CP2})", f_bold, NUM, fill_tot, border=top)
# --- reserve funding
R_RF = R_CPT + 2
section(ws, R_RF, "Reserve funding (transfer from operating cash to reserves; cash-neutral overall)", 8)
put(ws, f"A{R_RF+1}", "Transfer"); put(ws, f"B{R_RF+1}", "Month (0=even, 1=Jul)")
for c in YC:
    put(ws, f"{c}{R_RF+1}", f"={c}$4")
hdr_row(ws, R_RF + 1, 1, 8); ws.row_dimensions[R_RF + 1].height = 40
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
section(ws, R_OB, "Opening cash & reserve balances", 8)
put(ws, f"A{R_OB+1}", "Cash balances below are as of (month-end date)", f_bold); inp(ws, f"B{R_OB+1}", dt.date(2026, 6, 30), "m/d/yyyy")
R_OBK = R_OB + 1
put(ws, f"C{R_OBK}", f"=EOMONTH(B{R_OBK},0)", f_grey, "m/d/yyyy")
put(ws, f"D{R_OBK}", f"=MAX(0,MIN({12*NYR},(YEAR(C{R_OBK})-YEAR($C$6))*12+MONTH(C{R_OBK})-MONTH($C$6)+1))", f_grey, "0")
put(ws, f"E{R_OBK}", '="<- balance month-end, and fiscal months of "&$C$4&" on or before it. The cash flow is anchored here: earlier months are budget-based estimates."', f_sub)
for i, t in enumerate(["Account", "Available for operations? (Y/N)", "Earns interest? (Y/N)", "Balance"]):
    put(ws, f"{L(i+1)}{R_OB+2}", t)
hdr_row(ws, R_OB + 2, 1, 4); ws.row_dimensions[R_OB + 2].height = 40
acc = [("Operating Account", "Y", "N", 134596.05), ("Contingency", "N", "Y", 441027.78), ("S4K", "N", "Y", 167658.20),
       ("PPP Reserve Account", "Y", "Y", 1029181.76), ("Development Account", "N", "Y", 433920.19)]
OB1 = R_OB + 3
for i, (n, a, e, b) in enumerate(acc):
    r = OB1 + i
    inp(ws, f"A{r}", n); inp(ws, f"B{r}", a); inp(ws, f"C{r}", e); inp(ws, f"D{r}", b, NUM)
OB2 = OB1 + len(acc) - 1
dvy.add(f"B{OB1}:C{OB2}")
R_OBA, R_OBR, R_OBE = OB2 + 1, OB2 + 2, OB2 + 3
put(ws, f"A{R_OBA}", "Operating cash available (at the balance date)", f_bold); put(ws, f"D{R_OBA}", f'=SUMIF(B{OB1}:B{OB2},"Y",D{OB1}:D{OB2})', f_bold, NUM, fill_tot, border=top)
put(ws, f"A{R_OBR}", "Reserves & restricted (at the balance date)", f_bold); put(ws, f"D{R_OBR}", f'=SUMIF(B{OB1}:B{OB2},"N",D{OB1}:D{OB2})', f_bold, NUM, fill_tot)
put(ws, f"A{R_OBE}", "Interest-earning balances (at the balance date)", f_bold); put(ws, f"D{R_OBE}", f'=SUMIF(C{OB1}:C{OB2},"Y",D{OB1}:D{OB2})', f_bold, NUM, fill_tot)
put(ws, f"E{OB1}", "Enter the latest bank and reserve balances and set the date above.", f_sub)
for i, c in enumerate(YC):
    if i:
        put(ws, f"{c}{R_INTBASE}", f"=$D${R_OBE}+SUM($C${R_RFT}:{YC[i-1]}{R_RFT})", fmt=NUM)
# --- payment plans
R_PP = R_OBE + 2
section(ws, R_PP, "Tuition payment plans (drive monthly cash receipts)", 16)
for i, t in enumerate(["Plan", "Students", "% of tuition"]):
    put(ws, f"{L(i+1)}{R_PP+1}", t)
hdr_row(ws, R_PP + 1, 1, 3)
PP1 = R_PP + 2
plans = [("Plan A - 1 annual payment (June 30)", 94), ("Plan B - 4 payments (May/Aug/Nov/Feb)", 96), ("Plan C - 12 monthly payments (May-April), incl. S4K & employees", 385)]
for i, (n, cnt) in enumerate(plans):
    r = PP1 + i
    put(ws, f"A{r}", n); inp(ws, f"B{r}", cnt, "0"); put(ws, f"C{r}", f"=B{r}/SUM($B${PP1}:$B${PP1+2})", fmt=PCT)
put(ws, f"A{PP1+3}", "Total students in plans", f_bold); put(ws, f"B{PP1+3}", f"=SUM(B{PP1}:B{PP1+2})", f_bold, "0", fill_tot, border=top)
R_SCH = PP1 + 5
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
sched = {0: {1: 1.0}, 1: {0: .25, 3: .25, 6: .25, 9: .25}, 2: {i: 1 / 12 for i in range(12)}}
for i in range(3):
    r = SCH1 + i
    put(ws, f"A{r}", plans[i][0].split(" - ")[0])
    for p in range(14):
        inp(ws, f"{L(2+p)}{r}", sched[i].get(p, 0), PCT)
    put(ws, f"P{r}", f"=SUM(B{r}:O{r})", fmt=PCT)
R_PRF = SCH1 + 4
put(ws, f"A{R_PRF-1}", "Cash timing profiles: % of a fiscal year's amount received or paid in each period", f_bold)
period_hdr(R_PRF, "Profile")
PR_TUI, PR_JUL, PR_EVEN = R_PRF + 1, R_PRF + 2, R_PRF + 3
put(ws, f"A{PR_TUI}", "Tuition plan (tuition, aid, state scholarships)")
for k in range(14):
    col = L(2 + k)
    put(ws, f"{col}{PR_TUI}", f"=SUMPRODUCT($C${PP1}:$C${PP1+2},{col}{SCH1}:{col}{SCH1+2})", fmt=PCT)
put(ws, f"A{PR_JUL}", "July lump (fees, giving)"); put(ws, f"A{PR_EVEN}", "Even (other income, all expenses)")
for k in range(14):
    col = L(2 + k)
    put(ws, f"{col}{PR_JUL}", 1 if k == 2 else 0, f_norm, PCT)
    put(ws, f"{col}{PR_EVEN}", (1 / 12) if 2 <= k <= 13 else 0, f_norm, PCT)
for r in (PR_TUI, PR_JUL, PR_EVEN):
    put(ws, f"P{r}", f"=SUM(B{r}:O{r})", fmt=PCT)
ws.conditional_formatting.add(f"P{SCH1}:P{SCH1+2}", FormulaRule(formula=[f"ABS(P{SCH1}-1)>0.0001"], fill=PatternFill("solid", bgColor="FFC7CE")))
# --- actuals years
R_AY = PR_EVEN + 2
section(ws, R_AY, "Prior-year actuals loaded on QB Data (fiscal year ending, oldest to newest; blank = unused)", 8)
AY1 = R_AY + 1
slot_L = [L(1 + 7 * k) for k in range(NSLOT)]        # QB Data slot first columns (slot 0 = budget)
for k in range(5):
    put(ws, f"A{AY1+k}", f"Actuals slot {k+1}: paste at {slot_L[k+1]}1 on QB Data"); inp(ws, f"C{AY1+k}", None, "0")
yrs = sorted(ACTUALS)
for idx, y in enumerate(yrs):
    ws[f"C{AY1 + 5 - len(yrs) + idx}"].value = y
put(ws, f"A{AY1+5}", f"FY27 budget: paste at {slot_L[0]}1 on QB Data", f_sub)
ws.freeze_panes = "B7"

# ================================================================== ENROLLMENT (inputs + history)
ws = wsE
put(ws, "A1", "ENROLLMENT: FY27 headcount, tuition rates and roll-forward assumptions", f_title)
put(ws, "A2", "Each scenario sheet rolls these grade by grade: prior grade x ONE retention rate + new students entered by grade and year (scenario levers adjust both).", f_sub)
ws.column_dimensions["A"].width = 44
for c in range(2, 17):
    ws.column_dimensions[L(c)].width = 13
grades = ["K-3 (5 day)", "K-3 (3 day)", "K-4", "K5", "1st", "2nd", "3rd", "4th", "5th", "6th", "7th", "8th", "9th", "10th", "11th", "12th"]
hgrades = ["K3", "K4", "K5", "1st", "2nd", "3rd", "4th", "5th", "6th", "7th", "8th", "9th", "10th", "11th", "12th"]
rate27 = [8958.56, 5400, 10510.24, 13198.64, 15895.36, 15895.36, 15895.36, 16672.24, 16672.24, 17899.44, 17899.44, 17899.44, 18075.2, 18075.2, 18075.2, 18075.2]
enr27 = [21, 3, 46, 53, 45, 37, 33, 36, 36, 40, 34, 36, 45, 45, 43, 30]
ret_seed = [None, None] + [0.96] * 14
new_seed = [20, 4, 13, 3, 2, 1, 1, 1, 1, 4, 2, 2, 4, 1, 1, 0]
HY = ["2017-18", "2018-19", "2019-20", "2020-21", "2021-22", "2022-23", "2023-24", "2024-25", "2025-26", "2026-27"]
hist = None
if ENR_PATH:
    _hw = openpyxl.load_workbook(ENR_PATH)["Sheet1 (2)"]
    hist, k3_split = [], None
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
    cur = [h[9] for h in hist]
    enr27 = [k3_split[1] if k3_split else cur[0], k3_split[0] if k3_split else 0] + cur[1:]
    for j in range(1, 15):
        ratios = [hist[j][t] / hist[j - 1][t - 1] for t in range(1, 10) if hist[j - 1][t - 1]]
        r5 = sum(ratios[-5:]) / len(ratios[-5:])
        prevavg = sum(hist[j - 1][t - 1] for t in range(5, 10)) / 5
        ret_seed[j + 1] = round(min(1, r5), 2)
        new_seed[j + 1] = round(max(0, r5 - 1) * prevavg)
USER_RET, USER_NEW = {2: 1.0, 3: 1.0}, {0: 20, 1: 0, 2: 20, 3: 8}      # the school's own settings from the original model
for k, v in USER_RET.items():
    ret_seed[k] = v
for k, v in USER_NEW.items():
    new_seed[k] = v
# one retention rate for every grade: the lowest grade-level history rate; grade differences are folded into the new-student seeds
RET_ALL = min(v for v in ret_seed[2:])
_prev = {2: enr27[0] + enr27[1]}
for _g in range(3, 16):
    _prev[_g] = enr27[_g - 1]
for _g in range(2, 16):
    new_seed[_g] = max(0, round(new_seed[_g] + (ret_seed[_g] - RET_ALL) * _prev[_g]))
E_H, E1, E_TOT = 4, 5, 21
R_RET = E_TOT + 2
HR_T, HR_H, HR1 = 25, 26, 27
HR_TOT, HR_LS, HR_MS, HR_US = HR1 + 15, HR1 + 16, HR1 + 17, HR1 + 18
HR_YOY = HR_US + 1
PR_T, PR_H, NPR1 = HR_YOY + 5, HR_YOY + 6, HR_YOY + 7
HR_YR = NPR1 + 16        # helper row: fiscal year ending (year) for each history column
hdr = ["Grade", "FY27 enrollment", "FY27 tuition rate", "Retention (all grades)", "New students FY28", "New students FY29", "New students FY30", "New students FY31", "New students FY32",
       "History: 5-yr avg progression", "Suggested retention", "Suggested new students"]
for i, t in enumerate(hdr):
    put(ws, f"{L(i+1)}{E_H}", t)
hdr_row(ws, E_H, 1, 12); ws.row_dimensions[E_H].height = 44
for gi, g in enumerate(grades):
    r = E1 + gi
    put(ws, f"A{r}", g + (" (rate not in old model - enter)" if gi == 1 else ""))
    if gi == 0:
        put(ws, f"B{r}", f"=K{HR1}-B{E1+1}", fmt="#,##0")
    elif gi == 1:
        inp(ws, f"B{r}", enr27[1], "#,##0")
    else:
        put(ws, f"B{r}", f"=K{HR1+gi-1}", fmt="#,##0")
    inp(ws, f"C{r}", rate27[gi], NUM)
    if gi >= 2:
        put(ws, f"D{r}", f"=$B${R_RET}", fmt=PCT)
    else:
        put(ws, f"D{r}", "n/a", f_sub, al=Alignment(horizontal="right"))
    for k in range(NY):
        inp(ws, f"{L(5+k)}{r}", new_seed[gi], "0")
    if gi >= 2:
        j = gi - 1
        put(ws, f"J{r}", f"=L{NPR1+j-1}", fmt="0.000")
        put(ws, f"K{r}", f'=IF(ISNUMBER(J{r}),MIN(1,J{r}),"")', fmt=PCT)
        put(ws, f"L{r}", f'=IF(ISNUMBER(J{r}),ROUND(MAX(0,J{r}-$B${R_RET})*AVERAGE(F{HR1+j-1}:J{HR1+j-1}),0),"")', fmt="0")
    elif gi == 0:
        put(ws, f"L{r}", f'=IFERROR(ROUND(AVERAGE(I{HR1}:K{HR1}),0),"")', fmt="0")
put(ws, f"A{E_TOT}", "Total", f_bold); put(ws, f"B{E_TOT}", f"=SUM(B{E1}:B{E1+15})", f_bold, "#,##0", fill_tot, border=top)
put(ws, f"A{R_RET}", "RETENTION - one rate for every grade and every forecast year", f_bold); inp(ws, f"B{R_RET}", RET_ALL, PCT)
put(ws, f"C{R_RET}", "Share of each grade that returns and advances. Scenario levers adjust it. Seeded from the lowest grade-level history rate; grade differences are built into the new-student inputs.", f_sub)
put(ws, f"A{R_RET+1}", "K-4 is fed by both K-3 programs. New students = additions by grade for each forecast year (blue cells, FY28-FY32). Suggestions (cols J:L) come from the history below, at the retention above.", f_sub)
put(ws, f"A{HR_T}", "Enrollment history by grade (actual headcount) - the latest column drives FY27 enrollment above", f_bold)
put(ws, f"A{HR_H}", "Grade")
for c in range(10):
    inp(ws, f"{L(2+c)}{HR_H}", HY[c]); ws[f"{L(2+c)}{HR_H}"].font = f_hdr; ws[f"{L(2+c)}{HR_H}"].alignment = Alignment(horizontal="center")
hdr_row(ws, HR_H, 1, 11)
HC = [L(2 + c) for c in range(10)]
for j, g in enumerate(hgrades):
    r = HR1 + j
    put(ws, f"A{r}", g)
    for c in range(10):
        inp(ws, f"{HC[c]}{r}", hist[j][c] if hist else ((enr27[0] + enr27[1] if j == 0 else enr27[j + 1]) if c == 9 else None), "#,##0")
for rr, lab, a, b in ((HR_LS, "Lower school (K3-5th)", HR1, HR1 + 7), (HR_MS, "Middle school (6th-8th)", HR1 + 8, HR1 + 10), (HR_US, "Upper school (9th-12th)", HR1 + 11, HR1 + 14)):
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
put(ws, f"A{HR_YR}", "Fiscal year ending (helper)", f_grey)
for c in range(10):
    put(ws, f"{HC[c]}{HR_YR}", f'=IFERROR(VALUE(LEFT({HC[c]}{HR_H},4))+1,{c})', f_grey, "0")
ws.freeze_panes = "B5"

# ================================================================== QB DATA (paste slots)
ws = wsQ
FDK = None
slots = []
for k in range(NSLOT):
    b = 1 + 7 * k
    cA, cB, cC, cD, cE, cF, cG = [L(b + o) for o in range(7)]
    slots.append(dict(A=cA, B=cB, D=cD, E=cE, F=cF))
    for r in range(1, QN + 1):
        t = f"TRIM({cA}{r})"
        pD = f"{cD}{r-1}" if r > 1 else '""'
        put(ws, f"{cD}{r}", f'=IF({t}="Revenue","Revenue",IF({t}="Cost of Goods Sold","COGS",IF({t}="Expenditures","Expense",'
            f'IF({t}="Other Revenue","Other Revenue",IF({t}="Other Expenditures","Other Expense",{pD})))))', f_link)
        put(ws, f"{cE}{r}", f'=IF(AND({t}<>"",ISNUMBER({cB}{r}),LEFT({t},6)<>"Total ",{t}<>"Gross Profit",{t}<>"Net Operating Revenue",{t}<>"Net Other Revenue",'
            f'{t}<>"Net Revenue",{t}<>"Net Income"),IF(AND(LEN({t})>7,ISNUMBER(VALUE(LEFT({t},6))),MID({t},7,1)=" "),LEFT({t},6),{t}),"")', f_link)
        put(ws, f"{cF}{r}", f"=IF({cE}{r}=\"\",\"\",IF(COUNTIF('Account Map'!$A$6:$A$600,{cE}{r})>0,\"OK\",\"UNMAPPED\"))", f_link)
    for c, w in zip((cA, cB, cC, cD, cE, cF, cG), (44, 14, 12, 12, 16, 11, 3)):
        ws.column_dimensions[c].width = w
ic = L(1 + 7 * NSLOT + 1)
put(ws, f"{ic}1", "HOW TO LOAD QUICKBOOKS DATA", f_bold)
for i, t in enumerate([f"Slot 0 (FY27 budget) = paste the QuickBooks budget export at {slot_L[0]}1.",
                       "Slots 1-5 = prior-year Statement of Activity exports, oldest to newest, at " + ", ".join(slot_L[1:]) + " (set each fiscal year on Inputs).",
                       "Paste only the first three columns of a block; the green columns beside them are helper formulas (section, key, map status).",
                       "Every account is assigned to a driver on 'Account Map'. Accounts marked UNMAPPED are added to the nearest 'other' driver until you map them."], start=2):
    put(ws, f"{ic}{i}", t)
ws.column_dimensions[ic].width = 110
def paste(slot, path):
    sw = openpyxl.load_workbook(path).active
    b = 1 + 7 * slot
    for r in range(1, sw.max_row + 1):
        for c in (1, 2, 3):
            v = sw.cell(r, c).value
            if v is None:
                continue
            if isinstance(v, str) and v.startswith("="):
                v = Translator(v, origin=f"{L(c)}{r}").translate_formula(f"{L(b-1+c)}{r}")
            cell = ws.cell(r, b - 1 + c); cell.value = v; cell.font = f_norm
            if c > 1:
                cell.number_format = NUM
paste(0, SRC)
for idx, y in enumerate(yrs):
    paste(5 - len(yrs) + idx + 1, ACTUALS[y])
ws.freeze_panes = "A2"

# ================================================================== ACCOUNT MAP
ws = wsM
put(ws, "A1", "ACCOUNT MAP - every QuickBooks account assigned to a driver", f_title)
put(ws, "A2", "Column C is the driver the account rolls into (see the code list below); column D flips the sign (aid booked as an expense in FY24-FY26). Change C to move an account. X = excluded / non-operating.", f_sub)
put(ws, "A3", "Add a row at the bottom for any account flagged UNMAPPED on QB Data. Driver codes: " + "; ".join(f"{c} = {dr.DRIVERS[c]}" for c in dr.ORDER), f_sub)
for i, t in enumerate(["Key (account # or label)", "Description", "Driver code", "Sign", "Note"] + ["Budget" if k == 0 else f"Actuals slot {k}" for k in range(NSLOT)]):
    put(ws, f"{L(i+1)}5", t)
hdr_row(ws, 5, 1, 5 + NSLOT); ws.row_dimensions[5].height = 30
M1, MN = 6, 600
dvc = DataValidation(type="list", formula1='"' + CODE_LIST + '"', allow_blank=True); ws.add_data_validation(dvc); dvc.add(f"C{M1}:C{MN}")
for i in range(MN - M1 + 1):
    r = M1 + i
    key, d = (map_rows[i] if i < len(map_rows) else (None, None))
    inp(ws, f"A{r}", key); ws[f"A{r}"].number_format = "@"
    inp(ws, f"B{r}", d["desc"] if d else None); inp(ws, f"C{r}", d["code"] if d else None); inp(ws, f"D{r}", d["sign"] if d else None, "0")
    inp(ws, f"E{r}", d["note"] if d else None)
    for k in range(NSLOT):
        s_ = slots[k]
        put(ws, f"{L(6+k)}{r}", f"=IF($A{r}=\"\",0,SUMIFS('QB Data'!${s_['B']}$1:${s_['B']}${QN},'QB Data'!${s_['E']}$1:${s_['E']}${QN},$A{r})*IF($D{r}=\"\",1,$D{r}))", f_link, NUM)
for c, w in zip("ABCDE", (22, 46, 12, 7, 60)):
    ws.column_dimensions[c].width = w
for k in range(NSLOT):
    ws.column_dimensions[L(6 + k)].width = 14
ws.freeze_panes = "A6"

# ================================================================== DRIVERS (history + FY27 budget)
ws = wsR_
put(ws, "A1", "DRIVERS - history and FY27 budget", f_title)
put(ws, "A2", "Built from the QuickBooks exports through the Account Map. Revenue and expenses are positive; aid is negative.", f_sub)
ws.column_dimensions["A"].width = 7; ws.column_dimensions["B"].width = 44
for c in "CDEFGH":
    ws.column_dimensions[c].width = 14
ws.column_dimensions["I"].width = 13; ws.column_dimensions["J"].width = 13; ws.column_dimensions["K"].width = 60
put(ws, "B3", "Fiscal year ending (from Inputs)", f_grey)
for k in range(5):
    put(ws, f"{L(3+k)}3", f'=IF(ISNUMBER(Inputs!$C${AY1+k}),Inputs!$C${AY1+k},"")', f_grey, "0")
put(ws, "B4", "Years of actuals"); put(ws, "C4", "=COUNT(C3:G3)", f_bold, "0")
put(ws, "D4", "First", f_grey); put(ws, "E4", '=IF(C4=0,"",MIN(C3:G3))', f_grey, "0"); put(ws, "F4", "Latest", f_grey); put(ws, "G4", '=IF(C4=0,"",MAX(C3:G3))', f_grey, "0")
put(ws, "A5", "#"); put(ws, "B5", "Driver")
for k in range(5):
    put(ws, f"{L(3+k)}5", f'=IF(ISNUMBER({L(3+k)}$3),"FY"&RIGHT({L(3+k)}$3,2)&" actual","(unused)")')
put(ws, "H5", '=Inputs!C4&" budget"'); put(ws, "I5", "Budget vs last actual"); put(ws, "J5", "Avg annual growth"); put(ws, "K5", "How it is forecast")
hdr_row(ws, 5, 1, 11); ws.row_dimensions[5].height = 30
D = dict(enr=7, gross=8, aid=9, state=10, fees=11, giv=12, oth=13, oth7a=14, oth7b=15, rev=16, sal1=18, sal2=19, ben=20, tax=21, bnf=22, stb=23,
         food=24, fac=25, prog=26, adm=27, debt=28, exp=29, net=30)
labels = {"enr": ("1", "Enrollment (students)", "Cohort roll-forward by grade: prior grade x retention + new students"),
          "gross": ("2", "Gross tuition", "Tuition index (students x grade rates), rates rise by the tuition increase"),
          "aid": ("3", "Financial aid & discounts", "Same % of gross tuition as FY27 (scenario can raise or lower it)"),
          "state": ("4", "State scholarship programs", "Prior year x (1 + change %)"),
          "fees": ("5", "Fees & tuition insurance", "Per student, x (1 + change %)"),
          "giv": ("6", "Giving & contributions", "Growth % plus one-time changes (scenario level change)"),
          "oth": ("7", "Other income & interest", "Other income grows by %; interest = yield x prior year-end balances"),
          "oth7a": ("", "   Other income (auxiliary, misc, athletics net)", ""), "oth7b": ("", "   Interest income", ""),
          "sal1": ("8", "Instructional salaries", "Prior year x (1 + salary increase)"), "sal2": ("9", "Administrative & maintenance salaries", "Prior year x (1 + salary increase)"),
          "ben": ("10", "Benefits & payroll taxes", "Payroll tax % of salaries; benefits grow with benefits %; staff tuition benefit follows tuition"),
          "tax": ("", "   Payroll taxes", ""), "bnf": ("", "   Benefits (medical, dental, retirement)", ""), "stb": ("", "   Staff tuition benefit", ""),
          "food": ("11", "Food service", "Per student, x (1 + inflation)"), "fac": ("12", "Facilities, utilities & maintenance", "Prior year x (1 + inflation)"),
          "prog": ("13", "Instruction, athletics (net) & technology", "Prior year x (1 + inflation)"), "adm": ("14", "Administration & other operating", "Prior year x (1 + inflation)"),
          "debt": ("15", "Debt service (mortgage)", "FY27 amount x months of payments remaining")}
code_of = {"gross": ["2"], "aid": ["3"], "state": ["4"], "fees": ["5"], "giv": ["6"], "oth7a": ["7a"], "oth7b": ["7b"], "sal1": ["8"], "sal2": ["9"],
           "tax": ["10a"], "bnf": ["10b"], "stb": ["10c"], "food": ["11"], "fac": ["12"], "prog": ["13"], "adm": ["14"], "debt": ["15"]}
section(ws, 6, "REVENUE", 11); section(ws, 17, "EXPENSES", 11)
for key, r in D.items():
    if key in labels:
        n, lab, how = labels[key]
        put(ws, f"A{r}", n, f_bold if n else f_norm); put(ws, f"B{r}", lab, f_bold if n else f_norm); put(ws, f"K{r}", how, f_sub)
def amt(slot, codes, extra=""):
    col = L(6 + slot)
    return "+".join(f"SUMIFS('Account Map'!${col}${M1}:${col}${MN},'Account Map'!$C${M1}:$C${MN},\"{c}\")" for c in codes) + extra
def unmapped(slot, kind):
    s_ = slots[slot]
    secs = ["Revenue", "COGS"] if kind == "rev" else ["Expense"]
    return "+" + "+".join(f"SUMIFS('QB Data'!${s_['B']}$1:${s_['B']}${QN},'QB Data'!${s_['F']}$1:${s_['F']}${QN},\"UNMAPPED\",'QB Data'!${s_['D']}$1:${s_['D']}${QN},\"{sc}\")" for sc in secs)
for slot in range(NSLOT):
    col = "H" if slot == 0 else L(2 + slot)           # budget -> H; actual slots 1..5 -> C..G
    guard = (lambda f: f) if slot == 0 else (lambda f, c=col: f'=IF(ISNUMBER({c}$3),{f},"")')
    for key, codes in code_of.items():
        r = D[key]
        extra = unmapped(slot, "rev") if key == "oth7a" else (unmapped(slot, "exp") if key == "adm" else "")
        f = "(" + amt(slot, codes) + extra + ")"
        put(ws, f"{col}{r}", ("=" + f) if slot == 0 else guard(f), fmt=NUM)
    sub = lambda a, b: (f"={col}{D[a]}+{col}{D[b]}" if slot == 0 else f'=IF(ISNUMBER({col}$3),{col}{D[a]}+{col}{D[b]},"")')
    put(ws, f"{col}{D['oth']}", sub("oth7a", "oth7b"), f_bold, NUM)
    put(ws, f"{col}{D['ben']}", (f"=SUM({col}{D['tax']}:{col}{D['stb']})" if slot == 0 else f'=IF(ISNUMBER({col}$3),SUM({col}{D["tax"]}:{col}{D["stb"]}),"")'), f_bold, NUM)
    g = (lambda f: "=" + f) if slot == 0 else (lambda f: f'=IF(ISNUMBER({col}$3),{f},"")')
    put(ws, f"{col}{D['rev']}", g(f"{col}{D['gross']}+{col}{D['aid']}+{col}{D['state']}+{col}{D['fees']}+{col}{D['giv']}+{col}{D['oth']}"), f_bold, NUM, fill_tot, border=top)
    put(ws, f"{col}{D['exp']}", g(f"{col}{D['sal1']}+{col}{D['sal2']}+{col}{D['ben']}+{col}{D['food']}+{col}{D['fac']}+{col}{D['prog']}+{col}{D['adm']}+{col}{D['debt']}"), f_bold, NUM, fill_tot, border=top)
    put(ws, f"{col}{D['net']}", g(f"{col}{D['rev']}-{col}{D['exp']}"), f_bold, NUM, fill_tot, border=topbot)
    # enrollment history (students)
    if slot == 0:
        put(ws, f"H{D['enr']}", f"=Enrollment!B{E_TOT}", fmt="#,##0")
    else:
        put(ws, f"{col}{D['enr']}", f'=IF(ISNUMBER({col}$3),IFERROR(INDEX(Enrollment!$B${HR_TOT}:$K${HR_TOT},MATCH({col}$3,Enrollment!$B${HR_YR}:$K${HR_YR},0)),""),"")', fmt="#,##0")
put(ws, "B16", "Total revenue", f_bold); put(ws, "B29", "Total expenses", f_bold); put(ws, "B30", "Net operating revenue", f_bold)
put(ws, "A16", "");
for key in ("rev", "exp", "net", "oth", "ben"):
    ws[f"B{D[key]}"].font = f_bold
for key, r in D.items():
    if key in ("enr", "net", "rev", "exp") or key in labels:
        first = f"INDEX($C{r}:$G{r},MATCH($E$4,$C$3:$G$3,0))"
        last = f"INDEX($C{r}:$G{r},MATCH($G$4,$C$3:$G$3,0))"
        put(ws, f"I{r}", f'=IF($C$4=0,"",IFERROR(IF({last}=0,"",$H{r}/{last}-1),""))', fmt=PCT)
        if key not in ("net",):
            put(ws, f"J{r}", f'=IF(OR($C$4<2,$G$4=$E$4),"",IFERROR(IF({first}*{last}>0,({last}/{first})^(1/($G$4-$E$4))-1,""),""))', fmt=PCT)
# checks
section(ws, 33, "MODEL CHECKS", 11)
net_qb = f"SUMIFS('QB Data'!${slots[0]['B']}$1:${slots[0]['B']}${QN},'QB Data'!${slots[0]['A']}$1:${slots[0]['A']}${QN},\"Net Operating Revenue\")"
put(ws, "B38", "Overall status", f_bold)
ws.freeze_panes = "C6"

# ================================================================== SCENARIO SHEETS
SR = dict(a_tui=6, a_sal=7, a_ben=8, a_inf=9, a_yld=10, cum=11, g0=14, tot=30, pot=31, idx=32, gross=35, aid=36, state=37, fees=38, givp=39, giv=40, oth7a=41, oth7b=42, oth=43,
          rev=44, sal1=45, sal2=46, tax=47, bnf=48, stb=49, ben=50, food=51, fac=52, prog=53, adm=54, debt=55, strat=56, exp=57, net=58,
          salpct=60, nettuit=61, cost=62, aidpct=63, p_tui=66, p_jul=67, p_even=68, p_exp=69)
CF_H = 72            # monthly block header rows start
def build_scen(name):
    ws = wsS[name]
    lc = LEVC[name]
    LV = {k: f"Inputs!${lc}${r}" for k, r in LR.items()}
    ws.column_dimensions["A"].width = 46
    for c in range(2, 76):
        ws.column_dimensions[L(c)].width = 12.5
    put(ws, "A1", f'=Inputs!$C$3&" - {name} scenario"', f_title)
    put(ws, "A2", "Everything on this sheet is a formula. Levers for this scenario come from Inputs; edit assumptions there.", f_sub)
    put(ws, "A4", "Fiscal year")
    for i, c in enumerate(SCOL):
        put(ws, f"{c}4", f"=Inputs!{YC[i]}$4")
    hdr_row(ws, 4, 1, 7)
    section(ws, 5, "Assumptions in this scenario (base + levers)", 7)
    A_ROWS = [("a_tui", "Tuition rate increase %", R_TUIT, "tui"), ("a_sal", "Salary increase %", R_SAL, "sal"), ("a_ben", "Benefits cost increase %", R_BEN, "ben"),
              ("a_inf", "General inflation %", R_INFL, "inf"), ("a_yld", "Yield on interest-earning balances %", R_YLD, "yld")]
    for key, lab, ir, lv in A_ROWS:
        put(ws, f"A{SR[key]}", lab)
        for i in range(1, NYR):
            put(ws, f"{SCOL[i]}{SR[key]}", f"=Inputs!{YC[i]}{ir}+{LV[lv]}", fmt=PCT)
    put(ws, f"A{SR['cum']}", "Cumulative tuition-rate factor")
    put(ws, f"B{SR['cum']}", 1, f_norm, "0.0000")
    for i in range(1, NYR):
        put(ws, f"{SCOL[i]}{SR['cum']}", f"={SCOL[i-1]}{SR['cum']}*(1+{SCOL[i]}{SR['a_tui']})", fmt="0.0000")
    section(ws, 13, "Enrollment (driver 1)", 7)
    for gi, g in enumerate(grades):
        r = SR["g0"] + gi; ar = E1 + gi
        put(ws, f"A{r}", g)
        put(ws, f"B{r}", f"=Enrollment!B{ar}", f_link, "#,##0")
        for i in range(1, NYR):
            X, P = SCOL[i], SCOL[i - 1]
            newc = f"Enrollment!{L(4+i)}{ar}"
            if gi in (0, 1):
                f = f"=ROUND({newc}*(1+{LV['new']}),0)"
            elif gi == 2:
                f = f"=ROUND(({P}{SR['g0']}+{P}{SR['g0']+1})*MIN(1,Enrollment!$D{ar}+{LV['ret']})+{newc}*(1+{LV['new']}),0)"
            else:
                f = f"=ROUND({P}{r-1}*MIN(1,Enrollment!$D{ar}+{LV['ret']})+{newc}*(1+{LV['new']}),0)"
            put(ws, f"{X}{r}", f, fmt="#,##0")
    g0, g1 = SR["g0"], SR["g0"] + 15
    put(ws, f"A{SR['tot']}", "Total enrollment", f_bold)
    put(ws, f"A{SR['pot']}", "Tuition potential at FY27 rates"); put(ws, f"A{SR['idx']}", "Tuition index (FY27 = 1.000)", f_bold)
    for i, c in enumerate(SCOL):
        put(ws, f"{c}{SR['tot']}", f"=SUM({c}{g0}:{c}{g1})", f_bold, "#,##0", fill_tot, border=top)
        put(ws, f"{c}{SR['pot']}", f"=SUMPRODUCT({c}{g0}:{c}{g1},Enrollment!$C${E1}:$C${E1+15})", fmt=NUM)
        put(ws, f"{c}{SR['idx']}", f"={c}{SR['pot']}*{c}{SR['cum']}/$B${SR['pot']}", f_bold, "0.0000")
    section(ws, 34, "Revenue drivers", 7)
    def row(key, label, b, fn, bold=False, fmt=NUM, total=False):
        r = SR[key]
        put(ws, f"A{r}", label, f_bold if bold else f_norm)
        put(ws, f"B{r}", b, f_link if str(b).startswith("=Drivers") else (f_bold if bold else f_norm), fmt, fill_tot if total else None, border=top if total else None)
        for i in range(1, NYR):
            put(ws, f"{SCOL[i]}{r}", fn(SCOL[i], SCOL[i - 1], YC[i]), f_bold if bold else f_norm, fmt, fill_tot if total else None, border=top if total else None)
    dv = lambda key: f"=Drivers!H{D[key]}"
    s = SR
    row("gross", "2  Gross tuition", dv("gross"), lambda X, P, I: f"=$B{s['gross']}*{X}{s['idx']}")
    row("aid", "3  Financial aid & discounts", dv("aid"), lambda X, P, I: f"=$B{s['aid']}/$B{s['gross']}*{X}{s['gross']}*(1+{LV['aid']})")
    row("state", "4  State scholarship programs", dv("state"), lambda X, P, I: f"={P}{s['state']}*(1+Inputs!{I}{R_STATE})")
    row("fees", "5  Fees & tuition insurance", dv("fees"), lambda X, P, I: f"={P}{s['fees']}*({X}{s['tot']}/{P}{s['tot']})*(1+Inputs!{I}{R_FEES})")
    row("givp", "   Giving before scenario level change", dv("giv"), lambda X, P, I: f"={P}{s['givp']}*(1+Inputs!{I}{R_GIVG})+Inputs!{I}{R_GIVD}")
    ws[f"A{s['givp']}"].font = f_grey
    row("giv", "6  Giving & contributions", f"=B{s['givp']}", lambda X, P, I: f"={X}{s['givp']}*(1+{LV['giv']})")
    row("oth7a", "   Other income (auxiliary, misc, athletics net)", dv("oth7a"), lambda X, P, I: f"={P}{s['oth7a']}*(1+Inputs!{I}{R_OTH})")
    row("oth7b", "   Interest income", dv("oth7b"), lambda X, P, I: f"={X}{s['a_yld']}*Inputs!{I}{R_INTBASE}")
    row("oth", "7  Other income & interest", f"=B{s['oth7a']}+B{s['oth7b']}", lambda X, P, I: f"={X}{s['oth7a']}+{X}{s['oth7b']}")
    row("rev", "TOTAL REVENUE", f"=B{s['gross']}+B{s['aid']}+B{s['state']}+B{s['fees']}+B{s['giv']}+B{s['oth']}",
        lambda X, P, I: f"={X}{s['gross']}+{X}{s['aid']}+{X}{s['state']}+{X}{s['fees']}+{X}{s['giv']}+{X}{s['oth']}", True, NUM, True)
    row("sal1", "8  Instructional salaries", dv("sal1"), lambda X, P, I: f"={P}{s['sal1']}*(1+{X}{s['a_sal']})")
    row("sal2", "9  Administrative & maintenance salaries", dv("sal2"), lambda X, P, I: f"={P}{s['sal2']}*(1+{X}{s['a_sal']})")
    row("tax", "   Payroll taxes", dv("tax"), lambda X, P, I: f"=({X}{s['sal1']}+{X}{s['sal2']})*Inputs!{I}{R_PTAX}")
    row("bnf", "   Benefits (medical, dental, retirement)", dv("bnf"), lambda X, P, I: f"={P}{s['bnf']}*(1+{X}{s['a_ben']})")
    row("stb", "   Staff tuition benefit", dv("stb"), lambda X, P, I: f"={P}{s['stb']}*{X}{s['idx']}/{P}{s['idx']}")
    row("ben", "10 Benefits & payroll taxes", f"=B{s['tax']}+B{s['bnf']}+B{s['stb']}", lambda X, P, I: f"={X}{s['tax']}+{X}{s['bnf']}+{X}{s['stb']}")
    row("food", "11 Food service", dv("food"), lambda X, P, I: f"={P}{s['food']}*({X}{s['tot']}/{P}{s['tot']})*(1+{X}{s['a_inf']})")
    row("fac", "12 Facilities, utilities & maintenance", dv("fac"), lambda X, P, I: f"={P}{s['fac']}*(1+{X}{s['a_inf']})")
    row("prog", "13 Instruction, athletics (net) & technology", dv("prog"), lambda X, P, I: f"={P}{s['prog']}*(1+{X}{s['a_inf']})")
    row("adm", "14 Administration & other operating", dv("adm"), lambda X, P, I: f"={P}{s['adm']}*(1+{X}{s['a_inf']})")
    row("debt", "15 Debt service (mortgage)", dv("debt"), lambda X, P, I: f"=$B{s['debt']}*Inputs!{I}{R_DEBTMO}/12")
    put(ws, f"A{s['strat']}", "Strategic plan initiatives (operating, net)")
    for i, c in enumerate(SCOL):
        put(ws, f"{c}{s['strat']}", f"=Inputs!{L(5+i)}{R_ITOP}", f_link, NUM)
    parts = lambda c: "+".join(f"{c}{s[k]}" for k in ("sal1", "sal2", "ben", "food", "fac", "prog", "adm", "debt", "strat"))
    put(ws, f"A{s['exp']}", "TOTAL EXPENSES", f_bold); put(ws, f"A{s['net']}", "NET REVENUE (SURPLUS / DEFICIT)", f_bold)
    for c in SCOL:
        put(ws, f"{c}{s['exp']}", "=" + parts(c), f_bold, NUM, fill_tot, border=top)
        put(ws, f"{c}{s['net']}", f"={c}{s['rev']}-{c}{s['exp']}", f_bold, NUM, fill_tot, border=topbot)
    ws.conditional_formatting.add(f"B{s['net']}:G{s['net']}", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=FONT, bold=True, color="C00000")))
    section(ws, 59, "Metrics", 7)
    mets = [("salpct", "Salaries & benefits % of revenue", lambda c: f"=IF({c}{s['rev']}=0,0,({c}{s['sal1']}+{c}{s['sal2']}+{c}{s['ben']})/{c}{s['rev']})", PCT),
            ("nettuit", "Net tuition & fees per student", lambda c: f"=IF({c}{s['tot']}=0,0,({c}{s['gross']}+{c}{s['aid']}+{c}{s['state']}+{c}{s['fees']})/{c}{s['tot']})", NUM),
            ("cost", "Cost per student (total expenses / students)", lambda c: f"=IF({c}{s['tot']}=0,0,{c}{s['exp']}/{c}{s['tot']})", NUM),
            ("aidpct", "Financial aid % of gross tuition", lambda c: f"=IF({c}{s['gross']}=0,0,-{c}{s['aid']}/{c}{s['gross']})", PCT)]
    for key, lab, fn, fm in mets:
        put(ws, f"A{s[key]}", lab)
        for c in SCOL:
            put(ws, f"{c}{s[key]}", fn(c), fmt=fm)
    section(ws, 65, "Cash flow: annual amounts by timing profile (feeds the monthly cash flow below)", 8)
    put(ws, "H65", "Next FY (est.)", f_hdr, fill=fill_hdr)
    prof = [("p_tui", "Tuition-plan receipts (gross tuition + aid + state scholarships)", lambda c: f"={c}{s['gross']}+{c}{s['aid']}+{c}{s['state']}", "a_tui"),
            ("p_jul", "July-lump receipts (fees + giving)", lambda c: f"={c}{s['fees']}+{c}{s['giv']}", "a_inf"),
            ("p_even", "Even receipts (other income & interest)", lambda c: f"={c}{s['oth']}", "a_inf"),
            ("p_exp", "Disbursements (all expenses incl. strategic plan)", lambda c: f"={c}{s['exp']}", "a_inf")]
    for key, lab, fn, gk in prof:
        put(ws, f"A{s[key]}", lab)
        for c in SCOL:
            put(ws, f"{c}{s[key]}", fn(c), fmt=NUM)
        put(ws, f"H{s[key]}", f"=G{s[key]}*(1+G{s[gk]})", fmt=NUM)
    # ---- monthly cash flow
    NC = 12 * NYR
    CF = [L(2 + i) for i in range(NC)]
    r_d, r_fy, r_fm, r_fl = CF_H, CF_H + 1, CF_H + 2, CF_H + 3
    section(ws, CF_H - 1, "Monthly cash flow", 1 + NC)
    put(ws, f"A{r_d}", "Month ending", f_bold); put(ws, f"A{r_fy}", "Fiscal year #"); put(ws, f"A{r_fm}", "Fiscal month # (1 = July)"); put(ws, f"A{r_fl}", "Fiscal year", f_bold)
    for i, c in enumerate(CF):
        put(ws, f"{c}{r_d}", f"=EOMONTH(Inputs!$C$6,0)" if i == 0 else f"=EOMONTH({CF[i-1]}{r_d},1)", f_bold, DATE)
        put(ws, f"{c}{r_fy}", i // 12 + 1, f_norm); put(ws, f"{c}{r_fm}", i % 12 + 1, f_norm)
        put(ws, f"{c}{r_fl}", f'="FY"&TEXT(INDEX(Inputs!$C$5:$H$5,{c}${r_fy}),"yy")', f_bold, al=Alignment(horizontal="right"))
    hdr_row(ws, r_d, 1, 1 + NC)
    for c in CF:
        ws[f"{c}{r_d}"].number_format = DATE; ws[f"{c}{r_d}"].alignment = Alignment(horizontal="right")
    R = dict(rt=r_fl + 2, rj=r_fl + 3, re=r_fl + 4, rtot=r_fl + 5, dis=r_fl + 6, opn=r_fl + 7, cap=r_fl + 9, trn=r_fl + 10,
             ob=r_fl + 12, onet=r_fl + 13, otr=r_fl + 14, oe=r_fl + 15, rb=r_fl + 17, rin=r_fl + 18, re_=r_fl + 19, tot=r_fl + 21, flag=r_fl + 22, omin=r_fl + 23)
    r_pre = r_fl + 1
    KREF = f"Inputs!$D${R_OBK}"
    IDX = f"(($B${r_fy}:${CF[-1]}${r_fy}-1)*12+$B${r_fm}:${CF[-1]}${r_fm})"
    put(ws, f"A{r_pre}", "1 = month is on or before the cash balance date (budget-based estimate)", Font(name=FONT, size=8, color="808080"))
    labs = {"rt": "Receipts: tuition plan", "rj": "Receipts: July lump (fees, giving)", "re": "Receipts: other income & interest", "rtot": "Total receipts",
            "dis": "Disbursements (all expenses)", "opn": "NET OPERATING CASH FLOW", "cap": "Capital projects & capital initiatives", "trn": "Transfers to reserves",
            "ob": "Operating cash - beginning", "onet": "  Net operating cash flow", "otr": "  Capital & reserve transfers", "oe": "Operating cash - ending",
            "rb": "Reserves & restricted - beginning", "rin": "  Transfers in", "re_": "Reserves & restricted - ending", "tot": "TOTAL CASH & RESERVES - ending", "flag": "Operating cash below zero?", "omin": "Operating cash - ending, months after the balance date only"}
    for k, t in labs.items():
        put(ws, f"A{R[k]}", t, f_bold if k in ("opn", "oe", "re_", "tot", "rtot") else (f_sub if k in ("flag", "omin") else f_norm))
    def prof_f(c, rowkey, prow, has_prior):
        base = f"INDEX($B${s[rowkey]}:$H${s[rowkey]},{c}${r_fy})*INDEX(Inputs!$B${prow}:$O${prow},{c}${r_fm}+2)"
        if not has_prior:
            return base
        return (base + f"+IF({c}${r_fm}=11,INDEX($B${s[rowkey]}:$H${s[rowkey]},{c}${r_fy}+1)*INDEX(Inputs!$B${prow}:$O${prow},1),0)"
                f"+IF({c}${r_fm}=12,INDEX($B${s[rowkey]}:$H${s[rowkey]},{c}${r_fy}+1)*INDEX(Inputs!$B${prow}:$O${prow},2),0)")
    IB, IC_ = f"Inputs!$B${IT1}:$B${IT2}", f"Inputs!$C${IT1}:$C${IT2}"
    for i, c in enumerate(CF):
        prev = CF[i - 1] if i else None
        put(ws, f"{c}{R['rt']}", "=" + prof_f(c, "p_tui", PR_TUI, True), fmt=NUM)
        put(ws, f"{c}{R['rj']}", "=" + prof_f(c, "p_jul", PR_JUL, False), fmt=NUM)
        put(ws, f"{c}{R['re']}", "=" + prof_f(c, "p_even", PR_EVEN, False), fmt=NUM)
        put(ws, f"{c}{R['rtot']}", f"=SUM({c}{R['rt']}:{c}{R['re']})", f_bold, NUM, fill_tot, border=top)
        put(ws, f"{c}{R['dis']}", "=-(" + prof_f(c, "p_exp", PR_EVEN, False) + ")", fmt=NUM)
        put(ws, f"{c}{R['opn']}", f"={c}{R['rtot']}+{c}{R['dis']}", f_bold, NUM, fill_tot)
        cap_i = (f"SUMPRODUCT(({IB}=\"Capital\")*({IC_}=\"Y\")*(INDEX(Inputs!$E${IT1}:$J${IT2},0,{c}${r_fy})-INDEX(Inputs!$K${IT1}:$P${IT2},0,{c}${r_fy}))"
                 f"*((Inputs!$D${IT1}:$D${IT2}={c}${r_fm})+(Inputs!$D${IT1}:$D${IT2}=0)/12))")
        cap_p = f"SUMPRODUCT(INDEX(Inputs!$C${CP1}:$H${CP2},0,{c}${r_fy})*((Inputs!$B${CP1}:$B${CP2}={c}${r_fm})+(Inputs!$B${CP1}:$B${CP2}=0)/12))"
        put(ws, f"{c}{R['cap']}", f"=-({cap_i}+{cap_p})", fmt=NUM)
        trf = "+".join(f"INDEX(Inputs!$C${rr}:$H${rr},{c}${r_fy})*((Inputs!$B${rr}={c}${r_fm})+(Inputs!$B${rr}=0)/12)" for rr in (RF1, RF2))
        put(ws, f"{c}{R['trn']}", f"=-({trf})", fmt=NUM)
        put(ws, f"{c}{R['ob']}", (f"=Inputs!$D${R_OBA}-SUMPRODUCT(({IDX}<={KREF})*($B${R['onet']}:${CF[-1]}${R['onet']}+$B${R['otr']}:${CF[-1]}${R['otr']}))") if i == 0 else f"={prev}{R['oe']}", fmt=NUM)
        put(ws, f"{c}{r_pre}", f"=IF(({c}${r_fy}-1)*12+{c}${r_fm}<={KREF},1,0)", Font(name=FONT, size=8, color="808080"), "0")
        put(ws, f"{c}{R['omin']}", f'=IF({c}${r_pre}=1,"",{c}{R["oe"]})', f_sub, NUM)
        put(ws, f"{c}{R['onet']}", f"={c}{R['opn']}", fmt=NUM)
        put(ws, f"{c}{R['otr']}", f"={c}{R['cap']}+{c}{R['trn']}", fmt=NUM)
        put(ws, f"{c}{R['oe']}", f"={c}{R['ob']}+{c}{R['onet']}+{c}{R['otr']}", f_bold, NUM, fill_tot, border=top)
        put(ws, f"{c}{R['rb']}", (f"=Inputs!$D${R_OBR}-SUMPRODUCT(({IDX}<={KREF})*($B${R['rin']}:${CF[-1]}${R['rin']}))") if i == 0 else f"={prev}{R['re_']}", fmt=NUM)
        put(ws, f"{c}{R['rin']}", f"=-{c}{R['trn']}", fmt=NUM)
        put(ws, f"{c}{R['re_']}", f"={c}{R['rb']}+{c}{R['rin']}", f_bold, NUM, fill_tot, border=top)
        put(ws, f"{c}{R['tot']}", f"={c}{R['oe']}+{c}{R['re_']}", f_bold, NUM, fill_tot, border=topbot)
        put(ws, f"{c}{R['flag']}", f'=IF({c}{R["oe"]}<0,"SHORTFALL","")', Font(name=FONT, size=9, bold=True, color="C00000"))
    ws.conditional_formatting.add(f"B{r_fl+2}:{CF[-1]}{R['omin']}", FormulaRule(formula=[f"B${r_pre}=1"], fill=PatternFill("solid", bgColor="DDEBF7")))
    ws.conditional_formatting.add(f"B{R['oe']}:{CF[-1]}{R['oe']}", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=FONT, bold=True, color="C00000")))
    # ---- annual cash summary (rows after the metrics)
    A0 = R["flag"] + 3
    section(ws, A0 - 1, "Annual cash summary", 7)
    put(ws, f"A{A0}", "Fiscal year #", f_grey)
    for i, c in enumerate(SCOL):
        put(ws, f"{c}{A0}", i + 1, f_grey, "0")
    rng = lambda rowk: f"$B${R[rowk]}:${CF[-1]}${R[rowk]}"
    sl = lambda rowk, c: f"INDEX({rng(rowk)},({c}${A0}-1)*12+1):INDEX({rng(rowk)},{c}${A0}*12)"
    AS = dict(beg=A0 + 1, rec=A0 + 2, dis=A0 + 3, noc=A0 + 4, cap=A0 + 5, trn=A0 + 6, oe=A0 + 7, res=A0 + 8, tot=A0 + 9, low=A0 + 10, lowm=A0 + 11, days=A0 + 12,
              b1=A0 + 14, b2=A0 + 15, b3=A0 + 16, b4=A0 + 17, s1=A0 + 19, s2=A0 + 20, s3=A0 + 21)
    alab = {"beg": "Operating cash - beginning of year", "rec": "Cash receipts", "dis": "Operating disbursements", "noc": "Net operating cash flow",
            "cap": "Capital projects & initiatives", "trn": "Transfers to reserves", "oe": "Operating cash - end of year", "res": "Reserves & restricted - end of year",
            "tot": "Total cash & reserves - end of year", "low": "Lowest month-end operating cash (months after the balance date)", "lowm": "  Month of low point", "days": "Days cash on hand",
            "b1": "Bridge: net revenue (P&L)", "b2": "Cash timing (prepaid tuition & fees)", "b3": "Net operating cash flow", "b4": "Check (should be 0)"}
    for k, t in alab.items():
        put(ws, f"A{AS[k]}", t, f_bold if k in ("noc", "oe", "tot") else (f_sub if k == "b4" else f_norm))
    for c in SCOL:
        put(ws, f"{c}{AS['beg']}", f"=INDEX({rng('ob')},({c}${A0}-1)*12+1)", fmt=NUM)
        put(ws, f"{c}{AS['rec']}", f"=SUM({sl('rtot', c)})", fmt=NUM); put(ws, f"{c}{AS['dis']}", f"=SUM({sl('dis', c)})", fmt=NUM)
        put(ws, f"{c}{AS['noc']}", f"={c}{AS['rec']}+{c}{AS['dis']}", f_bold, NUM, fill_tot, border=top)
        put(ws, f"{c}{AS['cap']}", f"=SUM({sl('cap', c)})", fmt=NUM); put(ws, f"{c}{AS['trn']}", f"=SUM({sl('trn', c)})", fmt=NUM)
        put(ws, f"{c}{AS['oe']}", f"=INDEX({rng('oe')},{c}${A0}*12)", f_bold, NUM, fill_tot, border=top)
        put(ws, f"{c}{AS['res']}", f"=INDEX({rng('re_')},{c}${A0}*12)", fmt=NUM)
        put(ws, f"{c}{AS['tot']}", f"={c}{AS['oe']}+{c}{AS['res']}", f_bold, NUM, fill_tot, border=topbot)
        put(ws, f"{c}{AS['low']}", f'=IF(COUNT({sl("omin", c)})=0,"",MIN({sl("omin", c)}))', fmt=NUM)
        put(ws, f"{c}{AS['lowm']}", f'=IF({c}{AS["low"]}="","",INDEX($B${r_d}:${CF[-1]}${r_d},({c}${A0}-1)*12+MATCH({c}{AS["low"]},{sl("omin", c)},0)))', fmt=DATE, al=Alignment(horizontal="right"))
        put(ws, f"{c}{AS['days']}", f"=IF({c}{s['exp']}=0,0,{c}{AS['tot']}/({c}{s['exp']}/365))", fmt="0")
        put(ws, f"{c}{AS['b1']}", f"={c}{s['net']}", fmt=NUM)
        put(ws, f"{c}{AS['b2']}", f"={c}{AS['rec']}-{c}{s['rev']}", fmt=NUM)
        put(ws, f"{c}{AS['b3']}", f"={c}{AS['noc']}", f_bold, NUM, fill_tot, border=top)
        put(ws, f"{c}{AS['b4']}", f"=ROUND({c}{AS['b1']}+{c}{AS['b2']}-{c}{AS['b3']},0)", f_sub, NUM)
    put(ws, f"A{AS['s1']-1}", "Sensitivity (first forecast year, approximate)", f_bold)
    put(ws, f"A{AS['s1']}", "+1% tuition (net revenue)"); put(ws, f"B{AS['s1']}", f"=0.01*(C{s['gross']}+C{s['aid']})-0.01*C{s['stb']}", fmt=NUM)
    put(ws, f"A{AS['s2']}", "Net revenue per additional student"); put(ws, f"B{AS['s2']}", f"=(C{s['gross']}+C{s['aid']}+C{s['fees']}-C{s['food']}-C{s['stb']})/C{s['tot']}", fmt=NUM)
    put(ws, f"A{AS['s3']}", "+1 FTE (net revenue)"); put(ws, f"B{AS['s3']}", "=-Inputs!$C$21", fmt=NUM)
    ws.conditional_formatting.add(f"B{AS['low']}:G{AS['low']}", CellIsRule(operator="lessThan", formula=["0"], font=Font(name=FONT, bold=True, color="C00000")))
    ws.freeze_panes = "B5"
    ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    return AS
AS = {nm: build_scen(nm) for nm in SCEN}
chk = [(34, "FY27 budget: driver net vs QuickBooks 'Net Operating Revenue' (should be 0)", f"=IF({net_qb}=0,0,ROUND(H{D['net']}-{net_qb},0))"),
       (35, "Accounts on QB Data not on the Account Map (count)", "=" + "+".join(f"COUNTIF('QB Data'!${s_['F']}$1:${s_['F']}${QN},\"UNMAPPED\")" for s_ in slots)),
       (36, "Cash flow reconciles to P&L, all scenarios (should be 0)", "=" + "+".join(f"SUMPRODUCT(ABS({nm}!B{AS[nm]['b4']}:G{AS[nm]['b4']}))" for nm in SCEN)),
       (37, "Cash-timing rows on Inputs not totalling 100% (count)",
        f"=SUMPRODUCT(--(ABS(Inputs!P{SCH1}:P{SCH1+2}-1)>0.0001))+SUMPRODUCT(--(ABS(Inputs!P{PR_TUI}:P{PR_EVEN}-1)>0.0001))")]
for rr, lab, f in chk:
    put(wsR_, f"B{rr}", lab); put(wsR_, f"C{rr}", f, fmt=NUM)
# payroll-tax ratio (FY27 budget) used by every scenario
put(wsI, f"C{R_PTAX}", f"=IF(Drivers!H{D['sal1']}+Drivers!H{D['sal2']}=0,0,Drivers!H{D['tax']}/(Drivers!H{D['sal1']}+Drivers!H{D['sal2']}))", fmt=PCT)
for i in range(1, NYR):
    put(wsI, f"{YC[i]}{R_PTAX}", f"=C{R_PTAX}", fmt=PCT)
put(wsR_, "C38", '=IF(AND(ABS(C34)<1,C35=0,C36=0,C37=0,Rollover!$C$3=0),"OK","CHECK - see rows 34-37 on this tab and the Rollover tab")', f_bold)
wsR_.conditional_formatting.add("C38", FormulaRule(formula=['C38="OK"'], font=Font(name=FONT, bold=True, color="00803C")))
wsR_.conditional_formatting.add("C38", FormulaRule(formula=['LEFT(C38,5)="CHECK"'], font=Font(name=FONT, bold=True, color="C00000")))

# ================================================================== MULTI-YEAR VIEW (actuals + approved budget + 5 forecast years)
ws = wsMV
put(ws, "A1", '=Inputs!$C$3&" - ACTUALS, APPROVED BUDGET AND FIVE-YEAR FORECAST"', f_title)
put(ws, "A2", '="Prior-year actuals | "&Inputs!C4&" approved budget | "&Inputs!D4&"-"&Inputs!H4&" forecast (scenario: "&Inputs!C9&"; change it on Inputs)"', f_sub)
ws.column_dimensions["A"].width = 44
for c in range(2, 14):
    ws.column_dimensions[L(c)].width = 13
put(ws, "A4", "Driver")
for k in range(5):
    put(ws, f"{L(2+k)}4", f"=Drivers!{L(3+k)}5")
put(ws, "G4", "=Inputs!C4&\" budget\"")
for i in range(1, NYR):
    put(ws, f"{L(7+i)}4", f'=Inputs!{YC[i]}4&" forecast"')
put(ws, "M4", "5-yr CAGR (budget to FY32)")
hdr_row(ws, 4, 1, 13); ws.row_dimensions[4].height = 32
section(ws, 3, "", 13)
MV = [("enr", "enr", "Enrollment (students)", "#,##0", True), ("gross", "gross", "2  Gross tuition", NUM, False), ("aid", "aid", "3  Financial aid & discounts", NUM, False),
      ("state", "state", "4  State scholarship programs", NUM, False), ("fees", "fees", "5  Fees & tuition insurance", NUM, False),
      ("giv", "giv", "6  Giving & contributions", NUM, False), ("oth", "oth", "7  Other income & interest", NUM, False), ("rev", "rev", "TOTAL REVENUE", NUM, True),
      None, ("sal1", "sal1", "8  Instructional salaries", NUM, False), ("sal2", "sal2", "9  Administrative & maintenance salaries", NUM, False),
      ("ben", "ben", "10 Benefits & payroll taxes", NUM, False), ("food", "food", "11 Food service", NUM, False), ("fac", "fac", "12 Facilities, utilities & maintenance", NUM, False),
      ("prog", "prog", "13 Instruction, athletics (net) & technology", NUM, False), ("adm", "adm", "14 Administration & other operating", NUM, False),
      ("debt", "debt", "15 Debt service (mortgage)", NUM, False), ("strat", None, "Strategic plan initiatives (operating, net)", NUM, False),
      ("exp", "exp", "TOTAL EXPENSES", NUM, True), None, ("net", "net", "NET REVENUE (SURPLUS / DEFICIT)", NUM, True)]
r = 5
MVR = {}
for it in MV:
    if it is None:
        r += 1; continue
    key, dkey, lab, fm, bold = it
    MVR[key] = r
    put(ws, f"A{r}", lab, f_bold if bold else f_norm)
    for k in range(5):
        if dkey:
            put(ws, f"{L(2+k)}{r}", f"=Drivers!{L(3+k)}{D[dkey]}", f_bold if bold else f_norm, fm)
    if key == "strat":
        pass
    elif dkey:
        pass
    for i in range(NYR):
        col = L(7 + i)
        src = SCOL[i]
        row_in_scen = SR[key] if key != "enr" else SR["tot"]
        f = "=CHOOSE(Inputs!$D$9,Base!{c}{r},Downside!{c}{r},Upside!{c}{r})".format(c=src, r=row_in_scen)
        put(ws, f"{col}{r}", f, f_bold if bold else f_norm, fm, fill_tot if key in ("rev", "exp", "net") else None, border=top if key in ("rev", "exp") else (topbot if key == "net" else None))
    if key not in ("net", "strat"):
        put(ws, f"M{r}", f'=IF(AND(ISNUMBER(G{r}),G{r}>0,L{r}>0),(L{r}/G{r})^(1/{NY})-1,"")', fmt=PCT)
    if key in ("rev", "exp", "net"):
        for k in range(5):
            ws[f"{L(2+k)}{r}"].fill = fill_tot
    r += 1
r += 1
section(ws, r, "Key metrics", 13); r += 1
MET = [("Salaries & benefits % of revenue", "salpct", PCT), ("Net tuition & fees per student", "nettuit", NUM), ("Cost per student (total expenses / students)", "cost", NUM), ("Financial aid % of gross tuition", "aidpct", PCT)]
for lab, key, fm in MET:
    put(ws, f"A{r}", lab)
    for k in range(5):
        e, rv, ex, gr, ad, st, fe, sa1, sa2, be = (f"{L(2+k)}{MVR[x]}" for x in ("enr", "rev", "exp", "gross", "aid", "state", "fees", "sal1", "sal2", "ben"))
        if key == "salpct":
            f = f'=IF(AND(ISNUMBER({rv}),{rv}<>0),({sa1}+{sa2}+{be})/{rv},"")'
        elif key == "nettuit":
            f = f'=IF(AND(ISNUMBER({e}),{e}>0),({gr}+{ad}+{st}+{fe})/{e},"")'
        elif key == "cost":
            f = f'=IF(AND(ISNUMBER({e}),{e}>0,ISNUMBER({ex})),{ex}/{e},"")'
        else:
            f = f'=IF(AND(ISNUMBER({gr}),{gr}<>0),-{ad}/{gr},"")'
        put(ws, f"{L(2+k)}{r}", f, fmt=fm)
    for i in range(NYR):
        put(ws, f"{L(7+i)}{r}", f"=CHOOSE(Inputs!$D$9,Base!{SCOL[i]}{SR[key]},Downside!{SCOL[i]}{SR[key]},Upside!{SCOL[i]}{SR[key]})", fmt=fm)
    r += 1
put(ws, f"A{r}", "Total cash & reserves - end of year")
put(ws, f"A{r+1}", "Days cash on hand")
for i in range(NYR):
    for off, key, fm in ((0, "tot", NUM), (1, "days", "0")):
        put(ws, f"{L(7+i)}{r+off}", f"=CHOOSE(Inputs!$D$9,Base!{SCOL[i]}{AS['Base'][key]},Downside!{SCOL[i]}{AS['Downside'][key]},Upside!{SCOL[i]}{AS['Upside'][key]})", fmt=fm)
r += 3
put(ws, f"A{r}", "Notes", f_bold)
for t in ["Actuals come from the prior-year Statement of Activity exports (QB Data), mapped to drivers on Account Map; account-level history is on Account Map columns F:K.",
          "The FY27 column is the approved QuickBooks budget, not a forecast. Cash flow starts from the opening balances on Inputs (update them to projected 6/30 balances).",
          "Actuals show aid as a negative amount, like the budget; years with no actuals loaded are blank."]:
    r += 1; put(ws, f"A{r}", t, f_sub)
ws.freeze_panes = "B5"
ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)

# ================================================================== DASHBOARD
sel = lambda cell: f"CHOOSE(Inputs!$D$9,Base!{cell},Downside!{cell},Upside!{cell})"
s = SR; a = AS["Base"]
_pick = lambda row: f'CHOOSE(Inputs!$D$9,Base!B{row},Downside!B{row},Upside!B{row})'
_k = lambda e: f'TEXT({e}/1000,"+$#,##0;-$#,##0")&"k"'
SENS = ('"Sensitivity of "&Inputs!D4&" net revenue (approx.):  +1% tuition "&' + _k(_pick(a['s1'])) + '&"   |   +10 students "&' + _k(_pick(a['s2']) + '*10')
        + '&"   |   -10 students "&' + _k('-' + _pick(a['s2']) + '*10') + '&"   |   +1 FTE "&' + _k(_pick(a['s3'])))
dsrc = dict(
    school="Inputs!$C$3", scenario="Inputs!$C$9", days_target=f"Inputs!$C${R_DAYS}",
    labels=[f"Inputs!{c}$4" for c in YC], years=[f"YEAR(Inputs!{c}$5)" for c in YC],
    hist_x=[f"Enrollment!{c}{HR_YR}" for c in HC], hist_y=[f"Enrollment!{c}{HR_TOT}" for c in HC],
    enroll=[sel(f"{c}{s['tot']}") for c in SCOL], rev=[sel(f"{c}{s['rev']}") for c in SCOL], exp=[sel(f"{c}{s['exp']}") for c in SCOL],
    net=[sel(f"{c}{s['net']}") for c in SCOL], cash=[sel(f"{c}{a['tot']}") for c in SCOL], low=[sel(f"{c}{a['low']}") for c in SCOL], opcash=[sel(f"{c}{a['oe']}") for c in SCOL],
    days=[sel(f"{c}{a['days']}") for c in SCOL], salpct=[sel(f"{c}{s['salpct']}") for c in SCOL], nettuit=[sel(f"{c}{s['nettuit']}") for c in SCOL],
    cost=[sel(f"{c}{s['cost']}") for c in SCOL], aid=[sel(f"{c}{s['aidpct']}") for c in SCOL], low_month=[sel(f"{c}{a['lowm']}") for c in SCOL],
    scen={nm: dict(net=[f"{nm}!{c}{s['net']}" for c in SCOL], cash=[f"{nm}!{c}{a['tot']}" for c in SCOL], enroll=[f"{nm}!{c}{s['tot']}" for c in SCOL],
                   low=[f"{nm}!{c}{a['low']}" for c in SCOL]) for nm in SCEN},
    sens=SENS,
    foot='="All three scenarios calculate live. Model check: "&Drivers!C38&". Net revenue includes any strategic plan initiatives."')
make_dashboard(wsD, dsrc)
wb.active = 0

# ================================================================== READ ME
ws = wsH
ws.column_dimensions["A"].width = 150
txt = ["15-DRIVER FORECAST MODEL - READ ME", "",
       "WHAT THIS IS",
       "  A deliberately small version of the school's forecast: about 15 drivers explain nearly all of the budget, three scenarios calculate side by side, and a one-page dashboard summarises them.",
       "  The detailed 180-account model (Multi-Year_Forecast_Model.xlsx) remains available for line-by-line budgeting; this one is for planning, board discussion and what-if work.", "",
       "THE 15 DRIVERS",
       "  Revenue:  1 Enrollment | 2 Tuition rate (gross tuition) | 3 Financial aid & discounts | 4 State scholarship programs | 5 Fees & tuition insurance | 6 Giving & contributions | 7 Other income & interest",
       "  Expenses: 8 Instructional salaries | 9 Administrative & maintenance salaries | 10 Benefits & payroll taxes | 11 Food service | 12 Facilities | 13 Instruction, athletics (net) & technology | 14 Administration & other | 15 Debt service",
       "  Plus: strategic plan initiatives, capital projects and reserve funding (Inputs).", "",
       "TABS",
       "  Dashboard     One portrait page for the board: watch list, eight key figures, four charts, five-year outlook and scenario comparison. Choose the displayed scenario on Inputs.",
       "                 Also shows a one-line sensitivity of first-forecast-year net revenue: +1% tuition, +/-10 students, +1 FTE (first-order; the FTE cost is an Inputs assumption - confirm it).",
       "  Multi-Year View  One table: up to five years of actuals, the approved FY27 budget and the five forecast years (FY28-FY32) by driver, plus key metrics and cash.",
       "  Inputs        Every assumption: scenario levers, driver assumptions by year, initiatives, capital, reserves, opening cash, payment plans.",
       "  Enrollment    FY27 headcount, tuition rates, ONE retention rate for all grades and years, new students by grade for each forecast year, and ten years of history with suggestions.",
       "  Drivers       History (up to five prior years) and the FY27 budget for each driver, built from the QuickBooks exports; model checks.",
       "  Base / Downside / Upside   FY27 budget, five forecast years (FY28-FY32) and 72-month cash flow for each scenario. Identical formulas; only the scenario levers differ.",
       "  QB Data       Paste QuickBooks exports here (budget + up to five prior years). Account Map assigns each account to a driver.",
       "  Account Map   One row per QuickBooks account: the driver it belongs to and a sign flip where needed. Accounts not on the map are flagged and added to the nearest 'other' driver.",
       "  Rollover      Live checks that the pasted budget, actuals, enrollment history and cash-balance date match the fiscal year on Inputs, plus the roll-forward steps (and the --carry tool).", "",
       "UPDATING",
       "  1. Paste the new budget export at QB Data A1 and set the first fiscal year-end on Inputs.  2. Paste prior-year actuals into the actuals slots and enter their years on Inputs.",
       "  3. Check Drivers!C38 (model check) and map any new accounts.  4. Review assumptions on Inputs, then the Dashboard.", "",
       "SCENARIOS",
       "  Nine levers per scenario (retention, new students, tuition increase, salary, benefits, inflation, financial aid, giving, interest yield). Defaults are illustrative; set them to what the board considers plausible.",
       "  Note that FY27 cash differs slightly between scenarios because May-June tuition for FY28 is collected during FY27.", "",
       "CLASSIFICATION CHOICES (change on Account Map)",
       "  - Athletic income is netted against athletic expense and Cat Quest costs against Cat Quest income, because the budget carries them net.",
       "  - Financial aid booked as expense accounts in FY24-FY26 is flipped into driver 3 (the budget shows aid as negative tuition). Non-cash depreciation and the Development account are excluded.",
       "  - Strategic initiatives are incremental to the QuickBooks account '500265 Strategic Plan Expenses' (in driver 14).", "",
       "SIMPLIFICATIONS",
       "  - Mortgage principal and interest are one expense line; interest income uses prior year-end balances (no circularity); salaries are not modelled by position - use the initiatives table for added positions.",
       "  - FY27 is the approved budget, not a forecast. The cash flow starts in the first month of FY27 from the opening balances on Inputs (seeded from the old model: update them to projected 6/30/27 balances)."]
heads = ("WHAT", "THE 15", "TABS", "UPDATING", "SCENARIOS", "CLASSIF", "SIMPLIF")
for i, t in enumerate(txt, start=1):
    put(ws, f"A{i}", t, f_title if i == 1 else (f_bold if t.startswith(heads) else f_norm))

for w in (wsR_, wsE, wsI):
    w.page_setup.orientation = "landscape"; w.page_setup.fitToWidth = 1; w.page_setup.fitToHeight = 0
    w.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
if MATCH:      # same assumptions as the detailed workbook
    _srcwb = openpyxl.load_workbook(MATCH)
    for _l in _carry.match_from_detailed(wb, _srcwb, dict(growth_rows=[R_TUIT, R_SAL, R_BEN, R_INFL, R_YLD], year_cols=YC, debt_end=R_DEBTEND, obk=R_OBK,
                                                           ob1=OB1, ob2=OB2, ret=R_RET, e1=E1)):
        print("match:", _l)
if OLDWB:
    _spec = dict(s=SHIFT, year_cols=YC, tuit_row=R_TUIT,
                 skip=["C5", "C9"] + [f"C{AY1+k}" for k in range(5)],
                 shift=[(list(range(R_TUIT, R_OTH + 1)), YC), (list(range(IT1, IT2 + 1)), [L(5 + j) for j in range(NYR)]),
                        (list(range(IT1, IT2 + 1)), [L(5 + NYR + j) for j in range(NYR)]), (list(range(CP1, CP2 + 1)), YC), ([RF1, RF2], YC)],
                 enr=dict(ret=f"B{R_RET}", new_rows=range(E1, E1 + 16), new_cols=["E", "F", "G", "H", "I"], rate_rows=range(E1, E1 + 16), rate_col="C",
                          hist_hdr=HR_H, hist_rows=range(HR1, HR1 + 15), hist_cols=HC),
                 fd=None, have_hist=bool(ENR_PATH))
    for _l in _carry.apply(wb, OLDWB, _spec):
        print("carry:", _l)
make_rollover(wsRO, dict(
    fy_end="YEAR(Inputs!$C$5)", fy_end_date="Inputs!$C$5", fy_start="Inputs!$C$6", bal_date=f"Inputs!$B${R_OBK}",
    budget_stamp=stamp_expr("QB Data", slot_L[0]),
    slots=[(f"Inputs!$C${AY1+k}", stamp_expr("QB Data", slot_L[k + 1])) for k in range(5)],
    enr_latest=f"Enrollment!$K${HR_YR}",
    steps=["ROLLING TO THE NEXT BUDGET YEAR (when the new budget is approved):",
           "  1. Easiest: regenerate with the roll-forward tool (keeps your assumptions, shifts every by-year input one year left):",
           "       python3 build_simple.py <new budget export> <new workbook> --carry <this workbook> --actuals <year>=<file> ... --enrollment <history file>",
           "  2. Or by hand: Inputs C5 = new first fiscal year-end; paste the new budget at QB Data A1; paste the year just ended into the newest actuals slot (set its year);",
           "       add the new year to the Enrollment history (shift the columns left, enter the new latest column); update the cash balances and their date.",
           "  3. By-year inputs do NOT move on their own. Shift them left one column (the old second year becomes the first): driver assumptions, strategic initiatives,",
           "       capital projects, reserve funding, new students by grade, tuition rates by grade (enter the approved rates).",
           "  4. Every check above should read OK and Drivers C38 should read OK.", "",
           "DURING THE YEAR: enter the latest bank/reserve balances and their month-end date on Inputs (Opening cash & reserve balances). Months up to that date stay on the",
           "scenario sheets as budget-based estimates (shaded); the balance you enter is exact at that date and every later month rolls forward from it."]))
wsRO["F1"] = _carry.LAYOUT
wsRO["F1"].font = Font(name=FONT, size=8, color="BFBFBF")
_polish.polish_inputs(wsI)
dynamize(wb, skip_sheets=("QB Data", "Account Map", "Rollover"))
wb.save(OUT)
print("saved", OUT, "| accounts mapped:", len(map_rows))
