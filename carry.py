"""Roll-forward helpers: carry the inputs of last year's workbook into a freshly built one, shifting by-year inputs left.

Used by build_model.py / build_simple.py with  --carry <old workbook>.  The old workbook must have been built by the same
layout version (the marker on its Rollover tab); the new budget export decides the new first fiscal year-end.
"""
import datetime as dt
import re
import openpyxl
from openpyxl.utils import get_column_letter as L

LAYOUT = "layout-7"
FILL_IN = ("00FFF2CC", "FFFFF2CC")


def detect_fy_end(path, default):
    """Fiscal year-end read from the report-period text (e.g. 'July, 2026-June, 2027') in the first rows of a QuickBooks budget export."""
    try:
        ws = openpyxl.load_workbook(path, read_only=True).active
        for row in ws.iter_rows(min_row=1, max_row=6, max_col=1, values_only=True):
            v = row[0]
            if isinstance(v, str) and re.search(r"20\d\d\s*$", v.strip()) and re.search(r"20\d\d.*20\d\d", v):
                return dt.date(int(v.strip()[-4:]), default.month, default.day)
    except Exception:
        pass
    return default


def load_old(path):
    wb = openpyxl.load_workbook(path)
    ro = wb["Rollover"] if "Rollover" in wb.sheetnames else None
    if ro is None or ro["F1"].value != LAYOUT:
        raise SystemExit(f"--carry: {path} was not built with the current layout ({LAYOUT}). Rebuild it with the current script first, or roll forward by hand (see the Rollover tab).")
    return wb


def _is_input(c):
    f = c.fill
    return f is not None and f.fill_type == "solid" and f.fgColor is not None and f.fgColor.rgb in FILL_IN


def copy_inputs(new, old, skip=()):
    n = 0
    for row in new.iter_rows():
        for c in row:
            if c.coordinate in skip or not _is_input(c):
                continue
            v = old[c.coordinate].value
            if v is not None or c.value is not None:
                c.value = v
                n += 1
    return n


def shift_row(new, old, row, cols, s):
    """new[cols[j]] = old[cols[min(j+s, last)]]: the old second year becomes the first, the last year repeats."""
    vals = [old[f"{c}{row}"].value for c in cols]
    for j, c in enumerate(cols):
        new[f"{c}{row}"].value = vals[min(j + s, len(cols) - 1)]


def next_label(lbl, s):
    m = re.match(r"(\d{4})-(\d{2})$", str(lbl or ""))
    if not m:
        return lbl
    a = int(m.group(1)) + s
    return f"{a}-{str(a + 1)[-2:]}"


def shift_history(new, old, hdr_row, rows, cols, s):
    labels = [old[f"{c}{hdr_row}"].value for c in cols]
    for j, c in enumerate(cols):
        src = j + s
        new[f"{c}{hdr_row}"].value = labels[src] if src < len(cols) else next_label(labels[-1], src - len(cols) + 1)
        for r in rows:
            new[f"{c}{r}"].value = old[f"{cols[src]}{r}"].value if src < len(cols) else None


def apply(wb, old, spec):
    """spec: s (years to shift), year_cols (Inputs C..H), growth_rows, tuit_row, shift_rows (Inputs rows with by-year values, cols given),
    skip (Inputs cells not to copy), enr (dict for the Enrollment sheet), fd (dict for Forecast Detail, detailed model only), have_hist."""
    s = spec["s"]
    log = []
    inp_new, inp_old = wb["Inputs"], old["Inputs"]
    log.append(f"Inputs: {copy_inputs(inp_new, inp_old, set(spec['skip']))} input cells copied")
    for rows, cols in spec["shift"]:
        for r in rows:
            shift_row(inp_new, inp_old, r, cols, s)
    log.append(f"Inputs: by-year rows shifted {s} year(s) left")
    e_new, e_old = wb["Enrollment"], old["Enrollment"]
    en = spec["enr"]
    if en.get("ret"):
        e_new[en["ret"]].value = e_old[en["ret"]].value
    for r in en["new_rows"]:
        shift_row(e_new, e_old, r, en["new_cols"], s)
    # approved rates are not known yet: the first-year rate = last year's rate x the growth assumed for the years rolled over
    g = [inp_old[f"{spec['year_cols'][k]}{spec['tuit_row']}"].value or 0 for k in range(1, s + 1)]
    fac = 1.0
    for x in g:
        fac *= 1 + x
    for r in en["rate_rows"]:
        v = e_old[f"{en['rate_col']}{r}"].value
        if isinstance(v, (int, float)):
            e_new[f"{en['rate_col']}{r}"].value = round(v * fac, 2)
    if not spec["have_hist"]:
        shift_history(e_new, e_old, en["hist_hdr"], en["hist_rows"], en["hist_cols"], s)
        log.append("Enrollment history shifted left; enter the new latest column (or re-run with --enrollment)")
    log.append(f"Enrollment: retention and new students carried; tuition rates grown {fac - 1:.1%} (replace with the approved rates)")
    fd = spec.get("fd")
    if fd:
        f_new, f_old = wb["Forecast Detail"], old["Forecast Detail"]
        okeys = {}
        for r in range(fd["r1"], fd["r2"] + 1):
            k = f_old[f"C{r}"].value
            if k not in (None, ""):
                okeys[str(k)] = r
        hit = 0
        for r in range(fd["r1"], fd["r2"] + 1):
            k = f_new[f"C{r}"].value
            if k in (None, "") or str(k) not in okeys:
                continue
            ro = okeys[str(k)]
            for col in fd["copy"]:
                f_new[f"{col}{r}"].value = f_old[f"{col}{ro}"].value
            vals = [f_old[f"{c}{ro}"].value for c in fd["manual"]]
            for j, c in enumerate(fd["manual"]):
                f_new[f"{c}{r}"].value = vals[min(j + s, len(vals) - 1)]
            hit += 1
        log.append(f"Forecast Detail: methods, timing and manual amounts carried for {hit} accounts (new accounts keep the defaults); overrides cleared")
    return log


def match_from_detailed(wb, src, lay):
    """Keep the 15-driver workbook on the same assumptions as the detailed workbook `src` (loaded, formulas not needed):
    scenario levers, growth assumptions, cash balances and date, tuition rates, retention and new students by grade."""
    si, di = wb["Inputs"], src["Inputs"]
    n = 0
    def put(ws, co, v):
        nonlocal n
        ws[co].value = v; n += 1
    for k in range(9):                                   # scenario levers: detailed rows 21-29 -> 15-driver rows 11-19
        for c in "CDE":
            put(si, f"{c}{11 + k}", di[f"{c}{21 + k}"].value)
    put(si, "C20", di["C30"].value)                       # board days-cash target
    for k, r in enumerate(lay["growth_rows"]):            # tuition, salary, benefits, inflation, yield
        for c in lay["year_cols"][1:]:
            v = di[f"{c}{9 + k}"].value
            if v is not None:
                put(si, f"{c}{r}", v)
    put(si, f"C{lay['debt_end']}", di["C14"].value)
    r0 = next(r for r in range(40, 100) if str(di[f"A{r}"].value or "").startswith("Cash balances below"))
    put(si, f"B{lay['obk']}", di[f"B{r0}"].value)
    names = {}
    for r in range(r0 + 3, r0 + 12):
        if di[f"A{r}"].value:
            names[str(di[f"A{r}"].value)] = r
    for r in range(lay["ob1"], lay["ob2"] + 1):
        nm = str(si[f"A{r}"].value)
        if nm in names:
            put(si, f"D{r}", di[f"D{names[nm]}"].value)
            put(si, f"B{r}", di[f"B{names[nm]}"].value); put(si, f"C{r}", di[f"C{names[nm]}"].value)
    es, ed = wb["Enrollment"], src["Enrollment"]
    put(es, f"B{lay['ret']}", ed["B46"].value)
    for gi in range(16):
        put(es, f"C{lay['e1'] + gi}", ed[f"B{29 + gi}"].value)                      # FY1 tuition rates
        for j, c in enumerate("EFGHI"):
            put(es, f"{c}{lay['e1'] + gi}", ed[f"{'CDEFG'[j]}{49 + gi}"].value)     # new students FY28-FY32
    return [f"15-driver workbook matched to the detailed workbook: {n} input cells"]
