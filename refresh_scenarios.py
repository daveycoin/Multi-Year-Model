"""Builds the detailed workbook with up-to-date Base / Downside / Upside snapshots on the Scenarios tab.

usage: python3 refresh_scenarios.py <output.xlsx> <budget_export.xlsx> [--actuals ...] [--enrollment ...]
Runs build_model.py once per scenario, recalculates each with LibreOffice, saves the live results as snapshots,
then builds the final workbook (Base active) with the snapshots in place and recalculates it.
"""
import json, os, subprocess, sys, tempfile
import openpyxl

out, budget, extra = sys.argv[1], sys.argv[2], sys.argv[3:]
here = os.path.dirname(os.path.abspath(__file__))
work = tempfile.mkdtemp(prefix="scen_")

def build(path, scenario, snaps=None):
    cmd = [sys.executable, os.path.join(here, "build_model.py"), budget, path, "--scenario", scenario] + extra
    if snaps:
        cmd += ["--snapshots", snaps]
    subprocess.run(cmd, check=True)

def recalc(path):
    d = os.path.join(work, "lo_" + os.path.basename(path)[:-5])
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", d, path], check=True, stdout=subprocess.DEVNULL)
    return os.path.join(d, os.path.basename(path))

snaps = {}
for sc in ("Base", "Downside", "Upside"):
    raw = os.path.join(work, sc + ".xlsx")
    build(raw, sc)
    ws = openpyxl.load_workbook(recalc(raw), data_only=True)["Scenarios"]
    snaps[sc] = {str(m): [ws.cell(6 + m, 2 + i).value for i in range(6)] for m in range(8)}
sp = os.path.join(work, "snapshots.json")
json.dump(snaps, open(sp, "w"))
final = os.path.join(work, "final.xlsx")
build(final, "Base", sp)
os.replace(recalc(final), out)
print("wrote", out)
