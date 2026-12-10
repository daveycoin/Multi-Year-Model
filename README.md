# Multi-year school forecast models

Two workbooks, same school data, both with Base / Downside / Upside scenarios and a one-page board dashboard.

| File | Use it for |
|---|---|
| `Multi-Year_Forecast_Model.xlsx` | The detailed model: every QuickBooks account, line-by-line budgeting, monthly cash flow, prior-year trends and recommended budgets. One scenario is active at a time; saved snapshots feed the dashboard comparison (Scenarios tab). |
| `Trinity_15-Driver_Forecast_Model.xlsx` | The simplified model: 15 drivers explain nearly all of the budget; all three scenarios calculate side by side. For planning, board discussion and what-if work. |

**Time frame:** FY27 is shown as the approved budget (not forecast); the forecast is the five future fiscal years FY28-FY32 with a 72-month cash flow. Each workbook has a **Multi-Year View** tab with all prior actuals, the FY27 budget and the five forecast years side by side. On **Enrollment**, one retention rate drives every grade and year, and new students are entered by grade for each forecast year.

Open either in Excel and read its **Read Me** tab. The Summary (detailed) and Dashboard (both) show a one-line sensitivity: +1% tuition, +/-10 students, +1 FTE.

## Regenerating the workbooks

```
# detailed model, with fresh Base/Downside/Upside snapshots (needs LibreOffice for the recalculation)
python3 refresh_scenarios.py <output.xlsx> <budget_export.xlsx> \
    [--actuals 2024=<soa_fy24.xlsx> 2025=<soa_fy25.xlsx> 2026=<soa_fy26.xlsx>] [--enrollment <enrollment_history.xlsx>]

# simplified model
python3 build_simple.py <budget_export.xlsx> <output.xlsx> [--actuals ...] [--enrollment ...] [--scenario Base|Downside|Upside]
```

`build_model.py` builds one scenario of the detailed model (`--scenario`, `--snapshots` optional). `driver_rules.py` holds the
rules that assign QuickBooks accounts to the 15 drivers; `dashboard.py` and `xl_common.py` are shared by both builders.
Requires Python 3 with `openpyxl`. Generated files contain formulas only until opened in Excel or LibreOffice.

## Rolling forward to the next year

Each workbook has a **Rollover** tab with live checks (budget export year, actuals years, enrollment history, cash-balance date) that turn the model check red if anything is stale. To roll forward with all assumptions carried over and by-year inputs shifted one year left:

```
python3 build_model.py <new budget export> <new.xlsx> --carry <this year's workbook> --actuals 2025=<file> 2026=<file> 2027=<file> --enrollment <history.xlsx>
python3 build_simple.py <new budget export> <new.xlsx> --carry <this year's 15-driver workbook> --actuals ... --enrollment ...
```
The first fiscal year-end is read from the budget export's report period (override with `--first-year-end YYYY-MM-DD`). Re-run `refresh_scenarios.py` (with the same `--carry`) to refresh the detailed model's scenario snapshots.

## Cash balances during the year

On Inputs, enter the latest balances and the month-end date they are as of. Months up to that date stay on the cash flow as shaded budget-based estimates; the balances you enter are exact at that date and later months roll forward from them.

## Keeping both workbooks on the same assumptions

`python3 build_simple.py <budget export> <out.xlsx> ... --match <detailed workbook>` copies the scenario levers, growth assumptions, cash balances and date, tuition rates, retention and new-student inputs from the detailed workbook into the 15-driver workbook. Edit assumptions in the detailed workbook, then rebuild with `--carry <detailed workbook>` (detailed) and `--match <detailed workbook>` (15-driver).
