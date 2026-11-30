# Multi-year school forecast model

`Multi-Year_Forecast_Model.xlsx` is the finished workbook (five-year forecast, monthly cash flow, prior-year
trends and budget recommendations, driven by QuickBooks exports). Open it in Excel; see its **Read Me** tab.

`build_model.py` regenerates the workbook from the exports:

```
python3 build_model.py <budget_export.xlsx> <output.xlsx> \
    [--actuals 2024=<soa_fy24.xlsx> 2025=<soa_fy25.xlsx> 2026=<soa_fy26.xlsx>] \
    [--enrollment <enrollment_history.xlsx>]
```

Requires Python 3 with `openpyxl`. The generated file has formulas only; open it in Excel (or LibreOffice) to calculate.
