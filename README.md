# Off Plan

Budget vs actual review in Excel for a fictional Texas HVAC contractor (FY2022). Four ledger tests and three review flags separate variances to explain from proposed bookkeeping adjustments, with an approval step, an EBITDA bridge with a contribution view, and 17 integrity checks. Synthetic data.

Part of Emmanuel Odubote's finance portfolio.

## Run

```bash
uv run python build.py --recalc   # writes output/Off_Plan_FY2022.xlsx and a LibreOffice-recalculated copy
uv run pytest                      # scores the workbook against the answer key and runs release tests 1 to 3
```

LibreOffice (headless) is used to recalculate the workbook for the tests.
