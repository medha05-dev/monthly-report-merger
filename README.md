# Demo 2 — Monthly Files → One Annual Excel Report

**Problem:** You receive one sales CSV per month and have to merge them by hand every time you want a year view — and spot problems like a month where revenue collapsed.

**Solution:** Point the script at a folder. It merges every CSV/Excel file into one cleaned dataset, builds a **Monthly Summary** with a revenue chart, and an **Insights** sheet that automatically flags any month whose revenue moved more than ±25% vs the previous month.

![Demo 2: terminal run, Monthly Summary with chart, and Insights with the April anomaly flagged](demo.gif)

**Code:** https://github.com/medha05-dev/monthly-report-merger · **Contact:** medha.dev05@gmail.com

## ▶ Run it

```bash
git clone https://github.com/medha05-dev/monthly-report-merger.git
cd monthly-report-merger
pip install -r requirements.txt
python merge_reports.py sample_data/monthly
```

Output: `output/Annual_Report.xlsx` with 4 sheets — **All Data**, **Monthly Summary** (with chart), **Insights**, **Rejected**.

## Before → After (verified on the sample data)

6 monthly files merged · 64 rows read · 0 duplicates · 0 rejected · **Total revenue 71,600.00**

| Month | Orders | Units sold | Revenue |
|---|---:|---:|---:|
| 2026-01 | 12 | 37 | 13,600 |
| 2026-02 | 11 | 35 | 12,200 |
| 2026-03 | 13 | 44 | 16,600 |
| 2026-04 | 5 | 9 | **2,400 ⚠ flagged** |
| 2026-05 | 11 | 33 | 11,700 |
| 2026-06 | 12 | 39 | 15,100 |

The sample data intentionally includes a sharp April drop so the flagging is visible: **April revenue fell 86% vs March** (16,600 → 2,400) and is highlighted red on the Insights sheet with the note *"Revenue dropped 86% vs previous month — worth investigating."*

## What it handles

- Merges **all** `.csv` / `.xlsx` files in a folder (in filename order)
- Same cleaning as Demo 1: duplicates removed, currency symbols stripped, mixed date formats parsed, product names normalized, blanks filled visibly
- Bad rows go to a **Rejected** sheet with a reason — never silently dropped
- Monthly totals (orders / units / revenue) + native Excel bar chart of revenue by month
- **Anomaly flagging:** any month moving more than ±25% vs the previous month is flagged on the Insights sheet; drops are highlighted
- Friendly errors for a missing folder or files with missing columns

## Files

```
merge_reports.py                 ← the script (pandas + openpyxl)
requirements.txt
sample_data/monthly/*.csv        ← 6 sample monthly files (2026-01 … 2026-06)
output/Annual_Report.xlsx        ← generated example output
demo.gif                         ← animated preview (terminal → Monthly Summary → Insights)
preview-terminal.png / preview-monthly.png / preview-insights.png  ← static frames
```

> The preview frames are rendered by `../make_demo_gifs.py` from the real
> `output/Annual_Report.xlsx` (no hand-typed numbers). Regenerate any time with
> `python ../make_demo_gifs.py` after re-running the demo.

## Edge cases tested

- [x] 6 files merged into 64 clean rows, sorted by date
- [x] April drop (−86%) detected, flagged, and highlighted in the workbook
- [x] Currency symbol (`₹250`) and mixed date formats parsed correctly
- [x] Nonexistent folder → clear error, exit code 1
