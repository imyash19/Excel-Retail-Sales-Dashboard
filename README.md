# Retail Sales Performance Dashboard (Excel)

An end-to-end Excel reporting workbook built entirely with **live formulas**
(no hardcoded numbers) over 1,800 rows of retail transaction data.

## Files

- `data/sales_data.csv` — raw transaction-level data (Region, Category,
  Product, Sales Rep, Revenue, Cost, Profit, dates across 2024–2025)
- `Retail_Sales_Dashboard.xlsx` — the workbook: **Raw Data** sheet (as an
  Excel Table) + **Summary** sheet with KPI cards, a Region × Category
  revenue matrix, a monthly trend table, a sales-rep leaderboard, and three
  native charts (bar, line, pie)
- `gen_data.py`, `build_excel.py` — scripts that generated the data and
  workbook, included so the process is fully reproducible

## What it demonstrates

- `SUMIFS`, `SUMPRODUCT`, `COUNTA` formulas driving every summary number
  (change the raw data and the whole dashboard recalculates)
- KPI cards: Total Revenue, Total Profit, Total Orders, Avg Order Value
- Cross-tab (Region × Category) built with formulas rather than a manual
  PivotTable, so the logic is transparent and auditable
- Native Excel charts wired directly to the summary ranges

## To extend

Open in Excel and add a PivotTable/Slicer view over the `SalesData` table for
an interactive alternative to the formula-based summary — useful if you want
to show both approaches in an interview.
