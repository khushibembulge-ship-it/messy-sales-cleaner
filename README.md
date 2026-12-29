# Week 1: Clean a Messy Sales Sheet

**Live Report:** https://khushibembulge-ship-it.github.io/messy-sales-cleaner/

## Client Story
A distributor sent a messy sales sheet (`raw_sales_messy.csv`) containing typos, inconsistent casing, mixed date formats, blank values, and duplicate orders. This project cleans the data automatically and outputs a ready-to-use Excel workbook plus a live HTML summary report.

## Deliverables
- **`raw_sales_messy.csv`** – Original dirty distributor data (14 rows).
- **`build_clean_sheet.py`** – Reproducible Python script using `pandas` and `openpyxl`.
- **`cleaned_sales_sheet.xlsx`** – Final Excel workbook with 4 sheets:
  1. `Cleaned_Sales` – Clean dataset with live `VLOOKUP`, `TEXT`, and `Total_Sales` formulas.
  2. `Product_Master` – Lookup table mapping products to categories.
  3. `Monthly_Summary` – Monthly orders, units, and revenue (`COUNTIF` & `SUMIF`).
  4. `Fixes_Log` – Complete row-by-row audit trail of every fix applied.
- **`index.html`** – Live GitHub Pages report summarizing monthly sales, fixes, and validation rules.
- **`requirements.txt`** – Python
