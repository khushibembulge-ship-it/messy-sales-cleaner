# Week 1: Clean a Messy Sales Sheet

## Client Story
A distributor sent a messy sales sheet (`raw_sales_messy.csv`) containing typos, inconsistent casing, mixed date formats, blank values, and duplicate orders.

## Deliverables
- **`raw_sales_messy.csv`** – Original dirty distributor data (14 rows).
- **`build_clean_sheet.py`** – Reproducible Python script using `pandas` and `openpyxl`.
- **`cleaned_sales_sheet.xlsx`** – Final Excel workbook with 4 sheets:
  1. `Cleaned_Sales` – Clean dataset with live `VLOOKUP`, `TEXT`, and `Total_Sales` formulas.
  2. `Product_Master` – Lookup table mapping products to categories.
  3. `Monthly_Summary` – Monthly orders, units, and revenue (`COUNTIF` & `SUMIF`).
  4. `Fixes_Log` – Complete row-by-row audit trail of every fix applied.

## Key Fixes Made
- Removed **2 duplicate rows** (`ORD-103`, `ORD-110`).
- Fixed **product typo** (`Mechanical Keybord` → `Mechanical Keyboard`) and standardized casing/spaces.
- Standardized **date formats** (`2026/01/12`, `02-14-2026` → `YYYY-MM-DD`).
- Handled **blank cells**: filled missing `Quantity` on `ORD-105` with `1` (flagged for distributor confirmation) and missing `City` on `ORD-108` with `Unknown`.

## Formulas Used
- **Category Lookup:** `=IFERROR(VLOOKUP(D2,Product_Master!$A$2:$B$7,2,FALSE),"Unmapped")`
- **Month Extraction:** `=TEXT(B2,"yyyy-mm")`
- **Total Sales:** `=F2*G2`
- **Monthly Revenue:** `=SUMIF(Cleaned_Sales!$C$2:$C$100,A2,Cleaned_Sales!$H$2:$H$100)`

## Stretch: Data Validation Added
Applied directly to `Cleaned_Sales` (`rows 2–100`) to prevent future errors:
- **Product_Name:** Dropdown strictly linked to `Product_Master!$A$2:$A$7`.
- **City:** Dropdown list (`Bengaluru, Mysuru, Hubballi, Bidar, Unknown`).
- **Quantity:** Whole number rule (`>= 1`, blanks disallowed).
- **Live Report:** https://khushibembulge-ship-it.github.io/messy-sales-cleaner/
