import pandas as pd
import openpyxl
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.styles import Font, PatternFill

# 1. Load messy data
raw = pd.read_csv("raw_sales_messy.csv")

# 2. Clean data & log fixes
fixes = []
df = raw.copy()

product_map = {
    "wireless mouse": "Wireless Mouse",
    "usb-c hub": "USB-C Hub",
    "mechanical keybord": "Mechanical Keyboard",
    "mechanical keyboard": "Mechanical Keyboard",
    "laptop stand": "Laptop Stand",
    "hdmi cable": "HDMI Cable",
    "webcam hd": "Webcam HD",
}

for idx, row in df.iterrows():
    orig_prod = str(row["Product_Name"])
    cleaned_prod = product_map.get(orig_prod.strip().lower(), orig_prod.strip().title())
    if orig_prod != cleaned_prod:
        fixes.append([row["Order_ID"], "Product_Name", orig_prod, cleaned_prod, "Fixed typo / casing / extra spaces"])
    df.at[idx, "Product_Name"] = cleaned_prod

    orig_city = row["City"]
    if pd.isna(orig_city) or str(orig_city).strip() == "":
        fixes.append([row["Order_ID"], "City", "(Blank)", "Unknown", "Filled missing city with 'Unknown'"])
        df.at[idx, "City"] = "Unknown"
    else:
        cleaned_city = str(orig_city).strip().title()
        if str(orig_city) != cleaned_city:
            fixes.append([row["Order_ID"], "City", str(orig_city), cleaned_city, "Standardized capitalization"])
        df.at[idx, "City"] = cleaned_city

    if pd.isna(row["Quantity"]):
        fixes.append([row["Order_ID"], "Quantity", "(Blank)", 1, "Assumed minimum quantity of 1 (flagged for distributor check)"])
        df.at[idx, "Quantity"] = 1

    orig_date = str(row["Date"])
    parsed_date = pd.to_datetime(orig_date, format="mixed").strftime("%Y-%m-%d")
    if orig_date != parsed_date:
        fixes.append([row["Order_ID"], "Date", orig_date, parsed_date, "Standardized date format to YYYY-MM-DD"])
    df.at[idx, "Date"] = parsed_date

# Remove exact duplicate rows
dupes = df[df.duplicated(subset=["Order_ID"], keep="first")]
for _, d in dupes.iterrows():
    fixes.append([d["Order_ID"], "Row", "Duplicate Order_ID", "Removed", "Removed duplicate record"])
df = df.drop_duplicates(subset=["Order_ID"], keep="first").reset_index(drop=True)
df["Quantity"] = df["Quantity"].astype(int)

# 3. Create Product Master & Fixes Log
product_master = pd.DataFrame({
    "Product_Name": ["Wireless Mouse", "USB-C Hub", "Mechanical Keyboard", "Laptop Stand", "HDMI Cable", "Webcam HD"],
    "Category": ["Accessories", "Connectivity", "Accessories", "Ergonomics", "Cables", "Video"]
})

fixes_df = pd.DataFrame(fixes, columns=["Order_ID", "Column", "Before", "After", "Reason"])

# 4. Write to Excel with openpyxl
wb = openpyxl.Workbook()
header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
header_font = Font(color="FFFFFF", bold=True)

# Sheet 1: Cleaned_Sales
ws_clean = wb.active
ws_clean.title = "Cleaned_Sales"
ws_clean.append(["Order_ID", "Date", "Month", "Product_Name", "Category", "Quantity", "Unit_Price", "Total_Sales", "City"])
for cell in ws_clean[1]:
    cell.fill = header_fill
    cell.font = header_font

for i, row in df.iterrows():
    r = i + 2
    ws_clean.append([
        row["Order_ID"],
        row["Date"],
        f'=TEXT(B{r},"yyyy-mm")',
        row["Product_Name"],
        f'=IFERROR(VLOOKUP(D{r},Product_Master!$A$2:$B$7,2,FALSE),"Unmapped")',
        row["Quantity"],
        row["Unit_Price"],
        f"=F{r}*G{r}",
        row["City"]
    ])

# Sheet 2: Product_Master
ws_master = wb.create_sheet("Product_Master")
ws_master.append(["Product_Name", "Category"])
for cell in ws_master[1]:
    cell.fill = header_fill
    cell.font = header_font
for _, row in product_master.iterrows():
    ws_master.append([row["Product_Name"], row["Category"]])

# Sheet 3: Monthly_Summary
ws_sum = wb.create_sheet("Monthly_Summary")
ws_sum.append(["Month", "Order_Count", "Total_Units", "Total_Sales_INR"])
for cell in ws_sum[1]:
    cell.fill = header_fill
    cell.font = header_font

for i, m in enumerate(["2026-01", "2026-02", "2026-03"]):
    r = i + 2
    ws_sum.append([
        m,
        f"=COUNTIF(Cleaned_Sales!$C$2:$C$100,A{r})",
        f"=SUMIF(Cleaned_Sales!$C$2:$C$100,A{r},Cleaned_Sales!$F$2:$F$100)",
        f"=SUMIF(Cleaned_Sales!$C$2:$C$100,A{r},Cleaned_Sales!$H$2:$H$100)"
    ])

ws_sum.append(["Grand Total", "=SUM(B2:B4)", "=SUM(C2:C4)", "=SUM(D2:D4)"])
for cell in ws_sum[5]:
    cell.font = Font(bold=True)

# Sheet 4: Fixes_Log
ws_log = wb.create_sheet("Fixes_Log")
ws_log.append(["Order_ID", "Column", "Before", "After", "Reason"])
for cell in ws_log[1]:
    cell.fill = header_fill
    cell.font = header_font
for _, row in fixes_df.iterrows():
    ws_log.append(list(row))

# Stretch: Data Validation
dv_product = DataValidation(type="list", formula1="=Product_Master!$A$2:$A$7", allow_blank=False)
dv_product.error = "Select a valid product from Product_Master."
ws_clean.add_data_validation(dv_product)
dv_product.add("D2:D100")

dv_city = DataValidation(type="list", formula1='"Bengaluru,Mysuru,Hubballi,Bidar,Unknown"', allow_blank=False)
dv_city.error = "Select a valid city from the dropdown."
ws_clean.add_data_validation(dv_city)
dv_city.add("I2:I100")

dv_qty = DataValidation(type="whole", operator="greaterThanOrEqual", formula1="1", allow_blank=False)
dv_qty.error = "Quantity must be a whole number >= 1."
ws_clean.add_data_validation(dv_qty)
dv_qty.add("F2:F100")

# Auto-fit column widths
for ws in wb.worksheets:
    for col in ws.columns:
        max_len = max(len(str(cell.value or "")) for cell in col)
        ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 42)

wb.save("cleaned_sales_sheet.xlsx")
print("Saved cleaned_sales_sheet.xlsx successfully!")