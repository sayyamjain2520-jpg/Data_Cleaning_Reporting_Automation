"""
Data Cleaning & Reporting Automation
Reads raw_sales_data.csv -> cleans it -> writes cleaned_sales_data.csv
and auto_generated_report.xlsx (summary + charts) using pandas + openpyxl.
"""
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.utils.dataframe import dataframe_to_rows

INPUT_FILE = "raw_sales_data.csv"
CLEANED_CSV = "cleaned_sales_data.csv"
REPORT_XLSX = "auto_generated_report.xlsx"

# ---------- 1. LOAD ----------
df = pd.read_csv(INPUT_FILE)
raw_rows = len(df)

# ---------- 2. CLEAN ----------
# Standardize text case/spacing
df["CustomerName"] = df["CustomerName"].str.strip().str.title()
df["City"] = df["City"].str.strip().str.title()
df["Product"] = df["Product"].str.strip().str.title()
df["Category"] = df["Category"].str.strip().str.title()

# Fix inconsistent date formats
df["OrderDate"] = pd.to_datetime(df["OrderDate"], errors="coerce")

# Handle missing values
df["Quantity"] = pd.to_numeric(df["Quantity"], errors="coerce")
df["Price"] = pd.to_numeric(df["Price"], errors="coerce")
df["Quantity"] = df["Quantity"].fillna(df["Quantity"].median())
df["Price"] = df["Price"].fillna(df.groupby("Product")["Price"].transform("median"))
df["CustomerName"] = df["CustomerName"].fillna("Unknown Customer")

# Drop rows that are still unusable (no date or no product)
df = df.dropna(subset=["OrderDate", "Product"])

# Remove exact duplicate orders
before_dupes = len(df)
df = df.drop_duplicates(subset=["CustomerName", "Product", "OrderDate", "Quantity", "Price"])
duplicates_removed = before_dupes - len(df)

# Standardize status text
df["Status"] = df["Status"].str.strip().str.title()

# Add calculated column
df["TotalAmount"] = df["Quantity"] * df["Price"]

cleaned_rows = len(df)
missing_filled = raw_rows - cleaned_rows + duplicates_removed  # rough tracker

df.to_csv(CLEANED_CSV, index=False)

# ---------- 3. SUMMARY TABLES ----------
by_category = df.groupby("Category")["TotalAmount"].sum().reset_index().sort_values("TotalAmount", ascending=False)
by_city = df.groupby("City")["TotalAmount"].sum().reset_index().sort_values("TotalAmount", ascending=False)
by_status = df["Status"].value_counts().reset_index()
by_status.columns = ["Status", "Count"]

# ---------- 4. BUILD EXCEL REPORT ----------
wb = Workbook()
HEADER_FILL = PatternFill("solid", start_color="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF", name="Arial")
TITLE_FONT = Font(bold=True, size=14, name="Arial", color="1F4E78")
NORMAL_FONT = Font(name="Arial")
thin = Side(style="thin", color="CCCCCC")
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)

def style_header(ws, row, ncols):
    for c in range(1, ncols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center")
        cell.border = BORDER

def write_df(ws, df_, start_row=1, start_col=1):
    for r_idx, row in enumerate(dataframe_to_rows(df_, index=False, header=True)):
        for c_idx, val in enumerate(row):
            cell = ws.cell(row=start_row + r_idx, column=start_col + c_idx, value=val)
            cell.font = NORMAL_FONT
            cell.border = BORDER
    style_header(ws, start_row, df_.shape[1])

# --- Sheet 1: Summary Dashboard ---
ws1 = wb.active
ws1.title = "Summary"
ws1["A1"] = "Data Cleaning & Sales Report"
ws1["A1"].font = TITLE_FONT
ws1["A2"] = "Auto-generated using Python (pandas + openpyxl)"
ws1["A2"].font = Font(italic=True, name="Arial", size=10)

stats = [
    ("Raw rows (before cleaning)", raw_rows),
    ("Duplicate rows removed", duplicates_removed),
    ("Final cleaned rows", cleaned_rows),
    ("Total Revenue (Rs.)", "=SUM(Cleaned!H2:H{})".format(cleaned_rows + 1)),
]
r = 4
ws1.cell(row=r, column=1, value="Metric").font = Font(bold=True, name="Arial")
ws1.cell(row=r, column=2, value="Value").font = Font(bold=True, name="Arial")
style_header(ws1, r, 2)
for i, (label, val) in enumerate(stats, start=1):
    ws1.cell(row=r + i, column=1, value=label).font = NORMAL_FONT
    ws1.cell(row=r + i, column=2, value=val).font = NORMAL_FONT

ws1.column_dimensions["A"].width = 32
ws1.column_dimensions["B"].width = 20

# Category summary table for chart
cat_start = 10
ws1.cell(row=cat_start, column=1, value="Revenue by Category").font = Font(bold=True, name="Arial")
write_df(ws1, by_category, start_row=cat_start + 1, start_col=1)

# Pie chart - revenue by category
pie = PieChart()
pie.title = "Revenue by Category"
data = Reference(ws1, min_col=2, min_row=cat_start + 1, max_row=cat_start + 1 + len(by_category))
cats = Reference(ws1, min_col=1, min_row=cat_start + 2, max_row=cat_start + 1 + len(by_category))
pie.add_data(data, titles_from_data=True)
pie.set_categories(cats)
ws1.add_chart(pie, "D10")

# City summary table for chart
city_start = cat_start + len(by_category) + 4
ws1.cell(row=city_start, column=1, value="Revenue by City").font = Font(bold=True, name="Arial")
write_df(ws1, by_city, start_row=city_start + 1, start_col=1)

bar = BarChart()
bar.title = "Revenue by City"
bar.y_axis.title = "Revenue (Rs.)"
data2 = Reference(ws1, min_col=2, min_row=city_start + 1, max_row=city_start + 1 + len(by_city))
cats2 = Reference(ws1, min_col=1, min_row=city_start + 2, max_row=city_start + 1 + len(by_city))
bar.add_data(data2, titles_from_data=True)
bar.set_categories(cats2)
ws1.add_chart(bar, "D26")

# --- Sheet 2: Status breakdown ---
ws_status = wb.create_sheet("Order Status")
write_df(ws_status, by_status, start_row=1, start_col=1)
ws_status.column_dimensions["A"].width = 18
ws_status.column_dimensions["B"].width = 12

bar2 = BarChart()
bar2.title = "Orders by Status"
data3 = Reference(ws_status, min_col=2, min_row=1, max_row=1 + len(by_status))
cats3 = Reference(ws_status, min_col=1, min_row=2, max_row=1 + len(by_status))
bar2.add_data(data3, titles_from_data=True)
bar2.set_categories(cats3)
ws_status.add_chart(bar2, "D2")

# --- Sheet 3: Cleaned Data (full table, used by formulas above) ---
ws2 = wb.create_sheet("Cleaned")
df_export = df.copy()
df_export["OrderDate"] = df_export["OrderDate"].dt.strftime("%Y-%m-%d")
write_df(ws2, df_export, start_row=1, start_col=1)
for col_cells in ws2.columns:
    length = max(len(str(c.value)) if c.value is not None else 0 for c in col_cells)
    ws2.column_dimensions[col_cells[0].column_letter].width = min(max(length + 2, 10), 30)

wb.save(REPORT_XLSX)

print(f"Raw rows: {raw_rows}")
print(f"Duplicates removed: {duplicates_removed}")
print(f"Cleaned rows: {cleaned_rows}")
print(f"Saved: {CLEANED_CSV}, {REPORT_XLSX}")
