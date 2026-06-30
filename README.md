# Data Cleaning & Reporting Automation — Project Report

## 1. Objective
Automate the process of cleaning messy raw data and generating a report with
visual summaries, using Python, Excel, and Power BI.

## 2. Files in this Project
| File | Purpose |
|---|---|
| `raw_sales_data.csv` | Original messy dataset (missing values, duplicates, inconsistent text/date formats) |
| `clean_and_report.py` | Python automation script (pandas + openpyxl) |
| `cleaned_sales_data.csv` | Final cleaned dataset |
| `auto_generated_report.xlsx` | Auto-built Excel report with summary tables + charts |

## 3. Data Issues Found in Raw Data
- **Missing values** in `Quantity`, `Price`, and `CustomerName` columns
- **Duplicate records** (same order entered more than once)
- **Inconsistent text casing** — e.g. `pune` / `Pune` / `PUNE`, `electronics` / `Electronics`
- **Inconsistent date formats** — e.g. `2024-01-11` vs `2024/01/11`
- **Inconsistent status labels**

## 4. Cleaning Logic (Python / pandas)
1. Standardized text fields (`.str.strip().str.title()`) so city/category names match exactly.
2. Converted `OrderDate` to a single uniform date format using `pd.to_datetime(errors="coerce")`.
3. Filled missing `Quantity` with the median quantity, and missing `Price` with the median
   price for that specific product (so the fill value stays realistic).
4. Filled missing customer names with `"Unknown Customer"` instead of dropping the row.
5. Removed exact duplicate orders using `drop_duplicates()`.
6. Added a calculated `TotalAmount` column (`Quantity * Price`).

## 5. Reporting Automation (Python → Excel)
The script automatically builds `auto_generated_report.xlsx` with:
- **Summary sheet**: row counts, duplicates removed, total revenue (as a live Excel formula,
  not a hardcoded number, so it updates if the Cleaned sheet changes)
- **Pie chart**: Revenue by Category
- **Bar chart**: Revenue by City
- **Order Status sheet**: bar chart of order counts by status
- **Cleaned sheet**: full cleaned dataset

This means every time `raw_sales_data.csv` is replaced with a new export, re-running
`python clean_and_report.py` regenerates the entire cleaned file and report with zero
manual work — that's the "automation" part of the assignment.

## 6. How to Run It Yourself
```bash
pip install pandas openpyxl
python clean_and_report.py
```

## 7. Extending to Power BI (for the "Power BI" part of the brief)
Power BI is best used on top of the already-cleaned data, since Power Query inside Power BI
mirrors what we did in pandas. Steps to build the dashboard:
1. Open Power BI Desktop → **Get Data → Text/CSV** → load `cleaned_sales_data.csv`.
2. Open **Power Query Editor** (Transform Data) and confirm/repeat key cleaning steps so the
   report is reproducible natively in Power BI too:
   - Remove Duplicates (right-click column → Remove Duplicates)
   - Replace Errors / Fill Down for any blanks
   - Change Data Types (Date, Whole Number, Decimal Number)
3. Click **Close & Apply**.
4. Build visuals on the report canvas:
   - Card visual → `SUM(TotalAmount)` for Total Revenue
   - Pie chart → `Category` vs `TotalAmount`
   - Bar chart → `City` vs `TotalAmount`
   - Stacked column → `Status` vs `Count of OrderID`
5. Add a **slicer** on `OrderDate` and `Status` so the dashboard is interactive.
6. Save as `.pbix` and use **Publish** if you need to share it online (needs a Power BI account).

## 8. Outcome
This project demonstrates the full data-preprocessing-to-reporting pipeline:
**raw, messy data → automated cleaning script → clean dataset → auto-generated visual report**,
with an equivalent manual workflow shown in Power BI for the BI-tool requirement.
