# Excel Report Automation

![tests](https://github.com/gujarevaibhav1992-dev/excel-report-automation/actions/workflows/tests.yml/badge.svg)
![python](https://img.shields.io/badge/python-3.10%2B-blue)
![license](https://img.shields.io/badge/license-MIT-green)

This tool turns a folder of messy sales exports into one Excel report you can send to a client, with summaries and native Excel charts, in a single command.

> **Business use case:** every branch, marketplace or POS exports data in its own format, and someone spends hours each week copying and pasting it into one report. This script does that job in seconds and produces the same result every time.

![Revenue by region](docs/region-chart.png)
![Revenue by month](docs/monthly-chart.png)

## What it does
1. **It merges** every `.csv` and `.xlsx` file in a folder.
2. **It maps different column names** onto one schema. For example, `Order Date` / `date` / `Invoice Date` all become `date`, and `Qty` / `Units` become `quantity`.
3. **It cleans the data:**
   - trims and title-cases text
   - removes currency symbols, so `₹55,000` becomes `55000`
   - drops rows with bad dates, missing values or negative quantities
   - removes duplicate rows
4. **It writes a formatted workbook** with these sheets:
   - **Summary:** KPIs such as total revenue, orders, units, average order value, the date range, and how many bad rows were removed
   - **By Region / By Product:** tables with bar charts
   - **By Month:** a table with a revenue trend line
   - **Clean Data:** the full cleaned dataset with filters and frozen headers

   The headers are styled, numbers are formatted, column widths fit the content, and every sheet is set up to print one page wide.

## Quick start
```bash
git clone https://github.com/gujarevaibhav1992-dev/excel-report-automation.git
cd excel-report-automation
pip install -r requirements.txt
python make_sample_data.py                 # creates deliberately messy demo files
python report.py --input sample_data --output sales_report.xlsx
```
```
INFO Loaded branch_east_west.xlsx
INFO Loaded branch_north_south.csv
INFO Wrote sales_report.xlsx (237 rows, 5 removed)
```

## Adapt it for a client
- Add their column names to `COLUMN_ALIASES` in `report.py`.
- Add new summaries in `summarize()`. Each DataFrame you return becomes its own formatted sheet.
- To run it daily, schedule it with cron or Task Scheduler, or trigger it when a new file lands in a shared folder.

## Tech
Python · pandas · openpyxl (native Excel charts, no images) · pytest · GitHub Actions

---
**Spending hours on spreadsheets?** [Contact me](https://github.com/gujarevaibhav1992-dev). I automate Excel and Google Sheets reporting.
