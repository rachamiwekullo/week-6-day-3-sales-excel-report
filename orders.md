# Sales Orders Excel Report

A Python reporting script that reads a multi-sheet sales orders workbook and produces a formatted Excel report. It summarizes regional performance, order statuses, product sales, and monthly completed revenue, with charts to make results easier to review.

## Features

- **Multi-sheet input:** Reads the `All Orders` worksheet and individual county worksheets.
- **Regional summary:** Compares order counts, completed orders, gross sales, completed revenue, and average order value by county.
- **Order status summary:** Counts orders by status and shows their revenue value.
- **Product performance:** Summarizes completed units, order counts, revenue, and average order value by product.
- **Monthly trend:** Summarizes completed order counts and revenue by month.
- **Formatted Excel tables:** Adds styled headers, alternating row fills, borders, totals, number formats, and adjusted column widths.
- **Five charts:** Includes regional revenue, regional order volume, status distribution, product revenue, and monthly revenue trend charts.
- **Locked-file fallback:** If the default report is open in another application, saves a timestamped copy instead.

## Project Structure

- `orders.py` — Loads the source workbook, calculates summaries, and creates the formatted Excel report.
- `orders_by_county 2.xlsx` — Source workbook containing the `All Orders` worksheet and one worksheet per county.
- `output/openpyxl_report.xlsx` — Generated Excel report.
- `output/openpyxl_report_YYYYMMDD_HHMMSS.xlsx` — Alternate report name used when the default output file is locked.

## Expected Excel Workbook

The script expects `orders_by_county 2.xlsx` beside `orders.py`. It requires an `All Orders` sheet with these columns:

| Column Name | Type | Description | Example |
| --- | --- | --- | --- |
| `Order ID` | Number | Unique order identifier | `1000` |
| `Date` | Date | Order date | `2026-05-01` |
| `County` | Text | Sales county | `Nairobi` |
| `Customer ID` | Text | Customer identifier | `C004` |
| `Product` | Text | Product category | `Phones` |
| `Quantity` | Number | Units ordered | `3` |
| `Unit price (KES)` | Number | Price per unit in KES | `15000` |
| `Discount` | Number | Discount fraction | `0.15` |
| `Status` | Text | Order status | `completed` |
| `Gross (KES)` | Number | Quantity multiplied by unit price | `45000` |
| `Revenue (KES)` | Number | Revenue after discount | `38250` |

Expected status values are `completed`, `refunded`, and `cancelled`. The workbook also contains county-specific tabs; the script reads those tabs with their table headers on row 5 and prints their order-row counts.

## Report Calculations

| Summary | Calculation | Data Included |
| --- | --- | --- |
| Regional summary | Total orders, completed orders, gross revenue, completed revenue, and average revenue per order by county | All orders; completed revenue is based on completed orders |
| Order status summary | Order count and sum of the workbook's `Revenue (KES)` field by status | All orders |
| Product performance | Units sold, completed order count, completed revenue, and average order value by product | Completed orders only |
| Monthly trend | Completed order count and completed revenue grouped by month | Completed orders only |

## Cleaning and Validation Decisions

| Step | Input condition | Decision | Why |
| --- | --- | --- | --- |
| 1 | Workbook location | Resolve the workbook path relative to `orders.py` | The script works regardless of the terminal's current directory |
| 2 | County worksheet headers | Read county sheets using the fifth row as the header | The county tabs include title rows above their tables |
| 3 | Dates | Parse the `Date` column and derive a `Month` value | Enables monthly revenue summaries |
| 4 | Completed sales | Filter to `Status = completed` for product and monthly revenue analyses | These summaries are intended to represent realized sales |
| 5 | Report formatting | Add table totals, number formatting, and readable widths | Makes the generated workbook easier to interpret |
| 6 | Output workbook is open | Save a timestamped copy when the standard report cannot be overwritten | Excel may lock an open workbook |

## Result

For the supplied workbook:

- **All Orders records:** 2,096
- **Coverage:** May–October 2026
- **Order statuses:** completed, refunded, and cancelled
- **County worksheets:** Nairobi, Mombasa, Kiambu, Kisumu, and Nakuru
- **Report worksheets:** Executive Dashboard; Products & Monthly Trends
- **Charts:** 5

## Installation

### Prerequisites

- Python 3
- Pandas
- OpenPyXL

Install the required packages:

```powershell
python -m pip install pandas openpyxl
```

## Usage

Open a terminal in the Day 3 project directory and run:

```powershell
python orders.py
```

The script reads `orders_by_county 2.xlsx` from the same directory and writes the report to the `output` folder. Close the report in Excel to allow the script to overwrite `openpyxl_report.xlsx`; if it remains locked, the script writes a timestamped alternative.

## Workbook Overview

```text
orders_by_county 2.xlsx
          |
          v
Read All Orders + County Tabs
          |
          v
Regional + Status + Product + Monthly Summaries
          |
          v
Executive Dashboard
Regional tables + 3 charts
          |
          v
Products & Monthly Trends
Product/month tables + 2 charts
          |
          v
Formatted Excel Report in output/
```
