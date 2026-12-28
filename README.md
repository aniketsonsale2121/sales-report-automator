# Sales Report Automator

A Python tool that turns messy sales data into a clean Excel report.

## What it does
- Removes blank and duplicate rows
- Standardizes product names (Notebook / notebook / NOTEBOOK)
- Converts mixed date formats into a single format
- Builds product-wise and date-wise sales summaries
- Generates an Excel report with 3 sheets: Product-wise, Date-wise, Clean Data
- Adds a bar chart of product-wise sales

## How to run
1. pip install -r requirements.txt
2. Place your sales file at data/sample_sales.csv
   (columns: date, product, quantity, price, amount, customer)
3. python sales_report.py
4. The report is saved as sales_report.xlsx

## Tech Stack
Python, pandas, openpyxl

Built by Aniket Sonsale