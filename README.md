# Automated Business Report Generator

A Python script that reads raw business data from an Excel file, cleans it, runs a full sales and profit analysis, and generates a formatted multi-sheet Excel report.

## Features
- Data cleaning: removes empty rows and duplicate records
- Data validation: missing value check, duplicate check, final record count
- KPI summary: total sales, total profit and total cost, plus average sales and profit
- Sales and profit analysis by category, region, product, order status and month
- Professionally formatted Excel output: colored headers, borders, auto-fitted columns, frozen header row, number formatting (#,##0) and date formatting (dd-mm-yyyy)

## Input
`input/business_data.xlsx` with columns: Order_ID, Date, Customer, Region, Category, Product, Quantity, Sales, Cost, Profit, Status

## Output
`output/business_report.xlsx` with 12 sheets:
- Cleaned Data
- KPI Summary
- Category Sales, Category Profit
- Region Sales, Region Profit
- Product Sales, Product Profit
- Status Sales, Status Profit
- Monthly Sales, Monthly Profit

## Technologies
Python, pandas, openpyxl

## How to Run
```bash
pip install -r requirements.txt
python business_report.py
```

## Project Structure
```
├── input/business_data.xlsx
├── output/business_report.xlsx
├── business_report.py
├── requirements.txt
└── README.md
```

## Possible Improvements
- Exclude cancelled orders from sales and profit totals
- Add charts to the Excel report
- Accept the input file path as a command-line argument

## Business Value
Turns a raw business data file into a clean, analysis-ready report in seconds, replacing hours of manual Excel work.