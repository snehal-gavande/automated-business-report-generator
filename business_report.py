import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.cell.cell import MergedCell
from datetime import datetime

#load input excel file
df = pd.read_excel("input/business_data.xlsx")

print("\nbusiness_data.xlsx :\n",df.to_string())

#basic info
print("\nBasic Information:\n",df.info())

#statistical summary
print("\nStatistical Summary:\n",df.describe())

#missing values
print("\nMissing Values:\n",df.isnull().sum())

#data cleaning & validation

#remove completely empty row
df = df.dropna(how = "all")

#remove duplicated rows 
df = df.drop_duplicates()

#check duplicated rows 
print("\nDuplicated Rows:\n",df.duplicated().sum())

#final number of records
print("\nFinal Record Count:\n",len(df))

# Total Sales , profit & cost

total_sales = df["Sales"].sum()
print("\nTotal Sales: ",total_sales)

total_profit = df["Profit"].sum()
print("\nTotal Profit: ",total_profit)

total_cost = df["Cost"].sum()
print("\nTotal Cost: ",total_cost)

# average sales & profit 

average_sales = df["Sales"].mean()
print("\nAverage Sales: ",average_sales)

average_profit = df["Profit"].mean()
print("\nAverage Profit: ",average_profit)

# Category wise sales & Profit analysis

sales_category = df.groupby("Category")["Sales"].sum()
print("\nSales by Category:\n",sales_category)

profit_category = df.groupby("Category")["Profit"].sum()
print("\nProfit by Category:\n",profit_category)

# Region Wise Sales & Profit Analysis

sales_region = df.groupby("Region")["Sales"].sum()
print("\nSales by Region:\n",sales_region)

profit_region = df.groupby("Region")["Profit"].sum()
print("\nProfit by Region:\n",profit_region)

# Status wise Profit & sales analysis

sales_status = df.groupby("Status")["Sales"].sum()
print("\nSales by Status:\n",sales_status)

profit_status = df.groupby("Status")["Profit"].sum()
print("\nProfit by Status:\n",profit_status)

#product wise sales & profit analysis

sales_product = df.groupby("Product")["Sales"].sum()
print("\nSales by Product:\n",sales_product)

profit_product = df.groupby("Product")["Profit"].sum()
print("\nProfit by Product:\n",profit_product)

#monthly sales analysis
df["Date"] = pd.to_datetime(df["Date"])

monthly_sales = df.groupby(df["Date"].dt.to_period("M"))["Sales"].sum()

print("\nMonthly Sales:\n",monthly_sales)

#monthly profit Analysis
monthly_profit = df.groupby(df["Date"].dt.to_period("M"))["Profit"].sum()

print("\nMonthly Profit:\n",monthly_profit)

#kpi summary

kpi_summary = {"Total Sales":total_sales,"Total Profit":total_profit,"Total Cost":total_cost}

print("\nKPI Summary :")

for koi, value in kpi_summary.items():
    print(koi,":",value)
    
#kpi data frame
kpi_df = pd.DataFrame(list(kpi_summary.items()),columns = ["KPI","Value"])

print("\nKPI DataFrame:")
print(kpi_df)

category_sales_df = sales_category.reset_index()
print("\nCategory Sales:\n",category_sales_df)

category_profit_df = profit_category.reset_index()
print("\nCategory Profit:\n",category_profit_df)

region_sales_df = sales_region.reset_index()
print("\nRegion Sales:\n",region_sales_df)

region_profit_df = profit_region.reset_index()
print("\nRegion Profit:\n",region_profit_df)

product_sales_df = sales_product.reset_index()
print("\nProduct Sales:\n",product_sales_df)

product_profit_df = profit_product.reset_index()
print("\nProduct Profit:\n",product_profit_df)

status_sales_df = sales_status.reset_index()
print("\nStatus Sales:\n",status_sales_df)

status_profit_df = profit_status.reset_index()
print("\nStatus Profit:\n",status_profit_df)

monthly_profit_df = monthly_profit.reset_index()
print("\nMonthly Profit:\n",monthly_profit_df)

monthly_sales_df = monthly_sales.reset_index()
print("\nMonthly Sales:\n",monthly_sales_df)

#final excel report
with pd.ExcelWriter("output/business_report.xlsx",engine = "openpyxl")as writer:
    
    df.to_excel(writer,sheet_name = "Cleaned Data", index = False)
    
    kpi_df.to_excel(writer,sheet_name = "KPI Summary",index = False)
    
    category_sales_df.to_excel(writer,sheet_name = "Category Sales", index = False)
    
    category_profit_df.to_excel(writer,sheet_name = "Category Profit",index = False)
    
    region_sales_df.to_excel(writer,sheet_name = "Region Sales", index = False)
    
    region_profit_df.to_excel(writer,sheet_name = "Region Profit", index = False)
    
    product_profit_df.to_excel(writer,sheet_name = "Product Profit", index = False)
    
    product_sales_df.to_excel(writer,sheet_name = "Product Sales", index = False)
    
    status_sales_df.to_excel(writer,sheet_name = "Status Sales", index = False)
    
    status_profit_df.to_excel(writer,sheet_name = "Status Profit", index = False)
    
    monthly_profit_df.to_excel(writer,sheet_name = "Monthly Profit", index = False)
    
    monthly_sales_df.to_excel(writer,sheet_name = "Monthly Sales", index = False)
    
print("\nBusiness Report Generated Successfully")    

# Verify the generated excel report

import os

output_file = "output/business_report.xlsx"

if os.path.exists(output_file):
    print("Report file exists.")
    
    excel_file = pd.ExcelFile(output_file)
    
    print("\nReport Sheets\n")
    print(excel_file.sheet_names)
    
else:
    print("Report File not found")

# formating setup

workbook = load_workbook(output_file)

for ws in workbook.worksheets:

    # number & date formatting
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            header = ws.cell(row=1, column=cell.column).value
            if isinstance(cell.value, datetime):
                cell.number_format = "dd-mm-yyyy"
            elif isinstance(cell.value, (int, float)) and header != "Order_ID":
                cell.number_format = "#,##0"

    # auto column width
    for col_cells in ws.columns:
        column_letter = None
        max_length = 0
        for cell in col_cells:
            if isinstance(cell, MergedCell):
                continue
            if column_letter is None:
                column_letter = cell.column_letter
            if isinstance(cell.value, datetime):
                length = 10
            elif cell.value is not None:
                length = len(str(cell.value))
            else:
                length = 0
            max_length = max(max_length, length)
        if column_letter:
            ws.column_dimensions[column_letter].width = min(max(max_length + 4, 10), 30)

header_fill = PatternFill(fill_type = "solid",fgColor ="5B9BD5")

header_font = Font(bold = True, color = "FFFFFF")

thin_border = Border(left = Side(style = "thin"), right = Side(style = "thin"), top = Side(style = "thin"), bottom = Side(style = "thin"))

for ws in workbook.worksheets:
    
    #header formating
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal = "center", vertical = "center", wrap_text = True)
        cell.border = thin_border
        
    #body formating
    for row in ws.iter_rows(min_row = 2):
        for cell in row:
            cell.alignment = Alignment(vertical = "center")
            cell.border = thin_border
            
    #freeze header
    ws.freeze_panes = "A2"
     
    #header height
    ws.row_dimensions[1].height = 35
    
    
  
#number & date formating

workbook.save(output_file)
print("Professional Formating Applied Successfully! ")

print(df.to_string())
