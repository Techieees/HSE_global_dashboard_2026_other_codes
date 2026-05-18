import pandas as pd
from openpyxl import load_workbook
from datetime import datetime
import seaborn as sb
from openpyxl.utils import quote_sheetname
import sys
import argparse
from openpyxl.worksheet.datavalidation import DataValidation

# Folders

folder_input = r"C:\Users\FlorianDemir\Desktop\Desktop_October\HSE Global Dashboard 2026\New_employee_tables\Employee_table_2026_with_dropdowns.xlsx"
folder_output= r"C:\Users\FlorianDemir\Desktop\Desktop_October\HSE Global Dashboard 2026\New_employee_tables\Employee_table_2026_with_dropdowns_HSE_leads.xlsx"

# Load workbook template

wb= load_workbook(folder_input)
ws_emp= wb["Full Employee Table"]

# Find the correct workbook

df_emp = pd.read_excel(folder_input, sheet_name="Full Employee Table")

created_ranges = set()

excluded_sheets = {"Full Employee Table", "Example", "Title & Points"}


for sheet_name in wb.sheetnames:
    if sheet_name in excluded_sheets: 
        continue

    ws_site = wb[sheet_name]
    
    site_emps = df_emp[df_emp["Site"]== sheet_name]["Name"].dropna().tolist()
    
    if not site_emps:
        print(f" No employees found for site: {sheet_name}")
        continue
    
    if "_EmployeeDropdowns" not in wb.sheetnames:
        ws_hidden = wb.create_sheet("_EmployeeDropdowns")
    else:
        ws_hidden = wb["_EmployeeDropdowns"]

    start_row = 1
    col_letter = "A"
    col_idx = len(created_ranges) + 1
    col_letter = chr(64 +col_idx) 
    
    for i, name in enumerate(site_emps, start=start_row):
        ws_hidden[f"{col_letter}{i}"] = name
        
    named_range = f"{sheet_name}_Names"
    data_range = f"{quote_sheetname(ws_hidden.title)}!${col_letter}${start_row + len(site_emps) - 1}"
    
    if named_range not in created_ranges:
        wb.create_named_range(named_range, ws_hidden, data_range)
        created_ranges.add(named_range)

    dv = DataValidation(type="list", formula1=f"{named_range}", allow_blank=True)
    dv.error = "Please select a valid person for this site"
    dv.errorTitle ="Invalid Person"
    
    ws_site.add_data_validation(dv)
    dv.add("C2:C101")
    
    print(f"Dropdown for site'{sheet_name}' applied using range ' {named_range}'")
    
    ws_hidden.sheet_state = "hidden"
    
    wb.save(folder_output)
    print("Employee dropdowns has been successfully added, Ready to fly Amigo")