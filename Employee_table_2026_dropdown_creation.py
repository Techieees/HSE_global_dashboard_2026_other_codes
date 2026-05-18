# This script was written by Florian Demir (Sustainability Data Analyst)
# Purpose: Add dropdown lists for "week no" column to all site sheets in the Employee Table

import pandas as pd
from openpyxl import load_workbook
from openpyxl.worksheet.datavalidation import DataValidation

#  File paths
input_path = r"C:\Users\FlorianDemir\Desktop\Desktop_October\HSE Global Dashboard 2026\Employee_table_2026.xlsx"
output_path = r"C:\Users\FlorianDemir\Desktop\Desktop_October\HSE Global Dashboard 2026\New_employee_tables\Employee_table_2026_with_dropdowns.xlsx"

# Load the Excel workbook
wb = load_workbook(filename=input_path)

#  Sheets to exclude from dropdown insertion
excluded_sheets = {"Full Employee Table", "Example", "Title & Points"}

#  Valid week number values (1-2026 to 52-2026)
week_values = [f"{i}-2026" for i in range(1, 53)]
week_list_str = ",".join(f'"{val}"' for val in week_values)

# Iterate through all sheets and apply dropdowns to column A (week no)
for sheet_name in wb.sheetnames:
    if sheet_name in excluded_sheets:
        continue

    ws = wb[sheet_name]

    # Create data validation (dropdown)
    dv = DataValidation(type="list", formula1=f"{{{week_list_str}}}", allow_blank=True)
    dv.error = "Please select a valid week number (e.g., 3-2026)"
    dv.errorTitle = "Invalid Entry"

    # Apply validation to A2:A101 (week no column)
    ws.add_data_validation(dv)
    dv.add("A2:A101")

# Save the updated workbook
wb.save(output_path)
print("✓ Dropdowns successfully added to all applicable sheets.")
