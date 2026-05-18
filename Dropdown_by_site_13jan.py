# This script was written by Florian Demir (Sustainability Data Analyst)
# Purpose: Create dropdowns in each site sheet where "person" column shows site-specific employee names

import pandas as pd
from openpyxl import load_workbook
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import quote_sheetname

# === File paths ===
input_path = r"C:\Users\FlorianDemir\Desktop\Desktop_October\HSE Global Dashboard 2026\New_employee_tables\Employee_table_2026_with_dropdowns.xlsx"
output_path = r"C:\Users\FlorianDemir\Desktop\Desktop_October\HSE Global Dashboard 2026\New_employee_tables\Employee_table_2026_with_dropdowns_persons.xlsx"

# === Load workbook ===
wb = load_workbook(input_path)
ws_emp = wb["Full Employee Table"]

# === Read employee data with pandas for easier filtering ===
df_emp = pd.read_excel(input_path, sheet_name="Full Employee Table")

# === Track created named ranges to avoid duplicates ===
created_ranges = set()

# === Sheets to skip ===
excluded_sheets = {"Full Employee Table", "Example", "Title & Points"}

# === Loop through all sheets ===
for sheet_name in wb.sheetnames:
    if sheet_name in excluded_sheets:
        continue

    ws_site = wb[sheet_name]

    # --- Get site-specific employees from Full Employee Table ---
    site_emps = df_emp[df_emp["Site"] == sheet_name]["Name"].dropna().tolist()

    if not site_emps:
        print(f"⚠️ No employees found for site: {sheet_name}")
        continue

    # --- Write site-specific names into a hidden sheet for named ranges ---
    if "_EmployeeDropdowns" not in wb.sheetnames:
        ws_hidden = wb.create_sheet("_EmployeeDropdowns")
    else:
        ws_hidden = wb["_EmployeeDropdowns"]

    # Write names in a column (e.g., A1:A10 for Kvandal)
    start_row = 1
    col_letter = "A"
    col_idx = len(created_ranges) + 1
    col_letter = chr(64 + col_idx)  # A, B, C...

    for i, name in enumerate(site_emps, start=start_row):
        ws_hidden[f"{col_letter}{i}"] = name

    # Define named range (e.g., Kvandal_Names)
    named_range = f"{sheet_name}_Names"
    data_range = f"{quote_sheetname(ws_hidden.title)}!${col_letter}${start_row}:${col_letter}${start_row + len(site_emps) - 1}"
    

    if named_range not in created_ranges:
        wb.create_named_range(named_range, ws_hidden, data_range)
        created_ranges.add(named_range)

    # --- Create data validation in "person" column (C2:C101) ---
    dv = DataValidation(type="list", formula1=f"={named_range}", allow_blank=True)
    dv.error = "Please select a valid person for this site"
    dv.errorTitle = "Invalid Person"

    # Apply to column C (assumes person is in column C)
    ws_site.add_data_validation(dv)
    dv.add("C2:C101")

    print(f" Dropdown for site '{sheet_name}' applied using range '{named_range}'")

# Optional: hide helper sheet
ws_hidden.sheet_state = "hidden"

# === Save updated workbook ===
wb.save(output_path)
print(" Employee name dropdowns added successfully to all site sheets.")
