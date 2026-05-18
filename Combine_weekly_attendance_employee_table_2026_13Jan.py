# This script was written by Florian Demir (Sustainability Data Analyst)
# Purpose: Combine weekly attendance results from all site sheets into a single Excel file for Power BI

import pandas as pd

# File path to the updated Employee Table (with dropdowns)
file_path = r"C:\Users\FlorianDemir\Desktop\Desktop_October\Health and Safety Dashboard\Employee_table_2026_with_dropdowns.xlsx"

# Output path
output_path = r"C:\Users\FlorianDemir\Desktop\Desktop_October\Health and Safety Dashboard\Weekly_Attendance.xlsx"

# Get all sheet names
sheet_names = pd.ExcelFile(file_path).sheet_names

# Sheets to exclude (non-site sheets)
exclude_sheets = {"Full Employee Table", "Title & Points", "Example"}

# Container to hold data
all_data = []

# Process each site sheet
for sheet in sheet_names:
    if sheet in exclude_sheets:
        continue

    df = pd.read_excel(file_path, sheet_name=sheet)

    # Only include rows where "week no" is filled in
    df = df[df["week no"].notna()]

    # Optional: Add a column to show where the row came from
    df["source_sheet"] = sheet

    all_data.append(df)

# Combine all into one DataFrame
combined_df = pd.concat(all_data, ignore_index=True)

# Save the result
combined_df.to_excel(output_path, index=False)

print("✓ Weekly attendance data successfully created for Power BI")
print(f"Rows exported: {len(combined_df)}")
