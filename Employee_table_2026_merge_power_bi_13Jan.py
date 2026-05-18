import pandas as pd

# File folder
file_path = r"C:\Users\FlorianDemir\Desktop\Desktop_October\Health and Safety Dashboard\Employee_table_2026.xlsx"

# list of sheets (Visible ones)
sheet_names = pd.ExcelFile(file_path).sheet_names

# We are not gonna use these sheets
exclude = ["Full Employee Table", "Title & Points", "Example"]

all_data = []

for sheet in sheet_names:
    if sheet in exclude:
        continue

    df = pd.read_excel(file_path, sheet_name=sheet)

    # Only return the rows that are full (if weekly data is available).
    df = df[df["week no"].notna()]

    df["source_sheet"] = sheet  # Optional, which page did it come from?

    all_data.append(df)

# Merge everything
weekly_attendance = pd.concat(all_data, ignore_index=True)

# Save 
output_path = r"C:\Users\FlorianDemir\Desktop\Desktop_October\Health and Safety Dashboard\Weekly_Attendance.xlsx"
weekly_attendance.to_excel(output_path, index=False)

print("✓ Weekly attendance data created for Power BI")