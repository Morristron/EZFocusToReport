import pandas as pd
import openpyxl
import os

# === Config ===
pivot_file = r"C:\Users\morris\Desktop\JoleneProject\Brand_Pivots_Test.xlsx"
sharepoint_file = r"C:\Users\morris\OneDrive - NorthAm Beverages\TestAutomation.xlsx"
month = "July"  # Change or make dynamic later
MAX_ROWS = 9  # Expected number of brands per rep

# Cell mappings for each rep
rep_mappings = {
    "Sophia":   {"title": "A3", "LY_col": "B", "TY_col": "C", "start_row": 5},
    "Chad":     {"title": "G3", "LY_col": "H", "TY_col": "I", "start_row": 5},
    "Kendra":   {"title": "M3", "LY_col": "N", "TY_col": "O", "start_row": 5},
    "Jen":      {"title": "A16", "LY_col": "B", "TY_col": "C", "start_row": 18},
    "Kurtis":   {"title": "G16", "LY_col": "H", "TY_col": "I", "start_row": 18},
    "Ashley":   {"title": "M16", "LY_col": "N", "TY_col": "O", "start_row": 18},
    "Kate":     {"title": "A29", "LY_col": "B", "TY_col": "C", "start_row": 31},
    "Carla":    {"title": "G29", "LY_col": "H", "TY_col": "I", "start_row": 31},
    "Terrance": {"title": "M29", "LY_col": "N", "TY_col": "O", "start_row": 31},
}

# === Load SharePoint workbook ===
wb = openpyxl.load_workbook(sharepoint_file)

# Create month sheet if missing
if month not in wb.sheetnames:
    ws_month = wb.copy_worksheet(wb["template"])
    ws_month.title = month
    print(f"✅ Created sheet '{month}' from template")
else:
    ws_month = wb[month]

# === Load pivot data ===
if not os.path.exists(pivot_file):
    raise FileNotFoundError(f"Pivot file not found: {pivot_file}")

xl = pd.ExcelFile(pivot_file)

for rep, mapping in rep_mappings.items():
    if rep not in xl.sheet_names:
        print(f"⚠️ No pivot sheet for {rep}, skipping.")
        continue

    print(f"🔄 Writing pivot data for {rep}...")
    df = xl.parse(rep)

    # Validate columns
    if not {"Brand", "LY", "TY"}.issubset(df.columns):
        print(f"  ❌ Missing Brand/LY/TY columns for {rep}, skipping.")
        continue

    # Check for overflow
    if len(df) > MAX_ROWS:
        extra_rows = len(df) - MAX_ROWS
        print(f"  ⚠️ {rep} has {extra_rows} extra rows. Discarding beyond {MAX_ROWS}.")

    # Use only the first MAX_ROWS
    df_top = df.head(MAX_ROWS)

    # Write LY and TY values
    for i, (_, row) in enumerate(df_top.iterrows()):
        target_row = mapping["start_row"] + i
        ws_month[f"{mapping['LY_col']}{target_row}"] = row["LY"]
        ws_month[f"{mapping['TY_col']}{target_row}"] = row["TY"]

    # Update title cell with rep name
    ws_month[mapping["title"]] = rep

# Save updates
wb.save(sharepoint_file)
print(f"🏁 SharePoint workbook updated with all rep summary tables in sheet '{month}'.")
