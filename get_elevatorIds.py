import pandas as pd
from openpyxl import load_workbook
import re

# Path to your Excel file
excel_path = r"C:\Users\AnkoosShek\Downloads\ENINTER Field Status Report_24_10_2025.xlsx"

# Load workbook with openpyxl to access hyperlinks
wb = load_workbook(excel_path, data_only=True)
ws = wb["PROGRESS"]

# Load dataframe to get headers and serial numbers
df = pd.read_excel(excel_path, sheet_name="PROGRESS", header=3)
df.columns = df.columns.astype(str).str.strip().str.replace("\n", " ")

# Find the columns for UNIT and Elevator Name
unit_col = df.columns.get_loc("UNIT") + 1        # +1 because openpyxl uses 1-based index
elevator_col = df.columns.get_loc("Elevator Name") + 1

# Skip header rows (first 4 rows are header info)
start_row = 5

results = []

for row_idx in range(start_row, ws.max_row + 1):
    unit_cell = ws.cell(row=row_idx, column=unit_col)
    name_cell = ws.cell(row=row_idx, column=elevator_col)
    elevator_name = name_cell.value
    unit_number = unit_cell.value

    if not elevator_name or not unit_number:
        continue

    # Extract hyperlink URL (if present)
    hyperlink = name_cell.hyperlink.target if name_cell.hyperlink else None
    elevator_id = None

    # Extract Elevator ID from the URL if possible
    if hyperlink:
        match = re.search(r"(?:elevatorId=|/elevator/)(\d+)", hyperlink)
        if match:
            elevator_id = match.group(1)
        else:
            elevator_id = "N/A"

    # Append to results
    results.append(f"{int(unit_number)} - {elevator_name} - {elevator_id or 'No link'}")

# Write results to text file
output_path = r"C:\Users\AnkoosShek\Downloads\Elevator_List_with_IDs.txt"
with open(output_path, "w", encoding="utf-8") as f:
    f.write("\n".join(results))

print(f"✅ Done! Elevator list with IDs saved to:\n{output_path}")
