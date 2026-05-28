import csv, os
from openpyxl import load_workbook

base_dir = os.path.expanduser("~/Desktop/LinkedIn posts scraped")
excel_file = os.path.join(base_dir, "LinkedIn_Posts_Consolidated.xlsx")

print("============================================================")
print("📤 Exporting Excel Sheets to CSV...")
print("============================================================")

print(f"Loading Excel file: {excel_file}...")
wb = load_workbook(excel_file, read_only=True, data_only=True)

sheets_config = [
    ("All Posts", "LinkedIn_Posts_All.csv"),
    ("10k+ Likes", "LinkedIn_Posts_10k_Plus.csv"),
    ("50k+ Likes", "LinkedIn_Posts_50k_Plus.csv"),
]

for sheet_name, filename in sheets_config:
    csv_file = os.path.join(base_dir, filename)
    print(f"  📤 Exporting '{sheet_name}' -> '{filename}'...", end=" ", flush=True)
    ws = wb[sheet_name]
    
    row_count = 0
    with open(csv_file, "w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        for row in ws.iter_rows(values_only=True):
            # Convert values to strings, handle None values
            row_values = ["" if val is None else str(val) for val in row]
            writer.writerow(row_values)
            row_count += 1
            
    print(f"✅ {row_count:,} rows saved")

print("\n============================================================")
print("✅ CSV EXPORT COMPLETELY FINISHED!")
print("============================================================")
