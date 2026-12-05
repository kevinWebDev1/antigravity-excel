import pandas as pd
import numpy as np

file_path = "D:/Projects/Antigravity Excel/Election_Data_Processor/New Data/Booth Prabhari 40 - Jaati.xlsx"
print("Reading file...")
df = pd.read_excel(file_path, sheet_name='Sheet1', header=None)
print("File read successfully. Processing...")

current_sector_num = None
current_sector_name = None
sectors_with_empty_booths = {}

# Sometimes columns shift due to merged cells, let's look for known markers
for idx, row in df.iterrows():
    row_strs = [str(x).strip() if pd.notna(x) else "" for x in row]
    row_text = " ".join(row_strs)
    
    # 1. Check for Sector details
    if "lsDVj dk uEcj" in row_text:
        # Find the cells containing the info
        for cell in row_strs:
            if "lsDVj dk uEcj" in cell:
                current_sector_num = cell.split("&")[-1].strip()
            if "lsDVj dk uke" in cell:
                current_sector_name = cell.split("&")[-1].strip()
                
    # 2. Check for Booth row
    # A booth row typically has numeric value in column 0 (S.No) and column 1 (Booth No)
    if len(row_strs) > 2 and row_strs[0].isdigit() and row_strs[1].isdigit():
        booth_num = row_strs[1]
        booth_name = row_strs[2]
        
        # Check caste columns (index 3 to end)
        caste_data = row[3:]
        
        is_empty = True
        for val in caste_data:
            if pd.notna(val) and str(val).strip() != "" and str(val).strip() != "0":
                is_empty = False
                break
                
        if is_empty:
            if current_sector_num not in sectors_with_empty_booths:
                sectors_with_empty_booths[current_sector_num] = {
                    "sector_name": current_sector_name,
                    "empty_booths": []
                }
            sectors_with_empty_booths[current_sector_num]["empty_booths"].append({
                "booth_num": booth_num,
                "booth_name": booth_name
            })

print("\n--- RESULTS ---")
if not sectors_with_empty_booths:
    print("No sectors found with empty booths.")
else:
    print(f"Found {len(sectors_with_empty_booths)} sectors with at least one empty booth:")
    for sec_num, data in sectors_with_empty_booths.items():
        print(f"\nSector: {sec_num} | Name: {data['sector_name']}")
        for booth in data['empty_booths']:
            print(f"  - Booth {booth['booth_num']} ({booth['booth_name']})")
