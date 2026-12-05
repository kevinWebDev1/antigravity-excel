import pandas as pd
import numpy as np

file_booth = "D:/Projects/Antigravity Excel/Election_Data_Processor/New Data/Booth Prabhari 40 - Jaati.xlsx"
file_sector_orig = "D:/Projects/Antigravity Excel/Election_Data_Processor/New Data/सेक्टर जाति आँकडे 40 - 2026.xlsx"
file_out = "D:/Projects/Antigravity Excel/Election_Data_Processor/New Data/सेक्टर जाति आँकडे 40 - 2026 - Updated.xlsx"

print("Loading data...")
df_booth = pd.read_excel(file_booth, sheet_name='Sheet1', header=None)
df_sector = pd.read_excel(file_sector_orig, sheet_name='Sheet1', header=None)

invalid_sectors = {'26', '27', '30', '31', '35', '38'}

print("Extracting original sector headers...")
sector_headers = {}
current_sec = None

for idx, row in df_sector.iterrows():
    row_strs = [str(x).strip() if pd.notna(x) else "" for x in row]
    row_text = " ".join(row_strs)
    
    if "lsDVj dk uEcj" in row_text:
        for cell in row_strs:
            if "lsDVj dk uEcj" in cell:
                current_sec = cell.split("&")[-1].strip()
    
    if "क्रं स०" in row_text or "क्रं स०" in row_strs:
        if current_sec:
            # Extract the 9 header rows for this block
            # Ensure we don't go out of bounds
            start_idx = max(0, idx - 8)
            sector_headers[current_sec] = df_sector.iloc[start_idx:idx+1].values.tolist()
            current_sec = None

print("Aggregating valid sector data from Booth file...")
sector_aggregates = {}
current_sec_booth = None
caste_names = []

for idx, row in df_booth.iterrows():
    row_strs = [str(x).strip() if pd.notna(x) else "" for x in row]
    row_text = " ".join(row_strs)
    
    if "lsDVj dk uEcj" in row_text:
        for cell in row_strs:
            if "lsDVj dk uEcj" in cell:
                current_sec_booth = cell.split("&")[-1].strip()
                
    elif "cwFk dk uke" in row_strs:
        caste_names = [x for x in row_strs[3:] if x != ""]
        if current_sec_booth:
            if current_sec_booth not in sector_aggregates:
                sector_aggregates[current_sec_booth] = {c: 0 for c in caste_names}
                
    elif len(row_strs) > 2 and row_strs[0].isdigit() and row_strs[1].isdigit():
        if current_sec_booth and current_sec_booth not in invalid_sectors:
            for i, c_name in enumerate(caste_names):
                val_idx = 3 + i
                if val_idx < len(row):
                    val = row[val_idx]
                    if pd.notna(val) and str(val).strip() != "":
                        try:
                            num = float(val)
                            sector_aggregates[current_sec_booth][c_name] += num
                        except ValueError:
                            pass

print("Generating new format...")
new_rows = []

valid_sector_keys = sorted([k for k in sector_aggregates.keys()], key=lambda x: int(x) if x.isdigit() else x)

for sec in valid_sector_keys:
    if sec in sector_headers:
        for r in sector_headers[sec]:
            pad_r = list(r)
            while len(pad_r) < 4: pad_r.append(np.nan)
            new_rows.append(pad_r[:4])
            
        castes_dict = sector_aggregates[sec]
        s_no = 1
        for caste, total in sorted(castes_dict.items()):
            if sec in invalid_sectors:
                val_str = ""
            else:
                val_str = int(total) if total > 0 else 0
            new_rows.append([s_no, caste, caste, val_str])
            s_no += 1
    else:
        print(f"Warning: Header for sector {sec} not found in original file.")

df_out = pd.DataFrame(new_rows)
df_out.to_excel(file_out, index=False, header=False)
print(f"\nSuccessfully created: {file_out}")
