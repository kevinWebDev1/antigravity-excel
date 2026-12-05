import pandas as pd

file2 = "D:/Projects/Antigravity Excel/Election_Data_Processor/New Data/सेक्टर जाति आँकडे 40 - 2026.xlsx"
df2 = pd.read_excel(file2, sheet_name='Sheet1', header=None)

# Find where sectors start
sector_starts = []
for idx, row in df2.iterrows():
    row_text = " ".join([str(x).strip() for x in row if pd.notna(x)])
    if "lsDVj dk uEcj" in row_text:
        sector_starts.append(idx)

print(f"Total rows: {len(df2)}")
print(f"Number of sectors found: {len(sector_starts)}")
print("First 3 sector start indices:", sector_starts[:3])

# Print the first two blocks completely to see the structure
if len(sector_starts) >= 2:
    start1 = sector_starts[0]
    # Go a bit above start1 to see title rows
    print("\n--- Block 1 ---")
    for i in range(max(0, start1-2), min(len(df2), sector_starts[1])):
        row = df2.iloc[i]
        print(f"{i:3d}: " + " | ".join([str(x).strip() if pd.notna(x) else "" for x in row]))
