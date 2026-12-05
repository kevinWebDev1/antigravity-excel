import pandas as pd
import sys

file1 = "D:/Projects/Antigravity Excel/Election_Data_Processor/New Data/Booth Prabhari 40 - Jaati.xlsx"
file2 = "D:/Projects/Antigravity Excel/Election_Data_Processor/New Data/सेक्टर जाति आँकडे 40 - 2026.xlsx"

pd.set_option('display.max_columns', None)
pd.set_option('display.width', 1000)
pd.set_option('display.max_rows', None)

print(f"--- File 1: Booth Prabhari 40 - Jaati.xlsx (Sheet1) ---")
try:
    df1 = pd.read_excel(file1, sheet_name='Sheet1', nrows=15)
    print(df1.to_string(index=False))
except Exception as e:
    print(e)

print(f"\n--- File 2: सेक्टर जाति आँकडे 40 - 2026.xlsx (Sheet1) ---")
try:
    df2 = pd.read_excel(file2, sheet_name='Sheet1', nrows=15)
    print(df2.to_string(index=False))
except Exception as e:
    print(e)
