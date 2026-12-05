import openpyxl

file_path = "D:/Projects/Antigravity Excel/Election_Data_Processor/New Data/Booth Prabhari 40 - Jaati.xlsx"

print(f"Loading workbook: {file_path}")
try:
    wb = openpyxl.load_workbook(file_path, data_only=True)
    print("Available sheets:", wb.sheetnames)
    
    if 'alternative' in wb.sheetnames:
        ws_alt = wb['alternative']
        print("\n--- Alternative Sheet Mapping ---")
        for row in ws_alt.iter_rows(min_row=1, values_only=True):
            # Filter out None values
            row_vals = [str(cell).strip() for cell in row if cell is not None and str(cell).strip()]
            if row_vals:
                print(row_vals)
    else:
        print("\n'alternative' sheet NOT FOUND! Please verify the sheet name.")
        
    if 'pending' in wb.sheetnames:
        ws_pend = wb['pending']
        print("\n--- Pending Sheet Row 1 & 2 ---")
        row1 = [c.value for c in ws_pend[1] if c.value is not None]
        row2 = [c.value for c in ws_pend[2] if c.value is not None]
        print("Row 1:", row1)
        print("Row 2:", row2)
    else:
        print("\n'pending' sheet NOT FOUND! Please verify the sheet name.")
        
except Exception as e:
    print("Error:", e)
