import openpyxl

orig_file = "D:/Projects/Antigravity Excel/Election_Data_Processor/New Data/सेक्टर जाति आँकडे 40 - 2026.xlsx"
wb_orig = openpyxl.load_workbook(orig_file)
ws_orig = wb_orig.active

print("Row 8 values:")
for col in range(1, 6):
    cell = ws_orig.cell(row=8, column=col)
    print(f"Col {col}: value='{cell.value}', font='{cell.font.name}' size={cell.font.size}")

print("Merged cells intersecting row 8:")
for m in ws_orig.merged_cells.ranges:
    if m.min_row <= 8 <= m.max_row:
        print(m)

print("Row 9 values:")
for col in range(1, 6):
    cell = ws_orig.cell(row=9, column=col)
    print(f"Col {col}: value='{cell.value}', font='{cell.font.name}' size={cell.font.size}")

print("Merged cells intersecting row 9:")
for m in ws_orig.merged_cells.ranges:
    if m.min_row <= 9 <= m.max_row:
        print(m)
