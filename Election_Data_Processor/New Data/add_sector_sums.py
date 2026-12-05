import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side
import os

file_path = "D:/Projects/Antigravity Excel/Election_Data_Processor/New Data/सेक्टर जाति आँकडे 40 - 2026 - Updated.xlsx"
print(f"Loading {file_path}...")
wb = openpyxl.load_workbook(file_path)
ws = wb['Sheet1']

thick_border = Border(left=Side(style='thick'), right=Side(style='thick'), 
                     top=Side(style='thick'), bottom=Side(style='thick'))
font_bold_large = Font(bold=True, size=16)
align_center = Alignment(horizontal='center', vertical='center')

data_start_row = None
last_data_row = None

blocks_processed = 0

for row in range(1, ws.max_row + 2):
    cell_a = ws.cell(row=row, column=1).value
    cell_a_str = str(cell_a).strip() if cell_a is not None else ""
    
    is_data_row = cell_a_str.isdigit()
    
    if is_data_row:
        if data_start_row is None:
            data_start_row = row
        last_data_row = row
    else:
        if data_start_row is not None and last_data_row is not None:
            # We reached the end of a data block
            
            # Write "Sum"
            c_f = ws.cell(row=last_data_row, column=6, value="Sum")
            c_f.font = font_bold_large
            c_f.border = thick_border
            c_f.alignment = align_center
            
            # Write the formula
            sum_formula = f"=SUM(D{data_start_row}:D{last_data_row})"
            c_g = ws.cell(row=last_data_row, column=7, value=sum_formula)
            c_g.font = font_bold_large
            c_g.border = thick_border
            c_g.alignment = align_center
            
            blocks_processed += 1
            
            data_start_row = None
            last_data_row = None

wb.save(file_path)
print(f"Successfully added Sum formulas to {blocks_processed} sectors.")
