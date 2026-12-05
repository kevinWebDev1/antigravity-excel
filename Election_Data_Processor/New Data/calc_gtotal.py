import sys
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side

file_path = "D:/Projects/Antigravity Excel/Election_Data_Processor/New Data/सेक्टर जाति आँकडे 40 - 2026 - Updated.xlsx"
print("Loading workbook...")
wb = openpyxl.load_workbook(file_path)

if 'GTotal' not in wb.sheetnames:
    print("GTotal sheet not found! Creating it...")
    wb.create_sheet('GTotal')

ws = wb.worksheets[0] 

jaati_totals = {}

print("Calculating totals...")
for row in ws.iter_rows(min_row=1, max_col=4, values_only=True):
    caste_name = row[1]
    total_val = row[3]
    
    if type(caste_name) == str:
        caste_name = caste_name.strip()
        if caste_name and caste_name != 'जाति':
            if type(total_val) in (int, float):
                jaati_totals[caste_name] = jaati_totals.get(caste_name, 0) + int(total_val)

sorted_castes = sorted(jaati_totals.keys())

ws_gtotal = wb['GTotal']

# Clear existing data
ws_gtotal.delete_rows(1, ws_gtotal.max_row)

font_bold = Font(bold=True)
font_kruti = Font(name='Kruti Dev 010', size=16, bold=True)
align_center = Alignment(horizontal='center', vertical='center')
thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), 
                     top=Side(style='thin'), bottom=Side(style='thin'))

print("Writing to GTotal sheet...")
for col_idx, caste in enumerate(sorted_castes, start=1):
    col_letter = openpyxl.utils.get_column_letter(col_idx)
    c1 = ws_gtotal.cell(row=1, column=col_idx, value=caste)
    # Write a dynamic SUMIF formula
    c2 = ws_gtotal.cell(row=2, column=col_idx, value=f"=SUMIF('Sheet1'!B:B, {col_letter}1, 'Sheet1'!D:D)")
    
    # Check if caste name looks like English or Hindi
    # Since original file used Kruti Dev, maybe it's in Kruti Dev?
    # If the original caste names were in Unicode, we can use Calibri.
    # The user said "arkvanshi has x total".
    # I'll apply bold and center alignment.
    c1.font = Font(bold=True, size=14)
    c1.alignment = align_center
    c1.border = thin_border
    
    c2.font = Font(size=12)
    c2.alignment = align_center
    c2.border = thin_border
    
    # Auto-adjust column width
    ws_gtotal.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = max(len(caste) + 4, 12)

# Also add a Grand Total column at the end
last_col = len(sorted_castes) + 1
prev_col_letter = openpyxl.utils.get_column_letter(last_col - 1)
c1 = ws_gtotal.cell(row=1, column=last_col, value="Grand Total")
c2 = ws_gtotal.cell(row=2, column=last_col, value=f"=SUM(A2:{prev_col_letter}2)")

c1.font = Font(bold=True, size=14, color="FF0000")
c1.alignment = align_center
c1.border = thin_border

c2.font = Font(bold=True, size=14, color="FF0000")
c2.alignment = align_center
c2.border = thin_border
ws_gtotal.column_dimensions[openpyxl.utils.get_column_letter(last_col)].width = 15

wb.save(file_path)
print("Grand totals calculated, sorted, and saved successfully in horizontally format.")
