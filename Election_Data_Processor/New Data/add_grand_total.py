import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill

file_path = "D:/Projects/Antigravity Excel/Election_Data_Processor/New Data/सेक्टर जाति आँकडे 40 - 2026 - Updated.xlsx"
print(f"Loading {file_path}...")
wb = openpyxl.load_workbook(file_path)
ws = wb['Sheet1']

thick_border = Border(left=Side(style='thick'), right=Side(style='thick'), 
                     top=Side(style='thick'), bottom=Side(style='thick'))
font_bold_huge = Font(bold=True, size=20, color="FFFFFF")
align_center = Alignment(horizontal='center', vertical='center')
fill_color = PatternFill(start_color="003366", end_color="003366", fill_type="solid") # Dark blue background

# Find the last row with data
last_row = ws.max_row + 4

# Write "GRAND TOTAL" in Column F
c_f = ws.cell(row=last_row, column=6, value="GRAND TOTAL")
c_f.font = font_bold_huge
c_f.border = thick_border
c_f.alignment = align_center
c_f.fill = fill_color

# Write the formula in Column G
c_g = ws.cell(row=last_row, column=7, value="=SUM(D:D)")
c_g.font = font_bold_huge
c_g.border = thick_border
c_g.alignment = align_center
c_g.fill = fill_color

# Adjust row height to make it massive and clear
ws.row_dimensions[last_row].height = 45
ws.column_dimensions['F'].width = 25
ws.column_dimensions['G'].width = 25

wb.save(file_path)
print("Successfully added Grand Total at the bottom of the sheet.")
