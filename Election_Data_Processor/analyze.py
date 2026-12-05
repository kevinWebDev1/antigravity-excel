import openpyxl

wb = openpyxl.load_workbook('बूथ कमेटी Test - Fixed.xlsx')
ws = wb.worksheets[0]

print("Analyzing Section 1 Fonts:")
rows_to_check = [
    ("Main Header", 1, 1),
    ("Sub Header 1", 2, 1),
    ("Sub Header 2", 3, 1),
    ("Booth Header", 4, 1),
    ("Metadata Row 1", 5, 1),
    ("Metadata Row 2", 6, 1),
    ("Table Headers", 11, 1),
    ("Member Row Data", 12, 1)
]

for label, r, c in rows_to_check:
    cell = ws.cell(row=r, column=c)
    font_name = cell.font.name if cell.font else "None"
    font_size = cell.font.size if cell.font else "None"
    font_bold = cell.font.bold if cell.font else "None"
    print(f"- {label} (Row {r}): '{cell.value}' -> Font: {font_name}, Size: {font_size}, Bold: {font_bold}")
