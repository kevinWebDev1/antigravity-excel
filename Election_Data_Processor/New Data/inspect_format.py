import openpyxl

source_file = "D:/Projects/Antigravity Excel/Election_Data_Processor/New Data/सेक्टर जाति आँकडे 40 - 2026.xlsx"
wb = openpyxl.load_workbook(source_file)
ws = wb.worksheets[0]

print("Column Widths:")
for col in ['A', 'B', 'C', 'D']:
    print(f"{col}: {ws.column_dimensions[col].width}")

print("\nRow Heights:")
for r in range(1, 15):
    print(f"Row {r}: {ws.row_dimensions[r].height}")

print("\nMerged Cells in rows 1-15:")
for m in ws.merged_cells.ranges:
    if m.min_row <= 15:
        print(m)

print("\nCell Fonts (A1:D10):")
for r in range(1, 11):
    for c in range(1, 5):
        cell = ws.cell(row=r, column=c)
        font = cell.font
        if font:
            print(f"R{r}C{c}: name={font.name}, size={font.size}, bold={font.bold}")

print("\nCell Alignment (A1:D10):")
for r in range(1, 11):
    for c in range(1, 5):
        cell = ws.cell(row=r, column=c)
        al = cell.alignment
        if al:
            print(f"R{r}C{c}: H={al.horizontal}, V={al.vertical}, Wrap={al.wrap_text}")

print("\nCell Borders (A1:D10):")
for r in range(1, 11):
    for c in range(1, 5):
        cell = ws.cell(row=r, column=c)
        bd = cell.border
        if bd:
            print(f"R{r}C{c}: left={bd.left.style}, right={bd.right.style}, top={bd.top.style}, bottom={bd.bottom.style}")
