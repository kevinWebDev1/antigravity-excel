import openpyxl

def analyze_headers():
    file_path = "158 sandi सेक्टर प्रभारी 25 - Fixed.xlsx"
    wb = openpyxl.load_workbook(file_path)
    sheet = wb.worksheets[0]
    
    for row in range(1, 5):
        print(f"\n--- Row {row} (height={sheet.row_dimensions[row].height}) ---")
        for col in range(1, 10):
            cell = sheet.cell(row=row, column=col)
            if cell.value is not None:
                font = cell.font
                align = cell.alignment
                border_str = "borders" if cell.border and cell.border.left and cell.border.left.style else "no-border"
                print(f"  Col {col}: val='{str(cell.value)[:60]}' | font={font.name} size={font.size} bold={font.bold} | align_h={align.horizontal} align_v={align.vertical} | {border_str}")
        # Check merged ranges covering this row
        for mr in sheet.merged_cells.ranges:
            if mr.min_row <= row <= mr.max_row:
                print(f"  [MERGED: {mr}]")

if __name__ == '__main__':
    analyze_headers()
