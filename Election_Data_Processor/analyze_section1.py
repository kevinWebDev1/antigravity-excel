import openpyxl

def analyze_section1():
    file_path = "158 sandi सेक्टर प्रभारी 25 - Fixed.xlsx"
    print(f"Loading {file_path}...")
    wb = openpyxl.load_workbook(file_path)
    sheet = wb.worksheets[0]
    
    # Section 1 is rows 1-12
    for row in range(1, 13):
        print(f"\n--- Row {row} (height={sheet.row_dimensions[row].height}) ---")
        for col in range(1, 10):
            cell = sheet.cell(row=row, column=col)
            if cell.value is not None or col <= 3:
                font = cell.font
                align = cell.alignment
                border_str = "borders" if cell.border and cell.border.left and cell.border.left.style else "no-border"
                print(f"  Col {col}: val='{str(cell.value)[:40]}' | font={font.name} size={font.size} bold={font.bold} | align_h={align.horizontal} align_v={align.vertical} wrap={align.wrap_text} | {border_str} | numfmt={cell.number_format}")

if __name__ == '__main__':
    analyze_section1()
