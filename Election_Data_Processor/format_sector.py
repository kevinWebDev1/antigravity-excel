import openpyxl
from openpyxl.styles import Alignment, Border, Side
from openpyxl.worksheet.pagebreak import Break

def format_file():
    file_path = "158 sandi सेक्टर प्रभारी 25 - Fixed.xlsx"
    print(f"Loading {file_path}...")
    wb = openpyxl.load_workbook(file_path)
    
    thin_border = Border(left=Side(style='thin'), 
                         right=Side(style='thin'), 
                         top=Side(style='thin'), 
                         bottom=Side(style='thin'))
                         
    alignment_center = Alignment(horizontal='center', vertical='center', wrap_text=True)
    
    col_widths = {
        'A': 6,
        'B': 18,
        'C': 10,
        'D': 22,
        'E': 22,
        'F': 12,
        'G': 15,
        'H': 20,
        'I': 15
    }
    
    for sheet in wb.worksheets:
        # Set column widths
        for col, width in col_widths.items():
            sheet.column_dimensions[col].width = width
            
        for row in range(1, sheet.max_row + 1):
            val1 = str(sheet.cell(row=row, column=1).value or "").strip()
            
            is_header_block = False
            is_table_header = False
            is_data = False
            
            if "समाज वादी पार्टी" in val1 or "विधानसभावार" in val1 or "विधानसभा का नम्बर" in val1 or "जोन नं0" in val1:
                is_header_block = True
                sheet.row_dimensions[row].height = 30
            elif "क्रम सं0" in val1 or "क्रम" in val1:
                is_table_header = True
                sheet.row_dimensions[row].height = 40 
            elif val1.isdigit():
                is_data = True
                sheet.row_dimensions[row].height = 26.5
                
            # Apply formatting to all cells in row up to col I (9)
            for col in range(1, 10):
                cell = sheet.cell(row=row, column=col)
                
                # Fix number formatting for mobile and aadhaar (prevents 9.45E+09 and #####)
                if col == 7 or col == 8: 
                    cell.number_format = '0' 
                
                cell.alignment = alignment_center
                
                if is_data or is_table_header:
                    cell.border = thin_border
                    
            # Insert page break before every "समाज वादी पार्टी" except the first row
            if "समाज वादी पार्टी" in val1 and row > 1:
                try:
                    sheet.row_breaks.append(Break(id=row-1))
                except Exception:
                    pass
        
    print(f"Saving formatted file to {file_path}...")
    try:
        wb.save(file_path)
        print("Success!")
    except PermissionError:
        print("CRITICAL ERROR: Please close the file in Excel and re-run!")

if __name__ == '__main__':
    format_file()
