import openpyxl
from openpyxl.styles import Alignment, Border, Side
from openpyxl.worksheet.pagebreak import Break, RowBreak

def format_exact():
    file_path = "158 sandi सेक्टर प्रभारी 25 - Fixed.xlsx"
    print(f"Loading {file_path}...")
    wb = openpyxl.load_workbook(file_path)
    
    thin_border = Border(left=Side(style='thin'), 
                         right=Side(style='thin'), 
                         top=Side(style='thin'), 
                         bottom=Side(style='thin'))
                         
    align_center = Alignment(horizontal='center', vertical='center', wrap_text=True)
    align_right = Alignment(horizontal='right', vertical='center')
    
    col_widths = {
        'A': 6, 'B': 18, 'C': 10, 'D': 22, 'E': 22,
        'F': 12, 'G': 15, 'H': 20, 'I': 15
    }
    
    for sheet in wb.worksheets:
        # Unmerge all cells first
        merged_ranges = list(sheet.merged_cells.ranges)
        for merged_range in merged_ranges:
            sheet.unmerge_cells(str(merged_range))

        # Delete completely empty rows (bottom to top)
        for row in range(sheet.max_row, 0, -1):
            empty = True
            for col in range(1, 10):
                val = sheet.cell(row=row, column=col).value
                if val is not None and str(val).strip() != "":
                    empty = False
                    break
            if empty:
                sheet.delete_rows(row, 1)
                
        # Set column widths
        for col, width in col_widths.items():
            sheet.column_dimensions[col].width = width
            
        # Clear existing row breaks
        sheet.row_breaks = RowBreak()
        
        # Apply exact formatting
        for row in range(1, sheet.max_row + 1):
            cell_A = sheet.cell(row=row, column=1)
            valA = str(cell_A.value or "").strip()
            
            is_main_header = any(x in valA for x in ["समाज वादी पार्टी", "विधानसभावार", "विधानसभा का नम्बर", "जोन नं0"])
            is_signature = any(x in valA for x in ["उषा वर्मा", "ऊषा वर्मा", "पूर्व सांसद", "प्रत्याशी"])
            is_table_header = "क्रम सं0" in valA or "क्रम" in valA
            is_data = valA.isdigit()
            
            if is_main_header:
                sheet.row_dimensions[row].height = 30
                sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=9)
                cell_A.value = valA # strip applied
                cell_A.alignment = align_center
                for col in range(1, 10):
                    sheet.cell(row=row, column=col).border = thin_border
                    
                # Add page break before section (except the first one)
                if "समाज वादी पार्टी" in valA and row > 1:
                    try:
                        sheet.row_breaks.append(Break(id=row-1))
                    except Exception:
                        pass
                        
            elif is_signature:
                sheet.row_dimensions[row].height = 20
                sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=9)
                cell_A.value = valA # Strip removes the huge manual spaces
                cell_A.alignment = align_right
                for col in range(1, 10):
                    sheet.cell(row=row, column=col).border = Border() # clear borders
                    
            elif is_table_header:
                sheet.row_dimensions[row].height = 40
                for col in range(1, 10):
                    c = sheet.cell(row=row, column=col)
                    c.alignment = align_center
                    c.border = thin_border
                    
            elif is_data:
                sheet.row_dimensions[row].height = 26.5
                for col in range(1, 10):
                    c = sheet.cell(row=row, column=col)
                    c.alignment = align_center
                    c.border = thin_border
                    
                    if col == 7 or col == 8: 
                        c.number_format = '0'
                        
        # Set Print Area
        sheet.print_area = f"A1:I{sheet.max_row}"
        
    print(f"Saving exactly formatted file to {file_path}...")
    try:
        wb.save(file_path)
        print("Success!")
    except PermissionError:
        print("CRITICAL ERROR: Please close the file in Excel and re-run!")

if __name__ == '__main__':
    format_exact()
