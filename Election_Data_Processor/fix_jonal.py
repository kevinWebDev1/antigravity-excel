import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.worksheet.pagebreak import Break, RowBreak
import kruti2uni
import re
import warnings

def kruti_to_unicode(text):
    if not isinstance(text, str): return text
    try:
        res = kruti2uni.kru2uni(text)
        if isinstance(res, bytes):
            return res.decode('utf-8').strip()
        return res.strip()
    except:
        return text

def fix_jonal_file():
    file_path = "158 सांडी जोनल प्रभारी 2025 FIXED.xlsx"
    print(f"Loading {file_path}...")
    warnings.simplefilter("ignore")
    wb = openpyxl.load_workbook(file_path)
    
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), 
                         top=Side(style='thin'), bottom=Side(style='thin'))
    no_border = Border()
    
    font_header = Font(name='Calibri', size=16, bold=False)
    font_table_header = Font(name='Calibri', size=16, bold=False)
    font_data_calibri = Font(name='Calibri', size=16, bold=False)
    font_data_cambria = Font(name='Cambria', size=16, bold=False)
    font_footer = Font(name='Cambria', size=14, bold=False)
    
    align_center = Alignment(horizontal='center', vertical='center', wrap_text=True)
    align_footer = Alignment(horizontal='right', vertical='center')
    
    col_widths = {
        'A': 6, 'B': 18, 'C': 10, 'D': 22, 'E': 22,
        'F': 12, 'G': 15, 'H': 20, 'I': 15
    }
    
    for sheet in wb.worksheets:
        if sheet.max_row <= 1:
            continue
            
        print(f"\nProcessing sheet: {sheet.title}")
        
        # --- STEP 1: KrutiDev to Unicode conversion ---
        for row in range(1, sheet.max_row + 1):
            for col in range(1, sheet.max_column + 1):
                cell = sheet.cell(row=row, column=col)
                if isinstance(cell.value, str):
                    original = cell.value
                    # Skip Voter ID column (col 8) if it has English chars like UP/19/...
                    if col == 8 and re.match(r'^[A-Za-z0-9/\s]+$', original.strip()):
                        continue
                    if re.search(r'[a-zA-Z]', original):
                        converted = kruti_to_unicode(original)
                        if original != converted:
                            cell.value = converted
        
        # --- STEP 2: Unmerge all cells ---
        merged_ranges = list(sheet.merged_cells.ranges)
        for mr in merged_ranges:
            sheet.unmerge_cells(str(mr))
        
        # --- STEP 3: Delete empty rows ---
        for row in range(sheet.max_row, 0, -1):
            empty = True
            for col in range(1, sheet.max_column + 1):
                val = sheet.cell(row=row, column=col).value
                if val is not None and str(val).strip() != "":
                    empty = False
                    break
            if empty:
                sheet.delete_rows(row, 1)
        
        # --- STEP 4: Set column widths ---
        for col, width in col_widths.items():
            sheet.column_dimensions[col].width = width
        
        # --- STEP 5: Identify structure ---
        # This file has: 3 header rows, 1 table header row, N data rows, 3 footer rows
        # Find first row with digit in col A (data start)
        data_start = None
        for row in range(1, sheet.max_row + 1):
            valA = str(sheet.cell(row=row, column=1).value or "").strip()
            if valA.isdigit():
                data_start = row
                break
        
        if data_start is None:
            print(f"  Could not find data rows, skipping sheet")
            continue
        
        table_header_row = data_start - 1
        header_end = table_header_row - 1  # headers are rows 1 to here
        
        # Find last data row
        data_end = data_start
        for row in range(data_start, sheet.max_row + 1):
            valA = str(sheet.cell(row=row, column=1).value or "").strip()
            if valA.isdigit():
                data_end = row
        
        footer_start = data_end + 1
        
        print(f"  Headers: rows 1-{header_end}")
        print(f"  Table header: row {table_header_row}")
        print(f"  Data: rows {data_start}-{data_end}")
        print(f"  Footer: rows {footer_start}-{sheet.max_row}")
        
        # --- STEP 6: Format headers ---
        for r in range(1, header_end + 1):
            sheet.row_dimensions[r].height = 30
            sheet.merge_cells(start_row=r, start_column=1, end_row=r, end_column=9)
            cell_A = sheet.cell(row=r, column=1)
            cell_A.font = font_header
            cell_A.alignment = align_center
            for col in range(1, 10):
                sheet.cell(row=r, column=col).border = thin_border
        
        # --- STEP 7: Format table header ---
        sheet.row_dimensions[table_header_row].height = 39.95
        for col in range(1, 10):
            c = sheet.cell(row=table_header_row, column=col)
            c.font = font_table_header
            c.alignment = align_center
            c.border = thin_border
            if col == 7 or col == 8:
                c.number_format = '0'
        
        # --- STEP 8: Format data rows ---
        for r in range(data_start, data_end + 1):
            sheet.row_dimensions[r].height = 26.45
            for col in range(1, 10):
                c = sheet.cell(row=r, column=col)
                if col == 1 or col == 8:
                    c.font = font_data_calibri
                else:
                    c.font = font_data_cambria
                c.alignment = align_center
                c.border = thin_border
                if col == 7 or col == 8:
                    c.number_format = '0'
        
        # --- STEP 9: Format footer rows ---
        footer_rows = list(range(footer_start, sheet.max_row + 1))
        
        # Move footer text to column 7 (matching Sector file format)
        for fr in footer_rows:
            # Check if text is in col 8 and move to col 7
            val8 = sheet.cell(row=fr, column=8).value
            val7 = sheet.cell(row=fr, column=7).value
            if val8 and str(val8).strip():
                # Footer text is in col 8, keep it there but also check col 7
                pass
        
        if len(footer_rows) >= 3:
            sheet.row_dimensions[footer_rows[0]].height = 31.5
            sheet.row_dimensions[footer_rows[1]].height = 23.25
            sheet.row_dimensions[footer_rows[2]].height = 23.25
        elif len(footer_rows) == 2:
            sheet.row_dimensions[footer_rows[0]].height = 31.5
            sheet.row_dimensions[footer_rows[1]].height = 23.25
        elif len(footer_rows) == 1:
            sheet.row_dimensions[footer_rows[0]].height = 31.5
        
        for fr in footer_rows:
            for col in range(1, 10):
                c = sheet.cell(row=fr, column=col)
                if c.value and str(c.value).strip():
                    c.font = font_footer
                    c.alignment = align_footer
                else:
                    c.font = Font(name='Calibri', size=11, bold=False)
                    c.border = no_border
                    c.alignment = Alignment()
        
        # --- STEP 10: Print area ---
        sheet.print_area = f"A1:I{sheet.max_row}"
    
    print(f"\nSaving to {file_path}...")
    try:
        wb.save(file_path)
        print("Success!")
    except PermissionError:
        print("CRITICAL ERROR: Please close the file in Excel and re-run!")

if __name__ == '__main__':
    fix_jonal_file()
