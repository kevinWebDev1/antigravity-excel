import openpyxl
from openpyxl.utils import get_column_letter
from copy import copy

def copy_style(src_cell, tgt_cell):
    if src_cell.has_style:
        tgt_cell.font = copy(src_cell.font)
        tgt_cell.border = copy(src_cell.border)
        tgt_cell.fill = copy(src_cell.fill)
        tgt_cell.number_format = copy(src_cell.number_format)
        tgt_cell.protection = copy(src_cell.protection)
        tgt_cell.alignment = copy(src_cell.alignment)

def format_file():
    orig_file = "D:/Projects/Antigravity Excel/Election_Data_Processor/New Data/सेक्टर जाति आँकडे 40 - 2026.xlsx"
    updated_file = "D:/Projects/Antigravity Excel/Election_Data_Processor/New Data/सेक्टर जाति आँकडे 40 - 2026 - Updated.xlsx"
    final_file = "D:/Projects/Antigravity Excel/Election_Data_Processor/New Data/सेक्टर जाति आँकडे 40 - 2026 - Updated.xlsx"
    
    print("Loading workbooks...")
    wb_orig = openpyxl.load_workbook(orig_file)
    ws_orig = wb_orig.active
    
    wb_new = openpyxl.load_workbook(updated_file)
    ws_new = wb_new.active
    
    print("Copying column widths...")
    for i in range(1, 10):
        col_letter = get_column_letter(i)
        if col_letter in ws_orig.column_dimensions:
            ws_new.column_dimensions[col_letter].width = ws_orig.column_dimensions[col_letter].width

    print("Formatting rows...")
    block_start = -1
    row_offset = 0
    
    for row in range(1, ws_new.max_row + 1):
        cell_val = str(ws_new.cell(row=row, column=1).value or "").strip()
        
        # Detect block start
        if "158 lk.Mh fo/kkulHkk" in cell_val:
            block_start = row
            row_offset = 0
            
        if block_start != -1:
            row_offset = row - block_start
            
            # Determine which row from original to copy style from
            # Original block 1 is rows 1 to 29.
            # Headers are rows 1 to 9. Data starts at row 10.
            src_row = row_offset + 1
            if row_offset >= 9:
                src_row = 10 # Use row 10 (a typical data row) for all data rows
            
            # Copy row height
            if src_row in ws_orig.row_dimensions:
                ws_new.row_dimensions[row].height = ws_orig.row_dimensions[src_row].height
            else:
                ws_new.row_dimensions[row].height = 34.5
                
            # Copy cell styles
            for col in range(1, 6):
                src_cell = ws_orig.cell(row=src_row, column=col)
                tgt_cell = ws_new.cell(row=row, column=col)
                copy_style(src_cell, tgt_cell)
                
            # Apply merges
            try:
                if row_offset == 0: ws_new.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
                elif row_offset == 1: ws_new.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
                elif row_offset == 2: ws_new.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
                elif row_offset == 3: 
                    ws_new.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
                    ws_new.merge_cells(start_row=row, start_column=4, end_row=row, end_column=5)
                elif row_offset == 4:
                    ws_new.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
                    ws_new.merge_cells(start_row=row, start_column=4, end_row=row, end_column=5)
                elif row_offset == 5:
                    ws_new.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
                    ws_new.merge_cells(start_row=row, start_column=4, end_row=row, end_column=5)
                elif row_offset == 6:
                    ws_new.merge_cells(start_row=row, start_column=1, end_row=row, end_column=3)
                    ws_new.merge_cells(start_row=row, start_column=4, end_row=row, end_column=5)
                elif row_offset == 7:
                    ws_new.merge_cells(start_row=row, start_column=1, end_row=row, end_column=5)
                elif row_offset >= 8:
                    ws_new.merge_cells(start_row=row, start_column=2, end_row=row, end_column=3)
                    ws_new.merge_cells(start_row=row, start_column=4, end_row=row, end_column=5)
            except Exception as e:
                pass # Ignore if already merged
                
    # Add page breaks before each block except first
    from openpyxl.worksheet.pagebreak import Break
    for row in range(2, ws_new.max_row + 1):
        if "158 lk.Mh fo/kkulHkk" in str(ws_new.cell(row=row, column=1).value or "").strip():
            ws_new.row_breaks.append(Break(id=row-1))

    print(f"Saving formatted file to {final_file}...")
    wb_new.save(final_file)
    print("Formatting complete!")

if __name__ == '__main__':
    format_file()
