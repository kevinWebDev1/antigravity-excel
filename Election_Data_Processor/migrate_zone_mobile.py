import openpyxl
import re

def set_value_safe(ws, row, col, value):
    cell = ws.cell(row=row, column=col)
    if type(cell).__name__ == 'MergedCell':
        for merged_range in ws.merged_cells.ranges:
            if cell.coordinate in merged_range:
                top_left_cell = ws.cell(row=merged_range.min_row, column=merged_range.min_col)
                top_left_cell.value = value
                return
    else:
        cell.value = value

def migrate_zone_mobile():
    fixed_file = "बूथ कमेटी Test - Fixed.xlsx"
    og_file = "बूथ कमेटी og.xlsx"
    
    print(f"Loading {og_file} and {fixed_file}...")
    import warnings
    warnings.simplefilter("ignore")
    
    wb_og = openpyxl.load_workbook(og_file, data_only=True)
    ws_og = wb_og.worksheets[0]
    
    wb_fix = openpyxl.load_workbook(fixed_file)
    ws_fix = wb_fix.worksheets[0]
    
    updated_count = 0
    
    for row in range(1, ws_og.max_row + 1):
        val_og_1 = str(ws_og.cell(row=row, column=1).value or "").strip()
        
        if "tksu çHkkjh" in val_og_1:
            # We use set_value_safe for reading too, just in case
            cell_og_6 = ws_og.cell(row=row, column=6)
            if type(cell_og_6).__name__ == 'MergedCell':
                for merged_range in ws_og.merged_cells.ranges:
                    if cell_og_6.coordinate in merged_range:
                        val_og_6 = str(ws_og.cell(row=merged_range.min_row, column=merged_range.min_col).value or "").strip()
                        break
            else:
                val_og_6 = str(cell_og_6.value or "").strip()
            
            digits = re.sub(r'\D', '', val_og_6)
            if digits:
                new_fixed_val = f"मोबाइल नम्बर – {digits}"
                set_value_safe(ws_fix, row, 6, new_fixed_val)
                updated_count += 1
                
    print(f"Saving to {fixed_file}...")
    try:
        wb_fix.save(fixed_file)
        print(f"Successfully migrated {updated_count} Zone Prabhari mobile numbers.")
    except PermissionError:
        print(f"CRITICAL ERROR: Permission denied. Please close the file manually.")

if __name__ == '__main__':
    migrate_zone_mobile()
