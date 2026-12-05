import openpyxl
import re

def find_missing():
    og_file = "बूथ कमेटी og.xlsx"
    import warnings
    warnings.simplefilter("ignore")
    
    wb_og = openpyxl.load_workbook(og_file, data_only=True)
    ws_og = wb_og.worksheets[0]
    
    current_booth = "Unknown"
    missing_count = 0
    
    for row in range(1, ws_og.max_row + 1):
        val_og_1 = str(ws_og.cell(row=row, column=1).value or "").strip()
        
        if "बूथ का नम्बर" in val_og_1:
            # Extract just the booth number to keep output clean
            current_booth = val_og_1.split("-")[-1].strip() if "-" in val_og_1 else val_og_1
            
        if "tksu çHkkjh" in val_og_1:
            name_part = ""
            if "&" in val_og_1:
                name_part = val_og_1.split("&", 1)[1].strip()
            elif "-" in val_og_1:
                name_part = val_og_1.split("-", 1)[1].strip()
            else:
                name_part = val_og_1.replace("tksu çHkkjh dk uke", "").strip()
                
            if name_part: 
                cell_og_6 = ws_og.cell(row=row, column=6)
                val_og_6 = ""
                if type(cell_og_6).__name__ == 'MergedCell':
                    for merged_range in ws_og.merged_cells.ranges:
                        if cell_og_6.coordinate in merged_range:
                            val_og_6 = str(ws_og.cell(row=merged_range.min_row, column=merged_range.min_col).value or "").strip()
                            break
                else:
                    val_og_6 = str(cell_og_6.value or "").strip()
                
                digits = re.sub(r'\D', '', val_og_6)
                if not digits:
                    missing_count += 1
                    print(f"Booth: {current_booth} | Name: {name_part}")
                    
    print(f"Total missing mobile numbers found: {missing_count}")

if __name__ == '__main__':
    find_missing()
