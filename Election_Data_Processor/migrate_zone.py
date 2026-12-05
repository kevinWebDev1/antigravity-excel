import openpyxl
import os
import win32com.client

def migrate_zone_prabhari():
    fixed_file = "बूथ कमेटी Test - Fixed.xlsx"
    og_file = "बूथ कमेटी og.xlsx"
    
    # 1. Auto-Close
    print("Attempting to auto-close Excel if open...")
    try:
        excel = win32com.client.GetActiveObject("Excel.Application")
        for wb in excel.Workbooks:
            print(f"Found open workbook: {wb.Name}")
            if wb.Name == fixed_file or fixed_file in wb.FullName:
                wb.Close(SaveChanges=False)
                print(f"Auto-closed {fixed_file} in Excel.")
    except Exception as e:
        print(f"Warning: Could not auto-close Excel via COM. Error: {e}")
        
    print(f"Loading {og_file} and {fixed_file}...")
    import warnings
    warnings.simplefilter("ignore")
    
    wb_og = openpyxl.load_workbook(og_file, data_only=True)
    ws_og = wb_og.worksheets[0]
    
    wb_fix = openpyxl.load_workbook(fixed_file)
    ws_fix = wb_fix.worksheets[0]
    
    updated_count = 0
    
    for row in range(1, ws_og.max_row + 1):
        val_og = str(ws_og.cell(row=row, column=1).value or "").strip()
        
        if "tksu çHkkjh" in val_og:
            name_part = ""
            if "&" in val_og:
                name_part = val_og.split("&", 1)[1].strip()
            elif "-" in val_og:
                name_part = val_og.split("-", 1)[1].strip()
            else:
                name_part = val_og.replace("tksu çHkkjh dk uke", "").strip()
                
            if name_part:
                # Update Fixed file
                new_fixed_val = f"जोन प्रभारी का नाम - {name_part}"
                ws_fix.cell(row=row, column=1).value = new_fixed_val
                updated_count += 1
                
    print(f"Saving to {fixed_file}...")
    try:
        wb_fix.save(fixed_file)
        print(f"Successfully migrated {updated_count} Zone Prabhari names.")
        
        # 2. Auto-Open
        print(f"Auto-opening {fixed_file}...")
        try:
            os.startfile(os.path.abspath(fixed_file))
            print("Done!")
        except Exception as e:
            print(f"Could not auto-open: {e}")
    except PermissionError:
        print(f"CRITICAL ERROR: Permission denied. The file '{fixed_file}' is currently locked. Please close it in Excel manually.")

if __name__ == '__main__':
    migrate_zone_prabhari()
