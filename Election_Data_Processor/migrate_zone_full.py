import openpyxl
import re

def extract_booth_number(text):
    """Extract booth number from 'बूथ का नम्बर - 33' style text."""
    match = re.search(r'(\d+)', text)
    return match.group(1) if match else None

def get_cell_value(ws, row, col):
    """Safely get cell value, handling merged cells."""
    cell = ws.cell(row=row, column=col)
    if type(cell).__name__ == 'MergedCell':
        for merged_range in ws.merged_cells.ranges:
            if cell.coordinate in merged_range:
                return str(ws.cell(row=merged_range.min_row, column=merged_range.min_col).value or "").strip()
        return ""
    return str(cell.value or "").strip()

def set_cell_value(ws, row, col, value):
    """Safely set cell value, handling merged cells."""
    cell = ws.cell(row=row, column=col)
    if type(cell).__name__ == 'MergedCell':
        for merged_range in ws.merged_cells.ranges:
            if cell.coordinate in merged_range:
                ws.cell(row=merged_range.min_row, column=merged_range.min_col).value = value
                return
    else:
        cell.value = value

def migrate_zone_prabhari_full():
    og_file = "बूथ कमेटी og.xlsx"
    fixed_file = "बूथ कमेटी Test - Fixed.xlsx"
    
    import warnings
    warnings.simplefilter("ignore")
    
    # =============================================
    # STEP 1: Extract zone prabhari data from OG file, keyed by booth number
    # =============================================
    print(f"[STEP 1] Scanning {og_file} for zone prabhari data...")
    wb_og = openpyxl.load_workbook(og_file, data_only=True)
    ws_og = wb_og.worksheets[0]
    
    og_data = {}  # booth_number -> { name: ..., mobile: ... }
    current_booth_no = None
    
    for row in range(1, ws_og.max_row + 1):
        val1 = get_cell_value(ws_og, row, 1)
        
        if "बूथ का नम्बर" in val1:
            current_booth_no = extract_booth_number(val1)
            
        if "tksu çHkkjh" in val1 and current_booth_no:
            # Extract name
            name_part = ""
            if "&" in val1:
                name_part = val1.split("&", 1)[1].strip()
            
            # Extract mobile
            val6 = get_cell_value(ws_og, row, 6)
            digits = re.sub(r'\D', '', val6)
            mobile_part = digits if digits else ""
            
            if name_part:
                og_data[current_booth_no] = {
                    "name": name_part,
                    "mobile": mobile_part
                }
    
    print(f"   Found zone prabhari data for {len(og_data)} booths in OG file.")
    
    # =============================================
    # STEP 2: Find zone prabhari rows in Fixed file, keyed by booth number
    # =============================================
    print(f"[STEP 2] Scanning {fixed_file} for zone prabhari rows...")
    wb_fix = openpyxl.load_workbook(fixed_file)
    ws_fix = wb_fix.worksheets[0]
    
    fix_rows = {}  # booth_number -> row index of zone prabhari
    current_booth_no = None
    
    for row in range(1, ws_fix.max_row + 1):
        val1 = get_cell_value(ws_fix, row, 1)
        
        if "बूथ का नम्बर" in val1:
            current_booth_no = extract_booth_number(val1)
            
        if "जोन प्रभारी का नाम" in val1 and current_booth_no:
            fix_rows[current_booth_no] = row
    
    print(f"   Found {len(fix_rows)} zone prabhari rows in Fixed file.")
    
    # =============================================
    # STEP 3: Write OG data into Fixed file
    # =============================================
    print(f"[STEP 3] Migrating data...")
    updated_name = 0
    updated_mobile = 0
    missing_in_fixed = []
    
    for booth_no, data in sorted(og_data.items(), key=lambda x: int(x[0])):
        if booth_no in fix_rows:
            target_row = fix_rows[booth_no]
            
            # Update name
            new_name = f"जोन प्रभारी का नाम - {data['name']}"
            set_cell_value(ws_fix, target_row, 1, new_name)
            updated_name += 1
            
            # Update mobile
            if data['mobile']:
                new_mobile = f"मोबाइल नम्बर – {data['mobile']}"
                set_cell_value(ws_fix, target_row, 6, new_mobile)
                updated_mobile += 1
            
            print(f"   Booth {booth_no}: {new_name} | Mobile: {data['mobile'] or 'EMPTY'}")
        else:
            missing_in_fixed.append(booth_no)
    
    if missing_in_fixed:
        print(f"\n   WARNING: Could not find zone prabhari row in Fixed file for booths: {missing_in_fixed}")
    
    # =============================================
    # STEP 4: Save
    # =============================================
    print(f"\n[STEP 4] Saving to {fixed_file}...")
    try:
        wb_fix.save(fixed_file)
        print(f"SUCCESS! Updated {updated_name} names and {updated_mobile} mobile numbers.")
    except PermissionError:
        print(f"CRITICAL ERROR: Permission denied. Please close the file manually and re-run.")

if __name__ == '__main__':
    migrate_zone_prabhari_full()
