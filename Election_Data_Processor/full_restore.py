import openpyxl
import re
import shutil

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

def full_restore_and_update():
    copy_file = "बूथ कमेटी Test - Fixed - Copy.xlsx"
    fixed_file = "बूथ कमेटी Test - Fixed.xlsx"
    og_file = "बूथ कमेटी og.xlsx"
    
    import warnings
    warnings.simplefilter("ignore")
    
    # =============================================
    # STEP 1: Restore from backup
    # =============================================
    print("[STEP 1] Restoring Fixed file from backup copy...")
    shutil.copy2(copy_file, fixed_file)
    print("   Restored successfully.")
    
    # =============================================
    # STEP 2: Extract zone prabhari data from OG file (by booth number)
    # =============================================
    print("[STEP 2] Scanning OG file for zone prabhari data...")
    wb_og = openpyxl.load_workbook(og_file, data_only=True)
    ws_og = wb_og.worksheets[0]
    
    og_zone_data = {}  # booth_number -> { name, mobile }
    current_booth_no = None
    
    for row in range(1, ws_og.max_row + 1):
        val1 = get_cell_value(ws_og, row, 1)
        
        if "cwFk dk uEcj" in val1 or "बूथ का नम्बर" in val1:
            current_booth_no = extract_booth_number(val1)
            
        if "tksu çHkkjh" in val1 and current_booth_no:
            name_part = ""
            if "&" in val1:
                name_part = val1.split("&", 1)[1].strip()
            
            val6 = get_cell_value(ws_og, row, 6)
            digits = re.sub(r'\D', '', val6)
            
            if name_part:
                og_zone_data[current_booth_no] = {
                    "name": name_part,
                    "mobile": digits if digits else ""
                }
    
    print(f"   Found zone prabhari data for {len(og_zone_data)} booths.")
    
    # =============================================
    # STEP 3: Process Fixed file - Sheet1 only
    # =============================================
    print("[STEP 3] Processing Fixed file (Sheet1 only)...")
    wb_fix = openpyxl.load_workbook(fixed_file)
    ws_fix = wb_fix.worksheets[0]  # Sheet1 only
    
    in_members_table = False
    current_booth_no = None
    prabhari_row = None
    zone_row = None
    
    booth_prabhari_updated = 0
    zone_prabhari_updated = 0
    
    for row in range(1, ws_fix.max_row + 1):
        val1 = get_cell_value(ws_fix, row, 1)
        
        # Detect new booth section
        if "बूथ कमेटी" in val1:
            in_members_table = False
            prabhari_row = None
            zone_row = None
        
        # Extract booth number
        if "बूथ का नम्बर" in val1:
            current_booth_no = extract_booth_number(val1)
        
        # Detect zone prabhari row
        if "जोन प्रभारी का नाम" in val1:
            zone_row = row
            
            # Apply zone prabhari from OG if available
            if current_booth_no and current_booth_no in og_zone_data:
                data = og_zone_data[current_booth_no]
                new_name = f"जोन प्रभारी का नाम - {data['name']}"
                set_cell_value(ws_fix, row, 1, new_name)
                
                if data['mobile']:
                    new_mobile = f"मोबाइल नम्बर – {data['mobile']}"
                    set_cell_value(ws_fix, row, 6, new_mobile)
                
                zone_prabhari_updated += 1
        
        # Detect booth prabhari row
        if "बूथ प्रभारी का नाम" in val1:
            prabhari_row = row
        
        # Detect table header
        if val1 == "क्र०सं०" or val1 == "क्र0सं0":
            in_members_table = True
        
        # Detect member S.No 1 -> update booth prabhari
        elif in_members_table and val1 == "1":
            member_name = get_cell_value(ws_fix, row, 2)
            member_mobile = get_cell_value(ws_fix, row, 6)
            
            # Clean up mobile (remove .0 if float)
            if member_mobile.endswith(".0"):
                member_mobile = member_mobile[:-2]
            
            if prabhari_row is not None and member_name:
                new_name = f"बूथ प्रभारी का नाम - {member_name}"
                set_cell_value(ws_fix, prabhari_row, 1, new_name)
                
                if member_mobile:
                    new_mobile = f"मोबाइल नम्बर – {member_mobile}"
                    set_cell_value(ws_fix, prabhari_row, 6, new_mobile)
                
                booth_prabhari_updated += 1
            
            in_members_table = False  # Done with this booth's members
    
    # =============================================
    # STEP 4: Save
    # =============================================
    print(f"\n[STEP 4] Saving to {fixed_file}...")
    try:
        wb_fix.save(fixed_file)
        print(f"\n=== SUMMARY ===")
        print(f"Booth Prabhari updated: {booth_prabhari_updated} (name + mobile from S.No 1)")
        print(f"Zone Prabhari updated: {zone_prabhari_updated} (name + mobile from OG file)")
        print("ALL DONE!")
    except PermissionError:
        print("CRITICAL ERROR: Please close the Fixed file in Excel and re-run!")

if __name__ == '__main__':
    full_restore_and_update()
