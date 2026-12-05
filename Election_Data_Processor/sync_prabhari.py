import openpyxl
from openpyxl.styles import Font
import re
import kruti2uni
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

def is_unicode_hindi(text):
    # Check if there are Devanagari characters in the text
    return any('\u0900' <= char <= '\u097F' for char in text)

def load_master_data(file_path):
    print(f"Loading master data from {file_path}...")
    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb.worksheets[0]
    
    master_data = {}
    
    # In Booth Prabhari 40.xlsx:
    # Col B: Booth Number
    # Col D: Prabhari Name
    # Col E: Mobile Number
    for row in range(1, ws.max_row + 1):
        booth_num_raw = str(ws.cell(row=row, column=2).value or "").strip()
        name_raw = str(ws.cell(row=row, column=4).value or "").strip()
        mobile_raw = str(ws.cell(row=row, column=5).value or "").strip()
        
        if booth_num_raw.isdigit():
            booth_num = str(int(booth_num_raw))  # clean up '01' to '1'
            
            # Convert name to Unicode if it's KrutiDev
            if not is_unicode_hindi(name_raw) and re.search(r'[a-zA-Z]', name_raw):
                name_uni = kruti_to_unicode(name_raw)
            else:
                name_uni = name_raw
                
            mobile = mobile_raw.replace('.0', '') if mobile_raw else ""
            
            master_data[booth_num] = {
                'name': name_uni,
                'mobile': mobile
            }
            
    print(f"  Loaded {len(master_data)} booths from master.")
    return master_data

def sync_sadasya_file(file_path, master_data):
    print(f"\nProcessing {file_path}...")
    wb = openpyxl.load_workbook(file_path)
    ws = wb.worksheets[0]
    
    current_booth = None
    changes_made = 0
    font_unicode = Font(name='Calibri', size=14)
    
    for row in range(1, ws.max_row + 1):
        val1 = str(ws.cell(row=row, column=1).value or "").strip()
        val2 = str(ws.cell(row=row, column=2).value or "").strip()
        
        # Detect booth number from headers like "cwFk dk uEcj & 1" (KrutiDev) or "बूथ का नम्बर - 1"
        if "cwFk dk uEcj" in val1 or "बूथ का नम्बर" in val1:
            match = re.search(r'\d+', val1)
            if match:
                current_booth = str(int(match.group(0)))
                
        # Look for Member 1 of the current booth
        if current_booth and val1 == "1":
            # Column B is Name, Column D is Designation, Column G is Mobile
            cell_name = ws.cell(row=row, column=2)
            cell_desig = ws.cell(row=row, column=4)
            cell_mobile = ws.cell(row=row, column=7)
            
            # 1. Fix Designation (ensure it says Prabhari)
            current_desig = str(cell_desig.value or "").strip()
            # If it's already "प्रभारी" or "izHkkjh", we might not need to touch it, but let's enforce
            if current_desig not in ["प्रभारी", "izHkkjh"]:
                # If current text is in KrutiDev (e.g. 'lnL;'), replace with KrutiDev 'izHkkjh'
                if re.search(r'[a-zA-Z]', current_desig) and not is_unicode_hindi(current_desig):
                    cell_desig.value = "izHkkjh"
                else:
                    cell_desig.value = "प्रभारी"
                changes_made += 1
                
            # 2. Check and Sync Name & Mobile from Master
            if current_booth in master_data:
                master = master_data[current_booth]
                
                # Convert current name to Unicode to compare
                curr_name_raw = str(cell_name.value or "").strip()
                if not is_unicode_hindi(curr_name_raw) and re.search(r'[a-zA-Z]', curr_name_raw):
                    curr_name_uni = kruti_to_unicode(curr_name_raw)
                else:
                    curr_name_uni = curr_name_raw
                    
                curr_mobile = str(cell_mobile.value or "").strip().replace('.0', '')
                
                # Normalize names for comparison (remove spaces)
                if re.sub(r'\s+', '', curr_name_uni) != re.sub(r'\s+', '', master['name']) or curr_mobile != master['mobile']:
                    print(f"  Booth {current_booth} Mismatch:")
                    print(f"    Target -> Name: {curr_name_uni}, Mobile: {curr_mobile}")
                    print(f"    Master -> Name: {master['name']}, Mobile: {master['mobile']}")
                    
                    # Update Target with Master Data in Unicode
                    cell_name.value = master['name']
                    cell_name.font = font_unicode
                    
                    cell_mobile.value = master['mobile']
                    cell_mobile.font = font_unicode
                    
                    changes_made += 1
            else:
                print(f"  Warning: Booth {current_booth} not found in master data.")
                
            # Reset current_booth to wait for the next booth header
            current_booth = None
            
    if changes_made > 0:
        save_path = "Booth Sadasya 10 (primary) - Synced.xlsx"
        print(f"\nMade {changes_made} updates. Saving to {save_path}...")
        try:
            wb.save(save_path)
            print("Success!")
        except Exception as e:
            print(f"Failed to save: {e}")
    else:
        print("\nAll booths are perfectly matched and have the correct 'Prabhari' designation. No changes needed.")

if __name__ == '__main__':
    warnings.simplefilter("ignore")
    master = load_master_data("Booth Prabhari 40.xlsx")
    sync_sadasya_file("Booth Sadasya 10 (primary).xlsx", master)
