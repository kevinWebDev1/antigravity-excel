import openpyxl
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

def extract_member_1(file_path, is_og=False):
    print(f"Reading {file_path}...")
    warnings.simplefilter("ignore")
    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb.worksheets[0]
    
    booths = {}
    current_booth = None
    
    for row in range(1, ws.max_row + 1):
        val1 = str(ws.cell(row=row, column=1).value or "").strip()
        val2 = str(ws.cell(row=row, column=2).value or "").strip()
        
        # Detect booth number
        if "बूथ का नम्बर" in val1:
            # Usually format is "बूथ का नम्बर - 01" or similar
            match = re.search(r'\d+', val1)
            if match:
                current_booth = match.group(0).lstrip('0') or '0'
        
        # Detect member 1
        if current_booth and val1 == "1":
            # Member name is usually in column 2
            name = val2
            if is_og:
                # Convert KrutiDev to Unicode
                name = kruti_to_unicode(name)
            
            # Clean up the name for comparison
            name = name.strip()
            # Store the first member for this booth
            if current_booth not in booths:
                booths[current_booth] = name
                current_booth = None # wait for next booth
                
    return booths

def compare():
    og_file = "बूथ कमेटी OG.xlsx"
    fixed_file = "बूथ कमेटी Test - Fixed.xlsx"
    
    og_booths = extract_member_1(og_file, is_og=True)
    fixed_booths = extract_member_1(fixed_file, is_og=False)
    
    print(f"\nFound {len(og_booths)} booths in OG file.")
    print(f"Found {len(fixed_booths)} booths in Fixed file.\n")
    
    mismatches = []
    missing_in_fixed = []
    
    for booth_num, og_name in og_booths.items():
        if booth_num not in fixed_booths:
            missing_in_fixed.append(booth_num)
            continue
            
        fixed_name = fixed_booths[booth_num]
        
        # Compare names (ignoring case, extra spaces, etc.)
        # Sometimes there might be slight differences, so let's do a strict match first
        # and maybe a normalized match if needed.
        og_norm = re.sub(r'\s+', '', og_name)
        fixed_norm = re.sub(r'\s+', '', fixed_name)
        
        if og_norm != fixed_norm:
            mismatches.append((booth_num, og_name, fixed_name))
            
    if missing_in_fixed:
        print(f"Booths completely missing in Fixed file: {missing_in_fixed}\n")
        
    print(f"Found {len(mismatches)} booths with mismatches for member 1:\n")
    print(f"{'Booth #':<10} | {'OG Name':<30} | {'Fixed Name':<30}")
    print("-" * 75)
    for booth, og_name, fixed_name in mismatches:
        print(f"{booth:<10} | {og_name[:28]:<30} | {fixed_name[:28]:<30}")

if __name__ == '__main__':
    compare()
