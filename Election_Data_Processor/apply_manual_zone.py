import openpyxl
import re

def extract_booth_number(text):
    match = re.search(r'(\d+)', text)
    return int(match.group(1)) if match else None

def set_cell_value(ws, row, col, value):
    cell = ws.cell(row=row, column=col)
    if type(cell).__name__ == 'MergedCell':
        for merged_range in ws.merged_cells.ranges:
            if cell.coordinate in merged_range:
                ws.cell(row=merged_range.min_row, column=merged_range.min_col).value = value
                return
    else:
        cell.value = value

def get_cell_value(ws, row, col):
    cell = ws.cell(row=row, column=col)
    if type(cell).__name__ == 'MergedCell':
        for merged_range in ws.merged_cells.ranges:
            if cell.coordinate in merged_range:
                return str(ws.cell(row=merged_range.min_row, column=merged_range.min_col).value or "").strip()
        return ""
    return str(cell.value or "").strip()

def apply_zone_prabhari_manual():
    fixed_file = "बूथ कमेटी Test - Fixed.xlsx"
    import warnings
    warnings.simplefilter("ignore")
    
    mapping = {
        "जयराम वर्मा": {
            "mobile": "9918779136",
            "ranges": [(180, 187), (396, 411), (369, 370), (380, 395), (365, 379), (353, 359)]
        },
        "राकेश यादव": {
            "mobile": "9453049796",
            "ranges": [(214, 222), (223, 229), (230, 243), (347, 352)]
        },
        "रामसागर सैनी": {
            "mobile": "8853943233",
            "ranges": [(266, 272), (278, 279), (274, 277), (280, 286), (287, 300), (301, 306), (307, 320)]
        },
        "महेंद्र वर्मा": {
            "mobile": "9935074085",
            "ranges": [(261, 265), (273, 273), (321, 327), (361, 364), (244, 249), (250, 255), (328, 330), (335, 336), (343, 346), (256, 260), (331, 334)]
        }
    }
    
    # Expand ranges into a flat dictionary
    booth_to_prabhari = {}
    for name, data in mapping.items():
        mobile = data["mobile"]
        for r in data["ranges"]:
            start, end = r
            for booth in range(start, end + 1):
                booth_to_prabhari[booth] = {"name": name, "mobile": mobile}
                
    print(f"Total booths to update from manual lists: {len(booth_to_prabhari)}")
    
    print(f"Loading {fixed_file}...")
    wb_fix = openpyxl.load_workbook(fixed_file)
    ws_fix = wb_fix.worksheets[0]
    
    updated_count = 0
    current_booth_no = None
    
    for row in range(1, ws_fix.max_row + 1):
        val1 = get_cell_value(ws_fix, row, 1)
        
        if "बूथ का नम्बर" in val1:
            current_booth_no = extract_booth_number(val1)
            
        if "जोन प्रभारी का नाम" in val1 and current_booth_no:
            if current_booth_no in booth_to_prabhari:
                data = booth_to_prabhari[current_booth_no]
                new_name = f"जोन प्रभारी का नाम - {data['name']}"
                set_cell_value(ws_fix, row, 1, new_name)
                
                new_mobile = f"मोबाइल नम्बर – {data['mobile']}"
                set_cell_value(ws_fix, row, 6, new_mobile)
                
                updated_count += 1
                
    print(f"Saving to {fixed_file}...")
    try:
        wb_fix.save(fixed_file)
        print(f"SUCCESS! Updated {updated_count} Zone Prabhari entries based on the manual list.")
    except PermissionError:
        print("CRITICAL ERROR: Please close the Fixed file in Excel and re-run!")

if __name__ == '__main__':
    apply_zone_prabhari_manual()
