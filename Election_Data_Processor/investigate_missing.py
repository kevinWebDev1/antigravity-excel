import openpyxl
import re

def investigate():
    fixed_file = "बूथ कमेटी Test - Fixed.xlsx"
    import warnings
    warnings.simplefilter("ignore")
    
    wb = openpyxl.load_workbook(fixed_file, data_only=True)
    ws = wb.worksheets[0]
    
    missing_booths = ['43','44','45','46','47','48','49','50','51','52','53','54','55','56','57','58','59','136','152','168','210']
    
    current_booth_no = None
    booth_rows = {}
    
    for row in range(1, ws.max_row + 1):
        val1 = str(ws.cell(row=row, column=1).value or "").strip()
        
        if "बूथ का नम्बर" in val1:
            match = re.search(r'(\d+)', val1)
            if match:
                current_booth_no = match.group(1)
                booth_rows[current_booth_no] = {"booth_row": row, "booth_text": val1}
        
        if current_booth_no in missing_booths:
            if "जोन प्रभारी" in val1 or "जोन" in val1 or "प्रभारी" in val1:
                print(f"Booth {current_booth_no} Row {row}: '{val1}'")
                booth_rows[current_booth_no]["zone_row"] = row
                booth_rows[current_booth_no]["zone_text"] = val1
    
    print("\n=== Summary for missing booths ===")
    for b in missing_booths:
        if b in booth_rows:
            info = booth_rows[b]
            has_zone = "zone_row" in info
            print(f"Booth {b}: Found at row {info['booth_row']} | Text: '{info['booth_text']}' | Has zone row: {has_zone}")
            if not has_zone:
                # Print 3 rows after booth row to see what's there
                print(f"  Next rows after booth header:")
                for r in range(info['booth_row']+1, info['booth_row']+6):
                    v = str(ws.cell(row=r, column=1).value or "").strip()
                    print(f"    Row {r}: '{v}'")
        else:
            print(f"Booth {b}: NOT FOUND in Fixed file at all!")

if __name__ == '__main__':
    investigate()
