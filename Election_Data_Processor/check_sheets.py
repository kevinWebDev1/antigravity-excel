import openpyxl
import re

def check_sheets():
    fixed_file = "बूथ कमेटी Test - Fixed.xlsx"
    import warnings
    warnings.simplefilter("ignore")
    
    wb = openpyxl.load_workbook(fixed_file, data_only=True)
    print(f"Total sheets: {len(wb.sheetnames)}")
    
    for idx, sheet_name in enumerate(wb.sheetnames):
        ws = wb[sheet_name]
        booths = []
        for row in range(1, ws.max_row + 1):
            val = str(ws.cell(row=row, column=1).value or "").strip()
            if "बूथ का नम्बर" in val:
                match = re.search(r'(\d+)', val)
                if match:
                    booths.append(int(match.group(1)))
        
        if booths:
            booths.sort()
            print(f"Sheet {idx} '{sheet_name}': {len(booths)} booths, range {booths[0]}-{booths[-1]}")
            # Check for 43-59
            target = set([43,44,45,46,47,48,49,50,51,52,53,54,55,56,57,58,59,136,152,168,210])
            found = target.intersection(set(booths))
            if found:
                print(f"  -> Contains missing booths: {sorted(found)}")

if __name__ == '__main__':
    check_sheets()
