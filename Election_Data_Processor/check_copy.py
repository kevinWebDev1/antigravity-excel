import openpyxl
import re

def check_copy():
    copy_file = "बूथ कमेटी Test - Fixed - Copy.xlsx"
    import warnings
    warnings.simplefilter("ignore")
    
    wb = openpyxl.load_workbook(copy_file, data_only=True)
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
            full_range = set(range(booths[0], booths[-1] + 1))
            missing = sorted(full_range - set(booths))
            print(f"Sheet {idx} '{sheet_name}': {len(booths)} booths, range {booths[0]}-{booths[-1]}")
            if missing:
                print(f"  Missing: {missing}")
            else:
                print(f"  All booths present!")

if __name__ == '__main__':
    check_copy()
