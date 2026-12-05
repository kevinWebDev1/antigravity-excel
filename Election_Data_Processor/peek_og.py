import openpyxl

def peek_og():
    file_path = "बूथ कमेटी og.xlsx"
    print(f"Loading {file_path}...")
    wb = openpyxl.load_workbook(file_path)
    ws = wb.worksheets[0]
    
    found = 0
    for row in range(1, ws.max_row + 1):
        val0 = ws.cell(row=row, column=1).value
        val0_str = str(val0).strip() if val0 else ""
        
        if "tksu çHkkjh dk uke" in val0_str or "जोन प्रभारी का नाम" in val0_str:
            # Check if it has a name attached (length > 25 for example, since "tksu çHkkjh dk uke & " is ~20 chars)
            # Actually, let's just print those that aren't exactly "tksu çHkkjh dk uke &"
            if len(val0_str) > 22:
                print(f"Row {row}: {val0_str}")
                found += 1
                if found >= 10:
                    break

if __name__ == '__main__':
    peek_og()
