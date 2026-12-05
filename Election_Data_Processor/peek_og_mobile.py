import openpyxl

def peek_og_mobile():
    file_path = "बूथ कमेटी og.xlsx"
    print(f"Loading {file_path}...")
    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb.worksheets[0]
    
    found = 0
    for row in range(1, ws.max_row + 1):
        val1 = str(ws.cell(row=row, column=1).value or "").strip()
        if "tksu çHkkjh" in val1:
            val6 = str(ws.cell(row=row, column=6).value or "").strip()
            print(f"Row {row} Col 1: {val1}")
            print(f"Row {row} Col 6: {val6}")
            found += 1
            if found >= 5:
                break

if __name__ == '__main__':
    peek_og_mobile()
