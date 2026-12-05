import openpyxl

def verify():
    file_path = "बूथ कमेटी Test - Fixed.xlsx"
    print(f"Loading {file_path}...")
    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb.worksheets[0]
    
    for row in range(1, 35):
        val1 = str(ws.cell(row=row, column=1).value or "").strip()
        val6 = str(ws.cell(row=row, column=6).value or "").strip()
        if "जोन प्रभारी" in val1 or "tksu çHkkjh" in val1:
            print(f"Row {row} Col 1: {val1}")
            print(f"Row {row} Col 6: {val6}")

if __name__ == '__main__':
    verify()
