import openpyxl

def peek_fixed():
    file_path = "158 sandi सेक्टर प्रभारी 25 - Fixed.xlsx"
    print(f"Loading {file_path}...")
    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb.worksheets[0]
    
    for row in range(1, 10):
        row_data = []
        for col in range(1, min(ws.max_column + 1, 15)):
            val = ws.cell(row=row, column=col).value
            row_data.append(str(val) if val is not None else "")
        if any(row_data):
            print(f"Row {row}: {row_data}")

if __name__ == '__main__':
    peek_fixed()
