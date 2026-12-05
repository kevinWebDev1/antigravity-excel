import openpyxl

def peek():
    file_path = "बूथ कमेटी Test - Fixed.xlsx"
    wb = openpyxl.load_workbook(file_path)
    ws = wb.worksheets[0]
    
    for row in range(1, 35):
        row_data = []
        for col in range(1, 8):
            val = ws.cell(row=row, column=col).value
            row_data.append(str(val) if val is not None else "")
        print(f"Row {row}: {row_data}")

if __name__ == '__main__':
    peek()
