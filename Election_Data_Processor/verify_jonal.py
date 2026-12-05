import openpyxl

def verify():
    file_path = "158 सांडी जोनल प्रभारी 2025 FIXED.xlsx"
    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb.worksheets[0]
    
    for row in range(1, ws.max_row + 1):
        row_data = []
        for col in range(1, 10):
            val = ws.cell(row=row, column=col).value
            row_data.append(str(val)[:40] if val is not None else "")
        if any(row_data):
            h = ws.row_dimensions[row].height
            print(f"Row {row} (h={h}): {row_data}")

if __name__ == '__main__':
    verify()
