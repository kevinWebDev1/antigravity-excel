import openpyxl
import warnings

def peek():
    file_path = "158 सांडी जोनल प्रभारी 2025 FIXED.xlsx"
    print(f"Loading {file_path}...")
    warnings.simplefilter("ignore")
    wb = openpyxl.load_workbook(file_path, data_only=True)
    
    for sname in wb.sheetnames:
        ws = wb[sname]
        print(f"\n=== Sheet: {sname} (rows={ws.max_row}, cols={ws.max_column}) ===")
        for row in range(1, min(ws.max_row + 1, 40)):
            row_data = []
            for col in range(1, min(ws.max_column + 1, 12)):
                val = ws.cell(row=row, column=col).value
                row_data.append(str(val)[:50] if val is not None else "")
            if any(row_data):
                print(f"Row {row}: {row_data}")

if __name__ == '__main__':
    peek()
