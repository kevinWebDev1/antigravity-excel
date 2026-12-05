import openpyxl
import warnings

def peek():
    file_path = "158 sandi सेक्टर प्रभारी 25 og.xlsx"
    print(f"Loading {file_path}...")
    warnings.simplefilter("ignore")
    wb = openpyxl.load_workbook(file_path, data_only=True)
    ws = wb.worksheets[0]
    
    print(f"Total rows: {ws.max_row}, Total cols: {ws.max_column}")
    
    for row in range(1, 30):
        row_data = []
        for col in range(1, min(ws.max_column + 1, 15)):
            val = ws.cell(row=row, column=col).value
            row_data.append(str(val) if val is not None else "")
        # Only print non-empty rows for brevity
        if any(row_data):
            print(f"Row {row}: {row_data}")

if __name__ == '__main__':
    peek()
