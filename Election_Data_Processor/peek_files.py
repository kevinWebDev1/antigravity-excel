import openpyxl
import warnings

def peek_file(file_path, num_rows=20):
    print(f"\n========================================")
    print(f"File: {file_path}")
    print(f"========================================")
    try:
        warnings.simplefilter("ignore")
        wb = openpyxl.load_workbook(file_path, data_only=True)
        
        for sname in wb.sheetnames:
            ws = wb[sname]
            print(f"\n--- Sheet: {sname} (Max Row: {ws.max_row}, Max Col: {ws.max_column}) ---")
            
            for row in range(1, min(ws.max_row + 1, num_rows + 1)):
                row_data = []
                for col in range(1, min(ws.max_column + 1, 15)):
                    val = ws.cell(row=row, column=col).value
                    # Clean up value for printing
                    if val is not None:
                        val_str = str(val).replace('\n', ' ').strip()
                        row_data.append(val_str[:40])
                    else:
                        row_data.append("")
                        
                # Only print rows that have some data
                if any(row_data):
                    print(f"Row {row:2}: {row_data}")
                    
    except Exception as e:
        print(f"Error reading {file_path}: {e}")

if __name__ == '__main__':
    peek_file("Booth Prabhari 40.xlsx", 25)
    peek_file("Booth Sadasya 10 (primary).xlsx", 25)
