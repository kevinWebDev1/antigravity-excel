import openpyxl

def fix_header():
    file_path = "158 sandi सेक्टर प्रभारी 25 - Fixed.xlsx"
    print(f"Loading {file_path}...")
    wb = openpyxl.load_workbook(file_path)
    
    for sheet in wb.worksheets:
        for row in range(1, sheet.max_row + 1):
            cell = sheet.cell(row=row, column=8)
            if isinstance(cell.value, str) and "vk/kkj@oksVj vkbZMh" in cell.value:
                cell.value = cell.value.replace("vk/kkj@oksVj vkbZMh", "आधार/वोटर आईडी")
                
    wb.save(file_path)
    print("Fixed header.")

if __name__ == '__main__':
    fix_header()
