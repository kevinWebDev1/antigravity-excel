import openpyxl
import warnings

def adjust_file(file_path):
    print(f"Loading {file_path}...")
    warnings.simplefilter("ignore")
    wb = openpyxl.load_workbook(file_path)
    
    # Wider column widths to prevent wrapping and ### errors for font size 16
    col_widths = {
        'A': 6,    # S.No
        'B': 24,   # Zone/Sector No/Name (e.g. "6 विक्टोरियागंज")
        'C': 12,   # Sector/Booth count
        'D': 24,   # Prabhari Name
        'E': 30,   # Address (e.g. "आवास विकास हरदोई")
        'F': 12,   # Caste
        'G': 18,   # Mobile
        'H': 26,   # Aadhaar/Voter ID (e.g. "UP/19/086/672298")
        'I': 18    # Receipt No
    }
    
    for sheet in wb.worksheets:
        if sheet.max_row <= 1:
            continue
            
        print(f"  Adjusting sheet: {sheet.title}")
        
        # Set new column widths
        for col, width in col_widths.items():
            sheet.column_dimensions[col].width = width
            
        # Reset row heights to be uniform
        for row in range(1, sheet.max_row + 1):
            valA = str(sheet.cell(row=row, column=1).value or "").strip()
            
            # Check if it's a data row (digit in col A)
            if valA.isdigit():
                sheet.row_dimensions[row].height = 26.45
            elif any(x in valA for x in ["समाज वादी पार्टी", "विधानसभावार", "विधानसभा का नम्बर", "जोन नं0"]):
                sheet.row_dimensions[row].height = 30
            elif "क्रम सं0" in valA or "क्रम" in valA:
                sheet.row_dimensions[row].height = 39.95
                
    try:
        wb.save(file_path)
        print(f"  Saved {file_path} successfully.")
    except PermissionError:
        print(f"  CRITICAL ERROR: Please close {file_path} in Excel and re-run!")

if __name__ == '__main__':
    adjust_file("158 सांडी जोनल प्रभारी 2025 FIXED.xlsx")
    adjust_file("158 sandi सेक्टर प्रभारी 25 - Fixed.xlsx")
