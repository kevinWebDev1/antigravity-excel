import openpyxl

def inspect_footers():
    file_path = "158 sandi सेक्टर प्रभारी 25 - Fixed.xlsx"
    print(f"Loading {file_path}...")
    wb = openpyxl.load_workbook(file_path)
    
    sheet = wb.worksheets[0]
    
    # Find all sections by looking for "समाज वादी पार्टी" headers
    section_starts = []
    for row in range(1, sheet.max_row + 1):
        valA = str(sheet.cell(row=row, column=1).value or "").strip()
        if "समाज वादी पार्टी" in valA:
            section_starts.append(row)
    
    print(f"Found {len(section_starts)} sections starting at rows: {section_starts}")
    
    # For each section, find the last data row (digit in col A) and show what comes after
    for i, start in enumerate(section_starts):
        end = section_starts[i+1] - 1 if i + 1 < len(section_starts) else sheet.max_row
        
        print(f"\n--- Section {i+1} (rows {start}-{end}) ---")
        # Show last few rows of the section (footer area)
        for row in range(max(start, end - 5), end + 1):
            valA = str(sheet.cell(row=row, column=1).value or "").strip()
            height = sheet.row_dimensions[row].height
            print(f"  Row {row}: height={height}, text='{valA}'")

if __name__ == '__main__':
    inspect_footers()
