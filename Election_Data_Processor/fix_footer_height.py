import openpyxl

def fix_all_footers():
    file_path = "158 sandi सेक्टर प्रभारी 25 - Fixed.xlsx"
    print(f"Loading {file_path}...")
    wb = openpyxl.load_workbook(file_path)
    
    sheet = wb.worksheets[0]
    
    # Find all section starts
    section_starts = []
    for row in range(1, sheet.max_row + 1):
        valA = str(sheet.cell(row=row, column=1).value or "").strip()
        if "समाज वादी पार्टी" in valA:
            section_starts.append(row)
    
    print(f"Found {len(section_starts)} sections at rows: {section_starts}")
    
    # For each section, the last 3 rows before the next section are footer rows
    for i, start in enumerate(section_starts):
        end = section_starts[i+1] - 1 if i + 1 < len(section_starts) else sheet.max_row
        
        # Footer rows: end-2, end-1, end
        footer_row_1 = end - 2  # ऊषा वर्मा -> height 31.5
        footer_row_2 = end - 1  # पूर्व सांसद हरदोई -> height 23.25
        footer_row_3 = end      # प्रत्याशी 158 साण्डी -> height 23.25
        
        print(f"  Section {i+1}: Setting footer rows {footer_row_1}, {footer_row_2}, {footer_row_3}")
        
        sheet.row_dimensions[footer_row_1].height = 31.5
        sheet.row_dimensions[footer_row_2].height = 23.25
        sheet.row_dimensions[footer_row_3].height = 23.25
    
    print(f"\nSaving to {file_path}...")
    try:
        wb.save(file_path)
        print("Success! All footer row heights fixed uniformly.")
    except PermissionError:
        print("CRITICAL ERROR: Please close the file in Excel and re-run!")

if __name__ == '__main__':
    fix_all_footers()
