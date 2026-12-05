import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side
from openpyxl.worksheet.pagebreak import Break, RowBreak
import copy

def replicate_section1_format():
    file_path = "158 sandi सेक्टर प्रभारी 25 - Fixed.xlsx"
    print(f"Loading {file_path}...")
    wb = openpyxl.load_workbook(file_path)
    sheet = wb.worksheets[0]
    
    # === TEMPLATE FROM SECTION 1 ===
    # Row 1-4: Header rows (merged A:I, Calibri 16, center/center, thin borders, height=30)
    # Row 5:   Table header (Calibri 16, center/center, wrap=True, thin borders, height=39.95)
    # Row 6-9: Data rows (Calibri 16 for col 1,8; Cambria 16 for col 2-7,9, center/center, wrap=True, borders, height=26.45)
    #          Col 7,8: number_format='0'
    # Row 10:  Footer line 1 - "ऊषा वर्मा" in Col 7, Cambria 14, right-aligned, height=31.5, no borders on cols 1-6
    # Row 11:  Footer line 2 - "पूर्व सांसद हरदोई" in Col 7, Cambria 14, right-aligned, height=23.25
    # Row 12:  Footer line 3 - "प्रत्याषी 158 साण्डी" in Col 7, Cambria 14, right-aligned, height=23.25
    
    thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), 
                         top=Side(style='thin'), bottom=Side(style='thin'))
    no_border = Border()
    
    font_header = Font(name='Calibri', size=16, bold=False)
    font_table_header = Font(name='Calibri', size=16, bold=False)
    font_data_calibri = Font(name='Calibri', size=16, bold=False)
    font_data_cambria = Font(name='Cambria', size=16, bold=False)
    font_footer = Font(name='Cambria', size=14, bold=False)
    
    align_center = Alignment(horizontal='center', vertical='center', wrap_text=True)
    align_footer = Alignment(horizontal='right', vertical='center')
    
    # Find all section starts
    section_starts = []
    for row in range(1, sheet.max_row + 1):
        valA = str(sheet.cell(row=row, column=1).value or "").strip()
        if "समाज वादी पार्टी" in valA:
            section_starts.append(row)
    
    print(f"Found {len(section_starts)} sections at rows: {section_starts}")
    
    # Skip section 1 (already perfect), format sections 2-8
    for idx in range(1, len(section_starts)):
        start = section_starts[idx]
        end = section_starts[idx+1] - 1 if idx + 1 < len(section_starts) else sheet.max_row
        
        print(f"\nFormatting Section {idx+1} (rows {start}-{end})...")
        
        # --- HEADER ROWS (4 rows from start) ---
        for r in range(start, start + 4):
            sheet.row_dimensions[r].height = 30
            cell_A = sheet.cell(row=r, column=1)
            cell_A.font = font_header
            cell_A.alignment = align_center
            for col in range(1, 10):
                sheet.cell(row=r, column=col).border = thin_border
        
        # --- TABLE HEADER ROW (start + 4) ---
        table_header_row = start + 4
        sheet.row_dimensions[table_header_row].height = 39.95
        for col in range(1, 10):
            c = sheet.cell(row=table_header_row, column=col)
            c.font = font_table_header
            c.alignment = align_center
            c.border = thin_border
            if col == 7 or col == 8:
                c.number_format = '0'
        
        # --- DATA ROWS (start+5 to end-3) ---
        data_start = start + 5
        data_end = end - 3  # last 3 rows are footer
        
        for r in range(data_start, data_end + 1):
            sheet.row_dimensions[r].height = 26.45
            for col in range(1, 10):
                c = sheet.cell(row=r, column=col)
                # Col 1 and 8 use Calibri, rest use Cambria (matching Section 1 pattern)
                if col == 1 or col == 8:
                    c.font = font_data_calibri
                else:
                    c.font = font_data_cambria
                c.alignment = align_center
                c.border = thin_border
                if col == 7 or col == 8:
                    c.number_format = '0'
        
        # --- FOOTER ROWS (last 3 rows) ---
        footer1 = end - 2  # ऊषा वर्मा
        footer2 = end - 1  # पूर्व सांसद हरदोई
        footer3 = end      # प्रत्याषी 158 साण्डी
        
        sheet.row_dimensions[footer1].height = 31.5
        sheet.row_dimensions[footer2].height = 23.25
        sheet.row_dimensions[footer3].height = 23.25
        
        for fr in [footer1, footer2, footer3]:
            for col in range(1, 10):
                c = sheet.cell(row=fr, column=col)
                if col < 7:
                    c.font = Font(name='Calibri', size=11, bold=False)
                    c.border = no_border
                    c.alignment = Alignment()
                else:
                    c.font = font_footer
                    c.alignment = align_footer
                    c.border = thin_border
        
        # Add page break before this section
        try:
            sheet.row_breaks.append(Break(id=start - 1))
        except Exception:
            pass
    
    # Set print area
    sheet.print_area = f"A1:I{sheet.max_row}"
    
    print(f"\nSaving to {file_path}...")
    try:
        wb.save(file_path)
        print("Success! All sections now match Section 1 formatting.")
    except PermissionError:
        print("CRITICAL ERROR: Please close the file in Excel and re-run!")

if __name__ == '__main__':
    replicate_section1_format()
