import openpyxl
from openpyxl.styles import Font
import copy
import kruti2uni
import re

def kruti_to_unicode(text):
    if not isinstance(text, str): return text
    try:
        res = kruti2uni.kru2uni(text)
        if isinstance(res, bytes):
            return res.decode('utf-8').strip()
        return res.strip()
    except Exception as e:
        return text

def convert_sector_file():
    input_file = "158 sandi सेक्टर प्रभारी 25 og.xlsx"
    output_file = "158 sandi सेक्टर प्रभारी 25 - Fixed.xlsx"
    
    print(f"Loading workbook: {input_file}")
    wb = openpyxl.load_workbook(input_file)
    
    for sheet_name in wb.sheetnames:
        print(f"Processing sheet: {sheet_name}")
        ws = wb[sheet_name]
        
        in_table = False
        
        for row in range(1, ws.max_row + 1):
            val0 = ws.cell(row=row, column=1).value
            val0_str = str(val0).strip() if val0 else ""
            
            if "Øe la0" in val0_str or kruti_to_unicode("Øe la0") in kruti_to_unicode(val0_str):
                in_table = True
                
            # If the row looks like a new Zone header (e.g. Row 20: tksu ua0 2 eyok ...)
            if "tksu ua0" in val0_str:
                in_table = False
                
            for col_idx in range(1, ws.max_column + 1):
                cell = ws.cell(row=row, column=col_idx)
                
                # 1. Handle Text Conversion
                if isinstance(cell.value, str):
                    original = cell.value
                    
                    # Prevent scrambling English Voter IDs (Col 8 in sector table)
                    if in_table and col_idx == 8 and re.search(r'[A-Za-z0-9]', original):
                        # Voter IDs often have english letters like FMN2747343, skip translating them
                        # Wait, what if someone typed a name in Krutidev in Col 8? Unlikely for Voter ID column
                        pass
                    else:
                        if re.search(r'[a-zA-Z]', original):
                            converted = kruti_to_unicode(original)
                            if original != converted:
                                cell.value = converted
                                
                # 2. Universal Font Formatting
                if cell.value is not None:
                    # Just change font name to Calibri or Cambria, keep sizes relatively similar
                    new_font = copy.copy(cell.font) if cell.font else Font()
                    new_font.name = 'Calibri'
                    # Optionally normalize sizes if you want, or just preserve them. 
                    # We'll just preserve sizes for now, only changing font to Calibri.
                    cell.font = new_font

    print(f"Saving preserved format workbook to: {output_file}")
    wb.save(output_file)
    print("Done!")

if __name__ == "__main__":
    convert_sector_file()
