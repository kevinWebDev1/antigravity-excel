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

def process_workbook():
    input_file = "बूथ कमेटी Test - Copy.xlsx"
    output_file = "बूथ कमेटी Test - Fixed.xlsx"
    
    print(f"Loading workbook: {input_file} (this will preserve all formatting)")
    wb = openpyxl.load_workbook(input_file)
    
    # Capture perfect column widths from the first sheet
    source_ws = wb.worksheets[0]
    col_widths = {}
    for col_letter, dim in source_ws.column_dimensions.items():
        if dim.width is not None:
            col_widths[col_letter] = dim.width
            
    for sheet_name in wb.sheetnames:
        print(f"Processing sheet: {sheet_name}")
        ws = wb[sheet_name]
        
        # Apply identical column widths to every sheet
        if ws != source_ws:
            for col_letter, width in col_widths.items():
                ws.column_dimensions[col_letter].width = width
                
        in_members_table = False
        current_section = "metadata"
        block_start_row = 1
        
        for row in range(1, ws.max_row + 1):
            val0 = ws.cell(row=row, column=1).value
            val0_str = str(val0).strip() if val0 else ""
            
            if "बूथ कमेटी" in val0_str:
                in_members_table = False
                current_section = "metadata"
                block_start_row = row
                
            if val0_str == "क्र०सं०" or val0_str == "क्र0सं0":
                in_members_table = True
                current_section = "table_headers"
                
            for col_idx in range(1, ws.max_column + 1):
                cell = ws.cell(row=row, column=col_idx)
                
                # 1. Handle Text Conversion
                if isinstance(cell.value, str):
                    original = cell.value
                    
                    # Prevent scrambling English Voter IDs (Col 7 in members table)
                    if in_members_table and col_idx == 7:
                        pass
                    # Prevent scrambling BLO if it's purely English
                    elif "BLO" in original and not re.search(r'[a-z]', original):
                        pass
                    else:
                        if re.search(r'[a-zA-Z]', original):
                            converted = kruti_to_unicode(original)
                            if original != converted:
                                cell.value = converted
                                
                # 2. Universal Font Formatting
                if cell.value is not None:
                    target_font_name = 'Calibri'
                    target_font_size = 16
                    target_bold = None
                    
                    if current_section == "metadata":
                        row_offset = row - block_start_row
                        if row_offset <= 3:
                            target_font_name = 'Cambria'
                            target_font_size = 16
                            target_bold = True
                        else:
                            target_font_name = 'Calibri'
                            target_font_size = 16
                            target_bold = None
                    elif current_section == "table_headers":
                        target_font_name = 'Cambria'
                        target_font_size = 14
                        target_bold = True
                    elif current_section == "members":
                        target_font_name = 'Calibri'
                        target_font_size = 16
                        target_bold = False

                    new_font = copy.copy(cell.font) if cell.font else Font()
                    new_font.name = target_font_name
                    new_font.size = target_font_size
                    if target_bold is not None:
                        new_font.bold = target_bold
                    cell.font = new_font
                    
            # 3. Universal Row Height Formatting
            if current_section == "metadata":
                ws.row_dimensions[row].height = 30.75
            elif current_section == "table_headers" or current_section == "members":
                ws.row_dimensions[row].height = 26.25
                
            # Transition from table_headers to members for the next row
            if current_section == "table_headers":
                current_section = "members"

    print(f"Saving preserved format workbook to: {output_file}")
    wb.save(output_file)
    print("Done!")

if __name__ == "__main__":
    process_workbook()
