import openpyxl

def update_booth_prabhari():
    file_path = "बूथ कमेटी Test - Fixed.xlsx"
    print(f"Loading {file_path}...")
    wb = openpyxl.load_workbook(file_path)
    ws = wb.worksheets[0]
    
    booth_count = 0
    in_members_table = False
    prabhari_row_idx = None
    
    for row in range(1, ws.max_row + 1):
        val0 = ws.cell(row=row, column=1).value
        val0_str = str(val0).strip() if val0 else ""
        
        if "बूथ कमेटी" in val0_str:
            in_members_table = False
            prabhari_row_idx = None
            booth_count += 1
                
        if "बूथ प्रभारी का नाम" in val0_str:
            prabhari_row_idx = row
            
        if val0_str == "क्र०सं०" or val0_str == "क्र0सं0":
            in_members_table = True
            
        elif in_members_table and val0_str == "1":
            member_name = ws.cell(row=row, column=2).value
            member_name_str = str(member_name).strip() if member_name else ""
            
            member_mobile = ws.cell(row=row, column=6).value
            member_mobile_str = str(member_mobile).strip() if member_mobile else ""
            
            # Remove '.0' if read as float
            if member_mobile_str.endswith(".0"):
                member_mobile_str = member_mobile_str[:-2]
            
            if prabhari_row_idx is not None:
                new_name_val = f"बूथ प्रभारी का नाम - {member_name_str}"
                ws.cell(row=prabhari_row_idx, column=1).value = new_name_val
                
                # Mobile number is in column 6
                new_mobile_val = f"मोबाइल नम्बर – {member_mobile_str}"
                ws.cell(row=prabhari_row_idx, column=6).value = new_mobile_val
                
                print(f"Booth {booth_count}: {new_name_val} | {new_mobile_val}")
                
            in_members_table = False 
            
    print(f"Saving to {file_path}...")
    wb.save(file_path)
    print(f"Successfully processed {booth_count} booths.")

if __name__ == '__main__':
    update_booth_prabhari()
