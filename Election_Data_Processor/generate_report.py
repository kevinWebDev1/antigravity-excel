import openpyxl
import re
import kruti2uni
import warnings

def kruti_to_unicode(text):
    if not isinstance(text, str): return text
    try:
        res = kruti2uni.kru2uni(text)
        if isinstance(res, bytes):
            return res.decode('utf-8').strip()
        return res.strip()
    except:
        return text

def is_unicode_hindi(text):
    return any('\u0900' <= char <= '\u097F' for char in text)

def generate_report():
    warnings.simplefilter("ignore")
    
    # Load Master
    wb_master = openpyxl.load_workbook("Booth Prabhari 40.xlsx", data_only=True)
    ws_master = wb_master.worksheets[0]
    master_data = {}
    for row in range(1, ws_master.max_row + 1):
        b = str(ws_master.cell(row=row, column=2).value or "").strip()
        n = str(ws_master.cell(row=row, column=4).value or "").strip()
        m = str(ws_master.cell(row=row, column=5).value or "").strip()
        if b.isdigit():
            name_uni = kruti_to_unicode(n) if (not is_unicode_hindi(n) and re.search(r'[a-zA-Z]', n)) else n
            master_data[str(int(b))] = {'name': name_uni, 'mobile': m.replace('.0', '')}

    # Load Target
    wb_target = openpyxl.load_workbook("Booth Sadasya 10 (primary).xlsx")
    ws_target = wb_target.worksheets[0]
    
    current_booth = None
    report_lines = []
    report_lines.append("| Booth # | Old Name (Overwritten) | Old Mobile | New Name (From Master) | New Mobile |")
    report_lines.append("|---------|------------------------|------------|------------------------|------------|")
    
    for row in range(1, ws_target.max_row + 1):
        val1 = str(ws_target.cell(row=row, column=1).value or "").strip()
        if "cwFk dk uEcj" in val1 or "बूथ का नम्बर" in val1:
            match = re.search(r'\d+', val1)
            if match:
                current_booth = str(int(match.group(0)))
                
        if current_booth and val1 == "1":
            cell_name = str(ws_target.cell(row=row, column=2).value or "").strip()
            cell_mobile = str(ws_target.cell(row=row, column=7).value or "").strip().replace('.0', '')
            
            if current_booth in master_data:
                master = master_data[current_booth]
                
                curr_name_uni = kruti_to_unicode(cell_name) if (not is_unicode_hindi(cell_name) and re.search(r'[a-zA-Z]', cell_name)) else cell_name
                
                if re.sub(r'\s+', '', curr_name_uni) != re.sub(r'\s+', '', master['name']) or cell_mobile != master['mobile']:
                    report_lines.append(f"| {current_booth} | {curr_name_uni} | {cell_mobile} | {master['name']} | {master['mobile']} |")
                    
            current_booth = None

    with open("replaced_people_report.md", "w", encoding="utf-8") as f:
        f.write("\n".join(report_lines))
        
    print(f"Report generated with {len(report_lines) - 2} entries.")

if __name__ == '__main__':
    generate_report()
