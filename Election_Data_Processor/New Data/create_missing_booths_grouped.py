import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side

text_data = """
सेक्टर 26: कसमंडी (Kasmandi)
Booth 244 — कसमंडी 1 प्रा०वि०
Booth 245 — कसमंडी 2 प्रा०वि०
Booth 246 — समरेहटा 1 सं०वि०वि०
Booth 247 — समरेहटा 2 सं०वि०वि०
Booth 248 — थोकमां/खौ प्रा०वि०
Booth 249 — थोकमां/खौ खास प्रा०वि०
सेक्टर 27: विक्टोरियागंज (Victoria Ganj)
Booth 250 — विक्टोरियागंज 1 जू०हा०स्कू०
Booth 251 — विक्टोरियागंज 2 जू०हा०स्कू०
Booth 252 — विक्टोरियागंज 3 प्रा०वि०
Booth 253 — विक्टोरियागंज 4 प्रा०वि०
Booth 254 — कोड़वा 1 प्रा०वि०
Booth 255 — कोड़वा 2 प्रा०वि०
Booth 328 — जासू 1 प्रा०वि०
Booth 329 — जासू 2 प्रा०वि०
Booth 330 — निही प्रा०वि०
Booth 335 — धिरजाखेड़ा 1 प्रा०वि०
Booth 336 — धिरजाखेड़ा 2 प्रा०वि०
सेक्टर 31: अहिरोरी (Ahirori)
Booth 274 — अहिरी खास 1 सं०वि०वि०
Booth 275 — अहिरी खास 2 सं०वि०वि०
Booth 276 — अहिरी खास 3 सं०वि०वि०
Booth 277 — अहिरी खास 4 सं०वि०वि०
Booth 280 — अहिरौरी 1 पू०मा०वि०
Booth 281 — अहिरौरी 2 पू०मा०वि०
Booth 282 — अहिरौरी 3 जू०हा०स्कू०
Booth 283 — अहिरौरी 4 जू०हा०स्कू०
Booth 284 — अहिरौरी 5 जू०हा०स्कू०
Booth 285 — अहिरौरी 6 प्रा०वि०
Booth 286 — अहिरौरी 7 प्रा०वि०
सेक्टर 35: बघौली (Baghauli)
Booth 331 — गोपार-1 पंचायत घर
Booth 333 — गोपार प्रा०वि०
Booth 334 — देवगन प्रा०वि०
Booth 337 — बघौली 1 प्रा०वि०
Booth 338 — बघौली 2 प्रा०वि०
Booth 339 — बघौली 3 प्रा०वि०
Booth 340 — बघौली 4 प्रा०वि०
Booth 341 — बघौली 5 जू०हा०स्कू०
Booth 342 — बघौली 6 जू०हा०स्कू०
Booth 360 — राव बहादुर 1 प्रा०वि०
Booth 361 — राव बहादुर 2 प्रा०वि०
Booth 362 — लोधी 1 प्रा०वि०
Booth 363 — लोधी 2 प्रा०वि०
Booth 364 — लोधी 3 प्रा०वि०
सेक्टर 38: पहुतेरा (Pahutera)
Booth 365 — भेलावा प्रा०वि०
Booth 366 — भेलावाँ प्रा०वि०
Booth 367 — मतुआ प्रा०वि०
Booth 368 — बन्नापुर प्रा०वि०
Booth 371 — सहोरिया बुजुर्ग 1 प्रा०वि०
Booth 372 — सहोरिया बुजुर्ग 2 प्रा०वि०
Booth 373 — सहोरिया बुजुर्ग 3 प्रा०वि०
Booth 374 — पहुतेरा 1 जू०हा०स्कू०
Booth 375 — पहुतेरा 2 जू०हा०स्कू०
Booth 376 — पहुतेरा प्रा०वि०
Booth 377 — पहुतेरा प्रा०वि०
Booth 378 — अछामऊ 1 प्रा०वि०
Booth 379 — अछामऊ 2 प्रा०वि०
"""

data = {}
current_sector = ""

for line in text_data.strip().split('\n'):
    line = line.strip()
    if not line:
        continue
    if line.startswith("सेक्टर"):
        sec_num = line.split(":")[0].strip()
        current_sector = sec_num
        data[current_sector] = []
    elif line.startswith("Booth"):
        parts = line.split(" — ")
        booth_no = parts[0].replace("Booth", "").strip()
        booth_name = parts[1].strip() if len(parts) > 1 else ""
        data[current_sector].append({
            "Booth Number": int(booth_no) if booth_no.isdigit() else booth_no,
            "Booth Name": booth_name
        })

out_file = "D:/Projects/Antigravity Excel/Election_Data_Processor/New Data/Missing_Caste_Data_Booths.xlsx"
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Missing Booths"

ws.column_dimensions['A'].width = 18
ws.column_dimensions['B'].width = 45

font_bold = Font(bold=True)
align_center = Alignment(horizontal='center', vertical='center')
thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), 
                     top=Side(style='thin'), bottom=Side(style='thin'))

current_row = 1

for sector, booths in data.items():
    ws.merge_cells(start_row=current_row, start_column=1, end_row=current_row, end_column=2)
    cell = ws.cell(row=current_row, column=1, value=sector)
    cell.font = Font(bold=True, size=14)
    cell.alignment = align_center
    cell.border = thin_border
    ws.cell(row=current_row, column=2).border = thin_border
    current_row += 1
    
    ws.cell(row=current_row, column=1, value="Booth Number").font = font_bold
    ws.cell(row=current_row, column=2, value="Booth Name").font = font_bold
    ws.cell(row=current_row, column=1).alignment = align_center
    ws.cell(row=current_row, column=2).alignment = Alignment(horizontal='center')
    ws.cell(row=current_row, column=1).border = thin_border
    ws.cell(row=current_row, column=2).border = thin_border
    current_row += 1
    
    for booth in booths:
        c1 = ws.cell(row=current_row, column=1, value=booth["Booth Number"])
        c2 = ws.cell(row=current_row, column=2, value=booth["Booth Name"])
        c1.alignment = align_center
        c2.alignment = Alignment(horizontal='left')
        c1.border = thin_border
        c2.border = thin_border
        current_row += 1
        
    current_row += 1

wb.save(out_file)
print(f"File successfully generated at {out_file}")
