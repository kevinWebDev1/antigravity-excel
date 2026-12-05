import pandas as pd

data = []
current_sector = ""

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
सेक्टर 30: थोक काबूलपुर (Thok Kabulpur)
Booth 267 — हुसैनपुर प्रा०वि०
Booth 268 — हुसैनपुर प्रा०वि०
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

for line in text_data.strip().split('\n'):
    line = line.strip()
    if not line:
        continue
    if line.startswith("सेक्टर"):
        current_sector = line
    elif line.startswith("Booth"):
        # Handles lines like "Booth 244 — कसमंडी 1 प्रा०वि०"
        parts = line.split(" — ")
        booth_no = parts[0].replace("Booth", "").strip()
        booth_name = parts[1].strip() if len(parts) > 1 else ""
        data.append({
            "Sector": current_sector,
            "Booth Number": int(booth_no) if booth_no.isdigit() else booth_no,
            "Booth Name": booth_name
        })

df = pd.DataFrame(data)

# Save to Excel and adjust column widths
out_file = "D:/Projects/Antigravity Excel/Election_Data_Processor/New Data/Missing_Caste_Data_Booths.xlsx"
with pd.ExcelWriter(out_file, engine='openpyxl') as writer:
    df.to_excel(writer, index=False, sheet_name='Missing Booths')
    worksheet = writer.sheets['Missing Booths']
    worksheet.column_dimensions['A'].width = 30
    worksheet.column_dimensions['B'].width = 15
    worksheet.column_dimensions['C'].width = 35

print(f"File successfully generated: {out_file}")
