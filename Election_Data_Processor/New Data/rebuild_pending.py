import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side

file_path = "D:/Projects/Antigravity Excel/Election_Data_Processor/New Data/Booth Prabhari 40 - Jaati.xlsx"
print(f"Loading {file_path}...")
wb = openpyxl.load_workbook(file_path)
ws = wb['pending']

base_headers = ['Ø0la0', 'cwFk uEcj']

caste_headers_26 = ['कश्यप', 'कुशवाहा', 'कुर्मी', 'ठाकुर', 'तेली', 'धानुक', 'धोबी', 'नट', 'नाई', 'पाल', 'पासी', 'बढई', 'बनिया', 'ब्राम्हण', 'भुर्जी', 'मुस्लिम', 'यादव', 'रैदास', 'लोहार', 'वाल्मीकि']

# Sector 30 Data
data_267 = {
    'ब्राम्हण': 256, 'रैदास': 97, 'पासी': 127, 'तेली': 8, 'कुम्हार': 12, 'मुस्लिम': 95,
    'कश्यप': 28, 'ठाकुर': 18, 'बढई': 43, 'भुर्जी': 48, 'यादव': 7, 'धोबी': 27,
    'धानुक': 14, 'कुर्मी': 33, 'वाल्मीकि': 11, 'बनिया': 15
}
data_268 = {
    'ब्राम्हण': 38, 'पासी': 552, 'तेली': 127, 'मुस्लिम': 3, 'रैदास': 21, 'लोहार': 21,
    'कुशवाहा': 30, 'नाई': 25, 'बनिया': 3, 'बढई': 3
}

# Sector 27 Data
data_250 = {'पासी': 217, 'रैदास': 58, 'मुस्लिम': 137, 'ठाकुर': 1, 'तेली': 2, 'लोहार': 1, 'धोबी': 1, 'कश्यप': 42, 'बनिया': 21, 'पाल': 9, 'कुशवाहा': 4, 'ब्राम्हण': 16}
data_251 = {'मुस्लिम': 306, 'रैदास': 128, 'पासी': 117, 'कुम्हार': 19, 'बनिया': 21, 'कश्यप': 3, 'नाई': 14, 'तेली': 21, 'बढई': 8, 'कुशवाहा': 87, 'अर्कवंशी': 5, 'पाल': 13, 'धोबी': 23, 'लोहार': 34}
data_252 = {'लोहार': 2, 'तेली': 77, 'रैदास': 118, 'पाल': 51, 'पासी': 190, 'कुशवाहा': 209, 'नाई': 8, 'धानुक': 11, 'अर्कवंशी': 2, 'मुस्लिम': 33, 'बनिया': 8, 'भुर्जी': 2}
data_253 = {'मुस्लिम': 9, 'ब्राम्हण': 1, 'कुशवाहा': 228, 'रैदास': 102, 'भुर्जी': 20, 'धानुक': 3, 'तेली': 14, 'बनिया': 25, 'पासी': 157, 'नाई': 8, 'अर्कवंशी': 9}
data_254 = {'पासी': 190, 'रैदास': 396, 'मुस्लिम': 45, 'बढई': 15}
data_255 = {'पासी': 394, 'कुशवाहा': 64, 'रैदास': 81, 'धोबी': 19, 'धानुक': 11, 'कुम्हार': 68, 'भुर्जी': 10, 'नाई': 42, 'कायस्थ': 6, 'बनिया': 4, 'लोहार': 15}
data_328 = {'पासी': 170, 'रैदास': 246, 'पाल': 217, 'तेली': 43, 'माली': 34, 'कुशवाहा': 10, 'कुम्हार': 12, 'बढई': 2, 'लोहार': 1, 'यादव': 2, 'बनिया': 8, 'ब्राम्हण': 16, 'धोबी': 6}
data_329 = {'पासी': 219, 'रैदास': 259, 'कुशवाहा': 77, 'पाल': 58, 'ब्राम्हण': 53, 'यादव': 23, 'ठाकुर': 1, 'कुम्हार': 1, 'माली': 1, 'लोहार': 35, 'भुर्जी': 30, 'तेली': 21, 'बढई': 20}
data_330 = {'लोहार': 4, 'कुम्हार': 39, 'वाल्मीकि': 1, 'पासी': 165, 'ब्राम्हण': 15, 'धोबी': 17, 'धानुक': 6, 'मुस्लिम': 62, 'ठाकुर': 184, 'रैदास': 76, 'पाल': 10, 'भुर्जी': 9, 'तेली': 7}
data_335 = {'रैदास': 147, 'नाई': 39, 'धानुक': 20, 'ठाकुर': 308, 'मुस्लिम': 9, 'पासी': 61, 'बनिया': 26, 'तेली': 2, 'कुशवाहा': 75, 'ब्राम्हण': 40, 'भुर्जी': 6, 'धोबी': 14}
data_336 = {'पासी': 632, 'रैदास': 96, 'लोहार': 15, 'ब्राम्हण': 5}

# Unknown Sector Data (274, 275, 280, 285, 344, 345, 346)
data_274 = {'पासी': 462, 'रैदास': 62, 'बनिया': 106, 'ब्राम्हण': 46, 'तेली': 23, 'नाई': 42, 'पाल': 12, 'वाल्मीकि': 32, 'धोबी': 42, 'लोहार': 46, 'भुर्जी': 45, 'बढई': 18, 'मुस्लिम': 121}
data_275 = {'पासी': 546, 'रैदास': 42, 'बनिया': 98, 'ब्राम्हण': 82, 'तेली': 18, 'नाई': 16, 'पाल': 32, 'वाल्मीकि': 6, 'धोबी': 20, 'लोहार': 30, 'भुर्जी': 53, 'बढई': 27, 'मुस्लिम': 137}
data_276 = {'पासी': 368, 'रैदास': 64, 'बनिया': 68, 'ब्राम्हण': 3, 'तेली': 42, 'नाई': 12, 'पाल': 96, 'वाल्मीकि': 15, 'धोबी': 12, 'लोहार': 17, 'भुर्जी': 12, 'बढई': 17, 'मुस्लिम': 48}
data_277 = {'पासी': 403, 'रैदास': 66, 'बनिया': 76, 'ब्राम्हण': 2, 'तेली': 12, 'नाई': 6, 'यादव': 17, 'वाल्मीकि': 13, 'धोबी': 16, 'लोधा': 14, 'भुर्जी': 16, 'बढई': 19, 'मुस्लिम': 46}
data_280 = {'पासी': 467, 'नट': 119, 'मुस्लिम': 40, 'रैदास': 93, 'बढई': 28, 'कश्यप': 13, 'ठाकुर': 87, 'पाल': 12, 'पटवा': 7, 'तेली': 10}
data_282 = {'ठाकुर': 235, 'ब्राम्हण': 37, 'कश्यप': 243, 'मुस्लिम': 19, 'बनिया': 87, 'लोहार': 2, 'कुम्हार': 22, 'पासी': 49, 'नाई': 7, 'तेली': 106, 'धानुक': 16, 'रैदास': 16, 'धोबी': 11}
data_283 = {'पासी': 887, 'मुस्लिम': 8, 'ठाकुर': 6, 'पाल': 2}
data_284 = {'ठाकुर': 15, 'माली': 15, 'कुम्हार': 25, 'रैदास': 201, 'भुर्जी': 15, 'मुस्लिम': 106, 'पासी': 146, 'बढई': 32, 'पाल': 23, 'लोहार': 13, 'धोबी': 8, 'ब्राम्हण': 21, 'तेली': 7, 'पटवा': 8, 'नाई': 26, 'बनिया': 14}
data_285 = {'मुस्लिम': 70, 'रैदास': 23, 'पासी': 10, 'धोबी': 30, 'ब्राम्हण': 60, 'तेली': 42, 'भुर्जी': 8, 'पाल': 19, 'बनिया': 75, 'चौरसिया': 6, 'कुम्हार': 18, 'नाई': 19, 'कुशवाहा': 33, 'लोहार': 54, 'पटवा': 10}
data_286 = {'मुस्लिम': 120, 'बनिया': 70, 'ब्राम्हण': 19, 'तेली': 33, 'नाई': 12, 'ठाकुर': 25, 'कुम्हार': 26, 'धोबी': 24, 'भुर्जी': 18, 'रैदास': 19, 'बढई': 24, 'पासी': 117, 'वाल्मीकि': 24, 'लोहार': 19, 'कश्यप': 41, 'पाल': 13, 'माली': 37, 'पटवा': 17}
data_344 = {'मुस्लिम': 365, 'धोबी': 33, 'रैदास': 9, 'पासी': 7, 'कश्यप': 9, 'लोहार': 4, 'ब्राम्हण': 16, 'यादव': 38, 'तेली': 13, 'भुर्जी': 11, 'नाई': 11, 'बढई': 1}
data_345 = {'बनिया': 33, 'ठाकुर': 81, 'नाई': 24, 'तेली': 10, 'यादव': 49, 'पाल': 101, 'ब्राम्हण': 4, 'बढई': 22, 'भुर्जी': 32, 'धानुक': 11, 'नट': 25, 'पासी': 446, 'रैदास': 123}
data_346 = {'रैदास': 311, 'पासी': 230, 'ब्राम्हण': 147, 'धोबी': 63, 'तेली': 46, 'कश्यप': 45, 'मुस्लिम': 47, 'पाल': 19, 'लोहार': 11, 'धानुक': 11, 'भुर्जी': 9, 'बनिया': 9}

all_castes_27 = set(caste_headers_26)
for d in [data_250, data_251, data_252, data_253, data_254, data_255, data_328, data_329, data_330, data_335, data_336]:
    all_castes_27.update(d.keys())
headers_27 = base_headers + sorted(list(all_castes_27))

all_castes_30 = set(caste_headers_26)
all_castes_30.update(data_267.keys())
all_castes_30.update(data_268.keys())
headers_30 = base_headers + sorted(list(all_castes_30))

all_castes_unk = set(caste_headers_26)
for d in [data_274, data_275, data_276, data_277, data_280, data_282, data_283, data_284, data_285, data_286, data_344, data_345, data_346]:
    all_castes_unk.update(d.keys())
headers_unk = base_headers + sorted(list(all_castes_unk))

for merged_range in list(ws.merged_cells):
    ws.unmerge_cells(str(merged_range))

ws.delete_rows(1, ws.max_row)

font_bold = Font(bold=True)
font_kruti = Font(name='Kruti Dev 010', size=16, bold=True)
font_kruti_small = Font(name='Kruti Dev 010', size=12, bold=True)
thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), 
                     top=Side(style='thin'), bottom=Side(style='thin'))
align_center = Alignment(horizontal='center', vertical='center')

def write_block(start_row, sector_num, headers, booth_data_list):
    ws.merge_cells(start_row=start_row, start_column=1, end_row=start_row, end_column=len(headers))
    title_str = f"lsDVj dk uEcj & {sector_num}" if sector_num != "?" else "Sector Unknown"
    c_title = ws.cell(row=start_row, column=1, value=title_str)
    c_title.font = font_kruti if sector_num != "?" else Font(bold=True, size=16)
    c_title.alignment = align_center
    
    for c in range(1, len(headers)+1):
        ws.cell(row=start_row, column=c).border = thin_border
    
    for col_idx, header in enumerate(headers, start=1):
        c = ws.cell(row=start_row+1, column=col_idx, value=header)
        if col_idx <= 2:
            c.font = font_kruti_small
        else:
            c.font = font_bold
        c.alignment = align_center
        c.border = thin_border
        if col_idx > 2:
            ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = max(len(header) + 2, 8)
            
    curr_row = start_row + 2
    for data in booth_data_list:
        for col_idx, header in enumerate(headers, start=1):
            val = data.get(header, "")
            if val == 0: val = ""
            c = ws.cell(row=curr_row, column=col_idx, value=val)
            c.alignment = align_center
            c.border = thin_border
        curr_row += 1
        
    return curr_row

# Sector 26 Data
data_244 = {'पासी': 272, 'रैदास': 182, 'तेली': 75, 'पाल': 80, 'धानुक': 20, 'बनिया': 10, 'ब्राम्हण': 90, 'ठाकुर': 50}
data_245 = {'पासी': 305, 'रैदास': 137, 'ब्राम्हण': 55, 'मुस्लिम': 65, 'तेली': 20, 'भुर्जी': 5}
data_246 = {'यादव': 195, 'पाल': 110, 'पासी': 53, 'ठाकुर': 45, 'ब्राम्हण': 30, 'बनिया': 8, 'कश्यप': 10, 'भुर्जी': 12, 'रैदास': 64}
data_247 = {'ठाकुर': 172, 'यादव': 145, 'पाल': 52, 'अर्कवंशी': 20, 'तेली': 25, 'मुस्लिम': 15, 'ब्राम्हण': 25, 'भुर्जी': 15, 'पासी': 140, 'कश्यप': 30, 'रैदास': 111}
data_248 = {'रैदास': 242, 'ठाकुर': 185, 'पासी': 63, 'ब्राम्हण': 60, 'तेली': 45, 'मुस्लिम': 43, 'बनिया': 45, 'धानुक': 26, 'धोबी': 25, 'भुर्जी': 15, 'लोहार': 10}
data_249 = {'पासी': 360, 'रैदास': 105, 'पाल': 128, 'तेली': 119, 'ब्राम्हण': 95, 'धानुक': 18, 'यादव': 17, 'भुर्जी': 8}

all_castes_26 = set(caste_headers_26)
for d in [data_244, data_245, data_246, data_247, data_248, data_249]:
    all_castes_26.update(d.keys())
headers_26 = base_headers + sorted(list(all_castes_26))

booths_26 = []
for i, (b_num, b_data) in enumerate([(244, data_244), (245, data_245), (246, data_246), (247, data_247), (248, data_248), (249, data_249)], 1):
    d = {'Ø0la0': i, 'cwFk uEcj': b_num}
    d.update(b_data)
    booths_26.append(d)
next_row = write_block(1, "26", headers_26, booths_26)
next_row += 3

# Sector 27 Data
booths_27 = []
booth_list_27 = [(250, data_250), (251, data_251), (252, data_252), (253, data_253), (254, data_254), (255, data_255), (328, data_328), (329, data_329), (330, data_330), (335, data_335), (336, data_336)]
for i, (b_num, b_data) in enumerate(booth_list_27, 1):
    d = {'Ø0la0': i, 'cwFk uEcj': b_num}
    d.update(b_data)
    booths_27.append(d)
next_row = write_block(next_row, "27", headers_27, booths_27)
next_row += 3

# Sector 30 Data
booths_30 = []
for i, (b_num, b_data) in enumerate([(267, data_267), (268, data_268)], 1):
    d = {'Ø0la0': i, 'cwFk uEcj': b_num}
    d.update(b_data)
    booths_30.append(d)
next_row = write_block(next_row, "30", headers_30, booths_30)
next_row += 3

# Unknown Sector Data (274, 275, 280, 285, 344, 345, 346)
booths_unk = []
booth_list_unk = [(274, data_274), (275, data_275), (276, data_276), (277, data_277), (280, data_280), (282, data_282), (283, data_283), (284, data_284), (285, data_285), (286, data_286), (344, data_344), (345, data_345), (346, data_346)]
for i, (b_num, b_data) in enumerate(booth_list_unk, 1):
    d = {'Ø0la0': i, 'cwFk uEcj': b_num}
    d.update(b_data)
    booths_unk.append(d)
write_block(next_row, "?", headers_unk, booths_unk)

wb.save(file_path)
print("Rebuilt pending sheet successfully with all new booths from images!")
