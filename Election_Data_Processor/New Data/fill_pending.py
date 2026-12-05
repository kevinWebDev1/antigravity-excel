import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side

file_path = "D:/Projects/Antigravity Excel/Election_Data_Processor/New Data/Booth Prabhari 40 - Jaati.xlsx"
print(f"Loading {file_path}...")
wb = openpyxl.load_workbook(file_path)
ws = wb['pending']

# Extract current headers
headers = []
for col_idx in range(1, ws.max_column + 1):
    val = ws.cell(row=2, column=col_idx).value
    if val:
        headers.append(str(val))

base_headers = headers[:2]
caste_headers = headers[2:]

data_267 = {
    'ब्राम्हण': 256, 'रैदास': 97, 'पासी': 127, 'तेली': 8, 'कुम्हार': 12, 'मुस्लिम': 95,
    'कश्यप': 28, 'ठाकुर': 18, 'बढई': 43, 'भुर्जी': 48, 'यादव': 7, 'धोबी': 27,
    'धानुक': 14, 'कुर्मी': 33, 'वाल्मीकि': 11, 'बनिया': 15
}

data_268 = {
    'ब्राम्हण': 38, 'पासी': 552, 'तेली': 127, 'मुस्लिम': 3, 'रैदास': 21, 'लोहार': 21,
    'कुशवाहा': 30, 'नाई': 25, 'बनिया': 3, 'बढई': 3
}

# Update caste headers with any new ones
all_castes = set(caste_headers)
all_castes.update(data_267.keys())
all_castes.update(data_268.keys())

# Sort caste headers
sorted_castes = sorted(list(all_castes))

new_headers = base_headers + sorted_castes

# We need to restructure the sheet.
# Read existing data (from row 3 downwards)
existing_data = []
for row in ws.iter_rows(min_row=3, max_row=ws.max_row, values_only=True):
    if not any(row): continue
    row_dict = {}
    for idx, val in enumerate(row):
        if idx < len(headers) and headers[idx]:
            row_dict[headers[idx]] = val
    existing_data.append(row_dict)

# Find max S.No
max_sno = 0
for row_dict in existing_data:
    try:
        sno_val = row_dict.get(base_headers[0])
        if sno_val and str(sno_val).isdigit():
            max_sno = max(max_sno, int(sno_val))
    except:
        pass

# Add 267 and 268 if they don't exist
booths_found = set(str(r.get(base_headers[1], '')).strip() for r in existing_data)

if '267' not in booths_found:
    max_sno += 1
    new_row = {base_headers[0]: max_sno, base_headers[1]: 267}
    new_row.update(data_267)
    existing_data.append(new_row)
else:
    for row_dict in existing_data:
        if str(row_dict.get(base_headers[1], '')).strip() == '267':
            row_dict.update(data_267)

if '268' not in booths_found:
    max_sno += 1
    new_row = {base_headers[0]: max_sno, base_headers[1]: 268}
    new_row.update(data_268)
    existing_data.append(new_row)
else:
    for row_dict in existing_data:
        if str(row_dict.get(base_headers[1], '')).strip() == '268':
            row_dict.update(data_268)

# Clear existing sheet (keep row 1)
ws.delete_rows(2, ws.max_row)

font_bold = Font(bold=True)
thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), 
                     top=Side(style='thin'), bottom=Side(style='thin'))
align_center = Alignment(horizontal='center', vertical='center')

# Write headers (row 2)
for col_idx, header in enumerate(new_headers, start=1):
    c = ws.cell(row=2, column=col_idx, value=header)
    c.font = font_bold
    c.border = thin_border
    c.alignment = align_center
    if col_idx > 2:
        ws.column_dimensions[openpyxl.utils.get_column_letter(col_idx)].width = max(len(header) + 2, 8)

# Write data
current_row = 3
for row_dict in existing_data:
    for col_idx, header in enumerate(new_headers, start=1):
        val = row_dict.get(header, "")
        c = ws.cell(row=current_row, column=col_idx, value=val)
        c.border = thin_border
        c.alignment = align_center
    current_row += 1

# Re-merge row 1
if ws.merged_cells:
    for merged_range in list(ws.merged_cells):
        if merged_range.min_row == 1:
            ws.unmerge_cells(str(merged_range))

ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(new_headers))
ws.cell(row=1, column=1).alignment = align_center
ws.cell(row=1, column=1).border = thin_border

wb.save(file_path)
print("Updated pending sheet successfully!")
