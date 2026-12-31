import os
import csv
import random
import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

random.seed(606)

BASE_DIR = r'd:\Projects\Antigravity Excel\Excel_Mastery_Tests\Day_06_Power_Query_ETL'
RAW_DIR = os.path.join(BASE_DIR, 'raw_exports')
os.makedirs(RAW_DIR, exist_ok=True)
OUT_XLSX = os.path.join(BASE_DIR, 'Day_06_Test.xlsx')

# =========================================================
# 1. PRODUCT MASTER (12 SKUs)
# =========================================================
products = [
    ('SKU-101', 'Floor Mat 3D Set',       'Interior',   1200, 2499),
    ('SKU-102', 'Seat Cover Leatherette', 'Interior',   3800, 6999),
    ('SKU-103', 'Alloy Wheel 15-Inch',    'Exterior',   5200, 8999),
    ('SKU-104', 'Reverse Camera HD',      'Electronics',1800, 3499),
    ('SKU-105', 'Touchscreen Infotainment','Electronics',8500,14999),
    ('SKU-106', 'Dashcam Dual Channel',   'Electronics',3100, 5499),
    ('SKU-107', 'Body Cover Waterproof',  'Exterior',    750, 1599),
    ('SKU-108', 'Chrome Door Garnish',    'Exterior',    600, 1299),
    ('SKU-109', 'Steering Cover Grip',    'Interior',    350,  799),
    ('SKU-110', 'Fog Lamp LED Pair',      'Exterior',   1450, 2799),
    ('SKU-111', 'Tyre Inflator Digital',  'Utility',    1100, 2199),
    ('SKU-112', 'Car Air Purifier',       'Utility',    1600, 2999),
]
branches = ['Hardoi Main', 'Sitapur Hub', 'Sandila RO', 'Shahabad RO', 'Biswan RO', 'Sidhauli RO']
dirty_branch_variants = {
    'Hardoi Main': ['  hardoi main ', 'HARDOI MAIN', 'Hardoi   Main'],
    'Sitapur Hub': ['sitapur hub  ', 'SITAPUR HUB', '  Sitapur Hub'],
    'Sandila RO':  ['sandila ro', 'SANDILA RO  ', '  Sandila  RO'],
    'Shahabad RO': ['shahabad ro ', '  SHAHABAD RO', 'Shahabad   RO'],
    'Biswan RO':   ['biswan ro', '  BISWAN RO ', 'Biswan RO'],
    'Sidhauli RO': ['  sidhauli ro', 'SIDHAULI RO', 'Sidhauli  RO'],
}

# =========================================================
# 2. GENERATE 3 MESSY MONTHLY CSV FILES (300+ RAW ROWS)
# =========================================================
months_cfg = [
    ('Oct_2026_Orders.csv', datetime.date(2026, 10, 1), 30, 'DMY', 10001),
    ('Nov_2026_Orders.csv', datetime.date(2026, 11, 1), 29, 'ISO', 10101),
    ('Dec_2026_Orders.csv', datetime.date(2026, 12, 1), 28, 'MON', 10201),
]

def fmt_date(d, style):
    if style == 'DMY': return d.strftime('%d/%m/%Y')
    if style == 'ISO': return d.strftime('%Y-%m-%d')
    return d.strftime('%d-%b-%Y')

for fname, start_d, max_off, dstyle, base_id in months_cfg:
    fpath = os.path.join(RAW_DIR, fname)
    rows = []
    for i in range(100):
        oid = f'ACC-{base_id + i}'
        dt = fmt_date(start_d + datetime.timedelta(days=random.randint(0, max_off)), dstyle)
        br_clean = random.choice(branches)
        br_dirty = random.choice(dirty_branch_variants[br_clean])
        # Inject 2 unknown SKUs in December for missing-lookup handling
        if fname.startswith('Dec') and i in (14, 72):
            sku = f'SKU-99{i % 2 + 1}'
            units = random.randint(1, 5)
            disc_txt = '₹0'
        else:
            sku_info = random.choice(products)
            sku = sku_info[0]
            units = random.randint(1, 8)
            disc = random.choice([0, 200, 350, 500, 750, 1000])
            disc_txt = random.choice([f'₹{disc:,}', f' {disc} ', str(disc)])
        rows.append([oid, dt, br_dirty, sku, units, disc_txt])

    # Inject 2 duplicate Order_IDs & 2 blank spacer rows per file
    rows.insert(25, rows[10][:])
    rows.insert(60, ['', '', '', '', '', ''])
    rows.insert(80, rows[40][:])
    rows.insert(95, [' ', ' ', ' ', ' ', '', ' '])

    with open(fpath, 'w', newline='', encoding='utf-8') as f:
        w = csv.writer(f)
        w.writerow(['Order_ID', 'Order_Date', 'Branch', 'SKU_Code', 'Units', 'Discount_INR'])
        w.writerows(rows)

# =========================================================
# 3. BUILD Day_06_Test.xlsx
# =========================================================
NAVY = '1B365D'
STEEL = 'DCE6F1'
ZEBRA = 'F7F9FC'
WHITE = 'FFFFFF'
GREEN_IN = 'E2EFDA'
LINE = 'CFD8E3'

thin = Side(style='thin', color=LINE)
border = Border(left=thin, right=thin, top=thin, bottom=thin)
hdr_fill = PatternFill('solid', fgColor=NAVY)
hdr_font = Font(name='Calibri', size=11, bold=True, color=WHITE)
sub_fill = PatternFill('solid', fgColor=STEEL)
sub_font = Font(name='Calibri', size=10, bold=True, color=NAVY)
zebra_fill = PatternFill('solid', fgColor=ZEBRA)
grn_fill = PatternFill('solid', fgColor=GREEN_IN)

wb = openpyxl.Workbook()

# --- Sheet 1: Instructions (Crystal clear BEFORE -> AFTER examples, zero formula/code leaks!) ---
ws_i = wb.active
ws_i.title = 'Instructions'

ws_i.merge_cells('A1:D1')
ws_i['A1'] = 'MIS MODULE 6 (DAY 6): AUTOMATED MULTI-FILE CLEANING & DATA RESHAPING (300+ RAW ROWS)'
ws_i['A1'].fill = hdr_fill
ws_i['A1'].font = Font(bold=True, size=12, color=WHITE)
ws_i['A1'].alignment = Alignment(horizontal='left', vertical='center', indent=1)
ws_i.row_dimensions[1].height = 28

meta = [
    ('Practice Time:', '60 Minutes  |  Live Interview Benchmark: 25 Minutes'),
    ('Raw Files Folder:', 'Day_06_Power_Query_ETL\\raw_exports\\  (3 monthly CSVs: Oct, Nov, Dec 2026 = 300 unique orders + duplicates + blank rows)'),
    ('Goal:', 'Build a repeatable, 1-click refreshable pipeline so if a January CSV is dropped into raw_exports next month, hitting Refresh automatically cleans & adds it!'),
]
for idx, (k, v) in enumerate(meta, start=3):
    ws_i.cell(idx, 1, k).font = Font(bold=True, color=NAVY)
    ws_i.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=4)
    ws_i.cell(idx, 2, v).alignment = Alignment(wrap_text=True, vertical='center')
    ws_i.row_dimensions[idx].height = 24

ws_i.cell(7, 1, 'Output Tab Name').fill = hdr_fill
ws_i.cell(7, 1).font = hdr_font
ws_i.cell(7, 2, 'What Goes In (Input)').fill = hdr_fill
ws_i.cell(7, 2).font = hdr_font
ws_i.cell(7, 3, 'Exact Result Needed (Crystal Clear Output)').fill = hdr_fill
ws_i.cell(7, 3).font = hdr_font
ws_i.cell(7, 4, 'Time').fill = hdr_fill
ws_i.cell(7, 4).font = hdr_font
ws_i.row_dimensions[7].height = 24

tasks = [
    ('Clean_Orders', 'All 3 CSV files inside raw_exports\\ + Product_Master (A1:E13)',
     '1) Combine all 3 CSVs into ONE clean table of exactly 300 unique Order_IDs (remove blank rows & duplicate Order_IDs).\n'
     '2) Fix Order_Date to true calendar dates (yyyy-mm-dd) — notice Oct=DD/MM/YYYY, Nov=YYYY-MM-DD, Dec=DD-MMM-YYYY!\n'
     '3) Clean Branch names (single spaces, Title Case, e.g. "Hardoi Main").\n'
     '4) Convert Discount_INR text ("₹500", " 200 ") into clean numbers.\n'
     '5) Pull Product_Name, Category, Unit_Cost_INR, List_Price_INR from Product_Master (unknown SKUs -> "Check Master").\n'
     '6) Add Net_Revenue = (Units x List_Price_INR) - Discount_INR.', '12 min'),
    ('Clean_Targets', 'Sheet 02_Monthly_Targets_Wide (A4:G10 — 6 Branches x 6 Months)',
     'Turn the WIDE grid (months across columns) into a clean TALL 3-column table (36 rows + 1 header):\n'
     'BEFORE:  Branch | Jul-26 | Aug-26 | Sep-26 ...\n'
     'AFTER:   Branch | Month  | Target_INR\n'
     '(Hardoi Main | Jul-26 | 420000  ...one row per Branch per Month!)', '6 min'),
    ('03_Summary_Check', 'Clean_Orders + Clean_Targets',
     'Create a clean summary showing Total Net Revenue, Total Units, Total Orders (300), Missing SKU Count (2), '
     'and Branch-wise Total Net Revenue across Oct–Dec 2026.', '7 min'),
]
for idx, row_t in enumerate(tasks, start=8):
    fill = zebra_fill if idx % 2 == 1 else PatternFill('solid', fgColor=WHITE)
    for c, v in enumerate(row_t, start=1):
        cell = ws_i.cell(idx, c, v)
        cell.fill = fill
        cell.border = border
        cell.font = Font(size=9.5, bold=(c == 1), color=NAVY if c == 1 else '000000')
        cell.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center' if c == 4 else 'left')
    ws_i.row_dimensions[idx].height = 84 if idx == 8 else 58

# Easy Hinglish block
ws_i.merge_cells('A13:D13')
ws_i['A13'] = 'EASY HINGLISH GUIDE  (BACCHE BHI SAMAJH JAYEN — BILKUL ASAAN!)'
ws_i['A13'].fill = hdr_fill
ws_i['A13'].font = Font(bold=True, size=11, color=WHITE)
ws_i['A13'].alignment = Alignment(horizontal='left', vertical='center', indent=1)
ws_i.row_dimensions[13].height = 25

hing = [
    ('Clean_Orders', 'raw_exports folder me 3 alag CSV files hain (Oct, Nov, Dec). Teeno ko ek saath jodkar EK SAFF TABLE banao jisme EXACT 300 unique Order_IDs hon (khali rows aur duplicates hatao). Dates teeno files me alag style me hain — sabko asli date (yyyy-mm-dd) banao. Branch ke extra spaces hatao aur Title Case karo ("Hardoi Main"). Discount text ("₹500") ko number banao. Product_Master se product details jodo (jo 2 galat SKU hain unpe "Check Master" dikhao). Aakhir me Net_Revenue = (Units x List_Price_INR) - Discount_INR nikaalo.'),
    ('Clean_Targets', 'Sheet 02_Monthly_Targets_Wide me mahine columns me faile hue hain (6 Branches x 6 Months). Isko seedha Lamba (Tall) 3-column table banao: Branch | Month | Target_INR — total 36 rows + 1 header! (Jaise: Hardoi Main | Jul-26 | 420000).'),
    ('03_Summary_Check', 'Clean_Orders se 4 numbers confirm karo: Total Orders (300), Missing SKU Count (2), Total Net Revenue, Total Units, plus Branch-wise Net Revenue.'),
]
for idx, (t, d) in enumerate(hing, start=14):
    fill = zebra_fill if idx % 2 == 1 else PatternFill('solid', fgColor=WHITE)
    ws_i.cell(idx, 1, t).font = Font(bold=True, color=NAVY, size=10)
    ws_i.cell(idx, 1).fill = fill
    ws_i.cell(idx, 1).border = border
    ws_i.cell(idx, 1).alignment = Alignment(vertical='center', wrap_text=True)
    ws_i.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=4)
    ws_i.cell(idx, 2, d).alignment = Alignment(vertical='center', wrap_text=True)
    for cc in (2, 3, 4):
        ws_i.cell(idx, cc).fill = fill
        ws_i.cell(idx, cc).border = border
    ws_i.row_dimensions[idx].height = 68 if idx == 14 else 42

for col, w in {'A': 22, 'B': 32, 'C': 60, 'D': 10}.items():
    ws_i.column_dimensions[col].width = w

# --- Sheet 2: 01_Product_Master ---
ws_pm = wb.create_sheet('01_Product_Master')
ws_pm.append(['SKU_Code', 'Product_Name', 'Category', 'Unit_Cost_INR', 'List_Price_INR'])
for c in range(1, 6):
    cell = ws_pm.cell(1, c)
    cell.fill = hdr_fill
    cell.font = hdr_font
    cell.alignment = Alignment(horizontal='center')
    cell.border = border
for idx, p in enumerate(products, start=2):
    ws_pm.append(list(p))
    fill = zebra_fill if idx % 2 == 1 else PatternFill('solid', fgColor=WHITE)
    for c in range(1, 6):
        cell = ws_pm.cell(idx, c)
        cell.fill = fill
        cell.border = border
        if c >= 4:
            cell.number_format = '₹#,##0'
            cell.alignment = Alignment(horizontal='right')
        elif c == 1:
            cell.alignment = Alignment(horizontal='center')
for col, w in {'A': 12, 'B': 26, 'C': 14, 'D': 15, 'E': 15}.items():
    ws_pm.column_dimensions[col].width = w

# --- Sheet 3: 02_Monthly_Targets_Wide ---
ws_tw = wb.create_sheet('02_Monthly_Targets_Wide')
ws_tw.merge_cells('A1:G1')
ws_tw['A1'] = 'MONTHLY ACCESSORY SALES TARGETS (WIDE FORMAT — RESHAPE INTO 3 COLUMNS: Branch | Month | Target_INR)'
ws_tw['A1'].fill = hdr_fill
ws_tw['A1'].font = Font(bold=True, size=11, color=WHITE)
ws_tw['A1'].alignment = Alignment(horizontal='left', vertical='center', indent=1)
ws_tw.row_dimensions[1].height = 25

ws_tw['A2'] = 'Example After Reshape:'
ws_tw['A2'].font = Font(bold=True, italic=True, color=NAVY, size=9.5)
ws_tw['B2'] = 'Hardoi Main  |  Jul-26  |  420000'
ws_tw['B2'].font = Font(italic=True, color='596575', size=9.5)
ws_tw.merge_cells('B2:G2')

months_lbl = ['Jul-26', 'Aug-26', 'Sep-26', 'Oct-26', 'Nov-26', 'Dec-26']
ws_tw.append([])
ws_tw.append(['Branch'] + months_lbl)
for c in range(1, 8):
    cell = ws_tw.cell(4, c)
    cell.fill = hdr_fill
    cell.font = hdr_font
    cell.alignment = Alignment(horizontal='center')
    cell.border = border

base_tgts = {
    'Hardoi Main': 420000, 'Sitapur Hub': 380000, 'Sandila RO': 240000,
    'Shahabad RO': 180000, 'Biswan RO': 160000, 'Sidhauli RO': 200000,
}
for idx, br in enumerate(branches, start=5):
    row_vals = [br] + [base_tgts[br] + random.choice([-20000, 0, 20000, 40000]) for _ in months_lbl]
    ws_tw.append(row_vals)
    fill = zebra_fill if idx % 2 == 1 else PatternFill('solid', fgColor=WHITE)
    for c in range(1, 8):
        cell = ws_tw.cell(idx, c)
        cell.fill = fill
        cell.border = border
        if c >= 2:
            cell.number_format = '₹#,##0'
            cell.alignment = Alignment(horizontal='right')
for col, w in {'A': 18, 'B': 13, 'C': 13, 'D': 13, 'E': 13, 'F': 13, 'G': 13}.items():
    ws_tw.column_dimensions[col].width = w

# --- Sheet 4: 03_Summary_Check ---
ws_sc = wb.create_sheet('03_Summary_Check')
ws_sc.merge_cells('A1:C1')
ws_sc['A1'] = 'SUMMARY VERIFICATION CHECKLIST  (POPULATE GREEN CELLS FROM YOUR CLEAN TABLES)'
ws_sc['A1'].fill = hdr_fill
ws_sc['A1'].font = Font(bold=True, size=11, color=WHITE)
ws_sc.row_dimensions[1].height = 25

checks = [
    ('Total Clean Unique Orders', '#,##0', 'Should equal 300'),
    ('Missing SKU Rows ("Check Master")', '#,##0', 'Should equal 2'),
    ('Total Units Sold', '#,##0', 'Sum of Units across 300 orders'),
    ('Total Net Revenue (₹)', '₹#,##0', 'Matched Orders only'),
    ('Total Reshaped Target Rows', '#,##0', 'Should equal 36'),
]
ws_sc.cell(3, 1, 'KPI Check').fill = sub_fill
ws_sc.cell(3, 1).font = sub_font
ws_sc.cell(3, 2, 'Your Result').fill = sub_fill
ws_sc.cell(3, 2).font = sub_font
ws_sc.cell(3, 3, 'Expected Sanity Note').fill = sub_fill
ws_sc.cell(3, 3).font = sub_font
for idx, (lbl, fmt, note) in enumerate(checks, start=4):
    ws_sc.cell(idx, 1, lbl).border = border
    ws_sc.cell(idx, 1).font = Font(bold=True, size=10)
    cv = ws_sc.cell(idx, 2)
    cv.fill = grn_fill
    cv.border = border
    cv.number_format = fmt
    ws_sc.cell(idx, 3, note).border = border
    ws_sc.cell(idx, 3).font = Font(italic=True, color='596575', size=9.5)

ws_sc.cell(11, 1, 'Branch').fill = hdr_fill
ws_sc.cell(11, 1).font = hdr_font
ws_sc.cell(11, 2, 'Net Revenue (Oct-Dec)').fill = hdr_fill
ws_sc.cell(11, 2).font = hdr_font
ws_sc.cell(11, 3, 'Total Target (Jul-Dec)').fill = hdr_fill
ws_sc.cell(11, 3).font = hdr_font
for idx, br in enumerate(branches, start=12):
    ws_sc.cell(idx, 1, br).border = border
    ws_sc.cell(idx, 2).fill = grn_fill
    ws_sc.cell(idx, 2).border = border
    ws_sc.cell(idx, 2).number_format = '₹#,##0'
    ws_sc.cell(idx, 3).fill = grn_fill
    ws_sc.cell(idx, 3).border = border
    ws_sc.cell(idx, 3).number_format = '₹#,##0'

for col, w in {'A': 34, 'B': 22, 'C': 32}.items():
    ws_sc.column_dimensions[col].width = w

wb.save(OUT_XLSX)
print('Generated Day 6 cleanly:', OUT_XLSX)
print('Raw CSVs:', sorted(os.listdir(RAW_DIR)))

