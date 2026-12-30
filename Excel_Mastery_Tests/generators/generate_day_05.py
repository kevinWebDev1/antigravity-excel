import os
import random
import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

random.seed(2026)

OUT_DIR = r'd:\Projects\Antigravity Excel\Excel_Mastery_Tests\Day_05_Dynamic_Arrays_And_Modeling'
os.makedirs(OUT_DIR, exist_ok=True)
OUT_PATH = os.path.join(OUT_DIR, 'Day_05_Test.xlsx')

NAVY = '1B365D'
STEEL = 'DCE6F1'
ZEBRA = 'F7F9FC'
WHITE = 'FFFFFF'
INPUT_YEL = 'FFF2CC'
GREEN_IN = 'E2EFDA'
MUTED = '596575'
LINE = 'CFD8E3'

thin = Side(style='thin', color=LINE)
med_navy = Side(style='medium', color=NAVY)
border = Border(left=thin, right=thin, top=thin, bottom=thin)

hdr_fill = PatternFill('solid', fgColor=NAVY)
hdr_font = Font(name='Calibri', size=11, bold=True, color=WHITE)
sub_fill = PatternFill('solid', fgColor=STEEL)
sub_font = Font(name='Calibri', size=10, bold=True, color=NAVY)
yel_fill = PatternFill('solid', fgColor=INPUT_YEL)
grn_fill = PatternFill('solid', fgColor=GREEN_IN)
zebra_fill = PatternFill('solid', fgColor=ZEBRA)

wb = openpyxl.Workbook()

# =========================================================
# SHEET 1: Instructions (English + Easy Hinglish, ZERO HINTS)
# =========================================================
ws_i = wb.active
ws_i.title = 'Instructions'
ws_i.views.sheetView[0].showGridLines = True

ws_i.merge_cells('A1:D1')
ws_i['A1'] = 'MIS TECHNICAL ASSESSMENT — MODULE 5: DYNAMIC REPORTING, CLEAN MODELING & SENSITIVITY'
ws_i['A1'].fill = hdr_fill
ws_i['A1'].font = Font(name='Calibri', size=13, bold=True, color=WHITE)
ws_i['A1'].alignment = Alignment(horizontal='left', vertical='center', indent=1)
ws_i.row_dimensions[1].height = 30

meta = [
    ('Practice Allocation:', '60 Minutes'),
    ('Live Interview Benchmark:', '25 Minutes total across all 3 tabs'),
    ('Strict Rules:', 'Zero hardcoded outputs in shaded green target areas. Do NOT manually copy-paste filtered rows or alter raw source rows.'),
    ('Submission:', 'Save the workbook and reply for strict automated grading across all 3 tabs.'),
]
for idx, (k, v) in enumerate(meta, start=3):
    ws_i.cell(idx, 1, k).font = Font(bold=True, color=NAVY)
    ws_i.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=4)
    ws_i.cell(idx, 2, v)
    ws_i.cell(idx, 2).alignment = Alignment(wrap_text=True, vertical='center')
    ws_i.row_dimensions[idx].height = 22

ws_i.cell(8, 1, 'Tab').fill = hdr_fill
ws_i.cell(8, 1).font = hdr_font
ws_i.cell(8, 2, 'Business Objective').fill = hdr_fill
ws_i.cell(8, 2).font = hdr_font
ws_i.cell(8, 3, 'Exact Deliverable').fill = hdr_fill
ws_i.cell(8, 3).font = hdr_font
ws_i.cell(8, 4, 'Time').fill = hdr_fill
ws_i.cell(8, 4).font = hdr_font
ws_i.row_dimensions[8].height = 24

eng_rows = [
    ('01_Dynamic_Reporting', 'Build an auto-updating filtered sales view over 250 orders.', 'Driven by yellow selectors K3 (Region) and K4 (Min Revenue): populate live sorted order list (K7:O...), unique sorted active reps + revenue (Q7:R...), and 4 slice KPIs (T7:U10). Must update automatically whenever K3 or K4 changes.', '9 min'),
    ('02_Clean_Formula_Modeling', 'Clean single-formula invoice & priority model (220 lines).', 'Populate G5:K224 (Discount_Pct from M5:N9 slabs, Net_Revenue, Tax_INR [18% Electronics/Accessories, else 12%], Total_Invoice, Priority_Flag) with readable reusable formulas. Complete M12:N16 KPIs.', '8 min'),
    ('03_Sensitivity_And_Target', 'GM monthly profit statement, target volumes & sensitivity grid.', 'Complete Profit Statement (C12:C16), find exact Units for Break-Even / ₹5L / ₹10L Net Profit (F5:F7), and build the 2-way Net Profit sensitivity matrix across Price (E12:E18) x Volume (F11:K11).', '8 min'),
]
for idx, row_t in enumerate(eng_rows, start=9):
    fill = zebra_fill if idx % 2 == 0 else PatternFill('solid', fgColor=WHITE)
    for c, val in enumerate(row_t, start=1):
        cell = ws_i.cell(idx, c, val)
        cell.fill = fill
        cell.border = border
        cell.font = Font(name='Calibri', size=10, bold=(c == 1), color=NAVY if c == 1 else '000000')
        cell.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center' if c == 4 else 'left')
    ws_i.row_dimensions[idx].height = 50

# Easy Hinglish section (Zero hints!)
ws_i.merge_cells('A14:D14')
ws_i['A14'] = 'EASY HINGLISH INSTRUCTIONS  (ASAAN HINDI GUIDE)'
ws_i['A14'].fill = hdr_fill
ws_i['A14'].font = Font(name='Calibri', size=11, bold=True, color=WHITE)
ws_i['A14'].alignment = Alignment(horizontal='left', vertical='center', indent=1)
ws_i.row_dimensions[14].height = 25

ws_i.merge_cells('A15:D15')
ws_i['A15'] = 'Rules: Green areas me koi answer haath se mat likho aur manually copy-paste/filter karke data mat daalo — sab automatic update hona chahiye.'
ws_i['A15'].fill = sub_fill
ws_i['A15'].font = Font(name='Calibri', size=10, bold=True, italic=True, color=NAVY)
ws_i['A15'].alignment = Alignment(wrap_text=True, vertical='center')
ws_i.row_dimensions[15].height = 24

hing_rows = [
    ('01_Dynamic_Reporting', '250 orders (A5:H254) par ek automatic live report banao jo yellow cells K3 (Region) aur K4 (Min Revenue) se chale. K7:O... me matching orders highest-to-lowest revenue sort karke dikhao. Q7:R... me us Region ke unique active Reps + unka revenue dikhao. T7:U10 ke 4 KPIs bhi K3/K4 badalne par apne aap update hon.'),
    ('02_Clean_Formula_Modeling', '220 order lines (A5:F224) ke liye G5:K224 bharo: M5:N9 slab se Discount_Pct, Net_Revenue, Tax_INR (Electronics/Accessories pe 18%, baaki 12%), Total_Invoice, aur Priority_Flag (VIP agar Total >= 50,000 aur Paid; Follow-Up agar Overdue; warna Standard). M12:N16 ke 5 summary KPIs bhi bharo.'),
    ('03_Sensitivity_And_Target', 'Pehle C12:C16 me Profit Statement bharo. Fir F5:F7 me sahi Units nikaalo jisse Net Profit ₹0 (Break-Even), ₹5,00,000, aur ₹10,00,000 aaye. Aakhir me F12:K18 me 7 Prices x 6 Volumes ka 2-way Net Profit table banao (Profit = Green, Loss = Red highlight).'),
]
for idx, (t, d) in enumerate(hing_rows, start=16):
    fill = zebra_fill if idx % 2 == 1 else PatternFill('solid', fgColor=WHITE)
    ws_i.cell(idx, 1, t).font = Font(bold=True, color=NAVY, size=10)
    ws_i.cell(idx, 1).fill = fill
    ws_i.cell(idx, 1).border = border
    ws_i.cell(idx, 1).alignment = Alignment(wrap_text=True, vertical='center')
    ws_i.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=4)
    ws_i.cell(idx, 2, d).fill = fill
    ws_i.cell(idx, 2).alignment = Alignment(wrap_text=True, vertical='center')
    for cc in (2, 3, 4):
        ws_i.cell(idx, cc).border = border
        ws_i.cell(idx, cc).fill = fill
    ws_i.row_dimensions[idx].height = 48

for col, w in {'A': 27, 'B': 38, 'C': 56, 'D': 12}.items():
    ws_i.column_dimensions[col].width = w

# =========================================================
# SHEET 2: 01_Dynamic_Reporting (250 rows)
# =========================================================
ws1 = wb.create_sheet('01_Dynamic_Reporting')
ws1.merge_cells('A1:H1')
ws1['A1'] = 'TAB 1: DYNAMIC LIVE SALES REPORT  (250 ORDERS — AUTO-UPDATING BY K3 & K4)'
ws1['A1'].fill = hdr_fill
ws1['A1'].font = Font(bold=True, size=12, color=WHITE)
ws1['A1'].alignment = Alignment(horizontal='left', vertical='center', indent=1)
ws1.row_dimensions[1].height = 26

headers1 = ['Order_ID', 'Order_Date', 'Region', 'Sales_Rep', 'Category', 'Channel', 'Units', 'Net_Revenue']
for c, h in enumerate(headers1, start=1):
    cell = ws1.cell(4, c, h)
    cell.fill = hdr_fill
    cell.font = hdr_font
    cell.alignment = Alignment(horizontal='center', vertical='center')
    cell.border = border
ws1.row_dimensions[4].height = 22

regions = ['North', 'South', 'East', 'West']
reps_by_reg = {
    'North': ['Amit Verma', 'Neha Sharma', 'Rohit Tiwari', 'Pooja Mishra'],
    'South': ['Karthik Rao', 'Divya Nair', 'Suresh Iyer', 'Ananya Reddy'],
    'East':  ['Sourav Das', 'Priya Sen', 'Rakesh Roy', 'Mita Ghosh'],
    'West':  ['Vivek Joshi', 'Sneha Patel', 'Nikhil Shah', 'Meera Desai'],
}
cats = ['Electronics', 'Accessories', 'Appliances', 'Office']
channels = ['Online', 'Direct', 'Partner']
start_dt = datetime.date(2026, 7, 1)

for i in range(250):
    r = 5 + i
    oid = f'ORD-{26001 + i}'
    dt = start_dt + datetime.timedelta(days=random.randint(0, 170))
    reg = random.choice(regions)
    rep = random.choice(reps_by_reg[reg])
    cat = random.choice(cats)
    chn = random.choice(channels)
    units = random.randint(1, 25)
    rev = round(units * random.randint(900, 6200) / 100) * 100
    vals = [oid, dt, reg, rep, cat, chn, units, rev]
    fill = zebra_fill if i % 2 == 1 else PatternFill('solid', fgColor=WHITE)
    for c, v in enumerate(vals, start=1):
        cell = ws1.cell(r, c, v)
        cell.fill = fill
        cell.border = border
        cell.font = Font(name='Calibri', size=10)
        if c == 2:
            cell.number_format = 'yyyy-mm-dd'
            cell.alignment = Alignment(horizontal='center')
        elif c in (1, 3, 6, 7):
            cell.alignment = Alignment(horizontal='center')
        elif c == 8:
            cell.number_format = '₹#,##0'
            cell.alignment = Alignment(horizontal='right')

# Selector Panel (J2:K4)
ws1.merge_cells('J2:K2')
ws1['J2'] = 'LIVE REPORT CONTROLS'
ws1['J2'].fill = hdr_fill
ws1['J2'].font = Font(bold=True, color=WHITE, size=10)
ws1['J2'].alignment = Alignment(horizontal='center')

ws1['J3'] = 'Selected Region:'
ws1['J3'].font = sub_font
ws1['J3'].fill = sub_fill
ws1['K3'] = 'North'
ws1['K3'].fill = yel_fill
ws1['K3'].font = Font(bold=True)
ws1['K3'].alignment = Alignment(horizontal='center')

ws1['J4'] = 'Min Net Revenue (₹):'
ws1['J4'].font = sub_font
ws1['J4'].fill = sub_fill
ws1['K4'] = 50000
ws1['K4'].fill = yel_fill
ws1['K4'].font = Font(bold=True)
ws1['K4'].number_format = '₹#,##0'
ws1['K4'].alignment = Alignment(horizontal='center')
for rr in (3, 4):
    ws1.cell(rr, 10).border = border
    ws1.cell(rr, 11).border = border

# Block A (K6:O6 headers) — Live Filtered Orders Sorted High->Low by Net_Revenue
ws1.merge_cells('K5:O5')
ws1['K5'] = 'BLOCK A: LIVE MATCHING ORDERS (SORTED HIGH -> LOW BY NET REVENUE)'
ws1['K5'].fill = sub_fill
ws1['K5'].font = sub_font
for c, h in enumerate(['Order_ID', 'Order_Date', 'Sales_Rep', 'Category', 'Net_Revenue'], start=11):
    cell = ws1.cell(6, c, h)
    cell.fill = hdr_fill
    cell.font = hdr_font
    cell.alignment = Alignment(horizontal='center')
ws1.cell(7, 11).fill = grn_fill

# Block B (Q5:R6) — Unique Sorted Active Reps in Selected Region + Their Total Revenue
ws1.merge_cells('Q5:R5')
ws1['Q5'] = 'BLOCK B: DISTINCT ACTIVE REPS (A-Z) & REVENUE'
ws1['Q5'].fill = sub_fill
ws1['Q5'].font = sub_font
for c, h in enumerate(['Sales_Rep', 'Region_Revenue'], start=17):
    cell = ws1.cell(6, c, h)
    cell.fill = hdr_fill
    cell.font = hdr_font
    cell.alignment = Alignment(horizontal='center')
ws1.cell(7, 17).fill = grn_fill
ws1.cell(7, 18).fill = grn_fill

# Block C (T5:U10) — 4 Live KPIs for the Filtered Slice
ws1.merge_cells('T5:U5')
ws1['T5'] = 'BLOCK C: FILTERED SLICE KPIs'
ws1['T5'].fill = sub_fill
ws1['T5'].font = sub_font
ws1['T6'] = 'KPI Metric'
ws1['T6'].fill = hdr_fill
ws1['T6'].font = hdr_font
ws1['U6'] = 'Value'
ws1['U6'].fill = hdr_fill
ws1['U6'].font = hdr_font
for idx, lbl in enumerate(['Matching Orders', 'Total Filtered Revenue', 'Avg Deal Size', 'Top Rep in Region'], start=7):
    ws1.cell(idx, 20, lbl).border = border
    ws1.cell(idx, 20).font = Font(bold=True, size=10)
    ws1.cell(idx, 21).fill = grn_fill
    ws1.cell(idx, 21).border = border

ws1.freeze_panes = 'A5'
for col, w in {'A': 12, 'B': 13, 'C': 10, 'D': 16, 'E': 14, 'F': 10, 'G': 8, 'H': 14,
               'I': 3, 'J': 21, 'K': 13, 'L': 13, 'M': 16, 'N': 14, 'O': 15,
               'P': 3, 'Q': 18, 'R': 16, 'S': 3, 'T': 24, 'U': 18}.items():
    ws1.column_dimensions[col].width = w

# =========================================================
# SHEET 3: 02_Clean_Formula_Modeling (220 rows)
# =========================================================
ws2 = wb.create_sheet('02_Clean_Formula_Modeling')
ws2.merge_cells('A1:K1')
ws2['A1'] = 'TAB 2: CLEAN REUSABLE INVOICE & PRIORITY MODEL  (220 ORDER LINES)'
ws2['A1'].fill = hdr_fill
ws2['A1'].font = Font(bold=True, size=12, color=WHITE)
ws2['A1'].alignment = Alignment(horizontal='left', vertical='center', indent=1)
ws2.row_dimensions[1].height = 26

headers2 = ['Line_ID', 'Category', 'Units', 'Unit_Price', 'Payment_Status', 'Region',
            'Discount_Pct', 'Net_Revenue', 'Tax_INR', 'Total_Invoice', 'Priority_Flag']
for c, h in enumerate(headers2, start=1):
    cell = ws2.cell(4, c, h)
    cell.fill = hdr_fill
    cell.font = hdr_font
    cell.alignment = Alignment(horizontal='center', vertical='center')
    cell.border = border
ws2.row_dimensions[4].height = 22

statuses = ['Paid', 'Paid', 'Paid', 'Pending', 'Overdue']
for i in range(220):
    r = 5 + i
    lid = f'LN-{1001 + i}'
    cat = random.choice(cats)
    units = random.randint(1, 60)
    price = random.choice([450, 750, 1200, 1850, 2400, 3200, 4800])
    st = random.choice(statuses)
    reg = random.choice(regions)
    vals = [lid, cat, units, price, st, reg]
    fill = zebra_fill if i % 2 == 1 else PatternFill('solid', fgColor=WHITE)
    for c, v in enumerate(vals, start=1):
        cell = ws2.cell(r, c, v)
        cell.fill = fill
        cell.border = border
        cell.font = Font(name='Calibri', size=10)
        if c == 4:
            cell.number_format = '₹#,##0'
            cell.alignment = Alignment(horizontal='right')
        else:
            cell.alignment = Alignment(horizontal='center')
    for c in range(7, 12):
        cell = ws2.cell(r, c)
        cell.fill = grn_fill
        cell.border = border

# Discount slab table (M4:N9)
ws2.merge_cells('M3:N3')
ws2['M3'] = 'DISCOUNT SLABS (BY UNITS)'
ws2['M3'].fill = sub_fill
ws2['M3'].font = sub_font
ws2['M4'] = 'Min_Units'
ws2['M4'].fill = hdr_fill
ws2['M4'].font = hdr_font
ws2['N4'] = 'Discount_Pct'
ws2['N4'].fill = hdr_fill
ws2['N4'].font = hdr_font
slabs = [(1, 0.00), (10, 0.05), (20, 0.08), (35, 0.12), (50, 0.15)]
for idx, (u, d) in enumerate(slabs, start=5):
    ws2.cell(idx, 13, u).border = border
    ws2.cell(idx, 13).alignment = Alignment(horizontal='center')
    c_d = ws2.cell(idx, 14, d)
    c_d.border = border
    c_d.number_format = '0.0%'
    c_d.alignment = Alignment(horizontal='center')

# KPI Summary (M11:N16)
ws2.merge_cells('M11:N11')
ws2['M11'] = 'MODEL SUMMARY KPIs'
ws2['M11'].fill = hdr_fill
ws2['M11'].font = Font(bold=True, color=WHITE, size=10)
ws2['M11'].alignment = Alignment(horizontal='center')
kpis2 = ['Total Invoiced (₹)', 'VIP Orders Count', 'Overdue Total (₹)', 'Electronics Share %', 'Average Discount %']
for idx, k in enumerate(kpis2, start=12):
    ws2.cell(idx, 13, k).border = border
    ws2.cell(idx, 13).font = Font(bold=True, size=10)
    ws2.cell(idx, 14).fill = grn_fill
    ws2.cell(idx, 14).border = border

ws2.freeze_panes = 'A5'
for col, w in {'A': 10, 'B': 13, 'C': 8, 'D': 12, 'E': 15, 'F': 10,
               'G': 13, 'H': 14, 'I': 13, 'J': 15, 'K': 14, 'L': 3, 'M': 22, 'N': 16}.items():
    ws2.column_dimensions[col].width = w

# =========================================================
# SHEET 4: 03_Sensitivity_And_Target
# =========================================================
ws3 = wb.create_sheet('03_Sensitivity_And_Target')
ws3.merge_cells('A1:K1')
ws3['A1'] = 'TAB 3: PROFIT MODEL, TARGET VOLUMES & 2-WAY SENSITIVITY MATRIX'
ws3['A1'].fill = hdr_fill
ws3['A1'].font = Font(bold=True, size=12, color=WHITE)
ws3['A1'].alignment = Alignment(horizontal='left', vertical='center', indent=1)
ws3.row_dimensions[1].height = 26

# Assumptions block (B3:C9)
ws3.merge_cells('B3:C3')
ws3['B3'] = 'MODEL ASSUMPTIONS (INPUTS)'
ws3['B3'].fill = hdr_fill
ws3['B3'].font = hdr_font
ws3['B3'].alignment = Alignment(horizontal='center')

assump = [
    ('Selling Price / Unit', 1250, '₹#,##0'),
    ('Variable Cost / Unit', 740, '₹#,##0'),
    ('Monthly Fixed Overhead', 650000, '₹#,##0'),
    ('Current Monthly Units', 1800, '#,##0'),
    ('Income Tax Rate', 0.18, '0.0%'),
    ('Target Net Profit', 500000, '₹#,##0'),
]
for idx, (lbl, val, fmt) in enumerate(assump, start=4):
    ws3.cell(idx, 2, lbl).border = border
    ws3.cell(idx, 2).font = Font(bold=True, size=10)
    ws3.cell(idx, 2).fill = sub_fill
    cv = ws3.cell(idx, 3, val)
    cv.fill = yel_fill
    cv.border = border
    cv.number_format = fmt
    cv.alignment = Alignment(horizontal='right')

# Part A: Profit Statement (B11:C16)
ws3.merge_cells('B11:C11')
ws3['B11'] = 'PART A: MONTHLY PROFIT STATEMENT'
ws3['B11'].fill = hdr_fill
ws3['B11'].font = hdr_font
ws3['B11'].alignment = Alignment(horizontal='center')
stmt = ['Total Revenue', 'Total Variable Cost', 'Contribution Margin', 'Profit Before Tax', 'Net Profit After Tax']
for idx, lbl in enumerate(stmt, start=12):
    ws3.cell(idx, 2, lbl).border = border
    ws3.cell(idx, 2).font = Font(bold=(idx == 16), size=10)
    cv = ws3.cell(idx, 3)
    cv.fill = grn_fill
    cv.border = border
    cv.number_format = '₹#,##0'

# Part B: Target Volume Scenarios (E3:G7)
ws3.merge_cells('E3:G3')
ws3['E3'] = 'PART B: REQUIRED UNITS FOR TARGET NET PROFIT'
ws3['E3'].fill = hdr_fill
ws3['E3'].font = hdr_font
ws3['E3'].alignment = Alignment(horizontal='center')
for c, h in enumerate(['Scenario', 'Required Units', 'Check Net Profit'], start=5):
    cell = ws3.cell(4, c, h)
    cell.fill = sub_fill
    cell.font = sub_font
    cell.alignment = Alignment(horizontal='center')
    cell.border = border

scenarios = [('Break-Even (₹0)', 0), ('Target Profit (₹5L)', 500000), ('Stretch Target (₹10L)', 1000000)]
for idx, (lbl, _) in enumerate(scenarios, start=5):
    ws3.cell(idx, 5, lbl).border = border
    ws3.cell(idx, 5).font = Font(bold=True, size=10)
    ws3.cell(idx, 6).fill = grn_fill
    ws3.cell(idx, 6).border = border
    ws3.cell(idx, 6).number_format = '#,##0'
    ws3.cell(idx, 7).fill = grn_fill
    ws3.cell(idx, 7).border = border
    ws3.cell(idx, 7).number_format = '₹#,##0'

# Part C: 2-Way Sensitivity Matrix (E10:K18)
ws3.merge_cells('E10:K10')
ws3['E10'] = 'PART C: NET PROFIT SENSITIVITY (PRICE x MONTHLY UNITS — GREEN PROFIT / RED LOSS)'
ws3['E10'].fill = hdr_fill
ws3['E10'].font = hdr_font
ws3['E10'].alignment = Alignment(horizontal='center')

ws3.cell(11, 5, 'Price \\ Units').fill = sub_fill
ws3.cell(11, 5).font = sub_font
ws3.cell(11, 5).alignment = Alignment(horizontal='center')
ws3.cell(11, 5).border = border

vols = [1200, 1500, 1800, 2100, 2400, 2700]
for j, v in enumerate(vols):
    cv = ws3.cell(11, 6 + j, v)
    cv.fill = sub_fill
    cv.font = sub_font
    cv.alignment = Alignment(horizontal='center')
    cv.number_format = '#,##0'
    cv.border = border

prices = [1050, 1100, 1150, 1200, 1250, 1300, 1350]
for i, p in enumerate(prices):
    rr = 12 + i
    cp = ws3.cell(rr, 5, p)
    cp.fill = sub_fill
    cp.font = sub_font
    cp.alignment = Alignment(horizontal='center')
    cp.number_format = '₹#,##0'
    cp.border = border
    for j in range(len(vols)):
        cell = ws3.cell(rr, 6 + j)
        cell.fill = grn_fill
        cell.border = border
        cell.number_format = '₹#,##0'

for col, w in {'A': 3, 'B': 25, 'C': 16, 'D': 4, 'E': 22, 'F': 15, 'G': 15, 'H': 14, 'I': 14, 'J': 14, 'K': 14}.items():
    ws3.column_dimensions[col].width = w

wb.save(OUT_PATH)
print('Generated:', OUT_PATH)
