import os
import random
from datetime import date, timedelta
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

random.seed(2026)

OUT_DIR = r"d:\Projects\Antigravity Excel\Excel_Mastery_Tests\Day_02_Logic_Lookups_And_Tables"
os.makedirs(OUT_DIR, exist_ok=True)
OUT_FILE = os.path.join(OUT_DIR, "Day_02_Test.xlsx")

wb = openpyxl.Workbook()

FONT = "Calibri"
f_title = Font(name=FONT, size=14, bold=True, color="FFFFFF")
f_sec = Font(name=FONT, size=11, bold=True, color="1F4E78")
f_hdr = Font(name=FONT, size=10, bold=True, color="FFFFFF")
f_body = Font(name=FONT, size=10, color="000000")
f_bold = Font(name=FONT, size=10, bold=True, color="000000")
f_note = Font(name=FONT, size=9, italic=True, color="595959")

fill_navy = PatternFill("solid", fgColor="1F4E78")
fill_slate = PatternFill("solid", fgColor="2F5597")
fill_answer = PatternFill("solid", fgColor="E2EFDA")
fill_warn = PatternFill("solid", fgColor="FCE4D6")
fill_input = PatternFill("solid", fgColor="FFF2CC")

thin = Side(border_style="thin", color="BFBFBF")
b_grid = Border(left=thin, right=thin, top=thin, bottom=thin)

# ==========================================
# SHEET 1: Instructions
# ==========================================
ws0 = wb.active
ws0.title = "Instructions"

ws0["A1"] = "MIS TECHNICAL ASSESSMENT — MODULE 2: LOOKUPS, MULTI-CRITERIA LOGIC & CONDITIONAL AGGREGATION"
ws0["A1"].font = f_title; ws0["A1"].fill = fill_navy
ws0["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws0.merge_cells("A1:E1"); ws0.row_dimensions[1].height = 32

meta = [
    ("Practice Allocation:", "60 Minutes"),
    ("Live Interview Benchmark:", "25 Minutes total across all 3 tabs"),
    ("Strict Rules:", "Zero hardcoded numbers in calculated cells. Every lookup/summary formula must lock ranges properly when dragged."),
    ("Submission:", "Complete Tab 1 first and reply for strict grading before advancing to Tabs 2 and 3 (or submit all when finished)."),
]
for idx, (k, v) in enumerate(meta, start=3):
    ws0.cell(idx, 1, k).font = f_bold
    ws0.cell(idx, 2, v).font = f_body
    ws0.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=5)

tabs_info = [
    ("Tab", "Core Competency Tested", "Deliverable Summary", "Interview Time"),
    ("01_Lookup_And_Pricing", "Exact lookup, Left-lookup, Error handling, Bracket tier match, Multi-rule classification",
     "220 order lines (A5:D224). Pull Product Name (left of SKU in catalog!), Category, Unit Cost, List Price, Bulk Discount % by Qty slab, "
     "Net Sales, Gross Margin $, Gross Margin %, and Deal Status. Handle 4 invalid SKUs cleanly as 'Invalid SKU'.", "9 min"),
    ("02_Sales_Aggregation", "Structured Excel Tables, Multi-condition Sum/Count/Average, 2D Matrix Summary",
     "240 sales transactions (A5:G244). Convert raw range into an Excel Table named 'tbl_Sales'. Build the 4x4 Region x Category Revenue matrix, "
     "Channel KPIs, and High-Value Order metrics using dynamic multi-criteria formulas.", "8 min"),
    ("03_Payroll_Commission", "Tiered payout logic, Clawback disqualification rules, Conditional averages",
     "180 sales reps (A5:F184). Determine Attainment %, Commission Rate from sales slabs, Eligibility ('Yes'/'No' based on Returns <= 8% and Compliance = 'Yes'), "
     "Final Commission $, Bonus Flag, and 4 summary KPIs.", "8 min"),
]
for j, h in enumerate(tabs_info[0], start=1):
    c = ws0.cell(9, j, h)
    c.font = f_hdr; c.fill = fill_slate; c.border = b_grid; c.alignment = Alignment(horizontal="center")
ws0.row_dimensions[9].height = 24

for i, row in enumerate(tabs_info[1:], start=10):
    ws0.row_dimensions[i].height = 54
    for j, val in enumerate(row, start=1):
        c = ws0.cell(i, j, val)
        c.font = f_bold if j == 1 else f_body
        c.border = b_grid
        c.alignment = Alignment(wrap_text=True, vertical="center")

ws0.column_dimensions["A"].width = 24
ws0.column_dimensions["B"].width = 38
ws0.column_dimensions["C"].width = 68
ws0.column_dimensions["D"].width = 16
ws0.column_dimensions["E"].width = 14


# ==========================================
# SHEET 2: 01_Lookup_And_Pricing (220 rows)
# ==========================================
ws1 = wb.create_sheet("01_Lookup_And_Pricing")

ws1["A1"] = "TASK 1 — SKU LOOKUPS, LEFT-LOOKUP, ERROR HANDLING & MARGIN CLASSIFICATION (220 ORDERS)"
ws1["A1"].font = f_title; ws1["A1"].fill = fill_navy
ws1.merge_cells("A1:S1"); ws1.row_dimensions[1].height = 28

ws1["A2"] = "Rules: Missing/unknown SKUs must display 'Invalid SKU' across E:M (not #N/A). Deal_Status (M): 'Flagged' if Margin% < 15% OR (Qty >= 100 AND Bulk_Disc >= 15%); 'VIP' if Net_Sales >= $5,000 AND Margin% >= 30%; else 'Standard'."
ws1["A2"].font = f_bold; ws1["A2"].fill = fill_warn
ws1.merge_cells("A2:M2"); ws1.row_dimensions[2].height = 28
ws1["A2"].alignment = Alignment(wrap_text=True, vertical="center")

# Reference Catalog (Cols O:S, Note: Product_Name is to the LEFT of SKU_Code!)
ws1["O4"] = "PRODUCT CATALOG (UNSORTED)"
ws1["O4"].font = f_sec
cat_hdrs = ["Product_Name", "Category", "SKU_Code", "Unit_Cost", "List_Price"]
for j, h in enumerate(cat_hdrs, start=15):
    c = ws1.cell(5, j, h)
    c.font = f_hdr; c.fill = fill_navy; c.border = b_grid; c.alignment = Alignment(horizontal="center")

catalog = [
    ("Wireless Mouse", "Accessories", "SKU-409", 11.50, 29.00),
    ("27-inch 4K Monitor", "Monitors", "SKU-104", 195.00, 349.00),
    ("USB-C Docking Hub", "Accessories", "SKU-882", 34.00, 79.00),
    ("Enterprise Firewall", "Networking", "SKU-215", 420.00, 799.00),
    ("Mechanical Keyboard", "Accessories", "SKU-330", 38.00, 89.00),
    ("Ultrabook Pro 14", "Laptops", "SKU-501", 680.00, 1199.00),
    ("Mesh Wi-Fi Router", "Networking", "SKU-712", 82.00, 159.00),
    ("Noise-Cancel Headset", "Audio", "SKU-190", 54.00, 129.00),
    ("Workstation Laptop 16", "Laptops", "SKU-640", 980.00, 1699.00),
    ("34-inch Ultrawide", "Monitors", "SKU-905", 340.00, 599.00),
    ("Conference Speaker", "Audio", "SKU-278", 65.00, 149.00),
    ("24-Port Managed Switch", "Networking", "SKU-455", 160.00, 299.00),
    ("Ergonomic Laptop Stand", "Accessories", "SKU-118", 16.00, 39.00),
    ("Budget Chromebook", "Laptops", "SKU-603", 190.00, 289.00),
    ("Portable SSD 2TB", "Storage", "SKU-799", 78.00, 149.00),
]
for idx, row_vals in enumerate(catalog, start=6):
    for j, val in enumerate(row_vals, start=15):
        c = ws1.cell(idx, j, val); c.border = b_grid; c.font = f_body; c.fill = fill_input
        if j in (18, 19):
            c.number_format = "$#,##0.00"

# Bulk Discount Slabs (O23:P28)
ws1["O22"] = "BULK QTY DISCOUNT SLABS"
ws1["O22"].font = f_sec
for j, h in enumerate(["Min_Qty", "Bulk_Discount_Pct"], start=15):
    c = ws1.cell(23, j, h); c.font = f_hdr; c.fill = fill_navy; c.border = b_grid; c.alignment = Alignment(horizontal="center")

slabs = [(1, 0.00), (10, 0.05), (25, 0.10), (50, 0.15), (100, 0.20)]
for idx, (mq, dp) in enumerate(slabs, start=24):
    c1 = ws1.cell(idx, 15, mq); c1.border = b_grid; c1.fill = fill_input; c1.alignment = Alignment(horizontal="center")
    c2 = ws1.cell(idx, 16, dp); c2.border = b_grid; c2.fill = fill_input; c2.number_format = "0.0%"

# Main 220-row order table A4:M224
hdrs1 = [
    "Order_Line_ID", "Order_Date", "SKU_Code", "Order_Qty",
    "Product_Name", "Category", "Unit_Cost", "List_Price",
    "Bulk_Disc_Pct", "Net_Sales", "Gross_Margin_$", "Gross_Margin_%", "Deal_Status"
]
for j, h in enumerate(hdrs1, start=1):
    c = ws1.cell(4, j, h)
    c.font = f_hdr; c.fill = fill_slate; c.border = b_grid; c.alignment = Alignment(horizontal="center", wrap_text=True)
ws1.row_dimensions[4].height = 28

sku_pool = [c[2] for c in catalog]
bad_rows = {19, 64, 133, 198}
base_dt = date(2026, 1, 3)

for i in range(1, 221):
    r = 4 + i
    lid = f"LN-{5000 + i}"
    dt = base_dt + timedelta(days=random.randint(0, 175))
    sku = f"SKU-99{i%9}" if i in bad_rows else random.choice(sku_pool)
    qty = random.choice([2, 5, 8, 12, 18, 28, 42, 60, 85, 110, 140])

    for j, v in enumerate([lid, dt, sku, qty], start=1):
        c = ws1.cell(r, j, v); c.border = b_grid; c.font = f_body
        if j == 2: c.number_format = "yyyy-mm-dd"
        elif j == 4: c.number_format = "#,##0"

    for j in range(5, 14):
        c = ws1.cell(r, j); c.border = b_grid
        if j in (7, 8, 10, 11): c.number_format = "$#,##0.00"
        elif j in (9, 12): c.number_format = "0.0%"
        if i == 1: c.fill = fill_answer

for col_idx, w in enumerate([14, 12, 11, 10, 22, 13, 11, 11, 13, 13, 15, 14, 12, 3, 23, 16, 11, 11, 11], start=1):
    ws1.column_dimensions[get_column_letter(col_idx)].width = w


# ==========================================
# SHEET 3: 02_Sales_Aggregation (240 rows)
# ==========================================
ws2 = wb.create_sheet("02_Sales_Aggregation")

ws2["A1"] = "TASK 2 — EXCEL TABLES & MULTI-CRITERIA CONDITIONAL AGGREGATION (240 TRANSACTIONS)"
ws2["A1"].font = f_title; ws2["A1"].fill = fill_navy
ws2.merge_cells("A1:P1"); ws2.row_dimensions[1].height = 28

ws2["A2"] = "Requirements: 1) Format A4:G244 as an Excel Table named 'tbl_Sales'  2) Populate the Region x Category Revenue Matrix (K6:N9) using ONE master formula  3) Populate Channel & High-Value KPIs (K14:L18) & Regional % Share (K22:N25)."
ws2["A2"].font = f_bold; ws2["A2"].fill = fill_warn
ws2.merge_cells("A2:P2"); ws2.row_dimensions[2].height = 28
ws2["A2"].alignment = Alignment(wrap_text=True, vertical="center")

hdrs2 = ["Txn_ID", "Txn_Date", "Region", "Category", "Channel", "Units", "Revenue"]
for j, h in enumerate(hdrs2, start=1):
    c = ws2.cell(4, j, h); c.font = f_hdr; c.fill = fill_slate; c.border = b_grid; c.alignment = Alignment(horizontal="center")

regs = ["North", "South", "East", "West"]
cats = ["Laptops", "Monitors", "Networking", "Accessories"]
chans = ["Direct", "Partner", "Online"]

for i in range(1, 241):
    r = 4 + i
    tid = f"TXN-{7000 + i}"
    tdt = date(2026, 1, 1) + timedelta(days=random.randint(0, 179))
    reg = random.choice(regs)
    cat = random.choice(cats)
    ch = random.choice(chans)
    u = random.randint(1, 35)
    rev = round(u * random.uniform(45, 420), 2)
    for j, v in enumerate([tid, tdt, reg, cat, ch, u, rev], start=1):
        c = ws2.cell(r, j, v); c.border = b_grid; c.font = f_body
        if j == 2: c.number_format = "yyyy-mm-dd"
        elif j == 6: c.number_format = "#,##0"
        elif j == 7: c.number_format = "$#,##0.00"

# Matrix 1: Region x Category Revenue (J5:O10)
ws2["J4"] = "PART A: REVENUE BY REGION & CATEGORY (ONE FORMULA IN K6:N9)"
ws2["J4"].font = f_sec
ws2["J5"] = "Region \\ Category"; ws2["J5"].font = f_hdr; ws2["J5"].fill = fill_navy; ws2["J5"].border = b_grid
for j, cat in enumerate(cats, start=11):
    c = ws2.cell(5, j, cat); c.font = f_hdr; c.fill = fill_navy; c.border = b_grid; c.alignment = Alignment(horizontal="center")
ws2["O5"] = "Region Total"; ws2["O5"].font = f_hdr; ws2["O5"].fill = fill_navy; ws2["O5"].border = b_grid

for i, reg in enumerate(regs, start=6):
    c = ws2.cell(i, 10, reg); c.font = f_bold; c.border = b_grid
    for j in range(11, 15):
        cell = ws2.cell(i, j); cell.border = b_grid; cell.number_format = "$#,##0.00"
        if i == 6 and j == 11: cell.fill = fill_answer
    tot = ws2.cell(i, 15); tot.border = b_grid; tot.number_format = "$#,##0.00"; tot.font = f_bold
    if i == 6: tot.fill = fill_answer

# Part B KPIs (J13:L18)
ws2["J13"] = "PART B: MULTI-CONDITION BUSINESS KPIs"
ws2["J13"].font = f_sec
kpis2 = [
    ("Direct Channel Orders (Count)", "#,##0"),
    ("East Laptops Revenue ($)", "$#,##0.00"),
    ("Online Orders >= $2,500 (Count)", "#,##0"),
    ("West Monitors Avg Revenue ($)", "$#,##0.00"),
    ("All Orders Under $500 Revenue ($)", "$#,##0.00"),
]
for idx, (lbl, nf) in enumerate(kpis2, start=14):
    cl = ws2.cell(idx, 10, lbl); cl.font = f_bold; cl.border = b_grid
    ws2.merge_cells(start_row=idx, start_column=10, end_row=idx, end_column=11)
    cv = ws2.cell(idx, 12); cv.border = b_grid; cv.fill = fill_answer; cv.number_format = nf

# Part C: % of Regional Total (J21:N25)
ws2["J20"] = "PART C: CATEGORY % SHARE WITHIN EACH REGION (EACH ROW SUMS TO 100%)"
ws2["J20"].font = f_sec
ws2["J21"] = "Region \\ Category"; ws2["J21"].font = f_hdr; ws2["J21"].fill = fill_navy; ws2["J21"].border = b_grid
for j, cat in enumerate(cats, start=11):
    c = ws2.cell(21, j, cat); c.font = f_hdr; c.fill = fill_navy; c.border = b_grid; c.alignment = Alignment(horizontal="center")
for i, reg in enumerate(regs, start=22):
    c = ws2.cell(i, 10, reg); c.font = f_bold; c.border = b_grid
    for j in range(11, 15):
        cell = ws2.cell(i, j); cell.border = b_grid; cell.number_format = "0.0%"
        if i == 22 and j == 11: cell.fill = fill_answer

for col_idx, w in enumerate([12, 12, 10, 13, 10, 8, 13, 3, 2, 20, 14, 14, 14, 14, 15], start=1):
    ws2.column_dimensions[get_column_letter(col_idx)].width = w


# ==========================================
# SHEET 4: 03_Payroll_Commission (180 reps)
# ==========================================
ws3 = wb.create_sheet("03_Payroll_Commission")

ws3["A1"] = "TASK 3 — COMMISSION TIERS, CLAWBACK ELIGIBILITY & PAYROLL AUDIT (180 REPS)"
ws3["A1"].font = f_title; ws3["A1"].fill = fill_navy
ws3.merge_cells("A1:P1"); ws3.row_dimensions[1].height = 28

ws3["A2"] = "Rules: Eligibility = 'Yes' only if Returns_Pct <= 8.0% AND Compliance_Pass = 'Yes'. Commission_Rate comes from Sales_Achieved slabs (N5:O9). Ineligible reps receive $0.00 commission. Bonus_Eligible = 'Bonus' if Tenure_Yrs >= 2 AND Attainment% >= 110% AND Eligible = 'Yes', else 'No'."
ws3["A2"].font = f_bold; ws3["A2"].fill = fill_warn
ws3.merge_cells("A2:L2"); ws3.row_dimensions[2].height = 30
ws3["A2"].alignment = Alignment(wrap_text=True, vertical="center")

# Commission Slabs N4:O9
ws3["N4"] = "Min_Sales"; ws3["O4"] = "Comm_Rate"
ws3["N4"].font = f_hdr; ws3["N4"].fill = fill_navy; ws3["N4"].border = b_grid
ws3["O4"].font = f_hdr; ws3["O4"].fill = fill_navy; ws3["O4"].border = b_grid

comm_slabs = [(0, 0.02), (50000, 0.04), (100000, 0.06), (150000, 0.08), (200000, 0.10)]
for idx, (ms, cr) in enumerate(comm_slabs, start=5):
    c1 = ws3.cell(idx, 14, ms); c1.border = b_grid; c1.fill = fill_input; c1.number_format = "$#,##0"
    c2 = ws3.cell(idx, 15, cr); c2.border = b_grid; c2.fill = fill_input; c2.number_format = "0.0%"

# Summary KPIs N12:O16
ws3["N11"] = "PAYROLL AUDIT KPIs"
ws3["N11"].font = f_sec
pay_kpis = [
    ("Total Commission Payout ($)", "$#,##0.00"),
    ("Eligible Reps Count", "#,##0"),
    ("Disqualified Reps Count", "#,##0"),
    ("Avg Payout (Eligible Reps Only)", "$#,##0.00"),
    ("Bonus Recipients Count", "#,##0"),
]
for idx, (lbl, nf) in enumerate(pay_kpis, start=12):
    cl = ws3.cell(idx, 14, lbl); cl.font = f_bold; cl.border = b_grid
    cv = ws3.cell(idx, 15); cv.border = b_grid; cv.fill = fill_answer; cv.number_format = nf

hdrs3 = [
    "Rep_ID", "Tenure_Yrs", "Quota", "Sales_Achieved", "Returns_Pct", "Compliance_Pass",
    "Attainment_%", "Comm_Rate", "Eligible", "Final_Commission_$", "Bonus_Eligible"
]
for j, h in enumerate(hdrs3, start=1):
    c = ws3.cell(4, j, h); c.font = f_hdr; c.fill = fill_slate; c.border = b_grid; c.alignment = Alignment(horizontal="center", wrap_text=True)
ws3.row_dimensions[4].height = 28

for i in range(1, 181):
    r = 4 + i
    rid = f"REP-{400 + i}"
    ten = round(random.uniform(0.4, 7.5), 1)
    q = random.choice([80000, 100000, 125000, 150000, 180000])
    sales = round(random.uniform(22000, 245000), 2)
    ret = round(random.uniform(0.005, 0.125), 3)
    comp = "No" if random.random() < 0.12 else "Yes"

    for j, v in enumerate([rid, ten, q, sales, ret, comp], start=1):
        c = ws3.cell(r, j, v); c.border = b_grid; c.font = f_body
        if j in (3, 4): c.number_format = "$#,##0.00"
        elif j == 5: c.number_format = "0.0%"
        elif j in (2, 6): c.alignment = Alignment(horizontal="center")

    for j in range(7, 12):
        c = ws3.cell(r, j); c.border = b_grid
        if j in (7, 8): c.number_format = "0.0%"
        elif j == 10: c.number_format = "$#,##0.00"
        if i == 1: c.fill = fill_answer

for col_idx, w in enumerate([10, 11, 13, 15, 12, 16, 13, 12, 10, 18, 14, 3, 2, 28, 16], start=1):
    ws3.column_dimensions[get_column_letter(col_idx)].width = w

wb.save(OUT_FILE)
print(f"Successfully generated: {OUT_FILE}")
