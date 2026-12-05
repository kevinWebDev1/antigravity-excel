import os
import random
from datetime import date, timedelta
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

random.seed(909)

OUT_DIR = r"d:\Projects\Antigravity Excel\Excel_Mastery_Tests\EDP_Mock_Test_Maruti_Suzuki"
os.makedirs(OUT_DIR, exist_ok=True)
OUT_FILE = os.path.join(OUT_DIR, "Maruti_EDP_Interview_Mock.xlsx")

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

ws0["A1"] = "MARUTI SUZUKI DEALERSHIP — LIVE EDP COMPUTER OPERATOR PRACTICAL MOCK TEST"
ws0["A1"].font = f_title; ws0["A1"].fill = fill_navy
ws0.merge_cells("A1:E1"); ws0.row_dimensions[1].height = 32
ws0["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)

meta = [
    ("STRICT TIME LIMIT:", "25 MINUTES TOTAL (Start a stopwatch before opening Tab 1!)"),
    ("Pass Standard:", ">= 90% accuracy with zero #N/A / #VALUE! errors and locked ($) formulas."),
    ("Role Simulation:", "Daily DMS Export Cleaning, On-Road Billing Reconciliation & Branch MIS Reporting."),
    ("Zero Hints Rule:", "Use any clean Excel formulas or built-in tools you know. No hardcoded answers in calculated cells."),
]
for idx, (k, v) in enumerate(meta, start=3):
    ws0.cell(idx, 1, k).font = f_bold
    ws0.cell(idx, 2, v).font = f_body
    ws0.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=5)

tasks = [
    ("Tab", "EDP Real-World Task", "Exact Deliverables", "Target Time"),
    ("01_DMS_Raw_Dump", "Sanitize 300-row DMS Booking & Retail Export",
     "Create sheet '01_Clean_Bookings' (300 unique Booking_IDs, remove 6 duplicates & blank spacer rows). "
     "Clean Branch/Model spacing & Title Case, standardize Phone to 10 digits, fix mixed Dates to yyyy-mm-dd, "
     "convert Price/Discount text to INR numbers. Add Net_Billing_INR and Delivery_TAT_Days ('Pending' if not delivered). "
     "Highlight Cancelled rows Light Red and Discount > 35,000 Light Yellow.", "10 min"),
    ("02_Billing_Reconciliation", "250 Retail Invoices — Model Master & On-Road Calculation",
     "Pull Model_Name (left of Model_Code in Master M5:Q13!), Fuel_Type, Ex_Showroom_INR, RTO_Tax_%. "
     "Handle 3 unknown Model_Codes cleanly as 'Check Master'. Calculate Insurance (4.5% of Ex-Showroom), "
     "On_Road_Price_INR, Balance_Due_INR, and Exec_Incentive_INR from M16:N20 slabs based on Ex_Showroom_INR.", "8 min"),
    ("03_Dealer_MIS_Summary", "Branch x Model Retail MIS & Executive KPIs (300 rows)",
     "Populate the Branch x Model Retail Units matrix (L6:P9) & Net Billing matrix (L14:P17) for 'Retail' status orders ONLY. "
     "Compute all 6 Showroom KPIs (M21:M26): Total Retail Units, Total Retail Revenue, Pending Bookings, "
     "Cancellation Rate %, SBI Finance Revenue Share %, and Hardoi Main Avg Discount.", "7 min"),
]
for j, h in enumerate(tasks[0], start=1):
    c = ws0.cell(9, j, h)
    c.font = f_hdr; c.fill = fill_slate; c.border = b_grid; c.alignment = Alignment(horizontal="center")
ws0.row_dimensions[9].height = 24

for i, row in enumerate(tasks[1:], start=10):
    ws0.row_dimensions[i].height = 60
    for j, val in enumerate(row, start=1):
        c = ws0.cell(i, j, val)
        c.font = f_bold if j == 1 else f_body
        c.border = b_grid
        c.alignment = Alignment(wrap_text=True, vertical="center")

ws0.column_dimensions["A"].width = 25
ws0.column_dimensions["B"].width = 36
ws0.column_dimensions["C"].width = 72
ws0.column_dimensions["D"].width = 14
ws0.column_dimensions["E"].width = 14


# ==========================================
# SHEET 2: 01_DMS_Raw_Dump (300 unique + 6 dups + 4 blanks)
# ==========================================
ws1 = wb.create_sheet("01_DMS_Raw_Dump")

ws1["A1"] = "MARUTI DMS DAILY BOOKING & RETAIL DUMP — HARDOI TERRITORY (RAW EXPORT)"
ws1["A1"].font = f_title; ws1["A1"].fill = fill_navy
ws1.merge_cells("A1:I1"); ws1.row_dimensions[1].height = 28

hdrs1 = ["Booking_ID", "Booking_Date", "Delivery_Date", "Branch", "Model_Variant", "Customer_Phone", "Booking_Status", "Ex_Showroom_INR", "Discount_INR"]
for j, h in enumerate(hdrs1, start=1):
    c = ws1.cell(3, j, h); c.font = f_hdr; c.fill = fill_slate; c.border = b_grid; c.alignment = Alignment(horizontal="center")

branches = ["Hardoi Main", "  hardoi main ", "LUCKNOW RD", "lucknow rd ", "Sandila", " sandila", "Shahabad", "SHAHABAD "]
models = [
    ("Swift ZXI", 785000), ("  baleno alpha ", 945000), ("BREZZA VXI", 965000),
    ("Fronx Delta+", 875000), ("Grand Vitara", 1280000), ("  wagonr vxi ", 625000),
    ("Dzire ZXI+", 895000), ("Ertiga VXI ", 985000)
]
statuses = ["Retail", "Retail", "Retail", "Booked", "Cancelled"]

raw1 = []
base_d = date(2026, 7, 1)
for i in range(1, 301):
    bid = f"BK-{26000 + i}"
    bdt = base_d + timedelta(days=random.randint(0, 145))
    st = random.choice(statuses)
    if st == "Retail":
        ddt = bdt + timedelta(days=random.randint(2, 28))
    else:
        ddt = ""

    # Mix booking date formats (real date, YYYY-MM-DD, DD/MM/YYYY)
    m = i % 3
    bdt_val = bdt if m == 0 else (bdt.strftime("%Y-%m-%d") if m == 1 else bdt.strftime("%d/%m/%Y"))
    br = random.choice(branches)
    mod, pr = random.choice(models)
    d10 = f"{random.randint(70000,99999)}{random.randint(10000,99999)}"
    ph = random.choice([f"+91-{d10[:5]}-{d10[5:]}", f" 91 {d10} ", f"({d10[:3]}) {d10[3:]}"])
    pr_val = f"Rs.{pr:,}" if i % 4 == 0 else pr
    disc = random.choice([0, 10000, 15000, 25000, 35000, 45000])
    disc_val = f" {disc} " if i % 5 == 0 else disc
    raw1.append((bid, bdt_val, ddt, br, mod, ph, st, pr_val, disc_val))

# Inject 6 exact duplicates
for d_idx in [5, 38, 92, 145, 210, 265]:
    raw1.append(raw1[d_idx])
random.shuffle(raw1)

curr_r = 4
for idx, rec in enumerate(raw1):
    if idx in (40, 115, 195, 260):
        curr_r += 1  # blank row trap
    for j, v in enumerate(rec, start=1):
        c = ws1.cell(curr_r, j, v); c.border = b_grid; c.font = f_body
        if j in (2, 3) and isinstance(v, date): c.number_format = "yyyy-mm-dd"
    curr_r += 1

for col_idx, w in enumerate([12, 14, 14, 15, 18, 18, 14, 16, 13], start=1):
    ws1.column_dimensions[get_column_letter(col_idx)].width = w


# ==========================================
# SHEET 3: 02_Billing_Reconciliation (250 rows)
# ==========================================
ws2 = wb.create_sheet("02_Billing_Reconciliation")

ws2["A1"] = "TASK 2 — RETAIL ON-ROAD BILLING & EXECUTIVE INCENTIVE RECONCILIATION (250 INVOICES)"
ws2["A1"].font = f_title; ws2["A1"].fill = fill_navy
ws2.merge_cells("A1:Q1"); ws2.row_dimensions[1].height = 28

ws2["A2"] = "Rules: Unknown Model_Codes must display 'Check Master' across E:K. Insurance = 4.5% of Ex_Showroom. On_Road_Price = Ex_Showroom * (1 + RTO_Tax_%) + Insurance. Balance_Due = On_Road_Price - Advance_Paid. Incentive from M16:N20 slabs on Ex_Showroom."
ws2["A2"].font = f_bold; ws2["A2"].fill = fill_warn
ws2.merge_cells("A2:K2"); ws2.row_dimensions[2].height = 30
ws2["A2"].alignment = Alignment(wrap_text=True, vertical="center")

# Model Master M4:Q13 (Model_Name is LEFT of Model_Code!)
ws2["M4"] = "MARUTI MODEL MASTER"
ws2["M4"].font = f_sec
for j, h in enumerate(["Model_Name", "Fuel_Type", "Model_Code", "Ex_Showroom_INR", "RTO_Tax_%"], start=13):
    c = ws2.cell(5, j, h); c.font = f_hdr; c.fill = fill_navy; c.border = b_grid; c.alignment = Alignment(horizontal="center")

master = [
    ("Alto K10 VXI", "Petrol", "MS-AK10", 515000, 0.08),
    ("WagonR ZXI", "CNG", "MS-WGR", 685000, 0.08),
    ("Swift ZXI+", "Petrol", "MS-SWF", 895000, 0.09),
    ("Dzire VXI", "CNG", "MS-DZR", 845000, 0.09),
    ("Baleno Alpha", "Petrol", "MS-BLN", 945000, 0.09),
    ("Fronx Turbo", "Petrol", "MS-FRX", 1085000, 0.10),
    ("Brezza ZXI", "Petrol", "MS-BRZ", 1125000, 0.10),
    ("Grand Vitara Zeta", "Hybrid", "MS-GVT", 1395000, 0.10),
]
for idx, row_vals in enumerate(master, start=6):
    for j, val in enumerate(row_vals, start=13):
        c = ws2.cell(idx, j, val); c.border = b_grid; c.fill = fill_input; c.font = f_body
        if j == 16: c.number_format = "#,##0"
        elif j == 17: c.number_format = "0.0%"

# Incentive Slabs M15:N20
ws2["M15"] = "EXECUTIVE INCENTIVE SLABS"
ws2["M15"].font = f_sec
ws2["M16"] = "Min_Ex_Showroom"; ws2["N16"] = "Incentive_INR"
ws2["M16"].font = f_hdr; ws2["M16"].fill = fill_navy; ws2["M16"].border = b_grid
ws2["N16"].font = f_hdr; ws2["N16"].fill = fill_navy; ws2["N16"].border = b_grid

inc_slabs = [(0, 2000), (700000, 3500), (1000000, 5500), (1300000, 8000)]
for idx, (mx, inc) in enumerate(inc_slabs, start=17):
    c1 = ws2.cell(idx, 13, mx); c1.border = b_grid; c1.fill = fill_input; c1.number_format = "#,##0"
    c2 = ws2.cell(idx, 14, inc); c2.border = b_grid; c2.fill = fill_input; c2.number_format = "#,##0"

hdrs2 = [
    "Invoice_No", "Model_Code", "Exec_ID", "Advance_Paid",
    "Model_Name", "Fuel_Type", "Ex_Showroom_INR", "RTO_Tax_%",
    "Insurance_INR", "On_Road_Price_INR", "Balance_Due_INR", "Exec_Incentive_INR"
]
for j, h in enumerate(hdrs2, start=1):
    c = ws2.cell(4, j, h); c.font = f_hdr; c.fill = fill_slate; c.border = b_grid; c.alignment = Alignment(horizontal="center", wrap_text=True)
ws2.row_dimensions[4].height = 28

codes = [m[2] for m in master]
bad_inv = {14, 98, 187}
for i in range(1, 251):
    r = 4 + i
    inv = f"INV-{8000 + i}"
    mc = f"MS-ERR{i%3}" if i in bad_inv else random.choice(codes)
    eid = f"EMP-{random.randint(101, 115)}"
    adv = random.choice([11000, 25000, 50000, 100000, 250000])
    for j, v in enumerate([inv, mc, eid, adv], start=1):
        c = ws2.cell(r, j, v); c.border = b_grid; c.font = f_body
        if j == 4: c.number_format = "#,##0"
    for j in range(5, 13):
        c = ws2.cell(r, j); c.border = b_grid
        if j == 8: c.number_format = "0.0%"
        elif j in (7, 9, 10, 11, 12): c.number_format = "#,##0"
        if i == 1: c.fill = fill_answer

for col_idx, w in enumerate([12, 12, 10, 13, 18, 10, 15, 10, 13, 17, 15, 17, 18, 14, 12, 15, 11], start=1):
    ws2.column_dimensions[get_column_letter(col_idx)].width = w


# ==========================================
# SHEET 4: 03_Dealer_MIS_Summary (300 clean rows)
# ==========================================
ws3 = wb.create_sheet("03_Dealer_MIS_Summary")

ws3["A1"] = "TASK 3 — DAILY SHOWROOM MIS REPORT & EXECUTIVE KPIs (300 RECORDS)"
ws3["A1"].font = f_title; ws3["A1"].fill = fill_navy
ws3.merge_cells("A1:O1"); ws3.row_dimensions[1].height = 28

ws3["A2"] = "Rules: Part A (L6:P9) & Part B (L14:P17) must count/sum ONLY rows where Booking_Status = 'Retail'. Add Row Totals in Col P. Format A4:I304 as a Table if preferred."
ws3["A2"].font = f_bold; ws3["A2"].fill = fill_warn
ws3.merge_cells("A2:O2"); ws3.row_dimensions[2].height = 26

hdrs3 = ["Booking_ID", "Booking_Date", "Branch", "Model", "Finance_Type", "Booking_Status", "Ex_Showroom_INR", "Discount_INR", "Net_Billing_INR"]
for j, h in enumerate(hdrs3, start=1):
    c = ws3.cell(4, j, h); c.font = f_hdr; c.fill = fill_slate; c.border = b_grid; c.alignment = Alignment(horizontal="center")

br_list = ["Hardoi Main", "Lucknow Rd", "Sandila", "Shahabad"]
mod_list = [("Swift", 785000), ("Baleno", 945000), ("Brezza", 965000), ("WagonR", 625000)]
fin_list = ["SBI Loan", "HDFC Loan", "Maruti Finance", "Cash"]
st_list = ["Retail", "Retail", "Retail", "Booked", "Cancelled"]

for i in range(1, 301):
    r = 4 + i
    bid = f"BK-{31000 + i}"
    dt = date(2026, 7, 1) + timedelta(days=random.randint(0, 145))
    br = random.choice(br_list)
    mod, pr = random.choice(mod_list)
    fin = random.choice(fin_list)
    st = random.choice(st_list)
    disc = random.choice([0, 10000, 20000, 30000, 40000])
    net = pr - disc
    for j, v in enumerate([bid, dt, br, mod, fin, st, pr, disc, net], start=1):
        c = ws3.cell(r, j, v); c.border = b_grid; c.font = f_body
        if j == 2: c.number_format = "yyyy-mm-dd"
        elif j in (7, 8, 9): c.number_format = "#,##0"

# Part A: Retail Units Matrix K5:O9
ws3["K4"] = "PART A: RETAIL UNITS SOLD (STATUS = 'Retail' ONLY)"
ws3["K4"].font = f_sec
ws3["K5"] = "Branch \\ Model"; ws3["K5"].font = f_hdr; ws3["K5"].fill = fill_navy; ws3["K5"].border = b_grid
for j, (mname, _) in enumerate(mod_list, start=12):
    c = ws3.cell(5, j, mname); c.font = f_hdr; c.fill = fill_navy; c.border = b_grid; c.alignment = Alignment(horizontal="center")
ws3["P5"] = "Branch Total"; ws3["P5"].font = f_hdr; ws3["P5"].fill = fill_navy; ws3["P5"].border = b_grid

for i, br in enumerate(br_list, start=6):
    c = ws3.cell(i, 11, br); c.font = f_bold; c.border = b_grid
    for j in range(12, 17):
        cell = ws3.cell(i, j); cell.border = b_grid; cell.number_format = "#,##0"
        if i == 6 and j in (12, 16): cell.fill = fill_answer

# Part B: Retail Net Billing Matrix K13:P17
ws3["K12"] = "PART B: RETAIL NET BILLING INR (STATUS = 'Retail' ONLY)"
ws3["K12"].font = f_sec
ws3["K13"] = "Branch \\ Model"; ws3["K13"].font = f_hdr; ws3["K13"].fill = fill_navy; ws3["K13"].border = b_grid
for j, (mname, _) in enumerate(mod_list, start=12):
    c = ws3.cell(13, j, mname); c.font = f_hdr; c.fill = fill_navy; c.border = b_grid; c.alignment = Alignment(horizontal="center")
ws3["P13"] = "Branch Total"; ws3["P13"].font = f_hdr; ws3["P13"].fill = fill_navy; ws3["P13"].border = b_grid

for i, br in enumerate(br_list, start=14):
    c = ws3.cell(i, 11, br); c.font = f_bold; c.border = b_grid
    for j in range(12, 17):
        cell = ws3.cell(i, j); cell.border = b_grid; cell.number_format = "#,##0"
        if i == 14 and j in (12, 16): cell.fill = fill_answer

# Part C: Showroom MIS KPIs K20:L26
ws3["K20"] = "PART C: SHOWROOM GM DAILY KPIs"
ws3["K20"].font = f_sec
kpis3 = [
    ("Total Retail Units", "#,##0"),
    ("Total Retail Net Billing (INR)", "#,##0"),
    ("Pending Booked Vehicles (Count)", "#,##0"),
    ("Cancellation Rate % (of 300 Bookings)", "0.0%"),
    ("SBI Loan Retail Revenue Share %", "0.0%"),
    ("Hardoi Main Retail Avg Discount (INR)", "#,##0"),
]
for idx, (lbl, nf) in enumerate(kpis3, start=21):
    cl = ws3.cell(idx, 11, lbl); cl.font = f_bold; cl.border = b_grid
    ws3.merge_cells(start_row=idx, start_column=11, end_row=idx, end_column=12)
    cv = ws3.cell(idx, 13); cv.border = b_grid; cv.fill = fill_answer; cv.number_format = nf

for col_idx, w in enumerate([12, 13, 14, 11, 15, 14, 15, 13, 15, 3, 16, 18, 14, 11, 11, 13], start=1):
    ws3.column_dimensions[get_column_letter(col_idx)].width = w

wb.save(OUT_FILE)
print(f"Successfully generated: {OUT_FILE}")
