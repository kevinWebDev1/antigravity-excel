import os
import random
from datetime import date, timedelta
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

random.seed(303)

OUT_DIR = r"d:\Projects\Antigravity Excel\Excel_Mastery_Tests\Day_03_Text_Validation_And_CF"
os.makedirs(OUT_DIR, exist_ok=True)
OUT_FILE = os.path.join(OUT_DIR, "Day_03_Test.xlsx")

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

ws0["A1"] = "MIS TECHNICAL ASSESSMENT — MODULE 3: TEXT PARSING, VALIDATION, CONDITIONAL FORMATTING & 2D LOOKUPS"
ws0["A1"].font = f_title; ws0["A1"].fill = fill_navy
ws0["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws0.merge_cells("A1:E1"); ws0.row_dimensions[1].height = 32

meta = [
    ("Practice Allocation:", "60 Minutes"),
    ("Live Interview Benchmark:", "25 Minutes total across all 3 tabs"),
    ("Strict Rules:", "Zero hardcoded outputs. All Conditional Formatting rules on Tab 2 must highlight full rows dynamically using formulas."),
    ("Submission:", "Complete Tab 1 first and reply for strict grading before moving to Tabs 2 and 3."),
]
for idx, (k, v) in enumerate(meta, start=3):
    ws0.cell(idx, 1, k).font = f_bold
    ws0.cell(idx, 2, v).font = f_body
    ws0.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=5)

tabs_info = [
    ("Tab", "Core Competency Tested", "Deliverable Summary", "Interview Time"),
    ("01_Text_Parsing_200Rows", "Space/case cleanup, delimiter splitting, email parsing, phone digit extraction, joining",
     "200 dirty CRM records (A5:D204). Output Clean_Full_Name (Title Case, single spaces), First_Name, Last_Name, "
     "Clean_Email (lowercase, trimmed), Email_Domain, Digits_Only_Phone (10 digits), and Summary_Tag ('Name | Domain | Phone').", "9 min"),
    ("02_Validation_And_CondFmt", "Dropdown & numeric/date Data Validation + Multi-row Formula Conditional Formatting",
     "180 expense claims (A5:G184). Enforce 3 Data Validation rules (Department dropdown from K5:K9, Amount $10-$5,000, Date in H1 2026). "
     "Apply 3 dynamic Conditional Formatting rules (Red risk row, Green fast-track row, Yellow duplicate Claim_IDs).", "8 min"),
    ("03_2D_Lookup_And_Audit", "2-dimensional Matrix Lookup (Row slab + Column header) & Freight Cost Audit",
     "160 shipments (A5:D164) + Rate Matrix (I5:N10). Pull Base_Rate by Weight_Kg slab AND Destination_Zone, "
     "apply Service_Level surcharge (Express 12%, Standard 5%), calculate Total_Freight, and build 3 KPIs in J14:K16.", "8 min"),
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

ws0.column_dimensions["A"].width = 26
ws0.column_dimensions["B"].width = 38
ws0.column_dimensions["C"].width = 68
ws0.column_dimensions["D"].width = 16
ws0.column_dimensions["E"].width = 14


# ==========================================
# SHEET 2: 01_Text_Parsing_200Rows
# ==========================================
ws1 = wb.create_sheet("01_Text_Parsing_200Rows")

ws1["A1"] = "TASK 1 — CRM CONTACT SANITIZATION & TEXT PARSING (200 RECORDS)"
ws1["A1"].font = f_title; ws1["A1"].fill = fill_navy
ws1.merge_cells("A1:K1"); ws1.row_dimensions[1].height = 28

ws1["A2"] = "Rules: Clean_Full_Name = Title Case with single spaces. Clean_Email = lowercase, no spaces. Clean_Phone_10 = strictly the last 10 digits (strip +91, dashes, dots, spaces, parentheses). Summary_Tag = 'Clean_Full_Name | Email_Domain | Clean_Phone_10'."
ws1["A2"].font = f_bold; ws1["A2"].fill = fill_warn
ws1.merge_cells("A2:K2"); ws1.row_dimensions[2].height = 28
ws1["A2"].alignment = Alignment(wrap_text=True, vertical="center")

hdrs1 = [
    "Contact_ID", "Raw_Full_Name", "Raw_Email", "Raw_Phone",
    "Clean_Full_Name", "First_Name", "Last_Name", "Clean_Email", "Email_Domain", "Clean_Phone_10", "Summary_Tag"
]
for j, h in enumerate(hdrs1, start=1):
    c = ws1.cell(4, j, h)
    c.font = f_hdr; c.fill = fill_slate; c.border = b_grid; c.alignment = Alignment(horizontal="center", wrap_text=True)
ws1.row_dimensions[4].height = 26

fnames = ["aarav", "MAYA", "liam", "Sophia", "noah", "ELENA", "ethan", "Priya", "lucas", "ZARA", "mason", "Chloe"]
lnames = ["patel", "CHEN", "miller", "Garcia", "KIM", "brooks", "nair", "SILVA", "reed", "Khan", "diaz", "COLE"]
domains = ["GlobalTech.COM", "ApexCorp.io", "BrightStar.co.in", "DeltaSupply.org", "Meridian.net"]

for i in range(1, 201):
    r = 4 + i
    cid = f"CRM-{100 + i}"
    fn = random.choice(fnames)
    ln = random.choice(lnames)
    raw_name = random.choice([
        f"  {fn}   {ln} ",
        f"{fn}  {ln}  ",
        f" {fn.upper()} {ln.lower()}",
        f"{fn.lower()}   {ln.upper()} ",
    ])
    dom = random.choice(domains)
    raw_email = random.choice([
        f" {fn}.{ln}@{dom} ",
        f"{fn.upper()}.{ln.lower()}@{dom.upper()}",
        f"  {fn}_{ln}@{dom}",
    ])
    d10 = f"{random.randint(70000,99999)}{random.randint(10000,99999)}"
    raw_phone = random.choice([
        f"+91-{d10[:5]}-{d10[5:]}",
        f"({d10[:3]}) {d10[3:6]}-{d10[6:]}",
        f"{d10[:5]}.{d10[5:]}",
        f" 91 {d10[:4]} {d10[4:]} ",
        f"{d10[:3]}-{d10[3:6]}-{d10[6:]}",
    ])
    for j, v in enumerate([cid, raw_name, raw_email, raw_phone], start=1):
        c = ws1.cell(r, j, v); c.border = b_grid; c.font = f_body
    for j in range(5, 12):
        c = ws1.cell(r, j); c.border = b_grid
        if i == 1: c.fill = fill_answer

for col_idx, w in enumerate([11, 22, 28, 19, 18, 13, 13, 28, 18, 15, 38], start=1):
    ws1.column_dimensions[get_column_letter(col_idx)].width = w


# ==========================================
# SHEET 3: 02_Validation_And_CondFmt (180 rows)
# ==========================================
ws2 = wb.create_sheet("02_Validation_And_CondFmt")

ws2["A1"] = "TASK 2 — DATA VALIDATION & FORMULA CONDITIONAL FORMATTING (180 CLAIMS)"
ws2["A1"].font = f_title; ws2["A1"].fill = fill_navy
ws2.merge_cells("A1:K1"); ws2.row_dimensions[1].height = 28

ws2["A2"] = "Data Validation (apply to B5:E184): 1) Claim_Date (B5:B184) strictly 2026-01-01 to 2026-06-30  2) Department (C5:C184) dropdown list from K5:K9  3) Amount (E5:E184) between $10 and $5,000. Conditional Formatting: 1) Highlight duplicate Claim_IDs in A5:A184 Yellow  2) Highlight full row A5:G184 Light Red if Status='Rejected' OR (Amount>2500 AND Receipt='No')  3) Highlight full row A5:G184 Light Green if Status='Approved' AND Amount<=500."
ws2["A2"].font = f_bold; ws2["A2"].fill = fill_warn
ws2.merge_cells("A2:I2"); ws2.row_dimensions[2].height = 42
ws2["A2"].alignment = Alignment(wrap_text=True, vertical="center")

ws2["K4"] = "Allowed_Departments"
ws2["K4"].font = f_hdr; ws2["K4"].fill = fill_navy; ws2["K4"].border = b_grid
depts = ["Sales", "Engineering", "Finance", "Operations", "HR"]
for idx, dp in enumerate(depts, start=5):
    c = ws2.cell(idx, 11, dp); c.border = b_grid; c.fill = fill_input; c.font = f_body

hdrs2 = ["Claim_ID", "Claim_Date", "Department", "Employee_Name", "Expense_Amount", "Receipt_Attached", "Status"]
for j, h in enumerate(hdrs2, start=1):
    c = ws2.cell(4, j, h); c.font = f_hdr; c.fill = fill_slate; c.border = b_grid; c.alignment = Alignment(horizontal="center")

emp_names = ["Aarav Patel", "Maya Chen", "Liam Miller", "Sophia Garcia", "Noah Kim", "Elena Brooks", "Priya Nair", "Lucas Reed"]
statuses = ["Approved", "Pending", "Rejected"]

for i in range(1, 181):
    r = 4 + i
    # Inject 3 duplicate Claim_IDs intentionally for CF test
    if i in (45, 112, 158):
        clm_id = f"CLM-{8000 + i - 10}"
    else:
        clm_id = f"CLM-{8000 + i}"
    cdt = date(2026, 1, 2) + timedelta(days=random.randint(0, 175))
    dep = random.choice(depts)
    emp = random.choice(emp_names)
    amt = round(random.uniform(35, 4200), 2)
    rcpt = "No" if random.random() < 0.22 else "Yes"
    st = random.choices(statuses, weights=[60, 25, 15])[0]

    for j, v in enumerate([clm_id, cdt, dep, emp, amt, rcpt, st], start=1):
        c = ws2.cell(r, j, v); c.border = b_grid; c.font = f_body
        if j == 2: c.number_format = "yyyy-mm-dd"
        elif j == 5: c.number_format = "$#,##0.00"
        elif j in (6, 7): c.alignment = Alignment(horizontal="center")

for col_idx, w in enumerate([12, 13, 14, 18, 16, 16, 12, 3, 2, 2, 20], start=1):
    ws2.column_dimensions[get_column_letter(col_idx)].width = w


# ==========================================
# SHEET 4: 03_2D_Lookup_And_Audit (160 rows)
# ==========================================
ws3 = wb.create_sheet("03_2D_Lookup_And_Audit")

ws3["A1"] = "TASK 3 — 2-DIMENSIONAL RATE MATRIX LOOKUP & FREIGHT AUDIT (160 SHIPMENTS)"
ws3["A1"].font = f_title; ws3["A1"].fill = fill_navy
ws3.merge_cells("A1:O1"); ws3.row_dimensions[1].height = 28

ws3["A2"] = "Rules: Base_Rate (E) comes from Matrix I5:N10 matching BOTH Weight_Kg (C) slab AND Zone (B). Surcharge_% (F) = 12.0% if Service_Level='Express', else 5.0%. Total_Freight (G) = Base_Rate * (1 + Surcharge_%)."
ws3["A2"].font = f_bold; ws3["A2"].fill = fill_warn
ws3.merge_cells("A2:G2"); ws3.row_dimensions[2].height = 30
ws3["A2"].alignment = Alignment(wrap_text=True, vertical="center")

# 2D Matrix I5:N10
ws3["I4"] = "SHIPPING RATE MATRIX ($ PER SHIPMENT)"
ws3["I4"].font = f_sec
ws3["I5"] = "Min_Weight_Kg"
ws3["I5"].font = f_hdr; ws3["I5"].fill = fill_navy; ws3["I5"].border = b_grid; ws3["I5"].alignment = Alignment(horizontal="center")

zones = ["Zone-1", "Zone-2", "Zone-3", "Zone-4", "Zone-5"]
for j, z in enumerate(zones, start=10):
    c = ws3.cell(5, j, z); c.font = f_hdr; c.fill = fill_navy; c.border = b_grid; c.alignment = Alignment(horizontal="center")

matrix_rows = [
    (0,   [12.00, 16.00, 21.00, 27.00, 35.00]),
    (5,   [18.00, 24.00, 31.00, 39.00, 49.00]),
    (15,  [28.00, 36.00, 46.00, 58.00, 72.00]),
    (30,  [42.00, 54.00, 68.00, 85.00, 105.00]),
    (60,  [65.00, 82.00, 102.00, 128.00, 158.00]),
]
for idx, (mw, rates) in enumerate(matrix_rows, start=6):
    cw = ws3.cell(idx, 9, mw); cw.border = b_grid; cw.fill = fill_input; cw.alignment = Alignment(horizontal="center")
    for j, rt in enumerate(rates, start=10):
        cr = ws3.cell(idx, j, rt); cr.border = b_grid; cr.fill = fill_input; cr.number_format = "$#,##0.00"

# KPIs I13:J16
ws3["I13"] = "FREIGHT AUDIT KPIs"
ws3["I13"].font = f_sec
kpis3 = [
    ("Total Freight Spend ($)", "$#,##0.00"),
    ("Express Shipments Count", "#,##0"),
    ("Zone-5 Total Freight ($)", "$#,##0.00"),
]
for idx, (lbl, nf) in enumerate(kpis3, start=14):
    cl = ws3.cell(idx, 9, lbl); cl.font = f_bold; cl.border = b_grid
    cv = ws3.cell(idx, 10); cv.border = b_grid; cv.fill = fill_answer; cv.number_format = nf

hdrs3 = ["Shipment_ID", "Destination_Zone", "Weight_Kg", "Service_Level", "Base_Rate_$", "Surcharge_%", "Total_Freight_$"]
for j, h in enumerate(hdrs3, start=1):
    c = ws3.cell(4, j, h); c.font = f_hdr; c.fill = fill_slate; c.border = b_grid; c.alignment = Alignment(horizontal="center", wrap_text=True)
ws3.row_dimensions[4].height = 28

for i in range(1, 161):
    r = 4 + i
    sid = f"SHP-{9000 + i}"
    zn = random.choice(zones)
    wt = round(random.uniform(0.5, 95.0), 1)
    srv = "Express" if random.random() < 0.35 else "Standard"
    for j, v in enumerate([sid, zn, wt, srv], start=1):
        c = ws3.cell(r, j, v); c.border = b_grid; c.font = f_body
        if j == 3: c.number_format = "0.0"
        elif j in (2, 4): c.alignment = Alignment(horizontal="center")
    for j in (5, 6, 7):
        c = ws3.cell(r, j); c.border = b_grid
        if j in (5, 7): c.number_format = "$#,##0.00"
        else: c.number_format = "0.0%"
        if i == 1: c.fill = fill_answer

for col_idx, w in enumerate([13, 17, 11, 14, 13, 13, 16, 3, 24, 14, 12, 12, 12, 12], start=1):
    ws3.column_dimensions[get_column_letter(col_idx)].width = w

wb.save(OUT_FILE)
print(f"Successfully generated: {OUT_FILE}")
