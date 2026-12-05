import os
import random
from datetime import date, timedelta
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

random.seed(42)

OUT_DIR = r"d:\Projects\Antigravity Excel\Excel_Mastery_Tests\Day_01_Foundation_And_Referencing"
os.makedirs(OUT_DIR, exist_ok=True)
OUT_FILE = os.path.join(OUT_DIR, "Day_01_Test.xlsx")

wb = openpyxl.Workbook()

# Styles
FONT_FAMILY = "Calibri"
f_title = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
f_sec = Font(name=FONT_FAMILY, size=11, bold=True, color="1F4E78")
f_hdr = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
f_subhdr = Font(name=FONT_FAMILY, size=10, bold=True, color="1F4E78")
f_body = Font(name=FONT_FAMILY, size=10, color="000000")
f_bold = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
f_input = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
f_note = Font(name=FONT_FAMILY, size=9, italic=True, color="595959")

fill_navy = PatternFill("solid", fgColor="1F4E78")
fill_slate = PatternFill("solid", fgColor="2F5597")
fill_light = PatternFill("solid", fgColor="D9E1F2")
fill_input = PatternFill("solid", fgColor="FFF2CC")
fill_answer = PatternFill("solid", fgColor="E2EFDA")
fill_warn = PatternFill("solid", fgColor="FCE4D6")

thin = Side(border_style="thin", color="BFBFBF")
med_navy = Side(border_style="medium", color="1F4E78")
b_grid = Border(left=thin, right=thin, top=thin, bottom=thin)
b_input = Border(left=med_navy, right=med_navy, top=med_navy, bottom=med_navy)

# ==========================================
# SHEET 1: Instructions
# ==========================================
ws_inst = wb.active
ws_inst.title = "Instructions"
ws_inst.views.sheetView[0].showGridLines = True

ws_inst["A1"] = "MIS TECHNICAL ASSESSMENT — MODULE 1: DATA HYGIENE, REFERENCING & DYNAMIC REPORTING"
ws_inst["A1"].font = f_title
ws_inst["A1"].fill = fill_navy
ws_inst["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws_inst.merge_cells("A1:F1")
ws_inst.row_dimensions[1].height = 32

meta = [
    ("Practice Allocation:", "60 Minutes"),
    ("Live Interview Benchmark:", "25 Minutes total across all 3 sheets"),
    ("Strict Assessment Rules:", "Zero hardcoded results where calculations belong. No merged cells or blank rows inside output tables."),
    ("Submission:", "Reply with your exact formulas/methods per task or save the workbook for automated audit."),
]
for idx, (k, v) in enumerate(meta, start=3):
    ws_inst.cell(idx, 1, k).font = f_bold
    ws_inst.cell(idx, 2, v).font = f_body
    ws_inst.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=6)

tasks_summary = [
    ("Tab", "Business Objective", "Expected Deliverable", "Interview Time"),
    ("01_Data_Hygiene", "Convert raw ERP export into an audit-ready ledger (200 unique orders).",
     "Create sheet '01_Cleaned_Data' with columns A:I (rows 1 to 201). Clean formatting anomalies, standardize text & dates, "
     "deduplicate orders, calculate Net Revenue, sort chronologically (tie-break by highest revenue), and populate K2:L6 summary metrics.", "9 min"),
    ("02_Referencing_Matrix", "Build scalable pricing, investment, and revenue tracking tables.",
     "Complete Part A (C8:J19), Part B (B26:I35), and Part C (C42:E61). "
     "Every block/column must be driven by a single master formula copied across the full range without per-cell edits.", "8 min"),
    ("03_Dynamic_Filter_Stats", "Produce a filter-responsive executive summary over 250 rep records.",
     "Populate Quota Attainment (I11:I260) and KPI block (C4:C8) so all KPIs reflect only visible rows under active filters. "
     "Lock header visibility during scroll, enable filtering, sort Region (A-Z) then Revenue (High-Low), and configure print layout.", "8 min"),
]

start_r = 9
for c_idx, h in enumerate(tasks_summary[0], start=1):
    cell = ws_inst.cell(start_r, c_idx, h)
    cell.font = f_hdr
    cell.fill = fill_slate
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = b_grid
ws_inst.row_dimensions[start_r].height = 24

for r_off, row_vals in enumerate(tasks_summary[1:], start=1):
    r = start_r + r_off
    ws_inst.row_dimensions[r].height = 52
    for c_idx, val in enumerate(row_vals, start=1):
        cell = ws_inst.cell(r, c_idx, val)
        cell.font = f_bold if c_idx == 1 else f_body
        cell.border = b_grid
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="left")

ws_inst.column_dimensions["A"].width = 24
ws_inst.column_dimensions["B"].width = 38
ws_inst.column_dimensions["C"].width = 68
ws_inst.column_dimensions["D"].width = 18
ws_inst.column_dimensions["E"].width = 14
ws_inst.column_dimensions["F"].width = 14


# ==========================================
# SHEET 2: 01_Data_Hygiene (200 unique + 8 duplicates + traps)
# ==========================================
ws1 = wb.create_sheet("01_Data_Hygiene")

ws1["B2"] = "RAW ERP SALES EXPORT — H1 2026"
ws1["B2"].font = f_title
ws1["B2"].fill = fill_navy
ws1.merge_cells("B2:J2")
ws1.row_dimensions[2].height = 28

ws1["B3"] = "System dump requires full sanitization prior to executive reporting."
ws1["B3"].font = f_note
ws1.merge_cells("B3:J3")

headers_1 = [
    ("B", "Order_ID"),
    ("C", "Order_Date"),
    ("D", "Customer_Name"),
    ("E", ""),  # blank spacer column
    ("F", "Region"),
    ("G", "Category"),
    ("H", "Units"),
    ("I", "Unit_Price"),
    ("J", "Discount_Pct"),
]
for col_l, title in headers_1:
    if title:
        c = ws1[f"{col_l}5"]
        c.value = title
        c.font = f_hdr
        c.fill = fill_slate
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = b_grid

customers = [
    "  acme corp ", "Apex Logistics", "BRIGHT STAR LTD", "cobalt retail",
    "Delta Supply Co.", "  evergreen mart", "Falcon Traders ", "Global Tech",
    "horizon foods", "Ironclad MFG", "Jupiter Health", "Kestrel Systems",
    "lumen energy ", "  MERIDIAN RETAIL", "Nexus Freight", "orion wholesale"
]
regions = ["North", "north ", "NORTH", "South", " south", "East", "EAST", "West", " west "]
categories = ["Hardware", "software", " Services ", "ACCESSORIES"]

raw_records = []
base_dt = date(2026, 1, 2)
for i in range(1, 201):
    oid = f"ORD-{1000 + i}"
    dt = base_dt + timedelta(days=random.randint(0, 179))
    mod = i % 4
    if mod == 0:
        dt_val = dt
    elif mod == 1:
        dt_val = dt.strftime("%Y-%m-%d")
    elif mod == 2:
        dt_val = dt.strftime("%b %d, %Y")
    else:
        dt_val = dt.strftime("%d/%m/%Y")

    cust = random.choice(customers)
    reg = random.choice(regions)
    cat = random.choice(categories)

    units_num = random.randint(2, 60)
    units_val = f" {units_num} " if i % 5 == 0 else units_num

    price_num = round(random.uniform(25.0, 520.0), 2)
    if i % 3 == 0:
        price_val = f"${price_num:,.2f}"
    elif i % 6 == 1:
        price_val = f" {price_num:.2f}"
    else:
        price_val = price_num

    disc_num = random.choice([0.0, 0.05, 0.10, 0.15, 0.20])
    disc_val = f"{int(disc_num * 100)}%" if i % 4 == 2 else disc_num

    raw_records.append((oid, dt_val, cust, reg, cat, units_val, price_val, disc_val))

# Inject 8 exact duplicate rows
dup_indices = [4, 17, 33, 51, 88, 112, 149, 177]
for idx in dup_indices:
    raw_records.append(raw_records[idx])

random.shuffle(raw_records)

curr_row = 6
for idx, rec in enumerate(raw_records):
    if idx in (18, 44, 79, 121, 165, 192):
        curr_row += 1
    oid, dt_val, cust, reg, cat, units_val, price_val, disc_val = rec
    ws1[f"B{curr_row}"] = oid
    c_dt = ws1[f"C{curr_row}"]
    c_dt.value = dt_val
    if isinstance(dt_val, date):
        c_dt.number_format = "yyyy-mm-dd"
    ws1[f"D{curr_row}"] = cust
    ws1[f"F{curr_row}"] = reg
    ws1[f"G{curr_row}"] = cat
    ws1[f"H{curr_row}"] = units_val
    ws1[f"I{curr_row}"] = price_val
    ws1[f"J{curr_row}"] = disc_val

    if idx in (60, 140):
        curr_row += 1
        batch_num = 1 if idx == 60 else 2
        ws1.merge_cells(f"B{curr_row}:J{curr_row}")
        ws1[f"B{curr_row}"] = f"--- SYSTEM BATCH {batch_num} CUTOFF ---"
        ws1[f"B{curr_row}"].font = f_subhdr
        ws1[f"B{curr_row}"].fill = fill_light
        ws1[f"B{curr_row}"].alignment = Alignment(horizontal="center")

    curr_row += 1

ws1["L5"] = "TASK 1 — BUSINESS REQUIREMENTS"
ws1["L5"].font = f_hdr
ws1["L5"].fill = fill_navy
ws1.merge_cells("L5:N5")

t1_steps = [
    "1. Create a new sheet named: 01_Cleaned_Data",
    "2. Produce a clean table in A1:I201 (200 unique orders + 1 header row):",
    "   Order_ID | Order_Date | Customer_Name | Region | Category | Units | Unit_Price | Discount_Pct | Net_Revenue",
    "3. Eliminate all structural interruptions (spacer columns, blank rows, batch dividers).",
    "4. Eliminate duplicate Order_ID entries (retain 200 unique orders).",
    "5. Standardize Customer_Name, Region, and Category (no extra spaces, consistent Title Case).",
    "6. Ensure Order_Date values are true calendar dates formatted as yyyy-mm-dd.",
    "7. Ensure Units, Unit_Price ($#,##0.00), and Discount_Pct (0.0%) are stored as numeric values.",
    "8. Calculate Net_Revenue (Units * Unit_Price after applying Discount_Pct) in Column I.",
    "9. Sort chronologically (oldest first); break date ties by highest Net_Revenue.",
    "10. On 01_Cleaned_Data, place metric labels in K2:K6 and dynamic results in L2:L6:",
    "    L2: Total Order Count | L3: Total Units Sold | L4: Total Net Revenue",
    "    L5: Average Order Net Revenue | L6: Highest Single-Order Net Revenue",
]
for i, line in enumerate(t1_steps, start=6):
    ws1[f"L{i}"] = line
    ws1[f"L{i}"].font = f_body
    ws1.merge_cells(start_row=i, start_column=12, end_row=i, end_column=14)

for col, w in [("A", 3), ("B", 13), ("C", 15), ("D", 20), ("E", 4), ("F", 12), ("G", 14), ("H", 10), ("I", 13), ("J", 13), ("K", 3), ("L", 28), ("M", 28), ("N", 20)]:
    ws1.column_dimensions[col].width = w


# ==========================================
# SHEET 3: 02_Referencing_Matrix (Zero Hints)
# ==========================================
ws2 = wb.create_sheet("02_Referencing_Matrix")

ws2["A1"] = "TASK 2 — SCALABLE CALCULATION MATRICES"
ws2["A1"].font = f_title
ws2["A1"].fill = fill_navy
ws2.merge_cells("A1:K1")
ws2.row_dimensions[1].height = 28

ws2["A2"] = "REQUIREMENT: Write a single master formula in the green top-left cell of each block/column and copy across the entire target range."
ws2["A2"].font = f_bold

# --- PART A ---
ws2["A4"] = "PART A: FINAL CUSTOMER PRICE SCHEDULE (AFTER DISCOUNT & SALES TAX)"
ws2["A4"].font = f_sec

ws2["A5"] = "Global Sales Tax Rate:"
ws2["A5"].font = f_bold
ws2["B5"] = 0.0825
ws2["B5"].font = f_input
ws2["B5"].fill = fill_input
ws2["B5"].border = b_input
ws2["B5"].number_format = "0.00%"

ws2["D5"] = "Output: Final tax-inclusive price for each Product Tier at each Discount Tier."
ws2["D5"].font = f_note

ws2["A7"] = "Product Tier"
ws2["B7"] = "Base Price"
ws2["A7"].font = f_hdr; ws2["A7"].fill = fill_slate; ws2["A7"].border = b_grid
ws2["B7"].font = f_hdr; ws2["B7"].fill = fill_slate; ws2["B7"].border = b_grid

discounts = [0.00, 0.05, 0.10, 0.15, 0.20, 0.25, 0.30, 0.35]
for j, d in enumerate(discounts):
    c = ws2.cell(7, 3 + j, d)
    c.font = f_hdr; c.fill = fill_slate; c.number_format = "0%"; c.alignment = Alignment(horizontal="center"); c.border = b_grid

products = [
    ("Starter", 49.0), ("Basic", 99.0), ("Standard", 149.0), ("Plus", 249.0),
    ("Pro", 399.0), ("Team", 599.0), ("Business", 899.0), ("Growth", 1299.0),
    ("Scale", 1899.0), ("Enterprise S", 2999.0), ("Enterprise M", 4999.0), ("Enterprise L", 7999.0)
]
for i, (pname, pprice) in enumerate(products):
    r = 8 + i
    c1 = ws2.cell(r, 1, pname); c1.font = f_bold; c1.border = b_grid
    c2 = ws2.cell(r, 2, pprice); c2.font = f_input; c2.number_format = "$#,##0.00"; c2.border = b_grid
    for j in range(len(discounts)):
        cell = ws2.cell(r, 3 + j)
        cell.border = b_grid
        cell.number_format = "$#,##0.00"
        if i == 0 and j == 0:
            cell.fill = fill_answer

# --- PART B ---
ws2["A22"] = "PART B: COMPOUND PORTFOLIO PROJECTION (ANNUAL COMPOUNDING)"
ws2["A22"].font = f_sec

ws2["A23"] = "Initial Principal:"
ws2["A23"].font = f_bold
ws2["B23"] = 25000
ws2["B23"].font = f_input
ws2["B23"].fill = fill_input
ws2["B23"].border = b_input
ws2["B23"].number_format = "$#,##0"

ws2["D23"] = "Output: Ending portfolio value at each Year & Annual Rate. Col I: % gain of the 18% scenario over the 4% scenario."
ws2["D23"].font = f_note

ws2["A25"] = "Year"
ws2["A25"].font = f_hdr; ws2["A25"].fill = fill_slate; ws2["A25"].border = b_grid; ws2["A25"].alignment = Alignment(horizontal="center")

rates = [0.04, 0.06, 0.08, 0.10, 0.12, 0.15, 0.18]
for j, rt in enumerate(rates):
    c = ws2.cell(25, 2 + j, rt)
    c.font = f_hdr; c.fill = fill_slate; c.number_format = "0.0%"; c.alignment = Alignment(horizontal="center"); c.border = b_grid

ws2.cell(25, 9, "18% Gain vs 4% Base").font = f_hdr
ws2.cell(25, 9).fill = fill_slate
ws2.cell(25, 9).border = b_grid
ws2.cell(25, 9).alignment = Alignment(horizontal="center")

for y in range(1, 11):
    r = 25 + y
    cy = ws2.cell(r, 1, y); cy.font = f_bold; cy.alignment = Alignment(horizontal="center"); cy.border = b_grid
    for j in range(len(rates)):
        cell = ws2.cell(r, 2 + j)
        cell.border = b_grid
        cell.number_format = "$#,##0.00"
        if y == 1 and j == 0:
            cell.fill = fill_answer
    ci = ws2.cell(r, 9)
    ci.border = b_grid
    ci.number_format = "0.0%"
    if y == 1:
        ci.fill = fill_answer

# --- PART C ---
ws2["A38"] = "PART C: RUNNING CUMULATIVE REVENUE & PERIOD SHARE (20 MONTHS)"
ws2["A38"].font = f_sec
ws2["A39"] = "Populate C42:C61 (Cumulative Revenue to Date), D42:D61 (Share of 20-Month Total), and E43:E61 (Month-over-Month % Change)."
ws2["A39"].font = f_note

c_headers = ["Month", "Monthly Revenue", "Cumulative Revenue", "% of Grand Total", "MoM Change %"]
for j, h in enumerate(c_headers, start=1):
    c = ws2.cell(41, j, h)
    c.font = f_hdr; c.fill = fill_slate; c.border = b_grid; c.alignment = Alignment(horizontal="center", wrap_text=True)
ws2.row_dimensions[41].height = 28

start_m = date(2025, 1, 1)
for m in range(20):
    r = 42 + m
    m_dt = date(start_m.year + (start_m.month - 1 + m) // 12, ((start_m.month - 1 + m) % 12) + 1, 1)
    cm = ws2.cell(r, 1, m_dt); cm.number_format = "yyyy-mm"; cm.border = b_grid; cm.alignment = Alignment(horizontal="center")
    rev = round(42000 + m * 1450 + random.randint(-4500, 6200), 2)
    cr = ws2.cell(r, 2, rev); cr.number_format = "$#,##0.00"; cr.border = b_grid

    c_cum = ws2.cell(r, 3); c_cum.border = b_grid; c_cum.number_format = "$#,##0.00"
    c_pct = ws2.cell(r, 4); c_pct.border = b_grid; c_pct.number_format = "0.00%"
    c_mom = ws2.cell(r, 5); c_mom.border = b_grid; c_mom.number_format = "+0.0%;-0.0%;0.0%"
    if m == 0:
        c_cum.fill = fill_answer
        c_pct.fill = fill_answer
    if m == 1:
        c_mom.fill = fill_answer

ws2.cell(62, 1, "TOTAL").font = f_bold
ws2.cell(62, 1).border = b_grid
ws2.cell(62, 2, "=SUM(B42:B61)").font = f_bold
ws2.cell(62, 2).number_format = "$#,##0.00"
ws2.cell(62, 2).border = b_grid

for col_idx in range(1, 11):
    ws2.column_dimensions[get_column_letter(col_idx)].width = 16
ws2.column_dimensions["A"].width = 18
ws2.column_dimensions["I"].width = 20


# ==========================================
# SHEET 4: 03_Dynamic_Filter_Stats (250 rows, Zero Hints)
# ==========================================
ws3 = wb.create_sheet("03_Dynamic_Filter_Stats")

ws3["A1"] = "TASK 3 — FILTER-RESPONSIVE EXECUTIVE REPORTING (250 RECORDS)"
ws3["A1"].font = f_title
ws3["A1"].fill = fill_navy
ws3.merge_cells("A1:I1")
ws3.row_dimensions[1].height = 28

ws3["B3"] = "EXECUTIVE KPI SUMMARY (VISIBLE RECORDS ONLY)"
ws3["B3"].font = f_hdr
ws3["B3"].fill = fill_slate
ws3.merge_cells("B3:C3")

kpis = [
    ("Visible Record Count", "Total count of rows remaining visible when dataset is filtered (Rows 11:260)."),
    ("Total Visible Revenue", "Sum of Revenue for currently visible rows only."),
    ("Average Visible Revenue", "Average Revenue across currently visible rows only."),
    ("Max Visible Revenue", "Highest single Revenue among currently visible rows only."),
    ("Min Visible Revenue", "Lowest single Revenue among currently visible rows only."),
]
for idx, (label, req) in enumerate(kpis, start=4):
    c_l = ws3.cell(idx, 2, label); c_l.font = f_bold; c_l.border = b_grid
    c_v = ws3.cell(idx, 3); c_v.fill = fill_answer; c_v.border = b_grid
    if idx == 4:
        c_v.number_format = "#,##0"
    else:
        c_v.number_format = "$#,##0.00"
    c_h = ws3.cell(idx, 4, req); c_h.font = f_note
    ws3.merge_cells(start_row=idx, start_column=4, end_row=idx, end_column=8)

ws3["B9"] = "DELIVERABLES: 1) Populate C4:C8 (must update under filters)  2) Calculate Quota_Attainment (I11:I260)  3) Lock top 10 rows while scrolling  4) Enable column filtering on Row 10  5) Sort Region (A-Z), then Revenue (High-Low)  6) Print Setup: Landscape, 1 page wide, repeat Row 10."
ws3["B9"].font = f_bold
ws3["B9"].fill = fill_warn
ws3.merge_cells("B9:I9")
ws3.row_dimensions[9].height = 28
ws3["B9"].alignment = Alignment(wrap_text=True, vertical="center")

headers_3 = ["Rep_ID", "Rep_Name", "Region", "Department", "Hire_Date", "Deals_Closed", "Revenue", "Quota", "Quota_Attainment"]
for j, h in enumerate(headers_3, start=1):
    c = ws3.cell(10, j, h)
    c.font = f_hdr; c.fill = fill_navy; c.border = b_grid; c.alignment = Alignment(horizontal="center", vertical="center")
ws3.row_dimensions[10].height = 24

first_names = ["Aarav", "Maya", "Liam", "Sophia", "Noah", "Elena", "Ethan", "Priya", "Lucas", "Zara", "Mason", "Chloe"]
last_names = ["Patel", "Chen", "Miller", "Garcia", "Kim", "Brooks", "Nair", "Silva", "Reed", "Khan", "Diaz", "Cole"]
regs_3 = ["North", "South", "East", "West"]
depts = ["Enterprise", "Mid-Market", "SMB", "Channel"]

for i in range(1, 251):
    r = 10 + i
    rep_id = f"REP-{200 + i}"
    name = f"{random.choice(first_names)} {random.choice(last_names)}"
    reg = random.choice(regs_3)
    dept = random.choice(depts)
    hdate = date(2020, 1, 1) + timedelta(days=random.randint(0, 2100))
    deals = random.randint(4, 55)
    rev = round(random.uniform(18000, 195000), 2)
    quota = round(random.choice([60000, 80000, 100000, 125000, 150000]), 2)

    vals = [rep_id, name, reg, dept, hdate, deals, rev, quota]
    for j, v in enumerate(vals, start=1):
        cell = ws3.cell(r, j, v)
        cell.border = b_grid
        cell.font = f_body
        if j == 5:
            cell.number_format = "yyyy-mm-dd"
        elif j in (7, 8):
            cell.number_format = "$#,##0.00"
        elif j == 6:
            cell.number_format = "#,##0"
    c_att = ws3.cell(r, 9)
    c_att.border = b_grid
    c_att.number_format = "0.0%"
    if i == 1:
        c_att.fill = fill_answer

for col_idx, w in enumerate([11, 20, 12, 15, 13, 14, 15, 14, 17], start=1):
    ws3.column_dimensions[get_column_letter(col_idx)].width = w

wb.save(OUT_FILE)
print(f"Successfully generated: {OUT_FILE}")
