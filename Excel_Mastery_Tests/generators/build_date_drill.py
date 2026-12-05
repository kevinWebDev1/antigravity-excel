import os
import random
from datetime import date, datetime, timedelta
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

random.seed(101)

OUT_DIR = r"d:\Projects\Antigravity Excel\Excel_Mastery_Tests\Date_Mastery_Drill"
os.makedirs(OUT_DIR, exist_ok=True)
OUT_FILE = os.path.join(OUT_DIR, "Date_Mastery_Test.xlsx")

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

ws0["A1"] = "EXCEL DATE MASTERY DRILL — DIAGNOSE, CLEAN, EXTRACT & CALCULATE"
ws0["A1"].font = f_title
ws0["A1"].fill = fill_navy
ws0["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws0.merge_cells("A1:E1")
ws0.row_dimensions[1].height = 30

info = [
    ("Practice Time Target:", "35 Minutes"),
    ("Interview Benchmark:", "15 Minutes total"),
    ("Rules:", "Zero hardcoded answers in green columns. Use formulas or clean cell conversions as specified per tab."),
    ("Submission:", "Complete Tab 1 first and reply to get graded before moving to Tabs 2 and 3."),
]
for idx, (k, v) in enumerate(info, start=3):
    ws0.cell(idx, 1, k).font = f_bold
    ws0.cell(idx, 2, v).font = f_body
    ws0.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=5)

rows_inst = [
    ("Tab", "Scenario Covered", "Required Output"),
    ("01_Diagnose_And_Convert", "All 7 real-world date storage formats (serials, text, DMY slashes, YYYYMMDD, spaces, timestamps).",
     "Col C: TRUE if raw cell is already a numeric date, else FALSE. Col D: Clean true date formatted yyyy-mm-dd (with zero time remainder)."),
    ("02_Build_And_Extract", "Splitting dates into components & rebuilding dates from separate ERP Year/Month/Day columns.",
     "Extract Year, Month #, Month Name, Weekday Name, Quarter (Q1-Q4) in Part A; rebuild true dates in Part B."),
    ("03_Date_Math_160Rows", "160-row Accounts Payable / Operations ledger with Due Terms, Payment Dates, and Holidays.",
     "Calculate Due Date, Month-End Date, Working Days to Pay (excl. weekends & holidays), Days Overdue (min 0), and Period Label."),
]
for j, h in enumerate(rows_inst[0], start=1):
    c = ws0.cell(9, j, h)
    c.font = f_hdr; c.fill = fill_slate; c.border = b_grid; c.alignment = Alignment(horizontal="center")
ws0.row_dimensions[9].height = 24

for i, row in enumerate(rows_inst[1:], start=10):
    ws0.row_dimensions[i].height = 42
    for j, val in enumerate(row, start=1):
        c = ws0.cell(i, j, val)
        c.font = f_bold if j == 1 else f_body
        c.border = b_grid
        c.alignment = Alignment(wrap_text=True, vertical="center")

ws0.column_dimensions["A"].width = 26
ws0.column_dimensions["B"].width = 42
ws0.column_dimensions["C"].width = 64
ws0.column_dimensions["D"].width = 14
ws0.column_dimensions["E"].width = 14


# ==========================================
# SHEET 2: 01_Diagnose_And_Convert
# ==========================================
ws1 = wb.create_sheet("01_Diagnose_And_Convert")

ws1["A1"] = "DRILL 1: EVERY EXCEL DATE FORMAT — DIAGNOSE & CONVERT TO TRUE YYYY-MM-DD"
ws1["A1"].font = f_title
ws1["A1"].fill = fill_navy
ws1.merge_cells("A1:F1")
ws1.row_dimensions[1].height = 28

ws1["A2"] = "Source Rule: All slash dates (xx/xx/xxxx) come from a UK/India ERP in DD/MM/YYYY order. Timestamps must lose their time component."
ws1["A2"].font = f_bold
ws1["A2"].fill = fill_warn
ws1.merge_cells("A2:F2")

headers1 = ["Case_ID", "Raw_Input", "Is_Already_Numeric_Date", "Clean_True_Date", "Source_Format_Description", "Target_Expected_Display"]
for j, h in enumerate(headers1, start=1):
    c = ws1.cell(4, j, h)
    c.font = f_hdr; c.fill = fill_slate; c.border = b_grid; c.alignment = Alignment(horizontal="center", wrap_text=True)
ws1.row_dimensions[4].height = 26

cases = [
    ("DT-01", date(2026, 4, 21), "yyyy-mm-dd", "Real date formatted yyyy-mm-dd", "2026-04-21"),
    ("DT-02", date(2026, 1, 11), "d-mmm-yy", "Real date formatted d-mmm-yy (Jan 11)", "2026-01-11"),
    ("DT-03", date(2026, 5, 12), "m/d/yyyy", "Real date formatted m/d/yyyy (May 12)", "2026-05-12"),
    ("DT-04", 46033, "General", "Raw Excel serial number (46033 = Jan 11, 2026)", "2026-01-11"),
    ("DT-05", "2026-01-29", "@", "ISO YYYY-MM-DD stored as text", "2026-01-29"),
    ("DT-06", "Mar 28, 2026", "@", "Month-name text (Mon DD, YYYY)", "2026-03-28"),
    ("DT-07", "15-Apr-2026", "@", "Dash month-name text (DD-Mon-YYYY)", "2026-04-15"),
    ("DT-08", "29/03/2026", "@", "DD/MM/YYYY text where day > 12 (Mar 29)", "2026-03-29"),
    ("DT-09", "05/01/2026", "@", "DD/MM/YYYY text where day <= 12 (Jan 5, NOT May 1)", "2026-01-05"),
    ("DT-10", "11/06/2026", "@", "DD/MM/YYYY text where day <= 12 (Jun 11, NOT Nov 6)", "2026-06-11"),
    ("DT-11", "03/02/2026", "@", "DD/MM/YYYY text where day <= 12 (Feb 3, NOT Mar 2)", "2026-02-03"),
    ("DT-12", "  2026-06-14 ", "@", "ISO text with leading & trailing spaces", "2026-06-14"),
    ("DT-13", "  Jan 08, 2026  ", "@", "Month-name text with extra spaces", "2026-01-08"),
    ("DT-14", "20260421", "@", "8-digit compact YYYYMMDD text", "2026-04-21"),
    ("DT-15", 20261105, "0", "8-digit compact YYYYMMDD stored as an integer", "2026-11-05"),
    ("DT-16", datetime(2026, 5, 12, 14, 35, 0), "yyyy-mm-dd hh:mm", "Real datetime timestamp (must strip 14:35 time!)", "2026-05-12"),
    ("DT-17", datetime(2026, 1, 20, 23, 45, 0), "yyyy-mm-dd hh:mm", "Late-night timestamp (must remain Jan 20, NOT round up!)", "2026-01-20"),
    ("DT-18", "2026-03-09 09:15:00", "@", "Timestamp stored as text (must strip time & convert)", "2026-03-09"),
    ("DT-19", "7/4/2026", "@", "Single-digit DD/MM/YYYY text (Apr 7, NOT Jul 4)", "2026-04-07"),
    ("DT-20", "19/8/2026", "@", "Mixed-digit DD/M/YYYY text (Aug 19)", "2026-08-19"),
]

for idx, (cid, raw_v, num_fmt, desc, target_s) in enumerate(cases, start=5):
    c1 = ws1.cell(idx, 1, cid); c1.font = f_bold; c1.border = b_grid; c1.alignment = Alignment(horizontal="center")
    c2 = ws1.cell(idx, 2, raw_v); c2.font = f_body; c2.border = b_grid; c2.number_format = num_fmt
    c3 = ws1.cell(idx, 3); c3.fill = fill_answer; c3.border = b_grid; c3.alignment = Alignment(horizontal="center")
    c4 = ws1.cell(idx, 4); c4.fill = fill_answer; c4.border = b_grid; c4.number_format = "yyyy-mm-dd"
    c5 = ws1.cell(idx, 5, desc); c5.font = f_note; c5.border = b_grid
    c6 = ws1.cell(idx, 6, target_s); c6.font = f_body; c6.border = b_grid; c6.alignment = Alignment(horizontal="center")

for col, w in [("A", 11), ("B", 22), ("C", 24), ("D", 20), ("E", 52), ("F", 24)]:
    ws1.column_dimensions[col].width = w


# ==========================================
# SHEET 3: 02_Build_And_Extract
# ==========================================
ws2 = wb.create_sheet("02_Build_And_Extract")

ws2["A1"] = "DRILL 2: EXTRACT DATE PARTS & REBUILD FROM SPLIT COLUMNS"
ws2["A1"].font = f_title; ws2["A1"].fill = fill_navy
ws2.merge_cells("A1:G1"); ws2.row_dimensions[1].height = 28

ws2["A3"] = "PART A: EXTRACT COMPONENTS FROM TRUE DATES (COLS B:G)"
ws2["A3"].font = f_sec

h2a = ["Order_Date", "Year", "Month_Num", "Month_Short_Name", "Weekday_Name", "Day_Num", "Quarter (Q1-Q4)"]
for j, h in enumerate(h2a, start=1):
    c = ws2.cell(4, j, h)
    c.font = f_hdr; c.fill = fill_slate; c.border = b_grid; c.alignment = Alignment(horizontal="center")

sample_dates = [
    date(2026, 1, 5), date(2026, 2, 14), date(2026, 3, 31), date(2026, 4, 1),
    date(2026, 5, 19), date(2026, 6, 30), date(2026, 7, 4), date(2026, 8, 23),
    date(2026, 9, 15), date(2026, 10, 31), date(2026, 11, 11), date(2026, 12, 25),
    date(2025, 1, 1), date(2025, 4, 18), date(2025, 7, 29), date(2025, 10, 9),
]
for idx, dt in enumerate(sample_dates, start=5):
    c1 = ws2.cell(idx, 1, dt); c1.number_format = "yyyy-mm-dd"; c1.border = b_grid; c1.font = f_body
    for j in range(2, 8):
        c = ws2.cell(idx, j); c.border = b_grid
        if idx == 5:
            c.fill = fill_answer

ws2["A23"] = "PART B: REBUILD TRUE DATES FROM SPLIT ERP COLUMNS (COL E = TRUE DATE YYYY-MM-DD, COL F = MONTH-END DATE)"
ws2["A23"].font = f_sec

h2b = ["Record_ID", "Year_Num", "Month_Text_or_Num", "Day_Num", "Rebuilt_Date", "Month_End_Date"]
for j, h in enumerate(h2b, start=1):
    c = ws2.cell(24, j, h)
    c.font = f_hdr; c.fill = fill_slate; c.border = b_grid; c.alignment = Alignment(horizontal="center")

split_rows = [
    ("ERP-01", 2026, 1, 15), ("ERP-02", 2026, 2, 28), ("ERP-03", 2024, 2, 29),
    ("ERP-04", 2026, 4, 7), ("ERP-05", 2026, 6, 30), ("ERP-06", 2026, 9, 12),
    ("ERP-07", 2026, 11, 5), ("ERP-08", 2026, 12, 31), ("ERP-09", 2025, 3, 19),
    ("ERP-10", 2025, 8, 22),
]
for idx, (rid, y, m, d) in enumerate(split_rows, start=25):
    for j, val in enumerate([rid, y, m, d], start=1):
        c = ws2.cell(idx, j, val); c.border = b_grid; c.font = f_body
        if j in (1, 2, 3, 4):
            c.alignment = Alignment(horizontal="center")
    for j in (5, 6):
        c = ws2.cell(idx, j); c.border = b_grid; c.number_format = "yyyy-mm-dd"
        if idx == 25:
            c.fill = fill_answer

for col_idx in range(1, 8):
    ws2.column_dimensions[get_column_letter(col_idx)].width = 19


# ==========================================
# SHEET 4: 03_Date_Math_160Rows
# ==========================================
ws3 = wb.create_sheet("03_Date_Math_160Rows")

ws3["A1"] = "DRILL 3: ACCOUNTS PAYABLE DATE MATH (160 INVOICES)"
ws3["A1"].font = f_title; ws3["A1"].fill = fill_navy
ws3.merge_cells("A1:M1"); ws3.row_dimensions[1].height = 28

ws3["A2"] = "Rules: Working days exclude Sat/Sun AND the Public Holidays listed in L5:L10. Overdue days must show 0 if paid on or before Due Date. Period_Label format: YYYY-MM (e.g., 2026-03)."
ws3["A2"].font = f_bold; ws3["A2"].fill = fill_warn
ws3.merge_cells("A2:M2")

# Holiday table L4:M10
ws3["L4"] = "Holiday_Date"; ws3["M4"] = "Holiday_Name"
ws3["L4"].font = f_hdr; ws3["L4"].fill = fill_navy; ws3["L4"].border = b_grid
ws3["M4"].font = f_hdr; ws3["M4"].fill = fill_navy; ws3["M4"].border = b_grid

holidays = [
    (date(2026, 1, 1), "New Year Day"),
    (date(2026, 1, 26), "Republic Day"),
    (date(2026, 3, 20), "Spring Holiday"),
    (date(2026, 5, 1), "Labor Day"),
    (date(2026, 5, 25), "Memorial Holiday"),
    (date(2026, 7, 4), "Midyear Holiday"),
]
for idx, (hdt, hname) in enumerate(holidays, start=5):
    c1 = ws3.cell(idx, 12, hdt); c1.number_format = "yyyy-mm-dd"; c1.border = b_grid; c1.fill = fill_input
    c2 = ws3.cell(idx, 13, hname); c2.border = b_grid; c2.font = f_note

headers3 = [
    "Invoice_ID", "Issue_Date", "Credit_Terms_Days", "Payment_Date", "Vendor_Tier",
    "Due_Date", "Issue_Month_End", "Working_Days_To_Pay", "Days_Overdue", "Period_Label"
]
for j, h in enumerate(headers3, start=1):
    c = ws3.cell(4, j, h)
    c.font = f_hdr; c.fill = fill_slate; c.border = b_grid; c.alignment = Alignment(horizontal="center", wrap_text=True)
ws3.row_dimensions[4].height = 28

tiers = ["Strategic", "Preferred", "Standard"]
base_d = date(2026, 1, 2)
for i in range(1, 161):
    r = 4 + i
    inv = f"INV-{3000 + i}"
    iss = base_d + timedelta(days=random.randint(0, 175))
    terms = random.choice([15, 30, 45, 60])
    pay_lag = terms + random.randint(-10, 22)
    pay = iss + timedelta(days=max(1, pay_lag))
    tier = random.choice(tiers)

    vals = [inv, iss, terms, pay, tier]
    for j, v in enumerate(vals, start=1):
        c = ws3.cell(r, j, v)
        c.border = b_grid; c.font = f_body
        if j in (2, 4):
            c.number_format = "yyyy-mm-dd"
        elif j == 3:
            c.alignment = Alignment(horizontal="center")

    for j in range(6, 11):
        c = ws3.cell(r, j); c.border = b_grid
        if j in (6, 7): c.number_format = "yyyy-mm-dd"
        elif j in (8, 9): c.number_format = "#,##0"
        if i == 1:
            c.fill = fill_answer

for col_idx, w in enumerate([12, 13, 17, 14, 13, 13, 16, 20, 14, 14, 3, 14, 18], start=1):
    ws3.column_dimensions[get_column_letter(col_idx)].width = w

wb.save(OUT_FILE)
print(f"Generated: {OUT_FILE}")
