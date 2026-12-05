import os
import random
from datetime import date, timedelta
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

random.seed(404)

OUT_DIR = r"d:\Projects\Antigravity Excel\Excel_Mastery_Tests\Day_04_PivotTables_And_Dashboards"
os.makedirs(OUT_DIR, exist_ok=True)
OUT_FILE = os.path.join(OUT_DIR, "Day_04_Test.xlsx")

wb = openpyxl.Workbook()

FONT = "Calibri"
f_title = Font(name=FONT, size=14, bold=True, color="FFFFFF")
f_sec = Font(name=FONT, size=11, bold=True, color="1F4E78")
f_hdr = Font(name=FONT, size=10, bold=True, color="FFFFFF")
f_body = Font(name=FONT, size=10, color="000000")
f_bold = Font(name=FONT, size=10, bold=True, color="000000")

fill_navy = PatternFill("solid", fgColor="1F4E78")
fill_slate = PatternFill("solid", fgColor="2F5597")
fill_warn = PatternFill("solid", fgColor="FCE4D6")

thin = Side(border_style="thin", color="BFBFBF")
b_grid = Border(left=thin, right=thin, top=thin, bottom=thin)

# ==========================================
# SHEET 1: Instructions
# ==========================================
ws0 = wb.active
ws0.title = "Instructions"

ws0["A1"] = "MIS TECHNICAL ASSESSMENT — MODULE 4: PIVOT TABLES, CALCULATED FIELDS, SLICERS & DASHBOARDS"
ws0["A1"].font = f_title; ws0["A1"].fill = fill_navy
ws0["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws0.merge_cells("A1:E1"); ws0.row_dimensions[1].height = 32

meta = [
    ("Practice Allocation:", "60 Minutes"),
    ("Live Interview Benchmark:", "25 Minutes total"),
    ("Source Dataset:", "Sheet 'Raw_Sales_280' (280 transactions across 2025-2026). Format it as an Excel Table named 'tbl_SalesData' first."),
    ("Strict Rules:", "Do NOT modify raw data values or add manual helper columns to 'Raw_Sales_280' for Profit Margin % (use Pivot Calculated Field!)."),
]
for idx, (k, v) in enumerate(meta, start=3):
    ws0.cell(idx, 1, k).font = f_bold
    ws0.cell(idx, 2, v).font = f_body
    ws0.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=5)

tasks = [
    ("Output Sheet", "Business Deliverable", "Exact Interview Requirements", "Time"),
    ("Pivot_01_Regional", "Regional & Category Revenue Matrix + % Share",
     "Build a PivotTable on a new sheet 'Pivot_01_Regional'. Rows: Region, Columns: Category. "
     "Show TWO value columns side-by-side: 1) Sum of Net_Revenue ($#,##0)  2) % of Grand Total (0.0%). "
     "Sort Regions highest to lowest by Net_Revenue. Show Top 3 Products only in a second PivotTable below (cell A14) filtered by Top 3 Net_Revenue.", "8 min"),
    ("Pivot_02_Monthly_YoY", "Time-Series Trend + YoY Growth + Calculated Field",
     "Build a PivotTable on a new sheet 'Pivot_02_Monthly_YoY'. Group Order_Date by Years and Quarters (and/or Months). "
     "Add a Pivot Calculated Field named 'Gross_Margin_%' (= (Net_Revenue - COGS) / Net_Revenue, formatted 0.0%). "
     "Also show 2026 vs 2025 % Difference in Net_Revenue across Quarters.", "9 min"),
    ("Exec_Dashboard", "Interactive Slicer-Driven Executive View",
     "Create sheet 'Exec_Dashboard' with 2 PivotCharts (Clustered Column by Region & Line Trend by Month) connected to your PivotTables. "
     "Add TWO Slicers (Region and Sales_Channel) and connect BOTH Slicers to ALL PivotTables on the workbook. "
     "Turn off gridlines on 'Exec_Dashboard' for clean executive presentation.", "8 min"),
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

ws0.column_dimensions["A"].width = 22
ws0.column_dimensions["B"].width = 34
ws0.column_dimensions["C"].width = 72
ws0.column_dimensions["D"].width = 14
ws0.column_dimensions["E"].width = 14


# ==========================================
# SHEET 2: Raw_Sales_280
# ==========================================
ws1 = wb.create_sheet("Raw_Sales_280")

hdrs = ["Order_ID", "Order_Date", "Region", "Sales_Channel", "Category", "Product", "Units", "Net_Revenue", "COGS"]
for j, h in enumerate(hdrs, start=1):
    c = ws1.cell(1, j, h)
    c.font = f_hdr; c.fill = fill_navy; c.border = b_grid; c.alignment = Alignment(horizontal="center")
ws1.row_dimensions[1].height = 24

regions = ["North", "South", "East", "West"]
channels = ["Direct", "Partner", "Online"]
catalog = [
    ("Laptops", "Ultrabook Pro 14", 680, 1180),
    ("Laptops", "Workstation 16", 980, 1650),
    ("Monitors", "27-inch 4K", 195, 340),
    ("Monitors", "34-inch Ultrawide", 340, 580),
    ("Networking", "Enterprise Firewall", 420, 780),
    ("Networking", "Mesh Wi-Fi Pro", 82, 155),
    ("Accessories", "USB-C Dock", 34, 78),
    ("Accessories", "Mechanical Keyboard", 38, 86),
]

for i in range(1, 281):
    r = 1 + i
    oid = f"ORD-{4000 + i}"
    yr = 2025 if i <= 135 else 2026
    dt = date(yr, 1, 1) + timedelta(days=random.randint(0, 364))
    reg = random.choice(regions)
    ch = random.choice(channels)
    cat, prod, ucost, uprice = random.choice(catalog)
    units = random.randint(1, 25)
    disc = random.choice([0.0, 0.05, 0.10, 0.15])
    rev = round(units * uprice * (1 - disc), 2)
    cogs = round(units * ucost, 2)

    for j, v in enumerate([oid, dt, reg, ch, cat, prod, units, rev, cogs], start=1):
        c = ws1.cell(r, j, v)
        c.border = b_grid; c.font = f_body
        if j == 2: c.number_format = "yyyy-mm-dd"
        elif j == 7: c.number_format = "#,##0"
        elif j in (8, 9): c.number_format = "$#,##0.00"

for col_idx, w in enumerate([12, 13, 10, 14, 13, 20, 8, 14, 13], start=1):
    ws1.column_dimensions[get_column_letter(col_idx)].width = w

wb.save(OUT_FILE)
print(f"Successfully generated: {OUT_FILE}")
