import glob
import os
import win32com.client as win32

MASTER_DIR = r"C:\DMS_Automation\Master_Files"

excel = win32.Dispatch("Excel.Application")
excel.Visible = False
excel.DisplayAlerts = False

try:
    for f in glob.glob(os.path.join(MASTER_DIR, "*ETC*")):
        name = os.path.basename(f)
        if name.startswith("~$"):
            continue
        print("=" * 60)
        print("FILE:", name)
        wb = excel.Workbooks.Open(os.path.abspath(f), ReadOnly=True)
        print("SHEETS:", [ws.Name for ws in wb.Sheets])
        for ws in wb.Sheets:
            row1 = [ws.Cells(1, c).Value for c in range(1, 7)]
            row2 = [ws.Cells(2, c).Value for c in range(1, 7)]
            pv_count = ws.PivotTables().Count
            print(f"  -> '{ws.Name}' | Pivots: {pv_count} | Row1: {row1} | Row2: {row2}")
        wb.Close(False)
finally:
    excel.Quit()