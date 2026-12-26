import os
import win32com.client as win32

ORG_FILE = r"C:\DMS_Automation\Master_Files\SHAHABAD ETC DETAIL.xls"
PY_FILE = r"C:\DMS_Automation\Ready_To_Send\2 SHAHABAD ETC DETAIL.xls"
SHEET_NAME = "ALL OPEN ENQ"

def get_enquiries(excel, filepath):
    wb = excel.Workbooks.Open(os.path.abspath(filepath), ReadOnly=True)
    ws = wb.Sheets(SHEET_NAME)
    last_row = ws.UsedRange.Rows.Count + ws.UsedRange.Row - 1

    # Read Enquiry No. (col B), Enquiry Date (col C), DSE Name (col F)
    enq_map = {}
    for r in range(3, last_row + 1):
        enq_no = ws.Cells(r, 2).Value
        if enq_no is None or str(enq_no).strip() == "":
            continue
        enq_no = str(enq_no).strip()
        enq_date = str(ws.Cells(r, 3).Value)[:10]
        dse = str(ws.Cells(r, 6).Value).strip()
        enq_map[enq_no] = (r, enq_date, dse)

    wb.Close(False)
    return enq_map

excel = win32.DispatchEx("Excel.Application")
excel.Visible = False
excel.DisplayAlerts = False

try:
    if not os.path.exists(ORG_FILE):
        print(f"Missing original file: {ORG_FILE}")
    elif not os.path.exists(PY_FILE):
        print(f"Missing Python file: {PY_FILE}")
    else:
        org = get_enquiries(excel, ORG_FILE)
        py = get_enquiries(excel, PY_FILE)

        print(f"Original '{SHEET_NAME}' unique enquiries : {len(org)}")
        print(f"Python   '{SHEET_NAME}' unique enquiries : {len(py)}")
        print("-" * 60)

        only_in_py = sorted(set(py.keys()) - set(org.keys()))
        only_in_org = sorted(set(org.keys()) - set(py.keys()))

        print(f"EXTRA in Python file ({len(only_in_py)}):")
        for e in only_in_py:
            r, d, dse = py[e]
            print(f"  Row {r:>3} | {e} | {d} | {dse}")

        print(f"\nMISSING in Python file ({len(only_in_org)}):")
        for e in only_in_org:
            r, d, dse = org[e]
            print(f"  Row {r:>3} | {e} | {d} | {dse}")
finally:
    excel.Quit()