import glob
import os
import shutil
import time
from datetime import datetime, timedelta
import pandas as pd
import pythoncom
import win32com.client as win32

DOWNLOADS_DIR = r"C:\DMS_Automation\DMS_Downloads_Today"
MASTER_DIR = r"C:\DMS_Automation\Master_Files"
OUTPUT_DIR = r"C:\DMS_Automation\Ready_To_Send"

TEMPLATE_FILE = os.path.join(MASTER_DIR, "2 SHAHABAD ETC DETAIL.xls")
OUT_FILE = os.path.join(OUTPUT_DIR, "2 SHAHABAD ETC DETAIL.xls")

TARGET_LOC = "SHAHJAHANPUR ROAD-SAL"

def write_df_to_com_sheet(ws, df, start_row=3):
    last_row = ws.UsedRange.Rows.Count + ws.UsedRange.Row - 1
    last_col = max(ws.UsedRange.Columns.Count, len(df.columns))
    if last_row >= start_row:
        ws.Range(ws.Cells(start_row, 1), ws.Cells(last_row, last_col)).ClearContents()

    if len(df) == 0:
        return

    data = []
    for row in df.itertuples(index=False, name=None):
        data.append([None if pd.isna(v) else v for v in row])

    end_row = start_row + len(data) - 1
    end_col = len(df.columns)
    ws.Range(ws.Cells(start_row, 1), ws.Cells(end_row, end_col)).Value = data

def run():
    files = glob.glob(os.path.join(DOWNLOADS_DIR, "*.csv"))
    open_enq_df = None
    not_followed_df = None

    for f in files:
        df = pd.read_csv(f, low_memory=False)
        df.columns = [c.strip() for c in df.columns]

        if "DELAY DAYS" in df.columns:
            not_followed_df = df
            print(f"[90-DAY NOT FOLLOWED UP] {os.path.basename(f)} -> {len(df)} rows")
        elif "Dealer Location" in df.columns and "Enquiry No." in df.columns:
            locs = df["Dealer Location"].dropna().str.strip().str.upper().unique().tolist()
            if TARGET_LOC in locs:
                if open_enq_df is None or len(df) > len(open_enq_df):
                    open_enq_df = df
                    print(f"[OPEN ENQ] {os.path.basename(f)} -> {len(df)} rows (Loc: {locs})")

    if open_enq_df is None and not_followed_df is None:
        print("No matching CSV files found for Shahabad!")
        return

    today = datetime.now().date()
    yesterday = today - timedelta(days=1)

    shutil.copyfile(TEMPLATE_FILE, OUT_FILE)

    pythoncom.CoInitialize()
    excel = win32.gencache.EnsureDispatch("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False

    wb = None
    try:
        wb = excel.Workbooks.Open(os.path.abspath(OUT_FILE))

        # 1. Update SUMMARY date (cell F2)
        ws_sum = wb.Sheets("SUMMARY")
        ws_sum.Cells(2, 6).Value = datetime.now().strftime("%Y-%m-%d")

        # 2. Update ALL OPEN ENQ (< today) & ENQ ON TODAY (== yesterday)
        if open_enq_df is not None:
            enq_dates = pd.to_datetime(open_enq_df["Enquiry Date"], dayfirst=True, errors="coerce").dt.date

            all_open_df = open_enq_df[enq_dates < today]
            yest_df = open_enq_df[enq_dates == yesterday]

            write_df_to_com_sheet(wb.Sheets("ALL OPEN ENQ"), all_open_df, start_row=3)
            print(f"  -> Wrote {len(all_open_df)} rows to 'ALL OPEN ENQ' (< {today})")

            write_df_to_com_sheet(wb.Sheets("ENQ ON TODAY"), yest_df, start_row=3)
            print(f"  -> Wrote {len(yest_df)} rows to 'ENQ ON TODAY' (== {yesterday})")

        # 3. Update 90-day Not Followed Up (> 0 and == 0)
        if not_followed_df is not None:
            delay_num = pd.to_numeric(not_followed_df["DELAY DAYS"], errors="coerce").fillna(0)
            gt_zero = not_followed_df[delay_num > 0]
            eq_zero = not_followed_df[delay_num == 0]

            write_df_to_com_sheet(wb.Sheets("ENQ NOT FOLLOW UP LAST 50 DAYS"), gt_zero, start_row=3)
            print(f"  -> Wrote {len(gt_zero)} rows to 'ENQ NOT FOLLOW UP LAST 50 DAYS' (> 0)")

            write_df_to_com_sheet(wb.Sheets("ENQ NOT FOLLOWED UP TODAY"), eq_zero, start_row=3)
            print(f"  -> Wrote {len(eq_zero)} rows to 'ENQ NOT FOLLOWED UP TODAY' (== 0)")

        # 4. Refresh each Pivot Table individually, skipping any with <2 rows of source data
        for ws in wb.Sheets:
            for pt in ws.PivotTables():
                try:
                    pt.RefreshTable()
                    print(f"  -> Refreshed PivotTable '{pt.Name}' on '{ws.Name}'")
                except Exception:
                    print(f"  !! Skipped PivotTable '{pt.Name}' on '{ws.Name}' (source has <2 rows)")
        time.sleep(1)

        # 5. Save and close
        wb.Save()
        wb.Close(SaveChanges=True)
        wb = None
        print(f"SAVED: {OUT_FILE}")
    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        excel.Quit()
        pythoncom.CoUninitialize()

if __name__ == "__main__":
    run()