import glob
import os
import shutil
from datetime import datetime, timedelta
import pandas as pd
import openpyxl

DOWNLOADS_DIR = r"C:\DMS_Automation\DMS_Downloads_Today"
MASTER_DIR = r"C:\DMS_Automation\Master_Files"
OUTPUT_DIR = r"C:\DMS_Automation\Ready_To_Send"

TEMPLATE_AP = os.path.join(MASTER_DIR, "TEMPLATE_ACTION_PLAN.xlsx")
TEMPLATE_REM = os.path.join(MASTER_DIR, "TEMPLATE_REMARKS.xlsx")

LOCATION_MAP = {
    "NANAKGANJ-SAL": "HARDOI",
    "SHAHJAHANPUR ROAD-SAL": "SHAHABAD",
    "SANDILA-SAL": "SANDILA",
    "MADHOGANJ-SAL": "MADHOGANJ",
    "SAWAIJPUR-T": "SAWAYAJPUR",
    "BILGRAM-T": "BILGRAM",
}

HARDOI_TL_MAP = {
    "AVNISH": "AVNISH",
    "DEVVRAT": "DEVVRAT",
    "GAURAV": "GAURAV",
    "SHASHIKANT": "SHASHIKANT",
}

def clear_and_write_df(ws, df, start_row=3):
    if ws.max_row >= start_row:
        ws.delete_rows(start_row, ws.max_row - start_row + 1)

    date_cols = set()
    for idx, col_name in enumerate(df.columns, start=1):
        cl = str(col_name).lower()
        if "date" in cl or " dt" in cl:
            date_cols.add(idx)

    for r_idx, row in enumerate(df.itertuples(index=False, name=None), start=start_row):
        for c_idx, val in enumerate(row, start=1):
            cell = ws.cell(row=r_idx, column=c_idx)
            if pd.isna(val) or str(val).strip() == "":
                cell.value = None
            elif c_idx in date_cols:
                parsed = pd.to_datetime(str(val).strip(), dayfirst=True, errors="coerce")
                if pd.notna(parsed):
                    cell.value = parsed.date()
                    cell.number_format = "dd-mmm-yy"
                else:
                    cell.value = val
            else:
                cell.value = val

def run():
    files = glob.glob(os.path.join(DOWNLOADS_DIR, "*.csv"))
    ap_frames = []
    rem_frames = []

    for f in files:
        df = pd.read_csv(f, low_memory=False)
        df.columns = [c.strip() for c in df.columns]

        if "ACTION PLANNED" in df.columns:
            ap_frames.append(df)
            print(f"[ACTION PLAN]  {os.path.basename(f)} -> {len(df)} rows")
        elif "enq_actionactl" in df.columns:
            rem_frames.append(df)
            print(f"[REMARKS]      {os.path.basename(f)} -> {len(df)} rows")

    today_str = datetime.now().strftime("%d-%b-%y").upper()
    yest_str = (datetime.now() - timedelta(days=1)).strftime("%d-%b-%y").upper()

    if ap_frames and os.path.exists(TEMPLATE_AP):
        out_ap = os.path.join(OUTPUT_DIR, f"SRM WISE ACTION PLAN {today_str}.xlsx")
        shutil.copyfile(TEMPLATE_AP, out_ap)
        wb = openpyxl.load_workbook(out_ap)

        for df in ap_frames:
            loc_raw = str(df["LOC_CD"].dropna().iloc[0]).strip().upper()
            sheet_name = LOCATION_MAP.get(loc_raw)
            if sheet_name and sheet_name in wb.sheetnames:
                clear_and_write_df(wb[sheet_name], df, start_row=3)
                print(f"  -> Wrote {len(df)} rows to Action Plan tab '{sheet_name}'")
            else:
                print(f"  !! Skipped unknown location/tab: '{loc_raw}'")

        wb.save(out_ap)
        print(f"SAVED: {out_ap}\n")

    if rem_frames and os.path.exists(TEMPLATE_REM):
        out_rem = os.path.join(OUTPUT_DIR, f"SRM WISE ACTION PLAN REMARK-{yest_str}.xlsx")
        shutil.copyfile(TEMPLATE_REM, out_rem)
        wb = openpyxl.load_workbook(out_rem)

        for df in rem_frames:
            loc_raw = str(df["loc_desc"].dropna().iloc[0]).strip().upper()
            if loc_raw == "NANAKGANJ-SAL":
                for tl_keyword, sheet_name in HARDOI_TL_MAP.items():
                    if sheet_name in wb.sheetnames:
                        sub_df = df[df["tl_name"].astype(str).str.upper().str.contains(tl_keyword, na=False)]
                        clear_and_write_df(wb[sheet_name], sub_df, start_row=3)
                        print(f"  -> Wrote {len(sub_df)} rows to Remarks TL tab '{sheet_name}'")
            else:
                sheet_name = LOCATION_MAP.get(loc_raw)
                if sheet_name and sheet_name in wb.sheetnames:
                    clear_and_write_df(wb[sheet_name], df, start_row=3)
                    print(f"  -> Wrote {len(df)} rows to Remarks tab '{sheet_name}'")
                else:
                    print(f"  !! Skipped unknown location/tab: '{loc_raw}'")

        wb.save(out_rem)
        print(f"SAVED: {out_rem}\n")

if __name__ == "__main__":
    run()