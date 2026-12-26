r"""
Maruti Suzuki DMS Daily Automation Suite (Zero-pandas, Excel 2010/2021 safe)
---------------------------------------------------------------------------
Handles all 3 daily workflows from one folder without touching original files:
  1. SRM Wise Action Plan & Remarks (all 7 locations + Hardoi 4 TL tabs)
  2. All 7 ETC Detail Reports (.xls & .xlsx) + DYNAMIC PivotTable SourceData fix
  3. Source Wise Live Enquiry & Source Wise This Month Enq (excludes HARDOI-S(COM)
     AND automatically removes NOASSIGN / NO ASSIGN Team Lead rows from ENQ)

Usage:
  py dms_automation.py                 -> Process CSVs in DMS_Downloads_Today\
  py dms_automation.py --fix-existing  -> Repair PivotTable ranges on all 7 ETC files
                                          & clean/refresh Source Wise files into Ready_To_Send\
  py dms_automation.py --values-only   -> Also export formula-free Excel 2010-safe copies
                                          to Ready_To_Send\Boss_Values_Only\
"""

import argparse
import csv
import os
import re
import shutil
import sys
import time
from datetime import datetime, timedelta
from pathlib import Path

import openpyxl
import pythoncom
import win32com.client as win32

# Resolve folders relative to this script so it works on both Home & Office PCs
SCRIPT_DIR = Path(__file__).resolve().parent
OFFICE_ROOT = SCRIPT_DIR.parent
DOWNLOADS_DIR = SCRIPT_DIR / "DMS_Downloads_Today"
TOTAL_ENQ_SUBDIR = DOWNLOADS_DIR / "Total_Enq"
MASTER_DIR = SCRIPT_DIR / "Master_Files"
OUTPUT_DIR = SCRIPT_DIR / "Ready_To_Send"
BOSS_OUT_DIR = OUTPUT_DIR / "Boss_Values_Only"

# Excel COM constants
XL_DATABASE = 1
XL_VALUES = -4163
XL_OPEN_XML_WORKBOOK = 51  # .xlsx

# Exact DMS Location mappings confirmed from real office workbooks
LOCATION_INFO = {
    "NANAKGANJ-SAL": {
        "ap_rem_tab": "HARDOI",
        "monthly_tab": "HARDOI",
        "etc_file": "1 HARDOI ETC DETAIL.xls",
        "source_wise": True,
        "keywords": ["HARDOI", "HDI", "NANAKGANJ"],
    },
    "SHAHJAHANPUR ROAD-SAL": {
        "ap_rem_tab": "SHAHABAD",
        "monthly_tab": "SAHABAD",
        "etc_file": "2 SHAHABAD  ETC DETAIL.xls",
        "source_wise": True,
        "keywords": ["SHAHABAD", "SAHABAD", "SHJ", "SHAHJAHANPUR"],
    },
    "SANDILA-SAL": {
        "ap_rem_tab": "SANDILA",
        "monthly_tab": "SANDILA",
        "etc_file": "3 SANDILA ETC DETAIL.xls",
        "source_wise": True,
        "keywords": ["SANDILA", "SDL"],
    },
    "MADHOGANJ-SAL": {
        "ap_rem_tab": "MADHOGANJ",
        "monthly_tab": "MADHOGANJ",
        "etc_file": "4 MADHOGANJ  ETC DETAIL.xlsx",
        "source_wise": True,
        "keywords": ["MADHOGANJ", "MDG", "MADAOGANJ"],
    },
    "HARDOI-S(COM)": {
        "ap_rem_tab": "COMMERCIAL",
        "monthly_tab": None,
        "etc_file": "5 COMMERCIAL  ETC DETAIL.xlsx",
        "source_wise": False,  # Excluded from Source Wise Live & Monthly
        "keywords": ["COMMERCIAL", "COM"],
    },
    "SAWAIJPUR-T": {
        "ap_rem_tab": "SAWAYAJPUR",
        "monthly_tab": "SAWAIJPUR",
        "etc_file": "6 SAWAIJPUR  ETC DETAIL.xls",
        "source_wise": True,
        "keywords": ["SAWAIJPUR", "SAWAYAJPUR", "SWP"],
    },
    "BILGRAM-T": {
        "ap_rem_tab": "BILGRAM",
        "monthly_tab": "BILGRAM",
        "etc_file": "7 BILGRAM  ETC DETAIL.xls",
        "source_wise": True,
        "keywords": ["BILGRAM", "BLG"],
    },
}

HARDOI_TL_TABS = ["AVNISH", "DEVVRAT", "GAURAV", "SHASHIKANT"]

DATE_FORMATS = (
    "%d-%b-%y",
    "%d-%B-%y",
    "%d-%b-%Y",
    "%d-%m-%Y",
    "%d/%m/%Y",
    "%d-%m-%y",
    "%d/%m/%y",
    "%Y-%m-%d",
    "%Y-%m-%d %H:%M:%S",
)


def parse_date(val):
    """Parse common DMS date strings into datetime.date, or return None."""
    if val is None:
        return None
    if hasattr(val, "year") and hasattr(val, "month") and hasattr(val, "day"):
        return datetime(val.year, val.month, val.day).date()
    s = str(val).strip()
    if not s:
        return None
    # Strip trailing time if present like '25-DEC-26 00:00:00'
    s_date = s.split()[0] if " " in s else s
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(s_date, fmt).date()
        except ValueError:
            pass
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def is_date_header(col_name):
    cl = str(col_name or "").strip().lower()
    return ("date" in cl) or (cl.endswith(" dt")) or (" dt " in cl)


def is_noassign(tl_value):
    """Return True if Team Lead value represents NOASSIGN / NO ASSIGN."""
    s = re.sub(r"\s+", "", str(tl_value or "")).upper()
    return s in ("NOASSIGN", "NOTASSIGNED", "UNASSIGNED")


def read_csv_file(filepath):
    """Read CSV into (stripped_headers, rows_list) without pandas."""
    with open(filepath, "r", encoding="utf-8-sig", errors="replace", newline="") as f:
        reader = csv.reader(f)
        raw_headers = next(reader, [])
        headers = [h.strip() for h in raw_headers]
        rows = []
        for r in reader:
            if not any(cell.strip() for cell in r):
                continue
            if len(r) < len(headers):
                r = r + [""] * (len(headers) - len(r))
            elif len(r) > len(headers):
                r = r[: len(headers)]
            rows.append(r)
    return headers, rows


def list_unique_csvs(folder):
    """Case-insensitive unique CSV file list (fixes Windows duplicate glob bug)."""
    if not folder.exists():
        return []
    seen = set()
    result = []
    for p in sorted(folder.iterdir()):
        if p.is_file() and p.suffix.lower() == ".csv":
            key = str(p).lower()
            if key not in seen:
                seen.add(key)
                result.append(p)
    return result


def detect_location_from_filename(filename):
    """Match a 90-day CSV (which lacks a location col) by filename keywords."""
    upper = filename.upper()
    # Check COMMERCIAL before HARDOI so 'HARDOI_COMMERCIAL' doesn't match HARDOI
    order = [
        "HARDOI-S(COM)",
        "NANAKGANJ-SAL",
        "SHAHJAHANPUR ROAD-SAL",
        "SANDILA-SAL",
        "MADHOGANJ-SAL",
        "SAWAIJPUR-T",
        "BILGRAM-T",
    ]
    for loc_code in order:
        for kw in LOCATION_INFO[loc_code]["keywords"]:
            if kw in upper:
                return loc_code
    return None


def find_col(headers, target):
    t = target.strip().lower()
    for i, h in enumerate(headers):
        if h.strip().lower() == t:
            return i
    return None


def classify_downloads():
    """Scan DMS_Downloads_Today (and optional Total_Enq subfolder)."""
    result = {
        "action_plan": [],     # list of (path, headers, rows, loc_code)
        "remarks": [],         # list of (path, headers, rows, loc_code)
        "open_enq": {},        # loc_code -> (path, headers, rows)
        "total_enq": {},       # loc_code -> (path, headers, rows)
        "not_followed_90": {}, # loc_code (or 'UNKNOWN') -> (path, headers, rows)
    }

    # 1. Explicit Total_Enq subfolder
    for p in list_unique_csvs(TOTAL_ENQ_SUBDIR):
        headers, rows = read_csv_file(p)
        loc_idx = find_col(headers, "Dealer Location")
        if loc_idx is not None and rows:
            loc = next((r[loc_idx].strip().upper() for r in rows if r[loc_idx].strip()), "")
            if loc:
                result["total_enq"][loc] = (p, headers, rows)
                print(f"[TOTAL ENQ (subfolder)] {p.name} -> {len(rows)} rows | Loc: {loc}")

    # 2. Main DMS_Downloads_Today folder
    enq_candidates = {}  # loc -> list of (path, headers, rows)
    for p in list_unique_csvs(DOWNLOADS_DIR):
        headers, rows = read_csv_file(p)
        hset = {h.upper() for h in headers}

        if "ACTION PLANNED" in hset:
            loc_idx = find_col(headers, "LOC_CD")
            loc = next((r[loc_idx].strip().upper() for r in rows if loc_idx is not None and r[loc_idx].strip()), "")
            result["action_plan"].append((p, headers, rows, loc))
            print(f"[ACTION PLAN]           {p.name} -> {len(rows)} rows | Loc: {loc}")

        elif "ENQ_ACTIONACTL" in hset:
            loc_idx = find_col(headers, "loc_desc")
            loc = next((r[loc_idx].strip().upper() for r in rows if loc_idx is not None and r[loc_idx].strip()), "")
            result["remarks"].append((p, headers, rows, loc))
            print(f"[REMARKS]               {p.name} -> {len(rows)} rows | Loc: {loc}")

        elif "DELAY DAYS" in hset:
            loc = detect_location_from_filename(p.name) or "UNKNOWN"
            result["not_followed_90"][loc] = (p, headers, rows)
            print(f"[90-DAY NOT FOLLOWED]   {p.name} -> {len(rows)} rows | Matched Loc: {loc}")

        elif find_col(headers, "Dealer Location") is not None and find_col(headers, "Enquiry No.") is not None:
            loc_idx = find_col(headers, "Dealer Location")
            loc = next((r[loc_idx].strip().upper() for r in rows if r[loc_idx].strip()), "")
            if loc:
                enq_candidates.setdefault(loc, []).append((p, headers, rows))

    # Resolve Open Inquiry vs Total Enq when both are in same folder
    for loc, items in enq_candidates.items():
        if len(items) == 1:
            p, headers, rows = items[0]
            # Check if Enquiry Status contains closed/invoiced/dropped/lost
            st_idx = find_col(headers, "Enquiry Status")
            closed_statuses = {"INVOICED", "DROPPED", "LOST", "DELIVERED", "CANCELLED"}
            has_closed = st_idx is not None and any(
                r[st_idx].strip().upper() in closed_statuses for r in rows
            )
            if has_closed and loc not in result["total_enq"]:
                result["total_enq"][loc] = (p, headers, rows)
                print(f"[TOTAL ENQ (closed)]    {p.name} -> {len(rows)} rows | Loc: {loc}")
            else:
                result["open_enq"][loc] = (p, headers, rows)
                print(f"[OPEN INQUIRY]          {p.name} -> {len(rows)} rows | Loc: {loc}")
        else:
            # Largest file is Open Inquiry; smaller file is daily Total Enq
            items_sorted = sorted(items, key=lambda x: len(x[2]), reverse=True)
            p_open, h_open, r_open = items_sorted[0]
            result["open_enq"][loc] = (p_open, h_open, r_open)
            print(f"[OPEN INQUIRY]          {p_open.name} -> {len(r_open)} rows | Loc: {loc}")
            if loc not in result["total_enq"]:
                p_tot, h_tot, r_tot = items_sorted[1]
                result["total_enq"][loc] = (p_tot, h_tot, r_tot)
                print(f"[TOTAL ENQ (daily)]     {p_tot.name} -> {len(r_tot)} rows | Loc: {loc}")

    return result


def resolve_template(filename, fallback_dir=None):
    """Find a template workbook in Master_Files first, then fallback_dir."""
    p = MASTER_DIR / filename
    if p.exists():
        return p
    if fallback_dir:
        p2 = fallback_dir / filename
        if p2.exists():
            return p2
    return None


def convert_cell_value(val, is_date):
    if val is None:
        return None
    s = str(val).strip()
    if s == "":
        return None
    if is_date:
        d = parse_date(s)
        if d is not None:
            return d
    return val


def write_rows_openpyxl(ws, headers, rows, start_row=3):
    if ws.max_row >= start_row:
        ws.delete_rows(start_row, ws.max_row - start_row + 1)
    date_cols = {i for i, h in enumerate(headers) if is_date_header(h)}
    for r_offset, row in enumerate(rows):
        r_idx = start_row + r_offset
        for c_idx, raw_val in enumerate(row):
            cell = ws.cell(row=r_idx, column=c_idx + 1)
            val = convert_cell_value(raw_val, c_idx in date_cols)
            cell.value = val
            if c_idx in date_cols and hasattr(val, "year"):
                cell.number_format = "dd-mmm-yy"


def process_action_plan_and_remarks(data):
    today_str = datetime.now().strftime("%d-%b-%y").upper()
    yest_str = (datetime.now() - timedelta(days=1)).strftime("%d-%b-%y").upper()

    # 1. Action Plan
    if data["action_plan"]:
        tpl = resolve_template("TEMPLATE_ACTION_PLAN.xlsx") or resolve_template(
            f"SRM WISE ACTION PLAN {today_str}.xlsx", OFFICE_ROOT
        )
        if not tpl:
            print("!! Missing TEMPLATE_ACTION_PLAN.xlsx in Master_Files")
        else:
            OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
            out_ap = OUTPUT_DIR / f"SRM WISE ACTION PLAN {today_str}.xlsx"
            shutil.copyfile(tpl, out_ap)
            wb = openpyxl.load_workbook(out_ap)
            for _p, headers, rows, loc in data["action_plan"]:
                info = LOCATION_INFO.get(loc)
                tab = info["ap_rem_tab"] if info else None
                if tab and tab in wb.sheetnames:
                    write_rows_openpyxl(wb[tab], headers, rows, start_row=3)
                    print(f"  -> Action Plan '{tab}': {len(rows)} rows (real Excel dates)")
                else:
                    print(f"  !! Skipped unknown Action Plan location: '{loc}'")
            wb.save(out_ap)
            wb.close()
            print(f"SAVED: {out_ap}")

    # 2. Remarks
    if data["remarks"]:
        tpl = resolve_template("TEMPLATE_REMARKS.xlsx") or resolve_template(
            f"SRM WISE ACTION PLAN REMARK-{yest_str}.xlsx", OFFICE_ROOT
        )
        if not tpl:
            print("!! Missing TEMPLATE_REMARKS.xlsx in Master_Files")
        else:
            OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
            out_rem = OUTPUT_DIR / f"SRM WISE ACTION PLAN REMARK-{yest_str}.xlsx"
            shutil.copyfile(tpl, out_rem)
            wb = openpyxl.load_workbook(out_rem)
            for _p, headers, rows, loc in data["remarks"]:
                if loc == "NANAKGANJ-SAL":
                    tl_idx = find_col(headers, "tl_name")
                    for tl_kw in HARDOI_TL_TABS:
                        if tl_kw in wb.sheetnames:
                            sub = [
                                r for r in rows
                                if tl_idx is not None and tl_kw in r[tl_idx].upper()
                            ]
                            write_rows_openpyxl(wb[tl_kw], headers, sub, start_row=3)
                            print(f"  -> Remarks TL '{tl_kw}': {len(sub)} rows")
                else:
                    info = LOCATION_INFO.get(loc)
                    tab = info["ap_rem_tab"] if info else None
                    if tab and tab in wb.sheetnames:
                        write_rows_openpyxl(wb[tab], headers, rows, start_row=3)
                        print(f"  -> Remarks '{tab}': {len(rows)} rows")
                    else:
                        print(f"  !! Skipped unknown Remarks location: '{loc}'")
            wb.save(out_rem)
            wb.close()
            print(f"SAVED: {out_rem}")


def find_sheet_last_bounds(ws, header_row=2):
    """Return (last_data_row, last_header_col) accurately ignoring trailing blanks."""
    max_ur_row = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    max_ur_col = ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1

    # Last non-blank header in header_row (prevents PivotTable blank-header error)
    hdr_vals = ws.Range(ws.Cells(header_row, 1), ws.Cells(header_row, max(max_ur_col, 1))).Value
    last_col = 0
    if hdr_vals:
        row_tuple = hdr_vals[0] if isinstance(hdr_vals[0], tuple) else hdr_vals
        for idx, val in enumerate(row_tuple, start=1):
            if val is not None and str(val).strip() != "":
                last_col = idx

    # Last non-blank row across first 2 columns (Enquiry No. / Dealer Location)
    last_row = header_row
    if max_ur_row > header_row:
        check_cols = min(max(last_col, 1), 2)
        col_vals = ws.Range(
            ws.Cells(header_row + 1, 1),
            ws.Cells(max_ur_row, check_cols),
        ).Value
        if col_vals:
            if not isinstance(col_vals[0], tuple):
                col_vals = (col_vals,)
            for offset, row_tuple in enumerate(col_vals, start=1):
                if any(v is not None and str(v).strip() != "" for v in row_tuple):
                    last_row = header_row + offset

    return last_row, last_col


def extract_sheet_from_sourcedata(source_data):
    """Extract sheet name from Excel R1C1 SourceData string like \"'ALL OPEN ENQ'!R2C1:R90C47\"."""
    s = str(source_data or "").strip()
    m = re.match(r"^'([^']+)'!", s)
    if m:
        return m.group(1)
    m = re.match(r"^([^!]+)!", s)
    if m:
        return m.group(1)
    return None


def fix_and_refresh_all_pivots(wb):
    """
    Fix shrunk/stale PivotTable SourceData ranges on SUMMARY (and any sheet)
    so every PivotTable covers R2C1:R{last_row}C{last_col}, then refresh cleanly.
    Returns a summary list of (pt_name, sheet_name, status, grand_total).
    """
    sheet_names_lower = {ws.Name.lower(): ws for ws in wb.Sheets}
    report = []

    for ws in wb.Sheets:
        for i in range(1, ws.PivotTables().Count + 1):
            pt = ws.PivotTables(i)
            pt_name = pt.Name
            old_src = ""
            try:
                old_src = str(pt.SourceData)
            except Exception:
                pass

            src_sheet_name = extract_sheet_from_sourcedata(old_src)
            if not src_sheet_name or src_sheet_name.lower() not in sheet_names_lower:
                report.append((pt_name, "?", "skipped (unknown source)", None))
                continue

            src_ws = sheet_names_lower[src_sheet_name.lower()]
            last_row, last_col = find_sheet_last_bounds(src_ws, header_row=2)
            data_rows = last_row - 2

            if data_rows < 1 or last_col < 1:
                report.append((pt_name, src_ws.Name, f"empty ({data_rows} rows)", None))
                continue

            # Preserve exact existing column range ONLY if row 2 headers allow; full header width is safest
            new_src = f"'{src_ws.Name}'!R2C1:R{last_row}C{last_col}"
            try:
                pc = wb.PivotCaches().Create(SourceType=XL_DATABASE, SourceData=new_src)
                pt.ChangePivotCache(pc)
                pt.RefreshTable()
                rng = pt.TableRange2
                gt = ws.Cells(rng.Row + rng.Rows.Count - 1, rng.Column + rng.Columns.Count - 1).Value
                status = f"OK ({data_rows} rows)"
                if old_src != new_src:
                    status = f"FIXED {old_src.split('!')[-1]} -> R2C1:R{last_row}C{last_col} ({data_rows} rows)"
                report.append((pt_name, src_ws.Name, status, gt))
            except Exception as e:
                report.append((pt_name, src_ws.Name, f"ERROR: {e}", None))

    return report


def write_rows_com(ws, headers, rows, start_row=3):
    """Write rows via Excel COM with real Excel dates (ISO strings parsed natively)."""
    last_row = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    last_col = max(ws.UsedRange.Column + ws.UsedRange.Columns.Count - 1, len(headers))
    if last_row >= start_row:
        ws.Range(ws.Cells(start_row, 1), ws.Cells(last_row, last_col)).ClearContents()

    if not rows:
        return

    date_cols = {i for i, h in enumerate(headers) if is_date_header(h)}
    matrix = []
    for r in rows:
        out_row = []
        for c_idx, val in enumerate(r):
            s = str(val).strip() if val is not None else ""
            if s == "":
                out_row.append(None)
            elif c_idx in date_cols:
                d = parse_date(s)
                if d is not None:
                    # Pass Excel serial date to avoid locale flip on DD/MM vs MM/DD!
                    excel_epoch = datetime(1899, 12, 30).date()
                    out_row.append((d - excel_epoch).days)
                else:
                    out_row.append(val)
            else:
                out_row.append(val)
        matrix.append(out_row)

    end_row = start_row + len(matrix) - 1
    end_col = len(headers)
    rng = ws.Range(ws.Cells(start_row, 1), ws.Cells(end_row, end_col))
    rng.Value = matrix
    for c_idx in date_cols:
        ws.Range(ws.Cells(start_row, c_idx + 1), ws.Cells(end_row, c_idx + 1)).NumberFormat = "dd-mmm-yy"


def process_etc_workbook(excel, src_path, out_path, open_enq_tuple=None, nf90_tuple=None):
    """Copy src_path -> out_path, optionally update CSV data, fix all PivotTables & save."""
    out_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(src_path, out_path)

    today = datetime.now().date()
    yesterday = today - timedelta(days=1)

    wb = excel.Workbooks.Open(os.path.abspath(str(out_path)))
    try:
        ws_sum = wb.Sheets("SUMMARY")
        if open_enq_tuple is not None or nf90_tuple is not None:
            excel_epoch = datetime(1899, 12, 30).date()
            ws_sum.Cells(2, 6).Value = (today - excel_epoch).days
            ws_sum.Cells(2, 6).NumberFormat = "dd-mmm-yy"

        if open_enq_tuple is not None:
            _p, headers, rows = open_enq_tuple
            dt_idx = find_col(headers, "Enquiry Date")
            all_open = []
            yest_only = []
            for r in rows:
                d = parse_date(r[dt_idx]) if dt_idx is not None else None
                if d is not None and d < today:
                    all_open.append(r)
                if d is not None and d == yesterday:
                    yest_only.append(r)

            write_rows_com(wb.Sheets("ALL OPEN ENQ"), headers, all_open, start_row=3)
            write_rows_com(wb.Sheets("ENQ ON TODAY"), headers, yest_only, start_row=3)
            print(f"    Updated ALL OPEN ENQ ({len(all_open)} rows) & ENQ ON TODAY ({len(yest_only)} rows)")

        if nf90_tuple is not None:
            _p, headers, rows = nf90_tuple
            d_idx = find_col(headers, "DELAY DAYS")
            gt0 = []
            eq0 = []
            for r in rows:
                try:
                    dd = float(str(r[d_idx]).strip()) if d_idx is not None and str(r[d_idx]).strip() != "" else 0.0
                except ValueError:
                    dd = 0.0
                if dd > 0:
                    gt0.append(r)
                else:
                    eq0.append(r)

            write_rows_com(wb.Sheets("ENQ NOT FOLLOW UP LAST 50 DAYS"), headers, gt0, start_row=3)
            write_rows_com(wb.Sheets("ENQ NOT FOLLOWED UP TODAY"), headers, eq0, start_row=3)
            print(f"    Updated 90-day (>0: {len(gt0)} rows, ==0: {len(eq0)} rows)")

        pv_report = fix_and_refresh_all_pivots(wb)
        for pt_name, sname, status, gt in pv_report:
            gt_str = f" | Grand Total={int(gt)}" if isinstance(gt, (int, float)) else ""
            print(f"    {pt_name} [{sname}]: {status}{gt_str}")

        wb.Save()
        wb.Close(SaveChanges=True)
    except Exception:
        try:
            wb.Close(SaveChanges=False)
        except Exception:
            pass
        raise


def filter_out_noassign(headers, rows):
    """Remove rows where Team Lead Name is NOASSIGN / NO ASSIGN."""
    tl_idx = find_col(headers, "Team Lead Name")
    if tl_idx is None:
        return rows, 0
    kept = []
    removed = 0
    for r in rows:
        if is_noassign(r[tl_idx]):
            removed += 1
        else:
            kept.append(r)
    return kept, removed


def clean_source_wise_existing_and_refresh(excel, src_path, out_path, is_monthly=False):
    """
    Copy SOURCE WISE workbook -> out_path, ensure zero NOASSIGN rows remain in ENQ,
    resize Table 'ENQ', and refresh all PivotTables & formulas.
    """
    out_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.copyfile(src_path, out_path)

    wb = excel.Workbooks.Open(os.path.abspath(str(out_path)))
    try:
        ws_enq = wb.Sheets("ENQ")
        last_row, last_col = find_sheet_last_bounds(ws_enq, header_row=2)
        if last_row >= 3 and last_col >= 1:
            hdr_vals = ws_enq.Range(ws_enq.Cells(2, 1), ws_enq.Cells(2, last_col)).Value[0]
            headers = [str(h or "").strip() for h in hdr_vals]
            tl_idx = find_col(headers, "Team Lead Name")
            loc_idx = find_col(headers, "Dealer Location")
            data_vals = ws_enq.Range(ws_enq.Cells(3, 1), ws_enq.Cells(last_row, last_col)).Value

            if data_vals:
                if not isinstance(data_vals[0], tuple):
                    data_vals = (data_vals,)
                kept = []
                removed_noassign = 0
                removed_com = 0
                for row in data_vals:
                    tl_v = row[tl_idx] if tl_idx is not None else ""
                    loc_v = str(row[loc_idx] or "").strip().upper() if loc_idx is not None else ""
                    if is_noassign(tl_v):
                        removed_noassign += 1
                        continue
                    if loc_v == "HARDOI-S(COM)":
                        removed_com += 1
                        continue
                    kept.append(list(row))

                if removed_noassign > 0 or removed_com > 0:
                    ws_enq.Range(ws_enq.Cells(3, 1), ws_enq.Cells(last_row, last_col)).ClearContents()
                    if kept:
                        ws_enq.Range(ws_enq.Cells(3, 1), ws_enq.Cells(2 + len(kept), last_col)).Value = kept
                    last_row = 2 + len(kept)
                    print(f"    Removed {removed_noassign} NOASSIGN & {removed_com} COMMERCIAL rows from 'ENQ'")
                else:
                    print(f"    'ENQ' already clean ({len(kept)} rows, 0 NOASSIGN, 0 COMMERCIAL)")

                # Resize Excel Table 'ENQ' if present
                try:
                    tbl = ws_enq.ListObjects("ENQ")
                    tbl.Resize(ws_enq.Range(ws_enq.Cells(2, 1), ws_enq.Cells(last_row, last_col)))
                    print(f"    Resized Table 'ENQ' -> A2:{ws_enq.Cells(last_row, last_col).Address}")
                except Exception as e:
                    print(f"    Note: Could not resize Table 'ENQ': {e}")

        # Refresh all PivotTables in workbook
        for ws in wb.Sheets:
            for i in range(1, ws.PivotTables().Count + 1):
                pt = ws.PivotTables(i)
                try:
                    pt.RefreshTable()
                    print(f"    Refreshed PivotTable '{pt.Name}' on '{ws.Name}'")
                except Exception as e:
                    print(f"    !! Skipped PivotTable '{pt.Name}' on '{ws.Name}': {e}")

        wb.Application.CalculateFull()
        wb.Save()
        wb.Close(SaveChanges=True)
        print(f"SAVED: {out_path}")
    except Exception:
        try:
            wb.Close(SaveChanges=False)
        except Exception:
            pass
        raise


def update_source_wise_from_csvs(excel, data):
    """Update SOURCE WISE LIVE and THIS MONTH workbooks from daily CSVs (no NOASSIGN, no COM)."""
    today = datetime.now().date()
    yesterday = today - timedelta(days=1)

    # --- LIVE ENQUIRY (from open_enq CSVs, excluding HARDOI-S(COM) & NOASSIGN) ---
    live_rows = []
    live_headers = None
    live_removed = 0
    for loc, (_p, headers, rows) in data["open_enq"].items():
        info = LOCATION_INFO.get(loc)
        if not info or not info["source_wise"]:
            continue
        live_headers = headers
        dt_idx = find_col(headers, "Enquiry Date")
        filtered_date = [r for r in rows if dt_idx is not None and (parse_date(r[dt_idx]) or today) < today]
        kept, rem = filter_out_noassign(headers, filtered_date)
        live_rows.extend(kept)
        live_removed += rem

    if live_rows and live_headers:
        tpl_live = resolve_template("SOURCE WISE LIVE ENQUIRY.xlsx", OFFICE_ROOT)
        if tpl_live:
            out_live = OUTPUT_DIR / "SOURCE WISE LIVE ENQUIRY.xlsx"
            shutil.copyfile(tpl_live, out_live)
            wb = excel.Workbooks.Open(os.path.abspath(str(out_live)))
            try:
                ws_enq = wb.Sheets("ENQ")
                # Keep other locations already in ENQ if only partial CSVs downloaded
                updated_locs = {loc for loc in data["open_enq"] if LOCATION_INFO.get(loc, {}).get("source_wise")}
                last_r, last_c = find_sheet_last_bounds(ws_enq, header_row=2)
                keep_existing = []
                if last_r >= 3 and last_c >= 1 and len(updated_locs) < 6:
                    vals = ws_enq.Range(ws_enq.Cells(3, 1), ws_enq.Cells(last_r, last_c)).Value
                    if vals:
                        if not isinstance(vals[0], tuple):
                            vals = (vals,)
                        tl_i = find_col(live_headers, "Team Lead Name")
                        for r in vals:
                            loc_v = str(r[0] or "").strip().upper()
                            tl_v = r[tl_i] if tl_i is not None and tl_i < len(r) else ""
                            if loc_v not in updated_locs and loc_v != "HARDOI-S(COM)" and not is_noassign(tl_v):
                                keep_existing.append(list(r))

                combined = keep_existing + live_rows
                write_rows_com(ws_enq, live_headers, combined, start_row=3)
                try:
                    ws_enq.ListObjects("ENQ").Resize(
                        ws_enq.Range(ws_enq.Cells(2, 1), ws_enq.Cells(2 + len(combined), len(live_headers)))
                    )
                except Exception:
                    pass
                for ws in wb.Sheets:
                    for i in range(1, ws.PivotTables().Count + 1):
                        try:
                            ws.PivotTables(i).RefreshTable()
                        except Exception:
                            pass
                wb.Application.CalculateFull()
                wb.Save()
                wb.Close(SaveChanges=True)
                print(
                    f"SAVED LIVE: {out_live} ({len(combined)} rows in ENQ; "
                    f"updated locs={sorted(updated_locs)}; removed {live_removed} NOASSIGN)"
                )
            except Exception:
                wb.Close(SaveChanges=False)
                raise

    # --- THIS MONTH ENQ (from total_enq CSVs, excluding HARDOI-S(COM) & NOASSIGN from ENQ) ---
    if data["total_enq"]:
        mon_tag = datetime.now().strftime("%b %y").upper()
        mon_name = f"SOURCE WISE THIS MONTH ENQ {mon_tag}.xlsx"
        tpl_mon = resolve_template(mon_name, OFFICE_ROOT)
        if tpl_mon:
            out_mon = OUTPUT_DIR / mon_name
            shutil.copyfile(tpl_mon, out_mon)
            wb = excel.Workbooks.Open(os.path.abspath(str(out_mon)))
            try:
                # 1. Append yesterday's rows (deduped by Enquiry No.) into each location tab
                for loc, (_p, headers, rows) in data["total_enq"].items():
                    info = LOCATION_INFO.get(loc)
                    if not info or not info["source_wise"] or not info["monthly_tab"]:
                        continue
                    tab = info["monthly_tab"]
                    if tab not in [s.Name for s in wb.Sheets]:
                        continue
                    ws_loc = wb.Sheets(tab)
                    lr, _lc = find_sheet_last_bounds(ws_loc, header_row=1)
                    enq_idx = find_col(headers, "Enquiry No.")
                    dt_idx = find_col(headers, "Enquiry Date")
                    existing_enqs = set()
                    if lr >= 2:
                        col_b = ws_loc.Range(ws_loc.Cells(2, 2), ws_loc.Cells(lr, 2)).Value
                        if col_b:
                            if not isinstance(col_b[0], tuple):
                                col_b = (col_b,)
                            for item in col_b:
                                if item[0]:
                                    existing_enqs.add(str(item[0]).strip())
                    to_append = [
                        r for r in rows
                        if enq_idx is not None
                        and r[enq_idx].strip() not in existing_enqs
                        and dt_idx is not None
                        and (parse_date(r[dt_idx]) or today) == yesterday
                    ]
                    if to_append:
                        write_rows_com(ws_loc, headers, to_append, start_row=lr + 1)
                    print(f"    Monthly tab '{tab}': +{len(to_append)} new rows for {yesterday}")

                # 2. Rebuild combined 'ENQ' tab from all 6 location tabs, removing NOASSIGN
                ws_enq = wb.Sheets("ENQ")
                all_headers = None
                combined_enq = []
                total_noassign = 0
                for loc, info in LOCATION_INFO.items():
                    if not info["source_wise"] or not info["monthly_tab"]:
                        continue
                    tab = info["monthly_tab"]
                    if tab not in [s.Name for s in wb.Sheets]:
                        continue
                    ws_loc = wb.Sheets(tab)
                    lr, lc = find_sheet_last_bounds(ws_loc, header_row=1)
                    if lr < 2 or lc < 1:
                        continue
                    if all_headers is None:
                        hdr_vals = ws_loc.Range(ws_loc.Cells(1, 1), ws_loc.Cells(1, lc)).Value[0]
                        all_headers = [str(h or "").strip() for h in hdr_vals]
                    tl_i = find_col(all_headers, "Team Lead Name")
                    vals = ws_loc.Range(ws_loc.Cells(2, 1), ws_loc.Cells(lr, len(all_headers))).Value
                    if not vals:
                        continue
                    if not isinstance(vals[0], tuple):
                        vals = (vals,)
                    for r in vals:
                        tl_v = r[tl_i] if tl_i is not None else ""
                        if is_noassign(tl_v):
                            total_noassign += 1
                        else:
                            combined_enq.append(list(r))

                if all_headers:
                    last_e_r, last_e_c = find_sheet_last_bounds(ws_enq, header_row=2)
                    if last_e_r >= 3:
                        ws_enq.Range(ws_enq.Cells(3, 1), ws_enq.Cells(last_e_r, max(last_e_c, len(all_headers)))).ClearContents()
                    if combined_enq:
                        ws_enq.Range(ws_enq.Cells(3, 1), ws_enq.Cells(2 + len(combined_enq), len(all_headers))).Value = combined_enq
                    try:
                        ws_enq.ListObjects("ENQ").Resize(
                            ws_enq.Range(ws_enq.Cells(2, 1), ws_enq.Cells(2 + len(combined_enq), len(all_headers)))
                        )
                    except Exception:
                        pass
                for ws in wb.Sheets:
                    for i in range(1, ws.PivotTables().Count + 1):
                        try:
                            ws.PivotTables(i).RefreshTable()
                        except Exception:
                            pass
                wb.Application.CalculateFull()
                wb.Save()
                wb.Close(SaveChanges=True)
                print(f"SAVED MONTHLY: {out_mon} ({len(combined_enq)} rows in ENQ; removed {total_noassign} NOASSIGN)")
            except Exception:
                wb.Close(SaveChanges=False)
                raise


def export_values_only(excel, workbook_path):
    """Export an Excel 2010-safe formula-free copy (.xlsx) to Boss_Values_Only."""
    BOSS_OUT_DIR.mkdir(parents=True, exist_ok=True)
    out_name = Path(workbook_path).stem + " (VALUES ONLY).xlsx"
    out_path = BOSS_OUT_DIR / out_name
    shutil.copyfile(workbook_path, out_path) if str(workbook_path).lower().endswith(".xlsx") else None

    wb = excel.Workbooks.Open(os.path.abspath(str(workbook_path)), ReadOnly=True)
    try:
        wb.SaveAs(os.path.abspath(str(out_path)), FileFormat=XL_OPEN_XML_WORKBOOK)
        wb.Close(SaveChanges=False)
    except Exception:
        wb.Close(SaveChanges=False)
        raise

    wb2 = excel.Workbooks.Open(os.path.abspath(str(out_path)))
    try:
        for ws in wb2.Sheets:
            ur = ws.UsedRange
            if ur.Rows.Count >= 1 and ur.Columns.Count >= 1:
                ur.Copy()
                ur.PasteSpecial(Paste=XL_VALUES)
        excel.CutCopyMode = False
        wb2.Save()
        wb2.Close(SaveChanges=True)
        print(f"  [BOSS VALUES-ONLY] {out_path}")
    except Exception:
        wb2.Close(SaveChanges=False)
        raise


def main():
    parser = argparse.ArgumentParser(description="Maruti DMS Daily Automation Suite")
    parser.add_argument("--fix-existing", action="store_true", help="Repair PivotTables on all 7 ETC files & clean Source Wise files into Ready_To_Send")
    parser.add_argument("--values-only", action="store_true", help="Also export formula-free Excel 2010-safe copies to Ready_To_Send/Boss_Values_Only")
    args = parser.parse_args()

    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    generated_files = []

    if args.fix_existing:
        print("=" * 70)
        print("MODE: REPAIR ALL 7 ETC PIVOTTABLES & CLEAN SOURCE WISE FILES")
        print("=" * 70)
        pythoncom.CoInitialize()
        excel = win32.gencache.EnsureDispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        try:
            etc_out_dir = OUTPUT_DIR / "ALL ETC"
            etc_out_dir.mkdir(parents=True, exist_ok=True)
            all_etc_dir = OFFICE_ROOT / "ALL ETC"
            for loc_code, info in LOCATION_INFO.items():
                fname = info["etc_file"]
                src = resolve_template(fname, all_etc_dir)
                if not src:
                    print(f"!! Missing ETC file: {fname}")
                    continue
                out_p = etc_out_dir / fname
                print(f"\n[ETC FIX] {fname}")
                process_etc_workbook(excel, src, out_p)
                generated_files.append(out_p)

            print("\n[SOURCE WISE CHECK & CLEAN]")
            for fname in ("SOURCE WISE LIVE ENQUIRY.xlsx", "SOURCE WISE THIS MONTH ENQ DEC 26.xlsx"):
                src = resolve_template(fname, OFFICE_ROOT)
                if src:
                    out_p = OUTPUT_DIR / fname
                    print(f"\n  -> {fname}")
                    clean_source_wise_existing_and_refresh(excel, src, out_p, is_monthly=("MONTH" in fname))
                    generated_files.append(out_p)

            if args.values_only:
                print("\n[EXPORTING BOSS VALUES-ONLY COPIES]")
                for f in generated_files:
                    export_values_only(excel, f)
        finally:
            excel.Quit()
            pythoncom.CoUninitialize()
        print("\nDONE! Check Ready_To_Send\\ (original files were NOT modified).")
        return

    # Normal daily mode: read CSVs in DMS_Downloads_Today\
    print("=" * 70)
    print(f"SCANNING DOWNLOADS: {DOWNLOADS_DIR}")
    print("=" * 70)
    data = classify_downloads()

    # 1. Action Plan & Remarks (pure openpyxl, fast)
    if data["action_plan"] or data["remarks"]:
        print("\n--- STEP A: ACTION PLAN & REMARKS ---")
        process_action_plan_and_remarks(data)

    # 2. ETC Reports & Source Wise (Excel COM for .xls, PivotTables, Excel Tables)
    need_com = bool(data["open_enq"] or data["total_enq"] or data["not_followed_90"])
    if need_com:
        print("\n--- STEP B: ETC REPORTS & SOURCE WISE ---")
        pythoncom.CoInitialize()
        excel = win32.gencache.EnsureDispatch("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        try:
            all_etc_dir = OFFICE_ROOT / "ALL ETC"
            etc_out_dir = OUTPUT_DIR / "ALL ETC"
            etc_out_dir.mkdir(parents=True, exist_ok=True)
            for loc_code, info in LOCATION_INFO.items():
                open_t = data["open_enq"].get(loc_code)
                nf_t = data["not_followed_90"].get(loc_code)
                # Fallback if single 90-day CSV without location keyword & only 1 open_enq
                if nf_t is None and len(data["open_enq"]) == 1 and loc_code in data["open_enq"]:
                    nf_t = data["not_followed_90"].get("UNKNOWN")
                    if nf_t is not None:
                        print(f"  !! WARNING: '{nf_t[0].name}' has no location in filename — assuming it belongs to '{loc_code}'.")
                        print("     Tip: Type the location name (e.g. HARDOI, SHAHABAD) in DMS 'File Name' box when exporting 90-day CSVs.")
                if open_t is None and nf_t is None:
                    continue
                src = resolve_template(info["etc_file"], all_etc_dir)
                if not src:
                    print(f"!! Missing ETC template: {info['etc_file']}")
                    continue
                out_p = etc_out_dir / info["etc_file"]
                print(f"\n[ETC] {info['etc_file']}")
                process_etc_workbook(excel, src, out_p, open_enq_tuple=open_t, nf90_tuple=nf_t)
                generated_files.append(out_p)

            update_source_wise_from_csvs(excel, data)

            if args.values_only:
                for f in generated_files:
                    export_values_only(excel, f)
        finally:
            excel.Quit()
            pythoncom.CoUninitialize()

    print("\nALL DONE!")


if __name__ == "__main__":
    main()
