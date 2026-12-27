# Agent Technical Brief — Maruti Suzuki DMS Automation

> **Purpose:** Complete source-of-truth context for any AI assistant (Gemini, Antigravity, ChatGPT, Claude, etc.) helping the user maintain, debug, or extend this automation. Read this file **before** suggesting edits.

---

## 1. Environment & Constraints
- **Office PC:** Windows 10 Pro (64-bit, Build 16299), Intel Core i5-6600T @ 2.70 GHz, 8 GB RAM, **Python 3.11.1** (invoked via `py`).
- **Home PC:** Windows, **Python 3.12** (invoked via `python`).
- **Excel versions:** User runs **Excel 2021**; Boss runs **Excel 2010** and requires **formula-free values-only** files for sharing.
- **No `pandas` dependency:** `DMS_Automation/dms_automation.py` intentionally uses **only** Python stdlib (`csv`, `datetime`, `re`, `shutil`, `pathlib`, `argparse`) + `openpyxl` + `pywin32` (`win32com.client`) so it runs identically on both machines with zero warnings or extra installs.
- **Legacy scripts:** `step1_inspect_csvs.py` through `step4_diff_check.py` were moved to `_Archive/old_scripts/` for historical reference **only**. **Do NOT revert to them** or re-introduce their bugs.

---

## 2. Directory Structure & Safety Rule
```text
Maruti office work/
├── ALL ETC/                          # Original 7 ETC workbooks (NEVER overwrite)
├── SOURCE WISE LIVE ENQUIRY.xlsx     # Original Live workbook (NEVER overwrite)
├── SOURCE WISE THIS MONTH ENQ DEC 26.xlsx # Original Monthly workbook (NEVER overwrite)
├── Today booking.xlsx                # Separate booking/stock workbook (NOT automated)
├── README.md                         # Human-friendly daily user guide & manual audit checklist
├── AGENT_README.md                   # This file (technical spec for AI agents)
└── DMS_Automation/
    ├── dms_automation.py             # Single unified production script
    ├── Run_DMS_Automation.bat        # Windows launcher (auto-detects py / python)
    ├── DMS_Downloads_Today/          # Drop Open Inquiry, Action Plan & Remarks CSVs here
    │   ├── Total_Enq/                # Daily "All Status" CSVs (Monthly Source Wise)
    │   └── Not_Followed_90_Days/     # 90-day CSVs (named by branch; also accepted in root)
    ├── Master_Files/                 # Self-contained: ALL 11 permanent TEMPLATE_* workbooks
    │   ├── TEMPLATE_ACTION_PLAN.xlsx
    │   ├── TEMPLATE_REMARKS.xlsx
    │   ├── TEMPLATE_ETC_1_HARDOI.xlsx ... TEMPLATE_ETC_7_BILGRAM.xlsx
    │   ├── TEMPLATE_SOURCE_WISE_LIVE.xlsx
    │   └── TEMPLATE_SOURCE_WISE_MONTHLY.xlsx
    └── Ready_To_Send/                # All generated outputs (safe to overwrite/regenerate)
        ├── ALL ETC/                  # Repaired/updated ETC files
        └── Boss_Values_Only/         # Formula-free .xlsx exports (--values-only)
```

**Hard safety invariants:**
- Original files in `ALL ETC\`, root folder, and `Master_Files\` are **never** mutated. Always copy to `Ready_To_Send\` first.
- **NEVER strip formulas from live dashboards or working files** (`SOURCE WISE` `ENQ REPORT SOURCE WISE & RM WIS` `COUNTIFS`, `ENQ` Table, ETC PivotTables). Only raw DMS-imported data rows use plain values (+ real Excel dates), and `--values-only` applies **exclusively** to the separate optional snapshot inside `Ready_To_Send\Boss_Values_Only\`.

`dms_automation.py` resolves all paths relative to `Path(__file__).resolve().parent`, so it works identically from `C:\DMS_Automation\` (office) or `d:\Projects\Antigravity Excel\Maruti office work\DMS_Automation\` (home).

---

## 3. Exact 7 DMS Location Mappings (Verified from Live Files)

| DMS Code (`Dealer Location` / `LOC_CD` / `loc_desc`) | Action Plan & Remarks Tab | Source Wise Monthly Tab | ETC Filename (exact spacing!) | In Source Wise? |
| :--- | :--- | :--- | :--- | :---: |
| `NANAKGANJ-SAL` | `HARDOI` *(Remarks split into TL tabs: `AVNISH`, `DEVVRAT`, `GAURAV`, `SHASHIKANT`)* | `HARDOI` | `1 HARDOI ETC DETAIL.xls` *(alias: `1 org HARDOI ETC DETAIL.xls`)* | Yes |
| `SHAHJAHANPUR ROAD-SAL` | `SHAHABAD` | `SAHABAD` | `2 SHAHABAD  ETC DETAIL.xls` *(double space)* | Yes |
| `SANDILA-SAL` | `SANDILA` | `SANDILA` | `3 SANDILA ETC DETAIL.xls` | Yes |
| `MADHOGANJ-SAL` | `MADHOGANJ` | `MADHOGANJ` | `4 MADHOGANJ  ETC DETAIL.xlsx` *(double space)* | Yes |
| `HARDOI-S(COM)` | `COMMERCIAL` | `None` | `5 COMMERCIAL  ETC DETAIL.xlsx` *(double space)* | **NO (excluded)** |
| `SAWAIJPUR-T` | `SAWAYAJPUR` | `SAWAIJPUR` | `6 SAWAIJPUR  ETC DETAIL.xls` *(double space)* | Yes |
| `BILGRAM-T` | `BILGRAM` | `BILGRAM` | `7 BILGRAM  ETC DETAIL.xls` *(double space)* | Yes |

**Watch the spelling differences:** `SHAHABAD` vs `SAHABAD`, `SAWAYAJPUR` vs `SAWAIJPUR`, and **double spaces** in 5 of the 7 ETC filenames.

---

## 4. DMS Export Fingerprints & Routing Logic

All DMS CSVs download as `SALES.HRD2_<timestamp>.csv` from Oracle Forms (`frmservlet` launched via `dmsconnect.maruti.com`).

| Report Type | Unique Header Fingerprint | Location Column | Routing / Edge Cases |
| :--- | :--- | :--- | :--- |
| **Action Plan** | `ACTION PLANNED` | `LOC_CD` *(has leading space in raw CSV)* | Strip headers; write to `TEMPLATE_ACTION_PLAN.xlsx` → `SRM WISE ACTION PLAN <TODAY>.xlsx` |
| **Action Taken (Remarks)** | `enq_actionactl` | `loc_desc` | Keep duplicate `enq_num` rows (multiple follow-ups/day are valid); split `NANAKGANJ-SAL` by `tl_name` into 4 TL tabs; write to `TEMPLATE_REMARKS.xlsx` → `SRM WISE ACTION PLAN REMARK-<YESTERDAY>.xlsx` |
| **Enquiry Not Followed Up (90 Days)** | `DELAY DAYS` | **None!** | Preferred folder: `DMS_Downloads_Today/Not_Followed_90_Days/` *(also accepted in main folder)*. Match location by keyword in filename (`COMMERCIAL` checked before `HARDOI`!). Split: `DELAY DAYS > 0` → `ENQ NOT FOLLOW UP LAST 90 DAYS`; `DELAY DAYS == 0` → `ENQ NOT FOLLOWED UP TODAY`. |
| **Open Inquiry Analysis** | `Dealer Location` + `Enquiry No.` (76 cols) | `Dealer Location` | Filter `< today` → `ALL OPEN ENQ`; `== yesterday` → `ENQ ON TODAY`. |
| **Total Enq (All Status)** | Identical 76 headers to Open Inquiry | `Dealer Location` | Preferred source: `DMS_Downloads_Today/Total_Enq/`. Fallback heuristic: closed statuses (`INVOICED`, `DROPPED`, `LOST`, `DELIVERED`, `CANCELLED`) or smaller file when 2 exports exist for the same location. |

Windows case-insensitive dedup (`list_unique_csvs`) prevents the old `glob("*.csv") + glob("*.CSV")` duplicate-listing bug.

---

## 5. Critical Bugs Previously Found & Fixed

### A. Shrunk/Corrupted PivotTable `SourceData` in ALL 7 ETC Workbooks
- **Old mistake:** The earlier `step4_etc_reports.py` skipped `PivotTable2, 3, 5, 8` thinking their tabs were empty. **That was backwards.**
- **Actual root cause:** In the original workbooks, the 4 **main enquiry PivotTables** had shrunk/shifted `SourceData` ranges (causing Excel's 4–5 "OK" popups on manual Refresh All):
  - `1 HARDOI`: `PivotTable5` read `'ALL OPEN ENQ'!R2C1:R90C47` (**88** shown vs **746** actual rows!); `PivotTable3` started at **`R3`** (`R3C1:R7C16`, **19** shown vs **405** actual!); `PivotTable2` read `R2C1:R2C44` (**1** vs **27**); `PivotTable8` read `R2C1:R2C16` (**2** vs **30**).
  - `2 SHAHABAD`: `PivotTable5` read `R3C1:R6C47` (4 rows vs 151!).
  - `4 MADHOGANJ`: `PivotTable5` read `R35C1:R35C47` (1 row vs 135!).
  - `PivotTable4` (`TEST DRIVE`) and `PivotTable6` (`CLOSE ETC`) were the genuinely empty tabs on several branches.
- **Fix in `dms_automation.py`:** `fix_and_refresh_all_pivots(wb)` extracts the source sheet name from each PivotTable's `SourceData`, computes `find_sheet_last_bounds(ws, header_row=2)` (last non-blank header in Row 2 so blank trailing columns never break PivotTables; last non-blank row in cols A/B), rebuilds the cache via `wb.PivotCaches().Create(SourceType=1, SourceData=f"'{sheet}'!R2C1:R{last_row}C{last_col}")` + `pt.ChangePivotCache(pc)` + `pt.RefreshTable()`. Empty tabs (`data_rows < 1`) are cleanly skipped.
- **Never remove `ChangePivotCache` or revert to skipping errors silently.**

### B. `pywin32` `TypeError: 'bool' object is not callable`
- Occurs when late-bound `Dispatch` calls `wb.RefreshAll()` on legacy `.xls` workbooks with broken PivotTables.
- Fixed by using `win32.gencache.EnsureDispatch("Excel.Application")` + `pythoncom.CoInitialize()` + individual `pt.RefreshTable()` after fixing `SourceData`.

### C. Date Formatting & Locale Flips
- Writing text `'16-DEC-26'` stored text dates (no `Average`/`Sum` in Excel status bar).
- `openpyxl` path writes `datetime.date` with `number_format = "dd-mmm-yy"`.
- `win32com` path passes **Excel serial integers** (`(d - date(1899, 12, 30)).days`) with `NumberFormat = "dd-mmm-yy"` to eliminate DD/MM vs MM/DD locale flips.

### D. `NOASSIGN` & `HARDOI-S(COM)` in `SOURCE WISE`
- Both `SOURCE WISE LIVE ENQUIRY.xlsx` and `SOURCE WISE THIS MONTH ENQ DEC 26.xlsx` store raw rows in an Excel **Table named `ENQ`** (`A2:BX...`), feeding ~1,770 `COUNTIFS` formulas on `ENQ REPORT SOURCE WISE & RM WIS` (referencing `ENQ!$F:$F` and `ENQ!$O:$O`) plus PivotTables (`DEC TOTAL ENQ MODEL WISE`, `DEC TOTAL ENQ SOURCE`, `DEC TOTAL ENQ`).
- Rule confirmed against Dec 26 data: `HARDOI` tab in Monthly had `867` rows (**20 `NOASSIGN`**), and `ENQ` had `1,499` exact (`867 - 20 + 135 + 267 + 117 + 102 + 31 = 1,499`).
- **Option A Monthly (Dec 27+):** The 6 redundant branch tabs were removed from `TEMPLATE_SOURCE_WISE_MONTHLY.xlsx` (backup saved in `_Archive/old_monthly_6tabs_backup/`). `ENQ` holds all 6 retail branches, accumulates daily directly from `Ready_To_Send/SOURCE WISE THIS MONTH ENQ <MMM YY>.xlsx` (deduped by `(Dealer Location, Enquiry No.)`), accepts any current-month date `< today`, and auto-sorts by `Dealer Location → Enquiry Date → Enquiry No.`.
- **Fixed `ENQ!G1` (`R B ENQ`):** Changed `=COUNTIF(AH:AH,"Replacement Buyer")` (wrongly pointed at `Test Drive Date`) to `=COUNTIF(Y:Y,"Replacement Buyer")` (`Buyer Type`). Live=`263`, Monthly=`259`.
- **ETC & Source Wise visual polish:** Row 1 banners unmerged across all data tabs (prevents Excel scrolling horizontally to the middle on hyperlink jumps), styled dark navy `#1F4E78` with white bold text, full-data `AutoFit` (`min 12 / max 40`), `freeze_panes = A3`, scroll reset to `A1`.
- `dms_automation.py` excludes `HARDOI-S(COM)` AND removes `Team Lead Name` matching `NOASSIGN` / `NO ASSIGN` / `NOTASSIGNED` / `UNASSIGNED` (whitespace-insensitive, uppercase) from `ENQ`, resizes `ListObjects("ENQ")`, and refreshes all PivotTables.

---

## 6. Verified Baseline Snapshot (26-Dec-26 Data, `--fix-existing`)

| Workbook | Verified Counts |
| :--- | :--- |
| `1 HARDOI ETC DETAIL.xls` | Open=`746`, Prev=`27`, NF90=`405`, NFToday=`30`, TD=`0`, Close=`0` |
| `2 SHAHABAD  ETC DETAIL.xls` | Open=`151`, Prev=`2`, NF90=`115`, NFToday=`3`, TD=`0`, Close=`77` |
| `3 SANDILA ETC DETAIL.xls` | Open=`176`, Prev=`10`, NF90=`29`, NFToday=`22`, TD=`128`, Close=`103` |
| `4 MADHOGANJ  ETC DETAIL.xlsx` | Open=`135`, Prev=`6`, NF90=`90`, NFToday=`1`, TD=`0`, Close=`91` |
| `5 COMMERCIAL  ETC DETAIL.xlsx` | Open=`68`, Prev=`3`, NF90=`34`, NFToday=`4`, TD=`0`, Close=`0` |
| `6 SAWAIJPUR  ETC DETAIL.xls` | Open=`83`, Prev=`1`, NF90=`21`, NFToday=`5`, TD=`0`, Close=`0` |
| `7 BILGRAM  ETC DETAIL.xls` | Open=`37`, Prev=`2`, NF90=`7`, NFToday=`3`, TD=`0`, Close=`0` |
| `SOURCE WISE LIVE ENQUIRY.xlsx` | `ENQ`=`1,306` (`A2:$BX$1308`), `0` `NOASSIGN`, `0` `HARDOI-S(COM)` |
| `SOURCE WISE THIS MONTH ENQ DEC 26.xlsx` | `ENQ`=`1,499` (`A2:$BX$1501`), `20` `NOASSIGN` removed from Hardoi, `0` `HARDOI-S(COM)` |

*(Note: ETC `SUMMARY` cell `F2` is a static serial date, NOT `=TODAY()`. `--fix-existing` intentionally leaves `F2` unchanged; normal daily CSV mode updates `F2` to today.)*

---

## 7. Known Gaps / Future Improvements
1. **Month rollover (`SOURCE WISE THIS MONTH ENQ <MMM YY>.xlsx`):** Script searches for the current month's filename (e.g., `JAN 27`). A new blank-data copy of the workbook is needed on the 1st of each month (or add auto-creation from a monthly template).
2. **`Today booking.xlsx`:** Not yet automated; contains model-wise stock tabs (`ALTO K10`…`WAGON R`) where `SE NO`, `CHASIS`, `ENGINE`, `KEY NO` have misapplied Excel date formatting, plus `FORMULA` referencing external workbook `[1]reference!$A$2:$B$126`.
3. **DMS multi-dealer export:** The Oracle Forms `DEALER DETAILS` block shows checkboxes for multiple dealers/cities — worth testing at the office whether all 7 branches can be exported in fewer downloads.
4. **90-day fallback warning:** If only 1 Open Inquiry CSV and 1 unnamed 90-day CSV exist in `DMS_Downloads_Today\`, the script assumes they match **and prints a loud warning** — avoid mixing Hardoi's unnamed 90-day CSV with another branch's Open Inquiry CSV.
5. **CLI modes:**
   - `py dms_automation.py` — Daily CSV run
   - `py dms_automation.py --fix-existing` — Repair all 7 ETC PivotTables & clean/refresh Source Wise (keeps `F2`)
   - `py dms_automation.py --values-only` — Add Excel-2010-safe values-only export to `Ready_To_Send\Boss_Values_Only\`
   - Can combine flags: `py dms_automation.py --values-only` or `--fix-existing --values-only`.

