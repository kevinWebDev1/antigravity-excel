# Maruti DMS Daily Automation — Simple User Guide

This folder automates your daily Maruti Suzuki DMS (`dmsconnect.maruti.com` / `sales.hrd2`) Excel reports — **without touching or overwriting your original files.**

---

## 1. Folder Map (What Goes Where)

```text
Maruti office work\
├── ALL ETC\                          ← Your original 7 ETC files (safe, never touched)
├── SOURCE WISE LIVE ENQUIRY.xlsx     ← Your original Live file (safe)
├── SOURCE WISE THIS MONTH ENQ DEC 26.xlsx ← Your original Monthly file (safe)
├── Today booking.xlsx                ← Stock/booking workbook (not automated yet)
└── DMS_Automation\
    ├── dms_automation.py             ← Main script (does all the work)
    ├── Run_DMS_Automation.bat        ← Double-click this to run!
    ├── DMS_Downloads_Today\          ← Drop Open Inquiry, Action Plan & Remarks CSVs here
    │   ├── Total_Enq\                ← Drop daily "All Status" CSVs here (for Monthly file)
    │   └── Not_Followed_90_Days\     ← Drop 90-day CSVs here (named HARDOI, SHAHABAD, etc.)
    ├── Master_Files\                 ← All 11 permanent templates (keep safe, don't delete)
    │   ├── TEMPLATE_ACTION_PLAN.xlsx
    │   ├── TEMPLATE_REMARKS.xlsx
    │   ├── TEMPLATE_ETC_1_HARDOI.xlsx … TEMPLATE_ETC_7_BILGRAM.xlsx
    │   ├── TEMPLATE_SOURCE_WISE_LIVE.xlsx
    │   └── TEMPLATE_SOURCE_WISE_MONTHLY.xlsx
    └── Ready_To_Send\                ← Fresh updated output files appear here!
        ├── ALL ETC\                  ← Updated 7 ETC reports
        └── Boss_Values_Only\         ← Formula-free copies for Excel 2010 (option 3)
└── _Archive\                         ← Old step1–step4 scripts & clutter (safe backup)
```

> **Important:** Your `Master_Files\` templates and original files are **never modified**. Every updated report is saved inside `DMS_Automation\Ready_To_Send\`.

---

## 2. Daily Morning Checklist (5 Minutes Total)

### Step 1: Close Excel & Empty Yesterday's CSVs
1. Close any open Excel files inside `Ready_To_Send\`.
2. Delete yesterday's CSV files from:
   - `DMS_Automation\DMS_Downloads_Today\`
   - `DMS_Automation\DMS_Downloads_Today\Total_Enq\`
   - `DMS_Automation\DMS_Downloads_Today\Not_Followed_90_Days\`

### Step 2: Download Today's CSVs from DMS
For each location (**Hardoi, Shahabad, Sandila, Madhoganj, Hardoi Commercial, Sawaijpur, Bilgram**):

| DMS Menu | Settings | Where to Save the CSV |
| :--- | :--- | :--- |
| **Pre-sales → Reports → Open Inquiry Analysis** | Followup Status: `All Open Inquiry (With Order Status)`, Format: `EXCEL` | `DMS_Downloads_Today\` |
| **Pre-sales → Reports → Open Inquiry Analysis** *(6 locations, skip Commercial)* | Followup Status: `All Status`, Yesterday's date (`From` & `To`), Format: `EXCEL` | `DMS_Downloads_Today\Total_Enq\` |
| **Pre-sales → Reports → Enquiry Not Followed Up** | Number Of Days: `90`, Format: `EXCEL`, **Type location name in `File Name` box!** *(e.g. `HARDOI`, `SHAHABAD`, `SANDILA`, `MADHOGANJ`, `COMMERCIAL`, `SAWAIJPUR`, `BILGRAM`)* | `DMS_Downloads_Today\Not_Followed_90_Days\` |
| **Pre-sales → Reports → Action Planned Schedule** | Date: **Today**, Report Type: `Action Plan`, Format: `EXCEL` | `DMS_Downloads_Today\` |
| **Pre-sales → Reports → Action Planned Schedule** | Date: **Yesterday**, Report Type: `Action Taken`, Format: `EXCEL` | `DMS_Downloads_Today\` |

> **Why type the location name for the 90-day CSV?**
> That CSV does **not** have a location column inside it. Typing `HARDOI`, `SHAHABAD`, etc. in the DMS **`File Name`** box lets the script automatically send it to the exact right ETC file.

### Step 3: Double-Click `Run_DMS_Automation.bat`
You will see a menu with 3 options:
- **`1`** *(Daily use)* — Reads all CSVs in `DMS_Downloads_Today\` and updates:
  - All matching **ETC** workbooks (sets `SUMMARY` date `F2` to **today**, refreshes & fixes all PivotTables)
  - **`SRM WISE ACTION PLAN [TODAY].xlsx`**
  - **`SRM WISE ACTION PLAN REMARK-[YESTERDAY].xlsx`** (Hardoi split into `AVNISH`, `DEVVRAT`, `GAURAV`, `SHASHIKANT`)
  - **`SOURCE WISE LIVE ENQUIRY.xlsx`** & **`SOURCE WISE THIS MONTH ENQ [MONTH].xlsx`** (excludes `HARDOI-S(COM)` and removes `NOASSIGN` rows from `ENQ`)
- **`2`** *(Repair only)* — Fixes broken PivotTable ranges on all 7 existing ETC files and cleans/refreshes both Source Wise files **without** changing the `F2` date.
- **`3`** *(Repair + Boss copies)* — Same as `2`, plus saves **formula-free Excel 2010-safe copies** inside `Ready_To_Send\Boss_Values_Only\`.

---

## 3. How to Manually Verify Everything (Zero Confusion!)

Always open the files inside **`DMS_Automation\Ready_To_Send\`** (not the old originals outside!).

### A. Check Any ETC Report (`Ready_To_Send\ALL ETC\...`)
1. **Check the date:** On `SUMMARY`, cell **`F2`** should show **today's date** (e.g., `27-Dec-26`). *(Option `2` keeps the old date on purpose because no new CSV was loaded.)*
2. **Check `ALL OPEN ENQ` Grand Total matches the data tab:**
   - Look at **Grand Total** at the bottom of the first PivotTable (`ALL OPEN ENQ DMS`, columns `A:B`).
   - Switch to the `ALL OPEN ENQ` tab, click column `B` (`Enquiry No.`) header — wait, don't include Row 1 & Row 2! Or scroll to the bottom: `Last Row Number − 2` = real data rows.
   - **Example (Hardoi 26-Dec):** Last row is `748`, minus 2 header/banner rows = **`746`**, and `SUMMARY` Grand Total is **`746`**. *(If they ever don't match, click inside the PivotTable → **PivotTable Analyze → Change Data Source** and check it starts at `A2` and reaches the last row!)*
3. **Check `ENQ ON TODAY`:**
   - Click inside column `C` (`Enquiry Date`) on `ENQ ON TODAY` — every date should be **yesterday's date only**.
   - Its count should match the `ENQ ON PREVIOUS DMS` PivotTable Grand Total on `SUMMARY`.
4. **Check 90-day split:**
   - On **`ENQ NOT FOLLOW UP LAST 90 DAYS`** *(auto-renamed from legacy `50 DAYS` in output copies, with `SUMMARY` click link fixed)*: scroll to column `R` (`DELAY DAYS`) — every number should be **greater than `0`**.
   - On `ENQ NOT FOLLOWED UP TODAY`: every `DELAY DAYS` should be **`0`**.
   - Both row counts (`Last Row − 2`) must match their PivotTable Grand Totals on `SUMMARY`.
5. **Blank PivotTables are OK only if the tab is empty:**
   - If `TEST DRIVE` or `CLOSE ETC` only has Row 1 & Row 2 (no data), its PivotTable showing `(blank)` is normal.

### B. Check Source Wise Live & This Month
1. Open **`ENQ`** tab → turn on AutoFilter (`Ctrl + Shift + L`) → click dropdown on **`Team Lead Name`** (Column `D`):
   - **`NOASSIGN`** must **NOT** be in the list.
2. Click dropdown on **`Dealer Location`** (Column `A`):
   - **`HARDOI-S(COM)`** must **NOT** be in the list. Only the 6 retail locations should appear.
3. Click any cell in `ENQ` → look at the **Table Design** tab at the top → click **Resize Table** → confirm it covers `A2:$BX$<last row>`.
4. Switch to **`ENQ REPORT SOURCE WISE & RM WIS`** → check there are **zero `#REF!`, `#VALUE!`, or `#N/A`** errors.
5. Switch to **`DEC TOTAL ENQ...`** PivotTable → confirm Grand Total equals `ENQ` row count (`Last Row − 2`).

### C. Check Action Plan & Remarks
1. **Filename date:**
   - Action Plan filename = **today's date** (`SRM WISE ACTION PLAN 27-DEC-26.xlsx`)
   - Remarks filename = **yesterday's date** (`SRM WISE ACTION PLAN REMARK-26-DEC-26.xlsx`)
2. **Real Excel dates (not text!):**
   - Select the `ENQ_DATE` / `enq_date` column (values only).
   - Look at Excel's bottom-right status bar: you should see **`Average`**, **`Count`**, and **`Sum`** (not just `Count`). That proves Excel treats them as real dates for sorting & filtering.
3. **Hardoi 4 TL tabs in Remarks:**
   - `AVNISH` + `DEVVRAT` + `GAURAV` + `SHASHIKANT` row counts should add up to the total rows in Hardoi's Action Taken CSV.
4. **Duplicate `enq_num` in Remarks is normal:**
   - If one customer had 2–3 follow-ups in one day (e.g. `Hot`, `Order`, `Hot`), DMS exports all of them. The script keeps every row just like your original file.

### D. Check Boss Excel-2010 Copies (Option 3)
1. Open any file inside `Ready_To_Send\Boss_Values_Only\`.
2. Click a cell on the `ENQ REPORT...` sheet → look at the formula bar: you should see a **plain number** (like `14`), **not** `=COUNTIFS(...)`. That confirms it's 100% safe for Excel 2010 with zero formula errors.

---

## 4. Quick Troubleshooting

| Problem | Fix |
| :--- | :--- |
| **`Permission denied` / file won't save** | Close the Excel file inside `Ready_To_Send\` and run again. |
| **Excel gets stuck in background** | Open Command Prompt and run `taskkill /f /im excel.exe`, then re-run. |
| **90-day data landed on the wrong branch** | Rename the CSV to include the branch name (e.g., `HARDOI_90.csv`) before running. |
| **Monthly file says `SOURCE WISE THIS MONTH ENQ JAN 27.xlsx` missing** | At the start of a new month, make a clean copy of the template and rename it with the new month (`JAN 27`, `FEB 27`, etc.). |
| **`'py' is not recognized`** | `Run_DMS_Automation.bat` automatically tries `python` if `py` isn't found. |
| **Wrong date in filename or `F2`** | The script uses your Windows PC date. Check the clock in the bottom-right corner of Windows. |

---

## 5. Setting Up on the Office PC
1. Make sure **Python 3.11+** is installed (`py --version` in CMD).
2. Ensure these 2 libraries are installed (`pandas` is **not** required anymore!):
   ```dos
   py -m pip install openpyxl pywin32
   ```
3. Copy `dms_automation.py` and `Run_DMS_Automation.bat` into `C:\DMS_Automation\`.
4. `Master_Files\` already contains **all 11 permanent `TEMPLATE_*` files** — so you can literally copy the single `DMS_Automation\` folder straight to `C:\DMS_Automation\` at the office!
5. Double-click **`Run_DMS_Automation.bat`**!

