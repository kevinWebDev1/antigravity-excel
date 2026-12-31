# Excel Mastery — Learning Progress & Mistake Log

**Target Role Readiness:** Computer Operator / Back-Office Executive / Data Analyst / Senior MIS Executive  
**Training Mode:** Strict Practical Interview (Zero hints before attempt → Deep root-cause teaching after attempt)

---

## Module & Drill Tracker

| Module | Workbook | Status | Verified Score | Interview Benchmark |
| :--- | :--- | :--- | :--- | :--- |
| **Date Mastery Drill** *(Side Drill)* | [Date_Mastery_Test.xlsx](file:///d:/Projects/Antigravity%20Excel/Excel_Mastery_Tests/Date_Mastery_Drill/Date_Mastery_Test.xlsx) | **PASS** | `936 / 936` (`01`: `20/20`, `02`: `116/116`, `03`: `800/800`) | 15m |
| **Day 1 — Tab 1 (`01_Data_Hygiene`)** | [Day_01_Test.xlsx](file:///d:/Projects/Antigravity%20Excel/Excel_Mastery_Tests/Day_01_Foundation_And_Referencing/Day_01_Test.xlsx) | **PASS** | `1,800 / 1,800` table cells exact; multi-sort verified; `K2:L6` KPIs exact (`200`, `6,021`, `$1.41M`) | 9m |
| **Day 1 — Tab 2 (`02_Referencing_Matrix`)** | [Day_01_Test.xlsx](file:///d:/Projects/Antigravity%20Excel/Excel_Mastery_Tests/Day_01_Foundation_And_Referencing/Day_01_Test.xlsx) | **PASS** | `235 / 235` (Part A `96/96`, Part B `80/80`, Part C `59/59`) | 8m |
| **Day 1 — Tab 3 (`03_Dynamic_Filter_Stats`)** | [Day_01_Test.xlsx](file:///d:/Projects/Antigravity%20Excel/Excel_Mastery_Tests/Day_01_Foundation_And_Referencing/Day_01_Test.xlsx) | **PASS** | `5 / 5` requirements (`SUBTOTAL`, `A11` freeze, multi-sort, print setup) | 8m |
| **Day 2 — Tab 1 (`01_Lookup_And_Pricing`)** | [Day_02_Test.xlsx](file:///d:/Projects/Antigravity%20Excel/Excel_Mastery_Tests/Day_02_Logic_Lookups_And_Tables/Day_02_Test.xlsx) | **PASS** | `1,980 / 1,980` cells exact (`XLOOKUP` left-lookup, `-1` slab match, `IFERROR`/`Invalid SKU`, `Deal_Status`) | 9m |
| **Day 2 — Tab 2 (`02_Sales_Aggregation`)** | [Day_02_Test.xlsx](file:///d:/Projects/Antigravity%20Excel/Excel_Mastery_Tests/Day_02_Logic_Lookups_And_Tables/Day_02_Test.xlsx) | **PASS** | `tbl_sales` + Part A (`20/20`) + Part B (`5/5`) + Part C (`16/16`) — **100% exact** | 8m |
| **Day 2 — Tab 3 (`03_Payroll_Commission`)** | [Day_02_Test.xlsx](file:///d:/Projects/Antigravity%20Excel/Excel_Mastery_Tests/Day_02_Logic_Lookups_And_Tables/Day_02_Test.xlsx) | **PASS** | `905 / 905` cells (**First-Attempt Pass!** `XLOOKUP -1`, `IF+AND`, `AVERAGEIF`) | 8m |
| **Day 3 — Text, Validation, CF & 2D Lookups** | [Day_03_Test.xlsx](file:///d:/Projects/Antigravity%20Excel/Excel_Mastery_Tests/Day_03_Text_Validation_And_CF/Day_03_Test.xlsx) | **PASS** | Tab 1 `1,400/1,400`; Tab 2 `3/3` DV + `3/3` CF; Tab 3 `640/640` + `3/3` KPIs | 25m |
| **Day 4 — PivotTables, Grouping & Dashboards** | [Day_04_Test.xlsx](file:///d:/Projects/Antigravity%20Excel/Excel_Mastery_Tests/Day_04_PivotTables_And_Dashboards/Day_04_Test.xlsx) | **PASS** *(self-verified at office)* | Completed at office (sync office copy when ready) | 25m |
| **Day 5 — Dynamic Reporting, Modeling & Sensitivity** | [Day_05_Test.xlsx](file:///d:/Projects/Antigravity%20Excel/Excel_Mastery_Tests/Day_05_Dynamic_Arrays_And_Modeling/Day_05_Test.xlsx) | **In Progress** | Tab 1 **PASS** (`21/21` spill + `Q7#`/`R7#` + `U7:U10`); Tab 2 `Discount 220/220` (`H:K`, `N14:N15` fix pending); Tab 3 ELI5 guide added | 25m |
| **Day 6 — Automated Multi-File ETL & Reshaping** | [Day_06_Test.xlsx](file:///d:/Projects/Antigravity%20Excel/Excel_Mastery_Tests/Day_06_Power_Query_ETL/Day_06_Test.xlsx) | **Unlocked / Pending** | Ready (`3` messy monthly CSVs = `300` orders + wide-to-tall targets + check sheet) | 25m |
| **Special Mock — Maruti EDP Practical** | [Maruti_EDP_Interview_Mock.xlsx](file:///d:/Projects/Antigravity%20Excel/Excel_Mastery_Tests/EDP_Mock_Test_Maruti_Suzuki/Maruti_EDP_Interview_Mock.xlsx) | **Tabs 2 & 3 PASS** | Tab 2 **PASS (`2,000/2,000`)**; Tab 3 **PASS (`46/46`)**; Tab 1 `A:I` `2,700/2,700` (`J:K` + CF pending) | 25m |

---

## Skills Mastered
* `UNIQUE(FILTER(...))` to extract clean unique IDs while ignoring blank rows and text dividers.
* Exact-match `VLOOKUP(..., 0)` + `PROPER(TRIM(...))` + `VALUE(...)` to sanitize dirty text/numbers.
* Date diagnosis & conversion (`ISNUMBER` bounds, `INT` to strip timestamps, `DATE(LEFT/MID/RIGHT)`, `TEXTSPLIT`, `YEAR`, `MONTH`, `DAY`, `TEXT`, `EOMONTH(..., 0)`, `NETWORKDAYS` with locked `$L$5:$L$10` holidays).
* Mixed, Absolute, and Expanding cell referencing (`$B8`, `C$7`, `$B$5`, `=$B$23*(1+B$25)^$A26`, `=SUM($B$42:B42)`).
* Filter-aware reporting with `SUBTOTAL(3/9/1/4/5, ...)`, proper Freeze Panes (`A11`), Multi-level Sort, and Print Setup.

---

## Recurring Traps & Lessons Learned (Review Before Every Test)

| # | Where You Got Stuck | Root Cause | Permanent Rule to Remember |
| :--- | :--- | :--- | :--- |
| 1 | `UNIQUE` spilled `0` and batch divider text | `UNIQUE` treats blanks as `0` and headers/dividers as valid strings | Always `FILTER` out clutter *before* `UNIQUE`. |
| 2 | `VLOOKUP` pulled wrong customers/dates | Omitted 4th argument (`0`), defaulting to approximate match on unsorted IDs | **Always write `,0` (or `,FALSE`)** for ID/text lookups. |
| 3 | `DMY` Text-to-Columns flipped valid dates (`Jan 11` → `Nov 1`) | Text-to-Columns ignores AutoFilter hidden rows and re-parses US-formatted dates backwards | Never mix valid dates and `DD/MM/YYYY` text in Text-to-Columns; sort first or use `IF(ISNUMBER(d), ...)` formula. |
| 4 | Green triangle ignored `Ctrl+1` Number Format | Formatting only changes appearance; text `'364.98'` stays text | Convert text-to-number first (`VALUE` or Text-to-Columns `General`), *then* format. |
| 5 | `DATEVALUE` returned `#VALUE!` on real dates | `DATEVALUE` only accepts text, not Excel date serial numbers | Always check `ISNUMBER(cell)` before calling `DATEVALUE`. |
| 6 | `EOMONTH(E25, C25)` returned wrong month | Treated 2nd arg as month number instead of month offset | `EOMONTH(date, 0)` = end of *current* month (`0` = zero months shift). |
| 7 | Multiplying `%` by `*100` (`14` in `%`-formatted cell = `1400%`) | Treated Excel `%` cells like raw `0–100` numbers | Never multiply by `100`; store decimals (`0.135`) and let `%` format display `13.5%`. |
| 8 | `SUM`/`AVERAGE`/`ROWS` didn't change under AutoFilter | Standard aggregates include hidden/filtered rows | Use `SUBTOTAL` (`3`, `9`, `1`, `4`, `5`) for filter-responsive dashboards. |
| 9 | Freeze Panes at `I11` locked columns `A:H` too | Freeze Panes locks everything *above and left* of the selected cell | To freeze rows `1–10` only, click **`A11`**, never `I11`. |
| 10 | Subtracted Tax & applied Discount *after* Tax (`(H5-I5)*(1-G5)`) | Wrong invoice/GST calculation sequence | **Always:** `Net = Units*Price*(1-Disc)` → `Tax = Net*Tax%` → `Total = Net + Tax`. |
| 11 | `Overdue Total (₹)` used `COUNTIF` (`49`); `Electronics Share %` summed `Unit_Price` (`D`) | Didn't check label unit (`₹` vs Count) or sum column | Always match formula to label (`Total (₹)` = `SUMIF/SUMIFS`) and sum **total** column (`J`), not unit price (`D`). |

---

## Upcoming Curriculum Roadmap
1. **Day 1 (Finish `01_Cleaned_Data`):** Data Hygiene & Cell Referencing
2. **Day 2:** Excel Tables (`Ctrl+T`), `IF`/`IFS`/`AND`/`OR`/`IFERROR`, `SUMIFS`/`COUNTIFS`/`AVERAGEIFS`, `XLOOKUP` vs `INDEX+MATCH`
3. **Day 3:** Text & Advanced Cleaning (`TEXTSPLIT`, `TEXTJOIN`, `FIND`/`SEARCH`, `SUBSTITUTE`), Data Validation, Conditional Formatting Formulas
4. **Day 4:** PivotTables, Calculated Fields, `% of Total`, Grouping, Slicers & Executive Dashboards
5. **Day 5:** Dynamic Arrays (`FILTER`, `SORT`, `SORTBY`, `UNIQUE`, `LET`), Goal Seek & Sensitivity Data Tables
6. **Day 6+:** Power Query (ETL, Unpivot, Merges), Power Pivot (Star Schema & DAX), and VBA/Macro Automation

