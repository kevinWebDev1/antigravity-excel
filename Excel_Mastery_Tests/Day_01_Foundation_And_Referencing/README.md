# Module 1 (Day 1) — Data Hygiene, Cell Referencing & Dynamic Reporting

- **Workbook:** [Day_01_Test.xlsx](file:///d:/Projects/Antigravity%20Excel/Excel_Mastery_Tests/Day_01_Foundation_And_Referencing/Day_01_Test.xlsx)
- **Daily Practice Allocation:** 60 minutes
- **Live Interview Benchmark:** 25 minutes total

## Business Requirements

1. **`01_Data_Hygiene`** *(Interview Benchmark: 9m)*
   - Output sheet: `01_Cleaned_Data` (`A1:I201` — 200 unique orders + 1 header row).
   - Remove structural interruptions (spacer columns, blank rows, batch dividers) and duplicate `Order_ID`s.
   - Standardize text fields (`Customer_Name`, `Region`, `Category`), convert all dates to true calendar dates (`yyyy-mm-dd`), and ensure `Units`, `Unit_Price`, and `Discount_Pct` are numeric.
   - Calculate `Net_Revenue` in Column `I`, sort chronologically (tie-break by highest `Net_Revenue`), and populate summary metrics in `K2:L6`.

2. **`02_Referencing_Matrix`** *(Interview Benchmark: 8m)*
   - One master formula per target block/column, entered in the top-left green cell and copied across the full range.
   - **Part A (`C8:J19`):** Final tax-inclusive customer price per product tier and discount tier.
   - **Part B (`B26:H35` & `I26:I35`):** Compounded portfolio value at each year/rate, plus `%` gain of the 18% scenario over the 4% scenario.
   - **Part C (`C42:E61`):** Cumulative revenue to date, share of 20-month total, and month-over-month `%` change (`E43:E61`).

3. **`03_Dynamic_Filter_Stats`** *(Interview Benchmark: 8m)*
   - Populate `Quota_Attainment` (`I11:I260`).
   - Populate `C4:C8` so every KPI reflects only rows remaining visible under active filters.
   - Lock top 10 rows during scroll, enable filtering on Row 10, sort `Region` (A–Z) then `Revenue` (High–Low), and configure print layout (Landscape, 1 page wide, repeat Row 10).

---

## Easy Hinglish Instructions (Asaan Hindi Guide)
*(Practice: 60 min | Interview Limit: 25 min | Calculation wale cells me koi number haath se mat likho.)*

1. **`01_Data_Hygiene` *(9 min)*:** Raw data ko saaf karke **`01_Cleaned_Data`** sheet me (`A1:I201`, 200 unique orders + header) rakho. Beech ke khali rows, divider rows, extra blank columns aur duplicate `Order_ID` hatao. Text (`Customer_Name`, `Region`, `Category`) saaf karo, dates ko asli date (`yyyy-mm-dd`) banao, aur numbers (`Units`, `Unit_Price`, `Discount_Pct`) ko asli number me badlo. Column `I` me `Net_Revenue` nikaalo, date ke hisaab se sort karo (same date ho to zyada revenue upar), aur `K2:L6` summary bharo.
2. **`02_Referencing_Matrix` *(8 min)*:** Har block/column me sirf **ek master formula** upar-baaye (top-left) green cell me lagao aur poore range me copy/drag karo — ek-ek cell alag se edit mat karna. **Part A (`C8:J19`)** tax sahit final customer price; **Part B (`B26:I35`)** compound portfolio value aur `18% vs 4%` gain `%`; **Part C (`C42:E61`)** cumulative revenue, total ka `% share`, aur pichhle mahine se `%` change (`E43:E61`).
3. **`03_Dynamic_Filter_Stats` *(8 min)*:** `I11:I260` me `Quota_Attainment` nikaalo. `C4:C8` ke KPIs aise banao ki jab filter lagao to **sirf dikh rahi (visible) rows** ka hi result dikhe. Upar ki 10 rows scroll karte waqt lock rakho, Row 10 pe filter lagao, `Region` (A–Z) fir `Revenue` (High–Low) sort karo, aur Print Setup (Landscape, 1 page wide, har page pe Row 10 repeat) set karo.
