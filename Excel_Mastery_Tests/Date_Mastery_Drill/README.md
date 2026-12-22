# Date Mastery Drill — Every Format & Calculation

- **Workbook:** [Date_Mastery_Test.xlsx](file:///d:/Projects/Antigravity%20Excel/Excel_Mastery_Tests/Date_Mastery_Drill/Date_Mastery_Test.xlsx)
- **Practice Time:** 35 minutes | **Interview Benchmark:** 15 minutes

## Tabs
1. **`01_Diagnose_And_Convert`** — 20 edge-case date inputs (real dates in multiple formats, raw serials, `DD/MM/YYYY` slash strings, ISO/month text, extra spaces, `YYYYMMDD`, and timestamps). Diagnose numeric vs text in Col `C` and output clean `yyyy-mm-dd` dates in Col `D`.
2. **`02_Build_And_Extract`** — Extract Year, Month #, Short Month Name, Weekday Name, Day #, Quarter (`Q1`–`Q4`) from true dates, and rebuild true dates + month-end dates from split ERP columns.
3. **`03_Date_Math_160Rows`** — 160-row Accounts Payable table: calculate Due Date, Issue Month-End, Working Days to Pay (excluding weekends & `L5:L10` holidays), Days Overdue (minimum `0`), and `YYYY-MM` Period Label.

---

## Easy Hinglish Instructions (Asaan Hindi Guide)
*(Practice: 35 min | Interview Limit: 15 min | Green cells me koi answer haath se mat likhna — formula ya sahi conversion use karo.)*

1. **`01_Diagnose_And_Convert`:** Isme 20 alag-alag tarah ki dates di hain (kuch asli dates hain, kuch text, kuch slash `DD/MM/YYYY`, kuch spaces ke saath, aur kuch me time bhi juda hai). **Column `C`** me batana hai ki raw cell pehle se numeric/asli date hai (`TRUE`) ya text (`FALSE`). **Column `D`** me saaf asli date `yyyy-mm-dd` format me nikaalni hai (bina extra time ke).
2. **`02_Build_And_Extract`:** Asli dates se **Year, Month #, Short Month Name, Weekday Name, Day # aur Quarter (`Q1`–`Q4`)** alag-alag nikaalo. Part B me alag-alag ERP columns (`Year / Month / Day`) ko jodkar wapas asli date aur us mahine ki last date banao.
3. **`03_Date_Math_160Rows`:** 160 rows ke payment ledger me nikaalo: **Due Date**, **Issue Month-End date**, **Working Days to Pay** (weekends aur `L5:L10` holidays chhodkar), **Days Overdue** (kam se kam `0`, negative nahi), aur **`YYYY-MM` Period Label**.

