# Module 5 (Day 5) — Dynamic Reporting, Clean Modeling & Sensitivity Analysis

- **Workbook:** [Day_05_Test.xlsx](file:///d:/Projects/Antigravity%20Excel/Excel_Mastery_Tests/Day_05_Dynamic_Arrays_And_Modeling/Day_05_Test.xlsx)
- **Daily Practice Allocation:** 60 minutes
- **Live Interview Benchmark:** 25 minutes total

## Business Deliverables
1. **`01_Dynamic_Reporting`** *(250 orders | Interview Benchmark: 9m)*
   - Driven by yellow input cells **`K3` (Region)** and **`K4` (Min Net Revenue)**:
     - **Block A (`K7:O...`):** Live list of matching orders sorted highest-to-lowest by `Net_Revenue`.
     - **Block B (`Q7:R...`):** Live sorted **unique** list of active Sales Reps in that Region + their total Region revenue.
     - **Block C (`U7:U10`):** 4 live summary KPIs for the filtered slice (Matching Orders, Total Filtered Revenue, Avg Deal Size, Top Rep in Region).
   - Must automatically update whenever `K3` or `K4` changes (no manual copy-paste or manual filter).

2. **`02_Clean_Formula_Modeling`** *(220 order lines | Interview Benchmark: 8m)*
   - Populate **`G5:K224`** with clean, reusable formulas (`Discount_Pct` from `M5:N9` slabs, `Net_Revenue`, `Tax_INR` [18% Electronics/Accessories, else 12%], `Total_Invoice`, `Priority_Flag` [`"VIP"` if Total >= ₹50,000 & Paid, `"Follow-Up"` if Overdue, else `"Standard"`]).
   - Populate the 5 summary KPIs in **`N12:N16`**.

3. **`03_Sensitivity_And_Target`** *(GM Decision Model | Interview Benchmark: 8m)*
   - **Part A (`C12:C16`):** Complete monthly Profit Statement from assumptions `C4:C9`.
   - **Part B (`F5:G7`):** Find exact monthly Units needed for **Break-Even (`₹0`)**, **Target Profit (`₹5L`)**, and **Stretch Target (`₹10L`)** Net Profit, with verification check in Column `G`.
   - **Part C (`F12:K18`):** Build the 2-way **Net Profit After Tax** matrix across Selling Price (`E12:E18`) × Monthly Units (`F11:K11`). Highlight Profit **Green** and Loss **Red**.

---

## Easy Hinglish Instructions (Asaan Hindi Guide)
*(Practice: 60 min | Interview Limit: 25 min | Green cells me koi answer haath se mat likho aur manually filter/copy-paste mat karo — sab automatic update hona chahiye.)*

1. **`01_Dynamic_Reporting` *(9 min)*:** Yellow cells **`K3` (Region)** aur **`K4` (Min Revenue)** ke hisaab se automatic live report banao. **Block A (`K7:O...`)** me matching orders highest-to-lowest revenue sort karke dikhao. **Block B (`Q7:R...`)** me us Region ke unique active Reps (A–Z) + unka revenue dikhao. **Block C (`U7:U10`)** ke 4 KPIs bhi `K3`/`K4` badalne par apne aap update hon.
2. **`02_Clean_Formula_Modeling` *(8 min)*:** 220 order lines (`A5:F224`) ke liye `G5:K224` bharo: `M5:N9` slab se `Discount_Pct`, `Net_Revenue`, `Tax_INR` (Electronics/Accessories pe 18%, baaki 12%), `Total_Invoice`, aur `Priority_Flag` (`VIP` agar Total >= 50,000 aur Paid; `Follow-Up` agar Overdue; warna `Standard`). `N12:N16` ke 5 summary KPIs bhi bharo.
3. **`03_Sensitivity_And_Target` *(8 min)*:** `C12:C16` me Profit Statement bharo. Fir `F5:F7` me exact Units nikaalo jisse Net Profit `₹0` (Break-Even), `₹5,00,000`, aur `₹10,00,000` aaye (`G5:G7` me check). Aakhir me `F12:K18` me 7 Prices × 6 Volumes ka 2-way Net Profit grid banao (Profit = Green, Loss = Red).

