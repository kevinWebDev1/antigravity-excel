# Module 2 (Day 2) — Lookups, Multi-Criteria Logic & Conditional Aggregation

- **Workbook:** [Day_02_Test.xlsx](file:///d:/Projects/Antigravity%20Excel/Excel_Mastery_Tests/Day_02_Logic_Lookups_And_Tables/Day_02_Test.xlsx)
- **Daily Practice Allocation:** 60 minutes
- **Live Interview Benchmark:** 25 minutes total

## Tabs & Business Objectives
1. **`01_Lookup_And_Pricing`** *(220 order lines | Interview Benchmark: 9m)*
   - Exact SKU lookup, **left-direction lookup** (`Product_Name` sits left of `SKU_Code` in the catalog), missing-SKU handling (`"Invalid SKU"`), quantity slab discount lookup, margins, and multi-condition `Deal_Status`.
2. **`02_Sales_Aggregation`** *(240 transactions | Interview Benchmark: 8m)*
   - Convert `A4:G244` into an Excel Table (`tbl_Sales`), build the 4×4 Region × Category matrix with **one master formula**, compute 5 multi-condition business KPIs, and calculate Category `%` share within each Region.
3. **`03_Payroll_Commission`** *(180 reps | Interview Benchmark: 8m)*
   - Slab-based commission rates, clawback disqualification (`Returns_Pct > 8%` or `Compliance_Pass = "No"`), bonus flags, and 5 payroll summary KPIs.

---

## Easy Hinglish Instructions (Asaan Hindi Guide)
*(Practice: 60 min | Interview Limit: 25 min | Formula drag karte waqt ranges sahi se lock `$` rakho.)*

1. **`01_Lookup_And_Pricing` *(9 min)*:** 220 order lines ke liye catalog se `Product_Name` (**dhyan do: Product Name SKU ke LEFT side me hai!**), Category, Unit Cost aur List Price nikaalo. Jo SKU catalog me nahi mile (4 invalid SKUs), wahan error nahi balki **`"Invalid SKU"`** dikhna chahiye. Quantity slab se discount `%`, Net Sales, Gross Margin (`$` aur `%`), aur multi-condition `Deal_Status` nikaalo.
2. **`02_Sales_Aggregation` *(8 min)*:** `A4:G244` ko Excel Table **`tbl_Sales`** me badlo. **Ek hi master formula** se 4×4 `Region × Category` revenue matrix banao, 5 business KPIs nikaalo, aur har Region ke andar Category ka `% share` calculate karo.
3. **`03_Payroll_Commission` *(8 min)*:** 180 reps ke liye sales slab se commission rate nikaalo. Agar `Returns_Pct > 8%` ya `Compliance_Pass = "No"` ho to payout disqualify hoga. Bonus flags aur 5 summary KPIs bhi calculate karo.

