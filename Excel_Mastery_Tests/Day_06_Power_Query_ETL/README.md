# Module 6 (Day 6) — Automated Multi-File Cleaning & Data Reshaping (ETL)

- **Workbook:** [Day_06_Test.xlsx](file:///d:/Projects/Antigravity%20Excel/Excel_Mastery_Tests/Day_06_Power_Query_ETL/Day_06_Test.xlsx)
- **Raw Input Folder:** `raw_exports\` (`Oct_2026_Orders.csv`, `Nov_2026_Orders.csv`, `Dec_2026_Orders.csv` — `300` unique orders + duplicates + blank spacer rows + `2` unknown SKUs)
- **Daily Practice Allocation:** 60 minutes | **Live Interview Benchmark:** 25 minutes total

## Crystal-Clear Deliverables
1. **`Clean_Orders`** *(12 min)* — Combine all 3 monthly CSVs from `raw_exports\` into ONE clean refreshable table (`300` unique `Order_ID`s, zero blank rows, zero duplicates). Fix mixed dates (`DD/MM/YYYY`, `YYYY-MM-DD`, `DD-MMM-YYYY`) → true `yyyy-mm-dd` dates, clean `Branch` spacing & Title Case (`"Hardoi Main"`), convert `Discount_INR` text (`"₹500"`) → number, bring in `01_Product_Master` details (unknown SKUs → `"Check Master"`), and calculate **`Net_Revenue = (Units × List_Price_INR) - Discount_INR`**.
2. **`Clean_Targets`** *(6 min)* — Reshape `02_Monthly_Targets_Wide` (`6` Branches × `6` Months across columns) into a clean vertical 3-column table (`36` data rows + header): **`Branch | Month | Target_INR`**.
   - *Example:* `Hardoi Main | Jul-26 | 420000`
3. **`03_Summary_Check`** *(7 min)* — Complete the verification checklist (`B4:B8` — should confirm `300` orders, `2` missing SKUs, `36` reshaped target rows) and Branch-wise `Net Revenue (Oct–Dec)` + `Total Target (Jul–Dec)` (`B12:C17`).

---

## Easy Hinglish Guide (Bilkul Asaan — Step by Step)
1. **`Clean_Orders`:** `raw_exports\` folder me 3 CSV files hain (`Oct`, `Nov`, `Dec`). Teeno ko jodkar **ek saaf automatic table** banao jisme **exact `300` unique `Order_ID`s** hon (khali rows aur duplicates hatao). Dates teeno files me alag style ki hain — sabko asli date (`yyyy-mm-dd`) banao. `Branch` ka extra space hatao aur Title Case karo (`"Hardoi Main"`). `Discount_INR` text (`"₹500"`) ko number banao. `01_Product_Master` se details jodo (2 unknown SKUs pe `"Check Master"` dikhao). Fir **`Net_Revenue = (Units × List_Price_INR) - Discount_INR`** nikaalo.
2. **`Clean_Targets`:** `02_Monthly_Targets_Wide` me mahine columns me faile hue hain. Isko **lamba (tall) 3-column table** banao: **`Branch | Month | Target_INR`** (total `36` rows + 1 header).
3. **`03_Summary_Check`:** Green cells bharo — total `300` orders, `2` missing SKUs, `36` target rows, aur har Branch ka revenue aur target!

