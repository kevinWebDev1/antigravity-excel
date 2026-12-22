# Maruti Suzuki Dealership EDP — Timed Mock Practical Test

- **Workbook:** [Maruti_EDP_Interview_Mock.xlsx](file:///d:/Projects/Antigravity%20Excel/Excel_Mastery_Tests/EDP_Mock_Test_Maruti_Suzuki/Maruti_EDP_Interview_Mock.xlsx)
- **Strict Interview Timer:** **25 Minutes Total** (Zero Hints)

## Tabs & Time Splits
1. **`01_DMS_Raw_Dump`** *(Target: 10 min)* — Clean 300 unique DMS bookings into `01_Clean_Bookings` (remove 6 duplicates & 4 blank rows, trim/Proper Case Branch & Model, extract 10-digit phones, fix mixed dates, convert INR text, calculate `Net_Billing_INR` & `Delivery_TAT_Days`, apply 2 Conditional Formatting rules).
2. **`02_Billing_Reconciliation`** *(Target: 8 min)* — Reconcile 250 retail invoices (left-lookup Model Master, handle 3 invalid codes as `'Check Master'`, calculate 4.5% Insurance, On-Road Price, Balance Due, and slab-based Executive Incentive).
3. **`03_Dealer_MIS_Summary`** *(Target: 7 min)* — Build Branch × Model Retail Units & Net Billing matrices (`Status = "Retail"` only) + 6 Showroom GM KPIs over 300 bookings.

---

## Easy Hinglish Instructions (Asaan Hindi Guide)
*(Strict Timer: **25 Minutes Total** — stopwatch lagakar shuru karo! Koi shortcut ya hardcode nahi.)*

1. **`01_DMS_Raw_Dump` *(10 min)*:** 300 unique DMS bookings saaf karke **`01_Clean_Bookings`** sheet me lao (6 duplicates aur khali rows hatao). Branch aur Model ke extra spaces saaf karke Title Case me lao, phone number ko sirf 10 digits banao, mixed dates ko `yyyy-mm-dd` karo, Price/Discount text ko INR number me badlo. **`Net_Billing_INR`** aur **`Delivery_TAT_Days`** (deliver nahi hua ho to `"Pending"`) nikaalo. 2 color-highlight rules lagao: Cancelled rows = **Light Red**, Discount > 35,000 = **Light Yellow**.
2. **`02_Billing_Reconciliation` *(8 min)*:** 250 retail invoices check karo. Master (`M5:Q13`) se **`Model_Name` (jo Model_Code ke LEFT side me hai!)**, `Fuel_Type`, `Ex_Showroom_INR` aur `RTO_Tax_%` nikaalo. 3 unknown codes pe error nahi balki **`"Check Master"`** dikhna chahiye. Fir 4.5% Insurance, `On_Road_Price_INR`, `Balance_Due_INR`, aur `M16:N20` slab se `Exec_Incentive_INR` calculate karo.
3. **`03_Dealer_MIS_Summary` *(7 min)*:** Sirf **`Status = "Retail"`** wali gaadiyon ke liye Branch × Model **Retail Units (`L6:P9`)** aur **Net Billing (`L14:P17`)** tables bharo. Saath me `M21:M26` ke 6 Showroom GM KPIs nikaalo.

