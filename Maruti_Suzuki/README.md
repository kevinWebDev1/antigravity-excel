# Maruti Suzuki — Showroom Sales EDP & DMS Mastery

**Role Focus:** Showroom Sales EDP (Electronic Data Processing / DMS Operator)  
**Status:** Active (On the Job)

---

## Folder Structure

* `README.md` — Roadmap, daily EDP checklist, and golden rules
* `Module_00_Car_Basics_and_Model_Code_Decoder.md` — Beginner car basics (`STD`–`ZXI+`, `MT`/`AGS`/`6AT`, `CNG`/`Smart Hybrid`) & 5-second MSIL Model Code decoder
* `Module_01_Showroom_DMS_Overview_and_Master_Data.md` — Complete sales lifecycle & master identifiers
* `Module_02_Pre_Sales_Menu_Walkthrough.md` — Exact Oracle Forms DMS layout & all 11 `Pre-sales -> Transactions` screens
* `Module_03_Showroom_Terms_and_Sales_Flow.md` — Beginner showroom vocabulary (Ex-Showroom/On-Road, DO, MGA, EW, TCS, MRN, Allotment, Retail) & `Pre-sales -> Finance -> Sales` flow
* `Car_Model_Code_Lookup.xlsx` — Your showroom's 104-variant Model Master workbook
* *(Upcoming modules & Excel/MIS practice sheets will be added here step by step)*

---

## Showroom Sales DMS Curriculum (Step-by-Step)

| Module | Topic | Focus Area | Status |
| :--- | :--- | :--- | :--- |
| **Module 0** | Car Basics & Model Codes | Variant ladder, Fuels, Transmissions, 10 Arena car families, 9-character Code Decoder | **Ready** |
| **Module 1** | DMS Big Picture & Master Data | 7-Stage Sales Chain, Customer ID, Enquiry/Booking No., VIN/Chassis, Model/Variant/Color Codes | **Ready** |
| **Module 2** | Pre-Sales & Enquiry Funnel | Oracle Forms layout, `TRANSACTION INFORMATION`, all 11 `Pre-sales -> Transactions` screens | **Ready** |
| **Module 3** | Booking, Schemes & Receipts | Showroom pricing/loan/stock terms (`DO`, `MGA`, `EW`, `MRN`, `TCS`), `Pre-sales -> Finance -> Sales` flow | **Ready** |
| **Module 4** | Stock (MRN), Allotment & PDI | Plant dispatch receipt (MRN), Yard stock aging (FIFO), Chassis allotment, PDI clearance | Pending |
| **Module 5** | Invoicing, Taxes & Delivery | Tax Invoice, GST/HSN/TCS, Insurance/RTO coordination, Delivery Note & Gate Pass, Cancellations/Credit Notes | Pending |
| **Module 6** | Daily & Monthly EDP MIS | Standard DMS exports, Pending Booking/Allotment trackers, Retail vs. Accounts (Tally) reconciliation, Month-End Cutoff | Pending |

---

## 5 Golden Rules on Live DMS

1. **Never create a duplicate Customer ID** if one already exists for the mobile number/PAN—search first.
2. **Never trust verbal confirmation on Model/Variant/Color or Chassis**—always verify against the physical Booking Form / DSE approval / PDI sheet.
3. **Never alter or skip sequence steps** (Enquiry → Booking → Allotment → PDI → Invoice → Gate Pass) without Manager approval.
4. **Once a Tax Invoice is generated, changes are painful** (requires Credit Note / cancellation / IRN rules)—double-check Customer Name, GSTIN, Scheme, MGA, and Chassis *before* final invoice save.
5. **Keep an End-of-Day (EOD) habit:** Reconcile today's Bookings, Receipts, Allotments, and Invoices against physical files and Cash/Bank receipts before logging out.

