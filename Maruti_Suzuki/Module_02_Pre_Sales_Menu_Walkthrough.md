# Module 2: Navigating the Oracle Forms DMS & `Pre-sales` Menu

Based on the **Dealer Management System (Internet Explorer / Oracle Forms)** screen you shared, this module maps the exact top navigation bar, the `TRANSACTION INFORMATION` header, and every option under **`Pre-sales` → `Transactions`**.

---

## 1. Understanding the Main DMS Screen Layout

### A. Center Header (`TRANSACTION INFORMATION`)
Before punching any transaction, always glance at the center box:
* **Dealer / Location:** Confirms which showroom/branch location you are logged into (for example, a `-SAL` suffix indicates a **Sales** location, as opposed to Service/Workshop). *If a dealership has multiple outlets, punching under the wrong Location puts bookings/stock in the wrong branch.*
* **Transaction Year / Fin Year Start & End Date:** Confirms the active financial year (`01-04-...` to `31-03-...`). Crucial around March–April financial year changeover.

### B. Bottom Status Bar
* **`Record: 1/1`** — Standard Oracle Forms record indicator (shows which row you are on out of total queried records).
* **`<OSC>`** — Oracle Forms status indicator. *(Keep an eye on the bottom message line whenever you click Save or Search—Oracle Forms displays validation errors, "Record Applied and Saved", or "Query caused no records to be retrieved" right at the bottom-left bar, not always as a big popup!)*

---

## 2. Top Menu Bar: What Matters for Showroom Sales EDP

From left to right across the top bar:

| Menu Tab | What It Controls | Showroom Sales EDP Priority |
| :--- | :--- | :--- |
| **`Pre-sales`** | Leads, Enquiries, Follow-ups, Test Drives, Evaluations, Proforma Invoice | **Daily (High)** |
| **`Sales`** | Bookings/Orders, Stock/MRN, Allotment, PDI, Retail Invoicing, Gate Pass | **Daily (Core)** |
| **`POC Sales`** | Pre-Owned Cars (True Value) buying/selling/exchange stock | **Only if handling Exchange / True Value** |
| **`Parts`** | Spare parts & accessories inventory/billing | Workshop / Spares team (except MGA coordination) |
| **`Service`** | Workshop Job Cards & repairs | Workshop team |
| **`Finance`** | Customer Receipts (Booking/Delivery advances), Refunds, Payment adjustments | **Daily (High — with Accounts)** |
| **`CEO Reports`** | Management summary dashboards (Retail vs Billing, Conversion, Aging) | **Weekly / Monthly MIS** |
| **`Common`** | Shared masters & utilities across modules | As needed |
| **`Dealer Admin`** | User access, DSE/employee setup, location/master controls | Usually Senior EDP / Admin only |
| **`Search`** | Quick lookup utilities | Daily |
| **`Schedule Reports`** | Batch/scheduled heavy DMS reports (run in background & download) | **Daily / Month-End MIS** |
| **`Application Admin` / `Window` / `Exit`** | System admin, switching open Oracle Forms windows, clean logout | Always use **`Exit`** cleanly |

> **Oracle Forms Tip (`Window` menu):** In this DMS, opening multiple forms (e.g., `Enquiry Tracking` and `Proforma Invoice`) opens child windows inside the blue workspace. Use **`Window`** on the top bar to switch between open forms without closing your work.

---

## 3. Inside `Pre-sales`: The 4 Sub-Folders

1. **`Masters`** — Reference setups (DSE/Team lists, Lead Sources, etc., usually admin-controlled).
2. **`Transactions`** — Where you create, edit, link, and track daily customer records.
3. **`Queries`** — Read-only lookups to check enquiry status without risking accidental edits.
4. **`Reports`** — Downloadable Pre-sales MIS reports (Enquiry Register, Follow-up Pending, Lost Enquiry, Test Drive reports).

---

## 4. Every Item Under `Pre-sales` → `Transactions` (11 Options)

Here is what each of the 11 menu items visible in your screenshot is used for in a Showroom Sales workflow:

1. **`Pre-Enquiry Followup`**
   * Used for raw/early leads (e.g., tele-calling lists, campaign/event data) *before* they qualify as a full showroom Enquiry.
2. **`Enquiry Tracking`** *(Core Daily Screen)*
   * The main screen to **create a new Enquiry**, update customer details, select Model/Variant/Color interest, assign the DSE (Sales Executive), set Hot/Warm/Cold status, and track whether the enquiry is Open, Booked, or Lost.
3. **`Link/Relink Enquiry`**
   * Used when an existing customer enquiry needs to be **reassigned (relinked)** from one DSE to another (e.g., if a DSE leaves, goes on leave, or a Team Leader redistributes leads), or linked properly so leads don't get orphaned.
4. **`Enquiry Followup`**
   * Records each follow-up call/visit made by the DSE/CRE, customer remarks, and the **next follow-up date**. *(MSIL tracks Plan vs. Actual follow-ups strictly—pending follow-ups show up as red flags in MIS!)*
5. **`Evaluation/Buying`**
   * Used when an enquiry customer wants to **exchange/sell their old car** (True Value evaluation entry linked to the new-car enquiry—essential when Exchange Bonus schemes apply).
6. **`Test Drive`**
   * Records actual test drives given (vehicle used, date/time, customer feedback, driving license/verification details).
7. **`Test Drive Schedule`**
   * Used to book/plan upcoming test-drive slots on demo vehicles so two DSEs don't clash on the same demo car.
8. **`Proforma Invoice`** *(Core Daily Screen)*
   * Generates an itemized quotation/cost sheet for the customer or their **bank for loan processing** (Ex-showroom, Insurance, Road Tax/RTO, MGA, Extended Warranty, TCS, and applicable Consumer/Corporate/Exchange discounts).
   * *Remember:* A Proforma Invoice is **NOT** a final Tax Invoice—it does not deduct stock or count as a Retail.
9. **`Prospect Referral`**
   * Logs customer referrals (existing customer referring a friend/relative—used for referral tracking and schemes).
10. **`Enquiry FollowUp Upload`**
    * Bulk upload utility (typically via template/file) to update follow-up entries in bulk rather than one by one—useful when tele-calling/CRE teams handle high lead volumes.
11. **`Evaluations Transfer`**
    * Transfers old-car evaluation records (e.g., between teams/POC/True Value workflows or locations as required).

---

## 5. Practical EDP Habits on Oracle Forms DMS

* **Always watch the bottom-left bar:** Oracle Forms tells you if a record saved, failed validation, or returned 0 records in that thin bottom bar.
* **Never close the browser `X` directly** if you have unsaved work—save or clear cleanly and use `Exit` so you don't leave locked sessions/records.
* **Query before Create:** Always search/query existing Customer Mobile/Enquiry before creating a fresh record to avoid duplicate Customer IDs.
* **Proforma Invoice ≠ Final Billing:** Check whether customer category (Individual / Corporate / CSD / Taxi) and active month schemes are right before giving a Proforma Invoice to a bank—loan DOs get made from those numbers!

