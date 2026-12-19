# Module 1: Showroom Sales DMS Big Picture & Master Data

> **Note:** Exact menu names and button layouts vary across dealership setups and MSIL DMS updates. This module teaches the exact **business logic, data flow, and operator controls** used inside Maruti Suzuki Showroom Sales DMS so you understand *why* every screen exists and *what* breaks if a field is wrong.

---

## 1. What Is DMS in a Maruti Suzuki Showroom?

Think of **DMS (Dealer Management System)** as the central brain connecting **four teams** at the same time:

1. **Showroom Sales Team (DSE / Sales Consultant / Team Leader / Sales Manager):** Brings customers, takes bookings, closes deals.
2. **MSIL (Maruti Suzuki India Ltd. Corporate):** Sends vehicles from the plant, sets monthly consumer/corporate/exchange schemes, and tracks dealership enquiries, bookings, and retails in real time.
3. **Stockyard / PDI Team:** Receives physical cars from trailers, tracks chassis numbers in the yard, and performs Pre-Delivery Inspection (PDI).
4. **Accounts / Finance / RTO / Insurance:** Collects booking & delivery payments, processes loans (MSSF / banks), prepares GST/TCS compliance, and handles registration & insurance.

**Your job as Showroom Sales EDP:** You are the **data gatekeeper** between all four. If you punch a wrong variant, wrong chassis, wrong discount, or wrong customer detail, **MSIL reporting, Yard stock, Accounts/Tally, and RTO registration all go out of sync.**

---

## 2. The 7-Stage Showroom Sales Chain

Every car sold in a Maruti showroom moves strictly through this chain in DMS:

```text
[1. Enquiry] ──> [2. Booking] ──> [3. Stock Receipt (MRN)] ──> [4. Allotment] ──> [5. PDI] ──> [6. Invoicing] ──> [7. Delivery & Gate Pass]
```

### Stage-by-Stage Overview

| Stage | What Happens in Real Life | What Happens in DMS | Key Output / Document |
| :--- | :--- | :--- | :--- |
| **1. Enquiry** | Customer visits showroom, calls, or comes from website/digital lead. | Customer profile + Enquiry created and assigned to a DSE (Sales Consultant). | **Customer ID** & **Enquiry No.** |
| **2. Booking** | Customer decides to buy and pays booking advance. | Booking created against Enquiry; model/variant/color, finance mode, and advance receipt recorded. | **Booking No.** & **Advance Receipt** |
| **3. Stock Receipt (MRN)** | Trailer arrives from Maruti plant at dealership yard. | Plant invoice/dispatch received into dealership DMS stock via **MRN (Material Receipt Note)**. | Vehicle enters **Free Stock** |
| **4. Allotment** | Dealership decides which specific physical car goes to which customer. | A specific **VIN / Chassis No.** from Free Stock is locked to a **Booking No.** | Chassis changes from *Free* to *Allotted* |
| **5. PDI** | Technician inspects the allotted car before delivery. | **PDI checklist** is updated/cleared in DMS against that VIN. | Car becomes **Ready for Billing** |
| **6. Invoicing** | Full payment / DO (Delivery Order from bank) is confirmed. | **Retail Tax Invoice** is raised (ex-showroom price, schemes/discounts, GST, TCS, MGA/EW as applicable). | **Tax Invoice** (Car moves out of stock as *Sold*) |
| **7. Delivery & Gate Pass** | Customer takes keys and drives out of showroom. | **Delivery Note / Gate Pass** generated and delivery date recorded in DMS. | Car physically exits premises |

> **Important Rule:** You cannot jump straight from Enquiry to Invoice. Each step feeds the next—and if a deal cancels mid-way, you must **de-allot** the chassis first and then **cancel** the booking properly so the car returns to Free Stock.

---

## 3. The 6 Master Identifiers You Must Master

As an EDP operator, almost every error happens when one of these 6 identifiers is duplicated, mistyped, or mismatched:

### A. Customer ID (CIF / Customer Code)
* **What it is:** A unique code for a buyer linked to their **Mobile Number**, **PAN**, and **Name/Address**.
* **Why it matters:** If a customer already enquired last month or bought a Maruti car earlier, creating a *second* Customer ID causes duplicate records, loyalty/exchange verification issues, and broken CRM history.
* **EDP Habit:** Always search by **Mobile Number / PAN** first before creating a new Customer ID.

### B. Enquiry Number (Prospect / Lead ID)
* **What it is:** The unique ID tracking *one buying opportunity* for a customer, tagged to a specific **DSE (Sales Consultant)** and **Lead Source** (Walk-in, Telephonic, Digital/Website, Referral, Event).
* **Why it matters:** Dealerships and MSIL grade DSE performance and Showroom Conversion % using Enquiry → Booking → Retail ratios.

### C. Booking Number (Order Reference)
* **What it is:** The firm order number created when the customer books a car (usually with booking money).
* **Why it matters:** Controls **queue/priority** (especially on waiting-period models), tracks **pending orders**, and holds the **Advance Receipt** ledger.

### D. Model / Variant / Color Code
* **What it is:** The exact technical specification of the car—not just "Swift", but **Model + Fuel + Transmission + Trim + Emission/Spec + Color** (e.g., ZXi vs. ZXi+, MT vs. AMT/AGS, Dual Tone vs. Solid).
* **Why it matters:** If the customer booked **VXi** and you punch **ZXi** (or wrong color code), you won't be able to allot the right chassis—or worse, the wrong car gets billed.

### E. VIN / Chassis No. & Engine No.
* **What it is:** The unique 17-character **VIN (Vehicle Identification Number)** / **Chassis No.** and **Engine No.** stamped on one physical car.
* **Why it matters:**
  * A chassis is **1-to-1** with a physical car.
  * When you allot a chassis to Customer A, no one else can sell that car.
  * This exact Chassis + Engine No. prints on the **Tax Invoice**, **Insurance Policy**, and **RTO Form 21 / Vahan registration**. Even a 1-character mismatch causes RTO rejection!

### F. Invoice No. & Gate Pass No.
* **What it is:** The statutory GST Tax Invoice number and the Gate Pass authorizing physical release.
* **Why it matters:**
  * Counts as an official **Retail** for the day/month.
  * Locks financial liability (GST, TCS, Accounts ledger).
  * Gate Pass prevents security from letting an unbilled or unauthorized car leave the showroom/yard.

---

## 4. Top 5 Beginner Mistakes in Showroom Sales DMS

1. **Mistake 1: Creating Duplicate Customer IDs**  
   * *Symptom:* Same customer has 2–3 IDs under slightly different spellings (`Rajesh Kumar` vs `Rajesh Kr`).  
   * *Fix:* Search by Mobile No. and PAN first.

2. **Mistake 2: Leaving Old Enquiries/Bookings Open**  
   * *Symptom:* Customer already bought elsewhere or cancelled, but booking still sits in "Pending".  
   * *Fix:* Follow dealership policy on Lost Enquiry closure & Booking Cancellation (only after proper approval).

3. **Mistake 3: Allotting New Stock While Old Chassis Sits in Yard**  
   * *Symptom:* Freshly arrived car is allotted immediately, while a 45-day-old chassis of the exact same variant/color stays unsold (increasing dealership bank interest cost).  
   * *Fix:* Always check **Stock Aging (FIFO — First In, First Out)** unless Management specifically instructs otherwise.

4. **Mistake 4: Invoicing Without Full Payment / Bank DO Verification**  
   * *Symptom:* Tax invoice raised, but bank loan DO (Delivery Order) wasn't finalized or cheque bounced.  
   * *Fix:* Verify **Cleared Funds + Approved Bank DO + Manager Sign-off** before clicking final Invoice generation.

5. **Mistake 5: Wrong Scheme / Discount Mapping at Billing**  
   * *Symptom:* Corporate discount, Exchange bonus, or Consumer offer missed or applied without valid eligibility proof.  
   * *Fix:* Collect and verify scheme eligibility docs (Corporate ID/Salary slip, Old Car RC for exchange, etc.) *before* invoicing—MSIL audits scheme claims!

---

## 5. Quick Check (Answer Before Module 2)

Test yourself on these 5 real-world Showroom EDP questions (reply with your answers in chat):

1. A customer walks in today saying *"I enquired 2 weeks ago with another DSE, now I want to book."* What should you search before creating anything new?
2. Which step moves a specific physical chassis from **Free Stock** to **Reserved for a Customer**?
3. If a customer cancels their booking *after* a chassis was allotted to them, what must happen to that chassis?
4. Why is **FIFO (First In, First Out)** important when allotting a chassis from the yard?
5. Why should you NEVER raise a Tax Invoice purely on a DSE's verbal *"payment aa jayega"*?

