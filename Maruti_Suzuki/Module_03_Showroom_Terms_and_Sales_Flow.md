# Module 3: Showroom Vocabulary, Pricing & End-to-End Sales Flow

Before you touch the `Sales` menu in DMS, you will hear DSEs (Sales Consultants), Accounts, and Managers throw around dozens of showroom terms every hour. Here is every term in plain English so it clicks immediately when someone walks up to your desk.

---

## 1. Price & Billing Words You Will Hear All Day

| Term | Plain-English Meaning | Why EDP Cares |
| :--- | :--- | :--- |
| **Ex-Showroom Price** | Factory price of the car + GST (the price shown in official car ads). | Base price used for the **Tax Invoice** and **TCS** check. |
| **On-Road Price** | Total cost to drive the car home: `Ex-Showroom + RTO/Road Tax + Insurance + MGA + EW/FASTag/etc. - Discounts`. | Shown on the **Proforma Invoice** (quotation) for the customer or bank loan. |
| **RTO / Road Tax + Registration** | Government tax & number-plate registration charges (`Form 20 / 21 / Vahan`). | Needs exact **Customer Name, Address, Chassis No., Engine No.** from DMS. |
| **Insurance (MI)** | Motor Insurance (1-Year Own Damage + 3-Year Third Party for new private cars, or as applicable). | Policy must match the exact **Chassis/Engine No. and Customer Name**. |
| **MGA (Maruti Genuine Accessories)** | Extra items fitted at the showroom (seat covers, mats, music system, reverse camera, chrome kits). | Must be billed/tracked accurately—never give MGA free without approved discount/scheme. |
| **EW (Extended Warranty)** | Extra warranty coverage beyond the standard manufacturer warranty period. | Often sold as a paid add-on or part of a scheme package. |
| **CCP (Customer Convenience Package)** | Maruti's optional add-on protection plan (e.g., hydro-static lock/fuel adulteration coverage depending on plan). | Check customer consent before adding to Proforma/Billing. |
| **TCS (Tax Collected at Source)** | Income-tax collection on higher-value vehicle invoices (linked to customer **PAN**). | If applicable on a vehicle's invoice value, **PAN** must be verified and captured correctly in DMS. |

---

## 2. Discounts & Schemes Words

* **Consumer Offer:** Monthly discount given by Maruti Suzuki on specific models/variants.
* **Exchange Bonus:** Extra discount if the customer sells/exchanges their old car through **True Value (`POC Sales`)** or eligible exchange program (requires old car RC & evaluation linkage).
* **Corporate / Institutional Discount:** Discount for employees of listed companies, government staff, doctors, etc. (requires valid ID/salary proof).
* **ISL / Rural / Special Scheme:** Location or category-specific offers active for that month.

> **EDP Rule:** Monthly schemes change on the **1st of every month** (and sometimes mid-month). Always confirm the **active scheme circular** before generating a Proforma Invoice or final Tax Invoice!

---

## 3. Payment & Loan Words

* **Booking Amount / Advance Receipt:** Initial money paid by customer to reserve the car (recorded in `Finance` / Receipt module against Customer/Booking).
* **Cash / Self-Funding:** Customer pays the full balance directly via NEFT/RTGS/UPI/Cheque/Card.
* **MSSF (Maruti Suzuki Smart Finance) / Bank Loan:** Customer takes a car loan from a bank (SBI, HDFC, ICICI, etc.).
* **DO (Delivery Order):** Official written letter/email from the bank telling the dealership: *"Loan is approved, we will transfer ₹X to your dealership account—you may deliver the car."*
  * **Golden Rule:** Never invoice/deliver a financed car without a valid **DO** + **Margin Money (Down Payment)** cleared!

---

## 4. Stock, Yard & Delivery Words

* **Wholesale / Plant Dispatch / Transit:** Cars billed by the Maruti factory to your dealership (on the way by trailer).
* **MRN (Material Receipt Note):** Entering the trailer-arrived cars into DMS stock after checking physical chassis & damage.
* **VIN / Chassis No. & Engine No.:** Unique fingerprint of one physical car (17-character VIN).
* **Color Code:** Every Maruti color has a short code (e.g., Pearl Arctic White, Splendid Silver, etc.) alongside the Model Code—both must match before allotment!
* **Allotment:** Locking one specific **Chassis No.** from Free Stock to one **Booking No.**
* **De-allotment:** Unlocking a Chassis No. from a booking (for example, if the customer changes color or cancels).
* **PDI (Pre-Delivery Inspection):** Mechanic's final technical check of the allotted car before delivery.
* **Retail (Tax Invoice):** Official sale of the car to the customer—this deducts stock and counts toward dealership monthly Retail target!
* **Delivery Note & Gate Pass:** Final exit pass allowing the car to physically leave the showroom/yard.

---

## 5. How Your Daily DMS Flow Connects (`Pre-sales` → `Sales` → `Finance`)

```text
1. [Pre-sales]  Enquiry Tracking  ──>  Proforma Invoice (for Customer / Bank Loan)
                     │
                     ▼
2. [Finance]    Advance / Booking Receipt punched against Customer
                     │
                     ▼
3. [Sales]      Order / Booking Created  ──>  MRN (Yard Stock In)  ──>  Allotment (VIN Locked)
                     │
                     ▼
4. [Sales]      PDI Cleared  ──>  Balance Receipt / Bank DO Verified  ──>  Tax Invoice (Retail!)
                     │
                     ▼
5. [Sales]      Delivery Note & Gate Pass  ──>  Car Delivered!
```

---

## 6. Quick Check (Real Showroom Situations)

1. A DSE asks for a **Proforma Invoice** for a bank loan. Does making a Proforma Invoice reduce your car stock?
2. What document from the bank confirms that a loan customer's car can be billed and delivered?
3. A customer wants **Exchange Bonus**. Where is their old car evaluated/linked before final billing?
4. If a car just arrived on a trailer from the Maruti plant, which step puts it into DMS **Free Stock**?
5. Why must **PAN** be checked carefully before raising a Tax Invoice on higher-priced variants (like Brezza ZXI+ or Ertiga ZXI+)?

