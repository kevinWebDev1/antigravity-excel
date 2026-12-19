# Module 0: Car Basics & Decoding Maruti Model Codes (Zero-to-Hero Guide)

If you are completely new to cars, looking at codes like `VZA4DZ200` or `ERRCIV100` feels overwhelming. **Don't memorize all 104 codes blindly.** Once you understand **5 basic car concepts**, you will be able to read *any* Maruti Model Code like plain English!

Reference workbook: [Car_Model_Code_Lookup.xlsx](file:///d:/Projects/Antigravity%20Excel/Maruti_Suzuki/Car_Model_Code_Lookup.xlsx) (`104` variants across your showroom lineup).

---

## 1. Car Terminology Made Super Simple

### A. What Is a **Variant**? (`STD`, `LXI`, `VXI`, `ZXI`, `+`, `(O)`)
Think of a car model (like **Swift**) like buying a mobile phone in different storage/feature levels. The car body and engine are mostly the same, but features increase as you go up the ladder:

```text
Lowest Features (Base) ───────────────────────────────────────> Highest Features (Top)
   STD        →       LXI       →       VXI / VXI+     →      ZXI      →      ZXI+
```

* **`STD` (Standard):** Most basic version (minimal features, lowest price).
* **`LXI`:** Entry level (usually adds basic AC, power steering, front power windows depending on car).
* **`VXI`:** Mid-level (most popular family choice—music system, wheel covers, rear power windows, etc.).
* **`VXI+` / `VXI (O)`:** Upgraded VXI with extra features/safety (`(O)` = **Optional** pack, e.g. extra safety/features).
* **`ZXI`:** High-end (alloy wheels, push-button start, touchscreen, rear camera, etc.).
* **`ZXI+`:** Top-of-the-line model (every factory feature available).

> **EDP Rule:** A customer saying *"Mujhe Swift leni hai"* is incomplete! You MUST know **which variant** (`LXI` / `VXI` / `ZXI` / `ZXI+`), **which fuel**, and **which gear**.

---

### B. What Are the **Fuel Types**? (`Petrol`, `CNG`, `Smart Hybrid`, `ISS`)
1. **`Petrol`:** Runs on petrol only.
2. **`CNG` (Factory-Fitted S-CNG):** Runs on **both CNG gas and Petrol** (cheaper running cost, very high demand for daily commuters and taxis).
3. **`Smart Hybrid Petrol`** *(seen on Brezza & Ertiga)*: Petrol engine + a small secondary battery/motor assist that helps during pickup/stop-go traffic for better mileage.
4. **`ISS` (Idle Start-Stop)** *(seen on Celerio, Dzire, Swift, S-Presso, Wagon R)*: A mileage-saving feature where the engine automatically switches off at red lights and restarts when you press the clutch/brake.

---

### C. What Is **Transmission** (Gearbox)? (`5MT`, `AGS`, `6AT`)
1. **`5MT` (5-Speed Manual Transmission):** Traditional gear stick + clutch pedal that the driver shifts manually (`5` forward gears).
2. **`AGS` (Auto Gear Shift)** *(also called AMT)*: **Automatic clutchless driving** used in smaller/mid Maruti cars (Alto K10, Celerio, S-Presso, Wagon R, Swift, Dzire). No clutch pedal—great for city traffic!
3. **`6AT` (6-Speed Automatic Transmission)** *(used on Brezza & Ertiga)*: A smoother, premium 6-speed torque-converter automatic gearbox.

---

### D. What Do **Engine Size (`1.0L`, `1.2L`, `1.5L`)** and **`6AB`** Mean?
* **`1.0L` / `1.2L` / `1.5L`:** Engine capacity in Liters (1000cc, 1200cc, 1500cc). Smaller engines give high mileage in city cars; `1.5L` powers bigger SUVs/MPVs like Brezza & Ertiga.
* **`6AB`:** Stands for **6 Airbags** (safety update across Maruti models).
* **`STR` / `AMB` / `WO STRE` / `CARGO`** *(on Eeco)*:
  * `5 STR` / `6 STR` = 5-Seater / 6-Seater
  * `AMB` = Ambulance (`WO STRE` = Without Stretcher)
  * `CARGO` = Commercial goods-carrier van (no rear seats)
* **`TOUR` (`Tour H1`, `Tour H3`, `Tour S`, `Tour M`):** Commercial / Taxi-registered versions of Alto K10 (`H1`), Wagon R (`H3`), Dzire (`S`), and Ertiga (`M`).

---

## 2. Meet Your 10 Maruti Showroom Car Families (Arena Lineup)

Every car in your [Car_Model_Code_Lookup.xlsx](file:///d:/Projects/Antigravity%20Excel/Maruti_Suzuki/Car_Model_Code_Lookup.xlsx) belongs to one of these **10 families**:

| # | Car Family | What Kind of Vehicle Is It? | Engine | Code Starts With |
| :--- | :--- | :--- | :--- | :--- |
| 1 | **Alto K10** *(+ Tour H1)* | Smallest entry hatchback (budget city car) | `1.0L` | **`AT`** |
| 2 | **S-Presso** | Tall mini-hatchback ("mini SUV" look, entry budget) | `1.0L` | **`SP`** |
| 3 | **Celerio** | Compact family hatchback (high mileage) | `1.0L` | **`CL`** |
| 4 | **Wagon R** *(+ Tour H3)* | Tall-boy hatchback (spacious headroom, very popular) | `1.0L` / `1.2L` | **`WA`** |
| 5 | **Swift** | Sporty popular hatchback (youth & family favorite) | `1.2L` | **`SI`** |
| 6 | **Dzire** *(+ Tour S)* | Compact **Sedan** (car with separate rear boot/dicky) | `1.2L` | **`DE`** |
| 7 | **Brezza** | Compact **SUV** (high ground clearance, muscular look) | `1.5L` | **`VZ`** |
| 8 | **Ertiga** *(+ Tour M)* | **7-Seater MPV** (large family / tourist vehicle) | `1.5L` | **`ER`** |
| 9 | **Eeco** | Multi-purpose **Van** (sliding doors: family, school, cargo, ambulance) | `1.2L` | **`VR`** |
| 10 | **Super Carry** | Mini **Commercial Truck / Pickup** (goods carrier) | `1.2L` | **`CA`** |

---

## 3. The Secret Formula Behind MSIL Model Codes (9 Characters)

Look at any 9-character code from your sheet, e.g. **`S I R 4 B Z 2 0 0`** or **`V Z A C H V 1 0 0`**.  
You do **NOT** need to memorize 104 codes—just read the positions!

### Step 1: Letters 1–2 = Which Car?
* **`AT`** = Alto K10 | **`SP`** = S-Presso | **`CL`** = Celerio | **`WA`** = Wagon R | **`SI`** = Swift
* **`DE`** = Dzire | **`VZ`** = Brezza | **`ER`** = Ertiga | **`VR`** = Eeco | **`CA`** = Super Carry

### Step 2: Letter 3 = Manual or Automatic? *(for all regular passenger cars)*
* **`R`** = **Manual** (`5MT`) — example: `SI`**`R`**`4BZ100` (Swift Manual)
* **`A`** = **Automatic** (`AGS` or `6AT`) — example: `SI`**`A`**`4BZ100` (Swift AGS)
* *(Note: On **Eeco** (`VR`), letter 3 tells the body use: `VRR` = Regular Passenger, `VRM` = Ambulance, `VRX` = Cargo, `VRT` = Tour.)*

### Step 3: Letter 4 = Petrol or CNG?
* **`4`** = **Petrol** (or Smart Hybrid Petrol on Brezza/Ertiga) — example: `WAR`**`4`**`KV100`
* **`C`** = **CNG** — example: `WAR`**`C`**`KV100`
* *(Note: On **Eeco** Petrol, letter 4 is `P` instead of `4`, e.g., `VRR`**`P`**`IAF00`; CNG is still `C`, e.g., `VRR`**`C`**`IAS00`.)*

### Step 4: Letter 6 + Last 3 Digits = Which Variant?
Look at the **6th character** + **`100`/`200`**:
* **`S100`** = **STD**
* **`L100`** = **LXI**
* **`V100`** = **VXI**
* **`V200`** = **VXI+** (or `VXI (O)` on Swift)
* **`Z100`** = **ZXI**
* **`Z200`** = **ZXI+**
* **`T100`** = **Tour** (Commercial taxi version: `Tour H1`, `Tour H3`, `Tour S`, `Tour M`)

---

### Live Decoding Practice (Try Reading These 5!)

1. **`SIR4BZ200`**
   * `SI` = Swift | `R` = Manual (`5MT`) | `4` = Petrol | `Z200` = **ZXI+**
   * Answer: **Swift ZXI+ 1.2L 5MT (Petrol)**
2. **`WAA4KZ100`**
   * `WA` = Wagon R | `A` = Automatic (`AGS`) | `4` = Petrol | `Z100` = **ZXI**
   * Answer: **Wagon R ZXI 1.2L AGS (Petrol)**
3. **`ERRCIV100`**
   * `ER` = Ertiga | `R` = Manual (`5MT`) | `C` = **CNG** | `V100` = **VXI**
   * Answer: **Ertiga VXI CNG 1.5L 5MT**
4. **`VZA4DV100`**
   * `VZ` = Brezza | `A` = Automatic (`6AT`) | `4` = Petrol (`D` = Smart Hybrid) | `V100` = **VXI**
   * Answer: **Brezza Smart Hybrid VXI 1.5L 6AT**
5. **`DERCBT100`**
   * `DE` = Dzire family | `R` = Manual (`5MT`) | `C` = **CNG** | `T100` = **Tour (Tour S)**
   * Answer: **Tour S CNG 1.2L 5MT**

---

## 4. Quick Quiz (Decode These 5 Without Looking at the Excel Sheet!)

Reply with what car each code stands for:
1. `ATR4HL100`
2. `SIA4BV100`
3. `DERCBV100`
4. `VZR4HZ200`
5. `WARCKT100`

