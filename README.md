# 💳 UPI Transaction Analytics (Microsoft Excel & Data Modelling)

An end-to-end **Microsoft Excel** analytics project built on a simulated **UPI payments dataset** (**5,000 transactions** totalling **₹68.31 lakh** from **1 April 2024 to 31 March 2026**). The workbook connects five relational source tables through an Excel Data Model (`Power Pivot`) to evaluate transaction reliability, P2P vs. P2M spending, payer-bank activity, merchant-category performance, and dispute resolution.

---

## 📌 Project Objectives
* Measure transaction volume, value, average/median ticket size, and status distribution (`SUCCESS`, `FAILED`, `PENDING`).
* Compare **Person-to-Person (P2P)** and **Person-to-Merchant (P2M)** payment activity.
* Analyse activity across **payer banks**, **customers**, **merchants**, and **merchant categories**.
* Evaluate **dispute frequency**, reasons, resolution outcomes, and repeat-dispute customers.
* Build a reusable Excel Data Model using structured Tables, PivotTables, PivotCharts, and slicers.

---

## 📂 Dataset & Workbook Structure
The project combines **5 source tables** and **4 analysis sheets** (`UPI Transactions.xlsx`), backed by raw CSV extracts (`upi-payments-csv.zip`).

| Table / Worksheet | Records | Role & Key Fields |
| :--- | ---: | :--- |
| `upi_banks` | 15 | Bank lookup dimension (`bank_id`, `bank_name`, `bank_type`) |
| `upi_users` | 900 | Customer dimension (`user_id`, `bank_id`, `city`, `age_band`, `onboarded_on`) |
| `upi_merchants` | 300 | Merchant dimension (`merchant_id`, `merchant_name`, `category`, `is_small_merchant`) |
| `upi_transactions` | 5,000 | Central fact table (`txn_id`, `payer_id`, `txn_type`, `merchant_id`, `payee_id`, `txn_date`, `txn_time`, `amount`, `status`, `failure_reason`) |
| `upi_disputes` | 250 | Dispute records (`dispute_id`, `txn_id`, `raised_on`, `reason`, `resolution`, `resolved_on`) |

* **Time Window:** 1 April 2024 – 31 March 2026 (`06:41:58` to `23:17:52`)
* **Amount Range:** ₹13.84 to ₹1,00,000.00

---

## 🛠️ Tools & Excel Techniques
* **Core Platform:** Microsoft Excel (Structured Tables, Power Pivot / Data Model)
* **Formulas:** `UPPER`, `TRIM`, `COUNTA`, `COUNTIF`, `SUM`, `AVERAGE`, `MEDIAN`, `MIN`, `MAX`, `IFERROR`, `VLOOKUP` / `XLOOKUP`, `HOUR`, `WEEKDAY`
* **Reporting:** PivotTables (including `Distinct Count`), PivotCharts, Slicers / Timelines
* **Optional Extensions:** DAX measures & VBA refresh macro (planned)

---

## ⚙️ Data Model & Workflow

```text
upi_banks [bank_id] ──► upi_users [bank_id]
                            │
                            ▼ [user_id → payer_id]
                    upi_transactions [txn_id] ◄── upi_disputes [txn_id]
```

*(Merchant analysis links `upi_merchants[merchant_id]` to `upi_transactions[merchant_id]` filtered to `P2M`.)*

### Key Data-Quality & Cleaning Decisions
* **Primary & Foreign Key Audit:** All 5 tables passed uniqueness and referential-integrity checks (15 banks, 900 users, 300 merchants, 5,000 unique transactions, 250 valid dispute references).
* **Status Standardisation:** Mixed-case entries (`16 success`, `1 failed`) were standardised using `=UPPER(TRIM([@status]))`, reconciling to **4,679 SUCCESS**, **264 FAILED**, and **57 PENDING**.
* **Structurally Expected Blanks:** Retained `1,838` blank `merchant_id` rows (P2P), `3,162` blank `payee_id` rows (P2M), `4,736` blank `failure_reason` rows, and `55` blank `resolved_on` rows (open disputes).
* **Duplicate Dispute Transaction IDs:** `upi_disputes` has **250 records** covering **243 unique `txn_id`s** (7 repeat records on previously disputed transactions). Both counts are tracked separately rather than deleted.

---

## 📊 Key Business Insights

### 1. Core Transaction KPIs
* **Total Transactions:** **5,000** | **Total Value:** **₹68,31,039.97** (₹68.31 lakh)
* **Average vs. Median Value:** **₹1,366.21** vs. **₹553.26** (right-skewed distribution driven by high-value payments up to ₹1,00,000)
* **Status Performance:** **93.58%** Success (`4,679`) | **5.28%** Failed (`264`) | **1.14%** Pending (`57`)

### 2. Payment Type: P2P vs. P2M
| Type | Transactions | Volume Share | Total Value | Average Value |
| :--- | ---: | ---: | ---: | ---: |
| **P2M** | 3,162 | 63.24% | ₹49,44,870.98 (72.39%) | ₹1,563.84 |
| **P2P** | 1,838 | 36.76% | ₹18,86,168.99 (27.61%) | ₹1,026.21 |

### 3. Payer-Bank & Merchant Highlights
* **Top Banks:** **Saral Bank** leads by volume (**857** transactions, ₹11.41 lakh), while **Nila Co-operative Bank** leads by value (**₹12.12 lakh**, 787 transactions).
* **Top Merchant Categories (P2M):** **Electronics** (₹15.09 lakh), **Education** (₹9.15 lakh), **Grocery** (₹6.62 lakh), **Utilities** (₹5.79 lakh), and **Clothing** (₹4.10 lakh).

### 4. Dispute Analysis
* **Dispute Rate:** **4.86%** unique-transaction rate (`243 / 5,000`) across **250** total dispute records.
* **Resolution Breakdown (record-level):** **147 Refunded (58.8%)**, **55 Open (22.0%)**, **48 Rejected (19.2%)**.
* **Top Dispute Reasons:** *Debited but not credited* (**113**), *Merchant did not deliver* (**53**), *Duplicate debit* (**40**), *Unauthorised* (**25**), *Wrong amount* (**19**).
* **Repeat Disputers:** **41** customer IDs have more than one dispute record.

---

## 📁 Repository Structure
```text
├── UPI Transactions.xlsx                   # Excel workbook (5 source sheets + 4 analysis sheets)
├── upi-payments-csv.zip                    # Raw CSV source extracts (banks, users, merchants, txns, disputes)
├── UPI_Transaction_Analytics_Project_Report.pdf  # Full 7-page audited project report
└── README.md                               # Project documentation
```

---

## ⚠️ Limitations & Next Steps
* **P2M Filter Verification:** Unfiltered merchant-category summaries display a blank group (₹18.86 lakh) corresponding to P2P payments; filter `txn_type = "P2M"` before publishing final merchant totals.
* **Bank-Type Label Caveat:** Synthetic labels contain inconsistencies (e.g., *Nila Co-operative Bank* and *Ekta Payments Bank* marked `Private`; *Utkarsh Small Finance Bank* marked `Payments`).
* **Payer-Side Attribution:** Bank metrics reflect the payer's bank only, not the recipient's bank.
* **Planned Extensions:** Hourly & amount-band failure analysis, weekday vs. weekend trends, city/age-band breakdowns, bank-wise dispute rates, and a consolidated Executive Dashboard with slicers.

---

## 👤 Author
**Omkar Rajesh Shirsat**  
M.Sc. Big Data Analytics, St. Xavier's College (Autonomous), Mumbai
````[cite: 103, 104, 105, 106, 107, 108, 109, 110]

Would you also like me to generate **mock interview questions** or a **short resume/LinkedIn blurb** for this UPI project?
