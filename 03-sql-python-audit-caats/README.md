# Project 3: SQL & Python Automated Audit CAATs + P2P Risk & Control Matrix (RCM)

**Entity Audited:** Pacific Coast Industrial Supply Ltd. (FY 2026 Full-Year Simulation, CAD)  
**Audit Scope:** Substantive General Ledger (GL), Order-to-Cash (O2C), and Procure-to-Pay (P2P) Computer-Assisted Audit Techniques (CAATs) + COSO / SOX 404 / Canadian NI 52-109 Internal Control Testing  
**Tech Stack:** Python 3.12 (`pandas`, `duckdb`, `openpyxl`), DuckDB Analytical Warehouse, SQL (CTEs, Window Functions `LEAD`/`ROW_NUMBER`, Multi-Table `LEFT JOIN`s), Excel Online

---

## 1. Executive Summary & Audit Scope

In modern external and internal audits, testing 100% of a client's General Ledger and subledger transactions replaces small manual sample sizes with deterministic **Computer-Assisted Audit Techniques (CAATs)**. This project builds a reproducible, end-to-end audit analytics pipeline over a synthetic **50,000-line General Ledger (`25,000` journal entries)** and three Procure-to-Pay subledgers (`125` Purchase Orders, `124` Goods Receipts, and `126` Vendor Invoices) for **Pacific Coast Industrial Supply Ltd.**

Across **5 SQL CAAT procedures** and **1 Python `pandas` 3-Way Match engine**, the pipeline isolated **22 specific audit exceptions** representing **$65,146.35 in total financial exposure / control breach volume**, mapped directly to **8 automated preventive and detective ICFR controls** in a formal Risk & Control Matrix (`03_P2P_Risk_Control_Matrix.xlsx`).

---

## 2. Information Produced by the Entity (IPE) & Completeness Tie-Out

Before executing any substantive audit test, the pipeline verifies population completeness and footing (`load_duckdb.py` -> `audit_warehouse.duckdb`, excluded from Git via `.gitignore`):

| Table Name | Source File | Row Count | Key Audit Footing / Control Check |
| :--- | :--- | :---: | :--- |
| `gl_transactions` | `data/gl_transactions_50k.csv` | 50,000 | `25,000` distinct JEs \| Total Debits: **`$53,855,118.25`** \| Total Credits: **`$53,854,088.25`** \| Net Out-of-Balance Variance: **`$1,030.00`** |
| `purchase_orders` | `data/purchase_orders.csv` | 125 | Approved PO master (`PO-5001` to `PO-5126`; `PO-5124` intentionally absent to test unauthorized invoicing) |
| `goods_receipts` | `data/goods_receipts.csv` | 124 | Warehouse receiving log (`GR-7001` to `GR-7126`; `GR-7123` absent to test unreceived billing) |
| `vendor_invoices` | `data/vendor_invoices.csv` | 126 | AP billing register (`VINV-3001` to `VINV-3126`, including 6 planted 3-way match exceptions) |

---

## 3. Summary of CAATs Findings (`03_Audit_CAATs_Exceptions_Report.xlsx`)

Every workpaper tab in `03_Audit_CAATs_Exceptions_Report.xlsx` is dynamically linked via `COUNTA` and `SUM` formulas to `WP-00_Exec_Summary`:

| Workpaper Tab | Audit Procedure / SQL & Python Logic | Exceptions | Financial Exposure (CAD) | Key Audit Findings & Root Cause |
| :--- | :--- | :---: | :---: | :--- |
| `WP-01_Unbalanced_JEs` | `sql/01_unbalanced_jes.sql` (`GROUP BY journal_id` where `ROUND(SUM(debit - credit), 2) <> 0`) | 3 | $1,030.00 | Reconciles 100% of the macro GL footing difference (`JE-99001` `$50.00`, `JE-99002` `$90.00` transposition, `JE-99003` `$890.00` one-sided AR entry by `kpatel_controller`). |
| `WP-02_Seq_Gaps` | `sql/02_invoice_sequence_gaps.sql` (`LEAD()` window function on `INV-2026-XXXX`) | 4 | $0.00 | Completeness assertion test flagged 4 missing sequential AR invoice numbers (`1412`, `2789`, `3905`, `5120`) requiring void-log inspection. |
| `WP-03_Dup_Payments` | `sql/03_duplicate_vendor_payments.sql` (Self-join / grouping on AP Cash `1010` credits by vendor, ref & amount) | 2 | $4,520.85 | Identified 2 duplicate EFT disbursements (`VINV-8841` `$2,845.60` to Cascade Hydraulic; `VINV-9104` `$1,675.25` to Fraser Valley Freight). |
| `WP-04_Weekend_Postings` | `sql/04_weekend_offhours_postings.sql` (`EXTRACT(ISODOW)` Sat/Sun & off-hours `<06:00` or `>22:00`) | 3 | $8,660.50 | Detected 3 manual weekend/late-night entries posted by `kpatel_controller` (`JE-99020` `$4,320.00`, `JE-99021` `$1,890.50`, `JE-99022` `$2,450.00`) indicating management override risk. |
| `WP-05_Split_Round_JEs` | `sql/05_round_dollar_split_thresholds.sql` (`MOD(amount, 1000) = 0` & same-day vendor splits `$4,500–$4,999.99` below `$5,000` limit) | 4 | $39,850.00 | Flagged 3 quarter-end round-thousand entries (`$10,000`, `$5,000`, `$15,000`) plus 1 deliberate approval-threshold split (`JE-99030` `$4,950` + `JE-99031` `$4,900` = `$9,850` for Metro Industrial Lubricants). |
| `WP-06_3Way_Match_Exc` | `run_3way_match_and_export.py` (`pandas` PO vs. aggregated GR vs. Vendor Invoice reconciliation) | 6 | $11,085.00 | Isolated `VINV-3121` price variance (`$680.00`), `VINV-3122` qty over-billing (`$1,027.50`), `VINV-3123` missing GR (`$2,940.00`), `VINV-3124` `NO-PO` (`$3,400.00`), `VINV-3125` ghost vendor `V-999` (`$2,500.00`), and `VINV-3126` combined price + qty variance (`$537.50`). |
| **TOTAL** | **All 6 Substantive CAAT Workpapers** | **22** | **$65,146.35** | **100% reconciled to `03_P2P_Risk_Control_Matrix.xlsx`** |

---

## 4. Internal Controls Mapping (`03_P2P_Risk_Control_Matrix.xlsx`)

To bridge substantive data analytics with **COSO Internal Control — Integrated Framework**, **SOX Section 404**, and **Canadian NI 52-109**, `build_rcm.py` generates a formatted Risk & Control Matrix (`RCM_P2P_and_GL`) mapping all **8 automated controls** (`4` Preventive, `4` Detective) across General Ledger, Order-to-Cash, and Procure-to-Pay assertions (`Accuracy`, `Completeness`, `Occurrence`, `Cutoff`, `Authorization`):

- **`CTL-GL-01` (Preventive):** System Edit Check Blocking Unbalanced Journal Entries (`3` exceptions | `$1,030.00`)
- **`CTL-O2C-01` (Preventive):** Sequential Auto-Numbering & Void Audit Trail on Sales Invoices (`4` exceptions | `$0.00`)
- **`CTL-P2P-01` (Preventive):** Automated Duplicate Invoice & Payment Block (`2` exceptions | `$4,520.85`)
- **`CTL-GL-02` (Detective):** Privileged User & Off-Hours / Weekend Journal Entry Review (`3` exceptions | `$8,660.50`)
- **`CTL-P2P-02` (Preventive):** Cumulative Daily Vendor Spend & Split-PO Approval Enforcement (`1` split-PO pair | `$9,850.00`)
- **`CTL-GL-03` (Detective):** Quarter-End Round-Dollar Manual Journal Entry Review (`3` entries | `$30,000.00`)
- **`CTL-P2P-03` (Preventive):** Automated 3-Way Match Tolerance Block (PO vs. Goods Receipt vs. Invoice) (`5` exceptions | `$8,585.00`)
- **`CTL-P2P-04` (Preventive):** Vendor Master Onboarding & Invoice-to-PO Vendor ID Validation (`1` ghost vendor | `$2,500.00`)

---

## 5. Repository Structure & Reproduction Instructions

```text
03-sql-python-audit-caats/
├── data/
│   ├── gl_transactions_50k.csv          # 50,000-row General Ledger population (seed=42)
│   ├── purchase_orders.csv              # 125 Purchase Orders
│   ├── goods_receipts.csv               # 124 Goods Receipts
│   └── vendor_invoices.csv              # 126 Vendor Invoices (incl. 6 planted 3-way exceptions)
├── sql/
│   ├── 01_unbalanced_jes.sql            # GL debit/credit imbalance test
│   ├── 02_invoice_sequence_gaps.sql     # O2C completeness sequence gap test (LEAD window function)
│   ├── 03_duplicate_vendor_payments.sql # AP duplicate disbursement test
│   ├── 04_weekend_offhours_postings.sql # Management override off-hours/weekend JE test
│   └── 05_round_dollar_split_thresholds.sql # Round-dollar & split-threshold bypass test
├── generate_audit_data.py               # Deterministic synthetic ERP data generator
├── load_duckdb.py                       # DuckDB warehouse loader & IPE footing verification
├── run_3way_match_and_export.py         # Executes 5 SQL CAATs + Python 3-Way Match -> 7-tab Excel binder
├── build_rcm.py                         # Generates COSO/SOX/NI 52-109 Risk & Control Matrix workbook
├── 03_Audit_CAATs_Exceptions_Report.xlsx # Final 7-tab formatted CAATs workpaper binder (Excel-cached)
├── 03_P2P_Risk_Control_Matrix.xlsx      # Final formatted P2P & GL Risk Control Matrix (Excel-cached)
└── README.md                            # Audit methodology, IPE tie-outs & findings summary
