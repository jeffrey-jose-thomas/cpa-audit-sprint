# Project 2: Dynamic 3-Statement Financial Model, Scenario Analysis & FP&A Variance Engine

**Entity:** Pacific Coast Industrial Supply Ltd. (Wholesale Industrial Distribution — British Columbia, Canada)  
**Currency:** CAD (`$`) | **Forecast Horizon:** 12 Months (`Dec 2026 – Nov 2027`) anchored to Audited Period 0 Actuals (`Nov 30, 2026`)  
**Tech Stack:** Python 3.12 (`openpyxl`), Excel Online (formula verification & caching), QuickBooks Online Accountant Canada (Period 0 GL bridge)

---

## 1. Executive Overview

This repository folder contains an automated, end-to-end **FP&A Financial Modeling & Variance Analysis pipeline** that bridges closed General Ledger actuals from **Project 1 (`01-qbo-month-end-close`)** into a dynamic, closed-loop 3-statement operating forecast (`02_FPA_3Statement_Model_2027.xlsx`).

Rather than hardcoding starting balances, `extract_period0.py` programmatically extracts and sign-normalizes all 24 General Ledger accounts (`1010`–`6080`) directly from the audited November 2026 Adjusted Trial Balance (`WP-10_Adj_TB`), passing automated CPA tie-out assertions before generating the multi-tab workbook.

---

## 2. Workbook Architecture (`02_FPA_3Statement_Model_2027.xlsx`)

| Tab Name | Purpose & Financial Engineering Design | Key Controls & Audit Tie-Outs |
| :--- | :--- | :--- |
| **`1. Assumptions`** | Centralized driver sheet (`C4` switch: `1 = Base`, `2 = Best`, `3 = Worst`) with 15 operating, working capital (`DSO`, `DIO`, `DPO`), CapEx, and BC CCPC corporate tax (`11.0%`) assumptions selected dynamically via `=CHOOSE($C$4, ...)`. | Color-coded inputs (blue) vs. active formulas (black); zero hardcoded drivers inside financial statement tabs. |
| **`2. 3Statement_Model`** | Integrated monthly Income Statement, PP&E & Prepaid Insurance roll-forward schedules, Balance Sheet, and Indirect Cash Flow Statement across Period 0 (`Nov 2026`) and 12 forecast months (`Dec 2026 – Nov 2027`) plus 12M totals. | Closed-loop Cash (`Row 40 = Ending Cash Row 77` — **no Balance Sheet plug**); automated Balance Sheet Check (`Row 58 = $0.00` across all 13 periods and all 3 scenarios). |
| **`3. Scenario_Summary`** | Macro-free side-by-side executive comparison matrix across **Base Case**, **Best Case**, and **Worst Case**, tracking 12M Net Revenue, Gross Profit, EBITDA, Net Income, Cash Conversion Cycle (`DSO + DIO - DPO`), Ending Cash, and 12M Minimum Cash Trough. | Automated `Live vs. Selected Case Check` column (`Col F`) verifying `$0.00` variance between parallel scenario schedules and the active 3-statement model. |
| **`4. Budget_vs_Actuals`** | December 2026 monthly close FP&A variance report comparing Base Case budget (`3Statement_Model!D6:D24`) against actual results, calculating Dollar Variance (`Actual - Budget`), `% Variance` (`VAR / ABS(Budget)`), Favorable/Unfavorable (`F`/`U`) flags, and Gross Profit **Volume vs. Rate/Mix** decomposition. | Unified natural-sign convention (`Actual - Budget` works across both revenue and negative expense lines); Volume + Rate decomposition ties to `$0.00` variance against total Gross Profit variance. |

---

## 3. Period 0 Bridge & Model Integrity Controls

- **Period 0 Closing Tie-Outs (`Nov 30, 2026`):**
  - Adjusted Trial Balance Total Debits = Total Credits = **`$201,435.00`**
  - Net Revenue = **`$30,560.00`** | Gross Profit = **`$12,655.00`** (**`41.41%`** margin) | Net Income = **`-$1,030.00`**
  - Total Assets = **`$167,924.50`** = Total Liabilities (`$18,954.50`) + Shareholders' Equity (`$148,970.00`)
- **Working Capital & Non-Cash Mechanics:**
  - Accounts Receivable, Inventory, and Accounts Payable are driven by `DSO`, `DIO`, and `DPO` on a 30-day monthly convention.
  - PP&E depreciates straight-line over 60 months (`5 years`), including monthly maintenance CapEx additions.
  - Prepaid Insurance amortizes at `$400.00/month` (`$4,800.00/year`) with an automated annual policy cash renewal in `Nov 2027`.
  - Unearned Revenue (`$4,000.00` Period 0 balance) unwinds at `$2,000.00/month` across `Dec 2026` and `Jan 2027`.

---

## 4. Repository Files & Reproducibility

```text
02-fpa-3statement-model/
├── extract_period0.py                 # Extracts & asserts Period 0 TB from Project 1 Close Binder
├── period0_actuals.json               # Normalized 24-account Period 0 baseline dataset
├── build_fpa_model.py                 # Generates Tabs 1 & 2 (Assumptions & 3Statement_Model)
├── add_scenario_summary.py            # Generates Tab 3 (Macro-free Scenario_Summary matrix)
├── add_budget_vs_actuals.py           # Generates Tab 4 (Dec 2026 Budget vs. Actuals & GP decomposition)
├── 02_FPA_3Statement_Model_2027.xlsx  # Final formula-cached, audit-verified 4-tab workbook
└── README.md                          # FP&A methodology, controls & architecture documentation
cd /Users/Jeffrey/Projects/cpa-audit-sprint && \
ls -lh 02-fpa-3statement-model/README.md && \
git status && \
git add 02-fpa-3statement-model/ && \
git commit -m "Complete Project 2: Dynamic 3-Statement FP&A Model, Scenario Matrix & Budget vs. Actuals" && \
git push origin main
