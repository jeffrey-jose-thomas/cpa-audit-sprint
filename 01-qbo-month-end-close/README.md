# Project 01: Full-Cycle Accounting & Month-End Close (QuickBooks Online + Python Workpaper Binder)

## Overview
End-to-end monthly accounting cycle and audit-ready close binder for **Pacific Coast Industrial Supply Ltd.**, a British Columbia B2B wholesale distributor operating under Accrual accounting (CAD) and perpetual inventory tracking.

## Key Accounting & Audit Deliverables
1. **Chart of Accounts & Canadian Sales Tax Setup (`00_Chart_of_Accounts_Baseline.pdf`):** 4-digit numbered GL structure with British Columbia 5% GST tracking and zero Opening Balance Equity.
2. **Full-Cycle Operational Transactions (November 2026):**
   - Capitalization (`JE-001`: `$150,000.00` Common Shares) and fixed asset acquisition (`$18,000.00` warehouse reach stacker).
   - Procure-to-Pay (Purchase Orders, 4 perpetual inventory SKUs `IND-101` to `IND-104`, inbound freight, vendor bills, partial/full EFT disbursements).
   - Order-to-Cash (5 B2B customer invoices, credit memo `CM-2026-101` with inventory restocking, customer EFT collections, and `$6,000.00` customer deposit).
   - Semi-monthly payroll, operating expenses, and corporate legal fees.
3. **Bank Reconciliation (`01_Bank_Reconciliation_2026-11-30.pdf`):** Reconciled `1010 TD Commercial Chequing` (`$115,447.50` bank ending balance + `$6,384.00` deposit in transit − `$1,260.00` outstanding payment = `$120,571.50` adjusted GL cash after recording `$45.00` bank fee) with `$0.00` variance.
4. **Month-End Adjusting Journal Entries (`AJE-001` to `AJE-005`):**
   - `AJE-001`: Prepaid insurance amortization (`$400.00`)
   - `AJE-002`: Straight-line equipment depreciation (`$300.00`)
   - `AJE-003`: Unbilled month-end utilities accrual (`$120.00`)
   - `AJE-004`: Partial unearned revenue recognition (`$2,000.00`)
   - `AJE-005`: Contra-revenue reclassification for sales returns (`$725.00`)
5. **Financial Statements & Subledger PBC Reports (`02_` through `08_`):**
   - Adjusted Trial Balance balanced at **`$201,435.00`**
   - Net Revenue: **`$30,560.00`** | Gross Profit: **`$12,655.00` (41.41%)** | Net Income: **`-$1,030.00`**
   - Total Assets = Total Liabilities & Equity = **`$167,924.50`**
6. **Automated 6-Tab CPA Month-End Close Binder (`build_close_binder.py` -> `01_Month_End_Close_Binder_2026-11.xlsx`):**
   - Programmatically generated with `openpyxl` using Wall Street/Big 4 color conventions (Blue inputs, Black formulas, Green cross-sheet links) across `WP-00_Index`, `WP-10_Adj_TB`, `WP-20_AJE_Lead`, `WP-30_Cash_Rec`, `WP-40_Prepaid_PPE`, and `WP-50_WC_Subledgers`.
