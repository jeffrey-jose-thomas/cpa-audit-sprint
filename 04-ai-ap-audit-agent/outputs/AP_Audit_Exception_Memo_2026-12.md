# INTERNAL AUDIT & ACCOUNTS PAYABLE EXCEPTION MEMORANDUM

- **Entity:** Pacific Coast Industrial Supply Ltd. (Vancouver, BC)
- **To:** Controller & Vice President of Finance
- **From:** Automated AI AP Audit Agent (Deterministic ICFR Engine)
- **Audit Batch:** `AP-BATCH-2026-12` (December 2026 Vendor Intake)
- **Run Timestamp (UTC):** `2026-12-14T10:00:07.624754+00:00`
- **Accounting Basis / Tax Regime:** Accrual (CAD) | British Columbia 5% GST

---

## 1. Executive Batch Summary

| Batch Metric | Invoice Count | Gross Amount (CAD) | Routing Disposition |
| :--- | :---: | :---: | :--- |
| Total Vendor PDFs Ingested | 10 | $28,826.00 | Extracted via Gemini Interactions API + Pydantic |
| Cleared for ERP Posting | 6 | $14,983.50 | Exported to `ready_to_post_erp_bills.csv` |
| **Quarantined Exceptions** | **4** | **$13,842.50** | **Blocked from ERP; Human Review Required** |

---

## 2. Quarantined Exception Register & Remediation Actions

### Exception #1: CH-4512 -- Cascade Hydraulic Supply Ltd. (V-102)

- **Source PDF:** `INV-2026-407_Cascade_TaxError.pdf`
- **Invoice Date / Due Date:** `2026-12-08` / `2027-01-07` | **PO Reference:** `PO-6107`
- **Stated Amounts (CAD):** Subtotal `$2,000.00` | GST `$240.00` | **Gross Total `$2,240.00`**
- **Triggered Control:** `CTL-AP-03` (**HIGH Severity** -- BC 5% GST Calculation Error)
- **Audit Finding:** Invoice charged $240.00 GST, but 5% BC GST on $2,000.00 is $100.00 (variance: $+140.00).
- **Assigned Action Owner:** Accounts Payable Specialist
- **Required Remediation:** Place invoice on tax/math hold. Request a corrected vendor invoice or credit note reflecting statutory 5% BC GST before posting GST Input Tax Credits.

### Exception #2: SLS-9001 -- Shadow Logistics Shell LLC (V-999)

- **Source PDF:** `INV-2026-408_Shadow_Logistics.pdf`
- **Invoice Date / Due Date:** `2026-12-09` / `2026-12-19` | **PO Reference:** `NONE`
- **Stated Amounts (CAD):** Subtotal `$2,800.00` | GST `$140.00` | **Gross Total `$2,940.00`**
- **Triggered Control:** `CTL-AP-01` (**HIGH Severity** -- Unapproved / Ghost Vendor)
- **Audit Finding:** Vendor ID 'V-999' (Shadow Logistics Shell LLC) does not exist in the Approved Vendor Master table.
- **Assigned Action Owner:** AP Manager / Procurement
- **Required Remediation:** Hold payment immediately. Verify vendor legal entity, CRA Business/GST number, bank wire instructions, and executed Master Service Agreement before vendor onboarding.

### Exception #3: AF-8821 -- Apex Industrial Fasteners Inc. (V-101)

- **Source PDF:** `INV-2026-409_Apex_Duplicate.pdf`
- **Invoice Date / Due Date:** `2026-12-10` / `2027-01-09` | **PO Reference:** `PO-6101`
- **Stated Amounts (CAD):** Subtotal `$1,850.00` | GST `$92.50` | **Gross Total `$1,942.50`**
- **Triggered Control:** `CTL-AP-02` (**HIGH Severity** -- Intra-Batch Duplicate Invoice)
- **Audit Finding:** Invoice 'AF-8821' for Vendor 'V-101' already appeared earlier in the current PDF processing batch.
- **Assigned Action Owner:** Accounts Payable Lead
- **Required Remediation:** Reject duplicate submission and notify vendor. Cross-reference original voucher in ERP to confirm zero double disbursement.

### Exception #4: NSG-7799 -- Northern Safety & Gear Ltd. (V-104)

- **Source PDF:** `INV-2026-410_Northern_PolicyLimit.pdf`
- **Invoice Date / Due Date:** `2026-12-11` / `2027-01-10` | **PO Reference:** `PO-6108`
- **Stated Amounts (CAD):** Subtotal `$6,400.00` | GST `$320.00` | **Gross Total `$6,720.00`**
- **Triggered Control:** `CTL-AP-04` (**MEDIUM Severity** -- Exceeds $5,000.00 CAD Automated Approval Limit)
- **Audit Finding:** Pre-tax subtotal of $6,400.00 CAD exceeds the $5,000.00 automated AP threshold and requires Controller / VP Finance sign-off.
- **Assigned Action Owner:** Controller / VP Finance
- **Required Remediation:** Route invoice and supporting 3-way match packet (PO + Goods Receipt) for manual executive sign-off per the $5,000.00 CAD Delegation of Authority matrix.

---

## 3. Management Sign-Off & Audit Trail Attestation

All 4 exceptions above were automatically prevented from entering `ready_to_post_erp_bills.csv`. No General Ledger posting or cash disbursement may occur for these documents until the assigned action owner documents resolution and approves release.

- **Prepared By:** AI AP Audit Agent (`audit_controls.py` v1.0)
- **Reviewed By (Controller):** ___________________________  **Date:** _______________
