# Project 4: AI Accounts Payable (AP) Audit Agent & Deterministic ICFR Engine

**Entity:** Pacific Coast Industrial Supply Ltd. (Vancouver, BC)  
**Accounting Basis & Jurisdiction:** Accrual Accounting (CAD) | British Columbia 5% GST  
**Tech Stack:** Python 3.12, Google GenAI SDK (`google-genai` Interactions API), `gemini-3.5-flash-lite`, Pydantic v2, DuckDB, `pypdf`, `fpdf2`

---

## 1. Business Objective & Control Architecture

This project implements a **two-stage human-in-the-loop audit pipeline** separating probabilistic AI document reading from deterministic Internal Controls Over Financial Reporting (ICFR):

1. **Stage 1 — Structured AI Extraction (`run_ap_audit_agent.py`):** Sends raw vendor invoice PDFs to Gemini (`gemini-3.5-flash-lite` via the `v1beta` Interactions API) using strict **Pydantic JSON Schema enforcement** (`ExtractedInvoice`). The prompt instructs the model to extract exact printed figures without altering arithmetic errors.
2. **Stage 2 — Deterministic ICFR Rules Engine (`audit_controls.py`):** Evaluates every extracted invoice against a read-only DuckDB master database (`ap_master.duckdb`) and deterministic Python financial rules before routing the bill either to an ERP upload file or a quarantine exception memo.

---

## 2. Deterministic ICFR Controls Enforced

| Control ID | Control Name | Control Type | Technical Implementation | Exception Trigger |
| :--- | :--- | :---: | :--- | :--- |
| **CTL-AP-01** | Approved Vendor & CRA GST Validation | Preventive | Read-only DuckDB lookup against `approved_vendors` | Missing/unapproved `vendor_id` or mismatched CRA GST registration number |
| **CTL-AP-02** | Historical & Intra-Batch Duplicate Check | Preventive | DuckDB lookup against `posted_ap_invoices` + in-memory batch set | Same `(vendor_id, invoice_number)` already posted in ERP or seen earlier in batch |
| **CTL-AP-03** | Line-Item Footing & 5% BC GST Verification | Detective | Python arithmetic check (`$0.01` rounding tolerance) | Line items do not foot to subtotal, tax != `5%` BC GST, or `subtotal + gst != total` |
| **CTL-AP-04** | Delegation of Authority Threshold | Preventive | Python policy threshold check (`$5,000.00 CAD` limit) | Pre-tax invoice subtotal exceeds `$5,000.00 CAD` automated AP limit |

---

## 3. December 2026 Batch Audit Results (`AP-BATCH-2026-12`)

| Routing Disposition | Count | Pre-Tax Subtotal (CAD) | 5% BC GST (CAD) | Gross Total (CAD) | Downstream Artifact |
| :--- | :---: | :---: | :---: | :---: | :--- |
| **Approved for ERP Posting** | 6 | $14,270.00 | $713.50 | **$14,983.50** | `outputs/ready_to_post_erp_bills.csv` |
| **Quarantined Exceptions** | 4 | $13,050.00 | $792.50 | **$13,842.50** | `outputs/AP_Audit_Exception_Memo_2026-12.md` & `.pdf` |
| **Total Batch Ingested** | **10** | **$27,320.00** | **$1,506.00** | **$28,826.00** | `outputs/audit_run_results.json` |

### Summary of Quarantined Exceptions Caught

1. **`INV-2026-407` (`CH-4512` — Cascade Hydraulic Supply Ltd., `$2,240.00 CAD`):** Triggered **`CTL-AP-03`** (`HIGH` severity). Charged `$240.00` tax (12%) instead of statutory 5% BC GST (`$100.00`), preventing a `$140.00` GST Input Tax Credit overstatement.
2. **`INV-2026-408` (`SLS-9001` — Shadow Logistics Shell LLC, `$2,940.00 CAD`):** Triggered **`CTL-AP-01`** (`HIGH` severity). Vendor ID `V-999` is absent from the Approved Vendor Master table.
3. **`INV-2026-409` (`AF-8821` — Apex Industrial Fasteners Inc., `$1,942.50 CAD`):** Triggered **`CTL-AP-02`** (`HIGH` severity). Exact intra-batch duplicate of `INV-2026-401` (`AF-8821`).
4. **`INV-2026-410` (`NSG-7799` — Northern Safety & Gear Ltd., `$6,720.00 CAD`):** Triggered **`CTL-AP-04`** (`MEDIUM` severity). Pre-tax subtotal of `$6,400.00 CAD` exceeds the `$5,000.00 CAD` automated AP threshold and requires Controller sign-off.

---

## 4. Pipeline Execution Order

1. `generate_mock_invoices.py` — Generates 10 synthetic B2B vendor PDFs (6 clean, 4 flawed).
2. `setup_ap_master_db.py` — Builds local DuckDB `approved_vendors` & `posted_ap_invoices` tables.
3. `test_pdf_extraction.py` — Single-PDF Gemini Interactions API + Pydantic smoke test.
4. `audit_controls.py` — Deterministic Python/DuckDB ICFR rules engine + unit tests.
5. `run_ap_audit_agent.py` — End-to-end 10-PDF AI extraction & audit routing orchestrator.
6. `export_erp_csv.py` — Exports balanced GL-coded CSV for approved bills.
7. `generate_exception_memo.py` — Generates Markdown & PDF Controller exception memos.
