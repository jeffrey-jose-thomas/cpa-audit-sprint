# CPA, Internal Audit & AI Finance Engineering Portfolio

An end-to-end North American accounting, FP&A, IT audit, and AI control engineering portfolio built around **Pacific Coast Industrial Supply Ltd.** (Vancouver, BC wholesale distributor; CAD functional currency; BC 5% GST accrual/perpetual workflow).

## End-to-End Architecture & Data Lineage

`QBO Canada Close (Project 01)` -> `3-Statement FP&A Model (Project 02)` -> `SQL/Python Audit CAATs & RCM (Project 03)` -> `AI AP Audit Agent & ICFR Controls (Project 04)`

## Portfolio Projects & Verified Deliverables

| # | Folder | Domain & Stack | Key Deliverables & Verified Audit / Financial Metrics |
|---|---|---|---|
| **01** | [`01-qbo-month-end-close`](./01-qbo-month-end-close) | **Financial Accounting & Close** (`QBO Canada`, `openpyxl`, `Excel Online`) | Full Nov 2026 cycle, `$0.00`-diff bank rec, 5 AJEs, PBC PDFs, and 6-tab CPA Close Binder (`01_Month_End_Close_Binder_2026-11.xlsx`). **Adj. TB:** `$201,435.00` \| **Net Rev:** `$30,560.00` (`41.41%` GM) \| **Net Income:** `-$1,030.00` \| **Assets = L+E:** `$167,924.50`. |
| **02** | [`02-fpa-3statement-model`](./02-fpa-3statement-model) | **FP&A & Variance Analysis** (`Python`, `JSON`, `Excel Online`) | Automated `period0_actuals.json` extraction + 4-tab 12-month integrated 3-statement model (`02_FPA_3Statement_Model_2027.xlsx`) with Base/Best/Worst scenarios, `$0.00` Balance Sheet checks across all 13 periods, and Dec 2026 Budget vs. Actuals (`+$220.31` NI variance). |
| **03** | [`03-sql-python-audit-caats`](./03-sql-python-audit-caats) | **IT Audit, CAATs & ICFR** (`DuckDB`, `SQL`, `pandas`, `DBeaver`) | 50,000-row GL (`$53.86M` debits) + P2P subledgers in DuckDB, 5 SQL CAATs, Python 3-way match (`03_Audit_CAATs_Exceptions_Report.xlsx`), and COSO/SOX/NI 52-109 Risk & Control Matrix (`03_P2P_Risk_Control_Matrix.xlsx`). **Findings:** `22` exceptions (`$65,146.35` exposure). |
| **04** | [`04-ai-ap-audit-agent`](./04-ai-ap-audit-agent) | **AI Audit Automation & ICFR** (`google-genai`, `Pydantic`, `DuckDB`, `fpdf2`) | Hybrid AI/deterministic AP pipeline: Gemini Interactions API structured PDF extraction paired with 4 hard-coded ICFR gates (`CTL-AP-01`..`04`). **Batch (`10` PDFs / `$28,826.00`):** `6` approved bills (`$14,983.50` ERP CSV) & `4` quarantined exceptions (`$13,842.50` Controller PDF Memo). |

## Quickstart & Local Reproduction

1. Clone the repository (`git clone https://github.com/jeffrey-jose-thomas/cpa-audit-sprint.git`) and activate a Python 3.12 virtual environment (`python3.12 -m venv .venv && source .venv/bin/activate && pip install -r requirements.txt`).
2. **Project 01:** Open `01-qbo-month-end-close/01_Month_End_Close_Binder_2026-11.xlsx` (or run `python 01-qbo-month-end-close/build_close_binder.py`).
3. **Project 02:** Run `python 02-fpa-3statement-model/extract_period0.py` and inspect `02-fpa-3statement-model/02_FPA_3Statement_Model_2027.xlsx`.
4. **Project 03:** Run `generate_audit_data.py` -> `load_duckdb.py` -> `run_3way_match_and_export.py` -> `build_rcm.py` inside `03-sql-python-audit-caats/`.
5. **Project 04:** Add `GEMINI_API_KEY=...` to `.env`, then run `generate_mock_invoices.py` -> `setup_ap_master_db.py` -> `run_ap_audit_agent.py` -> `export_erp_csv.py` -> `generate_exception_memo.py` inside `04-ai-ap-audit-agent/`.
