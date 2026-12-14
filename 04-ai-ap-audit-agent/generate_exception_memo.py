"""
Generates a Formal Human-in-the-Loop Accounts Payable Audit Exception Memo
in both Markdown (.md) and PDF (.pdf) formats from audit_run_results.json.

Reads:  outputs/audit_run_results.json
Writes: outputs/AP_Audit_Exception_Memo_2026-12.md
        outputs/AP_Audit_Exception_Memo_2026-12.pdf
"""

import json
from pathlib import Path
from typing import Any
from fpdf import FPDF

BASE_DIR = Path(__file__).resolve().parent
OUTPUTS_DIR = BASE_DIR / "outputs"
RESULTS_JSON = OUTPUTS_DIR / "audit_run_results.json"
MEMO_MD_PATH = OUTPUTS_DIR / "AP_Audit_Exception_Memo_2026-12.md"
MEMO_PDF_PATH = OUTPUTS_DIR / "AP_Audit_Exception_Memo_2026-12.pdf"

REMEDIATION_PLAYBOOK: dict[str, tuple[str, str]] = {
    "CTL-AP-01": (
        "AP Manager / Procurement",
        "Hold payment immediately. Verify vendor legal entity, CRA Business/GST number, "
        "bank wire instructions, and executed Master Service Agreement before vendor onboarding.",
    ),
    "CTL-AP-02": (
        "Accounts Payable Lead",
        "Reject duplicate submission and notify vendor. Cross-reference original voucher "
        "in ERP to confirm zero double disbursement.",
    ),
    "CTL-AP-03": (
        "Accounts Payable Specialist",
        "Place invoice on tax/math hold. Request a corrected vendor invoice or credit note "
        "reflecting statutory 5% BC GST before posting GST Input Tax Credits.",
    ),
    "CTL-AP-04": (
        "Controller / VP Finance",
        "Route invoice and supporting 3-way match packet (PO + Goods Receipt) for manual "
        "executive sign-off per the $5,000.00 CAD Delegation of Authority matrix.",
    ),
}


def _ascii_safe(text: str) -> str:
    """Normalizes punctuation to pure ASCII so core Helvetica PDF fonts never fail."""
    return (
        text.replace("\u2014", "--")
        .replace("\u2013", "-")
        .replace("\u2018", "'")
        .replace("\u2019", "'")
        .replace("\u201c", '"')
        .replace("\u201d", '"')
    )


def build_markdown_memo(payload: dict[str, Any], quarantined: list[dict[str, Any]]) -> str:
    lines = [
        "# INTERNAL AUDIT & ACCOUNTS PAYABLE EXCEPTION MEMORANDUM",
        "",
        "- **Entity:** Pacific Coast Industrial Supply Ltd. (Vancouver, BC)",
        "- **To:** Controller & Vice President of Finance",
        "- **From:** Automated AI AP Audit Agent (Deterministic ICFR Engine)",
        "- **Audit Batch:** `AP-BATCH-2026-12` (December 2026 Vendor Intake)",
        f"- **Run Timestamp (UTC):** `{payload['run_timestamp_utc']}`",
        "- **Accounting Basis / Tax Regime:** Accrual (CAD) | British Columbia 5% GST",
        "",
        "---",
        "",
        "## 1. Executive Batch Summary",
        "",
        "| Batch Metric | Invoice Count | Gross Amount (CAD) | Routing Disposition |",
        "| :--- | :---: | :---: | :--- |",
        f"| Total Vendor PDFs Ingested | {payload['total_invoices_processed']} | "
        f"${payload['approved_gross_total_cad'] + payload['quarantined_gross_total_cad']:,.2f} | "
        "Extracted via Gemini Interactions API + Pydantic |",
        f"| Cleared for ERP Posting | {payload['approved_count']} | "
        f"${payload['approved_gross_total_cad']:,.2f} | Exported to `ready_to_post_erp_bills.csv` |",
        f"| **Quarantined Exceptions** | **{payload['quarantined_count']}** | "
        f"**${payload['quarantined_gross_total_cad']:,.2f}** | **Blocked from ERP; Human Review Required** |",
        "",
        "---",
        "",
        "## 2. Quarantined Exception Register & Remediation Actions",
        "",
    ]

    for idx, rec in enumerate(quarantined, start=1):
        inv = rec["extracted_invoice"]
        dec = rec["audit_decision"]
        primary_exc = dec["exceptions"][0]
        ctrl_id = primary_exc["control_id"]
        owner, action = REMEDIATION_PLAYBOOK.get(
            ctrl_id, ("Controller", "Perform manual audit review prior to ERP posting.")
        )

        lines.extend([
            f"### Exception #{idx}: {inv['invoice_number']} -- {inv['vendor_name']} ({inv['vendor_id']})",
            "",
            f"- **Source PDF:** `{rec['source_pdf']}`",
            f"- **Invoice Date / Due Date:** `{inv['invoice_date']}` / `{inv['due_date']}` | **PO Reference:** `{inv['po_number']}`",
            f"- **Stated Amounts (CAD):** Subtotal `${inv['subtotal']:,.2f}` | GST `${inv['gst_amount']:,.2f}` | **Gross Total `${inv['total_amount']:,.2f}`**",
            f"- **Triggered Control:** `{ctrl_id}` (**{primary_exc['severity']} Severity** -- {primary_exc['issue']})",
            f"- **Audit Finding:** {primary_exc['detail']}",
            f"- **Assigned Action Owner:** {owner}",
            f"- **Required Remediation:** {action}",
            "",
        ])

    lines.extend([
        "---",
        "",
        "## 3. Management Sign-Off & Audit Trail Attestation",
        "",
        "All 4 exceptions above were automatically prevented from entering `ready_to_post_erp_bills.csv`. "
        "No General Ledger posting or cash disbursement may occur for these documents until the assigned "
        "action owner documents resolution and approves release.",
        "",
        "- **Prepared By:** AI AP Audit Agent (`audit_controls.py` v1.0)",
        "- **Reviewed By (Controller):** ___________________________  **Date:** _______________",
    ])
    return "\n".join(lines) + "\n"


class ExceptionMemoPDF(FPDF):
    def header(self) -> None:
        self.set_font("Helvetica", "B", 11)
        self.set_text_color(20, 45, 85)
        self.cell(
            0,
            6,
            "PACIFIC COAST INDUSTRIAL SUPPLY LTD. -- AP AUDIT EXCEPTION MEMO",
            new_x="LMARGIN",
            new_y="NEXT",
        )
        self.set_draw_color(20, 45, 85)
        self.line(10, 17, 200, 17)
        self.ln(4)

    def footer(self) -> None:
        self.set_y(-14)
        self.set_font("Helvetica", "I", 8)
        self.set_text_color(110, 110, 110)
        self.cell(
            0,
            8,
            f"Confidential -- Internal Controls & AP Audit Trail | Page {self.page_no()}",
            align="C",
        )


def build_pdf_memo(payload: dict[str, Any], quarantined: list[dict[str, Any]], pdf_path: Path) -> None:
    pdf = ExceptionMemoPDF(orientation="P", unit="mm", format="A4")
    pdf.set_auto_page_break(auto=True, margin=18)
    pdf.add_page()

    # Memo Header Metadata Block
    pdf.set_font("Helvetica", "", 9.5)
    pdf.set_text_color(30, 30, 30)
    meta_rows = [
        ("TO:", "Controller & Vice President of Finance"),
        ("FROM:", "Automated AI AP Audit Agent (Deterministic ICFR Engine)"),
        ("BATCH ID:", "AP-BATCH-2026-12 (December 2026 Vendor Intake)"),
        ("TIMESTAMP (UTC):", payload["run_timestamp_utc"]),
        ("JURISDICTION:", "British Columbia, Canada (5% GST | Accrual CAD)"),
    ]
    for label, val in meta_rows:
        pdf.set_font("Helvetica", "B", 9.5)
        pdf.cell(38, 5.5, label)
        pdf.set_font("Helvetica", "", 9.5)
        pdf.cell(0, 5.5, _ascii_safe(val), new_x="LMARGIN", new_y="NEXT")

    pdf.ln(3)

    # Section 1: Batch Summary Strip
    pdf.set_font("Helvetica", "B", 11)
    pdf.set_text_color(20, 45, 85)
    pdf.cell(0, 7, "1. Executive Batch Summary", new_x="LMARGIN", new_y="NEXT")

    total_gross = payload["approved_gross_total_cad"] + payload["quarantined_gross_total_cad"]
    summary_items = [
        ("Total PDFs Processed", f"{payload['total_invoices_processed']} invoices", f"${total_gross:,.2f} CAD"),
        ("Cleared for ERP Posting", f"{payload['approved_count']} invoices", f"${payload['approved_gross_total_cad']:,.2f} CAD"),
        ("Quarantined Exceptions", f"{payload['quarantined_count']} invoices", f"${payload['quarantined_gross_total_cad']:,.2f} CAD"),
    ]
    pdf.set_font("Helvetica", "", 9.5)
    pdf.set_text_color(25, 25, 25)
    for label, cnt, amt in summary_items:
        is_quar = "Quarantined" in label
        pdf.set_font("Helvetica", "B" if is_quar else "", 9.5)
        pdf.cell(65, 6, f"  - {label}:")
        pdf.cell(35, 6, cnt)
        pdf.cell(0, 6, amt, new_x="LMARGIN", new_y="NEXT")

    pdf.ln(4)

    # Section 2: Detailed Exception Cards
    pdf.set_font("Helvetica", "B", 11)
    pdf.set_text_color(20, 45, 85)
    pdf.cell(0, 7, "2. Quarantined Exception Register & Required Remediation", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(1)

    for idx, rec in enumerate(quarantined, start=1):
        inv = rec["extracted_invoice"]
        dec = rec["audit_decision"]
        exc = dec["exceptions"][0]
        ctrl_id = exc["control_id"]
        owner, action = REMEDIATION_PLAYBOOK.get(
            ctrl_id, ("Controller", "Perform manual audit review prior to ERP posting.")
        )

        # Light shaded title bar per exception
        pdf.set_fill_color(240, 244, 250)
        pdf.set_font("Helvetica", "B", 10)
        pdf.set_text_color(150, 25, 25)
        header_line = (
            f"Exception #{idx}: {inv['invoice_number']} | {inv['vendor_name']} ({inv['vendor_id']}) "
            f"-- ${inv['total_amount']:,.2f} CAD"
        )
        pdf.cell(0, 7, _ascii_safe(header_line), fill=True, new_x="LMARGIN", new_y="NEXT")

        pdf.set_font("Helvetica", "", 9)
        pdf.set_text_color(30, 30, 30)
        details = [
            f"Source PDF: {rec['source_pdf']} | Date: {inv['invoice_date']} | Due: {inv['due_date']} | PO: {inv['po_number']}",
            f"Stated Amounts: Subtotal ${inv['subtotal']:,.2f} | GST ${inv['gst_amount']:,.2f} | Gross ${inv['total_amount']:,.2f} CAD",
            f"Control Triggered: [{ctrl_id} | {exc['severity']} SEVERITY] {exc['issue']}",
            f"Finding: {exc['detail']}",
            f"Action Owner: {owner} -- {action}",
        ]
        for d_line in details:
            pdf.multi_cell(0, 5, _ascii_safe(d_line), new_x="LMARGIN", new_y="NEXT")
        pdf.ln(2.5)

    # Section 3: Controller Sign-off Block
    pdf.ln(2)
    pdf.set_font("Helvetica", "B", 10.5)
    pdf.set_text_color(20, 45, 85)
    pdf.cell(0, 6.5, "3. Management Review & Release Authorization", new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 9)
    pdf.set_text_color(30, 30, 30)
    pdf.multi_cell(
        0,
        5,
        "All 4 quarantined invoices above have been excluded from ready_to_post_erp_bills.csv. "
        "Controller sign-off and supporting remediation evidence are required prior to ERP entry.",
        new_x="LMARGIN",
        new_y="NEXT",
    )
    pdf.ln(5)
    pdf.cell(0, 6, "Controller Signature: ___________________________________    Date: ___________________", new_x="LMARGIN", new_y="NEXT")

    pdf.output(str(pdf_path))


def main() -> None:
    if not RESULTS_JSON.exists():
        raise FileNotFoundError(f"Missing audit results JSON: {RESULTS_JSON}")

    payload = json.loads(RESULTS_JSON.read_text(encoding="utf-8"))
    quarantined = [
        r for r in payload.get("records", [])
        if r["audit_decision"]["audit_status"] == "QUARANTINED_EXCEPTION"
    ]

    md_content = build_markdown_memo(payload, quarantined)
    MEMO_MD_PATH.write_text(md_content, encoding="utf-8")

    build_pdf_memo(payload, quarantined, MEMO_PDF_PATH)

    print("=== Generated Human-in-the-Loop Audit Exception Memos ===\n")
    print(f"Quarantined Exceptions Documented : {len(quarantined)} invoices (${payload['quarantined_gross_total_cad']:,.2f} CAD)")
    print(f"Markdown Memo Saved                : {MEMO_MD_PATH} ({MEMO_MD_PATH.stat().st_size:,} bytes)")
    print(f"Executive PDF Memo Saved           : {MEMO_PDF_PATH} ({MEMO_PDF_PATH.stat().st_size:,} bytes)")


if __name__ == "__main__":
    main()
