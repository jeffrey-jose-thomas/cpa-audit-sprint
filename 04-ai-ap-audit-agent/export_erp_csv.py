"""
Generates a Ready-to-Post ERP Accounts Payable Import CSV from audit_run_results.json.

Reads:  outputs/audit_run_results.json
Writes: outputs/ready_to_post_erp_bills.csv

Includes full double-entry General Ledger coding for Pacific Coast Industrial Supply Ltd.:
  - Debit:  Default Expense / Inventory Account (1300, 5020, or 6060) for pre-tax subtotal
  - Debit:  2300 Net GST Recoverable (Input Tax Credit) for 5% BC GST
  - Credit: 2000 Accounts Payable for gross invoice total
"""

import csv
import json
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
OUTPUTS_DIR = BASE_DIR / "outputs"
RESULTS_JSON = OUTPUTS_DIR / "audit_run_results.json"
ERP_CSV_PATH = OUTPUTS_DIR / "ready_to_post_erp_bills.csv"

ERP_BATCH_ID = "AP-BATCH-2026-12"
GST_ITC_ACCOUNT = "2300"
AP_CONTROL_ACCOUNT = "2000"


def main() -> None:
    if not RESULTS_JSON.exists():
        raise FileNotFoundError(f"Missing audit results file: {RESULTS_JSON}")

    payload = json.loads(RESULTS_JSON.read_text(encoding="utf-8"))
    records = payload.get("records", [])

    approved_records = [
        r for r in records if r["audit_decision"]["audit_status"] == "APPROVED_FOR_POSTING"
    ]

    fieldnames = [
        "erp_batch_id",
        "source_pdf",
        "vendor_id",
        "vendor_name",
        "invoice_number",
        "invoice_date",
        "due_date",
        "po_number",
        "payment_terms",
        "currency",
        "debit_gl_account",
        "debit_gl_name",
        "debit_subtotal_cad",
        "debit_gst_itc_account",
        "debit_gst_itc_cad",
        "credit_ap_account",
        "credit_ap_total_cad",
        "audit_status",
    ]

    rows: list[dict[str, str]] = []
    total_debit_subtotal = 0.0
    total_debit_gst = 0.0
    total_credit_ap = 0.0

    for rec in approved_records:
        inv = rec["extracted_invoice"]
        dec = rec["audit_decision"]

        subtotal = round(float(inv["subtotal"]), 2)
        gst = round(float(inv["gst_amount"]), 2)
        total = round(float(inv["total_amount"]), 2)

        # Automated double-entry assertion per invoice before writing to ERP file
        if round(subtotal + gst, 2) != total:
            raise ValueError(
                f"Double-entry mismatch on {inv['invoice_number']}: "
                f"{subtotal} + {gst} != {total}"
            )

        total_debit_subtotal = round(total_debit_subtotal + subtotal, 2)
        total_debit_gst = round(total_debit_gst + gst, 2)
        total_credit_ap = round(total_credit_ap + total, 2)

        rows.append({
            "erp_batch_id": ERP_BATCH_ID,
            "source_pdf": rec["source_pdf"],
            "vendor_id": dec["vendor_id"],
            "vendor_name": dec["vendor_name"],
            "invoice_number": dec["invoice_number"],
            "invoice_date": inv["invoice_date"],
            "due_date": inv["due_date"],
            "po_number": dec["po_number"],
            "payment_terms": dec["payment_terms"],
            "currency": inv["currency"],
            "debit_gl_account": dec["default_gl_account"],
            "debit_gl_name": dec["default_gl_name"],
            "debit_subtotal_cad": f"{subtotal:.2f}",
            "debit_gst_itc_account": GST_ITC_ACCOUNT,
            "debit_gst_itc_cad": f"{gst:.2f}",
            "credit_ap_account": AP_CONTROL_ACCOUNT,
            "credit_ap_total_cad": f"{total:.2f}",
            "audit_status": dec["audit_status"],
        })

    with ERP_CSV_PATH.open("w", newline="", encoding="utf-8") as csv_file:
        writer = csv.DictWriter(csv_file, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)

    print(f"=== Generated Ready-to-Post ERP CSV: {ERP_CSV_PATH.name} ===\n")
    print(f"Batch ID               : {ERP_BATCH_ID}")
    print(f"Approved Bills Exported: {len(rows)}")
    print(f"Total Debits (Net Sub) : ${total_debit_subtotal:,.2f} CAD (GL 1300 / 5020 / 6060)")
    print(f"Total Debits (GST ITC) : ${total_debit_gst:,.2f} CAD (GL 2300 Net GST Recoverable)")
    print(f"Total Credits (AP)     : ${total_credit_ap:,.2f} CAD (GL 2000 Accounts Payable)")
    print(
        f"Double-Entry Tie-Out   : "
        f"${round(total_debit_subtotal + total_debit_gst - total_credit_ap, 2):.2f} difference\n"
    )
    print("Preview of exported rows:")
    for r in rows:
        print(
            f"  {r['invoice_number']:<10} | {r['vendor_id']} | Dr {r['debit_gl_account']} "
            f"${float(r['debit_subtotal_cad']):>8,.2f} | Dr 2300 ${float(r['debit_gst_itc_cad']):>6,.2f} | "
            f"Cr 2000 ${float(r['credit_ap_total_cad']):>8,.2f}"
        )


if __name__ == "__main__":
    main()
