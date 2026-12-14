"""
Deterministic Internal Control Over Financial Reporting (ICFR) Rules Engine
for Accounts Payable (AP) Invoice Auditing — Pacific Coast Industrial Supply Ltd.

Executes 4 rule-based CPA audit controls against structured invoice data:
  - CTL-AP-01: Approved Vendor Master & CRA GST Registration Verification (DuckDB)
  - CTL-AP-02: Historical & Intra-Batch Duplicate Invoice Detection (DuckDB + Memory)
  - CTL-AP-03: Line-Item Footing, 5% BC GST, and Total Math Verification (Python)
  - CTL-AP-04: $5,000.00 CAD Automated AP Approval Policy Limit (Python)
"""

from pathlib import Path
from typing import Any
import duckdb

DB_PATH = Path(__file__).resolve().parent / "ap_master.duckdb"
BC_GST_RATE = 0.05
AUTO_APPROVAL_LIMIT_CAD = 5000.00
ROUNDING_TOLERANCE = 0.01


def _to_dict(invoice_data: Any) -> dict[str, Any]:
    """Converts a Pydantic model or dictionary into a standard Python dictionary."""
    if hasattr(invoice_data, "model_dump"):
        return invoice_data.model_dump()
    if isinstance(invoice_data, dict):
        return invoice_data
    raise TypeError("invoice_data must be a Pydantic model or a Python dict.")


def run_all_audit_controls(
    invoice_data: Any,
    seen_batch_invoices: set[tuple[str, str]],
    db_path: Path = DB_PATH,
) -> dict[str, Any]:
    """
    Runs all 4 deterministic ICFR controls on a single extracted vendor invoice.

    Parameters:
      - invoice_data: Extracted invoice fields (Pydantic model or dict).
      - seen_batch_invoices: A set of (vendor_id, invoice_number) pairs already
        processed in the current batch to catch intra-batch duplicates.
      - db_path: Path to ap_master.duckdb (opened strictly in read-only mode).

    Returns:
      A structured audit decision dictionary containing status ('APPROVED_FOR_POSTING'
      or 'QUARANTINED_EXCEPTION'), list of triggered control exceptions, and GL coding.
    """
    inv = _to_dict(invoice_data)
    exceptions: list[dict[str, str]] = []

    vendor_id = str(inv.get("vendor_id", "")).strip().upper()
    vendor_name = str(inv.get("vendor_name", "")).strip()
    invoice_number = str(inv.get("invoice_number", "")).strip().upper()
    po_number = str(inv.get("po_number", "")).strip().upper()
    gst_reg_on_invoice = str(
        inv.get("gst_reg_number", inv.get("vendor_gst_number", ""))
    ).strip().upper()

    subtotal = round(float(inv.get("subtotal", 0.0)), 2)
    gst_amount = round(float(inv.get("gst_amount", 0.0)), 2)
    total_amount = round(float(inv.get("total_amount", 0.0)), 2)
    line_items = inv.get("line_items", []) or []

    default_gl_account = "UNASSIGNED"
    default_gl_name = "UNASSIGNED"
    payment_terms = "UNKNOWN"

    # Connect to DuckDB in read_only=True mode so audit scripts cannot alter master records
    with duckdb.connect(str(db_path), read_only=True) as con:
        # ------------------------------------------------------------------
        # CTL-AP-01: Approved Vendor Master & CRA GST Registration Check
        # ------------------------------------------------------------------
        vendor_row = con.execute(
            """
            SELECT
                vendor_name,
                gst_reg_number,
                approval_status,
                default_gl_account,
                default_gl_name,
                payment_terms
            FROM approved_vendors
            WHERE UPPER(vendor_id) = ?
            """,
            [vendor_id],
        ).fetchone()

        if vendor_row is None:
            exceptions.append({
                "control_id": "CTL-AP-01",
                "severity": "HIGH",
                "issue": "Unapproved / Ghost Vendor",
                "detail": (
                    f"Vendor ID '{vendor_id}' ({vendor_name}) does not exist in the "
                    "Approved Vendor Master table."
                ),
            })
        else:
            (
                master_name,
                master_gst,
                approval_status,
                default_gl_account,
                default_gl_name,
                payment_terms,
            ) = vendor_row
            if str(approval_status).upper() != "APPROVED":
                exceptions.append({
                    "control_id": "CTL-AP-01",
                    "severity": "HIGH",
                    "issue": "Inactive or Blocked Vendor",
                    "detail": f"Vendor '{vendor_id}' ({master_name}) has status '{approval_status}'.",
                })
            if gst_reg_on_invoice and master_gst and gst_reg_on_invoice != str(master_gst).upper():
                exceptions.append({
                    "control_id": "CTL-AP-01",
                    "severity": "MEDIUM",
                    "issue": "CRA GST Registration Mismatch",
                    "detail": (
                        f"Invoice GST# '{gst_reg_on_invoice}' does not match Master GST# '{master_gst}'."
                    ),
                })

        # ------------------------------------------------------------------
        # CTL-AP-02: Historical & Intra-Batch Duplicate Invoice Check
        # ------------------------------------------------------------------
        hist_row = con.execute(
            """
            SELECT erp_doc_id, invoice_date, total_amount, posting_status
            FROM posted_ap_invoices
            WHERE UPPER(vendor_id) = ? AND UPPER(invoice_number) = ?
            """,
            [vendor_id, invoice_number],
        ).fetchone()

        batch_key = (vendor_id, invoice_number)
        if hist_row is not None:
            erp_doc_id, hist_date, hist_amt, post_status = hist_row
            exceptions.append({
                "control_id": "CTL-AP-02",
                "severity": "HIGH",
                "issue": "Historical Duplicate Invoice",
                "detail": (
                    f"Invoice '{invoice_number}' for Vendor '{vendor_id}' was already posted as "
                    f"'{erp_doc_id}' on {hist_date} for ${hist_amt:,.2f} ({post_status})."
                ),
            })
        elif batch_key in seen_batch_invoices:
            exceptions.append({
                "control_id": "CTL-AP-02",
                "severity": "HIGH",
                "issue": "Intra-Batch Duplicate Invoice",
                "detail": (
                    f"Invoice '{invoice_number}' for Vendor '{vendor_id}' already appeared earlier "
                    "in the current PDF processing batch."
                ),
            })
        else:
            seen_batch_invoices.add(batch_key)

    # ----------------------------------------------------------------------
    # CTL-AP-03: Line-Item Footing, 5% BC GST & Total Math Verification
    # ----------------------------------------------------------------------
    if line_items:
        calculated_subtotal = 0.0
        for item in line_items:
            qty = float(item.get("quantity", item.get("qty", 0.0)))
            unit_price = float(item.get("unit_price", 0.0))
            calculated_subtotal += round(qty * unit_price, 2)
        calculated_subtotal = round(calculated_subtotal, 2)

        if abs(calculated_subtotal - subtotal) > ROUNDING_TOLERANCE:
            exceptions.append({
                "control_id": "CTL-AP-03",
                "severity": "HIGH",
                "issue": "Line-Item Footing Error",
                "detail": (
                    f"Sum of line items (${calculated_subtotal:,.2f}) does not equal "
                    f"invoice subtotal (${subtotal:,.2f})."
                ),
            })

    expected_gst = round(subtotal * BC_GST_RATE, 2)
    if abs(gst_amount - expected_gst) > ROUNDING_TOLERANCE:
        variance = round(gst_amount - expected_gst, 2)
        exceptions.append({
            "control_id": "CTL-AP-03",
            "severity": "HIGH",
            "issue": "BC 5% GST Calculation Error",
            "detail": (
                f"Invoice charged ${gst_amount:,.2f} GST, but 5% BC GST on ${subtotal:,.2f} "
                f"is ${expected_gst:,.2f} (variance: ${variance:+,.2f})."
            ),
        })

    expected_total = round(subtotal + gst_amount, 2)
    if abs(total_amount - expected_total) > ROUNDING_TOLERANCE:
        exceptions.append({
            "control_id": "CTL-AP-03",
            "severity": "HIGH",
            "issue": "Invoice Grand Total Math Error",
            "detail": (
                f"Subtotal (${subtotal:,.2f}) + GST (${gst_amount:,.2f}) = ${expected_total:,.2f}, "
                f"which does not equal stated total (${total_amount:,.2f})."
            ),
        })

    # ----------------------------------------------------------------------
    # CTL-AP-04: $5,000.00 CAD Automated AP Approval Policy Limit
    # ----------------------------------------------------------------------
    if subtotal > AUTO_APPROVAL_LIMIT_CAD:
        exceptions.append({
            "control_id": "CTL-AP-04",
            "severity": "MEDIUM",
            "issue": "Exceeds $5,000.00 CAD Automated Approval Limit",
            "detail": (
                f"Pre-tax subtotal of ${subtotal:,.2f} CAD exceeds the ${AUTO_APPROVAL_LIMIT_CAD:,.2f} "
                "automated AP threshold and requires Controller / VP Finance sign-off."
            ),
        })

    audit_status = "APPROVED_FOR_POSTING" if len(exceptions) == 0 else "QUARANTINED_EXCEPTION"

    return {
        "audit_status": audit_status,
        "vendor_id": vendor_id,
        "vendor_name": vendor_name,
        "invoice_number": invoice_number,
        "po_number": po_number,
        "subtotal": subtotal,
        "gst_amount": gst_amount,
        "total_amount": total_amount,
        "default_gl_account": default_gl_account,
        "default_gl_name": default_gl_name,
        "payment_terms": payment_terms,
        "exception_count": len(exceptions),
        "exceptions": exceptions,
    }


if __name__ == "__main__":
    print("=== Running Unit Tests on Deterministic AP Audit Controls ===\n")
    batch_tracker: set[tuple[str, str]] = set()

    test_cases = [
        (
            "Test 1 (Clean Invoice - Apex Fasteners)",
            {
                "vendor_id": "V-101",
                "vendor_name": "Apex Industrial Fasteners Inc.",
                "invoice_number": "AF-8821",
                "po_number": "PO-6101",
                "vendor_gst_number": "849201145RT0001",
                "subtotal": 1850.00,
                "gst_amount": 92.50,
                "total_amount": 1942.50,
                "line_items": [{"qty": 100, "unit_price": 18.50}],
            },
        ),
        (
            "Test 2 (Flaw 1 - 12% Tax Error instead of 5% BC GST)",
            {
                "vendor_id": "V-102",
                "vendor_name": "Cascade Hydraulic Supply Ltd.",
                "invoice_number": "CH-4512",
                "po_number": "PO-6107",
                "vendor_gst_number": "710394821RT0001",
                "subtotal": 2000.00,
                "gst_amount": 240.00,
                "total_amount": 2240.00,
                "line_items": [{"qty": 10, "unit_price": 200.00}],
            },
        ),
        (
            "Test 3 (Flaw 2 - Unapproved Ghost Vendor V-999)",
            {
                "vendor_id": "V-999",
                "vendor_name": "Shadow Logistics Shell LLC",
                "invoice_number": "SLS-9001",
                "po_number": "PO-NONE",
                "vendor_gst_number": "N/A",
                "subtotal": 2800.00,
                "gst_amount": 140.00,
                "total_amount": 2940.00,
                "line_items": [{"qty": 1, "unit_price": 2800.00}],
            },
        ),
        (
            "Test 4 (Flaw 3 - Intra-Batch Duplicate AF-8821)",
            {
                "vendor_id": "V-101",
                "vendor_name": "Apex Industrial Fasteners Inc.",
                "invoice_number": "AF-8821",
                "po_number": "PO-6101",
                "vendor_gst_number": "849201145RT0001",
                "subtotal": 1850.00,
                "gst_amount": 92.50,
                "total_amount": 1942.50,
                "line_items": [{"qty": 100, "unit_price": 18.50}],
            },
        ),
        (
            "Test 5 (Flaw 4 - Exceeds $5,000.00 Policy Limit)",
            {
                "vendor_id": "V-104",
                "vendor_name": "Northern Safety & Gear Ltd.",
                "invoice_number": "NSG-7799",
                "po_number": "PO-6108",
                "vendor_gst_number": "519283746RT0001",
                "subtotal": 6400.00,
                "gst_amount": 320.00,
                "total_amount": 6720.00,
                "line_items": [{"qty": 32, "unit_price": 200.00}],
            },
        ),
        (
            "Test 6 (Historical Duplicate - Already Posted in Nov 2026)",
            {
                "vendor_id": "V-101",
                "vendor_name": "Apex Industrial Fasteners Inc.",
                "invoice_number": "AF-8790",
                "po_number": "PO-6050",
                "vendor_gst_number": "849201145RT0001",
                "subtotal": 2300.00,
                "gst_amount": 115.00,
                "total_amount": 2415.00,
                "line_items": [{"qty": 100, "unit_price": 23.00}],
            },
        ),
    ]

    for label, sample_invoice in test_cases:
        result = run_all_audit_controls(sample_invoice, batch_tracker)
        print(f"{label}:")
        print(
            f"  -> Status: {result['audit_status']} | "
            f"GL: {result['default_gl_account']} ({result['default_gl_name']})"
        )
        for exc in result["exceptions"]:
            print(f"     [{exc['control_id']} | {exc['severity']}] {exc['issue']}: {exc['detail']}")
        print()
