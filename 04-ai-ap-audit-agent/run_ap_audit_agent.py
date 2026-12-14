"""
End-to-End AI Accounts Payable (AP) Audit Agent — Pacific Coast Industrial Supply Ltd.

Pipeline Architecture:
  1. Reads all 10 vendor invoice PDFs inside invoices_pdf/ in sorted order.
  2. Sends each PDF to Gemini (gemini-3.5-flash-lite via v1beta Interactions API)
     with strict Pydantic JSON Schema enforcement (ExtractedInvoice).
  3. Passes the validated invoice object into the deterministic Python/DuckDB
     ICFR rules engine (audit_controls.run_all_audit_controls).
  4. Saves the complete structured audit trail to outputs/audit_run_results.json
     for downstream ERP CSV and Audit Exception Memo generation.
"""

import base64
import json
import time
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from dotenv import load_dotenv
from google import genai
from pydantic import BaseModel, Field

from audit_controls import run_all_audit_controls

# Load GEMINI_API_KEY from the project root .env file
load_dotenv()

BASE_DIR = Path(__file__).resolve().parent
INVOICES_DIR = BASE_DIR / "invoices_pdf"
OUTPUTS_DIR = BASE_DIR / "outputs"
RESULTS_JSON = OUTPUTS_DIR / "audit_run_results.json"


# ---------------------------------------------------------------------------
# 1. Pydantic Structured Output Blueprint (Must match printed invoice fields)
# ---------------------------------------------------------------------------
class InvoiceLineItem(BaseModel):
    sku: str = Field(description="Item SKU code printed on the invoice")
    description: str = Field(description="Product or service description")
    quantity: float = Field(description="Quantity billed")
    unit_price: float = Field(description="Unit price in CAD")
    line_total: float = Field(description="Line total amount in CAD")


class ExtractedInvoice(BaseModel):
    vendor_id: str = Field(description="Vendor ID printed on the invoice, e.g., V-101")
    vendor_name: str = Field(description="Legal name of the vendor")
    gst_reg_number: str = Field(description="Vendor GST/HST registration number, or N/A if absent")
    invoice_number: str = Field(description="Unique invoice number, e.g., AF-8821")
    invoice_date: str = Field(description="Invoice date in YYYY-MM-DD format")
    due_date: str = Field(description="Payment due date in YYYY-MM-DD format")
    po_number: str = Field(description="Purchase Order number, or NONE if absent")
    currency: str = Field(description="3-letter currency code, e.g., CAD")
    line_items: list[InvoiceLineItem] = Field(description="All line items on the invoice")
    subtotal: float = Field(description="Pre-tax subtotal printed on the invoice")
    gst_amount: float = Field(description="GST/tax amount printed on the invoice")
    total_amount: float = Field(description="Final total due printed on the invoice")


# ---------------------------------------------------------------------------
# 2. Gemini Interactions API Extraction Helper
# ---------------------------------------------------------------------------
def _extract_json_payload(interaction: Any) -> str:
    """Safely extracts the final JSON string from a google-genai Interaction response."""
    if getattr(interaction, "output", None):
        out = interaction.output
        return out.text if hasattr(out, "text") else out[-1].text
    if getattr(interaction, "outputs", None):
        return interaction.outputs[-1].text

    data = interaction.model_dump()

    def find_text(obj: Any) -> str | None:
        if isinstance(obj, dict):
            if "text" in obj and isinstance(obj["text"], str) and obj["text"].strip().startswith("{"):
                return obj["text"]
            for value in reversed(list(obj.values())):
                found = find_text(value)
                if found:
                    return found
        elif isinstance(obj, list):
            for item in reversed(obj):
                found = find_text(item)
                if found:
                    return found
        return None

    raw_json = find_text(data)
    if not raw_json:
        raise RuntimeError(f"Could not locate JSON text in Interaction keys: {list(data.keys())}")
    return raw_json


def extract_invoice_from_pdf(client: genai.Client, pdf_path: Path) -> ExtractedInvoice:
    """Sends a single PDF to Gemini and returns a validated ExtractedInvoice object."""
    pdf_base64 = base64.b64encode(pdf_path.read_bytes()).decode("utf-8")

    interaction = client.interactions.create(
        model="gemini-3.5-flash-lite",
        input=[
            {
                "type": "text",
                "text": (
                    "You are an Accounts Payable intake specialist. Extract all header fields, "
                    "line items, and monetary totals exactly as printed on this vendor invoice PDF. "
                    "Do not recalculate or fix any math errors—report the exact numbers shown."
                ),
            },
            {
                "type": "document",
                "data": pdf_base64,
                "mime_type": "application/pdf",
            },
        ],
        response_format=ExtractedInvoice.model_json_schema(),
        response_mime_type="application/json",
    )

    raw_json = _extract_json_payload(interaction)
    return ExtractedInvoice.model_validate_json(raw_json)


# ---------------------------------------------------------------------------
# 3. Main Batch Orchestrator
# ---------------------------------------------------------------------------
def main() -> None:
    OUTPUTS_DIR.mkdir(parents=True, exist_ok=True)
    pdf_files = sorted(INVOICES_DIR.glob("*.pdf"))

    if not pdf_files:
        raise FileNotFoundError(f"No PDF invoices found in {INVOICES_DIR}")

    client = genai.Client(http_options={"api_version": "v1beta"})
    seen_batch_invoices: set[tuple[str, str]] = set()
    audit_records: list[dict[str, Any]] = []

    print(f"=== Starting AI AP Audit Agent on {len(pdf_files)} Vendor PDFs ===\n")

    for idx, pdf_path in enumerate(pdf_files, start=1):
        print(f"[{idx:02d}/{len(pdf_files):02d}] Processing {pdf_path.name} ...")

        # Stage 1: AI PDF Extraction -> Validated Pydantic Schema
        extracted = extract_invoice_from_pdf(client, pdf_path)

        # Stage 2: Deterministic ICFR Audit Controls (DuckDB + Python Math/Policy)
        audit_decision = run_all_audit_controls(extracted, seen_batch_invoices)

        record = {
            "source_pdf": pdf_path.name,
            "extracted_invoice": extracted.model_dump(),
            "audit_decision": audit_decision,
        }
        audit_records.append(record)

        status = audit_decision["audit_status"]
        if status == "APPROVED_FOR_POSTING":
            print(
                f"        -> APPROVED | {extracted.vendor_id} | Inv# {extracted.invoice_number} | "
                f"Total: ${extracted.total_amount:,.2f} | GL: {audit_decision['default_gl_account']} "
                f"({audit_decision['default_gl_name']})"
            )
        else:
            print(
                f"        -> QUARANTINED | {extracted.vendor_id} | Inv# {extracted.invoice_number} | "
                f"Total: ${extracted.total_amount:,.2f}"
            )
            for exc in audit_decision["exceptions"]:
                print(f"           * [{exc['control_id']} | {exc['severity']}] {exc['issue']}: {exc['detail']}")

        # Brief pacing pause between API calls to stay comfortably within rate limits
        if idx < len(pdf_files):
            time.sleep(1.5)

    approved = [r for r in audit_records if r["audit_decision"]["audit_status"] == "APPROVED_FOR_POSTING"]
    quarantined = [r for r in audit_records if r["audit_decision"]["audit_status"] == "QUARANTINED_EXCEPTION"]

    approved_total = round(sum(r["extracted_invoice"]["total_amount"] for r in approved), 2)
    quarantined_total = round(sum(r["extracted_invoice"]["total_amount"] for r in quarantined), 2)

    summary_payload = {
        "run_timestamp_utc": datetime.now(timezone.utc).isoformat(),
        "company_name": "Pacific Coast Industrial Supply Ltd.",
        "model_used": "gemini-3.5-flash-lite",
        "total_invoices_processed": len(audit_records),
        "approved_count": len(approved),
        "approved_gross_total_cad": approved_total,
        "quarantined_count": len(quarantined),
        "quarantined_gross_total_cad": quarantined_total,
        "records": audit_records,
    }

    RESULTS_JSON.write_text(json.dumps(summary_payload, indent=2), encoding="utf-8")

    print("\n=== BATCH AUDIT SUMMARY ===")
    print(f"Total Invoices Audited : {len(audit_records)}")
    print(f"Approved for Posting   : {len(approved)} invoices (${approved_total:,.2f} CAD)")
    print(f"Quarantined Exceptions : {len(quarantined)} invoices (${quarantined_total:,.2f} CAD)")
    print(f"Saved full audit trail : {RESULTS_JSON}")


if __name__ == "__main__":
    main()
