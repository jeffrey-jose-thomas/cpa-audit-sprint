"""
Day 16 (Micro-Step 2) - Test Gemini Interactions API + Pydantic Structured Output on 1 PDF Invoice
Reads:  04-ai-ap-audit-agent/invoices_pdf/INV-2026-401_Apex_Fasteners.pdf
Calls:  client.interactions.create(...) with response_format=ExtractedInvoice.model_json_schema()
Output: Validated Python/JSON invoice fields printed cleanly in Terminal
"""

import base64
from pathlib import Path
from dotenv import load_dotenv
from google import genai
from pydantic import BaseModel, Field

# 1. Load GEMINI_API_KEY from .env into environment variables
load_dotenv()

BASE_DIR = Path(__file__).resolve().parent
SAMPLE_PDF = BASE_DIR / "invoices_pdf" / "INV-2026-401_Apex_Fasteners.pdf"


# 2. Define Strict Pydantic Schema (The exact "blueprint" Gemini MUST return)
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


def main() -> None:
    if not SAMPLE_PDF.exists():
        raise FileNotFoundError(f"Missing sample PDF: {SAMPLE_PDF}")

    # 3. Read the PDF binary bytes and encode as base64 text for the Interactions API
    pdf_base64 = base64.b64encode(SAMPLE_PDF.read_bytes()).decode("utf-8")

    # 4. Initialize official Google GenAI client (reads GEMINI_API_KEY automatically)
    client = genai.Client(http_options={"api_version": "v1beta"})

    print(f"Sending {SAMPLE_PDF.name} to Gemini Interactions API...\n")

    # 5. Call Gemini Interactions API with Pydantic JSON Schema enforcement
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

    # 6. Extract the JSON text from the final output turn and validate with Pydantic
    data = interaction.model_dump()
    if getattr(interaction, 'output', None):
        out = interaction.output
        raw_json = out.text if hasattr(out, 'text') else out[-1].text
    elif getattr(interaction, 'outputs', None):
        raw_json = interaction.outputs[-1].text
    else:
        # Fallback: locate the final text payload in the serialized Interaction dict
        def find_text(obj):
            if isinstance(obj, dict):
                if 'text' in obj and isinstance(obj['text'], str) and obj['text'].strip().startswith('{'):
                    return obj['text']
                for v in reversed(list(obj.values())):
                    res = find_text(v)
                    if res:
                        return res
            elif isinstance(obj, list):
                for item in reversed(obj):
                    res = find_text(item)
                    if res:
                        return res
            return None
        raw_json = find_text(data)
        if not raw_json:
            raise RuntimeError(f'Could not locate JSON text in Interaction keys: {list(data.keys())}')
    invoice = ExtractedInvoice.model_validate_json(raw_json)

    print("=== VALIDATED PYDANTIC INVOICE OBJECT ===")
    print(invoice.model_dump_json(indent=2))


if __name__ == "__main__":
    main()