"""
Day 15 - Generate 10 Realistic Vendor PDF Invoices for Pacific Coast Industrial Supply Ltd.
- 6 Clean Invoices (valid approved vendors, exact 5% BC GST math, unique invoice numbers, under $5,000 policy limit)
- 4 Flawed Invoices (1 deliberate audit control failure per invoice:
    1. MATH_GST_ERROR: Wrong BC GST tax calculation ($240.00 instead of $100.00)
    2. UNAPPROVED_VENDOR: Vendor V-999 (Shadow Logistics Shell LLC) not on Approved Vendor Master
    3. DUPLICATE_INVOICE: Duplicate invoice number AF-8821 resubmitted for $1,942.50
    4. POLICY_LIMIT_EXCEEDED: Total $6,720.00 exceeds $5,000.00 automated AP approval limit
  )
"""

from pathlib import Path
from fpdf import FPDF
from pypdf import PdfReader

# Define output folder relative to this script's location
BASE_DIR = Path(__file__).resolve().parent
PDF_DIR = BASE_DIR / "invoices_pdf"
PDF_DIR.mkdir(parents=True, exist_ok=True)


# 10 Realistic Vendor Invoices (Buyer: Pacific Coast Industrial Supply Ltd., Vancouver, BC, CAD)
INVOICES = [
    # --- 6 CLEAN INVOICES ---
    {
        "filename": "INV-2026-401_Apex_Fasteners.pdf",
        "vendor_id": "V-101",
        "vendor_name": "Apex Industrial Fasteners Inc.",
        "vendor_address": "1420 United Blvd, Coquitlam, BC V3K 6Y2",
        "gst_reg": "849201145RT0001",
        "invoice_number": "AF-8821",
        "invoice_date": "2026-12-02",
        "due_date": "2027-01-01",
        "po_number": "PO-6101",
        "items": [
            ("IND-101", "Grade-8 Hex Bolt Kit (Box of 500)", 10, 125.00),
            ("IND-102", "Stainless Lock Washer Assortment", 12, 50.00),
        ],
        "subtotal": 1850.00,
        "gst_amount": 92.50,
        "total_amount": 1942.50,
        "notes": "Net 30 Days. Shipped via Purolator Ground. BC PST Exempt (Resale Inventory).",
    },
    {
        "filename": "INV-2026-402_Cascade_Hydraulic.pdf",
        "vendor_id": "V-102",
        "vendor_name": "Cascade Hydraulic Supply Ltd.",
        "vendor_address": "7850 River Road, Richmond, BC V6X 1X7",
        "gst_reg": "710394821RT0001",
        "invoice_number": "CH-4490",
        "invoice_date": "2026-12-03",
        "due_date": "2027-01-02",
        "po_number": "PO-6102",
        "items": [
            ("IND-204", "High-Pressure Hydraulic Hose Assembly (50ft)", 8, 275.00),
            ("IND-209", "Brass Quick-Disconnect Coupler Set", 15, 80.00),
        ],
        "subtotal": 3400.00,
        "gst_amount": 170.00,
        "total_amount": 3570.00,
        "notes": "Net 30 Days. Delivered to Vancouver Main Warehouse.",
    },
    {
        "filename": "INV-2026-403_Pacific_Packaging.pdf",
        "vendor_id": "V-103",
        "vendor_name": "Pacific Rim Packaging Corp.",
        "vendor_address": "9120 196A Street, Langley, BC V1M 3B4",
        "gst_reg": "602918473RT0001",
        "invoice_number": "PRP-1920",
        "invoice_date": "2026-12-04",
        "due_date": "2027-01-03",
        "po_number": "PO-6103",
        "items": [
            ("PKG-011", "Heavy-Duty Corrugated Shipping Cartons (Bundle/50)", 16, 45.00),
            ("PKG-018", "Industrial Stretch Wrap Film (18-inch Roll)", 20, 26.00),
        ],
        "subtotal": 1240.00,
        "gst_amount": 62.00,
        "total_amount": 1302.00,
        "notes": "Net 30 Days. Warehouse packaging supplies.",
    },
    {
        "filename": "INV-2026-404_Northern_Safety.pdf",
        "vendor_id": "V-104",
        "vendor_name": "Northern Safety & Gear Ltd.",
        "vendor_address": "3310 Boundary Road, Burnaby, BC V5M 4A4",
        "gst_reg": "519283746RT0001",
        "invoice_number": "NSG-7731",
        "invoice_date": "2026-12-05",
        "due_date": "2027-01-04",
        "po_number": "PO-6104",
        "items": [
            ("SAF-301", "CSA Class-1 Steel-Toe Work Boots (Bulk Order)", 10, 180.00),
            ("SAF-305", "ANSI Cut-Resistant Kevlar Gloves (12-Pack)", 10, 80.00),
        ],
        "subtotal": 2600.00,
        "gst_amount": 130.00,
        "total_amount": 2730.00,
        "notes": "Net 30 Days. Warehouse PPE compliance restock.",
    },
    {
        "filename": "INV-2026-405_Fraser_Freight.pdf",
        "vendor_id": "V-105",
        "vendor_name": "Fraser Valley Freight Lines",
        "vendor_address": "10450 176 Street, Surrey, BC V4N 4E3",
        "gst_reg": "492817365RT0001",
        "invoice_number": "FVF-5518",
        "invoice_date": "2026-12-06",
        "due_date": "2027-01-05",
        "po_number": "PO-6105",
        "items": [
            ("FRT-001", "LTL Pallet Freight - Calgary to Vancouver Route", 2, 490.00),
        ],
        "subtotal": 980.00,
        "gst_amount": 49.00,
        "total_amount": 1029.00,
        "notes": "Net 30 Days. Bill of Lading #BOL-88412 attached.",
    },
    {
        "filename": "INV-2026-406_Metro_Lubricants.pdf",
        "vendor_id": "V-106",
        "vendor_name": "Metro Industrial Lubricants",
        "vendor_address": "2280 Harvester Road, Delta, BC V4G 1H2",
        "gst_reg": "384756920RT0001",
        "invoice_number": "MIL-3309",
        "invoice_date": "2026-12-07",
        "due_date": "2027-01-06",
        "po_number": "PO-6106",
        "items": [
            ("LUB-501", "Synthetic ISO-46 Hydraulic Oil (205L Drum)", 4, 825.00),
            ("LUB-509", "High-Temp Lithium Complex Grease (Case/10)", 6, 150.00),
        ],
        "subtotal": 4200.00,
        "gst_amount": 210.00,
        "total_amount": 4410.00,
        "notes": "Net 30 Days. Hazardous materials manifest verified.",
    },
    # --- 4 FLAWED INVOICES (DELIBERATE AUDIT EXCEPTIONS) ---
    {
        "filename": "INV-2026-407_Cascade_TaxError.pdf",
        "vendor_id": "V-102",
        "vendor_name": "Cascade Hydraulic Supply Ltd.",
        "vendor_address": "7850 River Road, Richmond, BC V6X 1X7",
        "gst_reg": "710394821RT0001",
        "invoice_number": "CH-4512",
        "invoice_date": "2026-12-08",
        "due_date": "2027-01-07",
        "po_number": "PO-6107",
        "items": [
            ("IND-212", "Stainless Steel Control Valve 2-Inch", 5, 400.00),
        ],
        "subtotal": 2000.00,
        "gst_amount": 240.00,  # FLAW 1: Billed 12% ($240.00) instead of 5% BC GST ($100.00)
        "total_amount": 2240.00,
        "notes": "Net 30 Days. Standard valve order.",
    },
    {
        "filename": "INV-2026-408_Shadow_Logistics.pdf",
        "vendor_id": "V-999",  # FLAW 2: Unapproved / Ghost vendor not on Vendor Master
        "vendor_name": "Shadow Logistics Shell LLC",
        "vendor_address": "PO Box 9912, Wilmington, DE 19801",
        "gst_reg": "N/A",
        "invoice_number": "SLS-9001",
        "invoice_date": "2026-12-09",
        "due_date": "2026-12-19",
        "po_number": "NONE",
        "items": [
            ("SVC-999", "Expedited Supply Chain Consulting & Routing Retainer", 1, 2800.00),
        ],
        "subtotal": 2800.00,
        "gst_amount": 140.00,
        "total_amount": 2940.00,
        "notes": "Due upon receipt. Wire transfer requested.",
    },
    {
        "filename": "INV-2026-409_Apex_Duplicate.pdf",
        "vendor_id": "V-101",
        "vendor_name": "Apex Industrial Fasteners Inc.",
        "vendor_address": "1420 United Blvd, Coquitlam, BC V3K 6Y2",
        "gst_reg": "849201145RT0001",
        "invoice_number": "AF-8821",  # FLAW 3: Exact duplicate of INV-2026-401 (AF-8821)
        "invoice_date": "2026-12-10",
        "due_date": "2027-01-09",
        "po_number": "PO-6101",
        "items": [
            ("IND-101", "Grade-8 Hex Bolt Kit (Box of 500)", 10, 125.00),
            ("IND-102", "Stainless Lock Washer Assortment", 12, 50.00),
        ],
        "subtotal": 1850.00,
        "gst_amount": 92.50,
        "total_amount": 1942.50,
        "notes": "Net 30 Days. Copy / Re-submission of December fastener shipment.",
    },
    {
        "filename": "INV-2026-410_Northern_PolicyLimit.pdf",
        "vendor_id": "V-104",
        "vendor_name": "Northern Safety & Gear Ltd.",
        "vendor_address": "3310 Boundary Road, Burnaby, BC V5M 4A4",
        "gst_reg": "519283746RT0001",
        "invoice_number": "NSG-7799",
        "invoice_date": "2026-12-11",
        "due_date": "2027-01-10",
        "po_number": "PO-6108",
        "items": [
            ("SAF-410", "Automated Warehouse Gas Detection & Fall Arrest System", 2, 3200.00),
        ],
        "subtotal": 6400.00,
        "gst_amount": 320.00,
        "total_amount": 6720.00,  # FLAW 4: Exceeds $5,000.00 automated AP policy threshold
        "notes": "Net 30 Days. Facility safety upgrade equipment.",
    },
]


def render_invoice_pdf(inv: dict, output_path: Path) -> None:
    """Render a clean, professional B2B vendor invoice PDF using fpdf2."""
    pdf = FPDF(orientation="P", unit="mm", format="Letter")
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()

    # Header Banner
    pdf.set_fill_color(27, 54, 93)  # Deep Navy
    pdf.rect(10, 10, 196, 22, style="F")
    pdf.set_xy(14, 14)
    pdf.set_font("Helvetica", "B", 15)
    pdf.set_text_color(255, 255, 255)
    pdf.cell(120, 7, inv["vendor_name"], ln=False)
    pdf.set_font("Helvetica", "B", 14)
    pdf.cell(68, 7, "VENDOR INVOICE", align="R", ln=True)

    pdf.set_xy(14, 22)
    pdf.set_font("Helvetica", "", 9)
    pdf.set_text_color(220, 230, 242)
    pdf.cell(120, 5, f"{inv['vendor_address']} | GST/HST Reg: {inv['gst_reg']}", ln=False)
    pdf.cell(68, 5, f"Vendor ID: {inv['vendor_id']}", align="R", ln=True)

    # Bill To & Invoice Metadata Block
    pdf.set_text_color(20, 20, 20)
    pdf.set_xy(10, 38)
    pdf.set_font("Helvetica", "B", 10)
    pdf.cell(105, 6, "BILL TO:", ln=False)
    pdf.cell(91, 6, "INVOICE DETAILS:", ln=True)

    pdf.set_font("Helvetica", "", 9.5)
    meta_rows = [
        ("Pacific Coast Industrial Supply Ltd.", f"Invoice Number:  {inv['invoice_number']}"),
        ("880 Industrial Way, Vancouver, BC V6A 2W9", f"Invoice Date:    {inv['invoice_date']}"),
        ("Accounts Payable Dept (ap@pacificcoast.ca)", f"Due Date:        {inv['due_date']}"),
        ("Currency: CAD | BC PST Resale Cert #BC-44910", f"PO Number:       {inv['po_number']}"),
    ]
    for left_txt, right_txt in meta_rows:
        pdf.cell(105, 5.5, left_txt, ln=False)
        pdf.cell(91, 5.5, right_txt, ln=True)

    pdf.ln(6)

    # Line Items Table Header
    pdf.set_fill_color(235, 240, 246)
    pdf.set_font("Helvetica", "B", 9.5)
    pdf.cell(26, 8, "SKU", border=1, fill=True)
    pdf.cell(96, 8, "Description", border=1, fill=True)
    pdf.cell(20, 8, "Qty", border=1, align="R", fill=True)
    pdf.cell(26, 8, "Unit Price", border=1, align="R", fill=True)
    pdf.cell(28, 8, "Line Total", border=1, align="R", fill=True, ln=True)

    # Line Items Rows
    pdf.set_font("Helvetica", "", 9.5)
    for sku, desc, qty, unit_price in inv["items"]:
        line_total = qty * unit_price
        pdf.cell(26, 7.5, sku, border=1)
        pdf.cell(96, 7.5, desc, border=1)
        pdf.cell(20, 7.5, f"{qty:,}", border=1, align="R")
        pdf.cell(26, 7.5, f"${unit_price:,.2f}", border=1, align="R")
        pdf.cell(28, 7.5, f"${line_total:,.2f}", border=1, align="R", ln=True)

    pdf.ln(4)

    # Totals Summary Block (Right-Aligned)
    summary_rows = [
        ("Subtotal (CAD):", f"${inv['subtotal']:,.2f}", False),
        ("BC GST (5%):", f"${inv['gst_amount']:,.2f}", False),
        ("TOTAL DUE (CAD):", f"${inv['total_amount']:,.2f}", True),
    ]
    for label, val, is_bold in summary_rows:
        pdf.set_x(132)
        if is_bold:
            pdf.set_font("Helvetica", "B", 10.5)
            pdf.set_fill_color(235, 240, 246)
            pdf.cell(46, 8, label, border=1, align="R", fill=True)
            pdf.cell(28, 8, val, border=1, align="R", fill=True, ln=True)
        else:
            pdf.set_font("Helvetica", "", 9.5)
            pdf.cell(46, 7, label, border=1, align="R")
            pdf.cell(28, 7, val, border=1, align="R", ln=True)

    # Payment & Compliance Notes Footer
    pdf.ln(10)
    pdf.set_font("Helvetica", "B", 9)
    pdf.cell(0, 5, "Payment Terms & Remittance Notes:", ln=True)
    pdf.set_font("Helvetica", "", 9)
    pdf.multi_cell(0, 5, inv["notes"])

    pdf.output(str(output_path))


def main() -> None:
    print(f"Generating {len(INVOICES)} vendor invoice PDFs inside: {PDF_DIR}\n")
    for idx, inv in enumerate(INVOICES, start=1):
        out_file = PDF_DIR / inv["filename"]
        render_invoice_pdf(inv, out_file)

        # Verify PDF integrity using pypdf
        reader = PdfReader(str(out_file))
        extracted_chars = len(reader.pages[0].extract_text() or "")
        print(
            f"[{idx:02d}/10] {inv['filename']:<36} | Inv#: {inv['invoice_number']:<8} "
            f"| Total: ${inv['total_amount']:>8,.2f} | Pages: {len(reader.pages)} ({extracted_chars} chars)"
        )

    print("\nSuccess: All 10 PDF invoices generated and verified readable.")


if __name__ == "__main__":
    main()
    