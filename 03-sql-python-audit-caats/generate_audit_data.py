import csv
import random
from datetime import datetime, timedelta
from pathlib import Path

# Deterministic seed so your audit exceptions match exact expected counts
random.seed(42)

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
DATA_DIR.mkdir(exist_ok=True)

# Pacific Coast Industrial Supply Ltd. Chart of Accounts (from Project 1)
COA = [
    ("1010", "TD Commercial Chequing", "Asset"),
    ("1200", "Accounts Receivable", "Asset"),
    ("1300", "Merchandise Inventory", "Asset"),
    ("1400", "Prepaid Insurance", "Asset"),
    ("1510", "Warehouse Equipment", "Asset"),
    ("2000", "Accounts Payable", "Liability"),
    ("2100", "Accrued Liabilities", "Liability"),
    ("2300", "GST Payable / ITC", "Liability"),
    ("4010", "Wholesale Product Sales", "Revenue"),
    ("4020", "Sales Discounts & Returns", "Revenue"),
    ("5010", "Cost of Goods Sold", "Expense"),
    ("5020", "Freight-In & Customs", "Expense"),
    ("6010", "Warehouse Rent", "Expense"),
    ("6020", "Salaries & Wages", "Expense"),
    ("6030", "Utilities Expense", "Expense"),
    ("6060", "Office & Warehouse Supplies", "Expense"),
    ("6070", "Legal & Professional Fees", "Expense"),
]

VENDORS = [
    ("V-101", "Apex Fasteners & Steel Corp."),
    ("V-102", "Cascade Hydraulic Supply Ltd."),
    ("V-103", "Pacific Packaging & Crates Inc."),
    ("V-104", "Northern Safety Gear Co."),
    ("V-105", "Fraser Valley Freight Lines"),
    ("V-106", "Metro Industrial Lubricants"),
]

SKUS = [
    ("IND-101", "Heavy-Duty Steel Valves", 125.00),
    ("IND-102", "Hydraulic Hose Assemblies", 68.50),
    ("IND-103", "Industrial Safety Helmets", 34.00),
    ("IND-104", "Pallet Wrap & Strapping Kit", 49.00),
]


def random_business_timestamp(start_date: datetime, days_span: int) -> str:
    """Generates a realistic Mon-Fri 08:00-17:59 posting timestamp."""
    while True:
        dt = start_date + timedelta(days=random.randint(0, days_span))
        if dt.weekday() < 5:  # 0=Mon .. 4=Fri
            hour = random.randint(8, 17)
            minute = random.randint(0, 59)
            second = random.randint(0, 59)
            return dt.replace(hour=hour, minute=minute, second=second).strftime("%Y-%m-%d %H:%M:%S")


def generate_gl_transactions() -> None:
    """Generates ~50,000 balanced GL lines plus 5 deliberate fraud/error patterns."""
    gl_path = DATA_DIR / "gl_transactions_50k.csv"
    headers = [
        "line_id",
        "journal_id",
        "posting_date",
        "posted_timestamp",
        "account_code",
        "account_name",
        "debit",
        "credit",
        "reference_no",
        "vendor_or_customer",
        "posted_by",
        "source_module",
        "memo",
    ]

    rows = []
    line_id = 1
    je_counter = 10001
    start_dt = datetime(2026, 1, 1)

    # 1. Generate 24,985 balanced two-line entries (= 49,970 rows)
    # Sequential AR invoice numbers INV-2026-1001 to INV-2026-6000 with 4 deliberate gaps
    missing_ar_seqs = {1412, 2789, 3905, 5120}
    ar_seq = 1001

    for _ in range(24985):
        je_id = f"JE-{je_counter}"
        je_counter += 1
        ts = random_business_timestamp(start_dt, 330)
        p_date = ts[:10]
        tx_type = random.choice(["AR_SALE", "AP_EXPENSE", "INVENTORY_COGS", "CASH_RECEIPT"])

        cents = random.choice([0.15, 0.25, 0.40, 0.50, 0.75, 0.80, 0.95])
        amount = round(random.randint(120, 4200) + cents, 2)

        if tx_type == "AR_SALE" and ar_seq <= 6000:
            while ar_seq in missing_ar_seqs:
                ar_seq += 1
            ref = f"INV-2026-{ar_seq}"
            ar_seq += 1
            dr_acct = ("1200", "Accounts Receivable")
            cr_acct = ("4010", "Wholesale Product Sales")
            party = f"Customer-{random.randint(201, 280)}"
            user = random.choice(["mchen_ar", "SYSTEM_BATCH"])
            mod = "AR"
            memo = f"Wholesale shipment {ref}"
        elif tx_type == "AP_EXPENSE":
            v_id, v_name = random.choice(VENDORS)
            ref = f"BILL-{random.randint(10000, 99999)}"
            dr_acct = random.choice([
                ("6030", "Utilities Expense"),
                ("6060", "Office & Warehouse Supplies"),
                ("5020", "Freight-In & Customs"),
                ("6070", "Legal & Professional Fees"),
            ])
            cr_acct = ("2000", "Accounts Payable")
            party = f"{v_id} | {v_name}"
            user = "jsmith_ap"
            mod = "AP"
            memo = f"Vendor expense bill {ref}"
        elif tx_type == "INVENTORY_COGS":
            ref = f"SHIP-{random.randint(10000, 99999)}"
            dr_acct = ("5010", "Cost of Goods Sold")
            cr_acct = ("1300", "Merchandise Inventory")
            party = "Internal Inventory Relief"
            user = "SYSTEM_BATCH"
            mod = "INV"
            memo = f"Perpetual inventory relief {ref}"
        else:
            ref = f"PMT-{random.randint(10000, 99999)}"
            dr_acct = ("1010", "TD Commercial Chequing")
            cr_acct = ("1200", "Accounts Receivable")
            party = f"Customer-{random.randint(201, 280)}"
            user = "mchen_ar"
            mod = "AR"
            memo = f"EFT customer receipt {ref}"

        rows.append([line_id, je_id, p_date, ts, dr_acct[0], dr_acct[1], f"{amount:.2f}", "0.00", ref, party, user, mod, memo])
        line_id += 1
        rows.append([line_id, je_id, p_date, ts, cr_acct[0], cr_acct[1], "0.00", f"{amount:.2f}", ref, party, user, mod, memo])
        line_id += 1

    # --- INJECT DELIBERATE AUDIT ANOMALIES (30 rows -> exact 50,000 total rows) ---

    # ANOMALY 1: 3 Unbalanced Journal Entries (Debits != Credits)
    unbalanced_cases = [
        ("JE-99001", "2026-04-15", "2026-04-15 14:22:10", "6060", "Office & Warehouse Supplies", 1450.00, "2000", "Accounts Payable", 1400.00, "Manual accrual upload mismatch"),
        ("JE-99002", "2026-07-22", "2026-07-22 16:05:44", "1300", "Merchandise Inventory", 3210.50, "2000", "Accounts Payable", 3120.50, "Transposition error on inventory adjustment"),
        ("JE-99003", "2026-10-09", "2026-10-09 11:18:03", "1200", "Accounts Receivable", 890.00, "4010", "Wholesale Product Sales", 0.00, "One-sided manual AR entry"),
    ]
    for je_id, p_dt, ts, d_c, d_n, d_amt, c_c, c_n, c_amt, memo in unbalanced_cases:
        rows.append([line_id, je_id, p_dt, ts, d_c, d_n, f"{d_amt:.2f}", "0.00", "ADJ-ERR", "Manual Journal", "kpatel_controller", "GL", memo])
        line_id += 1
        rows.append([line_id, je_id, p_dt, ts, c_c, c_n, "0.00", f"{c_amt:.2f}", "ADJ-ERR", "Manual Journal", "kpatel_controller", "GL", memo])
        line_id += 1

    # ANOMALY 2: 2 Duplicate Vendor Payment Pairs (Same vendor, same amount, same invoice ref paid twice)
    dup_payments = [
        ("JE-99010", "2026-05-12", "2026-05-12 10:14:00", "V-102 | Cascade Hydraulic Supply Ltd.", "VINV-8841", 2845.60),
        ("JE-99011", "2026-05-19", "2026-05-19 15:41:22", "V-102 | Cascade Hydraulic Supply Ltd.", "VINV-8841", 2845.60),
        ("JE-99012", "2026-08-03", "2026-08-03 09:30:11", "V-105 | Fraser Valley Freight Lines", "VINV-9104", 1675.25),
        ("JE-99013", "2026-08-11", "2026-08-11 16:50:05", "V-105 | Fraser Valley Freight Lines", "VINV-9104", 1675.25),
    ]
    for je_id, p_dt, ts, party, ref, amt in dup_payments:
        rows.append([line_id, je_id, p_dt, ts, "2000", "Accounts Payable", f"{amt:.2f}", "0.00", ref, party, "jsmith_ap", "AP", f"Vendor EFT payout {ref}"])
        line_id += 1
        rows.append([line_id, je_id, p_dt, ts, "1010", "TD Commercial Chequing", "0.00", f"{amt:.2f}", ref, party, "jsmith_ap", "AP", f"Vendor EFT payout {ref}"])
        line_id += 1

    # ANOMALY 3: 3 Weekend / After-Hours Manual Postings (Saturday/Sunday or 02:00 AM)
    offhours_cases = [
        ("JE-99020", "2026-06-14", "2026-06-14 02:17:45", "6070", "Legal & Professional Fees", "1010", "TD Commercial Chequing", 4320.00, "Sunday 2 AM wire transfer"),
        ("JE-99021", "2026-09-19", "2026-09-19 23:48:12", "6060", "Office & Warehouse Supplies", "2000", "Accounts Payable", 1890.50, "Saturday late-night manual entry"),
        ("JE-99022", "2026-11-08", "2026-11-08 03:05:33", "4020", "Sales Discounts & Returns", "1200", "Accounts Receivable", 2450.00, "Sunday 3 AM credit write-off"),
    ]
    for je_id, p_dt, ts, d_c, d_n, c_c, c_n, amt, memo in offhours_cases:
        rows.append([line_id, je_id, p_dt, ts, d_c, d_n, f"{amt:.2f}", "0.00", "MAN-WKND", "Manual Override", "kpatel_controller", "GL", memo])
        line_id += 1
        rows.append([line_id, je_id, p_dt, ts, c_c, c_n, "0.00", f"{amt:.2f}", "MAN-WKND", "Manual Override", "kpatel_controller", "GL", memo])
        line_id += 1

    # ANOMALY 4: Round-Dollar & Approval Threshold-Splitting ($5,000 dual-approval limit)
    threshold_cases = [
        ("JE-99030", "2026-10-21", "2026-10-21 11:02:10", "6060", "Office & Warehouse Supplies", "2000", "Accounts Payable", 4950.00, "SPLIT-101A", "V-106 | Metro Industrial Lubricants", "jsmith_ap", "Split invoice Part 1 under $5k limit"),
        ("JE-99031", "2026-10-21", "2026-10-21 11:04:55", "6060", "Office & Warehouse Supplies", "2000", "Accounts Payable", 4900.00, "SPLIT-101B", "V-106 | Metro Industrial Lubricants", "jsmith_ap", "Split invoice Part 2 under $5k limit"),
        ("JE-99032", "2026-03-31", "2026-03-31 16:45:00", "6070", "Legal & Professional Fees", "2100", "Accrued Liabilities", 10000.00, "ROUND-Q1", "Unassigned Consultant", "kpatel_controller", "Round-dollar Q1 consulting accrual"),
        ("JE-99033", "2026-06-30", "2026-06-30 16:52:19", "6070", "Legal & Professional Fees", "2100", "Accrued Liabilities", 5000.00, "ROUND-Q2", "Unassigned Consultant", "kpatel_controller", "Round-dollar Q2 consulting accrual"),
        ("JE-99034", "2026-09-30", "2026-09-30 16:58:01", "6070", "Legal & Professional Fees", "2100", "Accrued Liabilities", 15000.00, "ROUND-Q3", "Unassigned Consultant", "kpatel_controller", "Round-dollar Q3 consulting accrual"),
    ]
    for je_id, p_dt, ts, d_c, d_n, c_c, c_n, amt, ref, party, user, memo in threshold_cases:
        rows.append([line_id, je_id, p_dt, ts, d_c, d_n, f"{amt:.2f}", "0.00", ref, party, user, "GL", memo])
        line_id += 1
        rows.append([line_id, je_id, p_dt, ts, c_c, c_n, "0.00", f"{amt:.2f}", ref, party, user, "GL", memo])
        line_id += 1

    with gl_path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow(headers)
        writer.writerows(rows)

    print(f"[OK] Wrote {len(rows):,} rows to {gl_path}")


def generate_p2p_subledgers() -> None:
    """Generates PO, Goods Receipt, and Vendor Invoice CSVs with 3-Way Match exceptions."""
    po_rows, gr_rows, inv_rows = [], [], []
    base_date = datetime(2026, 2, 1)

    for i in range(1, 121):
        po_num = f"PO-{5000 + i}"
        gr_num = f"GR-{7000 + i}"
        inv_num = f"VINV-{3000 + i}"
        v_id, v_name = random.choice(VENDORS)
        sku, desc, unit_price = random.choice(SKUS)
        qty = random.randint(10, 80)

        po_date = (base_date + timedelta(days=i * 2)).strftime("%Y-%m-%d")
        gr_date = (base_date + timedelta(days=i * 2 + 4)).strftime("%Y-%m-%d")
        inv_date = (base_date + timedelta(days=i * 2 + 5)).strftime("%Y-%m-%d")
        total_amt = round(qty * unit_price, 2)

        po_rows.append([po_num, po_date, v_id, v_name, sku, desc, qty, f"{unit_price:.2f}", f"{total_amt:.2f}", "Approved"])
        gr_rows.append([gr_num, gr_date, po_num, sku, qty, "Warehouse-B", "Received_OK"])
        inv_rows.append([inv_num, inv_date, po_num, v_id, v_name, sku, qty, f"{unit_price:.2f}", f"{total_amt:.2f}"])

    # 6 deliberate 3-Way Match Audit Exceptions (PO-5121 to PO-5126)
    po_rows.append(["PO-5121", "2026-10-05", "V-101", "Apex Fasteners & Steel Corp.", "IND-101", "Heavy-Duty Steel Valves", 40, "125.00", "5000.00", "Approved"])
    gr_rows.append(["GR-7121", "2026-10-09", "PO-5121", "IND-101", 40, "Warehouse-B", "Received_OK"])
    inv_rows.append(["VINV-3121", "2026-10-10", "PO-5121", "V-101", "Apex Fasteners & Steel Corp.", "IND-101", 40, "142.00", "5680.00"])

    po_rows.append(["PO-5122", "2026-10-12", "V-102", "Cascade Hydraulic Supply Ltd.", "IND-102", "Hydraulic Hose Assemblies", 50, "68.50", "3425.00", "Approved"])
    gr_rows.append(["GR-7122", "2026-10-16", "PO-5122", "IND-102", 35, "Warehouse-B", "Partial_Receipt"])
    inv_rows.append(["VINV-3122", "2026-10-17", "PO-5122", "V-102", "Cascade Hydraulic Supply Ltd.", "IND-102", 50, "68.50", "3425.00"])

    po_rows.append(["PO-5123", "2026-10-20", "V-103", "Pacific Packaging & Crates Inc.", "IND-104", "Pallet Wrap & Strapping Kit", 60, "49.00", "2940.00", "Approved"])
    inv_rows.append(["VINV-3123", "2026-10-24", "PO-5123", "V-103", "Pacific Packaging & Crates Inc.", "IND-104", 60, "49.00", "2940.00"])

    inv_rows.append(["VINV-3124", "2026-11-02", "NO-PO", "V-104", "Northern Safety Gear Co.", "IND-103", 100, "34.00", "3400.00"])

    po_rows.append(["PO-5125", "2026-11-05", "V-105", "Fraser Valley Freight Lines", "IND-101", "Heavy-Duty Steel Valves", 20, "125.00", "2500.00", "Approved"])
    gr_rows.append(["GR-7125", "2026-11-08", "PO-5125", "IND-101", 20, "Warehouse-B", "Received_OK"])
    inv_rows.append(["VINV-3125", "2026-11-09", "PO-5125", "V-999", "Shadow Logistics Shell LLC", "IND-101", 20, "125.00", "2500.00"])

    po_rows.append(["PO-5126", "2026-11-12", "V-106", "Metro Industrial Lubricants", "IND-102", "Hydraulic Hose Assemblies", 30, "68.50", "2055.00", "Approved"])
    gr_rows.append(["GR-7126", "2026-11-15", "PO-5126", "IND-102", 25, "Warehouse-B", "Partial_Receipt"])
    inv_rows.append(["VINV-3126", "2026-11-16", "PO-5126", "V-106", "Metro Industrial Lubricants", "IND-102", 30, "75.00", "2250.00"])

    files_spec = [
        ("purchase_orders.csv", ["po_number", "po_date", "vendor_id", "vendor_name", "sku", "description", "ordered_qty", "po_unit_price", "po_total", "approval_status"], po_rows),
        ("goods_receipts.csv", ["gr_number", "receipt_date", "po_number", "sku", "received_qty", "warehouse_location", "inspection_status"], gr_rows),
        ("vendor_invoices.csv", ["invoice_number", "invoice_date", "po_number", "vendor_id", "vendor_name", "sku", "billed_qty", "invoice_unit_price", "invoice_total"], inv_rows),
    ]

    for filename, headers, data in files_spec:
        out_path = DATA_DIR / filename
        with out_path.open("w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerow(headers)
            writer.writerows(data)
        print(f"[OK] Wrote {len(data):,} rows to {out_path}")


if __name__ == "__main__":
    generate_gl_transactions()
    generate_p2p_subledgers()
