"""
Day 16 (Micro-Step 1) - Build Local DuckDB Approved Vendor Master & Historical AP Ledger
Creates: 04-ai-ap-audit-agent/ap_master.duckdb (excluded from Git via *.duckdb in .gitignore)
Tables:
  1. approved_vendors: 6 vetted suppliers with GL account codes & status
  2. posted_ap_invoices: Historical November 2026 posted vendor bills for duplicate checking
"""

from pathlib import Path
import duckdb

BASE_DIR = Path(__file__).resolve().parent
DB_PATH = BASE_DIR / "ap_master.duckdb"


def main() -> None:
    # Remove any old copy so rebuilds are 100% deterministic
    if DB_PATH.exists():
        DB_PATH.unlink()

    con = duckdb.connect(str(DB_PATH))

    # 1. Create Approved Vendor Master Table
    con.execute("""
        CREATE TABLE approved_vendors (
            vendor_id VARCHAR PRIMARY KEY,
            vendor_name VARCHAR NOT NULL,
            gst_reg_number VARCHAR NOT NULL,
            approval_status VARCHAR NOT NULL,
            default_gl_account VARCHAR NOT NULL,
            default_gl_name VARCHAR NOT NULL,
            payment_terms VARCHAR NOT NULL
        );
    """)

    approved_vendor_rows = [
        ("V-101", "Apex Industrial Fasteners Inc.", "849201145RT0001", "APPROVED", "1300", "Inventory - Resale Hardware", "Net 30"),
        ("V-102", "Cascade Hydraulic Supply Ltd.", "710394821RT0001", "APPROVED", "1300", "Inventory - Hydraulic Parts", "Net 30"),
        ("V-103", "Pacific Rim Packaging Corp.", "602918473RT0001", "APPROVED", "6060", "Warehouse & Packaging Supplies", "Net 30"),
        ("V-104", "Northern Safety & Gear Ltd.", "519283746RT0001", "APPROVED", "6060", "Safety & PPE Supplies", "Net 30"),
        ("V-105", "Fraser Valley Freight Lines", "492817365RT0001", "APPROVED", "5020", "Freight-In & Inbound Logistics", "Net 30"),
        ("V-106", "Metro Industrial Lubricants", "384756920RT0001", "APPROVED", "1300", "Inventory - Industrial Lubricants", "Net 30"),
    ]
    con.executemany(
        "INSERT INTO approved_vendors VALUES (?, ?, ?, ?, ?, ?, ?);",
        approved_vendor_rows,
    )

    # 2. Create Historical Posted AP Invoices Table (November 2026 Baseline)
    con.execute("""
        CREATE TABLE posted_ap_invoices (
            erp_doc_id VARCHAR PRIMARY KEY,
            vendor_id VARCHAR NOT NULL,
            invoice_number VARCHAR NOT NULL,
            invoice_date DATE NOT NULL,
            total_amount DECIMAL(10, 2) NOT NULL,
            posting_status VARCHAR NOT NULL
        );
    """)

    historical_invoices = [
        ("BILL-2026-088", "V-101", "AF-8790", "2026-11-12", 2415.00, "PAID"),
        ("BILL-2026-089", "V-102", "CH-4410", "2026-11-15", 3150.00, "PAID"),
        ("BILL-2026-090", "V-103", "PRP-1885", "2026-11-18", 1102.50, "POSTED_OPEN"),
        ("BILL-2026-091", "V-105", "FVF-5490", "2026-11-22", 892.50, "POSTED_OPEN"),
    ]
    con.executemany(
        "INSERT INTO posted_ap_invoices VALUES (?, ?, ?, ?, ?, ?);",
        historical_invoices,
    )

    # Verify table counts and print contents
    vendors_df = con.execute("SELECT * FROM approved_vendors ORDER BY vendor_id;").df()
    history_df = con.execute("SELECT * FROM posted_ap_invoices ORDER BY erp_doc_id;").df()
    con.close()

    print(f"Created DuckDB database: {DB_PATH}\n")
    print("=== TABLE 1: approved_vendors (6 Vetted Suppliers) ===")
    print(vendors_df.to_string(index=False))
    print("\n=== TABLE 2: posted_ap_invoices (4 Historical ERP Bills) ===")
    print(history_df.to_string(index=False))


if __name__ == "__main__":
    main()
    