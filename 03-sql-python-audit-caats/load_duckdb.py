from pathlib import Path
import duckdb

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
DB_PATH = BASE_DIR / "audit_warehouse.duckdb"

# Remove existing DB if re-running so ingestion is idempotent
if DB_PATH.exists():
    DB_PATH.unlink()

con = duckdb.connect(str(DB_PATH))

# 1. Create typed tables directly from CSVs using DuckDB's schema inference
tables = {
    "gl_transactions": DATA_DIR / "gl_transactions_50k.csv",
    "purchase_orders": DATA_DIR / "purchase_orders.csv",
    "goods_receipts": DATA_DIR / "goods_receipts.csv",
    "vendor_invoices": DATA_DIR / "vendor_invoices.csv",
}

for table_name, csv_path in tables.items():
    con.execute(
        f"""
        CREATE TABLE {table_name} AS
        SELECT * FROM read_csv_auto('{csv_path.as_posix()}', header=True);
        """
    )

# 2. Create useful indexes / summary checks for audit completeness (PCAOB AS 1105 / CAS 500)
print("=== DUCKDB AUDIT WAREHOUSE COMPLETENESS CHECK ===")
for table_name in tables:
    row_count = con.execute(f"SELECT COUNT(*) FROM {table_name}").fetchone()[0]
    print(f"Table '{table_name:<17}' -> {row_count:>8,} rows loaded")

# 3. General Ledger Trial Balance Footing Check (Total Debits vs. Total Credits)
gl_footing = con.execute(
    """
    SELECT
        COUNT(DISTINCT journal_id) AS distinct_jes,
        ROUND(SUM(debit), 2)       AS total_debits,
        ROUND(SUM(credit), 2)      AS total_credits,
        ROUND(SUM(debit) - SUM(credit), 2) AS out_of_balance_variance
    FROM gl_transactions;
    """
).fetchone()

print("\n=== GENERAL LEDGER POPULATION FOOTING ===")
print(f"Distinct Journal Entries : {gl_footing[0]:,}")
print(f"Total GL Debits          : ${gl_footing[1]:,.2f}")
print(f"Total GL Credits         : ${gl_footing[2]:,.2f}")
print(f"Net Out-of-Balance Diff  : ${gl_footing[3]:,.2f}")

con.close()
print(f"\n[OK] Saved persistent DuckDB database to {DB_PATH}")
