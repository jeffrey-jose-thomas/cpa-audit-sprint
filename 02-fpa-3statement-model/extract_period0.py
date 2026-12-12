import json
from pathlib import Path
import openpyxl

BINDER_PATH = Path("../01-qbo-month-end-close/01_Month_End_Close_Binder_2026-11.xlsx")
OUTPUT_PATH = Path("period0_actuals.json")

wb = openpyxl.load_workbook(BINDER_PATH, data_only=True, read_only=True)
ws = wb["WP-10_Adj_TB"]

accounts = {}
total_adj_debit = 0.0
total_adj_credit = 0.0

for row in ws.iter_rows(values_only=True):
    acct_code = str(row[0]).strip() if row[0] is not None else ""
    if not (acct_code.isdigit() and len(acct_code) == 4):
        continue

    name = str(row[1]).strip()
    fs_map = str(row[2]).strip()
    adj_dr = float(row[7] or 0.0)
    adj_cr = float(row[8] or 0.0)

    total_adj_debit += adj_dr
    total_adj_credit += adj_cr

    # Natural financial statement sign convention:
    # Assets & Expenses/COGS are Debit-normal (+Dr - Cr) -> contra-asset 1520 becomes -300.00
    # Liabilities, Equity & Revenue are Credit-normal (+Cr - Dr) -> contra-rev 4020 becomes -725.00
    first_digit = acct_code[0]
    if first_digit in ("1", "5", "6"):
        natural_balance = round(adj_dr - adj_cr, 2)
    else:
        natural_balance = round(adj_cr - adj_dr, 2)

    accounts[acct_code] = {
        "name": name,
        "fs_map": fs_map,
        "adj_debit": round(adj_dr, 2),
        "adj_credit": round(adj_cr, 2),
        "natural_balance": natural_balance,
    }

wb.close()

# Because contra-accounts (4020 and 1520) already carry negative natural_balance signs, we ADD them
net_revenue = round(accounts["4010"]["natural_balance"] + accounts["4020"]["natural_balance"], 2)
total_cogs = round(accounts["5010"]["natural_balance"] + accounts["5020"]["natural_balance"], 2)
gross_profit = round(net_revenue - total_cogs, 2)

opex_codes = ["6010", "6020", "6030", "6040", "6060", "6070", "6080"]
ebitda_opex = round(sum(accounts[c]["natural_balance"] for c in opex_codes), 2)
ebitda = round(gross_profit - ebitda_opex, 2)
depreciation = accounts["6050"]["natural_balance"]
net_income = round(ebitda - depreciation, 2)

net_ppe = round(accounts["1510"]["natural_balance"] + accounts["1520"]["natural_balance"], 2)
total_assets = round(
    accounts["1010"]["natural_balance"]
    + accounts["1200"]["natural_balance"]
    + accounts["1300"]["natural_balance"]
    + accounts["1400"]["natural_balance"]
    + net_ppe,
    2,
)
total_liab_equity = round(
    accounts["2000"]["natural_balance"]
    + accounts["2100"]["natural_balance"]
    + accounts["2200"]["natural_balance"]
    + accounts["2300"]["natural_balance"]
    + accounts["3010"]["natural_balance"]
    + net_income,
    2,
)

# Automated CPA Tie-Out Assertions
assert round(total_adj_debit, 2) == 201435.00, f"TB Debit mismatch: {total_adj_debit}"
assert round(total_adj_credit, 2) == 201435.00, f"TB Credit mismatch: {total_adj_credit}"
assert net_income == -1030.00, f"Net Income mismatch: {net_income}"
assert total_assets == 167924.50, f"Total Assets mismatch: {total_assets}"
assert total_assets == total_liab_equity, f"BS Out of Balance: {total_assets} vs {total_liab_equity}"

payload = {
    "entity": "Pacific Coast Industrial Supply Ltd.",
    "period_0_label": "Nov 2026 (Actual)",
    "period_0_end_date": "2026-11-30",
    "currency": "CAD",
    "summary_kpis": {
        "gross_sales": accounts["4010"]["natural_balance"],
        "sales_returns_discounts": accounts["4020"]["natural_balance"],
        "net_revenue": net_revenue,
        "total_cogs": total_cogs,
        "gross_profit": gross_profit,
        "gross_margin_pct": round(gross_profit / net_revenue, 6),
        "ebitda_opex": ebitda_opex,
        "ebitda": ebitda,
        "depreciation": depreciation,
        "net_income": net_income,
        "cash": accounts["1010"]["natural_balance"],
        "accounts_receivable": accounts["1200"]["natural_balance"],
        "inventory": accounts["1300"]["natural_balance"],
        "prepaid_insurance": accounts["1400"]["natural_balance"],
        "gross_ppe": accounts["1510"]["natural_balance"],
        "accum_depreciation": accounts["1520"]["natural_balance"],
        "net_ppe": net_ppe,
        "total_assets": total_assets,
        "accounts_payable": accounts["2000"]["natural_balance"],
        "accrued_liabilities": accounts["2100"]["natural_balance"],
        "unearned_revenue": accounts["2200"]["natural_balance"],
        "net_gst_payable_itc": accounts["2300"]["natural_balance"],
        "common_shares": accounts["3010"]["natural_balance"],
        "retained_earnings": net_income,
        "total_liab_equity": total_liab_equity,
    },
    "accounts": accounts,
}

OUTPUT_PATH.write_text(json.dumps(payload, indent=2))
print("SUCCESS: All CPA tie-out assertions passed!")
print(f"  Adjusted TB Debits = Credits : ${total_adj_debit:,.2f}")
print(f"  Period 0 Net Revenue         : ${net_revenue:,.2f}")
print(f"  Period 0 Gross Margin        : {gross_profit / net_revenue:.2%}")
print(f"  Period 0 Net Income          : ${net_income:,.2f}")
print(f"  Period 0 Total Assets = L&E  : ${total_assets:,.2f}")
