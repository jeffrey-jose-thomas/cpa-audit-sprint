import json
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# 1. Load verified Period 0 baseline
PERIOD0_PATH = Path("period0_actuals.json")
OUTPUT_XLSX = Path("02_FPA_3Statement_Model_2027.xlsx")

p0 = json.loads(PERIOD0_PATH.read_text())
kpis = p0["summary_kpis"]
accts = p0["accounts"]

wb = openpyxl.Workbook()

# ==============================================================================
# TAB 1: ASSUMPTIONS & SCENARIO DRIVERS
# ==============================================================================
ws_assump = wb.active
ws_assump.title = "Assumptions"

NAVY_HEADER = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
SUBHEADER_FILL = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
ACTIVE_CASE_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
ZEBRA_FILL = PatternFill(start_color="F9FAFC", end_color="F9FAFC", fill_type="solid")
TOTAL_FILL = PatternFill(start_color="EEF2F8", end_color="EEF2F8", fill_type="solid")

FONT_TITLE = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name="Calibri", size=10, italic=True, color="1B365D")
FONT_TBL_HDR = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
FONT_SEC_HDR = Font(name="Calibri", size=10, bold=True, color="1B365D")
FONT_INPUT = Font(name="Calibri", size=10, bold=False, color="0000FF")       # Blue = Hardcoded Input
FONT_INPUT_BOLD = Font(name="Calibri", size=10, bold=True, color="0000FF")
FONT_FORMULA = Font(name="Calibri", size=10, bold=False, color="000000")     # Black = Same-Sheet Formula
FONT_FORMULA_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_LINK = Font(name="Calibri", size=10, bold=False, color="008000")        # Green = Cross-Sheet Link
FONT_ITALIC = Font(name="Calibri", size=9, italic=True, color="333333")

THIN_GRAY = Side(border_style="thin", color="D9D9D9")
DOUBLE_BOTTOM = Side(border_style="double", color="000000")
TOP_THIN = Side(border_style="thin", color="000000")

BORDER_DATA = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)
BORDER_SUBTOTAL = Border(top=TOP_THIN, bottom=TOP_THIN)
BORDER_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE_BOTTOM)

ws_assump.merge_cells("A1:G1")
ws_assump["A1"] = "PACIFIC COAST INDUSTRIAL SUPPLY LTD. — FP&A MODEL ASSUMPTIONS & SCENARIO DRIVERS"
ws_assump["A1"].font = FONT_TITLE
ws_assump["A1"].fill = NAVY_HEADER
ws_assump["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws_assump.row_dimensions[1].height = 28

ws_assump.merge_cells("A2:G2")
ws_assump["A2"] = "Currency: CAD | Period 0 Baseline: Nov 2026 Actuals | Forecast Horizon: Dec 2026 – Nov 2027 (12 Months) | Blue = Input, Black = Formula, Green = Cross-Sheet Link"
ws_assump["A2"].font = FONT_SUBTITLE
ws_assump["A2"].fill = SUBHEADER_FILL
ws_assump["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws_assump.row_dimensions[2].height = 20

ws_assump["A4"] = "Active Scenario Case (1=Base, 2=Best, 3=Worst):"
ws_assump["A4"].font = FONT_SEC_HDR
ws_assump["C4"] = 1
ws_assump["C4"].font = FONT_INPUT_BOLD
ws_assump["C4"].fill = ACTIVE_CASE_FILL
ws_assump["C4"].alignment = Alignment(horizontal="center")
ws_assump["C4"].border = BORDER_DATA

ws_assump["D4"] = "Selected Case Name:"
ws_assump["D4"].font = FONT_SEC_HDR
ws_assump["E4"] = '=CHOOSE(C4,"Base Case","Best Case","Worst Case")'
ws_assump["E4"].font = FONT_FORMULA_BOLD
ws_assump["E4"].fill = ACTIVE_CASE_FILL
ws_assump["E4"].alignment = Alignment(horizontal="center")
ws_assump["E4"].border = BORDER_DATA

headers = [
    "Driver Category & Metric",
    "Period 0 Actual",
    "Base Case (1)",
    "Best Case (2)",
    "Worst Case (3)",
    "Active Model Input",
    "Modeling Basis / Operational Note",
]
ws_assump.row_dimensions[7].height = 24
for col_idx, text in enumerate(headers, start=1):
    cell = ws_assump.cell(row=7, column=col_idx, value=text)
    cell.font = FONT_TBL_HDR
    cell.fill = NAVY_HEADER
    cell.alignment = Alignment(horizontal="center" if 2 <= col_idx <= 6 else "left", vertical="center", wrap_text=True)

assumptions_rows = [
    (8,  "Monthly Net Revenue Growth Rate (% MoM)", 0.0000, 0.0450, 0.0750, 0.0100, "0.00%", "Compounding MoM wholesale volume & price expansion from Nov 2026 ($30,560)"),
    (9,  "Sales Returns & Discounts (% of Gross Sales)", 0.023174, 0.0200, 0.0150, 0.0350, "0.00%", "Nov actual = $725 / $31,285 (2.32%); stabilizes at 2.00% in Base Case"),
    (10, "Gross Margin (% of Net Revenue)", kpis["gross_margin_pct"], 0.4250, 0.4500, 0.3900, "0.00%", "Nov actual = 41.41%; improves via bulk vendor rebates & lower freight-in"),
    (11, "Days Sales Outstanding (DSO - Days)", 19.5, 22.0, 18.0, 30.0, "0.0", "Ending A/R = (Monthly Net Revenue / 30) * DSO; Net-30 B2B customer terms"),
    (12, "Days Inventory Outstanding (DIO - Days)", 9.0, 15.0, 12.0, 22.0, "0.0", "Ending Inventory = (Monthly COGS / 30) * DIO; safety stock buffer for growth"),
    (13, "Days Payable Outstanding (DPO - Days)", 26.4, 25.0, 28.0, 20.0, "0.0", "Ending A/P = (Monthly COGS / 30) * DPO; Net-30 supplier payment discipline"),
    (14, "Monthly Warehouse Rent (6010)", 3200.00, 3200.00, 3200.00, 3350.00, "$#,##0.00", "Fixed Vancouver industrial lease ($3,200/mo); Worst assumes CAM escalation"),
    (15, "Monthly Salaries & Wages (6020)", 7600.00, 7800.00, 8200.00, 7600.00, "$#,##0.00", "Semi-monthly payroll run-rate; Best includes sales commission expansion"),
    (16, "Monthly Utilities & Internet (6030)", 600.00, 620.00, 600.00, 680.00, "$#,##0.00", "Includes BC Hydro + commercial fiber ($480 billed + $120 accrual baseline)"),
    (17, "Monthly Prepaid Insurance Amortization (6040)", 400.00, 400.00, 400.00, 400.00, "$#,##0.00", "12-month policy ($4,800 paid Nov 1; 11 mos = $4,400 remaining at Nov 30)"),
    (18, "Monthly Office & Warehouse Supplies (6060)", 340.00, 350.00, 320.00, 400.00, "$#,##0.00", "Packaging, labels, and warehouse consumables"),
    (19, "Monthly Legal & Professional Fees (6070)", 1200.00, 450.00, 400.00, 650.00, "$#,##0.00", "Nov included one-time incorporation/setup; ongoing CPA/legal retainer = $450"),
    (20, "Monthly Bank & Merchant Fees (6080)", 45.00, 55.00, 65.00, 50.00, "$#,##0.00", "TD Commercial Chequing & EFT wire fees scaling modestly with volume"),
    (21, "Monthly Maintenance CapEx (1510 Additions)", 0.00, 500.00, 750.00, 250.00, "$#,##0.00", "Warehouse racking & barcode scanners (5-yr / 60-mo straight-line useful life)"),
    (22, "BC Combined Corporate Income Tax Rate (%)", 0.0000, 0.1100, 0.1100, 0.1100, "0.00%", "Canadian-Controlled Private Corp (CCPC) BC small business rate (9% Fed + 2% BC)"),
]

for r, label, p0_val, base_val, best_val, worst_val, num_fmt, note in assumptions_rows:
    ws_assump.row_dimensions[r].height = 20
    fill = ZEBRA_FILL if r % 2 == 1 else PatternFill(fill_type=None)

    c_lbl = ws_assump.cell(row=r, column=1, value=label)
    c_lbl.font = FONT_FORMULA
    c_lbl.fill = fill
    c_lbl.border = BORDER_DATA

    c_p0 = ws_assump.cell(row=r, column=2, value=p0_val)
    c_p0.font = FONT_FORMULA
    c_p0.number_format = num_fmt
    c_p0.alignment = Alignment(horizontal="right")
    c_p0.fill = fill
    c_p0.border = BORDER_DATA

    for idx, val in enumerate([base_val, best_val, worst_val], start=3):
        c_in = ws_assump.cell(row=r, column=idx, value=val)
        c_in.font = FONT_INPUT
        c_in.number_format = num_fmt
        c_in.alignment = Alignment(horizontal="right")
        c_in.fill = fill
        c_in.border = BORDER_DATA

    c_act = ws_assump.cell(row=r, column=6, value=f"=CHOOSE($C$4,C{r},D{r},E{r})")
    c_act.font = FONT_FORMULA_BOLD
    c_act.number_format = num_fmt
    c_act.alignment = Alignment(horizontal="right")
    c_act.fill = ACTIVE_CASE_FILL
    c_act.border = BORDER_DATA

    c_note = ws_assump.cell(row=r, column=7, value=note)
    c_note.font = Font(name="Calibri", size=9, italic=True, color="595959")
    c_note.fill = fill
    c_note.border = BORDER_DATA

for col_idx, width in {1: 44, 2: 16, 3: 15, 4: 15, 5: 15, 6: 19, 7: 58}.items():
    ws_assump.column_dimensions[get_column_letter(col_idx)].width = width


# ==============================================================================
# TAB 2: INTEGRATED 3-STATEMENT MODEL
# ==============================================================================
ws_mod = wb.create_sheet(title="3Statement_Model")
ws_mod.freeze_panes = "D5"

ws_mod.merge_cells("A1:P1")
ws_mod["A1"] = "PACIFIC COAST INDUSTRIAL SUPPLY LTD. — INTEGRATED 12-MONTH 3-STATEMENT FINANCIAL MODEL"
ws_mod["A1"].font = FONT_TITLE
ws_mod["A1"].fill = NAVY_HEADER
ws_mod["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws_mod.row_dimensions[1].height = 28

ws_mod.merge_cells("A2:P2")
ws_mod["A2"] = "Currency: CAD | Period 0: Nov 2026 Actual (Tied to Close Binder) | Forecast: Dec 2026 – Nov 2027 | Active Scenario Controlled by Assumptions!C4"
ws_mod["A2"].font = FONT_SUBTITLE
ws_mod["A2"].fill = SUBHEADER_FILL
ws_mod["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws_mod.row_dimensions[2].height = 20

periods = [
    "Line Item / Financial Statement Account",
    "GL #",
    "Nov 2026 (P0)",
    "Dec 2026", "Jan 2027", "Feb 2027", "Mar 2027", "Apr 2027", "May 2027",
    "Jun 2027", "Jul 2027", "Aug 2027", "Sep 2027", "Oct 2027", "Nov 2027",
    "12M Forecast Total"
]
ws_mod.row_dimensions[4].height = 24
for col_idx, label in enumerate(periods, start=1):
    cell = ws_mod.cell(row=4, column=col_idx, value=label)
    cell.font = FONT_TBL_HDR
    cell.fill = NAVY_HEADER
    cell.alignment = Alignment(horizontal="center" if col_idx >= 2 else "left", vertical="center", wrap_text=True)

def style_row_headers(ws, row_specs):
    for r, label, gl_code, is_bold in row_specs:
        ws.row_dimensions[r].height = 19
        c_lbl = ws.cell(row=r, column=1, value=label)
        c_lbl.font = FONT_FORMULA_BOLD if is_bold else (FONT_ITALIC if gl_code == "%" else FONT_FORMULA)
        c_lbl.border = BORDER_DATA

        c_gl = ws.cell(row=r, column=2, value=gl_code)
        c_gl.font = FONT_ITALIC
        c_gl.alignment = Alignment(horizontal="center")
        c_gl.border = BORDER_DATA

# ------------------------------------------------------------------------------
# SECTION 1: INCOME STATEMENT (Rows 5-24)
# ------------------------------------------------------------------------------
ws_mod.merge_cells("A5:P5")
ws_mod["A5"] = "1. INCOME STATEMENT (CAD)"
ws_mod["A5"].font = FONT_SEC_HDR
ws_mod["A5"].fill = SUBHEADER_FILL
ws_mod.row_dimensions[5].height = 20

is_specs = [
    (6,  "Gross Wholesale Sales", "4010", False),
    (7,  "Sales Discounts & Returns", "4020", False),
    (8,  "Net Revenue", "Net", True),
    (9,  "Cost of Goods Sold (COGS)", "5010-5020", False),
    (10, "Gross Profit", "Calc", True),
    (11, "Gross Margin (%)", "%", False),
    (12, "Warehouse Rent", "6010", False),
    (13, "Salaries & Wages", "6020", False),
    (14, "Utilities & Internet", "6030", False),
    (15, "Prepaid Insurance Amortization", "6040", False),
    (16, "Office & Warehouse Supplies", "6060", False),
    (17, "Legal & Professional Fees", "6070", False),
    (18, "Bank & Merchant Fees", "6080", False),
    (19, "Total Operating Expenses (excl. D&A)", "Calc", True),
    (20, "EBITDA", "Calc", True),
    (21, "Depreciation Expense", "6050", False),
    (22, "Operating Income (EBIT)", "Calc", True),
    (23, "Income Tax Expense (BC CCPC 11%)", "Tax", False),
    (24, "Net Income", "3200", True),
]
style_row_headers(ws_mod, is_specs)

p0_is = {
    6:  (accts["4010"]["natural_balance"], FONT_INPUT),
    7:  (accts["4020"]["natural_balance"], FONT_INPUT),
    8:  ("=SUM(C6:C7)", FONT_FORMULA_BOLD),
    9:  (kpis["total_cogs"], FONT_INPUT),
    10: ("=C8-C9", FONT_FORMULA_BOLD),
    11: ("=IFERROR(C10/C8,0)", FONT_ITALIC),
    12: (accts["6010"]["natural_balance"], FONT_INPUT),
    13: (accts["6020"]["natural_balance"], FONT_INPUT),
    14: (accts["6030"]["natural_balance"], FONT_INPUT),
    15: (accts["6040"]["natural_balance"], FONT_INPUT),
    16: (accts["6060"]["natural_balance"], FONT_INPUT),
    17: (accts["6070"]["natural_balance"], FONT_INPUT),
    18: (accts["6080"]["natural_balance"], FONT_INPUT),
    19: ("=SUM(C12:C18)", FONT_FORMULA_BOLD),
    20: ("=C10-C19", FONT_FORMULA_BOLD),
    21: (accts["6050"]["natural_balance"], FONT_INPUT),
    22: ("=C20-C21", FONT_FORMULA_BOLD),
    23: (0.00, FONT_INPUT),
    24: ("=C22-C23", FONT_FORMULA_BOLD),
}
for r, (val, fnt) in p0_is.items():
    cell = ws_mod.cell(row=r, column=3, value=val)
    cell.font = fnt
    cell.number_format = "0.0%" if r == 11 else "$#,##0.00"
    cell.alignment = Alignment(horizontal="right")
    cell.border = BORDER_TOTAL if r == 24 else (BORDER_SUBTOTAL if r in (8, 10, 19, 20, 22) else BORDER_DATA)
    if r in (8, 10, 20, 24):
        cell.fill = TOTAL_FILL

for col_idx in range(4, 16):
    col = get_column_letter(col_idx)
    prev_col = get_column_letter(col_idx - 1)
    is_fc = {
        6:  (f"={col}8/(1-Assumptions!$F$9)", FONT_FORMULA),
        7:  (f"=-{col}6*Assumptions!$F$9", FONT_LINK),
        8:  (f"={prev_col}8*(1+Assumptions!$F$8)", FONT_FORMULA_BOLD),
        9:  (f"={col}8*(1-Assumptions!$F$10)", FONT_LINK),
        10: (f"={col}8-{col}9", FONT_FORMULA_BOLD),
        11: (f"=IFERROR({col}10/{col}8,0)", FONT_ITALIC),
        12: ("=Assumptions!$F$14", FONT_LINK),
        13: ("=Assumptions!$F$15", FONT_LINK),
        14: ("=Assumptions!$F$16", FONT_LINK),
        15: ("=Assumptions!$F$17", FONT_LINK),
        16: ("=Assumptions!$F$18", FONT_LINK),
        17: ("=Assumptions!$F$19", FONT_LINK),
        18: ("=Assumptions!$F$20", FONT_LINK),
        19: (f"=SUM({col}12:{col}18)", FONT_FORMULA_BOLD),
        20: (f"={col}10-{col}19", FONT_FORMULA_BOLD),
        21: (f"=-{col}31", FONT_FORMULA),
        22: (f"={col}20-{col}21", FONT_FORMULA_BOLD),
        23: (f"=MAX(0,{col}22*Assumptions!$F$22)", FONT_FORMULA),
        24: (f"={col}22-{col}23", FONT_FORMULA_BOLD),
    }
    for r, (formula, fnt) in is_fc.items():
        cell = ws_mod.cell(row=r, column=col_idx, value=formula)
        cell.font = fnt
        cell.number_format = "0.0%" if r == 11 else "$#,##0.00"
        cell.alignment = Alignment(horizontal="right")
        cell.border = BORDER_TOTAL if r == 24 else (BORDER_SUBTOTAL if r in (8, 10, 19, 20, 22) else BORDER_DATA)
        if r in (8, 10, 20, 24):
            cell.fill = TOTAL_FILL

for r in range(6, 25):
    cell = ws_mod.cell(row=r, column=16)
    if r == 11:
        cell.value = "=IFERROR(P10/P8,0)"
        cell.font = FONT_ITALIC
        cell.number_format = "0.0%"
    else:
        cell.value = f"=SUM(D{r}:O{r})"
        cell.font = FONT_FORMULA_BOLD if r in (8, 10, 19, 20, 22, 24) else FONT_FORMULA
        cell.number_format = "$#,##0.00"
    cell.alignment = Alignment(horizontal="right")
    cell.border = BORDER_TOTAL if r == 24 else (BORDER_SUBTOTAL if r in (8, 10, 19, 20, 22) else BORDER_DATA)
    if r in (8, 10, 20, 24):
        cell.fill = TOTAL_FILL


# ------------------------------------------------------------------------------
# SECTION 2: SUPPORTING SCHEDULES — PP&E & PREPAID INSURANCE (Rows 26-37)
# ------------------------------------------------------------------------------
ws_mod.merge_cells("A26:P26")
ws_mod["A26"] = "2. SUPPORTING SCHEDULES — PP&E & PREPAID INSURANCE ROLL-FORWARD (CAD)"
ws_mod["A26"].font = FONT_SEC_HDR
ws_mod["A26"].fill = SUBHEADER_FILL
ws_mod.row_dimensions[26].height = 20

sched_specs = [
    (27, "Beginning Gross PP&E", "1510", False),
    (28, "(+) Monthly Maintenance CapEx Additions", "1510", False),
    (29, "Ending Gross PP&E", "1510", True),
    (30, "Beginning Accumulated Depreciation", "1520", False),
    (31, "(-) Monthly Depreciation (60-Mo Straight-Line)", "6050", False),
    (32, "Ending Accumulated Depreciation", "1520", True),
    (33, "Net PP&E", "1510-1520", True),
    (34, "Beginning Prepaid Insurance", "1400", False),
    (35, "(+) Annual Policy Renewal (Nov 2027)", "1400", False),
    (36, "(-) Monthly Insurance Amortization", "6040", False),
    (37, "Ending Prepaid Insurance", "1400", True),
]
style_row_headers(ws_mod, sched_specs)

p0_sched = {
    27: ("—", FONT_ITALIC),
    28: (0.00, FONT_INPUT),
    29: (kpis["gross_ppe"], FONT_INPUT_BOLD),
    30: ("—", FONT_ITALIC),
    31: (kpis["accum_depreciation"], FONT_INPUT),
    32: (kpis["accum_depreciation"], FONT_INPUT_BOLD),
    33: ("=C29+C32", FONT_FORMULA_BOLD),
    34: ("—", FONT_ITALIC),
    35: (0.00, FONT_INPUT),
    36: (-accts["6040"]["natural_balance"], FONT_INPUT),
    37: (kpis["prepaid_insurance"], FONT_INPUT_BOLD),
}
for r, (val, fnt) in p0_sched.items():
    cell = ws_mod.cell(row=r, column=3, value=val)
    cell.font = fnt
    cell.number_format = "$#,##0.00" if val != "—" else "@"
    cell.alignment = Alignment(horizontal="right" if val != "—" else "center")
    cell.border = BORDER_SUBTOTAL if r in (29, 32, 33, 37) else BORDER_DATA
    if r in (33, 37):
        cell.fill = TOTAL_FILL

for col_idx in range(4, 16):
    col = get_column_letter(col_idx)
    prev_col = get_column_letter(col_idx - 1)
    renewal_formula = "=12*Assumptions!$F$17" if col_idx == 15 else "=0"

    sched_fc = {
        27: (f"={prev_col}29", FONT_FORMULA),
        28: ("=Assumptions!$F$21", FONT_LINK),
        29: (f"={col}27+{col}28", FONT_FORMULA_BOLD),
        30: (f"={prev_col}32", FONT_FORMULA),
        31: (f"=-{col}29/60", FONT_FORMULA),
        32: (f"={col}30+{col}31", FONT_FORMULA_BOLD),
        33: (f"={col}29+{col}32", FONT_FORMULA_BOLD),
        34: (f"={prev_col}37", FONT_FORMULA),
        35: (renewal_formula, FONT_LINK if col_idx == 15 else FONT_FORMULA),
        36: (f"=-{col}15", FONT_FORMULA),
        37: (f"={col}34+{col}35+{col}36", FONT_FORMULA_BOLD),
    }
    for r, (formula, fnt) in sched_fc.items():
        cell = ws_mod.cell(row=r, column=col_idx, value=formula)
        cell.font = fnt
        cell.number_format = "$#,##0.00"
        cell.alignment = Alignment(horizontal="right")
        cell.border = BORDER_SUBTOTAL if r in (29, 32, 33, 37) else BORDER_DATA
        if r in (33, 37):
            cell.fill = TOTAL_FILL

for r in range(27, 38):
    cell = ws_mod.cell(row=r, column=16)
    if r in (28, 31, 35, 36):
        cell.value = f"=SUM(D{r}:O{r})"
        cell.font = FONT_FORMULA
    elif r in (29, 32, 33, 37):
        cell.value = f"=O{r}"
        cell.font = FONT_FORMULA_BOLD
    else:
        cell.value = f"=D{r}"
        cell.font = FONT_FORMULA
    cell.number_format = "$#,##0.00"
    cell.alignment = Alignment(horizontal="right")
    cell.border = BORDER_SUBTOTAL if r in (29, 32, 33, 37) else BORDER_DATA
    if r in (33, 37):
        cell.fill = TOTAL_FILL


# ------------------------------------------------------------------------------
# SECTION 3: BALANCE SHEET (Rows 39-58)
# ------------------------------------------------------------------------------
ws_mod.merge_cells("A39:P39")
ws_mod["A39"] = "3. BALANCE SHEET (CAD — POINT-IN-TIME ENDING BALANCES)"
ws_mod["A39"].font = FONT_SEC_HDR
ws_mod["A39"].fill = SUBHEADER_FILL
ws_mod.row_dimensions[39].height = 20

bs_specs = [
    (40, "Cash & Cash Equivalents", "1010", False),
    (41, "Accounts Receivable (A/R)", "1200", False),
    (42, "Inventory Asset", "1300", False),
    (43, "Prepaid Insurance", "1400", False),
    (44, "Total Current Assets", "Calc", True),
    (45, "Gross PP&E", "1510", False),
    (46, "Accumulated Depreciation", "1520", False),
    (47, "Net PP&E", "1510-1520", True),
    (48, "TOTAL ASSETS", "Assets", True),
    (49, "Accounts Payable (A/P)", "2000", False),
    (50, "Accrued Liabilities", "2100", False),
    (51, "Unearned Revenue (Customer Deposits)", "2200", False),
    (52, "Net GST Payable / (Recoverable ITC)", "2300", False),
    (53, "Total Liabilities", "Liab", True),
    (54, "Common Shares", "3010", False),
    (55, "Retained Earnings", "3200", False),
    (56, "Total Shareholders' Equity", "Equity", True),
    (57, "TOTAL LIABILITIES & EQUITY", "L&E", True),
    (58, "Balance Sheet Check (Assets - L&E)", "Check", True),
]
style_row_headers(ws_mod, bs_specs)

p0_bs = {
    40: (kpis["cash"], FONT_INPUT),
    41: (kpis["accounts_receivable"], FONT_INPUT),
    42: (kpis["inventory"], FONT_INPUT),
    43: ("=C37", FONT_FORMULA),
    44: ("=SUM(C40:C43)", FONT_FORMULA_BOLD),
    45: ("=C29", FONT_FORMULA),
    46: ("=C32", FONT_FORMULA),
    47: ("=C45+C46", FONT_FORMULA_BOLD),
    48: ("=C44+C47", FONT_FORMULA_BOLD),
    49: (kpis["accounts_payable"], FONT_INPUT),
    50: (kpis["accrued_liabilities"], FONT_INPUT),
    51: (kpis["unearned_revenue"], FONT_INPUT),
    52: (kpis["net_gst_payable_itc"], FONT_INPUT),
    53: ("=SUM(C49:C52)", FONT_FORMULA_BOLD),
    54: (kpis["common_shares"], FONT_INPUT),
    55: ("=C24", FONT_FORMULA),
    56: ("=SUM(C54:C55)", FONT_FORMULA_BOLD),
    57: ("=C53+C56", FONT_FORMULA_BOLD),
    58: ("=ROUND(C48-C57,2)", FONT_FORMULA_BOLD),
}
for r, (val, fnt) in p0_bs.items():
    cell = ws_mod.cell(row=r, column=3, value=val)
    cell.font = fnt
    cell.number_format = "$#,##0.00"
    cell.alignment = Alignment(horizontal="right")
    cell.border = BORDER_TOTAL if r in (48, 57) else (BORDER_SUBTOTAL if r in (44, 47, 53, 56) else BORDER_DATA)
    if r in (48, 57):
        cell.fill = TOTAL_FILL

for col_idx in range(4, 16):
    col = get_column_letter(col_idx)
    prev_col = get_column_letter(col_idx - 1)
    bs_fc = {
        40: (f"={col}77", FONT_FORMULA_BOLD),                            # CLOSED LOOP: Links directly to Ending Cash on CFS!
        41: (f"=({col}8/30)*Assumptions!$F$11", FONT_LINK),
        42: (f"=({col}9/30)*Assumptions!$F$12", FONT_LINK),
        43: (f"={col}37", FONT_FORMULA),
        44: (f"=SUM({col}40:{col}43)", FONT_FORMULA_BOLD),
        45: (f"={col}29", FONT_FORMULA),
        46: (f"={col}32", FONT_FORMULA),
        47: (f"={col}45+{col}46", FONT_FORMULA_BOLD),
        48: (f"={col}44+{col}47", FONT_FORMULA_BOLD),
        49: (f"=({col}9/30)*Assumptions!$F$13", FONT_LINK),
        50: (f"={prev_col}50", FONT_FORMULA),
        51: (f"=MAX(0,{prev_col}51-2000)", FONT_FORMULA),
        52: (f"={prev_col}52", FONT_FORMULA),
        53: (f"=SUM({col}49:{col}52)", FONT_FORMULA_BOLD),
        54: (f"={prev_col}54", FONT_FORMULA),
        55: (f"={prev_col}55+{col}24", FONT_FORMULA),
        56: (f"=SUM({col}54:{col}55)", FONT_FORMULA_BOLD),
        57: (f"={col}53+{col}56", FONT_FORMULA_BOLD),
        58: (f"=ROUND({col}48-{col}57,2)", FONT_FORMULA_BOLD),
    }
    for r, (formula, fnt) in bs_fc.items():
        cell = ws_mod.cell(row=r, column=col_idx, value=formula)
        cell.font = fnt
        cell.number_format = "$#,##0.00"
        cell.alignment = Alignment(horizontal="right")
        cell.border = BORDER_TOTAL if r in (48, 57) else (BORDER_SUBTOTAL if r in (44, 47, 53, 56) else BORDER_DATA)
        if r in (48, 57):
            cell.fill = TOTAL_FILL

for r in range(40, 59):
    cell = ws_mod.cell(row=r, column=16, value=f"=O{r}")
    cell.font = FONT_FORMULA_BOLD if r in (44, 47, 48, 53, 56, 57, 58) else FONT_FORMULA
    cell.number_format = "$#,##0.00"
    cell.alignment = Alignment(horizontal="right")
    cell.border = BORDER_TOTAL if r in (48, 57) else (BORDER_SUBTOTAL if r in (44, 47, 53, 56) else BORDER_DATA)
    if r in (48, 57):
        cell.fill = TOTAL_FILL


# ------------------------------------------------------------------------------
# SECTION 4: INDIRECT CASH FLOW STATEMENT (Rows 60-77)
# ------------------------------------------------------------------------------
ws_mod.merge_cells("A60:P60")
ws_mod["A60"] = "4. INDIRECT CASH FLOW STATEMENT (CAD — OPERATING, INVESTING & FINANCING)"
ws_mod["A60"].font = FONT_SEC_HDR
ws_mod["A60"].fill = SUBHEADER_FILL
ws_mod.row_dimensions[60].height = 20

cfs_specs = [
    (61, "Net Income", "IS", False),
    (62, "(+) Depreciation Expense (Non-Cash)", "IS", False),
    (63, "Change in Accounts Receivable (A/R)", "WC", False),
    (64, "Change in Inventory Asset", "WC", False),
    (65, "Change in Prepaid Insurance (incl. Nov Renewal)", "WC", False),
    (66, "Change in Accounts Payable (A/P)", "WC", False),
    (67, "Change in Accrued Liabilities", "WC", False),
    (68, "Change in Unearned Revenue", "WC", False),
    (69, "Change in Net GST Payable / ITC", "WC", False),
    (70, "Cash Flow from Operating Activities (CFO)", "CFO", True),
    (71, "(-) Capital Expenditures (PP&E Additions)", "CFI", False),
    (72, "Cash Flow from Investing Activities (CFI)", "CFI", True),
    (73, "(+) Issuance of Common Shares / Debt", "CFF", False),
    (74, "Cash Flow from Financing Activities (CFF)", "CFF", True),
    (75, "Net Change in Cash", "Calc", True),
    (76, "Beginning Cash Balance", "1010", False),
    (77, "Ending Cash Balance", "1010", True),
]
style_row_headers(ws_mod, cfs_specs)

# Period 0 column on CFS displays historical note / Ending Cash tie-out
for r in range(61, 77):
    cell = ws_mod.cell(row=r, column=3, value="—")
    cell.font = FONT_ITALIC
    cell.alignment = Alignment(horizontal="center")
    cell.border = BORDER_SUBTOTAL if r in (70, 72, 74, 75) else BORDER_DATA
c_p0_end_cash = ws_mod.cell(row=77, column=3, value="=C40")
c_p0_end_cash.font = FONT_FORMULA_BOLD
c_p0_end_cash.number_format = "$#,##0.00"
c_p0_end_cash.alignment = Alignment(horizontal="right")
c_p0_end_cash.border = BORDER_TOTAL
c_p0_end_cash.fill = TOTAL_FILL

# Forecast Months (Cols D..O = cols 4..15)
for col_idx in range(4, 16):
    col = get_column_letter(col_idx)
    prev_col = get_column_letter(col_idx - 1)
    cfs_fc = {
        61: (f"={col}24", FONT_FORMULA),               # Net Income
        62: (f"={col}21", FONT_FORMULA),               # (+) Depreciation
        63: (f"={prev_col}41-{col}41", FONT_FORMULA),  # Asset rule: Prior - Current
        64: (f"={prev_col}42-{col}42", FONT_FORMULA),  # Asset rule: Prior - Current
        65: (f"={prev_col}43-{col}43", FONT_FORMULA),  # Asset rule: Prior - Current (handles Nov renewal!)
        66: (f"={col}49-{prev_col}49", FONT_FORMULA),  # Liability rule: Current - Prior
        67: (f"={col}50-{prev_col}50", FONT_FORMULA),  # Liability rule: Current - Prior
        68: (f"={col}51-{prev_col}51", FONT_FORMULA),  # Liability rule: Current - Prior
        69: (f"={col}52-{prev_col}52", FONT_FORMULA),  # Liability rule: Current - Prior
        70: (f"=SUM({col}61:{col}69)", FONT_FORMULA_BOLD),
        71: (f"=-{col}28", FONT_FORMULA),              # CapEx outflow
        72: (f"={col}71", FONT_FORMULA_BOLD),
        73: (f"={col}54-{prev_col}54", FONT_FORMULA),  # Equity issuance
        74: (f"={col}73", FONT_FORMULA_BOLD),
        75: (f"={col}70+{col}72+{col}74", FONT_FORMULA_BOLD),
        76: (f"={prev_col}40", FONT_FORMULA),          # Beginning Cash = Prior Ending BS Cash
        77: (f"={col}75+{col}76", FONT_FORMULA_BOLD),  # Ending Cash = Net Change + Beginning Cash
    }
    for r, (formula, fnt) in cfs_fc.items():
        cell = ws_mod.cell(row=r, column=col_idx, value=formula)
        cell.font = fnt
        cell.number_format = "$#,##0.00"
        cell.alignment = Alignment(horizontal="right")
        cell.border = BORDER_TOTAL if r == 77 else (BORDER_SUBTOTAL if r in (70, 72, 74, 75) else BORDER_DATA)
        if r in (70, 75, 77):
            cell.fill = TOTAL_FILL

# Col P (12M Forecast Total for CFS flows; Beginning Cash = D76; Ending Cash = O77)
for r in range(61, 78):
    cell = ws_mod.cell(row=r, column=16)
    if r == 76:
        cell.value = "=D76"
        cell.font = FONT_FORMULA
    elif r == 77:
        cell.value = "=O77"
        cell.font = FONT_FORMULA_BOLD
    else:
        cell.value = f"=SUM(D{r}:O{r})"
        cell.font = FONT_FORMULA_BOLD if r in (70, 72, 74, 75) else FONT_FORMULA
    cell.number_format = "$#,##0.00"
    cell.alignment = Alignment(horizontal="right")
    cell.border = BORDER_TOTAL if r == 77 else (BORDER_SUBTOTAL if r in (70, 72, 74, 75) else BORDER_DATA)
    if r in (70, 75, 77):
        cell.fill = TOTAL_FILL

ws_mod.column_dimensions["A"].width = 42
ws_mod.column_dimensions["B"].width = 11
for col_idx in range(3, 17):
    ws_mod.column_dimensions[get_column_letter(col_idx)].width = 14

wb.save(OUTPUT_XLSX)
print(f"Updated {OUTPUT_XLSX}: Indirect Cash Flow Statement (Rows 60-77) built and closed-loop Balance Sheet linked!")
