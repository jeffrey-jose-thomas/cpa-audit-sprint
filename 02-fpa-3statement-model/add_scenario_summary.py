from pathlib import Path
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

MODEL_PATH = Path("02_FPA_3Statement_Model_2027.xlsx")
wb = openpyxl.load_workbook(MODEL_PATH)

# Remove Scenario_Summary if re-running script so it stays idempotent
if "Scenario_Summary" in wb.sheetnames:
    del wb["Scenario_Summary"]

ws = wb.create_sheet(title="Scenario_Summary")

# Corporate Styling Palette
NAVY_HEADER = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
SUBHEADER_FILL = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
ACTIVE_CASE_FILL = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
TOTAL_FILL = PatternFill(start_color="EEF2F8", end_color="EEF2F8", fill_type="solid")
ZEBRA_FILL = PatternFill(start_color="F9FAFC", end_color="F9FAFC", fill_type="solid")

FONT_TITLE = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name="Calibri", size=10, italic=True, color="1B365D")
FONT_TBL_HDR = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
FONT_SEC_HDR = Font(name="Calibri", size=10, bold=True, color="1B365D")
FONT_FORMULA = Font(name="Calibri", size=10, bold=False, color="000000")
FONT_FORMULA_BOLD = Font(name="Calibri", size=10, bold=True, color="000000")
FONT_LINK = Font(name="Calibri", size=10, bold=False, color="008000")
FONT_LINK_BOLD = Font(name="Calibri", size=10, bold=True, color="008000")
FONT_ITALIC = Font(name="Calibri", size=9, italic=True, color="444444")

THIN_GRAY = Side(border_style="thin", color="D9D9D9")
TOP_THIN = Side(border_style="thin", color="000000")
DOUBLE_BOTTOM = Side(border_style="double", color="000000")

BORDER_DATA = Border(left=THIN_GRAY, right=THIN_GRAY, top=THIN_GRAY, bottom=THIN_GRAY)
BORDER_SUBTOTAL = Border(top=TOP_THIN, bottom=TOP_THIN)
BORDER_TOTAL = Border(top=TOP_THIN, bottom=DOUBLE_BOTTOM)

# Title Banner
ws.merge_cells("A1:H1")
ws["A1"] = "PACIFIC COAST INDUSTRIAL SUPPLY LTD. — SCENARIO COMPARISON & CASH RUNWAY STRESS TEST"
ws["A1"].font = FONT_TITLE
ws["A1"].fill = NAVY_HEADER
ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws.row_dimensions[1].height = 28

ws.merge_cells("A2:H2")
ws["A2"] = "Side-by-Side 12-Month Forecast Comparison (Dec 2026 – Nov 2027) | Live Active Case Controlled by Assumptions!C4"
ws["A2"].font = FONT_SUBTITLE
ws["A2"].fill = SUBHEADER_FILL
ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
ws.row_dimensions[2].height = 20

# Executive Summary Comparison Table (Rows 4-15)
ws.merge_cells("A4:H4")
ws["A4"] = "1. EXECUTIVE SCENARIO COMPARISON MATRIX (12-MONTH FORECAST: DEC 2026 – NOV 2027)"
ws["A4"].font = FONT_SEC_HDR
ws["A4"].fill = SUBHEADER_FILL
ws.row_dimensions[4].height = 20

exec_headers = [
    "Key FP&A Metric / Liquidity KPI",
    "Base Case (1)",
    "Best Case (2)",
    "Worst Case (3)",
    "Live Active Model",
    "Live vs. Selected Case Check",
    "Best vs. Base Spread",
    "Worst vs. Base Spread",
]
ws.row_dimensions[5].height = 24
for idx, text in enumerate(exec_headers, start=1):
    c = ws.cell(row=5, column=idx, value=text)
    c.font = FONT_TBL_HDR
    c.fill = NAVY_HEADER
    c.alignment = Alignment(horizontal="center" if idx >= 2 else "left", vertical="center", wrap_text=True)

# Helper calculation engine placed cleanly below in Rows 19-45 so all 3 cases evaluate simultaneously without macros:
# Col B = Base (Assumptions!C), Col C = Best (Assumptions!D), Col D = Worst (Assumptions!E)
# Monthly Net Revenue rows for the 3 cases will sit in Rows 21-32 (Cols B, C, D)
# Monthly Ending Cash rows for the 3 cases will sit in Rows 35-46 (Cols B, C, D)

summary_rows = [
    # (Row, Label, BaseFormula, BestFormula, WorstFormula, LiveModelFormula, NumFmt, IsBold)
    (6,  "Monthly Net Revenue Growth Rate (% MoM)", "=Assumptions!C8", "=Assumptions!D8", "=Assumptions!E8", "=Assumptions!F8", "0.00%", False),
    (7,  "Gross Margin (% of Net Revenue)", "=Assumptions!C10", "=Assumptions!D10", "=Assumptions!E10", "=Assumptions!F10", "0.00%", False),
    (8,  "Cash Conversion Cycle (DSO + DIO - DPO Days)", "=Assumptions!C11+Assumptions!C12-Assumptions!C13", "=Assumptions!D11+Assumptions!D12-Assumptions!D13", "=Assumptions!E11+Assumptions!E12-Assumptions!E13", "=Assumptions!F11+Assumptions!F12-Assumptions!F13", "0.0", False),
    (9,  "12-Month Total Net Revenue", "=SUM(B21:B32)", "=SUM(C21:C32)", "=SUM(D21:D32)", "='3Statement_Model'!P8", "$#,##0.00", True),
    (10, "12-Month Total Gross Profit", "=B9*B7", "=C9*C7", "=D9*D7", "='3Statement_Model'!P10", "$#,##0.00", False),
    (11, "12-Month Total EBITDA", "=B10-12*SUM(Assumptions!C14:C20)", "=C10-12*SUM(Assumptions!D14:D20)", "=D10-12*SUM(Assumptions!E14:E20)", "='3Statement_Model'!P20", "$#,##0.00", True),
    (12, "12-Month Total Net Income (After 11% BC Tax)", "=SUM(B49:B60)", "=SUM(C49:C60)", "=SUM(D49:D60)", "='3Statement_Model'!P24", "$#,##0.00", True),
    (13, "Ending Cash Balance (Nov 30, 2027)", "=B46", "=C46", "=D46", "='3Statement_Model'!O77", "$#,##0.00", True),
    (14, "Minimum Cash Balance (12M Liquidity Trough)", "=MIN(B35:B46)", "=MIN(C35:C46)", "=MIN(D35:D46)", "=MIN('3Statement_Model'!D77:O77)", "$#,##0.00", False),
    (15, "Liquidity Status / Cash Runway Assessment", '=IF(B14>25000,"Self-Funded (>12 Mo Runway)","Watch Liquidity")', '=IF(C14>25000,"Self-Funded (>12 Mo Runway)","Watch Liquidity")', '=IF(D14>25000,"Self-Funded (>12 Mo Runway)","Watch Liquidity")', '=IF(E14>25000,"Self-Funded (>12 Mo Runway)","Watch Liquidity")', "@", True),
]

for r, lbl, f_base, f_best, f_worst, f_live, num_fmt, is_bold in summary_rows:
    ws.row_dimensions[r].height = 20
    fill = TOTAL_FILL if is_bold else (ZEBRA_FILL if r % 2 == 1 else PatternFill(fill_type=None))

    c1 = ws.cell(row=r, column=1, value=lbl)
    c1.font = FONT_FORMULA_BOLD if is_bold else FONT_FORMULA
    c1.fill = fill
    c1.border = BORDER_DATA

    for col_i, form in enumerate([f_base, f_best, f_worst, f_live], start=2):
        c = ws.cell(row=r, column=col_i, value=form)
        is_cross_sheet = ("Assumptions!" in form) or ("'3Statement_Model'!" in form)
        if is_cross_sheet:
            c.font = FONT_LINK_BOLD if is_bold else FONT_LINK
        else:
            c.font = FONT_FORMULA_BOLD if is_bold else FONT_FORMULA
        c.number_format = num_fmt
        c.alignment = Alignment(horizontal="center" if num_fmt == "@" else "right")
        c.fill = ACTIVE_CASE_FILL if col_i == 5 else fill
        c.border = BORDER_TOTAL if r == 13 else BORDER_DATA

    # Col F (6): Live vs Selected Case Check (verifies Active Live Model matches the chosen column to $0.00)
    c_chk = ws.cell(row=r, column=6)
    if num_fmt == "@":
        c_chk.value = '=IF(E15=CHOOSE(Assumptions!$C$4,B15,C15,D15),"MATCH","CHECK")'
        c_chk.alignment = Alignment(horizontal="center")
    else:
        c_chk.value = f"=ROUND(E{r}-CHOOSE(Assumptions!$C$4,B{r},C{r},D{r}),2)"
        c_chk.number_format = num_fmt
        c_chk.alignment = Alignment(horizontal="right")
    c_chk.font = FONT_FORMULA_BOLD if is_bold else FONT_FORMULA
    c_chk.fill = fill
    c_chk.border = BORDER_DATA

    # Col G (7) & Col H (8): Best vs Base and Worst vs Base Spreads
    for col_i, target_col in [(7, "C"), (8, "D")]:
        c_sp = ws.cell(row=r, column=col_i)
        if num_fmt == "@":
            c_sp.value = "—"
            c_sp.alignment = Alignment(horizontal="center")
        else:
            c_sp.value = f"={target_col}{r}-B{r}"
            c_sp.number_format = num_fmt
            c_sp.alignment = Alignment(horizontal="right")
        c_sp.font = FONT_FORMULA
        c_sp.fill = fill
        c_sp.border = BORDER_DATA

# ------------------------------------------------------------------------------
# SUPPORTING MULTI-SCENARIO MONTHLY SCHEDULES (Rows 18-60)
# ------------------------------------------------------------------------------
months = ["Dec 2026", "Jan 2027", "Feb 2027", "Mar 2027", "Apr 2027", "May 2027",
          "Jun 2027", "Jul 2027", "Aug 2027", "Sep 2027", "Oct 2027", "Nov 2027"]

# Block A: Monthly Net Revenue by Scenario (Rows 20-32)
ws.merge_cells("A19:D19")
ws["A19"] = "2A. MONTHLY NET REVENUE SCHEDULE BY SCENARIO"
ws["A19"].font = FONT_SEC_HDR
ws["A19"].fill = SUBHEADER_FILL

for idx, h in enumerate(["Month", "Base Case (1)", "Best Case (2)", "Worst Case (3)"], start=1):
    c = ws.cell(row=20, column=idx, value=h)
    c.font = FONT_TBL_HDR
    c.fill = NAVY_HEADER
    c.alignment = Alignment(horizontal="center" if idx > 1 else "left")

for m_idx, m_name in enumerate(months):
    r = 21 + m_idx
    ws.cell(row=r, column=1, value=m_name).font = FONT_FORMULA
    ws.cell(row=r, column=1).border = BORDER_DATA
    for c_idx, col_let in [(2, "B"), (3, "C"), (4, "D")]:
        c = ws.cell(row=r, column=c_idx)
        if m_idx == 0:
            c.value = f"='3Statement_Model'!$C$8*(1+{col_let}$6)"
        else:
            c.value = f"={col_let}{r-1}*(1+{col_let}$6)"
        c.font = FONT_FORMULA
        c.number_format = "$#,##0.00"
        c.alignment = Alignment(horizontal="right")
        c.border = BORDER_DATA

# Block B: Monthly Ending Cash Balance by Scenario (Rows 34-46)
ws.merge_cells("A34:D34")
ws["A34"] = "2B. MONTHLY ENDING CASH BALANCE BY SCENARIO (LIQUIDITY RUNWAY)"
ws["A34"].font = FONT_SEC_HDR
ws["A34"].fill = SUBHEADER_FILL

for m_idx, m_name in enumerate(months):
    r = 35 + m_idx
    rev_r = 21 + m_idx
    ni_r = 49 + m_idx
    ws.cell(row=r, column=1, value=m_name).font = FONT_FORMULA
    ws.cell(row=r, column=1).border = BORDER_DATA
    for c_idx, (col_let, assump_col) in enumerate([("B", "C"), ("C", "D"), ("D", "E")], start=2):
        # Exact cash bridge: Prior Cash + Net Income + Depr - Change in NWC (AR + Inv - AP) - Change in Prepaid - Change in Unearned - CapEx
        prev_cash = "'3Statement_Model'!$C$40" if m_idx == 0 else f"{col_let}{r-1}"
        prev_rev = "'3Statement_Model'!$C$8" if m_idx == 0 else f"{col_let}{rev_r-1}"
        # Working capital net asset factor = (DSO + (1-GM)*DIO - (1-GM)*DPO)/30
        wc_factor = f"(Assumptions!{assump_col}$11+(1-Assumptions!{assump_col}$10)*(Assumptions!{assump_col}$12-Assumptions!{assump_col}$13))/30"
        delta_wc = f"(({col_let}{rev_r}-{prev_rev})*{wc_factor})" if m_idx > 0 else (
            f"(({col_let}{rev_r}*{wc_factor})-('3Statement_Model'!$C$41+'3Statement_Model'!$C$42-'3Statement_Model'!$C$49))"
        )
        # Prepaid cash impact = -$4,800 renewal in Nov 2027 (m_idx == 11), $0 cash outflow in Dec-Oct (amortization is non-cash!)
        prepaid_cash_out = f"12*Assumptions!{assump_col}$17" if m_idx == 11 else "0"
        # Unearned revenue cash unwind = -$2,000 in Dec 2026 & Jan 2027 (m_idx in 0, 1)
        unearned_unwind = "2000" if m_idx in (0, 1) else "0"
        # CapEx = Assumptions!{assump_col}$21
        c = ws.cell(row=r, column=c_idx)
        non_cash_addbacks = f"(('3Statement_Model'!$C$29+{m_idx+1}*Assumptions!{assump_col}$21)/60)+Assumptions!{assump_col}$17"
        c.value = f"={prev_cash}+{col_let}{ni_r}+{non_cash_addbacks}-{delta_wc}-{prepaid_cash_out}-{unearned_unwind}-Assumptions!{assump_col}$21"
        c.font = FONT_FORMULA
        c.number_format = "$#,##0.00"
        c.alignment = Alignment(horizontal="right")
        c.border = BORDER_DATA

# Block C: Monthly Net Income by Scenario (Rows 48-60)
ws.merge_cells("A48:D48")
ws["A48"] = "2C. MONTHLY NET INCOME SCHEDULE BY SCENARIO"
ws["A48"].font = FONT_SEC_HDR
ws["A48"].fill = SUBHEADER_FILL

for m_idx, m_name in enumerate(months):
    r = 49 + m_idx
    rev_r = 21 + m_idx
    ws.cell(row=r, column=1, value=m_name).font = FONT_FORMULA
    ws.cell(row=r, column=1).border = BORDER_DATA
    for c_idx, (col_let, assump_col) in enumerate([("B", "C"), ("C", "D"), ("D", "E")], start=2):
        # Gross PP&E at month m_idx+1 = 18000 + (m_idx+1)*CapEx; Depr = Gross PP&E / 60
        depr_expr = f"(('3Statement_Model'!$C$29+{m_idx+1}*Assumptions!{assump_col}$21)/60)"
        ebit_expr = f"({col_let}{rev_r}*{col_let}$7-SUM(Assumptions!{assump_col}$14:{assump_col}$20)-{depr_expr})"
        c = ws.cell(row=r, column=c_idx)
        c.value = f"={ebit_expr}-MAX(0,{ebit_expr}*Assumptions!{assump_col}$22)"
        c.font = FONT_FORMULA
        c.number_format = "$#,##0.00"
        c.alignment = Alignment(horizontal="right")
        c.border = BORDER_DATA

for col_idx, width in {1: 42, 2: 16, 3: 16, 4: 16, 5: 18, 6: 22, 7: 18, 8: 18}.items():
    ws.column_dimensions[get_column_letter(col_idx)].width = width

wb.save(MODEL_PATH)
print(f"Added Tab 3 ('Scenario_Summary') to {MODEL_PATH} with Base/Best/Worst comparison & live model reconciliation check!")
