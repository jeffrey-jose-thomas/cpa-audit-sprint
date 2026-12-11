import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

wb = openpyxl.Workbook()
# Remove default blank sheet
wb.remove(wb.active)

# ---------------------------------------------------------------------------
# CPA Modeling & Audit Styling Palette (Wall Street / Big 4 Standard)
# ---------------------------------------------------------------------------
FONT_FAMILY = "Calibri"
font_title = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
font_subtitle = Font(name=FONT_FAMILY, size=10, italic=True, color="D9E1F2")
font_sec_hdr = Font(name=FONT_FAMILY, size=11, bold=True, color="1F4E78")
font_tbl_hdr = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")

# Color-coding convention: Blue = Hardcoded Input | Black = Same-Sheet Formula | Green = Cross-Sheet Link
font_input = Font(name=FONT_FAMILY, size=10, bold=False, color="0000FF")
font_input_bold = Font(name=FONT_FAMILY, size=10, bold=True, color="0000FF")
font_formula = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
font_formula_bold = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
font_link = Font(name=FONT_FAMILY, size=10, bold=False, color="008000")
font_link_bold = Font(name=FONT_FAMILY, size=10, bold=True, color="008000")
font_text = Font(name=FONT_FAMILY, size=10, bold=False, color="000000")
font_text_bold = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
font_tickmark = Font(name=FONT_FAMILY, size=9, italic=True, color="333333")
font_pass = Font(name=FONT_FAMILY, size=10, bold=True, color="006100")

fill_navy = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
fill_subhdr = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
fill_zebra = PatternFill(start_color="F9FAFC", end_color="F9FAFC", fill_type="solid")
fill_total = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
fill_pass = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
fill_legend = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")

thin_side = Side(style="thin", color="BFBFBF")
med_navy = Side(style="medium", color="1F4E78")
double_bottom = Side(style="double", color="000000")
thin_top = Side(style="thin", color="000000")

border_data = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
border_total = Border(top=thin_top, bottom=double_bottom, left=thin_side, right=thin_side)
border_subtotal = Border(top=thin_top, bottom=thin_top, left=thin_side, right=thin_side)

FMT_CURR = '$#,##0.00;($#,##0.00);"-"'
FMT_INT = '#,##0;(#,##0);"-"'
FMT_PCT = '0.0%'

def add_banner(ws, title, subtitle, max_col):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(row=1, column=1, value=f"PACIFIC COAST INDUSTRIAL SUPPLY LTD. — {title}")
    c2 = ws.cell(row=2, column=1, value=subtitle)
    c1.font = font_title
    c2.font = font_subtitle
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(1, max_col + 1):
        ws.cell(row=1, column=col).fill = fill_navy
        ws.cell(row=2, column=col).fill = fill_subhdr
    ws.row_dimensions[1].height = 26
    ws.row_dimensions[2].height = 19
    ws.views.sheetView[0].showGridLines = True

def style_header_row(ws, row_idx, headers, alignments=None):
    ws.row_dimensions[row_idx].height = 24
    for idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=row_idx, column=idx, value=text)
        cell.font = font_tbl_hdr
        cell.fill = fill_navy
        align = alignments[idx - 1] if alignments else "left"
        cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
        cell.border = border_data

def finalize_sheet(ws, col_widths, freeze_cell="A5"):
    ws.freeze_panes = freeze_cell
    for col_idx, width in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(col_idx)].width = width

# ===========================================================================
# TAB 1: WP-00_Index (Binder Cover, Color Legend & Tie-Out Control Dashboard)
# ===========================================================================
ws0 = wb.create_sheet(title="WP-00_Index")
add_banner(
    ws0,
    "MONTH-END CLOSE WORKPAPER BINDER (WP-00)",
    "Period Ended November 30, 2026 | Accounting Basis: Accrual (CAD) | Prepared by: Jeffrey Jose Thomas",
    6,
)

# Color-Coding Standard Legend
ws0.cell(row=4, column=1, value="MODELING & WORKPAPER COLOR CONVENTIONS").font = font_sec_hdr
legend_items = [
    ("Blue Font (#0000FF)", font_input_bold, "Hardcoded source input extracted from QBO / Bank Statement / Subledger PDF"),
    ("Black Font (#000000)", font_formula_bold, "Same-sheet dynamic formula (SUM, SUMIF, variance check)"),
    ("Green Font (#008000)", font_link_bold, "Cross-sheet workpaper link tying supporting schedule to Adjusted Trial Balance"),
]
for i, (label, fnt, desc) in enumerate(legend_items, start=5):
    c_lbl = ws0.cell(row=i, column=1, value=label)
    c_lbl.font = fnt
    c_lbl.fill = fill_legend
    c_lbl.border = border_data
    ws0.merge_cells(start_row=i, start_column=2, end_row=i, end_column=6)
    c_dsc = ws0.cell(row=i, column=2, value=desc)
    c_dsc.font = font_text
    c_dsc.fill = fill_legend
    for c in range(2, 7):
        ws0.cell(row=i, column=c).border = border_data

# Workpaper Index & Automated Control Checks
ws0.cell(row=9, column=1, value="WORKPAPER INDEX & AUTOMATED TIE-OUT CONTROL MATRIX").font = font_sec_hdr
style_header_row(
    ws0,
    10,
    ["WP Ref", "Workpaper Title", "Source PBC Document", "Control Objective", "Variance ($)", "Status"],
    ["center", "left", "left", "left", "right", "center"],
)

index_rows = [
    ("WP-10", "Adjusted Trial Balance", "02_Adjusted_Trial_Balance_2026-11-30.pdf",
     "Total Adjusted Debits equal Total Adjusted Credits ($201,435.00)", "='WP-10_Adj_TB'!I31"),
    ("WP-20", "Adjusting Journal Entries (AJE) Lead", "05_General_Ledger_2026-11.pdf",
     "Total AJE Debits equal Total AJE Credits ($3,545.00)", "='WP-20_AJE_Lead'!H20"),
    ("WP-30", "Bank Reconciliation (TD Chequing 1010)", "01_Bank_Reconciliation_2026-11-30.pdf",
     "Reconciled Bank Balance ties to Adjusted GL Cash ($120,571.50)", "='WP-30_Cash_Rec'!D19"),
    ("WP-40", "Prepaid Insurance & Fixed Asset Rollforward", "04_Balance_Sheet_2026-11-30.pdf",
     "Ending Prepaid ($4,400.00) & Net PP&E ($17,700.00) tie to Adj. TB", "='WP-40_Prepaid_PPE'!G16"),
    ("WP-50", "Working Capital Subledgers (A/R, Inv, A/P)", "06_Inv / 07_AR / 08_AP_Summary.pdf",
     "Subledger totals tie to GL Control Accounts (1200, 1300, 2000)", "='WP-50_WC_Subledgers'!F24"),
]

for offset, (wp_ref, title, pbc, obj, var_formula) in enumerate(index_rows):
    r = 11 + offset
    ws0.row_dimensions[r].height = 22
    c1 = ws0.cell(row=r, column=1, value=wp_ref)
    c1.font = font_text_bold
    c1.alignment = Alignment(horizontal="center", vertical="center")
    c2 = ws0.cell(row=r, column=2, value=title)
    c2.font = font_text_bold
    c3 = ws0.cell(row=r, column=3, value=pbc)
    c3.font = font_text
    c4 = ws0.cell(row=r, column=4, value=obj)
    c4.font = font_text
    c5 = ws0.cell(row=r, column=5, value=var_formula)
    c5.font = font_link_bold
    c5.number_format = FMT_CURR
    c5.alignment = Alignment(horizontal="right", vertical="center")
    c6 = ws0.cell(row=r, column=6, value=f'=IF(ROUND(E{r},2)=0,"PASS","REVIEW")')
    c6.font = font_pass
    c6.fill = fill_pass
    c6.alignment = Alignment(horizontal="center", vertical="center")
    for c in range(1, 7):
        ws0.cell(row=r, column=c).border = border_data

# Sign-off block
ws0.cell(row=18, column=1, value="PREPARER & REVIEWER SIGN-OFF").font = font_sec_hdr
signoff = [
    ("Prepared By:", "Jeffrey Jose Thomas (Accounting & Audit Analyst)", "Completion Date:", "2026-11-30"),
    ("Reviewed By:", "Senior CPA / Audit Manager (Portfolio Review)", "Close Status:", "FINAL — LOCKED FOR FP&A"),
]
for idx, (k1, v1, k2, v2) in enumerate(signoff, start=19):
    ws0.cell(row=idx, column=1, value=k1).font = font_text_bold
    ws0.cell(row=idx, column=2, value=v1).font = font_text
    ws0.cell(row=idx, column=4, value=k2).font = font_text_bold
    ws0.cell(row=idx, column=5, value=v2).font = font_text_bold
    for c in range(1, 7):
        ws0.cell(row=idx, column=c).border = border_data
        ws0.cell(row=idx, column=c).fill = fill_legend

finalize_sheet(ws0, [14, 34, 34, 48, 16, 14], freeze_cell="A11")

# ===========================================================================
# TAB 2: WP-10_Adj_TB (Unadjusted TB -> AJEs -> Adjusted TB -> Financial Stmt Map)
# ===========================================================================
ws1 = wb.create_sheet(title="WP-10_Adj_TB")
add_banner(
    ws1,
    "ADJUSTED TRIAL BALANCE WORKING PAPER (WP-10)",
    "As of November 30, 2026 | Links Dynamically to WP-20 Adjusting Journal Entries",
    10,
)

headers_tb = [
    "Acct #", "Account Name", "FS Map",
    "Unadj. Debit", "Unadj. Credit",
    "AJE Debit", "AJE Credit",
    "Adj. Debit", "Adj. Credit",
    "WP Ref / Tickmark",
]
aligns_tb = ["center", "left", "center", "right", "right", "right", "right", "right", "right", "center"]
style_header_row(ws1, 4, headers_tb, aligns_tb)

# (Acct, Name, FS Map, Unadj DR, Unadj CR, Tickmark)
tb_accounts = [
    ("1010", "TD Commercial Chequing", "BS - Asset", 120571.50, 0.00, "WP-30 [A]"),
    ("1200", "Accounts Receivable (A/R)", "BS - Asset", 19908.00, 0.00, "WP-50 [B]"),
    ("1300", "Inventory Asset", "BS - Asset", 5345.00, 0.00, "WP-50 [C]"),
    ("1400", "Prepaid Insurance", "BS - Asset", 4800.00, 0.00, "WP-40 [D]"),
    ("1510", "Warehouse Equipment", "BS - Asset", 18000.00, 0.00, "WP-40 [E]"),
    ("1520", "Accumulated Depreciation - Equipment", "BS - Asset", 0.00, 0.00, "WP-40 [E]"),
    ("2000", "Accounts Payable (A/P)", "BS - Liab", 0.00, 15730.00, "WP-50 [F]"),
    ("2100", "Accrued Liabilities", "BS - Liab", 0.00, 0.00, "WP-20 [G]"),
    ("2200", "Unearned Revenue", "BS - Liab", 0.00, 6000.00, "WP-20 [H]"),
    ("2300", "GST/HST Payable (Net Recoverable ITC)", "BS - Liab", 895.50, 0.00, "GL-05 [I]"),
    ("3010", "Common Shares", "BS - Equity", 0.00, 150000.00, "JE-001 [J]"),
    ("3200", "Retained Earnings", "BS - Equity", 0.00, 0.00, "Rollforward"),
    ("4010", "Wholesale Product Sales", "IS - Rev", 0.00, 28560.00, "WP-20 [H]"),
    ("4020", "Sales Discounts & Returns", "IS - Rev", 0.00, 0.00, "WP-20 [K]"),
    ("5010", "Cost of Goods Sold (QBO SKU COGS)", "IS - COGS", 17255.00, 0.00, "WP-50 [C]"),
    ("5020", "Freight-In & Inbound Shipping", "IS - COGS", 650.00, 0.00, "GL-05"),
    ("6010", "Warehouse Rent Expense", "IS - OpEx", 3200.00, 0.00, "GL-05"),
    ("6020", "Salaries & Wages Expenses", "IS - OpEx", 7600.00, 0.00, "GL-05"),
    ("6030", "Utilities Expense", "IS - OpEx", 480.00, 0.00, "WP-20 [G]"),
    ("6040", "Insurance Expense", "IS - OpEx", 0.00, 0.00, "WP-40 [D]"),
    ("6050", "Depreciation Expense", "IS - Other", 0.00, 0.00, "WP-40 [E]"),
    ("6060", "Office & Warehouse Supplies", "IS - OpEx", 340.00, 0.00, "GL-05"),
    ("6070", "Professional & Legal Fees", "IS - OpEx", 1200.00, 0.00, "GL-05"),
    ("6080", "Bank Service Charges", "IS - OpEx", 45.00, 0.00, "WP-30 [A]"),
]

start_tb = 5
for idx, (acct, name, fs_map, u_dr, u_cr, tick) in enumerate(tb_accounts):
    r = start_tb + idx
    ws1.row_dimensions[r].height = 20
    row_fill = fill_zebra if idx % 2 == 1 else PatternFill(fill_type=None)

    c_acct = ws1.cell(row=r, column=1, value=acct)
    c_acct.font = font_input_bold
    c_acct.alignment = Alignment(horizontal="center", vertical="center")

    c_name = ws1.cell(row=r, column=2, value=name)
    c_name.font = font_text

    c_map = ws1.cell(row=r, column=3, value=fs_map)
    c_map.font = font_text
    c_map.alignment = Alignment(horizontal="center", vertical="center")

    c_udr = ws1.cell(row=r, column=4, value=u_dr)
    c_udr.font = font_input
    c_udr.number_format = FMT_CURR

    c_ucr = ws1.cell(row=r, column=5, value=u_cr)
    c_ucr.font = font_input
    c_ucr.number_format = FMT_CURR

    # Green cross-sheet SUMIF pulling AJE debits and credits from WP-20_AJE_Lead
    c_adr = ws1.cell(row=r, column=6, value=f"=SUMIF('WP-20_AJE_Lead'!$C$5:$C$16, A{r}, 'WP-20_AJE_Lead'!$F$5:$F$16)")
    c_adr.font = font_link
    c_adr.number_format = FMT_CURR

    c_acr = ws1.cell(row=r, column=7, value=f"=SUMIF('WP-20_AJE_Lead'!$C$5:$C$16, A{r}, 'WP-20_AJE_Lead'!$G$5:$G$16)")
    c_acr.font = font_link
    c_acr.number_format = FMT_CURR

    # Black same-sheet formulas computing net Adjusted Debit / Credit balance
    c_fdr = ws1.cell(row=r, column=8, value=f"=MAX(0, (D{r}-E{r})+(F{r}-G{r}))")
    c_fdr.font = font_formula
    c_fdr.number_format = FMT_CURR

    c_fcr = ws1.cell(row=r, column=9, value=f"=MAX(0, (E{r}-D{r})+(G{r}-F{r}))")
    c_fcr.font = font_formula
    c_fcr.number_format = FMT_CURR

    c_tck = ws1.cell(row=r, column=10, value=tick)
    c_tck.font = font_tickmark
    c_tck.alignment = Alignment(horizontal="center", vertical="center")

    for col in range(1, 11):
        cell = ws1.cell(row=r, column=col)
        cell.border = border_data
        if row_fill.fill_type:
            cell.fill = row_fill

end_tb = start_tb + len(tb_accounts) - 1  # Row 28
tot_row = end_tb + 1  # Row 29
ws1.row_dimensions[tot_row].height = 23
ws1.cell(row=tot_row, column=2, value="TOTAL TRIAL BALANCE").font = font_formula_bold
for col in range(4, 10):
    col_ltr = get_column_letter(col)
    c = ws1.cell(row=tot_row, column=col, value=f"=SUM({col_ltr}{start_tb}:{col_ltr}{end_tb})")
    c.font = font_formula_bold
    c.number_format = FMT_CURR
for col in range(1, 11):
    ws1.cell(row=tot_row, column=col).fill = fill_total
    ws1.cell(row=tot_row, column=col).border = border_total

# Balance Check Row (Row 31)
chk_row = tot_row + 2  # Row 31
ws1.row_dimensions[chk_row].height = 22
ws1.cell(row=chk_row, column=2, value="TRIAL BALANCE OUT-OF-BALANCE CHECK (DR - CR)").font = font_text_bold
ws1.cell(row=chk_row, column=5, value=f"=D{tot_row}-E{tot_row}").number_format = FMT_CURR
ws1.cell(row=chk_row, column=5).font = font_formula_bold
ws1.cell(row=chk_row, column=7, value=f"=F{tot_row}-G{tot_row}").number_format = FMT_CURR
ws1.cell(row=chk_row, column=7).font = font_formula_bold
ws1.cell(row=chk_row, column=9, value=f"=H{tot_row}-I{tot_row}").number_format = FMT_CURR
ws1.cell(row=chk_row, column=9).font = font_formula_bold
c_stat = ws1.cell(row=chk_row, column=10, value=f'=IF(ROUND(I{chk_row},2)=0,"BALANCED","ERROR")')
c_stat.font = font_pass
c_stat.fill = fill_pass
c_stat.alignment = Alignment(horizontal="center", vertical="center")
for col in range(1, 11):
    ws1.cell(row=chk_row, column=col).border = border_data

# Financial Statement Summary Cross-Check (Rows 33-38)
ws1.cell(row=33, column=2, value="FINANCIAL STATEMENT TIE-OUT SUMMARY (PER ADJUSTED TB)").font = font_sec_hdr
fs_checks = [
    ("Net Income (Loss) — November 2026", '=SUMIF(C5:C28,"IS*",I5:I28)-SUMIF(C5:C28,"IS*",H5:H28)', -1030.00),
    ("Total Assets — November 30, 2026", '=SUMIF(C5:C28,"BS - Asset",H5:H28)-SUMIF(C5:C28,"BS - Asset",I5:I28)', 167924.50),
    ("Total Liabilities & Equity (incl. Net Income)", '=SUMIF(C5:C28,"BS - Liab",I5:I28)-SUMIF(C5:C28,"BS - Liab",H5:H28)+SUMIF(C5:C28,"BS - Equity",I5:I28)+H34', 167924.50),
]
style_header_row(ws1, 34, ["", "Financial Statement Line", "QBO Report Benchmark", "Adj. TB Formula", "Variance ($)", "Status"], ["left", "left", "right", "right", "right", "center"])
# Shift fs_checks to rows 35-37 (update row ref in formula 3 to H35)
fs_checks[2] = ("Total Liabilities & Equity (incl. Net Income)", '=SUMIF(C5:C28,"BS - Liab",I5:I28)-SUMIF(C5:C28,"BS - Liab",H5:H28)+SUMIF(C5:C28,"BS - Equity",I5:I28)+D35', 167924.50)

for idx, (lbl, fml, qbo_val) in enumerate(fs_checks, start=35):
    ws1.row_dimensions[idx].height = 20
    ws1.cell(row=idx, column=2, value=lbl).font = font_text_bold
    c_qbo = ws1.cell(row=idx, column=3, value=qbo_val)
    c_qbo.font = font_input
    c_qbo.number_format = FMT_CURR
    c_fml = ws1.cell(row=idx, column=4, value=fml)
    c_fml.font = font_formula_bold
    c_fml.number_format = FMT_CURR
    c_var = ws1.cell(row=idx, column=5, value=f"=D{idx}-C{idx}")
    c_var.font = font_formula_bold
    c_var.number_format = FMT_CURR
    c_ok = ws1.cell(row=idx, column=6, value=f'=IF(ROUND(E{idx},2)=0,"TIE-OUT OK","CHECK")')
    c_ok.font = font_pass
    c_ok.fill = fill_pass
    c_ok.alignment = Alignment(horizontal="center", vertical="center")
    for c in range(2, 7):
        ws1.cell(row=idx, column=c).border = border_data

finalize_sheet(ws1, [10, 38, 14, 15, 15, 15, 15, 15, 15, 16], freeze_cell="A5")

# ===========================================================================
# TAB 3: WP-20_AJE_Lead (Adjusting Journal Entries Schedule)
# ===========================================================================
ws2 = wb.create_sheet(title="WP-20_AJE_Lead")
add_banner(
    ws2,
    "ADJUSTING JOURNAL ENTRIES (AJE) LEAD SCHEDULE (WP-20)",
    "Month-End Cut-Off, Accrual & Reclassification Entries | Posted Effective 2026-11-30",
    8,
)

headers_aje = ["AJE #", "Date", "Acct #", "Account Name", "Journal Entry Description / Audit Basis", "Debit ($)", "Credit ($)", "WP Ref"]
style_header_row(ws2, 4, headers_aje, ["center", "center", "center", "left", "left", "right", "right", "center"])

aje_lines = [
    ("AJE-001", "2026-11-30", "6040", "Insurance Expense", "1-month amortization of annual policy ($4,800 / 12 mos)", 400.00, 0.00, "WP-40"),
    ("AJE-001", "2026-11-30", "1400", "Prepaid Insurance", "Reduce prepaid commercial insurance asset (Nov 2026)", 0.00, 400.00, "WP-40"),
    ("AJE-002", "2026-11-30", "6050", "Depreciation Expense", "Straight-line depreciation on warehouse stacker ($18,000 / 60 mos)", 300.00, 0.00, "WP-40"),
    ("AJE-002", "2026-11-30", "1520", "Accumulated Depreciation - Equipment", "Record November 2026 accumulated depreciation", 0.00, 300.00, "WP-40"),
    ("AJE-003", "2026-11-30", "6030", "Utilities Expense", "Accrue unbilled BC Hydro usage Nov 25–30 (6 days @ $20/day)", 120.00, 0.00, "GL-05"),
    ("AJE-003", "2026-11-30", "2100", "Accrued Liabilities", "Month-end utility accrual (no GST until billed)", 0.00, 120.00, "GL-05"),
    ("AJE-004", "2026-11-30", "2200", "Unearned Revenue", "Recognize Phase 1 delivery milestone (1/3 of $6,000 deposit)", 2000.00, 0.00, "GL-05"),
    ("AJE-004", "2026-11-30", "4010", "Wholesale Product Sales", "Earned revenue on Fraser Valley Logistics Phase 1 fulfillment", 0.00, 2000.00, "GL-05"),
    ("AJE-005", "2026-11-30", "4020", "Sales Discounts & Returns", "Reclassify CM-2026-101 return to contra-revenue (gross-to-net)", 725.00, 0.00, "GL-05"),
    ("AJE-005", "2026-11-30", "4010", "Wholesale Product Sales", "Restore gross wholesale product sales before returns", 0.00, 725.00, "GL-05"),
]

for idx, (aje_id, dt, acct, acct_name, desc, dr, cr, ref) in enumerate(aje_lines):
    r = 5 + idx
    ws2.row_dimensions[r].height = 21
    fill_grp = fill_zebra if ((idx // 2) % 2 == 1) else PatternFill(fill_type=None)
    vals = [aje_id, dt, acct, acct_name, desc, dr, cr, ref]
    for col, val in enumerate(vals, start=1):
        c = ws2.cell(row=r, column=col, value=val)
        c.border = border_data
        if fill_grp.fill_type:
            c.fill = fill_grp
        if col in (1, 2, 3, 8):
            c.alignment = Alignment(horizontal="center", vertical="center")
            c.font = font_input_bold if col in (1, 3) else font_text
        elif col in (6, 7):
            c.alignment = Alignment(horizontal="right", vertical="center")
            c.font = font_input
            c.number_format = FMT_CURR
        else:
            c.font = font_text

# Padding rows 15-16 kept blank inside SUMIF range $5:$16 for clean expansion
for r in (15, 16):
    ws2.row_dimensions[r].height = 14
    for col in range(1, 9):
        ws2.cell(row=r, column=col).border = border_data

# Row 17: Total AJEs
ws2.row_dimensions[17].height = 23
ws2.cell(row=17, column=5, value="TOTAL ADJUSTING JOURNAL ENTRIES (POSTED TO WP-10)").font = font_formula_bold
c_ajedr = ws2.cell(row=17, column=6, value="=SUM(F5:F16)")
c_ajedr.font = font_formula_bold
c_ajedr.number_format = FMT_CURR
c_ajecr = ws2.cell(row=17, column=7, value="=SUM(G5:G16)")
c_ajecr.font = font_formula_bold
c_ajecr.number_format = FMT_CURR
for col in range(1, 9):
    ws2.cell(row=17, column=col).fill = fill_total
    ws2.cell(row=17, column=col).border = border_total

# Row 20: Variance check referenced by WP-00
ws2.row_dimensions[20].height = 22
ws2.cell(row=20, column=5, value="AJE EQUALITY CHECK (TOTAL DEBITS - TOTAL CREDITS)").font = font_text_bold
c_ajevar = ws2.cell(row=20, column=8, value="=F17-G17")
c_ajevar.font = font_formula_bold
c_ajevar.number_format = FMT_CURR
for col in range(1, 9):
    ws2.cell(row=20, column=col).border = border_data

finalize_sheet(ws2, [12, 13, 10, 34, 52, 15, 15, 12], freeze_cell="A5")

# ===========================================================================
# TAB 4: WP-30_Cash_Rec (Bank Reconciliation — Account 1010 TD Chequing)
# ===========================================================================
ws3 = wb.create_sheet(title="WP-30_Cash_Rec")
add_banner(
    ws3,
    "BANK RECONCILIATION WORKPAPER — TD COMMERCIAL CHEQUING (WP-30)",
    "Account 1010 | Statement Period Ended November 30, 2026 | Currency: CAD",
    5,
)

style_header_row(ws3, 4, ["Ref", "Reconciliation Item / Counterparty", "Date", "Amount ($)", "Audit Tickmark"], ["center", "left", "center", "right", "center"])

cash_rows = [
    ("BANK", "Ending Balance per TD Canada Trust Bank Statement", "2026-11-30", 115447.50, "[BS] Agreed to stmt", True, False),
    ("ADD", "Deposit in Transit: EFT-OCS-1128 (Okanagan Cold Storage Corp.)", "2026-11-28", 6384.00, "[DIT] Cleared Dec 2", False, False),
    ("LESS", "Outstanding Payment: EFT-BLG-1129 (Borden Ladner Gervais LLP)", "2026-11-29", -1260.00, "[O/S] Cleared Dec 3", False, False),
    ("ADJ-B", "RECONCILED BANK BALANCE AS OF NOVEMBER 30, 2026", "2026-11-30", "=SUM(D5:D7)", "[A] Ties to GL", False, True),
    ("", "", "", "", "", False, False),
    ("GL-0", "Unadjusted General Ledger Cash Balance (Before Bank Fee)", "2026-11-30", 120616.50, "[GL] Pre-fee balance", True, False),
    ("LESS", "Bank Service Charge Recorded: FEE-TD-1130 (TD Canada Trust)", "2026-11-30", -45.00, "[FEE] Posted to 6080", False, False),
    ("ADJ-G", "ADJUSTED GENERAL LEDGER CASH BALANCE (ACCT 1010)", "2026-11-30", "=SUM(D10:D11)", "[A] Ties to WP-10", False, True),
]

for idx, (ref, desc, dt, amt, tick, is_bold_in, is_tot) in enumerate(cash_rows):
    r = 5 + idx
    ws3.row_dimensions[r].height = 22 if is_tot else 20
    if ref == "":
        continue
    c1 = ws3.cell(row=r, column=1, value=ref)
    c1.font = font_text_bold
    c1.alignment = Alignment(horizontal="center", vertical="center")
    c2 = ws3.cell(row=r, column=2, value=desc)
    c2.font = font_formula_bold if is_tot else font_text
    c3 = ws3.cell(row=r, column=3, value=dt)
    c3.font = font_text
    c3.alignment = Alignment(horizontal="center", vertical="center")
    c4 = ws3.cell(row=r, column=4, value=amt)
    c4.font = font_formula_bold if is_tot else (font_input_bold if is_bold_in else font_input)
    c4.number_format = FMT_CURR
    c5 = ws3.cell(row=r, column=5, value=tick)
    c5.font = font_tickmark
    c5.alignment = Alignment(horizontal="center", vertical="center")
    for col in range(1, 6):
        cell = ws3.cell(row=r, column=col)
        cell.border = border_total if is_tot else border_data
        if is_tot:
            cell.fill = fill_total

# Tie-out verification block (Rows 15-19)
ws3.cell(row=15, column=2, value="PROOF OF CASH & ADJUSTED TRIAL BALANCE TIE-OUT").font = font_sec_hdr
tie_cash = [
    ("Reconciled Bank Balance (Row 8)", "=D8", font_formula),
    ("Adjusted GL Cash Balance (Row 12)", "=D12", font_formula),
    ("Adjusted Trial Balance Cash — Acct 1010 (WP-10)", "='WP-10_Adj_TB'!H5", font_link),
    ("UNRECONCILED VARIANCE (BANK VS. ADJ. TB)", "=D16-D18", font_formula_bold),
]
for idx, (lbl, fml, fnt) in enumerate(tie_cash, start=16):
    ws3.row_dimensions[idx].height = 21
    ws3.cell(row=idx, column=2, value=lbl).font = font_text_bold if idx == 19 else font_text
    c_val = ws3.cell(row=idx, column=4, value=fml)
    c_val.font = fnt
    c_val.number_format = FMT_CURR
    if idx == 19:
        c_st = ws3.cell(row=idx, column=5, value='=IF(ROUND(D19,2)=0,"RECONCILED","VARIANCE")')
        c_st.font = font_pass
        c_st.fill = fill_pass
        c_st.alignment = Alignment(horizontal="center", vertical="center")
    for col in range(1, 6):
        ws3.cell(row=idx, column=col).border = border_total if idx == 19 else border_data
        if idx == 19 and col < 5:
            ws3.cell(row=idx, column=col).fill = fill_total

finalize_sheet(ws3, [12, 54, 14, 18, 22], freeze_cell="A5")

# ===========================================================================
# TAB 5: WP-40_Prepaid_PPE (Prepaid Insurance & Fixed Asset Depreciation Schedule)
# ===========================================================================
ws4 = wb.create_sheet(title="WP-40_Prepaid_PPE")
add_banner(
    ws4,
    "PREPAID EXPENSES & FIXED ASSET DEPRECIATION ROLLFORWARD (WP-40)",
    "Accounts 1400, 1510, 1520, 6040 & 6050 | Period Ended November 30, 2026",
    8,
)

# Section 1: Prepaid Insurance Rollforward
ws4.cell(row=4, column=1, value="1. PREPAID COMMERCIAL INSURANCE SCHEDULE (ACCT 1400)").font = font_sec_hdr
style_header_row(
    ws4,
    5,
    ["Policy / Ref", "Carrier & Coverage", "Policy Term", "Original Cost", "Term (Mos)", "Monthly Amort.", "Nov 2026 Expense", "Ending Prepaid"],
    ["center", "left", "center", "right", "center", "right", "right", "right"],
)
ws4.row_dimensions[6].height = 21
ws4.cell(row=6, column=1, value="EFT-2026-1102").font = font_input_bold
ws4.cell(row=6, column=1).alignment = Alignment(horizontal="center")
ws4.cell(row=6, column=2, value="Pacific Rim Commercial Insurance (Annual Warehouse Policy)").font = font_text
ws4.cell(row=6, column=3, value="2026-11-01 to 2027-10-31").font = font_text
ws4.cell(row=6, column=3).alignment = Alignment(horizontal="center")
ws4.cell(row=6, column=4, value=4800.00).font = font_input
ws4.cell(row=6, column=4).number_format = FMT_CURR
ws4.cell(row=6, column=5, value=12).font = font_input
ws4.cell(row=6, column=5).number_format = FMT_INT
ws4.cell(row=6, column=5).alignment = Alignment(horizontal="center")
ws4.cell(row=6, column=6, value="=D6/E6").font = font_formula
ws4.cell(row=6, column=6).number_format = FMT_CURR
ws4.cell(row=6, column=7, value="=F6*1").font = font_formula_bold
ws4.cell(row=6, column=7).number_format = FMT_CURR
ws4.cell(row=6, column=8, value="=D6-G6").font = font_formula_bold
ws4.cell(row=6, column=8).number_format = FMT_CURR
for col in range(1, 9):
    ws4.cell(row=6, column=col).border = border_total

# Section 2: Property, Plant & Equipment & Straight-Line Depreciation
ws4.cell(row=9, column=1, value="2. FIXED ASSET & STRAIGHT-LINE DEPRECIATION SCHEDULE (ACCTS 1510 & 1520)").font = font_sec_hdr
style_header_row(
    ws4,
    10,
    ["Asset ID / Ref", "Asset Description", "In-Service Date", "Historical Cost", "Life (Mos)", "Monthly Depr.", "Accum. Depr.", "Net Book Value"],
    ["center", "left", "center", "right", "center", "right", "right", "right"],
)
ws4.row_dimensions[11].height = 21
ws4.cell(row=11, column=1, value="FA-01 / EFT-1103").font = font_input_bold
ws4.cell(row=11, column=1).alignment = Alignment(horizontal="center")
ws4.cell(row=11, column=2, value="Electric Walkie Reach Stacker (Apex Material Handling Corp.)").font = font_text
ws4.cell(row=11, column=3, value="2026-11-01").font = font_text
ws4.cell(row=11, column=3).alignment = Alignment(horizontal="center")
ws4.cell(row=11, column=4, value=18000.00).font = font_input
ws4.cell(row=11, column=4).number_format = FMT_CURR
ws4.cell(row=11, column=5, value=60).font = font_input
ws4.cell(row=11, column=5).number_format = FMT_INT
ws4.cell(row=11, column=5).alignment = Alignment(horizontal="center")
ws4.cell(row=11, column=6, value="=D11/E11").font = font_formula
ws4.cell(row=11, column=6).number_format = FMT_CURR
ws4.cell(row=11, column=7, value="=F11*1").font = font_formula_bold
ws4.cell(row=11, column=7).number_format = FMT_CURR
ws4.cell(row=11, column=8, value="=D11-G11").font = font_formula_bold
ws4.cell(row=11, column=8).number_format = FMT_CURR
for col in range(1, 9):
    ws4.cell(row=11, column=col).border = border_total

# Section 3: Cross-Sheet Tie-Out to Adjusted Trial Balance
ws4.cell(row=13, column=1, value="3. ADJUSTED TRIAL BALANCE TIE-OUT VERIFICATION").font = font_sec_hdr
tie_ppe = [
    ("Ending Prepaid Insurance (Acct 1400)", "=H6", "='WP-10_Adj_TB'!H8"),
    ("Net Book Value — Warehouse Equipment (Accts 1510 - 1520)", "=H11", "='WP-10_Adj_TB'!H9-'WP-10_Adj_TB'!I10"),
]
for idx, (lbl, sch_fml, tb_fml) in enumerate(tie_ppe, start=14):
    ws4.row_dimensions[idx].height = 20
    ws4.cell(row=idx, column=2, value=lbl).font = font_text
    c_s = ws4.cell(row=idx, column=5, value=sch_fml)
    c_s.font = font_formula
    c_s.number_format = FMT_CURR
    c_t = ws4.cell(row=idx, column=6, value=tb_fml)
    c_t.font = font_link
    c_t.number_format = FMT_CURR
    c_v = ws4.cell(row=idx, column=7, value=f"=E{idx}-F{idx}")
    c_v.font = font_formula_bold
    c_v.number_format = FMT_CURR
    for col in range(2, 8):
        ws4.cell(row=idx, column=col).border = border_data

# Row 16: Total Variance referenced by WP-00
ws4.row_dimensions[16].height = 22
ws4.cell(row=16, column=2, value="TOTAL PREPAID & PP&E VARIANCE (WP-40 VS. WP-10)").font = font_text_bold
c_vtot = ws4.cell(row=16, column=7, value="=SUM(G14:G15)")
c_vtot.font = font_formula_bold
c_vtot.number_format = FMT_CURR
c_st4 = ws4.cell(row=16, column=8, value='=IF(ROUND(G16,2)=0,"TIE-OUT OK","VARIANCE")')
c_st4.font = font_pass
c_st4.fill = fill_pass
c_st4.alignment = Alignment(horizontal="center", vertical="center")
for col in range(2, 9):
    ws4.cell(row=16, column=col).border = border_total
    if col < 8:
        ws4.cell(row=16, column=col).fill = fill_total

finalize_sheet(ws4, [18, 44, 22, 16, 14, 15, 16, 16], freeze_cell="A6")

# ===========================================================================
# TAB 6: WP-50_WC_Subledgers (A/R Aging, Perpetual Inventory Valuation, A/P Aging)
# ===========================================================================
ws5 = wb.create_sheet(title="WP-50_WC_Subledgers")
add_banner(
    ws5,
    "WORKING CAPITAL SUBLEDGER TIE-OUT WORKPAPER (WP-50)",
    "Accounts Receivable (1200), Perpetual Inventory (1300) & Accounts Payable (2000) | As of 2026-11-30",
    6,
)

# 1. Accounts Receivable Subledger (Rows 4-9)
ws5.cell(row=4, column=1, value="1. ACCOUNTS RECEIVABLE AGING SUMMARY (ACCT 1200)").font = font_sec_hdr
style_header_row(ws5, 5, ["Customer Name", "Open Docs", "Terms", "Current (0–30)", "Past Due (>30)", "Total Open A/R"], ["left", "left", "center", "right", "right", "right"])
ar_rows = [
    ("Fraser Valley Logistics Ltd.", "INV-2026-1001", "Net 30", 10526.25, 0.00),
    ("North Shore Construction Group Inc.", "INV-2026-1002 net CM-101", "Net 30", 4389.00, 0.00),
    ("Island Marine Supply Co.", "INV-2026-1004", "Net 30", 4992.75, 0.00),
]
for idx, (cust, docs, trm, cur, past) in enumerate(ar_rows, start=6):
    ws5.row_dimensions[idx].height = 20
    ws5.cell(row=idx, column=1, value=cust).font = font_text
    ws5.cell(row=idx, column=2, value=docs).font = font_text
    ws5.cell(row=idx, column=3, value=trm).font = font_text
    ws5.cell(row=idx, column=3).alignment = Alignment(horizontal="center")
    ws5.cell(row=idx, column=4, value=cur).font = font_input
    ws5.cell(row=idx, column=4).number_format = FMT_CURR
    ws5.cell(row=idx, column=5, value=past).font = font_input
    ws5.cell(row=idx, column=5).number_format = FMT_CURR
    ws5.cell(row=idx, column=6, value=f"=D{idx}+E{idx}").font = font_formula
    ws5.cell(row=idx, column=6).number_format = FMT_CURR
    for c in range(1, 7):
        ws5.cell(row=idx, column=c).border = border_data

ws5.row_dimensions[9].height = 21
ws5.cell(row=9, column=1, value="TOTAL ACCOUNTS RECEIVABLE SUBLEDGER").font = font_formula_bold
for c in (4, 5, 6):
    ltr = get_column_letter(c)
    cell = ws5.cell(row=9, column=c, value=f"=SUM({ltr}6:{ltr}8)")
    cell.font = font_formula_bold
    cell.number_format = FMT_CURR
for c in range(1, 7):
    ws5.cell(row=9, column=c).fill = fill_total
    ws5.cell(row=9, column=c).border = border_total

# 2. Perpetual Inventory Valuation Subledger (Rows 11-17)
ws5.cell(row=11, column=1, value="2. PERPETUAL INVENTORY VALUATION SUMMARY (ACCT 1300)").font = font_sec_hdr
style_header_row(ws5, 12, ["SKU", "Item Description", "Qty on Hand", "Unit Cost (FIFO)", "Retail Price", "Asset Value ($)"], ["center", "left", "right", "right", "right", "right"])
inv_rows = [
    ("IND-101", "Heavy-Duty Pallet Jack (5,500 lb)", 3, 420.00, 680.00),
    ("IND-102", "Industrial LED High-Bay Light (200W)", 25, 85.00, 145.00),
    ("IND-103", "Steel Shelving Rack Unit (72x48x24)", 13, 130.00, 215.00),
    ("IND-104", "Nitrile Coated Work Gloves (Box of 12)", 15, 18.00, 32.00),
]
for idx, (sku, desc, qty, cost, price) in enumerate(inv_rows, start=13):
    ws5.row_dimensions[idx].height = 20
    ws5.cell(row=idx, column=1, value=sku).font = font_input_bold
    ws5.cell(row=idx, column=1).alignment = Alignment(horizontal="center")
    ws5.cell(row=idx, column=2, value=desc).font = font_text
    ws5.cell(row=idx, column=3, value=qty).font = font_input
    ws5.cell(row=idx, column=3).number_format = FMT_INT
    ws5.cell(row=idx, column=4, value=cost).font = font_input
    ws5.cell(row=idx, column=4).number_format = FMT_CURR
    ws5.cell(row=idx, column=5, value=price).font = font_input
    ws5.cell(row=idx, column=5).number_format = FMT_CURR
    ws5.cell(row=idx, column=6, value=f"=C{idx}*D{idx}").font = font_formula
    ws5.cell(row=idx, column=6).number_format = FMT_CURR
    for c in range(1, 7):
        ws5.cell(row=idx, column=c).border = border_data

ws5.row_dimensions[17].height = 21
ws5.cell(row=17, column=2, value="TOTAL PERPETUAL INVENTORY VALUATION").font = font_formula_bold
ws5.cell(row=17, column=3, value="=SUM(C13:C16)").font = font_formula_bold
ws5.cell(row=17, column=3).number_format = FMT_INT
ws5.cell(row=17, column=6, value="=SUM(F13:F16)").font = font_formula_bold
ws5.cell(row=17, column=6).number_format = FMT_CURR
for c in range(1, 7):
    ws5.cell(row=17, column=c).fill = fill_total
    ws5.cell(row=17, column=c).border = border_total

# 3. Accounts Payable Subledger & Cross-Sheet Tie-Out Matrix (Rows 19-24)
ws5.cell(row=19, column=1, value="3. SUBLEDGER-TO-GENERAL LEDGER CONTROL RECONCILIATION").font = font_sec_hdr
style_header_row(ws5, 20, ["Control Account", "Supporting Subledger Detail", "Subledger Total", "Adj. TB Balance", "Variance ($)", "Audit Status"], ["left", "left", "right", "right", "right", "center"])

wc_recon = [
    ("1200 Accounts Receivable", "A/R Aging Summary (3 open B2B customers)", "=F9", "='WP-10_Adj_TB'!H6"),
    ("1300 Inventory Asset", "Perpetual Inventory Valuation (56 units across 4 SKUs)", "=F17", "='WP-10_Adj_TB'!H7"),
    ("2000 Accounts Payable", "A/P Aging: Apex ($8,485.00) + LumenTech ($7,245.00)", 15730.00, "='WP-10_Adj_TB'!I11"),
]
for idx, (acct_lbl, det, sub_val, gl_fml) in enumerate(wc_recon, start=21):
    ws5.row_dimensions[idx].height = 20
    ws5.cell(row=idx, column=1, value=acct_lbl).font = font_text_bold
    ws5.cell(row=idx, column=2, value=det).font = font_text
    c_sub = ws5.cell(row=idx, column=3, value=sub_val)
    c_sub.font = font_input if isinstance(sub_val, float) else font_formula
    c_sub.number_format = FMT_CURR
    c_gl = ws5.cell(row=idx, column=4, value=gl_fml)
    c_gl.font = font_link
    c_gl.number_format = FMT_CURR
    c_v = ws5.cell(row=idx, column=5, value=f"=C{idx}-D{idx}")
    c_v.font = font_formula_bold
    c_v.number_format = FMT_CURR
    c_ok = ws5.cell(row=idx, column=6, value=f'=IF(ROUND(E{idx},2)=0,"TIE-OUT OK","VARIANCE")')
    c_ok.font = font_pass
    c_ok.fill = fill_pass
    c_ok.alignment = Alignment(horizontal="center", vertical="center")
    for c in range(1, 7):
        ws5.cell(row=idx, column=c).border = border_data

# Row 24: Combined Subledger Variance referenced by WP-00
ws5.row_dimensions[24].height = 22
ws5.cell(row=24, column=1, value="TOTAL WORKING CAPITAL SUBLEDGER VARIANCE").font = font_text_bold
c_wcv = ws5.cell(row=24, column=6, value="=SUM(E21:E23)")
c_wcv.font = font_formula_bold
c_wcv.number_format = FMT_CURR
for c in range(1, 7):
    ws5.cell(row=24, column=c).fill = fill_total
    ws5.cell(row=24, column=c).border = border_total

finalize_sheet(ws5, [34, 44, 15, 16, 16, 18], freeze_cell="A6")

output_file = "01_Month_End_Close_Binder_2026-11.xlsx"
wb.save(output_file)
print(f"SUCCESS: Generated {output_file} with tabs: {wb.sheetnames}")
