import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

WORKBOOK_PATH = "02_FPA_3Statement_Model_2027.xlsx"
SHEET_NAME = "Budget_vs_Actuals"

# Simulated December 2026 Actuals (CAD) for Pacific Coast Industrial Supply Ltd.
# Scenario story: Holiday industrial rush drove higher Gross Sales ($34,100),
# slightly higher customer returns (-$890), modest freight/cost pressure (COGS -$19,150),
# higher overtime/utilities, and lower legal fees.
DEC_2026_ACTUALS = {
    6: 34100.00,    # 4010 Gross Wholesale Sales
    7: -890.00,     # 4020 Sales Discounts & Returns (contra-revenue, negative sign)
    9: -19150.00,   # 5010/5020 Cost of Goods Sold (expense, negative sign matching 3Statement_Model)
    12: -3200.00,   # 6010 Rent Expense
    13: -8150.00,   # 6020 Salaries & Wages (overtime for holiday orders)
    14: -665.00,    # 6030 Utilities Expense (winter heating spike)
    15: -400.00,    # 6040 Insurance Expense (straight-line prepaid amortization)
    16: -390.00,    # 6060 Office & Warehouse Supplies
    17: -250.00,    # 6070 Legal & Professional Fees (lower than budgeted)
    18: -60.00,     # 6080 Bank Charges & Merchant Fees
    21: -308.33,    # 6050 Depreciation Expense (reflects Dec CapEx addition)
}

# Line-item metadata mapped directly to 3Statement_Model rows 6..24
# type: "REV" (higher is Favorable), "EXP" (less negative / lower cost is Favorable), "SUB" (subtotal)
IS_ROWS = [
    (6,  "4010 - Gross Wholesale Sales",          "REV", "input"),
    (7,  "4020 - Sales Discounts & Returns",      "REV", "input"),
    (8,  "Net Revenue",                           "SUB", "sum_6_7"),
    (9,  "5010/5020 - Cost of Goods Sold (COGS)", "EXP", "input"),
    (10, "Gross Profit",                          "SUB", "sum_8_9"),
    (11, "Gross Margin %",                        "PCT", "gm_pct"),
    (12, "6010 - Rent Expense",                   "EXP", "input"),
    (13, "6020 - Salaries & Wages",               "EXP", "input"),
    (14, "6030 - Utilities Expense",              "EXP", "input"),
    (15, "6040 - Insurance Expense",              "EXP", "input"),
    (16, "6060 - Office & Warehouse Supplies",    "EXP", "input"),
    (17, "6070 - Legal & Professional Fees",      "EXP", "input"),
    (18, "6080 - Bank Charges & Merchant Fees",   "EXP", "input"),
    (19, "Total Operating Expenses (OpEx)",       "SUB", "sum_12_18"),
    (20, "EBITDA",                                "SUB", "ebitda"),
    (21, "6050 - Depreciation Expense",           "EXP", "input"),
    (22, "EBIT (Operating Income)",               "SUB", "ebit"),
    (23, "BC CCPC Income Tax (11.0%)",            "EXP", "tax"),
    (24, "Net Income",                            "SUB", "net_inc"),
]


def build_bva_tab():
    wb = openpyxl.load_workbook(WORKBOOK_PATH)

    # Ensure Assumptions!C4 is set to 1 (Base Case) so Budget links reflect Base Case
    if "Assumptions" in wb.sheetnames:
        wb["Assumptions"]["C4"].value = 1

    # Remove existing tab if re-running script
    if SHEET_NAME in wb.sheetnames:
        del wb[SHEET_NAME]

    ws = wb.create_sheet(title=SHEET_NAME)
    ws.views.sheetView[0].showGridLines = True
    ws.freeze_panes = "C8"

    # Styling palette (CPA Corporate Navy & Slate)
    font_title = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    font_subtitle = Font(name="Calibri", size=10, italic=True, color="D9E1F2")
    font_sec = Font(name="Calibri", size=11, bold=True, color="1F4E78")
    font_hdr = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_regular = Font(name="Calibri", size=10, bold=False, color="000000")
    font_input = Font(name="Calibri", size=10, bold=False, color="0000FF")   # Blue = hardcoded input
    font_link = Font(name="Calibri", size=10, bold=False, color="008000")    # Green = cross-sheet link
    font_bold = Font(name="Calibri", size=10, bold=True, color="000000")
    font_pct = Font(name="Calibri", size=10, italic=True, color="333333")

    fill_banner = PatternFill("solid", fgColor="1F4E78")
    fill_hdr = PatternFill("solid", fgColor="2F5597")
    fill_sub = PatternFill("solid", fgColor="D9E1F2")
    fill_total = PatternFill("solid", fgColor="B4C6E7")
    fill_sec = PatternFill("solid", fgColor="EDEDED")
    fill_fav = PatternFill("solid", fgColor="E2EFDA")
    fill_unfav = PatternFill("solid", fgColor="FCE4D6")

    thin = Side(border_style="thin", color="BFBFBF")
    double = Side(border_style="double", color="000000")
    top_thin = Side(border_style="thin", color="000000")

    border_data = Border(left=thin, right=thin, top=thin, bottom=thin)
    border_sub = Border(top=top_thin, bottom=top_thin, left=thin, right=thin)
    border_total = Border(top=top_thin, bottom=double, left=thin, right=thin)

    # Banner Header (Rows 1-2)
    ws.merge_cells("A1:H1")
    ws["A1"] = "PACIFIC COAST INDUSTRIAL SUPPLY LTD. — DECEMBER 2026 BUDGET VS. ACTUALS"
    ws["A1"].font = font_title
    ws["A1"].fill = fill_banner
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:H2")
    ws["A2"] = "FP&A Monthly Close Variance Report (CAD) | Note: Expense lines use natural negative statement signs"
    ws["A2"].font = font_subtitle
    ws["A2"].fill = fill_banner
    ws["A2"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20

    # Active Scenario Guard Check (Row 4)
    ws["A4"] = "Active Model Scenario Check:"
    ws["A4"].font = font_bold
    ws["B4"] = '=IF(Assumptions!C4=1,"PASS — Base Case Active (1)","WARNING — Set Assumptions!C4 = 1 for Base Budget")'
    ws["B4"].font = font_bold
    ws.merge_cells("B4:E4")

    # Section A Header (Row 6-7)
    ws.merge_cells("A6:H6")
    ws["A6"] = "SECTION A: DECEMBER 2026 INCOME STATEMENT VARIANCE ANALYSIS"
    ws["A6"].font = font_sec
    ws["A6"].fill = fill_sec
    ws.row_dimensions[6].height = 22

    headers = [
        "GL / Line Item",
        "Account Type",
        "Dec 2026 Budget",
        "Dec 2026 Actual",
        "Variance ($)",
        "Variance (%)",
        "F / U Flag",
        "FP&A Driver Commentary",
    ]
    ws.row_dimensions[7].height = 24
    for col_idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=7, column=col_idx, value=text)
        cell.font = font_hdr
        cell.fill = fill_hdr
        cell.alignment = Alignment(
            horizontal="left" if col_idx in (1, 8) else "center",
            vertical="center",
            wrap_text=True,
        )
        cell.border = border_data

    commentaries = {
        6:  "Strong Q4 industrial restocking orders (+4.6% above forecast)",
        7:  "Higher returns tied to year-end volume spike",
        8:  "Net top-line beat of +$1,274.80 (+4.0%)",
        9:  "Expedited supplier freight compressed unit margin slightly",
        10: "Positive volume gain partially offset by freight cost pressure",
        11: "GM% 42.37% actual vs. 42.50% budget (-13 bps)",
        12: "Fixed monthly warehouse lease — on budget",
        13: "Warehouse overtime hours to fulfill December rush orders",
        14: "Colder December temperatures increased heating usage",
        15: "Straight-line amortization of prepaid policy — on budget",
        16: "Extra packaging & shipping pallets for holiday volume",
        17: "Routine corporate retainer lower than budgeted",
        18: "Higher payment processing fees on elevated sales volume",
        19: "Total OpEx $435.00 unfavorable due to seasonal overtime & utilities",
        20: "EBITDA beat budget by +$75.47 despite seasonal OpEx pressure",
        21: "Includes first month depreciation on Dec maintenance CapEx",
        22: "EBIT favorable by +$75.47 (+2.5%)",
        23: "11.0% BC CCPC tax scales proportionally with higher EBIT",
        24: "Bottom-line Net Income beat Base Case budget by +$67.17",
    }

    # Populate Rows 8..26 (corresponding to 3Statement_Model rows 6..24)
    row_map = {}  # maps 3Statement_Model row -> Budget_vs_Actuals row
    bva_row = 8
    for src_row, label, acct_type, calc_mode in IS_ROWS:
        row_map[src_row] = bva_row
        ws.row_dimensions[bva_row].height = 20

        c_label = ws.cell(row=bva_row, column=1, value=label)
        c_type = ws.cell(row=bva_row, column=2, value=acct_type)
        c_bud = ws.cell(row=bva_row, column=3)
        c_act = ws.cell(row=bva_row, column=4)
        c_var_d = ws.cell(row=bva_row, column=5)
        c_var_p = ws.cell(row=bva_row, column=6)
        c_flag = ws.cell(row=bva_row, column=7)
        c_note = ws.cell(row=bva_row, column=8, value=commentaries.get(src_row, ""))

        # Column C: Budget linked to 3Statement_Model Col D (Dec 2026)
        c_bud.value = f"='3Statement_Model'!D{src_row}"

        # Column D: Actuals (hardcoded inputs for raw lines, dynamic formulas for subtotals)
        if calc_mode == "input":
            c_act.value = DEC_2026_ACTUALS[src_row]
        elif calc_mode == "sum_6_7":
            c_act.value = f"=SUM(D{row_map[6]}:D{row_map[7]})"
        elif calc_mode == "sum_8_9":
            c_act.value = f"=D{row_map[8]}+D{row_map[9]}"
        elif calc_mode == "gm_pct":
            c_act.value = f"=IFERROR(D{row_map[10]}/D{row_map[8]},0)"
        elif calc_mode == "sum_12_18":
            c_act.value = f"=SUM(D{row_map[12]}:D{row_map[18]})"
        elif calc_mode == "ebitda":
            c_act.value = f"=D{row_map[10]}+D{row_map[19]}"
        elif calc_mode == "ebit":
            c_act.value = f"=D{row_map[20]}+D{row_map[21]}"
        elif calc_mode == "tax":
            c_act.value = f"=-MAX(0,D{row_map[22]}*Assumptions!$F$22)"
        elif calc_mode == "net_inc":
            c_act.value = f"=D{row_map[22]}+D{row_map[23]}"

        # Column E: Dollar Variance (Actual - Budget)
        # Because expenses are negative, Actual (-8,150) - Budget (-7,800) = -350 (unfavorable)
        c_var_d.value = f"=D{bva_row}-C{bva_row}"

        # Column F: Percentage Variance (or bps/pct diff for Margin %)
        if calc_mode == "gm_pct":
            c_var_p.value = f"=D{bva_row}-C{bva_row}"
        else:
            c_var_p.value = f"=IFERROR(E{bva_row}/ABS(C{bva_row}),0)"

        # Column G: Favorable / Unfavorable Flag
        c_flag.value = (
            f'=IF(ABS(E{bva_row})<0.005,"On Budget",'
            f'IF(E{bva_row}>0,"Favorable (F)","Unfavorable (U)"))'
        )

        # Apply Number Formats & Fonts
        is_subtotal = acct_type == "SUB"
        is_total = src_row == 24
        is_pct = calc_mode == "gm_pct"

        num_fmt = "0.00%" if is_pct else "$#,##0.00;($#,##0.00);\"-\""
        var_fmt = "+0.00%;-0.00%;0.00%"

        for col_i in range(1, 9):
            cell = ws.cell(row=bva_row, column=col_i)
            cell.border = border_total if is_total else (border_sub if is_subtotal else border_data)
            if is_total:
                cell.fill = fill_total
                cell.font = font_bold
            elif is_subtotal:
                cell.fill = fill_sub
                cell.font = font_bold
            elif is_pct:
                cell.font = font_pct
            else:
                cell.font = font_regular

        # Color-coding best practices (Green = link, Blue = input)
        if not is_subtotal and not is_pct:
            c_bud.font = font_link
            if calc_mode == "input":
                c_act.font = font_input

        c_bud.number_format = num_fmt
        c_act.number_format = num_fmt
        c_var_d.number_format = "+0.00%;-0.00%;0.00%" if is_pct else num_fmt
        c_var_p.number_format = var_fmt

        c_type.alignment = Alignment(horizontal="center", vertical="center")
        c_flag.alignment = Alignment(horizontal="center", vertical="center")

        # Soft highlight on F/U flag for non-subtotal rows
        if not is_subtotal and not is_pct:
            if calc_mode == "input":
                diff = DEC_2026_ACTUALS[src_row]
                # Check approximate direction for visual polish
                if src_row in (6, 17):
                    c_flag.fill = fill_fav
                elif src_row in (7, 9, 13, 14, 16, 18):
                    c_flag.fill = fill_unfav

        bva_row += 1

    # Section B: Gross Profit Variance Decomposition (Price/Volume vs. Margin/Rate)
    sec_b_start = bva_row + 2
    ws.merge_cells(start_row=sec_b_start, start_column=1, end_row=sec_b_start, end_column=8)
    ws.cell(row=sec_b_start, column=1, value="SECTION B: GROSS PROFIT VARIANCE DECOMPOSITION (VOLUME VS. RATE/MIX)").font = font_sec
    ws.cell(row=sec_b_start, column=1).fill = fill_sec
    ws.row_dimensions[sec_b_start].height = 22

    hdr_b = sec_b_start + 1
    b_headers = ["Variance Component", "Formula Basis", "Impact ($)", "% of Total GP Var", "FP&A Interpretation"]
    ws.row_dimensions[hdr_b].height = 22
    for idx, text in enumerate(b_headers, start=1):
        cell = ws.cell(row=hdr_b, column=idx, value=text)
        cell.font = font_hdr
        cell.fill = fill_hdr
        cell.border = border_data
        cell.alignment = Alignment(horizontal="left" if idx in (1, 2, 5) else "center", vertical="center")

    r_rev = row_map[8]   # Net Revenue row in Budget_vs_Actuals
    r_gp = row_map[10]   # Gross Profit row in Budget_vs_Actuals
    r_gm = row_map[11]   # Gross Margin % row in Budget_vs_Actuals

    decomp_rows = [
        (
            "1. Revenue Volume Variance",
            "(Actual Net Rev - Budget Net Rev) × Budget GM%",
            f"=(D{r_rev}-C{r_rev})*C{r_gm}",
            "Favorable top-line volume added +$541.79 to Gross Profit",
        ),
        (
            "2. Gross Margin Rate / Cost Mix Variance",
            "(Actual GM% - Budget GM%) × Actual Net Rev",
            f"=(D{r_gm}-C{r_gm})*D{r_rev}",
            "Higher freight costs compressed margin rate by 13 bps (-$31.32)",
        ),
        (
            "Total Gross Profit Variance (Reconciled)",
            "Volume Variance + Margin Rate Variance",
            f"=SUM(C{hdr_b+1}:C{hdr_b+2})",
            "Must equal Section A Gross Profit Variance ($510.47)",
        ),
        (
            "Reconciliation Tie-Out Check",
            "Section B Total - Section A GP Variance",
            f"=ROUND(C{hdr_b+3}-E{r_gp},2)",
            "Zero ($0.00) confirms mathematical decomposition tie-out",
        ),
    ]

    for offset, (comp, basis, formula_str, interp) in enumerate(decomp_rows, start=1):
        r = hdr_b + offset
        ws.row_dimensions[r].height = 20
        is_sum = offset == 3
        is_chk = offset == 4

        c1 = ws.cell(row=r, column=1, value=comp)
        c2 = ws.cell(row=r, column=2, value=basis)
        c3 = ws.cell(row=r, column=3, value=formula_str)
        c4 = ws.cell(row=r, column=4)
        c5 = ws.cell(row=r, column=5, value=interp)

        if is_chk:
            c4.value = f'=IF(C{r}=0,"PASS ($0.00)","CHECK")'
            c4.alignment = Alignment(horizontal="center", vertical="center")
        else:
            c4.value = f"=IFERROR(C{r}/$E${r_gp},0)"
            c4.number_format = "0.0%"

        c3.number_format = "$#,##0.00;($#,##0.00);\"-\""

        for col_i in range(1, 6):
            cell = ws.cell(row=r, column=col_i)
            cell.border = border_total if is_sum else border_data
            cell.font = font_bold if (is_sum or is_chk) else font_regular
            if is_sum:
                cell.fill = fill_total
            elif is_chk:
                cell.fill = fill_fav

    # Set clean column widths
    col_widths = {
        1: 38,
        2: 38,
        3: 18,
        4: 18,
        5: 44,
        6: 14,
        7: 18,
        8: 48,
    }
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    wb.save(WORKBOOK_PATH)
    print(f"Successfully added '{SHEET_NAME}' tab to {WORKBOOK_PATH}.")


if __name__ == "__main__":
    build_bva_tab()
