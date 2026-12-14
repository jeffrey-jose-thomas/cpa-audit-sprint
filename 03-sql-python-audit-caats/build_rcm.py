import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

OUTPUT_XLSX = "03_P2P_Risk_Control_Matrix.xlsx"


def main():
    wb = Workbook()
    ws = wb.active
    ws.title = "RCM_P2P_and_GL"

    # Palette & Borders
    navy_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    slate_fill = PatternFill(start_color="2C5282", end_color="2C5282", fill_type="solid")
    zebra_fill = PatternFill(start_color="F7FAFC", end_color="F7FAFC", fill_type="solid")
    kpi_fill = PatternFill(start_color="EDF2F7", end_color="EDF2F7", fill_type="solid")
    fail_fill = PatternFill(start_color="FED7D7", end_color="FED7D7", fill_type="solid")
    thin_side = Side(style="thin", color="CBD5E0")
    dark_top = Side(style="thin", color="1B365D")
    double_bottom = Side(style="double", color="1B365D")
    grid_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    # Title Banner
    ws["A1"] = "PACIFIC COAST INDUSTRIAL SUPPLY LTD. — PROCURE-TO-PAY (P2P) & GL RISK & CONTROL MATRIX (RCM)"
    ws["A1"].font = Font(name="Calibri", size=14, bold=True, color="1B365D")
    ws["A2"] = "Framework: COSO Internal Control (2013) / ICFR (SOX 404 & NI 52-109) | Period Covered: FY2026 | Prepared By: Internal Audit"
    ws["A2"].font = Font(name="Calibri", size=10, italic=True, color="4A5568")

    # Executive Control Roll-Up Strip (Rows 4-5) with Live Excel Formulas
    kpi_labels = [
        ("A4", "Total Key Controls Mapped", "A5", "=COUNTA(A8:A15)", "#,##0"),
        ("B4", "Automated CAAT Controls", "B5", '=COUNTIF(F8:F15,"Automated")', "#,##0"),
        ("C4", "Preventive Controls", "C5", '=COUNTIF(E8:E15,"Preventive")', "#,##0"),
        ("D4", "Detective Controls", "D5", '=COUNTIF(E8:E15,"Detective")', "#,##0"),
        ("E4", "Controls w/ Exceptions", "E5", '=COUNTIF(K8:K15,"Deficiency*")', "#,##0"),
        ("F4", "Total Exceptions Flagged", "F5", "=SUM(L8:L15)", "#,##0"),
        ("G4", "Total Dollar Exposure (CAD)", "G5", "=SUM(M8:M15)", "$#,##0.00"),
    ]
    for lbl_cell, lbl_text, val_cell, formula_str, num_fmt in kpi_labels:
        c_lbl = ws[lbl_cell]
        c_lbl.value = lbl_text
        c_lbl.font = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
        c_lbl.fill = slate_fill
        c_lbl.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c_lbl.border = grid_border

        c_val = ws[val_cell]
        c_val.value = formula_str
        c_val.font = Font(name="Calibri", size=11, bold=True, color="1B365D")
        c_val.fill = kpi_fill
        c_val.alignment = Alignment(horizontal="center", vertical="center")
        c_val.number_format = num_fmt
        c_val.border = grid_border

    ws.row_dimensions[4].height = 24
    ws.row_dimensions[5].height = 22

    # Main RCM Table Headers (Row 7)
    headers = [
        "Control ID",
        "Process / Sub-Process",
        "Risk ID & Financial Statement Risk Description",
        "FS Assertions & COSO Component",
        "Control Type",
        "Control Nature",
        "Frequency",
        "Control Activity Description & Control Owner",
        "Automated CAAT / Test Script",
        "Workpaper Ref",
        "FY2026 Operating Effectiveness",
        "Exceptions Found",
        "Exposure (CAD)",
        "Management Remediation Action Plan",
    ]
    header_row = 7
    ws.row_dimensions[header_row].height = 30
    for col_idx, text in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=text)
        cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        cell.fill = navy_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = grid_border

    # 8 Core P2P & General Ledger Controls Mapped to Project 3 CAATs
    rcm_rows = [
        (
            "CTL-GL-01",
            "Record-to-Report (R2R)\nGeneral Ledger Posting",
            "RSK-01: One-sided or out-of-balance manual journal entries distort Trial Balance integrity and misstate financial statements.",
            "Accuracy, Completeness\n(Control Activities)",
            "Preventive",
            "Automated",
            "Per Transaction",
            "ERP enforces strict double-entry validation (Sum Debits = Sum Credits) prior to posting any journal entry. Owner: Controller.",
            "sql/01_unbalanced_jes.sql",
            "WP-01_Unbalanced_JEs",
            "Deficiency Identified",
            3,
            1030.00,
            "Disable legacy CSV import override for Controller role; enforce hard ERP block on Dr != Cr uploads.",
        ),
        (
            "CTL-O2C-01",
            "Order-to-Cash (O2C)\nSales Invoicing",
            "RSK-02: Unrecorded or suppressed sales invoices result in incomplete revenue recognition and AR cutoff errors.",
            "Completeness, Cutoff\n(Control Activities)",
            "Detective",
            "Automated",
            "Monthly",
            "Automated sequential numbering (INV-2026-XXXX) reconciled monthly via SQL LEAD() gap analysis against shipping logs. Owner: AR Lead.",
            "sql/02_invoice_sequence_gaps.sql",
            "WP-02_Seq_Gaps",
            "Deficiency Identified",
            4,
            0.00,
            "Investigate 4 missing sequences (1412, 2789, 3905, 5120); require system-enforced void reason codes.",
        ),
        (
            "CTL-P2P-01",
            "Procure-to-Pay (P2P)\nCash Disbursements",
            "RSK-03: Duplicate vendor invoice submissions or re-keyed invoice references cause duplicate EFT cash outflows.",
            "Existence / Occurrence\n(Control Activities)",
            "Preventive",
            "Automated",
            "Per Payment Run",
            "AP subledger blocks duplicate (vendor_id + reference_no) combinations prior to EFT batch release. Owner: AP Supervisor.",
            "sql/03_duplicate_vendor_payments.sql",
            "WP-03_Dup_Payments",
            "Deficiency Identified",
            2,
            4520.85,
            "Recover $4,520.85 credit memos from V-102 & V-105; enable case-insensitive duplicate invoice check.",
        ),
        (
            "CTL-GL-02",
            "Record-to-Report (R2R)\nManagement Override",
            "RSK-04: Privileged finance users post unauthorized adjustments on weekends or late at night to manipulate period-end results.",
            "Occurrence, Accuracy\n(Control Environment)",
            "Detective",
            "Automated",
            "Weekly",
            "Automated audit log review flags all manual JEs posted on Sat/Sun or outside 07:00-19:00 for CFO secondary sign-off. Owner: CFO.",
            "sql/04_weekend_offhours_postings.sql",
            "WP-04_Weekend_Postings",
            "Deficiency Identified",
            3,
            8660.50,
            "Require mandatory CFO dual-approval workflow for all off-hours postings by kpatel_controller.",
        ),
        (
            "CTL-P2P-02",
            "Procure-to-Pay (P2P)\nApproval Thresholds",
            "RSK-05: AP staff split single vendor purchases into multiple bills below $5,000 to bypass dual-signature authorization.",
            "Occurrence, Rights\n(Control Activities)",
            "Detective",
            "Automated",
            "Daily",
            "Daily SQL aggregation flags same-vendor invoices within 10% below $5,000 ($4,500-$4,999.99) whose combined daily spend >= $5,000. Owner: Controller.",
            "sql/05_round_dollar_split_thresholds.sql",
            "WP-05_Split_Round_JEs",
            "Deficiency Identified",
            1,
            9850.00,
            "Implement cumulative 24-hour vendor spend threshold ($5,000) in AP approval routing rules.",
        ),
        (
            "CTL-GL-03",
            "Record-to-Report (R2R)\nAccruals & Estimates",
            "RSK-06: Unsupported round-thousand manual accruals ($5,000+) indicate unsubstantiated estimates or earnings management.",
            "Valuation & Allocation\n(Risk Assessment)",
            "Detective",
            "Automated",
            "Quarterly",
            "Quarter-end SQL screen isolates round-thousand manual JEs >= $5,000 and requires attached third-party fee schedules. Owner: Controller.",
            "sql/05_round_dollar_split_thresholds.sql",
            "WP-05_Split_Round_JEs",
            "Deficiency Identified",
            3,
            30000.00,
            "Obtain signed consulting engagement letters for Q1-Q3 accruals ($30,000 total) prior to year-end audit.",
        ),
        (
            "CTL-P2P-03",
            "Procure-to-Pay (P2P)\nPO & Vendor Validation",
            "RSK-07: Invoices paid without an approved Purchase Order or from an unapproved vendor result in fictitious disbursements.",
            "Existence, Rights\n(Control Activities)",
            "Preventive",
            "Automated",
            "Per Invoice",
            "Automated 3-Way Match rejects any vendor invoice lacking an approved PO or where invoice vendor_id != PO vendor_id. Owner: Purchasing Mgr.",
            "run_3way_match_and_export.py",
            "WP-06_3Way_Match_Exc",
            "Deficiency Identified",
            2,
            5900.00,
            "Block VINV-3124 (NO-PO, $3,400) and VINV-3125 (V-999 vendor mismatch, $2,500); lock vendor master edits.",
        ),
        (
            "CTL-P2P-04",
            "Procure-to-Pay (P2P)\n3-Way Price & Qty Match",
            "RSK-08: Vendor overbilling on unit price or unreceived quantities inflates Inventory/COGS and causes cash overpayment.",
            "Accuracy, Valuation\n(Control Activities)",
            "Preventive",
            "Automated",
            "Per Invoice",
            "Automated 3-Way Match compares billed_qty <= received_qty (Goods Receipt) and invoice_unit_price == po_unit_price within $0.01. Owner: AP Lead.",
            "run_3way_match_and_export.py",
            "WP-06_3Way_Match_Exc",
            "Deficiency Identified",
            4,
            5185.00,
            "Short-pay VINV-3121, VINV-3122, VINV-3123, and VINV-3126 by $5,185.00; enforce hard 3-way match hold.",
        ),
    ]

    start_row = 8
    for idx, row_data in enumerate(rcm_rows):
        r = start_row + idx
        ws.row_dimensions[r].height = 54
        fill_to_use = zebra_fill if idx % 2 == 1 else PatternFill(fill_type=None)
        for c_idx, val in enumerate(row_data, start=1):
            cell = ws.cell(row=r, column=c_idx, value=val)
            cell.font = Font(name="Calibri", size=9.5, bold=(c_idx in (1, 11)))
            cell.border = grid_border
            if fill_to_use.fill_type:
                cell.fill = fill_to_use

            if c_idx == 11:
                cell.fill = fail_fill
                cell.font = Font(name="Calibri", size=9.5, bold=True, color="9B2C2C")
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            elif c_idx in (1, 5, 6, 7, 10):
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            elif c_idx == 12:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx == 13:
                cell.number_format = "$#,##0.00;($#,##0.00);\"-\""
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    # Footer Total Row (Row 16)
    tot_r = start_row + len(rcm_rows)
    ws.row_dimensions[tot_r].height = 24
    ws.cell(row=tot_r, column=1, value="TOTAL").font = Font(name="Calibri", size=10, bold=True, color="1B365D")
    ws.cell(row=tot_r, column=2, value="8 Key ICFR Controls Tested").font = Font(name="Calibri", size=10, bold=True, color="1B365D")
    ws.cell(row=tot_r, column=12, value=f"=SUM(L{start_row}:L{tot_r - 1})").number_format = "#,##0"
    ws.cell(row=tot_r, column=13, value=f"=SUM(M{start_row}:M{tot_r - 1})").number_format = "$#,##0.00;($#,##0.00);\"-\""

    for c_idx in range(1, 15):
        c = ws.cell(row=tot_r, column=c_idx)
        c.fill = kpi_fill
        c.font = Font(name="Calibri", size=10, bold=True, color="1B365D")
        c.border = Border(top=dark_top, bottom=double_bottom, left=thin_side, right=thin_side)
        if c_idx in (12, 13):
            c.alignment = Alignment(horizontal="right", vertical="center")

    # Column Widths & 1-Page Landscape Print Setup
    col_widths = [13, 21, 34, 22, 13, 13, 14, 38, 28, 22, 19, 13, 16, 36]
    for idx, w in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w

    ws.freeze_panes = "C8"
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1

    wb.save(OUTPUT_XLSX)
    print(f"Generated 1-Page Risk & Control Matrix -> {os.path.abspath(OUTPUT_XLSX)}")


if __name__ == "__main__":
    main()
