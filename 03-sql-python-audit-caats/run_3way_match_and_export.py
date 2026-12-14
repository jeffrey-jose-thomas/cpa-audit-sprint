import os
import duckdb
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

DB_PATH = "audit_warehouse.duckdb"
OUTPUT_XLSX = "03_Audit_CAATs_Exceptions_Report.xlsx"


def run_three_way_match(con: duckdb.DuckDBPyConnection) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Perform automated 3-Way Match (PO vs. Goods Receipt vs. Vendor Invoice) in pandas."""
    po_df = con.execute("SELECT * FROM purchase_orders").df()
    gr_df = con.execute("SELECT * FROM goods_receipts").df()
    vi_df = con.execute("SELECT * FROM vendor_invoices").df()

    # Aggregate Goods Receipts by po_number in case a PO has multiple partial deliveries
    gr_agg = (
        gr_df.groupby("po_number", as_index=False)
        .agg(
            gr_numbers=("gr_number", lambda s: ", ".join(sorted(s.dropna().unique()))),
            latest_receipt_date=("receipt_date", "max"),
            received_qty=("received_qty", "sum"),
            inspection_status=("inspection_status", lambda s: ", ".join(sorted(s.dropna().unique()))),
        )
    )

    # Left-join Vendor Invoices -> Purchase Orders -> Goods Receipts
    merged = vi_df.merge(
        po_df[["po_number", "po_date", "vendor_id", "vendor_name", "ordered_qty", "po_unit_price", "po_total", "approval_status"]],
        on="po_number",
        how="left",
        suffixes=("_inv", "_po"),
    ).merge(
        gr_agg,
        on="po_number",
        how="left",
    )

    records = []
    for _, row in merged.iterrows():
        flags = []
        has_po = pd.notna(row["po_unit_price"])
        has_gr = pd.notna(row["received_qty"]) and row["received_qty"] > 0

        if not has_po:
            flags.append("NO_PO")
        else:
            if str(row["vendor_id_inv"]).strip() != str(row["vendor_id_po"]).strip():
                flags.append("VENDOR_MISMATCH")
            if not has_gr:
                flags.append("MISSING_GR")
            else:
                if abs(float(row["billed_qty"]) - float(row["received_qty"])) > 1e-6:
                    flags.append("QTY_VARIANCE")
            if abs(float(row["invoice_unit_price"]) - float(row["po_unit_price"])) > 0.01:
                flags.append("PRICE_VARIANCE")

        if not flags:
            match_status = "MATCHED"
            authorized_amount = round(float(row["invoice_total"]), 2)
            overbilling_exposure = 0.0
        else:
            match_status = " + ".join(flags)
            if not has_po or "VENDOR_MISMATCH" in flags or not has_gr:
                authorized_amount = 0.0
            else:
                authorized_amount = round(float(row["received_qty"]) * float(row["po_unit_price"]), 2)
            overbilling_exposure = round(float(row["invoice_total"]) - authorized_amount, 2)

        records.append({
            "invoice_number": row["invoice_number"],
            "invoice_date": str(row["invoice_date"]),
            "po_number": row["po_number"],
            "gr_numbers": row["gr_numbers"] if pd.notna(row["gr_numbers"]) else "NONE",
            "vendor_inv": f"{row['vendor_id_inv']} | {row['vendor_name_inv']}",
            "vendor_po": f"{row['vendor_id_po']} | {row['vendor_name_po']}" if has_po else "N/A",
            "sku": row["sku"],
            "ordered_qty": int(row["ordered_qty"]) if has_po else 0,
            "received_qty": int(row["received_qty"]) if has_gr else 0,
            "billed_qty": int(row["billed_qty"]),
            "po_unit_price": round(float(row["po_unit_price"]), 2) if has_po else 0.0,
            "invoice_unit_price": round(float(row["invoice_unit_price"]), 2),
            "invoice_total": round(float(row["invoice_total"]), 2),
            "authorized_amount": authorized_amount,
            "overbilling_exposure": overbilling_exposure,
            "exception_type": match_status,
        })

    full_df = pd.DataFrame(records)
    exceptions_df = full_df[full_df["exception_type"] != "MATCHED"].copy().reset_index(drop=True)
    return full_df, exceptions_df


def style_detail_sheet(ws, title: str, subtitle: str, df: pd.DataFrame, currency_cols: set[str], int_cols: set[str], sum_col: str | None):
    """Write a formatted audit workpaper tab with frozen headers and dynamic Excel TOTAL formulas."""
    navy_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    sub_fill = PatternFill(start_color="E8EEF5", end_color="E8EEF5", fill_type="solid")
    total_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    thin_side = Side(style="thin", color="BFBFBF")
    double_bottom = Side(style="double", color="1B365D")
    top_thin = Side(style="thin", color="1B365D")

    ws["A1"] = title
    ws["A1"].font = Font(name="Calibri", size=13, bold=True, color="1B365D")
    ws["A2"] = subtitle
    ws["A2"].font = Font(name="Calibri", size=10, italic=True, color="4A5568")

    header_row = 4
    cols = list(df.columns)
    for col_idx, col_name in enumerate(cols, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=col_name)
        cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        cell.fill = navy_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    start_data_row = 5
    for r_offset, row_vals in enumerate(df.itertuples(index=False)):
        r_idx = start_data_row + r_offset
        for c_idx, (col_name, val) in enumerate(zip(cols, row_vals), start=1):
            # Convert pandas Timestamp / date objects to ISO YYYY-MM-DD strings
            if hasattr(val, "strftime"):
                val = val.strftime("%Y-%m-%d")
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.font = Font(name="Calibri", size=10)
            cell.border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
            if col_name in currency_cols:
                cell.number_format = "$#,##0.00;($#,##0.00);\"-\""
                cell.alignment = Alignment(horizontal="right")
            elif col_name in int_cols:
                cell.number_format = "#,##0"
                cell.alignment = Alignment(horizontal="right")
            else:
                cell.alignment = Alignment(horizontal="left")

    end_data_row = start_data_row + len(df) - 1
    total_row = end_data_row + 1

    ws.cell(row=total_row, column=1, value="TOTAL EXCEPTIONS").font = Font(name="Calibri", size=10, bold=True)
    ws.cell(row=total_row, column=2, value=f"=COUNTA(A{start_data_row}:A{end_data_row})").number_format = "#,##0"
    ws.cell(row=total_row, column=2).font = Font(name="Calibri", size=10, bold=True)

    for c_idx, col_name in enumerate(cols, start=1):
        c = ws.cell(row=total_row, column=c_idx)
        c.fill = total_fill
        c.border = Border(top=top_thin, bottom=double_bottom, left=thin_side, right=thin_side)
        if sum_col and col_name == sum_col:
            col_ltr = get_column_letter(c_idx)
            c.value = f"=SUM({col_ltr}{start_data_row}:{col_ltr}{end_data_row})"
            c.font = Font(name="Calibri", size=10, bold=True, color="1B365D")
            c.number_format = "$#,##0.00;($#,##0.00);\"-\""
            c.alignment = Alignment(horizontal="right")

    ws.freeze_panes = "A5"
    for c_idx, col_name in enumerate(cols, start=1):
        col_ltr = get_column_letter(c_idx)
        max_len = max(
            [len(str(col_name))]
            + [len(str(ws.cell(row=r, column=c_idx).value or "")) for r in range(start_data_row, end_data_row + 1)]
        )
        ws.column_dimensions[col_ltr].width = min(max(max_len + 4, 14), 42)

    return total_row


def build_exec_summary(ws, summary_specs: list[dict]):
    """Build WP-00 Executive Summary tab with live cross-sheet Excel formulas."""
    navy_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    total_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    thin_side = Side(style="thin", color="BFBFBF")
    top_thin = Side(style="thin", color="1B365D")
    double_bottom = Side(style="double", color="1B365D")

    ws["A1"] = "PACIFIC COAST INDUSTRIAL SUPPLY LTD. — FY2026 AUTOMATED AUDIT CAATs EXCEPTIONS REPORT"
    ws["A1"].font = Font(name="Calibri", size=14, bold=True, color="1B365D")
    ws["A2"] = "Scope: 50,000 GL Journal Lines (25,000 JEs) & 126 Procure-to-Pay Vendor Invoices | Engine: DuckDB SQL + Python pandas"
    ws["A2"].font = Font(name="Calibri", size=10, italic=True, color="4A5568")

    headers = [
        "Workpaper Ref",
        "CAAT Test Name",
        "Audit Engine",
        "Control Objective / Risk Addressed",
        "Exceptions Flagged",
        "Dollar Exposure (CAD)",
        "Severity Rating",
    ]
    header_row = 4
    for idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=idx, value=h)
        cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
        cell.fill = navy_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    for i, spec in enumerate(summary_specs):
        r = 5 + i
        sheet = spec["sheet"]
        end_r = spec["end_row"]
        amount_col = spec["amount_col"]

        vals = [
            sheet,
            spec["test_name"],
            spec["engine"],
            spec["objective"],
            f"=COUNTA('{sheet}'!A5:A{end_r})",
            f"=SUM('{sheet}'!{amount_col}5:{amount_col}{end_r})" if amount_col else 0.0,
            spec["severity"],
        ]
        for c_idx, v in enumerate(vals, start=1):
            c = ws.cell(row=r, column=c_idx, value=v)
            c.font = Font(name="Calibri", size=10, bold=(c_idx in (1, 7)))
            c.border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
            if c_idx == 5:
                c.number_format = "#,##0"
                c.alignment = Alignment(horizontal="right")
            elif c_idx == 6:
                c.number_format = "$#,##0.00;($#,##0.00);\"-\""
                c.alignment = Alignment(horizontal="right")
            elif c_idx in (1, 3, 7):
                c.alignment = Alignment(horizontal="center")
            else:
                c.alignment = Alignment(horizontal="left")

    tot_r = 5 + len(summary_specs)
    ws.cell(row=tot_r, column=1, value="TOTAL").font = Font(name="Calibri", size=10, bold=True)
    ws.cell(row=tot_r, column=2, value="All Automated SQL & Python Audit Tests").font = Font(name="Calibri", size=10, bold=True)
    ws.cell(row=tot_r, column=5, value=f"=SUM(E5:E{tot_r - 1})").number_format = "#,##0"
    ws.cell(row=tot_r, column=6, value=f"=SUM(F5:F{tot_r - 1})").number_format = "$#,##0.00;($#,##0.00);\"-\""
    for c_idx in range(1, 8):
        c = ws.cell(row=tot_r, column=c_idx)
        c.fill = total_fill
        c.font = Font(name="Calibri", size=10, bold=True, color="1B365D")
        c.border = Border(top=top_thin, bottom=double_bottom, left=thin_side, right=thin_side)

    widths = [18, 34, 18, 52, 18, 22, 16]
    for idx, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    ws.freeze_panes = "A5"


def main():
    con = duckdb.connect(DB_PATH, read_only=True)

    # 1. Execute all 5 SQL CAATs
    sql_configs = [
        {
            "file": "sql/01_unbalanced_jes.sql",
            "sheet": "WP-01_Unbalanced_JEs",
            "title": "WP-01: Unbalanced Journal Entries (GL Footing Integrity)",
            "test_name": "Unbalanced Journal Entries (Dr != Cr)",
            "engine": "DuckDB SQL",
            "objective": "Verify double-entry mathematical completeness across all 25,000 GL journal entries.",
            "severity": "HIGH",
        },
        {
            "file": "sql/02_invoice_sequence_gaps.sql",
            "sheet": "WP-02_Seq_Gaps",
            "title": "WP-02: AR Sales Invoice Sequence Gap Analysis",
            "test_name": "AR Invoice Sequence Completeness Gaps",
            "engine": "DuckDB SQL",
            "objective": "Detect missing sequential AR sales invoices (INV-2026-XXXX) indicating unrecorded revenue.",
            "severity": "MEDIUM",
        },
        {
            "file": "sql/03_duplicate_vendor_payments.sql",
            "sheet": "WP-03_Dup_Payments",
            "title": "WP-03: Duplicate Vendor EFT Cash Disbursements",
            "test_name": "Duplicate Vendor Invoice Payments",
            "engine": "DuckDB SQL",
            "objective": "Identify identical vendor + invoice reference paid multiple times out of Cash (1010).",
            "severity": "HIGH",
        },
        {
            "file": "sql/04_weekend_offhours_postings.sql",
            "sheet": "WP-04_Weekend_Postings",
            "title": "WP-04: Weekend & After-Hours Manual Journal Postings",
            "test_name": "Weekend / Off-Hours Manual Journal Entries",
            "engine": "DuckDB SQL",
            "objective": "Detect management override risk via manual entries posted on Sat/Sun or outside 07:00-19:00.",
            "severity": "HIGH",
        },
        {
            "file": "sql/05_round_dollar_split_thresholds.sql",
            "sheet": "WP-05_Split_Round_JEs",
            "title": "WP-05: Round-Dollar & Split Approval Threshold Bypass",
            "test_name": "Split Invoices (<$5K) & Round-Dollar Postings",
            "engine": "DuckDB SQL",
            "objective": "Detect split vendor bills circumventing $5,000 dual-approval limit and round-thousand estimates.",
            "severity": "HIGH",
        },
    ]

    wb = Workbook()
    ws_exec = wb.active
    ws_exec.title = "WP-00_Exec_Summary"

    summary_specs = []
    print("=== EXECUTING AUTOMATED AUDIT CAATs PIPELINE ===")

    for cfg in sql_configs:
        with open(cfg["file"], "r", encoding="utf-8") as f:
            query = f.read()
        df = con.execute(query).df()

        # Identify currency & integer columns dynamically
        currency_keywords = ("debit", "credit", "variance", "amount", "paid", "total", "exposure", "overpayment")
        int_keywords = ("count", "gap", "missing", "seq", "lines", "days")
        currency_cols = {c for c in df.columns if any(k in c.lower() for k in currency_keywords)}
        int_cols = {c for c in df.columns if any(k in c.lower() for k in int_keywords) and c not in currency_cols}

        # Pick primary dollar exposure column for summary roll-up
        amount_col = None
        for candidate in ("abs_variance", "variance", "duplicate_overpayment", "overpayment", "combined_daily_vendor_total", "total_amount", "amount", "total_debit", "debits"):
            matches = [c for c in df.columns if candidate in c.lower()]
            if matches:
                col_idx = list(df.columns).index(matches[0]) + 1
                amount_col = get_column_letter(col_idx)
                break

        ws = wb.create_sheet(title=cfg["sheet"])
        total_row = style_detail_sheet(
            ws,
            title=cfg["title"],
            subtitle=f"Source Query: {cfg['file']} | Population: audit_warehouse.duckdb",
            df=df,
            currency_cols=currency_cols,
            int_cols=int_cols,
            sum_col=list(df.columns)[list(df.columns).index(matches[0])] if amount_col else None,
        )
        end_row = total_row - 1
        sum_val = float(df[matches[0]].sum()) if amount_col else 0.0
        print(f"  [OK] {cfg['sheet']:24s} -> {len(df):2d} exceptions | Exposure: ${sum_val:,.2f}")

        summary_specs.append({
            "sheet": cfg["sheet"],
            "test_name": cfg["test_name"],
            "engine": cfg["engine"],
            "objective": cfg["objective"],
            "end_row": end_row,
            "amount_col": amount_col,
            "severity": cfg["severity"],
        })

    # 2. Execute Python pandas 3-Way Match CAAT
    full_3way_df, exc_3way_df = run_three_way_match(con)
    con.close()

    ws_3way = wb.create_sheet(title="WP-06_3Way_Match_Exc")
    total_row_3way = style_detail_sheet(
        ws_3way,
        title="WP-06: Procure-to-Pay Automated 3-Way Match Exceptions (PO vs. Goods Receipt vs. Invoice)",
        subtitle=f"Population Tested: {len(full_3way_df)} Vendor Invoices matched against {len(full_3way_df)} PO/GR records",
        df=exc_3way_df,
        currency_cols={"po_unit_price", "invoice_unit_price", "invoice_total", "authorized_amount", "overbilling_exposure"},
        int_cols={"ordered_qty", "received_qty", "billed_qty"},
        sum_col="overbilling_exposure",
    )
    end_row_3way = total_row_3way - 1
    exp_col_ltr = get_column_letter(list(exc_3way_df.columns).index("overbilling_exposure") + 1)
    tot_3way_exp = float(exc_3way_df["overbilling_exposure"].sum())
    print(f"  [OK] {'WP-06_3Way_Match_Exc':24s} -> {len(exc_3way_df):2d} exceptions | Exposure: ${tot_3way_exp:,.2f}")

    summary_specs.append({
        "sheet": "WP-06_3Way_Match_Exc",
        "test_name": "P2P 3-Way Match (PO vs. GR vs. Invoice)",
        "engine": "Python pandas",
        "objective": "Prevent payment for unapproved POs, ghost vendors, missing receipts, or price/qty overbilling.",
        "end_row": end_row_3way,
        "amount_col": exp_col_ltr,
        "severity": "CRITICAL",
    })

    # 3. Populate Executive Summary Tab & Save
    build_exec_summary(ws_exec, summary_specs)
    wb.save(OUTPUT_XLSX)
    print(f"\nSaved 7-tab audit workpaper -> {os.path.abspath(OUTPUT_XLSX)}")
    print("\n=== 3-WAY MATCH EXCEPTIONS DETAIL ===")
    print(exc_3way_df[["invoice_number", "po_number", "gr_numbers", "billed_qty", "received_qty", "po_unit_price", "invoice_unit_price", "overbilling_exposure", "exception_type"]].to_string(index=False))


if __name__ == "__main__":
    main()
