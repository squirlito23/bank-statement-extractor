"""
Offline Excel (.xlsx) workbook builder with live formulas (SUMIF/SUMIFS/COUNTIF/SUM),
executive styling, frozen headers, auto-filters, per-account & per-card breakdown tabs,
and a dedicated Reconciliation audit tab.
"""

import re
from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from fx import CURRENCY_SYMBOLS

NAVY = "1B365D"
SLATE = "2C5282"
SEC_BG = "E8EEF5"
ZEBRA = "F8FAFC"
SUB_BG = "EDF2F7"
TOT_BG = "D9E2EC"
OK_BG = "DCFCE7"
OK_FG = "166534"
WARN_BG = "FEF3C7"
WARN_FG = "92400E"
ERR_BG = "FEE2E2"
ERR_FG = "991B1B"

THIN_DARK = Side(style="thin", color=NAVY)
DOUBLE_DARK = Side(style="double", color=NAVY)
BORDER_SUB = Border(top=THIN_DARK)
BORDER_TOT = Border(top=THIN_DARK, bottom=DOUBLE_DARK)


def safe_tab_name(name: str, existing: set[str]) -> str:
    # Excel forbids : \ / ? * [ ] and limits tab names to 31 chars
    clean = re.sub(r"[:\\/?*\[\]]", "", name).strip()
    clean = clean[:31]
    base = clean
    idx = 2
    while clean in existing:
        suffix = f" ({idx})"
        clean = base[: 31 - len(suffix)] + suffix
        idx += 1
    existing.add(clean)
    return clean


def style_row(ws, row_idx, max_col, bg=None, fg="000000", bold=False, italic=False, size=10, align=None, wrap=False, border=None, height=None):
    fill = PatternFill("solid", fgColor=bg) if bg else None
    font = Font(name="Calibri", size=size, bold=bold, italic=italic, color=fg)
    for c in range(1, max_col + 1):
        cell = ws.cell(row=row_idx, column=c)
        if fill:
            cell.fill = fill
        cell.font = font
        if align:
            cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=wrap)
        elif wrap:
            cell.alignment = Alignment(vertical="center", wrap_text=True)
        if border:
            cell.border = border
    if height:
        ws.row_dimensions[row_idx].height = height


def set_col_widths(ws, widths: list[int]):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def export_bank_workbook(bank: str, currency: str, txs: list[dict], metas: list[dict], out_xlsx: str):
    """
    Build a complete multi-tab .xlsx workbook for one bank/currency group (Scotia CAD or SG EUR).
    """
    wb = Workbook()
    ws_sum = wb.active
    ws_sum.title = "Summary"
    used_tabs = {"Summary"}

    curr_sym = CURRENCY_SYMBOLS.get(currency.upper(), currency + " ")
    curr_fmt = f'{curr_sym}#,##0.00;({curr_sym}#,##0.00);"-"'
    int_fmt = "#,##0"
    pct_fmt = "0.0%"

    # Sort transactions chronologically
    txs = sorted(
        txs,
        key=lambda r: (
            r["tx_date"],
            r.get("post_date", ""),
            r["account_type"],
            r["account_name"],
            r.get("ref_no", ""),
            r["description"],
        ),
    )

    years = sorted({int(r["tx_date"][:4]) for r in txs if r.get("tx_date")})
    yr_span = f"{years[0]}–{years[-1]}" if years else ""
    categories = sorted({r["category"] for r in txs})
    # Put 'Other' last
    if "Other" in categories:
        categories = [c for c in categories if c != "Other"] + ["Other"]

    # Determine channels / accounts / cards dynamically
    accounts_by_type = defaultdict(list)
    for r in txs:
        accounts_by_type[r["account_type"]].append(r)

    channels_seen = []
    seen_ch = set()
    for r in txs:
        ch = r["channel"]
        if ch not in seen_ch:
            seen_ch.add(ch)
            channels_seen.append(ch)
    # Order channels: Checking first, then Cards chronologically by first tx date, then Savings
    def ch_sort_key(ch):
        ch_rows = [r for r in txs if r["channel"] == ch]
        first_dt = min(r["tx_date"] for r in ch_rows)
        if ch.startswith("Checking"):
            return (0, first_dt, ch)
        if ch.startswith("Card"):
            return (1, first_dt, ch)
        return (2, first_dt, ch)
    channels_seen.sort(key=ch_sort_key)

    # =========================================================================
    # 1. COMBINED TAB
    # =========================================================================
    ws_comb = wb.create_sheet(title=safe_tab_name("Combined", used_tabs))
    comb_headers = [
        "Tx Date", "Post / Value Date", "Year", "Month", "Account Type", "Account Name",
        "Channel / Card", "Cardholder", "Category", "Description", "Foreign Currency",
        f"Debit / Outflow ({curr_sym})", f"Credit / Inflow ({curr_sym})", f"Net Impact ({curr_sym})",
        f"Running Balance ({curr_sym})", "Bank Fee", "Statement Period", "Ref #", "Source Mode", "Source File"
    ]
    ws_comb.append(comb_headers)
    style_row(ws_comb, 1, len(comb_headers), bg=NAVY, fg="FFFFFF", bold=True, align="center", wrap=True, height=28)

    for idx, r in enumerate(txs, start=2):
        period_lbl = f"{r['period_start']} to {r['period_end']}" if r.get("period_start") else r.get("statement_date", "")
        ws_comb.append([
            r["tx_date"],
            r.get("post_date", r["tx_date"]),
            int(r["tx_date"][:4]),
            r["tx_date"][:7],
            r["account_type"],
            r["account_name"],
            r["channel"],
            r.get("cardholder", ""),
            r["category"],
            r["description"],
            r.get("foreign_info", ""),
            round(float(r["debit"]), 2),
            round(float(r["credit"]), 2),
            f"=M{idx}-L{idx}",
            round(float(r["balance"]), 2) if r.get("balance") is not None else None,
            "Yes" if r.get("is_bank_fee") else "",
            period_lbl,
            r.get("ref_no", ""),
            r.get("source_mode", "digital"),
            r.get("source_file", ""),
        ])
        for c in (12, 13, 14, 15):
            ws_comb.cell(row=idx, column=c).number_format = curr_fmt
        for c in (1, 2, 3, 4, 16, 18, 19):
            ws_comb.cell(row=idx, column=c).alignment = Alignment(horizontal="center")

    comb_end = len(txs) + 1
    ws_comb.freeze_panes = "A2"
    ws_comb.auto_filter.ref = f"A1:{get_column_letter(len(comb_headers))}{comb_end}"
    set_col_widths(ws_comb, [12, 13, 7, 10, 14, 28, 18, 22, 26, 46, 16, 16, 16, 15, 16, 10, 24, 8, 12, 42])

    # =========================================================================
    # 2. SUMMARY TAB (Live formulas referencing Combined!)
    # =========================================================================
    # Combined columns: C=Year, E=AcctType, F=AcctName, G=Channel, I=Category, L=Debit, M=Credit
    CC = f"Combined!$C$2:$C${comb_end}"
    CE = f"Combined!$E$2:$E${comb_end}"
    CG = f"Combined!$G$2:$G${comb_end}"
    CI = f"Combined!$I$2:$I${comb_end}"
    CL = f"Combined!$L$2:$L${comb_end}"
    CM = f"Combined!$M$2:$M${comb_end}"

    ok_cnt = sum(1 for m in metas if not m.get("issues"))
    ws_sum.cell(1, 1, f"{bank.upper()} ACCOUNT STATEMENTS — MASTER SUMMARY ({yr_span})")
    style_row(ws_sum, 1, 9, bg=NAVY, fg="FFFFFF", bold=True, size=14, height=30)
    ws_sum.cell(2, 1, f"{len(metas)} Statements ({ok_cnt}/{len(metas)} Reconciled to {curr_sym}0.00) | {len(txs):,} Transactions | Currency: {currency} | Offline Formula Workbook")
    style_row(ws_sum, 2, 9, bg=SLATE, fg="E2E8F0", italic=True, size=10, height=22)

    # Section 1: Breakdown by Channel / Card
    r_cur = 4
    ws_sum.cell(r_cur, 1, "1. BREAKDOWN BY ACCOUNT / CHANNEL / CARD")
    style_row(ws_sum, r_cur, 9, bg=SEC_BG, fg=NAVY, bold=True, size=11, height=24)
    r_cur += 1
    s1_hdr = ["Channel / Card", "Account Type", "Active Period", "Transactions", f"Total Debits ({curr_sym})", f"Total Credits ({curr_sym})", f"Net Impact ({curr_sym})", "Share of Debits", "Dedicated Tab"]
    for ci, h in enumerate(s1_hdr, 1):
        ws_sum.cell(r_cur, ci, h)
    style_row(ws_sum, r_cur, 9, bg=NAVY, fg="FFFFFF", bold=True, align="center", wrap=True, height=28)

    s1_first = r_cur + 1
    s1_tot_row = s1_first + len(channels_seen)
    for i, ch in enumerate(channels_seen):
        rn = s1_first + i
        ch_rows = [r for r in txs if r["channel"] == ch]
        atype = ch_rows[0]["account_type"]
        p_span = f"{min(r['tx_date'][:4] for r in ch_rows)}–{max(r['tx_date'][:4] for r in ch_rows)}"
        ws_sum.cell(rn, 1, ch)
        ws_sum.cell(rn, 2, atype)
        ws_sum.cell(rn, 3, p_span).alignment = Alignment(horizontal="center")
        ws_sum.cell(rn, 4, f"=COUNTIF({CG},A{rn})").number_format = int_fmt
        ws_sum.cell(rn, 5, f"=SUMIF({CG},A{rn},{CL})").number_format = curr_fmt
        ws_sum.cell(rn, 6, f"=SUMIF({CG},A{rn},{CM})").number_format = curr_fmt
        ws_sum.cell(rn, 7, f"=F{rn}-E{rn}").number_format = curr_fmt
        ws_sum.cell(rn, 8, f"=IF(E${s1_tot_row}>0,E{rn}/E${s1_tot_row},0)").number_format = pct_fmt
        ws_sum.cell(rn, 9, ch if ch.startswith("Card") else atype)
        if i % 2 == 0:
            style_row(ws_sum, rn, 9, bg=ZEBRA)
            ws_sum.cell(rn, 3).alignment = Alignment(horizontal="center")
            ws_sum.cell(rn, 4).number_format = int_fmt
            ws_sum.cell(rn, 5).number_format = curr_fmt
            ws_sum.cell(rn, 6).number_format = curr_fmt
            ws_sum.cell(rn, 7).number_format = curr_fmt
            ws_sum.cell(rn, 8).number_format = pct_fmt

    ws_sum.cell(s1_tot_row, 1, "GRAND TOTAL — Combined")
    ws_sum.cell(s1_tot_row, 2, "All")
    ws_sum.cell(s1_tot_row, 3, yr_span)
    ws_sum.cell(s1_tot_row, 4, f"=SUM(D{s1_first}:D{s1_tot_row-1})")
    ws_sum.cell(s1_tot_row, 5, f"=SUM(E{s1_first}:E{s1_tot_row-1})")
    ws_sum.cell(s1_tot_row, 6, f"=SUM(F{s1_first}:F{s1_tot_row-1})")
    ws_sum.cell(s1_tot_row, 7, f"=F{s1_tot_row}-E{s1_tot_row}")
    ws_sum.cell(s1_tot_row, 8, f"=SUM(H{s1_first}:H{s1_tot_row-1})")
    ws_sum.cell(s1_tot_row, 9, "Combined")
    style_row(ws_sum, s1_tot_row, 9, bg=TOT_BG, bold=True, border=BORDER_TOT)
    ws_sum.cell(s1_tot_row, 3).alignment = Alignment(horizontal="center")
    ws_sum.cell(s1_tot_row, 4).number_format = int_fmt
    for c in (5, 6, 7):
        ws_sum.cell(s1_tot_row, c).number_format = curr_fmt
    ws_sum.cell(s1_tot_row, 8).number_format = pct_fmt

    has_cards_type = "Card" in accounts_by_type
    has_savings_type = any(k.startswith("Savings") for k in accounts_by_type)
    has_investing_type = "Investing" in accounts_by_type
    # Build ordered list of (label, criteria) pairs for Sections 2 & 3
    type_cols = []
    if "Checking" in accounts_by_type or not (has_cards_type or has_savings_type or has_investing_type):
        type_cols.append(("Checking", "Checking"))
    if has_cards_type:
        type_cols.append(("Card", "Card"))
    if has_savings_type:
        type_cols.append(("Savings", "Savings*"))
    if has_investing_type:
        type_cols.append(("Investing", "Investing"))

    n_s2_cols = 2 + 2 * len(type_cols) + 3  # Year, Txs, (Deb,Cred)*k, Comb Deb, Comb Cred, Comb Net

    # Section 2: Yearly Breakdown
    r_cur = s1_tot_row + 2
    ws_sum.cell(r_cur, 1, f"2. YEARLY BREAKDOWN ({yr_span})")
    style_row(ws_sum, r_cur, n_s2_cols, bg=SEC_BG, fg=NAVY, bold=True, size=11, height=24)
    r_cur += 1
    s2_hdr = ["Year", "Transactions"]
    for lbl, _ in type_cols:
        s2_hdr.extend([f"{lbl} Debits ({curr_sym})", f"{lbl} Credits ({curr_sym})"])
    s2_hdr.extend([f"Combined Debits ({curr_sym})", f"Combined Credits ({curr_sym})", f"Combined Net ({curr_sym})"])
    for ci, h in enumerate(s2_hdr, 1):
        ws_sum.cell(r_cur, ci, h)
    style_row(ws_sum, r_cur, n_s2_cols, bg=NAVY, fg="FFFFFF", bold=True, align="center", wrap=True, height=28)

    s2_first = r_cur + 1
    comb_deb_c = 3 + 2 * len(type_cols)
    comb_cred_c = comb_deb_c + 1
    comb_net_c = comb_deb_c + 2
    comb_deb_l = get_column_letter(comb_deb_c)
    comb_cred_l = get_column_letter(comb_cred_c)

    for i, yr in enumerate(years):
        rn = s2_first + i
        ws_sum.cell(rn, 1, yr)
        ws_sum.cell(rn, 2, f"=COUNTIF({CC},A{rn})")
        for ti, (_, crit) in enumerate(type_cols):
            dc = 3 + 2 * ti
            ws_sum.cell(rn, dc, f'=SUMIFS({CL},{CC},A{rn},{CE},"{crit}")')
            ws_sum.cell(rn, dc + 1, f'=SUMIFS({CM},{CC},A{rn},{CE},"{crit}")')
        ws_sum.cell(rn, comb_deb_c, f"=SUMIF({CC},A{rn},{CL})")
        ws_sum.cell(rn, comb_cred_c, f"=SUMIF({CC},A{rn},{CM})")
        ws_sum.cell(rn, comb_net_c, f"={comb_cred_l}{rn}-{comb_deb_l}{rn}")
        if i % 2 == 0:
            style_row(ws_sum, rn, n_s2_cols, bg=ZEBRA)
        ws_sum.cell(rn, 1).alignment = Alignment(horizontal="center")
        ws_sum.cell(rn, 1).font = Font(name="Calibri", size=10, bold=True)
        ws_sum.cell(rn, 2).number_format = int_fmt
        for c in range(3, n_s2_cols + 1):
            ws_sum.cell(rn, c).number_format = curr_fmt

    s2_tot = s2_first + len(years)
    ws_sum.cell(s2_tot, 1, "TOTAL")
    ws_sum.cell(s2_tot, 2, f"=SUM(B{s2_first}:B{s2_tot-1})")
    for ci in range(3, comb_net_c):
        col_l = get_column_letter(ci)
        ws_sum.cell(s2_tot, ci, f"=SUM({col_l}{s2_first}:{col_l}{s2_tot-1})")
    ws_sum.cell(s2_tot, comb_net_c, f"={comb_cred_l}{s2_tot}-{comb_deb_l}{s2_tot}")
    style_row(ws_sum, s2_tot, n_s2_cols, bg=TOT_BG, bold=True, border=BORDER_TOT)
    ws_sum.cell(s2_tot, 1).alignment = Alignment(horizontal="center")
    ws_sum.cell(s2_tot, 2).number_format = int_fmt
    for c in range(3, n_s2_cols + 1):
        ws_sum.cell(s2_tot, c).number_format = curr_fmt

    # Section 3: Category Breakdown
    r_cur = s2_tot + 2
    ws_sum.cell(r_cur, 1, "3. CATEGORY BREAKDOWN")
    style_row(ws_sum, r_cur, n_s2_cols, bg=SEC_BG, fg=NAVY, bold=True, size=11, height=24)
    r_cur += 1
    s3_hdr = ["Category", "Transactions"]
    for lbl, _ in type_cols:
        s3_hdr.extend([f"{lbl} Debits ({curr_sym})", f"{lbl} Credits ({curr_sym})"])
    s3_hdr.extend([f"Combined Debits ({curr_sym})", f"Combined Credits ({curr_sym})", "Share of Debits"])
    for ci, h in enumerate(s3_hdr, 1):
        ws_sum.cell(r_cur, ci, h)
    style_row(ws_sum, r_cur, n_s2_cols, bg=NAVY, fg="FFFFFF", bold=True, align="center", wrap=True, height=28)

    s3_first = r_cur + 1
    s3_tot = s3_first + len(categories)
    share_l = get_column_letter(comb_net_c)
    for i, cat in enumerate(categories):
        rn = s3_first + i
        ws_sum.cell(rn, 1, cat)
        ws_sum.cell(rn, 2, f"=COUNTIF({CI},A{rn})")
        for ti, (_, crit) in enumerate(type_cols):
            dc = 3 + 2 * ti
            ws_sum.cell(rn, dc, f'=SUMIFS({CL},{CI},A{rn},{CE},"{crit}")')
            ws_sum.cell(rn, dc + 1, f'=SUMIFS({CM},{CI},A{rn},{CE},"{crit}")')
        ws_sum.cell(rn, comb_deb_c, f"=SUMIF({CI},A{rn},{CL})")
        ws_sum.cell(rn, comb_cred_c, f"=SUMIF({CI},A{rn},{CM})")
        ws_sum.cell(rn, comb_net_c, f"=IF({comb_deb_l}${s3_tot}>0,{comb_deb_l}{rn}/{comb_deb_l}${s3_tot},0)")
        if i % 2 == 0:
            style_row(ws_sum, rn, n_s2_cols, bg=ZEBRA)
        ws_sum.cell(rn, 2).number_format = int_fmt
        for c in range(3, comb_net_c):
            ws_sum.cell(rn, c).number_format = curr_fmt
        ws_sum.cell(rn, comb_net_c).number_format = pct_fmt

    ws_sum.cell(s3_tot, 1, "TOTAL ALL CATEGORIES")
    ws_sum.cell(s3_tot, 2, f"=SUM(B{s3_first}:B{s3_tot-1})")
    for ci in range(3, n_s2_cols + 1):
        col_l = get_column_letter(ci)
        ws_sum.cell(s3_tot, ci, f"=SUM({col_l}{s3_first}:{col_l}{s3_tot-1})")
    style_row(ws_sum, s3_tot, n_s2_cols, bg=TOT_BG, bold=True, border=BORDER_TOT)
    ws_sum.cell(s3_tot, 2).number_format = int_fmt
    for c in range(3, comb_net_c):
        ws_sum.cell(s3_tot, c).number_format = curr_fmt
    ws_sum.cell(s3_tot, comb_net_c).number_format = pct_fmt

    set_col_widths(ws_sum, [34, 16] + [18] * (n_s2_cols - 3) + [22])

    # =========================================================================
    # 3. HELPER FOR ACCOUNT & CARD DETAIL BREAKDOWN SHEETS
    # =========================================================================
    def add_breakdown_tab(tab_title: str, banner_title: str, subtitle: str, rows: list[dict], include_channel_table: bool = False):
        ws = wb.create_sheet(title=safe_tab_name(tab_title, used_tabs))
        ws.cell(1, 1, banner_title)
        style_row(ws, 1, 14, bg=NAVY, fg="FFFFFF", bold=True, size=13, height=28)
        ws.cell(2, 1, subtitle)
        style_row(ws, 2, 14, bg=SLATE, fg="E2E8F0", italic=True, size=10, height=20)

        sub_years = sorted({int(r["tx_date"][:4]) for r in rows})
        sub_cats = [c for c in categories if any(r["category"] == c for r in rows)]
        sub_chs = [ch for ch in channels_seen if any(r["channel"] == ch for r in rows)]

        # Compute tx_start ahead of time
        cur = 4
        if include_channel_table and len(sub_chs) > 1:
            ch_sec = cur
            ch_hdr = cur + 1
            ch_first = cur + 2
            ch_tot = ch_first + len(sub_chs)
            cur = ch_tot + 2
        else:
            ch_sec = None

        yr_sec = cur
        yr_hdr = cur + 1
        yr_first = cur + 2
        yr_tot = yr_first + len(sub_years)
        cur = yr_tot + 2

        cat_sec = cur
        cat_hdr = cur + 1
        cat_first = cur + 2
        cat_tot = cat_first + len(sub_cats)
        cur = cat_tot + 2

        tx_sec = cur
        tx_hdr = cur + 1
        tx_start = tx_hdr + 1
        tx_end = tx_start + len(rows) - 1

        # Transaction table cols (14 cols):
        # A=TxDate, B=PostDate, C=Year, D=Month, E=Channel/Card, F=Cardholder, G=Category,
        # H=Description, I=Foreign, J=Debit, K=Credit, L=Net, M=Balance, N=SourceFile
        RC = f"$C${tx_start}:$C${tx_end}"
        RE = f"$E${tx_start}:$E${tx_end}"
        RG = f"$G${tx_start}:$G${tx_end}"
        RJ = f"$J${tx_start}:$J${tx_end}"
        RK = f"$K${tx_start}:$K${tx_end}"

        if ch_sec is not None:
            ws.cell(ch_sec, 1, "BREAKDOWN BY CHANNEL / CARD")
            style_row(ws, ch_sec, 6, bg=SEC_BG, fg=NAVY, bold=True, size=11, height=24)
            for ci, h in enumerate(["Channel / Card", "Transactions", f"Total Debits ({curr_sym})", f"Total Credits ({curr_sym})", f"Net Impact ({curr_sym})", "Share of Debits"], 1):
                ws.cell(ch_hdr, ci, h)
            style_row(ws, ch_hdr, 6, bg=NAVY, fg="FFFFFF", bold=True, align="center", wrap=True, height=26)
            for i, ch in enumerate(sub_chs):
                rn = ch_first + i
                ws.cell(rn, 1, ch)
                ws.cell(rn, 2, f"=COUNTIF({RE},A{rn})").number_format = int_fmt
                ws.cell(rn, 3, f"=SUMIF({RE},A{rn},{RJ})").number_format = curr_fmt
                ws.cell(rn, 4, f"=SUMIF({RE},A{rn},{RK})").number_format = curr_fmt
                ws.cell(rn, 5, f"=D{rn}-C{rn}").number_format = curr_fmt
                ws.cell(rn, 6, f"=IF(C${ch_tot}>0,C{rn}/C${ch_tot},0)").number_format = pct_fmt
                if i % 2 == 0:
                    style_row(ws, rn, 6, bg=ZEBRA)
                    ws.cell(rn, 2).number_format = int_fmt
                    for c in (3, 4, 5): ws.cell(rn, c).number_format = curr_fmt
                    ws.cell(rn, 6).number_format = pct_fmt
            ws.cell(ch_tot, 1, "TOTAL")
            ws.cell(ch_tot, 2, f"=SUM(B{ch_first}:B{ch_tot-1})")
            ws.cell(ch_tot, 3, f"=SUM(C{ch_first}:C{ch_tot-1})")
            ws.cell(ch_tot, 4, f"=SUM(D{ch_first}:D{ch_tot-1})")
            ws.cell(ch_tot, 5, f"=D{ch_tot}-C{ch_tot}")
            ws.cell(ch_tot, 6, f"=SUM(F{ch_first}:F{ch_tot-1})")
            style_row(ws, ch_tot, 6, bg=TOT_BG, bold=True, border=BORDER_TOT)
            ws.cell(ch_tot, 2).number_format = int_fmt
            for c in (3, 4, 5): ws.cell(ch_tot, c).number_format = curr_fmt
            ws.cell(ch_tot, 6).number_format = pct_fmt

        # Yearly table
        ws.cell(yr_sec, 1, "YEARLY BREAKDOWN")
        style_row(ws, yr_sec, 6, bg=SEC_BG, fg=NAVY, bold=True, size=11, height=24)
        for ci, h in enumerate(["Year", "Transactions", f"Total Debits ({curr_sym})", f"Total Credits ({curr_sym})", f"Net Impact ({curr_sym})", "Share of Debits"], 1):
            ws.cell(yr_hdr, ci, h)
        style_row(ws, yr_hdr, 6, bg=NAVY, fg="FFFFFF", bold=True, align="center", wrap=True, height=26)
        for i, yr in enumerate(sub_years):
            rn = yr_first + i
            ws.cell(rn, 1, yr)
            ws.cell(rn, 2, f"=COUNTIF({RC},A{rn})")
            ws.cell(rn, 3, f"=SUMIF({RC},A{rn},{RJ})")
            ws.cell(rn, 4, f"=SUMIF({RC},A{rn},{RK})")
            ws.cell(rn, 5, f"=D{rn}-C{rn}")
            ws.cell(rn, 6, f"=IF(C${yr_tot}>0,C{rn}/C${yr_tot},0)")
            if i % 2 == 0:
                style_row(ws, rn, 6, bg=ZEBRA)
            ws.cell(rn, 1).alignment = Alignment(horizontal="center")
            ws.cell(rn, 1).font = Font(name="Calibri", size=10, bold=True)
            ws.cell(rn, 2).number_format = int_fmt
            for c in (3, 4, 5): ws.cell(rn, c).number_format = curr_fmt
            ws.cell(rn, 6).number_format = pct_fmt
        ws.cell(yr_tot, 1, "TOTAL")
        ws.cell(yr_tot, 2, f"=SUM(B{yr_first}:B{yr_tot-1})")
        ws.cell(yr_tot, 3, f"=SUM(C{yr_first}:C{yr_tot-1})")
        ws.cell(yr_tot, 4, f"=SUM(D{yr_first}:D{yr_tot-1})")
        ws.cell(yr_tot, 5, f"=D{yr_tot}-C{yr_tot}")
        ws.cell(yr_tot, 6, f"=SUM(F{yr_first}:F{yr_tot-1})")
        style_row(ws, yr_tot, 6, bg=TOT_BG, bold=True, border=BORDER_TOT)
        ws.cell(yr_tot, 1).alignment = Alignment(horizontal="center")
        ws.cell(yr_tot, 2).number_format = int_fmt
        for c in (3, 4, 5): ws.cell(yr_tot, c).number_format = curr_fmt
        ws.cell(yr_tot, 6).number_format = pct_fmt

        # Category table
        ws.cell(cat_sec, 1, "CATEGORY BREAKDOWN")
        style_row(ws, cat_sec, 6, bg=SEC_BG, fg=NAVY, bold=True, size=11, height=24)
        for ci, h in enumerate(["Category", "Transactions", f"Total Debits ({curr_sym})", f"Total Credits ({curr_sym})", f"Net Impact ({curr_sym})", "Share of Debits"], 1):
            ws.cell(cat_hdr, ci, h)
        style_row(ws, cat_hdr, 6, bg=NAVY, fg="FFFFFF", bold=True, align="center", wrap=True, height=26)
        for i, cat in enumerate(sub_cats):
            rn = cat_first + i
            ws.cell(rn, 1, cat)
            ws.cell(rn, 2, f"=COUNTIF({RG},A{rn})")
            ws.cell(rn, 3, f"=SUMIF({RG},A{rn},{RJ})")
            ws.cell(rn, 4, f"=SUMIF({RG},A{rn},{RK})")
            ws.cell(rn, 5, f"=D{rn}-C{rn}")
            ws.cell(rn, 6, f"=IF(C${cat_tot}>0,C{rn}/C${cat_tot},0)")
            if i % 2 == 0:
                style_row(ws, rn, 6, bg=ZEBRA)
            ws.cell(rn, 2).number_format = int_fmt
            for c in (3, 4, 5): ws.cell(rn, c).number_format = curr_fmt
            ws.cell(rn, 6).number_format = pct_fmt
        ws.cell(cat_tot, 1, "TOTAL")
        ws.cell(cat_tot, 2, f"=SUM(B{cat_first}:B{cat_tot-1})")
        ws.cell(cat_tot, 3, f"=SUM(C{cat_first}:C{cat_tot-1})")
        ws.cell(cat_tot, 4, f"=SUM(D{cat_first}:D{cat_tot-1})")
        ws.cell(cat_tot, 5, f"=D{cat_tot}-C{cat_tot}")
        ws.cell(cat_tot, 6, f"=SUM(F{cat_first}:F{cat_tot-1})")
        style_row(ws, cat_tot, 6, bg=TOT_BG, bold=True, border=BORDER_TOT)
        ws.cell(cat_tot, 2).number_format = int_fmt
        for c in (3, 4, 5): ws.cell(cat_tot, c).number_format = curr_fmt
        ws.cell(cat_tot, 6).number_format = pct_fmt

        # Itemized Transactions
        ws.cell(tx_sec, 1, "ITEMIZED TRANSACTIONS")
        style_row(ws, tx_sec, 14, bg=SEC_BG, fg=NAVY, bold=True, size=11, height=24)
        tx_headers = [
            "Tx Date", "Post / Value Date", "Year", "Month", "Channel / Card", "Cardholder",
            "Category", "Description", "Foreign Currency",
            f"Debit / Outflow ({curr_sym})", f"Credit / Inflow ({curr_sym})", f"Net Impact ({curr_sym})",
            f"Running Balance ({curr_sym})", "Source File"
        ]
        for ci, h in enumerate(tx_headers, 1):
            ws.cell(tx_hdr, ci, h)
        style_row(ws, tx_hdr, 14, bg=NAVY, fg="FFFFFF", bold=True, align="center", wrap=True, height=28)

        for i, r in enumerate(rows):
            rn = tx_start + i
            vals = [
                r["tx_date"],
                r.get("post_date", r["tx_date"]),
                int(r["tx_date"][:4]),
                r["tx_date"][:7],
                r["channel"],
                r.get("cardholder", ""),
                r["category"],
                r["description"],
                r.get("foreign_info", ""),
                round(float(r["debit"]), 2),
                round(float(r["credit"]), 2),
                f"=K{rn}-J{rn}",
                round(float(r["balance"]), 2) if r.get("balance") is not None else None,
                r.get("source_file", ""),
            ]
            for ci, v in enumerate(vals, 1):
                ws.cell(rn, ci, v)
            for c in (1, 2, 3, 4):
                ws.cell(rn, c).alignment = Alignment(horizontal="center")
            for c in (10, 11, 12, 13):
                ws.cell(rn, c).number_format = curr_fmt

        set_col_widths(ws, [28, 15, 16, 16, 18, 22, 26, 46, 16, 16, 16, 15, 16, 42])

    # Add Account-level tabs (Checking, Card Account if multiple Scotia cards, Savings, Investing)
    if "Checking" in accounts_by_type:
        rows = accounts_by_type["Checking"]
        has_embedded_cards = any(r.get("card_id") for r in rows)
        multi_ch = len({r["channel"] for r in rows}) > 1
        add_breakdown_tab(
            "Checking (All)" if has_embedded_cards else "Checking",
            f"{bank.upper()} CHECKING ACCOUNT" + ("" if multi_ch else f" — {rows[0]['account_name']}"),
            f"{len(rows):,} Transactions ({min(r['tx_date'] for r in rows)} to {max(r['tx_date'] for r in rows)})",
            rows,
            include_channel_table=(has_embedded_cards or multi_ch),
        )

    if "Card" in accounts_by_type:
        rows = accounts_by_type["Card"]
        add_breakdown_tab(
            "Card Account",
            f"{bank.upper()} CARD ACCOUNT (ALL CARDS COMBINED)",
            f"{len(rows):,} Transactions ({min(r['tx_date'] for r in rows)} to {max(r['tx_date'] for r in rows)})",
            rows,
            include_channel_table=True,
        )

    for atype, rows in accounts_by_type.items():
        if atype not in ("Checking", "Card"):
            multi_ch = len({r["channel"] for r in rows}) > 1
            add_breakdown_tab(
                atype,
                f"{bank.upper()} {atype.upper()}" + ("" if multi_ch else f" — {rows[0]['account_name']}"),
                f"{len(rows):,} Transactions ({min(r['tx_date'] for r in rows)} to {max(r['tx_date'] for r in rows)})",
                rows,
                include_channel_table=multi_ch,
            )

    # Add Dedicated Card Tabs (one per unique card!)
    card_channels = [ch for ch in channels_seen if ch.startswith("Card")]
    for ch in card_channels:
        crows = [r for r in txs if r["channel"] == ch]
        holder = crows[0].get("cardholder", "")
        add_breakdown_tab(
            ch,
            f"{bank.upper()} — {ch}" + (f" ({holder})" if holder and holder != "ACCOUNT HOLDER" else ""),
            f"{len(crows):,} Transactions ({min(r['tx_date'] for r in crows)} to {max(r['tx_date'] for r in crows)})",
            crows,
            include_channel_table=False,
        )

    # =========================================================================
    # 4. RECONCILIATION AUDIT TAB
    # =========================================================================
    ws_rec = wb.create_sheet(title=safe_tab_name("Reconciliation", used_tabs))
    rec_hdr = [
        "Status", "Account Name", "Account Type", "Period Start", "Period End",
        "Tx Count", f"Opening Balance ({curr_sym})", f"PDF Debits ({curr_sym})", f"PDF Credits ({curr_sym})",
        f"Closing Balance ({curr_sym})", "Source Mode", "Source File", "Issues / Notes"
    ]
    ws_rec.append(rec_hdr)
    style_row(ws_rec, 1, len(rec_hdr), bg=NAVY, fg="FFFFFF", bold=True, align="center", wrap=True, height=28)

    sorted_metas = sorted(metas, key=lambda m: (m["account_name"], m.get("period_start", ""), m.get("source_file", "")))
    prev_by_acct = {}
    for idx, m in enumerate(sorted_metas, start=2):
        acc = m["account_name"]
        notes = list(m.get("issues") or [])
        if acc in prev_by_acct and prev_by_acct[acc].get("new_bal") is not None and m.get("prev_bal") is not None:
            gap = round(m["prev_bal"] - prev_by_acct[acc]["new_bal"], 2)
            if abs(gap) > 0.015:
                notes.append(f"Chain gap vs prior close ({prev_by_acct[acc]['period_end']}): {gap:+,.2f}")
        prev_by_acct[acc] = m

        if m.get("issues"):
            status = "REVIEW"
        elif notes:
            status = "GAP NOTE"
        else:
            status = "OK"

        ws_rec.append([
            status,
            m["account_name"],
            m["account_type"],
            m.get("period_start", ""),
            m.get("period_end", ""),
            m.get("tx_count", 0),
            m.get("prev_bal"),
            m.get("tot_deb"),
            m.get("tot_cred"),
            m.get("new_bal"),
            m.get("source_mode", "digital"),
            m.get("source_file", ""),
            " | ".join(notes),
        ])
        st_cell = ws_rec.cell(idx, 1)
        st_cell.alignment = Alignment(horizontal="center")
        if status == "OK":
            st_cell.fill = PatternFill("solid", fgColor=OK_BG)
            st_cell.font = Font(name="Calibri", size=10, bold=True, color=OK_FG)
        elif status == "GAP NOTE":
            st_cell.fill = PatternFill("solid", fgColor=WARN_BG)
            st_cell.font = Font(name="Calibri", size=10, bold=True, color=WARN_FG)
        else:
            st_cell.fill = PatternFill("solid", fgColor=ERR_BG)
            st_cell.font = Font(name="Calibri", size=10, bold=True, color=ERR_FG)
        for c in (4, 5, 11):
            ws_rec.cell(idx, c).alignment = Alignment(horizontal="center")
        ws_rec.cell(idx, 6).number_format = int_fmt
        for c in (7, 8, 9, 10):
            ws_rec.cell(idx, c).number_format = curr_fmt

    ws_rec.freeze_panes = "A2"
    ws_rec.auto_filter.ref = f"A1:M{len(sorted_metas)+1}"
    set_col_widths(ws_rec, [12, 30, 14, 13, 13, 10, 16, 15, 15, 16, 13, 42, 55])

    wb.save(out_xlsx)
    return out_xlsx
