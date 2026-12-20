"""
Regrouped Multi-Bank & Multi-Currency EOY FX Workbook Exporter.

Builds an offline, formula-driven `.xlsx` workbook that regroups all imported banks/accounts
and converts every transaction from its original currency to a selectable Base Currency
using that transaction year's End-of-Year (Dec 31) FX rate.

Features an interactive Base Currency dropdown cell ('Regrouped Summary'!$B$3) and an
editable 'FX Rates' tab so switching the Base Currency (CAD / EUR / USD / GBP) or editing
any year's EOY rate recalculates the entire workbook instantly — 100% offline.
"""

from collections import defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from fx import OfflineFXTable, CURRENCY_SYMBOLS
from exporters.excel_exporter import (
    NAVY, SLATE, SEC_BG, ZEBRA, TOT_BG,
    OK_BG, OK_FG, WARN_BG, WARN_FG, ERR_BG, ERR_FG,
    BORDER_TOT, safe_tab_name, style_row, set_col_widths,
)

SELECTOR_BG = "FEF3C7"
SELECTOR_BORDER = Border(
    left=Side(style="medium", color=NAVY),
    right=Side(style="medium", color=NAVY),
    top=Side(style="medium", color=NAVY),
    bottom=Side(style="medium", color=NAVY),
)


def export_regrouped_workbook(
    all_txs: list[dict],
    all_metas: list[dict],
    fx_table: OfflineFXTable,
    base_currency: str,
    out_xlsx: str,
):
    base_ccy = base_currency.upper()
    wb = Workbook()
    ws_sum = wb.active
    ws_sum.title = "Regrouped Summary"
    used_tabs = {"Regrouped Summary"}

    ws_comb = wb.create_sheet(title=safe_tab_name("Regrouped Combined", used_tabs))
    ws_fx = wb.create_sheet(title=safe_tab_name("FX Rates", used_tabs))

    # Neutral accounting format (since user can switch Base Currency dropdown live in B3!)
    # Display clean 2-decimal accounting format + explicit Base Currency code column/headers
    amt_fmt = '#,##0.00;(#,##0.00);"-"'
    fx_fmt = "0.000000"
    anchor_fmt = "0.0000"
    int_fmt = "#,##0"
    pct_fmt = "0.0%"

    # Sort all transactions chronologically across all banks
    txs = sorted(
        all_txs,
        key=lambda r: (
            r["tx_date"],
            r.get("post_date", ""),
            r["bank"],
            r["account_type"],
            r["account_name"],
            r["description"],
        ),
    )

    tx_years = sorted({int(r["tx_date"][:4]) for r in txs if r.get("tx_date")})
    yr_span = f"{tx_years[0]}–{tx_years[-1]}" if tx_years else ""

    # Ensure FX table covers all years in fx_table + all years in transactions
    fx_years = sorted(set(fx_table.eoy_to_cad.keys()) | set(tx_years))
    ccy_list = list(fx_table.currencies)
    for r in txs:
        c = r["currency"].upper()
        if c not in ccy_list:
            ccy_list.append(c)
    if base_ccy not in ccy_list:
        ccy_list.append(base_ccy)
    n_ccy = len(ccy_list)

    # =========================================================================
    # 1. FX RATES TAB (Built first so exact coordinates are known!)
    # =========================================================================
    ws_fx.cell(1, 1, "OFFLINE END-OF-YEAR (DEC 31) FX RATES & CROSS-RATE ENGINE")
    style_row(ws_fx, 1, 2 + 2 * n_ccy, bg=NAVY, fg="FFFFFF", bold=True, size=13, height=28)
    ws_fx.cell(2, 1, "Edit any CAD anchor rate in the left table (or change Base Currency on 'Regrouped Summary'!B3) — all converted tabs recalculate automatically.")
    style_row(ws_fx, 2, 2 + 2 * n_ccy, bg=SLATE, fg="E2E8F0", italic=True, size=10, height=20)

    ws_fx.cell(4, 1, "ANCHOR EOY RATES (CAD PER 1 UNIT ON DEC 31)")
    ws_fx.cell(4, 3 + n_ccy, "EFFECTIVE EOY MULTIPLIER → SELECTED BASE CURRENCY")
    style_row(ws_fx, 4, 2 + 2 * n_ccy, bg=SEC_BG, fg=NAVY, bold=True, size=10, height=23)

    # Row 5 headers:
    # Col A (1): Year
    # Cols 2 .. 1+n_ccy: Anchor CCYs (e.g. B..E for CAD, EUR, USD, GBP)
    # Col 2+n_ccy: Blank spacer
    # Cols 3+n_ccy .. 2+2*n_ccy: Effective multiplier CCYs (e.g. G..J)
    anchor_c0 = 2
    anchor_c1 = 1 + n_ccy
    eff_c0 = 3 + n_ccy
    eff_c1 = 2 + 2 * n_ccy

    anchor_start_l = get_column_letter(anchor_c0)
    anchor_end_l = get_column_letter(anchor_c1)
    eff_start_l = get_column_letter(eff_c0)
    eff_end_l = get_column_letter(eff_c1)

    ws_fx.cell(5, 1, "Year")
    for idx, ccy in enumerate(ccy_list):
        ws_fx.cell(5, anchor_c0 + idx, ccy)
        ws_fx.cell(5, eff_c0 + idx, ccy)
    style_row(ws_fx, 5, eff_c1, bg=NAVY, fg="FFFFFF", bold=True, align="center", height=25)
    ws_fx.cell(5, 2 + n_ccy).fill = PatternFill("solid", fgColor="FFFFFF")

    fx_r0 = 6
    fx_r1 = fx_r0 + len(fx_years) - 1
    for i, yr in enumerate(fx_years):
        rn = fx_r0 + i
        ws_fx.cell(rn, 1, yr).alignment = Alignment(horizontal="center")
        ws_fx.cell(rn, 1).font = Font(name="Calibri", size=10, bold=True)
        near_yr = yr if yr in fx_table.eoy_to_cad else fx_table._nearest_year(yr)
        yr_map = fx_table.eoy_to_cad[near_yr]
        for idx, ccy in enumerate(ccy_list):
            ac = anchor_c0 + idx
            ec = eff_c0 + idx
            ac_l = get_column_letter(ac)
            c_anchor = ws_fx.cell(rn, ac, round(float(yr_map.get(ccy, 1.0)), 6))
            c_anchor.number_format = anchor_fmt
            c_anchor.alignment = Alignment(horizontal="right")
            # Editable cell shading
            c_anchor.fill = PatternFill("solid", fgColor="FFFBEB" if ccy != "CAD" else "F8FAFC")

            # Live formula: =B6 / INDEX($B6:$E6, 1, MATCH('Regrouped Summary'!$B$3, $B$5:$E$5, 0))
            f_eff = (
                f"={ac_l}{rn}/INDEX(${anchor_start_l}{rn}:${anchor_end_l}{rn},1,"
                f"MATCH('Regrouped Summary'!$B$3,${anchor_start_l}$5:${anchor_end_l}$5,0))"
            )
            c_eff = ws_fx.cell(rn, ec, f_eff)
            c_eff.number_format = fx_fmt
            c_eff.alignment = Alignment(horizontal="right")

    widths_fx = [10] + [14] * n_ccy + [4] + [16] * n_ccy
    set_col_widths(ws_fx, widths_fx)

    # =========================================================================
    # 2. REGROUPED COMBINED TAB (All transactions + live EOY FX conversion)
    # =========================================================================
    # Columns (1..20 -> A..T):
    # 1:A Tx Date | 2:B Post Date | 3:C Year | 4:D Month | 5:E Bank | 6:F Account Type |
    # 7:G Account Name | 8:H Bank :: Channel | 9:I Category | 10:J Description |
    # 11:K Orig CCY | 12:L Orig Debit | 13:M Orig Credit | 14:N Orig Net |
    # 15:O Base CCY | 16:P EOY FX Rate | 17:Q Base Debit | 18:R Base Credit | 19:S Base Net |
    # 20:T Source File
    comb_hdr = [
        "Tx Date", "Post / Value Date", "Year", "Month", "Bank", "Account Type",
        "Account Name", "Bank & Channel / Card", "Category", "Description",
        "Orig CCY", "Orig Debit", "Orig Credit", "Orig Net",
        "Base CCY", "EOY FX Rate", "Converted Debit (Base)", "Converted Credit (Base)", "Converted Net (Base)",
        "Source File"
    ]
    ws_comb.append(comb_hdr)
    style_row(ws_comb, 1, len(comb_hdr), bg=NAVY, fg="FFFFFF", bold=True, align="center", wrap=True, height=30)

    fx_matrix_ref = f"'FX Rates'!${eff_start_l}${fx_r0}:${eff_end_l}${fx_r1}"
    fx_years_ref = f"'FX Rates'!$A${fx_r0}:$A${fx_r1}"
    fx_hdr_ref = f"'FX Rates'!${eff_start_l}$5:${eff_end_l}$5"

    for idx, r in enumerate(txs, start=2):
        bank_ch = f"{r['bank']} — {r['channel']}"
        rate_formula = f"=INDEX({fx_matrix_ref},MATCH(C{idx},{fx_years_ref},0),MATCH(K{idx},{fx_hdr_ref},0))"
        ws_comb.append([
            r["tx_date"],
            r.get("post_date", r["tx_date"]),
            int(r["tx_date"][:4]),
            r["tx_date"][:7],
            r["bank"],
            r["account_type"],
            r["account_name"],
            bank_ch,
            r["category"],
            r["description"],
            r["currency"].upper(),
            round(float(r["debit"]), 2),
            round(float(r["credit"]), 2),
            f"=M{idx}-L{idx}",
            "='Regrouped Summary'!$B$3",
            rate_formula,
            f"=ROUND(L{idx}*P{idx},2)",
            f"=ROUND(M{idx}*P{idx},2)",
            f"=R{idx}-Q{idx}",
            r.get("source_file", ""),
        ])
        for c in (1, 2, 3, 4, 11, 15):
            ws_comb.cell(idx, c).alignment = Alignment(horizontal="center")
        for c in (12, 13, 14, 17, 18, 19):
            ws_comb.cell(idx, c).number_format = amt_fmt
        ws_comb.cell(idx, 16).number_format = fx_fmt

    comb_end = len(txs) + 1
    ws_comb.freeze_panes = "A2"
    ws_comb.auto_filter.ref = f"A1:T{comb_end}"
    set_col_widths(ws_comb, [12, 13, 7, 9, 18, 16, 28, 30, 26, 44, 10, 14, 14, 14, 10, 14, 18, 18, 18, 40])

    # =========================================================================
    # 3. REGROUPED SUMMARY TAB (Unified Multi-Bank Dashboard in Base Currency)
    # =========================================================================
    # Combined refs:
    # C=Year, E=Bank, F=AccountType, H=Bank&Channel, I=Category, K=OrigCCY,
    # L=OrigDebit, M=OrigCredit, Q=BaseDebit, R=BaseCredit
    RC_YR = f"'Regrouped Combined'!$C$2:$C${comb_end}"
    RC_BK = f"'Regrouped Combined'!$E$2:$E${comb_end}"
    RC_AT = f"'Regrouped Combined'!$F$2:$F${comb_end}"
    RC_CH = f"'Regrouped Combined'!$H$2:$H${comb_end}"
    RC_CA = f"'Regrouped Combined'!$I$2:$I${comb_end}"
    RC_OD = f"'Regrouped Combined'!$L$2:$L${comb_end}"
    RC_OC = f"'Regrouped Combined'!$M$2:$M${comb_end}"
    RC_BD = f"'Regrouped Combined'!$Q$2:$Q${comb_end}"
    RC_BC = f"'Regrouped Combined'!$R$2:$R${comb_end}"

    banks_seen = sorted({r["bank"] for r in txs})
    ok_cnt = sum(1 for m in all_metas if not m.get("issues"))

    ws_sum.cell(1, 1, f"REGROUPED MULTI-BANK SUMMARY — EOY FX CONVERTED ({yr_span})")
    style_row(ws_sum, 1, 10, bg=NAVY, fg="FFFFFF", bold=True, size=14, height=30)
    ws_sum.cell(2, 1, f"{len(banks_seen)} Bank(s) ({', '.join(banks_seen)}) | {len(all_metas)} Statements ({ok_cnt}/{len(all_metas)} Reconciled) | {len(txs):,} Transactions | Converted at Transaction-Year EOY FX Rate")
    style_row(ws_sum, 2, 10, bg=SLATE, fg="E2E8F0", italic=True, size=10, height=22)

    # Row 3: Interactive Base Currency Selector!
    ws_sum.cell(3, 1, "SELECTED BASE CURRENCY (Dropdown):").font = Font(name="Calibri", size=11, bold=True, color=NAVY)
    ws_sum.cell(3, 1).alignment = Alignment(vertical="center")
    sel_cell = ws_sum.cell(3, 2, base_ccy)
    sel_cell.fill = PatternFill("solid", fgColor=SELECTOR_BG)
    sel_cell.font = Font(name="Calibri", size=12, bold=True, color=NAVY)
    sel_cell.alignment = Alignment(horizontal="center", vertical="center")
    sel_cell.border = SELECTOR_BORDER
    ws_sum.cell(3, 3, "← Switch between CAD, EUR, USD, or GBP (or edit 'FX Rates' tab) to recalculate all converted totals live!").font = Font(name="Calibri", size=9, italic=True, color="334155")
    ws_sum.cell(3, 3).alignment = Alignment(vertical="center")
    ws_sum.row_dimensions[3].height = 26

    dv = DataValidation(type="list", formula1=f'"{",".join(ccy_list)}"', allow_blank=False)
    ws_sum.add_data_validation(dv)
    dv.add(sel_cell)

    # ---- SECTION 1: BREAKDOWN BY BANK ----
    r_cur = 5
    ws_sum.cell(r_cur, 1, "1. REGROUPED BREAKDOWN BY BANK (ORIGINAL vs. EOY-CONVERTED BASE CURRENCY)")
    style_row(ws_sum, r_cur, 10, bg=SEC_BG, fg=NAVY, bold=True, size=11, height=24)
    r_cur += 1
    b_hdr = [
        "Bank", "Orig CCY", "Transactions", "Orig Debits", "Orig Credits",
        "Base CCY", "Converted Debits (Base)", "Converted Credits (Base)", "Converted Net (Base)", "Share of Base Debits"
    ]
    for ci, h in enumerate(b_hdr, 1):
        ws_sum.cell(r_cur, ci, h)
    style_row(ws_sum, r_cur, 10, bg=NAVY, fg="FFFFFF", bold=True, align="center", wrap=True, height=28)

    b_first = r_cur + 1
    b_tot = b_first + len(banks_seen)
    for i, bk in enumerate(banks_seen):
        rn = b_first + i
        bk_ccy = next(r["currency"].upper() for r in txs if r["bank"] == bk)
        ws_sum.cell(rn, 1, bk)
        ws_sum.cell(rn, 2, bk_ccy)
        ws_sum.cell(rn, 3, f"=COUNTIF({RC_BK},A{rn})")
        ws_sum.cell(rn, 4, f"=SUMIF({RC_BK},A{rn},{RC_OD})")
        ws_sum.cell(rn, 5, f"=SUMIF({RC_BK},A{rn},{RC_OC})")
        ws_sum.cell(rn, 6, "=$B$3")
        ws_sum.cell(rn, 7, f"=SUMIF({RC_BK},A{rn},{RC_BD})")
        ws_sum.cell(rn, 8, f"=SUMIF({RC_BK},A{rn},{RC_BC})")
        ws_sum.cell(rn, 9, f"=H{rn}-G{rn}")
        ws_sum.cell(rn, 10, f"=IF(G${b_tot}>0,G{rn}/G${b_tot},0)")
        if i % 2 == 0:
            style_row(ws_sum, rn, 10, bg=ZEBRA)
        for c in (2, 6):
            ws_sum.cell(rn, c).alignment = Alignment(horizontal="center")
        ws_sum.cell(rn, 3).number_format = int_fmt
        for c in (4, 5, 7, 8, 9):
            ws_sum.cell(rn, c).number_format = amt_fmt
        ws_sum.cell(rn, 10).number_format = pct_fmt

    ws_sum.cell(b_tot, 1, "GRAND TOTAL — ALL BANKS REGROUPED")
    ws_sum.cell(b_tot, 2, "Mixed" if len({r["currency"] for r in txs}) > 1 else txs[0]["currency"])
    ws_sum.cell(b_tot, 3, f"=SUM(C{b_first}:C{b_tot-1})")
    ws_sum.cell(b_tot, 4, "")
    ws_sum.cell(b_tot, 5, "")
    ws_sum.cell(b_tot, 6, "=$B$3")
    ws_sum.cell(b_tot, 7, f"=SUM(G{b_first}:G{b_tot-1})")
    ws_sum.cell(b_tot, 8, f"=SUM(H{b_first}:H{b_tot-1})")
    ws_sum.cell(b_tot, 9, f"=H{b_tot}-G{b_tot}")
    ws_sum.cell(b_tot, 10, f"=SUM(J{b_first}:J{b_tot-1})")
    style_row(ws_sum, b_tot, 10, bg=TOT_BG, bold=True, border=BORDER_TOT)
    for c in (2, 6):
        ws_sum.cell(b_tot, c).alignment = Alignment(horizontal="center")
    ws_sum.cell(b_tot, 3).number_format = int_fmt
    for c in (7, 8, 9):
        ws_sum.cell(b_tot, c).number_format = amt_fmt
    ws_sum.cell(b_tot, 10).number_format = pct_fmt

    # ---- SECTION 2: BREAKDOWN BY ACCOUNT / CHANNEL / CARD ----
    bank_channels = []
    seen_bc = set()
    for r in txs:
        bc_lbl = f"{r['bank']} — {r['channel']}"
        if bc_lbl not in seen_bc:
            seen_bc.add(bc_lbl)
            bank_channels.append((bc_lbl, r["bank"], r["account_type"], r["currency"].upper()))
    bank_channels.sort(key=lambda x: (x[1], 0 if "Checking" in x[2] else (1 if "Card" in x[0] else 2), x[0]))

    r_cur = b_tot + 2
    ws_sum.cell(r_cur, 1, "2. REGROUPED BREAKDOWN BY ACCOUNT / CHANNEL / CARD")
    style_row(ws_sum, r_cur, 10, bg=SEC_BG, fg=NAVY, bold=True, size=11, height=24)
    r_cur += 1
    ch_hdr = [
        "Bank & Channel / Card", "Account Type", "Orig CCY", "Transactions", "Orig Debits", "Orig Credits",
        "Converted Debits (Base)", "Converted Credits (Base)", "Converted Net (Base)", "Share of Base Debits"
    ]
    for ci, h in enumerate(ch_hdr, 1):
        ws_sum.cell(r_cur, ci, h)
    style_row(ws_sum, r_cur, 10, bg=NAVY, fg="FFFFFF", bold=True, align="center", wrap=True, height=28)

    ch_first = r_cur + 1
    ch_tot = ch_first + len(bank_channels)
    for i, (bc_lbl, bk, atype, occy) in enumerate(bank_channels):
        rn = ch_first + i
        ws_sum.cell(rn, 1, bc_lbl)
        ws_sum.cell(rn, 2, atype)
        ws_sum.cell(rn, 3, occy)
        ws_sum.cell(rn, 4, f"=COUNTIF({RC_CH},A{rn})")
        ws_sum.cell(rn, 5, f"=SUMIF({RC_CH},A{rn},{RC_OD})")
        ws_sum.cell(rn, 6, f"=SUMIF({RC_CH},A{rn},{RC_OC})")
        ws_sum.cell(rn, 7, f"=SUMIF({RC_CH},A{rn},{RC_BD})")
        ws_sum.cell(rn, 8, f"=SUMIF({RC_CH},A{rn},{RC_BC})")
        ws_sum.cell(rn, 9, f"=H{rn}-G{rn}")
        ws_sum.cell(rn, 10, f"=IF(G${ch_tot}>0,G{rn}/G${ch_tot},0)")
        if i % 2 == 0:
            style_row(ws_sum, rn, 10, bg=ZEBRA)
        ws_sum.cell(rn, 3).alignment = Alignment(horizontal="center")
        ws_sum.cell(rn, 4).number_format = int_fmt
        for c in (5, 6, 7, 8, 9):
            ws_sum.cell(rn, c).number_format = amt_fmt
        ws_sum.cell(rn, 10).number_format = pct_fmt

    ws_sum.cell(ch_tot, 1, "TOTAL ALL ACCOUNTS & CARDS")
    ws_sum.cell(ch_tot, 2, "All")
    ws_sum.cell(ch_tot, 3, "=$B$3")
    ws_sum.cell(ch_tot, 4, f"=SUM(D{ch_first}:D{ch_tot-1})")
    ws_sum.cell(ch_tot, 5, "")
    ws_sum.cell(ch_tot, 6, "")
    ws_sum.cell(ch_tot, 7, f"=SUM(G{ch_first}:G{ch_tot-1})")
    ws_sum.cell(ch_tot, 8, f"=SUM(H{ch_first}:H{ch_tot-1})")
    ws_sum.cell(ch_tot, 9, f"=H{ch_tot}-G{ch_tot}")
    ws_sum.cell(ch_tot, 10, f"=SUM(J{ch_first}:J{ch_tot-1})")
    style_row(ws_sum, ch_tot, 10, bg=TOT_BG, bold=True, border=BORDER_TOT)
    ws_sum.cell(ch_tot, 3).alignment = Alignment(horizontal="center")
    ws_sum.cell(ch_tot, 4).number_format = int_fmt
    for c in (7, 8, 9):
        ws_sum.cell(ch_tot, c).number_format = amt_fmt
    ws_sum.cell(ch_tot, 10).number_format = pct_fmt

    has_investing = any(r["account_type"] == "Investing" for r in txs)

    # ---- SECTION 3: REGROUPED YEARLY BREAKDOWN (WITH APPLIED EOY FX RATES!) ----
    r_cur = ch_tot + 2
    s3_cols = 11 if has_investing else 10
    ws_sum.cell(r_cur, 1, f"3. REGROUPED YEARLY BREAKDOWN IN BASE CURRENCY ({yr_span})")
    style_row(ws_sum, r_cur, s3_cols, bg=SEC_BG, fg=NAVY, bold=True, size=11, height=24)
    r_cur += 1
    yr_hdr = [
        "Year", "1 EUR → Base (EOY)", "1 CAD → Base (EOY)", "Transactions",
        "Checking Debits (Base)", "Card Debits (Base)", "Savings Debits (Base)",
    ]
    if has_investing:
        yr_hdr.append("Investing Debits (Base)")
    yr_hdr.extend(["Combined Debits (Base)", "Combined Credits (Base)", "Combined Net (Base)"])
    for ci, h in enumerate(yr_hdr, 1):
        ws_sum.cell(r_cur, ci, h)
    style_row(ws_sum, r_cur, s3_cols, bg=NAVY, fg="FFFFFF", bold=True, align="center", wrap=True, height=28)

    yr_first = r_cur + 1
    yr_tot = yr_first + len(tx_years)
    s3_comb_d = 9 if has_investing else 8
    s3_comb_c = s3_comb_d + 1
    s3_comb_n = s3_comb_d + 2
    s3_cd_l = get_column_letter(s3_comb_d)
    s3_cc_l = get_column_letter(s3_comb_c)

    for i, yr in enumerate(tx_years):
        rn = yr_first + i
        eur_rate_f = f'=INDEX({fx_matrix_ref},MATCH(A{rn},{fx_years_ref},0),MATCH("EUR",{fx_hdr_ref},0))'
        cad_rate_f = f'=INDEX({fx_matrix_ref},MATCH(A{rn},{fx_years_ref},0),MATCH("CAD",{fx_hdr_ref},0))'
        ws_sum.cell(rn, 1, yr)
        ws_sum.cell(rn, 2, eur_rate_f)
        ws_sum.cell(rn, 3, cad_rate_f)
        ws_sum.cell(rn, 4, f"=COUNTIF({RC_YR},A{rn})")
        ws_sum.cell(rn, 5, f'=SUMIFS({RC_BD},{RC_YR},A{rn},{RC_AT},"Checking")')
        ws_sum.cell(rn, 6, f'=SUMIFS({RC_BD},{RC_YR},A{rn},{RC_AT},"Card")')
        ws_sum.cell(rn, 7, f'=SUMIFS({RC_BD},{RC_YR},A{rn},{RC_AT},"Savings*")')
        if has_investing:
            ws_sum.cell(rn, 8, f'=SUMIFS({RC_BD},{RC_YR},A{rn},{RC_AT},"Investing")')
        ws_sum.cell(rn, s3_comb_d, f"=SUMIF({RC_YR},A{rn},{RC_BD})")
        ws_sum.cell(rn, s3_comb_c, f"=SUMIF({RC_YR},A{rn},{RC_BC})")
        ws_sum.cell(rn, s3_comb_n, f"={s3_cc_l}{rn}-{s3_cd_l}{rn}")
        if i % 2 == 0:
            style_row(ws_sum, rn, s3_cols, bg=ZEBRA)
        ws_sum.cell(rn, 1).alignment = Alignment(horizontal="center")
        ws_sum.cell(rn, 1).font = Font(name="Calibri", size=10, bold=True)
        ws_sum.cell(rn, 2).number_format = fx_fmt
        ws_sum.cell(rn, 3).number_format = fx_fmt
        ws_sum.cell(rn, 4).number_format = int_fmt
        for c in range(5, s3_cols + 1):
            ws_sum.cell(rn, c).number_format = amt_fmt

    ws_sum.cell(yr_tot, 1, "TOTAL")
    ws_sum.cell(yr_tot, 2, "")
    ws_sum.cell(yr_tot, 3, "")
    ws_sum.cell(yr_tot, 4, f"=SUM(D{yr_first}:D{yr_tot-1})")
    for ci in range(5, s3_comb_n):
        cl = get_column_letter(ci)
        ws_sum.cell(yr_tot, ci, f"=SUM({cl}{yr_first}:{cl}{yr_tot-1})")
    ws_sum.cell(yr_tot, s3_comb_n, f"={s3_cc_l}{yr_tot}-{s3_cd_l}{yr_tot}")
    style_row(ws_sum, yr_tot, s3_cols, bg=TOT_BG, bold=True, border=BORDER_TOT)
    ws_sum.cell(yr_tot, 1).alignment = Alignment(horizontal="center")
    ws_sum.cell(yr_tot, 4).number_format = int_fmt
    for c in range(5, s3_cols + 1):
        ws_sum.cell(yr_tot, c).number_format = amt_fmt

    # ---- SECTION 4: REGROUPED CATEGORY BREAKDOWN ----
    categories = sorted({r["category"] for r in txs})
    if "Other" in categories:
        categories = [c for c in categories if c != "Other"] + ["Other"]

    r_cur = yr_tot + 2
    s4_cols = 12 if has_investing else 10
    ws_sum.cell(r_cur, 1, "4. REGROUPED CATEGORY BREAKDOWN (ALL BANKS IN BASE CURRENCY)")
    style_row(ws_sum, r_cur, s4_cols, bg=SEC_BG, fg=NAVY, bold=True, size=11, height=24)
    r_cur += 1
    cat_hdr = [
        "Category", "Transactions", "Checking Debits (Base)", "Checking Credits (Base)",
        "Card Debits (Base)", "Savings Debits (Base)", "Savings Credits (Base)",
    ]
    if has_investing:
        cat_hdr.extend(["Investing Debits (Base)", "Investing Credits (Base)"])
    cat_hdr.extend(["Combined Debits (Base)", "Combined Credits (Base)", "Share of Base Debits"])
    for ci, h in enumerate(cat_hdr, 1):
        ws_sum.cell(r_cur, ci, h)
    style_row(ws_sum, r_cur, s4_cols, bg=NAVY, fg="FFFFFF", bold=True, align="center", wrap=True, height=28)

    cat_first = r_cur + 1
    cat_tot = cat_first + len(categories)
    s4_comb_d = 10 if has_investing else 8
    s4_comb_c = s4_comb_d + 1
    s4_share = s4_comb_d + 2
    s4_cd_l = get_column_letter(s4_comb_d)
    s4_sh_l = get_column_letter(s4_share)

    for i, cat in enumerate(categories):
        rn = cat_first + i
        ws_sum.cell(rn, 1, cat)
        ws_sum.cell(rn, 2, f"=COUNTIF({RC_CA},A{rn})")
        ws_sum.cell(rn, 3, f'=SUMIFS({RC_BD},{RC_CA},A{rn},{RC_AT},"Checking")')
        ws_sum.cell(rn, 4, f'=SUMIFS({RC_BC},{RC_CA},A{rn},{RC_AT},"Checking")')
        ws_sum.cell(rn, 5, f'=SUMIFS({RC_BD},{RC_CA},A{rn},{RC_AT},"Card")')
        ws_sum.cell(rn, 6, f'=SUMIFS({RC_BD},{RC_CA},A{rn},{RC_AT},"Savings*")')
        ws_sum.cell(rn, 7, f'=SUMIFS({RC_BC},{RC_CA},A{rn},{RC_AT},"Savings*")')
        if has_investing:
            ws_sum.cell(rn, 8, f'=SUMIFS({RC_BD},{RC_CA},A{rn},{RC_AT},"Investing")')
            ws_sum.cell(rn, 9, f'=SUMIFS({RC_BC},{RC_CA},A{rn},{RC_AT},"Investing")')
        ws_sum.cell(rn, s4_comb_d, f"=SUMIF({RC_CA},A{rn},{RC_BD})")
        ws_sum.cell(rn, s4_comb_c, f"=SUMIF({RC_CA},A{rn},{RC_BC})")
        ws_sum.cell(rn, s4_share, f"=IF({s4_cd_l}${cat_tot}>0,{s4_cd_l}{rn}/{s4_cd_l}${cat_tot},0)")
        if i % 2 == 0:
            style_row(ws_sum, rn, s4_cols, bg=ZEBRA)
        ws_sum.cell(rn, 2).number_format = int_fmt
        for c in range(3, s4_share):
            ws_sum.cell(rn, c).number_format = amt_fmt
        ws_sum.cell(rn, s4_share).number_format = pct_fmt

    ws_sum.cell(cat_tot, 1, "TOTAL ALL CATEGORIES")
    ws_sum.cell(cat_tot, 2, f"=SUM(B{cat_first}:B{cat_tot-1})")
    for ci in range(3, s4_share):
        cl = get_column_letter(ci)
        ws_sum.cell(cat_tot, ci, f"=SUM({cl}{cat_first}:{cl}{cat_tot-1})")
    ws_sum.cell(cat_tot, s4_share, f"=SUM({s4_sh_l}{cat_first}:{s4_sh_l}{cat_tot-1})")
    style_row(ws_sum, cat_tot, s4_cols, bg=TOT_BG, bold=True, border=BORDER_TOT)
    ws_sum.cell(cat_tot, 2).number_format = int_fmt
    for c in range(3, s4_share):
        ws_sum.cell(cat_tot, c).number_format = amt_fmt
    ws_sum.cell(cat_tot, s4_share).number_format = pct_fmt

    sum_widths = [36, 18, 18, 15, 18, 18, 19, 19, 19, 18]
    if has_investing:
        sum_widths.extend([19, 19])
    set_col_widths(ws_sum, sum_widths)

    # =========================================================================
    # 4. PER-BANK CONVERTED TABS
    # =========================================================================
    for bk in banks_seen:
        brows = [r for r in txs if r["bank"] == bk]
        ws_b = wb.create_sheet(title=safe_tab_name(f"{bk} (FX)", used_tabs))
        b_years = sorted({int(r["tx_date"][:4]) for r in brows})
        b_chs = sorted({r["channel"] for r in brows})

        ws_b.cell(1, 1, f"{bk.upper()} — EOY FX CONVERTED BREAKDOWN")
        style_row(ws_b, 1, 15, bg=NAVY, fg="FFFFFF", bold=True, size=13, height=28)
        ws_b.cell(2, 1, f"{len(brows):,} Transactions ({b_years[0]}–{b_years[-1]}) | Original Currency: {brows[0]['currency']} → Converted to 'Regrouped Summary'!B3 at EOY FX Rates")
        style_row(ws_b, 2, 15, bg=SLATE, fg="E2E8F0", italic=True, size=10, height=20)

        ch_sec = 4
        ch_hdr_r = 5
        ch_f = 6
        ch_t = ch_f + len(b_chs)

        yr_sec = ch_t + 2
        yr_hdr_r = yr_sec + 1
        yr_f = yr_hdr_r + 1
        yr_t = yr_f + len(b_years)

        tx_sec = yr_t + 2
        tx_hdr_r = tx_sec + 1
        tx_f = tx_hdr_r + 1
        tx_e = tx_f + len(brows) - 1

        # Bank sheet tx cols (1..15 -> A..O):
        # A=TxDate, B=PostDate, C=Year, D=Month, E=Channel, F=Category, G=Description,
        # H=OrigCCY, I=OrigDebit, J=OrigCredit, K=BaseCCY, L=EOYRate, M=BaseDebit, N=BaseCredit, O=BaseNet
        BC_YR = f"$C${tx_f}:$C${tx_e}"
        BC_CH = f"$E${tx_f}:$E${tx_e}"
        BC_OD = f"$I${tx_f}:$I${tx_e}"
        BC_OC = f"$J${tx_f}:$J${tx_e}"
        BC_BD = f"$M${tx_f}:$M${tx_e}"
        BC_BC = f"$N${tx_f}:$N${tx_e}"

        # Channel breakdown
        ws_b.cell(ch_sec, 1, "CHANNEL / CARD BREAKDOWN (ORIGINAL vs. BASE CURRENCY)")
        style_row(ws_b, ch_sec, 8, bg=SEC_BG, fg=NAVY, bold=True, size=11, height=24)
        for ci, h in enumerate(["Channel / Card", "Transactions", "Orig Debits", "Orig Credits", "Base CCY", "Converted Debits", "Converted Credits", "Converted Net"], 1):
            ws_b.cell(ch_hdr_r, ci, h)
        style_row(ws_b, ch_hdr_r, 8, bg=NAVY, fg="FFFFFF", bold=True, align="center", wrap=True, height=26)
        for i, ch in enumerate(b_chs):
            rn = ch_f + i
            ws_b.cell(rn, 1, ch)
            ws_b.cell(rn, 2, f"=COUNTIF({BC_CH},A{rn})").number_format = int_fmt
            ws_b.cell(rn, 3, f"=SUMIF({BC_CH},A{rn},{BC_OD})").number_format = amt_fmt
            ws_b.cell(rn, 4, f"=SUMIF({BC_CH},A{rn},{BC_OC})").number_format = amt_fmt
            ws_b.cell(rn, 5, "='Regrouped Summary'!$B$3").alignment = Alignment(horizontal="center")
            ws_b.cell(rn, 6, f"=SUMIF({BC_CH},A{rn},{BC_BD})").number_format = amt_fmt
            ws_b.cell(rn, 7, f"=SUMIF({BC_CH},A{rn},{BC_BC})").number_format = amt_fmt
            ws_b.cell(rn, 8, f"=G{rn}-F{rn}").number_format = amt_fmt
        ws_b.cell(ch_t, 1, "TOTAL")
        ws_b.cell(ch_t, 2, f"=SUM(B{ch_f}:B{ch_t-1})").number_format = int_fmt
        ws_b.cell(ch_t, 3, f"=SUM(C{ch_f}:C{ch_t-1})").number_format = amt_fmt
        ws_b.cell(ch_t, 4, f"=SUM(D{ch_f}:D{ch_t-1})").number_format = amt_fmt
        ws_b.cell(ch_t, 5, "='Regrouped Summary'!$B$3").alignment = Alignment(horizontal="center")
        ws_b.cell(ch_t, 6, f"=SUM(F{ch_f}:F{ch_t-1})").number_format = amt_fmt
        ws_b.cell(ch_t, 7, f"=SUM(G{ch_f}:G{ch_t-1})").number_format = amt_fmt
        ws_b.cell(ch_t, 8, f"=G{ch_t}-F{ch_t}").number_format = amt_fmt
        style_row(ws_b, ch_t, 8, bg=TOT_BG, bold=True, border=BORDER_TOT)
        ws_b.cell(ch_t, 2).number_format = int_fmt
        for c in (3, 4, 6, 7, 8):
            ws_b.cell(ch_t, c).number_format = amt_fmt

        # Yearly breakdown
        ws_b.cell(yr_sec, 1, "YEARLY BREAKDOWN (WITH APPLIED EOY FX RATE)")
        style_row(ws_b, yr_sec, 8, bg=SEC_BG, fg=NAVY, bold=True, size=11, height=24)
        occy_bank = brows[0]["currency"].upper()
        for ci, h in enumerate(["Year", "Transactions", f"Orig Debits ({occy_bank})", f"Orig Credits ({occy_bank})", "EOY FX Rate", "Converted Debits", "Converted Credits", "Converted Net"], 1):
            ws_b.cell(yr_hdr_r, ci, h)
        style_row(ws_b, yr_hdr_r, 8, bg=NAVY, fg="FFFFFF", bold=True, align="center", wrap=True, height=26)
        for i, yr in enumerate(b_years):
            rn = yr_f + i
            rf = f'=INDEX({fx_matrix_ref},MATCH(A{rn},{fx_years_ref},0),MATCH("{occy_bank}",{fx_hdr_ref},0))'
            ws_b.cell(rn, 1, yr).alignment = Alignment(horizontal="center")
            ws_b.cell(rn, 2, f"=COUNTIF({BC_YR},A{rn})").number_format = int_fmt
            ws_b.cell(rn, 3, f"=SUMIF({BC_YR},A{rn},{BC_OD})").number_format = amt_fmt
            ws_b.cell(rn, 4, f"=SUMIF({BC_YR},A{rn},{BC_OC})").number_format = amt_fmt
            ws_b.cell(rn, 5, rf).number_format = fx_fmt
            ws_b.cell(rn, 6, f"=SUMIF({BC_YR},A{rn},{BC_BD})").number_format = amt_fmt
            ws_b.cell(rn, 7, f"=SUMIF({BC_YR},A{rn},{BC_BC})").number_format = amt_fmt
            ws_b.cell(rn, 8, f"=G{rn}-F{rn}").number_format = amt_fmt
        ws_b.cell(yr_t, 1, "TOTAL").alignment = Alignment(horizontal="center")
        ws_b.cell(yr_t, 2, f"=SUM(B{yr_f}:B{yr_t-1})")
        ws_b.cell(yr_t, 3, f"=SUM(C{yr_f}:C{yr_t-1})")
        ws_b.cell(yr_t, 4, f"=SUM(D{yr_f}:D{yr_t-1})")
        ws_b.cell(yr_t, 5, "")
        ws_b.cell(yr_t, 6, f"=SUM(F{yr_f}:F{yr_t-1})")
        ws_b.cell(yr_t, 7, f"=SUM(G{yr_f}:G{yr_t-1})")
        ws_b.cell(yr_t, 8, f"=G{yr_t}-F{yr_t}")
        style_row(ws_b, yr_t, 8, bg=TOT_BG, bold=True, border=BORDER_TOT)
        ws_b.cell(yr_t, 2).number_format = int_fmt
        for c in (3, 4, 6, 7, 8):
            ws_b.cell(yr_t, c).number_format = amt_fmt

        # Itemized transactions
        ws_b.cell(tx_sec, 1, "ITEMIZED TRANSACTIONS (ORIGINAL & EOY-CONVERTED)")
        style_row(ws_b, tx_sec, 15, bg=SEC_BG, fg=NAVY, bold=True, size=11, height=24)
        for ci, h in enumerate([
            "Tx Date", "Post Date", "Year", "Month", "Channel / Card", "Category", "Description",
            "Orig CCY", "Orig Debit", "Orig Credit", "Base CCY", "EOY FX Rate",
            "Converted Debit", "Converted Credit", "Converted Net"
        ], 1):
            ws_b.cell(tx_hdr_r, ci, h)
        style_row(ws_b, tx_hdr_r, 15, bg=NAVY, fg="FFFFFF", bold=True, align="center", wrap=True, height=28)

        for i, r in enumerate(brows):
            rn = tx_f + i
            rf = f"=INDEX({fx_matrix_ref},MATCH(C{rn},{fx_years_ref},0),MATCH(H{rn},{fx_hdr_ref},0))"
            row_vals = [
                r["tx_date"], r.get("post_date", r["tx_date"]), int(r["tx_date"][:4]), r["tx_date"][:7],
                r["channel"], r["category"], r["description"],
                r["currency"].upper(), round(float(r["debit"]), 2), round(float(r["credit"]), 2),
                "='Regrouped Summary'!$B$3", rf,
                f"=ROUND(I{rn}*L{rn},2)", f"=ROUND(J{rn}*L{rn},2)", f"=N{rn}-M{rn}",
            ]
            for ci, v in enumerate(row_vals, 1):
                ws_b.cell(rn, ci, v)
            for c in (1, 2, 3, 4, 8, 11):
                ws_b.cell(rn, c).alignment = Alignment(horizontal="center")
            for c in (9, 10, 13, 14, 15):
                ws_b.cell(rn, c).number_format = amt_fmt
            ws_b.cell(rn, 12).number_format = fx_fmt

        set_col_widths(ws_b, [24, 14, 15, 15, 18, 24, 44, 15, 15, 15, 10, 14, 17, 17, 17])

    # =========================================================================
    # 5. UNIFIED RECONCILIATION TAB
    # =========================================================================
    ws_rec = wb.create_sheet(title=safe_tab_name("Reconciliation", used_tabs))
    rec_hdr = [
        "Status", "Bank", "Orig CCY", "Account Name", "Account Type", "Period Start", "Period End",
        "Tx Count", "Opening Balance", "PDF Debits", "PDF Credits", "Closing Balance", "Source Mode", "Source File", "Issues / Notes"
    ]
    ws_rec.append(rec_hdr)
    style_row(ws_rec, 1, len(rec_hdr), bg=NAVY, fg="FFFFFF", bold=True, align="center", wrap=True, height=28)

    sorted_metas = sorted(all_metas, key=lambda m: (m["bank"], m["account_name"], m["currency"], m.get("period_start", "")))
    prev_by_acct = {}
    for idx, m in enumerate(sorted_metas, start=2):
        ak = (m["bank"], m["account_name"], m["currency"])
        notes = list(m.get("issues") or [])
        if ak in prev_by_acct and prev_by_acct[ak].get("new_bal") is not None and m.get("prev_bal") is not None:
            gap = round(m["prev_bal"] - prev_by_acct[ak]["new_bal"], 2)
            if abs(gap) > 0.015:
                notes.append(f"Chain gap vs prior close ({prev_by_acct[ak]['period_end']}): {gap:+,.2f}")
        prev_by_acct[ak] = m

        status = "REVIEW" if m.get("issues") else ("GAP NOTE" if notes else "OK")
        ws_rec.append([
            status, m["bank"], m["currency"], m["account_name"], m["account_type"],
            m.get("period_start", ""), m.get("period_end", ""), m.get("tx_count", 0),
            m.get("prev_bal"), m.get("tot_deb"), m.get("tot_cred"), m.get("new_bal"),
            m.get("source_mode", "digital"), m.get("source_file", ""), " | ".join(notes),
        ])
        sc = ws_rec.cell(idx, 1)
        sc.alignment = Alignment(horizontal="center")
        if status == "OK":
            sc.fill = PatternFill("solid", fgColor=OK_BG)
            sc.font = Font(name="Calibri", size=10, bold=True, color=OK_FG)
        elif status == "GAP NOTE":
            sc.fill = PatternFill("solid", fgColor=WARN_BG)
            sc.font = Font(name="Calibri", size=10, bold=True, color=WARN_FG)
        else:
            sc.fill = PatternFill("solid", fgColor=ERR_BG)
            sc.font = Font(name="Calibri", size=10, bold=True, color=ERR_FG)
        for c in (3, 6, 7, 13):
            ws_rec.cell(idx, c).alignment = Alignment(horizontal="center")
        ws_rec.cell(idx, 8).number_format = int_fmt
        for c in (9, 10, 11, 12):
            ws_rec.cell(idx, c).number_format = amt_fmt

    ws_rec.freeze_panes = "A2"
    ws_rec.auto_filter.ref = f"A1:O{len(sorted_metas)+1}"
    set_col_widths(ws_rec, [12, 18, 9, 30, 16, 13, 13, 10, 16, 15, 15, 16, 13, 40, 55])

    wb.save(out_xlsx)
    return out_xlsx
