"""
Banque Scotia (Canada, CAD) offline statement parser.

Supports:
  - Checking statements
  - Credit Card statements (both unmasked legacy and masked modern formats,
    duplex even/odd page shifts, multi-cardholders, and foreign-currency lines).
Reconciles every statement to $0.00 against PDF summary totals and balances.
"""

import re
from datetime import date
import pymupdf

FR_MONTHS = {
    "jan": 1, "janv": 1, "janvier": 1,
    "fév": 2, "fev": 2, "févr": 2, "fevr": 2, "février": 2, "fevrier": 2,
    "mar": 3, "mars": 3,
    "avr": 4, "avril": 4,
    "mai": 5,
    "jui": 6, "jun": 6, "juin": 6,
    "jul": 7, "juil": 7, "juillet": 7,
    "aoû": 8, "aou": 8, "août": 8, "aout": 8,
    "sep": 9, "sept": 9, "septembre": 9,
    "oct": 10, "octobre": 10,
    "nov": 11, "novembre": 11,
    "déc": 12, "dec": 12, "décembre": 12, "decembre": 12,
}


def parse_fr_month(m_str: str) -> int:
    k = m_str.lower().strip().rstrip(".")
    if k in FR_MONTHS:
        return FR_MONTHS[k]
    raise ValueError(f"Unknown French month: {m_str!r}")


def parse_fr_amount(s: str):
    if not s:
        return None
    s = s.strip().replace("\u00a0", " ").replace("$", "").strip()
    is_cr = False
    if s.endswith("CR"):
        is_cr = True
        s = s[:-2].strip()
    s = s.replace(" ", "").replace(",", ".")
    val = float(s)
    if is_cr:
        val = -abs(val)
    return round(val, 2)


def parse_full_fr_date(d_str: str) -> date:
    m = re.match(r"(\d{1,2})\s+([a-zA-Zéèêëàâîïôùûç\.]+)\s+(\d{4})", d_str.strip())
    if not m:
        raise ValueError(f"Cannot parse full date: {d_str!r}")
    return date(int(m.group(3)), parse_fr_month(m.group(2)), int(m.group(1)))


def resolve_day_month(day_str: str, mon_str: str, start_date: date, end_date: date) -> date:
    day = int(day_str)
    mon = parse_fr_month(mon_str)
    candidates = sorted({start_date.year, end_date.year, start_date.year - 1, end_date.year + 1})
    best, best_dist = None, 999999
    for y in candidates:
        try:
            d = date(y, mon, day)
        except ValueError:
            continue
        if start_date <= d <= end_date:
            return d
        dist = (start_date - d).days if d < start_date else (d - end_date).days + 100
        if dist < best_dist:
            best_dist, best = dist, d
    return best


def page_lines_by_y(page, y_tol: float = 2.5, x_min: float = 0, x_max: float = 9999):
    words = [w for w in page.get_text("words") if x_min <= w[0] <= x_max]
    words.sort(key=lambda w: (round(w[1] / y_tol), w[0]))
    lines, cur, cur_y = [], [], None
    for w in words:
        if cur_y is None or abs(w[1] - cur_y) <= y_tol:
            cur.append(w)
            if cur_y is None:
                cur_y = w[1]
        else:
            cur.sort(key=lambda x: x[0])
            lines.append((cur_y, " ".join(x[4] for x in cur), cur))
            cur, cur_y = [w], w[1]
    if cur:
        cur.sort(key=lambda x: x[0])
        lines.append((cur_y, " ".join(x[4] for x in cur), cur))
    return lines


def clean_desc_and_foreign(desc: str, foreign: str):
    desc = re.sub(r"\s+", " ", desc).strip()
    foreign = re.sub(r"\s+", " ", foreign).strip()
    m = re.search(r"\b(AMT\s+[\d,\.]+\s+[A-Z ]+)$", desc)
    if m and not foreign:
        foreign = re.sub(r"\s+", " ", m.group(1)).strip()
        desc = desc[:m.start()].strip()
    foreign = foreign.replace("EURO", "EUR")
    return desc, foreign


def detect_scotia_kind(doc) -> str | None:
    """Return 'scotia_card', 'scotia_checking', or None."""
    t0 = ""
    for i in range(min(2, len(doc))):
        t0 += "\n" + doc[i].get_text("text")
    u = t0.upper()
    if "BANQUE SCOTIA" not in u and "SCOTIABANK" not in u and "SBVRFP" not in u and "SBSAV" not in u:
        return None
    if "VISA" in u or "PAIEMENTS/CRÉDITS" in u or "ACHATS/FRAIS" in u or "LIMITE DE CRÉDIT" in u:
        return "scotia_card"
    if "SOLDE D'OUVERTURE" in u or "MOINS TOTAL DES RETRAITS" in u or "ACTIVITÉS DE VOTRE COMPTE" in u:
        return "scotia_checking"
    return None


def normalize_card_last4(raw_card_str: str) -> str:
    digits = re.sub(r"[^0-9]", "", raw_card_str)
    return digits[-4:] if len(digits) >= 4 else raw_card_str.strip()


def parse_scotia_card(pdf_path: str, rel_label: str):
    doc = pymupdf.open(pdf_path)
    p0_lines = page_lines_by_y(doc[0], y_tol=3.0, x_min=55)
    p0_text = "\n".join(txt for _, txt, _ in p0_lines)
    p0_raw = doc[0].get_text("text")

    m_sdate = re.search(r"Date\s+du\s+relevé\s*:?\s*(\d{1,2}\s+[a-zA-Zéèêëàâîïôùûç\.]+\s+\d{4})", p0_text)
    if not m_sdate:
        m_sdate = re.search(r"Date\s+du\s+relevé\s*:?\s*(\d{1,2}\s+[a-zA-Zéèêëàâîïôùûç\.]+\s+\d{4})", p0_raw)
    stmt_date = parse_full_fr_date(m_sdate.group(1)) if m_sdate else None

    m_per = re.search(
        r"(\d{1,2}\s+[a-zA-Zéèêëàâîïôùûç\.]+\s+\d{4})\s*-\s*(\d{1,2}\s+[a-zA-Zéèêëàâîïôùûç\.]+\s+\d{4})",
        p0_text
    )
    if m_per:
        period_start = parse_full_fr_date(m_per.group(1))
        period_end = parse_full_fr_date(m_per.group(2))
    else:
        period_end = stmt_date
        period_start = (
            date(stmt_date.year, stmt_date.month, 1)
            if stmt_date.day > 15
            else date(
                stmt_date.year if stmt_date.month > 1 else stmt_date.year - 1,
                stmt_date.month - 1 if stmt_date.month > 1 else 12,
                1,
            )
        )

    # Detect primary account last4 and primary borrower name dynamically
    m_acc = re.search(r"N°\s*de\s*compte\s*:?\s*([0-9X ]{12,25})", p0_text)
    primary_last4 = normalize_card_last4(m_acc.group(1)) if m_acc else "0000"
    m_borr = re.search(r"Emprunteurs sur ce compte[^\n]*\n\s*(M(?:ME|R|RS|S)?\.?\s+[A-ZÉÈÊËÀÂÎÏÔÙÛÇ ]+)", p0_raw)
    primary_holder = m_borr.group(1).strip() if m_borr else "PRIMARY CARDHOLDER"

    def extract_summary_val(label_regex: str):
        for _, txt, _ in p0_lines:
            m = re.search(label_regex + r"[^\d\-]*([\-]?\d[\d\s]*,\d{2})\s*\$?\s*(CR)?", txt)
            if m:
                return parse_fr_amount(m.group(1) + (" CR" if m.group(2) else ""))
        return None

    prev_bal = extract_summary_val(r"Solde précédent(?:\s+au\s+\d+\s+[a-zA-Zéèêëàâîïôùûç\.]+\s+\d{2,4})?")
    interest_total = extract_summary_val(r"Intérêts\s*\+?")
    payments_credits = extract_summary_val(r"Paiements/Crédits\s*\-?")
    purchases_fees = extract_summary_val(r"Achats/Frais\s*\+?")
    new_bal = extract_summary_val(r"Solde du compte")
    if new_bal is None:
        new_bal = extract_summary_val(r"Nouveau solde\s*['\"]?\s*=?")

    txs = []
    cur_card_last4 = primary_last4
    cur_holder = primary_holder
    cur_card_name = f"Scotia Card *{primary_last4}"
    cur_tx = None

    for pg_idx in range(len(doc)):
        pg = doc[pg_idx]
        all_lines = page_lines_by_y(pg, y_tol=2.5, x_min=0)
        in_ops = False
        ref_x, op_x, rep_x, desc_x, amt_x = 82.0, 103.0, 131.0, 159.0, 310.0

        for _, txt, ws in all_lines:
            if re.search(r"Opérations\s+effectuées", txt, re.I):
                in_ops = True
                continue
            if not in_ops:
                continue

            if "RÉF." in txt and "DONNÉES" in txt and "MONTANT" in txt:
                for w in ws:
                    if w[4].startswith("RÉF"):
                        ref_x = w[0]
                    elif w[4].startswith("OPÉR"):
                        op_x = w[0]
                    elif w[4].startswith("REP"):
                        rep_x = w[0]
                    elif w[4].startswith("DONNÉES"):
                        desc_x = w[0]
                    elif w[4].startswith("MONTANT"):
                        amt_x = w[0]
                continue

            min_valid_x = max(0.0, ref_x - 18.0)
            ws = [w for w in ws if w[0] >= min_valid_x]
            if not ws:
                continue
            txt = " ".join(w[4] for w in ws)

            if re.search(
                r"^(Intérêts portés au compte|Récapitulatif des offres|Selon vos directives|"
                r"Conformément à vos directives|Un solde créditeur|Suite à la page|Temps estimatif)",
                txt,
                re.I,
            ):
                if cur_tx:
                    txs.append(cur_tx)
                    cur_tx = None
                in_ops = False
                continue

            if re.search(
                r"^(Période du relevé|Date du relevé|N° de compte|Page \d+|carte Visa|Banque Scotia|N°\s+DATE|RÉF\.\s+OPÉR)",
                txt,
                re.I,
            ):
                continue

            m_hdr = re.match(r"^(M(?:ME|R|RS|S)?\.?\s+[A-ZÉÈÊËÀÂÎÏÔÙÛÇ\s]+?)\s*-\s*(\d{4}[\dX\s]+)$", txt)
            if m_hdr:
                if cur_tx:
                    txs.append(cur_tx)
                    cur_tx = None
                cur_card_last4 = normalize_card_last4(m_hdr.group(2))
                cur_holder = re.sub(r"\s+", " ", m_hdr.group(1)).strip()
                cur_card_name = f"Scotia Card *{cur_card_last4}"
                continue

            if "TOTAL PARTIEL" in txt:
                if cur_tx:
                    txs.append(cur_tx)
                    cur_tx = None
                continue

            c_ref_lo, c_ref_hi = ref_x - 6, op_x - 3
            c_op_hi = rep_x - 3
            c_rep_hi = desc_x - 3
            c_desc_hi = amt_x - 8
            c_amt_hi = amt_x + 75

            ref_str = " ".join(w[4] for w in ws if c_ref_lo <= w[0] < c_ref_hi).strip()
            op_date_str = " ".join(w[4] for w in ws if c_ref_hi <= w[0] < c_op_hi).strip()
            post_date_str = " ".join(w[4] for w in ws if c_op_hi <= w[0] < c_rep_hi).strip()
            desc_str = " ".join(w[4] for w in ws if c_rep_hi <= w[0] < c_desc_hi).strip()
            amt_str = " ".join(w[4] for w in ws if c_desc_hi <= w[0] < c_amt_hi).strip()

            if re.match(r"^\d{3}$", ref_str) and op_date_str and amt_str:
                if cur_tx:
                    txs.append(cur_tx)
                m_od = re.match(r"(\d{1,2})\s+([a-zA-Zéèêëàâîïôùûç\.]+)", op_date_str)
                m_pd = re.match(r"(\d{1,2})\s+([a-zA-Zéèêëàâîïôùûç\.]+)", post_date_str)
                tx_date = resolve_day_month(m_od.group(1), m_od.group(2), period_start, period_end) if m_od else period_end
                post_date = resolve_day_month(m_pd.group(1), m_pd.group(2), period_start, period_end) if m_pd else tx_date
                amt = parse_fr_amount(amt_str)
                cur_tx = {
                    "bank": "Scotia",
                    "currency": "CAD",
                    "account_type": "Card",
                    "account_name": cur_card_name,
                    "channel": f"Card *{cur_card_last4}",
                    "cardholder": cur_holder,
                    "card_id": cur_card_last4,
                    "statement_date": stmt_date.isoformat() if stmt_date else "",
                    "period_start": period_start.isoformat() if period_start else "",
                    "period_end": period_end.isoformat() if period_end else "",
                    "ref_no": ref_str,
                    "tx_date": tx_date.isoformat(),
                    "post_date": post_date.isoformat(),
                    "description": desc_str,
                    "foreign_info": "",
                    "debit": round(amt, 2) if amt > 0 else 0.0,
                    "credit": round(abs(amt), 2) if amt < 0 else 0.0,
                    "balance": None,
                    "is_bank_fee": False,
                    "source_mode": "digital",
                    "source_file": rel_label,
                }
            elif cur_tx and not ref_str and not op_date_str and not amt_str and desc_str:
                if re.match(r"^AMT\s+[\d\.,]+\s+[A-Z]{3}", desc_str):
                    cur_tx["foreign_info"] = desc_str
                else:
                    cur_tx["description"] = (cur_tx["description"] + " " + desc_str).strip()

        if cur_tx:
            txs.append(cur_tx)
            cur_tx = None

    # Clean descriptions & inline foreign currency
    for t in txs:
        t["description"], t["foreign_info"] = clean_desc_and_foreign(t["description"], t["foreign_info"])

    # If statement charged interest not itemized in numbered operations, add it explicitly
    non_int_debits = round(sum(t["debit"] for t in txs), 2)
    if interest_total and interest_total > 0 and purchases_fees is not None and abs(non_int_debits - purchases_fees) < 0.02:
        txs.append({
            "bank": "Scotia",
            "currency": "CAD",
            "account_type": "Card",
            "account_name": f"Scotia Card *{primary_last4}",
            "channel": f"Card *{primary_last4}",
            "cardholder": primary_holder,
            "card_id": primary_last4,
            "statement_date": stmt_date.isoformat() if stmt_date else "",
            "period_start": period_start.isoformat() if period_start else "",
            "period_end": period_end.isoformat() if period_end else "",
            "ref_no": "INT",
            "tx_date": stmt_date.isoformat() if stmt_date else period_end.isoformat(),
            "post_date": stmt_date.isoformat() if stmt_date else period_end.isoformat(),
            "description": "INTÉRÊTS PORTÉS AU COMPTE (Statement Interest)",
            "foreign_info": "",
            "debit": round(interest_total, 2),
            "credit": 0.0,
            "balance": None,
            "is_bank_fee": True,
            "source_mode": "digital",
            "source_file": rel_label,
        })

    doc.close()

    ext_debits = round(sum(t["debit"] for t in txs if t["ref_no"] != "INT"), 2)
    ext_credits = round(sum(t["credit"] for t in txs), 2)
    issues = []
    if purchases_fees is None or payments_credits is None or prev_bal is None or new_bal is None:
        issues.append(f"Missing summary fields: prev={prev_bal}, pay={payments_credits}, purch={purchases_fees}, new={new_bal}")
    else:
        if abs(ext_debits - purchases_fees) > 0.015:
            issues.append(f"Debits diff: extracted={ext_debits:.2f} vs stmt={purchases_fees:.2f}")
        if abs(ext_credits - abs(payments_credits)) > 0.015:
            issues.append(f"Credits diff: extracted={ext_credits:.2f} vs stmt={abs(payments_credits):.2f}")
        calc_new = round(prev_bal + (interest_total or 0.0) - abs(payments_credits) + purchases_fees, 2)
        if abs(calc_new - new_bal) > 0.015:
            issues.append(f"Balance equation diff: calc={calc_new:.2f} vs stmt={new_bal:.2f}")

    meta = {
        "bank": "Scotia",
        "currency": "CAD",
        "account_type": "Card",
        "account_name": f"Scotia Card *{primary_last4}",
        "period_start": period_start.isoformat() if period_start else "",
        "period_end": period_end.isoformat() if period_end else "",
        "statement_date": stmt_date.isoformat() if stmt_date else "",
        "prev_bal": prev_bal,
        "tot_deb": round((purchases_fees or 0.0) + (interest_total or 0.0), 2) if purchases_fees is not None else None,
        "tot_cred": round(abs(payments_credits), 2) if payments_credits is not None else None,
        "new_bal": new_bal,
        "tx_count": len(txs),
        "source_mode": "digital",
        "source_file": rel_label,
        "issues": issues,
    }
    return txs, meta


def parse_scotia_checking(pdf_path: str, rel_label: str):
    doc = pymupdf.open(pdf_path)
    p0_lines = []
    for p_i in range(min(2, len(doc))):
        p0_lines.extend(page_lines_by_y(doc[p_i], y_tol=3.0, x_min=50, x_max=445))
    p0_text = "\n".join(txt for _, txt, _ in p0_lines)
    p0_full = doc[0].get_text("text")

    m_acc = re.search(r"Numéro de compte\s*:\s*\n?\s*([0-9]{5}\s+[0-9]{5}\s+[0-9]{2})", p0_full)
    acc_no = re.sub(r"\s+", " ", m_acc.group(1)).strip() if m_acc else "UNKNOWN"
    m_holder = re.search(r"\n(M(?:ME|R|RS|S)?\.?\s+[A-ZÉÈÊËÀÂÎÏÔÙÛÇ ]+)\n", p0_full)
    holder = m_holder.group(1).strip() if m_holder else "ACCOUNT HOLDER"

    m_open = re.search(r"Solde d'ouverture au\s+(\d{1,2}\s+[a-zA-Zéèêëàâîïôùûç\.]+\s+\d{4})\s+([\-]?\d[\d\s]*,\d{2})\s*\$", p0_text)
    m_close = re.search(r"Solde de clôture au\s+(\d{1,2}\s+[a-zA-Zéèêëàâîïôùûç\.]+\s+\d{4})\s+([\-]?\d[\d\s]*,\d{2})\s*\$", p0_text)
    m_ret = re.search(r"Moins total des retraits\s+([\-]?\d[\d\s]*,\d{2})\s*\$", p0_text)
    m_dep = re.search(r"Plus total des dépôts\s+([\-]?\d[\d\s]*,\d{2})\s*\$", p0_text)

    period_start = parse_full_fr_date(m_open.group(1)) if m_open else None
    open_bal = parse_fr_amount(m_open.group(2)) if m_open else None
    period_end = parse_full_fr_date(m_close.group(1)) if m_close else None
    close_bal = parse_fr_amount(m_close.group(2)) if m_close else None
    stmt_retraits = parse_fr_amount(m_ret.group(1)) if m_ret else None
    stmt_depots = parse_fr_amount(m_dep.group(1)) if m_dep else None

    txs = []
    cur_tx = None

    for pg_idx in range(len(doc)):
        pg = doc[pg_idx]
        lines = page_lines_by_y(pg, y_tol=2.5, x_min=55, x_max=445)
        in_table = False
        for _, txt, ws in lines:
            if re.search(r"^Date\s+Opérations", txt):
                in_table = True
                continue
            if not in_table:
                continue
            if txt.strip() in ("/...", "----", "|") or re.search(r"^Page \d+ de \d+", txt):
                continue
            if re.search(r"\bSolde d'ouverture\b|\bSolde de clôture\b", txt):
                if cur_tx:
                    txs.append(cur_tx)
                    cur_tx = None
                continue

            date_str = " ".join(w[4] for w in ws if 65 <= w[0] < 108).strip()
            desc_str = " ".join(w[4] for w in ws if 108 <= w[0] < 254).strip()
            ret_str = " ".join(w[4] for w in ws if 254 <= w[0] < 316).strip()
            dep_str = " ".join(w[4] for w in ws if 316 <= w[0] < 380).strip()
            bal_str = " ".join(w[4] for w in ws if 380 <= w[0] < 445).strip()

            m_d = re.match(r"^(\d{1,2})\s+([a-zA-Zéèêëàâîïôùûç\.]+)$", date_str)
            if m_d and (ret_str or dep_str):
                if cur_tx:
                    txs.append(cur_tx)
                tx_date = resolve_day_month(m_d.group(1), m_d.group(2), period_start, period_end)
                ret_val = parse_fr_amount(ret_str) if ret_str else 0.0
                dep_val = parse_fr_amount(dep_str) if dep_str else 0.0
                bal_val = parse_fr_amount(bal_str) if bal_str else None
                cur_tx = {
                    "bank": "Scotia",
                    "currency": "CAD",
                    "account_type": "Checking",
                    "account_name": f"Checking {acc_no}",
                    "channel": f"Checking {acc_no}",
                    "cardholder": holder,
                    "card_id": "",
                    "statement_date": period_end.isoformat() if period_end else "",
                    "period_start": period_start.isoformat() if period_start else "",
                    "period_end": period_end.isoformat() if period_end else "",
                    "ref_no": "",
                    "tx_date": tx_date.isoformat(),
                    "post_date": tx_date.isoformat(),
                    "description": desc_str,
                    "foreign_info": "",
                    "debit": round(ret_val, 2),
                    "credit": round(dep_val, 2),
                    "balance": bal_val,
                    "is_bank_fee": False,
                    "source_mode": "digital",
                    "source_file": rel_label,
                }
            elif cur_tx and not date_str and not bal_str:
                cont_str = " ".join(w[4] for w in ws if 108 <= w[0] < 380).strip()
                if cont_str:
                    cur_tx["description"] = (cur_tx["description"] + " " + cont_str).strip()

        if cur_tx:
            txs.append(cur_tx)
            cur_tx = None

    for t in txs:
        t["description"] = re.sub(r"\s+", " ", t["description"]).strip()

    doc.close()

    sum_ret = round(sum(t["debit"] for t in txs), 2)
    sum_dep = round(sum(t["credit"] for t in txs), 2)
    issues = []
    if open_bal is None or close_bal is None or stmt_retraits is None or stmt_depots is None:
        issues.append(f"Missing summary fields: open={open_bal}, ret={stmt_retraits}, dep={stmt_depots}, close={close_bal}")
    else:
        if abs(sum_ret - stmt_retraits) > 0.015:
            issues.append(f"Withdrawals diff: extracted={sum_ret:.2f} vs stmt={stmt_retraits:.2f}")
        if abs(sum_dep - stmt_depots) > 0.015:
            issues.append(f"Deposits diff: extracted={sum_dep:.2f} vs stmt={stmt_depots:.2f}")
        calc_close = round(open_bal - sum_ret + sum_dep, 2)
        if abs(calc_close - close_bal) > 0.015:
            issues.append(f"Closing balance diff: calc={calc_close:.2f} vs stmt={close_bal:.2f}")
        running = open_bal
        for idx, t in enumerate(txs):
            running = round(running - t["debit"] + t["credit"], 2)
            if t["balance"] is not None and abs(running - t["balance"]) > 0.015:
                issues.append(f"Running balance diff at row {idx} ({t['tx_date']}): calc={running:.2f} vs pdf={t['balance']:.2f}")
                break

    meta = {
        "bank": "Scotia",
        "currency": "CAD",
        "account_type": "Checking",
        "account_name": f"Checking {acc_no}",
        "period_start": period_start.isoformat() if period_start else "",
        "period_end": period_end.isoformat() if period_end else "",
        "statement_date": period_end.isoformat() if period_end else "",
        "prev_bal": open_bal,
        "tot_deb": stmt_retraits,
        "tot_cred": stmt_depots,
        "new_bal": close_bal,
        "tx_count": len(txs),
        "source_mode": "digital",
        "source_file": rel_label,
        "issues": issues,
    }
    return txs, meta
