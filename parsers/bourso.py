import re
import pymupdf


def parse_fr_amount(s: str) -> float | None:
    if not s:
        return None
    s = s.strip().replace("\xa0", "").replace(" ", "")
    m = re.match(r"^([+-]?)(\d{1,3}(?:\.\d{3})*|\d+),(\d{2})$", s)
    if not m:
        return None
    sign = -1.0 if m.group(1) == "-" else 1.0
    val = float(f"{m.group(2).replace('.', '')}.{m.group(3)}")
    return round(sign * val, 2)


def parse_fr_date(s: str) -> str | None:
    m = re.match(r"^(\d{2})/(\d{2})/(\d{4})$", s.strip())
    if not m:
        return None
    return f"{m.group(3)}-{m.group(2)}-{m.group(1)}"


def detect_bourso_kind(doc: pymupdf.Document) -> str | None:
    chars = sum(len(pg.get_text("text").strip()) for pg in doc)
    if chars < 50:
        return None
    full = "\n".join(doc[i].get_text("text") for i in range(min(2, len(doc))))
    u = full.upper()
    if "BOURSOBANK" not in u and "BOURSORAMA" not in u and "BOUSFRPP" not in u:
        return None
    if any(k in u for k in [
        "RECAPITULATIF ANNUEL DES FRAIS", "RÉCAPITULATIF ANNUEL DES FRAIS",
        "IMPRIME FISCAL UNIQUE", "IMPRIMÉ FISCAL UNIQUE", "IFU ",
    ]):
        return "bourso_skip"
    if any(k in u for k in ["EXTRAIT DE VOTRE COMPTE", "MOUVEMENTS EN", "SOLDE AU", "NOUVEAU SOLDE"]):
        return "bourso_digital"
    return None


def page_lines_by_y(page, y_tol: float = 2.5):
    words = page.get_text("words")
    words.sort(key=lambda w: (round(w[1] / y_tol), w[0]))
    lines = []
    for w in words:
        x0, y0, x1, y1, txt = w[0], w[1], w[2], w[3], w[4]
        if lines and abs(lines[-1][0] - y0) <= y_tol:
            lines[-1][1].append((x0, x1, txt))
        else:
            lines.append([y0, [(x0, x1, txt)]])
    out = []
    for y0, ws in lines:
        ws.sort(key=lambda t: t[0])
        out.append((y0, " ".join(t[2] for t in ws), ws))
    return out


def extract_card_id(desc: str) -> str:
    m = re.search(r"\bCARTE\s+\d{2}/\d{2}/\d{2,4}\s+.*?\bCB\*(\d{4})\b", desc, re.I)
    if m:
        return f"*{m.group(1)}"
    m2 = re.search(r"\bCB\*(\d{4})\b", desc, re.I)
    if m2:
        return f"*{m2.group(1)}"
    return ""


def parse_bourso_digital(pdf_path: str, rel_label: str) -> tuple[list[dict], dict]:
    doc = pymupdf.open(pdf_path)
    p0_text = doc[0].get_text("text")

    m_rib = re.search(r"\b(\d{5})\s+(\d{5})\s+(\d{11})\s+(\d{2})\s+([A-Z]{3})\b", p0_text)
    if m_rib:
        acct_num = m_rib.group(3)
        currency = m_rib.group(5)
    else:
        acct_num = "Checking"
        currency = "EUR"

    m_per = re.search(r"du\s+(\d{2}/\d{2}/\d{4})\s+au\s+(\d{2}/\d{2}/\d{4})", p0_text, re.I)
    period_start = parse_fr_date(m_per.group(1)) if m_per else ""
    period_end = parse_fr_date(m_per.group(2)) if m_per else ""

    acct_type = "Checking"
    u0 = p0_text.upper()
    if "LIVRET A" in u0:
        acct_type = "Savings (Livret A)"
    elif "LDDS" in u0 or "LIVRET DE DEVELOPPEMENT" in u0 or "LIVRET DE DÉVELOPPEMENT" in u0:
        acct_type = "Savings (LDDS)"
    elif "COMPTE SUR LIVRET" in u0 or "CSL" in u0:
        acct_type = "Savings (CSL)"

    acct_name = f"BoursoBank {acct_type} {acct_num}"
    base_channel = f"{acct_type} ({acct_num})"

    prev_bal = None
    new_bal = None
    txs = []
    cur_tx = None

    def flush_tx():
        nonlocal cur_tx
        if cur_tx is not None:
            desc = re.sub(r"\s+", " ", cur_tx["description"]).strip()
            cid = extract_card_id(desc)
            cur_tx["description"] = desc
            cur_tx["card_id"] = cid
            cur_tx["channel"] = f"Card {cid}" if cid else base_channel
            txs.append(cur_tx)
        cur_tx = None

    for pg_idx in range(len(doc)):
        lines = page_lines_by_y(doc[pg_idx], y_tol=2.5)
        in_table = False
        x_val, x_deb, x_crd = 370.0, 430.0, 490.0

        for y, txt, ws in lines:
            u = txt.upper()

            if "LIBELL" in u and ("DÉBIT" in u or "DEBIT" in u) and ("CRÉDIT" in u or "CREDIT" in u):
                in_table = True
                for x0, _, w in ws:
                    wu = w.upper()
                    if "VALEUR" in wu:
                        x_val = x0 - 12.0
                    elif "DÉBIT" in wu or "DEBIT" in wu:
                        x_deb = x0 - 18.0
                    elif "CRÉDIT" in wu or "CREDIT" in wu:
                        x_crd = x0 - 20.0
                continue

            if not in_table:
                continue

            if y > 725 or u.startswith("A RÉCEPTION") or u.startswith("A RECEPTION") or u.startswith("MONTANT FRAIS"):
                flush_tx()
                in_table = False
                continue

            if u.startswith("OPÉRATION") or u.startswith("OPERATION"):
                continue

            if "SOLDE AU" in u and prev_bal is None:
                flush_tx()
                amt_words = [(x0, parse_fr_amount(w)) for x0, _, w in ws if parse_fr_amount(w) is not None]
                if amt_words:
                    ax, aval = amt_words[-1]
                    prev_bal = round(-aval if ax < x_crd else aval, 2)
                continue

            if "NOUVEAU SOLDE" in u:
                flush_tx()
                amt_words = [(x0, parse_fr_amount(w)) for x0, _, w in ws if parse_fr_amount(w) is not None]
                if amt_words:
                    ax, aval = amt_words[-1]
                    new_bal = round(-aval if ax < x_crd else aval, 2)
                in_table = False
                continue

            first_x, _, first_w = ws[0]
            tx_date = parse_fr_date(first_w) if first_x < 85.0 else None

            if tx_date:
                flush_tx()
                desc_parts = []
                post_date = tx_date
                debit = 0.0
                credit = 0.0
                for x0, _, w in ws[1:]:
                    if x0 < x_val:
                        desc_parts.append(w)
                    elif x0 < x_deb:
                        pd = parse_fr_date(w)
                        if pd:
                            post_date = pd
                    elif x0 < x_crd:
                        av = parse_fr_amount(w)
                        if av is not None:
                            debit = round(debit + av, 2)
                    else:
                        av = parse_fr_amount(w)
                        if av is not None:
                            credit = round(credit + av, 2)

                cur_tx = {
                    "bank": "BoursoBank",
                    "currency": currency,
                    "account_type": acct_type,
                    "account_name": acct_name,
                    "channel": base_channel,
                    "cardholder": "",
                    "card_id": "",
                    "period_start": period_start,
                    "period_end": period_end,
                    "ref_no": "",
                    "tx_date": tx_date,
                    "post_date": post_date,
                    "description": " ".join(desc_parts),
                    "foreign_info": "",
                    "debit": debit,
                    "credit": credit,
                    "balance": None,
                    "is_bank_fee": False,
                    "source_mode": "digital",
                    "source_file": rel_label,
                }
            elif cur_tx is not None and 85.0 <= first_x < x_val:
                cont = " ".join(w for x0, _, w in ws if x0 < x_val).strip()
                if cont:
                    cur_tx["description"] = (cur_tx["description"] + " | " + cont).strip(" |")

        flush_tx()

    doc.close()

    tot_deb = round(sum(t["debit"] for t in txs), 2)
    tot_cred = round(sum(t["credit"] for t in txs), 2)
    issues = []
    if prev_bal is None or new_bal is None:
        issues.append(f"Missing balance fields: prev={prev_bal}, new={new_bal}")
    else:
        diff = round((prev_bal + tot_cred - tot_deb) - new_bal, 2)
        if abs(diff) > 0.015:
            issues.append(f"Balance equation diff: {diff:+.2f} (prev={prev_bal:.2f}, deb={tot_deb:.2f}, cred={tot_cred:.2f}, new={new_bal:.2f})")

    meta = {
        "bank": "BoursoBank",
        "currency": currency,
        "account_type": acct_type,
        "account_name": acct_name,
        "period_start": period_start,
        "period_end": period_end,
        "prev_bal": prev_bal,
        "tot_deb": tot_deb,
        "tot_cred": tot_cred,
        "new_bal": new_bal,
        "tx_count": len(txs),
        "source_mode": "digital",
        "source_file": rel_label,
        "issues": issues,
    }
    return txs, meta
