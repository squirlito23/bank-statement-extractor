"""
Caisse d'Épargne (France, EUR) offline statement parser.

Supports all 3 digital layout generations (2017–2026+):
  - Gen 1 (Date | Détail des opérations en euros | Débit | Crédit)
  - Gen 2 (Date | Valeur | Détail des opérations en euros | Débit | Crédit)
  - Gen 3 (DATE D'OPERATION | DATE DE VALEUR | DETAIL DES OPERATIONS | MONTANT EN EUR)
Supports multi-account statements within a single PDF:
  - COMPTE DE DEPOT (Checking)
  - LIV.A EN CPTE (Savings - Livret A)
  - L.JEUNE EN CPTE (Savings - Livret Jeune)
  - LDDS / LDD / PEL / CEL (Savings)
Automatically skips non-statement PDFs (Relevé de frais / Récapitulatif Annuel de Frais,
FGDR deposit guarantee notices, and Courrier pre-notices) to prevent double-counting.
Reconciles every account section to €0.00 against opening and closing balances.
"""

import re
from datetime import date, datetime
import pymupdf


def parse_ce_eur(s: str):
    if not s:
        return None
    s = s.strip().replace("€", "").replace("\u00a0", " ").strip()
    sign = 1.0
    if s.startswith("-"):
        sign = -1.0
        s = s[1:].strip()
    elif s.startswith("+"):
        s = s[1:].strip()
    s = s.replace(" ", "").replace(".", "").replace(",", ".")
    m = re.match(r"^(\d+(?:\.\d{1,2})?)$", s)
    if not m:
        return None
    return round(sign * float(m.group(1)), 2)


def parse_ce_date_full(s: str) -> str | None:
    s = s.strip()
    m4 = re.match(r"^(\d{2})[/\.](\d{2})[/\.](\d{4})$", s)
    if m4:
        return date(int(m4.group(3)), int(m4.group(2)), int(m4.group(1))).isoformat()
    m2 = re.match(r"^(\d{2})[/\.](\d{2})[/\.](\d{2})$", s)
    if m2:
        return date(2000 + int(m2.group(3)), int(m2.group(2)), int(m2.group(1))).isoformat()
    return None


def resolve_ddmm(ddmm: str, p_start_iso: str, fallback_year: int) -> str | None:
    m = re.match(r"^(\d{2})/(\d{2})(?:/(\d{2,4}))?$", ddmm.strip())
    if not m:
        return None
    d, mo, yr_raw = int(m.group(1)), int(m.group(2)), m.group(3)
    if yr_raw:
        y = int(yr_raw) if len(yr_raw) == 4 else 2000 + int(yr_raw)
        return date(y, mo, d).isoformat()
    if p_start_iso:
        ps = date.fromisoformat(p_start_iso)
        # Try ps.year and ps.year + 1 (e.g. statement spanning Dec 2023 to Jan 2024)
        cands = []
        for y in (ps.year, ps.year + 1, fallback_year, ps.year - 1):
            try:
                cd = date(y, mo, d)
                cands.append(cd)
            except ValueError:
                continue
        # Prefer first date >= ps - 5 days and <= ps + 380 days
        for cd in sorted(set(cands)):
            if -5 <= (cd - ps).days <= 380:
                return cd.isoformat()
        if cands:
            return cands[0].isoformat()
    return date(fallback_year, mo, d).isoformat()


def page_lines_by_y(page, y_tol: float = 2.5):
    words = [w for w in page.get_text("words") if w[0] >= 20]
    words.sort(key=lambda w: (round(w[1] / y_tol), w[0]))
    lines, cur, cy = [], [], None
    for w in words:
        if cy is None or abs(w[1] - cy) <= y_tol:
            cur.append(w)
            if cy is None:
                cy = w[1]
        else:
            cur.sort(key=lambda x: x[0])
            lines.append((cy, " ".join(x[4] for x in cur), cur))
            cur, cy = [w], w[1]
    if cur:
        cur.sort(key=lambda x: x[0])
        lines.append((cy, " ".join(x[4] for x in cur), cur))
    return lines


def detect_ce_kind(doc) -> str | None:
    """Return 'ce_skip', 'ce_digital', or None."""
    chars = sum(len(pg.get_text("text").strip()) for pg in doc)
    if chars < 50:
        return None
    full = "\n".join(doc[i].get_text("text") for i in range(min(2, len(doc))))
    u = full.upper()
    if "CAISSE D'EPARGNE" not in u and "CAISSE D’EPARGNE" not in u and "CEPA" not in u:
        return None
    if "FORMULAIRE TYPE CONCERNANT" in u:
        return "ce_skip"
    if any(k in u for k in ["RELEVÉ DE FRAIS", "RELEVE DE FRAIS", "RÉCAPITULATIF ANNUEL DE FRAIS", "RECAPITULATIF ANNUEL DE FRAIS", "DFRA0"]):
        return "ce_skip"
    if "COURRIER" in u and ("PROCHAIN RELEVÉ" in u or "PROCHAIN RELEVE" in u or "REJET DE PRÉLÈVEMENT" in u or "REJET DE PRELEVEMENT" in u):
        return "ce_skip"
    if any(k in u for k in ["SYNTHESE DE VOS COMPTES", "DETAIL DE VOS OPERATIONS", "DÉTAIL DES OPÉRATIONS", "SOLDE PRECEDENT", "SOLDE CREDITEUR", "SOLDE DEBITEUR"]):
        return "ce_digital"
    return None


def classify_ce_account(raw_label: str, acct_num: str):
    u = raw_label.upper()
    if "LIV.A" in u or "LIVRET A" in u:
        return ("Savings (Livret A)", f"CE Livret A {acct_num}", f"Livret A ({acct_num})")
    if "JEUNE" in u:
        return ("Savings (Livret Jeune)", f"CE Livret Jeune {acct_num}", f"Livret Jeune ({acct_num})")
    if "LDD" in u:
        return ("Savings (LDDS)", f"CE LDDS {acct_num}", f"LDDS ({acct_num})")
    if "PEL" in u or "EPARGNE LOGEMENT" in u:
        return ("Savings (PEL)", f"CE PEL {acct_num}", f"PEL ({acct_num})")
    return ("Checking", f"CE Checking {acct_num}", f"Checking ({acct_num})")


def extract_ce_card(desc: str) -> str:
    m = re.search(r"\bCB\s*\*{0,4}\s*(\d{4})\b|\bCARTE\s+(?:X|\*+)(\d{4})\b", desc.upper())
    if m:
        return f"X{m.group(1) or m.group(2)}"
    return ""


def parse_ce_digital(pdf_path: str, rel_label: str) -> list[tuple[list[dict], dict]]:
    """
    Parse a Caisse d'Épargne monthly statement PDF.
    Returns a list of (txs, meta) tuples — one per active account section in the PDF.
    """
    doc = pymupdf.open(pdf_path)
    p0_text = doc[0].get_text("text")

    # Infer fallback year from filename or header date
    m_yr = re.search(r"20\d{2}", rel_label) or re.search(r"/(20\d{2})\b", p0_text)
    fallback_year = int(m_yr.group(0)[-4:]) if m_yr else 2020

    m_holder = re.search(r"\b(MR|MME|MLLE|M\.)\s+([A-ZÉÈÊËÀÂÎÏÔÙÛÇ ]{3,40})", p0_text)
    holder = f"{m_holder.group(1)} {m_holder.group(2).strip()}" if m_holder else "ACCOUNT HOLDER"

    sections = []
    cur_sec = None
    pending_acct = None  # (acct_type, acct_name, base_channel, acct_num)
    in_table = False
    layout = "GEN1"  # GEN1, GEN2, GEN3
    x_val, x_desc, x_deb, x_crd = 142.0, 168.0, 430.0, 505.0
    cur_tx = None

    def flush_tx():
        nonlocal cur_tx
        if cur_tx and cur_sec is not None:
            cur_sec["txs"].append(cur_tx)
        cur_tx = None

    def close_section():
        nonlocal cur_sec, in_table
        flush_tx()
        if cur_sec is not None:
            sections.append(cur_sec)
            cur_sec = None
        in_table = False

    for pg_idx in range(len(doc)):
        lines = page_lines_by_y(doc[pg_idx], y_tol=2.5)
        in_table_on_page = False

        for y, txt, ws in lines:
            u = txt.upper()

            # Stop table parsing at legal/info footers on any page
            if re.search(
                r"^(Vos codes bancaires internationaux|Information réglementaire|Informations réglementaires|"
                r"Les principaux services associés|VOS SERVICES ASSOCIES|Pas d'autorisation de découvert|"
                r"LA CAISSE D'EPARGNE A VOCATION|La Caisse d'Epargne vous informe|Perte ou vol de votre|"
                r"Caisse d'Epargne et de Prévoyance|Direct Ecureuil|Votre Agence\s*:)",
                txt,
                re.I,
            ):
                flush_tx()
                in_table_on_page = False
                continue

            # Detect account section header (exclude SYNTHESE lines with "Solde au" and IBAN lines with "BIC")
            m_acct = re.search(
                r"(COMPTE DE DEPOT|LIV\.A\s+EN\s+CPTE|L\.JEUNE\s+EN\s+CPTE|LDDS?|PEL|CEL)\s*(?:-\s*)?N°\s*(?:\d{5}\s+\d{5}\s+)?(\d{11})\b",
                txt,
                re.I,
            )
            if m_acct and "SOLDE AU" not in u and "BIC" not in u:
                is_suite = "(SUITE)" in u
                acct_num = m_acct.group(2)
                acct_info = classify_ce_account(m_acct.group(1), acct_num)
                if is_suite and cur_sec is not None and cur_sec["acct_num"] == acct_num:
                    # Continuing same account section onto next page!
                    pending_acct = acct_info
                else:
                    if cur_sec is not None and cur_sec.get("new_bal") is not None:
                        close_section()
                    elif cur_sec is not None and cur_sec["acct_num"] != acct_num:
                        close_section()
                    pending_acct = acct_info
                # Note: on Gen 3 page 2, "(suite)" appears BELOW the repeated column header, so keep table open if header already seen!
                if layout == "GEN3" and is_suite and cur_sec is not None:
                    in_table_on_page = True
                continue

            # Detect table header (Gen 1, Gen 2, or Gen 3)
            if re.search(r"\bDate\b.*\bDétail des opérations\b", txt, re.I) and ("Débit" in txt or "Crédit" in txt):
                flush_tx()
                if "Valeur" in txt:
                    layout = "GEN2"
                    x_val, x_desc, x_deb, x_crd = 140.0, 170.0, 430.0, 505.0
                    for w in ws:
                        if w[4] == "Valeur": x_val = w[0] - 5
                        elif w[4] == "Détail": x_desc = w[0] - 6
                        elif w[4] == "Débit": x_deb = w[0] - 38
                        elif w[4] == "Crédit": x_crd = w[0] - 35
                else:
                    layout = "GEN1"
                    x_val, x_desc, x_deb, x_crd = 165.0, 165.0, 430.0, 505.0
                    for w in ws:
                        if w[4] == "Détail": x_desc = w[0] - 6; x_val = x_desc
                        elif w[4] == "Débit": x_deb = w[0] - 38
                        elif w[4] == "Crédit": x_crd = w[0] - 35
                in_table_on_page = True
                if cur_sec is None and pending_acct is not None:
                    cur_sec = {
                        "acct_type": pending_acct[0],
                        "acct_name": pending_acct[1],
                        "base_channel": pending_acct[2],
                        "acct_num": pending_acct[1].split()[-1],
                        "prev_bal": None,
                        "new_bal": None,
                        "p_start": "",
                        "p_end": "",
                        "txs": [],
                    }
                continue

            # Gen 3 header line ("D'OPERATION VALEUR ... EN EUR" or "DETAIL DES OPERATIONS")
            if ("D'OPERATION" in u and "VALEUR" in u) or ("MONTANT" in u and "DATE" in u):
                flush_tx()
                layout = "GEN3"
                x_val, x_desc, x_deb = 110.0, 176.0, 485.0
                in_table_on_page = True
                if cur_sec is None and pending_acct is not None:
                    cur_sec = {
                        "acct_type": pending_acct[0],
                        "acct_name": pending_acct[1],
                        "base_channel": pending_acct[2],
                        "acct_num": pending_acct[1].split()[-1],
                        "prev_bal": None,
                        "new_bal": None,
                        "p_start": "",
                        "p_end": "",
                        "txs": [],
                    }
                continue

            if not in_table_on_page or cur_sec is None:
                continue

            # Skip boilerplate / fee total note / header fragments
            if re.search(r"Les lignes d'opérations correspondant|frais bancaires et cotisations pour un total|Relevé n°\d+ au|\b[A-Z]{2}\d{7}\b", txt, re.I):
                continue
            if u in ("DETAIL DES OPERATIONS", "MONTANT", "EN EUR", "MONTANT EN EUR"):
                continue

            # ---- OPENING / CLOSING BALANCE LINES ----
            # Gen 1 / Gen 2 Opening: "SOLDE PRECEDENT [AU DD/MM/YY]"
            m_sp = re.search(r"^SOLDE\s+PRECEDENT(?:\s+AU\s+(\d{2}/\d{2}/\d{2,4}))?\b", u)
            if m_sp:
                flush_tx()
                cur_sec["p_start"] = (parse_ce_date_full(m_sp.group(1)) if m_sp.group(1) else "") or ""
                deb_s = " ".join(w[4] for w in ws if x_deb <= w[0] < x_crd).strip()
                crd_s = " ".join(w[4] for w in ws if w[0] >= x_crd).strip()
                if crd_s and parse_ce_eur(crd_s) is not None:
                    cur_sec["prev_bal"] = parse_ce_eur(crd_s)
                elif deb_s and parse_ce_eur(deb_s) is not None:
                    cur_sec["prev_bal"] = -abs(parse_ce_eur(deb_s))
                else:
                    cur_sec["prev_bal"] = 0.0
                continue

            # Gen 1 / Gen 2 Closing: "NOUVEAU SOLDE CREDITEUR|DEBITEUR AU DD/MM/YY ..."
            m_ns = re.search(r"NOUVEAU\s+SOLDE\s+(CREDITEUR|DEBITEUR)?\s*AU\s+(\d{2}/\d{2}/\d{2,4})", u)
            if m_ns:
                flush_tx()
                cur_sec["p_end"] = parse_ce_date_full(m_ns.group(2)) or ""
                is_deb_bal = (m_ns.group(1) == "DEBITEUR")
                deb_s = " ".join(w[4] for w in ws if x_deb <= w[0] < x_crd).strip()
                crd_s = " ".join(w[4] for w in ws if w[0] >= x_crd).strip()
                val = parse_ce_eur(crd_s) if crd_s else parse_ce_eur(deb_s)
                if val is not None:
                    cur_sec["new_bal"] = -abs(val) if (is_deb_bal or (deb_s and not crd_s)) else abs(val)
                close_section()
                in_table_on_page = False
                continue

            # Gen 3 Opening OR Closing: "SOLDE CREDITEUR|DEBITEUR AU DD/MM/YYYY + 1 234,56"
            m_s3 = re.search(r"^SOLDE\s+(CREDITEUR|DEBITEUR)\s+AU\s+(\d{2}/\d{2}/\d{4})", u)
            if m_s3:
                flush_tx()
                dt_iso = parse_ce_date_full(m_s3.group(2)) or ""
                amt_s = " ".join(w[4] for w in ws if w[0] >= x_deb).strip()
                val = parse_ce_eur(amt_s)
                if val is not None and m_s3.group(1) == "DEBITEUR":
                    val = -abs(val)
                if cur_sec["prev_bal"] is None:
                    cur_sec["prev_bal"] = val
                    cur_sec["p_start"] = dt_iso
                else:
                    cur_sec["new_bal"] = val
                    cur_sec["p_end"] = dt_iso
                    close_section()
                    in_table_on_page = False
                continue

            # ---- TRANSACTION ROWS ----
            if layout == "GEN3":
                date_s = " ".join(w[4] for w in ws if 35 <= w[0] < x_val).strip()
                val_s = " ".join(w[4] for w in ws if x_val <= w[0] < x_desc).strip()
                desc_s = " ".join(w[4] for w in ws if x_desc <= w[0] < x_deb).strip()
                amt_s = " ".join(w[4] for w in ws if w[0] >= x_deb).strip()

                d_iso = parse_ce_date_full(date_s)
                if d_iso and amt_s and parse_ce_eur(amt_s) is not None:
                    flush_tx()
                    v_iso = parse_ce_date_full(val_s) or d_iso
                    signed_amt = parse_ce_eur(amt_s)
                    is_fee = desc_s.lstrip().startswith("*")
                    clean_d = desc_s.lstrip("* ").strip()
                    cur_tx = {
                        "tx_date": d_iso,
                        "post_date": v_iso,
                        "description": clean_d,
                        "debit": round(abs(signed_amt), 2) if signed_amt < 0 else 0.0,
                        "credit": round(signed_amt, 2) if signed_amt > 0 else 0.0,
                        "is_bank_fee": is_fee,
                    }
                elif cur_tx and not d_iso and not amt_s and desc_s:
                    cur_tx["description"] = (cur_tx["description"] + " " + desc_s).strip()
            else:
                # GEN1 or GEN2
                if layout == "GEN2":
                    date_s = " ".join(w[4] for w in ws if 100 <= w[0] < x_val).strip()
                    val_s = " ".join(w[4] for w in ws if x_val <= w[0] < x_desc).strip()
                else:
                    date_s = " ".join(w[4] for w in ws if 120 <= w[0] < x_desc).strip()
                    val_s = ""
                desc_s = " ".join(w[4] for w in ws if x_desc <= w[0] < x_deb).strip()
                deb_s = " ".join(w[4] for w in ws if x_deb <= w[0] < x_crd).strip()
                crd_s = " ".join(w[4] for w in ws if w[0] >= x_crd).strip()

                d_iso = resolve_ddmm(date_s, cur_sec["p_start"], fallback_year) if re.match(r"^\d{2}/\d{2}(?:/\d{2,4})?$", date_s) else None
                d_val = parse_ce_eur(deb_s) if deb_s else None
                c_val = parse_ce_eur(crd_s) if crd_s else None

                if d_iso and (d_val is not None or c_val is not None):
                    flush_tx()
                    v_iso = resolve_ddmm(val_s, cur_sec["p_start"], fallback_year) if val_s else d_iso
                    is_fee = desc_s.lstrip().startswith("*")
                    clean_d = desc_s.lstrip("* ").strip()
                    cur_tx = {
                        "tx_date": d_iso,
                        "post_date": v_iso or d_iso,
                        "description": clean_d,
                        "debit": round(abs(d_val), 2) if d_val is not None else 0.0,
                        "credit": round(abs(c_val), 2) if c_val is not None else 0.0,
                        "is_bank_fee": is_fee,
                    }
                elif cur_tx and not d_iso and d_val is None and c_val is None and desc_s:
                    if desc_s != "-":
                        cur_tx["description"] = (cur_tx["description"] + " " + desc_s).strip()

    if cur_sec is not None:
        close_section()
    doc.close()

    # Build final (txs, meta) list with €0.00 reconciliation
    results = []
    for sec in sections:
        tx_out = []
        for t in sec["txs"]:
            desc = re.sub(r"\s+", " ", t["description"]).strip()
            cid = extract_ce_card(desc)
            ch = f"Card {cid}" if cid else sec["base_channel"]
            tx_out.append({
                "bank": "Caisse d'Epargne",
                "currency": "EUR",
                "account_type": sec["acct_type"],
                "account_name": sec["acct_name"],
                "channel": ch,
                "cardholder": holder,
                "card_id": cid,
                "statement_date": sec["p_end"],
                "period_start": sec["p_start"],
                "period_end": sec["p_end"],
                "ref_no": "",
                "tx_date": t["tx_date"],
                "post_date": t["post_date"],
                "description": desc,
                "foreign_info": "",
                "debit": t["debit"],
                "credit": t["credit"],
                "balance": None,
                "is_bank_fee": t["is_bank_fee"],
                "source_mode": "digital",
                "source_file": rel_label,
            })

        if not sec["p_start"] and tx_out:
            sec["p_start"] = min(x["tx_date"] for x in tx_out)
            for x in tx_out:
                x["period_start"] = sec["p_start"]
        sum_deb = round(sum(x["debit"] for x in tx_out), 2)
        sum_crd = round(sum(x["credit"] for x in tx_out), 2)
        pb, nb = sec["prev_bal"], sec["new_bal"]
        issues = []
        if pb is None or nb is None:
            issues.append(f"Missing balance: prev={pb}, new={nb}")
        else:
            calc_nb = round(pb - sum_deb + sum_crd, 2)
            if abs(calc_nb - nb) > 0.015:
                issues.append(f"Balance eq diff: {pb:.2f} - {sum_deb:.2f} + {sum_crd:.2f} = {calc_nb:.2f} vs pdf={nb:.2f} (diff={calc_nb-nb:+.2f})")

        meta = {
            "bank": "Caisse d'Epargne",
            "currency": "EUR",
            "account_type": sec["acct_type"],
            "account_name": sec["acct_name"],
            "period_start": sec["p_start"],
            "period_end": sec["p_end"],
            "statement_date": sec["p_end"],
            "prev_bal": pb,
            "tot_deb": sum_deb,
            "tot_cred": sum_crd,
            "new_bal": nb,
            "tx_count": len(tx_out),
            "source_mode": "digital",
            "source_file": rel_label,
            "issues": issues,
        }
        results.append((tx_out, meta))

    return results
