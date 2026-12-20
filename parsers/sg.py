"""
Société Générale (France, EUR) offline statement parser.

Supports:
  - Digital PDFs: Compte de Particulier (Checking) and Livret Développement Durable (LDD)
    with automatic card detection (CARTE X####), automatic skipping of annual fee summaries
    (Récapitulatif Annuel) and tax forms (N°2561), and exact €0.00 reconciliation.
  - Scanned image PDFs: 100% offline RapidOCR fallback (bundled ONNX models, zero network!)
    with header-calibrated slope deskewing, multi-month PDF segmentation, legacy (2011–2013)
    and modern (2014–2016) layouts, and exact €0.00 reconciliation + mismatch flagging.
"""

import re
from datetime import datetime, date
import numpy as np
import pymupdf


def parse_eur(s: str):
    if not s:
        return None
    s = s.strip().replace("*", "").replace("•", "").replace("€", "").replace("\u00a0", " ").strip()
    sign = 1.0
    if s.startswith("-"):
        sign = -1.0
        s = s[1:].strip()
    elif s.startswith("+"):
        s = s[1:].strip()
    s = s.replace(" ", "").replace(".", "").replace(",", ".")
    try:
        return round(sign * float(s), 2)
    except ValueError:
        return None


def parse_eur_ocr(s: str):
    if not s:
        return None
    s = s.strip().replace("*", "").replace("•", "").replace("€", "").replace("F", "").strip()
    s = s.replace("O", "0").replace("o", "0").replace("l", "1").replace("I", "1").replace("S", "5")
    s = re.sub(r"([,\.])\s+(\d{2})\b", r"\1\2", s)
    m = re.search(r"([+\-]?)\s*(\d[\d\s\.,]*[,\.]\d{2})\b", s)
    if not m:
        return None
    sign = -1.0 if m.group(1) == "-" else 1.0
    num = m.group(2).strip()
    dec_idx = len(num) - 3
    int_part = re.sub(r"[^\d]", "", num[:dec_idx])
    frac_part = num[dec_idx + 1:]
    if not int_part or not frac_part.isdigit():
        return None
    return round(sign * float(f"{int_part}.{frac_part}"), 2)


def parse_dmy(s: str) -> str:
    return datetime.strptime(s.strip(), "%d/%m/%Y").date().isoformat()


def parse_date_flex(s: str, p_start: str = None, p_end: str = None):
    s = s.strip().replace(" ", "").replace("O", "0").replace("o", "0").replace("I", "1").replace("l", "1")
    m4 = re.match(r"^(\d{2})[/\-\.](\d{2})[/\-\.](\d{4})$", s)
    if m4:
        try:
            return date(int(m4.group(3)), int(m4.group(2)), int(m4.group(1))).isoformat()
        except ValueError:
            return None
    m2 = re.match(r"^(\d{2})[/\-\.](\d{2})[/\-\.](\d{2})$", s)
    if m2:
        try:
            return date(2000 + int(m2.group(3)), int(m2.group(2)), int(m2.group(1))).isoformat()
        except ValueError:
            return None
    ms = re.match(r"^(\d{2})[/\-\.](\d{2})$", s)
    if ms and p_start and p_end:
        d, mo = int(ms.group(1)), int(ms.group(2))
        y1, y2 = int(p_start[:4]), int(p_end[:4])
        for y in sorted({y1, y2, y1 - 1, y2 + 1}):
            try:
                cand = date(y, mo, d)
            except ValueError:
                continue
            if p_start <= cand.isoformat() <= p_end:
                return cand.isoformat()
        best, best_dist = None, 999999
        end_dt = date.fromisoformat(p_end)
        for y in sorted({y1, y2, y1 - 1, y2 + 1}):
            try:
                cand = date(y, mo, d)
            except ValueError:
                continue
            dist = abs((cand - end_dt).days)
            if dist < best_dist:
                best_dist, best = dist, cand
        if best:
            return best.isoformat()
    return None


def extract_card_id(desc: str) -> str:
    # Handles both spaced ("CARTE X1234") and OCR-merged ("CARTEX1234")
    m = re.search(r"CARTE\s*(X\d{4})", desc.upper())
    return m.group(1) if m else ""


def is_real_sg_bank_fee(desc: str) -> bool:
    u = desc.upper()
    if any(k in u for k in ["VIR RECU", "VIREMENT RECU", "VIR INST", "VIR EUROPEEN", "VIR PERM"]) and "FRAIS SUR VIR" not in u:
        return False
    return any(k in u for k in [
        "COTISATION JAZZ", "JAZZ JEUNE", "COTISATION PACK", "AVANTAGE COMMERCIAL",
        "TENUE DE COMPTE", "FRAIS PAIEMENT", "FRAIS RETRAIT", "FRAIS SUR VIR",
        "FRAIS DE ", "FRAIS D'", "FRAIS TENUE", "INTERETS DEBITEURS", "INTÉRÊTS DÉBITEURS",
        "COMMISSION", "AGIOS", "OPTION INTERNATIONALE", "OFFRE SOBRIO", "COTISATION SOBRIO",
        "REMBT FRAIS", "REMBOURSEMENT FRAIS", "EXTOURNE FRAIS",
    ])


def detect_sg_kind(doc) -> str | None:
    """Return 'sg_skip', 'sg_digital', 'sg_scanned', or None."""
    chars = sum(len(pg.get_text("text").strip()) for pg in doc)
    if chars < 50:
        return "sg_scanned"  # Caller verifies via OCR whether it's SG
    t0 = doc[0].get_text("text")
    u = t0.upper()
    if "SOCIÉTÉ GÉNÉRALE" not in u and "SOCIETE GENERALE" not in u and "30003" not in u:
        return None
    if any(k in u for k in ["RÉCAPITULATIF ANNUEL", "RECAPITULATIF ANNUEL", "RELEVÉ DE FRAIS", "JUSTIFICATIF À PRODUIRE", "SERVICES FISCAUX"]):
        return "sg_skip"
    if "RELEVÉ DE COMPTE" in u or "RELEVE DE COMPTE" in u or "RELEVÉ DES OPÉRATIONS" in u:
        return "sg_digital"
    return None


def _page_lines_by_y(page, y_tol: float = 2.5, x_max: float = 568):
    words = [w for w in page.get_text("words") if w[0] <= x_max]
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


def parse_sg_digital(pdf_path: str, rel_label: str):
    doc = pymupdf.open(pdf_path)
    full_text = "\n".join(pg.get_text("text") for pg in doc)
    top0 = doc[0].get_text("text")[:1200]

    is_ldd = bool(re.search(r"LIVRET\s+DEV|\bLDD\b", top0, re.I))
    acc_type = "Savings (LDD)" if is_ldd else "Checking"

    m_per = re.search(r"du\s+(\d{2}/\d{2}/\d{4})\s+au\s+(\d{2}/\d{2}/\d{4})", full_text)
    p_start = parse_dmy(m_per.group(1)) if m_per else ""
    p_end = parse_dmy(m_per.group(2)) if m_per else ""

    m_acc = re.search(r"n°\s*([0-9 ]{15,35})", full_text)
    acc_no = re.sub(r"\s+", " ", m_acc.group(1)).strip() if m_acc else "UNKNOWN"
    acc_name = f"SG LDD {acc_no}" if is_ldd else f"SG Checking {acc_no}"

    m_holder = re.search(r"\n(M(?:ME|R|RS|S)?\.?\s+[A-ZÉÈÊËÀÂÎÏÔÙÛÇ ]+)\n", top0)
    holder = m_holder.group(1).strip() if m_holder else "ACCOUNT HOLDER"

    prev_bal = new_bal = tot_deb = tot_cred = None
    txs = []
    cur_tx = None

    for pg_idx in range(len(doc)):
        pg = doc[pg_idx]
        lines = _page_lines_by_y(pg, y_tol=2.5, x_max=568)
        in_table = False
        x_val, x_nat, x_deb, x_crd = 78.0, 122.0, 415.0, 492.0

        for y, txt, ws in lines:
            if re.search(r"\bDate\b.*\bValeur\b.*\bNature\b", txt) and ("Débit" in txt or "Debit" in txt):
                in_table = True
                for w in ws:
                    if w[4] == "Valeur":
                        x_val = w[0] - 8
                    elif w[4] in ("Débit", "Debit"):
                        x_deb = w[0] - 25
                    elif w[4] in ("Crédit", "Credit"):
                        x_crd = w[0] - 22
                continue
            if not in_table:
                continue

            if re.search(
                r"^(1 Depuis l'étranger|Pour toute |Les écritures précédées|Société Générale|"
                r"Suite >>>|Sur la période du|Votre compte est éligible|Vous cumulez|Détail de vos|Informations )",
                txt,
                re.I,
            ) or y > 735:
                if cur_tx:
                    txs.append(cur_tx)
                    cur_tx = None
                in_table = False
                continue

            date_s = " ".join(w[4] for w in ws if w[0] < x_val).strip()
            val_s = " ".join(w[4] for w in ws if x_val <= w[0] < x_nat).strip()
            nat_s = " ".join(w[4] for w in ws if x_nat <= w[0] < x_deb).strip()
            deb_s = " ".join(w[4] for w in ws if x_deb <= w[0] < x_crd).strip()
            crd_s = " ".join(w[4] for w in ws if x_crd <= w[0]).strip()

            if re.search(r"SOLDE\s+PR[EÉ]C[EÉ]DENT", txt, re.I):
                if cur_tx:
                    txs.append(cur_tx)
                    cur_tx = None
                if crd_s:
                    prev_bal = parse_eur(crd_s)
                elif deb_s:
                    prev_bal = -abs(parse_eur(deb_s))
                continue

            if re.search(r"TOTAUX\s+DES\s+MOUVEMENTS", txt, re.I):
                if cur_tx:
                    txs.append(cur_tx)
                    cur_tx = None
                tot_deb = parse_eur(deb_s) if deb_s else 0.0
                tot_cred = parse_eur(crd_s) if crd_s else 0.0
                continue

            if re.search(r"NOUVEAU\s+SOLDE", txt, re.I):
                if cur_tx:
                    txs.append(cur_tx)
                    cur_tx = None
                if crd_s:
                    new_bal = parse_eur(crd_s)
                elif deb_s:
                    new_bal = -abs(parse_eur(deb_s))
                in_table = False
                continue

            if "***" in txt and "SOLDE AU" in txt.upper():
                continue

            if re.match(r"^\d{2}/\d{2}/\d{4}$", date_s) and (deb_s or crd_s):
                if cur_tx:
                    txs.append(cur_tx)
                d_val = parse_eur(deb_s) if deb_s else 0.0
                c_val = parse_eur(crd_s) if crd_s else 0.0
                cur_tx = {
                    "bank": "Societe Generale",
                    "currency": "EUR",
                    "account_type": acc_type,
                    "account_name": acc_name,
                    "channel": "",
                    "cardholder": holder,
                    "card_id": "",
                    "statement_date": p_end,
                    "period_start": p_start,
                    "period_end": p_end,
                    "ref_no": "",
                    "tx_date": parse_dmy(date_s),
                    "post_date": parse_dmy(val_s) if re.match(r"^\d{2}/\d{2}/\d{4}$", val_s) else parse_dmy(date_s),
                    "description": nat_s,
                    "foreign_info": "",
                    "debit": d_val,
                    "credit": c_val,
                    "balance": None,
                    "is_bank_fee": False,
                    "source_mode": "digital",
                    "source_file": rel_label,
                }
            elif cur_tx and not date_s and not deb_s and not crd_s and nat_s:
                if "Contre-valeur indicative" not in nat_s and "Soit pour information" not in nat_s:
                    cur_tx["description"] = (cur_tx["description"] + " " + nat_s).strip()

        if cur_tx:
            txs.append(cur_tx)
            cur_tx = None

    doc.close()

    for t in txs:
        t["description"] = re.sub(r"\s+", " ", t["description"]).strip()
        cid = extract_card_id(t["description"])
        t["card_id"] = cid
        if acc_type == "Savings (LDD)":
            t["channel"] = "Savings (LDD)"
        elif cid:
            t["channel"] = f"Card {cid}"
        else:
            t["channel"] = "Checking (Non-Card)"
        t["is_bank_fee"] = is_real_sg_bank_fee(t["description"])

    if tot_deb is None and tot_cred is None and prev_bal is not None and new_bal is not None and abs(prev_bal - new_bal) < 0.015 and len(txs) == 0:
        tot_deb, tot_cred = 0.0, 0.0

    sum_deb = round(sum(t["debit"] for t in txs), 2)
    sum_crd = round(sum(t["credit"] for t in txs), 2)
    issues = []
    if prev_bal is None or new_bal is None or tot_deb is None or tot_cred is None:
        issues.append(f"Missing summary: prev={prev_bal}, td={tot_deb}, tc={tot_cred}, new={new_bal}")
    else:
        if abs(sum_deb - tot_deb) > 0.015:
            issues.append(f"Debit diff: ext={sum_deb:.2f} vs pdf={tot_deb:.2f}")
        if abs(sum_crd - tot_cred) > 0.015:
            issues.append(f"Credit diff: ext={sum_crd:.2f} vs pdf={tot_cred:.2f}")
        calc_new = round(prev_bal - tot_deb + tot_cred, 2)
        if abs(calc_new - new_bal) > 0.015:
            issues.append(f"Balance eq diff: calc={calc_new:.2f} vs pdf={new_bal:.2f}")

    meta = {
        "bank": "Societe Generale",
        "currency": "EUR",
        "account_type": acc_type,
        "account_name": acc_name,
        "period_start": p_start,
        "period_end": p_end,
        "statement_date": p_end,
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


# ============================================================================
# OFFLINE RAPIDOCR PARSER FOR SCANNED SG IMAGE PDFs
# ============================================================================

def _ocr_page_to_words(page, ocr_engine, dpi: int = 180):
    pix = page.get_pixmap(dpi=dpi)
    img = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
    if pix.n == 4:
        img = img[:, :, :3]
    res, _ = ocr_engine(img)
    words = []
    if res:
        for box, txt, conf in res:
            xs = [pt[0] for pt in box]
            ys = [pt[1] for pt in box]
            words.append({
                "t": txt.strip(),
                "x": float(min(xs)),
                "x1": float(max(xs)),
                "y": float(min(ys)),
                "h": float(max(ys) - min(ys)),
            })
    return words, pix.width, pix.height


def _group_ocr_lines(words, y_tol: float = 14.0):
    words = sorted(words, key=lambda w: (w["y"], w["x"]))
    lines, cur, cy = [], [], None
    for w in words:
        if cy is None or abs(w["y"] - cy) <= y_tol:
            cur.append(w)
            cy = sum(u["y"] for u in cur) / len(cur)
        else:
            cur.sort(key=lambda u: u["x"])
            lines.append((cy, " ".join(u["t"] for u in cur), cur))
            cur, cy = [w], w["y"]
    if cur:
        cur.sort(key=lambda u: u["x"])
        lines.append((cy, " ".join(u["t"] for u in cur), cur))
    return lines


def _find_sg_ocr_header_and_deskew(words, W, H):
    date_cands = [w for w in words if re.match(r"^date$", w["t"].strip(), re.I) and w["x"] < W * 0.22 and H * 0.08 < w["y"] < H * 0.72]
    best = None
    for dw in date_cands:
        near = [w for w in words if abs(w["y"] - dw["y"]) <= 50]
        pos = {"date": dw}
        for w in near:
            tl = w["t"].lower().replace(" ", "")
            if "nature" in tl and w["x"] > dw["x"]:
                pos["nature"] = w
            elif re.match(r"^d[eéè]b[il]t$", tl) and w["x"] > W * 0.45:
                pos["debit"] = w
            elif re.match(r"^cr[eéè]d[il]t$", tl) and w["x"] > W * 0.55:
                pos["credit"] = w
            elif tl.startswith("valeur"):
                pos["valeur"] = w
            elif "contre" in tl or "francs" in tl:
                pos["francs"] = w
        if sum(1 for k in ("nature", "debit", "credit") if k in pos) >= 2:
            best = pos
            break
    if not best:
        return words, None

    al = best["date"]
    ar = best.get("credit") or best.get("debit") or best.get("nature")
    slope = (ar["y"] - al["y"]) / max(1.0, (ar["x"] - al["x"]))
    if abs(slope) > 0.06:
        slope = 0.0

    dwords = []
    for w in words:
        w2 = dict(w)
        w2["y"] = w["y"] - (w["x"] - al["x"]) * slope
        dwords.append(w2)

    y_hdr = al["y"]
    if "valeur" in best and "debit" in best and best["valeur"]["x"] > best["debit"]["x"]:
        x_nat = best["date"]["x"] + W * 0.045
        x_deb = best["debit"]["x"] - W * 0.055
        x_crd = (best["credit"]["x"] if "credit" in best else best["debit"]["x"] + W * 0.14) - W * 0.035
        x_fr = (best["francs"]["x"] if "francs" in best else x_crd + W * 0.14) - W * 0.018
        x_val_r = best["valeur"]["x"] - W * 0.015
        return dwords, {
            "layout": "LEGACY", "y_hdr": y_hdr,
            "x_nat": x_nat, "x_deb": x_deb, "x_crd": x_crd, "x_fr": x_fr, "x_val_r": x_val_r
        }
    else:
        vx = best["valeur"]["x"] if "valeur" in best else best["date"]["x"] + W * 0.08
        dx = best["debit"]["x"] if "debit" in best else W * 0.72
        cx = best["credit"]["x"] if "credit" in best else W * 0.86
        return dwords, {
            "layout": "MODERN", "y_hdr": y_hdr,
            "x_val": vx - W * 0.022, "x_nat": vx + W * 0.065,
            "x_deb": dx - W * 0.055, "x_crd": cx - W * 0.042,
        }


def parse_sg_scanned_pdf(pdf_path: str, rel_label: str, ocr_engine):
    """
    Offline RapidOCR extraction for scanned SG PDFs (including multi-month PDFs).
    Returns list of (txs, meta) tuples — one per statement period found inside the PDF.
    """
    doc = pymupdf.open(pdf_path)
    statements = []
    stmt_by_key = {}

    for pg_idx in range(len(doc)):
        words, W, H = _ocr_page_to_words(doc[pg_idx], ocr_engine, dpi=180)
        full_txt = " ".join(w["t"] for w in words)
        # Skip non-SG or tax/fee recaps
        if re.search(r"JUSTIFICATIF|SERVICES\s*FISCAUX|VALEURS\s*MOBILIERES|RECAPITULATIF\s*ANNUEL|R[EÉ]CAPITULATIF\s*ANNUEL|COTISATIONS\s*DES\s*PRODUITS", full_txt, re.I):
            continue
        top_words = [w for w in words if w["y"] < H * 0.25]
        top_txt = " ".join(w["t"] for w in sorted(top_words, key=lambda u: (u["y"], u["x"])))
        banner_txt = " ".join(w["t"] for w in words if w["y"] < H * 0.14)

        is_ldd = bool(re.search(r"LIVRET\s*DEV|\bLDD\b", banner_txt, re.I))
        acc_type = "Savings (LDD)" if is_ldd else "Checking"
        m_acc = re.search(r"(?:30003\s*)?(\d{5})\s*(\d{11})\s*(\d{2})?", top_txt)
        if m_acc:
            key = f" {m_acc.group(3)}" if m_acc.group(3) else ""
            acc_no = f"30003 {m_acc.group(1)} {m_acc.group(2)}{key}"
        else:
            acc_no = "SG LDD Savings" if is_ldd else "SG Checking"

        t_norm = top_txt.replace("O", "0").replace("o", "0")
        m_per = re.search(
            r"du\s*(\d{2})[/\s\-\.]*(\d{2})[/\s\-\.]*(\d{4})\s*(?:au|ou)\s*(\d{2})[/\s\-\.]*(\d{2})[/\s\-\.]*(\d{4})",
            t_norm, re.I
        )
        if not m_per:
            ds = re.findall(r"(\d{2})[/\s\-\.](\d{2})[/\s\-\.](\d{4})", t_norm)
            ds = [d for d in ds if 2010 <= int(d[2]) <= 2030 and 1 <= int(d[1]) <= 12 and 1 <= int(d[0]) <= 31]
            if len(ds) >= 2:
                p_start = f"{ds[0][2]}-{ds[0][1]}-{ds[0][0]}"
                p_end = f"{ds[1][2]}-{ds[1][1]}-{ds[1][0]}"
            else:
                continue
        else:
            p_start = f"{m_per.group(3)}-{m_per.group(2)}-{m_per.group(1)}"
            p_end = f"{m_per.group(6)}-{m_per.group(5)}-{m_per.group(4)}"

        key = (acc_type, acc_no, p_start, p_end)
        if key not in stmt_by_key:
            obj = {"key": key, "pages": []}
            stmt_by_key[key] = obj
            statements.append(obj)
        stmt_by_key[key]["pages"].append((pg_idx + 1, words, W, H))

    doc.close()

    results = []
    for st in statements:
        acc_type, acc_no, p_start, p_end = st["key"]
        acc_name = f"SG LDD {acc_no}" if acc_type != "Checking" else f"SG Checking {acc_no}"
        prev_bal = new_bal = tot_deb = tot_cred = None
        txs = []
        cur_tx = None

        for pg_no, words, W, H in st["pages"]:
            dwords, hinfo = _find_sg_ocr_header_and_deskew(words, W, H)
            if not hinfo:
                continue
            lines = _group_ocr_lines(dwords, y_tol=14.0)
            layout = hinfo["layout"]
            y_hdr = hinfo["y_hdr"]

            for y, txt, ws in lines:
                if y <= y_hdr + 12:
                    continue
                if re.search(r"Les\s*[eé]critures|Depuis\s*l|Soci[eé]t[eé]\s*G[eé]n[eé]rale|Pour\s*toute|Suite\s*>>>|Soit\s*pour\s*information|Votre\s*code\s*client|Le\s*Livret", txt, re.I) or y > H * 0.90:
                    if cur_tx:
                        txs.append(cur_tx)
                        cur_tx = None
                    break

                if layout == "LEGACY":
                    date_s = " ".join(w["t"] for w in ws if w["x"] < hinfo["x_nat"]).strip()
                    nat_s = " ".join(w["t"] for w in ws if hinfo["x_nat"] <= w["x"] < hinfo["x_deb"]).strip()
                    deb_s = " ".join(w["t"] for w in ws if hinfo["x_deb"] <= w["x"] < hinfo["x_crd"]).strip()
                    crd_s = " ".join(w["t"] for w in ws if hinfo["x_crd"] <= w["x"] < hinfo["x_fr"]).strip()
                    val_s = " ".join(w["t"] for w in ws if w["x"] >= hinfo["x_val_r"]).strip()
                else:
                    date_s = " ".join(w["t"] for w in ws if w["x"] < hinfo["x_val"]).strip()
                    val_s = " ".join(w["t"] for w in ws if hinfo["x_val"] <= w["x"] < hinfo["x_nat"]).strip()
                    nat_s = " ".join(w["t"] for w in ws if hinfo["x_nat"] <= w["x"] < hinfo["x_deb"]).strip()
                    deb_s = " ".join(w["t"] for w in ws if hinfo["x_deb"] <= w["x"] < hinfo["x_crd"]).strip()
                    crd_s = " ".join(w["t"] for w in ws if w["x"] >= hinfo["x_crd"]).strip()

                t_compact = txt.upper().replace(" ", "")
                if "SOLDEPRECEDENT" in t_compact or "SOLDEPRÉCÉDENT" in t_compact:
                    if cur_tx:
                        txs.append(cur_tx)
                        cur_tx = None
                    vc, vd = parse_eur_ocr(crd_s), parse_eur_ocr(deb_s)
                    if vc is not None: prev_bal = vc
                    elif vd is not None: prev_bal = -abs(vd)
                    continue

                if "TOTAUXDESMOUVEMENTS" in t_compact:
                    if cur_tx:
                        txs.append(cur_tx)
                        cur_tx = None
                    vd, vc = parse_eur_ocr(deb_s), parse_eur_ocr(crd_s)
                    tot_deb = vd if vd is not None else 0.0
                    tot_cred = vc if vc is not None else 0.0
                    continue

                if "NOUVEAUSOLDE" in t_compact:
                    if cur_tx:
                        txs.append(cur_tx)
                        cur_tx = None
                    vc, vd = parse_eur_ocr(crd_s), parse_eur_ocr(deb_s)
                    if vc is not None: new_bal = vc
                    elif vd is not None: new_bal = -abs(vd)
                    break

                if "SOLDEAU" in t_compact and ("***" in txt or "+" in txt or "-" in txt):
                    continue

                d_iso = parse_date_flex(date_s, p_start, p_end)
                d_val = parse_eur_ocr(deb_s)
                c_val = parse_eur_ocr(crd_s)

                if d_iso:
                    if cur_tx:
                        txs.append(cur_tx)
                    v_iso = parse_date_flex(val_s, p_start, p_end) or d_iso
                    cur_tx = {
                        "bank": "Societe Generale",
                        "currency": "EUR",
                        "account_type": acc_type,
                        "account_name": acc_name,
                        "channel": "",
                        "cardholder": "ACCOUNT HOLDER",
                        "card_id": "",
                        "statement_date": p_end,
                        "period_start": p_start,
                        "period_end": p_end,
                        "ref_no": "",
                        "tx_date": d_iso,
                        "post_date": v_iso,
                        "description": nat_s,
                        "foreign_info": "",
                        "debit": d_val if d_val is not None else 0.0,
                        "credit": c_val if c_val is not None else 0.0,
                        "balance": None,
                        "is_bank_fee": False,
                        "source_mode": "ocr-offline",
                        "source_file": rel_label,
                    }
                elif cur_tx:
                    if cur_tx["debit"] == 0.0 and cur_tx["credit"] == 0.0 and (d_val is not None or c_val is not None):
                        cur_tx["debit"] = d_val if d_val is not None else 0.0
                        cur_tx["credit"] = c_val if c_val is not None else 0.0
                        if nat_s:
                            cur_tx["description"] = (cur_tx["description"] + " " + nat_s).strip()
                    elif nat_s and d_val is None and c_val is None:
                        if "Contre-valeur" not in nat_s and "SOLDEAU" not in t_compact:
                            cur_tx["description"] = (cur_tx["description"] + " " + nat_s).strip()

            if cur_tx:
                txs.append(cur_tx)
                cur_tx = None

        for t in txs:
            t["description"] = re.sub(r"\s+", " ", t["description"]).strip()
            cid = extract_card_id(t["description"])
            t["card_id"] = cid
            if acc_type == "Savings (LDD)":
                t["channel"] = "Savings (LDD)"
            elif cid:
                t["channel"] = f"Card {cid}"
            else:
                t["channel"] = "Checking (Non-Card)"
            t["is_bank_fee"] = is_real_sg_bank_fee(t["description"])

        sum_deb = round(sum(t["debit"] for t in txs), 2)
        sum_crd = round(sum(t["credit"] for t in txs), 2)
        issues = []
        if prev_bal is None or new_bal is None or tot_deb is None or tot_cred is None:
            issues.append(f"OCR missing summary: prev={prev_bal}, td={tot_deb}, tc={tot_cred}, new={new_bal}")
        else:
            if abs(sum_deb - tot_deb) > 0.015:
                issues.append(f"OCR debit diff: ext={sum_deb:.2f} vs pdf={tot_deb:.2f} (diff={sum_deb-tot_deb:+.2f})")
            if abs(sum_crd - tot_cred) > 0.015:
                issues.append(f"OCR credit diff: ext={sum_crd:.2f} vs pdf={tot_cred:.2f} (diff={sum_crd-tot_cred:+.2f})")
            calc_new = round(prev_bal - tot_deb + tot_cred, 2)
            if abs(calc_new - new_bal) > 0.015:
                issues.append(f"OCR bal eq diff: calc={calc_new:.2f} vs pdf={new_bal:.2f}")

        meta = {
            "bank": "Societe Generale",
            "currency": "EUR",
            "account_type": acc_type,
            "account_name": acc_name,
            "period_start": p_start,
            "period_end": p_end,
            "statement_date": p_end,
            "prev_bal": prev_bal,
            "tot_deb": tot_deb,
            "tot_cred": tot_cred,
            "new_bal": new_bal,
            "tx_count": len(txs),
            "source_mode": "ocr-offline",
            "source_file": rel_label,
            "issues": issues,
        }
        results.append((txs, meta))

    return results
