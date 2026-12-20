"""
Offline Wealthsimple Monthly Statement CSV Parser (Checking, Savings, Investing).

Handles Wealthsimple monthly transaction CSVs with columns:
  date, transaction, description, amount, balance, currency

Supports:
  - Multi-currency investing accounts (CAD & USD cash ledgers in the same CSV)
  - Non-cash corporate/share events (ROC, LOAN, RECALL, STKDIS, EXPIRY) where
    the CSV currency column may hold a ticker symbol (e.g., XYZ) and amount == 0.0
  - Canonical account deduplication across renamed CSV filenames via account ID
  - Exact row-by-row and statement-level balance reconciliation
"""

import csv
import os
import re
from collections import defaultdict

WS_HEADER = ["date", "transaction", "description", "amount", "balance", "currency"]
FIAT_CURRENCIES = {"CAD", "USD", "EUR", "GBP"}
NON_CASH_SHARE_TYPES = {"ROC", "LOAN", "RECALL", "STKDIS", "EXPIRY"}

# Canonical display names for known account IDs / noisy punctuation or emojis
def _clean_display_name(raw_name: str) -> str:
    # Strip emojis / non-BMP symbols while keeping accents & standard punctuation
    cleaned = "".join(ch for ch in raw_name if ord(ch) < 0x10000 and ch not in "\u200d\ufe0f")
    # Preserve intentional " - " separators and slugged "---" separators, turn single "-" into spaces
    cleaned = re.sub(r"-{2,}", " __DASH__ ", cleaned)
    cleaned = re.sub(r"\s+-\s+", " __DASH__ ", cleaned)
    cleaned = cleaned.replace("-", " ")
    cleaned = cleaned.replace("__DASH__", " - ")
    cleaned = re.sub(r"\s+", " ", cleaned).strip(" -_")
    return cleaned or raw_name


def detect_ws_csv(csv_path: str) -> bool:
    """Return True if csv_path is a Wealthsimple monthly statement transactions CSV."""
    try:
        with open(csv_path, "r", encoding="utf-8-sig", newline="") as fh:
            reader = csv.reader(fh)
            header = next(reader, None)
        if not header:
            return False
        norm = [h.strip().lower() for h in header]
        return norm == WS_HEADER
    except Exception:
        return False


def _classify_ws_account(acct_id: str, display_name: str) -> str:
    low = display_name.lower()
    if acct_id.startswith("HQ"):
        return "Investing"
    if acct_id.startswith("WK"):
        if "saving" in low or "epargne" in low or "épargne" in low:
            return "Savings"
        return "Checking"
    # Fallback by name
    if "saving" in low or "epargne" in low or "épargne" in low:
        return "Savings"
    if any(k in low for k in ("celiapp", "celi", "reer", "rrsp", "tfsa", "cri", "lira", "fhsa", "resp", "margin", "non-reg")):
        return "Investing"
    return "Checking"


def parse_ws_csv(csv_path: str, rel_label: str) -> list[tuple[list[dict], dict]]:
    """
    Parse one Wealthsimple monthly CSV into one (txs, meta) tuple per fiat currency present.
    Returns [] if the CSV has no transaction rows (empty month).
    """
    base = os.path.basename(csv_path)
    m = re.match(
        r"^(.+?)-(\d{4}-\d{2}-\d{2})-monthly-statement-transactions-([A-Z0-9]+)\.csv$",
        base,
        re.IGNORECASE,
    )
    if m:
        raw_name, stmt_date, acct_id = m.group(1), m.group(2), m.group(3).upper()
    else:
        raw_name = os.path.splitext(base)[0]
        stmt_date = ""
        acct_id = re.sub(r"[^A-Z0-9]", "", raw_name.upper())[-12:] or "WS"

    display_name = _clean_display_name(raw_name)
    acct_type = _classify_ws_account(acct_id, display_name)
    default_ccy = acct_id[-3:] if acct_id[-3:] in FIAT_CURRENCIES else "CAD"
    canonical_acct = f"{display_name} ({acct_id})"
    channel = f"{acct_type} - {display_name}"

    with open(csv_path, "r", encoding="utf-8-sig", newline="") as fh:
        raw_rows = [r for r in csv.DictReader(fh) if (r.get("date") or "").strip()]

    if not raw_rows:
        return []

    by_ccy = defaultdict(list)
    for r in raw_rows:
        tx_code = (r.get("transaction") or "").strip().upper()
        ccy = (r.get("currency") or "").strip().upper()
        amt = float(r["amount"])
        bal = float(r["balance"])
        is_share_bal = False
        if ccy not in FIAT_CURRENCIES:
            # Non-cash event (e.g. ROC on a ticker with amount=0.0 and share count in balance)
            is_share_bal = True
            ccy = default_ccy
        by_ccy[ccy].append((r, tx_code, amt, bal, is_share_bal))

    results = []
    for ccy, items in sorted(by_ccy.items()):
        txs = []
        issues = []
        cash_items = [it for it in items if not it[4]]

        if cash_items:
            prev_bal = round(cash_items[0][3] - cash_items[0][2], 2)
            new_bal = round(cash_items[-1][3], 2)
        else:
            prev_bal = 0.0
            new_bal = 0.0

        tot_deb = 0.0
        tot_cred = 0.0
        running_prev = None

        for idx, (r, tx_code, amt, bal, is_share_bal) in enumerate(items, 1):
            tx_date = r["date"].strip()
            desc = (r.get("description") or "").strip()
            debit = round(-amt, 2) if amt < 0 else 0.0
            credit = round(amt, 2) if amt > 0 else 0.0
            tot_deb = round(tot_deb + debit, 2)
            tot_cred = round(tot_cred + credit, 2)

            if not is_share_bal:
                if running_prev is not None:
                    step_diff = round((running_prev + amt) - bal, 2)
                    if abs(step_diff) > 0.015:
                        issues.append(
                            f"Row {idx} ({tx_date} {tx_code}): prev {running_prev:.2f} + {amt:.2f} != {bal:.2f}"
                        )
                running_prev = bal

            foreign_info = f"Ticker bal: {bal:g} {r.get('currency', '')}" if is_share_bal else ""

            txs.append({
                "tx_date": tx_date,
                "post_date": tx_date,
                "bank": "Wealthsimple",
                "currency": ccy,
                "account_type": acct_type,
                "account_name": canonical_acct,
                "channel": channel,
                "cardholder": "",
                "card_id": "",
                "ws_tx_type": tx_code,
                "description": f"[{tx_code}] {desc}" if tx_code else desc,
                "foreign_info": foreign_info,
                "debit": debit,
                "credit": credit,
                "balance": None if is_share_bal else round(bal, 2),
                "is_bank_fee": tx_code == "INTCHARGED",
                "period_start": stmt_date or min(x[0]["date"].strip() for x in items),
                "period_end": max(x[0]["date"].strip() for x in items),
                "ref_no": f"{acct_id}-{ccy}-{idx:04d}",
                "source_mode": "csv",
                "source_file": rel_label,
            })

        if cash_items:
            bal_diff = round((prev_bal + tot_cred - tot_deb) - new_bal, 2)
            if abs(bal_diff) > 0.015:
                issues.append(f"Balance equation mismatch: {bal_diff:+.2f}")

        p_start = min(t["tx_date"] for t in txs)
        p_end = max(t["tx_date"] for t in txs)

        meta = {
            "bank": "Wealthsimple",
            "currency": ccy,
            "account_type": acct_type,
            "account_name": canonical_acct,
            "stmt_month": stmt_date[:7] if stmt_date else p_start[:7],
            "period_start": p_start,
            "period_end": p_end,
            "prev_bal": prev_bal,
            "tot_deb": tot_deb,
            "tot_cred": tot_cred,
            "new_bal": new_bal,
            "tx_count": len(txs),
            "source_mode": "csv",
            "source_file": rel_label,
            "issues": issues,
        }
        results.append((txs, meta))

    return results
