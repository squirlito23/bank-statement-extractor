#!/usr/bin/env python
"""
Offline Bank Statement Extractor (Banque Scotia CAD + Société Générale EUR).

100% offline — zero network calls, zero cloud APIs.
Accepts folders, individual PDFs, and/or .zip archives (can pass multiple paths at once!).

Outputs (per detected bank):
  - Multi-tab formatted Excel workbook (.xlsx) with live SUMIF/SUMIFS/COUNTIF formulas,
    Summary dashboard, Combined table, per-account tabs, per-card tabs, and Reconciliation audit tab.
  - Clean CSVs (combined.csv + per-channel CSVs + reconciliation_report.csv)
  - Structured JSON (extracted.json)
"""

import argparse
import csv
import glob
import json
import os
import re
import shutil
import sys
import tempfile
import zipfile
from collections import defaultdict
from datetime import datetime
import pymupdf

from parsers.scotia import detect_scotia_kind, parse_scotia_card, parse_scotia_checking
from parsers.sg import detect_sg_kind, parse_sg_digital, parse_sg_scanned_pdf
from parsers.ce import detect_ce_kind, parse_ce_digital
from parsers.bourso import detect_bourso_kind, parse_bourso_digital
from parsers.wealthsimple import detect_ws_csv, parse_ws_csv
from categorizer import categorize
from exporters.excel_exporter import export_bank_workbook
from exporters.regrouped_exporter import export_regrouped_workbook
from fx import OfflineFXTable, CURRENCY_SYMBOLS


def collect_statement_files(inputs: list[str], temp_dirs: list[str]) -> list[tuple[str, str]]:
    """Expand folders, zip archives, and individual PDF/CSV paths into (abs_path, display_rel_label)."""
    found = []
    exts = (".pdf", ".csv")
    for raw in inputs:
        p = os.path.abspath(raw)
        if not os.path.exists(p):
            print(f"[WARN] Input path not found: {raw}")
            continue
        if os.path.isfile(p):
            low = p.lower()
            if low.endswith(exts):
                found.append((p, os.path.basename(p)))
            elif low.endswith(".zip"):
                td = tempfile.mkdtemp(prefix="stmt_zip_")
                temp_dirs.append(td)
                with zipfile.ZipFile(p, "r") as zf:
                    zf.extractall(td)
                zname = os.path.basename(p)
                for ext in exts:
                    for fp in sorted(glob.glob(os.path.join(td, "**", f"*{ext}"), recursive=True)):
                        rel = f"{zname}/{os.path.relpath(fp, td)}"
                        found.append((fp, rel))
        elif os.path.isdir(p):
            base = os.path.basename(p.rstrip("\\/"))
            # Also auto-extract any .zip files inside the directory
            for zf_path in sorted(glob.glob(os.path.join(p, "**", "*.zip"), recursive=True)):
                td = tempfile.mkdtemp(prefix="stmt_zip_")
                temp_dirs.append(td)
                with zipfile.ZipFile(zf_path, "r") as zf:
                    zf.extractall(td)
                zrel = os.path.relpath(zf_path, p)
                for ext in exts:
                    for fp in sorted(glob.glob(os.path.join(td, "**", f"*{ext}"), recursive=True)):
                        found.append((fp, f"{base}/{zrel}/{os.path.relpath(fp, td)}"))
            for ext in exts:
                for fp in sorted(glob.glob(os.path.join(p, "**", f"*{ext}"), recursive=True)):
                    found.append((fp, f"{base}/{os.path.relpath(fp, p)}"))
    return found


def write_csv(path: str, rows: list[dict], fieldnames: list[str]):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=fieldnames, extrasaction="ignore")
        w.writeheader()
        for r in rows:
            w.writerow(r)


def main():
    parser = argparse.ArgumentParser(
        description="Offline Bank Statement Extractor for Banque Scotia (CAD), Société Générale (EUR), and Caisse d'Épargne (EUR)."
    )
    parser.add_argument(
        "inputs",
        nargs="+",
        help="One or more folders, PDF files, or .zip archives containing statements.",
    )
    parser.add_argument(
        "-o", "--output",
        default=None,
        help="Output folder (default: ./output/<timestamp> inside extractor directory).",
    )
    parser.add_argument(
        "--no-ocr",
        action="store_true",
        help="Skip scanned image PDFs (digital text PDFs only, much faster).",
    )
    parser.add_argument(
        "-b", "--base-currency",
        default=None,
        help="Target base currency (e.g. CAD, EUR, USD, GBP) to generate a Regrouped EOY-FX-converted view across all imported accounts.",
    )
    parser.add_argument(
        "--fx-file",
        default=None,
        help="Optional custom fx_rates.json file path (defaults to bundled offline fx_rates.json).",
    )
    parser.add_argument(
        "--fx-rate",
        action="append",
        default=[],
        help="Optional EOY FX override(s), e.g. --fx-rate 2026:EUR/CAD=1.6250 (can be repeated).",
    )
    args = parser.parse_args()

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_root = os.path.abspath(args.output) if args.output else os.path.join(os.path.dirname(__file__), "output", f"run_{ts}")
    os.makedirs(out_root, exist_ok=True)

    temp_dirs = []
    try:
        stmt_files = collect_statement_files(args.inputs, temp_dirs)
        if not stmt_files:
            print("No PDF or CSV statement files found in the provided input path(s).")
            sys.exit(1)

        print(f"Found {len(stmt_files)} file(s). Detecting statement formats offline...")

        # Prefer canonical digital filenames first so deduplication keeps cleanest sources
        stmt_files.sort(key=lambda x: (0 if "ReleveCompte_" in x[1] else 1, x[1]))

        by_bank_txs = defaultdict(list)
        by_bank_metas = defaultdict(list)
        seen_stmt_keys = set()
        skipped_files = []
        scanned_queue = []
        dup_count = 0

        for file_path, rel_label in stmt_files:
            if file_path.lower().endswith(".csv"):
                if detect_ws_csv(file_path):
                    sec_results = parse_ws_csv(file_path, rel_label)
                    if not sec_results:
                        skipped_files.append((rel_label, "Empty Wealthsimple monthly CSV (0 transactions)"))
                        continue
                    for txs, meta in sec_results:
                        ccy = meta["currency"]
                        skey = (meta["bank"], ccy, meta["account_name"], meta.get("stmt_month", ""), meta["period_start"], meta["period_end"])
                        if skey in seen_stmt_keys:
                            dup_count += 1
                            continue
                        seen_stmt_keys.add(skey)
                        by_bank_txs[("Wealthsimple", ccy)].extend(txs)
                        by_bank_metas[("Wealthsimple", ccy)].append(meta)
                else:
                    skipped_files.append((rel_label, "Unrecognized CSV format"))
                continue

            pdf_path = file_path
            try:
                doc = pymupdf.open(pdf_path)
            except Exception as e:
                print(f"[ERR] Cannot open {rel_label}: {e}")
                continue

            scotia_kind = detect_scotia_kind(doc)
            if scotia_kind:
                doc.close()
                txs, meta = parse_scotia_card(pdf_path, rel_label) if scotia_kind == "scotia_card" else parse_scotia_checking(pdf_path, rel_label)
                skey = (meta["bank"], meta["account_name"], meta["period_start"], meta["period_end"])
                if skey in seen_stmt_keys:
                    dup_count += 1
                    continue
                seen_stmt_keys.add(skey)
                by_bank_txs[("Scotia", "CAD")].extend(txs)
                by_bank_metas[("Scotia", "CAD")].append(meta)
                continue

            bourso_kind = detect_bourso_kind(doc)
            if bourso_kind == "bourso_skip":
                doc.close()
                skipped_files.append((rel_label, "Non-statement (annual fee recap / tax form)"))
                continue
            elif bourso_kind == "bourso_digital":
                doc.close()
                txs, meta = parse_bourso_digital(pdf_path, rel_label)
                skey = (meta["bank"], meta["currency"], meta["account_name"], meta["period_start"], meta["period_end"])
                if skey in seen_stmt_keys:
                    dup_count += 1
                    continue
                seen_stmt_keys.add(skey)
                by_bank_txs[(meta["bank"], meta["currency"])].extend(txs)
                by_bank_metas[(meta["bank"], meta["currency"])].append(meta)
                continue

            ce_kind = detect_ce_kind(doc)
            if ce_kind == "ce_skip":
                doc.close()
                skipped_files.append((rel_label, "Non-statement (annual fee recap / FGDR notice / pre-notice letter)"))
                continue
            elif ce_kind == "ce_digital":
                doc.close()
                sec_results = parse_ce_digital(pdf_path, rel_label)
                for txs, meta in sec_results:
                    skey = (meta["bank"], meta["account_name"], meta["period_start"], meta["period_end"])
                    if skey in seen_stmt_keys:
                        dup_count += 1
                        continue
                    seen_stmt_keys.add(skey)
                    by_bank_txs[("Caisse d'Epargne", "EUR")].extend(txs)
                    by_bank_metas[("Caisse d'Epargne", "EUR")].append(meta)
                continue

            sg_kind = detect_sg_kind(doc)
            doc.close()
            if sg_kind == "sg_skip":
                skipped_files.append((rel_label, "Non-statement (annual fee recap / tax form)"))
            elif sg_kind == "sg_digital":
                txs, meta = parse_sg_digital(pdf_path, rel_label)
                skey = (meta["bank"], meta["account_name"], meta["period_start"], meta["period_end"])
                if skey in seen_stmt_keys:
                    dup_count += 1
                    continue
                seen_stmt_keys.add(skey)
                by_bank_txs[("Societe Generale", "EUR")].extend(txs)
                by_bank_metas[("Societe Generale", "EUR")].append(meta)
            elif sg_kind == "sg_scanned":
                scanned_queue.append((pdf_path, rel_label))
            else:
                skipped_files.append((rel_label, "Unrecognized PDF format"))

        # Process scanned PDFs offline with bundled RapidOCR
        if scanned_queue:
            if args.no_ocr:
                print(f"Skipping {len(scanned_queue)} scanned image PDF(s) (--no-ocr enabled).")
                for _, rel in scanned_queue:
                    skipped_files.append((rel, "Scanned PDF skipped (--no-ocr)"))
            else:
                print(f"Running 100% offline RapidOCR on {len(scanned_queue)} scanned image PDF(s)...")
                from rapidocr_onnxruntime import RapidOCR
                ocr_engine = RapidOCR()
                for idx, (pdf_path, rel_label) in enumerate(scanned_queue, 1):
                    print(f"  [OCR {idx}/{len(scanned_queue)}] {rel_label}...", flush=True)
                    stmt_results = parse_sg_scanned_pdf(pdf_path, rel_label, ocr_engine)
                    for txs, meta in stmt_results:
                        skey = (meta["bank"], meta["account_name"], meta["period_start"], meta["period_end"])
                        if skey in seen_stmt_keys:
                            dup_count += 1
                            continue
                        seen_stmt_keys.add(skey)
                        by_bank_txs[("Societe Generale", "EUR")].extend(txs)
                        by_bank_metas[("Societe Generale", "EUR")].append(meta)

        if not by_bank_txs:
            print("No supported statements (Banque Scotia / Société Générale) were extracted.")
            sys.exit(1)

        # Categorize and export per (bank, currency)
        print("\n" + "=" * 72)
        for (bank, currency), txs in sorted(by_bank_txs.items()):
            metas = by_bank_metas[(bank, currency)]
            for t in txs:
                t["category"] = categorize(t)
                t["year"] = int(t["tx_date"][:4])
                t["month"] = t["tx_date"][:7]
                t["net"] = round(float(t["credit"]) - float(t["debit"]), 2)

            txs.sort(key=lambda r: (r["tx_date"], r.get("post_date", ""), r["account_type"], r["account_name"], r.get("ref_no", "")))
            years = sorted({t["year"] for t in txs})
            yr_tag = f"{years[0]}-{years[-1]}" if len(years) > 1 else str(years[0])
            safe_bank = re.sub(r"[^A-Za-z0-9]+", "_", bank)
            multi_ccy_bank = sum(1 for b, _ in by_bank_txs if b == bank) > 1
            bank_tag = f"{safe_bank}_{currency}" if multi_ccy_bank else safe_bank
            bank_dir = out_root if len(by_bank_txs) == 1 else os.path.join(out_root, bank_tag)
            os.makedirs(bank_dir, exist_ok=True)

            # 1. Excel workbook (.xlsx)
            xlsx_path = os.path.join(bank_dir, f"{bank_tag}_Statements_{yr_tag}.xlsx")
            export_bank_workbook(bank, currency, txs, metas, xlsx_path)

            # 2. CSVs
            csv_dir = os.path.join(bank_dir, "csv")
            csv_fields = [
                "tx_date", "post_date", "year", "month", "bank", "currency",
                "account_type", "account_name", "channel", "cardholder", "card_id",
                "category", "description", "foreign_info", "debit", "credit", "net",
                "balance", "is_bank_fee", "period_start", "period_end", "ref_no",
                "source_mode", "source_file"
            ]
            write_csv(os.path.join(csv_dir, "combined.csv"), txs, csv_fields)
            by_ch = defaultdict(list)
            for t in txs:
                by_ch[t["channel"]].append(t)
            for ch, ch_rows in by_ch.items():
                ch_safe = re.sub(r"[^A-Za-z0-9]+", "_", ch).strip("_")
                write_csv(os.path.join(csv_dir, f"{ch_safe}.csv"), ch_rows, csv_fields)

            # 3. Reconciliation CSV
            rec_rows = []
            for m in sorted(metas, key=lambda x: (x["account_name"], x.get("period_start", ""))):
                rec_rows.append({
                    "status": "REVIEW" if m.get("issues") else "OK",
                    "account_name": m["account_name"],
                    "account_type": m["account_type"],
                    "period_start": m.get("period_start", ""),
                    "period_end": m.get("period_end", ""),
                    "tx_count": m.get("tx_count", 0),
                    "prev_bal": m.get("prev_bal"),
                    "tot_deb": m.get("tot_deb"),
                    "tot_cred": m.get("tot_cred"),
                    "new_bal": m.get("new_bal"),
                    "source_mode": m.get("source_mode", ""),
                    "source_file": m.get("source_file", ""),
                    "issues": " | ".join(m.get("issues") or []),
                })
            write_csv(
                os.path.join(bank_dir, "reconciliation_report.csv"),
                rec_rows,
                ["status", "account_name", "account_type", "period_start", "period_end", "tx_count",
                 "prev_bal", "tot_deb", "tot_cred", "new_bal", "source_mode", "source_file", "issues"]
            )

            # 4. JSON backup
            with open(os.path.join(bank_dir, "extracted.json"), "w", encoding="utf-8") as f:
                json.dump({"bank": bank, "currency": currency, "statements": metas, "transactions": txs}, f, ensure_ascii=False, indent=2)

            sym = CURRENCY_SYMBOLS.get(currency.upper(), currency + " ")
            ok_cnt = sum(1 for m in metas if not m.get("issues"))
            bad_metas = [m for m in metas if m.get("issues")]
            tot_d = sum(t["debit"] for t in txs)
            tot_c = sum(t["credit"] for t in txs)

            print(f"BANK: {bank} ({currency}) | Period: {yr_tag}")
            print(f"  Statements : {len(metas)} ({ok_cnt}/{len(metas)} reconciled to {sym}0.00)")
            print(f"  Transactions: {len(txs):,} | Debits: {sym}{tot_d:,.2f} | Credits: {sym}{tot_c:,.2f}")
            print(f"  Channels   : {', '.join(f'{k} ({len(v)})' for k, v in sorted(by_ch.items()))}")
            print(f"  Excel (.xlsx): {xlsx_path}")
            print(f"  CSVs folder  : {csv_dir}")
            print(f"  Audit report : {os.path.join(bank_dir, 'reconciliation_report.csv')}")
            if bad_metas:
                print(f"  [!] {len(bad_metas)} statement(s) flagged for review (see Reconciliation tab):")
                for bm in bad_metas[:10]:
                    print(f"      - {bm['source_file']} ({bm['period_start']}..{bm['period_end']}): {bm['issues']}")
            print("=" * 72)

        if dup_count:
            print(f"Deduplicated {dup_count} overlapping statement PDF(s).")
        if skipped_files:
            print(f"Skipped {len(skipped_files)} non-statement/unrecognized file(s).")

        # Generate Regrouped EOY FX View whenever --base-currency is set OR multiple banks/currencies are imported!
        target_base = args.base_currency.upper() if args.base_currency else ("CAD" if len(by_bank_txs) > 1 else None)
        if target_base:
            fx_table = OfflineFXTable(fx_path=args.fx_file, overrides=args.fx_rate)
            all_txs = []
            all_metas = []
            for k in sorted(by_bank_txs.keys()):
                all_txs.extend(by_bank_txs[k])
                all_metas.extend(by_bank_metas[k])
            conv_txs = fx_table.convert_transactions(all_txs, target_base)
            conv_txs.sort(key=lambda r: (r["tx_date"], r.get("post_date", ""), r["bank"], r["account_type"], r["account_name"]))
            all_years = sorted({int(t["tx_date"][:4]) for t in conv_txs})
            yr_all = f"{all_years[0]}-{all_years[-1]}" if len(all_years) > 1 else str(all_years[0])

            reg_xlsx = os.path.join(out_root, f"Regrouped_All_Accounts_{target_base}_{yr_all}.xlsx")
            export_regrouped_workbook(conv_txs, all_metas, fx_table, target_base, reg_xlsx)

            reg_csv = os.path.join(out_root, f"regrouped_combined_{target_base}.csv")
            reg_fields = [
                "tx_date", "post_date", "year", "month", "bank", "account_type", "account_name",
                "channel", "cardholder", "category", "description", "foreign_info",
                "currency", "debit", "credit", "net",
                "base_currency", "eoy_fx_rate", "debit_base", "credit_base", "net_base",
                "is_bank_fee", "period_start", "period_end", "source_mode", "source_file"
            ]
            write_csv(reg_csv, conv_txs, reg_fields)

            with open(os.path.join(out_root, f"regrouped_{target_base}.json"), "w", encoding="utf-8") as f:
                json.dump({
                    "base_currency": target_base,
                    "period": yr_all,
                    "banks": sorted({t["bank"] for t in conv_txs}),
                    "transactions": conv_txs,
                    "statements": all_metas,
                }, f, ensure_ascii=False, indent=2)

            bsym = CURRENCY_SYMBOLS.get(target_base, target_base + " ")
            tot_bd = sum(t["debit_base"] for t in conv_txs)
            tot_bc = sum(t["credit_base"] for t in conv_txs)
            print("\n" + "=" * 72)
            print(f"REGROUPED EOY-FX VIEW (Base Currency: {target_base} | Period: {yr_all})")
            print(f"  Banks Regrouped : {', '.join(sorted({t['bank'] for t in conv_txs}))}")
            print(f"  Total Statements: {len(all_metas)} | Total Transactions: {len(conv_txs):,}")
            print(f"  Converted Debits: {bsym}{tot_bd:,.2f} ({target_base}) | Converted Credits: {bsym}{tot_bc:,.2f} ({target_base})")
            print(f"  Regrouped Excel : {reg_xlsx}")
            print(f"  Regrouped CSV   : {reg_csv}")
            print("  (Tip: Open the Excel file to switch Base Currency live between CAD/EUR/USD/GBP in cell B3!)")
            print("=" * 72)
    finally:
        for td in temp_dirs:
            shutil.rmtree(td, ignore_errors=True)


if __name__ == "__main__":
    main()
