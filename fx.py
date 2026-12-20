"""
Offline End-of-Year (EOY) FX conversion engine.

Loads `fx_rates.json` locally (or a custom `--fx-file`), supports optional CLI overrides
(`--fx-rate 2026:EUR=1.62`), and computes exact arbitrage-free EOY conversion rates
between any supported currency (`CAD`, `EUR`, `USD`, `GBP`) and the user's chosen
Base Currency (`--base-currency`).
"""

import json
import os

DEFAULT_FX_PATH = os.path.join(os.path.dirname(__file__), "fx_rates.json")

CURRENCY_SYMBOLS = {
    "CAD": "$",
    "USD": "US$",
    "EUR": "€",
    "GBP": "£",
}


class OfflineFXTable:
    def __init__(self, fx_path: str | None = None, overrides: list[str] | None = None):
        path = fx_path or DEFAULT_FX_PATH
        with open(path, encoding="utf-8") as f:
            raw = json.load(f)
        self.currencies: list[str] = list(raw.get("_meta", {}).get("supported_currencies", ["CAD", "EUR", "USD", "GBP"]))
        self.eoy_to_cad: dict[int, dict[str, float]] = {
            int(yr): {k.upper(): float(v) for k, v in rates.items()}
            for yr, rates in raw["eoy_to_cad"].items()
        }
        if overrides:
            self.apply_overrides(overrides)

    def apply_overrides(self, overrides: list[str]):
        """
        Parse CLI overrides of the form '2026:EUR=1.6250' (CAD per 1 unit, or relative to CAD).
        Also supports '2026:EUR/CAD=1.6250' or '2026:EUR/USD=1.08'.
        """
        for spec in overrides:
            # Format: YEAR:CCY=RATE (in CAD) or YEAR:FROM/TO=RATE
            yr_part, rest = spec.strip().split(":", 1)
            yr = int(yr_part)
            pair, val_s = rest.split("=", 1)
            rate_val = float(val_s)
            if yr not in self.eoy_to_cad:
                nearest = self._nearest_year(yr)
                self.eoy_to_cad[yr] = dict(self.eoy_to_cad[nearest])
            pair = pair.strip().upper()
            if "/" in pair:
                c_from, c_to = pair.split("/", 1)
                to_cad = self.eoy_to_cad[yr].get(c_to, 1.0)
                self.eoy_to_cad[yr][c_from] = round(rate_val * to_cad, 6)
                for c in (c_from, c_to):
                    if c not in self.currencies:
                        self.currencies.append(c)
            else:
                self.eoy_to_cad[yr][pair] = rate_val
                if pair not in self.currencies:
                    self.currencies.append(pair)

    def _nearest_year(self, year: int) -> int:
        avail = sorted(self.eoy_to_cad.keys())
        if year <= avail[0]:
            return avail[0]
        if year >= avail[-1]:
            return avail[-1]
        return min(avail, key=lambda y: abs(y - year))

    def get_eoy_rate(self, from_ccy: str, base_ccy: str, year: int) -> float:
        """Return EOY units of `base_ccy` per 1 unit of `from_ccy` for `year`."""
        fc = from_ccy.upper()
        bc = base_ccy.upper()
        if fc == bc:
            return 1.0
        yr = year if year in self.eoy_to_cad else self._nearest_year(year)
        row = self.eoy_to_cad[yr]
        if fc not in row:
            raise ValueError(f"Currency {fc!r} not found in FX table for year {yr}")
        if bc not in row:
            raise ValueError(f"Base currency {bc!r} not found in FX table for year {yr}")
        return round(row[fc] / row[bc], 6)

    def convert_transactions(self, txs: list[dict], base_ccy: str) -> list[dict]:
        """Return enriched copies of transactions with EOY FX rate and converted amounts."""
        bc = base_ccy.upper()
        out = []
        for t in txs:
            yr = int(t["tx_date"][:4])
            orig_ccy = t["currency"].upper()
            rate = self.get_eoy_rate(orig_ccy, bc, yr)
            d_conv = round(float(t["debit"]) * rate, 2)
            c_conv = round(float(t["credit"]) * rate, 2)
            r = dict(t)
            r["base_currency"] = bc
            r["eoy_fx_rate"] = rate
            r["debit_base"] = d_conv
            r["credit_base"] = c_conv
            r["net_base"] = round(c_conv - d_conv, 2)
            out.append(r)
        return out
