#!/usr/bin/env python3
"""
build_strips.py

Collects gilt strip prices from every Tradeweb export in tradeweb_raw/ into
strips.json, for gilt-holdings.html (its "Strip" comparator, e.g. UKS Sep 2036).

fetch_gilt_data.py skips strips (they're not gilts the explorer charts), so
without this the Holdings app only had the one-off strip history file and its
valuation date stuck at that file's last day. Each daily Tradeweb export has
every strip's price, so this picks them up from all of them -- the history
file included, since it's in the same folder and format.

New prices are merged into the existing strips.json (a later file wins for
the same strip and date), so history is never lost if old exports are
removed from tradeweb_raw/.

Usage:
    python build_strips.py
"""

import json
import os
from datetime import datetime, timezone

import pandas as pd

from fetch_gilt_data import _parse_tw_date, discover_tradeweb_raw_files

OUT_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "strips.json")
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]


def load_existing():
    try:
        with open(OUT_FILE, encoding="utf-8") as f:
            data = json.load(f)
    except (OSError, ValueError):
        return {}
    return {s["isin"]: {"maturity": s["maturity"],
                        "points": {p[0]: p for p in s.get("series", [])}}
            for s in data.get("strips", [])}


def read_strip_rows(path):
    try:
        if path.lower().endswith((".xlsx", ".xls")):
            df = pd.read_excel(path, dtype=str)
            df.columns = [str(c).strip() for c in df.columns]
        else:
            df = pd.read_csv(path, encoding="utf-8-sig", dtype=str)
    except Exception as e:  # noqa: BLE001
        print(f"  could not read {path}: {e}")
        return []
    needed = {"Close of Business Date", "ISIN", "Type", "Maturity", "Clean Price"}
    if needed - set(df.columns):
        return []
    rows = []
    for _, r in df.iterrows():
        if str(r["Type"]).strip().lower() != "strips":
            continue
        date = _parse_tw_date(r["Close of Business Date"])
        mat = _parse_tw_date(r["Maturity"])
        price = pd.to_numeric(r["Clean Price"], errors="coerce")
        yld = pd.to_numeric(r.get("Yield"), errors="coerce")
        if pd.isna(date) or pd.isna(mat) or pd.isna(price) or date.weekday() >= 5:
            continue
        rows.append((str(r["ISIN"]).strip(), mat.strftime("%Y-%m-%d"), date.strftime("%Y-%m-%d"),
                     round(float(price), 6), None if pd.isna(yld) else round(float(yld), 6)))
    return rows


def main():
    strips = load_existing()
    files = discover_tradeweb_raw_files()
    added = 0
    for path in files:
        for isin, mat, date, price, yld in read_strip_rows(path):
            s = strips.setdefault(isin, {"maturity": mat, "points": {}})
            if date not in s["points"]:
                added += 1
            s["points"][date] = [date, price, yld]
    out = []
    for isin, s in sorted(strips.items(), key=lambda kv: kv[1]["maturity"]):
        m = datetime.strptime(s["maturity"], "%Y-%m-%d")
        out.append({"isin": isin, "name": f"UKS {MONTHS[m.month - 1]} {m.year}", "maturity": s["maturity"],
                    "series": [s["points"][d] for d in sorted(s["points"])]})
    with open(OUT_FILE, "w", encoding="utf-8") as f:
        json.dump({"generated": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
                   "notes": "Gilt strip clean prices (= dirty; strips pay no coupon) and yields from the "
                            "Tradeweb exports in tradeweb_raw/. series: [date, clean_price, yield].",
                   "strips": out}, f, separators=(",", ":"))
    latest = max((s["series"][-1][0] for s in out if s["series"]), default="none")
    print(f"strips.json: {len(out)} strips from {len(files)} files, {added} new prices, latest {latest}")


if __name__ == "__main__":
    main()
