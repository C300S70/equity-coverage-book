#!/usr/bin/env python3
"""Verify the JPMorgan bank load (schema v0.4, equity-side valuation)."""
import argparse
import hashlib
import os
import sqlite3
import sys

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from load_jpm import (IS_FACTS, IS_FORMULA, BS_ROWS, BS_FORMULA, CF_ROWS, YEARS, COLS)

MODEL = "JPM-2025"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--db", required=True)
    ap.add_argument("--workbook", required=True)
    a = ap.parse_args()
    ok = True

    def check(cond, msg):
        nonlocal ok
        print(("PASS " if cond else "FAIL ") + msg)
        if not cond:
            ok = False

    con = sqlite3.connect(a.db)
    con.row_factory = sqlite3.Row
    wb = openpyxl.load_workbook(a.workbook, data_only=True)

    mism = n = 0
    for sheet, rows in [("Income Statement", IS_FACTS), ("Balance Sheet", BS_ROWS),
                        ("Cash Flow", CF_ROWS)]:
        for concept, row in rows.items():
            for i, fy in enumerate(YEARS):
                wval = wb[sheet][f"{COLS[i]}{row}"].value
                if wval is None or isinstance(wval, str):
                    continue
                r = con.execute("SELECT value FROM fact WHERE fact_id=?",
                                (f"JPM-{fy}-{concept}",)).fetchone()
                n += 1
                if r is None:
                    mism += 1
                    continue
                if concept in ("shares_diluted", "shares_outstanding"):
                    wire, tol = float(wval) * 1e6, 500
                else:
                    wire, tol = float(wval) * 1e6, 1
                if abs(r[0] - wire) > tol:
                    mism += 1
    check(mism == 0, f"facts match the workbook statement cells ({n} checked)")

    bad = []
    for fy in YEARS:
        f = {r["concept_id"]: r["value"] for r in con.execute(
            "SELECT concept_id, value FROM fact WHERE fact_id LIKE ? AND method='xbrl'",
            (f"JPM-{fy}-%",))}
        if abs(f["assets"] - f["total_liabilities"] - f["equity"]) > 1:
            bad.append("balance " + fy)
        if f.get("pre_tax") is not None:
            if abs(f["nil"] + f["noninterest_income"] - f["noninterest_expense"]
                   - f["provision"] - f["pre_tax"]) > 1:
                bad.append("income " + fy)
    check(not bad, f"bank identities hold from the facts: assets = liabilities + equity and "
                   f"pre-tax = NII + fees - expenses - provision {bad}")

    # forecast chain
    e26 = {r["concept_id"]: r["value"] for r in con.execute(
        "SELECT concept_id, value FROM estimate WHERE year=2026")}
    e30 = {r["concept_id"]: r["value"] for r in con.execute(
        "SELECT concept_id, value FROM estimate WHERE year=2030")}
    check(abs(e26["revenue_net"] - e26["nil"] - e26["noninterest_income"]) < 1,
          f"forecast 2026: net revenue = NII + fees ({e26['revenue_net']:.0f})")
    check(abs(e30["eps_diluted"] - e30["net_income"] / 2696.0) < 0.01,
          f"forecast 2030: EPS = net income / shares ({e30['eps_diluted']:.2f})")

    v = {r["metric"]: r["value"] for r in con.execute("SELECT metric, value FROM valuation")}
    rhs = v["book_value_per_share"] + v["sum_pv_excess_return"] + v["pv_terminal_value"]
    check(abs(v["share_value"] - rhs) < 0.01,
          f"bank valuation adds up: BVPS {v['book_value_per_share']:.2f} + PV excess "
          f"{v['sum_pv_excess_return']:.2f} + PV terminal {v['pv_terminal_value']:.2f} "
          f"= {v['share_value']:.2f}")
    check(abs(v["price_to_book"] - 311.19 / v["book_value_per_share"]) < 0.01,
          f"price / book = {v['price_to_book']:.2f}")

    orphan_e = con.execute("SELECT COUNT(*) FROM estimate e LEFT JOIN binding b ON "
                           "e.binding_id=b.binding_id WHERE e.binding_id IS NULL OR "
                           "b.binding_id IS NULL").fetchone()[0]
    orphan_a = con.execute("SELECT COUNT(*) FROM assumption x LEFT JOIN binding b ON "
                           "x.binding_id=b.binding_id WHERE x.binding_id IS NULL OR "
                           "b.binding_id IS NULL").fetchone()[0]
    typed = con.execute("SELECT COUNT(*) FROM binding WHERE role='forecast' AND "
                        "(formula IS NULL OR formula='')").fetchone()[0]
    check(orphan_e == 0 and orphan_a == 0, "no orphan estimate or assumption rows")
    check(typed == 0, f"forecast bindings carry a formula ({typed} typed)")

    h = hashlib.sha256(open(a.workbook, "rb").read()).hexdigest()
    fh = con.execute("SELECT file_hash FROM model WHERE model_id=?", (MODEL,)).fetchone()[0]
    check(h == fh, "model file_hash matches the workbook on disk")

    print("\nOBSERVATION bank model: no enterprise value, no WACC, no free cash flow; the "
          "valuation stands on book value, return on equity and the cost of equity alone. "
          "The book convention still applies through the risk-free rate, the equity risk "
          "premium and the cost of equity, but the beta is the published bank beta.")
    print("OBSERVATION buyback assumption: the share count shrink default (-3.6 pct a year, "
          "the 5-year median) compounds book value per share; the analyst overwrites it")
    print("counts:")
    for t in ["concept", "issuer", "filing", "fact", "model", "scenario", "binding",
              "assumption", "estimate", "valuation", "version"]:
        print(f"  {t:12s} {con.execute(f'SELECT COUNT(*) FROM {t}').fetchone()[0]}")
    raise SystemExit(0 if ok else 1)


if __name__ == "__main__":
    main()
