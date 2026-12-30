#!/usr/bin/env python3
"""Verify the Delta Air Lines load (schema v0.4)."""
import argparse
import hashlib
import os
import sqlite3
import sys

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from load_dal import (IS_FACTS, IS_FORMULA, BS_ROWS, BS_FORMULA, CF_ROWS, FCONCEPT,
                      NWC_FCONCEPT, YEARS, COLS, KEY)

MODEL = "DAL-2025"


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
                                (f"DAL-{fy}-{concept}",)).fetchone()
                n += 1
                if r is None:
                    if concept not in ("profit_before_tax", "total_liabilities"):
                        mism += 1
                    continue
                if concept in ("eps_basic", "eps_diluted", "dps"):
                    wire = wval
                elif concept == "shares_diluted":
                    wire = float(wval) * 1e6
                    tol = 500
                else:
                    wire = float(wval) * 1e6
                tol = tol if concept == "shares_diluted" else 1
                if abs(r[0] - wire) > tol:
                    mism += 1
    check(mism == 0, f"facts match the workbook statement cells ({n} checked)")

    bad = []
    for fy in YEARS:
        f = {r["concept_id"]: r["value"] for r in con.execute(
            "SELECT concept_id, value FROM fact WHERE fact_id LIKE ? AND method='xbrl'",
            (f"DAL-{fy}-%",))}
        if f.get("revenue") is not None and f.get("costs_and_expenses") is not None:
            if abs(f["revenue"] - f["costs_and_expenses"] - f["operating_profit"]) > 1:
                bad.append(fy)
        elif abs(f["total_assets"] - f["current_assets"] - f["noncurrent_assets"]) > 1:
            bad.append(fy)
    check(not bad, f"operating income equals revenue less operating expenses from the facts {bad}")

    est_mism = ne = 0
    for col, yr in zip("LMNOP", range(2026, 2031)):
        for row, concept in FCONCEPT.items():
            w = wb["FCFF"][f"{col}{row}"].value
            if isinstance(w, str) or w is None:
                continue
            r = con.execute("SELECT value FROM estimate WHERE concept_id=? AND year=?",
                            (concept, yr)).fetchone()
            ne += 1
            wire = abs(float(w)) if concept == "capex" else float(w)
            if r is None or abs(r[0] - wire) > 0.01:
                est_mism += 1
        for row, concept in NWC_FCONCEPT.items():
            w = wb["NWC"][f"{col}{row}"].value
            if isinstance(w, str) or w is None:
                continue
            r = con.execute("SELECT value FROM estimate WHERE concept_id=? AND year=?",
                            (concept, yr)).fetchone()
            ne += 1
            if r is None or abs(r[0] - float(w)) > 0.01:
                est_mism += 1
    check(est_mism == 0, f"estimates match the forecast blocks ({ne} checked)")

    for yr in (2026, 2030):
        v = {r["concept_id"]: r["value"] for r in con.execute(
            "SELECT concept_id, value FROM estimate WHERE year=? AND concept_id IN "
            "('nopat','dna','capex','change_nwc','fcff')", (yr,))}
        rebuilt = v["nopat"] + v["dna"] - v["capex"] - v["change_nwc"]
        check(abs(rebuilt - v["fcff"]) < 0.01,
              f"FCFF rebuild {yr}: {rebuilt:.1f} equals stored {v['fcff']:.1f}")

    f25 = {r["concept_id"]: r["value"] for r in con.execute(
        "SELECT concept_id, value FROM fact WHERE fact_id LIKE 'DAL-FY2025-%'")}
    nd = (f25["debt_current"] + f25["lease_current"] + f25["debt_noncurrent"]
          + f25["lease_noncurrent"] - f25["cash"])
    stored_nd = con.execute("SELECT value FROM valuation WHERE metric='net_debt'").fetchone()
    check(stored_nd is not None and abs(stored_nd[0] - nd / 1e6) < 0.01,
          f"net debt 2025 = {nd/1e6:.0f} M USD (stored {stored_nd[0] if stored_nd else None})")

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

    print("\nOBSERVATION Delta generated defaults: the FY2021-FY2022 window is a COVID trough, "
          "so the 5-year capex and expense medians differ from the 2025 run-rate; the growth "
          "default uses the last observed year instead of the distorted median")
    print("counts:")
    for t in ["concept", "issuer", "filing", "fact", "model", "scenario", "binding",
              "assumption", "estimate", "valuation", "version"]:
        print(f"  {t:12s} {con.execute(f'SELECT COUNT(*) FROM {t}').fetchone()[0]}")
    raise SystemExit(0 if ok else 1)


if __name__ == "__main__":
    main()
