#!/usr/bin/env python3
"""Verify the UCB ESEF load (schema v0.3).

Checks: facts against the workbook cells, estimates against the FCFF forecast
block and the NWC forecast block, EBIT and FCFF rebuilds, the balance-sheet tie,
the net debt build, the invariants, the file hash. A reported fact that does not
tie to the workbook formula is printed as OBSERVATION, never silently fixed
(UCB FY2021: net profit 1,058 reported vs 1,059 from the tagged components).

Usage:
  python scripts/verify_ucb.py --db ../goldset/UCB/ucb_book.db \
      --workbook ../goldset/UCB/recalc/UCB_model_v1.xlsx
"""
import argparse
import hashlib
import os
import sqlite3
import sys

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from load_ucb import (IS_FACTS, IS_FORMULA, BS_ROWS, BS_FORMULA, CF_ROWS, FCONCEPT,
                      NWC_FCONCEPT, YEARS, FIN_KEY)

MODEL = "UCB-2025"
COLS = "BCDEF"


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

    # 1. typed facts against the workbook cells
    mism, n, obs = 0, 0, []
    for sheet, rows in [("Income Statement", IS_FACTS), ("Balance Sheet", BS_ROWS),
                        ("Cash Flow", CF_ROWS)]:
        for concept, row in rows.items():
            for i, fy in enumerate(YEARS):
                wval = wb[sheet][f"{COLS[i]}{row}"].value
                if wval is None or isinstance(wval, str):
                    continue
                r = con.execute("SELECT value FROM fact WHERE fact_id=?",
                                (f"UCB-{fy}-{concept}",)).fetchone()
                if r is None:
                    mism += 1
                    continue
                n += 1
                wire = wval if concept in ("eps_basic", "diluted_eps", "dps") else float(wval) * 1e6
                if abs(r[0] - wire) > 1:
                    mism += 1
    check(mism == 0, f"facts match the workbook statement cells ({n} checked)")

    # 2. reported facts on formula rows: tie to the formula, record the gap
    nmis, nn = 0, 0
    for sheet, rows in [("Income Statement", IS_FORMULA), ("Balance Sheet", BS_FORMULA)]:
        for concept, row in rows.items():
            k = FIN_KEY.get(concept, concept)
            for i, fy in enumerate(YEARS):
                wval = wb[sheet][f"{COLS[i]}{row}"].value
                if wval is None or isinstance(wval, str):
                    continue
                r = con.execute("SELECT value FROM fact WHERE fact_id=?",
                                (f"UCB-{fy}-{concept}",)).fetchone()
                if r is None:
                    continue
                nn += 1
                d = abs(r[0] - float(wval) * 1e6)
                if d > 1:
                    obs.append(f"{fy} {concept}: reported {r[0] / 1e6:.0f} vs workbook "
                               f"{float(wval):.0f} (diff {d / 1e6:.0f})")
                if d > 5e6:
                    nmis += 1
    check(nmis == 0, f"reported totals tie to the workbook formulas ({nn} checked, tolerance 5 M EUR)")
    for o in obs:
        print("OBSERVATION", o)

    # 3. estimates against the forecast block
    est_mism, ne = 0, 0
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

    # 4. FCFF rebuild
    for yr in (2026, 2030):
        vals = {r["concept_id"]: r["value"] for r in con.execute(
            "SELECT concept_id, value FROM estimate WHERE concept_id IN "
            "('nopat','dna','capex','change_nwc','fcff') AND year=?", (yr,))}
        rebuilt = vals["nopat"] + vals["dna"] - vals["capex"] - vals["change_nwc"]
        check(abs(rebuilt - vals["fcff"]) < 0.01,
              f"FCFF rebuild {yr}: {rebuilt:.1f} equals stored {vals['fcff']:.1f}")

    # 5. EBIT rebuild on the forecast block
    for yr in (2026, 2028, 2030):
        est = {r["concept_id"]: r["value"] for r in con.execute(
            "SELECT concept_id, value FROM estimate WHERE year=? AND concept_id IN "
            "('gross_profit','sales_marketing','rnd','general_admin','other_op_income','ebit')",
            (yr,))}
        rebuilt = (est["gross_profit"] - est["sales_marketing"] - est["rnd"]
                   - est["general_admin"] + est["other_op_income"])
        check(abs(rebuilt - est["ebit"]) < 0.5,
              f"EBIT rebuild {yr}: {rebuilt:.1f} equals stored {est['ebit']:.1f}")

    # 6. balance sheet tie from the facts, every year
    bad = []
    for fy in YEARS:
        f = {r["concept_id"]: r["value"] for r in con.execute(
            "SELECT concept_id, value FROM fact WHERE fact_id LIKE ? AND method='xbrl'",
            (f"UCB-{fy}-%",))}
        lhs = f.get("total_assets")
        rhs = (f.get("total_liabilities") or 0) + (f.get("equity") or 0)
        if lhs is None or abs(lhs - rhs) > 1:
            bad.append(fy)
    check(not bad, f"assets = liabilities + equity from the facts, every year {bad}")

    # 7. net debt build
    f25 = {r["concept_id"]: r["value"] for r in con.execute(
        "SELECT concept_id, value FROM fact WHERE fact_id LIKE 'UCB-FY2025-%'")}
    nd = (f25["borrowings_noncurrent"] + f25["bonds_noncurrent"] + f25["borrowings_current"]
          + f25["bonds_current"] - f25["cash"])
    stored_nd = con.execute("SELECT value FROM valuation WHERE metric='net_debt'").fetchone()
    check(stored_nd is not None and abs(stored_nd[0] - nd / 1e6) < 0.01,
          f"net debt 2025 = {nd / 1e6:.0f} M EUR (stored {stored_nd[0] if stored_nd else None})")

    # 8. D&A provenance
    dna = con.execute("SELECT method, COUNT(*) FROM fact WHERE concept_id='dna' GROUP BY method"
                      ).fetchall()
    check([(r[0], r[1]) for r in dna] == [("manual", 5)],
          f"D&A stored as method=manual for all 5 years {[(r[0], r[1]) for r in dna]}")

    # 8b. FX exposure row ties to the manual revenue share fact
    ex = con.execute("SELECT sensitivity FROM exposure WHERE model_id=? AND factor_class='fx'",
                     (MODEL,)).fetchone()
    share = con.execute("SELECT value FROM fact WHERE fact_id='UCB-FY2025-revenue_share_usd'"
                        ).fetchone()
    check(ex is not None and share is not None and abs(ex[0] - 10 * share[0]) < 1e-9,
          f"FX exposure row: {ex[0] if ex else 'missing'} = 10 x revenue share (pct per 10 pct move) "
          f"{share[0] if share else 'missing'}")

    # 9. invariants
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

    # 10. file hash
    h = hashlib.sha256(open(a.workbook, "rb").read()).hexdigest()
    fh = con.execute("SELECT file_hash FROM model WHERE model_id=?", (MODEL,)).fetchone()[0]
    check(h == fh, "model file_hash matches the workbook on disk")

    print("\ncounts:")
    for t in ["concept", "issuer", "filing", "fact", "model", "scenario", "binding",
              "assumption", "estimate", "valuation", "version"]:
        print(f"  {t:12s} {con.execute(f'SELECT COUNT(*) FROM {t}').fetchone()[0]}")
    raise SystemExit(0 if ok else 1)


if __name__ == "__main__":
    main()
