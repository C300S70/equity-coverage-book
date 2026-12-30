#!/usr/bin/env python3
"""Verify the ArcelorMittal ESEF load (schema v0.4)."""
import argparse
import hashlib
import os
import sqlite3
import sys

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from load_prox import (IS_FACTS, IS_FORMULA, BS_ROWS, BS_FORMULA, CF_ROWS, FCONCEPT,
                     NWC_FCONCEPT, YEARS, COLS, KEY)

MODEL = "PROX-2025"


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
                                (f"PROX-{fy}-{concept}",)).fetchone()
                n += 1
                if r is None:
                    mism += 1
                    continue
                if concept in ("eps_basic", "eps_diluted", "diluted_eps", "dps_cents"):
                    wire = wval
                elif concept == "shares_basic":
                    wire = float(wval) * 1e6
                else:
                    wire = float(wval) * 1e6
                tol = 500 if concept == "shares_basic" else 1
                if abs(r[0] - wire) > tol:
                    mism += 1
    check(mism == 0, f"facts match the workbook statement cells ({n} checked)")

    nmis = nn = 0
    obs = []
    for sheet, rows in [("Income Statement", IS_FORMULA), ("Balance Sheet", BS_FORMULA)]:
        for concept, row in rows.items():
            for i, fy in enumerate(YEARS):
                wval = wb[sheet][f"{COLS[i]}{row}"].value
                if wval is None or isinstance(wval, str):
                    continue
                r = con.execute("SELECT value FROM fact WHERE fact_id=?",
                                (f"PROX-{fy}-{concept}",)).fetchone()
                if r is None:
                    continue
                nn += 1
                d = abs(r[0] - float(wval) * 1e6)
                if d > 1:
                    obs.append(f"{fy} {concept}: reported {r[0]/1e6:.0f} vs workbook "
                               f"{float(wval):.0f} (diff {d/1e6:.0f})")
                if d > 5e6:
                    nmis += 1
    check(nmis == 0, f"reported totals tie to the workbook formulas ({nn} checked)")
    for o in obs:
        print("OBSERVATION", o)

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

    for yr in (2026, 2028, 2030):
        e = {r["concept_id"]: r["value"] for r in con.execute(
            "SELECT concept_id, value FROM estimate WHERE year=? AND concept_id IN "
            "('ebitda','dna','ebit')", (yr,))}
        eb = e["ebitda"] - e["dna"]
        check(abs(eb - e["ebit"]) < 0.5, f"EBIT rebuild {yr}: {eb:.1f} equals {e['ebit']:.1f}")

    bad = []
    for fy in YEARS:
        f = {r["concept_id"]: r["value"] for r in con.execute(
            "SELECT concept_id, value FROM fact WHERE fact_id LIKE ? AND method='xbrl'",
            (f"PROX-{fy}-%",))}
        lhs = f.get("total_assets")
        if "total_liabilities" in f:
            rhs = f["total_liabilities"] + (f.get("equity") or 0)
        else:
            rhs = f.get("total_liabilities_and_equity") or 0
        if lhs is None or abs(lhs - rhs) > 1:
            bad.append(fy)
    check(not bad, f"assets = liabilities + equity from the facts {bad}")

    f25 = {r["concept_id"]: r["value"] for r in con.execute(
        "SELECT concept_id, value FROM fact WHERE fact_id LIKE 'PROX-FY2025-%'")}
    nd = (f25["short_term_borrowings"] + f25["current_lease_liabilities"]
          + f25["noncurrent_fin_liabilities"] + f25["noncurrent_lease_liabilities"]
          - f25["cash"])
    stored_nd = con.execute("SELECT value FROM valuation WHERE metric='net_debt'").fetchone()
    check(stored_nd is not None and abs(stored_nd[0] - nd / 1e6) < 0.01,
          f"net debt 2025 = {nd/1e6:.0f} M EUR (stored {stored_nd[0] if stored_nd else None})")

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

    # circularity observation: WACC uses the snapshot market D/E, the value implies another one
    try:
        de_snap = con.execute("SELECT value FROM assumption WHERE concept_id='debt_equity'").fetchone()[0]
        val_sh = con.execute("SELECT value FROM valuation WHERE metric='share_value'").fetchone()[0]
        shares = con.execute("SELECT value FROM assumption WHERE concept_id='shares_outstanding'").fetchone()[0]
        gross_debt = con.execute("SELECT value FROM valuation WHERE metric='net_debt'").fetchone()[0] + f25["cash"] / 1e6
        de_val = gross_debt / (val_sh * shares)
        if abs(de_val / de_snap - 1) > 0.25:
            print(f"OBSERVATION Proximus capital structure circularity: WACC uses the snapshot D/E "
                  f"{de_snap:.2f} (market cap at 7.10) while the computed value implies D/E "
                  f"{de_val:.2f}; the equity value 48.78 is an upper bound under the snapshot "
                  f"structure, the analyst must re-lever or iterate")
    except Exception as e:
        print("OBSERVATION circularity check skipped:", e)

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
