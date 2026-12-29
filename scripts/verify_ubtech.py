#!/usr/bin/env python3
"""Verify the UBTech instantiation (schema v0.3, third structure).

Checks the load against the workbook and rebuilds the DCF from the stored
estimates. Two observations about the course model are printed (not failures):
the terminal value formula and the discount exponents.

Usage:
  python scripts/verify_ubtech.py --db ../goldset/UBTECH/ubtech_book.db \
      --workbook ../goldset/UBTECH/recalc/UBTECH_CVM_model.xlsx
"""
import argparse
import hashlib
import os
import sqlite3
import sys

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from load_ubtech import IS_ROWS, BS_ROWS, CF_ROWS, FCONCEPT, NWC_FCONCEPT

MODEL = "UBTECH-2026"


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

    # 1. facts vs export cells
    cols = "BCDEFG"
    mism = 0
    n = 0
    for sheet, rows in [("Income Statement", IS_ROWS), ("Balance Sheet", BS_ROWS),
                        ("Cash Flow", CF_ROWS)]:
        for concept, row in rows.items():
            for col in cols:
                wval = wb[sheet][f"{col}{row}"].value
                if wval is None or isinstance(wval, str):
                    continue
                r = con.execute("SELECT value FROM fact WHERE fact_id=?",
                                (f"UBTECH-{col}-{concept}",)).fetchone()
                if r is None:
                    mism += 1
                    continue
                n += 1
                wire = abs(float(wval)) * 1e6 if concept == "capex" else float(wval) * 1e6
                if abs(r[0] - wire) > 1:
                    mism += 1
    check(mism == 0, f"facts match the export cells ({n} checked)")

    # 2. estimates vs FCFF / NWC forecast block
    est_mism = 0
    ne = 0
    for col, yr in zip("LMNOPQRSTU", range(2026, 2036)):
        for row, concept in FCONCEPT.items():
            w = wb["FCFF"][f"{col}{row}"].value
            if w is None or isinstance(w, str):
                continue
            r = con.execute("SELECT value FROM estimate WHERE model_id=? AND concept_id=? AND year=?",
                            (MODEL, concept, yr)).fetchone()
            ne += 1
            wire = abs(float(w)) if concept == "capex" else float(w)
            if r is None or abs(r[0] - wire) > 0.01:
                est_mism += 1
    check(est_mism == 0, f"estimates match the FCFF forecast block ({ne} checked)")

    # 3. WACC build from stored components
    comp = {r[0]: r[1] for r in con.execute(
        "SELECT concept_id, value FROM assumption WHERE model_id=? AND concept_id IN "
        "('risk_free_rate','erp','beta','cost_of_equity','cost_of_debt','tax_rate','wacc')",
        (MODEL,))}
    ke = comp["risk_free_rate"] + comp["beta"] * comp["erp"]
    check(abs(ke - comp["cost_of_equity"]) < 1e-4,
          f"CAPM rebuild ke {ke:.4%} equals stored {comp['cost_of_equity']:.4%}")
    check(abs(comp["cost_of_debt"] * (1 - comp["tax_rate"]) - 0.04675) < 1e-4,
          "after-tax cost of debt ties to the WACC sheet")

    # 4. DCF rebuild from the stored FCFF estimates (exponents as in the DCF sheet)
    wacc = comp["wacc"]
    g = con.execute("SELECT value FROM assumption WHERE model_id=? AND concept_id='terminal_growth'",
                    (MODEL,)).fetchone()[0]
    fcff = [r[0] for r in con.execute(
        "SELECT value FROM estimate WHERE model_id=? AND concept_id='fcff' AND year BETWEEN 2026 "
        "AND 2030 ORDER BY year", (MODEL,))]
    exps = [0.5, 2, 3, 4, 5]
    pv = sum(f / (1 + wacc) ** e for f, e in zip(fcff, exps))
    stored_sum = con.execute("SELECT value FROM valuation WHERE metric='sum_pv_fcff'"
                             ).fetchone()[0]
    check(abs(pv - stored_sum) < 0.1, f"discounted FCFF recombine to {pv:.1f} (stored {stored_sum:.1f})")
    tv_wb = fcff[-1] * (1 + g) / wacc - g
    tv_ok = fcff[-1] * (1 + g) / (wacc - g)
    stored_tv = con.execute("SELECT value FROM valuation WHERE metric='terminal_value'"
                            ).fetchone()[0]
    check(abs(tv_wb - stored_tv) < 0.1, f"terminal value ties to the sheet formula ({stored_tv:.1f})")
    ev = stored_sum + stored_tv / (1 + wacc) ** 5
    stored_ev = con.execute("SELECT value FROM valuation WHERE metric='enterprise_value'"
                            ).fetchone()[0]
    check(abs(ev - stored_ev) < 0.1, f"enterprise value recombines to {ev:.1f} (stored {stored_ev:.1f})")

    # observations (not failures): the sheet formula divides by WACC, not (WACC - g)
    print(f"\nOBSERVATION terminal value formula: sheet TV {tv_wb:.1f}; with the standard "
          f"denominator (WACC - g) it would be {tv_ok:.1f}, EV {stored_sum + tv_ok / (1 + wacc) ** 5:.1f}")
    print("OBSERVATION discount exponents in the DCF sheet: 0.5, 2, 3, 4, 5 "
          "(2026 at mid-year, then year 2, 3, 4, 5)")

    # 5. invariants
    orphan_e = con.execute("SELECT COUNT(*) FROM estimate e LEFT JOIN binding b "
                           "ON e.binding_id=b.binding_id WHERE e.binding_id IS NULL "
                           "OR b.binding_id IS NULL").fetchone()[0]
    typed = con.execute("SELECT COUNT(*) FROM binding WHERE role='forecast' AND "
                        "(formula IS NULL OR formula='')").fetchone()[0]
    orphan_a = con.execute("SELECT COUNT(*) FROM assumption x LEFT JOIN binding b "
                           "ON x.binding_id=b.binding_id WHERE x.binding_id IS NULL "
                           "OR b.binding_id IS NULL").fetchone()[0]
    orphan_v = con.execute("SELECT COUNT(*) FROM valuation v LEFT JOIN binding b "
                           "ON v.binding_id=b.binding_id WHERE v.binding_id IS NULL "
                           "OR b.binding_id IS NULL").fetchone()[0]
    npeer = con.execute("SELECT COUNT(*) FROM peer WHERE model_id=?", (MODEL,)).fetchone()[0]
    check(orphan_e == 0 and orphan_a == 0 and orphan_v == 0, "no orphan estimate, assumption, valuation rows")
    check(typed == 0, f"forecast bindings carry a formula ({typed} typed)")
    check(npeer == 6, f"six peer rows loaded ({npeer})")

    h = hashlib.sha256(open(a.workbook, "rb").read()).hexdigest()
    fh = con.execute("SELECT file_hash FROM model WHERE model_id=?", (MODEL,)).fetchone()[0]
    check(h == fh, "model file_hash matches the workbook on disk")

    print("\ncounts:")
    for t in ["concept", "issuer", "model", "scenario", "binding", "assumption", "estimate",
              "valuation", "peer", "fact", "version"]:
        print(f"  {t:12s} {con.execute(f'SELECT COUNT(*) FROM {t}').fetchone()[0]}")
    raise SystemExit(0 if ok else 1)


if __name__ == "__main__":
    main()
