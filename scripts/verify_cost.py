#!/usr/bin/env python3
"""Verify the Costco generated model load (schema v0.3).

Checks: facts against the workbook statement cells, estimates against the FCFF
forecast block, the FCFF rebuild with the normalised sign convention, the
invariants, the file hash.

Usage:
  python scripts/verify_cost.py --db ../goldset/COST/cost_book.db \
      --workbook ../goldset/COST/recalc/COST_model_v1.xlsx
"""
import argparse
import hashlib
import os
import sqlite3
import sys

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from load_cost import IS_ROWS, BS_ROWS, CF_ROWS, FCONCEPT, NWC_FCONCEPT, YEARS

MODEL = "COST-2026"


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

    mism = 0
    n = 0
    for sheet, rows in [("Income Statement", IS_ROWS), ("Balance Sheet", BS_ROWS),
                        ("Cash Flow", CF_ROWS)]:
        for concept, row in rows.items():
            for i, fy in enumerate(YEARS):
                col = openpyxl.utils.get_column_letter(2 + i)
                wval = wb[sheet][f"{col}{row}"].value
                if wval is None or isinstance(wval, str):
                    continue
                r = con.execute("SELECT value FROM fact WHERE fact_id=?",
                                (f"COST-{fy}-{concept}",)).fetchone()
                if r is None:
                    mism += 1
                    continue
                n += 1
                wire = wval if concept == "diluted_eps" else float(wval) * 1e6
                if abs(r[0] - wire) > 1:
                    mism += 1
    check(mism == 0, f"facts match the workbook statement cells ({n} checked)")

    est_mism = 0
    ne = 0
    for col, yr in zip("QRSTU", range(2027, 2032)):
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
    check(est_mism == 0, f"estimates match the FCFF forecast block ({ne} checked)")

    for yr in (2027, 2031):
        vals = {r[0]: r[1] for r in con.execute(
            "SELECT concept_id, value FROM estimate WHERE concept_id IN "
            "('nopat','dna','capex','change_nwc','fcff') AND year=?", (yr,))}
        rebuilt = vals["nopat"] + vals["dna"] - vals["capex"] - vals["change_nwc"]
        check(abs(rebuilt - vals["fcff"]) < 0.01,
              f"FCFF rebuild {yr}: {rebuilt:.1f} equals stored {vals['fcff']:.1f}")

    comp = {r[0]: r[1] for r in con.execute(
        "SELECT concept_id, value FROM assumption WHERE concept_id IN "
        "('risk_free_rate','erp','beta','cost_of_debt','cost_of_debt_after_tax',"
        "'equity_weight','debt_weight','wacc','terminal_growth')")}
    if comp:
        ke = comp["risk_free_rate"] + comp["beta"] * comp["erp"]
        wacc_calc = comp["equity_weight"] * ke + comp["debt_weight"] * comp["cost_of_debt_after_tax"]
        check(abs(wacc_calc - comp["wacc"]) < 1e-5,
              f"WACC build: ke {ke:.4%} wacc {wacc_calc:.4%} equals stored {comp['wacc']:.4%}")
        wacc = comp["wacc"]
        g = comp["terminal_growth"]
        fcff = [r[0] for r in con.execute(
            "SELECT value FROM estimate WHERE concept_id='fcff' ORDER BY year")]
        pv = sum(f / (1 + wacc) ** (i + 0.5) for i, f in enumerate(fcff))
        tv = fcff[-1] * (1 + g) / (wacc - g)
        ev = pv + tv / (1 + wacc) ** 5
        nd = con.execute("SELECT value FROM valuation WHERE metric='net_debt'").fetchone()[0]
        sh = con.execute("SELECT value FROM fact WHERE fact_id='COST-FY2026-diluted_shares'"
                         ).fetchone()[0] / 1e6
        ps = (ev - nd) / sh
        stored_ps = con.execute("SELECT value FROM valuation WHERE metric='share_value'"
                                ).fetchone()[0]
        check(abs(ps - stored_ps) < 0.01,
              f"DCF recomputes to {ps:.2f} USD per share (stored {stored_ps:.2f})")

    orphan_e = con.execute("SELECT COUNT(*) FROM estimate e LEFT JOIN binding b ON "
                           "e.binding_id=b.binding_id WHERE e.binding_id IS NULL OR "
                           "b.binding_id IS NULL").fetchone()[0]
    typed = con.execute("SELECT COUNT(*) FROM binding WHERE role='forecast' AND "
                        "(formula IS NULL OR formula='')").fetchone()[0]
    orphan_a = con.execute("SELECT COUNT(*) FROM assumption x LEFT JOIN binding b ON "
                           "x.binding_id=b.binding_id WHERE x.binding_id IS NULL OR "
                           "b.binding_id IS NULL").fetchone()[0]
    check(orphan_e == 0 and orphan_a == 0, "no orphan estimate or assumption rows")
    check(typed == 0, f"forecast bindings carry a formula ({typed} typed)")

    h = hashlib.sha256(open(a.workbook, "rb").read()).hexdigest()
    fh = con.execute("SELECT file_hash FROM model WHERE model_id=?", (MODEL,)).fetchone()[0]
    check(h == fh, "model file_hash matches the workbook on disk")

    print("\ncounts:")
    for t in ["concept", "issuer", "filing", "fact", "model", "scenario", "binding",
              "assumption", "estimate", "version"]:
        print(f"  {t:12s} {con.execute(f'SELECT COUNT(*) FROM {t}').fetchone()[0]}")
    raise SystemExit(0 if ok else 1)


if __name__ == "__main__":
    main()
