#!/usr/bin/env python3
"""Verify the SPCX instantiation (schema v0.3, heterogeneity test).

Checks:
  1. the three scenario weights sum to one and the expected share value equals
     the weighted sum of the three scenario values;
  2. the base DCF recomputes from the stored estimates and assumptions;
  3. the SOTP components recompute the SOTP share value;
  4. invariants: no orphan rows, a forecast is never typed, a version exists;
  5. every vendor-export fact matches the statement cell of the export;
  6. the file hash matches the workbook on disk.

Usage:
  python scripts/verify_spcx.py --db ../goldset/SPCX/spcx_book.db \
      --workbook ../goldset/SPCX/SPCX_valuation_model.xlsx
"""
import argparse
import hashlib
import os
import sqlite3
import sys

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from load_spcx import IS_ROWS, BS_ROWS, CF_ROWS

MODEL = "SPCX-2026"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--db", required=True)
    ap.add_argument("--workbook", required=True)
    ap.add_argument("--json", action="store_true")
    a = ap.parse_args()
    ok = True

    def check(cond, msg):
        nonlocal ok
        if not a.json:
            print(("PASS " if cond else "FAIL ") + msg)
        if not cond:
            ok = False

    con = sqlite3.connect(a.db)
    con.row_factory = sqlite3.Row
    wb = openpyxl.load_workbook(a.workbook, data_only=True)

    # 1. scenario weights and expected share value
    scen = {r["code"]: r["weight"] for r in con.execute(
        "SELECT code, weight FROM scenario WHERE model_id=?", (MODEL,))}
    shares = {}
    for r in con.execute(
            "SELECT s.code, v.value FROM valuation v JOIN scenario s ON s.scenario_id=v.scenario_id "
            "WHERE v.model_id=? AND v.method='dcf' AND v.metric='share_value'", (MODEL,)):
        shares[r["code"]] = r["value"]
    expected = sum(scen[k] * shares[k] for k in scen)
    stored_expected = con.execute(
        "SELECT value FROM valuation WHERE model_id=? AND metric='expected_share_value'",
        (MODEL,)).fetchone()[0]
    check(abs(sum(scen.values()) - 1.0) < 1e-9, f"scenario weights sum to one ({scen})")
    check(abs(expected - stored_expected) < 1e-4,
          f"expected share value {expected:.2f} equals stored {stored_expected:.2f}")

    # 2. base DCF recompute
    wacc = con.execute("SELECT value FROM assumption WHERE model_id=? AND scenario_id=? "
                       "AND concept_id='wacc'", (MODEL, MODEL + "-base")).fetchone()[0]
    g = con.execute("SELECT value FROM assumption WHERE model_id=? AND scenario_id=? "
                    "AND concept_id='terminal_growth' AND basis='analyst'",
                    (MODEL, MODEL + "-base")).fetchone()[0]
    fcff = [r[0] for r in con.execute(
        "SELECT value FROM estimate WHERE model_id=? AND scenario_id=? AND concept_id='fcff' "
        "ORDER BY year", (MODEL, MODEL + "-base"))]
    pv = sum(f / (1 + wacc) ** (i + 0.25) for i, f in enumerate(fcff))
    tv = fcff[-1] * (1 + g) / (wacc - g)
    pv_tv = tv / (1 + wacc) ** 9.25
    cash = con.execute("SELECT value FROM fact WHERE fact_id='SPCX-E-cash_and_st_investments'"
                       ).fetchone()[0] / 1e6
    debt = con.execute("SELECT value FROM fact WHERE fact_id='SPCX-E-total_debt'").fetchone()[0] / 1e6
    sh = con.execute("SELECT value FROM assumption WHERE model_id=? AND concept_id='shares_outstanding'",
                     (MODEL,)).fetchone()[0]
    per_share = (pv + pv_tv + cash - debt) / sh
    stored = shares["base"]
    check(abs(per_share - stored) < 0.01,
          f"base DCF recomputes to {per_share:.2f} USD (stored {stored:.2f})")

    # 2b. FCFF rebuild with the normalised sign convention: capex positive,
    # change in NWC signed (positive = cash outflow)
    for yr in (2026, 2030):
        vals = {r[0]: r[1] for r in con.execute(
            "SELECT concept_id, value FROM estimate WHERE model_id=? AND scenario_id=? AND year=? "
            "AND concept_id IN ('nopat','dna','capex','change_nwc','fcff')",
            (MODEL, MODEL + "-base", yr))}
        rebuilt = vals["nopat"] + vals["dna"] - vals["capex"] - vals["change_nwc"]
        check(abs(rebuilt - vals["fcff"]) < 0.01,
              f"FCFF rebuild {yr}: {rebuilt:.1f} equals stored {vals['fcff']:.1f}")

    # 3. SOTP recompute
    ev = con.execute("SELECT SUM(value) FROM sotp_component WHERE model_id=?", (MODEL,)).fetchone()[0]
    sotp_ps = (ev + cash - debt) / sh
    sotp_stored = con.execute(
        "SELECT value FROM valuation WHERE model_id=? AND method='sotp' AND metric='share_value'",
        (MODEL,)).fetchone()[0]
    check(abs(sotp_ps - sotp_stored) < 0.01,
          f"SOTP recomputes to {sotp_ps:.2f} USD (stored {sotp_stored:.2f})")

    # 4. invariants
    orphan_e = con.execute("SELECT COUNT(*) FROM estimate e LEFT JOIN binding b "
                           "ON e.binding_id=b.binding_id WHERE e.binding_id IS NULL "
                           "OR b.binding_id IS NULL").fetchone()[0]
    typed = con.execute("SELECT COUNT(*) FROM binding WHERE role='forecast' AND "
                        "(formula IS NULL OR formula='')").fetchone()[0]
    orphan_v = con.execute("SELECT COUNT(*) FROM valuation v LEFT JOIN binding b "
                           "ON v.binding_id=b.binding_id WHERE v.binding_id IS NULL "
                           "OR b.binding_id IS NULL").fetchone()[0]
    orphan_a = con.execute("SELECT COUNT(*) FROM assumption x LEFT JOIN binding b "
                           "ON x.binding_id=b.binding_id WHERE x.binding_id IS NULL "
                           "OR b.binding_id IS NULL").fetchone()[0]
    ver = con.execute("SELECT COUNT(*) FROM version").fetchone()[0]
    check(orphan_e == 0, f"no orphan estimate rows ({orphan_e})")
    check(typed == 0, f"forecast bindings carry a formula ({typed} typed)")
    check(orphan_v == 0, f"no orphan valuation rows ({orphan_v})")
    check(orphan_a == 0, f"no orphan assumption rows ({orphan_a})")
    chain = con.execute("SELECT COUNT(*) FROM version WHERE version_no > 1 AND (parent_version_id IS NULL OR change_log IS NULL)").fetchone()[0]
    check(ver >= 1 and chain == 0, f"version chain intact ({ver} versions, {chain} broken links)")

    # 5. facts vs export cells
    periods = {"B": 2023, "C": 2024, "D": 2025, "E": None}
    mism = 0
    n = 0
    for sheet, rows in [("Income Statement", IS_ROWS), ("Balance Sheet", BS_ROWS),
                        ("Cash Flow", CF_ROWS)]:
        for concept, row in rows.items():
            for col in "BCDE":
                wval = wb[sheet][f"{col}{row}"].value
                if wval is None or isinstance(wval, str):
                    continue
                r = con.execute("SELECT value FROM fact WHERE fact_id=?",
                                (f"SPCX-{col}-{concept}",)).fetchone()
                if r is None:
                    mism += 1
                    continue
                n += 1
                wire = abs(float(wval)) * 1e6 if concept == "capex" else float(wval) * 1e6
                if abs(r[0] - wire) > 1:
                    mism += 1
    check(mism == 0, f"vendor facts match the export cells ({n} facts checked)")

    # 6. hash
    h = hashlib.sha256(open(a.workbook, "rb").read()).hexdigest()
    fh = con.execute("SELECT file_hash FROM model WHERE model_id=?", (MODEL,)).fetchone()[0]
    check(h == fh, "model file_hash matches the workbook on disk")

    if not a.json:
        print("\ncounts:")
        for t in ["concept", "issuer", "model", "scenario", "binding", "assumption", "estimate",
                  "valuation", "sotp_component", "consensus", "fact", "version"]:
            print(f"  {t:15s} {con.execute(f'SELECT COUNT(*) FROM {t}').fetchone()[0]}")
    raise SystemExit(0 if ok else 1)


if __name__ == "__main__":
    main()
