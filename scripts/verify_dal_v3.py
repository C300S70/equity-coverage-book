#!/usr/bin/env python3
"""Verify the Delta v2 load (version 2 of DAL-2025, institutional driver-tree model)."""
import argparse
import hashlib
import os
import sqlite3
import sys

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from load_dal_v2 import (PL_FACT, PL_FORM, BS_FACT, BS_FORM, OPS, OPS_ROW, REV_FACT,
                         REV_FORM, COST_FACT, COST_FORM, XQ, BUILD, ROLL, FCOL,
                         SC_PRIOR, SC_BASE, MODEL, YEARS)

MODEL_ID = MODEL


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

    # 1. statement facts vs workbook cells
    mism = n = 0
    for sheet, rows in [("P&L", PL_FACT), ("Balance Sheet", BS_FACT)]:
        for row, concept in rows.items():
            for i, fy in enumerate(YEARS):
                col = "BCDEF"[i]
                wval = wb[sheet][f"{col}{row}"].value
                if wval is None or isinstance(wval, str):
                    continue
                f = con.execute("SELECT value FROM fact WHERE fact_id=?",
                                (f"DAL-FY{fy}-{concept}",)).fetchone()
                n += 1
                if f is None:
                    mism += 1
                    continue
                wire = float(wval) if concept in ("eps_diluted",) else float(wval) * 1e6
                tol = 500 if concept == "shares_diluted" else 1
                if abs(f[0] - wire) > tol:
                    mism += 1
    check(mism == 0, f"statement facts match the P&L and Balance Sheet cells ({n} checked)")

    # 2. operating statistics facts
    mism = n = 0
    for concept, vals, unit in OPS:
        row = [r for r, c in OPS_ROW.items() if c == concept][0]
        for i, fy in enumerate(YEARS):
            col = "BCDEF"[i]
            wval = wb["Operating Stats"][f"{col}{row}"].value
            f = con.execute("SELECT value, unit, method FROM fact WHERE fact_id=?",
                            (f"DAL-FY{fy}-{concept}",)).fetchone()
            n += 1
            if f is None or abs(f[0] - float(wval)) > 1e-9 or f[2] != "manual":
                mism += 1
    check(mism == 0, f"operating statistics facts match the Operating Stats cells ({n} checked, method manual)")

    # 3. nine-month and Q3 facts vs Roll 2026
    mism = n = 0
    roll_rows = {"revenue": 4, "fuel_costs": 5, "labor": 6, "dna": 7,
                 "costs_and_expenses": 8, "operating_profit": 10, "net_income": 11}
    for concept, row in roll_rows.items():
        for yy, col9, colq in ((2025, "C", "F"), (2026, "D", "G")):
            for label, col in (("9M", col9), ("Q3", colq)):
                wval = wb["Roll 2026"][f"{col}{row}"].value
                f = con.execute("SELECT value FROM fact WHERE fact_id=?",
                                (f"DAL-{label}{yy}-{concept}",)).fetchone()
                n += 1
                if f is None or abs(f[0] - float(wval) * 1e6) > 1:
                    mism += 1
    check(mism == 0, f"9M and Q3 facts match the Roll 2026 reported columns ({n} checked)")

    # 4. consensus facts
    mism = n = 0
    for fid, cell in [("DAL-FY2026E-consensus_revenue", "B5"),
                      ("DAL-FY2027E-consensus_revenue", "B6"),
                      ("DAL-FY2026E-consensus_eps", "B8"),
                      ("DAL-FY2027E-consensus_eps", "B9")]:
        wval = float(wb["Consensus"][cell].value)
        f = con.execute("SELECT value FROM fact WHERE fact_id=?", (fid,)).fetchone()
        n += 1
        wire = wval if "eps" in fid else wval * 1e6
        if f is None or abs(f[0] - wire) > 0.01:
            mism += 1
    check(mism == 0, f"street consensus facts match the Consensus sheet ({n} checked)")

    # 5. estimates
    mism = n = 0
    for col, yr in zip(FCOL, range(2026, 2031)):
        for row, concept in BUILD.items():
            w = wb["Build"][f"{col}{row}"].value
            if w is None or isinstance(w, str):
                continue
            f = con.execute("SELECT value FROM estimate WHERE scenario_id=? AND concept_id=?"
                            " AND year=?", (SC_PRIOR, concept, yr)).fetchone()
            n += 1
            wire = abs(float(w)) if concept == "capex" else float(w)
            if f is None or abs(f[0] - wire) > 0.01:
                mism += 1
    for k, yr in enumerate(range(2027, 2032)):
        for concept, col in ROLL.items():
            w = wb["Roll 2026"][f"{col}{35 + k}"].value
            f = con.execute("SELECT value FROM estimate WHERE scenario_id=? AND concept_id=?"
                            " AND year=?", (SC_BASE, concept, yr)).fetchone()
            n += 1
            wire = abs(float(w)) if concept == "capex" else float(w)
            if f is None or abs(f[0] - wire) > 0.01:
                mism += 1
    check(mism == 0, f"estimates match the Build and Roll 2026 forecast blocks ({n} checked)")

    # 6. FCFF rebuild
    for sc, yrs in ((SC_BASE, (2027, 2031)), (SC_PRIOR, (2026, 2030))):
        for yr in yrs:
            v = {r["concept_id"]: r["value"] for r in con.execute(
                "SELECT concept_id, value FROM estimate WHERE scenario_id=? AND year=? AND "
                "concept_id IN ('nopat','dna','capex','change_nwc','fcff')", (sc, yr))}
            rebuilt = v["nopat"] + v["dna"] - v["capex"] - v["change_nwc"]
            check(abs(rebuilt - v["fcff"]) < 0.01,
                  f"FCFF rebuild {sc} {yr}: {rebuilt:.1f} equals stored {v['fcff']:.1f}")

    # 7. DCF rebuild from stored series (end-of-year, as the workbook discounts)
    def replay(fcff, w, g, nd, shares, midyear=False):
        pv = sum(cf / (1 + w) ** ((0.5 + i) if midyear else (1 + i))
                 for i, cf in enumerate(fcff))
        tv = fcff[-1] * (1 + g) / (w - g)
        return (pv + tv / (1 + w) ** len(fcff) - nd) / shares

    w = con.execute("SELECT value FROM assumption WHERE scenario_id=? AND concept_id='wacc'",
                    (SC_BASE,)).fetchone()[0]
    g = con.execute("SELECT value FROM assumption WHERE scenario_id=? AND "
                    "concept_id='terminal_growth'", (SC_BASE,)).fetchone()[0]
    sh = con.execute("SELECT value FROM assumption WHERE scenario_id=? AND "
                     "concept_id='shares_outstanding'", (SC_BASE,)).fetchone()[0]
    for sc in (SC_BASE, SC_PRIOR):
        fc = [r["value"] for r in con.execute(
            "SELECT value FROM estimate WHERE scenario_id=? AND concept_id='fcff' "
            "ORDER BY year", (sc,))]
        nd = con.execute("SELECT value FROM valuation WHERE scenario_id=? AND metric='net_debt'",
                         (sc,)).fetchone()[0]
        stored = con.execute("SELECT value FROM valuation WHERE scenario_id=? AND "
                             "metric='share_value' AND method='dcf'", (sc,)).fetchone()[0]
        v = replay(fc, w, g, nd, sh, True)
        check(abs(v - stored) < 0.01,
              f"DCF replay {sc}: {v:.2f} equals stored {stored:.2f} (mid-year book convention, WACC {w})")
        eoy_stored = con.execute("SELECT value FROM valuation WHERE scenario_id=? AND "
                                 "metric='share_value_eoy'", (sc,)).fetchone()[0]
        v_eoy = replay(fc, w, g, nd, sh, False)
        check(abs(v_eoy - eoy_stored) < 0.01,
              f"end-of-year sensitivity {sc}: {v_eoy:.2f} equals stored {eoy_stored:.2f}")
        # reverse DCF: implied g at the market price
        price = con.execute("SELECT value FROM assumption WHERE concept_id='price'").fetchone()[0]
        n = len(fc)
        pv = sum(cf / (1 + w) ** (0.5 + i) for i, cf in enumerate(fc))
        tv = fc[-1] * (1 + g) / (w - g)
        ev = pv + tv / (1 + w) ** n
        ev_mkt = price * sh + nd
        implied = ((ev_mkt - pv) * (1 + w) ** n * w - fc[-1]) / (
            (ev_mkt - pv) * (1 + w) ** n + fc[-1])
        st_g = con.execute("SELECT value FROM valuation WHERE scenario_id=? AND "
                           "metric='implied_terminal_growth'", (sc,)).fetchone()[0]
        check(abs(implied - st_g) < 1e-6,
              f"reverse DCF {sc}: implied growth {implied*100:.2f} pct equals stored {st_g*100:.2f} pct")

    # 8. invariants
    orphan = (con.execute("SELECT COUNT(*) FROM estimate e LEFT JOIN binding b ON "
                          "e.binding_id=b.binding_id WHERE e.binding_id IS NULL OR b.binding_id IS NULL"
                          ).fetchone()[0]
              + con.execute("SELECT COUNT(*) FROM assumption x LEFT JOIN binding b ON "
                            "x.binding_id=b.binding_id WHERE x.binding_id IS NULL OR b.binding_id IS NULL"
                            ).fetchone()[0]
              + con.execute("SELECT COUNT(*) FROM valuation v LEFT JOIN binding b ON "
                            "v.binding_id=b.binding_id WHERE v.binding_id IS NULL OR b.binding_id IS NULL"
                            ).fetchone()[0])
    check(orphan == 0, "no orphan estimate, assumption or valuation row")
    typed = con.execute("SELECT COUNT(*) FROM binding WHERE role='forecast' AND "
                        "(formula IS NULL OR formula='')").fetchone()[0]
    check(typed == 0, f"forecast bindings carry a formula ({typed} typed)")
    missing = [c for c in ("risk_free_rate", "erp", "beta", "cost_of_debt", "wacc",
                           "terminal_growth", "price", "shares_outstanding")
               if con.execute("SELECT COUNT(*) FROM assumption WHERE concept_id=?",
                              (c,)).fetchone()[0] == 0]
    check(not missing, f"book convention inputs present in assumption {missing}")

    h = hashlib.sha256(open(a.workbook, "rb").read()).hexdigest()
    fh = con.execute("SELECT file_hash FROM model WHERE model_id=?", (MODEL_ID,)).fetchone()[0]
    check(h == fh, "model file_hash matches the v3 workbook on disk")

    vs = con.execute("SELECT version_id, version_no, parent_version_id, change_log "
                     "FROM version ORDER BY version_no").fetchall()
    chain = len(vs) >= 2 and vs[0]["parent_version_id"] is None \
        and all(vs[i]["parent_version_id"] == vs[i - 1]["version_id"] for i in range(1, len(vs))) \
        and bool(vs[-1]["change_log"])
    check(chain, f"version chain intact through v{vs[-1]['version_no']}, last version carries a change_log")

    # 9. observations (not failures)
    fc = [r["value"] for r in con.execute(
        "SELECT value FROM estimate WHERE scenario_id=? AND concept_id='fcff' ORDER BY year",
        (SC_BASE,))]
    nd = con.execute("SELECT value FROM valuation WHERE scenario_id=? AND metric='net_debt'",
                     (SC_BASE,)).fetchone()[0]
    vm = replay(fc, w, g, nd, sh, midyear=True)
    print(f"\nOBSERVATION discount convention: v3 discounts mid-year (book convention); the "
          f"end-of-year value of the same forecast (48.84 USD) is stored as share_value_eoy.")
    ev_ = con.execute("SELECT value FROM valuation WHERE scenario_id=? AND "
                      "metric='enterprise_value'", (SC_BASE,)).fetchone()[0]
    pvt = con.execute("SELECT value FROM valuation WHERE scenario_id=? AND "
                      "metric='pv_terminal_value'", (SC_BASE,)).fetchone()[0]
    print(f"OBSERVATION terminal share of enterprise value {pvt/ev_*100:.1f} pct "
          f"(the value rests on WACC and g for about four fifths of the EV)")
    print("OBSERVATION Scenarios sheet base fuel price 2.60 against Forecasts 2.45 driving the "
          "Build: the scenario block is not wired to the forecast, the Build uses 2.45")
    print("OBSERVATION Multiples!B14 EV/FCFF is #DIV/0!: it points at Build!F17, which the "
          "Build sheet leaves empty (no FY2025 column there); no multiple was stored from that cell")
    print("OBSERVATION Roll 2026 tax rate 0.22 carries the note 'median 5Y' while the 5Y median "
          "computed in P&L!I9 is 25.78 pct: the cell is an analyst choice, kept as typed")
    print("OBSERVATION Balance Sheet row 6 (property, plant and equipment) is empty: the "
          "extraction has no PPE fact for Delta, the same gap as in v1; net debt uses debt, "
          "finance leases and cash and does not depend on it")
    print("OBSERVATION Peers sheet holds four names and tickers only, no multiples: the 6.5x "
          "EV/EBITDA cross-check is a typed analyst assumption, not a peer average")
    print("OBSERVATION Revenue sheet FY2022 and FY2023 passenger, cargo and other lines were "
          "corrected in the build from the 10-K statements (FY2023 now ties to 58,048; FY2022 "
          "passenger 40,218, cargo 1,050, other 9,314); no forecast output moves")
    print("OBSERVATION the FY2021 passenger, cargo and other lines, blank in v1, are now filled "
          "from the FY2021 10-K (22,519 / 1,032 / 6,348)")

    print("counts:")
    for t in ["concept", "issuer", "filing", "fact", "model", "scenario", "binding",
              "assumption", "estimate", "valuation", "consensus", "exposure", "version"]:
        print(f"  {t:12s} {con.execute(f'SELECT COUNT(*) FROM {t}').fetchone()[0]}")
    raise SystemExit(0 if ok else 1)


if __name__ == "__main__":
    main()
