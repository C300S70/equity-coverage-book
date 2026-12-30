#!/usr/bin/env python3
"""Verify an institutional driver-tree v2 load against its manifest and workbook."""
import argparse
import hashlib
import json
import os
import sqlite3
import sys

import openpyxl


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--db", required=True)
    ap.add_argument("--manifest", required=True)
    ap.add_argument("--workbook", required=True)
    a = ap.parse_args()
    ok = True

    def check(cond, msg):
        nonlocal ok
        print(("PASS " if cond else "FAIL ") + msg)
        if not cond:
            ok = False

    m = json.load(open(a.manifest))
    model_id = m["model_id"]
    con = sqlite3.connect(a.db)
    con.row_factory = sqlite3.Row
    wv = openpyxl.load_workbook(a.workbook, data_only=True)
    wf = openpyxl.load_workbook(a.workbook, data_only=False)

    # 1. estimates vs workbook
    mism = n = 0
    for b in m["bindings"]:
        if b["role"] != "forecast":
            continue
        sheet = b["sheet"]
        cell0 = b["cell"].split(":")[0]
        col0 = "".join(ch for ch in cell0 if ch.isalpha())
        row0 = int("".join(ch for ch in cell0 if ch.isdigit()))
        for i, y in enumerate(m["fc_years"]):
            w = wv[sheet].cell(row0, 9 + i).value
            r = con.execute("SELECT value FROM estimate WHERE scenario_id=? AND concept_id=? "
                            "AND year=?", (f"{model_id}-base", b["concept"], y)).fetchone()
            n += 1
            if r is None or abs(r[0] - float(w)) > 0.01:
                mism += 1
    check(mism == 0, f"estimates match the Build forecast cells ({n} checked)")

    # 2. assumptions vs workbook (drivers on Forecasts + DCF inputs)
    mism = n = 0
    for b in m["bindings"]:
        if b["sheet"] == "Forecasts" and b["role"] == "assumption":
            row = int("".join(ch for ch in b["cell"].split(":")[0] if ch.isdigit()))
            for i, y in enumerate(m["fc_years"]):
                w = wv["Forecasts"].cell(row, 9 + i).value
                r = con.execute("SELECT value FROM assumption WHERE scenario_id=? AND concept_id=? "
                                "AND from_year=?", (f"{model_id}-base", b["concept"], y)).fetchone()
                n += 1
                if r is None or abs(r[0] - float(w)) > 1e-9:
                    mism += 1
    check(mism == 0, f"forecast driver assumptions match the Forecasts cells ({n} checked)")

    # 3. core inputs present
    if m.get("model_type") == "bank":
        need = ["risk_free_rate", "erp", "beta", "cost_of_equity", "terminal_growth", "price",
                "shares_outstanding", "book_value_per_share"]
    else:
        need = ["risk_free_rate", "erp", "beta", "cost_of_debt", "wacc", "terminal_growth",
                "price", "shares_outstanding", "net_debt"]
    missing = [c for c in need if con.execute(
        "SELECT COUNT(*) FROM assumption WHERE concept_id=?", (c,)).fetchone()[0] == 0
        and con.execute("SELECT COUNT(*) FROM valuation WHERE metric=?", (c,)).fetchone()[0] == 0]
    check(not missing, f"core inputs present {missing}")
    # 4. invariants
    orphan = 0
    for t in ("estimate", "assumption", "valuation"):
        orphan += con.execute(
            f"SELECT COUNT(*) FROM {t} x LEFT JOIN binding b ON x.binding_id=b.binding_id "
            "WHERE x.binding_id IS NULL OR b.binding_id IS NULL").fetchone()[0]
    check(orphan == 0, "no orphan estimate, assumption or valuation row")
    typed = con.execute("SELECT COUNT(*) FROM binding WHERE role='forecast' AND "
                        "(formula IS NULL OR formula='')").fetchone()[0]
    check(typed == 0, f"every forecast binding carries a formula ({typed} typed)")

    # 5. DCF replay + reverse DCF (fcff names only; bank model checks below)
    bank = m.get("model_type") == "bank"
    if bank:
        sv = con.execute("SELECT value FROM valuation WHERE scenario_id=? AND metric='share_value'",
                         (f"{model_id}-base",)).fetchone()[0]
        wb_sv = wv["DCF"]["C%d" % int([b["cell"] for b in m["bindings"]
                                        if b["concept"] == "share_value" and b["sheet"] == "DCF"][0][1:])].value
        check(abs(sv - wb_sv) < 0.01, f"bank excess-return value {sv:.2f} equals the DCF tab {wb_sv:.2f}")
        fcff = []
    else:
        fcff = [r[0] for r in con.execute(
            "SELECT value FROM estimate WHERE scenario_id=? AND concept_id='fcff' ORDER BY year",
            (f"{model_id}-base",))]
        w = con.execute("SELECT value FROM assumption WHERE scenario_id=? AND concept_id='wacc'",
                        (f"{model_id}-base",)).fetchone()[0]
        g = con.execute("SELECT value FROM assumption WHERE scenario_id=? AND "
                        "concept_id='terminal_growth'", (f"{model_id}-base",)).fetchone()[0]
        sh = con.execute("SELECT value FROM assumption WHERE scenario_id=? AND "
                         "concept_id='shares_outstanding'", (f"{model_id}-base",)).fetchone()[0]
        nd = con.execute("SELECT value FROM valuation WHERE scenario_id=? AND metric='net_debt'",
                         (f"{model_id}-base",)).fetchone()[0]
        mi = con.execute("SELECT value FROM valuation WHERE scenario_id=? AND "
                         "metric='minority_interest'", (f"{model_id}-base",)).fetchone()[0]
        stored = con.execute("SELECT value FROM valuation WHERE scenario_id=? AND "
                             "metric='share_value' AND method='dcf'", (f"{model_id}-base",)).fetchone()[0]
        n = len(fcff)
        pv = sum(cf / (1 + w) ** (0.5 + i) for i, cf in enumerate(fcff))
        tv = fcff[-1] * (1 + g) / (w - g)
        v0 = (pv + tv / (1 + w) ** n - nd - mi) / sh
        check(abs(v0 - stored) < 0.01,
              f"DCF replay {v0:.2f} equals stored value per share {stored:.2f} (mid-year, WACC {w:.4f})")
        price = con.execute("SELECT value FROM assumption WHERE scenario_id=? AND concept_id='price'",
                            (f"{model_id}-base",)).fetchone()[0]
        evm = price * sh + nd + mi
        implied = ((evm - pv) * (1 + w) ** n * w - fcff[-1]) / ((evm - pv) * (1 + w) ** n + fcff[-1])
        st_g = con.execute("SELECT value FROM valuation WHERE scenario_id=? AND "
                           "metric='implied_terminal_growth'", (f"{model_id}-base",)).fetchone()[0]
        check(abs(implied - st_g) < 1e-6,
              f"reverse DCF implied growth {implied*100:.2f} pct equals stored {st_g*100:.2f} pct")

    # 6. file hash + version chain + change_log
    h = hashlib.sha256(open(a.workbook, "rb").read()).hexdigest()
    fh = con.execute("SELECT file_hash FROM model WHERE model_id=?", (model_id,)).fetchone()[0]
    check(h == fh, "model file_hash matches the v2 workbook on disk")
    vs = con.execute("SELECT version_id, version_no, parent_version_id, change_log "
                     "FROM version ORDER BY version_no").fetchall()
    chain = all(vs[i]["parent_version_id"] == vs[i - 1]["version_id"] for i in range(1, len(vs)))
    check(chain and bool(vs[-1]["change_log"]),
          f"version chain intact through v{vs[-1]['version_no']} with a change_log")

    # 7. exposure
    exp = con.execute("SELECT status, sensitivity, confidence FROM exposure WHERE model_id=? "
                      "AND factor_class='rate'", (model_id,)).fetchone()
    check(exp is not None and exp["status"] == "quantified",
          f"rate exposure quantified ({exp['sensitivity'] if exp else None} pct per +100 bp)")
    print("counts:", {t: con.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0]
                      for t in ("scenario", "binding", "assumption", "estimate", "valuation",
                                "consensus", "exposure", "version")})
    raise SystemExit(0 if ok else 1)


if __name__ == "__main__":
    main()
