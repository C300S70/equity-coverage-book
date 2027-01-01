#!/usr/bin/env python3
"""Book audit: the three invariants, the book convention, replay and exposure coverage.

Prints, for every database of the book, whether the lineage chain holds, whether
any number is orphaned or any forecast typed, whether the market inputs sit on
the frozen convention, whether a replay of the stored FCFF series reproduces the
stored share value, and how much of the exposure panel is quantified. Then runs
the cross-model queries the thesis claims (rates, FX, commodities) including
their coverage.

Usage:
  python scripts/audit_book.py --db a.db b.db ...
"""
import argparse
import json
import os
import sqlite3

CONV_ERP = 0.042
SNAPSHOT = "2026-12-29"


def q1(con, sql, args=()):
    r = con.execute(sql, args).fetchone()
    return r[0] if r else None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--db", nargs="+", required=True)
    a = ap.parse_args()
    total_fail = 0
    rows_val, rows_cov = [], []

    print("== 1. LINEAGE, INVARIANTS, CONVENTION, REPLAY")
    for path in a.db:
        con = sqlite3.connect(path)
        con.row_factory = sqlite3.Row
        mid = q1(con, "SELECT model_id FROM model")
        vs = con.execute("SELECT version_id, version_no, parent_version_id, facts_hash, "
                         "assumptions_hash, bindings_hash, change_log FROM version "
                         "ORDER BY version_no").fetchall()
        chain = all((vs[i]["parent_version_id"] == vs[i-1]["version_id"]) for i in range(1, len(vs)))
        chain = chain and (vs[0]["parent_version_id"] is None)
        # facts and bindings may only move in a version that carries a change_log
        fh_stable = True
        for i in range(1, len(vs)):
            log = q1(con, "SELECT change_log FROM version WHERE version_id=?",
                     (vs[i]["version_id"],))
            if not log and (vs[i]["facts_hash"] != vs[i-1]["facts_hash"]
                            or vs[i]["bindings_hash"] != vs[i-1]["bindings_hash"]):
                fh_stable = False
        orphan = (q1(con, "SELECT COUNT(*) FROM estimate e LEFT JOIN binding b ON "
                         "e.binding_id=b.binding_id WHERE e.binding_id IS NULL OR b.binding_id IS NULL")
                  + q1(con, "SELECT COUNT(*) FROM assumption x LEFT JOIN binding b ON "
                            "x.binding_id=b.binding_id WHERE x.binding_id IS NULL OR b.binding_id IS NULL")
                  + q1(con, "SELECT COUNT(*) FROM valuation v LEFT JOIN binding b ON "
                            "v.binding_id=b.binding_id WHERE v.binding_id IS NULL OR b.binding_id IS NULL"))
        typed = q1(con, "SELECT COUNT(*) FROM binding WHERE role='forecast' AND "
                        "(formula IS NULL OR formula='')")
        snap = q1(con, "SELECT market_snapshot_date FROM model")
        erp = q1(con, "SELECT value FROM assumption WHERE concept_id='erp' AND value IS NOT NULL "
                      "ORDER BY assumption_id LIMIT 1")
        rf = q1(con, "SELECT value FROM assumption WHERE concept_id='risk_free_rate' AND "
                     "value IS NOT NULL ORDER BY assumption_id LIMIT 1")
        price = q1(con, "SELECT value FROM assumption WHERE concept_id='price' AND value IS NOT NULL "
                        "ORDER BY assumption_id LIMIT 1")
        val = q1(con, "SELECT value FROM valuation WHERE metric='share_value' AND scenario_id "
                      "IN (SELECT scenario_id FROM scenario WHERE code='base') LIMIT 1")
        wsum = q1(con, "SELECT SUM(weight) FROM scenario")
        logok = True
        for vrow in vs[1:]:
            try:
                lj = json.loads(vrow["change_log"] or "[]")
                if not lj:
                    logok = False
            except Exception:
                logok = False
        beta_basis = q1(con, "SELECT DISTINCT basis FROM assumption WHERE concept_id='beta' LIMIT 1")
        basis_ok = beta_basis in (None, "damodaran_industry")
        # the other convention families (multiples, consensus, exposure) carry no replay here
        fcff = [r[0] for r in con.execute(
            "SELECT e.value FROM estimate e JOIN scenario sc ON e.scenario_id=sc.scenario_id "
            "WHERE sc.code='base' AND e.concept_id='fcff' ORDER BY e.year")]
        rep_ok = None
        if fcff:
            w = q1(con, "SELECT a.value FROM assumption a JOIN scenario sc ON a.scenario_id="
                        "sc.scenario_id WHERE sc.code='base' AND a.concept_id='wacc' LIMIT 1")
            g = q1(con, "SELECT a.value FROM assumption a JOIN scenario sc ON a.scenario_id="
                        "sc.scenario_id WHERE sc.code='base' AND a.concept_id='terminal_growth' LIMIT 1")
            sh = q1(con, "SELECT a.value FROM assumption a JOIN scenario sc ON a.scenario_id="
                         "sc.scenario_id WHERE sc.code='base' AND a.concept_id='shares_outstanding' LIMIT 1")
            nd = q1(con, "SELECT v.value FROM valuation v JOIN scenario sc ON v.scenario_id="
                         "sc.scenario_id WHERE sc.code='base' AND v.metric='net_debt' LIMIT 1")
            mi = q1(con, "SELECT v.value FROM valuation v JOIN scenario sc ON v.scenario_id="
                         "sc.scenario_id WHERE sc.code='base' AND v.metric='minority_interest' LIMIT 1")
            if None not in (w, g, sh, nd, mi):
                n = len(fcff)
                pv = sum(cf / (1 + w) ** (0.5 + i) for i, cf in enumerate(fcff))
                tv = fcff[-1] * (1 + g) / (w - g)
                rep = (pv + tv / (1 + w) ** n - nd - mi) / sh
                rep_ok = abs(rep - val) < 0.05
        else:
            nis = [r[0] for r in con.execute(
                "SELECT e.value FROM estimate e JOIN scenario sc ON e.scenario_id=sc.scenario_id "
                "WHERE sc.code='base' AND e.concept_id='net_income' ORDER BY e.year")]
            ke = q1(con, "SELECT a.value FROM assumption a JOIN scenario sc ON a.scenario_id="
                         "sc.scenario_id WHERE sc.code='base' AND a.concept_id='cost_of_equity' LIMIT 1")
            g = q1(con, "SELECT a.value FROM assumption a JOIN scenario sc ON a.scenario_id="
                        "sc.scenario_id WHERE sc.code='base' AND a.concept_id='terminal_growth' LIMIT 1")
            sh0 = q1(con, "SELECT a.value FROM assumption a JOIN scenario sc ON a.scenario_id="
                          "sc.scenario_id WHERE sc.code='base' AND a.concept_id='shares_outstanding' LIMIT 1")
            bvps0 = q1(con, "SELECT a.value FROM assumption a JOIN scenario sc ON a.scenario_id="
                            "sc.scenario_id WHERE sc.code='base' AND a.concept_id='book_value_per_share' LIMIT 1")
            def drv(cid):
                return q1(con, "SELECT a.value FROM assumption a JOIN scenario sc ON a.scenario_id="
                               "sc.scenario_id WHERE sc.code='base' AND a.concept_id=? "
                               "ORDER BY a.from_year LIMIT 1", (cid,))
            dp, tp, px = drv("dividend_payout"), drv("total_payout"), drv("buyback_price")
            if nis and None not in (ke, g, sh0, bvps0, dp, tp, px):
                s_, bv_, bvps_ = sh0, bvps0 * sh0, bvps0
                pv = 0.0
                ex_last = 0.0
                for i, ni in enumerate(nis):
                    dv = ni * dp
                    bbx = ni * (tp - dp)
                    s2 = s_ - bbx / px
                    bv2 = bv_ + ni - dv - bbx
                    ex = (ni / bv_ - ke) * bvps_
                    pv += ex / (1 + ke) ** (i + 0.5)
                    s_, bv_, bvps_ = s2, bv2, bv2 / s2
                    ex_last = ex
                rep = bvps0 + pv + ex_last * (1 + g) / (ke - g) / (1 + ke) ** len(nis)
                rep_ok = abs(rep - val) < 0.05
        sens = q1(con, "SELECT sensitivity FROM exposure WHERE model_id=? AND factor_class='rate'",
                  (mid,))
        ok = (chain and fh_stable and orphan == 0 and typed == 0 and snap == SNAPSHOT
              and erp is not None and abs(erp - CONV_ERP) < 1e-9
              and wsum is not None and abs(wsum - 1.0) < 1e-3 and logok and basis_ok
              and rep_ok is not False)
        total_fail += 0 if ok else 1
        rep_txt = "n/a" if rep_ok is None else ("ok" if rep_ok else "FAIL")
        print(f"  {mid:10s} v{len(vs):<2d} chain={'ok' if chain else 'BROKEN'} "
              f"facts_hash_stable={'yes' if fh_stable else 'no'} orphan={orphan} typed={typed} "
              f"snapshot={snap} erp={erp} rf={rf} price={price} wsum={wsum} log={logok} "
              f"beta_basis={beta_basis} replay={rep_txt}")
        rows_val.append(dict(model=mid, value=val, price=price, rate_sens=sens))
        for r in con.execute("SELECT factor_class, status, sensitivity, confidence FROM exposure "
                             "WHERE model_id=? ORDER BY factor_class", (mid,)):
            rows_cov.append((mid, r["factor_class"], r["status"], r["sensitivity"],
                             r["confidence"]))
        con.close()
    print(f"  models failing a gate: {total_fail}")

    print("\n== 2. QUERY: VALUE, PRICE, RATE SENSITIVITY ACROSS THE BOOK")
    print(f"  {'model':10s} {'value/sh':>10s} {'price':>10s} {'upside':>9s} "
          f"{'dV per +100bp (%)':>18s}")
    for r in rows_val:
        up = (r["value"] / r["price"] - 1) if r["value"] and r["price"] else None
        print(f"  {r['model']:10s} {r['value'] if r['value'] else 0:10.2f} "
              f"{r['price']:10.2f} {(up*100 if up is not None else 0):8.1f}% "
              f"{(r['rate_sens'] if r['rate_sens'] is not None else 0):18.1f}")

    print("\n== 3. EXPOSURE PANEL COVERAGE")
    for m in sorted({r[0] for r in rows_cov}):
        cells = [f"{c}:{s}" + (f"({v:.1f})" if v is not None else "") for mm, c, s, v, _ in rows_cov if mm == m]
        print(f"  {m:10s} " + "  ".join(cells))
    qfx = sum(1 for r in rows_cov if r[1] == "fx" and r[2] == "quantified")
    qcm = sum(1 for r in rows_cov if r[1] == "commodity" and r[2] == "quantified")
    qrt = sum(1 for r in rows_cov if r[1] == "rate" and r[2] == "quantified")
    n = len(a.db)
    print(f"  coverage: rate {qrt}/{n} quantified, fx {qfx}/{n}, commodity {qcm}/{n}")


if __name__ == "__main__":
    main()
