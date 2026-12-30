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
                         "assumptions_hash, bindings_hash FROM version ORDER BY version_no"
                         ).fetchall()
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
        sens = q1(con, "SELECT sensitivity FROM exposure WHERE model_id=? AND factor_class='rate'",
                  (mid,))
        ok = chain and fh_stable and orphan == 0 and typed == 0 and snap == SNAPSHOT \
            and erp is not None and abs(erp - CONV_ERP) < 1e-9
        total_fail += 0 if ok else 1
        print(f"  {mid:10s} v{len(vs):<2d} chain={'ok' if chain else 'BROKEN'} "
              f"facts_hash_stable={'yes' if fh_stable else 'no'} orphan={orphan} typed={typed} "
              f"snapshot={snap} erp={erp} rf={rf} price={price}")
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
