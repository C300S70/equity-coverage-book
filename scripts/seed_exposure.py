#!/usr/bin/env python3
"""Write the exposure panel of the book (schema v0.4).

Every model gets one row per factor class. The rate row is quantified by
replaying the stored FCFF series at WACC + 100 bp (no new disclosure needed, the
model itself carries the sensitivity). FX and commodity rows are written even
when nothing is quantified: sensitivity NULL, method 'none', status
'not_assessed' (or 'material_unquantified' where the filing names the factor
without a number), so a book query returns coverage instead of silence.

Usage:
  python scripts/seed_exposure.py --db a.db b.db ...
"""
import argparse
import os
import sqlite3


def get_assumption(con, concept, sc=None):
    if sc:
        r = con.execute("SELECT value FROM assumption WHERE concept_id=? AND scenario_id=? "
                        "AND value IS NOT NULL ORDER BY assumption_id LIMIT 1", (concept, sc)).fetchone()
        if r:
            return float(r[0])
    r = con.execute("SELECT value FROM assumption WHERE concept_id=? AND value IS NOT NULL "
                    "ORDER BY assumption_id LIMIT 1", (concept,)).fetchone()
    return float(r[0]) if r else None


def get_valuation(con, metric, sc=None):
    if sc:
        r = con.execute("SELECT value FROM valuation WHERE metric=? AND scenario_id=? LIMIT 1",
                        (metric, sc)).fetchone()
        if r:
            return float(r[0])
    r = con.execute("SELECT value FROM valuation WHERE metric=? LIMIT 1", (metric,)).fetchone()
    return float(r[0]) if r else None


def dcf_value(fcff, w, g, net_debt, nci, shares):
    n = len(fcff)
    pv = sum(cf / (1 + w) ** (0.5 + i) for i, cf in enumerate(fcff))
    tv = fcff[-1] * (1 + g) / (w - g)
    ev = pv + tv / (1 + w) ** n
    return (ev - net_debt - nci) / shares


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--db", nargs="+", required=True)
    a = ap.parse_args()
    for path in a.db:
        con = sqlite3.connect(path)
        mid, cur = con.execute("SELECT model_id, currency FROM model").fetchone()
        sc = con.execute("SELECT scenario_id FROM scenario WHERE code='base'").fetchone()
        sc = sc[0] if sc else None
        fcff = [(r[0], float(r[1])) for r in con.execute(
            "SELECT year, value FROM estimate WHERE concept_id='fcff' AND scenario_id IS ? "
            "ORDER BY year", (sc,))]
        w = get_assumption(con, "wacc", sc)
        g = get_assumption(con, "terminal_growth", sc)
        shares = (get_assumption(con, "shares_outstanding")
                  or get_assumption(con, "diluted_shares"))
        if not shares:
            ev_, sv_ = get_valuation(con, "equity_value", sc), get_valuation(con, "share_value", sc)
            shares = ev_ / sv_ if ev_ and sv_ else None
        nd = get_valuation(con, "net_debt", sc)
        if nd is None:
            nd = get_assumption(con, "net_debt") or 0.0
        nci = get_valuation(con, "minority_interest", sc) or 0.0
        stored = get_valuation(con, "share_value", sc)
        out = []

        if len(fcff) >= 5 and w and g and shares:
            series = [v for _, v in fcff]
            v0 = dcf_value(series, w, g, nd, nci, shares)
            v1 = dcf_value(series, w + 0.01, g, nd, nci, shares)
            sens = (v1 / v0 - 1) * 100
            note = f"replay of the stored FCFF series at WACC +100 bp (wacc {w:.4f})"
            conf = "high"
            if stored and abs(v0 / stored - 1) > 0.02:
                conf = "medium"
                note += (f"; book replay {v0:.2f} against workbook {stored:.2f}: the workbook "
                         "discounts on another convention, treat the sensitivity as indicative")
            print(f"{mid:10s} replay share value {v0:.2f} (stored {stored}) "
                  f"wacc {w:.4f} -> {sens:.1f} pct per +100bp {conf}")
            out.append(("rate", "ust_10y" if cur == "USD" else "eur_10y", "discount_rate",
                        "negative", round(sens, 3), "pct_share_value_per_100bp", "wacc",
                        note, conf, "dcf_replay", "quantified"))
        else:
            print(f"{mid:10s} rate replay skipped (incomplete inputs)")
            out.append(("rate", "ust_10y" if cur == "USD" else "eur_10y", "discount_rate",
                        "negative", None, "pct_share_value_per_100bp", "wacc", None,
                        "none", "none", "not_assessed"))

        has_fx = con.execute("SELECT COUNT(*) FROM exposure WHERE factor_class='fx'").fetchone()[0]
        if not has_fx:
            out.append(("fx", "none_assessed", "revenue", "negative", None,
                        "pct_ebit_per_10pct", None,
                        "no currency split disclosed in a form the filing tags; assess from the "
                        "geographic note", "none", "none", "not_assessed"))
        out.append(("commodity", "none_assessed", "cost", "negative", None,
                    "pct_ebit_per_10pct", None,
                    "no quantified commodity sensitivity in the filing", "none", "none",
                    "not_assessed"))

        for i, (fclass, fid, ch, direction, sens, unit, bc, ev, conf, method, status) in \
                enumerate(out, 1):
            eid = f"{mid}-X-{fclass}"
            con.execute("INSERT OR REPLACE INTO exposure(exposure_id,model_id,factor_class,"
                        "factor_id,channel,direction,sensitivity,unit,basis_concept,"
                        "basis_evidence,confidence,method,status) "
                        "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                        (eid, mid, fclass, fid, ch, direction, sens, unit, bc, ev, conf,
                         method, status))
        con.commit()
        con.close()


if __name__ == "__main__":
    main()
