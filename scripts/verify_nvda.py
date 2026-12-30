#!/usr/bin/env python3
"""Verify the first instantiation of the book schema on the NVIDIA gold-set model.

Checks:
  1. every loaded fact matches the workbook statement cell (unit: millions);
  2. invariants: no orphan number, a forecast is never typed, a version exists;
  3. deterministic recalculation: rebuild the DCF from the estimates and the
     assumptions and compare to the stored value per share;
  4. the model file hash in the database matches the workbook on disk.

Usage:
  python scripts/verify_nvda.py --db ../goldset/NVDA/nvda_book.db \
      --workbook ../goldset/NVDA/NVIDIA_model.xlsx
"""
import argparse
import hashlib
import sqlite3

import openpyxl

IS_ROWS = {"revenue": 2, "cost_of_revenue": 3, "rnd": 5, "sga": 6, "operating_income": 7,
           "income_tax": 12, "net_income": 13, "diluted_eps": 14, "diluted_shares": 15}
BS_ROWS = {"cash": 2, "marketable_securities": 3, "accounts_receivable": 4, "inventory": 5,
           "ppe_net": 7, "total_assets": 12, "accounts_payable": 13, "long_term_debt": 18,
           "total_liabilities": 20, "equity": 21}
CF_ROWS = {"dna": 3, "sbc": 4, "cfo": 8, "capex": 9}
YEARS = [f"FY{y}" for y in range(2017, 2027)]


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

    # 1. facts vs workbook statements
    mism = []
    checked = 0
    for fy in YEARS:
        col = openpyxl.utils.get_column_letter(2 + YEARS.index(fy))
        for sheet, rows in [("Income Statement", IS_ROWS), ("Balance Sheet", BS_ROWS),
                            ("Cash Flow", CF_ROWS)]:
            for concept, row in rows.items():
                wval = wb[sheet][f"{col}{row}"].value
                r = con.execute("SELECT value, unit FROM fact WHERE fact_id=?",
                                (f"NVDA-{fy}-{concept}",)).fetchone()
                if r is None:
                    continue
                checked += 1
                if r["unit"] in ("USD", "shares"):
                    wire = wval * 1e6 if wval is not None else None
                else:
                    wire = wval
                if wire is None:
                    mism.append((fy, concept, "workbook empty", r["value"]))
                elif abs(wire - r["value"]) > 1:
                    mism.append((fy, concept, wire, r["value"]))
    check(not mism, f"facts match workbook statement cells ({checked} facts checked)")
    if mism:
        for m in mism[:10]:
            print("   mismatch", m)

    # 2. invariants
    orphan_est = con.execute(
        "SELECT COUNT(*) FROM estimate e LEFT JOIN binding b ON e.binding_id=b.binding_id "
        "WHERE e.binding_id IS NULL OR b.binding_id IS NULL").fetchone()[0]
    check(orphan_est == 0, f"no orphan estimate rows ({orphan_est})")
    typed = con.execute(
        "SELECT COUNT(*) FROM binding WHERE role='forecast' AND (formula IS NULL OR formula='')"
    ).fetchone()[0]
    check(typed == 0, f"forecast bindings carry a formula ({typed} typed)")
    orphan_val = con.execute(
        "SELECT COUNT(*) FROM valuation v LEFT JOIN binding b ON v.binding_id=b.binding_id "
        "WHERE v.binding_id IS NULL OR b.binding_id IS NULL").fetchone()[0]
    check(orphan_val == 0, f"no orphan valuation rows ({orphan_val})")
    orphan_ass = con.execute(
        "SELECT COUNT(*) FROM assumption x LEFT JOIN binding b ON x.binding_id=b.binding_id "
        "WHERE x.binding_id IS NULL OR b.binding_id IS NULL").fetchone()[0]
    check(orphan_ass == 0, f"no orphan assumption rows ({orphan_ass})")
    ver = con.execute("SELECT COUNT(*) FROM version").fetchone()[0]
    check(ver >= 1, f"version rows present ({ver})")

    # 2b. WACC build: recompute the WACC from the stored components
    comp = {r[0]: r[1] for r in con.execute(
        "SELECT concept_id, value FROM assumption WHERE concept_id IN ('risk_free_rate','erp',"
        "'beta','cost_of_debt','cost_of_debt_after_tax','equity_weight','debt_weight','wacc')")}
    if comp:
        ke = comp["risk_free_rate"] + comp["beta"] * comp["erp"]
        wacc_calc = comp["equity_weight"] * ke + comp["debt_weight"] * comp["cost_of_debt_after_tax"]
        check(abs(wacc_calc - comp["wacc"]) < 1e-5,
              f"WACC build: ke {ke:.4%} and wacc {wacc_calc:.4%} equal stored {comp['wacc']:.4%}")
        peers = con.execute("SELECT beta_levered, beta_unlevered FROM peer WHERE model_id='NVDA-2026'"
                            ).fetchall()
        basis = con.execute("SELECT basis FROM assumption WHERE concept_id='beta'").fetchone()[0]
        b_raw = con.execute("SELECT value FROM assumption WHERE concept_id='beta_raw'").fetchone()[0]
        b_unl = con.execute("SELECT value FROM assumption WHERE concept_id='beta_unlevered'").fetchone()[0]
        if basis == "peer_bottom_up" and peers:
            bl = sum(p[0] for p in peers) / len(peers)
            bu = sum(p[1] for p in peers) / len(peers)
            check(abs(bl - b_raw) < 1e-4 and abs(bu - b_unl) < 1e-4,
                  f"peer mean beta_levered {bl:.4f} and beta_unlevered {bu:.4f} match stored assumptions")
        else:
            # book convention: the industry beta is the base, peers are sensitivity rows
            check(abs(b_raw - float(wb["Beta"]["B2"].value)) < 1e-4
                  and abs(b_unl - float(wb["Beta"]["B3"].value)) < 1e-4
                  and abs(comp["beta"] - b_unl * (1 + (1 - 0.18) * con.execute(
                      "SELECT value FROM assumption WHERE concept_id='debt_equity'").fetchone()[0])) < 1e-3,
                  f"beta base is the industry beta ({basis}): raw {b_raw:.4f}, unlevered {b_unl:.4f}, "
                  f"relevered {comp['beta']:.4f}")

    # 3. deterministic recalculation of the DCF from estimates + assumptions
    wacc = con.execute("SELECT value FROM assumption WHERE concept_id='wacc'").fetchone()[0]
    g = con.execute("SELECT value FROM assumption WHERE concept_id='terminal_growth'").fetchone()[0]
    net_debt = con.execute("SELECT value FROM assumption WHERE concept_id='net_debt'").fetchone()[0]
    mi = con.execute("SELECT value FROM assumption WHERE concept_id='minority_interest'").fetchone()[0]
    shares = con.execute("SELECT value FROM assumption WHERE concept_id='diluted_shares'").fetchone()[0]
    fcff = [r[0] for r in con.execute(
        "SELECT value FROM estimate WHERE concept_id='fcff' AND scenario_id='NVDA-2026-base' "
        "ORDER BY year").fetchall()]
    periods = [0.5, 1.5, 2.5, 3.5, 4.5]
    pv_sum = sum(f / (1 + wacc) ** p for f, p in zip(fcff, periods))
    tv = fcff[-1] * (1 + g) / (wacc - g)
    pv_tv = tv / (1 + wacc) ** 5
    ev = pv_sum + pv_tv
    eq = ev - net_debt - mi
    per_share = eq / shares
    stored = con.execute(
        "SELECT value FROM valuation WHERE metric='share_value' AND model_id='NVDA-2026'"
    ).fetchone()[0]
    check(abs(per_share - stored) < 0.01,
          f"recomputed DCF value per share {per_share:.2f} equals stored {stored:.2f}")
    stored_target = con.execute(
        "SELECT price_target FROM decision WHERE decision_id='NVDA-2026-D1'").fetchone()[0]
    tgt = wb["Decision"]["B3"].value
    check(abs(stored_target - float(tgt)) < 0.01 and 50 < stored_target < 1000,
          f"price target {stored_target:.2f} equals the workbook synthesis cell {float(tgt):.2f}")

    # 4. file hash
    h = hashlib.sha256(open(a.workbook, "rb").read()).hexdigest()
    fh = con.execute("SELECT file_hash FROM model WHERE model_id='NVDA-2026'").fetchone()[0]
    check(h == fh, "model file_hash matches the workbook on disk")

    print("\ncounts:")
    for t in ["concept", "issuer", "filing", "fact", "model", "scenario", "binding", "assumption",
              "estimate", "valuation", "decision", "catalyst", "peer", "version"]:
        print(f"  {t:11s} {con.execute(f'SELECT COUNT(*) FROM {t}').fetchone()[0]}")
    print("\nbook query example (all models, value per share vs price):")
    for r in con.execute(
            "SELECT m.model_id, v.value AS share_value, a.value AS price "
            "FROM valuation v JOIN model m ON m.model_id=v.model_id "
            "JOIN assumption a ON a.model_id=v.model_id AND a.concept_id='price' "
            "WHERE v.metric='share_value'").fetchall():
        print("  ", dict(r))
    raise SystemExit(0 if ok else 1)


if __name__ == "__main__":
    main()
