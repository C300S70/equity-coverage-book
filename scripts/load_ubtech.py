#!/usr/bin/env python3
"""Load the UBTech model (Corporate Valuation Methods coursework) into the schema.

Third structure test: 19 sheets, CNY millions, a CNY-reported statement block
from CapitalIQ, an industry driver sheet (units x market share x ASP), a BETA
sheet with a monthly regression and a peer comparable table, and a WACC sheet
computed on the balance-sheet side. The DCF covers 5 years of a 10-year forecast.

Usage:
  python scripts/load_ubtech.py --schema schema/schema_v0.sql \
      --workbook ../goldset/UBTECH/recalc/UBTECH_CVM_model.xlsx \
      --out ../goldset/UBTECH/ubtech_book.db
"""
import argparse
import json
import os
import sqlite3
import sys
from datetime import datetime, timezone

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from load_nvda import CONCEPTS as BASE_CONCEPTS, file_sha256, sha256_text
from load_spcx import SPCX_CONCEPTS

ISSUER = "UBTECH"
MODEL = "UBTECH-2026"
SCENARIO = "UBTECH-2026-base"

UBTECH_CONCEPTS = [
    ("kpi_humanoid_units_shipped", "Global humanoid units shipped (k units)", "driver", None,
     "count", None, None, "Global humanoid robot units shipped, thousands.",
     [], ["Global humanoid units shipped (k units)"]),
    ("kpi_ubtech_share_humanoid", "UBTECH share of global humanoid units", "driver", None,
     "ratio", None, None, "UBTECH share of global humanoid units shipped.",
     [], ["UBTECH share of global humanoid units"]),
    ("kpi_humanoid_asp_cny_k", "Full-size humanoid average selling price (CNY k)", "driver",
     None, "currency", None, None, "Average selling price of a full-size humanoid, CNY thousands.",
     [], ["Full-size humanoid average selling price (CNY k)"]),
    ("pct_non_embodied_humanoid_revenue", "Non-embodied humanoid revenue growth", "driver", None,
     "ratio", None, None, "Growth assumption, non-embodied humanoid revenue.",
     [], ["Non-embodied humanoid revenue growth"]),
    ("pct_other_intelligent_robots", "Other intelligent robots revenue growth", "driver", None,
     "ratio", None, None, "Growth assumption, other intelligent robots revenue.",
     [], ["Other intelligent robots revenue growth"]),
    ("pct_other_intelligent_hardware", "Other intelligent hardware revenue growth", "driver",
     None, "ratio", None, None, "Growth assumption, other intelligent hardware revenue.",
     [], ["Other intelligent hardware revenue growth"]),
    ("growth_fenglong_revenue", "Fenglong revenue growth", "driver", None, "ratio", None, None,
     "Revenue growth of the Fenglong acquisition.", [], ["Fenglong revenue growth (%)"]),
    ("other_current_liabilities_pct_revenue", "Other current liabilities as % of revenue",
     "driver", None, "ratio", None, None, "Other current liabilities driver.",
     [], ["Other current liabilities % of revenue"]),
]

FCONCEPT = {
    2: "revenue", 3: "revenue_growth", 4: "cost_of_revenue", 6: "gross_profit", 7: "gross_margin",
    8: "sga", 10: "rnd", 12: "ebit", 13: "ebit_margin", 14: "dna", 16: "ebitda",
    17: "ebitda_margin", 18: "income_tax", 20: "nopat", 22: "capex", 24: "change_nwc",
    25: "fcff", 26: "fcff_margin",
}
NWC_FCONCEPT = {4: "accounts_receivable", 5: "inventory", 7: "accounts_payable", 10: "nwc",
                11: "change_nwc"}
DRIVERS = {3: "kpi_humanoid_units_shipped", 5: "kpi_ubtech_share_humanoid",
           7: "kpi_humanoid_asp_cny_k", 10: "pct_non_embodied_humanoid_revenue",
           12: "pct_other_intelligent_robots", 14: "pct_other_intelligent_hardware",
           17: "growth_fenglong_revenue", 22: "gross_margin", 23: "sga_pct_revenue",
           24: "rnd_pct_revenue", 25: "dna_pct_revenue", 26: "capex_pct_revenue", 28: "dso",
           29: "inventory_pct_revenue", 30: "dpo", 31: "other_current_liabilities_pct_revenue",
           33: "tax_rate"}

IS_ROWS = {"revenue": 20, "cost_of_revenue": 22, "gross_profit": 23, "sga": 25, "rnd": 27,
           "operating_income": 33, "income_tax": 51, "net_income": 59}
BS_ROWS = {"cash": 18, "marketable_securities": 19, "cash_and_st_investments": 20,
           "accounts_receivable": 22, "inventory": 26, "ppe_net": 34, "total_assets": 42,
           "accounts_payable": 45, "long_term_debt": 55, "total_liabilities": 60,
           "equity": 67, "minority_interest": 69, "shares_outstanding": 77, "total_debt": 81,
           "net_debt": 82}
CF_ROWS = {"dna": 21, "sbc": 28, "cfo": 37, "capex": 39}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--schema", required=True)
    ap.add_argument("--workbook", required=True)
    ap.add_argument("--out", required=True)
    args = ap.parse_args()
    if os.path.exists(args.out):
        os.remove(args.out)
    con = sqlite3.connect(args.out)
    con.execute("PRAGMA foreign_keys = ON")
    con.executescript(open(args.schema, encoding="utf-8").read())

    wbf = openpyxl.load_workbook(args.workbook, data_only=False)
    wbv = openpyxl.load_workbook(args.workbook, data_only=True)

    def val(sheet, cell):
        return wbv[sheet][cell].value

    def frm(sheet, cell):
        v = wbf[sheet][cell].value
        return v if isinstance(v, str) and v.startswith("=") else None

    for c in BASE_CONCEPTS + SPCX_CONCEPTS + UBTECH_CONCEPTS:
        con.execute("INSERT INTO concept(concept_id,label,domain,statement,unit_type,"
                    "sign_convention,parent_id,definition,xbrl_tags,aliases) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?)",
                    (c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7], json.dumps(c[8]),
                     json.dumps(c[9])))

    con.execute("INSERT INTO issuer(issuer_id,legal_name,ticker,exchange,cik,lei,country,"
                "reporting_currency,sector) VALUES (?,?,?,?,?,?,?,?,?)",
                (ISSUER, "UBTech Robotics Corp Ltd", "9880", "SEHK", None, None, "CN", "CNY", None))
    con.execute("INSERT INTO model(model_id,issuer_id,author,family,as_of_date,fiscal_year_end,"
                "currency,scale,base_year,horizon_years,file_ref,file_hash,status) "
                "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,'draft')",
                (MODEL, ISSUER, "Gregoire Defawe and CVM group", "export_plus_valuation",
                 "2026-06-30", "2025-12-31", "CNY", "millions", 2025, 10,
                 "goldset/UBTECH/recalc/UBTECH_CVM_model.xlsx", file_sha256(args.workbook)))
    con.execute("INSERT INTO scenario(scenario_id,model_id,code,label,weight,thesis) "
                "VALUES (?,?,?,?,?,?)",
                (SCENARIO, MODEL, "base", "Single scenario", 1.0, None))

    bindings = []

    def add_b(concept, role, sheet, cell, label_cell, formula_cell=None, axis=None, variant=None):
        lab = val(sheet, label_cell)
        bindings.append((concept, role, variant, sheet, cell,
                         None if lab is None else str(lab),
                         frm(sheet, formula_cell) if formula_cell else None, axis))

    for row, concept in FCONCEPT.items():
        add_b(concept, "forecast", "FCFF", f"L{row}:U{row}", f"A{row}", f"L{row}",
              "cols L-U = 2026-2035")
    for row, concept in NWC_FCONCEPT.items():
        add_b(concept, "forecast", "NWC", f"L{row}:U{row}", f"A{row}", f"L{row}",
              "cols L-U = 2026-2035")
    for row, concept in DRIVERS.items():
        add_b(concept, "assumption", "Assumptions", f"D{row}:M{row}", f"A{row}", f"D{row}",
              "cols D-M = 2026-2035")
    add_b("risk_free_rate", "assumption", "WACC", "B5", "A5")
    add_b("erp", "assumption", "WACC", "B6", "A6")
    add_b("beta", "assumption", "WACC", "B7", "A7", "B7")
    add_b("cost_of_equity", "assumption", "WACC", "B9", "A9", "B9")
    add_b("cost_of_debt", "assumption", "WACC", "B42", "A42", "B42")
    add_b("tax_rate", "assumption", "WACC", "B43", "A43", "B43")
    add_b("cost_of_debt_after_tax", "assumption", "WACC", "B44", "A44", "B44")
    add_b("wacc", "assumption", "WACC", "B52", "A52", "B52")
    add_b("beta_unlevered", "assumption", "BETA", "R14", "M14")
    add_b("debt_equity", "assumption", "BETA", "R20", "M20")
    add_b("terminal_growth", "assumption", "DCF", "N5", "M5")
    add_b("sum_pv_fcff", "output", "DCF", "B13", "A13")
    add_b("terminal_value", "output", "DCF", "B15", "A15")
    add_b("pv_terminal_value", "output", "DCF", "B16", "A16")
    add_b("enterprise_value", "output", "DCF", "B18", "A18")
    add_b("cash", "output", "DCF", "B19", "A19")
    add_b("total_debt", "output", "DCF", "B20", "A20")
    add_b("minority_interest", "output", "DCF", "B22", "A22")

    bid_map = {}
    for i, (concept, role, variant, sheet, cell, label, formula, axis) in enumerate(bindings, 1):
        bid = f"B-{i:03d}"
        con.execute("INSERT INTO binding(binding_id,model_id,concept_id,role,variant,sheet,cell,"
                    "label_observed,formula,period_axis,method,validated_by,validated_at) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                    (bid, MODEL, concept, role, variant, sheet, cell, label, formula, axis,
                     "manual", None, "2026-12-29"))
        bid_map[(concept, role, sheet)] = bid

    assumptions = []
    for row, concept in DRIVERS.items():
        for col, yr in zip("DEFGHIJKLM", range(2026, 2036)):
            v = val("Assumptions", f"{col}{row}")
            if v is None or isinstance(v, str):
                continue
            assumptions.append((concept, float(v), yr, yr, str(val("Assumptions", f"N{row}")),
                                bid_map.get((concept, "assumption", "Assumptions"))))
    for concept, sheet, cell, basis in [("risk_free_rate", "WACC", "B5", "market"),
                                        ("erp", "WACC", "B6", "damodaran"),
                                        ("beta", "WACC", "B7", "peer_bottom_up"),
                                        ("cost_of_equity", "WACC", "B9", "formula"),
                                        ("cost_of_debt", "WACC", "B42", "filing"),
                                        ("cost_of_debt_after_tax", "WACC", "B44", "formula"),
                                        ("wacc", "WACC", "B52", "formula"),
                                        ("beta_unlevered", "BETA", "R14", "peer_bottom_up"),
                                        ("debt_equity", "BETA", "R20", "market_value"),
                                        ("terminal_growth", "DCF", "N5", "analyst")]:
        assumptions.append((concept, float(val(sheet, cell)), None, None, None,
                            bid_map.get((concept, "assumption", sheet))))
    assumptions.append(("tax_rate", float(val("WACC", "B43")), None, None, None,
                        bid_map.get(("tax_rate", "assumption", "WACC"))))

    for i, (concept, v, y0, y1, note, b) in enumerate(assumptions, 1):
        con.execute("INSERT INTO assumption(assumption_id,model_id,scenario_id,concept_id,value,"
                    "unit,basis,from_year,to_year,source_note,binding_id) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?,?)",
                    (f"A-{i:04d}", MODEL, SCENARIO, concept, v, "ratio",
                     "analyst" if y0 else "formula", y0, y1, note, b))

    est = []
    for col, yr in zip("LMNOPQRSTU", range(2026, 2036)):
        for row, concept in FCONCEPT.items():
            v = val("FCFF", f"{col}{row}")
            if v is None or isinstance(v, str):
                continue
            vv = float(v)
            if concept == "capex":
                vv = abs(vv)
            est.append((concept, yr, vv, frm("FCFF", f"{col}{row}"),
                        bid_map.get((concept, "forecast", "FCFF"))))
        for row, concept in NWC_FCONCEPT.items():
            v = val("NWC", f"{col}{row}")
            if v is None or isinstance(v, str):
                continue
            est.append((concept, yr, float(v), frm("NWC", f"{col}{row}"),
                        bid_map.get((concept, "forecast", "NWC"))))
    for i, (concept, yr, v, f, b) in enumerate(est, 1):
        con.execute("INSERT INTO estimate(estimate_id,model_id,scenario_id,concept_id,year,value,"
                    "unit,formula,binding_id) VALUES (?,?,?,?,?,?,?,?,?)",
                    (f"E-{i:04d}", MODEL, SCENARIO, concept, yr, v, None, f, b))

    vrows = [("sum_pv_fcff", "B13"), ("terminal_value", "B15"), ("pv_terminal_value", "B16"),
             ("enterprise_value", "B18"), ("cash", "B19"), ("total_debt", "B20"),
             ("minority_interest", "B22")]
    for i, (metric, cell) in enumerate(vrows, 1):
        con.execute("INSERT INTO valuation(valuation_id,model_id,scenario_id,method,metric,value,"
                    "currency,weight,formula,binding_id) VALUES (?,?,?,?,?,?,?,?,?,?)",
                    (f"V-{i:03d}", MODEL, SCENARIO, "dcf", metric,
                     float(val("DCF", cell)), "CNY", None, frm("DCF", cell),
                     bid_map.get((metric, "output", "DCF"))))

    # peers: comparable table rows 8..13 (Tesla, Teradyne, Harmonic Drive, XPeng, FANUC, Keyence)
    for i, row in enumerate(range(8, 14), 1):
        con.execute("INSERT INTO peer(peer_id,model_id,name,ticker,beta_levered,tax_rate,"
                    "total_debt,market_cap,debt_equity,beta_unlevered,as_of_date,source) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?,?,?)",
                    (f"UBTECH-2026-P{i}", MODEL, str(val("BETA", f"M{row}")),
                     str(val("BETA", f"N{row}")), float(val("BETA", f"O{row}")), None, None, None,
                     float(val("BETA", f"Q{row}")), float(val("BETA", f"R{row}")), None,
                     "BETA sheet comparables"))

    # facts from the CNY statement export (vendor_export, no filing)
    cols = [("B", "2021-01-01", "2021-12-31", "2021-12-31"),
            ("C", "2022-01-01", "2022-12-31", "2022-12-31"),
            ("D", "2023-01-01", "2023-12-31", "2023-12-31"),
            ("E", "2024-01-01", "2024-12-31", "2024-12-31"),
            ("F", "2025-01-01", "2025-12-31", "2025-12-31"),
            ("G", "2025-07-01", "2026-06-30", "2026-06-30")]
    nfact = 0
    for sheet, rows in [("Income Statement", IS_ROWS), ("Balance Sheet", BS_ROWS),
                        ("Cash Flow", CF_ROWS)]:
        for concept, row in rows.items():
            for col, pstart, pend, bsend in cols:
                raw = val(sheet, f"{col}{row}")
                if raw is None or isinstance(raw, str):
                    continue
                v = float(raw)
                if concept == "capex":
                    v = abs(v)
                if sheet == "Balance Sheet":
                    ps, pt, pe = None, "instant", bsend
                else:
                    ps, pt, pe = pstart, "duration", pend
                unit = "shares" if concept == "shares_outstanding" else "CNY"
                con.execute("INSERT INTO fact(fact_id,filing_id,concept_id,period_start,period_end,"
                            "period_type,value,unit,decimals,xbrl_tag,locator,method,confidence) "
                            "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                            (f"{ISSUER}-{col}-{concept}", None, concept, ps, pe, pt, v * 1e6,
                             unit, None, None, f"CapitalIQ export, {sheet} row {row}",
                             "vendor_export", "confirmed"))
                nfact += 1

    def collect(sql):
        return [str(r[0]) for r in con.execute(sql).fetchall()]

    fh = sha256_text("\n".join(collect("SELECT fact_id||'|'||value FROM fact ORDER BY fact_id")))
    ah = sha256_text("\n".join(collect(
        "SELECT assumption_id||'|'||value FROM assumption ORDER BY assumption_id")))
    bh = sha256_text("\n".join(collect(
        "SELECT binding_id||'|'||sheet||'|'||cell FROM binding ORDER BY binding_id")))
    now = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    con.execute("INSERT INTO version(version_id,model_id,version_no,created_at,author,"
                "parent_version_id,change_log,facts_hash,assumptions_hash,bindings_hash) "
                "VALUES (?,?,?,?,?,?,?,?,?,?)",
                ("UBTECH-2026-v1", MODEL, 1, now, "Gregoire Defawe and CVM group", None, None,
                 fh, ah, bh))
    con.commit()
    for t in ["concept", "issuer", "model", "scenario", "binding", "assumption", "estimate",
              "valuation", "peer", "fact", "version"]:
        print(f"  {t:12s}", con.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0])
    print("hashes", fh[:12], ah[:12], bh[:12])
    con.close()


if __name__ == "__main__":
    main()
