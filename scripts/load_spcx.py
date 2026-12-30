#!/usr/bin/env python3
"""Load the SPCX gold-set model into the book schema (schema v0.3).

This is the heterogeneity test: SPCX is a 31-sheet workbook with three full
scenario copies (Assumptions / FCFF / NWC / DCF), a SOTP, a reverse DCF, a
consensus panel, a WACC sheet spelled WAAC, and a CapitalIQ export data block
whose statements are vendor facts (no XBRL filing).

Usage:
  python scripts/load_spcx.py --schema schema/schema_v0.sql \
      --workbook ../goldset/SPCX/SPCX_valuation_model.xlsx \
      --out ../goldset/SPCX/spcx_book.db
"""
import argparse
import hashlib
import json
import os
import sqlite3
from datetime import datetime, timezone

import openpyxl

sys_path = os.path.dirname(os.path.abspath(__file__))
import sys
sys.path.insert(0, sys_path)
from load_nvda import CONCEPTS as BASE_CONCEPTS, file_sha256, sha256_text

ISSUER = "SPCX"
MODEL = "SPCX-2026"

SCEN = [("bear", "Bear_Assumptions", "Bear_FCFF", "Bear_DCF", 0.1),
        ("base", "Assumptions", "FCFF", "DCF", 0.5),
        ("bull", "Bull_Assumptions", "Bull_FCFF", "Bull_DCF", 0.4)]

FCONCEPT = {
    5: "revenue", 6: "revenue_growth", 8: "cost_of_revenue", 11: "gross_profit",
    12: "gross_margin", 14: "sga", 17: "rnd", 23: "operating_income", 29: "dna",
    32: "ebitda", 36: "income_tax", 39: "nopat", 44: "capex",
    47: "change_nwc", 49: "fcff",
}

SEGMENTS = {
    5: "revenue_space", 9: "revenue_connectivity", 13: "revenue_super_intelligence",
    6: "revenue_space_launch_services", 7: "revenue_space_launch_development",
    10: "revenue_connectivity_consumer", 11: "revenue_connectivity_enterprise_government",
    14: "revenue_si_compute_infrastructure", 15: "revenue_si_software",
    16: "revenue_si_advertising",
}

KPI = {
    30: "kpi_falcon_customer_launches", 31: "kpi_falcon_internal_launches",
    32: "kpi_starship_customer_launches", 33: "kpi_starship_internal_launches",
    35: "kpi_mass_to_orbit_customer", 36: "kpi_mass_to_orbit_internal",
    38: "kpi_revenue_per_falcon_launch", 39: "kpi_revenue_per_starship_launch",
    40: "kpi_launch_dev_growth", 43: "kpi_starlink_subscribers",
    44: "kpi_consumer_arpu", 45: "kpi_consumer_hardware_pct",
    46: "kpi_enterprise_gov_growth", 49: "kpi_nameplate_compute_gw",
    50: "kpi_external_compute_share", 51: "kpi_revenue_per_external_gw",
    52: "kpi_software_growth", 53: "kpi_advertising_growth",
}

SPCX_CONCEPTS = [
    ("revenue_space", "Revenue, Space", "model", None, "currency", "positive_inflow", "revenue",
     "Space segment revenue.", [], ["1. Space"]),
    ("revenue_connectivity", "Revenue, Connectivity", "model", None, "currency", "positive_inflow",
     "revenue", "Connectivity segment revenue.", [], ["2. Connectivity"]),
    ("revenue_super_intelligence", "Revenue, Super Intelligence", "model", None, "currency",
     "positive_inflow", "revenue", "Super Intelligence segment revenue.", [], ["3. Super Intelligence"]),
    ("revenue_space_launch_services", "Revenue, Space - Launch Services", "model", None, "currency",
     "positive_inflow", "revenue", "Launch services revenue.", [], ["Space - Launch Services"]),
    ("revenue_space_launch_development", "Revenue, Space - Launch & Development", "model", None,
     "currency", "positive_inflow", "revenue", "Launch and development revenue.",
     [], ["Space - Launch & Development"]),
    ("revenue_connectivity_consumer", "Revenue, Connectivity - Consumer", "model", None, "currency",
     "positive_inflow", "revenue", "Starlink consumer revenue.",
     [], ["Connectivity - Consumer"]),
    ("revenue_connectivity_enterprise_government",
     "Revenue, Connectivity - Enterprise & Government", "model", None, "currency", "positive_inflow",
     "revenue", "Starlink enterprise and government revenue.",
     [], ["Connectivity - Enterprise & Government"]),
    ("revenue_si_compute_infrastructure", "Revenue, SI - Compute Infrastructure", "model", None,
     "currency", "positive_inflow", "revenue", "Compute infrastructure revenue.",
     [], ["SI - Compute Infrastructure"]),
    ("revenue_si_software", "Revenue, SI - Software", "model", None, "currency", "positive_inflow",
     "revenue", "Software revenue (Grok, Cursor, X-premium).",
     [], ["SI - Software (Grok/Cursor/X-premium)"]),
    ("revenue_si_advertising", "Revenue, SI - Advertising", "model", None, "currency",
     "positive_inflow", "revenue", "Advertising revenue.", [], ["SI - Advertising (X)"]),
    ("cash_and_st_investments", "Total cash and short-term investments", "statement", "balance",
     "currency", None, None, "Cash and short-term investments.", [], ["Total Cash & ST Investments"]),
    ("shares_outstanding", "Shares outstanding", "statement", None, "count", None, None,
     "Shares outstanding used for the per share value.", [], ["SpaceX shares outstanding (M)"]),
    ("total_debt", "Total debt", "statement", "balance", "currency", "positive_outflow", None,
     "Total debt including finance leases.", [], ["Total Debt"]),
    ("default_spread", "Default spread", "valuation", None, "ratio", None, "cost_of_debt",
     "Credit spread added to the risk-free rate for the cost of debt.", [], ["Default spread"]),
    ("expected_share_value", "Expected share value", "valuation", None, "per_share", None, None,
     "Scenario-weighted share value.", [], ["Expected share value"]),
    ("upside_to_expected", "Upside to expected value", "valuation", None, "ratio", None, None,
     "Expected share value divided by current price minus one.", [], ["Upside to expected"]),
    ("dcf_expected_vs_sotp", "Expected DCF value vs SOTP", "valuation", None, "ratio", None, None,
     "Expected share value divided by SOTP share value minus one.", [],
     ["DCF (expected) vs SOTP"]),
    ("upside_to_consensus", "Upside to consensus average target", "valuation", None, "ratio", None,
     None, "Consensus average target divided by current price minus one.",
     [], ["Upside to consensus (avg)"]),
    ("dcf_vs_consensus", "Our expected DCF vs consensus", "valuation", None, "ratio", None, None,
     "Expected share value divided by consensus average target minus one.",
     [], ["Our DCF expected vs consensus"]),
    ("sotp_vs_consensus", "Our SOTP vs consensus", "valuation", None, "ratio", None, None,
     "SOTP share value divided by consensus average target minus one.",
     [], ["Our SOTP vs consensus"]),
    ("implied_growth", "Implied perpetual growth (reverse DCF)", "valuation", None, "ratio", None,
     None, "Terminal growth implied by the current price.", [], ["Implied perpetual growth (g)"]),
    ("implied_revenue", "Implied revenue, terminal year (reverse DCF)", "valuation", None,
     "currency", None, None, "Terminal year revenue implied by the current price.",
     [], ["Implied revenue FY2035"]),
    ("our_revenue_terminal", "Our revenue, terminal year", "valuation", None, "currency", None, None,
     "Our terminal year revenue (base case).", [], ["Our revenue FY2035 (base)"]),
    ("implied_vs_our_revenue", "Implied / our revenue", "valuation", None, "ratio", None, None,
     "Implied terminal year revenue divided by our terminal year revenue.",
     [], ["Implied / Our revenue"]),
    ("pv_explicit_fcff", "PV of explicit FCFF", "valuation", None, "currency", None, None,
     "Present value of the explicit forecast FCFF.", [], ["PV of explicit FCFF (base)"]),
    ("implied_terminal_value_pv", "Implied terminal value (PV)", "valuation", None, "currency", None,
     None, "Market-implied present value of the terminal value.",
     [], ["Implied terminal value (PV)"]),
    ("fcff_terminal_year", "FCFF terminal year", "valuation", None, "currency", None, None,
     "FCFF of the terminal year (base).", [], ["FCFF terminal year (FY2035, base)"]),
    ("kpi_falcon_customer_launches", "Falcon customer launches", "driver", None, "count", None, None,
     "Falcon customer launches per year.", [], ["Falcon customer launches (#)"]),
    ("kpi_falcon_internal_launches", "Falcon internal launches", "driver", None, "count", None, None,
     "Falcon internal launches per year.", [], ["Falcon internal launches (#)"]),
    ("kpi_starship_customer_launches", "Starship customer launches", "driver", None, "count", None,
     None, "Starship customer launches per year.", [], ["Starship customer launches (#)"]),
    ("kpi_starship_internal_launches", "Starship internal launches", "driver", None, "count", None,
     None, "Starship internal launches per year.", [], ["Starship internal launches (#)"]),
    ("kpi_mass_to_orbit_customer", "Mass to orbit, customer (t)", "driver", None, "count", None, None,
     "Customer mass to orbit in tonnes.", [], ["Mass to orbit - customer (t)"]),
    ("kpi_mass_to_orbit_internal", "Mass to orbit, internal (t)", "driver", None, "count", None, None,
     "Internal mass to orbit in tonnes.", [], ["Mass to orbit - internal (t)"]),
    ("kpi_revenue_per_falcon_launch", "Revenue per Falcon customer launch ($M)", "driver", None,
     "currency", None, None, "Revenue per Falcon customer launch.",
     [], ["Revenue per Falcon customer launch ($M)"]),
    ("kpi_revenue_per_starship_launch", "Revenue per Starship customer launch ($M)", "driver", None,
     "currency", None, None, "Revenue per Starship customer launch.",
     [], ["Revenue per Starship customer launch ($M)"]),
    ("kpi_launch_dev_growth", "Launch & development growth (%)", "driver", None, "ratio", None, None,
     "Launch and development revenue growth.", [], ["Launch & Development growth (%)"]),
    ("kpi_starlink_subscribers", "Starlink consumer subscribers (M)", "driver", None, "count", None,
     None, "Starlink consumer subscribers at year end.",
     [], ["Starlink consumer subscribers (M, YE)"]),
    ("kpi_consumer_arpu", "Consumer ARPU ($/month)", "driver", None, "currency", None, None,
     "Starlink consumer average revenue per user per month.", [], ["Consumer ARPU ($/month)"]),
    ("kpi_consumer_hardware_pct", "Consumer hardware & other (% of service)", "driver", None, "ratio",
     None, None, "Consumer hardware and other revenue as a share of service revenue.",
     [], ["Consumer hardware & other (% of service)"]),
    ("kpi_enterprise_gov_growth", "Enterprise & Government growth (%)", "driver", None, "ratio",
     None, None, "Enterprise and government revenue growth.",
     [], ["Enterprise & Government growth (%)"]),
    ("kpi_nameplate_compute_gw", "Nameplate compute (GW, YE)", "driver", None, "count", None, None,
     "Nameplate compute capacity at year end, in gigawatts.", [], ["Nameplate compute (GW, YE)"]),
    ("kpi_external_compute_share", "External / rented share (%)", "driver", None, "ratio", None, None,
     "Share of compute sold externally.", [], ["External / rented share (%)"]),
    ("kpi_revenue_per_external_gw", "Revenue per external GW ($M)", "driver", None, "currency", None,
     None, "Revenue per external gigawatt.", [], ["Revenue per external GW ($M)"]),
    ("kpi_software_growth", "Software growth (%)", "driver", None, "ratio", None, None,
     "Software revenue growth.", [], ["Software (Grok/Cursor) growth (%)"]),
    ("kpi_advertising_growth", "Advertising growth (%)", "driver", None, "ratio", None, None,
     "Advertising revenue growth.", [], ["Advertising (X) growth (%)"]),
]

IS_ROWS = {"revenue": 20, "cost_of_revenue": 22, "gross_profit": 23, "sga": 25, "rnd": 26,
           "operating_income": 32, "income_tax": 49, "net_income": 54}
BS_ROWS = {"cash": 18, "marketable_securities": 19, "cash_and_st_investments": 20,
           "accounts_receivable": 22, "inventory": 26, "ppe_net": 33, "total_assets": 40,
           "accounts_payable": 43, "long_term_debt": 52, "total_liabilities": 56, "equity": 68,
           "shares_outstanding": 73, "total_debt": 78, "net_debt": 79}
CF_ROWS = {"dna": 21, "sbc": 26, "cfo": 33, "capex": 35}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--schema", required=True)
    ap.add_argument("--workbook", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--version-no", type=int, default=1)
    ap.add_argument("--parent-version", default=None)
    ap.add_argument("--change-log", default=None)
    ap.add_argument("--prior", action="append", default=[],
                    help="ID|version_no|created_at|facts_hash|assumptions_hash|bindings_hash "
                         "for every earlier version")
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

    # dictionary
    for c in BASE_CONCEPTS + SPCX_CONCEPTS:
        con.execute("INSERT INTO concept(concept_id,label,domain,statement,unit_type,sign_convention,"
                    "parent_id,definition,xbrl_tags,aliases) VALUES (?,?,?,?,?,?,?,?,?,?)",
                    (c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7], json.dumps(c[8]),
                     json.dumps(c[9])))

    con.execute("INSERT INTO issuer(issuer_id,legal_name,ticker,exchange,cik,lei,country,"
                "reporting_currency,sector) VALUES (?,?,?,?,?,?,?,?,?)",
                (ISSUER, "Space Exploration Technologies Corp.", "SPCX", "NasdaqGS", None, None,
                 "US", "USD", None))

    con.execute("INSERT INTO model(model_id,issuer_id,author,family,as_of_date,fiscal_year_end,"
                "currency,scale,base_year,horizon_years,file_ref,file_hash,status) "
                "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,'hand_validated')",
                (MODEL, ISSUER, "Gregoire Defawe", "scenario_sotp", "2026-09-30", "2025-12-31",
                 "USD", "millions", 2025, 10, "goldset/SPCX/SPCX_valuation_model.xlsx",
                 file_sha256(args.workbook)))

    for code, _, _, _, w in SCEN:
        con.execute("INSERT INTO scenario(scenario_id,model_id,code,label,weight,thesis) "
                    "VALUES (?,?,?,?,?,?)",
                    (f"SPCX-2026-{code}", MODEL, code, f"{code.capitalize()} case", w, None))

    bindings = []  # (concept, role, variant, sheet, cell, label, formula, axis)

    def add_b(concept, role, variant, sheet, cell, label_cell, formula_cell=None, axis=None):
        label = val(sheet, label_cell)
        formula = frm(sheet, formula_cell) if formula_cell else None
        bindings.append((concept, role, variant, sheet, cell,
                         None if label is None else str(label), formula, axis))

    # bindings: FCFF forecasts per scenario
    for code, _, fsheet, _, _ in SCEN:
        for row, concept in FCONCEPT.items():
            add_b(concept, "forecast", code, fsheet, f"G{row}:P{row}", f"B{row}", f"G{row}",
                  "cols G-P = 2026-2035")
        # the tax rate is typed in the FCFF forecast block: an assumption, not a formula
        add_b("tax_rate", "assumption", code, fsheet, "G37:P37", "B37", None,
              "cols G-P = 2026-2035")
        # segment forecast lines live in the Assumptions sheet
        for row, concept in SEGMENTS.items():
            add_b(concept, "forecast", code, SCEN[[s[0] for s in SCEN].index(code)][1],
                  f"G{row}:P{row}", f"B{row}", f"G{row}", "cols G-P = 2026-2035")
        # scenario outputs
        dsheet = SCEN[[s[0] for s in SCEN].index(code)][3]
        add_b("sum_pv_fcff", "output", code, dsheet, "C6", "B6", "C6")
        add_b("terminal_value", "output", code, dsheet, "C8", "B8", "C8")
        add_b("pv_terminal_value", "output", code, dsheet, "C9", "B9", "C9")
        add_b("enterprise_value", "output", code, dsheet, "C11", "B11", "C11")
        add_b("equity_value", "output", code, dsheet, "C17", "B17", "C17")
        add_b("share_value", "output", code, dsheet, "C19", "B19", "C19")
        add_b("upside", "output", code, dsheet, "C22", "B22", "C22")
        add_b("terminal_growth", "assumption", code, dsheet, "G3", "F3", "G3")

    # assumptions: gross margin, capex %, KPIs (base sheet per scenario)
    for code, asheet, _, _, _ in SCEN:
        add_b("gross_margin", "assumption", code, asheet, "G22", "B22", "G22")
        add_b("capex_pct_revenue", "assumption", code, asheet, "G24:P24", "B24", "G24",
              "cols G-P = 2026-2035")
        for row, concept in KPI.items():
            add_b(concept, "assumption", code, asheet, f"G{row}:P{row}", f"B{row}", f"G{row}",
                  "cols G-P = 2026-2035")

    # WAAC sheet (base)
    add_b("risk_free_rate", "assumption", "base", "WAAC", "E7", "E7", None)
    add_b("beta", "assumption", "base", "WAAC", "E8", "E8", None)
    add_b("erp", "assumption", "base", "WAAC", "E9", "E9", None)
    add_b("cost_of_equity", "assumption", "base", "WAAC", "E5", "E5", "E5")
    add_b("default_spread", "assumption", "base", "WAAC", "J9", "I9", None)
    add_b("cost_of_debt", "assumption", "base", "WAAC", "J5", "J5", "J5")
    add_b("equity_weight", "assumption", "base", "WAAC", "D4", "D4", "D4")
    add_b("debt_weight", "assumption", "base", "WAAC", "I4", "H4", "I4")
    add_b("wacc", "assumption", "base", "WAAC", "G2", "F2", "G2")
    add_b("price", "assumption", "base", "Stock Price", "E4", "D4", None)
    add_b("shares_outstanding", "assumption", "base", "Stock Price", "E6", "D6", None)

    # summary, SOTP, reverse DCF
    add_b("expected_share_value", "output", None, "Summary", "C9", "B9", "C9")
    add_b("upside_to_expected", "output", None, "Summary", "C11", "B11", "C11")
    add_b("dcf_expected_vs_sotp", "output", None, "Summary", "C14", "B14", "C14")
    add_b("upside_to_consensus", "output", None, "Summary", "C16", "B16", "C16")
    add_b("dcf_vs_consensus", "output", None, "Summary", "C17", "B17", "C17")
    add_b("sotp_vs_consensus", "output", None, "Summary", "C18", "B18", "C18")
    add_b("enterprise_value", "output", "sotp", "SOTP", "E16", "B16", "E16")
    add_b("equity_value", "output", "sotp", "SOTP", "E19", "B19", "E19")
    add_b("share_value", "output", "sotp", "SOTP", "E21", "B21", "E21")
    add_b("upside", "output", "sotp", "SOTP", "E23", "B23", "E23")
    add_b("implied_growth", "output", "reverse", "Reverse DCF", "C16", "B16", "C16")
    add_b("terminal_growth", "output", "reverse", "Reverse DCF", "C17", "B17", "C17")
    add_b("implied_revenue", "output", "reverse", "Reverse DCF", "C19", "B19", "C19")
    add_b("our_revenue_terminal", "output", "reverse", "Reverse DCF", "C21", "B21", "C21")
    add_b("implied_vs_our_revenue", "output", "reverse", "Reverse DCF", "C22", "B22", "C22")
    add_b("pv_explicit_fcff", "output", "reverse", "Reverse DCF", "C11", "B11", "C11")
    add_b("implied_terminal_value_pv", "output", "reverse", "Reverse DCF", "C12", "B12", "C12")
    add_b("fcff_terminal_year", "output", "reverse", "Reverse DCF", "C14", "B14", "C14")

    binding_ids = {}
    for i, (concept, role, variant, sheet, cell, label, formula, axis) in enumerate(bindings, 1):
        bid = f"B-{i:03d}"
        con.execute("INSERT INTO binding(binding_id,model_id,concept_id,role,variant,sheet,cell,"
                    "label_observed,formula,period_axis,method,validated_by,validated_at) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                    (bid, MODEL, concept, role, variant, sheet, cell, label, formula, axis, "manual",
                     "Gregoire Defawe", "2026-12-29"))
        binding_ids[(concept, role, variant)] = bid

    def bid(concept, role, variant):
        return binding_ids.get((concept, role, variant))

    # assumptions rows
    assumptions = []
    for code, asheet, fsheet, _, _ in SCEN:
        gm = val(asheet, "G22")
        assumptions.append(("gross_margin", code, float(gm), "ratio", "analyst", 2026, 2035,
                            str(val(asheet, "B22")), bid("gross_margin", "assumption", code)))
        for col, yr in zip("GHIJKLMNOP", range(2026, 2036)):
            assumptions.append(("tax_rate", code, float(val(fsheet, f"{col}37")), "ratio",
                                "analyst", yr, yr, str(val(fsheet, "B37")),
                                bid("tax_rate", "assumption", code)))
        for col, yr in zip("GHIJKLMNOP", range(2026, 2036)):
            assumptions.append(("capex_pct_revenue", code, float(val(asheet, f"{col}24")), "ratio",
                                "analyst", yr, yr, str(val(asheet, "B24")),
                                bid("capex_pct_revenue", "assumption", code)))
        for row, concept in KPI.items():
            for col, yr in zip("GHIJKLMNOP", range(2026, 2036)):
                v = val(asheet, f"{col}{row}")
                if v is None or isinstance(v, str):
                    continue
                assumptions.append((concept, code, float(v), "ratio" if "growth" in concept or
                                    "share" in concept or "pct" in concept else "count", "analyst",
                                    yr, yr, str(val(asheet, f"B{row}")),
                                    bid(concept, "assumption", code)))
        assumptions.append(("terminal_growth", code, float(val(
            SCEN[[s[0] for s in SCEN].index(code)][3], "G3")), "ratio", "analyst", 2026, 2035,
            "terminal growth", bid("terminal_growth", "assumption", code)))

    for concept, cell, basis in [("risk_free_rate", "E7", "market"), ("beta", "E8", "analyst"),
                                 ("erp", "E9", "damodaran"), ("cost_of_equity", "E5", "formula"),
                                 ("default_spread", "J9", "analyst"), ("cost_of_debt", "J5", "formula"),
                                 ("equity_weight", "D4", "market_value"),
                                 ("debt_weight", "I4", "market_value"), ("wacc", "G2", "formula")]:
        assumptions.append((concept, "base", float(val("WAAC", cell)), "ratio", basis, None, None,
                            "WAAC sheet", bid(concept, "assumption", "base")))
    assumptions.append(("price", "base", float(val("Stock Price", "E4")), "currency", "market_close",
                        None, None, "Stock Price", bid("price", "assumption", "base")))
    assumptions.append(("shares_outstanding", "base", float(val("Stock Price", "E6")), "count",
                        "analyst", None, None, "Key Stats", bid("shares_outstanding", "assumption",
                                                                  "base")))

    for i, (concept, code, v, unit, basis, y0, y1, note, b) in enumerate(assumptions, 1):
        con.execute("INSERT INTO assumption(assumption_id,model_id,scenario_id,concept_id,value,unit,"
                    "basis,from_year,to_year,source_note,binding_id) VALUES (?,?,?,?,?,?,?,?,?,?,?)",
                    (f"A-{i:04d}", MODEL, f"SPCX-2026-{code}", concept, v, unit, basis, y0, y1,
                     note, b))

    # estimates per scenario: FCFF forecast block + segment lines
    est = []
    for code, asheet, fsheet, _, _ in SCEN:
        for col, yr in zip("GHIJKLMNOP", range(2026, 2036)):
            for row, concept in FCONCEPT.items():
                v = val(fsheet, f"{col}{row}")
                if v is None or isinstance(v, str):
                    continue
                vv = float(v)
                if concept == "capex":
                    vv = abs(vv)  # normalise to the concept convention: outflow positive
                est.append((concept, code, yr, vv, frm(fsheet, f"{col}{row}"),
                            bid(concept, "forecast", code)))
            for row, concept in SEGMENTS.items():
                v = val(asheet, f"{col}{row}")
                if v is None or isinstance(v, str):
                    continue
                est.append((concept, code, yr, float(v), frm(asheet, f"{col}{row}"),
                            bid(concept, "forecast", code)))
    for i, (concept, code, yr, v, f, b) in enumerate(est, 1):
        con.execute("INSERT INTO estimate(estimate_id,model_id,scenario_id,concept_id,year,value,"
                    "unit,formula,binding_id) VALUES (?,?,?,?,?,?,?,?,?)",
                    (f"E-{i:04d}", MODEL, f"SPCX-2026-{code}", concept, yr, v, None, f, b))

    # valuation rows
    vrows = []
    for code, _, _, dsheet, _ in SCEN:
        for metric, cell in [("sum_pv_fcff", "C6"), ("terminal_value", "C8"),
                             ("pv_terminal_value", "C9"), ("enterprise_value", "C11"),
                             ("equity_value", "C17"), ("share_value", "C19"), ("upside", "C22")]:
            vrows.append(("dcf", code, metric, float(val(dsheet, cell)), frm(dsheet, cell),
                          bid(metric, "output", code)))
    vrows += [
        ("scenario_weighted", None, "expected_share_value", float(val("Summary", "C9")),
         frm("Summary", "C9"), bid("expected_share_value", "output", None)),
        ("scenario_weighted", None, "upside_to_expected", float(val("Summary", "C11")),
         frm("Summary", "C11"), bid("upside_to_expected", "output", None)),
        ("scenario_weighted", None, "dcf_expected_vs_sotp", float(val("Summary", "C14")),
         frm("Summary", "C14"), bid("dcf_expected_vs_sotp", "output", None)),
        ("scenario_weighted", None, "upside_to_consensus", float(val("Summary", "C16")),
         frm("Summary", "C16"), bid("upside_to_consensus", "output", None)),
        ("scenario_weighted", None, "dcf_vs_consensus", float(val("Summary", "C17")),
         frm("Summary", "C17"), bid("dcf_vs_consensus", "output", None)),
        ("scenario_weighted", None, "sotp_vs_consensus", float(val("Summary", "C18")),
         frm("Summary", "C18"), bid("sotp_vs_consensus", "output", None)),
        ("sotp", "sotp", "enterprise_value", float(val("SOTP", "E16")), frm("SOTP", "E16"),
         bid("enterprise_value", "output", "sotp")),
        ("sotp", "sotp", "equity_value", float(val("SOTP", "E19")), frm("SOTP", "E19"),
         bid("equity_value", "output", "sotp")),
        ("sotp", "sotp", "share_value", float(val("SOTP", "E21")), frm("SOTP", "E21"),
         bid("share_value", "output", "sotp")),
        ("sotp", "sotp", "upside", float(val("SOTP", "E23")), frm("SOTP", "E23"),
         bid("upside", "output", "sotp")),
        ("reverse_dcf", "reverse", "implied_growth", float(val("Reverse DCF", "C16")),
         frm("Reverse DCF", "C16"), bid("implied_growth", "output", "reverse")),
        ("reverse_dcf", "reverse", "terminal_growth", float(val("Reverse DCF", "C17")),
         frm("Reverse DCF", "C17"), bid("terminal_growth", "output", "reverse")),
        ("reverse_dcf", "reverse", "implied_revenue", float(val("Reverse DCF", "C19")),
         frm("Reverse DCF", "C19"), bid("implied_revenue", "output", "reverse")),
        ("reverse_dcf", "reverse", "our_revenue_terminal", float(val("Reverse DCF", "C21")),
         frm("Reverse DCF", "C21"), bid("our_revenue_terminal", "output", "reverse")),
        ("reverse_dcf", "reverse", "implied_vs_our_revenue", float(val("Reverse DCF", "C22")),
         frm("Reverse DCF", "C22"), bid("implied_vs_our_revenue", "output", "reverse")),
        ("reverse_dcf", "reverse", "pv_explicit_fcff", float(val("Reverse DCF", "C11")),
         frm("Reverse DCF", "C11"), bid("pv_explicit_fcff", "output", "reverse")),
        ("reverse_dcf", "reverse", "implied_terminal_value_pv", float(val("Reverse DCF", "C12")),
         frm("Reverse DCF", "C12"), bid("implied_terminal_value_pv", "output", "reverse")),
        ("reverse_dcf", "reverse", "fcff_terminal_year", float(val("Reverse DCF", "C14")),
         frm("Reverse DCF", "C14"), bid("fcff_terminal_year", "output", "reverse")),
    ]
    for i, (method, var, metric, v, f, b) in enumerate(vrows, 1):
        scen_id = f"SPCX-2026-{var}" if var in ("bear", "base", "bull") else None
        con.execute("INSERT INTO valuation(valuation_id,model_id,scenario_id,method,metric,value,"
                    "currency,weight,formula,binding_id) VALUES (?,?,?,?,?,?,?,?,?,?)",
                    (f"V-{i:04d}", MODEL, scen_id, method, metric, v, "USD", None, f, b))

    # SOTP components
    for i, row in enumerate([6, 7, 9, 10, 12, 13, 14], 1):
        w = val("SOTP", f"F{row}")
        vps = val("SOTP", f"G{row}")
        con.execute("INSERT INTO sotp_component(sotp_id,model_id,segment,method,revenue,multiple,"
                    "value,weight,value_per_share) VALUES (?,?,?,?,?,?,?,?,?)",
                    (f"S-{i:02d}", MODEL, str(val("SOTP", f"B{row}")), "ev_sales_multiple",
                     float(val("SOTP", f"C{row}")), float(val("SOTP", f"D{row}")),
                     float(val("SOTP", f"E{row}")),
                     None if w is None or isinstance(w, str) else float(w),
                     None if vps is None or isinstance(vps, str) else float(vps)))

    # consensus
    con.execute("INSERT INTO consensus(consensus_id,model_id,kind,firm,rating,price_target,n_analysts)"
                " VALUES (?,?,?,?,?,?,?)",
                ("C-AVG", MODEL, "average", None, None, float(val("Consensus", "C12")), None))
    con.execute("INSERT INTO consensus(consensus_id,model_id,kind,firm,rating,price_target,n_analysts)"
                " VALUES (?,?,?,?,?,?,?)",
                ("C-MED", MODEL, "median", None, None, float(val("Consensus", "C13")), None))
    con.execute("INSERT INTO consensus(consensus_id,model_id,kind,firm,rating,price_target,n_analysts)"
                " VALUES (?,?,?,?,?,?,?)",
                ("C-LOW", MODEL, "low", None, None, float(val("Consensus", "C14")), None))
    con.execute("INSERT INTO consensus(consensus_id,model_id,kind,firm,rating,price_target,n_analysts)"
                " VALUES (?,?,?,?,?,?,?)",
                ("C-HIGH", MODEL, "high", None, None, float(val("Consensus", "C15")), None))
    con.execute("INSERT INTO consensus(consensus_id,model_id,kind,firm,rating,price_target,n_analysts)"
                " VALUES (?,?,?,?,?,?,?)",
                ("C-SUM", MODEL, "summary", None, str(val("Consensus", "C17")), None,
                 int(val("Consensus", "C16"))))
    n_an = 0
    for r in range(6, 24):
        firm = val("Consensus", f"F{r}")
        if firm is None:
            continue
        n_an += 1
        con.execute("INSERT INTO consensus(consensus_id,model_id,kind,firm,rating,price_target,"
                    "n_analysts) VALUES (?,?,?,?,?,?,?)",
                    (f"C-{n_an:02d}", MODEL, "analyst", str(firm), str(val("Consensus", f"G{r}")),
                     float(val("Consensus", f"H{r}")), None))

    # facts from the CapitalIQ export statements (vendor_export, no filing)
    periods = [("B", "2023-01-01", "2023-12-31", "2023-12-31"),
               ("C", "2024-01-01", "2024-12-31", "2024-12-31"),
               ("D", "2025-01-01", "2025-12-31", "2025-12-31"),
               ("E", "2025-10-01", "2026-09-30", "2026-09-30")]
    n_fact = 0
    for sheet, rows in [("Income Statement", IS_ROWS), ("Balance Sheet", BS_ROWS),
                        ("Cash Flow", CF_ROWS)]:
        for concept, row in rows.items():
            for col, pstart, pend, bsend in periods:
                raw = val(sheet, f"{col}{row}")
                if raw is None or isinstance(raw, str):
                    continue
                v = float(raw)
                if concept == "capex":
                    v = abs(v)  # normalize outflow to positive, same as the NVIDIA facts
                if sheet == "Balance Sheet":
                    ps, pt, pe = None, "instant", bsend
                else:
                    ps, pt, pe = pstart, "duration", pend
                unit = "shares" if concept == "shares_outstanding" else "USD"
                con.execute("INSERT INTO fact(fact_id,filing_id,concept_id,period_start,period_end,"
                            "period_type,value,unit,decimals,xbrl_tag,locator,method,confidence) "
                            "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                            (f"{ISSUER}-{col}-{concept}", None, concept, ps, pe, pt, v * 1e6, unit,
                             None, None, f"CapitalIQ export, {sheet} row {row}", "vendor_export",
                             "confirmed"))
                n_fact += 1

    # version
    def collect(sql):
        return [str(r[0]) for r in con.execute(sql).fetchall()]

    fh = sha256_text("\n".join(collect(
        "SELECT fact_id||'|'||value FROM fact ORDER BY fact_id")))
    ah = sha256_text("\n".join(collect(
        "SELECT assumption_id||'|'||value FROM assumption ORDER BY assumption_id")))
    bh = sha256_text("\n".join(collect(
        "SELECT binding_id||'|'||sheet||'|'||cell FROM binding ORDER BY binding_id")))
    now = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    for pr in args.prior:
        vid, vno, cat, pf, pa, pb = pr.split("|")
        con.execute("INSERT INTO version(version_id,model_id,version_no,created_at,author,"
                    "parent_version_id,change_log,facts_hash,assumptions_hash,bindings_hash) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?)",
                    (vid, MODEL, int(vno), cat, "Gregoire Defawe", None, None, pf, pa, pb))
    con.execute("INSERT INTO version(version_id,model_id,version_no,created_at,author,"
                "parent_version_id,change_log,facts_hash,assumptions_hash,bindings_hash) "
                "VALUES (?,?,?,?,?,?,?,?,?,?)",
                (f"SPCX-2026-v{args.version_no}", MODEL, args.version_no, now, "Gregoire Defawe",
                 args.parent_version, args.change_log, fh, ah, bh))

    con.commit()
    for t in ["concept", "issuer", "model", "scenario", "binding", "assumption", "estimate",
              "valuation", "sotp_component", "consensus", "fact", "version"]:
        print(f"  {t:15s}", con.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0])
    print("hashes", fh[:12], ah[:12], bh[:12])
    con.close()


if __name__ == "__main__":
    main()
