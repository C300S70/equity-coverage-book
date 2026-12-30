#!/usr/bin/env python3
"""Load Delta v2 (institutional driver-tree model) as version 2 of DAL-2025.

Starts from the v1 database (facts, concepts, filings and the v1 version row are
kept), replaces the model layer with the v2 workbook (Operating Stats, Revenue,
Costs, P&L, Balance Sheet, Forecasts, Build, Scenarios, DCF, Multiples,
Consensus, Roll 2026) and writes version 2 with a change_log.

Usage:
  python scripts/load_dal_v2.py --v1-db goldset/DAL/dal_book.db \
      --workbook goldset/DAL/recalc/DAL_model_v2.xlsx \
      --companyfacts goldset/DAL/dal_companyfacts.json \
      --out goldset/DAL/dal_book.db
"""
import argparse
import hashlib
import json
import os
import shutil
import sqlite3
import sys
from datetime import datetime, timezone

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from load_nvda import sha256_text

ISSUER, MODEL = "DAL", "DAL-2025"
SC_BASE, SC_PRIOR, SC_BEAR, SC_BULL = ("DAL-2025-base", "DAL-2025-base-fy2025",
                                       "DAL-2025-bear", "DAL-2025-bull")
YEARS = [2021, 2022, 2023, 2024, 2025]
HCOL = "BCDEF"
FCOL = "LMNOP"

NEW_CONCEPTS = [
    ("rpm", "Revenue passenger miles", "driver", None, "count", None, None,
     "Millions of revenue passenger miles reported in the 10-K Operating Statistics", [], ["RPM"]),
    ("asm", "Available seat miles", "driver", None, "count", None, None,
     "Millions of available seat miles reported in the 10-K Operating Statistics", [], ["ASM"]),
    ("load_factor", "Passenger load factor", "driver", None, "ratio", None, None,
     "RPM over ASM", [], ["Load factor"]),
    ("yield_cents", "Passenger mile yield", "driver", None, "cents", None, None,
     "Cents of passenger revenue per revenue passenger mile", [], ["Yield"]),
    ("casm_cents", "Cost per available seat mile (CASM)", "driver", None, "cents", None, None,
     "Total operating expense per available seat mile, cents", [], ["CASM"]),
    ("casmex_cents", "CASM excluding fuel", "driver", None, "cents", None, None,
     "CASM-Ex as reported: excludes aircraft fuel and the refinery", [], ["CASM-Ex"]),
    ("fuel_gallons", "Fuel gallons consumed", "driver", None, "count", None, None,
     "Millions of gallons of jet fuel consumed", [], ["Gallons"]),
    ("fuel_price_per_gallon", "Average fuel price per gallon", "driver", None, "currency",
     None, None, "USD per gallon of jet fuel", [], ["Fuel price"]),
    ("employees", "Full-time equivalent employees", "driver", None, "count", None, None,
     "Employees as reported in the Operating Statistics", [], ["Employees"]),
    ("pax_revenue", "Passenger revenue", "statement", "income", "currency", "positive_inflow",
     "revenue", "Passenger ticket, loyalty travel award and travel-related revenue", [], []),
    ("cargo_revenue", "Cargo revenue", "statement", "income", "currency", "positive_inflow",
     "revenue", "Cargo revenue", [], []),
    ("other_revenue", "Other revenue", "statement", "income", "currency", "positive_inflow",
     "revenue", "Refinery, loyalty programme, ancillary and other revenue", [], []),
    ("prasm_cents", "Passenger revenue per ASM", "driver", None, "cents", None, None,
     "Passenger revenue per available seat mile, cents", [], ["PRASM"]),
    ("trasm_cents", "Total revenue per ASM", "driver", None, "cents", None, None,
     "Total operating revenue per available seat mile, cents", [], ["TRASM"]),
    ("nonfuel_casm_cents", "Non-fuel unit cost per ASM (labour and other)",
     "driver", None, "cents", None, None,
     "Labour plus other operating expense per available seat mile, cents", [], []),
    ("nonfuel_cost", "Non-fuel operating cost", "model", "income", "currency",
     "positive_outflow", None,
     "All-in non-fuel operating cost: non-fuel unit cost x ASM; includes labour", [], []),
    ("capacity_growth", "Capacity growth (ASM)", "driver", None, "ratio", None, None,
     "Year-over-year ASM growth", [], []),
    ("yield_growth", "Yield growth", "driver", None, "ratio", None, None,
     "Year-over-year passenger mile yield growth", [], []),
    ("nonfuel_unit_cost_growth", "Non-fuel unit cost growth", "driver", None, "ratio",
     None, None, "Growth of the all-in non-fuel unit cost", [], []),
    ("other_revenue_growth", "Other revenue growth", "driver", None, "ratio", None, None,
     "Growth of other revenue (refinery, loyalty, ancillary)", [], []),
    ("gross_debt", "Gross debt (debt plus finance leases)", "statement", "balance",
     "currency", "positive_outflow", None,
     "Long-term debt, current maturities and finance leases", [], []),
    ("net_debt_ebitda", "Net debt / EBITDA", "driver", None, "ratio", None, None,
     "Net debt over EBIT plus D&A", [], []),
    ("nwc_pct_revenue", "Net working capital % of revenue", "driver", None, "ratio",
     None, None, "Net working capital over revenue (negative: loyalty float)", [], []),
    ("ev_ebitda_ratio", "EV / EBITDA", "valuation", None, "ratio", None, None,
     "Enterprise value over EBITDA", [], []),
    ("ev_ebit_ratio", "EV / EBIT", "valuation", None, "ratio", None, None,
     "Enterprise value over EBIT", [], []),
    ("pe_ratio", "P / E", "valuation", None, "ratio", None, None,
     "Price over diluted EPS", [], []),
    ("ev_ebitda_multiple", "EV / EBITDA multiple used in the cross-check", "valuation",
     None, "ratio", None, None, "Analyst multiple applied to base-case EBITDA", [], []),
    ("implied_terminal_growth", "Implied terminal growth at the market price", "valuation",
     None, "ratio", None, None, "Reverse DCF: growth the market price implies", [], []),
    ("implied_fcff_margin", "Implied FCFF margin at the market price", "valuation",
     None, "ratio", None, None, "Reverse DCF: FCFF margin the market price implies", [], []),
    ("consensus_revenue", "Street consensus revenue", "valuation", None, "currency",
     None, None, "Street consensus revenue estimate (free proxy, stockanalysis.com)", [], []),
    ("consensus_eps", "Street consensus EPS (adjusted)", "valuation", None, "per_share",
     None, None, "Street consensus adjusted EPS (free proxy, stockanalysis.com)", [], []),
]

OPS = [
    ("rpm", [134692, 195480, 232241, 246145, 249578], "million_miles"),
    ("asm", [194474, 233226, 272033, 288394, 298045], "million_miles"),
    ("load_factor", [0.69, 0.84, 0.85, 0.85, 0.84], "ratio"),
    ("yield_cents", [16.72, 20.57, 21.06, 20.68, 20.74], "cents"),
    ("casm_cents", [14.40, 20.12, 19.31, 19.30, 19.31], "cents"),
    ("casmex_cents", [12.12, 12.87, 13.17, 13.54, 13.86], "cents"),
    ("fuel_gallons", [2778, 3412, 3926, 4114, 4269], "million_gallons"),
    ("fuel_price_per_gallon", [2.02, 3.36, 2.82, 2.57, 2.30], "USD/gallon"),
    ("employees", [83000, 95000, 103000, 103000, 103000], "count"),
]

XQ = {"revenue": "RevenueFromContractWithCustomerExcludingAssessedTax",
      "fuel_costs": "FuelCosts", "labor": "LaborAndRelatedExpense",
      "dna": "DepreciationDepletionAndAmortization",
      "costs_and_expenses": "CostsAndExpenses",
      "operating_profit": "OperatingIncomeLoss", "net_income": "NetIncomeLoss"}
FIL10Q = {2025: ("DAL-10Q-2025Q3", "0000027904-25-000020", "2025-10-09",
                 "https://www.sec.gov/Archives/edgar/data/27904/000002790425000020/dal-20250930.htm"),
          2026: ("DAL-10Q-2026Q3", "0000027904-26-000038", "2026-10-09",
                 "https://www.sec.gov/Archives/edgar/data/27904/000002790426000038/dal-20260930.htm")}

PL_FACT = {2: "revenue", 3: "fuel_costs", 4: "labor", 5: "depreciation",
           7: "costs_and_expenses", 10: "nonoperating", 12: "income_tax",
           14: "eps_diluted", 15: "shares_diluted"}
PL_FORM = {6: "other_opex", 8: "operating_income", 9: "tax_rate",
           11: "profit_before_tax", 13: "net_income"}
BS_FACT = {2: "cash", 3: "accounts_receivable", 4: "inventory", 5: "current_assets",
           7: "rou_assets", 8: "total_assets", 9: "current_liabilities",
           10: "debt_noncurrent", 11: "debt_current", 12: "lease_current",
           13: "lease_noncurrent", 14: "equity", 19: "accounts_payable"}
BS_FORM = {16: "gross_debt", 17: "net_debt", 18: "net_debt_ebitda", 20: "nwc",
           21: "nwc_pct_revenue"}
OPS_ROW = {2: "rpm", 3: "asm", 4: "load_factor", 5: "yield_cents", 6: "casm_cents",
           7: "casmex_cents", 8: "fuel_gallons", 9: "fuel_price_per_gallon",
           10: "employees"}
REV_FACT = {2: "pax_revenue", 3: "cargo_revenue", 4: "other_revenue", 5: "revenue"}
REV_FORM = {6: "prasm_cents", 7: "trasm_cents"}
COST_FACT = {2: "fuel_costs", 3: "labor", 4: "depreciation", 6: "costs_and_expenses"}
COST_FORM = {5: "other_opex", 8: "nonfuel_casm_cents"}
FC_DRV = {2: "capacity_growth", 3: "load_factor", 4: "yield_growth",
          5: "fuel_price_per_gallon", 6: "nonfuel_unit_cost_growth",
          7: "other_revenue_growth", 8: "dna_pct_revenue", 9: "capex",
          10: "tax_rate"}
DRV_UNIT = {"capacity_growth": "ratio", "load_factor": "ratio", "yield_growth": "ratio",
            "fuel_price_per_gallon": "USD/gallon", "nonfuel_unit_cost_growth": "ratio",
            "other_revenue_growth": "ratio", "dna_pct_revenue": "ratio",
            "capex": "USD_millions", "tax_rate": "ratio"}
BUILD = {2: "asm", 3: "rpm", 4: "pax_revenue", 5: "prasm_cents", 6: "cargo_revenue",
         7: "other_revenue", 8: "revenue", 9: "fuel_costs", 10: "nonfuel_cost",
         11: "dna", 12: "ebit", 13: "income_tax", 14: "nopat", 15: "capex",
         16: "change_nwc", 17: "fcff"}
ROLL_DRV = {25: "revenue_growth", 26: "ebit_margin", 27: "dna_pct_revenue",
            28: "capex", 29: "tax_rate", 30: "nwc_pct_revenue"}
ROLL = {"revenue": "B", "ebit": "C", "nopat": "D", "dna": "E", "capex": "F",
        "change_nwc": "G", "fcff": "H"}
SC_DRV = {2: "capacity_growth", 3: "load_factor", 4: "yield_growth",
          5: "fuel_price_per_gallon", 6: "nonfuel_unit_cost_growth"}
WACC_COMPONENTS = [
    ("risk_free_rate", 0.0506, "market",
     "US 10Y Treasury spot rate, 29 Dec 2026 (book snapshot); unchanged from v1"),
    ("erp", 0.042, "damodaran",
     "Damodaran country table, July 2026 vintage, mature-market premium; unchanged from v1"),
    ("beta", 0.836448423246163, "damodaran_industry",
     "Damodaran Air Transport (US) 0.70 unlevered relevered at own market D/E 0.2599; unchanged from v1"),
    ("beta_raw", 1.19, "damodaran_industry",
     "Damodaran Air Transport (US) levered beta 1.19; unchanged from v1"),
    ("beta_unlevered", 0.70, "damodaran_industry",
     "Damodaran Air Transport (US) unlevered beta 0.70; unchanged from v1"),
    ("debt_equity", 0.25990175856412, "market_value",
     "Gross debt 14,113 over market cap 83.14 x 653.13; unchanged from v1"),
    ("cost_of_equity", 0.0857308337763389, "formula", "rf + beta x ERP"),
    ("cost_of_debt", 0.0602, "report_average",
     "Net interest paid 850 over gross debt 14,113 = 6.0 pct (InterestPaidNet FY2025); unchanged from v1"),
    ("cost_of_debt_after_tax", 0.04515, "formula", "kd x (1 - tax)"),
    ("equity_weight", 0.793712678947028, "formula", "market equity over total capital"),
    ("debt_weight", 0.206287321052972, "formula", "gross debt over total capital"),
]
DCF_OUT_PRIOR = [("sum_pv_fcff", "B12"), ("terminal_value", "B13"),
                 ("pv_terminal_value", "B14"), ("enterprise_value", "B15"),
                 ("net_debt", "B16"), ("equity_value", "B17"), ("share_value", "B19"),
                 ("upside", "B21")]
REV_DCF_PRIOR = [("implied_terminal_growth", "B25"), ("implied_fcff_margin", "B26")]
ROLL_OUT = [("sum_pv_fcff", "B41"), ("terminal_value", "B42"),
            ("pv_terminal_value", "B43"), ("enterprise_value", "B44"),
            ("net_debt", "B45"), ("equity_value", "B46"), ("share_value", "B47"),
            ("upside", "B49")]
REV_DCF_BASE = [("implied_terminal_growth", "B51")]
MULT_OUT = [("ev_ebitda_ratio", "B8"), ("ev_ebit_ratio", "B10"), ("pe_ratio", "B12"),
            ("share_value", "B20"), ("price_target", "B25"), ("upside", "B26")]


def dcf_replay(fcff, w, g, nd, shares, midyear=False):
    pv = sum(cf / (1 + w) ** ((0.5 + i) if midyear else (1 + i)) for i, cf in enumerate(fcff))
    tv = fcff[-1] * (1 + g) / (w - g)
    ev = pv + tv / (1 + w) ** len(fcff)
    return (ev - nd) / shares


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--v1-db", required=True)
    ap.add_argument("--workbook", required=True)
    ap.add_argument("--companyfacts", required=True)
    ap.add_argument("--out", required=True)
    a = ap.parse_args()
    if os.path.abspath(a.v1_db) != os.path.abspath(a.out):
        shutil.copy(a.v1_db, a.out)

    wbf = openpyxl.load_workbook(a.workbook, data_only=False)
    wbv = openpyxl.load_workbook(a.workbook, data_only=True)

    def val(sh, cell):
        return wbv[sh][cell].value

    def frm(sh, cell):
        v = wbf[sh][cell].value
        return v if isinstance(v, str) and v.startswith("=") else None

    con = sqlite3.connect(a.out)
    con.execute("PRAGMA foreign_keys = OFF")

    # snapshot v1 assumptions for the change_log, then clear the model layer
    v1_assumptions = {}
    for r in con.execute("SELECT concept_id, from_year, value FROM assumption"):
        v1_assumptions[(r[0], r[1])] = float(r[2])
    v1_version = con.execute("SELECT version_id, version_no, created_at, author, facts_hash, "
                             "assumptions_hash, bindings_hash FROM version WHERE version_no=1"
                             ).fetchone()
    for t in ("catalyst", "decision", "sotp_component", "consensus", "peer", "exposure",
              "valuation", "estimate", "assumption", "binding", "scenario"):
        con.execute(f"DELETE FROM {t}")

    for c in NEW_CONCEPTS:
        con.execute("INSERT OR IGNORE INTO concept(concept_id,label,domain,statement,unit_type,"
                    "sign_convention,parent_id,definition,xbrl_tags,aliases) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?)",
                    (c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7], json.dumps(c[8]),
                     json.dumps(c[9])))

    for yy, (fid, accn, filed, url) in FIL10Q.items():
        con.execute("INSERT OR IGNORE INTO filing(filing_id,issuer_id,form,taxonomy,period_end,"
                    "fiscal_year,filed_date,accession,url,is_annual) VALUES (?,?,?,?,?,?,?,?,?,0)",
                    (fid, ISSUER, "10-Q", "us-gaap", f"{yy}-09-30", yy, filed, accn, url))

    # -- facts: operating statistics from the 10-K (manual, with locator)
    n_ops = 0
    for concept, vals, unit in OPS:
        for y, v in zip(YEARS, vals):
            con.execute("INSERT OR REPLACE INTO fact(fact_id,filing_id,concept_id,period_start,"
                        "period_end,period_type,value,unit,decimals,xbrl_tag,locator,method,"
                        "confidence) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                        (f"DAL-FY{y}-{concept}", f"DAL-10K-FY{y}", concept, f"{y}-01-01",
                         f"{y}-12-31", "duration", float(v), unit, None, None,
                         f"10-K FY{y} Item 7 MD&A, Operating Statistics table", "manual",
                         "confirmed"))
            n_ops += 1

    # -- facts: nine-month and third-quarter 2025 and 2026 from the 10-Q XBRL
    cf = json.load(open(a.companyfacts))["facts"]["us-gaap"]
    n_xq = 0
    for yy, (fid, accn, filed, url) in FIL10Q.items():
        for concept, tag in XQ.items():
            rows = [f for f in cf[tag]["units"]["USD"]
                    if f.get("accn") == accn.replace("-", "-") and f["start"][:4] == str(yy)]
            for label, start in (("9M", f"{yy}-01-01"), ("Q3", f"{yy}-07-01")):
                cand = [f for f in rows if f["start"] == start and f["end"] == f"{yy}-09-30"]
                if not cand:
                    continue
                f = max(cand, key=lambda x: x.get("filed", ""))
                con.execute("INSERT OR REPLACE INTO fact(fact_id,filing_id,concept_id,"
                            "period_start,period_end,period_type,value,unit,decimals,xbrl_tag,"
                            "locator,method,confidence) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                            (f"DAL-{label}{yy}-{concept}", fid, concept, start, f"{yy}-09-30",
                             "duration", float(f["val"]), "USD", None, f"us-gaap:{tag}", None,
                             "xbrl", "confirmed"))
                n_xq += 1

    # -- facts: street consensus proxy (documented free source)
    LOC_CONS = ("stockanalysis.com/stocks/dal/forecast, read 30 Dec 2026 "
                "(free street proxy, not a paid estimates feed)")
    for fid, concept, per, v, unit in [
            ("DAL-FY2026E-consensus_revenue", "consensus_revenue", "2026-12-31", 75410e6, "USD"),
            ("DAL-FY2027E-consensus_revenue", "consensus_revenue", "2027-12-31", 77380e6, "USD"),
            ("DAL-FY2026E-consensus_eps", "consensus_eps", "2026-12-31", 5.32, "USD/share"),
            ("DAL-FY2027E-consensus_eps", "consensus_eps", "2027-12-31", 7.50, "USD/share")]:
        con.execute("INSERT OR REPLACE INTO fact(fact_id,filing_id,concept_id,period_start,"
                    "period_end,period_type,value,unit,decimals,xbrl_tag,locator,method,"
                    "confidence) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                    (fid, None, concept, per[:4] + "-01-01", per, "duration", v, unit, None,
                     None, LOC_CONS, "manual", "confirmed"))

    # -- model row updated to the v2 workbook
    h = hashlib.sha256(open(a.workbook, "rb").read()).hexdigest()
    ref = a.workbook[a.workbook.find("goldset/"):] if "goldset/" in a.workbook else a.workbook
    con.execute("UPDATE model SET author=?, file_ref=?, file_hash=? WHERE model_id=?",
                ("Thesis build: driver-tree institutional model", ref, h, MODEL))

    for sid, code, label, weight in [
            (SC_BASE, "base", "Base: FY2026E roll (9M reported plus Q4 stub), revenue growth 3 pct, "
             "EBIT margin held at 6.8 pct", 0.50),
            (SC_PRIOR, "base_fy2025", "Prior base: driver tree anchored on FY2025 (superseded by "
             "the FY2026E roll)", None),
            (SC_BEAR, "bear", "Bear: capacity flat, load factor 81 pct, yield flat, fuel 3.00, "
             "CASM-Ex growth 3.5 pct", 0.25),
            (SC_BULL, "bull", "Bull: capacity +5 pct, load factor 87 pct, yield +2.5 pct, fuel "
             "2.35, CASM-Ex growth 1.0 pct", 0.25)]:
        con.execute("INSERT INTO scenario(scenario_id,model_id,code,label,weight,thesis) "
                    "VALUES (?,?,?,?,?,?)", (sid, MODEL, code, label, weight, None))

    # ---------------- bindings ----------------
    bindings = []

    def add_b(concept, role, sheet, cell, label_cell, formula_cell=None, axis=None,
              variant=None, label_override=None, method="manual"):
        lab = label_override if label_override is not None else (
            val(sheet, label_cell) if label_cell else None)
        bindings.append(dict(concept=concept, role=role, sheet=sheet, cell=cell,
                             label=None if lab is None else str(lab),
                             formula=frm(sheet, formula_cell) if formula_cell else None,
                             axis=axis, variant=variant, method=method))

    AXH = "cols B-F = FY2021-FY2025"
    for row, concept in PL_FACT.items():
        add_b(concept, "history", "P&L", f"B{row}:F{row}", f"A{row}", None, AXH)
    for row, concept in PL_FORM.items():
        add_b(concept, "history", "P&L", f"B{row}:F{row}", f"A{row}", f"B{row}", AXH)
    for row, concept in BS_FACT.items():
        add_b(concept, "history", "Balance Sheet", f"B{row}:F{row}", f"A{row}", None, AXH)
    for row, concept in BS_FORM.items():
        add_b(concept, "history", "Balance Sheet", f"B{row}:F{row}", f"A{row}", f"B{row}", AXH)
    for row, concept in OPS_ROW.items():
        add_b(concept, "history", "Operating Stats", f"B{row}:F{row}", f"A{row}", None, AXH)
    for row, concept in REV_FACT.items():
        add_b(concept, "history", "Revenue", f"B{row}:F{row}", f"A{row}", None, AXH)
    for row, concept in REV_FORM.items():
        add_b(concept, "history", "Revenue", f"B{row}:F{row}", f"A{row}", f"B{row}", AXH)
    for row, concept in COST_FACT.items():
        add_b(concept, "history", "Costs", f"B{row}:F{row}", f"A{row}", None, AXH)
    for row, concept in COST_FORM.items():
        add_b(concept, "history", "Costs", f"B{row}:F{row}", f"A{row}", f"B{row}", AXH)

    for row, concept in BUILD.items():
        add_b(concept, "forecast", "Build", f"L{row}:P{row}", f"A{row}", f"L{row}",
              "cols L-P = FY2026E-FY2030E (driver-tree base)")
    add_b("nwc", "forecast", "Build", "L23:P23", "A23", "L23",
          "cols L-P = FY2026E-FY2030E (driver-tree base)")
    for concept, col in ROLL.items():
        add_b(concept, "forecast", "Roll 2026", f"{col}35:{col}39", f"{col}34", f"{col}35",
              "rows 35-39 = FY2027E-FY2031E (rebased base)")

    for row, concept in FC_DRV.items():
        add_b(concept, "assumption", "Forecasts", f"B{row}:F{row}", f"A{row}", f"B{row}",
              "cols B-F = FY2026E-FY2030E")
    for row, concept in ROLL_DRV.items():
        add_b(concept, "assumption", "Roll 2026", f"B{row}", f"A{row}", f"B{row}",
              "single value applied to FY2027E-FY2031E")
    for row, concept in SC_DRV.items():
        add_b(concept, "assumption", "Scenarios", f"B{row}", f"A{row}", None, None, "bear")
        add_b(concept, "assumption", "Scenarios", f"D{row}", f"A{row}", None, None, "bull")
    for concept, sheet, cell in [("wacc", "DCF", "B2"), ("terminal_growth", "DCF", "B3")]:
        add_b(concept, "assumption", sheet, cell, "A" + cell[1:], cell, None)
    for concept, sheet, cell in [("shares_outstanding", "DCF", "B18"), ("price", "DCF", "B20")]:
        add_b(concept, "assumption", sheet, cell, "A" + cell[1:], None, None)
    note_wacc = str(val("DCF", "C2"))
    for concept, *_ in WACC_COMPONENTS:
        add_b(concept, "assumption", "DCF", "C2", "A2", None, None, None, note_wacc,
              method="rule")
    add_b("ev_ebitda_multiple", "assumption", "Multiples", "B17", "A17", None, None)

    for concept, cell in DCF_OUT_PRIOR + REV_DCF_PRIOR:
        add_b(concept, "output", "DCF", cell, "A" + cell[1:], cell, None)
    for concept, cell in ROLL_OUT + REV_DCF_BASE:
        add_b(concept, "output", "Roll 2026", cell, "A" + cell[1:], cell, None)
    for concept, cell in MULT_OUT:
        add_b(concept, "output", "Multiples", cell, "A" + cell[1:], cell, None)

    bid_map = {}
    for i, b in enumerate(bindings, 1):
        bid = f"B-{i:03d}"
        con.execute("INSERT INTO binding(binding_id,model_id,concept_id,role,variant,sheet,cell,"
                    "label_observed,formula,period_axis,method,validated_by,validated_at) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                    (bid, MODEL, b["concept"], b["role"], b["variant"], b["sheet"], b["cell"],
                     b["label"], b["formula"], b["axis"], b["method"], None, "2026-12-30"))
        bid_map[(b["concept"], b["role"], b["sheet"], b["variant"])] = bid

    # ---------------- assumptions ----------------
    assumptions = []

    def add_a(concept, sc, value, unit, basis, y0, y1, note, bid):
        assumptions.append((concept, sc, float(value), unit, basis, y0, y1,
                            None if note is None else str(note), bid))

    for row, concept in FC_DRV.items():
        for k, col in enumerate(HCOL):
            v = val("Forecasts", f"{col}{row}")
            if v is None or isinstance(v, str):
                continue
            note = val("Forecasts", f"G{row}")
            basis = "analyst" if note and str(note).lower().startswith("analyst") \
                else "historical_median"
            add_a(concept, SC_PRIOR, v, DRV_UNIT[concept], basis, 2026 + k, 2026 + k, note,
                  bid_map[(concept, "assumption", "Forecasts", None)])
    ROLL_UNIT = {"revenue_growth": "ratio", "ebit_margin": "ratio",
                 "dna_pct_revenue": "ratio", "capex": "USD_millions", "tax_rate": "ratio",
                 "nwc_pct_revenue": "ratio"}
    for row, concept in ROLL_DRV.items():
        v = val("Roll 2026", f"B{row}")
        note = val("Roll 2026", f"C{row}")
        basis = "formula" if frm("Roll 2026", f"B{row}") else "analyst"
        add_a(concept, SC_BASE, v, ROLL_UNIT[concept], basis, 2027, 2031,
              f"Roll 2026: {note}", bid_map[(concept, "assumption", "Roll 2026", None)])
    SC_UNIT = {"capacity_growth": "ratio", "load_factor": "ratio", "yield_growth": "ratio",
               "fuel_price_per_gallon": "USD/gallon", "nonfuel_unit_cost_growth": "ratio"}
    for row, concept in SC_DRV.items():
        for col, sc, var in (("B", SC_BEAR, "bear"), ("D", SC_BULL, "bull")):
            v = val("Scenarios", f"{col}{row}")
            add_a(concept, sc, v, SC_UNIT[concept], "analyst", None, None,
                  f"Scenarios sheet, {var} case (not wired to a computed value in the workbook)",
                  bid_map[(concept, "assumption", "Scenarios", var)])
    for concept, value, basis, note in WACC_COMPONENTS:
        add_a(concept, SC_BASE, value, "ratio", basis, None, None, note,
              bid_map[(concept, "assumption", "DCF", None)])
    add_a("wacc", SC_BASE, val("DCF", "B2"), "ratio", "formula", None, None,
          "DCF!B2 typed 0.0774; v1 build 0.07736 (see DCF!C2: no change from v1)",
          bid_map[("wacc", "assumption", "DCF", None)])
    add_a("terminal_growth", SC_BASE, val("DCF", "B3"), "ratio", "analyst", None, None,
          "Mature network carrier, nominal USD growth below long-run GDP; unchanged from v1",
          bid_map[("terminal_growth", "assumption", "DCF", None)])
    add_a("shares_outstanding", SC_BASE, val("DCF", "B18"), "count", "report_text", None,
          None, "653,130,708 shares at 31 Jan 2026 (dei EntityCommonStockSharesOutstanding); "
          "unchanged from v1", bid_map[("shares_outstanding", "assumption", "DCF", None)])
    add_a("price", SC_BASE, val("DCF", "B20"), "currency", "market_close", None, None,
          "29 Dec 2026 close (NYSE), book snapshot",
          bid_map[("price", "assumption", "DCF", None)])
    add_a("ev_ebitda_multiple", SC_BASE, val("Multiples", "B17"), "ratio", "analyst", None,
          None, "Multiples!C17: cycle-average for a network carrier, to overwrite from Peers",
          bid_map[("ev_ebitda_multiple", "assumption", "Multiples", None)])

    for i, (concept, sc, v, unit, basis, y0, y1, note, bid) in enumerate(assumptions, 1):
        con.execute("INSERT INTO assumption(assumption_id,model_id,scenario_id,concept_id,"
                    "value,unit,basis,from_year,to_year,source_note,binding_id) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?,?)",
                    (f"A-{i:04d}", MODEL, sc, concept, v, unit, basis, y0, y1, note, bid))

    # ---------------- estimates ----------------
    est = []
    for col, yr in zip(FCOL, range(2026, 2031)):
        for row, concept in BUILD.items():
            v = val("Build", f"{col}{row}")
            if v is None or isinstance(v, str):
                continue
            vv = abs(float(v)) if concept == "capex" else float(v)
            est.append((SC_PRIOR, concept, yr, vv, frm("Build", f"{col}{row}"),
                        bid_map[(concept, "forecast", "Build", None)]))
        v = val("Build", f"{col}23")
        if v is not None and not isinstance(v, str):
            est.append((SC_PRIOR, "nwc", yr, float(v), frm("Build", f"{col}23"),
                        bid_map[("nwc", "forecast", "Build", None)]))
    for k, yr in enumerate(range(2027, 2032)):
        r = 35 + k
        for concept, col in ROLL.items():
            v = val("Roll 2026", f"{col}{r}")
            if v is None or isinstance(v, str):
                continue
            vv = abs(float(v)) if concept == "capex" else float(v)
            est.append((SC_BASE, concept, yr, vv, frm("Roll 2026", f"{col}{r}"),
                        bid_map[(concept, "forecast", "Roll 2026", None)]))
    for i, (sc, concept, yr, v, f, bid) in enumerate(est, 1):
        con.execute("INSERT INTO estimate(estimate_id,model_id,scenario_id,concept_id,year,"
                    "value,unit,formula,binding_id) VALUES (?,?,?,?,?,?,?,?,?)",
                    (f"E-{i:04d}", MODEL, sc, concept, yr, v, None, f, bid))

    # ---------------- valuations ----------------
    vals = []
    for sc, method, sheet, pairs in [
            (SC_BASE, "dcf", "Roll 2026", ROLL_OUT),
            (SC_BASE, "reverse_dcf", "Roll 2026", REV_DCF_BASE),
            (SC_PRIOR, "dcf", "DCF", DCF_OUT_PRIOR),
            (SC_PRIOR, "reverse_dcf", "DCF", REV_DCF_PRIOR),
            (SC_PRIOR, "multiples", "Multiples", MULT_OUT)]:
        for metric, cell in pairs:
            v = val(sheet, cell)
            if v is None or isinstance(v, str):
                continue
            vals.append((sc, method, metric, float(v), frm(sheet, cell),
                         bid_map[(metric, "output", sheet, None)]))
    for i, (sc, method, metric, v, f, bid) in enumerate(vals, 1):
        con.execute("INSERT INTO valuation(valuation_id,model_id,scenario_id,method,metric,"
                    "value,currency,weight,formula,binding_id) VALUES (?,?,?,?,?,?,?,?,?,?)",
                    (f"V-{i:04d}", MODEL, sc, method, metric, v,
                     None if method == "reverse_dcf" else "USD",
                     None, f, bid))

    # ---------------- consensus ----------------
    for i, (kind, rating, pt, n) in enumerate([
            ("average", "Strong Buy", 101.90, 25), ("median", None, 104.30, None),
            ("high", None, 125.0, None), ("low", None, 53.0, None)], 1):
        con.execute("INSERT INTO consensus(consensus_id,model_id,kind,firm,rating,price_target,"
                    "n_analysts) VALUES (?,?,?,?,?,?,?)",
                    (f"DAL-C-{i:03d}", MODEL, kind, "stockanalysis.com", rating, pt, n))

    # ---------------- exposure panel ----------------
    fcff_series = [float(val("Roll 2026", f"H{r}")) for r in range(35, 40)]
    w = float(val("DCF", "B2"))
    g = float(val("DCF", "B3"))
    nd = float(val("Roll 2026", "B45"))
    sh = float(val("DCF", "B18"))
    v0 = dcf_replay(fcff_series, w, g, nd, sh)
    v1 = dcf_replay(fcff_series, w + 0.01, g, nd, sh)
    sens = (v1 / v0 - 1) * 100
    rows = [
        (f"{MODEL}-X-rate", "rate", "ust_10y", "discount_rate", "negative", round(sens, 3),
         "pct_share_value_per_100bp", "wacc",
         f"replay of the stored FCFF series (FY2027E-FY2031E, Roll 2026) at WACC +100 bp "
         f"(wacc {w}); end-of-year discounting as in the workbook (exponents 1 to 5), the "
         f"generated models discount mid-year", "high", "dcf_replay", "quantified"),
        (f"{MODEL}-X-fx", "fx", "none_assessed", "revenue", "negative", None,
         "pct_ebit_per_10pct", None,
         "delta operatively domestic: no currency split disclosed in a form the filing tags; "
         "assess from the geographic note", "none", "none", "not_assessed"),
        (f"{MODEL}-X-fuel", "commodity", "jet_fuel", "opex", "positive", 40.0,
         "mUSD_annual_expense_per_cent_per_gallon", None,
         "2025 Form 10-K, Item 7A (fuel price risk): a one cent increase in the cost of jet fuel "
         "per gallon would result in approximately USD 40 million of additional annual fuel "
         "expense; fuel expense FY2025 USD 9,819 million on 4,269 million gallons at USD 2.30 "
         "per gallon (Item 7)", "high", "disclosed", "quantified"),
    ]
    for eid, fclass, fid, ch, direction, s, unit, bc, ev, conf, method, status in rows:
        con.execute("INSERT INTO exposure(exposure_id,model_id,factor_class,factor_id,channel,"
                    "direction,sensitivity,unit,basis_concept,basis_evidence,confidence,method,"
                    "status) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                    (eid, MODEL, fclass, fid, ch, direction, s, unit, bc, ev, conf, method,
                     status))

    # ---------------- version 2 row with change_log ----------------
    def collect(sql):
        return [str(r[0]) for r in con.execute(sql).fetchall()]

    fh = sha256_text("\n".join(collect(
        "SELECT fact_id||'|'||value FROM fact ORDER BY fact_id")))
    ah = sha256_text("\n".join(collect(
        "SELECT assumption_id||'|'||value FROM assumption ORDER BY assumption_id")))
    bh = sha256_text("\n".join(collect(
        "SELECT binding_id||'|'||sheet||'|'||cell FROM binding ORDER BY binding_id")))

    log = [{"concept_id": "model", "year": None,
            "old": "v1 generated template, single scenario, FY2026E-FY2030E",
            "new": "v2 institutional driver-tree model: operating drivers, scenarios, reverse "
                   "DCF, multiples, street consensus, roll to FY2026E",
            "reason": "reference model built on the 10-K operating statistics and the 9M 2026 "
                      "10-Q facts; v1 kept as version 1"}]
    new_pairs = {(c, y): v for (c, y, v) in
                 [(r[0], r[1], r[2]) for r in
                  con.execute("SELECT concept_id, from_year, value FROM assumption")]}
    for (concept, year), v in sorted(new_pairs.items(), key=lambda x: (x[0][0], x[0][1] or 0)):
        old = v1_assumptions.get((concept, year))
        if old is None or abs(old - v) > 1e-12:
            log.append({"concept_id": concept, "year": year, "old": old, "new": v,
                        "reason": "v2 workbook" if old is not None else "new in v2"})
    dropped = {}
    for (concept, year), v in v1_assumptions.items():
        if (concept, year) not in new_pairs:
            dropped.setdefault(concept, []).append(v)
    for concept, vs in sorted(dropped.items()):
        log.append({"concept_id": concept, "year": "all", "old": vs[0] if vs else None,
                    "new": None,
                    "reason": "removed: v1 template driver replaced by the operating driver tree"})
    log.append({"concept_id": "facts", "year": None,
                "old": "FY2021-FY2025 statements only",
                "new": f"{n_ops} operating statistics facts (10-K Item 7), {n_xq} nine-month and "
                       f"Q3 facts (10-Q XBRL), 4 street consensus facts (free proxy)",
                "reason": "driver tree and FY2026E roll need their source facts"})

    now = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    con.execute("INSERT INTO version(version_id,model_id,version_no,created_at,author,"
                "parent_version_id,change_log,facts_hash,assumptions_hash,bindings_hash) "
                "VALUES (?,?,?,?,?,?,?,?,?,?)",
                (f"{MODEL}-v2", MODEL, 2, now, "Gregoire Defawe with the book tool",
                 v1_version[0], json.dumps(log), fh, ah, bh))
    con.commit()
    con.execute("PRAGMA foreign_keys = ON")
    bad = con.execute("PRAGMA foreign_key_check").fetchall()
    if bad:
        print("FOREIGN KEY PROBLEMS:", bad[:10])
    for t in ["concept", "issuer", "filing", "fact", "model", "scenario", "binding",
              "assumption", "estimate", "valuation", "consensus", "exposure", "version"]:
        print(f"  {t:12s}", con.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0])
    print(f"replay share value {v0:.2f} vs stored {val('Roll 2026', 'B47'):.2f}; "
          f"rate sensitivity {sens:.1f} pct per +100 bp")
    con.close()


if __name__ == "__main__":
    main()
