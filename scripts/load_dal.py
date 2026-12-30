#!/usr/bin/env python3
"""Load the Delta Air Lines model (first US 10-K name built from companyfacts, first airline)."""
import argparse
import json
import os
import sqlite3
import sys
from datetime import datetime, timezone

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from load_nvda import CONCEPTS as BASE_CONCEPTS, file_sha256, sha256_text
from load_ucb import NEW_CONCEPTS as UCB_CONCEPTS

ISSUER, MODEL, SCENARIO = "DAL", "DAL-2025", "DAL-2025-base"
YEARS = ["FY2021", "FY2022", "FY2023", "FY2024", "FY2025"]
COLS = "BCDEF"
FC_YEARS = [f"FY{y}E" for y in range(2026, 2031)]
REUSED_FROM_UCB = {"nonoperating_income_expense"} if False else set()
NEW_CONCEPTS = [
    ("operating_profit", "Operating income", "statement", "income", "currency", None, None, None, [], []),
    ("profit_before_tax", "Income before income taxes", "statement", "income", "currency", None, None, None, [], []),
    ("other_opex", "Other operating expenses", "statement", "income", "currency", "positive_outflow", None, None, [], []),
    ("trade_payables", "Accounts payable", "statement", "balance", "currency", "positive_outflow", None, None, [], []),
    ("shares_outstanding", "Shares outstanding", "statement", "balance", "count", None, None, None, [], []),
    ("fuel_costs", "Aircraft fuel and related taxes", "statement", "income", "currency", "positive_outflow", None, None, [], []),
    ("labor", "Salaries and related costs", "statement", "income", "currency", "positive_outflow", None, None, [], []),
    ("costs_and_expenses", "Total operating expenses", "statement", "income", "currency", "positive_outflow", None, None, [], []),
    ("depreciation", "Depreciation and amortization (income statement)", "statement", "income", "currency", "positive_outflow", None, None, [], []),
    ("nonoperating", "Non-operating income (expense), net", "statement", "income", "currency", None, None, None, [], []),
    ("eps_basic", "Basic earnings per share", "statement", "income", "currency", None, None, None, [], []),
    ("eps_diluted", "Diluted earnings per share", "statement", "income", "currency", None, None, None, [], []),
    ("dps", "Dividend per share", "statement", "income", "currency", None, None, None, [], []),
    ("shares_diluted", "Diluted weighted average shares", "statement", "income", "count", None, None, None, [], []),
    ("rou_assets", "Operating lease right-of-use assets", "statement", "balance", "currency", None, None, None, [], []),
    ("debt_current", "Current maturities of long-term debt", "statement", "balance", "currency", "positive_outflow", None, None, [], []),
    ("lease_current", "Current finance lease liabilities", "statement", "balance", "currency", "positive_outflow", None, None, [], []),
    ("debt_noncurrent", "Long-term debt", "statement", "balance", "currency", "positive_outflow", None, None, [], []),
    ("lease_noncurrent", "Non-current finance lease liabilities", "statement", "balance", "currency", "positive_outflow", None, None, [], []),
    ("total_liabilities", "Total liabilities", "statement", "balance", "currency", "positive_outflow", None, None, [], []),
    ("retained_earnings", "Retained earnings", "statement", "balance", "currency", None, None, None, [], []),
    ("accounts_payable", "Accounts payable", "statement", "balance", "currency", "positive_outflow", None, None, [], []),
    ("accounts_receivable", "Accounts receivable, net", "statement", "balance", "currency", None, None, None, [], []),
    ("inventory", "Fuel inventory and other inventory", "statement", "balance", "currency", None, None, None, [], []),
    ("dividends_paid", "Dividends paid", "statement", "cash", "currency", "positive_outflow", None, None, [], []),
    ("buybacks", "Share repurchases", "statement", "cash", "currency", "positive_outflow", None, None, [], []),
    ("fuel_pct_revenue", "Aircraft fuel % of revenue", "driver", "income", "ratio", None, None, None, [], []),
    ("labor_pct_revenue", "Salaries and related costs % of revenue", "driver", "income", "ratio", None, None, None, [], []),
    ("other_opex_pct_revenue", "Other operating expenses % of revenue", "driver", "income", "ratio", None, None, None, [], []),
    ("cash", "Cash and cash equivalents", "statement", "balance", "currency", None, None, None, [], []),
    ("receivables", "Accounts receivable", "statement", "balance", "currency", None, None, None, [], []),
    ("inventory", "Inventories", "statement", "balance", "currency", None, None, None, [], []),
    ("current_assets", "Total current assets", "statement", "balance", "currency", None, None, None, [], []),
    ("ppe", "Property, plant and equipment, net", "statement", "balance", "currency", None, None, None, [], []),
    ("noncurrent_assets", "Total non-current assets", "statement", "balance", "currency", None, None, None, [], []),
    ("total_assets", "Total assets", "statement", "balance", "currency", None, None, None, [], []),
    ("current_liabilities", "Total current liabilities", "statement", "balance", "currency", "positive_outflow", None, None, [], []),
    ("equity", "Total stockholders equity", "statement", "balance", "currency", None, None, None, [], []),
    ("dna", "Depreciation and amortization (cash flow add-back)", "statement", "cash", "currency", None, None, None, [], []),
    ("cfo", "Cash provided by operating activities", "statement", "cash", "currency", None, None, None, [], []),
    ("capex", "Capital expenditure", "statement", "cash", "currency", "positive_outflow", None, None, [], []),
    ("opex_pct_revenue", "Other operating expenses % of revenue", "driver", "income", "ratio", None, None, None, [], []),
]
BASE_IDS = {c[0] for c in BASE_CONCEPTS}
CONCEPTS = (BASE_CONCEPTS + [c for c in NEW_CONCEPTS if c[0] not in BASE_IDS])
IS_FACTS = {"revenue": 2, "fuel_costs": 3, "labor": 4, "depreciation": 5,
            "costs_and_expenses": 7, "nonoperating": 9, "income_tax": 11,
            "eps_basic": 13, "eps_diluted": 14, "dps": 15, "shares_diluted": 16}
IS_FORMULA = {"operating_profit": 8, "profit_before_tax": 10, "net_income": 12}
BS_ROWS = {"cash": 2, "accounts_receivable": 3, "inventory": 4, "current_assets": 6,
           "ppe": 8, "rou_assets": 9, "noncurrent_assets": 10, "total_assets": 12,
           "accounts_payable": 14, "debt_current": 15, "lease_current": 16,
           "current_liabilities": 17, "debt_noncurrent": 19, "lease_noncurrent": 20,
           "retained_earnings": 22, "equity": 23}
BS_FORMULA = {"total_liabilities": 21}
CF_ROWS = {"dna": 2, "cfo": 3, "capex": 4, "dividends_paid": 5, "buybacks": 6}
FCONCEPT = {2: "revenue", 3: "revenue_growth", 4: "fuel_costs", 6: "labor", 8: "dna",
            10: "other_opex", 12: "ebit", 13: "ebit_margin", 14: "income_tax",
            15: "tax_rate", 16: "nopat", 18: "capex", 19: "capex_pct_revenue",
            20: "change_nwc", 21: "fcff", 22: "fcff_margin"}
NWC_FCONCEPT = {2: "accounts_receivable", 3: "inventory", 4: "trade_payables", 5: "nwc",
                6: "change_nwc", 7: "dso", 8: "inventory_pct_revenue", 9: "dpo"}
DRIVERS = {2: "revenue_growth", 3: "fuel_pct_revenue", 4: "labor_pct_revenue",
           5: "dna_pct_revenue", 6: "other_opex_pct_revenue", 7: "tax_rate",
           8: "capex_pct_revenue"}
KEY = {"cost_of_revenue": "costs_and_expenses", "operating_profit": "operating_income",
       "accounts_receivable": "receivables", "trade_payables": "accounts_payable"}
URL = "https://www.sec.gov/Archives/edgar/data/27904/000002790426000013/dal-20251231.htm"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--schema", required=True)
    ap.add_argument("--workbook", required=True)
    ap.add_argument("--financials", required=True)
    ap.add_argument("--out", required=True)
    a = ap.parse_args()
    if os.path.exists(a.out):
        os.remove(a.out)
    con = sqlite3.connect(a.out)
    con.execute("PRAGMA foreign_keys = ON")
    con.executescript(open(a.schema, encoding="utf-8").read())
    wbf = openpyxl.load_workbook(a.workbook, data_only=False)
    wbv = openpyxl.load_workbook(a.workbook, data_only=True)

    def val(sh, cell):
        return wbv[sh][cell].value

    def frm(sh, cell):
        v = wbf[sh][cell].value
        return v if isinstance(v, str) and v.startswith("=") else None

    for c in CONCEPTS:
        con.execute("INSERT INTO concept(concept_id,label,domain,statement,unit_type,"
                    "sign_convention,parent_id,definition,xbrl_tags,aliases) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?)",
                    (c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7], json.dumps(c[8]),
                     json.dumps(c[9])))
    con.execute("INSERT INTO issuer(issuer_id,legal_name,ticker,exchange,cik,lei,country,"
                "reporting_currency,sector) VALUES (?,?,?,?,?,?,?,?,?)",
                (ISSUER, "Delta Air Lines, Inc.", "DAL", "NYSE", "0000027904", None, "US",
                 "USD", "Air transport"))
    fin = json.load(open(a.financials))
    years = fin["years"]
    origin = fin.get("origin", {})
    for pkg in (2021, 2022, 2023, 2024, 2025):
        con.execute("INSERT INTO filing(filing_id,issuer_id,form,taxonomy,period_end,"
                    "fiscal_year,filed_date,accession,url,is_annual) VALUES (?,?,?,?,?,?,?,?,?,1)",
                    (f"DAL-10K-FY{pkg}", ISSUER, "10-K", "us-gaap", f"{pkg}-12-31", pkg,
                     None, None, URL))

    def add_fact(concept, y, value, section, key):
        if value is None:
            return
        fy = f"FY{y}"
        pkg = origin.get(f"{fy}|{key}")
        fid = f"DAL-10K-FY{pkg}" if pkg else None
        unit = "USD/share" if concept in ("eps_basic", "eps_diluted", "dps") else (
            "count" if concept == "shares_diluted" else "USD")
        pstart = None if section == "balance_sheet" else f"{y}-01-01"
        ptype = "instant" if section == "balance_sheet" else "duration"
        con.execute("INSERT INTO fact(fact_id,filing_id,concept_id,period_start,period_end,"
                    "period_type,value,unit,decimals,xbrl_tag,locator,method,confidence) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                    (f"DAL-{fy}-{concept}", fid, concept, pstart, f"{y}-12-31", ptype,
                     float(value), unit, None,
                     fin["tags_used"].get(key, {}).get(fy), None, "xbrl", "confirmed"))

    for y in (2021, 2022, 2023, 2024, 2025):
        fy = f"FY{y}"
        for grp, section in ((IS_FACTS, "income_statement"), (IS_FORMULA, "income_statement"),
                             (BS_ROWS, "balance_sheet"), (BS_FORMULA, "balance_sheet"),
                             (CF_ROWS, "cash_flow")):
            for concept in grp:
                key = KEY.get(concept, concept)
                add_fact(concept, y, years[fy][section].get(key), section, key)

    con.execute("INSERT INTO model(model_id,issuer_id,author,family,as_of_date,"
                "market_snapshot_date,fiscal_year_end,currency,scale,base_year,horizon_years,"
                "file_ref,file_hash,status) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,'draft')",
                (MODEL, ISSUER, "Generated by the book tool", "hand_built", "2025-12-31",
                 "2026-12-29", "2025-12-31", "USD", "millions", 2025, 5,
                 "goldset/DAL/recalc/DAL_model_v1.xlsx", file_sha256(a.workbook)))
    con.execute("INSERT INTO scenario(scenario_id,model_id,code,label,weight,thesis) "
                "VALUES (?,?,?,?,?,?)", (SCENARIO, MODEL, "base", "Single scenario", 1.0, None))

    bindings = []

    def add_b(concept, role, sheet, cell, label_cell, formula_cell=None, axis=None):
        lab = val(sheet, label_cell)
        bindings.append((concept, role, sheet, cell,
                         None if lab is None else str(lab),
                         frm(sheet, formula_cell) if formula_cell else None, axis))

    AX = "cols B-F = FY2021-FY2025; cols L-P = FY2026E-FY2030E"
    for concept, row in IS_FACTS.items():
        add_b(concept, "history", "Income Statement", f"B{row}:F{row}", f"A{row}", None, AX)
    for concept, row in IS_FORMULA.items():
        add_b(concept, "history", "Income Statement", f"B{row}:F{row}", f"A{row}", f"B{row}", AX)
    for concept, row in BS_ROWS.items():
        add_b(concept, "history", "Balance Sheet", f"B{row}:F{row}", f"A{row}", None, AX)
    for concept, row in BS_FORMULA.items():
        add_b(concept, "history", "Balance Sheet", f"B{row}:F{row}", f"A{row}", f"B{row}", AX)
    for concept, row in CF_ROWS.items():
        add_b(concept, "history", "Cash Flow", f"B{row}:F{row}", f"A{row}", None, AX)
    for row, concept in FCONCEPT.items():
        add_b(concept, "history", "FCFF", f"B{row}:F{row}", f"A{row}", f"B{row}", AX)
        add_b(concept, "forecast", "FCFF", f"L{row}:P{row}", f"A{row}", f"L{row}",
              "cols L-P = FY2026E-FY2030E")
    for row, concept in NWC_FCONCEPT.items():
        add_b(concept, "history", "NWC", f"B{row}:F{row}", f"A{row}", f"B{row}", AX)
        add_b(concept, "forecast", "NWC", f"L{row}:P{row}", f"A{row}", f"L{row}",
              "cols L-P = FY2026E-FY2030E")
    for row, concept in DRIVERS.items():
        add_b(concept, "assumption", "Forecasts", f"B{row}:F{row}", f"A{row}", f"B{row}",
              "cols B-F = FY2026E-FY2030E")
    for concept, row in (("dso", 7), ("inventory_pct_revenue", 8), ("dpo", 9)):
        add_b(concept, "assumption", "NWC", f"L{row}:P{row}", f"A{row}", f"L{row}",
              "cols L-P = FY2026E-FY2030E")
    ITEMS = [("risk_free_rate", "WACC", "B2", "market", "ratio"),
             ("erp", "ERP", "B2", "damodaran", "ratio"),
             ("beta", "Beta", "B6", "damodaran_industry", "ratio"),
             ("beta_raw", "Beta", "B2", "damodaran_industry", "ratio"),
             ("beta_unlevered", "Beta", "B3", "damodaran_industry", "ratio"),
             ("debt_equity", "Beta", "B4", "market_value", "ratio"),
             ("cost_of_equity", "WACC", "B5", "formula", "ratio"),
             ("cost_of_debt", "WACC", "B6", "report_average", "ratio"),
             ("cost_of_debt_after_tax", "WACC", "B8", "formula", "ratio"),
             ("equity_weight", "WACC", "B9", "formula", "ratio"),
             ("debt_weight", "WACC", "B10", "formula", "ratio"),
             ("wacc", "WACC", "B11", "formula", "ratio"),
             ("terminal_growth", "DCF", "B4", "analyst", "ratio"),
             ("shares_outstanding", "DCF", "B13", "report_text", "count"),
             ("price", "DCF", "B15", "market_close", "currency")]
    DCF_OUT = [("sum_pv_fcff", "B6"), ("terminal_value", "B7"), ("pv_terminal_value", "B8"),
               ("enterprise_value", "B9"), ("net_debt", "B10"), ("minority_interest", "B11"),
               ("equity_value", "B12"), ("share_value", "B14"), ("upside", "B16")]
    for concept, sheet, cell, basis, unit in ITEMS:
        add_b(concept, "assumption", sheet, cell, "A" + cell[1:], cell, None)
    for metric, cell in DCF_OUT:
        add_b(metric, "output", "DCF", cell, "A" + cell[1:], cell, None)

    bid_map = {}
    for i, (concept, role, sheet, cell, label, formula, axis) in enumerate(bindings, 1):
        bid = f"B-{i:03d}"
        con.execute("INSERT INTO binding(binding_id,model_id,concept_id,role,variant,sheet,cell,"
                    "label_observed,formula,period_axis,method,validated_by,validated_at) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                    (bid, MODEL, concept, role, None, sheet, cell, label, formula, axis,
                     "generated", None, "2026-12-30"))
        bid_map[(concept, role, sheet)] = bid

    assumptions = []
    for row, concept in DRIVERS.items():
        for k, col in enumerate("BCDEF"):
            v = val("Forecasts", f"{col}{row}")
            if v is None or isinstance(v, str):
                continue
            note = val("Forecasts", f"G{row}")
            basis = "analyst" if note and "generated" not in str(note).lower() else \
                "historical_median"
            assumptions.append((concept, float(v), 2026 + k, "ratio", basis,
                                str(note or "median 5Y"),
                                bid_map.get((concept, "assumption", "Forecasts"))))
    for row, concept in ((7, "dso"), (8, "inventory_pct_revenue"), (9, "dpo")):
        for k, col in enumerate("LMNOP"):
            v = val("NWC", f"{col}{row}")
            if v is not None and not isinstance(v, str):
                assumptions.append((concept, float(v), 2026 + k, "ratio", "historical_median",
                                    "median 5Y (generated default)",
                                    bid_map.get((concept, "assumption", "NWC"))))
    for concept, sheet, cell, basis, unit in ITEMS:
        v = val(sheet, cell)
        if v is None or isinstance(v, str) or float(v) == 0:
            continue
        note = val(sheet, "C" + cell[1:])
        assumptions.append((concept, float(v), None, unit, basis,
                            None if note is None else str(note),
                            bid_map.get((concept, "assumption", sheet))))
    for i, (concept, v, yr, unit, basis, note, b) in enumerate(assumptions, 1):
        con.execute("INSERT INTO assumption(assumption_id,model_id,scenario_id,concept_id,value,"
                    "unit,basis,from_year,to_year,source_note,binding_id) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?,?)",
                    (f"A-{i:04d}", MODEL, SCENARIO, concept, v, unit, basis, yr, yr, note, b))

    est = []
    for col, yr in zip("LMNOP", range(2026, 2031)):
        for row, concept in FCONCEPT.items():
            v = val("FCFF", f"{col}{row}")
            if v is not None and not isinstance(v, str):
                vv = abs(float(v)) if concept == "capex" else float(v)
                est.append((concept, yr, vv, frm("FCFF", f"{col}{row}"),
                            bid_map.get((concept, "forecast", "FCFF"))))
        for row, concept in NWC_FCONCEPT.items():
            v = val("NWC", f"{col}{row}")
            if v is not None and not isinstance(v, str):
                est.append((concept, yr, float(v), frm("NWC", f"{col}{row}"),
                            bid_map.get((concept, "forecast", "NWC"))))
    for i, (concept, yr, v, f, b) in enumerate(est, 1):
        con.execute("INSERT INTO estimate(estimate_id,model_id,scenario_id,concept_id,year,value,"
                    "unit,formula,binding_id) VALUES (?,?,?,?,?,?,?,?,?)",
                    (f"E-{i:04d}", MODEL, SCENARIO, concept, yr, v, None, f, b))

    for i, (metric, cell) in enumerate(DCF_OUT, 1):
        v = val("DCF", cell)
        if v is None or isinstance(v, str):
            continue
        con.execute("INSERT INTO valuation(valuation_id,model_id,scenario_id,method,metric,value,"
                    "currency,weight,formula,binding_id) VALUES (?,?,?,?,?,?,?,?,?,?)",
                    (f"V-{i:04d}", MODEL, SCENARIO, "dcf", metric, float(v), "USD", None,
                     frm("DCF", cell), bid_map.get((metric, "output", "DCF"))))

    def collect(sql):
        return [str(r[0]) for r in con.execute(sql).fetchall()]

    fh = sha256_text("\n".join(collect("SELECT fact_id||'|'||value FROM fact ORDER BY fact_id")))
    ah = sha256_text("\n".join(collect("SELECT assumption_id||'|'||value FROM assumption ORDER BY assumption_id")))
    bh = sha256_text("\n".join(collect("SELECT binding_id||'|'||sheet||'|'||cell FROM binding ORDER BY binding_id")))
    now = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    con.execute("INSERT INTO version(version_id,model_id,version_no,created_at,author,"
                "parent_version_id,change_log,facts_hash,assumptions_hash,bindings_hash) "
                "VALUES (?,?,?,?,?,?,?,?,?,?)",
                (f"{MODEL}-v1", MODEL, 1, now, "Generated by the book tool", None, None,
                 fh, ah, bh))
    con.commit()
    for t in ["concept", "issuer", "filing", "fact", "model", "scenario", "binding",
              "assumption", "estimate", "valuation", "version"]:
        print(f"  {t:12s}", con.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0])
    con.close()


if __name__ == "__main__":
    main()
