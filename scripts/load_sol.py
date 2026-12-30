#!/usr/bin/env python3
"""Load the Solvay model (second ESEF name) into the book schema.

History FY2023-FY2025 only: the December 2023 demerger of Syensqo leaves the
FY2021 and FY2022 statements on another perimeter (balance sheet 20,666 M EUR
against 7,022 M EUR at FY2023), so columns B and C of the workbook stay empty.
D&A is displayed in NOTE F11 but not tagged by Solvay (the cash-flow tag
bundles depreciation and impairment, 404 M EUR in 2025 against 316 M EUR of
D&A alone): dna is method='manual' with a locator, dna_and_impairment is the
tagged figure.

Usage:
  python scripts/load_sol.py --schema schema/schema_v0.sql \
      --workbook ../goldset/SOL/recalc/SOL_model_v1.xlsx \
      --financials ../goldset/SOL/sol_financials.json \
      --out ../goldset/SOL/sol_book.db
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
from load_ucb import NEW_CONCEPTS as UCB_CONCEPTS

ISSUER = "SOL"
MODEL = "SOL-2025"
SCENARIO = "SOL-2025-base"

YEARS = ["FY2023", "FY2024", "FY2025"]
COLS = "DEF"
FY_YEARS = [f"FY{y}E" for y in range(2026, 2031)]

BASE_IDS = {c[0] for c in BASE_CONCEPTS}
REUSED = {"sales_marketing", "general_admin", "other_op_income", "profit_before_tax",
          "profit_continuing", "profit_discontinued", "eps_basic", "dps",
          "current_tax_assets", "assets_held_for_sale", "current_assets", "intangibles",
          "goodwill", "deferred_tax_assets", "other_noncurrent_assets",
          "noncurrent_assets", "deferred_tax_liabilities", "employee_benefits",
          "provisions_noncurrent", "noncurrent_liabilities", "provisions_current",
          "trade_payables", "tax_payables_current", "current_liabilities",
          "noncontrolling_interests", "total_liabilities_and_equity", "tax_paid",
          "capex_ppe", "capex_intangibles", "cfi", "cff", "dividends_paid",
          "interest_paid", "net_change_cash", "fx_effect_cash",
          "sales_marketing_pct_revenue", "general_admin_pct_revenue",
          "other_op_income_pct_revenue", "shares_outstanding"}

NEW_CONCEPTS = [
    ("revenue_noncore", "Revenue from non-core activities", "statement", "income", "currency",
     None, None, "Solvay-specific line (tag SOL:RevenueFromNonCoreActivities).", [], []),
    ("net_sales", "Net sales", "statement", "income", "currency", None, None,
     "Solvay-specific line (tag SOL:NetRevenue).", [], []),
    ("commercial_costs", "Commercial costs", "statement", "income", "currency",
     "positive_outflow", None, None, [], []),
    ("earnings_associates", "Earnings from associates and joint ventures", "statement",
     "income", "currency", None, None, None, [], []),
    ("portfolio_restructuring", "Results from portfolio management and major restructuring",
     "statement", "income", "currency", None, None, None, [], []),
    ("legacy_litigation", "Results from legacy remediation and major litigations",
     "statement", "income", "currency", None, None, None, [], []),
    ("cost_of_borrowings", "Cost of borrowings", "statement", "income", "currency",
     "positive_outflow", None, None, [], []),
    ("interest_income", "Interest on loans and short-term deposits", "statement", "income",
     "currency", "positive_inflow", None, None, [], []),
    ("other_finance", "Other gains and (losses) on net indebtedness", "statement", "income",
     "currency", None, None, None, [], []),
    ("discounting_provisions", "Cost of discounting provisions", "statement", "income",
     "currency", "positive_outflow", None, None, [], []),
    ("equity_instruments_fv_result", "Result from equity instruments at fair value",
     "statement", "income", "currency", None, None, None, [], []),
    ("other_current_fin_assets", "Other current financial instruments", "statement",
     "balance", "currency", None, None, None, [], []),
    ("other_current_receivables", "Other current receivables", "statement", "balance",
     "currency", None, None, None, [], []),
    ("right_of_use", "Right-of-use assets", "statement", "balance", "currency", None, None,
     None, [], []),
    ("equity_instruments_fv", "Equity instruments measured at fair value", "statement",
     "balance", "currency", None, None, None, [], []),
    ("investments_associates", "Investments in associates and joint ventures", "statement",
     "balance", "currency", None, None, None, [], []),
    ("other_investments", "Other investments", "statement", "balance", "currency", None,
     None, None, [], []),
    ("issued_capital", "Share capital", "statement", "balance", "currency", None, None,
     None, [], []),
    ("share_premium", "Share premium", "statement", "balance", "currency", None, None,
     None, [], []),
    ("other_reserves", "Other reserves", "statement", "balance", "currency", None, None,
     None, [], []),
    ("financial_debt_noncurrent", "Financial debt (non-current)", "statement", "balance",
     "currency", "positive_outflow", None, None, [], []),
    ("other_noncurrent_liabilities", "Other non-current liabilities", "statement", "balance",
     "currency", "positive_outflow", None, None, [], []),
    ("financial_debt_current", "Financial debt (current)", "statement", "balance", "currency",
     "positive_outflow", None, None, [], []),
    ("dividends_payables", "Dividends payables", "statement", "balance", "currency",
     "positive_outflow", None, None, [], []),
    ("other_current_liabilities", "Other current liabilities", "statement", "balance",
     "currency", "positive_outflow", None, None, [], []),
    ("dna_and_impairment", "Depreciation, amortization and impairment losses (tagged)",
     "statement", "cash", "currency", None, None,
     "Cash-flow tag bundles D&A and impairment; see dna for the split (NOTE F11).", [], []),
    ("lease_payments", "Payment of lease liabilities", "statement", "cash", "currency",
     "positive_outflow", None, None, [], []),
]

CONCEPTS = BASE_CONCEPTS + [c for c in UCB_CONCEPTS if c[0] in REUSED] + NEW_CONCEPTS

IS_FACTS = {"revenue": 2, "revenue_noncore": 3, "net_sales": 4, "cost_of_revenue": 5,
            "sales_marketing": 7, "general_admin": 8, "rnd": 9, "other_op_income": 10,
            "earnings_associates": 11, "portfolio_restructuring": 12,
            "legacy_litigation": 13, "cost_of_borrowings": 15, "interest_income": 16,
            "other_finance": 17, "discounting_provisions": 18,
            "equity_instruments_fv_result": 19, "income_tax": 21,
            "profit_discontinued": 23, "eps_basic": 25, "diluted_eps": 26, "dps": 27}
IS_FORMULA = {"gross_profit": 6, "operating_income": 14, "profit_before_tax": 20,
              "profit_continuing": 22, "net_income": 24}
BS_ROWS = {"cash": 2, "accounts_receivable": 3, "inventory": 4, "current_tax_assets": 5,
           "other_current_fin_assets": 6, "other_current_receivables": 7,
           "assets_held_for_sale": 8, "ppe_net": 10, "right_of_use": 11,
           "intangibles": 12, "goodwill": 13, "equity_instruments_fv": 14,
           "investments_associates": 15, "other_investments": 16,
           "deferred_tax_assets": 17, "other_noncurrent_assets": 18, "issued_capital": 21,
           "share_premium": 22, "other_reserves": 23, "noncontrolling_interests": 24,
           "employee_benefits": 26, "provisions_noncurrent": 27,
           "deferred_tax_liabilities": 28, "financial_debt_noncurrent": 29,
           "other_noncurrent_liabilities": 30, "provisions_current": 32,
           "financial_debt_current": 33, "trade_payables": 34,
           "tax_payables_current": 35, "dividends_payables": 36,
           "other_current_liabilities": 37}
BS_FORMULA = {"current_assets": 9, "noncurrent_assets": 19, "total_assets": 20,
              "equity": 25, "noncurrent_liabilities": 31, "current_liabilities": 38,
              "total_liabilities": 39, "total_liabilities_and_equity": 40}
CF_ROWS = {"dna": 2, "dna_and_impairment": 3, "cfo": 4, "tax_paid": 5, "capex_ppe": 6,
           "capex_intangibles": 7, "cfi": 8, "cff": 9, "dividends_paid": 10,
           "interest_paid": 11, "lease_payments": 12, "net_change_cash": 13,
           "fx_effect_cash": 14}

FCONCEPT = {2: "revenue", 3: "revenue_growth", 4: "cost_of_revenue", 6: "gross_profit",
            7: "gross_margin", 8: "sales_marketing", 10: "rnd", 12: "general_admin",
            14: "other_op_income", 16: "ebit", 17: "ebit_margin", 18: "dna",
            19: "dna_pct_revenue", 20: "ebitda", 21: "ebitda_margin", 22: "income_tax",
            23: "tax_rate", 24: "nopat", 26: "capex", 27: "capex_pct_revenue",
            28: "change_nwc", 29: "fcff", 30: "fcff_margin"}
NWC_FCONCEPT = {2: "accounts_receivable", 3: "inventory", 4: "trade_payables", 5: "nwc",
                6: "change_nwc", 7: "dso", 8: "inventory_pct_revenue", 9: "dpo"}
FORECAST_DRIVERS = {2: "revenue_growth", 3: "gross_margin", 4: "sales_marketing_pct_revenue",
                    5: "rnd_pct_revenue", 6: "general_admin_pct_revenue",
                    7: "other_op_income_pct_revenue", 8: "dna_pct_revenue", 9: "tax_rate",
                    10: "capex_pct_revenue"}

PACKAGE_URL = {
    2023: "https://www.solvay.com/sites/solvay_solvay/files/2024-04/549300MMVL80RTBP3O28-2023-12-31-en_0.zip",
    2024: "https://www.solvay.com/sites/solvay_solvay/files/2025-04/SOLVAY%20AIR%202024_ESEF_EN_02042025_WA.zip",
    2025: "https://www.solvay.com/sites/solvay_solvay/files/2026-03/549300MMVL80RTBP3O28-2025-12-31-1-en.zip",
}
# canonical concept -> extraction key
FIN_KEY = {"cost_of_revenue": "cost_of_sales", "rnd": "research_development",
           "operating_income": "operating_profit", "ppe_net": "ppe",
           "accounts_receivable": "receivables", "inventory": "inventories",
           "diluted_eps": "eps_diluted", "total_liabilities": "liabilities",
           "total_liabilities_and_equity": "equity_and_liabilities",
           "noncontrolling_interests": "noncontrolling_interests",
           "sales_marketing": "commercial_costs"}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--schema", required=True)
    ap.add_argument("--workbook", required=True)
    ap.add_argument("--financials", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--version-no", type=int, default=1)
    ap.add_argument("--parent-version", default=None)
    ap.add_argument("--change-log", default=None)
    ap.add_argument("--prior", action="append", default=[])
    a = ap.parse_args()
    if os.path.exists(a.out):
        os.remove(a.out)
    con = sqlite3.connect(a.out)
    con.execute("PRAGMA foreign_keys = ON")
    con.executescript(open(a.schema, encoding="utf-8").read())

    wbf = openpyxl.load_workbook(a.workbook, data_only=False)
    wbv = openpyxl.load_workbook(a.workbook, data_only=True)

    def val(sheet, cell):
        return wbv[sheet][cell].value

    def frm(sheet, cell):
        v = wbf[sheet][cell].value
        return v if isinstance(v, str) and v.startswith("=") else None

    for c in CONCEPTS:
        con.execute("INSERT INTO concept(concept_id,label,domain,statement,unit_type,"
                    "sign_convention,parent_id,definition,xbrl_tags,aliases) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?)",
                    (c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7], json.dumps(c[8]),
                     json.dumps(c[9])))

    con.execute("INSERT INTO issuer(issuer_id,legal_name,ticker,exchange,cik,lei,country,"
                "reporting_currency,sector) VALUES (?,?,?,?,?,?,?,?,?)",
                (ISSUER, "Solvay SA/NV", "SOLB", "Euronext Brussels", None,
                 "549300MMVL80RTBP3O28", "BE", "EUR", "Chemicals"))

    fin = json.load(open(a.financials))
    years = fin["years"]
    origin = fin.get("origin", {})
    for pkg_year in sorted(PACKAGE_URL):
        fid = f"SOL-ESEF-FY{pkg_year}"
        con.execute("INSERT INTO filing(filing_id,issuer_id,form,taxonomy,period_end,"
                    "fiscal_year,filed_date,accession,url,is_annual) VALUES (?,?,?,?,?,?,?,?,?,1)",
                    (fid, ISSUER, "ESEF-AR", "ifrs-full", f"{pkg_year}-12-31", pkg_year,
                     None, None, PACKAGE_URL[pkg_year]))

    fact_rows = []

    # the manual D&A row was read in the package of the year or of the following year
    DNA_FILING = {2023: 2024, 2024: 2025, 2025: 2025}

    def add_fact(concept, year, value, section, method="xbrl", locator=None, tag=None):
        if value is None:
            return
        fy = f"FY{year}"
        pkg = origin.get(f"{fy}|{FIN_KEY.get(concept, concept)}")
        fid = f"SOL-ESEF-FY{pkg}" if pkg else None
        if method == "manual" and concept == "dna":
            pkg = DNA_FILING[year]
            fid = f"SOL-ESEF-FY{pkg}"
        unit = "EUR/share" if concept in ("eps_basic", "diluted_eps", "dps") else "EUR"
        pstart = None if section == "balance_sheet" else f"{year}-01-01"
        ptype = "instant" if section == "balance_sheet" else "duration"
        fact_rows.append((f"SOL-{fy}-{concept}", fid, concept, pstart, f"{year}-12-31", ptype,
                          float(value), unit, None, tag, locator, method, "confirmed"))

    for y in (2023, 2024, 2025):
        fy = f"FY{y}"
        for concept in IS_FACTS:
            k = FIN_KEY.get(concept, concept)
            add_fact(concept, y, years[fy]["income_statement"].get(k), "income_statement",
                     tag=fin["tags_used"].get(k, {}).get(fy))
        for concept in IS_FORMULA:
            k = FIN_KEY.get(concept, concept)
            add_fact(concept, y, years[fy]["income_statement"].get(k), "income_statement",
                     tag=fin["tags_used"].get(k, {}).get(fy))
        for concept in BS_ROWS:
            k = FIN_KEY.get(concept, concept)
            add_fact(concept, y, years[fy]["balance_sheet"].get(k), "balance_sheet",
                     tag=fin["tags_used"].get(k, {}).get(fy))
        for concept in BS_FORMULA:
            k = FIN_KEY.get(concept, concept)
            add_fact(concept, y, years[fy]["balance_sheet"].get(k), "balance_sheet",
                     tag=fin["tags_used"].get(k, {}).get(fy))
        for concept in CF_ROWS:
            k = FIN_KEY.get(concept, concept)
            if concept == "dna":
                loc = fin.get("manual_facts", {}).get(f"{fy}-dna", {}).get("locator")
                add_fact("dna", y, years[fy]["cash_flow"].get("dna"), "cash_flow",
                         method="manual", locator=loc)
            else:
                add_fact(concept, y, years[fy]["cash_flow"].get(k), "cash_flow",
                         tag=fin["tags_used"].get(k, {}).get(fy))

    seen = set()
    for row in fact_rows:
        if row[0] in seen:
            continue
        seen.add(row[0])
        con.execute("INSERT INTO fact(fact_id,filing_id,concept_id,period_start,period_end,"
                    "period_type,value,unit,decimals,xbrl_tag,locator,method,confidence) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)", row)

    con.execute("INSERT INTO model(model_id,issuer_id,author,family,as_of_date,fiscal_year_end,"
                "currency,scale,base_year,horizon_years,file_ref,file_hash,status) "
                "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,'draft')",
                (MODEL, ISSUER, "Generated by the book tool", "hand_built", "2025-12-31",
                 "2025-12-31", "EUR", "millions", 2025, 5,
                 "goldset/SOL/recalc/SOL_model_v1.xlsx", file_sha256(a.workbook)))
    con.execute("INSERT INTO scenario(scenario_id,model_id,code,label,weight,thesis) "
                "VALUES (?,?,?,?,?,?)", (SCENARIO, MODEL, "base", "Single scenario", 1.0, None))

    bindings = []

    def add_b(concept, role, sheet, cell, label_cell, formula_cell=None, axis=None):
        lab = val(sheet, label_cell)
        bindings.append((concept, role, sheet, cell, None if lab is None else str(lab),
                         frm(sheet, formula_cell) if formula_cell else None, axis))

    AX = "cols D-F = FY2023-FY2025; cols B-C blank (Syensqo demerger, Dec 2023)"
    for concept, row in IS_FACTS.items():
        add_b(concept, "history", "Income Statement", f"D{row}:F{row}", f"A{row}", None, AX)
    for concept, row in IS_FORMULA.items():
        add_b(concept, "history", "Income Statement", f"D{row}:F{row}", f"A{row}", f"D{row}", AX)
    for concept, row in BS_ROWS.items():
        add_b(concept, "history", "Balance Sheet", f"D{row}:F{row}", f"A{row}", None, AX)
    for concept, row in BS_FORMULA.items():
        add_b(concept, "history", "Balance Sheet", f"D{row}:F{row}", f"A{row}", f"D{row}", AX)
    for concept, row in CF_ROWS.items():
        add_b(concept, "history", "Cash Flow", f"D{row}:F{row}", f"A{row}", None, AX)
    for row, concept in FCONCEPT.items():
        add_b(concept, "history", "FCFF", f"D{row}:F{row}", f"A{row}", f"D{row}", AX)
        add_b(concept, "forecast", "FCFF", f"L{row}:P{row}", f"A{row}", f"L{row}",
              "cols L-P = FY2026E-FY2030E")
    for row, concept in NWC_FCONCEPT.items():
        add_b(concept, "history", "NWC", f"D{row}:F{row}", f"A{row}", f"D{row}", AX)
        add_b(concept, "forecast", "NWC", f"L{row}:P{row}", f"A{row}", f"L{row}",
              "cols L-P = FY2026E-FY2030E")
    for row, concept in FORECAST_DRIVERS.items():
        add_b(concept, "assumption", "Forecasts", f"B{row}:F{row}", f"A{row}", f"B{row}",
              "cols B-F = FY2026E-FY2030E")
    for concept, row in [("dso", 7), ("inventory_pct_revenue", 8), ("dpo", 9)]:
        add_b(concept, "assumption", "NWC", f"L{row}:P{row}", f"A{row}", f"L{row}",
              "cols L-P = FY2026E-FY2030E")

    erp_cell = "B2"
    if isinstance(val("ERP", "B3"), (int, float)) and val("ERP", "B3"):
        erp_cell = "B3"
    ITEMS = [
        ("risk_free_rate", "WACC", "B2", "market", "ratio"),
        ("erp", "ERP", erp_cell, "damodaran", "ratio"),
        ("beta", "Beta", "B6",
         "damodaran_industry" if "damodaran" in str(val("Beta", "C3") or "").lower()
         else "peer_bottom_up", "ratio"),
        ("beta_raw", "Beta", "B2",
         "damodaran_industry" if "damodaran" in str(val("Beta", "C2") or "").lower()
         else "peer_bottom_up", "ratio"),
        ("beta_unlevered", "Beta", "B3",
         "damodaran_industry" if "damodaran" in str(val("Beta", "C3") or "").lower()
         else "peer_bottom_up", "ratio"),
        ("debt_equity", "Beta", "B4", "market_value", "ratio"),
        ("cost_of_equity", "WACC", "B5", "formula", "ratio"),
        ("cost_of_debt", "WACC", "B6",
         "report_average" if "average rate" in str(val("WACC", "C6") or "").lower() else "market",
         "ratio"),
        ("cost_of_debt_after_tax", "WACC", "B8", "formula", "ratio"),
        ("equity_weight", "WACC", "B9", "formula", "ratio"),
        ("debt_weight", "WACC", "B10", "formula", "ratio"),
        ("wacc", "WACC", "B11", "formula", "ratio"),
        ("terminal_growth", "DCF", "B4", "analyst", "ratio"),
        ("shares_outstanding", "DCF", "B13", "report_text", "count"),
        ("price", "DCF", "B15", "market_close", "currency"),
    ]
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
    for row, concept in FORECAST_DRIVERS.items():
        for k, col in enumerate("BCDEF"):
            yr = 2026 + k
            v = val("Forecasts", f"{col}{row}")
            if v is None or isinstance(v, str):
                continue
            note = val("Forecasts", f"G{row}")
            if not note or str(note) == "median 3Y (generated default; overwrite)":
                note = "generated default: median FY2023-FY2025; overwrite"
                basis = "historical_median"
            else:
                basis = "analyst"
            assumptions.append((concept, float(v), yr, "ratio", basis, str(note),
                                bid_map.get((concept, "assumption", "Forecasts"))))
    for row, concept in [("7", "dso"), ("8", "inventory_pct_revenue"), ("9", "dpo")]:
        for k, col in enumerate("LMNOP"):
            yr = 2026 + k
            v = val("NWC", f"{col}{row}")
            if v is None or isinstance(v, str):
                continue
            assumptions.append((concept, float(v), yr, "ratio", "historical_median",
                                "generated default: median FY2023-FY2025; overwrite",
                                bid_map.get((concept, "assumption", "NWC"))))
    for concept, sheet, cell, basis, unit in ITEMS:
        v = val(sheet, cell)
        if v is None or isinstance(v, str):
            continue
        if basis == "formula" and float(v) == 0:
            continue
        # blank WACC build: a zero beta or zero weight would pollute a book-level query
        if concept in ("beta", "beta_raw", "beta_unlevered", "debt_equity", "cost_of_equity",
                       "cost_of_debt", "cost_of_debt_after_tax", "equity_weight",
                       "debt_weight", "wacc", "risk_free_rate", "erp") and float(v) == 0:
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
            if v is None or isinstance(v, str):
                continue
            vv = abs(float(v)) if concept == "capex" else float(v)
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

    has_wacc = any(x[0] == "wacc" for x in assumptions)
    PRE_WACC = ("sum_pv_fcff", "terminal_value", "pv_terminal_value", "enterprise_value",
                "equity_value", "share_value", "upside")
    for i, (metric, cell) in enumerate(DCF_OUT, 1):
        v = val("DCF", cell)
        if v is None or isinstance(v, str):
            continue
        if metric in PRE_WACC and not has_wacc:
            continue
        con.execute("INSERT INTO valuation(valuation_id,model_id,scenario_id,method,metric,value,"
                    "currency,weight,formula,binding_id) VALUES (?,?,?,?,?,?,?,?,?,?)",
                    (f"V-{i:04d}", MODEL, SCENARIO, "dcf", metric, float(v), "EUR", None,
                     frm("DCF", cell), bid_map.get((metric, "output", "DCF"))))

    def collect(sql):
        return [str(r[0]) for r in con.execute(sql).fetchall()]

    fh = sha256_text("\n".join(collect("SELECT fact_id||'|'||value FROM fact ORDER BY fact_id")))
    ah = sha256_text("\n".join(collect(
        "SELECT assumption_id||'|'||value FROM assumption ORDER BY assumption_id")))
    bh = sha256_text("\n".join(collect(
        "SELECT binding_id||'|'||sheet||'|'||cell FROM binding ORDER BY binding_id")))
    now = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    for pr in a.prior:
        vid, vno, cat, pf, pa, pb = pr.split("|")
        con.execute("INSERT INTO version(version_id,model_id,version_no,created_at,author,"
                    "parent_version_id,change_log,facts_hash,assumptions_hash,bindings_hash) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?)",
                    (vid, MODEL, int(vno), cat, "Generated by the book tool", None, None,
                     pf, pa, pb))
    con.execute("INSERT INTO version(version_id,model_id,version_no,created_at,author,"
                "parent_version_id,change_log,facts_hash,assumptions_hash,bindings_hash) "
                "VALUES (?,?,?,?,?,?,?,?,?,?)",
                (f"{MODEL}-v{a.version_no}", MODEL, a.version_no, now, "Generated by the book tool",
                 a.parent_version, a.change_log, fh, ah, bh))
    con.commit()
    for t in ["concept", "issuer", "filing", "fact", "model", "scenario", "binding",
              "assumption", "estimate", "valuation", "version"]:
        print(f"  {t:12s}", con.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0])
    print("hashes", fh[:12], ah[:12], bh[:12])
    con.close()


if __name__ == "__main__":
    main()
