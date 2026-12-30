#!/usr/bin/env python3
"""Load the UCB model (first ESEF name) into the book schema.

Facts come from the ESEF iXBRL extraction (extract_esef.py): 5 years of history
(FY2021-FY2025) because ESEF only tags the primary statements and one package
carries one year plus the prior comparative. D&A is displayed in the cash-flow
note but NOT tagged by the filer: those rows are stored method='manual' with a
locator, never as XBRL facts. Forecast drivers default to the 5-year median.

Usage:
  python scripts/load_ucb.py --schema schema/schema_v0.sql \
      --workbook ../goldset/UCB/recalc/UCB_model_v1.xlsx \
      --financials ../goldset/UCB/ucb_financials.json \
      --out ../goldset/UCB/ucb_book.db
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

ISSUER = "UCB"
MODEL = "UCB-2025"
SCENARIO = "UCB-2025-base"

YEARS = [f"FY{y}" for y in range(2021, 2026)]
FY_YEARS = [f"FY{y}E" for y in range(2026, 2031)]

# --- concepts not in the base dictionary -----------------------------------
NEW_CONCEPTS = [
    ("sales_marketing", "Marketing and selling expenses", "statement", "income", "currency",
     "positive_outflow", None, "Selling and marketing costs (IFRS by function).", [], []),
    ("general_admin", "General and administrative expenses", "statement", "income", "currency",
     "positive_outflow", None, None, [], []),
    ("other_op_income", "Other operating income/(expenses)", "statement", "income", "currency",
     None, None, None, [], []),
    ("operating_income_before_oneoffs", "Operating profit before impairment, restructuring and other",
     "statement", "income", "currency", None, None, None, [], []),
    ("impairment", "Impairment of non-financial assets", "statement", "income", "currency",
     "positive_outflow", None, None, [], []),
    ("restructuring", "Restructuring expenses", "statement", "income", "currency",
     "positive_outflow", None, None, [], []),
    ("other_op_income_expense", "Other income/(expenses)", "statement", "income", "currency",
     None, None, None, [], []),
    ("finance_income", "Financial income", "statement", "income", "currency", "positive_inflow",
     None, None, [], []),
    ("finance_costs", "Financial expenses", "statement", "income", "currency", "positive_outflow",
     None, None, [], []),
    ("profit_before_tax", "Profit before income taxes", "statement", "income", "currency", None,
     None, None, [], []),
    ("profit_continuing", "Profit from continuing operations", "statement", "income", "currency",
     None, None, None, [], []),
    ("profit_discontinued", "Profit/(loss) from discontinued operations", "statement", "income",
     "currency", None, None, None, [], []),
    ("eps_basic", "Basic earnings per share", "statement", "income", "per_share", None,
     None, None, [], []),
    ("dps", "Dividend per share", "statement", "income", "per_share", None, None, None, [], []),
    ("current_tax_assets", "Current tax assets", "statement", "balance", "currency", None,
     None, None, [], []),
    ("other_current_assets", "Other current assets", "statement", "balance", "currency", None,
     None, None, [], []),
    ("assets_held_for_sale", "Assets held for sale", "statement", "balance", "currency", None,
     None, None, [], []),
    ("current_assets", "Total current assets", "statement", "balance", "currency", None,
     None, None, [], []),
    ("intangibles", "Intangible assets other than goodwill", "statement", "balance", "currency",
     None, None, None, [], []),
    ("goodwill", "Goodwill", "statement", "balance", "currency", None, None, None, [], []),
    ("deferred_tax_assets", "Deferred tax assets", "statement", "balance", "currency", None,
     None, None, [], []),
    ("other_noncurrent_assets", "Other non-current assets", "statement", "balance", "currency",
     None, None, None, [], []),
    ("noncurrent_assets", "Total non-current assets", "statement", "balance", "currency", None,
     None, None, [], []),
    ("borrowings_noncurrent", "Borrowings (non-current)", "statement", "balance", "currency",
     "positive_outflow", None, None, [], []),
    ("bonds_noncurrent", "Bonds (non-current)", "statement", "balance", "currency",
     "positive_outflow", None, None, [], []),
    ("other_noncurrent_fin_liab", "Other non-current financial liabilities", "statement", "balance",
     "currency", "positive_outflow", None, None, [], []),
    ("deferred_tax_liabilities", "Deferred tax liabilities", "statement", "balance", "currency",
     "positive_outflow", None, None, [], []),
    ("employee_benefits", "Employee benefits", "statement", "balance", "currency",
     "positive_outflow", None, None, [], []),
    ("provisions_noncurrent", "Provisions (non-current)", "statement", "balance", "currency",
     "positive_outflow", None, None, [], []),
    ("trade_payables_noncurrent", "Trade and other non-current liabilities", "statement", "balance",
     "currency", "positive_outflow", None, None, [], []),
    ("tax_payables_noncurrent", "Income tax payables (non-current)", "statement", "balance",
     "currency", "positive_outflow", None, None, [], []),
    ("noncurrent_liabilities", "Total non-current liabilities", "statement", "balance", "currency",
     "positive_outflow", None, None, [], []),
    ("borrowings_current", "Borrowings (current)", "statement", "balance", "currency",
     "positive_outflow", None, None, [], []),
    ("bonds_current", "Bonds (current)", "statement", "balance", "currency",
     "positive_outflow", None, None, [], []),
    ("other_current_fin_liab", "Other current financial liabilities", "statement", "balance",
     "currency", "positive_outflow", None, None, [], []),
    ("provisions_current", "Provisions (current)", "statement", "balance", "currency",
     "positive_outflow", None, None, [], []),
    ("trade_payables", "Trade and other current liabilities", "statement", "balance", "currency",
     "positive_outflow", None, None, [], []),
    ("tax_payables_current", "Income tax payables (current)", "statement", "balance", "currency",
     "positive_outflow", None, None, [], []),
    ("current_liabilities", "Total current liabilities", "statement", "balance", "currency",
     "positive_outflow", None, None, [], []),
    ("equity_parent", "Equity attributable to owners of the parent", "statement", "balance",
     "currency", None, None, None, [], []),
    ("noncontrolling_interests", "Non-controlling interests", "statement", "balance", "currency",
     None, None, None, [], []),
    ("total_liabilities_and_equity", "Total equity and liabilities", "statement", "balance",
     "currency", None, None, None, [], []),
    ("cfo_before_tax", "Cash flow from operations (before tax paid)", "statement", "cash",
     "currency", None, None, None, [], []),
    ("tax_paid", "Income tax paid", "statement", "cash", "currency", "positive_outflow",
     None, None, [], []),
    ("capex_ppe", "Capital expenditure, property plant and equipment", "statement", "cash",
     "currency", "positive_outflow", None, None, [], []),
    ("capex_intangibles", "Capital expenditure, intangible assets", "statement", "cash",
     "currency", "positive_outflow", None, None, [], []),
    ("cfi", "Net cash flow from/(used in) investing activities", "statement", "cash", "currency",
     None, None, None, [], []),
    ("cff", "Net cash flow from/(used in) financing activities", "statement", "cash", "currency",
     None, None, None, [], []),
    ("dividends_paid", "Dividends paid to equity holders of the parent", "statement", "cash",
     "currency", "positive_outflow", None, None, [], []),
    ("interest_paid", "Interest paid", "statement", "cash", "currency", "positive_outflow",
     None, None, [], []),
    ("net_change_cash", "Change in cash before effect of exchange rates", "statement", "cash",
     "currency", None, None, None, [], []),
    ("fx_effect_cash", "Effect of exchange rates on cash", "statement", "cash", "currency",
     None, None, None, [], []),
    ("sales_marketing_pct_revenue", "Marketing and selling as % of revenue", "driver", None,
     "ratio", None, None, None, [], []),
    ("general_admin_pct_revenue", "General and administrative as % of revenue", "driver", None,
     "ratio", None, None, None, [], []),
    ("other_op_income_pct_revenue", "Other operating income as % of revenue", "driver", None,
     "ratio", None, None, None, [], []),
    ("shares_outstanding", "Shares outstanding", "valuation", None, "count", None, None,
     "Shares issued less own shares held.", [], []),
    ("revenue_share_usd", "Share of net sales denominated in USD", "driver", None, "ratio", None,
     None, "Proxy for currency exposure: net sales by geographical area.", [], []),
    ("revenue_share_reporting_currency", "Share of net sales in the reporting currency", "driver",
     None, "ratio", None, None, None, [], []),
    ("fx_sensitivity_10pct_equity_usd", "Disclosed 10 pct EUR move, impact on equity (USD)",
     "driver", None, "currency", None, None, "Read from the financial risk note.", [], []),
    ("fx_sensitivity_10pct_pl_usd", "Disclosed 10 pct EUR move, impact on income statement (USD)",
     "driver", None, "currency", None, None, None, [], []),
]

IS_FACTS = {"revenue": 2, "cost_of_revenue": 3, "sales_marketing": 5, "rnd": 6,
            "general_admin": 7, "other_op_income": 8, "impairment": 10, "restructuring": 11,
            "other_op_income_expense": 12, "finance_income": 14, "finance_costs": 15,
            "income_tax": 17, "profit_discontinued": 19, "eps_basic": 21,
            "diluted_eps": 22, "dps": 23}
IS_FORMULA = {"gross_profit": 4, "operating_income_before_oneoffs": 9, "operating_income": 13,
              "profit_before_tax": 16, "profit_continuing": 18, "net_income": 20}
BS_ROWS = {"cash": 2, "accounts_receivable": 3, "inventory": 4, "current_tax_assets": 5,
           "other_current_assets": 6, "assets_held_for_sale": 7, "ppe_net": 9,
           "intangibles": 10, "goodwill": 11, "deferred_tax_assets": 12,
           "other_noncurrent_assets": 13, "borrowings_noncurrent": 16, "bonds_noncurrent": 17,
           "other_noncurrent_fin_liab": 18, "deferred_tax_liabilities": 19,
           "employee_benefits": 20, "provisions_noncurrent": 21,
           "trade_payables_noncurrent": 22, "tax_payables_noncurrent": 23,
           "borrowings_current": 25, "bonds_current": 26, "other_current_fin_liab": 27,
           "provisions_current": 28, "trade_payables": 29, "tax_payables_current": 30,
           "equity_parent": 33, "noncontrolling_interests": 34}
BS_FORMULA = {"current_assets": 8, "noncurrent_assets": 14, "total_assets": 15,
              "noncurrent_liabilities": 24, "current_liabilities": 31,
              "total_liabilities": 32, "equity": 35, "total_liabilities_and_equity": 36}
CF_ROWS = {"dna": 2, "cfo_before_tax": 3, "tax_paid": 4, "capex_ppe": 5,
           "capex_intangibles": 6, "cfi": 7, "cff": 8, "dividends_paid": 9,
           "interest_paid": 10, "net_change_cash": 11, "fx_effect_cash": 12}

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
    2022: "https://www.ucb.com/sites/default/files/2023-05/2022_Full-Year_Integrated_Annual_Report_ESEF-Format_EN.zip",
    2023: "https://www.ucb.com/sites/default/files/2024-11/2023_full-year_integrated_annual_report_esef-format_en.zip",
    2024: "https://www.ucb.com/sites/default/files/2025-02/2138008j191vlsgy5a09-2024-12-31-0-en_3.zip",
    2025: "https://www.ucb.com/sites/default/files/2026-07/2138008j191vlsgy5a09-2025-12-31-1-en_9_0_0.xbri",
}
# the canonical concept name used in the extraction for each book concept
FIN_KEY = {"cost_of_revenue": "cost_of_sales", "rnd": "research_development",
           "operating_income": "operating_profit", "ppe_net": "ppe",
           "accounts_receivable": "receivables", "inventory": "inventories",
           "diluted_eps": "eps_diluted", "equity": "equity",
           "noncontrolling_interests": "nci",
           "operating_income_before_oneoffs": "op_profit_before_impairment"}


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

    for c in BASE_CONCEPTS + NEW_CONCEPTS:
        con.execute("INSERT INTO concept(concept_id,label,domain,statement,unit_type,"
                    "sign_convention,parent_id,definition,xbrl_tags,aliases) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?)",
                    (c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7], json.dumps(c[8]),
                     json.dumps(c[9])))

    con.execute("INSERT INTO issuer(issuer_id,legal_name,ticker,exchange,cik,lei,country,"
                "reporting_currency,sector) VALUES (?,?,?,?,?,?,?,?,?)",
                (ISSUER, "UCB SA", "UCB", "Euronext Brussels", None,
                 "2138008J191VLSGY5A09", "BE", "EUR", "Biopharma"))

    fin = json.load(open(a.financials))
    years = fin["years"]
    origin = fin.get("origin", {})
    for pkg_year in sorted(PACKAGE_URL):
        fid = f"UCB-ESEF-FY{pkg_year}"
        con.execute("INSERT INTO filing(filing_id,issuer_id,form,taxonomy,period_end,"
                    "fiscal_year,filed_date,accession,url,is_annual) VALUES (?,?,?,?,?,?,?,?,?,1)",
                    (fid, ISSUER, "ESEF-AR", "ifrs-full", f"{pkg_year}-12-31", pkg_year,
                     None, None, PACKAGE_URL[pkg_year]))

    fact_rows = []

    def add_fact(concept, year, value, section, method="xbrl", locator=None, tag=None):
        if value is None:
            return
        fy = f"FY{year}"
        pkg = origin.get(f"{fy}|{FIN_KEY.get(concept, concept)}")
        fid = f"UCB-ESEF-FY{pkg}" if pkg else None
        unit = "EUR/share" if concept in ("eps_basic", "diluted_eps", "dps") else "EUR"
        pstart = None if section == "balance_sheet" else f"{year}-01-01"
        ptype = "instant" if section == "balance_sheet" else "duration"
        fact_rows.append((f"UCB-{fy}-{concept}", fid, concept, pstart, f"{year}-12-31", ptype,
                          float(value), unit, None, tag, locator, method, "confirmed"))

    for y in range(2021, 2026):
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
                add_fact("dna", y, years[fy]["cash_flow"].get("dna"), "cash_flow",
                         method="manual",
                         locator="Consolidated cash flow statement note, row 'Depreciation and "
                                 "amortization' (displayed, not tagged in the ESEF package)"
                                 if y == 2021 else
                                 "Consolidated cash flow statement note, row 'Depreciation and "
                                 "amortization' (displayed, not tagged in the ESEF package)")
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
                 "goldset/UCB/recalc/UCB_model_v1.xlsx", file_sha256(a.workbook)))
    con.execute("INSERT INTO scenario(scenario_id,model_id,code,label,weight,thesis) "
                "VALUES (?,?,?,?,?,?)", (SCENARIO, MODEL, "base", "Single scenario", 1.0, None))

    bindings = []

    def add_b(concept, role, sheet, cell, label_cell, formula_cell=None, axis=None):
        lab = val(sheet, label_cell)
        bindings.append((concept, role, sheet, cell, None if lab is None else str(lab),
                         frm(sheet, formula_cell) if formula_cell else None, axis))

    for concept, row in IS_FACTS.items():
        add_b(concept, "history", "Income Statement", f"B{row}:F{row}", f"A{row}", None,
              "cols B-F = FY2021-FY2025")
    for concept, row in IS_FORMULA.items():
        add_b(concept, "history", "Income Statement", f"B{row}:F{row}", f"A{row}", f"B{row}",
              "cols B-F = FY2021-FY2025")
    for concept, row in BS_ROWS.items():
        add_b(concept, "history", "Balance Sheet", f"B{row}:F{row}", f"A{row}", None,
              "cols B-F = FY2021-FY2025")
    for concept, row in BS_FORMULA.items():
        add_b(concept, "history", "Balance Sheet", f"B{row}:F{row}", f"A{row}", f"B{row}",
              "cols B-F = FY2021-FY2025")
    for concept, row in CF_ROWS.items():
        add_b(concept, "history", "Cash Flow", f"B{row}:F{row}", f"A{row}", None,
              "cols B-F = FY2021-FY2025")
    for row, concept in FCONCEPT.items():
        add_b(concept, "history", "FCFF", f"B{row}:F{row}", f"A{row}", f"B{row}",
              "cols B-F = FY2021-FY2025")
        add_b(concept, "forecast", "FCFF", f"L{row}:P{row}", f"A{row}", f"L{row}",
              "cols L-P = FY2026E-FY2030E")
    for row, concept in NWC_FCONCEPT.items():
        add_b(concept, "history", "NWC", f"B{row}:F{row}", f"A{row}", f"B{row}",
              "cols B-F = FY2021-FY2025")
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
        erp_cell = "B3"   # eurozone issuer: the selector in WACC!B3 reads this row first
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
        ("cost_of_debt", "WACC", "B6", "market", "ratio"),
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
                     "generated", None, "2026-12-29"))
        bid_map[(concept, role, sheet)] = bid

    assumptions = []
    for row, concept in FORECAST_DRIVERS.items():
        for k, col in enumerate("BCDEF"):
            yr = 2026 + k
            v = val("Forecasts", f"{col}{row}")
            if v is None or isinstance(v, str):
                continue
            note = val("Forecasts", f"G{row}")
            if not note or str(note) == "median 5Y (generated default; overwrite)":
                note = "generated default: median FY2021-FY2025; overwrite"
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
                                "generated default: median FY2021-FY2025; overwrite",
                                bid_map.get((concept, "assumption", "NWC"))))
    for concept, sheet, cell, basis, unit in ITEMS:
        v = val(sheet, cell)
        if v is None or isinstance(v, str):
            continue
        if basis == "formula" and float(v) == 0:
            continue  # inputs still blank (WACC build): do not store a zero assumption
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
            continue  # DCF block not run yet: WACC inputs still blank
        con.execute("INSERT INTO valuation(valuation_id,model_id,scenario_id,method,metric,value,"
                    "currency,weight,formula,binding_id) VALUES (?,?,?,?,?,?,?,?,?,?)",
                    (f"V-{i:04d}", MODEL, SCENARIO, "dcf", metric, float(v), "EUR", None,
                     frm("DCF", cell), bid_map.get((metric, "output", "DCF"))))

    # FX exposure block: manual inputs read from the annual report (Exposure tab)
    ex_rows = [(2, "revenue_share_usd", "ratio"), (3, "revenue_share_reporting_currency", "ratio"),
               (4, "fx_sensitivity_10pct_equity_usd", "currency"),
               (5, "fx_sensitivity_10pct_pl_usd", "currency")]
    if "Exposure" in wbv.sheetnames:
        for row, concept, unit in ex_rows:
            v = val("Exposure", f"B{row}")
            if not isinstance(v, (int, float)):
                continue
            loc = val("Exposure", f"C{row}")
            con.execute("INSERT INTO fact(fact_id,filing_id,concept_id,period_start,period_end,"
                        "period_type,value,unit,decimals,xbrl_tag,locator,method,confidence) "
                        "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                        (f"UCB-FY2025-{concept}", "UCB-ESEF-FY2025", concept, "2025-01-01",
                         "2025-12-31", "duration", float(v), unit, None, None,
                         None if loc is None else str(loc), "manual", "confirmed"))
        sens = val("Exposure", "B7")
        if isinstance(sens, (int, float)):
            con.execute("INSERT INTO exposure(exposure_id,model_id,factor_class,factor_id,channel,"
                        "direction,sensitivity,unit,basis_concept,basis_evidence,confidence) "
                        "VALUES (?,?,?,?,?,?,?,?,?,?,?)",
                        ("UCB-2025-X1", MODEL, "fx", "eur_usd", "revenue", "negative",
                         float(sens) * 100, "pct_ebit_per_10pct", "revenue_share_usd",
                         "UCB-FY2025-revenue_share_usd", "low"))

    # peer beta detail (Beta tab, rows 10+, written by the analyst in v2)
    npeer = 0
    for row in range(10, 40):
        name = val("Beta", f"A{row}")
        if not name:
            break   # peer detail table only: stop at the first blank row
        def num(cell):
            v = val("Beta", cell)
            return float(v) if isinstance(v, (int, float)) else None
        con.execute("INSERT INTO peer(peer_id,model_id,name,ticker,beta_levered,tax_rate,"
                    "total_debt,market_cap,debt_equity,beta_unlevered,as_of_date,source) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?,?,?)",
                    (f"UCB-2025-P{npeer + 1}", MODEL, str(name),
                     val("Beta", f"B{row}"), num(f"C{row}"), num(f"G{row}"), None, None,
                     num(f"F{row}"), num(f"H{row}"), None, val("Beta", f"I{row}")))
        npeer += 1

    def collect(sql):
        return [str(r[0]) for r in con.execute(sql).fetchall()]

    fh = sha256_text("\n".join(collect("SELECT fact_id||'|'||value FROM fact ORDER BY fact_id")))
    ah = sha256_text("\n".join(collect(
        "SELECT assumption_id||'|'||value FROM assumption ORDER BY assumption_id")))
    bh = sha256_text("\n".join(collect(
        "SELECT binding_id||'|'||sheet||'|'||cell FROM binding ORDER BY binding_id")))
    now = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    if a.version_no == 1:
        con.execute("INSERT INTO version(version_id,model_id,version_no,created_at,author,"
                    "parent_version_id,change_log,facts_hash,assumptions_hash,bindings_hash) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?)",
                    ("UCB-2025-v1", MODEL, 1, now, "Generated by the book tool", None, None,
                     fh, ah, bh))
    else:
        for p in a.prior:
            vid, vno, cat, pf, pa, pb = p.split("|")
            con.execute("INSERT INTO version(version_id,model_id,version_no,created_at,author,"
                        "parent_version_id,change_log,facts_hash,assumptions_hash,bindings_hash) "
                        "VALUES (?,?,?,?,?,?,?,?,?,?)",
                        (vid, MODEL, int(vno), cat, "Generated by the book tool", None, None,
                         pf, pa, pb))
        con.execute("INSERT INTO version(version_id,model_id,version_no,created_at,author,"
                    "parent_version_id,change_log,facts_hash,assumptions_hash,bindings_hash) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?)",
                    (f"UCB-2025-v{a.version_no}", MODEL, a.version_no, now, "Gregoire Defawe",
                     a.parent_version, a.change_log, fh, ah, bh))
    con.commit()
    for t in ["concept", "issuer", "filing", "fact", "model", "scenario", "binding",
              "assumption", "estimate", "valuation", "version"]:
        print(f"  {t:12s}", con.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0])
    print("hashes", fh[:12], ah[:12], bh[:12])
    con.close()


if __name__ == "__main__":
    main()
