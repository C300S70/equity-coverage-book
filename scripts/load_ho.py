#!/usr/bin/env python3
"""Load the ArcelorMittal model (third ESEF name, first USD ESEF name) into the book schema."""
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


ISSUER, MODEL, SCENARIO = "HO", "HO-2025", "HO-2025-base"
YEARS = ["FY2021", "FY2022", "FY2023", "FY2024", "FY2025"]
COLS = "BCDEF"
FC_YEARS = [f"FY{y}E" for y in range(2026, 2031)]
REUSED_FROM_UCB = {"profit_discontinued", "eps_basic", "other_op_income",
                   "current_assets", "noncurrent_assets", "current_liabilities",
                   "noncurrent_liabilities", "employee_benefits", "tax_paid",
                   "interest_paid", "interest_received", "cfi", "cff", "net_change_cash",
                   "fx_effect_cash", "shares_outstanding"}
NEW_CONCEPTS = [
    ("general_admin", "General and administrative expenses", "statement", "income", "currency", "positive_outflow", None, None, [], []),
    ("interest_received", "Interest received", "statement", "cash", "currency", "positive_inflow", None, None, [], []),
    ("total_liabilities_and_equity", "Total equity and liabilities", "statement", "balance", "currency", None, None, None, [], []),
    ("distribution_costs", "Distribution costs", "statement", "income", "currency", "positive_outflow", None, None, [], []),
    ("rnd", "Research and development expenses", "statement", "income", "currency", "positive_outflow", None, None, [], []),
    ("restructuring", "Restructuring costs", "statement", "income", "currency", "positive_outflow", None, None, [], []),
    ("op_current", "Current operating profit", "statement", "income", "currency", None, None, None, [], []),
    ("operating_profit", "Operating profit", "statement", "income", "currency", None, None, None, [], []),
    ("share_associates", "Share of profit of associates and joint ventures", "statement", "income", "currency", None, None, None, [], []),
    ("op_after_associates", "Operating profit after associates", "statement", "income", "currency", None, None, None, [], []),
    ("net_finance_cost", "Net finance cost", "statement", "income", "currency", "positive_outflow", None, None, [], []),
    ("other_finance", "Other financial results", "statement", "income", "currency", None, None, None, [], []),
    ("pension_finance", "Financial result on pensions", "statement", "income", "currency", None, None, None, [], []),
    ("profit_before_tax", "Profit before taxes", "statement", "income", "currency", None, None, None, [], []),
    ("income_tax", "Income tax expense", "statement", "income", "currency", "positive_outflow", None, None, [], []),
    ("profit_continuing", "Profit from continuing operations", "statement", "income", "currency", None, None, None, [], []),
    ("owners_share", "Attributable to owners of the parent", "statement", "income", "currency", None, None, None, [], []),
    ("nci_share", "Attributable to non-controlling interests", "statement", "income", "currency", None, None, None, [], []),
    ("eps_diluted", "Diluted earnings per share", "statement", "income", "currency", None, None, None, [], []),
    ("dps", "Dividend per share", "statement", "income", "currency", None, None, None, [], []),
    ("cash", "Cash and cash equivalents", "statement", "balance", "currency", None, None, None, [], []),
    ("current_derivative_assets", "Current derivative financial assets", "statement", "balance", "currency", None, None, None, [], []),
    ("contract_assets", "Contract assets", "statement", "balance", "currency", None, None, None, [], []),
    ("inventories_contracts", "Inventories and work in progress", "statement", "balance", "currency", None, None, None, [], []),
    ("advances_to_suppliers", "Advances to suppliers", "statement", "balance", "currency", None, None, None, [], []),
    ("accounts_receivable", "Trade and other receivables", "statement", "balance", "currency", None, None, None, [], []),
    ("tax_assets_current", "Current tax assets", "statement", "balance", "currency", None, None, None, [], []),
    ("other_current_fin_assets", "Other current financial assets", "statement", "balance", "currency", None, None, None, [], []),
    ("ppe", "Property, plant and equipment (incl. right-of-use)", "statement", "balance", "currency", None, None, None, [], []),
    ("intangibles", "Intangible assets other than goodwill", "statement", "balance", "currency", None, None, None, [], []),
    ("goodwill", "Goodwill", "statement", "balance", "currency", None, None, None, [], []),
    ("investments_associates", "Investments in associates and joint ventures", "statement", "balance", "currency", None, None, None, [], []),
    ("other_investments", "Other investments", "statement", "balance", "currency", None, None, None, [], []),
    ("other_noncurrent_fin_assets", "Other non-current financial assets", "statement", "balance", "currency", None, None, None, [], []),
    ("deferred_tax_assets", "Deferred tax assets", "statement", "balance", "currency", None, None, None, [], []),
    ("short_term_borrowings", "Short-term borrowings", "statement", "balance", "currency", "positive_outflow", None, None, [], []),
    ("current_derivative_liabilities", "Current derivative financial liabilities", "statement", "balance", "currency", "positive_outflow", None, None, [], []),
    ("contract_liabilities", "Contract liabilities", "statement", "balance", "currency", "positive_outflow", None, None, [], []),
    ("trade_payables", "Trade and other payables", "statement", "balance", "currency", "positive_outflow", None, None, [], []),
    ("short_term_provisions", "Short-term provisions", "statement", "balance", "currency", "positive_outflow", None, None, [], []),
    ("tax_liabilities_current", "Current tax liabilities", "statement", "balance", "currency", "positive_outflow", None, None, [], []),
    ("long_term_borrowings", "Long-term borrowings", "statement", "balance", "currency", "positive_outflow", None, None, [], []),
    ("deferred_tax_liabilities", "Deferred tax liabilities", "statement", "balance", "currency", "positive_outflow", None, None, [], []),
    ("treasury_shares", "Treasury shares", "statement", "balance", "currency", None, None, None, [], []),
    ("other_reserves", "Other reserves", "statement", "balance", "currency", None, None, None, [], []),
    ("equity_parent", "Equity attributable to owners of the parent", "statement", "balance", "currency", None, None, None, [], []),
    ("nci", "Non-controlling interests", "statement", "balance", "currency", None, None, None, [], []),
    ("dna", "Depreciation and amortisation", "statement", "cash", "currency", None, None, None, [], []),
    ("impairment", "Impairment of assets (cash flow add-back)", "statement", "cash", "currency", None, None, None, [], []),
    ("cfo", "Cash flow from operating activities", "statement", "cash", "currency", None, None, None, [], []),
    ("capex", "Capital expenditure", "statement", "cash", "currency", "positive_outflow", None, None, [], []),
    ("disposals", "Proceeds from disposals", "statement", "cash", "currency", "positive_inflow", None, None, [], []),
    ("dividends_paid", "Dividends paid to owners of the parent", "statement", "cash", "currency", "positive_outflow", None, None, [], []),
    ("buybacks", "Share buybacks", "statement", "cash", "currency", "positive_outflow", None, None, [], []),
    ("change_wc", "Change in working capital and provisions (as tagged)", "statement", "cash", "currency", None, None, None, [], []),
    ("opex_pct_revenue", "Distribution, G&A and R&D % of revenue", "driver", "income", "ratio", None, None, None, [], []),
    ("other_op_income_pct_revenue", "Restructuring and other operating % of revenue", "driver", "income", "ratio", None, None, None, [], []),
    ("opex_total", "Distribution, G&A and R&D expenses", "statement", "income", "currency", "positive_outflow", None, None, [], []),
    ("impairment_pl", "Impairment of assets (profit and loss)", "statement", "income", "currency", "positive_outflow", None, None, [], []),
]
BASE_IDS_HO = {c[0] for c in BASE_CONCEPTS}
CONCEPTS = (BASE_CONCEPTS + [c for c in UCB_CONCEPTS if c[0] in REUSED_FROM_UCB]
            + [c for c in NEW_CONCEPTS if c[0] not in BASE_IDS_HO])
IS_FACTS = {"revenue": 2, "cost_of_revenue": 3, "distribution_costs": 5,
            "general_admin": 6, "rnd": 7, "restructuring": 8, "other_op_income": 10,
            "share_associates": 12, "net_finance_cost": 14, "other_finance": 15,
            "pension_finance": 16, "income_tax": 18, "profit_discontinued": 20,
            "owners_share": 22, "nci_share": 23, "eps_basic": 24, "eps_diluted": 25,
            "dps": 26, "impairment_pl": 27}
IS_FORMULA = {"gross_profit": 4, "op_current": 9, "operating_income": 11,
              "op_after_associates": 13, "profit_before_tax": 17, "profit_continuing": 19,
              "net_income": 21}
BS_ROWS = {"cash": 2, "current_derivative_assets": 3, "contract_assets": 4,
           "inventories_contracts": 5, "advances_to_suppliers": 6,
           "accounts_receivable": 7, "tax_assets_current": 8,
           "other_current_fin_assets": 9, "ppe": 12, "intangibles": 13, "goodwill": 14,
           "investments_associates": 15, "other_investments": 16,
           "other_noncurrent_fin_assets": 17, "deferred_tax_assets": 18,
           "noncurrent_assets": 19, "short_term_borrowings": 23,
           "current_derivative_liabilities": 24, "contract_liabilities": 25,
           "trade_payables": 26, "short_term_provisions": 27,
           "tax_liabilities_current": 28, "current_liabilities": 29,
           "long_term_borrowings": 31, "employee_benefits": 32,
           "deferred_tax_liabilities": 33, "noncurrent_liabilities": 34,
           "treasury_shares": 37, "other_reserves": 38, "equity_parent": 39, "nci": 40}
BS_FORMULA = {"current_assets": 10, "total_assets": 21, "total_liabilities": 35,
              "equity": 41, "total_liabilities_and_equity": 42}
CF_ROWS = {"dna": 2, "impairment": 3, "cfo": 4, "tax_paid": 5, "interest_paid": 6,
           "interest_received": 7, "capex": 8, "disposals": 9, "cfi": 10, "cff": 11,
           "dividends_paid": 12, "buybacks": 13, "change_wc": 14, "net_change_cash": 15,
           "fx_effect_cash": 16}
FCONCEPT = {2: "revenue", 3: "revenue_growth", 4: "cost_of_revenue", 6: "gross_profit",
            7: "gross_margin", 8: "opex_total", 10: "other_op_income", 12: "ebit",
            13: "ebit_margin", 14: "dna", 15: "dna_pct_revenue", 16: "ebitda",
            17: "ebitda_margin", 18: "income_tax", 19: "tax_rate", 20: "nopat",
            22: "capex", 23: "capex_pct_revenue", 24: "change_nwc", 25: "fcff",
            26: "fcff_margin"}
NWC_FCONCEPT = {2: "accounts_receivable", 3: "inventory", 4: "trade_payables", 5: "nwc",
                6: "change_nwc", 7: "dso", 8: "inventory_pct_revenue", 9: "dpo"}
DRIVERS = {2: "revenue_growth", 3: "gross_margin", 4: "opex_pct_revenue",
           5: "other_op_income_pct_revenue", 6: "dna_pct_revenue", 7: "tax_rate",
           8: "capex_pct_revenue"}
URLS = {2022: "https://cdn.financialreports.eu/financialreports/media/filings/1699/2023/REG_DOC/1699_reg_doc_2023-04-03_a44b4d96-a547-43a8-aaa4-34c31325e394.zip",
        2023: "https://cdn.financialreports.eu/financialreports/media/filings/1699/2024/10-K-ESEF/1699_10-k-esef_2024-04-05_c94bb695-ad60-428d-8e66-a7243b4d67bc.zip",
        2024: "https://cdn.financialreports.eu/financialreports/media/filings/1699/2025/10-K-ESEF/1699_10-k-esef_2025-04-08_148eb65d-747c-4e0d-9b1e-c2ba2968854e.zip",
        2025: "https://cdn.financialreports.eu/financialreports/media/filings/1699/2026/10-K-ESEF/1699_10-k-esef_2026-04-02_81eb81db-a10c-442b-9064-3669d0f0df75.zip"}
KEY = {"cost_of_revenue": "cost_of_sales", "owners_share": "attributable_parent",
       "nci_share": "attributable_nci", "share_associates": "share_associates",
       "nci": "nci", "accounts_receivable": "receivables",
       "inventory": "inventories_contracts", "dps": "dps",
       "total_liabilities_and_equity": "equity_and_liabilities",
       "other_op_income": "other_op", "tax_assets_current": "current_tax_assets",
       "tax_liabilities_current": "current_tax_liabilities",
       "operating_income": "operating_profit"}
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
                (ISSUER, "Thales S.A.", "HO", "Euronext Paris", None,
                 "969500LXUIF2OP1S0KJ64", "FR", "EUR", "Defence electronics"))
    fin = json.load(open(a.financials))
    years = fin["years"]
    origin = fin.get("origin", {})
    for pkg in (2022, 2023, 2024, 2025):
        con.execute("INSERT INTO filing(filing_id,issuer_id,form,taxonomy,period_end,"
                    "fiscal_year,filed_date,accession,url,is_annual) VALUES (?,?,?,?,?,?,?,?,?,1)",
                    (f"HO-ESEF-FY{pkg}", ISSUER, "ESEF-AR", "ifrs-full", f"{pkg}-12-31", pkg,
                     None, None, URLS[pkg]))

    def add_fact(concept, y, value, section, key, tag=None, method="xbrl"):
        if value is None:
            return
        fy = f"FY{y}"
        pkg = origin.get(f"{fy}|{key}")
        fid = f"HO-ESEF-FY{pkg}" if pkg else None
        unit = "EUR/share" if concept in ("eps_basic", "eps_diluted", "dps") else (
            "count" if concept in ("shares_basic",) else "EUR")
        pstart = None if section == "balance_sheet" else f"{y}-01-01"
        ptype = "instant" if section == "balance_sheet" else "duration"
        con.execute("INSERT INTO fact(fact_id,filing_id,concept_id,period_start,period_end,"
                    "period_type,value,unit,decimals,xbrl_tag,locator,method,confidence) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                    (f"HO-{fy}-{concept}", fid, concept, pstart, f"{y}-12-31", ptype,
                     float(value), unit, None,
                     fin["tags_used"].get(key, {}).get(fy) or tag, None, method, "confirmed"))

    for y in (2021, 2022, 2023, 2024, 2025):
        fy = f"FY{y}"
        for grp, section, rows in ((IS_FACTS, "income_statement", None),
                                   (IS_FORMULA, "income_statement", None),
                                   (BS_ROWS, "balance_sheet", None),
                                   (BS_FORMULA, "balance_sheet", None),
                                   (CF_ROWS, "cash_flow", None)):
            for concept in grp:
                key = KEY.get(concept, concept)
                v = years[fy][section].get(key)
                if v is None and concept == "dps":
                    v = years[fy][section].get("dps_proposed")
                add_fact(concept, y, v, section, key)

    con.execute("INSERT INTO model(model_id,issuer_id,author,family,as_of_date,"
                "market_snapshot_date,fiscal_year_end,currency,scale,base_year,horizon_years,"
                "file_ref,file_hash,status) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,'draft')",
                (MODEL, ISSUER, "Generated by the book tool", "hand_built", "2025-12-31",
                 "2026-12-29", "2025-12-31", "EUR", "millions", 2025, 5,
                 "goldset/HO/recalc/HO_model_v1.xlsx", file_sha256(a.workbook)))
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
             ("erp", "ERP", "B3", "damodaran", "ratio"),
             ("beta", "Beta", "B6", "damodaran_industry", "ratio"),
             ("beta_raw", "Beta", "B2", "damodaran_industry", "ratio"),
             ("beta_unlevered", "Beta", "B3", "damodaran_industry", "ratio"),
             ("debt_equity", "Beta", "B4", "market_value", "ratio"),
             ("cost_of_equity", "WACC", "B5", "formula", "ratio"),
             ("cost_of_debt", "WACC", "B6",
              "report_average" if "average rate" in str(val("WACC", "C6") or "").lower()
              else "market", "ratio"),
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
                                str(note or "median 5Y"), bid_map.get((concept, "assumption", "Forecasts"))))
    for row, concept in ((7, "dso"), (8, "inventory_pct_revenue"), (9, "dpo")):
        for k, col in enumerate("LMNOP"):
            v = val("NWC", f"{col}{row}")
            if v is not None and not isinstance(v, str):
                assumptions.append((concept, float(v), 2026 + k, "ratio", "historical_median",
                                    "median 5Y (generated default)", bid_map.get((concept, "assumption", "NWC"))))
    for concept, sheet, cell, basis, unit in ITEMS:
        v = val(sheet, cell)
        if v is None or isinstance(v, str):
            continue
        if basis == "formula" and float(v) == 0:
            continue
        if concept in ("beta", "beta_raw", "beta_unlevered", "debt_equity", "cost_of_equity",
                       "cost_of_debt", "cost_of_debt_after_tax", "equity_weight",
                       "debt_weight", "wacc", "risk_free_rate", "erp") and float(v) == 0:
            continue
        note = val(sheet, "C" + cell[1:])
        assumptions.append((concept, float(v), None, unit, basis,
                            None if note is None else str(note), bid_map.get((concept, "assumption", sheet))))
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
                    (f"V-{i:04d}", MODEL, SCENARIO, "dcf", metric, float(v), "EUR", None,
                     frm("DCF", cell), bid_map.get((metric, "output", "DCF"))))

    def collect(sql):
        return [str(r[0]) for r in con.execute(sql).fetchall()]

    fh = sha256_text("\n".join(collect("SELECT fact_id||'|'||value FROM fact ORDER BY fact_id")))
    ah = sha256_text("\n".join(collect("SELECT assumption_id||'|'||value FROM assumption ORDER BY assumption_id")))
    bh = sha256_text("\n".join(collect("SELECT binding_id||'|'||sheet||'|'||cell FROM binding ORDER BY binding_id")))
    now = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    for pr in a.prior:
        vid, vno, cat, pf, pa, pb = pr.split("|")
        con.execute("INSERT INTO version(version_id,model_id,version_no,created_at,author,"
                    "parent_version_id,change_log,facts_hash,assumptions_hash,bindings_hash) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?)",
                    (vid, MODEL, int(vno), cat, "Generated by the book tool", None, None, pf, pa, pb))
    con.execute("INSERT INTO version(version_id,model_id,version_no,created_at,author,"
                "parent_version_id,change_log,facts_hash,assumptions_hash,bindings_hash) "
                "VALUES (?,?,?,?,?,?,?,?,?,?)",
                (f"{MODEL}-v{a.version_no}", MODEL, a.version_no, now, "Generated by the book tool",
                 a.parent_version, a.change_log, fh, ah, bh))
    con.commit()
    for t in ["concept", "issuer", "filing", "fact", "model", "scenario", "binding",
              "assumption", "estimate", "valuation", "version"]:
        print(f"  {t:12s}", con.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0])
    con.close()


if __name__ == "__main__":
    main()
