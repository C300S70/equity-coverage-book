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

ISSUER, MODEL, SCENARIO = "MT", "MT-2025", "MT-2025-base"
YEARS = ["FY2021", "FY2022", "FY2023", "FY2024", "FY2025"]
COLS = "BCDEF"
FC_YEARS = [f"FY{y}E" for y in range(2026, 2031)]

REUSED_FROM_UCB = {"other_op_income", "profit_before_tax", "eps_basic", "dps",
                   "assets_held_for_sale", "current_assets", "deferred_tax_assets",
                   "other_noncurrent_assets", "noncurrent_assets", "deferred_tax_liabilities",
                   "employee_benefits", "provisions_noncurrent", "noncurrent_liabilities",
                   "provisions_current", "trade_payables", "tax_payables_current",
                   "current_liabilities", "noncontrolling_interests", "total_liabilities_and_equity",
                   "tax_paid", "interest_paid", "cfi", "cff", "dividends_paid",
                   "net_change_cash", "fx_effect_cash", "other_op_income_pct_revenue",
                   "shares_outstanding"}

NEW_CONCEPTS = [
    ("ppe", "Property, plant and equipment (incl. right-of-use)", "statement", "balance",
     "currency", None, None, None, [], []),
    ("income_associates", "Income from associates, joint ventures and other investments",
     "statement", "income", "currency", None, None, None, [], []),
    ("impairment_associates", "Impairment of investments in associates", "statement", "income",
     "currency", None, None, None, [], []),
    ("finance_income_cost", "Financing costs - net", "statement", "income", "currency", None,
     None, None, [], []),
    ("owners_share", "Net income attributable to owners of the parent", "statement", "income",
     "currency", None, None, None, [], []),
    ("nci_share", "Net income attributable to non-controlling interests", "statement", "income",
     "currency", None, None, None, [], []),
    ("shares_basic", "Basic weighted average shares", "statement", "income", "count", None,
     None, None, [], []),
    ("restricted_cash", "Restricted cash", "statement", "balance", "currency", None, None,
     None, [], []),
    ("prepayments", "Prepaid expenses and other current assets", "statement", "balance",
     "currency", None, None, None, [], []),
    ("intangibles_goodwill", "Goodwill and intangible assets", "statement", "balance",
     "currency", None, None, None, [], []),
    ("investments_associates", "Investments in associates and joint ventures", "statement",
     "balance", "currency", None, None, None, [], []),
    ("equity_instruments_fv", "Other investments", "statement", "balance", "currency", None,
     None, None, [], []),
    ("debt_current", "Short-term debt and current portion of long-term debt", "statement",
     "balance", "currency", "positive_outflow", None, None, [], []),
    ("accrued_and_other_current", "Accrued expenses and other liabilities", "statement",
     "balance", "currency", "positive_outflow", None, None, [], []),
    ("liabilities_held_for_sale", "Liabilities held for sale", "statement", "balance",
     "currency", "positive_outflow", None, None, [], []),
    ("debt_noncurrent", "Long-term debt", "statement", "balance", "currency",
     "positive_outflow", None, None, [], []),
    ("other_noncurrent_liabilities", "Other long-term obligations", "statement", "balance",
     "currency", "positive_outflow", None, None, [], []),
    ("issued_capital", "Common shares", "statement", "balance", "currency", None, None, None,
     [], []),
    ("treasury_shares", "Treasury shares", "statement", "balance", "currency", None, None,
     None, [], []),
    ("additional_paid_in", "Additional paid-in capital", "statement", "balance", "currency",
     None, None, None, [], []),
    ("retained_earnings", "Retained earnings", "statement", "balance", "currency", None, None,
     None, [], []),
    ("other_reserves", "Reserves", "statement", "balance", "currency", None, None, None, [], []),
    ("equity_parent", "Equity attributable to equity holders of the parent", "statement",
     "balance", "currency", None, None, None, [], []),
    ("interest_received", "Interest received", "statement", "cash", "currency",
     "positive_inflow", None, None, [], []),
    ("disposals", "Proceeds from disposals of PPE and intangibles", "statement", "cash",
     "currency", "positive_inflow", None, None, [], []),
    ("lease_payments", "Payment of lease liabilities", "statement", "cash", "currency",
     "positive_outflow", None, None, [], []),
    ("share_buyback", "Share buybacks", "statement", "cash", "currency", "positive_outflow",
     None, None, [], []),
    ("nopat_pct_revenue", "NOPAT % of revenue", "driver", "income", "ratio", None, None, None,
     [], []),
]

CONCEPTS = BASE_CONCEPTS + [c for c in UCB_CONCEPTS if c[0] in REUSED_FROM_UCB] + NEW_CONCEPTS

IS_FACTS = {"revenue": 2, "cost_of_revenue": 3, "sga": 5, "other_op_income": 6,
            "income_associates": 8, "impairment_associates": 9, "finance_income_cost": 10,
            "income_tax": 12, "owners_share": 14, "nci_share": 15, "eps_basic": 16,
            "diluted_eps": 17, "dps": 18, "shares_basic": 19, "diluted_shares": 20}
IS_FORMULA = {"gross_profit": 4, "operating_income": 7, "profit_before_tax": 11,
              "net_income": 13}
BS_ROWS = {"cash": 2, "restricted_cash": 3, "accounts_receivable": 4, "inventory": 5,
           "prepayments": 6, "assets_held_for_sale": 7, "intangibles_goodwill": 10,
           "ppe": 11, "investments_associates": 12, "equity_instruments_fv": 13,
           "deferred_tax_assets": 14, "other_noncurrent_assets": 15,
           "noncurrent_assets": 16, "debt_current": 20, "trade_payables": 21,
           "provisions_current": 22, "accrued_and_other_current": 23,
           "tax_payables_current": 24, "liabilities_held_for_sale": 25,
           "debt_noncurrent": 28, "deferred_tax_liabilities": 29, "employee_benefits": 30,
           "provisions_noncurrent": 31, "other_noncurrent_liabilities": 32,
           "issued_capital": 36, "treasury_shares": 37, "additional_paid_in": 38,
           "retained_earnings": 39, "other_reserves": 40, "equity_parent": 41,
           "noncontrolling_interests": 42}
BS_FORMULA = {"current_assets": 8, "total_assets": 18, "current_liabilities": 26,
              "noncurrent_liabilities": 33, "total_liabilities": 34, "equity": 43,
              "total_liabilities_and_equity": 44}
CF_ROWS = {"dna": 2, "cfo": 3, "tax_paid": 4, "interest_paid": 5, "interest_received": 6,
           "capex": 7, "disposals": 8, "cfi": 9, "cff": 10, "dividends_paid": 11,
           "lease_payments": 12, "share_buyback": 13, "net_change_cash": 14,
           "fx_effect_cash": 15}
FCONCEPT = {2: "revenue", 3: "revenue_growth", 4: "cost_of_revenue", 6: "gross_profit",
            7: "gross_margin", 8: "sga", 9: "sga_pct_revenue", 10: "other_op_income",
            11: "other_op_income_pct_revenue", 12: "ebit", 13: "ebit_margin", 14: "dna",
            15: "dna_pct_revenue", 16: "ebitda", 17: "ebitda_margin", 18: "income_tax",
            19: "tax_rate", 20: "nopat", 21: "nopat_pct_revenue", 22: "capex",
            23: "capex_pct_revenue", 24: "change_nwc", 25: "fcff", 26: "fcff_margin"}
NWC_FCONCEPT = {2: "accounts_receivable", 3: "inventory", 4: "trade_payables", 5: "nwc",
                6: "change_nwc", 7: "dso", 8: "inventory_pct_revenue", 9: "dpo"}
DRIVERS = {2: "revenue_growth", 3: "gross_margin", 4: "sga_pct_revenue",
           5: "other_op_income_pct_revenue", 6: "dna_pct_revenue", 7: "tax_rate",
           8: "capex_pct_revenue"}
URLS = {2021: "https://cdn.financialreports.eu/financialreports/media/filings/2267/2023/10-K-ESEF/2267_10-k-esef_2023-03-08_8b48241f-853c-45ca-afd5-53486be71a7d.zip",
        2022: "https://cdn.financialreports.eu/financialreports/media/filings/2267/2023/10-K-ESEF/2267_10-k-esef_2023-03-08_8b48241f-853c-45ca-afd5-53486be71a7d.zip",
        2023: "https://cdn.financialreports.eu/financialreports/media/filings/2267/2024/10-K-ESEF/2267_10-k-esef_2024-02-28_c9e326d1-69ea-416f-bc28-f43eeeae978a.zip",
        2024: "https://cdn.financialreports.eu/financialreports/media/filings/2267/2025/10-K-ESEF/2267_10-k-esef_2025-03-10_97768f68-cca0-40c9-8955-52a41de14a6d.zip",
        2025: "https://cdn.financialreports.eu/financialreports/media/filings/2267/2026/10-K-ESEF/2267_10-k-esef_2026-03-06_1271a8b9-9ed5-4d23-b0ff-519e4cfa4a84.zip"}
# canonical concept -> extraction key
KEY = {"cost_of_revenue": "cost_of_sales", "diluted_eps": "eps_diluted",
       "diluted_shares": "shares_diluted", "accounts_receivable": "receivables",
       "inventory": "inventories", "total_liabilities": "liabilities",
       "total_liabilities_and_equity": "equity_and_liabilities"}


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
                (ISSUER, "ArcelorMittal S.A.", "MT", "NYSE / Euronext Amsterdam", None,
                 "2EULGUTUI56JI9SAL165", "LU", "USD", "Steel"))
    fin = json.load(open(a.financials))
    years = fin["years"]
    origin = fin.get("origin", {})
    for pkg in (2022, 2023, 2024, 2025):
        con.execute("INSERT INTO filing(filing_id,issuer_id,form,taxonomy,period_end,"
                    "fiscal_year,filed_date,accession,url,is_annual) VALUES (?,?,?,?,?,?,?,?,?,1)",
                    (f"MT-ESEF-FY{pkg}", ISSUER, "ESEF-AR", "ifrs-full", f"{pkg}-12-31", pkg,
                     None, None, URLS[pkg]))

    def add_fact(concept, y, value, section, key, tag=None, method="xbrl"):
        if value is None:
            return
        fy = f"FY{y}"
        pkg = origin.get(f"{fy}|{key}")
        fid = f"MT-ESEF-FY{pkg}" if pkg else None
        unit = "USD/share" if concept in ("eps_basic", "diluted_eps", "dps") else (
            "count" if concept in ("shares_basic", "diluted_shares") else "USD")
        pstart = None if section == "balance_sheet" else f"{y}-01-01"
        ptype = "instant" if section == "balance_sheet" else "duration"
        con.execute("INSERT INTO fact(fact_id,filing_id,concept_id,period_start,period_end,"
                    "period_type,value,unit,decimals,xbrl_tag,locator,method,confidence) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                    (f"MT-{fy}-{concept}", fid, concept, pstart, f"{y}-12-31", ptype,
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
                add_fact(concept, y, years[fy][section].get(key), section, key)

    con.execute("INSERT INTO model(model_id,issuer_id,author,family,as_of_date,"
                "market_snapshot_date,fiscal_year_end,currency,scale,base_year,horizon_years,"
                "file_ref,file_hash,status) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,'draft')",
                (MODEL, ISSUER, "Generated by the book tool", "hand_built", "2025-12-31",
                 "2026-12-29", "2025-12-31", "USD", "millions", 2025, 5,
                 "goldset/MT/recalc/MT_model_v1.xlsx", file_sha256(a.workbook)))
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
                    (f"V-{i:04d}", MODEL, SCENARIO, "dcf", metric, float(v), "USD", None,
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
