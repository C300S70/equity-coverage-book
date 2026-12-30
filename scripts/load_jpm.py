#!/usr/bin/env python3
"""Load the JPMorgan bank model into the book (equity-side valuation, no FCFF, no WACC)."""
import argparse
import json
import os
import sqlite3
import sys
from datetime import datetime, timezone

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from load_nvda import CONCEPTS as BASE_CONCEPTS, file_sha256, sha256_text

ISSUER, MODEL, SCENARIO = "JPM", "JPM-2025", "JPM-2025-base"
YEARS = ["FY2021", "FY2022", "FY2023", "FY2024", "FY2025"]
COLS = "BCDEF"
FC_YEARS = [f"FY{y}E" for y in range(2026, 2031)]

NEW_CONCEPTS = [
    ("shares_outstanding", "Shares outstanding", "statement", "balance", "count", None, None, None, [], []),
    ("book_value_per_share", "Book value per share", "valuation", "balance", "currency", None, None, None, [], []),
    ("terminal_roe", "Terminal ROE", "valuation", "income", "ratio", None, None, None, [], []),
    ("sum_pv_excess_return", "Sum of discounted excess returns", "valuation", "income", "currency", None, None, None, [], []),
    ("nil", "Net interest income", "statement", "income", "currency", None, None, None, [], []),
    ("noninterest_income", "Noninterest income", "statement", "income", "currency", "positive_inflow", None, None, [], []),
    ("noninterest_expense", "Noninterest expense", "statement", "income", "currency", "positive_outflow", None, None, [], []),
    ("provision", "Provision for credit losses", "statement", "income", "currency", "positive_outflow", None, None, [], []),
    ("revenue_net", "Total net revenue", "statement", "income", "currency", None, None, None, [], []),
    ("pre_tax", "Income before income taxes", "statement", "income", "currency", None, None, None, [], []),
    ("shares_diluted", "Diluted weighted average shares", "statement", "income", "count", None, None, None, [], []),
    ("eps_diluted", "Diluted earnings per share", "statement", "income", "currency", None, None, None, [], []),
    ("assets", "Total assets", "statement", "balance", "currency", None, None, None, [], []),
    ("deposits", "Deposits", "statement", "balance", "currency", "positive_outflow", None, None, [], []),
    ("total_liabilities", "Total liabilities", "statement", "balance", "currency", "positive_outflow", None, None, [], []),
    ("buybacks", "Share repurchases", "statement", "cash", "currency", "positive_outflow", None, None, [], []),
    ("dividends_paid", "Dividends paid on common stock", "statement", "cash", "currency", "positive_outflow", None, None, [], []),
    ("bvps", "Book value per share", "statement", "balance", "currency", None, None, None, [], []),
    ("roe", "Return on average equity", "driver", "income", "ratio", None, None, None, [], []),
    ("payout_ratio", "Dividends / net income", "driver", "income", "ratio", None, None, None, [], []),
    ("total_payout_ratio", "Total payout (dividends + buybacks) / net income", "driver", "income", "ratio", None, None, None, [], []),
    ("share_count_change", "Share count change (buybacks)", "driver", "income", "ratio", None, None, None, [], []),
    ("efficiency_ratio", "Efficiency ratio (expense / revenue)", "driver", "income", "ratio", None, None, None, [], []),
    ("provision_pct_revenue", "Provision % of revenue", "driver", "income", "ratio", None, None, None, [], []),
    ("deposits_pct_assets", "Deposits as % of total assets", "statement", "balance", "ratio", None, None, None, [], []),
    ("equity_pct_assets", "Equity as % of total assets", "statement", "balance", "ratio", None, None, None, [], []),
    ("cost_of_equity", "Cost of equity", "assumption", "income", "ratio", None, None, None, [], []),
    ("implied_roe", "Market-implied ROE at the current price", "valuation", "income", "ratio", None, None, None, [], []),
    ("implied_growth", "Market-implied terminal growth at the current price", "valuation", "income", "ratio", None, None, None, [], []),
    ("price_to_book", "Price / book", "valuation", "income", "ratio", None, None, None, [], []),
]
BASE_IDS = {c[0] for c in BASE_CONCEPTS}
CONCEPTS = BASE_CONCEPTS + [c for c in NEW_CONCEPTS if c[0] not in BASE_IDS]

IS_FACTS = {"nil": 2, "noninterest_income": 3, "noninterest_expense": 5, "provision": 6,
            "income_tax": 8, "shares_diluted": 11}
IS_FORMULA = {"revenue_net": 4, "pre_tax": 7, "net_income": 9, "eps_diluted": 10, "tax_rate": 12}
BS_ROWS = {"assets": 2, "deposits": 3, "total_liabilities": 4, "equity": 5,
           "shares_outstanding": 6}
BS_FORMULA = {"bvps": 7, "deposits_pct_assets": 9, "equity_pct_assets": 10}
CF_ROWS = {"buybacks": 2, "dividends_paid": 3}
DRIVERS = {2: "revenue_growth", 3: "revenue_growth", 4: "efficiency_ratio",
           5: "provision_pct_revenue", 6: "tax_rate", 7: "payout_ratio",
           8: "total_payout_ratio", 9: "share_count_change"}
URLS = {2021: "10-K FY2021", 2022: "10-K FY2022", 2023: "10-K FY2023",
        2024: "10-K FY2024",
        2025: "https://www.sec.gov/Archives/edgar/data/19617/000162828026008131/jpm-20251231.htm"}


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
                (ISSUER, "JPMorgan Chase & Co.", "JPM", "NYSE", "0000019617", None, "US",
                 "USD", "Banking"))
    fin = json.load(open(a.financials))
    years = fin["years"]
    origin = fin.get("origin", {})
    for pkg in (2021, 2022, 2023, 2024, 2025):
        con.execute("INSERT INTO filing(filing_id,issuer_id,form,taxonomy,period_end,"
                    "fiscal_year,filed_date,accession,url,is_annual) VALUES (?,?,?,?,?,?,?,?,?,1)",
                    (f"JPM-10K-FY{pkg}", ISSUER, "10-K", "us-gaap", f"{pkg}-12-31", pkg,
                     None, None, URLS[pkg]))

    def add_fact(concept, y, value, section, key):
        if value is None:
            return
        fy = f"FY{y}"
        pkg = origin.get(f"{fy}|{key}")
        fid = f"JPM-10K-FY{pkg}" if pkg else None
        unit = "USD/share" if concept == "eps_diluted" else (
            "count" if concept == "shares_diluted" else "USD")
        if concept == "eps_diluted":
            return
        pstart = None if section == "balance_sheet" else f"{y}-01-01"
        ptype = "instant" if section == "balance_sheet" else "duration"
        con.execute("INSERT INTO fact(fact_id,filing_id,concept_id,period_start,period_end,"
                    "period_type,value,unit,decimals,xbrl_tag,locator,method,confidence) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                    (f"JPM-{fy}-{concept}", fid, concept, pstart, f"{y}-12-31", ptype,
                     float(value), unit, None,
                     fin["tags_used"].get(key, {}).get(fy), None, "xbrl", "confirmed"))

    for y in (2021, 2022, 2023, 2024, 2025):
        fy = f"FY{y}"
        for grp, section in ((IS_FACTS, "income_statement"), (IS_FORMULA, "income_statement"),
                             (BS_ROWS, "balance_sheet"), (BS_FORMULA, "balance_sheet"),
                             (CF_ROWS, "cash_flow")):
            for concept in grp:
                key = {"total_liabilities": "liabilities",
                       "eps_diluted": "net_income"}.get(concept, concept)
                add_fact(concept, y, years[fy][section].get(key), section, key)

    con.execute("INSERT INTO model(model_id,issuer_id,author,family,as_of_date,"
                "market_snapshot_date,fiscal_year_end,currency,scale,base_year,horizon_years,"
                "file_ref,file_hash,status) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,'draft')",
                (MODEL, ISSUER, "Generated by the book tool", "hand_built", "2025-12-31",
                 "2026-12-29", "2025-12-31", "USD", "millions", 2025, 5,
                 "goldset/JPM/recalc/JPM_model_v1.xlsx", file_sha256(a.workbook)))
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
    for concept, row in (("roe", 2), ("efficiency_ratio", 4), ("provision_pct_revenue", 5),
                         ("tax_rate", 6), ("payout_ratio", 7)):
        add_b(concept, "history", "Ratios", f"B{row}:F{row}", f"A{row}", f"B{row}", AX)
        add_b(concept, "forecast", "Ratios", f"L{row}:P{row}", f"A{row}", f"L{row}",
              "cols L-P = FY2026E-FY2030E")
    for concept, row in (("total_payout_ratio", 10), ("share_count_change", 11)):
        add_b(concept, "history", "Ratios", f"B{row}:F{row}", f"A{row}", f"B{row}", AX)
    for concept, row in (("bvps", 8),):
        add_b(concept, "history", "Ratios", f"B{row}:F{row}", f"A{row}", f"B{row}", AX)
        add_b(concept, "forecast", "Ratios", f"L{row}:P{row}", f"A{row}", f"L{row}",
              "cols L-P = FY2026E-FY2030E")
    add_b("revenue_growth", "forecast", "Income Statement", "L2:P3", "A2", "L2",
          "cols L-P = FY2026E-FY2030E")
    for row, concept in DRIVERS.items():
        add_b(concept, "assumption", "Forecasts", f"B{row}:F{row}", f"A{row}", f"B{row}",
              "cols B-F = FY2026E-FY2030E")
    ITEMS = [("risk_free_rate", "Cost of Equity", "B2", "market", "ratio"),
             ("erp", "ERP", "B2", "damodaran", "ratio"),
             ("beta", "Beta", "B2", "damodaran_industry", "ratio"),
             ("beta_unlevered", "Beta", "B3", "damodaran_industry", "ratio"),
             ("cost_of_equity", "Cost of Equity", "B5", "formula", "ratio"),
             ("terminal_growth", "Valuation", "B4", "analyst", "ratio"),
             ("price", "Valuation", "B18", "market_close", "currency")]
    OUTS = [("book_value_per_share", "B2"), ("terminal_roe", "B5"),
            ("sum_pv_excess_return", "B14"), ("terminal_value", "B15"),
            ("pv_terminal_value", "B16"), ("share_value", "B17"),
            ("price_to_book", "B22"), ("implied_roe", "B23"), ("implied_growth", "B24"),
            ("upside", "B19")]
    for concept, sheet, cell, basis, unit in ITEMS:
        add_b(concept, "assumption", sheet, cell, "A" + cell[1:], cell, None)
    for metric, cell in OUTS:
        add_b(metric, "output", "Valuation", cell, "A" + cell[1:], cell, None)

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
            basis = "analyst" if note and "median" not in str(note).lower() else "historical_median"
            assumptions.append((concept, float(v), 2026 + k, "ratio", basis,
                                str(note or ""), bid_map.get((concept, "assumption", "Forecasts"))))
    for concept, sheet, cell, basis, unit in ITEMS:
        v = val(sheet, cell)
        if v is None or isinstance(v, str) or float(v) == 0:
            continue
        note = val(sheet, "C" + cell[1:])
        assumptions.append((concept, float(v), None, unit, basis,
                            None if note is None else str(note),
                            bid_map.get((concept, "assumption", sheet))))
    assumptions.append(("shares_outstanding", 2696.0, None, "count", "report_text",
                        "CommonStockSharesOutstanding at 31 Dec 2025 (millions)",
                        bid_map.get(("shares_outstanding", "history", "Balance Sheet"))))
    for i, (concept, v, yr, unit, basis, note, b) in enumerate(assumptions, 1):
        con.execute("INSERT INTO assumption(assumption_id,model_id,scenario_id,concept_id,value,"
                    "unit,basis,from_year,to_year,source_note,binding_id) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?,?)",
                    (f"A-{i:04d}", MODEL, SCENARIO, concept, v, unit, basis, yr, yr, note, b))

    est = []
    for col, yr in zip("LMNOP", range(2026, 2031)):
        for concept, row in (("revenue_net", 4), ("nil", 2), ("noninterest_income", 3),
                             ("noninterest_expense", 5), ("provision", 6), ("pre_tax", 7),
                             ("net_income", 9), ("eps_diluted", 10), ("roe", 2),
                             ("equity", 5), ("bvps", 7)):
            sheet = "Income Statement" if row != 2 or concept not in ("roe",) else "Ratios"
            if concept in ("roe",):
                sheet, r = "Ratios", 2
            elif concept in ("equity",):
                sheet, r = "Balance Sheet", 5
            elif concept == "bvps":
                sheet, r = "Balance Sheet", 7
            else:
                sheet, r = "Income Statement", row
            v = val(sheet, f"{col}{r}")
            if v is not None and not isinstance(v, str):
                est.append((concept, yr, float(v), frm(sheet, f"{col}{r}"),
                            bid_map.get((concept, "forecast", sheet)) or
                            bid_map.get((concept, "history", sheet))))
    for i, (concept, yr, v, f, b) in enumerate(est, 1):
        con.execute("INSERT INTO estimate(estimate_id,model_id,scenario_id,concept_id,year,value,"
                    "unit,formula,binding_id) VALUES (?,?,?,?,?,?,?,?,?)",
                    (f"E-{i:04d}", MODEL, SCENARIO, concept, yr, v, None, f, b))

    for i, (metric, cell) in enumerate(OUTS, 1):
        v = val("Valuation", cell)
        if v is None or isinstance(v, str):
            continue
        con.execute("INSERT INTO valuation(valuation_id,model_id,scenario_id,method,metric,value,"
                    "currency,weight,formula,binding_id) VALUES (?,?,?,?,?,?,?,?,?,?)",
                    (f"V-{i:04d}", MODEL, SCENARIO, "excess_return", metric, float(v), "USD",
                     None, frm("Valuation", cell), bid_map.get((metric, "output", "Valuation"))))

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
