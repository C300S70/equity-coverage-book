#!/usr/bin/env python3
"""Load the Costco model (generated from SEC XBRL) into the book schema.

First fully generated name: facts from the 10-K XBRL extraction, statements and
FCFF/NWC history written as formulas by build_cost_model.py, forecast drivers
pinned to the 10-year median (generated default, to be overwritten by the analyst).
No valuation yet: WACC, g, net debt and price are blank inputs.

Usage:
  python scripts/load_cost.py --schema schema/schema_v0.sql \
      --workbook ../goldset/COST/recalc/COST_model_v1.xlsx \
      --financials ../goldset/COST/cost_financials.json \
      --submissions ../goldset/COST/cost_submissions.json \
      --out ../goldset/COST/cost_book.db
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

ISSUER = "COST"
MODEL = "COST-2026"
SCENARIO = "COST-2026-base"

COST_CONCEPTS = [
    ("short_term_investments", "Short-term investments", "statement", "balance", "currency",
     None, None, "Short-term investments at period end.", [], ["Short-term investments"]),
]

IS_ROWS = {"revenue": 2, "cost_of_revenue": 3, "sga": 5, "operating_income": 6, "income_tax": 7,
           "net_income": 8, "diluted_eps": 9, "diluted_shares": 10}
BS_ROWS = {"cash": 2, "short_term_investments": 3, "accounts_receivable": 4, "inventory": 5,
           "ppe_net": 6, "total_assets": 7, "accounts_payable": 8, "long_term_debt": 9,
           "total_liabilities": 10, "equity": 11}
CF_ROWS = {"dna": 2, "sbc": 3, "cfo": 4, "capex": 5}
FCONCEPT = {2: "revenue", 3: "revenue_growth", 4: "cost_of_revenue", 6: "gross_profit",
            7: "gross_margin", 8: "sga", 10: "ebit", 11: "ebit_margin", 12: "dna", 14: "ebitda",
            15: "ebitda_margin", 16: "income_tax", 17: "tax_rate", 18: "nopat", 20: "capex",
            22: "change_nwc", 23: "fcff", 24: "fcff_margin"}
NWC_FCONCEPT = {2: "accounts_receivable", 3: "inventory", 4: "accounts_payable", 5: "nwc",
                6: "change_nwc", 7: "dso", 8: "inventory_pct_revenue", 9: "dpo"}
FORECAST_DRIVERS = {2: "revenue_growth", 3: "gross_margin", 4: "sga_pct_revenue",
                    5: "dna_pct_revenue", 6: "tax_rate", 7: "capex_pct_revenue"}
YEARS = [f"FY{y}" for y in range(2017, 2027)]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--schema", required=True)
    ap.add_argument("--workbook", required=True)
    ap.add_argument("--financials", required=True)
    ap.add_argument("--submissions", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--version-no", type=int, default=1)
    ap.add_argument("--parent-version", default=None)
    ap.add_argument("--change-log", default=None)
    ap.add_argument("--prior", action="append", default=[])
    args = ap.parse_args()
    if os.path.exists(args.out):
        os.remove(args.out)
    con = sqlite3.connect(args.out)
    con.execute("PRAGMA foreign_keys = ON")
    con.executescript(open(args.schema, encoding="utf-8").read())

    wbf = openpyxl.load_workbook(args.workbook, data_only=False)
    wbv = openpyxl.load_workbook(args.workbook, data_only=True)

    def val(sheet, cell):
        v = wbv[sheet][cell].value
        return v

    def frm(sheet, cell):
        v = wbf[sheet][cell].value
        return v if isinstance(v, str) and v.startswith("=") else None

    for c in BASE_CONCEPTS + COST_CONCEPTS:
        con.execute("INSERT INTO concept(concept_id,label,domain,statement,unit_type,"
                    "sign_convention,parent_id,definition,xbrl_tags,aliases) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?)",
                    (c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7], json.dumps(c[8]),
                     json.dumps(c[9])))

    con.execute("INSERT INTO issuer(issuer_id,legal_name,ticker,exchange,cik,lei,country,"
                "reporting_currency,sector) VALUES (?,?,?,?,?,?,?,?,?)",
                (ISSUER, "Costco Wholesale Corporation", "COST", "Nasdaq", "0000909832", None,
                 "US", "USD", "Consumer staples retail"))

    fin = json.load(open(args.financials))
    years = fin["years"]
    S = json.load(open(args.submissions))
    r = S["filings"]["recent"]
    filings = {}
    for form, fdate, rdate, acc, doc in zip(r["form"], r["filingDate"], r["reportDate"],
                                             r["accessionNumber"], r["primaryDocument"]):
        if form == "10-K":
            filings[rdate] = (fdate, acc, doc)

    filing_ids = {}
    for fy in YEARS:
        end = years[fy]["fy_end"]
        fdate, acc, doc = filings[end]
        fid = f"COST-10K-{fy}"
        filing_ids[fy] = fid
        url = f"https://www.sec.gov/Archives/edgar/data/909832/{acc.replace('-', '')}/{doc}"
        con.execute("INSERT INTO filing(filing_id,issuer_id,form,taxonomy,period_end,fiscal_year,"
                    "filed_date,accession,url,is_annual) VALUES (?,?,?,?,?,?,?,?,?,1)",
                    (fid, ISSUER, "10-K", "us-gaap", end, int(fy[2:]), fdate, acc, url))

    nfact = 0
    for fy in YEARS:
        y = years[fy]
        for sheet_rows, section in [(IS_ROWS, "income_statement"),
                                    (BS_ROWS, "balance_sheet"), (CF_ROWS, "cash_flow")]:
            for concept in sheet_rows:
                v = y[section].get(concept)
                if v is None:
                    continue
                unit = "USD/share" if concept == "diluted_eps" else "shares" if concept == "diluted_shares" else "USD"
                tag = fin.get("tags_used", {}).get(concept, {}).get(fy, "")
                if tag and ":" not in tag:
                    tag = "us-gaap:" + tag
                if section == "balance_sheet":
                    pstart, ptype = None, "instant"
                else:
                    pstart, ptype = y["fy_start"], "duration"
                con.execute("INSERT INTO fact(fact_id,filing_id,concept_id,period_start,period_end,"
                            "period_type,value,unit,decimals,xbrl_tag,locator,method,confidence) "
                            "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                            (f"{ISSUER}-{fy}-{concept}", filing_ids[fy], concept, pstart,
                             y["fy_end"], ptype, float(v), unit, None,
                             tag if tag else None, None, "xbrl",
                             "confirmed"))
                nfact += 1

    con.execute("INSERT INTO model(model_id,issuer_id,author,family,as_of_date,fiscal_year_end,"
                "currency,scale,base_year,horizon_years,file_ref,file_hash,status) "
                "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,'draft')",
                (MODEL, ISSUER, "Generated by the book tool", "hand_built", "2026-08-30",
                 "2026-08-30", "USD", "millions", 2026, 5,
                 "goldset/COST/recalc/COST_model_v1.xlsx", file_sha256(args.workbook)))
    con.execute("INSERT INTO scenario(scenario_id,model_id,code,label,weight,thesis) "
                "VALUES (?,?,?,?,?,?)", (SCENARIO, MODEL, "base", "Single scenario", 1.0, None))

    bindings = []

    def add_b(concept, role, sheet, cell, label_cell, formula_cell=None, axis=None):
        lab = val(sheet, label_cell)
        bindings.append((concept, role, sheet, cell, None if lab is None else str(lab),
                         frm(sheet, formula_cell) if formula_cell else None, axis))

    for concept, row in IS_ROWS.items():
        add_b(concept, "history", "Income Statement", f"B{row}:K{row}", f"A{row}", None,
              "cols B-K = FY2017-FY2026")
    for concept, row in BS_ROWS.items():
        add_b(concept, "history", "Balance Sheet", f"B{row}:K{row}", f"A{row}", None,
              "cols B-K = FY2017-FY2026")
    for concept, row in CF_ROWS.items():
        add_b(concept, "history", "Cash Flow", f"B{row}:K{row}", f"A{row}", None,
              "cols B-K = FY2017-FY2026")
    fcff_hist = [("revenue", 2), ("revenue_growth", 3), ("cost_of_revenue", 4), ("gross_profit", 6),
                 ("gross_margin", 7), ("sga", 8), ("ebit", 10), ("ebit_margin", 11), ("dna", 12),
                 ("ebitda", 14), ("ebitda_margin", 15), ("income_tax", 16), ("tax_rate", 17),
                 ("nopat", 18), ("capex", 20), ("change_nwc", 22), ("fcff", 23),
                 ("fcff_margin", 24)]
    for concept, row in fcff_hist:
        add_b(concept, "history", "FCFF", f"B{row}:K{row}", f"A{row}", f"B{row}",
              "cols B-K = FY2017-FY2026")
        add_b(concept, "forecast", "FCFF", f"Q{row}:U{row}", f"A{row}", f"Q{row}",
              "cols Q-U = FY2027E-FY2031E")
    for row, concept in NWC_FCONCEPT.items():
        add_b(concept, "history", "NWC", f"B{row}:K{row}", f"A{row}", f"B{row}",
              "cols B-K = FY2017-FY2026")
        add_b(concept, "forecast", "NWC", f"Q{row}:U{row}", f"A{row}", f"Q{row}",
              "cols Q-U = FY2027E-FY2031E")
    for row, concept in FORECAST_DRIVERS.items():
        add_b(concept, "assumption", "Forecasts", f"B{row}:F{row}", f"A{row}", f"B{row}",
              "cols B-F = FY2027E-FY2031E")
    # NWC forecast drivers pinned to the median: rows 7-9 of NWC (Q..U)
    for concept, row in [("dso", 7), ("inventory_pct_revenue", 8), ("dpo", 9)]:
        add_b(concept, "assumption", "NWC", f"Q{row}:U{row}", f"A{row}", f"Q{row}",
              "cols Q-U = FY2027E-FY2031E")

    COST_ITEMS = [
        ("risk_free_rate", "WACC", "B2", "C2", "market", "ratio"),
        ("erp", "ERP", "B2", "C2", "damodaran", "ratio"),
        ("beta", "Beta", "B6", "C3", "damodaran_industry" if "damodaran" in str(val("Beta", "C3") or "").lower() else "peer_bottom_up", "ratio"),
        ("beta_raw", "Beta", "B2", "C3", "damodaran_industry" if "damodaran" in str(val("Beta", "C3") or "").lower() else "peer_bottom_up", "ratio"),
        ("beta_unlevered", "Beta", "B3", "C3", "damodaran_industry" if "damodaran" in str(val("Beta", "C3") or "").lower() else "peer_bottom_up", "ratio"),
        ("debt_equity", "Beta", "B4", "C4", "market_value", "ratio"),
        ("cost_of_equity", "WACC", "B5", "C5", "formula", "ratio"),
        ("cost_of_debt", "WACC", "B6", "C6", "market", "ratio"),
        ("cost_of_debt_after_tax", "WACC", "B8", "C8", "formula", "ratio"),
        ("equity_weight", "WACC", "B9", "C9", "formula", "ratio"),
        ("debt_weight", "WACC", "B10", "C10", "formula", "ratio"),
        ("wacc", "WACC", "B11", "C11", "formula", "ratio"),
        ("terminal_growth", "DCF", "B4", "C4", "analyst", "ratio"),
        ("price", "DCF", "B15", "C15", "market_close", "currency"),
    ]
    DCF_OUT = [("sum_pv_fcff", "B6"), ("terminal_value", "B7"), ("pv_terminal_value", "B8"),
               ("enterprise_value", "B9"), ("net_debt", "B10"), ("equity_value", "B12"),
               ("share_value", "B14"), ("upside", "B16")]
    for concept, sheet, cell, ncell, basis, unit in COST_ITEMS:
        add_b(concept, "assumption", sheet, cell, "A" + cell[1:], cell, None)
    for metric, cell in DCF_OUT:
        add_b(metric, "output", "DCF", cell, "A" + cell[1:], cell, None)

    bid_map = {}
    for i, (concept, role, sheet, cell, label, formula, axis) in enumerate(bindings, 1):
        bid = f"B-{i:03d}"
        con.execute("INSERT INTO binding(binding_id,model_id,concept_id,role,variant,sheet,cell,"
                    "label_observed,formula,period_axis,method,validated_by,validated_at) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                    (bid, MODEL, concept, role, None, sheet, cell, label, formula, axis, "generated",
                     None, "2026-12-29"))
        bid_map[(concept, role, sheet)] = bid

    assumptions = []
    for row, concept in FORECAST_DRIVERS.items():
        for k, col in enumerate("BCDEF"):
            yr = 2027 + k
            v = val("Forecasts", f"{col}{row}")
            if v is None or isinstance(v, str):
                continue
            assumptions.append((concept, float(v), yr, "ratio", "historical_median",
                                "generated default: median FY2017-FY2026; overwrite",
                                bid_map.get((concept, "assumption", "Forecasts"))))
    for row, concept in [("7", "dso"), ("8", "inventory_pct_revenue"), ("9", "dpo")]:
        for k, col in enumerate("QRSTU"):
            yr = 2027 + k
            v = val("NWC", f"{col}{row}")
            if v is None or isinstance(v, str):
                continue
            assumptions.append((concept, float(v), yr, "ratio", "historical_median",
                                "generated default: median FY2017-FY2026; overwrite",
                                bid_map.get((concept, "assumption", "NWC"))))
    for concept, sheet, cell, ncell, basis, unit in COST_ITEMS:
        v = val(sheet, cell)
        if v is None or isinstance(v, str):
            continue
        note = val(sheet, ncell)
        assumptions.append((concept, float(v), None, unit, basis,
                            None if note is None else str(note),
                            bid_map.get((concept, "assumption", sheet))))
    for i, (concept, v, yr, unit, basis, note, b) in enumerate(assumptions, 1):
        con.execute("INSERT INTO assumption(assumption_id,model_id,scenario_id,concept_id,value,"
                    "unit,basis,from_year,to_year,source_note,binding_id) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?,?)",
                    (f"A-{i:04d}", MODEL, SCENARIO, concept, v, unit, basis, yr, yr, note, b))

    est = []
    for col, yr in zip("QRSTU", range(2027, 2032)):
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

    for i, row in enumerate(range(9, 14), 1):
        name = val("Beta", f"A{row}")
        if not name:
            continue
        con.execute("INSERT INTO peer(peer_id,model_id,name,ticker,beta_levered,tax_rate,"
                    "total_debt,market_cap,debt_equity,beta_unlevered,as_of_date,source) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?,?,?)",
                    (f"COST-2026-P{i}", MODEL, str(name), str(val("Beta", f"B{row}")),
                     float(val("Beta", f"C{row}")), float(val("Beta", f"E{row}")), None, None,
                     float(val("Beta", f"D{row}")), float(val("Beta", f"F{row}")), None,
                     str(val("Beta", f"G{row}"))))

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
    ah = sha256_text("\n".join(collect(
        "SELECT assumption_id||'|'||value FROM assumption ORDER BY assumption_id")))
    bh = sha256_text("\n".join(collect(
        "SELECT binding_id||'|'||sheet||'|'||cell FROM binding ORDER BY binding_id")))
    now = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    if args.version_no == 1:
        con.execute("INSERT INTO version(version_id,model_id,version_no,created_at,author,"
                    "parent_version_id,change_log,facts_hash,assumptions_hash,bindings_hash) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?)",
                    ("COST-2026-v1", MODEL, 1, now, "Generated by the book tool", None, None,
                     fh, ah, bh))
    else:
        for p in args.prior:
            vid, vno, cat, pf, pa, pb = p.split("|")
            con.execute("INSERT INTO version(version_id,model_id,version_no,created_at,author,"
                        "parent_version_id,change_log,facts_hash,assumptions_hash,bindings_hash) "
                        "VALUES (?,?,?,?,?,?,?,?,?,?)",
                        (vid, MODEL, int(vno), cat, "Generated by the book tool", None, None,
                         pf, pa, pb))
        con.execute("INSERT INTO version(version_id,model_id,version_no,created_at,author,"
                    "parent_version_id,change_log,facts_hash,assumptions_hash,bindings_hash) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?)",
                    (f"COST-2026-v{args.version_no}", MODEL, args.version_no, now, "Gregoire Defawe",
                     args.parent_version, args.change_log, fh, ah, bh))
    con.commit()
    for t in ["concept", "issuer", "filing", "fact", "model", "scenario", "binding",
              "assumption", "estimate", "version"]:
        print(f"  {t:12s}", con.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0])
    print("hashes", fh[:12], ah[:12], bh[:12])
    con.close()


if __name__ == "__main__":
    main()
