#!/usr/bin/env python3
"""Load the NVIDIA gold-set model into the book schema (schema v0.1).

This is the first instantiation of the schema: facts from the 10-K XBRL
extraction, bindings to the workbook cells, assumptions from the Forecasts
tab, estimates from the forecast block, valuation outputs, decision, version.

Usage:
  python scripts/load_nvda.py --schema schema/schema_v0.sql \
      --workbook ../goldset/NVDA/NVIDIA_model.xlsx \
      --financials ../goldset/NVDA/nvda_financials.json \
      --submissions ../goldset/NVDA/nvda_submissions.json \
      --out ../goldset/NVDA/nvda_book.db
"""
import argparse
import hashlib
import json
import os
import sqlite3
from datetime import datetime, timezone

import openpyxl

ISSUER = "NVDA"
MODEL = "NVDA-2026"
SCENARIO = "NVDA-2026-base"
DECISION = "NVDA-2026-D1"

YEARS = [f"FY{y}" for y in range(2017, 2027)]
FORECAST_YEARS = [2027, 2028, 2029, 2030, 2031]

# --------------------------------------------------------------------------
# Concept dictionary (subset used by the NVIDIA model)
# --------------------------------------------------------------------------
# (id, label, domain, statement, unit_type, sign, parent, definition, xbrl, aliases)
CONCEPTS = [
    ("revenue", "Revenue", "statement", "income", "currency", "positive_inflow", None,
     "Total revenue from contracts with customers.",
     ["us-gaap:Revenues", "us-gaap:RevenueFromContractWithCustomerExcludingAssessedTax"],
     ["Revenue", "Total revenue"]),
    ("cost_of_revenue", "Cost of revenue", "statement", "income", "currency", "positive_outflow", None,
     "Cost of goods and services sold.",
     ["us-gaap:CostOfRevenue", "us-gaap:CostOfGoodsAndServicesSold"],
     ["Cost of revenue", "COGS"]),
    ("gross_profit", "Gross profit", "model", "income", "currency", "positive_inflow", "revenue",
     "Revenue less cost of revenue.", [], ["Gross profit"]),
    ("rnd", "Research and development", "statement", "income", "currency", "positive_outflow", None,
     "Research and development expense.",
     ["us-gaap:ResearchAndDevelopmentExpense"], ["Research and development", "R&D"]),
    ("sga", "Selling general and administrative", "statement", "income", "currency", "positive_outflow", None,
     "Selling, general and administrative expense.",
     ["us-gaap:SellingGeneralAndAdministrativeExpense"], ["SG&A"]),
    ("operating_income", "Operating income", "statement", "income", "currency", "positive_inflow", None,
     "Operating income (loss).",
     ["us-gaap:OperatingIncomeLoss"], ["Operating income", "EBIT"]),
    ("income_tax", "Income tax", "statement", "income", "currency", "positive_outflow", None,
     "Income tax expense (benefit).",
     ["us-gaap:IncomeTaxExpenseBenefit"], ["Income tax", "Taxes"]),
    ("net_income", "Net income", "statement", "income", "currency", "positive_inflow", None,
     "Net income (loss).",
     ["us-gaap:NetIncomeLoss"], ["Net income"]),
    ("diluted_eps", "Diluted EPS", "statement", "income", "per_share", "positive_inflow", None,
     "Diluted earnings per share.",
     ["us-gaap:EarningsPerShareDiluted"], ["Diluted EPS"]),
    ("diluted_shares", "Diluted shares outstanding", "statement", "income", "count", None, None,
     "Weighted average diluted shares outstanding.",
     ["us-gaap:WeightedAverageNumberOfDilutedSharesOutstanding"], ["Diluted shares outstanding"]),
    ("cash", "Cash and cash equivalents", "statement", "balance", "currency", None, None,
     "Cash and cash equivalents at period end.",
     ["us-gaap:CashAndCashEquivalentsAtCarryingValue"], ["Cash and cash equivalents"]),
    ("marketable_securities", "Marketable securities", "statement", "balance", "currency", None, None,
     "Current marketable securities at period end.",
     ["us-gaap:MarketableSecuritiesCurrent", "nvda:MarketableSecuritiesAndEquitySecuritiesFVNI"],
     ["Marketable securities"]),
    ("accounts_receivable", "Accounts receivable", "statement", "balance", "currency", None, None,
     "Accounts receivable, net of allowances.",
     ["us-gaap:AccountsReceivableNetCurrent"], ["Accounts receivable", "Receivables"]),
    ("inventory", "Inventory", "statement", "balance", "currency", None, None,
     "Inventory at period end.",
     ["us-gaap:InventoryNet"], ["Inventory"]),
    ("ppe_net", "Property and equipment, net", "statement", "balance", "currency", None, None,
     "Property, plant and equipment, net.",
     ["us-gaap:PropertyPlantAndEquipmentNet"], ["Property & equipment, net"]),
    ("total_assets", "Total assets", "statement", "balance", "currency", None, None,
     "Total assets.", ["us-gaap:Assets"], ["Total assets"]),
    ("accounts_payable", "Accounts payable", "statement", "balance", "currency", "positive_outflow", None,
     "Accounts payable at period end.",
     ["us-gaap:AccountsPayableCurrent"], ["Accounts payable"]),
    ("long_term_debt", "Long-term debt", "statement", "balance", "currency", "positive_outflow", None,
     "Long-term debt at period end.",
     ["us-gaap:LongTermDebtNoncurrent", "us-gaap:LongTermDebt"], ["Long-term debt"]),
    ("total_liabilities", "Total liabilities", "statement", "balance", "currency", "positive_outflow", None,
     "Total liabilities.", ["us-gaap:Liabilities"], ["Total liabilities"]),
    ("equity", "Total shareholders equity", "statement", "balance", "currency", "positive_inflow", None,
     "Total shareholders equity.",
     ["us-gaap:StockholdersEquity"], ["Total shareholders equity"]),
    ("dna", "Depreciation and amortization", "statement", "cash", "currency", None, None,
     "Depreciation and amortization.",
     ["us-gaap:DepreciationAndAmortization", "us-gaap:DepreciationDepletionAndAmortization"],
     ["D&A", "Depreciation and amortization"]),
    ("sbc", "Stock-based compensation", "statement", "cash", "currency", None, None,
     "Share-based compensation expense.",
     ["us-gaap:ShareBasedCompensation"], ["Stock-based compensation"]),
    ("cfo", "Cash from operations", "statement", "cash", "currency", "positive_inflow", None,
     "Net cash provided by operating activities.",
     ["us-gaap:NetCashProvidedByUsedInOperatingActivities"], ["Cash from operations"]),
    ("capex", "Capital expenditures", "statement", "cash", "currency", "positive_outflow", None,
     "Payments to acquire productive assets.",
     ["us-gaap:PaymentsToAcquireProductiveAssets"], ["Capital expenditures", "Capex"]),
    ("revenue_growth", "Revenue growth", "model", None, "ratio", None, "revenue",
     "Year-over-year revenue growth.", [], ["% growth"]),
    ("gross_margin", "Gross margin", "model", None, "ratio", None, "gross_profit",
     "Gross profit divided by revenue.", [], ["Gross margin"]),
    ("ebit", "EBIT", "model", None, "currency", None, "operating_income",
     "Gross profit less SG&A and R&D.", [], ["EBIT"]),
    ("ebit_margin", "EBIT margin", "model", None, "ratio", None, "ebit",
     "EBIT divided by revenue.", [], ["EBIT margin"]),
    ("ebitda", "EBITDA", "model", None, "currency", None, "ebit",
     "EBIT plus D&A.", [], ["EBITDA"]),
    ("ebitda_margin", "EBITDA margin", "model", None, "ratio", None, "ebitda",
     "EBITDA divided by revenue.", [], ["EBITDA margin"]),
    ("tax_rate", "Tax rate", "model", None, "ratio", None, "income_tax",
     "Income tax divided by EBIT.", [], ["Tax rate"]),
    ("nopat", "NOPAT", "model", None, "currency", None, "ebit",
     "EBIT less taxes.", [], ["NOPAT"]),
    ("nwc", "Net working capital", "model", None, "currency", None, None,
     "Current assets less current liabilities (model definition).",
     [], ["Net working capital", "NWC"]),
    ("change_nwc", "Change in NWC", "model", None, "currency", "signed_delta", "nwc",
     "Year-over-year change in net working capital (positive = NWC increased, a cash outflow).",
     [], ["Change in NWC"]),
    ("fcff", "Free cash flow to the firm", "model", None, "currency", "positive_inflow", "nopat",
     "NOPAT plus D&A less capex less change in NWC.", [], ["FCFF"]),
    ("fcff_margin", "FCFF margin", "model", None, "ratio", None, "fcff",
     "FCFF divided by revenue.", [], ["FCFF margin"]),
    ("dso", "Days sales outstanding", "model", None, "days", None, "accounts_receivable",
     "365 times accounts receivable divided by revenue.", [], ["DSO (days)"]),
    ("inventory_pct_revenue", "Inventory as % of revenue", "model", None, "ratio", None, "inventory",
     "Inventory divided by revenue.", [], ["Inventory % revenue"]),
    ("dpo", "Days payable outstanding", "model", None, "days", None, "accounts_payable",
     "365 times accounts payable divided by cost of revenue.", [], ["DPO (days)"]),
    ("growth_data_center", "Revenue growth, Data Center", "driver", None, "ratio", None, "revenue_growth",
     "Revenue growth assumption, Data Center segment.", [], ["Revenue growth - Data Center"]),
    ("growth_gaming", "Revenue growth, Gaming", "driver", None, "ratio", None, "revenue_growth",
     "Revenue growth assumption, Gaming segment.", [], ["Revenue growth - Gaming"]),
    ("growth_pro_viz", "Revenue growth, Professional Visualization", "driver", None, "ratio", None,
     "revenue_growth", "Revenue growth assumption, Professional Visualization segment.",
     [], ["Revenue growth - Pro Viz"]),
    ("growth_automotive", "Revenue growth, Automotive", "driver", None, "ratio", None, "revenue_growth",
     "Revenue growth assumption, Automotive segment.", [], ["Revenue growth - Automotive"]),
    ("growth_oem_other", "Revenue growth, OEM and Other", "driver", None, "ratio", None, "revenue_growth",
     "Revenue growth assumption, OEM and Other segment.", [], ["Revenue growth - OEM & Other"]),
    ("sga_pct_revenue", "SG&A as % of revenue", "driver", None, "ratio", None, "revenue",
     "SG&A cost driver.", [], ["SG&A % of revenue"]),
    ("rnd_pct_revenue", "R&D as % of revenue", "driver", None, "ratio", None, "revenue",
     "R&D cost driver.", [], ["R&D % of revenue"]),
    ("dna_pct_revenue", "D&A as % of revenue", "driver", None, "ratio", None, "revenue",
     "D&A cost driver.", [], ["D&A % of revenue"]),
    ("capex_pct_revenue", "Capex % of revenue", "driver", None, "ratio", None, "revenue",
     "Capex driver.", [], ["Capex % of revenue"]),
    ("revenue_data_center", "Revenue, Data Center", "model", None, "currency", "positive_inflow", "revenue",
     "Data Center segment revenue.", [], ["Data Center"]),
    ("revenue_gaming", "Revenue, Gaming", "model", None, "currency", "positive_inflow", "revenue",
     "Gaming segment revenue.", [], ["Gaming"]),
    ("revenue_pro_viz", "Revenue, Professional Visualization", "model", None, "currency",
     "positive_inflow", "revenue", "Professional Visualization segment revenue.",
     [], ["Professional Visualization"]),
    ("revenue_automotive", "Revenue, Automotive", "model", None, "currency", "positive_inflow", "revenue",
     "Automotive segment revenue.", [], ["Automotive"]),
    ("revenue_oem_other", "Revenue, OEM and Other", "model", None, "currency", "positive_inflow", "revenue",
     "OEM and Other segment revenue.", [], ["OEM & Other"]),
    ("sum_pv_fcff", "Sum of discounted FCFF", "valuation", None, "currency", None, None,
     "Present value of the explicit forecast FCFF.", [], ["Sum of discounted FCFF"]),
    ("terminal_value", "Terminal value", "valuation", None, "currency", None, None,
     "Gordon growth terminal value at the end of the forecast.", [], ["Terminal value"]),
    ("pv_terminal_value", "Discounted terminal value", "valuation", None, "currency", None, None,
     "Terminal value discounted to the valuation date.", [], ["Discounted terminal value"]),
    ("risk_free_rate", "Risk-free rate", "valuation", None, "ratio", None, None,
     "Yield on the 10-year US Treasury at the valuation date.", [], ["Risk-free rate"]),
    ("erp", "Equity risk premium", "valuation", None, "ratio", None, None,
     "Implied equity risk premium (Damodaran) for the United States.", [],
     ["Equity risk premium", "ERP (Damodaran)"]),
    ("beta", "Levered beta", "valuation", None, "ratio", None, None,
     "Relevered beta used in the cost of equity.", [], ["Levered beta", "Relevered beta"]),
    ("beta_raw", "Raw (levered) beta - peers", "valuation", None, "ratio", None, None,
     "Mean levered beta of the peer set, before unlevering.", [], ["Raw (levered) beta - peers"]),
    ("beta_unlevered", "Unlevered beta (avg peers)", "valuation", None, "ratio", None, None,
     "Mean unlevered beta of the peer set (Hamada).", [], ["Unlevered beta (avg peers)"]),
    ("debt_equity", "Debt / equity", "valuation", None, "ratio", None, None,
     "Market debt to equity ratio of the issuer.", [], ["Debt / equity"]),
    ("cost_of_equity", "Cost of equity (CAPM)", "valuation", None, "ratio", None, None,
     "Risk-free rate plus beta times the equity risk premium.", [], ["Cost of equity (CAPM)"]),
    ("cost_of_debt", "Cost of debt (pre-tax)", "valuation", None, "ratio", None, None,
     "Pre-tax cost of debt of the issuer.", [], ["Cost of debt (pre-tax)"]),
    ("cost_of_debt_after_tax", "After-tax cost of debt", "valuation", None, "ratio", None, None,
     "Pre-tax cost of debt times one minus the tax rate.", [], ["After-tax cost of debt"]),
    ("equity_weight", "Equity weight", "valuation", None, "ratio", None, None,
     "Market equity weight in the WACC.", [], ["Equity weight"]),
    ("debt_weight", "Debt weight", "valuation", None, "ratio", None, None,
     "Market debt weight in the WACC.", [], ["Debt weight"]),
    ("wacc", "Weighted average cost of capital", "valuation", None, "ratio", None, None,
     "Discount rate applied to FCFF.", [], ["WACC"]),
    ("terminal_growth", "Terminal growth rate", "valuation", None, "ratio", None, None,
     "Perpetual growth rate in the terminal value.", [], ["Terminal growth rate"]),
    ("net_debt", "Less: net debt", "valuation", None, "currency", None, None,
     "Net debt subtracted from enterprise value (negative means net cash).",
     [], ["Less: net debt"]),
    ("minority_interest", "Less: minority interest", "valuation", None, "currency", None, None,
     "Minority interest subtracted from enterprise value.", [], ["Less: minority interest"]),
    ("enterprise_value", "Enterprise value", "valuation", None, "currency", None, None,
     "Present value of FCFF plus present value of the terminal value.",
     [], ["Enterprise value"]),
    ("equity_value", "Equity value", "valuation", None, "currency", None, None,
     "Enterprise value less net debt and minority interest.", [], ["Equity value"]),
    ("share_value", "Value per share", "valuation", None, "per_share", None, "equity_value",
     "Equity value divided by diluted shares.", [], ["Value per share"]),
    ("upside", "Upside / (downside)", "valuation", None, "ratio", None, "share_value",
     "Value per share divided by current price minus one.", [], ["Upside / (downside)"]),
    ("price", "Current price", "valuation", None, "currency", None, None,
     "Market price as of the valuation date.", [], ["Current price"]),
    ("price_target", "12-month price target", "valuation", None, "currency", None, None,
     "Weighted synthesis price target.", [], ["12-month price target (USD)"]),
    ("expected_return", "Expected 12-month return", "valuation", None, "ratio", None, None,
     "Price target divided by current price minus one.", [], ["Expected 12-month return"]),
]

# tag exceptions per fiscal year (documented in nvda_financials.json notes)
TAG_OVERRIDE = {
    ("revenue", "FY2019"): "us-gaap:RevenueFromContractWithCustomerExcludingAssessedTax",
    ("cost_of_revenue", "FY2019"): "us-gaap:CostOfGoodsAndServicesSold",
    ("long_term_debt", "FY2017"): "us-gaap:LongTermDebt",
    ("long_term_debt", "FY2018"): "us-gaap:LongTermDebt",
    ("long_term_debt", "FY2019"): "us-gaap:LongTermDebt",
    ("dna", "FY2017"): "us-gaap:DepreciationAndAmortization",
    ("dna", "FY2018"): "us-gaap:DepreciationAndAmortization",
    ("dna", "FY2019"): "us-gaap:DepreciationAndAmortization",
    ("marketable_securities", "FY2026"): "nvda:MarketableSecuritiesAndEquitySecuritiesFVNI",
}
DEFAULT_TAG = {
    "revenue": "us-gaap:Revenues",
    "cost_of_revenue": "us-gaap:CostOfRevenue",
    "rnd": "us-gaap:ResearchAndDevelopmentExpense",
    "sga": "us-gaap:SellingGeneralAndAdministrativeExpense",
    "operating_income": "us-gaap:OperatingIncomeLoss",
    "income_tax": "us-gaap:IncomeTaxExpenseBenefit",
    "net_income": "us-gaap:NetIncomeLoss",
    "diluted_eps": "us-gaap:EarningsPerShareDiluted",
    "diluted_shares": "us-gaap:WeightedAverageNumberOfDilutedSharesOutstanding",
    "cash": "us-gaap:CashAndCashEquivalentsAtCarryingValue",
    "marketable_securities": "us-gaap:MarketableSecuritiesCurrent",
    "accounts_receivable": "us-gaap:AccountsReceivableNetCurrent",
    "inventory": "us-gaap:InventoryNet",
    "ppe_net": "us-gaap:PropertyPlantAndEquipmentNet",
    "total_assets": "us-gaap:Assets",
    "accounts_payable": "us-gaap:AccountsPayableCurrent",
    "long_term_debt": "us-gaap:LongTermDebtNoncurrent",
    "total_liabilities": "us-gaap:Liabilities",
    "equity": "us-gaap:StockholdersEquity",
    "dna": "us-gaap:DepreciationDepletionAndAmortization",
    "sbc": "us-gaap:ShareBasedCompensation",
    "cfo": "us-gaap:NetCashProvidedByUsedInOperatingActivities",
    "capex": "us-gaap:PaymentsToAcquireProductiveAssets",
}
SECTION = {
    "revenue": "income_statement", "cost_of_revenue": "income_statement", "rnd": "income_statement",
    "sga": "income_statement", "operating_income": "income_statement", "income_tax": "income_statement",
    "net_income": "income_statement", "diluted_eps": "income_statement", "diluted_shares": "income_statement",
    "cash": "balance_sheet", "marketable_securities": "balance_sheet", "accounts_receivable": "balance_sheet",
    "inventory": "balance_sheet", "ppe_net": "balance_sheet", "total_assets": "balance_sheet",
    "accounts_payable": "balance_sheet", "long_term_debt": "balance_sheet",
    "total_liabilities": "balance_sheet", "equity": "balance_sheet",
    "dna": "cash_flow", "sbc": "cash_flow", "cfo": "cash_flow", "capex": "cash_flow",
}
BALANCE = {c for c, s in SECTION.items() if s == "balance_sheet"}


def sha256_text(s):
    return hashlib.sha256(s.encode("utf-8")).hexdigest()


def file_sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def load_filings(submissions_paths):
    rows = {}
    for path in submissions_paths:
        S = json.load(open(path))
        r = S["filings"]["recent"] if "filings" in S else S
        for form, fdate, rdate, acc, doc in zip(r["form"], r["filingDate"], r["reportDate"],
                                                  r["accessionNumber"], r["primaryDocument"]):
            if form == "10-K":
                rows[("10-K", rdate)] = (fdate, acc, doc)
            elif form == "10-Q" and rdate == "2026-07-26":
                rows[("10-Q", rdate)] = (fdate, acc, doc)
    return rows


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--schema", required=True)
    ap.add_argument("--workbook", required=True)
    ap.add_argument("--financials", required=True)
    ap.add_argument("--submissions", nargs="+", required=True)
    ap.add_argument("--out", required=True)
    ap.add_argument("--version-no", type=int, default=1)
    ap.add_argument("--parent-version", default=None)
    ap.add_argument("--change-log", default=None)
    ap.add_argument("--prior", action="append", default=[],
                    help="ID|version_no|created_at|facts_hash|assumptions_hash|bindings_hash")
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

    # ------------------------- dictionary -------------------------
    for c in CONCEPTS:
        con.execute(
            "INSERT INTO concept(concept_id,label,domain,statement,unit_type,sign_convention,parent_id,"
            "definition,xbrl_tags,aliases) VALUES (?,?,?,?,?,?,?,?,?,?)",
            (c[0], c[1], c[2], c[3], c[4], c[5], c[6], c[7], json.dumps(c[8]), json.dumps(c[9])))

    # ------------------------- issuer -------------------------
    con.execute("INSERT INTO issuer(issuer_id,legal_name,ticker,exchange,cik,lei,country,"
                "reporting_currency,sector) VALUES (?,?,?,?,?,?,?,?,?)",
                (ISSUER, "NVIDIA Corporation", "NVDA", "Nasdaq", "0001045810", None, "US", "USD",
                 "Semiconductors"))

    # ------------------------- filings -------------------------
    financials = json.load(open(args.financials))
    years = financials["years"]
    subs = load_filings(args.submissions)
    filing_ids = {}
    for fy in YEARS:
        y = years[fy]
        filed, acc, doc = subs[("10-K", y["fy_end"])]
        fid = f"NVDA-10K-{fy}"
        filing_ids[fy] = fid
        url = f"https://www.sec.gov/Archives/edgar/data/1045810/{acc.replace('-', '')}/{doc}"
        con.execute("INSERT INTO filing(filing_id,issuer_id,form,taxonomy,period_end,fiscal_year,"
                    "filed_date,accession,url,is_annual) VALUES (?,?,?,?,?,?,?,?,?,1)",
                    (fid, ISSUER, "10-K", "us-gaap", y["fy_end"], int(fy[2:]), filed, acc, url))
    # the Q2 FY2027 10-Q is the stated source of the net cash assumption
    filed, acc, doc = subs[("10-Q", "2026-07-26")]
    con.execute("INSERT INTO filing(filing_id,issuer_id,form,taxonomy,period_end,fiscal_year,"
                "filed_date,accession,url,is_annual) VALUES (?,?,?,?,?,?,?,?,?,0)",
                ("NVDA-10Q-2026-07-26", ISSUER, "10-Q", "us-gaap", "2026-07-26", 2027, filed, acc,
                 f"https://www.sec.gov/Archives/edgar/data/1045810/{acc.replace('-', '')}/{doc}"))

    # ------------------------- facts -------------------------
    n_facts = 0
    for fy in YEARS:
        y = years[fy]
        for concept, section in SECTION.items():
            v = y[section].get(concept)
            if v is None:
                continue
            if concept == "diluted_eps":
                unit = "USD/share"
                value = float(v)
            elif concept == "diluted_shares":
                unit = "shares"
                value = float(v)
            else:
                unit = "USD"
                value = float(v)
            tag = TAG_OVERRIDE.get((concept, fy), DEFAULT_TAG[concept])
            method = "xbrl"
            locator = None
            if concept == "marketable_securities" and fy == "FY2026":
                method = "manual"
                locator = "10-K FY2026 R-file (custom tag absent from companyfacts)"
            if concept in BALANCE:
                pstart, ptype = None, "instant"
            else:
                pstart, ptype = y["fy_start"], "duration"
            con.execute("INSERT INTO fact(fact_id,filing_id,concept_id,period_start,period_end,"
                        "period_type,value,unit,decimals,xbrl_tag,locator,method,confidence) "
                        "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                        (f"{ISSUER}-{fy}-{concept}", filing_ids[fy], concept, pstart, y["fy_end"],
                         ptype, value, unit, None, tag, locator, method, "confirmed"))
            n_facts += 1

    # ------------------------- model, scenario -------------------------
    con.execute("INSERT INTO model(model_id,issuer_id,author,family,as_of_date,fiscal_year_end,"
                "currency,scale,base_year,horizon_years,file_ref,file_hash,status) "
                "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,'hand_validated')",
                (MODEL, ISSUER, "Gregoire Defawe", "hand_built", "2026-09-15",
                 "2026-01-25", "USD", "millions", 2026, 5,
                 "goldset/NVDA/NVIDIA_model.xlsx", file_sha256(args.workbook)))
    con.execute("INSERT INTO scenario(scenario_id,model_id,code,label,weight,thesis) VALUES (?,?,?,?,?,?)",
                (SCENARIO, MODEL, "base", "Base case (WACC 12.5%, g 3.5%)", 1.0,
                 "Weighted synthesis 45% DCF, 30% P/E 20x, 25% EV/EBITDA 12x"))

    # ------------------------- bindings -------------------------
    bindings = []  # (concept, role, sheet, cell, label_observed, formula, period_axis)
    for concept, row in [("revenue", 2), ("cost_of_revenue", 3), ("rnd", 5), ("sga", 6),
                         ("operating_income", 7), ("income_tax", 12), ("net_income", 13),
                         ("diluted_eps", 14), ("diluted_shares", 15)]:
        bindings.append((concept, "history", "Income Statement", f"B{row}:K{row}",
                         str(val("Income Statement", f"A{row}")), None, "cols B-K = FY2017-FY2026"))
    for concept, row in [("cash", 2), ("marketable_securities", 3), ("accounts_receivable", 4),
                         ("inventory", 5), ("ppe_net", 7), ("total_assets", 12), ("accounts_payable", 13),
                         ("long_term_debt", 18), ("total_liabilities", 20), ("equity", 21)]:
        bindings.append((concept, "history", "Balance Sheet", f"B{row}:K{row}",
                         str(val("Balance Sheet", f"A{row}")), None, "cols B-K = FY2017-FY2026"))
    for concept, row in [("dna", 3), ("sbc", 4), ("cfo", 8), ("capex", 9)]:
        bindings.append((concept, "history", "Cash Flow", f"B{row}:K{row}",
                         str(val("Cash Flow", f"A{row}")), None, "cols B-K = FY2017-FY2026"))
    fcff_hist = [("revenue", 2), ("revenue_growth", 3), ("cost_of_revenue", 4), ("gross_profit", 6),
                 ("gross_margin", 7), ("sga", 8), ("rnd", 10), ("ebit", 12), ("ebit_margin", 13), ("dna", 14),
                 ("ebitda", 16), ("ebitda_margin", 17), ("income_tax", 18), ("tax_rate", 19), ("nopat", 20),
                 ("capex", 22), ("change_nwc", 24), ("fcff", 25), ("fcff_margin", 26)]
    for concept, row in fcff_hist:
        bindings.append((concept, "history", "FCFF", f"B{row}:K{row}",
                         str(val("FCFF", f"A{row}")), frm("FCFF", f"B{row}"), "cols B-K = FY2017-FY2026"))
    nwc_hist = [("accounts_receivable", 2), ("inventory", 3), ("accounts_payable", 5), ("nwc", 11),
                ("change_nwc", 12), ("dso", 13), ("inventory_pct_revenue", 14), ("dpo", 15)]
    for concept, row in nwc_hist:
        bindings.append((concept, "history", "NWC", f"B{row}:K{row}",
                         str(val("NWC", f"A{row}")), frm("NWC", f"B{row}"), "cols B-K = FY2017-FY2026"))
    # forecasts
    for concept, row in fcff_hist:
        bindings.append((concept, "forecast", "FCFF", f"O{row}:S{row}",
                         str(val("FCFF", f"A{row}")), frm("FCFF", f"O{row}"),
                         "cols O-S = FY2027E-FY2031E"))
    for concept, row in [("accounts_receivable", 2), ("inventory", 3), ("accounts_payable", 5),
                         ("nwc", 11), ("change_nwc", 12), ("dso", 13), ("inventory_pct_revenue", 14),
                         ("dpo", 15)]:
        bindings.append((concept, "forecast", "NWC", f"O{row}:S{row}",
                         str(val("NWC", f"A{row}")), frm("NWC", f"O{row}"),
                         "cols O-S = FY2027E-FY2031E"))
    for concept, row in [("revenue_data_center", 29), ("revenue_gaming", 30), ("revenue_pro_viz", 31),
                         ("revenue_automotive", 32), ("revenue_oem_other", 33)]:
        bindings.append((concept, "forecast", "FCFF", f"O{row}:S{row}",
                         str(val("FCFF", f"A{row}")), frm("FCFF", f"O{row}"),
                         "cols O-S = FY2027E-FY2031E"))
    # assumptions (single cells and driver rows)
    bindings += [
        ("wacc", "assumption", "WACC", "B11", str(val("WACC", "A11")), frm("WACC", "B11"), None),
        ("risk_free_rate", "assumption", "WACC", "B2", str(val("WACC", "A2")), None, None),
        ("erp", "assumption", "ERP", "B2", str(val("ERP", "A2")), None, None),
        ("cost_of_equity", "assumption", "WACC", "B5", str(val("WACC", "A5")), frm("WACC", "B5"), None),
        ("cost_of_debt", "assumption", "WACC", "B6", str(val("WACC", "A6")), None, None),
        ("cost_of_debt_after_tax", "assumption", "WACC", "B8", str(val("WACC", "A8")),
         frm("WACC", "B8"), None),
        ("equity_weight", "assumption", "WACC", "B9", str(val("WACC", "A9")), frm("WACC", "B9"), None),
        ("debt_weight", "assumption", "WACC", "B10", str(val("WACC", "A10")), frm("WACC", "B10"), None),
        ("beta", "assumption", "Beta", "B6", str(val("Beta", "A6")), frm("Beta", "B6"), None),
        ("beta_raw", "assumption", "Beta", "B2", str(val("Beta", "A2")), frm("Beta", "B2"), None),
        ("beta_unlevered", "assumption", "Beta", "B3", str(val("Beta", "A3")), frm("Beta", "B3"), None),
        ("debt_equity", "assumption", "Beta", "B4", str(val("Beta", "A4")), frm("Beta", "B4"), None),
        ("terminal_growth", "assumption", "DCF", "B4", str(val("DCF", "A4")), None, None),
        ("net_debt", "assumption", "DCF", "B10", str(val("DCF", "A10")), None, None),
        ("minority_interest", "assumption", "DCF", "B11", str(val("DCF", "A11")), None, None),
        ("diluted_shares", "assumption", "DCF", "B13", str(val("DCF", "A13")), None, None),
        ("price", "assumption", "DCF", "B15", str(val("DCF", "A15")), None, None),
        ("dso", "assumption", "NWC", "M13", str(val("NWC", "A13")), frm("NWC", "M13"), None),
        ("inventory_pct_revenue", "assumption", "NWC", "M14", str(val("NWC", "A14")),
         frm("NWC", "M14"), None),
        ("dpo", "assumption", "NWC", "M15", str(val("NWC", "A15")), frm("NWC", "M15"), None),
    ]
    driver_rows = [("growth_data_center", 2), ("growth_gaming", 3), ("growth_pro_viz", 4),
                   ("growth_automotive", 5), ("growth_oem_other", 6), ("gross_margin", 7),
                   ("sga_pct_revenue", 8), ("rnd_pct_revenue", 9), ("dna_pct_revenue", 10),
                   ("capex_pct_revenue", 11), ("tax_rate", 12)]
    for concept, row in driver_rows:
        bindings.append((concept, "assumption", "Forecasts", f"B{row}:F{row}",
                         str(val("Forecasts", f"A{row}")), frm("Forecasts", f"B{row}"),
                         "cols B-F = FY2027E-FY2031E"))
    # outputs
    bindings += [
        ("sum_pv_fcff", "output", "DCF", "B6", str(val("DCF", "A6")), frm("DCF", "B6"), None),
        ("terminal_value", "output", "DCF", "B7", str(val("DCF", "A7")), frm("DCF", "B7"), None),
        ("pv_terminal_value", "output", "DCF", "B8", str(val("DCF", "A8")), frm("DCF", "B8"), None),
        ("enterprise_value", "output", "DCF", "B9", str(val("DCF", "A9")), frm("DCF", "B9"), None),
        ("equity_value", "output", "DCF", "B12", str(val("DCF", "A12")), frm("DCF", "B12"), None),
        ("share_value", "output", "DCF", "B14", str(val("DCF", "A14")), frm("DCF", "B14"), None),
        ("upside", "output", "DCF", "B16", str(val("DCF", "A16")), frm("DCF", "B16"), None),
        ("price_target", "output", "Decision", "B3", str(val("Decision", "A3")), None, None),
        ("expected_return", "output", "Decision", "B5", str(val("Decision", "A5")), None, None),
    ]

    binding_ids = {}
    now = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    for i, (concept, role, sheet, cell, label, formula, axis) in enumerate(bindings, start=1):
        bid = f"B-{i:03d}"
        con.execute("INSERT INTO binding(binding_id,model_id,concept_id,role,variant,sheet,cell,"
                    "label_observed,formula,period_axis,method,validated_by,validated_at) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
                    (bid, MODEL, concept, role, None, sheet, cell, label, formula, axis, "manual",
                     "Gregoire Defawe", "2026-12-29"))
        binding_ids[(concept, role, sheet)] = bid

    def bid(concept, role, sheet):
        return binding_ids.get((concept, role, sheet))

    # ------------------------- assumptions -------------------------
    assumptions = []
    for concept, sheet, vcell, ncell, basis in [
        ("risk_free_rate", "WACC", "B2", "C2", "market"),
        ("erp", "ERP", "B2", "C2", "damodaran"),
        ("beta", "Beta", "B6", "C3", "damodaran_industry" if "damodaran" in str(val("Beta", "C3") or "").lower() else "peer_bottom_up"),
        ("beta_raw", "Beta", "B2", "C3", "damodaran_industry" if "damodaran" in str(val("Beta", "C3") or "").lower() else "peer_bottom_up"),
        ("beta_unlevered", "Beta", "B3", "C3", "damodaran_industry" if "damodaran" in str(val("Beta", "C3") or "").lower() else "peer_bottom_up"),
        ("debt_equity", "Beta", "B4", "C4", "market_value"),
        ("cost_of_equity", "WACC", "B5", "C5", "formula"),
        ("cost_of_debt", "WACC", "B6", "C6", "filing"),
        ("cost_of_debt_after_tax", "WACC", "B8", "C8", "formula"),
        ("equity_weight", "WACC", "B9", "C9", "market_value"),
        ("debt_weight", "WACC", "B10", "C10", "market_value"),
        ("wacc", "WACC", "B11", "C11", "formula"),
    ]:
        assumptions.append((concept, float(val(sheet, vcell)), "ratio", basis, None, None,
                            str(val(sheet, ncell)), bid(concept, "assumption", sheet)))
    for concept, value_cell, basis, note in [
        ("terminal_growth", "B4", "analyst", val("DCF", "C4")),
        ("net_debt", "B10", "analyst", val("DCF", "C10")),
        ("minority_interest", "B11", "analyst", val("DCF", "C11")),
        ("diluted_shares", "B13", "analyst", val("DCF", "C13")),
        ("price", "B15", "market_close", val("DCF", "C15")),
    ]:
        assumptions.append((concept, float(val("DCF", value_cell)),
                            "ratio" if concept == "terminal_growth" else
                            "currency" if concept in ("net_debt", "minority_interest", "price")
                            else "count", basis, None, None, note, bid(concept, "assumption", "DCF")))
    for concept, cell, unit in [("dso", "M13", "days"), ("inventory_pct_revenue", "M14", "ratio"),
                                ("dpo", "M15", "days")]:
        assumptions.append((concept, float(val("NWC", cell)), unit, "historical_median", None, None,
                            f"Median of FY2024-FY2026 ({cell})", bid(concept, "assumption", "NWC")))
    col_year = {"B": 2027, "C": 2028, "D": 2029, "E": 2030, "F": 2031}
    for concept, row in driver_rows:
        just = val("Forecasts", f"G{row}")
        for col, yr in col_year.items():
            assumptions.append((concept, float(val("Forecasts", f"{col}{row}")), "ratio", "analyst",
                                yr, yr, str(just), bid(concept, "assumption", "Forecasts")))
    for i, (concept, v, unit, basis, y0, y1, note, b) in enumerate(assumptions, start=1):
        con.execute("INSERT INTO assumption(assumption_id,model_id,scenario_id,concept_id,value,unit,"
                    "basis,from_year,to_year,source_note,binding_id) VALUES (?,?,?,?,?,?,?,?,?,?,?)",
                    (f"A-{i:03d}", MODEL, SCENARIO if y0 else None, concept, v, unit, basis, y0, y1,
                     None if note is None else str(note), b))

    # ------------------------- peers (Beta tab peer detail) -------------------------
    for i, row in enumerate(range(10, 16), start=1):
        con.execute("INSERT INTO peer(peer_id,model_id,name,ticker,beta_levered,tax_rate,total_debt,"
                    "market_cap,debt_equity,beta_unlevered,as_of_date,source) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?,?,?)",
                    (f"NVDA-2026-P{i}", MODEL, str(val("Beta", f"A{row}")), None,
                     float(val("Beta", f"B{row}")), float(val("Beta", f"C{row}")),
                     float(val("Beta", f"D{row}")), float(val("Beta", f"E{row}")),
                     float(val("Beta", f"F{row}")), float(val("Beta", f"G{row}")), None,
                     "beta 5Y monthly vs S&P 500, readings 9-18 Sep 2026"))

    # ------------------------- estimates -------------------------
    est_rows = [("revenue", 2), ("revenue_growth", 3), ("cost_of_revenue", 4), ("gross_profit", 6),
                ("gross_margin", 7), ("sga", 8), ("rnd", 10), ("ebit", 12), ("ebit_margin", 13),
                ("dna", 14), ("ebitda", 16), ("ebitda_margin", 17), ("income_tax", 18),
                ("tax_rate", 19), ("nopat", 20), ("capex", 22), ("change_nwc", 24), ("fcff", 25),
                ("fcff_margin", 26)]
    est = []
    for concept, row in est_rows:
        for col, yr in zip(["O", "P", "Q", "R", "S"], FORECAST_YEARS):
            est.append((concept, yr, float(val("FCFF", f"{col}{row}")), frm("FCFF", f"{col}{row}"),
                        bid(concept, "forecast", "FCFF")))
    for concept, row in [("revenue_data_center", 29), ("revenue_gaming", 30), ("revenue_pro_viz", 31),
                         ("revenue_automotive", 32), ("revenue_oem_other", 33)]:
        for col, yr in zip(["O", "P", "Q", "R", "S"], FORECAST_YEARS):
            est.append((concept, yr, float(val("FCFF", f"{col}{row}")), frm("FCFF", f"{col}{row}"),
                        bid(concept, "forecast", "FCFF")))
    for concept, row in [("accounts_receivable", 2), ("inventory", 3), ("accounts_payable", 5),
                         ("nwc", 11), ("change_nwc", 12), ("dso", 13), ("inventory_pct_revenue", 14),
                         ("dpo", 15)]:
        for col, yr in zip(["O", "P", "Q", "R", "S"], FORECAST_YEARS):
            est.append((concept, yr, float(val("NWC", f"{col}{row}")), frm("NWC", f"{col}{row}"),
                        bid(concept, "forecast", "NWC")))
    for i, (concept, yr, v, f, b) in enumerate(est, start=1):
        con.execute("INSERT INTO estimate(estimate_id,model_id,scenario_id,concept_id,year,value,"
                    "unit,formula,binding_id) VALUES (?,?,?,?,?,?,?,?,?)",
                    (f"E-{i:03d}", MODEL, SCENARIO, concept, yr, v, None, f, b))

    # ------------------------- valuation -------------------------
    valn = [
        ("dcf", "sum_pv_fcff", "B6"), ("dcf", "terminal_value", "B7"),
        ("dcf", "pv_terminal_value", "B8"), ("dcf", "enterprise_value", "B9"),
        ("dcf", "equity_value", "B12"), ("dcf", "share_value", "B14"),
        ("dcf", "upside", "B16"),
    ]
    for i, (method, metric, cell) in enumerate(valn, start=1):
        con.execute("INSERT INTO valuation(valuation_id,model_id,scenario_id,method,metric,value,"
                    "currency,weight,formula,binding_id) VALUES (?,?,?,?,?,?,?,?,?,?)",
                    (f"V-{i:03d}", MODEL, SCENARIO, method, metric, float(val("DCF", cell)),
                     "USD", None, frm("DCF", cell), bid(metric, "output", "DCF")))
    for metric, cell, value in [("price_target", "B3", float(val("Decision", "B3"))),
                                ("expected_return", "B5", float(val("Decision", "B5")))]:
        con.execute("INSERT INTO valuation(valuation_id,model_id,scenario_id,method,metric,value,"
                    "currency,weight,formula,binding_id) VALUES (?,?,?,?,?,?,?,?,?,?)",
                    (f"V-SYN-{metric}", MODEL, SCENARIO, "synthesis", metric, value, "USD", None,
                     frm("Decision", cell), bid(metric, "output", "Decision")))

    # ------------------------- decision, catalysts -------------------------
    con.execute("INSERT INTO decision(decision_id,model_id,scenario_id,as_of_date,rating,price_target,"
                "expected_return,dcf_value_per_share,dcf_verdict,synthesis_note,kill_criteria) "
                "VALUES (?,?,?,?,?,?,?,?,?,?,?)",
                (DECISION, MODEL, SCENARIO, "2026-09-15", str(val("Decision", "B2")),
                 float(val("Decision", "B3")), float(val("Decision", "B5")), float(val("Decision", "B6")),
                 str(val("Decision", "B8")), str(val("Decision", "C3")), str(val("Decision", "B12"))))
    for i in range(1, 4):
        row = 8 + i
        con.execute("INSERT INTO catalyst(catalyst_id,decision_id,rank,description,window) "
                    "VALUES (?,?,?,?,?)", (f"NVDA-2026-K{i}", DECISION, i,
                                          str(val("Decision", f"B{row}")), str(val("Decision", f"C{row}"))))

    # ------------------------- version -------------------------
    def collect(sql, col):
        return [str(r[0]) for r in con.execute(sql).fetchall()]

    fh = sha256_text("\n".join(collect(
        "SELECT fact_id||'|'||value FROM fact ORDER BY fact_id", 0)))
    ah = sha256_text("\n".join(collect(
        "SELECT assumption_id||'|'||value FROM assumption ORDER BY assumption_id", 0)))
    bh = sha256_text("\n".join(collect(
        "SELECT binding_id||'|'||sheet||'|'||cell FROM binding ORDER BY binding_id", 0)))
    if args.version_no == 1:
        con.execute("INSERT INTO version(version_id,model_id,version_no,created_at,author,"
                    "parent_version_id,change_log,facts_hash,assumptions_hash,bindings_hash) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?)",
                    ("NVDA-2026-v1", MODEL, 1, now, "Gregoire Defawe", None, None, fh, ah, bh))
    else:
        for p in args.prior:
            vid, vno, cat, pf, pa, pb = p.split("|")
            con.execute("INSERT INTO version(version_id,model_id,version_no,created_at,author,"
                        "parent_version_id,change_log,facts_hash,assumptions_hash,bindings_hash) "
                        "VALUES (?,?,?,?,?,?,?,?,?,?)",
                        (vid, MODEL, int(vno), cat, "Gregoire Defawe", None, None, pf, pa, pb))
        con.execute("INSERT INTO version(version_id,model_id,version_no,created_at,author,"
                    "parent_version_id,change_log,facts_hash,assumptions_hash,bindings_hash) "
                    "VALUES (?,?,?,?,?,?,?,?,?,?)",
                    (f"NVDA-2026-v{args.version_no}", MODEL, args.version_no, now, "Gregoire Defawe",
                     args.parent_version, args.change_log, fh, ah, bh))

    con.commit()
    print("facts", n_facts)
    for t in ["concept", "issuer", "filing", "fact", "model", "scenario", "binding", "assumption",
              "estimate", "valuation", "decision", "catalyst", "version"]:
        print(" ", t, con.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0])
    print("hashes", fh[:12], ah[:12], bh[:12])
    con.close()


if __name__ == "__main__":
    main()
