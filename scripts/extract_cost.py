#!/usr/bin/env python3
"""Extract Costco (CIK 0000909832) annual facts from the SEC companyfacts JSON.

Output: cost_financials.json, same shape as nvda_financials.json
(years -> fy_start, fy_end, income_statement, balance_sheet, cash_flow, tags).
"""
import json

SRC = "/root/.hermes/profiles/thesis/workspace/goldset/COST/cost_companyfacts.json"
OUT = "/root/.hermes/profiles/thesis/workspace/goldset/COST/cost_financials.json"

FISCAL = {
    "FY2017": ("2017-09-03", None), "FY2018": ("2018-09-02", None),
    "FY2019": ("2019-09-01", None), "FY2020": ("2020-08-30", None),
    "FY2021": ("2021-08-29", None), "FY2022": ("2022-08-28", None),
    "FY2023": ("2023-09-03", None), "FY2024": ("2024-09-01", None),
    "FY2025": ("2025-08-31", None), "FY2026": ("2026-08-30", None),
}

# concept -> (list of candidate tags, section, is_flow)
SPEC = {
    "revenue": (["RevenueFromContractWithCustomerExcludingAssessedTax", "Revenues"],
                "income_statement", True),
    "cost_of_revenue": (["CostOfGoodsAndServicesSold", "CostOfGoodsSold"], "income_statement", True),
    "sga": (["SellingGeneralAndAdministrativeExpense"], "income_statement", True),
    "operating_income": (["OperatingIncomeLoss"], "income_statement", True),
    "income_tax": (["IncomeTaxExpenseBenefit"], "income_statement", True),
    "net_income": (["NetIncomeLoss"], "income_statement", True),
    "diluted_eps": (["EarningsPerShareDiluted"], "income_statement", True),
    "diluted_shares": (["WeightedAverageNumberOfDilutedSharesOutstanding"],
                       "income_statement", True),
    "cash": (["CashAndCashEquivalentsAtCarryingValue"], "balance_sheet", False),
    "short_term_investments": (["ShortTermInvestments"], "balance_sheet", False),
    "accounts_receivable": (["ReceivablesNetCurrent"], "balance_sheet", False),
    "inventory": (["InventoryNet"], "balance_sheet", False),
    "ppe_net": (["PropertyPlantAndEquipmentNet"], "balance_sheet", False),
    "total_assets": (["Assets"], "balance_sheet", False),
    "accounts_payable": (["AccountsPayableCurrent"], "balance_sheet", False),
    "long_term_debt": (["LongTermDebtNoncurrent", "LongTermDebt"], "balance_sheet", False),
    "total_liabilities": (["Liabilities"], "balance_sheet", False),
    "equity": (["StockholdersEquity"], "balance_sheet", False),
    "dna": (["DepreciationDepletionAndAmortization"], "cash_flow", True),
    "sbc": (["ShareBasedCompensation"], "cash_flow", True),
    "cfo": (["NetCashProvidedByUsedInOperatingActivities", "NetCashProvidedByUsedInOperatingActivitiesContinuingOperations"], "cash_flow", True),
    "capex": (["PaymentsToAcquirePropertyPlantAndEquipment"], "cash_flow", True),
}


def pick(facts, tag, end, flow):
    if tag not in facts:
        return None
    for unit, rows in facts[tag]["units"].items():
        cands = []
        for e in rows:
            if e.get("form") != "10-K" or e.get("fp") != "FY" or e.get("end") != end:
                continue
            if flow:
                if not e.get("start"):
                    continue
                d0, d1 = e["start"], e["end"]
                # 12-month period (52/53-week year): allow 350 to 380 days
                from datetime import date
                a = date.fromisoformat(d0)
                b = date.fromisoformat(d1)
                if not (350 <= (b - a).days <= 380):
                    continue
            else:
                if e.get("start"):
                    continue
            cands.append(e)
        if cands:
            cands.sort(key=lambda e: (e.get("filed", ""), e.get("accn", "")))
            best = cands[-1]
            return float(best["val"]), unit, best.get("accn"), best.get("filed"), best.get("start")
    return None


def main():
    C = json.load(open(SRC))
    G = C["facts"]["us-gaap"]
    out = {"company": C.get("entityName"), "cik": str(C.get("cik")),
           "fiscal_year_end": "0830", "years": {}, "tags_used": {}}
    for fy, (end, _) in FISCAL.items():
        y = {"fy_start": None, "fy_end": end, "income_statement": {}, "balance_sheet": {},
             "cash_flow": {}}
        for concept, (tags, section, flow) in SPEC.items():
            for tag in tags:
                r = pick(G, tag, end, flow)
                if r is not None:
                    val, unit, accn, filed, start = r
                    y[section][concept] = val
                    if concept == "revenue" and start:
                        y["fy_start"] = start
                    out["tags_used"].setdefault(concept, {})[fy] = tag
                    break
        out["years"][fy] = y
    json.dump(out, open(OUT, "w"), indent=1)
    # summary
    for fy in FISCAL:
        y = out["years"][fy]
        print(fy, y["fy_start"], y["fy_end"],
              "rev", y["income_statement"].get("revenue"),
              "cogs", y["income_statement"].get("cost_of_revenue"),
              "missing", [c for c in SPEC if c not in y["income_statement"]
                          and c not in y["balance_sheet"] and c not in y["cash_flow"]])


if __name__ == "__main__":
    main()
