#!/usr/bin/env python3
"""Extract Delta Air Lines (CIK 0000027904) annual facts from the SEC companyfacts JSON."""
import json
from datetime import date

SRC = "/root/.hermes/profiles/thesis/workspace/goldset/DAL/dal_companyfacts.json"
OUT = "/root/.hermes/profiles/thesis/workspace/goldset/DAL/dal_financials.json"

FISCAL = {f"FY{y}": f"{y}-12-31" for y in range(2021, 2026)}

SPEC = {
    "revenue": (["RevenueFromContractWithCustomerExcludingAssessedTax", "Revenues"], "income_statement", True),
    "costs_and_expenses": (["CostsAndExpenses"], "income_statement", True),
    "fuel_costs": (["FuelCosts"], "income_statement", True),
    "labor": (["LaborAndRelatedExpense"], "income_statement", True),
    "depreciation": (["DepreciationDepletionAndAmortization", "DepreciationAndAmortization"], "income_statement", True),
    "operating_income": (["OperatingIncomeLoss"], "income_statement", True),
    "nonoperating": (["NonoperatingIncomeExpense"], "income_statement", True),
    "other_nonoperating": (["OtherNonoperatingIncomeExpense"], "income_statement", True),
    "interest_expense": (["InterestExpense", "InterestExpenseNonoperating", "InterestExpenseDebt"], "income_statement", True),
    "income_tax": (["IncomeTaxExpenseBenefit"], "income_statement", True),
    "net_income": (["NetIncomeLoss"], "income_statement", True),
    "eps_basic": (["EarningsPerShareBasic"], "income_statement", True),
    "eps_diluted": (["EarningsPerShareDiluted"], "income_statement", True),
    "shares_basic": (["WeightedAverageNumberOfSharesOutstandingBasic"], "income_statement", True),
    "shares_diluted": (["WeightedAverageNumberOfDilutedSharesOutstanding"], "income_statement", True),
    "dps": (["CommonStockDividendsPerShareDeclared"], "income_statement", True),
    "cash": (["CashAndCashEquivalentsAtCarryingValue"], "balance_sheet", False),
    "receivables": (["ReceivablesNetCurrent", "AccountsReceivableNetCurrent"], "balance_sheet", False),
    "inventory": (["AirlineRelatedInventoryNet", "InventoryNet"], "balance_sheet", False),
    "current_assets": (["AssetsCurrent"], "balance_sheet", False),
    "ppe": (["PropertyPlantAndEquipmentNet"], "balance_sheet", False),
    "rou_assets": (["OperatingLeaseRightOfUseAsset"], "balance_sheet", False),
    "noncurrent_assets": (["AssetsNoncurrent"], "balance_sheet", False),
    "total_assets": (["Assets"], "balance_sheet", False),
    "accounts_payable": (["AccountsPayableCurrent"], "balance_sheet", False),
    "air_traffic_liability": (["AirTrafficLiabilityCurrent"], "balance_sheet", False),
    "debt_current": (["LongTermDebtCurrent"], "balance_sheet", False),
    "debt_noncurrent": (["LongTermDebtNoncurrent"], "balance_sheet", False),
    "lease_current": (["FinanceLeaseLiabilityCurrent"], "balance_sheet", False),
    "lease_noncurrent": (["FinanceLeaseLiabilityNoncurrent"], "balance_sheet", False),
    "current_liabilities": (["LiabilitiesCurrent"], "balance_sheet", False),
    "total_liabilities": (["Liabilities"], "balance_sheet", False),
    "equity": (["StockholdersEquity"], "balance_sheet", False),
    "retained_earnings": (["RetainedEarningsAccumulatedDeficit"], "balance_sheet", False),
    "shares_outstanding": (["CommonStockSharesOutstanding"], "balance_sheet", False),
    "dna": (["DepreciationDepletionAndAmortization", "DepreciationAndAmortization"], "cash_flow", True),
    "cfo": (["NetCashProvidedByUsedInOperatingActivities"], "cash_flow", True),
    "capex": (["PaymentsToAcquirePropertyPlantAndEquipment", "PaymentsToAcquireProductiveAssets"], "cash_flow", True),
    "dividends_paid": (["PaymentsOfDividends"], "cash_flow", True),
    "buybacks": (["PaymentsForRepurchaseOfCommonStock"], "cash_flow", True),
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
                a = date.fromisoformat(e["start"])
                b = date.fromisoformat(e["end"])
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
           "fiscal_year_end": "1231", "years": {}, "tags_used": {}, "origin": {}, "conflicts": 0}
    for fy, end in FISCAL.items():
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
                    out["origin"][f"{fy}|{concept}"] = int(end[:4])
                    break
        out["years"][fy] = y
    json.dump(out, open(OUT, "w"), indent=1)
    for fy in FISCAL:
        y = out["years"][fy]
        print(fy, y["fy_end"],
              "rev", y["income_statement"].get("revenue"),
              "op", y["income_statement"].get("operating_income"),
              "ni", y["income_statement"].get("net_income"),
              "fuel", y["income_statement"].get("fuel_costs"),
              "dna", y["cash_flow"].get("dna"),
              "missing", [c for c in SPEC if c not in y["income_statement"]
                          and c not in y["balance_sheet"] and c not in y["cash_flow"]])


if __name__ == "__main__":
    main()
