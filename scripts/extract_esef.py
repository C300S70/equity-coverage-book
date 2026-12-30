#!/usr/bin/env python3
"""Extract annual financial facts from ESEF packages (iXBRL, IFRS).

Generic path: every package is one fiscal year plus the prior comparative, so
several packages are merged to build a history. The newest package wins when
two packages report the same year (restatement).

What the tagging covers, and what it does not
- ix:nonFraction facts with a dimensionless context are mapped to the book
  concepts. Dimensioned facts (equity roll-forward, segments) are ignored.
- Some income-statement and cash-flow rows are displayed but NOT tagged in the
  ESEF package (UCB: depreciation and amortization in the cash-flow note,
  segment revenue, share counts). Those lines are read from the report text
  table and marked method='manual' with a locator; they are never silently
  presented as XBRL facts.

Usage:
  python scripts/extract_esef.py \
      --package 2025:../goldset/UCB/pkg/ucb-2025-12-31-en/reports/ucb-2025-12-31-en.xhtml \
      --package 2024:../goldset/UCB/pkg2024/2138008J191VLSGY5A09-2024-12-31-0-en/reports/2138008J191VLSGY5A09-2024-12-31-0-en.xhtml \
      --out ../goldset/UCB/ucb_financials.json
"""
import argparse
import json
import re
from collections import defaultdict

from lxml import etree

IX = "http://www.xbrl.org/2013/inlineXBRL"
XBRLI = "http://www.xbrl.org/2003/instance"
XBRLDI = "http://xbrl.org/2006/xbrldi"
XHTML = "http://www.w3.org/1999/xhtml"

# canonical concept -> (tag, section, flow)
SPEC = {
    # income statement
    "revenue": ("ifrs-full:Revenue", "income_statement", True),
    "revenue_goods": ("ifrs-full:RevenueFromSaleOfGoods", "income_statement", True),
    "revenue_royalties": ("ucb:RevenueFromRoyaltiesAndFeeAndCommissionIncome", "income_statement", True),
    "revenue_other": ("ifrs-full:OtherRevenue", "income_statement", True),
    "cost_of_sales": ("ifrs-full:CostOfSales", "income_statement", True),
    "gross_profit": ("ifrs-full:GrossProfit", "income_statement", True),
    "sales_marketing": ("ifrs-full:SalesAndMarketingExpense", "income_statement", True),
    "research_development": ("ifrs-full:ResearchAndDevelopmentExpense", "income_statement", True),
    "general_admin": ("ifrs-full:GeneralAndAdministrativeExpense", "income_statement", True),
    "other_op_income": ("ifrs-full:OtherOperatingIncomeExpense", "income_statement", True),
    "op_profit_before_impairment": (
        "ucb:ProfitLossFromOperatingActivitiesBeforeImpairmentExpenseOfRestructuringActivitiesAndOtherIncomeExpense",
        "income_statement", True),
    "impairment": (
        "ucb:ImpairmentLossReversalOfImpairmentLossRecognisedInProfitOrLossNonFinancialAssets",
        "income_statement", True),
    "restructuring": ("ifrs-full:ExpenseOfRestructuringActivities", "income_statement", True),
    "other_op_income_expense": ("ucb:OtherIncomeAndOtherExpenseByFunction", "income_statement", True),
    "operating_profit": ("ifrs-full:ProfitLossFromOperatingActivities", "income_statement", True),
    "finance_income": ("ifrs-full:FinanceIncome", "income_statement", True),
    "finance_costs": ("ifrs-full:FinanceCosts", "income_statement", True),
    "profit_before_tax": ("ifrs-full:ProfitLossBeforeTax", "income_statement", True),
    "income_tax": ("ifrs-full:IncomeTaxExpenseContinuingOperations", "income_statement", True),
    "profit_continuing": ("ifrs-full:ProfitLossFromContinuingOperations", "income_statement", True),
    "profit_discontinued": ("ifrs-full:ProfitLossFromDiscontinuedOperations", "income_statement", True),
    "net_income": ("ifrs-full:ProfitLoss", "income_statement", True),
    "eps_basic": ("ifrs-full:BasicEarningsLossPerShare", "income_statement", True),
    "eps_diluted": ("ifrs-full:DilutedEarningsLossPerShare", "income_statement", True),
    "dps": ("ifrs-full:DividendsRecognisedAsDistributionsToOwnersPerShare", "income_statement", True),
    # balance sheet
    "cash": ("ifrs-full:CashAndCashEquivalents", "balance_sheet", False),
    "receivables": ("ifrs-full:TradeAndOtherCurrentReceivables", "balance_sheet", False),
    "inventories": ("ifrs-full:Inventories", "balance_sheet", False),
    "current_tax_assets": ("ifrs-full:CurrentTaxAssetsCurrent", "balance_sheet", False),
    "other_current_assets": (
        "ucb:CurrentFinancialAssetsAndOtherCurrentNonFinancialAssets", "balance_sheet", False),
    "assets_held_for_sale": (
        "ifrs-full:NoncurrentAssetsOrDisposalGroupsClassifiedAsHeldForSale", "balance_sheet", False),
    "total_current_assets": ("ifrs-full:CurrentAssets", "balance_sheet", False),
    "ppe": ("ifrs-full:PropertyPlantAndEquipmentIncludingRightofuseAssets", "balance_sheet", False),
    "intangibles": ("ifrs-full:IntangibleAssetsOtherThanGoodwill", "balance_sheet", False),
    "goodwill": ("ifrs-full:Goodwill", "balance_sheet", False),
    "deferred_tax_assets": ("ifrs-full:DeferredTaxAssets", "balance_sheet", False),
    "other_noncurrent_assets": (
        "ucb:NonCurrentFinancialAssetsAndOtherNonCurrentNonFinancialAssets", "balance_sheet", False),
    "total_noncurrent_assets": ("ifrs-full:NoncurrentAssets", "balance_sheet", False),
    "total_assets": ("ifrs-full:Assets", "balance_sheet", False),
    "borrowings_noncurrent": (
        "ifrs-full:NoncurrentPortionOfNoncurrentLoansReceived", "balance_sheet", False),
    "bonds_noncurrent": ("ifrs-full:NoncurrentPortionOfNoncurrentBondsIssued", "balance_sheet", False),
    "other_noncurrent_fin_liab": (
        "ucb:OtherNonCurrentFinancialLiabilitiesAndNonCurrentDerivativeFinancialLiabilities",
        "balance_sheet", False),
    "deferred_tax_liabilities": ("ifrs-full:DeferredTaxLiabilities", "balance_sheet", False),
    "employee_benefits": ("ifrs-full:NoncurrentProvisionsForEmployeeBenefits", "balance_sheet", False),
    "provisions_noncurrent": ("ifrs-full:OtherLongtermProvisions", "balance_sheet", False),
    "trade_payables_noncurrent": ("ifrs-full:NoncurrentPayables", "balance_sheet", False),
    "tax_payables_noncurrent": ("ifrs-full:CurrentTaxLiabilitiesNoncurrent", "balance_sheet", False),
    "total_noncurrent_liabilities": ("ifrs-full:NoncurrentLiabilities", "balance_sheet", False),
    "borrowings_current": (
        "ifrs-full:CurrentLoansReceivedAndCurrentPortionOfNoncurrentLoansReceived",
        "balance_sheet", False),
    "bonds_current": (
        "ifrs-full:CurrentBondsIssuedAndCurrentPortionOfNoncurrentBondsIssued",
        "balance_sheet", False),
    "other_current_fin_liab": (
        "ucb:OtherCurrentFinancialLiabilitiesAndCurrentDerivativeFinancialLiabilities",
        "balance_sheet", False),
    "provisions_current": ("ifrs-full:OtherShorttermProvisions", "balance_sheet", False),
    "trade_payables": ("ifrs-full:TradeAndOtherCurrentPayables", "balance_sheet", False),
    "tax_payables_current": ("ifrs-full:CurrentTaxLiabilitiesCurrent", "balance_sheet", False),
    "total_current_liabilities": ("ifrs-full:CurrentLiabilities", "balance_sheet", False),
    "total_liabilities": ("ifrs-full:Liabilities", "balance_sheet", False),
    "equity": ("ifrs-full:Equity", "balance_sheet", False),
    "equity_parent": ("ifrs-full:EquityAttributableToOwnersOfParent", "balance_sheet", False),
    "nci": ("ifrs-full:NoncontrollingInterests", "balance_sheet", False),
    # cash flow
    "cfo": ("ifrs-full:CashFlowsFromUsedInOperatingActivities", "cash_flow", True),
    "cfo_before_tax": ("ifrs-full:CashFlowsFromUsedInOperations", "cash_flow", True),
    "tax_paid": ("ifrs-full:IncomeTaxesPaidClassifiedAsOperatingActivities", "cash_flow", True),
    "capex_ppe": (
        "ifrs-full:PurchaseOfPropertyPlantAndEquipmentClassifiedAsInvestingActivities",
        "cash_flow", True),
    "capex_intangibles": (
        "ifrs-full:PurchaseOfIntangibleAssetsClassifiedAsInvestingActivities", "cash_flow", True),
    "cfi": ("ifrs-full:CashFlowsFromUsedInInvestingActivities", "cash_flow", True),
    "cff": ("ifrs-full:CashFlowsFromUsedInFinancingActivities", "cash_flow", True),
    "dividends_paid": (
        "ifrs-full:DividendsPaidToEquityHoldersOfParentClassifiedAsFinancingActivities",
        "cash_flow", True),
    "interest_paid": ("ifrs-full:InterestPaidClassifiedAsFinancingActivities", "cash_flow", True),
    "net_change_cash": (
        "ifrs-full:IncreaseDecreaseInCashAndCashEquivalentsBeforeEffectOfExchangeRateChanges",
        "cash_flow", True),
    "fx_effect_cash": ("ifrs-full:EffectOfExchangeRateChangesOnCashAndCashEquivalents",
                       "cash_flow", True),
}

def normalize_name(nm):
    """ESEF filers change the case of their custom prefix across years
    (UCB: in 2023, ucb: in 2025): match on the local name, prefix lower-cased."""
    if ":" not in nm:
        return nm
    pref, local = nm.split(":", 1)
    return pref.lower() + ":" + local


def load_spec(name):
    """Return (SPEC, TAG_TO_CONCEPT). The default spec is the UCB one; a filer
    with a different statement layout lives in scripts/esef_spec_<name>.py."""
    if name == "ucb":
        spec = SPEC
    else:
        mod = __import__(f"esef_spec_{name}")
        spec = mod.SPEC
    t2c = {normalize_name(tag): c for c, (tag, _, _) in spec.items()}
    # the filer switched tags between years: accept every tag observed for a concept
    t2c[normalize_name("ifrs-full:PropertyPlantAndEquipment")] = "ppe"
    if name != "ucb":
        t2c = {normalize_name(tag): c for c, (tag, _, _) in spec.items()}
        for old, new in getattr(mod, "TAG_ALIASES", {}).items():
            t2c[normalize_name(old)] = new
    return spec, t2c


def parse_num(text, scale, sign, fmt):
    t = text.replace("\u00a0", "").replace("\u202f", "").replace(" ", "").strip()
    if t in ("", "-", "\u2013", "\u2014", "\u2212"):
        return None
    if fmt and "comma-decimal" in fmt:
        t = t.replace(".", "").replace(",", ".")
    else:
        t = t.replace(",", "")
    try:
        v = float(t)
    except ValueError:
        return None
    if scale:
        v *= 10 ** int(scale)
    if sign == "-":
        v = -v
    return v


def parse_package(path, spec=None, tag_to_concept=None):
    """Return {(concept, year, period_type): value} and diagnostics."""
    spec = spec or SPEC
    tag_to_concept = tag_to_concept or TAG_TO_CONCEPT
    contexts, units = {}, {}
    facts = defaultdict(set)
    raw = []
    tags = {}
    dup_conflicts = []

    def ctx_info(el):
        d = {}
        per = el.find("{%s}period" % XBRLI)
        if per is not None:
            for tag in ("instant", "startDate", "endDate"):
                e = per.find("{%s}%s" % (XBRLI, tag))
                if e is not None and e.text:
                    d[tag] = e.text.strip()
        dims = 0
        for seg in el.iter():
            if seg.tag in ("{%s}explicitMember" % XBRLDI, "{%s}typedMember" % XBRLDI):
                dims += 1
        d["dims"] = dims
        return d

    dna_rows = []
    tds = {"{%s}td" % XHTML, "{%s}th" % XHTML, "{%s}span" % XHTML}

    for _, el in etree.iterparse(path, events=("end",), huge_tree=True):
        tag = el.tag
        if tag == "{%s}context" % XBRLI:
            contexts[el.get("id")] = ctx_info(el)
            el.clear()
        elif tag == "{%s}unit" % XBRLI:
            units[el.get("id")] = [m.text.strip() for m in el.findall("{%s}measure" % XBRLI)
                                   if m.text]
            el.clear()
        elif tag == "{%s}nonFraction" % IX:
            nm = el.get("name") or ""
            concept = tag_to_concept.get(normalize_name(nm))
            if concept is not None:
                v = parse_num("".join(el.itertext()), el.get("scale"), el.get("sign"),
                              el.get("format"))
                if v is not None:
                    raw.append((concept, nm, el.get("contextRef"), v))
            el.clear()
        elif tag == "{%s}tr" % XHTML:
            # cash-flow note: D&A is displayed but not tagged in UCB's ESEF package
            cells = []
            for td in el.iter("{%s}td" % XHTML):
                t = re.sub(r"[\s\u00a0]+", " ", "".join(td.itertext())).strip()
                cells.append(t)
            if the_row := any(c.lower() == "depreciation and amortization" for c in cells):
                nums = [float(c.replace(" ", "").replace("\u00a0", "")) for c in cells
                        if re.fullmatch(r"-? ?\d[\d \u00a0]*", c)]
                if len(nums) >= 2:
                    dna_rows.append(nums[-2:])
            el.clear()

    conflicts = []
    clean = {}
    # resolve contexts once the whole document has been read (the ix:header sits
    # at the start of the file but is safer to resolve after the pass)
    for concept, nm, cref, v in raw:
        c = contexts.get(cref, {})
        if c.get("dims", 0) != 0:
            continue
        if "endDate" in c and "startDate" in c:
            y = c["endDate"][:4]
            pt = "duration"
            if not (c["startDate"][4:] == "-01-01" and c["endDate"][5:] == "12-31"):
                y = None
        elif "instant" in c:
            y = c["instant"][:4]
            pt = "instant"
            if c["instant"][5:] != "12-31":
                y = None
        else:
            y = None
            pt = "?"
        if y:
            facts[(concept, int(y), pt)].add(round(v, 6))
            tags[concept] = nm

    for k, vs in facts.items():
        if len(vs) > 1:
            conflicts.append((k, sorted(vs)))
        clean[k] = sorted(vs)[-1] if k[0] in ("eps_basic", "eps_diluted", "dps") else \
            sorted(vs, key=lambda x: abs(x))[-1]
    return clean, tags, conflicts, dna_rows


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--package", action="append", required=True,
                    help="FISCAL_YEAR:xhtml path, repeatable")
    ap.add_argument("--out", required=True)
    ap.add_argument("--company", default="UCB SA")
    ap.add_argument("--lei", default="2138008J191VLSGY5A09")
    ap.add_argument("--currency", default="EUR")
    ap.add_argument("--years", default="2021-2025")
    ap.add_argument("--spec", default="ucb", help="filer spec: ucb (default) or a "
                    "scripts/esef_spec_<name>.py module")
    ap.add_argument("--dna-locator", default=None,
                    help="locator text stored on the manual D&A facts passed with --dna-manual")
    ap.add_argument("--dna-manual", action="append", default=[],
                    help="YEAR=VALUE (EUR millions) for a year whose D&A row is not "
                         "parseable (div layout); the locator must be checked by hand")
    a = ap.parse_args()

    filer_spec, tag_to_concept = load_spec(a.spec)
    y0, y1 = (int(x) for x in a.years.split("-"))
    years = [f"FY{y}" for y in range(y0, y1 + 1)]
    out = {"company": a.company, "lei": a.lei, "currency": a.currency,
           "source": "ESEF iXBRL packages (company IR site)", "years": {},
           "tags_used": {}, "manual_facts": {}, "conflicts": [],
           "origin": {}, "packages": []}
    merged = {}
    origin = {}
    all_tags = {}
    for spec in a.package:
        fy, path = spec.split(":", 1)
        fy = int(fy)
        clean, tags, conflicts, dna_rows = parse_package(path, filer_spec, tag_to_concept)
        out["packages"].append({"fiscal_year": fy, "path": path,
                                "facts": len(clean),
                                "conflicts": len(conflicts),
                                "dna_rows": dna_rows})
        for k, v in clean.items():
            if k not in merged or fy > merged[k][0]:
                merged[k] = (fy, v)
                origin[k] = fy
        for k, v in tags.items():
            all_tags.setdefault(k, v)
        out["conflicts"] += [{"package": fy, "key": list(map(str, k)), "values": v}
                             for k, v in conflicts]
        # D&A read from the report text: row holds [FY, FY-1]
        for row in dna_rows:
            for i, val in enumerate(row):
                yr = fy - i
                key = ("dna", yr, "duration")
                if key not in merged or fy >= merged[key][0]:
                    merged[key] = (fy, val * 1e6)
                    origin[key] = fy
                    out["manual_facts"]["FY%d-dna" % yr] = {
                        "value": val * 1e6, "method": "manual", "package": fy,
                        "locator": "Consolidated cash flow statement note, row "
                                   "'Depreciation and amortization' (displayed, not tagged)",
                    }

    for spec2 in a.dna_manual:
        yr, val = spec2.split("=")
        yri = int(yr)
        key = ("dna", yri, "duration")
        if key not in merged:
            merged[key] = (0, float(val) * 1e6)
            origin[key] = 2022  # read in the FY2022 package (comparative column)
            out["manual_facts"]["FY%d-dna" % yri] = {
                "value": float(val) * 1e6, "method": "manual", "package": None,
                "locator": a.dna_locator or
                           "cash flow note, row 'Depreciation and amortization' (div layout, "
                           "not a table); tied to the Adjusted EBITDA reconciliation",
            }

    for y in range(y0, y1 + 1):
        fy = f"FY{y}"
        rec = {"fy_start": f"{y}-01-01", "fy_end": f"{y}-12-31",
               "income_statement": {}, "balance_sheet": {}, "cash_flow": {}}
        for concept, (tag, section, flow) in filer_spec.items():
            pt = "duration" if flow else "instant"
            hit = merged.get((concept, y, pt))
            if hit:
                rec[section][concept] = hit[1]
                out["tags_used"].setdefault(concept, {})[fy] = tag
        d = merged.get(("dna", y, "duration"))
        if d:
            rec["cash_flow"]["dna"] = d[1]
            out["tags_used"].setdefault("dna", {})[fy] = "(text: cash flow note)"
        out["years"][fy] = rec
        for concept in list(rec["income_statement"]) + list(rec["balance_sheet"]) + \
                list(rec["cash_flow"]):
            pt = "instant" if concept in rec["balance_sheet"] else "duration"
            o = origin.get((concept, y, pt))
            if o:
                out["origin"][f"{fy}|{concept}"] = o

    json.dump(out, open(a.out, "w"), indent=1)
    for fy in years:
        r = out["years"][fy]
        print(fy, "rev", r["income_statement"].get("revenue"),
              "gp", r["income_statement"].get("gross_profit"),
              "op", r["income_statement"].get("operating_profit"),
              "ni", r["income_statement"].get("net_income"),
              "dna", r["cash_flow"].get("dna"),
              "assets", r["balance_sheet"].get("total_assets"),
              "equity", r["balance_sheet"].get("equity"),
              "cfo", r["cash_flow"].get("cfo"))
        missing = [c for c, (_, s, f) in filer_spec.items()
                   if c not in r["income_statement"] and c not in r["balance_sheet"]
                   and c not in r["cash_flow"]]
        if missing:
            print("   missing:", missing)
    print("conflicts:", len(out["conflicts"]))
    for c in out["conflicts"][:10]:
        print("  ", c)


if __name__ == "__main__":
    main()
