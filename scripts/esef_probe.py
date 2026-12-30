#!/usr/bin/env python3
"""Probe an ESEF iXBRL package before building a model from it.

Answers the questions that decide how a package is loaded:
  1. are the five primary statements tagged (anchor concepts present, and
     dimensioned facts for the statement of changes in equity)?
  2. is D&A tagged, or displayed in the cash-flow note only?
  3. what is the reporting currency (unit measure of the monetary facts)?
  4. how many ix:nonFraction facts, dimensionless vs dimensioned?
  5. size of the report file (download sanity check).

The probe never guesses: it prints tag names as observed in the filing so the
concept alias map is written from evidence, not from the taxonomy default.
Facts are collected with their contextRef/unitRef and resolved AFTER the pass:
a filer may put ix:header (contexts, units) at the end of the document.

Usage:
  python scripts/esef_probe.py path/to/report.xhtml [more.xhtml ...]
"""
import os
import sys
from collections import Counter

from lxml import etree

IX = "http://www.xbrl.org/2013/inlineXBRL"
XBRLI = "http://www.xbrl.org/2003/instance"
XBRLDI = "http://xbrl.org/2006/xbrldi"

ANCHORS = {
    "income_statement": ["Revenue", "CostOfSales", "GrossProfit",
                         "ProfitLossFromOperatingActivities", "ProfitLossBeforeTax",
                         "ProfitLoss"],
    "balance_sheet": ["Assets", "Liabilities", "Equity", "CashAndCashEquivalents",
                      "PropertyPlantAndEquipment"],
    "cash_flow": ["CashFlowsFromUsedInOperatingActivities",
                  "CashFlowsFromUsedInInvestingActivities",
                  "CashFlowsFromUsedInFinancingActivities",
                  "IncreaseDecreaseInCashAndCashEquivalentsBeforeEffectOfExchangeRateChanges"],
    "oci": ["ComprehensiveIncome", "OtherComprehensiveIncome",
            "ProfitLossOtherComprehensiveIncome"],
    "equity_statement": ["Equity", "IssuedCapital", "RetainedEarnings",
                         "TreasuryShares"],
}
DNA_HINTS = ("DepreciationAndAmortisation", "DepreciationDepletionAndAmortisation",
             "DepreciationAmortisationAndImpairmentLoss",
             "Depreciation", "Amortisation")
SOCIE_HINTS = ("IncreaseDecreaseThrough", "ComponentsOfEquity")


def local(name):
    return name.split(":", 1)[-1] if ":" in name else name


def probe(path):
    contexts, units = {}, {}
    raw = []          # (name, contextRef, unitRef)
    for _, el in etree.iterparse(path, events=("end",), huge_tree=True):
        tag = el.tag
        if tag == "{%s}context" % XBRLI:
            dims = 0
            for seg in el.iter():
                if seg.tag in ("{%s}explicitMember" % XBRLDI,
                               "{%s}typedMember" % XBRLDI):
                    dims += 1
            contexts[el.get("id")] = dims
            el.clear()
        elif tag == "{%s}unit" % XBRLI:
            ms = [m.text.strip() for m in el.findall("{%s}measure" % XBRLI) if m.text]
            units[el.get("id")] = ms
            el.clear()
        elif tag == "{%s}nonFraction" % IX:
            raw.append((el.get("name") or "", el.get("contextRef"), el.get("unitRef")))
            el.clear()

    n_dim = n_nodim = 0
    names, dna_names, currencies = Counter(), Counter(), Counter()
    socie_facts = 0
    for nm, cref, uref in raw:
        dims = contexts.get(cref, 0)
        ln = local(nm)
        if dims:
            n_dim += 1
            if any(h in ln for h in SOCIE_HINTS) or ln == "Equity":
                socie_facts += 1
        else:
            n_nodim += 1
            names[ln] += 1
        if any(h in ln for h in DNA_HINTS):
            dna_names[nm] += 1
        for m in units.get(uref, []):
            if m.lower().startswith("iso4217"):
                currencies[m.split(":")[-1].upper()] += 1
    return {
        "facts": len(raw), "dimensioned": n_dim, "dimensionless": n_nodim,
        "contexts": len(contexts), "dimensioned_contexts": sum(1 for d in contexts.values() if d),
        "currencies": currencies.most_common(4),
        "equity_rollforward_facts": socie_facts,
        "anchors": {k: [a for a in v if a in names] for k, v in ANCHORS.items()},
        "missing_anchors": {k: [a for a in v if a not in names]
                            for k, v in ANCHORS.items()},
        "dna_tags": dna_names.most_common(6),
        "unique_tags": len(names),
    }


def main():
    for p in sys.argv[1:]:
        r = probe(p)
        print("==", os.path.relpath(p))
        print("   size_mb %.1f  nonFraction %d  dimensionless %d  dimensioned %d  "
              "unique_tags %d  contexts %d (dimensioned %d)"
              % (os.path.getsize(p) / 1e6, r["facts"], r["dimensionless"],
                 r["dimensioned"], r["unique_tags"], r["contexts"],
                 r["dimensioned_contexts"]))
        print("   currencies:", r["currencies"])
        print("   statement anchors:",
              {k: "%d/%d" % (len(v), len(ANCHORS[k])) for k, v in r["anchors"].items()},
              "| equity statement facts (dimensioned):", r["equity_rollforward_facts"])
        for k, miss in r["missing_anchors"].items():
            if miss:
                print("      missing %s: %s" % (k, miss))
        print("   D&A tags:", r["dna_tags"] or "NONE (not tagged)")


if __name__ == "__main__":
    main()
