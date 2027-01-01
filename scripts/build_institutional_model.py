#!/usr/bin/env python3
"""Build the institutional driver-tree model v2 (Quatremille look) for one FCFF name.

Reads the v1 ledger (facts + market inputs), writes a styled workbook with a
driver tree (revenue growth, cost-line ratios, D&A, capex, NWC, tax), scenarios,
DCF with reverse DCF, multiples cross-check, consensus and peers; recalculates it
with LibreOffice and writes a layout manifest for the loader.

Usage: python scripts/build_institutional_model.py --ticker NVDA
"""
import argparse
import json
import os
import re
import sqlite3
import subprocess
import sys

import openpyxl
from openpyxl.utils import get_column_letter as L

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import quatremille_style as qs
from institutional_specs import (SPECS, CONSENSUS, PEERS, CONSENSUS_SOURCE,
                                 PEERS_SOURCE, scenario_params)

ROOT = "/root/.hermes/profiles/thesis/workspace"
HC = ["C", "D", "E", "F", "G"]
FC = ["I", "J", "K", "L", "M"]


def dbpath(t):
    return f"{ROOT}/goldset/{t}/{t.lower()}_book.db"


def load_db(con, spec, ticker):
    def fact(concept, year):
        r = con.execute(
            "SELECT value, unit FROM fact WHERE concept_id=? AND fact_id LIKE ? "
            "LIMIT 1", (concept, f"%FY{year}-%")).fetchone()
        if r is None:
            r = con.execute(
                "SELECT value, unit FROM fact WHERE concept_id=? AND period_end LIKE ? "
                "LIMIT 1", (concept, f"{year}-%")).fetchone()
        return r

    def num(concept, year, per_share=False):
        r = fact(concept, year)
        if r is None:
            return None
        v, u = r
        if per_share:
            return float(v)
        if u in ("USD", "EUR", "CNY", "HKD"):
            return float(v) / 1e6
        return float(v)

    years = [int(r[0]) for r in con.execute(
        "SELECT DISTINCT substr(period_end,1,4) FROM fact WHERE concept_id='revenue' "
        "AND fact_id LIKE '%FY%' AND period_type='duration' ORDER BY 1")]
    hist = years[-5:]

    rev = {}
    for c, lab in spec["rev_lines"]:
        rev[c] = [num(c, y) or 0.0 for y in hist]
    rev_tot = [sum(rev[c][i] for c, _ in spec["rev_lines"]) for i in range(len(hist))]
    opex = {}
    for c, lab in spec["opex_lines"]:
        opex[c] = [num(c, y) or 0.0 for y in hist]
    dna = [num(spec["dna"], y) or 0.0 for y in hist]
    capex = [sum(num(c, y) or 0.0 for c in spec["capex"]) for y in hist]
    ebit_rep = [num(spec["ebit"], y) for y in hist] if spec.get("ebit") else None
    tax = [num(spec["tax"], y) or 0.0 for y in hist]
    ni = [num(spec["ni"], y) or 0.0 for y in hist]
    eps = [num(spec["eps"], y, per_share=True) for y in hist]
    # pretax for the tax rate
    pretax = []
    for y in hist:
        v = num("profit_before_tax", y)
        if v is None:
            idx = hist.index(y)
            v = ni[idx] + tax[idx]
        pretax.append(v)
    tax_rate_hist = [tax[i] / pretax[i] if pretax[i] else 0.0 for i in range(len(hist))]
    bs = {}
    for c, lab in spec["bs"]:
        bs[c] = [num(c, y) or 0.0 for y in hist]
    ar, inv, ap = spec["nwc"]
    nwc = [ (num(ar, y) or 0.0) + (num(inv, y) or 0.0) - (num(ap, y) or 0.0) for y in hist]

    a = {r[0]: r[1] for r in con.execute(
        "SELECT concept_id, value FROM assumption WHERE from_year IS NULL")}
    val = {r[0]: r[1] for r in con.execute(
        "SELECT metric, value FROM valuation WHERE scenario_id IN (SELECT scenario_id FROM scenario WHERE code='base')")}
    # shares
    kind, key = spec["shares"]
    if kind == "fact":
        r = con.execute("SELECT value FROM fact WHERE concept_id=? AND fact_id LIKE '%FY%' "
                        "ORDER BY period_end DESC LIMIT 1", (key,)).fetchone()
        shares = float(r[0]) / 1e6
    else:
        shares = float(a[key])
    net_debt = val.get("net_debt", a.get("net_debt", 0.0)) or 0.0
    minority = val.get("minority_interest", a.get("minority_interest", 0.0)) or 0.0
    wacc_inputs = dict(
        rf=a.get("risk_free_rate", 0.0), erp=a.get("erp", 0.042), beta=a.get("beta", 1.0),
        kd=a.get("cost_of_debt", 0.04), kd_at=a.get("cost_of_debt_after_tax", 0.03),
        we=a.get("equity_weight", 1.0), wd=a.get("debt_weight", 0.0),
        ke=a.get("cost_of_equity", 0.08), wacc=a.get("wacc", 0.08),
        g=a.get("terminal_growth", 0.02), price=a.get("price", 0.0),
        shares=shares, net_debt=net_debt, minority=minority)
    return dict(hist=hist, rev=rev, rev_tot=rev_tot, opex=opex, dna=dna, capex=capex,
                ebit_rep=ebit_rep, tax=tax, ni=ni, eps=eps, tax_rate_hist=tax_rate_hist,
                bs=bs, nwc=nwc, wacc=wacc_inputs)


def med(xs):
    xs = sorted(x for x in xs if x is not None)
    if not xs:
        return 0.0
    n = len(xs)
    return xs[n // 2] if n % 2 else 0.5 * (xs[n // 2 - 1] + xs[n // 2])


def build_one(ticker):
    spec = SPECS[ticker]
    con = sqlite3.connect(dbpath(ticker))
    H = load_db(con, spec, ticker)
    con.close()
    hist = H["hist"]
    nh = len(hist)
    fc_years = [hist[-1] + i for i in range(1, 6)]
    w = H["wacc"]
    cons = CONSENSUS[ticker]
    peers = PEERS[ticker]
    sp = scenario_params()

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    manifest = {"ticker": ticker, "model_id": spec["model_id"], "currency": spec["currency"],
                "name": spec["name"], "hist_years": hist, "fc_years": fc_years,
                "bindings": [], "new_concepts": [], "consensus": [], "assumptions": [],
                "estimates": [], "valuations": []}
    # history alignment: last year in G
    hcols = HC[5 - nh:]
    colmap_h = dict(zip(hist, hcols))

    def hrange():
        return f"{hcols[0]}"

    # quick defaults
    last = nh - 1
    opex_ratio_last = {c: (H["opex"][c][last] / H["rev_tot"][last]) for c, _ in spec["opex_lines"]}
    dna_ratio_last = H["dna"][last] / H["rev_tot"][last]
    capex_ratio_last = H["capex"][last] / H["rev_tot"][last]
    nwc_ratio_last = H["nwc"][last] / H["rev_tot"][last]
    # residual (core EBIT basis: residual cost = core - reported)
    if H["ebit_rep"] is not None:
        core = [H["rev_tot"][i] - sum(H["opex"][c][i] for c, _ in spec["opex_lines"])
                - (0.0 if spec["dna_in_opex"] else H["dna"][i]) for i in range(nh)]
        residual_hist = [core[i] - H["ebit_rep"][i] for i in range(nh)]
        res_ratio_hist = [residual_hist[i] / H["rev_tot"][i] for i in range(nh)]
        res_ratio_fc = med(res_ratio_hist)
    else:
        core = [None] * nh
        residual_hist = None
        res_ratio_fc = 0.0
    tax_hist = [t for t in H["tax_rate_hist"] if 0.0 <= t <= 0.5]
    tax_fc = spec.get("tax_override") or min(0.35, max(0.10, med(tax_hist)))
    g1 = cons["rev_growth"]
    gn = w["g"]
    gpath = [g1 + (gn - g1) * i / 4.0 for i in range(5)]

    # ---------------- Read me ----------------
    ws = wb.create_sheet("Read me")
    r0 = qs.setup(ws, f"Read me - {spec['name']} institutional driver-tree model", 12)
    lines = [
        f"{spec['name']} ({ticker}). Institutional driver-tree model, version 2 of the book model.",
        "",
        "History: FY" + "-FY".join(str(hist[0]) + "..." + str(hist[-1])).strip("-") if False else
        f"History: FY{hist[0]}-FY{hist[-1]} from the company's filings already loaded in the book.",
        f"Forecast: FY{fc_years[0]}E-FY{fc_years[-1]}E driven by revenue growth (street year 1, linear "
        f"fade to the terminal rate), cost-line ratios, D&A, capex, working capital and tax.",
        "",
        "Sheets: P&L, Balance Sheet, Drivers (history ratios), Forecasts (drivers), Build "
        "(driver tree to FCFF), Scenarios (bear/base/bull valued), DCF (value and reverse DCF), "
        "Multiples (market, DCF-implied and peer cross-check), Consensus, Peers.",
        "",
        f"Convention: market inputs frozen on the 29 December 2026 book snapshot; WACC {w['wacc']*100:.2f} pct "
        f"and terminal growth {gn*100:.1f} pct unchanged from version 1; mid-year discounting (exponents 0.5 to 4.5).",
        "What the price implies: the DCF sheet solves the perpetual growth the market price pays for the base case.",
        "Styling: Quatremille exhibit charte (30 Dec 2026).",
    ]
    rr = r0 + 1
    for t in lines:
        c = ws.cell(rr, 2, t)
        c.font = qs.F_BODY
        ws.row_dimensions[rr].height = 14.25
        rr += 1
    qs.finish(ws, 12, rr)

    # ---------------- P&L ----------------
    ws = wb.create_sheet("P&L")
    qs.setup(ws, f"Exhibit 2: {spec['name']} - Income statement", 13, tab_color=qs.TAB_SUPPORT)
    hdr = ["Income statement (" + spec["currency"] + " m)"] + [y for y in hist] + [None] \
        + [y for y in fc_years]
    # band: B label, C..G hist years, I..M forecast years
    qs.band(ws, 4, 2, 7, [hdr[0]] + [None] * 4)
    for i, y in enumerate(hist):
        cell = ws[f"{colmap_h[y]}4"]
        cell.value = y
        cell.number_format = qs.YEAR_A
    # forecast columns empty on the P&L (history only) -> leave band uniform
    r = 5
    qs.section(ws, r, 2, 13, "Revenue"); r += 1
    rev_rows = {}
    for c, lab in spec["rev_lines"]:
        qs.put(ws, f"B{r}", lab, "text")
        for i, y in enumerate(hist):
            col = colmap_h[y]
            qs.put(ws, f"{col}{r}", H["rev"][c][i], "input", qs.MONEY)
        rev_rows[c] = r
        manifest["bindings"].append(dict(concept=c, role="history", sheet="P&L",
                                         cell=f"{hcols[0]}{r}:{hcols[-1]}{r}", label_cell=None,
                                         label=lab, formula_cell=None,
                                         axis=f"cols {hcols[0]}-{hcols[-1]} = FY{hist[0]}-FY{hist[-1]}"))
        r += 1
    rev_tot_row = r
    qs.put(ws, f"B{r}", "Total revenue", "total")
    for i, y in enumerate(hist):
        col = colmap_h[y]
        f = "=" + "+".join(f"{col}{rev_rows[c]}" for c, _ in spec["rev_lines"])
        qs.put(ws, f"{col}{r}", f, "total", qs.MONEY)
    manifest["bindings"].append(dict(concept="revenue", role="history", sheet="P&L",
                                     cell=f"{hcols[0]}{r}:{hcols[-1]}{r}", label_cell=None,
                                     label="Total revenue", formula_cell=f"{hcols[0]}{r}",
                                     axis=f"cols {hcols[0]}-{hcols[-1]} = FY{hist[0]}-FY{hist[-1]}"))
    r += 1
    qs.section(ws, r, 2, 13, "Operating costs"); r += 1
    opex_rows = {}
    for c, lab in spec["opex_lines"]:
        qs.put(ws, f"B{r}", lab, "text")
        for i, y in enumerate(hist):
            col = colmap_h[y]
            qs.put(ws, f"{col}{r}", H["opex"][c][i], "input", qs.MONEY)
        opex_rows[c] = r
        manifest["bindings"].append(dict(concept=c, role="history", sheet="P&L",
                                         cell=f"{hcols[0]}{r}:{hcols[-1]}{r}", label_cell=None,
                                         label=lab, formula_cell=None,
                                         axis=f"cols {hcols[0]}-{hcols[-1]} = FY{hist[0]}-FY{hist[-1]}"))
        r += 1
    dna_row = r
    qs.put(ws, f"B{r}", "Depreciation and amortization (memo, add-back)", "ratio")
    for i, y in enumerate(hist):
        col = colmap_h[y]
        qs.put(ws, f"{col}{r}", H["dna"][i], "input", qs.MONEY, italic=True)
    manifest["bindings"].append(dict(concept="dna", role="history", sheet="P&L",
                                     cell=f"{hcols[0]}{r}:{hcols[-1]}{r}", label_cell=None,
                                     label="Depreciation and amortization", formula_cell=None,
                                     axis=f"cols {hcols[0]}-{hcols[-1]} = FY{hist[0]}-FY{hist[-1]}"))
    r += 1
    if not spec["dna_in_opex"]:
        # D&A is a cost line in the by-nature statement: subtract it in the core EBIT
        pass
    # core EBIT
    ebit_row = r
    qs.put(ws, f"B{r}", "EBIT (core, before other operating items)", "total")
    for i, y in enumerate(hist):
        col = colmap_h[y]
        terms = [f"{col}{opex_rows[cc]}" for cc, _ in spec["opex_lines"]] + (
            [f"{col}{dna_row}"] if not spec["dna_in_opex"] else [])
        qs.put(ws, f"{col}{r}", f"={col}{rev_tot_row}-" + "-".join(terms), "total", qs.MONEY)
    manifest["bindings"].append(dict(concept="ebit", role="history", sheet="P&L",
                                     cell=f"{hcols[0]}{r}:{hcols[-1]}{r}", label_cell=None,
                                     label="EBIT (core)", formula_cell=f"{hcols[0]}{r}",
                                     axis=f"cols {hcols[0]}-{hcols[-1]} = FY{hist[0]}-FY{hist[-1]}"))
    r += 1
    if H["ebit_rep"] is not None:
        rep_row = r
        qs.put(ws, f"B{r}", "Reported operating income", "text")
        for i, y in enumerate(hist):
            col = colmap_h[y]
            qs.put(ws, f"{col}{r}", H["ebit_rep"][i], "input", qs.MONEY)
        manifest["bindings"].append(dict(concept="operating_income", role="history", sheet="P&L",
                                         cell=f"{hcols[0]}{r}:{hcols[-1]}{r}", label_cell=None,
                                         label="Reported operating income", formula_cell=None,
                                         axis=f"cols {hcols[0]}-{hcols[-1]} = FY{hist[0]}-FY{hist[-1]}"))
        r += 1
        other_row = r
        qs.put(ws, f"B{r}", "Other operating income/(expense), net (residual)", "ratio")
        for i, y in enumerate(hist):
            col = colmap_h[y]
            qs.put(ws, f"{col}{r}", f"={col}{ebit_row}-{col}{rep_row}", "ratio", qs.MONEY, italic=True)
        manifest["bindings"].append(dict(concept="other_operating_net", role="history", sheet="P&L",
                                         cell=f"{hcols[0]}{r}:{hcols[-1]}{r}", label_cell=None,
                                         label="Other operating income/(expense), net", formula_cell=f"{hcols[0]}{r}",
                                         axis=f"cols {hcols[0]}-{hcols[-1]} = FY{hist[0]}-FY{hist[-1]}"))
        manifest["new_concepts"].append(dict(
            concept_id="other_operating_net", label="Other operating income/(expense), net",
            domain="model", unit_type="currency", sign_convention="positive_outflow"))
        r += 1
    qs.section(ws, r, 2, 13, "Below EBIT"); r += 1
    tax_row = r
    qs.put(ws, f"B{r}", "Income tax expense", "text")
    for i, y in enumerate(hist):
        qs.put(ws, f"{colmap_h[y]}{r}", H["tax"][i], "input", qs.MONEY)
    manifest["bindings"].append(dict(concept="income_tax", role="history", sheet="P&L",
                                     cell=f"{hcols[0]}{r}:{hcols[-1]}{r}", label_cell=None,
                                     label="Income tax expense", formula_cell=None,
                                     axis=f"cols {hcols[0]}-{hcols[-1]} = FY{hist[0]}-FY{hist[-1]}"))
    r += 1
    qs.put(ws, f"B{r}", "Net income", "total")
    for i, y in enumerate(hist):
        qs.put(ws, f"{colmap_h[y]}{r}", H["ni"][i], "input", qs.MONEY)
    manifest["bindings"].append(dict(concept="net_income", role="history", sheet="P&L",
                                     cell=f"{hcols[0]}{r}:{hcols[-1]}{r}", label_cell=None,
                                     label="Net income", formula_cell=None,
                                     axis=f"cols {hcols[0]}-{hcols[-1]} = FY{hist[0]}-FY{hist[-1]}"))
    r += 1
    eps_row = r
    qs.put(ws, f"B{r}", "Diluted EPS", "text")
    for i, y in enumerate(hist):
        if H["eps"][i] is not None:
            qs.put(ws, f"{colmap_h[y]}{r}", H["eps"][i], "input", qs.EPS)
    manifest["bindings"].append(dict(concept="diluted_eps" if any(
        con_c == "diluted_eps" for con_c in [spec["eps"]]) else "eps_diluted",
        role="history", sheet="P&L", cell=f"{hcols[0]}{r}:{hcols[-1]}{r}", label_cell=None,
        label="Diluted EPS", formula_cell=None,
        axis=f"cols {hcols[0]}-{hcols[-1]} = FY{hist[0]}-FY{hist[-1]}"))
    r += 1
    qs.put(ws, f"B{r}", "Diluted shares (m)", "text")
    for i, y in enumerate(hist):
        qs.put(ws, f"{colmap_h[y]}{r}", w["shares"], "input", qs.SHARES)
    r += 2
    qs.source(ws, r, 13, f"Source: company filings FY{hist[0]}-FY{hist[-1]} (book facts layer); "
                          "Quatremille estimates.")
    qs.finish(ws, 13, r)

    # ---------------- Balance Sheet ----------------
    ws = wb.create_sheet("Balance Sheet")
    qs.setup(ws, f"Exhibit 3: {spec['name']} - Balance sheet", 13, tab_color=qs.TAB_SUPPORT)
    qs.band(ws, 4, 2, 7, [f"Balance sheet ({spec['currency']} m)"] + [None] * 4)
    for y in hist:
        ws[f"{colmap_h[y]}4"].value = y
        ws[f"{colmap_h[y]}4"].number_format = qs.YEAR_A
    r = 5
    bs_rows = {}
    for c, lab in spec["bs"]:
        qs.put(ws, f"B{r}", lab, "text")
        for i, y in enumerate(hist):
            qs.put(ws, f"{colmap_h[y]}{r}", H["bs"][c][i], "input", qs.MONEY)
        bs_rows[c] = r
        manifest["bindings"].append(dict(concept=c, role="history", sheet="Balance Sheet",
                                         cell=f"{hcols[0]}{r}:{hcols[-1]}{r}", label_cell=None,
                                         label=lab, formula_cell=None,
                                         axis=f"cols {hcols[0]}-{hcols[-1]} = FY{hist[0]}-FY{hist[-1]}"))
        r += 1
    qs.section(ws, r, 2, 13, "Derived"); r += 1
    nwc_row = r
    ar_c, inv_c, ap_c = spec["nwc"]
    qs.put(ws, f"B{nwc_row}", "Net working capital (receivables + inventory - payables)", "total")
    for i, y in enumerate(hist):
        col = colmap_h[y]
        qs.put(ws, f"{col}{nwc_row}", f"={col}{bs_rows[ar_c]}+{col}{bs_rows[inv_c]}-{col}{bs_rows[ap_c]}",
               "total", qs.MONEY)
    manifest["bindings"].append(dict(concept="nwc", role="history", sheet="Balance Sheet",
                                     cell=f"{hcols[0]}{nwc_row}:{hcols[-1]}{nwc_row}", label_cell=None,
                                     label="Net working capital", formula_cell=f"{hcols[0]}{nwc_row}",
                                     axis=f"cols {hcols[0]}-{hcols[-1]} = FY{hist[0]}-FY{hist[-1]}"))
    r += 1
    qs.put(ws, f"B{r}", "Net working capital % of revenue", "ratio")
    for i, y in enumerate(hist):
        col = colmap_h[y]
        qs.put(ws, f"{col}{r}", f"={col}{nwc_row}/'P&L'!{col}{rev_tot_row}", "ratio", qs.PCT1, italic=True)
    r += 1
    nd_row = r
    qs.put(ws, f"B{r}", "Net debt (book snapshot, input)", "text")
    for i, y in enumerate(hist):
        pass
    qs.put(ws, f"{hcols[-1]}{r}", w["net_debt"], "input", qs.MONEY)
    r += 1
    qs.put(ws, f"B{r}", "Minority interest (book snapshot, input)", "text")
    qs.put(ws, f"{hcols[-1]}{r}", w["minority"], "input", qs.MONEY)
    r += 2
    qs.source(ws, r, 13, f"Source: company filings FY{hist[0]}-FY{hist[-1]}; net debt and minorities "
                          "from the book model snapshot (29 Dec 2026).")
    qs.finish(ws, 13, r)

    # ---------------- Drivers (history ratios) ----------------
    ws = wb.create_sheet("Drivers")
    qs.setup(ws, f"Exhibit 4: {spec['name']} - Historical drivers", 13, tab_color=qs.TAB_SUPPORT)
    qs.band(ws, 4, 2, 7, ["Historical driver"] + [None] * 4)
    for y in hist:
        ws[f"{colmap_h[y]}4"].value = y
        ws[f"{colmap_h[y]}4"].number_format = qs.YEAR_A
    r = 5
    qs.put(ws, f"B{r}", "Revenue growth", "ratio")
    for i, y in enumerate(hist):
        if i == 0:
            continue
        col = colmap_h[y]
        prev = hcols[hcols.index(col) - 1]
        qs.put(ws, f"{col}{r}", f"={col}{rev_tot_row}/'P&L'!{prev}{rev_tot_row}-1", "ratio", qs.PCT1, italic=True)
    r += 1
    for c, lab in spec["opex_lines"]:
        qs.put(ws, f"B{r}", f"{lab} % of revenue", "ratio")
        for i, y in enumerate(hist):
            col = colmap_h[y]
            qs.put(ws, f"{col}{r}", f"='P&L'!{col}{opex_rows[c]}/'P&L'!{col}{rev_tot_row}", "ratio", qs.PCT1, italic=True)
        r += 1
    for lab, prow, kind in [("Depreciation and amortization % of revenue", dna_row, None),
                            ("Capital expenditure % of revenue", None, "capex"),
                            ("Net working capital % of revenue", nwc_row, None)]:
        qs.put(ws, f"B{r}", lab, "ratio")
        for i, y in enumerate(hist):
            col = colmap_h[y]
            if prow is not None:
                qs.put(ws, f"{col}{r}", f"='P&L'!{col}{prow}/'P&L'!{col}{rev_tot_row}", "ratio", qs.PCT1, italic=True)
            elif kind == "capex":
                conc = "+".join(f"'P&L'!{col}{opex_rows[c]}" for c in [])  # not used
                qs.put(ws, f"{col}{r}", H["capex"][i] / H["rev_tot"][i], "input", qs.PCT1, italic=True)
            else:
                qs.put(ws, f"{col}{r}", f"='Balance Sheet'!{col}{nwc_row}/'P&L'!{col}{rev_tot_row}", "ratio", qs.PCT1, italic=True)
        r += 1
    qs.put(ws, f"B{r}", "Effective tax rate", "ratio")
    for i, y in enumerate(hist):
        col = colmap_h[y]
        qs.put(ws, f"{col}{r}", H["tax_rate_hist"][i], "input", qs.PCT1, italic=True)
    r += 2
    qs.source(ws, r, 13, "Source: company filings; ratios computed on the P&L and balance-sheet tabs.")
    qs.finish(ws, 13, r)

    # ---------------- Forecasts (drivers) ----------------
    ws = wb.create_sheet("Forecasts")
    qs.setup(ws, f"Exhibit 5: {spec['name']} - Forecast drivers", 15, tab_color=qs.TAB_SUPPORT)
    qs.band(ws, 4, 2, 13, ["Driver"] + fc_years)
    for i, y in enumerate(fc_years):
        ws[f"{FC[i]}4"].number_format = qs.YEAR_E
    ws["O4"].value = "Basis / source"
    ws["O4"].fill = qs.NAVY_FILL; ws["O4"].font = qs.F_BAND
    ws.column_dimensions["O"].width = 52
    r = 5
    drv = {}
    fnotes = {}

    def frow(key, label, values, fmt, note, kind="input", is_formula=False):
        nonlocal r
        qs.put(ws, f"B{r}", label, "text")
        for i, v in enumerate(values):
            qs.put(ws, f"{FC[i]}{r}", v, "input" if kind == "input" else "formula", fmt,
                   italic=fmt.startswith("0.") and fmt.endswith("%"))
        qs.put(ws, f"O{r}", note, "text")
        ws[f"O{r}"].font = qs.F_BODY
        drv[key] = r
        fnotes[key] = note
        manifest["bindings"].append(dict(concept=key, role="assumption", sheet="Forecasts",
                                         cell=f"I{r}:M{r}", label_cell=None, label=label,
                                         formula_cell=f"I{r}" if is_formula else None,
                                         axis=f"cols I-M = FY{fc_years[0]}E-FY{fc_years[-1]}E"))
        r += 1
        return r - 1

    g1_note = (f"street year-1 growth {g1*100:.1f} pct ({CONSENSUS_SOURCE}), linear fade to the "
               f"terminal rate {gn*100:.1f} pct")
    frow("revenue_growth", "Revenue growth", gpath, qs.PCT1, g1_note)
    # optional mid-cycle margin target (cyclicals): scale every cost ratio by one factor
    mt = spec.get("margin_target")
    if mt is not None:
        res_r = res_ratio_fc if H["ebit_rep"] is not None else 0.0
        sum_op = sum(opex_ratio_last[c] for c, _ in spec["opex_lines"])
        margin_last = 1.0 - sum_op - res_r
        k_scale = (1.0 - res_r - mt) / (1.0 - res_r - margin_last)
    else:
        k_scale = 1.0
    for c, lab in spec["opex_lines"]:
        key = f"{c}_pct_revenue"
        v_ratio = opex_ratio_last[c] * k_scale
        note = (f"FY{hist[-1]} ratio held" if mt is None else
                f"scaled to a mid-cycle EBIT margin of {mt*100:.1f} pct (median of the history)")
        frow(key, f"{lab} % of revenue", [v_ratio] * 5, qs.PCT1, note)
        manifest["new_concepts"].append(dict(concept_id=key, label=f"{lab} % of revenue",
                                             domain="driver", unit_type="ratio",
                                             sign_convention=None))
    if residual_hist:
        frow("other_operating_net_pct_revenue", "Other operating income/(expense), net % of revenue",
             [res_ratio_fc] * 5, qs.PCT1, f"median FY{hist[0]}-FY{hist[-1]} ratio")
        manifest["new_concepts"].append(dict(concept_id="other_operating_net_pct_revenue",
                                             label="Other operating income/(expense), net % of revenue",
                                             domain="driver", unit_type="ratio", sign_convention=None))
    frow("dna_pct_revenue", "Depreciation and amortization % of revenue", [dna_ratio_last] * 5,
         qs.PCT1, f"FY{hist[-1]} ratio held")
    frow("capex_pct_revenue", "Capital expenditure % of revenue", [capex_ratio_last] * 5,
         qs.PCT1, f"FY{hist[-1]} ratio held")
    frow("nwc_pct_revenue", "Net working capital % of revenue", [nwc_ratio_last] * 5,
         qs.PCT1, f"FY{hist[-1]} ratio held")
    r_tax = frow("tax_rate", "Effective tax rate", [tax_fc] * 5, qs.PCT1,
                 "median effective rate" + (" (analyst override)" if spec.get("tax_override") else ""))
    r += 1
    qs.source(ws, r, 15, "Source: company filings, street consensus proxy read 30 Dec 2026, "
                         "Quatremille estimates.")
    qs.finish(ws, 15, r)
    fdrv = drv

    # ---------------- Build ----------------
    ws = wb.create_sheet("Build")
    ws.sheet_properties.tabColor = qs.TAB_BASE
    qs.setup(ws, f"Exhibit 6: {spec['name']} - Driver build to free cash flow", 13, tab_color=qs.TAB_BASE)
    qs.band(ws, 4, 2, 13, ["Line (" + spec["currency"] + " m)"] + fc_years)
    for i, y in enumerate(fc_years):
        ws[f"{FC[i]}4"].number_format = qs.YEAR_E
    r = 5
    qs.section(ws, r, 2, 13, "Revenue"); r += 1
    line_rows = {}
    tot_row = r
    qs.put(ws, f"B{r}", "Total revenue", "total")
    for i in range(5):
        col = FC[i]; prev = f"'P&L'!{hcols[-1]}{rev_tot_row}" if i == 0 else f"{FC[i-1]}{r}"
        qs.put(ws, f"{col}{r}", f"={prev}*(1+Forecasts!{col}{fdrv['revenue_growth']})", "total", qs.MONEY)
    manifest["bindings"].append(dict(concept="revenue", role="forecast", sheet="Build",
                                     cell="I%d:M%d" % (r, r), label_cell=None, label="Total revenue",
                                     formula_cell=f"I{r}",
                                     axis=f"cols I-M = FY{fc_years[0]}E-FY{fc_years[-1]}E"))
    r += 1
    for c, lab in spec["rev_lines"]:
        qs.put(ws, f"B{r}", lab, "text")
        for i in range(5):
            col = FC[i]
            share = f"'P&L'!{colmap_h[hist[-1]]}{rev_rows[c]}/'P&L'!{colmap_h[hist[-1]]}{rev_tot_row}"
            qs.put(ws, f"{col}{r}", f"={col}{tot_row}*{share}", "formula", qs.MONEY)
        line_rows[c] = r
        r += 1
    qs.section(ws, r, 2, 13, "Operating costs"); r += 1
    op_rows = {}
    for c, lab in spec["opex_lines"]:
        qs.put(ws, f"B{r}", lab, "text")
        for i in range(5):
            col = FC[i]
            qs.put(ws, f"{col}{r}", f"={col}{tot_row}*Forecasts!{col}{fdrv[c + '_pct_revenue']}",
                   "formula", qs.MONEY)
        op_rows[c] = r
        r += 1
    if residual_hist:
        other_fc_row = r
        qs.put(ws, f"B{r}", "Other operating income/(expense), net", "text")
        for i in range(5):
            col = FC[i]
            qs.put(ws, f"{col}{r}", f"={col}{tot_row}*Forecasts!{col}{fdrv['other_operating_net_pct_revenue']}",
                   "formula", qs.MONEY)
        r += 1
    ebit_fc_row = r
    qs.put(ws, f"B{r}", "EBIT", "total")
    terms = [f"{col}{op_rows[c]}" for c, _ in spec["opex_lines"]]
    for i in range(5):
        col = FC[i]
        extra = [f"Forecasts!{col}{fdrv['dna_pct_revenue']}*{col}{tot_row}"] if not spec["dna_in_opex"] else []
        if residual_hist:
            extra = extra + [f"{col}{other_fc_row}"]
        expr = f"={col}{tot_row}-" + "-".join([f"{col}{op_rows[c]}" for c, _ in spec["opex_lines"]] + extra)
        qs.put(ws, f"{col}{r}", expr, "total", qs.MONEY)
    manifest["bindings"].append(dict(concept="ebit", role="forecast", sheet="Build",
                                     cell="I%d:M%d" % (r, r), label_cell=None, label="EBIT",
                                     formula_cell=f"I{r}",
                                     axis=f"cols I-M = FY{fc_years[0]}E-FY{fc_years[-1]}E"))
    r += 1
    tax_fc_row = r
    qs.put(ws, f"B{r}", "Tax on EBIT", "text")
    for i in range(5):
        col = FC[i]
        qs.put(ws, f"{col}{r}", f"=MAX(0,{col}{ebit_fc_row})*Forecasts!{col}{fdrv['tax_rate']}", "formula", qs.MONEY)
    r += 1
    nopat_row = r
    qs.put(ws, f"B{r}", "NOPAT", "total")
    for i in range(5):
        col = FC[i]
        qs.put(ws, f"{col}{r}", f"={col}{ebit_fc_row}-{col}{tax_fc_row}", "total", qs.MONEY)
    manifest["bindings"].append(dict(concept="nopat", role="forecast", sheet="Build",
                                     cell="I%d:M%d" % (r, r), label_cell=None, label="NOPAT",
                                     formula_cell=f"I{r}",
                                     axis=f"cols I-M = FY{fc_years[0]}E-FY{fc_years[-1]}E"))
    r += 1
    dna_fc_row = r
    qs.put(ws, f"B{r}", "Depreciation and amortization", "text")
    for i in range(5):
        col = FC[i]
        qs.put(ws, f"{col}{r}", f"={col}{tot_row}*Forecasts!{col}{fdrv['dna_pct_revenue']}", "formula", qs.MONEY)
    manifest["bindings"].append(dict(concept="dna", role="forecast", sheet="Build",
                                     cell="I%d:M%d" % (r, r), label_cell=None, label="Depreciation and amortization",
                                     formula_cell=f"I{r}",
                                     axis=f"cols I-M = FY{fc_years[0]}E-FY{fc_years[-1]}E"))
    r += 1
    capex_fc_row = r
    qs.put(ws, f"B{r}", "Capital expenditure", "text")
    for i in range(5):
        col = FC[i]
        qs.put(ws, f"{col}{r}", f"={col}{tot_row}*Forecasts!{col}{fdrv['capex_pct_revenue']}", "formula", qs.MONEY)
    manifest["bindings"].append(dict(concept="capex", role="forecast", sheet="Build",
                                     cell="I%d:M%d" % (r, r), label_cell=None, label="Capital expenditure",
                                     formula_cell=f"I{r}",
                                     axis=f"cols I-M = FY{fc_years[0]}E-FY{fc_years[-1]}E"))
    r += 1
    nwc_fc_row = r
    qs.put(ws, f"B{r}", "Net working capital", "text")
    for i in range(5):
        col = FC[i]
        qs.put(ws, f"{col}{r}", f"={col}{tot_row}*Forecasts!{col}{fdrv['nwc_pct_revenue']}", "formula", qs.MONEY)
    manifest["bindings"].append(dict(concept="nwc", role="forecast", sheet="Build",
                                     cell="I%d:M%d" % (r, r), label_cell=None, label="Net working capital",
                                     formula_cell=f"I{r}",
                                     axis=f"cols I-M = FY{fc_years[0]}E-FY{fc_years[-1]}E"))
    r += 1
    dnwc_row = r
    qs.put(ws, f"B{r}", "Change in net working capital", "text")
    for i in range(5):
        col = FC[i]
        prev = f"'Balance Sheet'!{hcols[-1]}{nwc_row}" if i == 0 else f"{FC[i-1]}{nwc_fc_row}"
        qs.put(ws, f"{col}{r}", f"={col}{nwc_fc_row}-{prev}", "formula", qs.MONEY)
    manifest["bindings"].append(dict(concept="change_nwc", role="forecast", sheet="Build",
                                     cell="I%d:M%d" % (r, r), label_cell=None,
                                     label="Change in net working capital", formula_cell=f"I{r}",
                                     axis=f"cols I-M = FY{fc_years[0]}E-FY{fc_years[-1]}E"))
    r += 1
    fcff_row = r
    qs.put(ws, f"B{r}", "Free cash flow to the firm", "total")
    for i in range(5):
        col = FC[i]
        qs.put(ws, f"{col}{r}", f"={col}{nopat_row}+{col}{dna_fc_row}-{col}{capex_fc_row}-{col}{dnwc_row}",
               "total", qs.MONEY)
    manifest["bindings"].append(dict(concept="fcff", role="forecast", sheet="Build",
                                     cell="I%d:M%d" % (r, r), label_cell=None,
                                     label="Free cash flow to the firm", formula_cell=f"I{r}",
                                     axis=f"cols I-M = FY{fc_years[0]}E-FY{fc_years[-1]}E"))
    r += 2
    qs.source(ws, r, 13, "Source: company filings, Quatremille estimates. Mid-year discounting in the DCF.")
    qs.finish(ws, 13, r)
    build_rows = dict(tot=tot_row, ebit=ebit_fc_row, nopat=nopat_row, dna=dna_fc_row,
                      capex=capex_fc_row, nwc=nwc_fc_row, dnwc=dnwc_row, fcff=fcff_row,
                      tax=tax_fc_row)

    # ---------------- DCF ----------------
    ws = wb.create_sheet("DCF")
    ws.sheet_properties.tabColor = qs.TAB_BASE
    qs.setup(ws, f"Exhibit 7: {spec['name']} - Discounted cash flow and reverse DCF", 13,
             tab_color=qs.TAB_BASE)
    qs.band(ws, 4, 2, 4, ["Cost of capital", "Value", "Basis"])
    rows_cap = [
        ("risk_free_rate", "Risk-free rate", w["rf"], qs.PCT2, "input",
         "10Y in the cash-flow currency, 29 Dec 2026 snapshot; unchanged from v1"),
        ("erp", "Equity risk premium", w["erp"], qs.PCT2, "input",
         "Damodaran mature-market premium, book convention; unchanged from v1"),
        ("beta", "Beta", w["beta"], "0.000", "input",
         "Damodaran industry unlevered relevered at own market D/E; unchanged from v1"),
        ("cost_of_debt", "Cost of debt (pre-tax)", w["kd"], qs.PCT2, "input",
         "Book snapshot source; unchanged from v1"),
        ("cost_of_debt_after_tax", "Cost of debt (after tax)", w["kd_at"], qs.PCT2, "input",
         "After-tax cost of debt; unchanged from v1"),
        ("equity_weight", "Equity weight", w["we"], qs.PCT2, "input",
         "Market value of equity over total capital; unchanged from v1"),
    ]
    r = 5
    cell_cap = {}
    for key, lab, val, fmt, kind, note in rows_cap:
        qs.put(ws, f"B{r}", lab, "text")
        qs.put(ws, f"C{r}", val, kind, fmt)
        qs.put(ws, f"D{r}", note, "text"); ws[f"D{r}"].font = qs.F_BODY
        cell_cap[key] = f"C{r}"
        manifest["bindings"].append(dict(concept=key, role="assumption", sheet="DCF",
                                         cell=f"C{r}", label_cell=None, label=lab,
                                         formula_cell=None, axis=None))
        r += 1
    # derived
    qs.put(ws, f"B{r}", "Debt weight", "text")
    qs.put(ws, f"C{r}", f"=1-{cell_cap['equity_weight']}", "formula", qs.PCT2)
    cell_cap["debt_weight"] = f"C{r}"
    manifest["bindings"].append(dict(concept="debt_weight", role="assumption", sheet="DCF",
                                     cell=f"C{r}", label_cell=None, label="Debt weight",
                                     formula_cell=f"C{r}", axis=None))
    r += 1
    qs.put(ws, f"B{r}", "Cost of equity", "text")
    qs.put(ws, f"C{r}", f"={cell_cap['risk_free_rate']}+{cell_cap['beta']}*{cell_cap['erp']}", "formula", qs.PCT2)
    cell_cap["cost_of_equity"] = f"C{r}"
    manifest["bindings"].append(dict(concept="cost_of_equity", role="assumption", sheet="DCF",
                                     cell=f"C{r}", label_cell=None, label="Cost of equity",
                                     formula_cell=f"C{r}", axis=None))
    r += 1
    qs.put(ws, f"B{r}", "WACC", "total")
    qs.put(ws, f"C{r}", f"={cell_cap['equity_weight']}*{cell_cap['cost_of_equity']}"
                         f"+{cell_cap['debt_weight']}*{cell_cap['cost_of_debt_after_tax']}", "total", qs.PCT2)
    cell_cap["wacc"] = f"C{r}"
    manifest["bindings"].append(dict(concept="wacc", role="assumption", sheet="DCF",
                                     cell=f"C{r}", label_cell=None, label="WACC",
                                     formula_cell=f"C{r}", axis=None))
    r += 1
    for key, lab, val, fmt, note in [
            ("terminal_growth", "Terminal growth", gn, qs.PCT2, "Frozen from v1; see the terminal growth sensitivity below and the policy note in README"),
            ("shares_outstanding", "Shares (m)", w["shares"], qs.SHARES, "Book snapshot; unchanged from v1"),
            ("price", "Price", w["price"], qs.PRICE, "29 Dec 2026 close, book snapshot"),
            ("net_debt", "Net debt", w["net_debt"], qs.MONEY, "Book snapshot; unchanged from v1"),
            ("minority_interest", "Minority interest", w["minority"], qs.MONEY, "Book snapshot; unchanged from v1")]:
        qs.put(ws, f"B{r}", lab, "text")
        qs.put(ws, f"C{r}", val, "input", fmt)
        qs.put(ws, f"D{r}", note, "text"); ws[f"D{r}"].font = qs.F_BODY
        cell_cap[key] = f"C{r}"
        manifest["bindings"].append(dict(concept=key, role="assumption", sheet="DCF",
                                         cell=f"C{r}", label_cell=None, label=lab,
                                         formula_cell=None, axis=None))
        r += 1
    r += 1
    # explicit period table in forecast columns
    qs.band(ws, r, 2, 13, ["Explicit period (mid-year convention)"] + fc_years)
    for i, y in enumerate(fc_years):
        ws[f"{FC[i]}{r}"].number_format = qs.YEAR_E
    hdr_row = r
    r += 1
    fcff_dcf = r
    qs.put(ws, f"B{r}", "Free cash flow to the firm", "text")
    for i in range(5):
        qs.put(ws, f"{FC[i]}{r}", f"=Build!{FC[i]}{build_rows['fcff']}", "link", qs.MONEY)
    r += 1
    df_row = r
    qs.put(ws, f"B{r}", "Discount factor (mid-year)", "ratio")
    for i in range(5):
        qs.put(ws, f"{FC[i]}{r}", f"=1/(1+{cell_cap['wacc']})^({i}+0.5)", "ratio", qs.FACTOR, italic=True)
    r += 1
    pv_row = r
    qs.put(ws, f"B{r}", "Present value", "text")
    for i in range(5):
        qs.put(ws, f"{FC[i]}{r}", f"={FC[i]}{fcff_dcf}*{FC[i]}{df_row}", "formula", qs.MONEY)
    r += 2
    out = {}
    def orow(metric, lab, formula, fmt=qs.MONEY, kind="formula", note=None, binding=True):
        nonlocal r
        qs.put(ws, f"B{r}", lab, "total" if kind == "total" else "text")
        qs.put(ws, f"C{r}", formula, kind, fmt)
        if note:
            qs.put(ws, f"D{r}", note, "text"); ws[f"D{r}"].font = qs.F_BODY
        out[metric] = f"C{r}"
        if binding:
            manifest["bindings"].append(dict(concept=metric, role="output", sheet="DCF",
                                             cell=f"C{r}", label_cell=None, label=lab,
                                             formula_cell=f"C{r}" if str(formula).startswith("=") else None,
                                             axis=None))
        r += 1
        return r - 1

    orow("sum_pv_fcff", "Sum of present values of FCFF", f"=SUM({FC[0]}{pv_row}:{FC[-1]}{pv_row})")
    tv_row = orow("terminal_value", "Terminal value",
                  f"={FC[-1]}{fcff_dcf}*(1+{cell_cap['terminal_growth']})/"
                  f"({cell_cap['wacc']}-{cell_cap['terminal_growth']})")
    orow("pv_terminal_value", "Discounted terminal value",
         f"=C{tv_row}/(1+{cell_cap['wacc']})^5")
    ev_row = orow("enterprise_value", "Enterprise value",
                  f"=C{int(out['sum_pv_fcff'][1:])}+C{int(out['pv_terminal_value'][1:])}", kind="total")
    orow("net_debt", "Net debt", f"={cell_cap['net_debt']}")
    orow("minority_interest", "Minority interest", f"={cell_cap['minority_interest']}")
    eq_row = orow("equity_value", "Equity value", f"=C{ev_row}-C{int(out['net_debt'][1:])}-C{int(out['minority_interest'][1:])}", kind="total")
    orow("shares", "Shares (m)", f"={cell_cap['shares_outstanding']}", qs.SHARES, binding=False)
    orow("share_value", "Value per share", f"=C{eq_row}/C{int(out['shares'][1:])}", qs.PRICE, kind="total")
    orow("price", "Price", f"={cell_cap['price']}", qs.PRICE, binding=False)
    orow("upside", "Upside / (downside)", f"=C{int(out['share_value'][1:])}/C{int(out['price'][1:])}-1", qs.PCT1)
    r += 1
    qs.section(ws, r, 2, 13, "What the price implies (reverse DCF)"); r += 1
    orow("implied_ev", "Implied enterprise value at the price",
         f"={cell_cap['price']}*{cell_cap['shares_outstanding']}+{cell_cap['net_debt']}+{cell_cap['minority_interest']}",
         binding=False)
    ig = orow("implied_terminal_growth", "Implied terminal growth at the price",
              f"=((C{int(out['implied_ev'][1:])}-C{int(out['sum_pv_fcff'][1:])})*(1+{cell_cap['wacc']})^5*{cell_cap['wacc']}"
              f"-{FC[-1]}{fcff_dcf})/((C{int(out['implied_ev'][1:])}-C{int(out['sum_pv_fcff'][1:])})"
              f"*(1+{cell_cap['wacc']})^5+{FC[-1]}{fcff_dcf})", qs.PCT2)
    # rebind implied_terminal_growth as reverse_dcf method on load
    manifest["bindings"][-1]["role"] = "output"
    manifest["bindings"][-1]["concept"] = "implied_terminal_growth"
    r += 1
    qs.put(ws, f"B{r}", "Reading flag on the implied growth", "ratio")
    ig_ref = f"C{int(out['implied_terminal_growth'][1:])}"
    qs.put(ws, f"C{r}", f'=IF({ig_ref}<-0.02,"price implies a shrinking perpetuity below -2 pct: distress reading","in range")',
           "formula")
    ws[f"C{r}"].alignment = qs.Alignment(horizontal="left", vertical="center")
    r += 1
    qs.section(ws, r, 2, 13, "Terminal growth sensitivity and terminal reinvestment"); r += 1
    for (lbl, dg) in (("Value per share at terminal growth 0.5 pt lower", -0.005),
                      ("Value per share at terminal growth 0.5 pt higher", 0.005)):
        qs.put(ws, f"B{r}", lbl, "text")
        qs.put(ws, f"C{r}", f"=(C{int(out['sum_pv_fcff'][1:])}"
                             f"+{FC[-1]}{fcff_dcf}*(1+{cell_cap['terminal_growth']}{dg:+.3f})"
                             f"/({cell_cap['wacc']}-({cell_cap['terminal_growth']}{dg:+.3f}))/(1+{cell_cap['wacc']})^5"
                             f"-C{int(out['net_debt'][1:])}-C{int(out['minority_interest'][1:])})"
                             f"/C{int(out['shares'][1:])}", "formula", qs.PRICE)
        r += 1
    qs.put(ws, f"B{r}", "Terminal value as % of enterprise value", "ratio")
    qs.put(ws, f"C{r}", f"=C{int(out['pv_terminal_value'][1:])}/C{int(out['enterprise_value'][1:])}",
           "ratio", qs.PCT1, italic=True)
    r += 1
    qs.put(ws, f"B{r}", "Year-5 reinvestment rate (capex - D&A + change NWC) / NOPAT", "ratio")
    qs.put(ws, f"C{r}", f"=(Build!{FC[-1]}{build_rows['capex']}-Build!{FC[-1]}{build_rows['dna']}"
                         f"+Build!{FC[-1]}{build_rows['dnwc']})/Build!{FC[-1]}{build_rows['nopat']}",
           "ratio", qs.PCT1, italic=True)
    reinv_ref = f"C{r}"
    r += 1
    qs.put(ws, f"B{r}", "Implied incremental return on capital (terminal growth / reinvestment rate)", "ratio")
    qs.put(ws, f"C{r}", f'=IF({reinv_ref}>0,{cell_cap["terminal_growth"]}/{reinv_ref},"n.a.")',
           "ratio", qs.PCT1, italic=True)
    r += 2
    qs.section(ws, r, 2, 13, "Convention sensitivity (the same forecast discounted two ways)"); r += 1
    qs.put(ws, f"B{r}", "Value per share, mid-year convention (book convention)", "text")
    qs.put(ws, f"C{r}", f"=C{int(out['share_value'][1:])}", "formula", qs.PRICE)
    r += 1
    pv_terms = "+".join(f"{FC[i]}{fcff_dcf}/(1+{cell_cap['wacc']})^{i+1}" for i in range(5))
    qs.put(ws, f"B{r}", "Value per share, end-of-year convention (sensitivity)", "text")
    qs.put(ws, f"C{r}", f"=(({pv_terms})+C{int(out['pv_terminal_value'][1:])}"
                         f"-C{int(out['net_debt'][1:])}-C{int(out['minority_interest'][1:])})"
                         f"/C{int(out['shares'][1:])}", "formula", qs.PRICE)
    eoy_cell = f"C{r}"
    manifest["bindings"].append(dict(concept="share_value_eoy", role="output", sheet="DCF",
                                     cell=eoy_cell, label_cell=None,
                                     label="Value per share, end-of-year convention",
                                     formula_cell=eoy_cell, axis=None))
    r += 1
    qs.source(ws, r, 13, "Source: company filings, Quatremille estimates. Mid-year discounting "
                          "(exponents 0.5 to 4.5), book convention; the end-of-year value of the "
                          "same forecast is shown below as a sensitivity.")
    qs.finish(ws, 13, r)
    dcf = dict(wacc=cell_cap["wacc"], g=cell_cap["terminal_growth"],
               fcff_row=fcff_dcf, pv_row=pv_row, df_row=df_row)
    dcf.update(out)
    dcf["minority"] = out["minority_interest"]
    DCFX = {k: (v if str(v).startswith("DCF!") else f"DCF!{v}") for k, v in dcf.items()
            if isinstance(v, str) and re.fullmatch(r"[A-Z]+\d+", str(v))}
    # ---------------- Scenarios ----------------
    ws = wb.create_sheet("Scenarios")
    ws.sheet_properties.tabColor = qs.TAB_BASE
    qs.setup(ws, f"Exhibit 8: {spec['name']} - Scenarios", 13, tab_color=qs.TAB_BASE)
    qs.band(ws, 4, 2, 6, ["Scenario lever", "Bear", "Base", "Bull", "Weight"])
    qs.put(ws, "B5", "Revenue path adjustment by year 5", "text")
    qs.put(ws, "C5", -sp["level"], "input", qs.PCT1)
    qs.put(ws, "D5", 0.0, "input", qs.PCT1)
    qs.put(ws, "E5", sp["level"], "input", qs.PCT1)
    qs.put(ws, "B6", "EBIT margin adjustment (% of the base margin)", "text")
    qs.put(ws, "C6", -sp["margin"], "input", qs.PCT2)
    qs.put(ws, "D6", 0.0, "input", qs.PCT2)
    qs.put(ws, "E6", sp["margin"], "input", qs.PCT2)
    qs.put(ws, "B7", "Probability", "text")
    for col, wt in zip("CDE", sp["weights"]):
        qs.put(ws, f"{col}7", wt, "input", qs.PCT1)
    r = 9
    value_cells = []
    blocks = [("Bear", "C"), ("Base", "D"), ("Bull", "E")]
    for bname, adjcol in blocks:
        qs.section(ws, r, 2, 13, f"{bname} case build (revenue path scaled to the year-5 adjustment, EBIT margin shifted in proportion to the base margin)")
        r += 1
        qs.band(ws, r, 2, 13, [f"{bname} case"] + fc_years)
        for i, y in enumerate(fc_years):
            ws[f"{FC[i]}{r}"].number_format = qs.YEAR_E
        r += 1
        rb = {}
        lev = f"${adjcol}$5"
        madj = f"${adjcol}$6"
        def srow(key, lab, fml, fmt=qs.MONEY, kind="formula"):
            nonlocal r
            qs.put(ws, f"B{r}", lab, "total" if key == "fcff" else "text")
            for i in range(5):
                qs.put(ws, f"{FC[i]}{r}", fml(i), kind, fmt)
            rb[key] = r
            r += 1
            return r - 1
        srow("rev", "Revenue", lambda i: (f"=Build!{FC[i]}{build_rows['tot']}*(1+{lev}*{i+1}/5)"
                                          if True else ""), qs.MONEY, "link")
        srow("ebit", "EBIT", lambda i: (f"={FC[i]}{rb['rev']}*(Build!{FC[i]}{build_rows['ebit']}/"
                                        f"Build!{FC[i]}{build_rows['tot']})*(1+{madj})"), qs.MONEY)
        srow("tax", "Tax on EBIT", lambda i: f"=MAX(0,{FC[i]}{rb['ebit']})*Forecasts!{FC[i]}{fdrv['tax_rate']}")
        srow("nopat", "NOPAT", lambda i: f"={FC[i]}{rb['ebit']}-{FC[i]}{rb['tax']}")
        srow("dna", "Depreciation and amortization", lambda i: f"={FC[i]}{rb['rev']}*Forecasts!{FC[i]}{fdrv['dna_pct_revenue']}")
        srow("capex", "Capital expenditure", lambda i: f"={FC[i]}{rb['rev']}*Forecasts!{FC[i]}{fdrv['capex_pct_revenue']}")
        srow("nwc", "Net working capital", lambda i: f"={FC[i]}{rb['rev']}*Forecasts!{FC[i]}{fdrv['nwc_pct_revenue']}")
        srow("dnwc", "Change in net working capital",
             lambda i: (f"={FC[i]}{rb['nwc']}-'Balance Sheet'!{hcols[-1]}{nwc_row}" if i == 0
                        else f"={FC[i]}{rb['nwc']}-{FC[i-1]}{rb['nwc']}"))
        srow("fcff", "Free cash flow to the firm",
             lambda i: f"={FC[i]}{rb['nopat']}+{FC[i]}{rb['dna']}-{FC[i]}{rb['capex']}-{FC[i]}{rb['dnwc']}",
             qs.MONEY, "formula")
        srow("df", "Discount factor", lambda i: f"=1/(1+{DCFX['wacc']})^({i}+0.5)", qs.FACTOR, "ratio")
        srow("pv", "Present value", lambda i: f"={FC[i]}{rb['fcff']}*{FC[i]}{rb['df']}")
        # summary values in column B/C
        qs.put(ws, f"B{r}", "Sum of present values of FCFF", "text")
        qs.put(ws, f"C{r}", f"=SUM({FC[0]}{rb['pv']}:{FC[-1]}{rb['pv']})", "formula", qs.MONEY); r += 1
        qs.put(ws, f"B{r}", "Terminal value", "text")
        qs.put(ws, f"C{r}", f"={FC[-1]}{rb['fcff']}*(1+{DCFX['g']})/({DCFX['wacc']}-{DCFX['g']})", "formula", qs.MONEY); r += 1
        qs.put(ws, f"B{r}", "Discounted terminal value", "text")
        qs.put(ws, f"C{r}", f"=C{r-1}/(1+{DCFX['wacc']})^5", "formula", qs.MONEY); r += 1
        qs.put(ws, f"B{r}", "Enterprise value", "text")
        qs.put(ws, f"C{r}", f"=C{r-3}+C{r-1}", "formula", qs.MONEY); r += 1
        qs.put(ws, f"B{r}", "Equity value", "text")
        qs.put(ws, f"C{r}", f"=C{r-1}-{DCFX['net_debt']}-{DCFX['minority']}", "formula", qs.MONEY); r += 1
        qs.put(ws, f"B{r}", "Value per share", "total")
        qs.put(ws, f"C{r}", f"=C{r-1}/{DCFX['shares']}", "total", qs.PRICE)
        value_cells.append(f"C{r}"); r += 2
    qs.section(ws, r, 2, 13, "Probability-weighted value"); r += 1
    qs.put(ws, f"B{r}", "Weighted value per share", "total")
    qs.put(ws, f"C{r}", f"=C7*{value_cells[0]}+D7*{value_cells[1]}+E7*{value_cells[2]}", "total", qs.PRICE)
    wv_row = r
    manifest["bindings"].append(dict(concept="weighted_share_value", role="output",
                                     sheet="Scenarios", cell=f"C{wv_row}", label_cell=None,
                                     label="Weighted value per share", formula_cell=f"C{wv_row}",
                                     axis=None))
    r += 1
    qs.put(ws, f"B{r}", "Weighted upside / (downside)", "total")
    qs.put(ws, f"C{r}", f"=C{wv_row}/{DCFX['price']}-1", "total", qs.PCT1)
    r += 2
    qs.source(ws, r, 13, "Source: Quatremille estimates. Base block ties to the DCF tab; weights are inputs.")
    qs.finish(ws, 13, r)

    # ---------------- Multiples ----------------
    ws = wb.create_sheet("Multiples")
    qs.setup(ws, f"Exhibit 9: {spec['name']} - Multiples cross-check", 13, tab_color=qs.TAB_SUPPORT)
    qs.band(ws, 4, 2, 4, ["Market multiples (29 Dec 2026 snapshot)", "Value", "Basis"])
    r = 5
    mrows = {}
    def mrow(key, lab, fml, fmt=qs.MONEY, kind="formula", note=None):
        nonlocal r
        qs.put(ws, f"B{r}", lab, "text")
        qs.put(ws, f"C{r}", fml, kind, fmt)
        if note:
            qs.put(ws, f"D{r}", note, "text"); ws[f"D{r}"].font = qs.F_BODY
        mrows[key] = f"C{r}"
        r += 1
        return f"C{r-1}"
    mrow("price", "Price", f"={DCFX['price']}", qs.PRICE, "link")
    mrow("shares", "Shares (m)", f"={DCFX['shares']}", qs.SHARES, "link")
    mrow("mcap", "Market capitalisation", "=C5*C6", qs.MONEY)
    mrow("nd", "Net debt", f"={DCFX['net_debt']}", qs.MONEY, "link")
    mrow("mi", "Minority interest", f"={DCFX['minority']}", qs.MONEY, "link")
    mrow("ev", "Enterprise value", "=C7+C8+C9", qs.MONEY)
    mrow("ebitda", "EBITDA, FY" + str(hist[-1]) + "A",
         f"='P&L'!{hcols[-1]}{ebit_row}+'P&L'!{hcols[-1]}{dna_row}", qs.MONEY)
    mrow("ev_ebitda", "EV / EBITDA", "=C10/C11", qs.MULT)
    mrow("eps", "Diluted EPS, FY" + str(hist[-1]) + "A", f"='P&L'!{hcols[-1]}{eps_row}", qs.EPS)
    mrow("pe", "P / E", "=C5/C13", qs.MULT)
    r += 1
    qs.section(ws, r, 2, 13, "DCF-implied multiples at the DCF value"); r += 1
    drow1 = r
    qs.put(ws, f"B{r}", "DCF value per share", "text"); qs.put(ws, f"C{r}", f"={DCFX['share_value']}", "link", qs.PRICE); r += 1
    qs.put(ws, f"B{r}", "DCF enterprise value", "text"); qs.put(ws, f"C{r}", f"={DCFX['enterprise_value']}", "link", qs.MONEY); r += 1
    qs.put(ws, f"B{r}", "DCF-implied EV / EBITDA", "text"); qs.put(ws, f"C{r}", f"=C{r-1}/C11", "formula", qs.MULT); r += 1
    qs.put(ws, f"B{r}", "DCF-implied P / E", "text"); qs.put(ws, f"C{r}", f"=C{r-3}/C13", "formula", qs.MULT); r += 1
    r += 1
    qs.section(ws, r, 2, 13, "Peer multiple cross-check"); r += 1
    # peer table reference (Peers sheet)
    qs.put(ws, f"B{r}", "Peer median EV / EBITDA (Peers tab)", "text")
    qs.put(ws, f"C{r}", f"=Peers!C{5 + len(peers)}", "link", qs.MULT)
    med_cell = f"C{r}"
    r += 1
    qs.put(ws, f"B{r}", f"FY{hist[-1]}A EBITDA (trailing, same basis as the peer multiples)", "text")
    qs.put(ws, f"C{r}", f"='P&L'!{hcols[-1]}{ebit_row}+'P&L'!{hcols[-1]}{dna_row}", "link", qs.MONEY)
    ebitda_fc = f"C{r}"
    r += 1
    qs.put(ws, f"B{r}", "Implied enterprise value at the peer median", "text")
    qs.put(ws, f"C{r}", f"={med_cell}*{ebitda_fc}", "formula", qs.MONEY)
    imp_ev = f"C{r}"
    r += 1
    qs.put(ws, f"B{r}", "Implied value per share (trailing multiple cross-check)", "total")
    qs.put(ws, f"C{r}", f"=({imp_ev}-C8-C9)/C6", "total", qs.PRICE)
    mult_val = f"C{r}"
    manifest["bindings"].append(dict(concept="share_value", role="output", sheet="Multiples",
                                     cell=mult_val, label_cell=None, label="Implied value per share (trailing multiple cross-check)",
                                     formula_cell=mult_val, axis=None))
    r += 1
    qs.put(ws, f"B{r}", "DCF value per share", "text"); qs.put(ws, f"C{r}", f"={DCFX['share_value']}", "link", qs.PRICE); r += 1
    qs.put(ws, f"B{r}", "Price target (average of the two methods)", "total")
    qs.put(ws, f"C{r}", f"=AVERAGE({mult_val},{DCFX['share_value']})", "total", qs.PRICE)
    pt_cell = f"C{r}"
    manifest["bindings"].append(dict(concept="price_target", role="output", sheet="Multiples",
                                     cell=pt_cell, label_cell=None,
                                     label="Price target (average of the two methods)",
                                     formula_cell=pt_cell, axis=None))
    r += 1
    qs.put(ws, f"B{r}", "Upside to the price target", "text")
    qs.put(ws, f"C{r}", f"={pt_cell}/C5-1", "formula", qs.PCT1)
    r += 2
    qs.source(ws, r, 13, f"Source: {PEERS_SOURCE}; book DCF tab; Quatremille estimates.")
    qs.finish(ws, 13, r)
    mult = dict(mult_val=mult_val, pt=pt_cell)

    # ---------------- Peers ----------------
    ws = wb.create_sheet("Peers")
    qs.setup(ws, f"Exhibit 10: {spec['name']} - Peer set", 6, tab_color=qs.TAB_SUPPORT)
    qs.band(ws, 4, 2, 5, ["Peer", "EV / EBITDA", "P / E", "Source"])
    r = 5
    for tick, ev, pe in peers:
        qs.put(ws, f"B{r}", tick, "text")
        if ev is not None:
            qs.put(ws, f"C{r}", ev, "input", qs.MULT)
        if pe is not None:
            qs.put(ws, f"D{r}", pe, "input", qs.MULT)
        qs.put(ws, f"E{r}", PEERS_SOURCE, "text"); ws[f"E{r}"].font = qs.F_BODY
        r += 1
    qs.put(ws, f"B{r}", "Peer median", "total")
    qs.put(ws, f"C{r}", f"=MEDIAN(C5:C{r-1})", "total", qs.MULT)
    qs.put(ws, f"D{r}", f"=MEDIAN(D5:D{r-1})", "total", qs.MULT)
    pe_med_cell = f"D{r}"
    r += 2
    qs.source(ws, r, 6, f"Source: {PEERS_SOURCE}.")
    qs.finish(ws, 6, r)

    # ---------------- Consensus ----------------
    ws = wb.create_sheet("Consensus")
    qs.setup(ws, f"Exhibit 11: {spec['name']} - Street consensus (free proxy)", 5, tab_color=qs.TAB_SUPPORT)
    qs.band(ws, 4, 2, 4, ["Street consensus", "Value", "Source"])
    r = 5
    qs.put(ws, f"B{r}", "Source note", "text")
    qs.put(ws, f"C{r}", CONSENSUS_SOURCE, "text"); ws[f"C{r}"].font = qs.F_BODY
    r += 1
    cc = {}
    def crow(key, lab, val, fmt, kind="input", note=None):
        nonlocal r
        qs.put(ws, f"B{r}", lab, "text")
        qs.put(ws, f"C{r}", val, kind, fmt)
        if note:
            qs.put(ws, f"D{r}", note, "text"); ws[f"D{r}"].font = qs.F_BODY
        cc[key] = f"C{r}"
        r += 1
        return f"C{r-1}"
    crow("pt_low", "Price target, low", cons["pt_low"], qs.PRICE, note="Street target range")
    crow("pt_avg", "Price target, average", cons["pt_avg"], qs.PRICE)
    crow("pt_med", "Price target, median", cons["pt_median"], qs.PRICE)
    crow("pt_high", "Price target, high", cons["pt_high"], qs.PRICE)
    crow("n", "Analysts contributing", cons["n"], "0")
    crow("rating", "Consensus rating", cons["rating"], None, kind="text")
    crow("rev", f"Consensus revenue FY{cons['year']}E ({spec['currency']} m)", cons["rev_avg"], qs.MONEY,
         note=CONSENSUS_SOURCE)
    crow("growth", "Consensus revenue growth", cons["rev_growth"], qs.PCT1)
    crow("eps", f"Consensus adjusted EPS FY{cons['year']}E", cons["eps_avg"], qs.EPS,
         note="Street EPS is non-GAAP adjusted")
    crow("our_rev", f"Our base revenue FY{fc_years[0]}E", f"=Build!I{build_rows['tot']}", qs.MONEY, kind="link")
    crow("gap", "Gap: consensus less our base revenue", f"={cc['rev']}-{cc['our_rev']}", qs.MONEY, kind="formula")
    crow("gap_pct", "Gap %: consensus against our base revenue", f"={cc['rev']}/{cc['our_rev']}-1", qs.PCT1, kind="formula")
    crow("pt_dcf", "Consensus target less our DCF value", f"={cc['pt_avg']}-{DCFX['share_value']}", qs.PRICE, kind="formula")
    crow("pt_pt", "Consensus target less our price target", f"={cc['pt_avg']}-Multiples!{pt_cell}", qs.PRICE, kind="formula")
    crow("pt_up", "Consensus target implied upside at the price", f"={cc['pt_avg']}/{DCFX['price']}-1", qs.PCT1, kind="formula")
    r += 1
    qs.source(ws, r, 5, f"Source: {CONSENSUS_SOURCE}.")
    qs.finish(ws, 5, r)

    # ---------------- save + recalc ----------------
    outdir = f"{ROOT}/goldset/{ticker}/recalc_v2"
    os.makedirs(outdir, exist_ok=True)
    raw = f"{ROOT}/goldset/{ticker}/{ticker}_institutional_v2.xlsx"
    wb.save(raw)
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", outdir, raw],
                   check=True, capture_output=True)
    recalc = f"{outdir}/{ticker}_institutional_v2.xlsx"

    # ---------------- manifest of assumptions / estimates / valuations ----------------
    # values read from the recalculated workbook
    wv = openpyxl.load_workbook(recalc, data_only=True)
    wf = openpyxl.load_workbook(recalc, data_only=False)

    def cv(sheet, cell):
        return wv[sheet][cell].value

    def cf(sheet, cell):
        v = wf[sheet][cell].value
        return v if isinstance(v, str) and v.startswith("=") else None

    BASIS_MAP = {"risk_free_rate": "market", "erp": "convention", "beta": "damodaran_industry",
                 "cost_of_debt": "market", "cost_of_debt_after_tax": "market",
                 "equity_weight": "market", "debt_weight": "formula", "cost_of_equity": "formula",
                 "wacc": "formula", "terminal_growth": "convention",
                 "shares_outstanding": "market", "price": "market", "net_debt": "market",
                 "minority_interest": "market"}
    # assumptions: drivers from Forecasts, market inputs from DCF
    for key, row in fdrv.items():
        for i, y in enumerate(fc_years):
            val = cv("Forecasts", f"{FC[i]}{row}")
            manifest["assumptions"].append(dict(
                concept=key, scenario="base", value=float(val), unit="ratio",
                basis=("formula" if cf("Forecasts", f"{FC[i]}{row}") else "analyst"),
                from_year=y, to_year=y, source_note=fnotes[key],
                binding_key=(key, "assumption", "Forecasts")))
    unit_map = dict(shares_outstanding="count", price="currency", net_debt="USD",
                    minority_interest="USD")
    for b in manifest["bindings"]:
        if b["sheet"] == "DCF" and b["role"] == "assumption":
            val = cv("DCF", b["cell"].split(":")[0])
            manifest["assumptions"].append(dict(
                concept=b["concept"], scenario="base", value=float(val),
                unit=unit_map.get(b["concept"], "ratio"),
                basis=("formula" if cf("DCF", b["cell"]) else BASIS_MAP.get(b["concept"], "market")),
                from_year=None, to_year=None, source_note="v1 carry-over",
                binding_key=(b["concept"], "assumption", "DCF")))
    # estimates: forecast bindings on Build
    for b in manifest["bindings"]:
        if b["role"] == "forecast":
            cells = b["cell"].split(":")
            col0 = re.sub(r"\d", "", cells[0])
            row0 = int(re.sub(r"[A-Z]", "", cells[0]))
            for i, y in enumerate(fc_years):
                cell = f"{FC[i]}{row0}"
                val = cv("Build", cell)
                manifest["estimates"].append(dict(
                    concept=b["concept"], scenario="base", year=y, value=float(val),
                    unit="USD_millions" if abs(val) > 1 else "ratio",
                    formula=cf("Build", cell), binding_key=(b["concept"], "forecast", "Build")))
    # valuations
    vmap = [("dcf", "sum_pv_fcff", dcf["sum_pv_fcff"]), ("dcf", "terminal_value", dcf["terminal_value"]),
            ("dcf", "pv_terminal_value", dcf["pv_terminal_value"]),
            ("dcf", "enterprise_value", dcf["enterprise_value"]),
            ("dcf", "net_debt", dcf["net_debt"]), ("dcf", "minority_interest", dcf["minority_interest"]),
            ("dcf", "equity_value", dcf["equity_value"]), ("dcf", "share_value", dcf["share_value"]),
            ("dcf", "upside", dcf["upside"])]
    for method, metric, cell in vmap:
        manifest["valuations"].append(dict(scenario="base", method=method, metric=metric,
                                           value=float(cv("DCF", cell)), sheet="DCF", cell=cell,
                                           binding_key=(metric, "output", "DCF")))
    manifest["valuations"].append(dict(scenario="base", method="reverse_dcf",
                                       metric="implied_terminal_growth",
                                       value=float(cv("DCF", dcf["implied_terminal_growth"])),
                                       sheet="DCF", cell=dcf["implied_terminal_growth"],
                                       binding_key=("implied_terminal_growth", "output", "DCF")))
    manifest["valuations"].append(dict(scenario="base", method="multiples", metric="share_value",
                                       value=float(cv("Multiples", mult["mult_val"])),
                                       sheet="Multiples", cell=mult["mult_val"],
                                       binding_key=("share_value", "output", "Multiples")))
    manifest["valuations"].append(dict(scenario="base", method="multiples", metric="price_target",
                                       value=float(cv("Multiples", mult["pt"])),
                                       sheet="Multiples", cell=mult["pt"],
                                       binding_key=("price_target", "output", "Multiples")))
    manifest["valuations"].append(dict(scenario="base", method="dcf", metric="share_value_eoy",
                                       value=float(cv("DCF", eoy_cell)), sheet="DCF", cell=eoy_cell,
                                       binding_key=("share_value_eoy", "output", "DCF")))
    manifest["valuations"].append(dict(scenario="base", method="synthesis",
                                       metric="weighted_share_value",
                                       value=float(cv("Scenarios", f"C{wv_row}")),
                                       sheet="Scenarios", cell=f"C{wv_row}",
                                       binding_key=("weighted_share_value", "output", "Scenarios")))
    manifest["extra_change_log"] = [dict(
        concept_id="__discount_convention__", year="all", old="mid-year only",
        new="mid-year base plus an end-of-year sensitivity row",
        reason="dual discount convention support")]
    manifest["consensus"] = [
        dict(kind="average", rating=cons["rating"], price_target=cons["pt_avg"], n_analysts=cons["n"]),
        dict(kind="median", rating=None, price_target=cons["pt_median"], n_analysts=None),
        dict(kind="high", rating=None, price_target=cons["pt_high"], n_analysts=None),
        dict(kind="low", rating=None, price_target=cons["pt_low"], n_analysts=None)]

    # ---- new concepts for the manifest
    manifest["new_concepts"] += [
        dict(concept_id="implied_terminal_growth", label="Implied terminal growth at the market price",
             domain="valuation", unit_type="ratio", sign_convention=None),
        dict(concept_id="ev_ebitda_ratio", label="EV / EBITDA", domain="valuation", unit_type="ratio", sign_convention=None),
        dict(concept_id="pe_ratio", label="P / E", domain="valuation", unit_type="ratio", sign_convention=None),
        dict(concept_id="ev_ebitda_multiple", label="Peer median EV / EBITDA", domain="valuation", unit_type="ratio", sign_convention=None),
        dict(concept_id="consensus_revenue", label="Street consensus revenue", domain="valuation", unit_type="currency", sign_convention=None),
        dict(concept_id="consensus_eps", label="Street consensus EPS (adjusted)", domain="valuation", unit_type="per_share", sign_convention=None),
        dict(concept_id="weighted_share_value", label="Probability-weighted value per share",
             domain="valuation", unit_type="per_share", sign_convention=None),
        dict(concept_id="share_value_eoy", label="Value per share, end-of-year convention",
             domain="valuation", unit_type="per_share", sign_convention=None),
    ]
    mpath = f"{ROOT}/goldset/{ticker}/{ticker}_institutional_v2_manifest.json"
    json.dump(manifest, open(mpath, "w"), indent=1, default=str)
    print("built", recalc, "bindings", len(manifest["bindings"]),
          "assumptions", len(manifest["assumptions"]), "estimates", len(manifest["estimates"]),
          "valuations", len(manifest["valuations"]))
    print("base value/share", cv("DCF", dcf["share_value"]), "implied g",
          cv("DCF", dcf["implied_terminal_growth"]),
          "weighted scenario value", cv("Scenarios", f"C{wv_row}"))
    return recalc, mpath


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--ticker", required=True)
    a = ap.parse_args()
    build_one(a.ticker)


if __name__ == "__main__":
    main()
