#!/usr/bin/env python3
"""Build the institutional bank model v2 (Quatremille look) for JPMorgan.

Equity-side excess-return model driven by revenue growth, efficiency ratio,
provision rate, tax rate and dividend payout; BVPS roll; reverse DCF in ROE and
growth; peer P/E cross-check; street consensus; three weighted scenarios.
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
from institutional_specs import CONSENSUS, PEERS, CONSENSUS_SOURCE, PEERS_SOURCE, scenario_params

ROOT = "/root/.hermes/profiles/thesis/workspace"
HC = ["C", "D", "E", "F", "G"]
FC = ["I", "J", "K", "L", "M"]
TICKER, MODEL = "JPM", "JPM-2025"


def num(con, concept, year):
    r = con.execute("SELECT value, unit FROM fact WHERE concept_id=? AND fact_id LIKE ? LIMIT 1",
                    (concept, f"%FY{year}-%")).fetchone()
    if r is None:
        return None
    v, u = r
    if u in ("USD", "EUR"):
        return float(v) / 1e6
    return float(v)


def main():
    con = sqlite3.connect(f"{ROOT}/goldset/JPM/jpm_book.db")
    hist = [int(r[0]) for r in con.execute(
        "SELECT DISTINCT substr(period_end,1,4) FROM fact WHERE concept_id='revenue_net' "
        "AND period_type='duration' ORDER BY 1")]
    hist = hist[-5:]
    nh = len(hist)
    fc_years = [hist[-1] + i for i in range(1, 6)]
    colmap_h = dict(zip(hist, HC[5 - nh:]))
    hcols = HC[5 - nh:]

    def series(c):
        return [num(con, c, y) or 0.0 for y in hist]

    nil, fee, rev = series("nil"), series("noninterest_income"), series("revenue_net")
    exp, prov, pretax = series("noninterest_expense"), series("provision"), series("pre_tax")
    tax, ni = series("income_tax"), series("net_income")
    eq, assets, dep = series("equity"), series("assets"), series("deposits")
    div, bb = series("dividends_paid"), series("buybacks")
    def sh(concept, y):
        v = num(con, concept, y) or 0.0
        return v / 1e6 if v > 1e6 else v
    sh_out = [sh("shares_outstanding", y) for y in hist]
    sh_dil = [sh("shares_diluted", y) for y in hist]
    shares = sh_out[-1]
    a = {r[0]: r[1] for r in con.execute(
        "SELECT concept_id, value FROM assumption WHERE from_year IS NULL")}
    rf, erp, beta = a["risk_free_rate"], a["erp"], a["beta"]
    coe, g, price = a["cost_of_equity"], a["terminal_growth"], a["price"]
    tax_hist = [tax[i] / pretax[i] if pretax[i] else 0.0 for i in range(nh)]
    tax_fc = sorted(tax_hist)[nh // 2]
    eff_last = exp[-1] / rev[-1]
    prov_last = prov[-1] / rev[-1]
    payout_last = div[-1] / ni[-1]
    total_payout_last = (div[-1] + bb[-1]) / ni[-1]
    bvps0 = eq[-1] / shares
    cons = CONSENSUS["JPM"]
    peers = PEERS["JPM"]
    sp = scenario_params()
    g1 = cons["rev_growth"]
    gpath = [g1 + (g - g1) * i / 4.0 for i in range(5)]

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    manifest = {"ticker": TICKER, "model_id": MODEL, "currency": "USD", "name": "JPMorgan Chase & Co.",
                "hist_years": hist, "fc_years": fc_years, "model_type": "bank",
                "bindings": [], "new_concepts": [], "consensus": [], "assumptions": [],
                "estimates": [], "valuations": [], "bindings_meta": {}}

    def addb(concept, role, sheet, cell, label, formula_cell=None, axis=None):
        manifest["bindings"].append(dict(concept=concept, role=role, sheet=sheet, cell=cell,
                                         label_cell=None, label=label, formula_cell=formula_cell,
                                         axis=axis))

    # Read me
    ws = wb.create_sheet("Read me")
    r0 = qs.setup(ws, "Read me - JPMorgan Chase & Co. institutional bank model", 12)
    lines = [
        "JPMorgan Chase & Co. (JPM). Institutional bank model, version 2 of the book model.",
        "",
        "History: FY2021-FY2025 from the company filings already loaded in the book.",
        "Forecast: revenue growth (street year 1, linear fade to the terminal rate), efficiency ratio, "
        "provision rate, tax rate and dividend payout; equity-side excess-return valuation "
        "(no enterprise value, no WACC).",
        "Sheets: P&L, Balance Sheet, Drivers, Forecasts, Build, Scenarios, DCF (excess return and reverse DCF), "
        "Multiples (P/E cross-check), Peers, Consensus.",
        "",
        f"Convention: market inputs frozen on the 29 December 2026 book snapshot; cost of equity {coe*100:.2f} pct "
        f"(beta {beta}), terminal growth {g*100:.1f} pct, unchanged from version 1.",
        "Styling: Quatremille exhibit charte (30 Dec 2026).",
    ]
    rr = r0 + 1
    for t in lines:
        ws.cell(rr, 2, t).font = qs.F_BODY
        ws.row_dimensions[rr].height = 14.25
        rr += 1
    qs.finish(ws, 12, rr)

    # P&L
    ws = wb.create_sheet("P&L")
    qs.setup(ws, "Exhibit 2: JPMorgan Chase & Co. - Income statement", 13, tab_color=qs.TAB_SUPPORT)
    qs.band(ws, 4, 2, 7, ["Income statement (USD m)"] + [None] * 4)
    for y in hist:
        ws[f"{colmap_h[y]}4"].value = y
        ws[f"{colmap_h[y]}4"].number_format = qs.YEAR_A
    r = 5
    qs.section(ws, r, 2, 13, "Revenue"); r += 1
    nil_row = r
    qs.put(ws, f"B{r}", "Net interest income", "text")
    for i, y in enumerate(hist):
        qs.put(ws, f"{colmap_h[y]}{r}", nil[i], "input", qs.MONEY)
    addb("nil", "history", "P&L", f"{hcols[0]}{r}:{hcols[-1]}{r}", "Net interest income", None,
         f"cols {hcols[0]}-{hcols[-1]} = FY{hist[0]}-FY{hist[-1]}")
    r += 1
    fee_row = r
    qs.put(ws, f"B{r}", "Noninterest income", "text")
    for i, y in enumerate(hist):
        qs.put(ws, f"{colmap_h[y]}{r}", fee[i], "input", qs.MONEY)
    addb("noninterest_income", "history", "P&L", f"{hcols[0]}{r}:{hcols[-1]}{r}", "Noninterest income", None,
         f"cols {hcols[0]}-{hcols[-1]} = FY{hist[0]}-FY{hist[-1]}")
    r += 1
    rev_row = r
    qs.put(ws, f"B{r}", "Total revenue", "total")
    for i, y in enumerate(hist):
        c = colmap_h[y]
        qs.put(ws, f"{c}{r}", f"={c}{nil_row}+{c}{fee_row}", "total", qs.MONEY)
    addb("revenue", "history", "P&L", f"{hcols[0]}{r}:{hcols[-1]}{r}", "Total revenue", f"{hcols[0]}{r}",
         f"cols {hcols[0]}-{hcols[-1]} = FY{hist[0]}-FY{hist[-1]}")
    r += 1
    qs.section(ws, r, 2, 13, "Costs and provisions"); r += 1
    exp_row = r
    qs.put(ws, f"B{r}", "Noninterest expense", "text")
    for i, y in enumerate(hist):
        qs.put(ws, f"{colmap_h[y]}{r}", exp[i], "input", qs.MONEY)
    addb("noninterest_expense", "history", "P&L", f"{hcols[0]}{r}:{hcols[-1]}{r}", "Noninterest expense", None,
         f"cols {hcols[0]}-{hcols[-1]} = FY{hist[0]}-FY{hist[-1]}")
    r += 1
    prov_row = r
    qs.put(ws, f"B{r}", "Provision for credit losses", "text")
    for i, y in enumerate(hist):
        qs.put(ws, f"{colmap_h[y]}{r}", prov[i], "input", qs.MONEY)
    addb("provision", "history", "P&L", f"{hcols[0]}{r}:{hcols[-1]}{r}", "Provision for credit losses", None,
         f"cols {hcols[0]}-{hcols[-1]} = FY{hist[0]}-FY{hist[-1]}")
    r += 1
    pre_row = r
    qs.put(ws, f"B{r}", "Pre-tax income", "total")
    for i, y in enumerate(hist):
        c = colmap_h[y]
        qs.put(ws, f"{c}{r}", f"={c}{rev_row}-{c}{exp_row}-{c}{prov_row}", "total", qs.MONEY)
    addb("pre_tax", "history", "P&L", f"{hcols[0]}{r}:{hcols[-1]}{r}", "Pre-tax income", f"{hcols[0]}{r}",
         f"cols {hcols[0]}-{hcols[-1]} = FY{hist[0]}-FY{hist[-1]}")
    r += 1
    tax_row = r
    qs.put(ws, f"B{r}", "Income tax expense", "text")
    for i, y in enumerate(hist):
        qs.put(ws, f"{colmap_h[y]}{r}", tax[i], "input", qs.MONEY)
    addb("income_tax", "history", "P&L", f"{hcols[0]}{r}:{hcols[-1]}{r}", "Income tax expense", None,
         f"cols {hcols[0]}-{hcols[-1]} = FY{hist[0]}-FY{hist[-1]}")
    r += 1
    ni_row = r
    qs.put(ws, f"B{r}", "Net income", "total")
    for i, y in enumerate(hist):
        c = colmap_h[y]
        qs.put(ws, f"{c}{r}", f"={c}{pre_row}-{c}{tax_row}", "total", qs.MONEY)
    addb("net_income", "history", "P&L", f"{hcols[0]}{r}:{hcols[-1]}{r}", "Net income", f"{hcols[0]}{r}",
         f"cols {hcols[0]}-{hcols[-1]} = FY{hist[0]}-FY{hist[-1]}")
    r += 1
    eps_row = r
    qs.put(ws, f"B{r}", "Diluted EPS (USD)", "text")
    for i, y in enumerate(hist):
        c = colmap_h[y]
        qs.put(ws, f"{c}{r}", f"={c}{ni_row}/{c}{r+1}", "formula", qs.EPS)
    addb("diluted_eps", "history", "P&L", f"{hcols[0]}{r}:{hcols[-1]}{r}", "Diluted EPS", f"{hcols[0]}{r}",
         f"cols {hcols[0]}-{hcols[-1]} = FY{hist[0]}-FY{hist[-1]}")
    r += 1
    qs.put(ws, f"B{r}", "Diluted shares (m, weighted average)", "text")
    for i, y in enumerate(hist):
        qs.put(ws, f"{colmap_h[y]}{r}", sh_dil[i], "input", qs.SHARES)
    r += 2
    qs.source(ws, r, 13, f"Source: company filings FY{hist[0]}-FY{hist[-1]} (book facts layer).")
    qs.finish(ws, 13, r)

    # Balance Sheet
    ws = wb.create_sheet("Balance Sheet")
    qs.setup(ws, "Exhibit 3: JPMorgan Chase & Co. - Balance sheet", 13, tab_color=qs.TAB_SUPPORT)
    qs.band(ws, 4, 2, 7, ["Balance sheet (USD m)"] + [None] * 4)
    for y in hist:
        ws[f"{colmap_h[y]}4"].value = y
        ws[f"{colmap_h[y]}4"].number_format = qs.YEAR_A
    r = 5
    for concept, lab, ser in [("assets", "Total assets", assets), ("deposits", "Deposits", dep),
                              ("equity", "Stockholders' equity", eq)]:
        qs.put(ws, f"B{r}", lab, "text")
        for i, y in enumerate(hist):
            qs.put(ws, f"{colmap_h[y]}{r}", ser[i], "input", qs.MONEY)
        addb(concept, "history", "Balance Sheet", f"{hcols[0]}{r}:{hcols[-1]}{r}", lab, None,
             f"cols {hcols[0]}-{hcols[-1]} = FY{hist[0]}-FY{hist[-1]}")
        r += 1
    eq_row = r - 1
    qs.put(ws, f"B{r}", "Shares outstanding (m)", "text")
    for i, y in enumerate(hist):
        qs.put(ws, f"{colmap_h[y]}{r}", sh_out[i], "input", qs.SHARES)
    shr_row = r
    r += 1
    qs.put(ws, f"B{r}", "Book value per share (USD)", "total")
    for i, y in enumerate(hist):
        c = colmap_h[y]
        qs.put(ws, f"{c}{r}", f"={c}{eq_row}/{c}{shr_row}", "total", qs.PRICE)
    bvps_row = r
    r += 2
    qs.source(ws, r, 13, "Source: company filings; equity, shares and diluted shares from the facts layer.")
    qs.finish(ws, 13, r)

    # Drivers
    ws = wb.create_sheet("Drivers")
    qs.setup(ws, "Exhibit 4: JPMorgan Chase & Co. - Historical drivers", 13, tab_color=qs.TAB_SUPPORT)
    qs.band(ws, 4, 2, 7, ["Historical driver"] + [None] * 4)
    for y in hist:
        ws[f"{colmap_h[y]}4"].value = y
        ws[f"{colmap_h[y]}4"].number_format = qs.YEAR_A
    r = 5
    qs.put(ws, f"B{r}", "Revenue growth", "ratio")
    for i, y in enumerate(hist):
        if i == 0:
            continue
        c = colmap_h[y]; prev = hcols[hcols.index(c) - 1]
        qs.put(ws, f"{c}{r}", f"='P&L'!{c}{rev_row}/'P&L'!{prev}{rev_row}-1", "ratio", qs.PCT1, italic=True)
    r += 1
    for lab, f_ in [("Efficiency ratio (expense / revenue)", lambda c: f"='P&L'!{c}{exp_row}/'P&L'!{c}{rev_row}"),
                    ("Provision % of revenue", lambda c: f"='P&L'!{c}{prov_row}/'P&L'!{c}{rev_row}"),
                    ("Effective tax rate", lambda c: f"='P&L'!{c}{tax_row}/'P&L'!{c}{pre_row}")]:
        qs.put(ws, f"B{r}", lab, "ratio")
        for y in hist:
            c = colmap_h[y]
            qs.put(ws, f"{c}{r}", f_(c), "ratio", qs.PCT1, italic=True)
        r += 1
    qs.put(ws, f"B{r}", "Dividend payout ratio (dividends / net income)", "ratio")
    for i, y in enumerate(hist):
        c = colmap_h[y]
        qs.put(ws, f"{c}{r}", div[i] / ni[i] if ni[i] else 0.0, "input", qs.PCT1, italic=True)
    r += 1
    qs.put(ws, f"B{r}", "Return on equity (net income / year-end equity)", "ratio")
    for i, y in enumerate(hist):
        c = colmap_h[y]
        qs.put(ws, f"{c}{r}", f"='P&L'!{c}{ni_row}/'Balance Sheet'!{c}{eq_row}", "ratio", qs.PCT1, italic=True)
    r += 2
    qs.source(ws, r, 13, "Source: company filings; ratios computed on the P&L and balance-sheet tabs.")
    qs.finish(ws, 13, r)

    # Forecasts
    ws = wb.create_sheet("Forecasts")
    qs.setup(ws, "Exhibit 5: JPMorgan Chase & Co. - Forecast drivers", 15, tab_color=qs.TAB_SUPPORT)
    qs.band(ws, 4, 2, 13, ["Driver"] + fc_years)
    for i, y in enumerate(fc_years):
        ws[f"{FC[i]}4"].number_format = qs.YEAR_E
    ws["O4"].value = "Basis / source"; ws["O4"].fill = qs.NAVY_FILL; ws["O4"].font = qs.F_BAND
    ws.column_dimensions["O"].width = 52
    r = 5
    drv = {}
    fnotes = {}

    def frow(key, label, values, fmt, note):
        nonlocal r
        qs.put(ws, f"B{r}", label, "text")
        for i, v in enumerate(values):
            qs.put(ws, f"{FC[i]}{r}", v, "input", fmt,
                   italic=fmt.startswith("0.") and fmt.endswith("%"))
        qs.put(ws, f"O{r}", note, "text"); ws[f"O{r}"].font = qs.F_BODY
        drv[key] = r; fnotes[key] = note
        addb(key, "assumption", "Forecasts", f"I{r}:M{r}", label, None,
             f"cols I-M = FY{fc_years[0]}E-FY{fc_years[-1]}E")
        r += 1
        return r - 1

    frow("revenue_growth", "Total revenue growth", gpath, qs.PCT1,
         f"street year-1 growth {g1*100:.1f} pct ({CONSENSUS_SOURCE}), linear fade to the terminal "
         f"rate {g*100:.1f} pct")
    frow("efficiency_ratio", "Efficiency ratio (noninterest expense / revenue)", [eff_last] * 5,
         qs.PCT1, f"FY{hist[-1]} ratio held")
    frow("provision_pct_revenue", "Provision % of revenue", [prov_last] * 5, qs.PCT1,
         f"FY{hist[-1]} ratio held")
    frow("tax_rate", "Effective tax rate", [tax_fc] * 5, qs.PCT1, "median effective rate")
    frow("dividend_payout", "Dividend payout ratio", [payout_last] * 5, qs.PCT1,
         f"FY{hist[-1]} ratio held (dividends only)")
    frow("total_payout", "Total payout ratio ((dividends + buybacks) / net income)",
         [total_payout_last] * 5, qs.PCT1,
         f"FY{hist[-1]} ratio held; buybacks cut the share count at the snapshot price")
    frow("buyback_price", "Buyback execution price (USD)", [price] * 5, qs.PRICE,
         "29 Dec 2026 snapshot price held; buybacks executed at market")
    for key, lab in (("efficiency_ratio", "efficiency ratio"), ("provision_pct_revenue", "provision rate"),
                     ("dividend_payout", "dividend payout ratio")):
        manifest["new_concepts"].append(dict(concept_id=key, label=lab, domain="driver",
                                             unit_type="ratio", sign_convention=None))
    r += 1
    qs.source(ws, r, 15, "Source: company filings, street consensus proxy read 30 Dec 2026, Quatremille estimates.")
    qs.finish(ws, 15, r)

    # Build
    ws = wb.create_sheet("Build")
    ws.sheet_properties.tabColor = qs.TAB_BASE
    qs.setup(ws, "Exhibit 6: JPMorgan Chase & Co. - Driver build to excess return", 13, tab_color=qs.TAB_BASE)
    qs.band(ws, 4, 2, 13, ["Line (USD m)"] + fc_years)
    for i, y in enumerate(fc_years):
        ws[f"{FC[i]}4"].number_format = qs.YEAR_E
    r = 5
    qs.section(ws, r, 2, 13, "Revenue and earnings"); r += 1
    rev_fc = r
    qs.put(ws, f"B{r}", "Total revenue", "total")
    for i in range(5):
        c = FC[i]
        prev = f"'P&L'!{hcols[-1]}{rev_row}" if i == 0 else f"{FC[i-1]}{r}"
        qs.put(ws, f"{c}{r}", f"={prev}*(1+Forecasts!{c}{drv['revenue_growth']})", "total", qs.MONEY)
    addb("revenue", "forecast", "Build", f"I{r}:M{r}", "Total revenue", f"I{r}",
         f"cols I-M = FY{fc_years[0]}E-FY{fc_years[-1]}E")
    r += 1
    qs.put(ws, f"B{r}", "Net interest income", "text")
    for i in range(5):
        c = FC[i]
        qs.put(ws, f"{c}{r}", f"={c}{rev_fc}*'P&L'!{hcols[-1]}{nil_row}/'P&L'!{hcols[-1]}{rev_row}",
               "formula", qs.MONEY)
    r += 1
    qs.put(ws, f"B{r}", "Noninterest income", "text")
    for i in range(5):
        c = FC[i]
        qs.put(ws, f"{c}{r}", f"={c}{rev_fc}-{c}{r-1}", "formula", qs.MONEY)
    r += 1
    exp_fc = r
    qs.put(ws, f"B{r}", "Noninterest expense", "text")
    for i in range(5):
        c = FC[i]
        qs.put(ws, f"{c}{r}", f"={c}{rev_fc}*Forecasts!{c}{drv['efficiency_ratio']}", "formula", qs.MONEY)
    r += 1
    prov_fc = r
    qs.put(ws, f"B{r}", "Provision for credit losses", "text")
    for i in range(5):
        c = FC[i]
        qs.put(ws, f"{c}{r}", f"={c}{rev_fc}*Forecasts!{c}{drv['provision_pct_revenue']}", "formula", qs.MONEY)
    r += 1
    pre_fc = r
    qs.put(ws, f"B{r}", "Pre-tax income", "text")
    for i in range(5):
        c = FC[i]
        qs.put(ws, f"{c}{r}", f"={c}{rev_fc}-{c}{exp_fc}-{c}{prov_fc}", "formula", qs.MONEY)
    r += 1
    tax_fc = r
    qs.put(ws, f"B{r}", "Income tax expense", "text")
    for i in range(5):
        c = FC[i]
        qs.put(ws, f"{c}{r}", f"={c}{pre_fc}*Forecasts!{c}{drv['tax_rate']}", "formula", qs.MONEY)
    r += 1
    ni_fc = r
    qs.put(ws, f"B{r}", "Net income", "total")
    for i in range(5):
        c = FC[i]
        qs.put(ws, f"{c}{r}", f"={c}{pre_fc}-{c}{tax_fc}", "total", qs.MONEY)
    addb("net_income", "forecast", "Build", f"I{r}:M{r}", "Net income", f"I{r}",
         f"cols I-M = FY{fc_years[0]}E-FY{fc_years[-1]}E")
    r += 1
    qs.section(ws, r, 2, 13, "Capital return, book value and excess return"); r += 1
    div_fc = r
    qs.put(ws, f"B{r}", "Dividends", "text")
    for i in range(5):
        c = FC[i]
        qs.put(ws, f"{c}{r}", f"={c}{ni_fc}*Forecasts!{c}{drv['dividend_payout']}", "formula", qs.MONEY)
    r += 1
    bb_fc = r
    qs.put(ws, f"B{r}", "Buybacks", "text")
    for i in range(5):
        c = FC[i]
        qs.put(ws, f"{c}{r}", f"={c}{ni_fc}*(Forecasts!{c}{drv['total_payout']}-Forecasts!{c}{drv['dividend_payout']})",
               "formula", qs.MONEY)
    r += 1
    shr_fc = r
    qs.put(ws, f"B{r}", "Shares outstanding (m)", "text")
    for i in range(5):
        c = FC[i]
        prev = f"'Balance Sheet'!{hcols[-1]}{shr_row}" if i == 0 else f"{FC[i-1]}{r}"
        qs.put(ws, f"{c}{r}", f"={prev}-{c}{bb_fc}/Forecasts!{c}{drv['buyback_price']}", "formula", qs.SHARES)
    r += 1
    dil_fc = r
    qs.put(ws, f"B{r}", "Diluted shares (m)", "text")
    for i in range(5):
        c = FC[i]
        prev = f"'P&L'!{hcols[-1]}{eps_row + 1}" if i == 0 else f"{FC[i-1]}{r}"
        qs.put(ws, f"{c}{r}", f"={prev}-{c}{bb_fc}/Forecasts!{c}{drv['buyback_price']}", "formula", qs.SHARES)
    r += 1
    bv_fc = r
    qs.put(ws, f"B{r}", "Total equity (book value)", "text")
    for i in range(5):
        c = FC[i]
        prev = f"'Balance Sheet'!{hcols[-1]}{eq_row}" if i == 0 else f"{FC[i-1]}{r}"
        qs.put(ws, f"{c}{r}", f"={prev}+{c}{ni_fc}-{c}{div_fc}-{c}{bb_fc}", "formula", qs.MONEY)
    r += 1
    bvps_fc = r
    qs.put(ws, f"B{r}", "Book value per share (USD)", "text")
    for i in range(5):
        c = FC[i]
        qs.put(ws, f"{c}{r}", f"={c}{bv_fc}/{c}{shr_fc}", "formula", qs.PRICE)
    r += 1
    eps_fc = r
    qs.put(ws, f"B{r}", "Diluted EPS (USD)", "text")
    for i in range(5):
        c = FC[i]
        qs.put(ws, f"{c}{r}", f"={c}{ni_fc}/{c}{dil_fc}", "formula", qs.EPS)
    addb("diluted_eps", "forecast", "Build", f"I{r}:M{r}", "Diluted EPS", f"I{r}",
         f"cols I-M = FY{fc_years[0]}E-FY{fc_years[-1]}E")
    r += 1
    roe_fc = r
    qs.put(ws, f"B{r}", "ROE (net income over opening book value)", "ratio")
    for i in range(5):
        c = FC[i]
        prev = f"'Balance Sheet'!{hcols[-1]}{eq_row}" if i == 0 else f"{FC[i-1]}{bv_fc}"
        qs.put(ws, f"{c}{r}", f"={c}{ni_fc}/{prev}", "ratio", qs.PCT1, italic=True)
    r += 1
    ex_fc = r
    qs.put(ws, f"B{r}", "Excess return per share ((ROE - CoE) x opening BVPS)", "text")
    for i in range(5):
        c = FC[i]
        prev = f"'Balance Sheet'!{hcols[-1]}{bvps_row}" if i == 0 else f"{FC[i-1]}{bvps_fc}"
        qs.put(ws, f"{c}{r}", f"=({c}{roe_fc}-DCF!$C$8)*{prev}", "formula", qs.PRICE)
    r += 1
    dfee_fc = r
    qs.put(ws, f"B{r}", "Discount factor", "ratio")
    for i in range(5):
        c = FC[i]
        qs.put(ws, f"{c}{r}", f"=1/(1+DCF!$C$8)^({i}+0.5)", "ratio", qs.FACTOR, italic=True)
    r += 1
    pv_fc = r
    qs.put(ws, f"B{r}", "Present value of excess return", "text")
    for i in range(5):
        c = FC[i]
        qs.put(ws, f"{c}{r}", f"={c}{ex_fc}*{c}{dfee_fc}", "formula", qs.PRICE)
    r += 2
    qs.source(ws, r, 13, "Source: company filings, Quatremille estimates. Excess-return model, no WACC.")
    qs.finish(ws, 13, r)

    # DCF (excess return)
    ws = wb.create_sheet("DCF")
    ws.sheet_properties.tabColor = qs.TAB_BASE
    qs.setup(ws, "Exhibit 7: JPMorgan Chase & Co. - Excess-return valuation and reverse DCF", 13,
             tab_color=qs.TAB_BASE)
    qs.band(ws, 4, 2, 4, ["Cost of equity and inputs", "Value", "Basis"])
    r = 5
    cap = {}
    for key, lab, val, fmt, note in [
            ("risk_free_rate", "Risk-free rate", rf, qs.PCT2, "10Y USD, 29 Dec 2026 snapshot; unchanged from v1"),
            ("erp", "Equity risk premium", erp, qs.PCT2, "Book convention; unchanged from v1"),
            ("beta", "Beta", beta, "0.00", "Published bank beta used as is; unchanged from v1"),
            ("cost_of_equity", "Cost of equity", coe, qs.PCT2, "Bank model: cost of equity only, no WACC"),
            ("terminal_growth", "Terminal growth", g, qs.PCT2, "Book convention; unchanged from v1"),
            ("shares_outstanding", "Shares (m)", shares, qs.SHARES, "Book snapshot"),
            ("price", "Price", price, qs.PRICE, "29 Dec 2026 close, book snapshot"),
            ("book_value_per_share", "Opening book value per share", bvps0, qs.PRICE,
             "Stockholders' equity over shares, FY2025")]:
        qs.put(ws, f"B{r}", lab, "text")
        qs.put(ws, f"C{r}", val, "input", fmt)
        qs.put(ws, f"D{r}", note, "text"); ws[f"D{r}"].font = qs.F_BODY
        cap[key] = f"C{r}"
        addb(key, "assumption", "DCF", f"C{r}", lab, None, None)
        r += 1
    r += 1
    qs.band(ws, r, 2, 13, ["Explicit period (excess return)"] + fc_years)
    for i, y in enumerate(fc_years):
        ws[f"{FC[i]}{r}"].number_format = qs.YEAR_E
    r += 1
    qs.put(ws, f"B{r}", "Excess return per share", "text")
    for i in range(5):
        qs.put(ws, f"{FC[i]}{r}", f"=Build!{FC[i]}{ex_fc}", "link", qs.PRICE)
    r += 1
    qs.put(ws, f"B{r}", "Present value", "text")
    for i in range(5):
        qs.put(ws, f"{FC[i]}{r}", f"=Build!{FC[i]}{pv_fc}", "link", qs.PRICE)
    pv_row = r
    r += 2
    out = {}
    def orow(metric, lab, formula, fmt=qs.MONEY, kind="formula", binding=True):
        nonlocal r
        qs.put(ws, f"B{r}", lab, "total" if kind == "total" else "text")
        qs.put(ws, f"C{r}", formula, kind, fmt)
        out[metric] = f"C{r}"
        if binding:
            addb(metric, "output", "DCF", f"C{r}", lab, f"C{r}" if str(formula).startswith("=") else None)
        r += 1
        return r - 1
    sum_pv = orow("sum_pv_excess_return", "Sum of present values of excess return",
                  f"=SUM({FC[0]}{pv_row}:{FC[-1]}{pv_row})", qs.PRICE)
    ex5 = f"Build!{FC[-1]}{ex_fc}"
    orow("terminal_excess_return", "Terminal excess return (year 5)", f"={ex5}", qs.PRICE)
    tv = orow("terminal_value", "Terminal value", f"={ex5}*(1+{cap['terminal_growth']})/"
              f"({cap['cost_of_equity']}-{cap['terminal_growth']})", qs.PRICE)
    pvt = orow("pv_terminal_value", "Discounted terminal value",
               f"=C{tv}/(1+{cap['cost_of_equity']})^5", qs.PRICE)
    sv = orow("share_value", "Value per share", f"={cap['book_value_per_share']}+C{sum_pv}+C{pvt}",
              qs.PRICE, kind="total")
    pr = orow("price", "Price", f"={cap['price']}", qs.PRICE, binding=False)
    orow("upside", "Upside / (downside)", f"=C{sv}/C{pr}-1", qs.PCT1)
    r += 1
    qs.section(ws, r, 2, 13, "What the price implies (reverse DCF)"); r += 1
    pvs = out["sum_pv_excess_return"]
    bv_open5 = f"Build!{FC[3]}{bvps_fc}"
    orow("implied_terminal_roe", "Implied terminal ROE at our terminal growth (solved on the opening book of year 5)",
         f"={cap['cost_of_equity']}+(({cap['price']}-{cap['book_value_per_share']}-C{sum_pv})"
         f"*({cap['cost_of_equity']}-{cap['terminal_growth']})*(1+{cap['cost_of_equity']})^5)"
         f"/({bv_open5}*(1+{cap['terminal_growth']}))", qs.PCT2)
    orow("implied_growth", "Implied perpetual growth of the terminal excess return",
         f"=((( {cap['price']}-{cap['book_value_per_share']}-C{sum_pv})*(1+{cap['cost_of_equity']})^5)"
         f"*{cap['cost_of_equity']}-{ex5})/(({cap['price']}-{cap['book_value_per_share']}-C{sum_pv})"
         f"*(1+{cap['cost_of_equity']})^5+{ex5})", qs.PCT2)
    r += 1
    qs.section(ws, r, 2, 13, "Terminal spread sensitivity (no perpetual excess return)"); r += 1
    co = cap["cost_of_equity"]
    tg = cap["terminal_growth"]
    fade_mult = (f"(0.8/(1+{co})^6+0.6*(1+{tg})/(1+{co})^7+0.4*(1+{tg})^2/(1+{co})^8"
                 f"+0.2*(1+{tg})^3/(1+{co})^9)")
    qs.put(ws, f"B{r}", "Value per share if the terminal excess return fades linearly to zero over years 6 to 10", "text")
    qs.put(ws, f"C{r}", f"=C{sv}-C{pvt}+(Build!{FC[-1]}{roe_fc}-{co})*Build!{FC[-1]}{bvps_fc}*{fade_mult}",
           "formula", qs.PRICE)
    fade_cell = f"C{r}"
    manifest["bindings"].append(dict(concept="share_value_fade", role="output", sheet="DCF",
                                     cell=fade_cell, label_cell=None,
                                     label="Value per share with a fading terminal excess return",
                                     formula_cell=fade_cell, axis=None))
    r += 1
    qs.put(ws, f"B{r}", "Terminal value as % of value per share", "ratio")
    qs.put(ws, f"C{r}", f"=C{pvt}/C{sv}", "ratio", qs.PCT1, italic=True)
    r += 1
    r += 1
    qs.section(ws, r, 2, 13, "Convention sensitivity (the same forecast discounted two ways)"); r += 1
    qs.put(ws, f"B{r}", "Value per share, mid-year convention (book convention)", "text")
    qs.put(ws, f"C{r}", f"={out['share_value']}", "formula", qs.PRICE); r += 1
    eoy_terms = "+".join(f"Build!{FC[i]}{ex_fc}/(1+{cap['cost_of_equity']})^{i+1}" for i in range(5))
    qs.put(ws, f"B{r}", "Value per share, end-of-year convention (sensitivity)", "text")
    qs.put(ws, f"C{r}", f"={cap['book_value_per_share']}+({eoy_terms})"
                         f"+C{tv}/(1+{cap['cost_of_equity']})^5", "formula", qs.PRICE)
    eoy_cell = f"C{r}"
    addb("share_value_eoy", "output", "DCF", eoy_cell, "Value per share, end-of-year convention",
         eoy_cell)
    r += 1
    qs.source(ws, r, 13, "Source: company filings, Quatremille estimates. Excess-return model over book "
                          "value; mid-year discounting (book convention), end-of-year value shown as a sensitivity.")
    qs.finish(ws, 13, r)
    DCF = {k: f"DCF!{v}" for k, v in cap.items()}
    DCFX = {k: f"DCF!{v}" for k, v in cap.items()}
    DCFX.update({k: f"DCF!{v}" for k, v in out.items()})

    # Scenarios
    ws = wb.create_sheet("Scenarios")
    ws.sheet_properties.tabColor = qs.TAB_BASE
    qs.setup(ws, "Exhibit 8: JPMorgan Chase & Co. - Scenarios", 13, tab_color=qs.TAB_BASE)
    qs.band(ws, 4, 2, 6, ["Scenario lever", "Bear", "Base", "Bull", "Weight"])
    qs.put(ws, "B5", "Revenue path adjustment by year 5", "text")
    qs.put(ws, "C5", -sp["level"], "input", qs.PCT1)
    qs.put(ws, "D5", 0.0, "input", qs.PCT1)
    qs.put(ws, "E5", sp["level"], "input", qs.PCT1)
    qs.put(ws, "B6", "Efficiency ratio adjustment (pts)", "text")
    qs.put(ws, "C6", 0.02, "input", qs.PCT2)
    qs.put(ws, "D6", 0.0, "input", qs.PCT2)
    qs.put(ws, "E6", -0.02, "input", qs.PCT2)
    qs.put(ws, "B7", "Probability", "text")
    for col, wt in zip("CDE", sp["weights"]):
        qs.put(ws, f"{col}7", wt, "input", qs.PCT1)
    r = 9
    vcells = []
    for bname, adjcol in [("Bear", "C"), ("Base", "D"), ("Bull", "E")]:
        qs.section(ws, r, 2, 13, f"{bname} case build"); r += 1
        qs.band(ws, r, 2, 13, [f"{bname} case"] + fc_years)
        for i, y in enumerate(fc_years):
            ws[f"{FC[i]}{r}"].number_format = qs.YEAR_E
        r += 1
        rb = {}
        lev, eff_adj = f"${adjcol}$5", f"${adjcol}$6"
        def srow(key, lab, fml, fmt=qs.MONEY, kind="formula", total=False):
            nonlocal r
            rb[key] = r
            qs.put(ws, f"B{r}", lab, "total" if total else "text")
            for i in range(5):
                qs.put(ws, f"{FC[i]}{r}", fml(i), kind, fmt)
            r += 1
            return r - 1
        srow("rev", "Total revenue",
             lambda i: f"=Build!{FC[i]}{rev_fc}*(1+{lev}*{i+1}/5)", qs.MONEY, "link", True)
        srow("exp", "Noninterest expense",
             lambda i: f"={FC[i]}{rb['rev']}*(Forecasts!{FC[i]}{drv['efficiency_ratio']}+{eff_adj})")
        srow("prov", "Provision for credit losses",
             lambda i: f"={FC[i]}{rb['rev']}*Forecasts!{FC[i]}{drv['provision_pct_revenue']}")
        srow("pre", "Pre-tax income", lambda i: f"={FC[i]}{rb['rev']}-{FC[i]}{rb['exp']}-{FC[i]}{rb['prov']}")
        srow("tax", "Income tax expense", lambda i: f"={FC[i]}{rb['pre']}*Forecasts!{FC[i]}{drv['tax_rate']}")
        srow("ni", "Net income", lambda i: f"={FC[i]}{rb['pre']}-{FC[i]}{rb['tax']}", qs.MONEY, "formula", True)
        srow("div", "Dividends",
             lambda i: f"={FC[i]}{rb['ni']}*Forecasts!{FC[i]}{drv['dividend_payout']}")
        srow("bb", "Buybacks",
             lambda i: f"={FC[i]}{rb['ni']}*(Forecasts!{FC[i]}{drv['total_payout']}-Forecasts!{FC[i]}{drv['dividend_payout']})")
        srow("shr", "Shares outstanding (m)",
             lambda i: (f"='Balance Sheet'!{hcols[-1]}{shr_row}" if i == 0 else
                        f"={FC[i-1]}{rb['shr']}") + f"-{FC[i]}{rb['bb']}/Forecasts!{FC[i]}{drv['buyback_price']}",
             qs.SHARES)
        srow("bv", "Total equity (book value)",
             lambda i: (f"='Balance Sheet'!{hcols[-1]}{eq_row}" if i == 0 else
                        f"={FC[i-1]}{rb['bv']}") + f"+{FC[i]}{rb['ni']}-{FC[i]}{rb['div']}-{FC[i]}{rb['bb']}")
        srow("dil", "Diluted shares (m)",
             lambda i: (f"='P&L'!{hcols[-1]}{eps_row + 1}" if i == 0 else
                        f"={FC[i-1]}{rb['dil']}") + f"-{FC[i]}{rb['bb']}/Forecasts!{FC[i]}{drv['buyback_price']}",
             qs.SHARES)
        srow("bvps", "Book value per share",
             lambda i: f"={FC[i]}{rb['bv']}/{FC[i]}{rb['shr']}", qs.PRICE)
        srow("eps", "Diluted EPS", lambda i: f"={FC[i]}{rb['ni']}/{FC[i]}{rb['dil']}", qs.EPS)
        srow("roe", "ROE",
             lambda i: (f"={FC[i]}{rb['ni']}/'Balance Sheet'!{hcols[-1]}{eq_row}" if i == 0 else
                        f"={FC[i]}{rb['ni']}/{FC[i-1]}{rb['bv']}"), qs.PCT1, "ratio")
        srow("ex", "Excess return per share",
             lambda i: (f"=({FC[i]}{rb['roe']}-{DCFX['cost_of_equity']})*'Balance Sheet'!{hcols[-1]}{bvps_row}"
                        if i == 0 else
                        f"=({FC[i]}{rb['roe']}-{DCFX['cost_of_equity']})*{FC[i-1]}{rb['bvps']}"), qs.PRICE)
        srow("pv", "Present value of excess return",
             lambda i: f"={FC[i]}{rb['ex']}/(1+{DCFX['cost_of_equity']})^({i}+0.5)", qs.PRICE)
        qs.put(ws, f"B{r}", "Sum of present values", "text")
        qs.put(ws, f"C{r}", f"=SUM({FC[0]}{rb['pv']}:{FC[-1]}{rb['pv']})", "formula", qs.PRICE); r += 1
        qs.put(ws, f"B{r}", "Terminal value", "text")
        qs.put(ws, f"C{r}", f"={FC[-1]}{rb['ex']}*(1+{DCFX['terminal_growth']})/"
                f"({DCFX['cost_of_equity']}-{DCFX['terminal_growth']})", "formula", qs.PRICE); r += 1
        qs.put(ws, f"B{r}", "Discounted terminal value", "text")
        qs.put(ws, f"C{r}", f"=C{r-1}/(1+{DCFX['cost_of_equity']})^5", "formula", qs.PRICE); r += 1
        qs.put(ws, f"B{r}", "Value per share", "total")
        qs.put(ws, f"C{r}", f"={DCFX['book_value_per_share']}+C{r-3}+C{r-1}", "total", qs.PRICE)
        vcells.append(f"C{r}"); r += 2
    qs.section(ws, r, 2, 13, "Probability-weighted value"); r += 1
    qs.put(ws, f"B{r}", "Weighted value per share", "total")
    qs.put(ws, f"C{r}", f"=C7*{vcells[0]}+D7*{vcells[1]}+E7*{vcells[2]}", "total", qs.PRICE)
    wv_row = r
    addb("weighted_share_value", "output", "Scenarios", f"C{wv_row}", "Weighted value per share",
         f"C{wv_row}")
    r += 2
    qs.source(ws, r, 13, "Source: Quatremille estimates. Base block ties to the DCF tab.")
    qs.finish(ws, 13, r)

    # Multiples
    ws = wb.create_sheet("Multiples")
    qs.setup(ws, "Exhibit 9: JPMorgan Chase & Co. - P/E cross-check", 13, tab_color=qs.TAB_SUPPORT)
    qs.band(ws, 4, 2, 4, ["Market multiples (29 Dec 2026 snapshot)", "Value", "Basis"])
    r = 5
    qs.put(ws, f"B{r}", "Price", "text"); qs.put(ws, f"C{r}", f"={DCF['price']}", "link", qs.PRICE); r += 1
    qs.put(ws, f"B{r}", "Shares (m)", "text"); qs.put(ws, f"C{r}", f"={DCF['shares_outstanding']}", "link", qs.SHARES); r += 1
    qs.put(ws, f"B{r}", "Market capitalisation", "text"); qs.put(ws, f"C{r}", "=C5*C6", "formula", qs.MONEY); r += 1
    qs.put(ws, f"B{r}", "Book value per share, FY" + str(hist[-1]) + "A", "text")
    qs.put(ws, f"C{r}", f"='Balance Sheet'!{hcols[-1]}{bvps_row}", "link", qs.PRICE); bv_cell = f"C{r}"; r += 1
    qs.put(ws, f"B{r}", "Price / book", "text"); qs.put(ws, f"C{r}", "=C5/C8", "formula", qs.MULT); r += 1
    qs.put(ws, f"B{r}", "Diluted EPS, FY" + str(hist[-1]) + "A", "text")
    qs.put(ws, f"C{r}", f"='P&L'!{hcols[-1]}{eps_row}", "link", qs.EPS); eps_cell = f"C{r}"; r += 1
    qs.put(ws, f"B{r}", "Price / earnings", "text"); qs.put(ws, f"C{r}", f"=C5/{eps_cell}", "formula", qs.MULT); r += 1
    r += 1
    qs.section(ws, r, 2, 13, "DCF-implied multiples"); r += 1
    qs.put(ws, f"B{r}", "DCF value per share", "text"); dcfv = f"C{r}"
    qs.put(ws, f"C{r}", f"={DCFX['share_value']}", "link", qs.PRICE); r += 1
    qs.put(ws, f"B{r}", "DCF-implied price / book", "text"); qs.put(ws, f"C{r}", f"={dcfv}/{bv_cell}", "formula", qs.MULT); r += 1
    qs.put(ws, f"B{r}", f"DCF-implied price / earnings on FY{fc_years[0]}E EPS", "text")
    qs.put(ws, f"C{r}", f"={dcfv}/Build!I{eps_fc}", "formula", qs.MULT); r += 1
    r += 1
    qs.section(ws, r, 2, 13, "Peer P/E cross-check"); r += 1
    qs.put(ws, f"B{r}", "Peer median P/E (Peers tab)", "text")
    qs.put(ws, f"C{r}", f"=Peers!D{5 + len(peers)}", "link", qs.MULT); pe_med = f"C{r}"; r += 1
    qs.put(ws, f"B{r}", f"FY{hist[-1]}A diluted EPS (trailing, same basis as the peer P/E)", "text")
    qs.put(ws, f"C{r}", f"='P&L'!{hcols[-1]}{eps_row}", "link", qs.EPS); eps_fc1 = f"C{r}"; r += 1
    qs.put(ws, f"B{r}", "Implied value per share (trailing peer P/E cross-check)", "total")
    qs.put(ws, f"C{r}", f"={pe_med}*{eps_fc1}", "total", qs.PRICE); mult_val = f"C{r}"
    addb("share_value", "output", "Multiples", mult_val, "Implied value per share (trailing peer P/E cross-check)", mult_val)
    r += 1
    qs.put(ws, f"B{r}", "DCF value per share", "text"); qs.put(ws, f"C{r}", f"={DCFX['share_value']}", "link", qs.PRICE); r += 1
    qs.put(ws, f"B{r}", "Price target (average of the two methods)", "total")
    qs.put(ws, f"C{r}", f"=AVERAGE({mult_val},{DCFX['share_value']})", "total", qs.PRICE); pt_cell = f"C{r}"
    addb("price_target", "output", "Multiples", pt_cell, "Price target (average of the two methods)", pt_cell)
    r += 1
    qs.put(ws, f"B{r}", "Upside to the price target", "text")
    qs.put(ws, f"C{r}", f"={pt_cell}/C5-1", "formula", qs.PCT1); r += 1
    r += 1
    qs.source(ws, r, 13, f"Source: {PEERS_SOURCE}; book DCF tab; Quatremille estimates.")
    qs.finish(ws, 13, r)

    # Peers
    ws = wb.create_sheet("Peers")
    qs.setup(ws, "Exhibit 10: JPMorgan Chase & Co. - Peer set", 6, tab_color=qs.TAB_SUPPORT)
    qs.band(ws, 4, 2, 5, ["Peer", "EV / EBITDA", "P / E", "Source"])
    r = 5
    for tick, ev, pe in peers:
        qs.put(ws, f"B{r}", tick, "text")
        if pe is not None:
            qs.put(ws, f"D{r}", pe, "input", qs.MULT)
        qs.put(ws, f"E{r}", PEERS_SOURCE, "text"); ws[f"E{r}"].font = qs.F_BODY
        r += 1
    qs.put(ws, f"B{r}", "Peer median", "total")
    if any(ev is not None for _, ev, _ in peers):
        qs.put(ws, f"C{r}", f"=MEDIAN(C5:C{r-1})", "total", qs.MULT)
    qs.put(ws, f"D{r}", f"=MEDIAN(D5:D{r-1})", "total", qs.MULT)
    r += 2
    qs.source(ws, r, 6, f"Source: {PEERS_SOURCE}. Banks: P/E only, EV/EBITDA not applicable.")
    qs.finish(ws, 6, r)

    # Consensus
    ws = wb.create_sheet("Consensus")
    qs.setup(ws, "Exhibit 11: JPMorgan Chase & Co. - Street consensus (free proxy)", 5,
             tab_color=qs.TAB_SUPPORT)
    qs.band(ws, 4, 2, 4, ["Street consensus", "Value", "Source"])
    r = 5
    qs.put(ws, f"B{r}", "Source note", "text"); qs.put(ws, f"C{r}", CONSENSUS_SOURCE, "text"); r += 1
    cc = {}
    def crow(key, lab, val, fmt, kind="input"):
        nonlocal r
        qs.put(ws, f"B{r}", lab, "text"); qs.put(ws, f"C{r}", val, kind, fmt)
        cc[key] = f"C{r}"; r += 1
    crow("pt_low", "Price target, low", cons["pt_low"], qs.PRICE)
    crow("pt_avg", "Price target, average", cons["pt_avg"], qs.PRICE)
    crow("pt_med", "Price target, median", cons["pt_median"], qs.PRICE)
    crow("pt_high", "Price target, high", cons["pt_high"], qs.PRICE)
    crow("n", "Analysts contributing", cons["n"], "0")
    crow("rating", "Consensus rating", cons["rating"], None, "text")
    crow("rev", f"Consensus revenue FY{cons['year']}E (USD m)", cons["rev_avg"], qs.MONEY)
    crow("growth", "Consensus revenue growth", cons["rev_growth"], qs.PCT1)
    crow("eps", f"Consensus adjusted EPS FY{cons['year']}E", cons["eps_avg"], qs.EPS)
    crow("our_rev", f"Our base revenue FY{fc_years[0]}E", f"=Build!I{rev_fc}", qs.MONEY, "link")
    crow("our_eps", f"Our base EPS FY{fc_years[0]}E", f"=Build!I{eps_fc}", qs.EPS, "link")
    crow("gap", "Gap: consensus less our base revenue", f"={cc['rev']}-{cc['our_rev']}", qs.MONEY, "formula")
    crow("gap_pct", "Gap %: consensus against our base revenue", f"={cc['rev']}/{cc['our_rev']}-1", qs.PCT1, "formula")
    crow("eps_gap_pct", "Gap %: consensus adjusted EPS against our GAAP base EPS (indicative only)", f"={cc['eps']}/{cc['our_eps']}-1", qs.PCT1, "formula")
    crow("pt_dcf", "Consensus target less our DCF value", f"={cc['pt_avg']}-{DCFX['share_value']}", qs.PRICE, "formula")
    crow("pt_pt", "Consensus target less our price target", f"={cc['pt_avg']}-Multiples!{pt_cell}", qs.PRICE, "formula")
    crow("pt_up", "Consensus target implied upside at the price", f"={cc['pt_avg']}/{DCF['price']}-1", qs.PCT1, "formula")
    r += 1
    qs.source(ws, r, 5, f"Source: {CONSENSUS_SOURCE}.")
    qs.finish(ws, 5, r)

    outdir = f"{ROOT}/goldset/JPM/recalc_v2"
    os.makedirs(outdir, exist_ok=True)
    raw = f"{ROOT}/goldset/JPM/JPM_institutional_v2.xlsx"
    wb.save(raw)
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx", "--outdir", outdir, raw],
                   check=True, capture_output=True)
    recalc = f"{outdir}/JPM_institutional_v2.xlsx"
    wv = openpyxl.load_workbook(recalc, data_only=True)
    wf = openpyxl.load_workbook(recalc, data_only=False)
    cv = lambda s, c: wv[s][c].value

    for key, row in drv.items():
        for i, y in enumerate(fc_years):
            u_ = "currency" if key == "buyback_price" else "ratio"
            manifest["assumptions"].append(dict(
                concept=key, scenario="base", value=float(cv("Forecasts", f"{FC[i]}{row}")),
                unit=u_, basis="analyst", from_year=y, to_year=y,
                source_note=fnotes[key], binding_key=(key, "assumption", "Forecasts")))
    unit_map = dict(shares_outstanding="count", price="currency",
                    book_value_per_share="per_share")
    for b in manifest["bindings"]:
        if b["sheet"] == "DCF" and b["role"] == "assumption":
            val = cv("DCF", b["cell"])
            manifest["assumptions"].append(dict(
                concept=b["concept"], scenario="base", value=float(val),
                unit=unit_map.get(b["concept"], "ratio"),
                basis=("formula" if b["concept"] == "cost_of_equity" else
                       {"beta": "damodaran_industry", "erp": "convention",
                        "terminal_growth": "convention"}.get(b["concept"], "market")),
                from_year=None, to_year=None, source_note="v1 carry-over",
                binding_key=(b["concept"], "assumption", "DCF")))
    for b in manifest["bindings"]:
        if b["role"] == "forecast":
            row0 = int("".join(ch for ch in b["cell"].split(":")[0] if ch.isdigit()))
            for i, y in enumerate(fc_years):
                cell = f"{FC[i]}{row0}"
                manifest["estimates"].append(dict(
                    concept=b["concept"], scenario="base", year=y,
                    value=float(cv("Build", cell)),
                    unit="USD_millions" if b["concept"] != "diluted_eps" else "USD/share",
                    formula=wf["Build"][cell].value if str(wf["Build"][cell].value).startswith("=") else None,
                    binding_key=(b["concept"], "forecast", "Build")))
    for method, metric, cell in [
            ("excess_return", "sum_pv_excess_return", f"C{sum_pv}"),
            ("excess_return", "terminal_value", f"C{tv}"),
            ("excess_return", "pv_terminal_value", f"C{pvt}"),
            ("excess_return", "share_value", f"C{sv}"),
            ("excess_return", "upside", f"C{pr + 1}")]:
        manifest["valuations"].append(dict(
            scenario="base", method=method, metric=metric, value=float(cv("DCF", cell)),
            sheet="DCF", cell=cell, binding_key=(metric, "output", "DCF")))
    manifest["valuations"].append(dict(scenario="base", method="reverse_dcf",
                                       metric="implied_roe", value=float(cv("DCF", out["implied_terminal_roe"])),
                                       sheet="DCF", cell=out["implied_terminal_roe"],
                                       binding_key=("implied_terminal_roe", "output", "DCF")))
    manifest["valuations"].append(dict(scenario="base", method="reverse_dcf",
                                       metric="implied_growth", value=float(cv("DCF", out["implied_growth"])),
                                       sheet="DCF", cell=out["implied_growth"],
                                       binding_key=("implied_growth", "output", "DCF")))
    manifest["valuations"].append(dict(scenario="base", method="multiples", metric="share_value",
                                       value=float(cv("Multiples", mult_val)), sheet="Multiples",
                                       cell=mult_val, binding_key=("share_value", "output", "Multiples")))
    manifest["valuations"].append(dict(scenario="base", method="multiples", metric="price_target",
                                       value=float(cv("Multiples", pt_cell)), sheet="Multiples",
                                       cell=pt_cell, binding_key=("price_target", "output", "Multiples")))
    manifest["valuations"].append(dict(scenario="base", method="excess_return",
                                       metric="share_value_fade", value=float(cv("DCF", fade_cell)),
                                       sheet="DCF", cell=fade_cell,
                                       binding_key=("share_value_fade", "output", "DCF")))
    manifest["valuations"].append(dict(scenario="base", method="excess_return",
                                       metric="share_value_eoy", value=float(cv("DCF", eoy_cell)),
                                       sheet="DCF", cell=eoy_cell, binding_key=("share_value_eoy", "output", "DCF")))
    manifest["valuations"].append(dict(scenario="base", method="synthesis",
                                       metric="weighted_share_value",
                                       value=float(cv("Scenarios", f"C{wv_row}")), sheet="Scenarios",
                                       cell=f"C{wv_row}", binding_key=("weighted_share_value", "output", "Scenarios")))
    manifest["consensus"] = [
        dict(kind="average", rating=cons["rating"], price_target=cons["pt_avg"], n_analysts=cons["n"]),
        dict(kind="median", rating=None, price_target=cons["pt_median"], n_analysts=None),
        dict(kind="high", rating=None, price_target=cons["pt_high"], n_analysts=None),
        dict(kind="low", rating=None, price_target=cons["pt_low"], n_analysts=None)]
    manifest["new_concepts"] += [
        dict(concept_id="weighted_share_value", label="Probability-weighted value per share",
             domain="valuation", unit_type="per_share", sign_convention=None),
        dict(concept_id="price_target", label="Price target", domain="valuation",
             unit_type="per_share", sign_convention=None),
        dict(concept_id="sum_pv_excess_return", label="Sum of PV of excess return", domain="valuation",
             unit_type="currency", sign_convention=None),
        dict(concept_id="terminal_excess_return", label="Terminal excess return", domain="valuation",
             unit_type="per_share", sign_convention=None),
        dict(concept_id="implied_roe", label="Implied terminal ROE at the price", domain="valuation",
             unit_type="ratio", sign_convention=None),
        dict(concept_id="implied_growth", label="Implied terminal growth at the price",
             domain="valuation", unit_type="ratio", sign_convention=None),
        dict(concept_id="share_value_eoy", label="Value per share, end-of-year convention",
             domain="valuation", unit_type="per_share", sign_convention=None),
        dict(concept_id="share_value_fade", label="Value per share with a fading terminal excess return",
             domain="valuation", unit_type="per_share", sign_convention=None),
        dict(concept_id="book_value_per_share", label="Book value per share", domain="valuation",
             unit_type="per_share", sign_convention=None),
        dict(concept_id="efficiency_ratio", label="Efficiency ratio", domain="driver",
             unit_type="ratio", sign_convention=None),
        dict(concept_id="provision_pct_revenue", label="Provision % of revenue", domain="driver",
             unit_type="ratio", sign_convention=None),
        dict(concept_id="dividend_payout", label="Dividend payout ratio", domain="driver",
             unit_type="ratio", sign_convention=None),
        dict(concept_id="total_payout", label="Total payout ratio (dividends + buybacks) / net income",
             domain="driver", unit_type="ratio", sign_convention=None),
        dict(concept_id="buyback_price", label="Buyback execution price", domain="driver",
             unit_type="currency", sign_convention=None),
    ]
    # rate sensitivity: rerun the excess-return model at CoE + 100 bp
    def val_at(c2):
        # replay of the Build mechanics: buybacks cut shares at the snapshot price, book rolls by
        # net income less dividends and buybacks, mid-year discounting (book convention)
        nis = [cv("Build", f"{FC[i]}{ni_fc}") for i in range(5)]
        dp = cv("Forecasts", f"I{drv['dividend_payout']}")
        tp = cv("Forecasts", f"I{drv['total_payout']}")
        px = cv("Forecasts", f"I{drv['buyback_price']}")
        s_prev, bv_prev, bvps_prev = shares, eq[-1], bvps0
        pv = 0.0
        ex_last = 0.0
        for i in range(5):
            dv = nis[i] * dp
            bbx = nis[i] * (tp - dp)
            s_cur = s_prev - bbx / px
            bv_cur = bv_prev + nis[i] - dv - bbx
            roe = nis[i] / bv_prev
            ex = (roe - c2) * bvps_prev
            pv += ex / (1 + c2) ** (i + 0.5)
            s_prev, bv_prev, bvps_prev = s_cur, bv_cur, bv_cur / s_cur
            ex_last = ex
        tv = ex_last * (1 + g) / (c2 - g)
        return bvps0 + pv + tv / (1 + c2) ** 5
    v0 = val_at(coe)
    v1 = val_at(coe + 0.01)
    manifest["extra_change_log"] = [dict(
        concept_id="__discount_convention__", year="all", old="end-of-year (v2)",
        new="mid-year (book convention); end-of-year kept as a sensitivity row",
        reason="align the bank model to the book discount convention")]
    manifest["rate_sensitivity_override"] = dict(
        sensitivity=round((v1 / v0 - 1) * 100, 3),
        note=f"excess-return value recomputed at cost of equity +100 bp (CoE {coe:.4f} to {coe+0.01:.4f})")
    mpath = f"{ROOT}/goldset/JPM/JPM_institutional_v2_manifest.json"
    json.dump(manifest, open(mpath, "w"), indent=1, default=str)
    print("built", recalc, "bindings", len(manifest["bindings"]),
          "assumptions", len(manifest["assumptions"]), "estimates", len(manifest["estimates"]),
          "valuations", len(manifest["valuations"]))
    print("value/share", cv("DCF", f"C{sv}"), "implied ROE",
          cv("DCF", out["implied_terminal_roe"]), "implied g", cv("DCF", out["implied_growth"]),
          "weighted", cv("Scenarios", f"C{wv_row}"), "rate sens", manifest["rate_sensitivity_override"])
    con.close()


if __name__ == "__main__":
    main()
