#!/usr/bin/env python3
"""Build the Costco generated model workbook (template of the NVIDIA gold model).

Statements filled from the SEC XBRL extraction; FCFF and NWC history built as
formulas; forecast drivers pinned to the 10-year median by default (the analyst
overwrites them); DCF block ready for WACC, g, net debt and price.

Usage:
  python build_cost_model.py
"""
import json

import openpyxl
from openpyxl.styles import Font

FIN = "/root/.hermes/profiles/thesis/workspace/goldset/COST/cost_financials.json"
OUT = "/root/.hermes/profiles/thesis/workspace/goldset/COST/COST_model_v1.xlsx"

YEARS = [f"FY{y}" for y in range(2017, 2027)]        # B..K


def main():
    D = json.load(open(FIN))
    Y = D["years"]
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    bold = Font(bold=True)

    def sheet(name):
        ws = wb.create_sheet(name)
        return ws

    # ---------------- Income Statement ----------------
    ws = sheet("Income Statement")
    ws["A1"] = "Line item"
    for i, fy in enumerate(YEARS):
        ws.cell(1, 2 + i, fy)
    ws.cell(1, 12, "Source")
    rows = [("Revenue", "revenue", 2), ("Cost of revenue", "cost_of_revenue", 3),
            ("Gross profit", None, 4), ("SG&A", "sga", 5), ("Operating income", "operating_income", 6),
            ("Income tax", "income_tax", 7), ("Net income", "net_income", 8),
            ("Diluted EPS", "diluted_eps", 9), ("Diluted shares outstanding", "diluted_shares", 10)]
    for label, key, r in rows:
        ws.cell(r, 1, label)
        for i, fy in enumerate(YEARS):
            c = ws.cell(r, 2 + i)
            if key:
                v = Y[fy]["income_statement"].get(key)
                if v is not None:
                    c.value = round(v / 1e6, 3) if key != "diluted_eps" else v
            else:
                c.value = f"={openpyxl.utils.get_column_letter(2 + i)}2-{openpyxl.utils.get_column_letter(2 + i)}3"
    for r in (2, 3, 6, 7, 8, 9, 10):
        ws.cell(r, 12, "10-K XBRL")

    # ---------------- Balance Sheet ----------------
    ws = sheet("Balance Sheet")
    ws["A1"] = "Line item"
    for i, fy in enumerate(YEARS):
        ws.cell(1, 2 + i, fy)
    bs = [("Cash and cash equivalents", "cash", 2), ("Short-term investments", "short_term_investments", 3),
          ("Accounts receivable", "accounts_receivable", 4), ("Inventory", "inventory", 5),
          ("Property & equipment, net", "ppe_net", 6), ("Total assets", "total_assets", 7),
          ("Accounts payable", "accounts_payable", 8), ("Long-term debt", "long_term_debt", 9),
          ("Total liabilities", "total_liabilities", 10), ("Stockholders' equity", "equity", 11)]
    for label, key, r in bs:
        ws.cell(r, 1, label)
        for i, fy in enumerate(YEARS):
            v = Y[fy]["balance_sheet"].get(key)
            if v is not None:
                ws.cell(r, 2 + i, round(v / 1e6, 3))

    # ---------------- Cash Flow ----------------
    ws = sheet("Cash Flow")
    ws["A1"] = "Line item"
    for i, fy in enumerate(YEARS):
        ws.cell(1, 2 + i, fy)
    cf = [("Depreciation and amortization", "dna", 2), ("Stock-based compensation", "sbc", 3),
          ("Cash from operations", "cfo", 4), ("Capital expenditures", "capex", 5)]
    for label, key, r in cf:
        ws.cell(r, 1, label)
        for i, fy in enumerate(YEARS):
            v = Y[fy]["cash_flow"].get(key)
            if v is not None:
                ws.cell(r, 2 + i, round(v / 1e6, 3))

    def L(c):
        from openpyxl.utils import get_column_letter as g
        return g(c)

    # ---------------- FCFF ----------------
    ws = sheet("FCFF")
    ws["A1"] = "Line item"
    for i, fy in enumerate(YEARS):
        ws.cell(1, 2 + i, fy)
    for j, h in enumerate(["Avg 3Y", "Median", "Last"]):
        ws.cell(1, 13 + j, h)
    for i in range(5):
        ws.cell(1, 17 + i, f"FY{2027 + i}E")
    # columns: B..K hist (2..11), M=13 avg, N=14 med, O=15 last, Q..U=17..21 forecast

    def hist(col, row):  # col index 2..11 -> letter
        return L(col)

    # 2 Revenue
    for i in range(10):
        ws.cell(2, 2 + i, f"='Income Statement'!{L(2 + i)}2")
        ws.cell(3, 2 + i, None if i == 0 else f"=({L(2 + i)}2-{L(1 + i)}2)/{L(1 + i)}2")
    # 4 COGS
    for i in range(10):
        ws.cell(4, 2 + i, f"='Income Statement'!{L(2 + i)}3")
        ws.cell(5, 2 + i, f"={L(2 + i)}4/{L(2 + i)}2")
        ws.cell(6, 2 + i, f"={L(2 + i)}2-{L(2 + i)}4")
        ws.cell(7, 2 + i, f"={L(2 + i)}6/{L(2 + i)}2")
        ws.cell(8, 2 + i, f"='Income Statement'!{L(2 + i)}5")
        ws.cell(9, 2 + i, f"={L(2 + i)}8/{L(2 + i)}2")
        ws.cell(10, 2 + i, f"={L(2 + i)}6-{L(2 + i)}8")
        ws.cell(11, 2 + i, f"={L(2 + i)}10/{L(2 + i)}2")
        ws.cell(12, 2 + i, f"='Cash Flow'!{L(2 + i)}2")
        ws.cell(13, 2 + i, f"={L(2 + i)}12/{L(2 + i)}2")
        ws.cell(14, 2 + i, f"={L(2 + i)}10+{L(2 + i)}12")
        ws.cell(15, 2 + i, f"={L(2 + i)}14/{L(2 + i)}2")
        ws.cell(16, 2 + i, f"='Income Statement'!{L(2 + i)}7")
        ws.cell(17, 2 + i, f"=IF({L(2 + i)}10=0,0,{L(2 + i)}16/{L(2 + i)}10)")
        ws.cell(18, 2 + i, f"={L(2 + i)}10-{L(2 + i)}16")
        ws.cell(19, 2 + i, f"={L(2 + i)}18/{L(2 + i)}2")
        ws.cell(20, 2 + i, f"='Cash Flow'!{L(2 + i)}5")
        ws.cell(21, 2 + i, f"={L(2 + i)}20/{L(2 + i)}2")
        ws.cell(22, 2 + i, f"=NWC!{L(2 + i)}6")
        ws.cell(23, 2 + i, f"={L(2 + i)}18+{L(2 + i)}12-{L(2 + i)}20-{L(2 + i)}22")
        ws.cell(24, 2 + i, f"={L(2 + i)}23/{L(2 + i)}2")
    labels = {2: "Revenue", 3: "% growth", 4: "COGS", 5: "% revenue", 6: "Gross profit",
              7: "Gross margin", 8: "SG&A", 9: "% revenue", 10: "EBIT", 11: "EBIT margin",
              12: "D&A", 13: "% revenue", 14: "EBITDA", 15: "EBITDA margin", 16: "Taxes",
              17: "Tax rate", 18: "NOPAT", 19: "% revenue", 20: "Capex", 21: "% revenue",
              22: "Change in NWC", 23: "FCFF", 24: "FCFF margin"}
    for r, lab in labels.items():
        ws.cell(r, 1, lab).font = bold
        # stats: M avg3Y, N median, O last
        rng = f"{L(2)}{r}:{L(11)}{r}" if r != 3 else f"{L(3)}{r}:{L(11)}{r}"
        ws.cell(r, 13, f"=AVERAGE({L(9)}{r}:{L(11)}{r})")
        ws.cell(r, 14, f"=MEDIAN({rng})")
        ws.cell(r, 15, f"={L(11)}{r}")
    # forecast block Q..U (cols 17..21), 5 years; Forecasts cols B..F
    for k in range(5):
        c = 17 + k
        prev = "K" if k == 0 else L(c - 1)
        fcol = L(2 + k)  # Forecasts col B..F
        ws.cell(2, c, f"={prev}2*(1+Forecasts!{fcol}2)")
        ws.cell(3, c, f"={prev}2=0,0,({L(c)}2-{prev}2)/{prev}2)" if False else f"=({L(c)}2-{prev}2)/{prev}2")
        ws.cell(6, c, f"={L(c)}2*Forecasts!{fcol}3")
        ws.cell(4, c, f"={L(c)}2-{L(c)}6")
        ws.cell(5, c, f"={L(c)}4/{L(c)}2")
        ws.cell(7, c, f"={L(c)}6/{L(c)}2")
        ws.cell(8, c, f"={L(c)}2*Forecasts!{fcol}4")
        ws.cell(9, c, f"={L(c)}8/{L(c)}2")
        ws.cell(10, c, f"={L(c)}6-{L(c)}8")
        ws.cell(11, c, f"={L(c)}10/{L(c)}2")
        ws.cell(12, c, f"={L(c)}2*Forecasts!{fcol}5")
        ws.cell(13, c, f"={L(c)}12/{L(c)}2")
        ws.cell(14, c, f"={L(c)}10+{L(c)}12")
        ws.cell(15, c, f"={L(c)}14/{L(c)}2")
        ws.cell(16, c, f"=MAX(0,{L(c)}10)*Forecasts!{fcol}6")
        ws.cell(17, c, f"=IF({L(c)}10=0,0,{L(c)}16/{L(c)}10)")
        ws.cell(18, c, f"={L(c)}10-{L(c)}16")
        ws.cell(19, c, f"={L(c)}18/{L(c)}2")
        ws.cell(20, c, f"={L(c)}2*Forecasts!{fcol}7")
        ws.cell(21, c, f"={L(c)}20/{L(c)}2")
        ws.cell(22, c, f"=NWC!{L(c)}6")
        ws.cell(23, c, f"={L(c)}18+{L(c)}12-{L(c)}20-{L(c)}22")
        ws.cell(24, c, f"={L(c)}23/{L(c)}2")

    # ---------------- NWC ----------------
    ws = sheet("NWC")
    ws["A1"] = "Line item"
    for i, fy in enumerate(YEARS):
        ws.cell(1, 2 + i, fy)
    for j, h in enumerate(["Avg 3Y", "Median", "Last"]):
        ws.cell(1, 13 + j, h)
    for i in range(5):
        ws.cell(1, 17 + i, f"FY{2027 + i}E")
    for i in range(10):
        c = 2 + i
        ws.cell(2, c, f"='Balance Sheet'!{L(c)}4")
        ws.cell(3, c, f"='Balance Sheet'!{L(c)}5")
        ws.cell(4, c, f"='Balance Sheet'!{L(c)}8")
        ws.cell(5, c, f"={L(c)}2+{L(c)}3-{L(c)}4")
        if i > 0:
            ws.cell(6, c, f"={L(c)}5-{L(c - 1)}5")
        ws.cell(7, c, f"=IF(FCFF!{L(c)}2=0,0,365*{L(c)}2/FCFF!{L(c)}2)")
        ws.cell(8, c, f"=IF(FCFF!{L(c)}2=0,0,{L(c)}3/FCFF!{L(c)}2)")
        ws.cell(9, c, f"=IF(FCFF!{L(c)}4=0,0,365*{L(c)}4/FCFF!{L(c)}4)")
    nwc_labels = {2: "Accounts receivable", 3: "Inventory", 4: "Accounts payable",
                  5: "Net working capital", 6: "Change in NWC", 7: "DSO (days)",
                  8: "Inventory % revenue", 9: "DPO (days)"}
    for r, lab in nwc_labels.items():
        ws.cell(r, 1, lab).font = bold
        rng = f"{L(2)}{r}:{L(11)}{r}" if r != 6 else f"{L(3)}{r}:{L(11)}{r}"
        ws.cell(r, 13, f"=AVERAGE({L(9)}{r}:{L(11)}{r})")
        ws.cell(r, 14, f"=MEDIAN({rng})")
        ws.cell(r, 15, f"={L(11)}{r}")
    # forecast block
    for k in range(5):
        c = 17 + k
        prev = 15 + k  # O for k=0
        ws.cell(7, c, "=$N$7")
        ws.cell(8, c, "=$N$8")
        ws.cell(9, c, "=$N$9")
        ws.cell(2, c, f"=FCFF!{L(c)}2*{L(c)}7/365")
        ws.cell(3, c, f"=FCFF!{L(c)}2*{L(c)}8")
        ws.cell(4, c, f"=FCFF!{L(c)}4*{L(c)}9/365")
        ws.cell(5, c, f"={L(c)}2+{L(c)}3-{L(c)}4")
        ws.cell(6, c, f"={L(c)}5-{L(prev)}5")

    # ---------------- Forecasts ----------------
    ws = sheet("Forecasts")
    ws["A1"] = "Driver"
    for k in range(5):
        ws.cell(1, 2 + k, f"FY{2027 + k}E")
    ws.cell(1, 7, "Source")
    drv = [("Revenue growth", "FCFF!$N$3"), ("Gross margin", "FCFF!$N$7"),
           ("SG&A % of revenue", "FCFF!$N$9"), ("D&A % of revenue", "FCFF!$N$13"),
           ("Tax rate", "FCFF!$N$17"), ("Capex % of revenue", "FCFF!$N$21")]
    for i, (lab, ref) in enumerate(drv, start=2):
        ws.cell(i, 1, lab).font = bold
        for k in range(5):
            ws.cell(i, 2 + k, f"={ref}")
        ws.cell(i, 7, "median 10Y (generated default; overwrite)")

    # ---------------- Forecasts Analysts ----------------
    ws = sheet("Forecasts Analysts")
    ws["A1"] = "Metric"
    ws["B1"] = "FY2027E"
    ws["C1"] = "FY2028E"
    ws["D1"] = "Source"
    for i, lab in enumerate(["Revenue", "EPS", "EBITDA", "FCF"], start=2):
        ws.cell(i, 1, lab)

    # ---------------- DCF ----------------
    ws = sheet("DCF")
    ws["A1"] = "Item"
    ws["B1"] = "Value"
    ws["C1"] = "Source / note"
    ws["A2"] = "Forecast period (years)"
    ws["B2"] = 5
    ws["A3"] = "WACC"
    ws["A4"] = "Terminal growth rate"
    ws["A6"] = "Sum of discounted FCFF"
    ws["B6"] = "=SUM(G3:G7)"
    ws["A7"] = "Terminal value"
    ws["B7"] = "=FCFF!U23*(1+$B$4)/($B$3-$B$4)"
    ws["A8"] = "Discounted terminal value"
    ws["B8"] = "=B7/(1+$B$3)^5"
    ws["A9"] = "Enterprise value"
    ws["B9"] = "=B6+B8"
    ws["A10"] = "Less: net debt"
    ws["A11"] = "Less: minority interest"
    ws["B11"] = 0
    ws["A12"] = "Equity value"
    ws["B12"] = "=B9-B10-B11"
    ws["A13"] = "Diluted shares outstanding"
    ws["B13"] = "='Income Statement'!K10"
    ws["A14"] = "Value per share"
    ws["B14"] = "=B12/B13"
    ws["A15"] = "Current price"
    ws["A16"] = "Upside / (downside)"
    ws["B16"] = "=B14/B15-1"
    ws["E2"] = "Period"
    ws["F2"] = "Discount factor"
    ws["G2"] = "Discounted FCFF"
    for i in range(5):
        r = 3 + i
        ws.cell(r, 5, 0.5 + i)
        ws.cell(r, 6, f"=1/(1+$B$3)^E{r}")
        ws.cell(r, 7, f"=FCFF!{L(17 + i)}23*F{r}")

    # ---------------- WACC ----------------
    ws = sheet("WACC")
    ws["A1"] = "Item"
    ws["B1"] = "Value"
    ws["C1"] = "Source / note"
    for i, lab in enumerate(["Risk-free rate", "Equity risk premium", "Levered beta",
                             "Cost of equity (CAPM)", "Cost of debt (pre-tax)",
                             "Marginal tax rate", "After-tax cost of debt", "Equity weight",
                             "Debt weight", "WACC"], start=2):
        ws.cell(i, 1, lab)
    ws["B5"] = "=B2+B4*B3"
    ws["B8"] = "=B6*(1-B7)"
    ws["B11"] = "=B9*B5+B10*B8"

    # ---------------- ERP ----------------
    ws = sheet("ERP")
    ws["A1"] = "Country"
    ws["B1"] = "ERP (Damodaran)"
    ws["C1"] = "Source"
    for i, c in enumerate(["United States", "Eurozone", "Germany", "France",
                           "United Kingdom", "China", "Japan", "Global"], start=2):
        ws.cell(i, 1, c)

    # ---------------- Beta ----------------
    ws = sheet("Beta")
    ws["A1"] = "Item"
    ws["B1"] = "Value"
    ws["C1"] = "Source / note"
    for i, lab in enumerate(["Raw (levered) beta - peers", "Unlevered beta (avg peers)",
                             "Debt / equity", "Tax rate", "Relevered beta"], start=2):
        ws.cell(i, 1, lab)

    # ---------------- Peers ----------------
    ws = sheet("Peers")
    ws["A1"] = "Company"
    for j, h in enumerate(["Ticker", "Market cap", "Enterprise value", "EV/Sales",
                           "EV/EBITDA", "P/E", "Source"], start=2):
        ws.cell(1, j, h)

    # order sheets like the NVIDIA gold model
    order = ["Peers", "DCF", "FCFF", "NWC", "WACC", "ERP", "Beta", "Forecasts",
             "Forecasts Analysts", "Income Statement", "Balance Sheet", "Cash Flow"]
    wb._sheets = [wb[n] for n in order]
    wb.save(OUT)
    print("saved", OUT)


if __name__ == "__main__":
    main()
