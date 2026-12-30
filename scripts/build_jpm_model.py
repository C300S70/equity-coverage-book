#!/usr/bin/env python3
"""Build the JPMorgan Chase bank model workbook (equity-side, excess return over book value).

No enterprise value, no FCFF, no WACC: a bank's liabilities are its raw material, so the
valuation stands on equity alone. This is the heterogeneity test of the book.
"""
import json

import openpyxl
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter as L

FIN = "/root/.hermes/profiles/thesis/workspace/goldset/JPM/jpm_financials.json"
OUT = "/root/.hermes/profiles/thesis/workspace/goldset/JPM/JPM_model_v1.xlsx"
YEARS = ["FY2021", "FY2022", "FY2023", "FY2024", "FY2025"]
H0, NH, STAT0, FC0 = 2, 5, 8, 12
FC_YEARS = [f"FY{y}E" for y in range(2026, 2031)]
PRICE = 311.19
SHARES_OUT = 2696.0  # CommonStockSharesOutstanding, 31 Dec 2025, millions

IS_ROWS = [("Net interest income", "nil", 2),
           ("Noninterest income", "noninterest_income", 3),
           ("Total net revenue", None, 4),
           ("Noninterest expense", "noninterest_expense", 5),
           ("Provision for credit losses", "provision", 6),
           ("Income before income taxes", None, 7),
           ("Income tax expense", "income_tax", 8),
           ("Net income", None, 9),
           ("Diluted earnings per share (USD)", None, 10),
           ("Diluted weighted average shares (m)", "shares_diluted", 11),
           ("Effective tax rate", None, 12)]

BS_ROWS = [("Total assets", "assets", 2),
           ("Deposits", "deposits", 3),
           ("Total liabilities", "liabilities", 4),
           ("Stockholders equity", "equity", 5),
           ("Shares outstanding (m)", "shares_outstanding", 6),
           ("Book value per share (USD)", None, 7),
           ("Deposits as % of total assets", None, 9),
           ("Equity as % of total assets", None, 10)]

CF_ROWS = [("Share repurchases", "buybacks", 2),
           ("Dividends paid on common stock", "dividends_paid", 3)]


def main():
    D = json.load(open(FIN))
    Y = D["years"]
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    bold = Font(bold=True)

    def head(ws, label):
        ws.cell(1, 1, label)
        for i, fy in enumerate(YEARS):
            ws.cell(1, H0 + i, fy)
        for i, fy in enumerate(FC_YEARS):
            ws.cell(1, FC0 + i, fy)
        for j, h in enumerate(["Avg 5Y", "Median", "Last"]):
            ws.cell(1, STAT0 + j, h)
        ws.cell(1, STAT0 + 3, "Source")

    ws = wb.create_sheet("Income Statement")
    head(ws, "Line item")
    for label, key, r in IS_ROWS:
        ws.cell(r, 1, label)
        for i in range(NH):
            c, cl = H0 + i, L(H0 + i)
            if key:
                v = Y[YEARS[i]]["income_statement"].get(key)
                if v is not None:
                    ws.cell(r, c, round(v / 1e6, 3) if key != "shares_diluted" else round(v / 1e6, 1))
                    ws.cell(r, STAT0 + 3, "SEC XBRL")
            elif r == 4:
                ws.cell(r, c, f"={cl}2+{cl}3")
            elif r == 7:
                ws.cell(r, c, f"={cl}4-{cl}5-{cl}6")
            elif r == 9:
                ws.cell(r, c, f"={cl}7-{cl}8")
            elif r == 10:
                ws.cell(r, c, f"={cl}9/{cl}11")
            elif r == 12:
                ws.cell(r, c, f"=IF({cl}7=0,0,{cl}8/{cl}7)")

    ws = wb.create_sheet("Balance Sheet")
    head(ws, "Line item")
    for label, key, r in BS_ROWS:
        ws.cell(r, 1, label)
        for i in range(NH):
            c, cl = H0 + i, L(H0 + i)
            if key:
                v = Y[YEARS[i]]["balance_sheet"].get(key)
                if v is not None:
                    ws.cell(r, c, round(v / 1e6, 3))
                    ws.cell(r, STAT0 + 3, "SEC XBRL")
            elif r == 7:
                ws.cell(r, c, f"='Balance Sheet'!{cl}5/{cl}6")
            elif r == 9:
                ws.cell(r, c, f"={cl}3/{cl}2")
            elif r == 10:
                ws.cell(r, c, f"={cl}5/{cl}2")

    ws = wb.create_sheet("Cash Flow")
    head(ws, "Line item")
    for label, key, r in CF_ROWS:
        ws.cell(r, 1, label)
        for i in range(NH):
            v = Y[YEARS[i]]["cash_flow"].get(key)
            if v is not None:
                ws.cell(r, H0 + i, round(v / 1e6, 3))

    # ---- Ratios and forecast block ----
    ws = wb.create_sheet("Forecasts")
    ws["A1"] = "Driver"
    for k in range(5):
        ws.cell(1, 2 + k, FC_YEARS[k])
    ws.cell(1, 7, "Source")
    drivers = [(2, "Net interest income growth", 0.03),
               (3, "Noninterest income growth", 0.03),
               (4, "Efficiency ratio (expense / revenue)", None),
               (5, "Provision % of revenue", None),
               (6, "Effective tax rate", None),
               (7, "Dividends / net income", None),
               (8, "Total payout (dividends + buybacks) / net income", None),
               (9, "Share count change (buybacks)", None)]
    for r, lab, val in drivers:
        ws.cell(r, 1, lab).font = bold
        for k in range(5):
            if val is not None:
                ws.cell(r, 2 + k, val)
            elif r == 4:
                ws.cell(r, 2 + k, "=Ratios!$I$4")
            elif r == 5:
                ws.cell(r, 2 + k, "=Ratios!$I$5")
            elif r == 6:
                ws.cell(r, 2 + k, "=Ratios!$I$6")
            elif r == 7:
                ws.cell(r, 2 + k, "=Ratios!$I$7")
            elif r == 8:
                ws.cell(r, 2 + k, "=Ratios!$I$10")
            else:
                ws.cell(r, 2 + k, "=Ratios!$I$11")
        note = "analyst" if r == 2 or r == 3 else "median 5Y (generated default; overwrite)"
        if r in (2, 3):
            ws.cell(r, 7, "analyst: balance sheet growth in line with nominal GDP")
        elif r == 4:
            ws.cell(r, 7, "median 5Y (generated default; overwrite)")
        elif r == 5:
            ws.cell(r, 7, "median 5Y (generated default; overwrite)")
        elif r == 6:
            ws.cell(r, 7, "median 5Y (generated default; overwrite)")
        elif r == 7:
            ws.cell(r, 7, "median 5Y (generated default; overwrite)")
        elif r == 8:
            ws.cell(r, 7, "median 5Y (generated default; overwrite)")
        else:
            ws.cell(r, 7, "median 5Y (generated default: annual change in shares outstanding)")

    ws = wb.create_sheet("Ratios")
    ws["A1"] = "Ratio"
    for i, fy in enumerate(YEARS):
        ws.cell(1, H0 + i, fy)
    for j, h in enumerate(["Avg 5Y", "Median", "Last"]):
        ws.cell(1, STAT0 + j, h)
    for i, fy in enumerate(FC_YEARS):
        ws.cell(1, FC0 + i, fy)
    labels = {2: "Return on average equity (ROE)", 3: "Return on average assets (ROA)",
              4: "Efficiency ratio (expense / revenue)", 5: "Provision % of revenue",
              6: "Effective tax rate", 7: "Dividends / net income", 10: "Total payout (dividends + buybacks) / net income",
              11: "Share count change (buybacks)",
              8: "Book value per share (USD)", 9: "Net interest income % of average assets"}
    for r, lab in labels.items():
        ws.cell(r, 1, lab).font = bold
    for i in range(NH):
        c, cl = H0 + i, L(H0 + i)
        prev = L(c - 1) if i > 0 else None
        if prev:
            ws.cell(2, c, f"='Income Statement'!{cl}9/AVERAGE('Balance Sheet'!{prev}5,'Balance Sheet'!{cl}5)")
            ws.cell(3, c, f"='Income Statement'!{cl}9/AVERAGE('Balance Sheet'!{prev}2,'Balance Sheet'!{cl}2)")
            ws.cell(9, c, f"='Income Statement'!{cl}2/AVERAGE('Balance Sheet'!{prev}2,'Balance Sheet'!{cl}2)")
        ws.cell(4, c, f"='Income Statement'!{cl}5/'Income Statement'!{cl}4")
        ws.cell(5, c, f"='Income Statement'!{cl}6/'Income Statement'!{cl}4")
        ws.cell(6, c, f"='Income Statement'!{cl}12")
        ws.cell(7, c, f"='Cash Flow'!{cl}3/'Income Statement'!{cl}9")
        if prev:
            ws.cell(10, c, f"=('Cash Flow'!{cl}3+'Cash Flow'!{cl}2)/'Income Statement'!{cl}9")
            ws.cell(11, c, f"='Balance Sheet'!{cl}6/'Balance Sheet'!{prev}6-1")
        ws.cell(8, c, f"='Balance Sheet'!{cl}7")
    for r in labels:
        rng = f"{L(H0)}{r}:{L(H0 + NH - 1)}{r}"
        if r in (2, 3, 9):
            rng = f"{L(H0 + 1)}{r}:{L(H0 + NH - 1)}{r}"
        ws.cell(r, STAT0, f"=AVERAGE({rng})")
        ws.cell(r, STAT0 + 1, f"=MEDIAN({rng})")
        ws.cell(r, STAT0 + 2, f"={L(H0 + NH - 1)}{r}")
    # forecast ratios: ROE, BVPS and the equity roll-forward live here
    for k in range(5):
        c, cl = FC0 + k, L(FC0 + k)
        prev = L(H0 + NH - 1) if k == 0 else L(c - 1)
        ws.cell(2, c, f"='Income Statement'!{cl}9/AVERAGE('Balance Sheet'!{prev}5,'Balance Sheet'!{cl}5)")
        ws.cell(8, c, f"='Balance Sheet'!{cl}7")
        ws.cell(4, c, f"=Forecasts!{L(2 + k)}4")
        ws.cell(5, c, f"=Forecasts!{L(2 + k)}5")
        ws.cell(6, c, f"=Forecasts!{L(2 + k)}6")
        ws.cell(7, c, f"=Forecasts!{L(2 + k)}7")

    # ---- income statement forecast (bank) ----
    ws = wb["Income Statement"]
    for k in range(5):
        c, cl = FC0 + k, L(FC0 + k)
        prev = L(H0 + NH - 1) if k == 0 else L(c - 1)
        ws.cell(2, c, f"={prev}2*(1+Forecasts!{L(2 + k)}2)")
        ws.cell(3, c, f"={prev}3*(1+Forecasts!{L(2 + k)}3)")
        ws.cell(4, c, f"={cl}2+{cl}3")
        ws.cell(5, c, f"={cl}4*Forecasts!{L(2 + k)}4")
        ws.cell(6, c, f"={cl}4*Forecasts!{L(2 + k)}5")
        ws.cell(7, c, f"={cl}4-{cl}5-{cl}6")
        ws.cell(8, c, f"=MAX(0,{cl}7)*Forecasts!{L(2 + k)}6")
        ws.cell(9, c, f"={cl}7-{cl}8")
        ws.cell(11, c, "='Balance Sheet'!F6")
        ws.cell(10, c, f"={cl}9/{cl}11")
        ws.cell(12, c, f"=IF({cl}7=0,0,{cl}8/{cl}7)")

    # ---- balance sheet forecast: equity roll-forward ----
    ws = wb["Balance Sheet"]
    for k in range(5):
        c, cl = FC0 + k, L(FC0 + k)
        prev = L(H0 + NH - 1) if k == 0 else L(c - 1)
        ws.cell(2, c, f"={prev}2*(1+Forecasts!{L(2 + k)}2)")
        ws.cell(3, c, f"={prev}3*(1+Forecasts!{L(2 + k)}2)")
        ws.cell(5, c, f"={prev}5+'Income Statement'!{cl}9*(1-Forecasts!{L(2 + k)}8)")
        ws.cell(4, c, f"={cl}2-{cl}5")
        ws.cell(6, c, f"={prev}6*(1+Forecasts!{L(2 + k)}9)")
        ws.cell(7, c, f"={cl}5/{cl}6")
        ws.cell(9, c, f"={cl}3/{cl}2")
        ws.cell(10, c, f"={cl}5/{cl}2")

    # ---- cost of equity ----
    ws = wb.create_sheet("Cost of Equity")
    ws["A1"] = "Item"; ws["B1"] = "Value"; ws["C1"] = "Source / note"
    for i, lab in enumerate(["Risk-free rate", "Equity risk premium", "Beta (bank, levered)",
                             "Cost of equity (CAPM)"], start=2):
        ws.cell(i, 1, lab)
    ws["B2"] = 0.0506
    ws["C2"] = "US 10Y Treasury spot rate, 29 Dec 2026 (book snapshot)"
    ws["B3"] = '=IF(ERP!B2<>"",ERP!B2,0)'
    ws["C3"] = "Damodaran country table July 2026 mature premium 4.20 pct"
    ws["B4"] = "=Beta!B2"
    ws["C4"] = ("Damodaran Bank (Money Center) levered beta 0.76 used as published: for a bank "
                "the balance-sheet gearing is the business model, relevering is not meaningful")
    ws["B5"] = "=B2+B4*B3"

    ws = wb.create_sheet("ERP")
    ws["A1"] = "Country"; ws["B1"] = "ERP (Damodaran)"; ws["C1"] = "Source"
    for i, c in enumerate(["United States", "Eurozone", "Belgium", "Germany", "France",
                           "United Kingdom", "China", "Japan", "Global"], start=2):
        ws.cell(i, 1, c)
    ws["B2"] = 0.042
    ws["C2"] = ("Damodaran country table, July 2026 vintage: mature-market premium applied "
                "to the rf of the cash-flow currency (book convention, 29 Dec 2026)")

    ws = wb.create_sheet("Beta")
    ws["A1"] = "Item"; ws["B1"] = "Value"; ws["C1"] = "Source / note"
    ws["A2"] = "Levered beta - industry (used as is)"; ws["B2"] = 0.76
    ws["C2"] = "Damodaran Bank (Money Center), 15 firms, Jan 2026: levered beta 0.76"
    ws["A3"] = "Unlevered beta - industry (reference)"; ws["B3"] = 0.34
    ws["C3"] = "Damodaran Bank (Money Center) unlevered beta 0.34, not used: banks are levered by design"

    # ---- valuation: excess return over book value ----
    ws = wb.create_sheet("Valuation")
    ws["A1"] = "Item"; ws["B1"] = "Value"; ws["C1"] = "Source / note"
    ws["A2"] = "Book value per share, FY2025 (USD)"; ws["B2"] = "='Balance Sheet'!F7"
    ws["A3"] = "Cost of equity"; ws["B3"] = "='Cost of Equity'!B5"
    ws["A4"] = "Terminal growth"; ws["B4"] = 0.025
    ws["C4"] = "analyst: US nominal GDP long-run growth"
    ws["A5"] = "Terminal ROE"; ws["B5"] = "=Ratios!P2"
    ws["C5"] = "last forecast year ROE held in perpetuity"
    ws["A7"] = "Year"; ws["B7"] = "ROE"; ws["C7"] = "BVPS start"; ws["D7"] = "Net income per share"
    ws["E7"] = "Dividend per share"; ws["F7"] = "BVPS end"; ws["G7"] = "Excess return per share"
    ws["H7"] = "Discount factor"; ws["I7"] = "PV of excess return"
    for i in range(5):
        r = 8 + i
        col = L(FC0 + i)
        ws.cell(r, 1, 2026 + i)
        ws.cell(r, 2, f"=Ratios!{col}2")
        ws.cell(r, 3, f"='Balance Sheet'!{col}7" if i == 0 else f"=F{r-1}")
        ws.cell(r, 4, f"=B{r}*C{r}")
        ws.cell(r, 5, f"=D{r}*Forecasts!{L(2 + i)}7")
        ws.cell(r, 6, f"=C{r}+D{r}-E{r}")
        ws.cell(r, 7, f"=(B{r}-$B$3)*C{r}")
        ws.cell(r, 8, f"=1/(1+$B$3)^{i + 1}")
        ws.cell(r, 9, f"=G{r}*H{r}")
    ws["A14"] = "Sum of discounted excess returns"; ws["B14"] = "=SUM(I8:I12)"
    ws["A15"] = "Terminal value at year 5"
    ws["B15"] = "=F12*($B$5-$B$4)/($B$3-$B$4)"
    ws["A16"] = "Discounted terminal value"; ws["B16"] = "=B15/(1+$B$3)^5"
    ws["A17"] = "Value per share (USD)"; ws["B17"] = "=B2+B14+B16"
    ws["A18"] = "Current price (USD)"; ws["B18"] = PRICE
    ws["C18"] = "29 Dec 2026 close (NYSE), book snapshot"
    ws["A19"] = "Upside / (downside)"; ws["B19"] = "=B17/B18-1"
    ws["A21"] = "What the price implies at the same book value"
    ws["A22"] = "Price / book"; ws["B22"] = "=B18/B2"
    ws["A23"] = "Implied ROE at the price (terminal growth held)"
    ws["B23"] = "=(B22*($B$3-$B$4))+$B$4"
    ws["A24"] = "Implied terminal growth at the price (ROE held)"
    ws["B24"] = "=($B$5-B22*$B$3)/(1-B22)"
    ws["C23"] = "P/B x (CoE - g) + g"
    ws["C24"] = "g = (ROE - P/B x CoE) / (1 - P/B)"

    ws = wb.create_sheet("Forecasts Analysts")
    ws["A1"] = "Metric"; ws["B1"] = "FY2026E"; ws["C1"] = "FY2027E"; ws["D1"] = "Source"
    for i, lab in enumerate(["Net revenue", "EPS", "ROTCE", "Book value per share"], start=2):
        ws.cell(i, 1, lab)

    ws = wb.create_sheet("Peers")
    ws["A1"] = "Company"
    for j, h in enumerate(["Ticker", "Price / book", "P/E", "ROE", "CET1 ratio", "Source"],
                          start=2):
        ws.cell(1, j, h)

    order = ["Peers", "Valuation", "Ratios", "Forecasts", "Forecasts Analysts", "Cost of Equity",
             "ERP", "Beta", "Income Statement", "Balance Sheet", "Cash Flow"]
    wb._sheets = [wb[n] for n in order]
    wb.save(OUT)
    print("saved", OUT)


if __name__ == "__main__":
    main()
