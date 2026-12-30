#!/usr/bin/env python3
"""Build the Delta Air Lines generated model workbook (5-year history, USD, first airline)."""
import json

import openpyxl
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter as L

FIN = "/root/.hermes/profiles/thesis/workspace/goldset/DAL/dal_financials.json"
OUT = "/root/.hermes/profiles/thesis/workspace/goldset/DAL/DAL_model_v1.xlsx"
YEARS = ["FY2021", "FY2022", "FY2023", "FY2024", "FY2025"]
H0, NH, STAT0, FC0 = 2, 5, 8, 12
FC_YEARS = [f"FY{y}E" for y in range(2026, 2031)]
SHARES_OUT = 653.130708  # dei EntityCommonStockSharesOutstanding at 31 Jan 2026

IS_ROWS = [("Total operating revenue", "revenue", 2),
           ("Aircraft fuel and related taxes", "fuel_costs", 3),
           ("Salaries and related costs", "labor", 4),
           ("Depreciation and amortization", "depreciation", 5),
           ("Other operating expenses", None, 6),
           ("Total operating expenses", "costs_and_expenses", 7),
           ("Operating income", None, 8),
           ("Non-operating income (expense), net", "nonoperating", 9),
           ("Income before income taxes", None, 10),
           ("Income tax expense", "income_tax", 11),
           ("Net income", None, 12),
           ("Basic earnings per share (USD)", "eps_basic", 13),
           ("Diluted earnings per share (USD)", "eps_diluted", 14),
           ("Dividend per share (USD)", "dps", 15),
           ("Diluted weighted average shares (m)", "shares_diluted", 16)]
IS_FORMULAS = {6: "={c}7-{c}3-{c}4-{c}5", 8: "{c}2-{c}7",
               10: "{c}8+{c}9", 12: "{c}10-{c}11"}

BS_ROWS = [("Cash and cash equivalents", "cash", 2),
           ("Accounts receivable, net", "receivables", 3),
           ("Fuel inventory and other inventory", "inventory", 4),
           ("Total current assets", "current_assets", 6),
           ("Property, plant and equipment, net (incl. finance lease ROU)", "ppe", 8),
           ("Operating lease right-of-use assets", "rou_assets", 9),
           ("Total non-current assets", "noncurrent_assets", 10),
           ("Total assets", "total_assets", 12),
           ("Accounts payable", "accounts_payable", 14),
           ("Current maturities of long-term debt", "debt_current", 15),
           ("Current finance lease liabilities", "lease_current", 16),
           ("Total current liabilities", "current_liabilities", 17),
           ("Long-term debt", "debt_noncurrent", 19),
           ("Non-current finance lease liabilities", "lease_noncurrent", 20),
           ("Total liabilities (derived: total assets less equity)", None, 21),
           ("Retained earnings", "retained_earnings", 22),
           ("Total stockholders equity", "equity", 23)]

CF_ROWS = [("Depreciation and amortization", "dna", 2),
           ("Cash provided by operating activities", "cfo", 3),
           ("Capital expenditure", "capex", 4),
           ("Dividends paid", "dividends_paid", 5),
           ("Share repurchases", "buybacks", 6)]

FC_LABELS = {2: "Total operating revenue", 3: "% growth", 4: "Aircraft fuel", 5: "% revenue",
             6: "Salaries and related costs", 7: "% revenue", 8: "Depreciation and amortization",
             9: "% revenue", 10: "Other operating expenses", 11: "% revenue", 12: "EBIT",
             13: "EBIT margin", 14: "Taxes on EBIT", 15: "Effective tax rate", 16: "NOPAT",
             17: "% revenue", 18: "Capex", 19: "% revenue", 20: "Change in NWC", 21: "FCFF",
             22: "FCFF margin"}
NWC_LABELS = {2: "Accounts receivable", 3: "Inventories", 4: "Accounts payable",
              5: "Net working capital", 6: "Change in NWC", 7: "DSO (days)",
              8: "Inventory % revenue", 9: "DPO (days)"}
DRIVERS = [(2, "Revenue growth", "=FCFF!$J$3"), (3, "Aircraft fuel % of revenue", "=FCFF!$I$5"),
           (4, "Salaries and related costs % of revenue", "=FCFF!$I$7"),
           (5, "Depreciation and amortization % of revenue", "=FCFF!$I$9"),
           (6, "Other operating expenses % of revenue", "=FCFF!$I$11"),
           (7, "Effective tax rate", "=FCFF!$I$15"), (8, "Capex % of revenue", "=FCFF!$I$19")]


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
                if v is None and key == "costs_and_expenses":
                    v = Y[YEARS[i]]["income_statement"].get(key)
                if v is not None:
                    ws.cell(r, c, v if key in ("eps_basic", "eps_diluted", "dps")
                            else round(v / 1e6, 3))
                    ws.cell(r, STAT0 + 3, "SEC XBRL")
            elif r in IS_FORMULAS:
                ws.cell(r, c, "=" + IS_FORMULAS[r].format(c=cl))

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
            elif r == 21:
                ta = Y[YEARS[i]]["balance_sheet"].get("total_assets")
                eq = Y[YEARS[i]]["balance_sheet"].get("equity")
                if ta is not None and eq is not None:
                    ws.cell(r, c, f"={cl}12-{cl}23")
                    ws.cell(r, STAT0 + 3, "derived: total assets less equity")
    ws.cell(25, 1, "Delta does not tag total liabilities or air traffic liability in the us-gaap "
                   "facts; total liabilities is derived from total assets less equity")

    ws = wb.create_sheet("Cash Flow")
    head(ws, "Line item")
    for label, key, r in CF_ROWS:
        ws.cell(r, 1, label)
        for i in range(NH):
            v = Y[YEARS[i]]["cash_flow"].get(key)
            if v is not None:
                ws.cell(r, H0 + i, round(v / 1e6, 3))

    ws = wb.create_sheet("FCFF")
    head(ws, "Line item")
    for k in range(5):
        c, cl = FC0 + k, L(FC0 + k)
        prev = L(H0 + NH - 1) if k == 0 else L(c - 1)
        ws.cell(2, c, f"={prev}2*(1+Forecasts!{L(2 + k)}2)")
        ws.cell(3, c, f"=({cl}2-{prev}2)/{prev}2")
        ws.cell(4, c, f"={cl}2*Forecasts!{L(2 + k)}3")
        ws.cell(5, c, f"={cl}4/{cl}2")
        ws.cell(6, c, f"={cl}2*Forecasts!{L(2 + k)}4")
        ws.cell(7, c, f"={cl}6/{cl}2")
        ws.cell(8, c, f"={cl}2*Forecasts!{L(2 + k)}5")
        ws.cell(9, c, f"={cl}8/{cl}2")
        ws.cell(10, c, f"={cl}2*Forecasts!{L(2 + k)}6")
        ws.cell(11, c, f"={cl}10/{cl}2")
        ws.cell(12, c, f"={cl}2-{cl}4-{cl}6-{cl}8-{cl}10")
        ws.cell(13, c, f"={cl}12/{cl}2")
        ws.cell(14, c, f"=MAX(0,{cl}12)*Forecasts!{L(2 + k)}7")
        ws.cell(15, c, f"=IF({cl}12=0,0,{cl}14/{cl}12)")
        ws.cell(16, c, f"={cl}12-{cl}14")
        ws.cell(17, c, f"={cl}16/{cl}2")
        ws.cell(18, c, f"={cl}2*Forecasts!{L(2 + k)}8")
        ws.cell(19, c, f"={cl}18/{cl}2")
        ws.cell(20, c, f"=NWC!{cl}6")
        ws.cell(21, c, f"={cl}16+{cl}8-{cl}18-{cl}20")
        ws.cell(22, c, f"={cl}21/{cl}2")
    for i in range(NH):
        c, cl = H0 + i, L(H0 + i)
        ws.cell(2, c, f"='Income Statement'!{cl}2")
        if i > 0:
            ws.cell(3, c, f"=({cl}2-{L(c - 1)}2)/{L(c - 1)}2")
        ws.cell(4, c, f"='Income Statement'!{cl}3")
        ws.cell(5, c, f"={cl}4/{cl}2")
        ws.cell(6, c, f"='Income Statement'!{cl}4")
        ws.cell(7, c, f"={cl}6/{cl}2")
        ws.cell(8, c, f"='Income Statement'!{cl}5")
        ws.cell(9, c, f"={cl}8/{cl}2")
        ws.cell(10, c, f"='Income Statement'!{cl}6")
        ws.cell(11, c, f"={cl}10/{cl}2")
        ws.cell(12, c, f"='Income Statement'!{cl}8")
        ws.cell(13, c, f"={cl}12/{cl}2")
        ws.cell(15, c, f"=IF('Income Statement'!{cl}10=0,0,"
                       f"'Income Statement'!{cl}11/'Income Statement'!{cl}10)")
        ws.cell(14, c, f"={cl}12*{cl}15")
        ws.cell(16, c, f"={cl}12-{cl}14")
        ws.cell(17, c, f"={cl}16/{cl}2")
        ws.cell(18, c, f"='Cash Flow'!{cl}4")
        ws.cell(19, c, f"={cl}18/{cl}2")
        ws.cell(20, c, f"=NWC!{cl}6")
        ws.cell(21, c, f"={cl}16+{cl}8-{cl}18-{cl}20")
        ws.cell(22, c, f"={cl}21/{cl}2")
    for r, lab in FC_LABELS.items():
        ws.cell(r, 1, lab).font = bold
        rng = f"{L(H0)}{r}:{L(H0 + NH - 1)}{r}"
        if r == 3:
            rng = f"{L(H0 + 1)}{r}:{L(H0 + NH - 1)}{r}"
        ws.cell(r, STAT0, f"=AVERAGE({rng})")
        ws.cell(r, STAT0 + 1, f"=MEDIAN({rng})")
        ws.cell(r, STAT0 + 2, f"={L(H0 + NH - 1)}{r}")

    ws = wb.create_sheet("NWC")
    head(ws, "Line item")
    for i in range(NH):
        c, cl = H0 + i, L(H0 + i)
        ws.cell(2, c, f"='Balance Sheet'!{cl}3")
        ws.cell(3, c, f"='Balance Sheet'!{cl}4")
        ws.cell(4, c, f"='Balance Sheet'!{cl}14")
        ws.cell(5, c, f"={cl}2+{cl}3-{cl}4")
        if i > 0:
            ws.cell(6, c, f"={cl}5-{L(c - 1)}5")
        ws.cell(7, c, f"=IF(FCFF!{cl}2=0,0,365*{cl}2/FCFF!{cl}2)")
        ws.cell(8, c, f"=IF(FCFF!{cl}2=0,0,{cl}3/FCFF!{cl}2)")
        ws.cell(9, c, f"=IF(FCFF!{cl}4=0,0,365*{cl}4/FCFF!{cl}4)")
    for r, lab in NWC_LABELS.items():
        ws.cell(r, 1, lab).font = bold
        rng = f"{L(H0)}{r}:{L(H0 + NH - 1)}{r}"
        if r == 6:
            rng = f"{L(H0 + 1)}{r}:{L(H0 + NH - 1)}{r}"
        ws.cell(r, STAT0, f"=AVERAGE({rng})")
        ws.cell(r, STAT0 + 1, f"=MEDIAN({rng})")
        ws.cell(r, STAT0 + 2, f"={L(H0 + NH - 1)}{r}")
    for k in range(5):
        c, cl = FC0 + k, L(FC0 + k)
        prev = (H0 + NH - 1) if k == 0 else (c - 1)
        ws.cell(7, c, "=$J$7")
        ws.cell(8, c, "=$J$8")
        ws.cell(9, c, "=$J$9")
        ws.cell(2, c, f"=FCFF!{cl}2*{cl}7/365")
        ws.cell(3, c, f"=FCFF!{cl}2*{cl}8")
        ws.cell(4, c, f"=FCFF!{cl}4*{cl}9/365")
        ws.cell(5, c, f"={cl}2+{cl}3-{cl}4")
        ws.cell(6, c, f"={cl}5-{L(prev)}5")

    ws = wb.create_sheet("Forecasts")
    ws["A1"] = "Driver"
    for k in range(5):
        ws.cell(1, 2 + k, FC_YEARS[k])
    ws.cell(1, 7, "Source")
    for r, lab, ref in DRIVERS:
        ws.cell(r, 1, lab).font = bold
        for k in range(5):
            ws.cell(r, 2 + k, ref)
        ws.cell(r, 7, "last observed year (FY2025): the FY2022 base effect distorts the 5Y median"
                if r == 2 else "median 5Y (generated default; overwrite)")

    ws = wb.create_sheet("Forecasts Analysts")
    ws["A1"] = "Metric"; ws["B1"] = "FY2026E"; ws["C1"] = "FY2027E"; ws["D1"] = "Source"
    for i, lab in enumerate(["Revenue", "EPS", "EBITDAR", "FCF"], start=2):
        ws.cell(i, 1, lab)

    ws = wb.create_sheet("DCF")
    ws["A1"] = "Item"; ws["B1"] = "Value"; ws["C1"] = "Source / note"
    ws["A2"] = "Forecast period (years)"; ws["B2"] = 5
    ws["A3"] = "WACC"; ws["B3"] = "=WACC!B11"
    ws["A4"] = "Terminal growth rate"; ws["B4"] = 0.02
    ws["C4"] = "analyst: mature network carrier, nominal USD growth below long-run GDP"
    ws["A6"] = "Sum of discounted FCFF"; ws["B6"] = '=IF($B$3=0,"",SUM(G3:G7))'
    ws["A7"] = "Terminal value"
    ws["B7"] = '=IF(OR($B$3=0,$B$4=""),"",FCFF!P21*(1+$B$4)/($B$3-$B$4))'
    ws["A8"] = "Discounted terminal value"; ws["B8"] = '=IF($B$3=0,"",B7/(1+$B$3)^5)'
    ws["A9"] = "Enterprise value"; ws["B9"] = '=IF($B$3=0,"",B6+B8)'
    ws["A10"] = "Less: net debt"
    ws["B10"] = ("=('Balance Sheet'!F15+'Balance Sheet'!F16+'Balance Sheet'!F19"
                 "+'Balance Sheet'!F20)-'Balance Sheet'!F2")
    ws["C10"] = "current maturities + current finance leases + long-term debt + non-current finance leases less cash"
    ws["A11"] = "Less: minority interest"; ws["B11"] = 0
    ws["C11"] = "no non-controlling interests in the consolidated accounts"
    ws["A12"] = "Equity value"; ws["B12"] = '=IF($B$3=0,"",B9-B10-B11)'
    ws["A13"] = "Shares outstanding (millions)"; ws["B13"] = SHARES_OUT
    ws["C13"] = "653,130,708 shares at 31 Jan 2026 (dei EntityCommonStockSharesOutstanding)"
    ws["A14"] = "Value per share"; ws["B14"] = '=IF($B$3=0,"",B12/B13)'
    ws["A15"] = "Current price"; ws["B15"] = 83.14
    ws["C15"] = "29 Dec 2026 close (NYSE), book snapshot"
    ws["A16"] = "Upside / (downside)"; ws["B16"] = '=IF(OR($B$3=0,$B$15=""),"",B14/B15-1)'
    ws["E2"] = "Period"; ws["F2"] = "Discount factor"; ws["G2"] = "Discounted FCFF"
    for i in range(5):
        r = 3 + i
        ws.cell(r, 5, 0.5 + i)
        ws.cell(r, 6, f'=IF($B$3=0,"",1/(1+$B$3)^E{r})')
        ws.cell(r, 7, f'=IF($B$3=0,"",FCFF!{L(FC0 + i)}21*F{r})')

    ws = wb.create_sheet("WACC")
    ws["A1"] = "Item"; ws["B1"] = "Value"; ws["C1"] = "Source / note"
    for i, lab in enumerate(["Risk-free rate", "Equity risk premium", "Levered beta",
                             "Cost of equity (CAPM)", "Cost of debt (pre-tax)",
                             "Marginal tax rate", "After-tax cost of debt", "Equity weight",
                             "Debt weight", "WACC"], start=2):
        ws.cell(i, 1, lab)
    ws["B2"] = 0.0506
    ws["C2"] = "US 10Y Treasury spot rate, 29 Dec 2026 (book snapshot)"
    ws["B3"] = '=IF(ERP!B3<>"",ERP!B3,IF(ERP!B2<>"",ERP!B2,0))'
    ws["C3"] = "Damodaran country table July 2026 mature premium 4.20 pct"
    ws["B4"] = "=Beta!B6"
    ws["C4"] = "Damodaran Air Transport unlevered 0.70 relevered at own market D/E"
    ws["B6"] = 0.0602
    ws["C6"] = ("Average rate on debt: net interest paid 850 over gross debt 14,113 = 6.0 pct "
                "(basis report_average: InterestPaidNet FY2025)")
    ws["B7"] = 0.25
    ws["B5"] = "=B2+B4*B3"
    ws["B8"] = "=B6*(1-B7)"
    ws["B9"] = ("=(DCF!B15*DCF!B13)/((DCF!B15*DCF!B13)+('Balance Sheet'!F15+'Balance Sheet'!F16"
                "+'Balance Sheet'!F19+'Balance Sheet'!F20))")
    ws["B10"] = "=1-B9"
    ws["B11"] = "=B9*B5+B10*B8"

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
    for i, lab in enumerate(["Raw (levered) beta - industry", "Unlevered beta (industry)",
                             "Debt / equity", "Tax rate", "Relevered beta"], start=2):
        ws.cell(i, 1, lab)
    ws["B2"] = 1.19
    ws["C2"] = "Damodaran Air Transport (US), 23 firms, Jan 2026: levered beta 1.19"
    ws["B3"] = 0.70
    ws["C3"] = "Damodaran Air Transport (US) unlevered beta 0.70 (industry D/E 91.17 pct)"
    ws["B4"] = ("=('Balance Sheet'!F15+'Balance Sheet'!F16+'Balance Sheet'!F19"
                "+'Balance Sheet'!F20)/(DCF!B15*DCF!B13)")
    ws["C4"] = "Market D/E: gross debt 14,113 over market cap 83.14 x 653.13 = 54,296"
    ws["B5"] = "=WACC!B7"
    ws["B6"] = "=B3*(1+(1-B5)*B4)"

    ws = wb.create_sheet("Peers")
    ws["A1"] = "Company"
    for j, h in enumerate(["Ticker", "Market cap", "Enterprise value", "EV/Sales",
                           "EV/EBITDA", "P/E", "Source"], start=2):
        ws.cell(1, j, h)

    order = ["Peers", "DCF", "FCFF", "NWC", "WACC", "ERP", "Beta", "Forecasts",
             "Forecasts Analysts", "Income Statement", "Balance Sheet", "Cash Flow"]
    wb._sheets = [wb[n] for n in order]
    wb.save(OUT)
    print("saved", OUT)


if __name__ == "__main__":
    main()
