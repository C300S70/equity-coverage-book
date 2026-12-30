#!/usr/bin/env python3
"""Build the ArcelorMittal generated model workbook (5-year history, USD).

Template family of the UCB workbook: history in columns B..F (FY2021-FY2025),
stats in H..J, forecast in L..P (FY2026E-FY2030E). Market inputs are the book
convention at the 29 Dec 2026 snapshot: rf 5.06 pct (US Treasury 10Y), ERP
4.20 pct, beta base = Damodaran US Steel unlevered 0.90 relevered at own market
D/E, cost of debt = average rate on financial debt (report average, flagged),
price 61.27 USD (NYSE close 29 Dec 2026).

Two balance-sheet subtotals are facts rather than formulas: FY2021 tags neither
the reserves line nor the other-investments line (gaps of 17,563 and 1,146 M
USD), so total non-current assets and equity attributable to the parent are
bound to their reported values.

Usage:  python build_mt_model.py
"""
import json

import openpyxl
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter as L

FIN = "/root/.hermes/profiles/thesis/workspace/goldset/MT/mt_financials.json"
OUT = "/root/.hermes/profiles/thesis/workspace/goldset/MT/MT_model_v1.xlsx"

YEARS = ["FY2021", "FY2022", "FY2023", "FY2024", "FY2025"]
H0, NH, STAT0, FC0 = 2, 5, 8, 12
FC_YEARS = [f"FY{y}E" for y in range(2026, 2031)]

IS_ROWS = [("Sales", "revenue", 2), ("Cost of sales", "cost_of_sales", 3),
           ("Gross margin", None, 4),
           ("Selling, general and administrative expenses", "sga", 5),
           ("Other operating income (acquisition gain)", "other_op_income", 6),
           ("Operating income", None, 7),
           ("Income from associates, joint ventures and other investments",
            "income_associates", 8),
           ("Impairment of investments in associates", "impairment_associates", 9),
           ("Financing costs - net", "finance_income_cost", 10),
           ("Profit before taxes", None, 11),
           ("Income tax expense", "income_tax", 12),
           ("Net income", None, 13),
           ("Attributable to equity holders of the parent", "owners_share", 14),
           ("Attributable to non-controlling interests", "nci_share", 15),
           ("Basic earnings per share (USD)", "eps_basic", 16),
           ("Diluted earnings per share (USD)", "eps_diluted", 17),
           ("Dividend per share (USD)", "dps", 18),
           ("Basic weighted average shares (m)", "shares_basic", 19),
           ("Diluted weighted average shares (m)", "shares_diluted", 20)]
IS_FORMULAS = {4: "{c}2-{c}3", 7: "{c}4-{c}5+{c}6", 11: "{c}7+{c}8+{c}9+{c}10",
               13: "{c}11-{c}12", 14: "{c}13-{c}15"}

BS_ROWS = [("Cash and cash equivalents", "cash", 2),
           ("Restricted cash", "restricted_cash", 3),
           ("Trade accounts receivable and other", "receivables", 4),
           ("Inventories", "inventories", 5),
           ("Prepaid expenses and other current assets", "prepayments", 6),
           ("Assets held for sale", "assets_held_for_sale", 7),
           ("Total current assets", None, 8),
           ("Goodwill and intangible assets", "intangibles_goodwill", 10),
           ("Property, plant and equipment (incl. right-of-use)", "ppe", 11),
           ("Investments in associates and joint ventures", "investments_associates", 12),
           ("Other investments", "equity_instruments_fv", 13),
           ("Deferred tax assets", "deferred_tax_assets", 14),
           ("Other non-current assets", "other_noncurrent_assets", 15),
           ("Total non-current assets", None, 16),
           ("Total assets", None, 18),
           ("Short-term debt and current portion of long-term debt", "debt_current", 20),
           ("Trade accounts payable and other", "trade_payables", 21),
           ("Short-term provisions", "provisions_current", 22),
           ("Accrued expenses and other liabilities", "accrued_and_other_current", 23),
           ("Income tax liabilities", "tax_payables_current", 24),
           ("Liabilities held for sale", "liabilities_held_for_sale", 25),
           ("Total current liabilities", None, 26),
           ("Long-term debt, net of current portion", "debt_noncurrent", 28),
           ("Deferred tax liabilities", "deferred_tax_liabilities", 29),
           ("Deferred employee benefits", "employee_benefits", 30),
           ("Long-term provisions", "provisions_noncurrent", 31),
           ("Other long-term obligations", "other_noncurrent_liabilities", 32),
           ("Total non-current liabilities", None, 33),
           ("Total liabilities", None, 34),
           ("Common shares", "issued_capital", 36),
           ("Treasury shares", "treasury_shares", 37),
           ("Additional paid-in capital", "additional_paid_in", 38),
           ("Retained earnings", "retained_earnings", 39),
           ("Reserves", "other_reserves", 40),
           ("Equity attributable to equity holders of the parent", None, 41),
           ("Non-controlling interests", "noncontrolling_interests", 42),
           ("Total equity", None, 43),
           ("Total liabilities and equity", None, 44)]
BS_FORMULAS = {8: "SUM({c}2:{c}7)", 18: "{c}8+{c}16", 26: "SUM({c}20:{c}25)",
               33: "SUM({c}28:{c}32)", 34: "{c}26+{c}33", 43: "{c}41+{c}42",
               44: "{c}34+{c}43"}
BS_FACT_ROWS = {16: "noncurrent_assets", 41: "equity_parent"}

CF_ROWS = [("Depreciation and amortization", "dna", 2),
           ("Cash flow from operating activities", "cfo", 3),
           ("Income tax paid", "tax_paid", 4),
           ("Interest paid", "interest_paid", 5),
           ("Interest received", "interest_received", 6),
           ("Capital expenditure (PPE and intangibles)", "capex", 7),
           ("Proceeds from disposals", "disposals", 8),
           ("Net cash from/(used in) investing activities", "cfi", 9),
           ("Net cash from/(used in) financing activities", "cff", 10),
           ("Dividends paid", "dividends_paid", 11),
           ("Payment of lease liabilities", "lease_payments", 12),
           ("Share buybacks", "share_buyback", 13),
           ("Change in cash before effect of exchange rates", "net_change_cash", 14),
           ("Effect of exchange rates on cash", "fx_effect_cash", 15)]

FC_LABELS = {2: "Revenue", 3: "% growth", 4: "Cost of sales", 5: "% revenue",
             6: "Gross profit", 7: "Gross margin", 8: "SG&A", 9: "% revenue",
             10: "Other operating income", 11: "% revenue", 12: "EBIT", 13: "EBIT margin",
             14: "D&A", 15: "% revenue", 16: "EBITDA", 17: "EBITDA margin",
             18: "Taxes on EBIT", 19: "Effective tax rate", 20: "NOPAT", 21: "% revenue",
             22: "Capex", 23: "% revenue", 24: "Change in NWC", 25: "FCFF",
             26: "FCFF margin"}
NWC_LABELS = {2: "Trade receivables and other", 3: "Inventories", 4: "Trade payables",
              5: "Net working capital", 6: "Change in NWC", 7: "DSO (days)",
              8: "Inventory % revenue", 9: "DPO (days)"}
DRIVERS = [(2, "Revenue growth", "=FCFF!$I$3"), (3, "Gross margin", "=FCFF!$I$7"),
           (4, "SG&A % of revenue", "=FCFF!$I$9"),
           (5, "Other operating income % of revenue", "=FCFF!$I$11"),
           (6, "D&A % of revenue", "=FCFF!$I$15"), (7, "Effective tax rate", "=FCFF!$I$19"),
           (8, "Capex % of revenue", "=FCFF!$I$23")]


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

    per_share = ("eps_basic", "eps_diluted", "dps")
    counts = ("shares_basic", "shares_diluted")

    ws = wb.create_sheet("Income Statement")
    head(ws, "Line item")
    for label, key, r in IS_ROWS:
        ws.cell(r, 1, label)
        for i in range(NH):
            c, cl = H0 + i, L(H0 + i)
            if key:
                v = Y[YEARS[i]]["income_statement"].get(key)
                if v is not None:
                    if key in per_share:
                        ws.cell(r, c, v)
                    elif key in counts:
                        ws.cell(r, c, round(v / 1e6, 3))
                    else:
                        ws.cell(r, c, round(v / 1e6, 3))
                    ws.cell(r, STAT0 + 3, "ESEF iXBRL")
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
                    ws.cell(r, STAT0 + 3, "ESEF iXBRL")
            elif r in BS_FACT_ROWS:
                v = Y[YEARS[i]]["balance_sheet"].get(BS_FACT_ROWS[r])
                if v is not None:
                    ws.cell(r, c, round(v / 1e6, 3))
                    ws.cell(r, STAT0 + 3, "ESEF iXBRL (reported subtotal)")
            elif r in BS_FORMULAS:
                ws.cell(r, c, "=" + BS_FORMULAS[r].format(c=cl))
    ws.cell(46, 1, "FY2021 tags neither the reserves line nor other investments: the two "
                   "reported subtotals (rows 16 and 41) are bound to the filing's figure")

    ws = wb.create_sheet("Cash Flow")
    head(ws, "Line item")
    for label, key, r in CF_ROWS:
        ws.cell(r, 1, label)
        for i in range(NH):
            v = Y[YEARS[i]]["cash_flow"].get(key)
            if v is not None:
                ws.cell(r, H0 + i, round(v / 1e6, 3))

    # ---------------- FCFF ----------------
    ws = wb.create_sheet("FCFF")
    head(ws, "Line item")
    for k in range(5):
        c, cl = FC0 + k, L(FC0 + k)
        prev = L(H0 + NH - 1) if k == 0 else L(c - 1)
        ws.cell(2, c, f"={prev}2*(1+Forecasts!{L(2 + k)}2)")
        ws.cell(3, c, f"=({cl}2-{prev}2)/{prev}2")
        ws.cell(6, c, f"={cl}2*Forecasts!{L(2 + k)}3")
        ws.cell(4, c, f"={cl}2-{cl}6")
        ws.cell(5, c, f"={cl}4/{cl}2")
        ws.cell(7, c, f"={cl}6/{cl}2")
        ws.cell(8, c, f"={cl}2*Forecasts!{L(2 + k)}4")
        ws.cell(9, c, f"={cl}8/{cl}2")
        ws.cell(10, c, f"={cl}2*Forecasts!{L(2 + k)}5")
        ws.cell(11, c, f"={cl}10/{cl}2")
        ws.cell(12, c, f"={cl}6-{cl}8+{cl}10")
        ws.cell(13, c, f"={cl}12/{cl}2")
        ws.cell(14, c, f"={cl}2*Forecasts!{L(2 + k)}6")
        ws.cell(15, c, f"={cl}14/{cl}2")
        ws.cell(16, c, f"={cl}12+{cl}14")
        ws.cell(17, c, f"={cl}16/{cl}2")
        ws.cell(18, c, f"=MAX(0,{cl}12)*Forecasts!{L(2 + k)}7")
        ws.cell(19, c, f"=IF({cl}12=0,0,{cl}18/{cl}12)")
        ws.cell(20, c, f"={cl}12-{cl}18")
        ws.cell(21, c, f"={cl}20/{cl}2")
        ws.cell(22, c, f"={cl}2*Forecasts!{L(2 + k)}8")
        ws.cell(23, c, f"={cl}22/{cl}2")
        ws.cell(24, c, f"=NWC!{cl}6")
        ws.cell(25, c, f"={cl}20+{cl}14-{cl}22-{cl}24")
        ws.cell(26, c, f"={cl}25/{cl}2")
    for i in range(NH):
        c, cl = H0 + i, L(H0 + i)
        ws.cell(2, c, f"='Income Statement'!{cl}2")
        if i > 0:
            ws.cell(3, c, f"=({cl}2-{L(c - 1)}2)/{L(c - 1)}2")
        ws.cell(4, c, f"='Income Statement'!{cl}3")
        ws.cell(5, c, f"={cl}4/{cl}2")
        ws.cell(6, c, f"={cl}2-{cl}4")
        ws.cell(7, c, f"={cl}6/{cl}2")
        ws.cell(8, c, f"='Income Statement'!{cl}5")
        ws.cell(9, c, f"={cl}8/{cl}2")
        ws.cell(10, c, f"='Income Statement'!{cl}6")
        ws.cell(11, c, f"={cl}10/{cl}2")
        ws.cell(12, c, f"='Income Statement'!{cl}7")
        ws.cell(13, c, f"={cl}12/{cl}2")
        ws.cell(14, c, f"='Cash Flow'!{cl}2")
        ws.cell(15, c, f"={cl}14/{cl}2")
        ws.cell(16, c, f"={cl}12+{cl}14")
        ws.cell(17, c, f"={cl}16/{cl}2")
        ws.cell(19, c, f"=IF('Income Statement'!{cl}11=0,0,"
                       f"'Income Statement'!{cl}12/'Income Statement'!{cl}11)")
        ws.cell(18, c, f"={cl}12*{cl}19")
        ws.cell(20, c, f"={cl}12-{cl}18")
        ws.cell(21, c, f"={cl}20/{cl}2")
        ws.cell(22, c, f"='Cash Flow'!{cl}7")
        ws.cell(23, c, f"={cl}22/{cl}2")
        ws.cell(24, c, f"=NWC!{cl}6")
        ws.cell(25, c, f"={cl}20+{cl}14-{cl}22-{cl}24")
        ws.cell(26, c, f"={cl}25/{cl}2")
    for r, lab in FC_LABELS.items():
        ws.cell(r, 1, lab).font = bold
        rng = f"{L(H0)}{r}:{L(H0 + NH - 1)}{r}"
        if r == 3:
            rng = f"{L(H0 + 1)}{r}:{L(H0 + NH - 1)}{r}"
        ws.cell(r, STAT0, f"=AVERAGE({rng})")
        ws.cell(r, STAT0 + 1, f"=MEDIAN({rng})")
        ws.cell(r, STAT0 + 2, f"={L(H0 + NH - 1)}{r}")

    # ---------------- NWC ----------------
    ws = wb.create_sheet("NWC")
    head(ws, "Line item")
    for i in range(NH):
        c, cl = H0 + i, L(H0 + i)
        ws.cell(2, c, f"='Balance Sheet'!{cl}4")
        ws.cell(3, c, f"='Balance Sheet'!{cl}5")
        ws.cell(4, c, f"='Balance Sheet'!{cl}21")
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

    # ---------------- Forecasts ----------------
    ws = wb.create_sheet("Forecasts")
    ws["A1"] = "Driver"
    for k in range(5):
        ws.cell(1, 2 + k, FC_YEARS[k])
    ws.cell(1, 7, "Source")
    for r, lab, ref in DRIVERS:
        ws.cell(r, 1, lab).font = bold
        for k in range(5):
            ws.cell(r, 2 + k, ref)
        ws.cell(r, 7, "median 5Y (generated default; overwrite)")

    ws = wb.create_sheet("Forecasts Analysts")
    ws["A1"] = "Metric"
    ws["B1"] = "FY2026E"
    ws["C1"] = "FY2027E"
    ws["D1"] = "Source"
    for i, lab in enumerate(["Revenue", "EPS", "EBITDA", "FCF"], start=2):
        ws.cell(i, 1, lab)

    # ---------------- DCF ----------------
    ws = wb.create_sheet("DCF")
    ws["A1"] = "Item"; ws["B1"] = "Value"; ws["C1"] = "Source / note"
    ws["A2"] = "Forecast period (years)"; ws["B2"] = 5
    ws["A3"] = "WACC"; ws["B3"] = "=WACC!B11"
    ws["A4"] = "Terminal growth rate"; ws["B4"] = 0.025
    ws["C4"] = "analyst: mature steel, nominal USD growth below long-run GDP"
    ws["A6"] = "Sum of discounted FCFF"; ws["B6"] = '=IF($B$3=0,"",SUM(G3:G7))'
    ws["A7"] = "Terminal value"
    ws["B7"] = '=IF(OR($B$3=0,$B$4=""),"",FCFF!P25*(1+$B$4)/($B$3-$B$4))'
    ws["A8"] = "Discounted terminal value"; ws["B8"] = '=IF($B$3=0,"",B7/(1+$B$3)^5)'
    ws["A9"] = "Enterprise value"; ws["B9"] = '=IF($B$3=0,"",B6+B8)'
    ws["A10"] = "Less: net debt"
    ws["B10"] = "=('Balance Sheet'!F20+'Balance Sheet'!F28)-'Balance Sheet'!F2"
    ws["C10"] = "short-term + long-term debt less cash, 31 Dec 2025 (generated)"
    ws["A11"] = "Less: minority interest"; ws["B11"] = "='Balance Sheet'!F42"
    ws["A12"] = "Equity value"; ws["B12"] = '=IF($B$3=0,"",B9-B10-B11)'
    ws["A13"] = "Shares outstanding (millions)"; ws["B13"] = 761.125819
    ws["C13"] = ("761,125,819 shares outstanding at 31 Dec 2025 (share count note 11.1: "
                 "775,000,000 issued less 13,874,181 treasury)")
    ws["A14"] = "Value per share"; ws["B14"] = '=IF($B$3=0,"",B12/B13)'
    ws["A15"] = "Current price"; ws["B15"] = 61.27
    ws["C15"] = "29 Dec 2026 close (NYSE), book snapshot"
    ws["A16"] = "Upside / (downside)"
    ws["B16"] = '=IF(OR($B$3=0,$B$15=""),"",B14/B15-1)'
    ws["E2"] = "Period"; ws["F2"] = "Discount factor"; ws["G2"] = "Discounted FCFF"
    for i in range(5):
        r = 3 + i
        ws.cell(r, 5, 0.5 + i)
        ws.cell(r, 6, f'=IF($B$3=0,"",1/(1+$B$3)^E{r})')
        ws.cell(r, 7, f'=IF($B$3=0,"",FCFF!{L(FC0 + i)}25*F{r})')

    # ---------------- WACC ----------------
    ws = wb.create_sheet("WACC")
    ws["A1"] = "Item"; ws["B1"] = "Value"; ws["C1"] = "Source / note"
    for i, lab in enumerate(["Risk-free rate", "Equity risk premium", "Levered beta",
                             "Cost of equity (CAPM)", "Cost of debt (pre-tax)",
                             "Marginal tax rate", "After-tax cost of debt", "Equity weight",
                             "Debt weight", "WACC"], start=2):
        ws.cell(i, 1, lab)
    ws["B2"] = 0.0506
    ws["C2"] = "US Treasury 10Y par yield, 29 Dec 2026 (5.06%)"
    ws["B3"] = '=IF(ERP!B3<>"",ERP!B3,IF(ERP!B2<>"",ERP!B2,0))'
    ws["C3"] = "Damodaran country table July 2026 mature premium 4.20 pct (links ERP!B3)"
    ws["B4"] = "=Beta!B6"
    ws["C4"] = "Damodaran US Steel unlevered 0.90 relevered at own market D/E (Beta sheet)"
    ws["B6"] = 0.046
    ws["C6"] = ("Average rate on financial debt: cost of borrowings proxy 577 over average "
                "gross debt 12,487 = 4.6 pct; no bond YTM at the snapshot was retrievable "
                "(basis report_average)")
    ws["B7"] = "=Forecasts!B7"
    ws["B5"] = "=B2+B4*B3"
    ws["B8"] = "=B6*(1-B7)"
    ws["B9"] = ("=(DCF!B15*DCF!B13)/((DCF!B15*DCF!B13)"
                "+('Balance Sheet'!F20+'Balance Sheet'!F28))")
    ws["B10"] = "=1-B9"
    ws["B11"] = "=B9*B5+B10*B8"

    # ---------------- ERP ----------------
    ws = wb.create_sheet("ERP")
    ws["A1"] = "Country"; ws["B1"] = "ERP (Damodaran)"; ws["C1"] = "Source"
    for i, c in enumerate(["United States", "Eurozone", "Belgium", "Germany", "France",
                           "United Kingdom", "China", "Japan", "Global"], start=2):
        ws.cell(i, 1, c)
    ws["B2"] = 0.042
    ws["C2"] = ("Damodaran country table, July 2026 vintage: mature-market premium applied "
                "to the rf of the cash-flow currency (book convention, 29 Dec 2026)")

    # ---------------- Beta ----------------
    ws = wb.create_sheet("Beta")
    ws["A1"] = "Item"; ws["B1"] = "Value"; ws["C1"] = "Source / note"
    for i, lab in enumerate(["Raw (levered) beta - industry", "Unlevered beta (industry)",
                             "Debt / equity", "Tax rate", "Relevered beta"], start=2):
        ws.cell(i, 1, lab)
    ws["B2"] = 1.06
    ws["C2"] = ("Damodaran US Steel, 19 firms, Jan 2026: levered beta 1.06 "
                "(book convention: industry beta is the base)")
    ws["B3"] = 0.90
    ws["C3"] = "Damodaran US Steel unlevered beta 0.90 (industry D/E 23.51 pct, tax 9.28 pct)"
    ws["B4"] = "=('Balance Sheet'!F20+'Balance Sheet'!F28)/(DCF!B15*DCF!B13)"
    ws["C4"] = "Market D/E: debt 13,410 (2025) over price 61.27 x 761.126 = 46,634"
    ws["B5"] = "=Forecasts!B7"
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
