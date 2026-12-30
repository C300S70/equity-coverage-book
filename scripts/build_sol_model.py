#!/usr/bin/env python3
"""Build the Solvay generated model workbook (same template family as UCB, 3-year history).

History FY2023-FY2025 comes from the ESEF packages (extract_esef.py --spec sol).
The history starts at FY2023: Solvay demerged Syensqo in December 2023, so the
FY2021 and FY2022 statements sit on a different perimeter (FY2022 balance sheet
20,666 M EUR against 7,022 M EUR at FY2023). Columns B and C stay empty on
purpose; history lives in D..F, stats in H..J, forecast in L..P.

D&A is not tagged by Solvay: the cash-flow tag bundles depreciation and
impairment (404 M EUR in 2025). The extracted dna comes from NOTE F11, row
'Total depreciation and amortization' (316 M EUR in 2025), stored as a manual
fact; the combined tagged figure is carried as dna_and_impairment.

Usage:
  python build_sol_model.py
"""
import json

import openpyxl
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter as L

FIN = "/root/.hermes/profiles/thesis/workspace/goldset/SOL/sol_financials.json"
OUT = "/root/.hermes/profiles/thesis/workspace/goldset/SOL/SOL_model_v1.xlsx"

YEARS = ["FY2023", "FY2024", "FY2025"]     # columns D..F
H0 = 4          # first history column (D)
NH = len(YEARS)
STAT0 = 8       # H: Avg 3Y, I: Median, J: Last
FC0 = 12        # L..P: FY2026E..FY2030E
FC_YEARS = [f"FY{y}E" for y in range(2026, 2031)]
BLANK_PCT = "n/a: FY2021-FY2022 off-perimeter (Syensqo demerger, Dec 2023)"

IS_ROWS = [("Sales", "revenue", 2),
           ("of which revenue from non-core activities", "revenue_noncore", 3),
           ("of which net sales", "net_sales", 4),
           ("Cost of goods sold", "cost_of_sales", 5),
           ("Gross margin", None, 6),
           ("Commercial costs", "commercial_costs", 7),
           ("Administrative costs", "general_admin", 8),
           ("Research and development costs", "research_development", 9),
           ("Other operating gains and (losses)", "other_op_income", 10),
           ("Earnings from associates and joint ventures", "earnings_associates", 11),
           ("Results from portfolio management and major restructuring",
            "portfolio_restructuring", 12),
           ("Results from legacy remediation and major litigations", "legacy_litigation", 13),
           ("EBIT (operating profit)", None, 14),
           ("Cost of borrowings", "cost_of_borrowings", 15),
           ("Interest on loans and short-term deposits", "interest_income", 16),
           ("Other gains and (losses) on net indebtedness", "other_finance", 17),
           ("Cost of discounting provisions", "discounting_provisions", 18),
           ("Result from equity instruments at fair value", "equity_instruments_fv_result", 19),
           ("Profit before income taxes", None, 20),
           ("Income tax expense", "income_tax", 21),
           ("Profit from continuing operations", None, 22),
           ("Profit/(loss) from discontinued operations", "profit_discontinued", 23),
           ("Net profit", None, 24),
           ("Basic earnings per share (EUR)", "eps_basic", 25),
           ("Diluted earnings per share (EUR)", "eps_diluted", 26),
           ("Dividend per share (EUR)", "dps", 27)]

IS_FORMULAS = {6: "{c}2-{c}5",
               14: "{c}6-{c}7-{c}8-{c}9+{c}10+{c}11+{c}12+{c}13",
               20: "{c}14-{c}15+{c}16+{c}17-{c}18+{c}19",
               22: "{c}20-{c}21",
               24: "{c}22+{c}23"}

BS_ROWS = [("Cash and cash equivalents", "cash", 2),
           ("Trade receivables", "receivables", 3),
           ("Inventories", "inventories", 4),
           ("Income tax receivables", "current_tax_assets", 5),
           ("Other financial instruments (current)", "other_current_fin_assets", 6),
           ("Other receivables", "other_current_receivables", 7),
           ("Assets held for sale", "assets_held_for_sale", 8),
           ("Total current assets", None, 9),
           ("Property, plant and equipment", "ppe", 10),
           ("Right-of-use assets", "right_of_use", 11),
           ("Intangible assets other than goodwill", "intangibles", 12),
           ("Goodwill", "goodwill", 13),
           ("Equity instruments measured at fair value", "equity_instruments_fv", 14),
           ("Investments in associates and joint ventures", "investments_associates", 15),
           ("Other investments", "other_investments", 16),
           ("Deferred tax assets", "deferred_tax_assets", 17),
           ("Loans and other non-current assets", "other_noncurrent_assets", 18),
           ("Total non-current assets", None, 19),
           ("Total assets", None, 20),
           ("Share capital", "issued_capital", 21),
           ("Share premium", "share_premium", 22),
           ("Other reserves", "other_reserves", 23),
           ("Non-controlling interests", "noncontrolling_interests", 24),
           ("Total equity", None, 25),
           ("Provisions for employee benefits", "employee_benefits", 26),
           ("Other provisions (non-current)", "provisions_noncurrent", 27),
           ("Deferred tax liabilities", "deferred_tax_liabilities", 28),
           ("Financial debt (non-current)", "financial_debt_noncurrent", 29),
           ("Other non-current liabilities", "other_noncurrent_liabilities", 30),
           ("Total non-current liabilities", None, 31),
           ("Other provisions (current)", "provisions_current", 32),
           ("Financial debt (current)", "financial_debt_current", 33),
           ("Trade payables", "trade_payables", 34),
           ("Income tax payables", "tax_payables_current", 35),
           ("Dividends payables", "dividends_payables", 36),
           ("Other current liabilities", "other_current_liabilities", 37),
           ("Total current liabilities", None, 38),
           ("Total liabilities", None, 39),
           ("Total equity and liabilities", None, 40)]

BS_FORMULAS = {9: "SUM({c}2:{c}8)", 19: "SUM({c}10:{c}18)", 20: "{c}9+{c}19",
               25: "SUM({c}21:{c}24)", 31: "SUM({c}26:{c}30)", 38: "SUM({c}32:{c}37)",
               39: "{c}31+{c}38", 40: "{c}25+{c}39"}

CF_ROWS = [("Depreciation and amortization", "dna", 2),
           ("Depreciation, amortization and impairments (tagged)", "dna_and_impairment", 3),
           ("Cash flow from operating activities", "cfo", 4),
           ("Income tax paid", "tax_paid", 5),
           ("Capital expenditure: property, plant and equipment", "capex_ppe", 6),
           ("Capital expenditure: intangible assets", "capex_intangibles", 7),
           ("Net cash flow from/(used in) investing activities", "cfi", 8),
           ("Net cash flow from/(used in) financing activities", "cff", 9),
           ("Dividends paid", "dividends_paid", 10),
           ("Interest paid", "interest_paid", 11),
           ("Payment of lease liabilities", "lease_payments", 12),
           ("Change in cash before effect of exchange rates", "net_change_cash", 13),
           ("Effect of exchange rates on cash", "fx_effect_cash", 14)]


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
        ws.cell(1, STAT0 + 3, "Source")

    # ---------------- Income Statement ----------------
    ws = wb.create_sheet("Income Statement")
    head(ws, "Line item")
    per_share = ("eps_basic", "eps_diluted", "dps")
    for label, key, r in IS_ROWS:
        ws.cell(r, 1, label)
        for i in range(NH):
            c = H0 + i
            cl = L(c)
            if key:
                v = Y[YEARS[i]]["income_statement"].get(key)
                if v is not None:
                    ws.cell(r, c, v if key in per_share else round(v / 1e6, 3))
                    ws.cell(r, 11, "ESEF iXBRL")
            elif r in IS_FORMULAS:
                ws.cell(r, c, "=" + IS_FORMULAS[r].format(c=cl))
                ws.cell(r, 11, "formula")
    ws.cell(1, 11, "Source")
    ws.cell(28, 11, "FY2021-FY2022 left blank: Solvay demerged Syensqo in December 2023, "
                    "earlier statements are on another perimeter")

    # ---------------- Balance Sheet ----------------
    ws = wb.create_sheet("Balance Sheet")
    head(ws, "Line item")
    for label, key, r in BS_ROWS:
        ws.cell(r, 1, label)
        for i in range(NH):
            c = H0 + i
            cl = L(c)
            if key:
                v = Y[YEARS[i]]["balance_sheet"].get(key)
                if v is not None:
                    ws.cell(r, c, round(v / 1e6, 3))
                    ws.cell(r, 11, "ESEF iXBRL")
            elif r in BS_FORMULAS:
                ws.cell(r, c, "=" + BS_FORMULAS[r].format(c=cl))
                ws.cell(r, 11, "formula")
    ws.cell(1, 11, "Source")
    ws.cell(41, 11, "FY2021-FY2022 left blank: pre-demerger perimeter")

    # ---------------- Cash Flow ----------------
    ws = wb.create_sheet("Cash Flow")
    head(ws, "Line item")
    for label, key, r in CF_ROWS:
        ws.cell(r, 1, label)
        for i in range(NH):
            v = Y[YEARS[i]]["cash_flow"].get(key)
            if v is not None:
                ws.cell(r, H0 + i, round(v / 1e6, 3))
    ws.cell(2, 11, "NOTE F11 row 'Total depreciation and amortization' (displayed, not tagged)")
    ws.cell(3, 11, "ESEF iXBRL: cash-flow tag bundles D&A and impairment")
    ws.cell(1, 11, "Source")

    # ---------------- FCFF ----------------
    ws = wb.create_sheet("FCFF")
    head(ws, "Line item")
    for j, h in enumerate(["Avg 3Y", "Median", "Last"]):
        ws.cell(1, STAT0 + j, h)
    for i, fy in enumerate(FC_YEARS):
        ws.cell(1, FC0 + i, fy)
    for i in range(NH):
        c = H0 + i
        cl = L(c)
        ws.cell(2, c, f"='Income Statement'!{cl}2")
        if i > 0:
            ws.cell(3, c, f"=({cl}2-{L(c - 1)}2)/{L(c - 1)}2")
        ws.cell(4, c, f"='Income Statement'!{cl}5")
        ws.cell(5, c, f"={cl}4/{cl}2")
        ws.cell(6, c, f"={cl}2-{cl}4")
        ws.cell(7, c, f"={cl}6/{cl}2")
        ws.cell(8, c, f"='Income Statement'!{cl}7")
        ws.cell(9, c, f"={cl}8/{cl}2")
        ws.cell(10, c, f"='Income Statement'!{cl}9")
        ws.cell(11, c, f"={cl}10/{cl}2")
        ws.cell(12, c, f"='Income Statement'!{cl}8")
        ws.cell(13, c, f"={cl}12/{cl}2")
        ws.cell(14, c, f"='Income Statement'!{cl}10+'Income Statement'!{cl}11"
                       f"+'Income Statement'!{cl}12+'Income Statement'!{cl}13")
        ws.cell(15, c, f"={cl}14/{cl}2")
        ws.cell(16, c, f"='Income Statement'!{cl}14")
        ws.cell(17, c, f"={cl}16/{cl}2")
        ws.cell(18, c, f"='Cash Flow'!{cl}2")
        ws.cell(19, c, f"={cl}18/{cl}2")
        ws.cell(20, c, f"={cl}16+{cl}18")
        ws.cell(21, c, f"={cl}20/{cl}2")
        ws.cell(23, c, f"=IF('Income Statement'!{cl}20=0,0,"
                       f"'Income Statement'!{cl}21/'Income Statement'!{cl}20)")
        ws.cell(22, c, f"={cl}16*{cl}23")
        ws.cell(24, c, f"={cl}16-{cl}22")
        ws.cell(25, c, f"={cl}24/{cl}2")
        ws.cell(26, c, f"='Cash Flow'!{cl}6+'Cash Flow'!{cl}7")
        ws.cell(27, c, f"={cl}26/{cl}2")
        ws.cell(28, c, f"=NWC!{cl}6")
        ws.cell(29, c, f"={cl}24+{cl}18-{cl}26-{cl}28")
        ws.cell(30, c, f"={cl}29/{cl}2")

    labels = {2: "Revenue", 3: "% growth", 4: "Cost of goods sold", 5: "% revenue",
              6: "Gross margin", 7: "Gross margin %", 8: "Commercial costs", 9: "% revenue",
              10: "Research and development", 11: "% revenue", 12: "Administrative costs",
              13: "% revenue", 14: "Other operating income/(expense)", 15: "% revenue",
              16: "EBIT", 17: "EBIT margin", 18: "D&A", 19: "% revenue", 20: "EBITDA",
              21: "EBITDA margin", 22: "Taxes on EBIT", 23: "Effective tax rate", 24: "NOPAT",
              25: "% revenue", 26: "Capex", 27: "% revenue", 28: "Change in NWC",
              29: "FCFF", 30: "FCFF margin"}
    for r, lab in labels.items():
        ws.cell(r, 1, lab).font = bold
        rng = f"{L(H0)}{r}:{L(H0 + NH - 1)}{r}"
        if r == 3:
            rng = f"{L(H0 + 1)}{r}:{L(H0 + NH - 1)}{r}"
            ws.cell(r, STAT0, f"=AVERAGE({rng})")
        else:
            ws.cell(r, STAT0, f"=AVERAGE({rng})")
        ws.cell(r, STAT0 + 1, f"=MEDIAN({rng})")
        ws.cell(r, STAT0 + 2, f"={L(H0 + NH - 1)}{r}")
    ws.cell(14, STAT0 + 3, "other operating + associates + portfolio management + legacy "
                           "remediation and litigation")
    ws.cell(23, STAT0 + 3, "tax expense / profit before tax")

    for k in range(5):
        c = FC0 + k
        cl = L(c)
        prev = L(H0 + NH - 1) if k == 0 else L(c - 1)
        fcol = L(2 + k)
        ws.cell(2, c, f"={prev}2*(1+Forecasts!{fcol}2)")
        ws.cell(3, c, f"=({cl}2-{prev}2)/{prev}2")
        ws.cell(6, c, f"={cl}2*Forecasts!{fcol}3")
        ws.cell(4, c, f"={cl}2-{cl}6")
        ws.cell(5, c, f"={cl}4/{cl}2")
        ws.cell(7, c, f"={cl}6/{cl}2")
        ws.cell(8, c, f"={cl}2*Forecasts!{fcol}4")
        ws.cell(9, c, f"={cl}8/{cl}2")
        ws.cell(10, c, f"={cl}2*Forecasts!{fcol}5")
        ws.cell(11, c, f"={cl}10/{cl}2")
        ws.cell(12, c, f"={cl}2*Forecasts!{fcol}6")
        ws.cell(13, c, f"={cl}12/{cl}2")
        ws.cell(14, c, f"={cl}2*Forecasts!{fcol}7")
        ws.cell(15, c, f"={cl}14/{cl}2")
        ws.cell(16, c, f"={cl}6-{cl}8-{cl}10-{cl}12+{cl}14")
        ws.cell(17, c, f"={cl}16/{cl}2")
        ws.cell(18, c, f"={cl}2*Forecasts!{fcol}8")
        ws.cell(19, c, f"={cl}18/{cl}2")
        ws.cell(20, c, f"={cl}16+{cl}18")
        ws.cell(21, c, f"={cl}20/{cl}2")
        ws.cell(22, c, f"=MAX(0,{cl}16)*Forecasts!{fcol}9")
        ws.cell(23, c, f"=IF({cl}16=0,0,{cl}22/{cl}16)")
        ws.cell(24, c, f"={cl}16-{cl}22")
        ws.cell(25, c, f"={cl}24/{cl}2")
        ws.cell(26, c, f"={cl}2*Forecasts!{fcol}10")
        ws.cell(27, c, f"={cl}26/{cl}2")
        ws.cell(28, c, f"=NWC!{cl}6")
        ws.cell(29, c, f"={cl}24+{cl}18-{cl}26-{cl}28")
        ws.cell(30, c, f"={cl}29/{cl}2")

    # ---------------- NWC ----------------
    ws = wb.create_sheet("NWC")
    head(ws, "Line item")
    for j, h in enumerate(["Avg 3Y", "Median", "Last"]):
        ws.cell(1, STAT0 + j, h)
    for i, fy in enumerate(FC_YEARS):
        ws.cell(1, FC0 + i, fy)
    for i in range(NH):
        c = H0 + i
        cl = L(c)
        ws.cell(2, c, f"='Balance Sheet'!{cl}3")
        ws.cell(3, c, f"='Balance Sheet'!{cl}4")
        ws.cell(4, c, f"='Balance Sheet'!{cl}34")
        ws.cell(5, c, f"={cl}2+{cl}3-{cl}4")
        if i > 0:
            ws.cell(6, c, f"={cl}5-{L(c - 1)}5")
        ws.cell(7, c, f"=IF(FCFF!{cl}2=0,0,365*{cl}2/FCFF!{cl}2)")
        ws.cell(8, c, f"=IF(FCFF!{cl}2=0,0,{cl}3/FCFF!{cl}2)")
        ws.cell(9, c, f"=IF(FCFF!{cl}4=0,0,365*{cl}4/FCFF!{cl}4)")
    nwc_labels = {2: "Trade receivables", 3: "Inventories",
                  4: "Trade payables", 5: "Net working capital",
                  6: "Change in NWC", 7: "DSO (days)", 8: "Inventory % revenue",
                  9: "DPO (days)"}
    for r, lab in nwc_labels.items():
        ws.cell(r, 1, lab).font = bold
        rng = f"{L(H0)}{r}:{L(H0 + NH - 1)}{r}"
        if r == 6:
            rng = f"{L(H0 + 1)}{r}:{L(H0 + NH - 1)}{r}"
        ws.cell(r, STAT0, f"=AVERAGE({rng})")
        ws.cell(r, STAT0 + 1, f"=MEDIAN({rng})")
        ws.cell(r, STAT0 + 2, f"={L(H0 + NH - 1)}{r}")
    ws.cell(4, STAT0 + 3, "trade payables to trade suppliers only (Solvay tags them separately)")
    for k in range(5):
        c = FC0 + k
        cl = L(c)
        prev = (H0 + NH - 1) if k == 0 else (c - 1)
        ws.cell(7, c, "=$I$7")
        ws.cell(8, c, "=$I$8")
        ws.cell(9, c, "=$I$9")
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
    drv = [("Revenue growth", "FCFF!$I$3"), ("Gross margin", "FCFF!$I$7"),
           ("Commercial costs % of revenue", "FCFF!$I$9"),
           ("Research and development % of revenue", "FCFF!$I$11"),
           ("Administrative costs % of revenue", "FCFF!$I$13"),
           ("Other operating income % of revenue", "FCFF!$I$15"),
           ("D&A % of revenue", "FCFF!$I$19"), ("Effective tax rate", "FCFF!$I$23"),
           ("Capex % of revenue", "FCFF!$I$27")]
    for i, (lab, ref) in enumerate(drv, start=2):
        ws.cell(i, 1, lab).font = bold
        for k in range(5):
            ws.cell(i, 2 + k, f"={ref}")
        ws.cell(i, 7, "median 3Y (generated default; overwrite)")

    # ---------------- Forecasts Analysts ----------------
    ws = wb.create_sheet("Forecasts Analysts")
    ws["A1"] = "Metric"
    ws["B1"] = "FY2026E"
    ws["C1"] = "FY2027E"
    ws["D1"] = "Source"
    for i, lab in enumerate(["Revenue", "EPS", "EBITDA", "FCF"], start=2):
        ws.cell(i, 1, lab)

    # ---------------- DCF ----------------
    ws = wb.create_sheet("DCF")
    ws["A1"] = "Item"
    ws["B1"] = "Value"
    ws["C1"] = "Source / note"
    ws["A2"] = "Forecast period (years)"
    ws["B2"] = 5
    ws["A3"] = "WACC"
    ws["B3"] = "=WACC!B11"
    ws["A4"] = "Terminal growth rate"
    ws["C4"] = "analyst: nominal growth in the cash-flow currency, below long-run GDP"
    ws["A6"] = "Sum of discounted FCFF"
    ws["B6"] = '=IF($B$3=0,"",SUM(G3:G7))'
    ws["A7"] = "Terminal value"
    ws["B7"] = '=IF(OR($B$3=0,$B$4=""),"",FCFF!P29*(1+$B$4)/($B$3-$B$4))'
    ws["A8"] = "Discounted terminal value"
    ws["B8"] = '=IF($B$3=0,"",B7/(1+$B$3)^5)'
    ws["A9"] = "Enterprise value"
    ws["B9"] = '=IF($B$3=0,"",B6+B8)'
    ws["A10"] = "Less: net debt"
    ws["B10"] = ("=('Balance Sheet'!F29+'Balance Sheet'!F33)-'Balance Sheet'!F2")
    ws["C10"] = ("financial debt (non-current + current) less cash and cash equivalents, "
                 "31 Dec 2025 (generated)")
    ws["A11"] = "Less: minority interest"
    ws["B11"] = "='Balance Sheet'!F24"
    ws["A12"] = "Equity value"
    ws["B12"] = '=IF($B$3=0,"",B9-B10-B11)'
    ws["A13"] = "Shares outstanding (millions)"
    ws["B13"] = 104.478
    ws["C13"] = ("issued shares 105,876 thousand less 1,398 thousand treasury shares at "
                 "31 Dec 2025 (report section 3.6); Solvac's 32,622 thousand shares are "
                 "outstanding and stay in the count")
    ws["A14"] = "Value per share"
    ws["B14"] = '=IF($B$3=0,"",B12/B13)'
    ws["A15"] = "Current price"
    ws["C15"] = "analyst: Euronext Brussels close at the snapshot date"
    ws["A16"] = "Upside / (downside)"
    ws["B16"] = '=IF(OR($B$3=0,$B$15=""),"",B14/B15-1)'
    ws["E2"] = "Period"
    ws["F2"] = "Discount factor"
    ws["G2"] = "Discounted FCFF"
    for i in range(5):
        r = 3 + i
        ws.cell(r, 5, 0.5 + i)
        ws.cell(r, 6, f'=IF($B$3=0,"",1/(1+$B$3)^E{r})')
        ws.cell(r, 7, f'=IF($B$3=0,"",FCFF!{L(FC0 + i)}29*F{r})')

    # ---------------- WACC ----------------
    ws = wb.create_sheet("WACC")
    ws["A1"] = "Item"
    ws["B1"] = "Value"
    ws["C1"] = "Source / note"
    for i, lab in enumerate(["Risk-free rate", "Equity risk premium", "Levered beta",
                             "Cost of equity (CAPM)", "Cost of debt (pre-tax)",
                             "Marginal tax rate", "After-tax cost of debt", "Equity weight",
                             "Debt weight", "WACC"], start=2):
        ws.cell(i, 1, lab)
    ws["B3"] = '=IF(ERP!B3<>"",ERP!B3,IF(ERP!B2<>"",ERP!B2,0))'
    ws["B4"] = "=Beta!B6"
    ws["C2"] = "analyst: 10Y government yield in the cash-flow currency, snapshot date"
    ws["C4"] = "analyst: beta build on the Beta tab (book convention: Damodaran industry)"
    ws["C6"] = "analyst: YTM of a representative bond at the snapshot date"
    ws["C9"] = "analyst: market cap / (market cap + financial debt)"
    ws["C11"] = "formula: weighted cost of capital"
    ws["B5"] = "=B2+B4*B3"
    ws["B7"] = "=Forecasts!B9"
    ws["B8"] = "=B6*(1-B7)"
    ws["B9"] = ("=(DCF!B15*DCF!B13)/((DCF!B15*DCF!B13)"
                "+('Balance Sheet'!F29+'Balance Sheet'!F33))")
    ws["B10"] = "=1-B9"
    ws["B11"] = "=B9*B5+B10*B8"

    # ---------------- ERP ----------------
    ws = wb.create_sheet("ERP")
    ws["A1"] = "Country"
    ws["B1"] = "ERP (Damodaran)"
    ws["C1"] = "Source"
    for i, c in enumerate(["United States", "Eurozone", "Belgium", "Germany", "France",
                           "United Kingdom", "China", "Japan", "Global"], start=2):
        ws.cell(i, 1, c)
    ws["C3"] = "fill this row for Solvay: eurozone mature-market premium, aligned to the rf"
    ws["C2"] = "or fill this row: US ERP, aligned the same way"

    # ---------------- Beta ----------------
    ws = wb.create_sheet("Beta")
    ws["A1"] = "Item"
    ws["B1"] = "Value"
    ws["C1"] = "Source / note"
    for i, lab in enumerate(["Raw (levered) beta - peers", "Unlevered beta (avg peers)",
                             "Debt / equity", "Tax rate", "Relevered beta"], start=2):
        ws.cell(i, 1, lab)
    ws["C2"] = "analyst: mean levered beta of the peers, dated source"
    ws["C3"] = "analyst: mean unlevered beta of the peers"
    ws["C4"] = "analyst: peer debt / equity at market values"
    ws["B5"] = "=Forecasts!B9"
    ws["B6"] = "=B3*(1+(1-B5)*B4)"

    # ---------------- Peers ----------------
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
