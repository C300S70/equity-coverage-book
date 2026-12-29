#!/usr/bin/env python3
"""Build the UCB generated model workbook (same template family as COST, 5-year history).

History FY2021-FY2025 comes from the ESEF packages (extract_esef.py): ESEF only
tags the primary statements, so the history window is 5 years, not 10. Layout:
history cols B..F, stats H (Avg 3Y) I (Median) J (Last), forecast cols L..P
(FY2026E-FY2030E). Forecast drivers default to the 5-year median and the analyst
overwrites them. DCF block ready for WACC, g, price.

Usage:
  python build_ucb_model.py
"""
import json

import openpyxl
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter as L

FIN = "/root/.hermes/profiles/thesis/workspace/goldset/UCB/ucb_financials.json"
OUT = "/root/.hermes/profiles/thesis/workspace/goldset/UCB/UCB_model_v1.xlsx"

YEARS = [f"FY{y}" for y in range(2021, 2026)]     # B..F
H0 = 2          # first history column
NH = len(YEARS)
STAT0 = 8       # H: Avg 3Y, I: Median, J: Last
FC0 = 12        # L..P: FY2026E..FY2030E
FC_YEARS = [f"FY{y}E" for y in range(2026, 2031)]

IS_ROWS = [("Revenue", "revenue", 2), ("Cost of sales", "cost_of_sales", 3),
           ("Gross profit", None, 4), ("Marketing and selling expenses", "sales_marketing", 5),
           ("Research and development expenses", "research_development", 6),
           ("General and administrative expenses", "general_admin", 7),
           ("Other operating income/(expenses)", "other_op_income", 8),
           ("Operating profit before impairment, restructuring and other", None, 9),
           ("Impairment of non-financial assets", "impairment", 10),
           ("Restructuring expenses", "restructuring", 11),
           ("Other income/(expenses)", "other_op_income_expense", 12),
           ("Operating profit", None, 13),
           ("Financial income", "finance_income", 14),
           ("Financial expenses", "finance_costs", 15),
           ("Profit before income taxes", None, 16),
           ("Income tax expense", "income_tax", 17),
           ("Profit from continuing operations", None, 18),
           ("Profit/(loss) from discontinued operations", "profit_discontinued", 19),
           ("Net profit", None, 20),
           ("Basic earnings per share (EUR)", "eps_basic", 21),
           ("Diluted earnings per share (EUR)", "eps_diluted", 22),
           ("Dividend per share (EUR)", "dps", 23)]

BS_ROWS = [("Cash and cash equivalents", "cash", 2),
           ("Trade and other receivables", "receivables", 3),
           ("Inventories", "inventories", 4),
           ("Current tax assets", "current_tax_assets", 5),
           ("Other current assets", "other_current_assets", 6),
           ("Assets held for sale", "assets_held_for_sale", 7),
           ("Total current assets", None, 8),
           ("Property, plant and equipment (incl. right-of-use)", "ppe", 9),
           ("Intangible assets other than goodwill", "intangibles", 10),
           ("Goodwill", "goodwill", 11),
           ("Deferred tax assets", "deferred_tax_assets", 12),
           ("Other non-current assets", "other_noncurrent_assets", 13),
           ("Total non-current assets", None, 14),
           ("Total assets", None, 15),
           ("Borrowings (non-current)", "borrowings_noncurrent", 16),
           ("Bonds (non-current)", "bonds_noncurrent", 17),
           ("Other non-current financial liabilities", "other_noncurrent_fin_liab", 18),
           ("Deferred tax liabilities", "deferred_tax_liabilities", 19),
           ("Employee benefits", "employee_benefits", 20),
           ("Provisions (non-current)", "provisions_noncurrent", 21),
           ("Trade and other non-current liabilities", "trade_payables_noncurrent", 22),
           ("Income tax payables (non-current)", "tax_payables_noncurrent", 23),
           ("Total non-current liabilities", None, 24),
           ("Borrowings (current)", "borrowings_current", 25),
           ("Bonds (current)", "bonds_current", 26),
           ("Other current financial liabilities", "other_current_fin_liab", 27),
           ("Provisions (current)", "provisions_current", 28),
           ("Trade and other current liabilities", "trade_payables", 29),
           ("Income tax payables (current)", "tax_payables_current", 30),
           ("Total current liabilities", None, 31),
           ("Total liabilities", None, 32),
           ("Equity attributable to UCB shareholders", "equity_parent", 33),
           ("Non-controlling interests", "nci", 34),
           ("Total equity", None, 35),
           ("Total equity and liabilities", None, 36)]

CF_ROWS = [("Depreciation and amortization", "dna", 2),
           ("Cash flow from operations", "cfo_before_tax", 3),
           ("Income tax paid", "tax_paid", 4),
           ("Capital expenditure: property, plant and equipment", "capex_ppe", 5),
           ("Capital expenditure: intangible assets", "capex_intangibles", 6),
           ("Net cash flow from/(used in) investing activities", "cfi", 7),
           ("Net cash flow from/(used in) financing activities", "cff", 8),
           ("Dividends paid to UCB shareholders", "dividends_paid", 9),
           ("Interest paid", "interest_paid", 10),
           ("Change in cash before effect of exchange rates", "net_change_cash", 11),
           ("Effect of exchange rates on cash", "fx_effect_cash", 12)]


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
    for label, key, r in IS_ROWS:
        ws.cell(r, 1, label)
        for i in range(NH):
            c = H0 + i
            cell = ws.cell(r, c)
            if key:
                v = Y[YEARS[i]]["income_statement"].get(key)
                if v is not None:
                    cell.value = round(v / 1e6, 3) if key not in ("eps_basic", "eps_diluted", "dps") else v
                    ws.cell(r, 11, "ESEF iXBRL")
            else:
                cl = L(c)
                if r == 4:
                    f = f"={cl}2-{cl}3"
                elif r == 9:
                    f = f"={cl}4-{cl}5-{cl}6-{cl}7+{cl}8"
                elif r == 13:
                    f = f"={cl}9-{cl}10-{cl}11+{cl}12"
                elif r == 16:
                    f = f"={cl}13+{cl}14-{cl}15"
                elif r == 18:
                    f = f"={cl}16-{cl}17"
                elif r == 20:
                    f = f"={cl}18+{cl}19"
                else:
                    f = None
                if f:
                    cell.value = f
    for r in (4, 9, 13, 16, 18, 20):
        ws.cell(r, 11, "formula")
    ws.cell(19, 11, "ESEF iXBRL; FY2021: 1,056 + 3 = 1,059 vs 1,058 reported (filer rounding)")
    ws.cell(1, 11, "Source")

    # ---------------- Balance Sheet ----------------
    ws = wb.create_sheet("Balance Sheet")
    head(ws, "Line item")
    for label, key, r in BS_ROWS:
        ws.cell(r, 1, label)
        for i in range(NH):
            c = H0 + i
            if key:
                v = Y[YEARS[i]]["balance_sheet"].get(key)
                if v is not None:
                    ws.cell(r, c, round(v / 1e6, 3))
                    ws.cell(r, 11, "ESEF iXBRL")
            else:
                cl = L(c)
                if r == 8:
                    ws.cell(r, c, f"=SUM({cl}2:{cl}7)")
                elif r == 14:
                    ws.cell(r, c, f"=SUM({cl}9:{cl}13)")
                elif r == 15:
                    ws.cell(r, c, f"={cl}8+{cl}14")
                elif r == 24:
                    ws.cell(r, c, f"=SUM({cl}16:{cl}23)")
                elif r == 31:
                    ws.cell(r, c, f"=SUM({cl}25:{cl}30)")
                elif r == 32:
                    ws.cell(r, c, f"={cl}24+{cl}31")
                elif r == 35:
                    ws.cell(r, c, f"={cl}33+{cl}34")
                elif r == 36:
                    ws.cell(r, c, f"={cl}32+{cl}35")
    for r in (8, 14, 15, 24, 31, 32, 35, 36):
        ws.cell(r, 11, "formula")
    ws.cell(1, 11, "Source")

    # ---------------- Cash Flow ----------------
    ws = wb.create_sheet("Cash Flow")
    head(ws, "Line item")
    for label, key, r in CF_ROWS:
        ws.cell(r, 1, label)
        for i in range(NH):
            v = Y[YEARS[i]]["cash_flow"].get(key)
            if v is not None:
                ws.cell(r, H0 + i, round(v / 1e6, 3))
    ws.cell(2, 11, "ESEF text: cash flow note (not tagged)")
    ws.cell(3, 11, "ESEF iXBRL")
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
        ws.cell(14, c, f"='Income Statement'!{cl}8")
        ws.cell(15, c, f"={cl}14/{cl}2")
        ws.cell(16, c, f"='Income Statement'!{cl}9")
        ws.cell(17, c, f"={cl}16/{cl}2")
        ws.cell(18, c, f"='Cash Flow'!{cl}2")
        ws.cell(19, c, f"={cl}18/{cl}2")
        ws.cell(20, c, f"={cl}16+{cl}18")
        ws.cell(21, c, f"={cl}20/{cl}2")
        ws.cell(23, c, f"=IF('Income Statement'!{cl}16=0,0,"
                       f"'Income Statement'!{cl}17/'Income Statement'!{cl}16)")
        ws.cell(22, c, f"={cl}16*{cl}23")
        ws.cell(24, c, f"={cl}16-{cl}22")
        ws.cell(25, c, f"={cl}24/{cl}2")
        ws.cell(26, c, f"='Cash Flow'!{cl}5+'Cash Flow'!{cl}6")
        ws.cell(27, c, f"={cl}26/{cl}2")
        ws.cell(28, c, f"=NWC!{cl}6")
        ws.cell(29, c, f"={cl}24+{cl}18-{cl}26-{cl}28")
        ws.cell(30, c, f"={cl}29/{cl}2")

    labels = {2: "Revenue", 3: "% growth", 4: "Cost of sales", 5: "% revenue",
              6: "Gross profit", 7: "Gross margin", 8: "Marketing and selling", 9: "% revenue",
              10: "Research and development", 11: "% revenue", 12: "General and administrative",
              13: "% revenue", 14: "Other operating income/(expense)", 15: "% revenue",
              16: "EBIT", 17: "EBIT margin", 18: "D&A", 19: "% revenue", 20: "EBITDA",
              21: "EBITDA margin", 22: "Taxes on EBIT", 23: "Effective tax rate", 24: "NOPAT",
              25: "% revenue", 26: "Capex", 27: "% revenue", 28: "Change in NWC",
              29: "FCFF", 30: "FCFF margin"}
    for r, lab in labels.items():
        ws.cell(r, 1, lab).font = bold
        rng = f"{L(H0)}{r}:{L(H0 + NH - 1)}{r}" if r != 3 else f"{L(H0 + 1)}{r}:{L(H0 + NH - 1)}{r}"
        ws.cell(r, STAT0, f"=AVERAGE({L(H0 + NH - 3)}{r}:{L(H0 + NH - 1)}{r})")
        ws.cell(r, STAT0 + 1, f"=MEDIAN({rng})")
        ws.cell(r, STAT0 + 2, f"={L(H0 + NH - 1)}{r}")
    ws.cell(16, STAT0 + 3, "EBIT = operating profit before impairment, restructuring and other")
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
        ws.cell(4, c, f"='Balance Sheet'!{cl}29")
        ws.cell(5, c, f"={cl}2+{cl}3-{cl}4")
        if i > 0:
            ws.cell(6, c, f"={cl}5-{L(c - 1)}5")
        ws.cell(7, c, f"=IF(FCFF!{cl}2=0,0,365*{cl}2/FCFF!{cl}2)")
        ws.cell(8, c, f"=IF(FCFF!{cl}2=0,0,{cl}3/FCFF!{cl}2)")
        ws.cell(9, c, f"=IF(FCFF!{cl}4=0,0,365*{cl}4/FCFF!{cl}4)")
    nwc_labels = {2: "Trade and other receivables", 3: "Inventories",
                  4: "Trade and other current liabilities", 5: "Net working capital",
                  6: "Change in NWC", 7: "DSO (days)", 8: "Inventory % revenue",
                  9: "DPO (days)"}
    for r, lab in nwc_labels.items():
        ws.cell(r, 1, lab).font = bold
        rng = f"{L(H0)}{r}:{L(H0 + NH - 1)}{r}" if r != 6 else f"{L(H0 + 1)}{r}:{L(H0 + NH - 1)}{r}"
        ws.cell(r, STAT0, f"=AVERAGE({L(H0 + NH - 3)}{r}:{L(H0 + NH - 1)}{r})")
        ws.cell(r, STAT0 + 1, f"=MEDIAN({rng})")
        ws.cell(r, STAT0 + 2, f"={L(H0 + NH - 1)}{r}")
    ws.cell(4, STAT0 + 3, "includes accrued liabilities: DPO is overstated vs trade payables alone")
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
           ("Marketing and selling % of revenue", "FCFF!$I$9"),
           ("Research and development % of revenue", "FCFF!$I$11"),
           ("General and administrative % of revenue", "FCFF!$I$13"),
           ("Other operating income % of revenue", "FCFF!$I$15"),
           ("D&A % of revenue", "FCFF!$I$19"), ("Effective tax rate", "FCFF!$I$23"),
           ("Capex % of revenue", "FCFF!$I$27")]
    for i, (lab, ref) in enumerate(drv, start=2):
        ws.cell(i, 1, lab).font = bold
        for k in range(5):
            ws.cell(i, 2 + k, f"={ref}")
        ws.cell(i, 7, "median 5Y (generated default; overwrite)")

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
    ws["B10"] = "=('Balance Sheet'!F16+'Balance Sheet'!F17+'Balance Sheet'!F25+'Balance Sheet'!F26)-'Balance Sheet'!F2"
    ws["C10"] = "borrowings + bonds less cash, 31 Dec 2025 (generated; excludes other financial liabilities)"
    ws["A11"] = "Less: minority interest"
    ws["B11"] = "='Balance Sheet'!F34"
    ws["A12"] = "Equity value"
    ws["B12"] = '=IF($B$3=0,"",B9-B10-B11)'
    ws["A13"] = "Shares outstanding (millions)"
    ws["B13"] = 190.361362
    ws["C13"] = "194,505,658 shares issued less 4,144,296 own shares held at 31 Dec 2025 (report notes 3.2.3 and 3.25.2)"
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
    ws["C4"] = "analyst: peer beta build on the Beta tab"
    ws["C6"] = "analyst: YTM of a representative bond at the snapshot date"
    ws["C9"] = "analyst: market cap / (market cap + gross debt)"
    ws["C11"] = "formula: weighted cost of capital"
    ws["B5"] = "=B2+B4*B3"
    ws["B7"] = "=Forecasts!B9"
    ws["B8"] = "=B6*(1-B7)"
    ws["B9"] = ("=(DCF!B15*DCF!B13)/((DCF!B15*DCF!B13)"
                "+('Balance Sheet'!F16+'Balance Sheet'!F17+'Balance Sheet'!F25+'Balance Sheet'!F26))")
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
    ws["C3"] = "fill this row for UCB: eurozone ERP, aligned expected return less rf"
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
