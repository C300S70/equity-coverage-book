#!/usr/bin/env python3
"""Build the Thales generated model workbook (5-year history, EUR, French tags read through the ESEF map)."""
import json

import openpyxl
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter as L

FIN = "/root/.hermes/profiles/thesis/workspace/goldset/HO/ho_financials.json"
OUT = "/root/.hermes/profiles/thesis/workspace/goldset/HO/HO_model_v1.xlsx"
YEARS = ["FY2021", "FY2022", "FY2023", "FY2024", "FY2025"]
H0, NH, STAT0, FC0 = 2, 5, 8, 12
FC_YEARS = [f"FY{y}E" for y in range(2026, 2031)]

IS_ROWS = [("Revenue", "revenue", 2),
           ("Cost of sales", "cost_of_sales", 3),
           ("Gross margin", None, 4),
           ("Distribution costs", "distribution_costs", 5),
           ("General and administrative expenses", "general_admin", 6),
           ("Research and development expenses", "rnd", 7),
           ("Restructuring costs", "restructuring", 8),
           ("Operating profit before disposals (current operating profit)", None, 9),
           ("Results from disposals, scope changes and other", "other_op", 10),
           ("Operating profit", None, 11),
           ("Share of profit of associates and joint ventures", "share_associates", 12),
           ("Operating profit after associates", None, 13),
           ("Net finance cost", "net_finance_cost", 14),
           ("Other financial results", "other_finance", 15),
           ("Financial result on pensions and long-term benefits", "pension_finance", 16),
           ("Profit before taxes", None, 17),
           ("Income tax expense", "income_tax", 18),
           ("Profit from continuing operations", None, 19),
           ("Profit from discontinued operations", "profit_discontinued", 20),
           ("Net income", None, 21),
           ("Attributable to owners of the parent", "attributable_parent", 22),
           ("Attributable to non-controlling interests", "attributable_nci", 23),
           ("Basic earnings per share (EUR)", "eps_basic", 24),
           ("Diluted earnings per share (EUR)", "eps_diluted", 25),
           ("Dividend per share (EUR)", "dps", 26),
           ("Impairment of assets (profit and loss)", "impairment_pl", 27)]
IS_FORMULAS = {4: "{c}2-{c}3", 9: "{c}4-{c}5-{c}6-{c}7-{c}8", 11: "{c}9+{c}10-{c}27",
               13: "{c}11+{c}12", 17: "{c}13-{c}14+{c}15+{c}16", 19: "{c}17-{c}18",
               21: "{c}19+{c}20", 22: "{c}21-{c}23"}

BS_ROWS = [("Cash and cash equivalents", "cash", 2),
           ("Current derivative financial assets", "current_derivative_assets", 3),
           ("Contract assets", "contract_assets", 4),
           ("Inventories and work in progress", "inventories_contracts", 5),
           ("Advances to suppliers", "advances_to_suppliers", 6),
           ("Trade and other receivables", "receivables", 7),
           ("Current tax assets", "current_tax_assets", 8),
           ("Other current financial assets", "other_current_fin_assets", 9),
           ("Total current assets", None, 10),
           ("Property, plant and equipment (incl. right-of-use)", "ppe", 12),
           ("Intangible assets other than goodwill", "intangibles", 13),
           ("Goodwill", "goodwill", 14),
           ("Investments in associates and joint ventures", "investments_associates", 15),
           ("Other investments", "other_investments", 16),
           ("Other non-current financial assets", "other_noncurrent_fin_assets", 17),
           ("Deferred tax assets", "deferred_tax_assets", 18),
           ("Total non-current assets", None, 19),
           ("Total assets", None, 21),
           ("Short-term borrowings", "short_term_borrowings", 23),
           ("Current derivative financial liabilities", "current_derivative_liabilities", 24),
           ("Contract liabilities", "contract_liabilities", 25),
           ("Trade and other payables", "trade_payables", 26),
           ("Short-term provisions", "short_term_provisions", 27),
           ("Current tax liabilities", "current_tax_liabilities", 28),
           ("Total current liabilities", None, 29),
           ("Long-term borrowings", "long_term_borrowings", 31),
           ("Employee benefits", "employee_benefits", 32),
           ("Deferred tax liabilities", "deferred_tax_liabilities", 33),
           ("Total non-current liabilities", None, 34),
           ("Total liabilities", None, 35),
           ("Treasury shares", "treasury_shares", 37),
           ("Other reserves", "other_reserves", 38),
           ("Equity attributable to owners of the parent", "equity_parent", 39),
           ("Non-controlling interests", "nci", 40),
           ("Total equity", None, 41),
           ("Total equity and liabilities", None, 42)]
BS_FORMULAS = {10: "SUM({c}2:{c}9)", 19: "SUM({c}12:{c}18)", 21: "{c}10+{c}19",
               29: "SUM({c}23:{c}28)", 34: "SUM({c}31:{c}33)", 35: "{c}29+{c}34",
               41: "{c}39+{c}40", 42: "{c}35+{c}41"}
BS_FACT = {19: "noncurrent_assets", 39: "equity_parent"}
BS_TOTAL = {10: "current_assets", 21: "total_assets", 29: "current_liabilities", 34: "noncurrent_liabilities"}

CF_ROWS = [("Depreciation and amortisation", "dna", 2),
           ("Impairment of assets", "impairment", 3),
           ("Cash flow from operating activities", "cfo", 4),
           ("Income tax paid", "tax_paid", 5),
           ("Interest paid", "interest_paid", 6),
           ("Interest received", "interest_received", 7),
           ("Capital expenditure (PPE, intangibles and other)", "capex", 8),
           ("Proceeds from disposals", "disposals", 9),
           ("Net cash from/(used in) investing activities", "cfi", 10),
           ("Net cash from/(used in) financing activities", "cff", 11),
           ("Dividends paid to owners of the parent", "dividends_paid", 12),
           ("Share buybacks", "buybacks", 13),
           ("Change in working capital and provisions (as tagged)", "change_wc", 14),
           ("Net change in cash", "net_change_cash", 15),
           ("Effect of exchange rates on cash", "fx_effect_cash", 16)]

FC_LABELS = {2: "Revenue", 3: "% growth", 4: "Cost of sales", 5: "% revenue",
             6: "Gross profit", 7: "Gross margin", 8: "Distribution, G&A and R&D", 9: "% revenue",
             10: "Restructuring and other operating", 11: "% revenue", 12: "EBIT", 13: "EBIT margin",
             14: "D&A", 15: "% revenue", 16: "EBITDA", 17: "EBITDA margin", 18: "Taxes on EBIT",
             19: "Effective tax rate", 20: "NOPAT", 21: "% revenue", 22: "Capex", 23: "% revenue",
             24: "Change in NWC", 25: "FCFF", 26: "FCFF margin"}
NWC_LABELS = {2: "Trade receivables", 3: "Inventories and work in progress", 4: "Trade payables",
              5: "Net working capital", 6: "Change in NWC", 7: "DSO (days)",
              8: "Inventory % revenue", 9: "DPO (days)"}
DRIVERS = [(2, "Revenue growth", "=FCFF!$I$3"), (3, "Gross margin", "=FCFF!$I$7"),
           (4, "Distribution, G&A and R&D % of revenue", "=FCFF!$I$9"),
           (5, "Restructuring and other operating % of revenue", "=FCFF!$I$11"),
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

    ws = wb.create_sheet("Income Statement")
    head(ws, "Line item")
    for label, key, r in IS_ROWS:
        ws.cell(r, 1, label)
        for i in range(NH):
            c, cl = H0 + i, L(H0 + i)
            if key:
                v = Y[YEARS[i]]["income_statement"].get(key)
                if v is None and key == "dps":
                    v = Y[YEARS[i]]["income_statement"].get("dps_proposed")
                if v is not None:
                    ws.cell(r, c, v if key in ("eps_basic", "eps_diluted", "dps")
                            else round(v / 1e6, 3))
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
            elif r in BS_FACT:
                v = Y[YEARS[i]]["balance_sheet"].get(BS_FACT[r])
                if v is not None:
                    ws.cell(r, c, round(v / 1e6, 3))
                    ws.cell(r, STAT0 + 3, "ESEF iXBRL (reported subtotal)")
            elif r in BS_TOTAL:
                v = Y[YEARS[i]]["balance_sheet"].get(BS_TOTAL[r])
                if v is not None:
                    ws.cell(r, c, round(v / 1e6, 3))
                    ws.cell(r, STAT0 + 3, "ESEF iXBRL (reported total)")
            elif r == 41:
                v = Y[YEARS[i]]["balance_sheet"].get("equity_parent")
                n = Y[YEARS[i]]["balance_sheet"].get("nci")
                if v is not None and n is not None:
                    ws.cell(r, c, f"={cl}39+{cl}40")
            elif r == 42:
                v = Y[YEARS[i]]["balance_sheet"].get("equity_and_liabilities")
                if v is not None:
                    ws.cell(r, c, round(v / 1e6, 3))
            elif r in (19, 10, 21, 29, 34):
                if r not in BS_FACT and r not in BS_TOTAL:
                    ws.cell(r, c, "=" + BS_FORMULAS[r].format(c=cl))
    ws.cell(44, 1, "Equity attributable to owners of the parent and non-current assets are bound "
                   "to the filing (share capital and additional paid-in capital are not tagged)")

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
        ws.cell(8, c, f"='Income Statement'!{cl}5+'Income Statement'!{cl}6"
                      f"+'Income Statement'!{cl}7")
        ws.cell(9, c, f"={cl}8/{cl}2")
        ws.cell(10, c, f"=-'Income Statement'!{cl}8+'Income Statement'!{cl}10"
                      f"-'Income Statement'!{cl}27")
        ws.cell(11, c, f"={cl}10/{cl}2")
        ws.cell(12, c, f"='Income Statement'!{cl}11")
        ws.cell(13, c, f"={cl}12/{cl}2")
        ws.cell(14, c, f"='Cash Flow'!{cl}2")
        ws.cell(15, c, f"={cl}14/{cl}2")
        ws.cell(16, c, f"={cl}12+{cl}14")
        ws.cell(17, c, f"={cl}16/{cl}2")
        ws.cell(19, c, f"=IF('Income Statement'!{cl}17=0,0,"
                       f"'Income Statement'!{cl}18/'Income Statement'!{cl}17)")
        ws.cell(18, c, f"={cl}12*{cl}19")
        ws.cell(20, c, f"={cl}12-{cl}18")
        ws.cell(21, c, f"={cl}20/{cl}2")
        ws.cell(22, c, f"='Cash Flow'!{cl}8")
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

    ws = wb.create_sheet("NWC")
    head(ws, "Line item")
    for i in range(NH):
        c, cl = H0 + i, L(H0 + i)
        ws.cell(2, c, f"='Balance Sheet'!{cl}7")
        ws.cell(3, c, f"='Balance Sheet'!{cl}5")
        ws.cell(4, c, f"='Balance Sheet'!{cl}26")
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
        ws.cell(r, 7, "median 5Y (generated default; overwrite)")

    ws = wb.create_sheet("Forecasts Analysts")
    ws["A1"] = "Metric"; ws["B1"] = "FY2026E"; ws["C1"] = "FY2027E"; ws["D1"] = "Source"
    for i, lab in enumerate(["Revenue", "EPS", "EBITDA", "FCF"], start=2):
        ws.cell(i, 1, lab)

    ws = wb.create_sheet("DCF")
    ws["A1"] = "Item"; ws["B1"] = "Value"; ws["C1"] = "Source / note"
    ws["A2"] = "Forecast period (years)"; ws["B2"] = 5
    ws["A3"] = "WACC"; ws["B3"] = "=WACC!B11"
    ws["A4"] = "Terminal growth rate"; ws["B4"] = 0.02
    ws["C4"] = "analyst: defence electronics, nominal EUR growth below long-run GDP"
    ws["A6"] = "Sum of discounted FCFF"; ws["B6"] = '=IF($B$3=0,"",SUM(G3:G7))'
    ws["A7"] = "Terminal value"
    ws["B7"] = '=IF(OR($B$3=0,$B$4=""),"",FCFF!P25*(1+$B$4)/($B$3-$B$4))'
    ws["A8"] = "Discounted terminal value"; ws["B8"] = '=IF($B$3=0,"",B7/(1+$B$3)^5)'
    ws["A9"] = "Enterprise value"; ws["B9"] = '=IF($B$3=0,"",B6+B8)'
    ws["A10"] = "Less: net debt"
    ws["B10"] = "=('Balance Sheet'!F23+'Balance Sheet'!F31)-'Balance Sheet'!F2"
    ws["C10"] = "short-term + long-term borrowings less cash, 31 Dec 2025 (generated)"
    ws["A11"] = "Less: minority interest"; ws["B11"] = "='Balance Sheet'!F40"
    ws["A12"] = "Equity value"; ws["B12"] = '=IF($B$3=0,"",B9-B10-B11)'
    ws["A13"] = "Shares outstanding (millions)"; ws["B13"] = 205.477
    ws["C13"] = "205,477,000 shares outstanding at 31 Dec 2025 (tag NumberOfSharesOutstanding)"
    ws["A14"] = "Value per share"; ws["B14"] = '=IF($B$3=0,"",B12/B13)'
    ws["A15"] = "Current price"; ws["B15"] = 286.90
    ws["C15"] = "29 Dec 2026 close (Euronext Paris), book snapshot"
    ws["A16"] = "Upside / (downside)"; ws["B16"] = '=IF(OR($B$3=0,$B$15=""),"",B14/B15-1)'
    ws["E2"] = "Period"; ws["F2"] = "Discount factor"; ws["G2"] = "Discounted FCFF"
    for i in range(5):
        r = 3 + i
        ws.cell(r, 5, 0.5 + i)
        ws.cell(r, 6, f'=IF($B$3=0,"",1/(1+$B$3)^E{r})')
        ws.cell(r, 7, f'=IF($B$3=0,"",FCFF!{L(FC0 + i)}25*F{r})')

    ws = wb.create_sheet("WACC")
    ws["A1"] = "Item"; ws["B1"] = "Value"; ws["C1"] = "Source / note"
    for i, lab in enumerate(["Risk-free rate", "Equity risk premium", "Levered beta",
                             "Cost of equity (CAPM)", "Cost of debt (pre-tax)",
                             "Marginal tax rate", "After-tax cost of debt", "Equity weight",
                             "Debt weight", "WACC"], start=2):
        ws.cell(i, 1, lab)
    ws["B2"] = 0.033094
    ws["C2"] = "ECB euro area AAA 10Y spot rate (Svensson), 28 Dec 2026"
    ws["B3"] = '=IF(ERP!B3<>"",ERP!B3,IF(ERP!B2<>"",ERP!B2,0))'
    ws["C3"] = "Damodaran country table July 2026 mature premium 4.20 pct (links ERP!B3)"
    ws["B4"] = "=Beta!B6"
    ws["C4"] = "Damodaran Global Aerospace/Defense unlevered beta relevered at own market D/E"
    ws["B6"] = 0.038
    ws["C6"] = ("Average rate on financial debt: gross interest expense 2,327 over gross debt "
                "61,295 = 3.8 pct (basis report_average)")
    ws["B7"] = 0.25
    ws["B5"] = "=B2+B4*B3"
    ws["B8"] = "=B6*(1-B7)"
    ws["B9"] = ("=(DCF!B15*DCF!B13)/((DCF!B15*DCF!B13)+('Balance Sheet'!F23"
                "+'Balance Sheet'!F31))")
    ws["B10"] = "=1-B9"
    ws["B11"] = "=B9*B5+B10*B8"

    ws = wb.create_sheet("ERP")
    ws["A1"] = "Country"; ws["B1"] = "ERP (Damodaran)"; ws["C1"] = "Source"
    for i, c in enumerate(["United States", "Eurozone", "Belgium", "Germany", "France",
                           "United Kingdom", "China", "Japan", "Global"], start=2):
        ws.cell(i, 1, c)
    ws["B3"] = 0.042
    ws["C3"] = ("Damodaran country table, July 2026 vintage: mature-market premium applied "
                "to the rf of the cash-flow currency (book convention, 29 Dec 2026)")

    ws = wb.create_sheet("Beta")
    ws["A1"] = "Item"; ws["B1"] = "Value"; ws["C1"] = "Source / note"
    for i, lab in enumerate(["Raw (levered) beta - industry", "Unlevered beta (industry)",
                             "Debt / equity", "Tax rate", "Relevered beta"], start=2):
        ws.cell(i, 1, lab)
    ws["B2"] = 1.23
    ws["C2"] = ("Damodaran Global Aerospace/Defense, 319 firms, Jan 2026: levered beta 1.23 "
                "(book convention: industry beta is the base)")
    ws["B3"] = 1.12
    ws["C3"] = "Damodaran Global Aerospace/Defense unlevered beta 1.12"
    ws["B4"] = "=('Balance Sheet'!F23+'Balance Sheet'!F31)/(DCF!B15*DCF!B13)"
    ws["C4"] = "Market D/E: gross borrowings 61,295 over market cap 286.90 x 205.477 = 58,951"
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
