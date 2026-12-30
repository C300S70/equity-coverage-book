#!/usr/bin/env python3
"""Build the Proximus generated model workbook (5-year history, EUR, income statement by nature)."""
import json

import openpyxl
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter as L

FIN = "/root/.hermes/profiles/thesis/workspace/goldset/PROX/prox_financials.json"
OUT = "/root/.hermes/profiles/thesis/workspace/goldset/PROX/PROX_model_v1.xlsx"
YEARS = ["FY2021", "FY2022", "FY2023", "FY2024", "FY2025"]
H0, NH, STAT0, FC0 = 2, 5, 8, 12
FC_YEARS = [f"FY{y}E" for y in range(2026, 2031)]

IS_ROWS = [("Revenue from contracts with customers", "revenue", 2),
           ("Other operating income", "other_income", 3),
           ("Total revenue and operating income", None, 4),
           ("Raw materials, consumables and services", "raw_materials_services", 5),
           ("Workforce expenses", "workforce", 6),
           ("Non-workforce expenses", "non_workforce", 7),
           ("Operating expenses before depreciation and amortisation", None, 8),
           ("Depreciation and amortisation", "dna_pl", 9),
           ("Impairment of goodwill", "goodwill_impairment", 10),
           ("Operating profit", None, 11),
           ("Share of profit/(loss) of associates", "share_associates", 12),
           ("Finance income", "finance_income", 13),
           ("Finance costs", "finance_costs", 14),
           ("Profit before taxes", None, 15),
           ("Income tax expense", "income_tax", 16),
           ("Net income", None, 17),
           ("Attributable to owners of the parent", "attributable_parent", 18),
           ("Attributable to non-controlling interests", "attributable_nci", 19),
           ("Basic earnings per share (EUR)", "eps_basic", 20),
           ("Diluted earnings per share (EUR)", "eps_diluted", 21),
           ("Dividend per share (EUR cents)", "dps_cents", 22),
           ("Weighted average shares (m)", "shares_basic", 23)]
IS_FORMULAS = {4: "{c}2+{c}3", 8: "SUM({c}5:{c}7)", 11: "{c}4-{c}8-{c}9-{c}10",
               15: "{c}11+{c}12+{c}13-{c}14", 17: "{c}15-{c}16", 18: "{c}17-{c}19"}

BS_ROWS = [("Cash and cash equivalents", "cash", 2),
           ("Trade receivables", "receivables", 3),
           ("Inventories", "inventories", 4),
           ("Contract assets", "contract_assets", 5),
           ("Current investments", "current_investments", 6),
           ("Income tax receivables", "tax_assets_current", 7),
           ("Other current assets", "other_current_assets", 8),
           ("Total current assets", None, 9),
           ("Property, plant and equipment", "ppe", 11),
           ("Right-of-use assets", "right_of_use", 12),
           ("Intangible assets other than goodwill", "intangibles", 13),
           ("Goodwill", "goodwill", 14),
           ("Investments in associates", "investments_associates", 15),
           ("Equity instruments at fair value", "equity_instruments_fv", 16),
           ("Other non-current financial assets", "other_noncurrent_fin_assets", 17),
           ("Deferred tax assets", "deferred_tax_assets", 18),
           ("Defined benefit plan assets", "defined_benefit_asset", 19),
           ("Finance lease receivables", "finance_lease_receivables", 20),
           ("Total non-current assets", None, 21),
           ("Total assets", None, 23),
           ("Short-term borrowings", "short_term_borrowings", 25),
           ("Current lease liabilities", "current_lease_liabilities", 26),
           ("Trade payables", "trade_payables", 27),
           ("Contract liabilities", "contract_liabilities", 28),
           ("Income tax payables", "tax_liabilities_current", 29),
           ("Employee benefits (current)", "employee_benefits_current", 30),
           ("Other current payables, interest bearing", "other_current_payables_ib", 31),
           ("Other current payables, non-interest bearing", "other_current_payables_nib", 32),
           ("Total current liabilities", None, 33),
           ("Non-current financial liabilities", "noncurrent_fin_liabilities", 35),
           ("Non-current lease liabilities", "noncurrent_lease_liabilities", 36),
           ("Deferred tax liabilities", "deferred_tax_liabilities", 37),
           ("Employee benefits (non-current)", "employee_benefits_noncurrent", 38),
           ("Other provisions (non-current)", "provisions_noncurrent", 39),
           ("Other non-current payables, interest bearing", "other_noncurrent_payables_ib", 40),
           ("Other non-current payables, non-interest bearing", "other_noncurrent_payables_nib",
            41),
           ("Total non-current liabilities", None, 42),
           ("Total liabilities", None, 43),
           ("Equity attributable to owners of the parent", "equity_parent", 45),
           ("Non-controlling interests", "nci", 46),
           ("Total equity", None, 47),
           ("Total equity and liabilities", None, 48)]
BS_FORMULAS = {9: "SUM({c}2:{c}8)", 23: "{c}9+{c}21", 33: "SUM({c}25:{c}32)",
               42: "SUM({c}35:{c}41)", 43: "{c}33+{c}42", 47: "{c}45+{c}46",
               48: "{c}43+{c}47"}
BS_FACT = {21: "noncurrent_assets"}
BS_TOTAL = {9: "current_assets", 23: "total_assets", 33: "current_liabilities",
            42: "noncurrent_liabilities", 43: "liabilities", 47: "equity",
            48: "equity_and_liabilities"}

CF_ROWS = [("Depreciation and amortisation (cash flow add-back)", "dna_cf", 2),
           ("Cash flow from operating activities", "cfo", 3),
           ("Income tax paid", "tax_paid", 4),
           ("Interest paid", "interest_paid", 5),
           ("Interest received", "interest_received", 6),
           ("Capital expenditure (PPE and intangibles)", "capex", 7),
           ("Proceeds from disposals", "disposals", 8),
           ("Net cash from/(used in) investing activities", "cfi", 9),
           ("Net cash from/(used in) financing activities (excl. leases)", "cff", 10),
           ("Dividends paid to owners of the parent", "dividends_paid_parent", 11),
           ("Payment of lease liabilities", "lease_payments", 12),
           ("Change in working capital (as tagged)", "change_wc", 13),
           ("Net change in cash", "net_change_cash", 14),
           ("Effect of exchange rates on cash", "fx_effect_cash", 15)]

FC_LABELS = {2: "Revenue and operating income", 3: "% growth",
             4: "Operating expenses before D&A", 5: "% revenue", 6: "EBITDA", 7: "EBITDA margin",
             8: "D&A", 9: "% revenue", 10: "EBIT", 11: "EBIT margin", 12: "Taxes on EBIT",
             13: "Effective tax rate", 14: "NOPAT", 15: "% revenue", 16: "Capex",
             17: "% revenue", 18: "Change in NWC", 19: "FCFF", 20: "FCFF margin"}
NWC_LABELS = {2: "Trade receivables", 3: "Inventories", 4: "Trade payables", 5: "Net working capital",
              6: "Change in NWC", 7: "DSO (days)", 8: "Inventory % revenue", 9: "DPO (days)"}
DRIVERS = [(2, "Revenue growth", "=FCFF!$I$3"), (3, "Operating expenses % of revenue", "=FCFF!$I$5"),
           (4, "D&A % of revenue", "=FCFF!$I$9"), (5, "Effective tax rate", "=FCFF!$I$13"),
           (6, "Capex % of revenue", "=FCFF!$I$17")]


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
                    ws.cell(r, c, v if key in ("eps_basic", "eps_diluted", "dps_cents")
                            else (round(v / 1e6, 3) if key == "shares_basic" else round(v / 1e6, 3)))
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
                v2 = Y[YEARS[i]]["balance_sheet"].get(BS_TOTAL[r])
                if v2 is not None:
                    ws.cell(r, c, round(v2 / 1e6, 3))
                    ws.cell(r, STAT0 + 3, "ESEF iXBRL (reported total)")
    ws.cell(50, 1, "Balance-sheet totals are bound to the filing's reported figures: an untagged "
                   "line leaves the components 98 M EUR short of current assets (FY2022-FY2024) "
                   "and 109 M EUR short of non-current assets (FY2025)")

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
        ws.cell(6, c, f"={cl}2-{cl}4")
        ws.cell(7, c, f"={cl}6/{cl}2")
        ws.cell(8, c, f"={cl}2*Forecasts!{L(2 + k)}4")
        ws.cell(9, c, f"={cl}8/{cl}2")
        ws.cell(10, c, f"={cl}6-{cl}8")
        ws.cell(11, c, f"={cl}10/{cl}2")
        ws.cell(12, c, f"=MAX(0,{cl}10)*Forecasts!{L(2 + k)}5")
        ws.cell(13, c, f"=IF({cl}10=0,0,{cl}12/{cl}10)")
        ws.cell(14, c, f"={cl}10-{cl}12")
        ws.cell(15, c, f"={cl}14/{cl}2")
        ws.cell(16, c, f"={cl}2*Forecasts!{L(2 + k)}6")
        ws.cell(17, c, f"={cl}16/{cl}2")
        ws.cell(18, c, f"=NWC!{cl}6")
        ws.cell(19, c, f"={cl}14+{cl}8-{cl}16-{cl}18")
        ws.cell(20, c, f"={cl}19/{cl}2")
    for i in range(NH):
        c, cl = H0 + i, L(H0 + i)
        ws.cell(2, c, f"='Income Statement'!{cl}4")
        if i > 0:
            ws.cell(3, c, f"=({cl}2-{L(c - 1)}2)/{L(c - 1)}2")
        ws.cell(4, c, f"='Income Statement'!{cl}8")
        ws.cell(5, c, f"={cl}4/{cl}2")
        ws.cell(6, c, f"={cl}2-{cl}4")
        ws.cell(7, c, f"={cl}6/{cl}2")
        ws.cell(8, c, f"='Income Statement'!{cl}9")
        ws.cell(9, c, f"={cl}8/{cl}2")
        ws.cell(10, c, f"={cl}6-{cl}8")
        ws.cell(11, c, f"={cl}10/{cl}2")
        ws.cell(13, c, f"=IF('Income Statement'!{cl}15=0,0,"
                       f"'Income Statement'!{cl}16/'Income Statement'!{cl}15)")
        ws.cell(12, c, f"={cl}10*{cl}13")
        ws.cell(14, c, f"={cl}10-{cl}12")
        ws.cell(15, c, f"={cl}14/{cl}2")
        ws.cell(16, c, f"='Cash Flow'!{cl}7")
        ws.cell(17, c, f"={cl}16/{cl}2")
        ws.cell(18, c, f"=NWC!{cl}6")
        ws.cell(19, c, f"={cl}14+{cl}8-{cl}16-{cl}18")
        ws.cell(20, c, f"={cl}19/{cl}2")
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
        ws.cell(4, c, f"='Balance Sheet'!{cl}27")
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
    ws["C4"] = "analyst: mature domestic telecom, nominal EUR growth below long-run GDP"
    ws["A6"] = "Sum of discounted FCFF"; ws["B6"] = '=IF($B$3=0,"",SUM(G3:G7))'
    ws["A7"] = "Terminal value"
    ws["B7"] = '=IF(OR($B$3=0,$B$4=""),"",FCFF!P19*(1+$B$4)/($B$3-$B$4))'
    ws["A8"] = "Discounted terminal value"; ws["B8"] = '=IF($B$3=0,"",B7/(1+$B$3)^5)'
    ws["A9"] = "Enterprise value"; ws["B9"] = '=IF($B$3=0,"",B6+B8)'
    ws["A10"] = "Less: net debt"
    ws["B10"] = ("=('Balance Sheet'!F25+'Balance Sheet'!F26+'Balance Sheet'!F35"
                 "+'Balance Sheet'!F36)-'Balance Sheet'!F2")
    ws["C10"] = "short-term borrowings + current leases + non-current financial liabilities + non-current leases less cash, 31 Dec 2025"
    ws["A11"] = "Less: minority interest"; ws["B11"] = "='Balance Sheet'!F46"
    ws["A12"] = "Equity value"; ws["B12"] = '=IF($B$3=0,"",B9-B10-B11)'
    ws["A13"] = "Shares outstanding (millions)"; ws["B13"] = 322.837609
    ws["C13"] = "weighted average shares 2025 (tag WeightedAverageShares 322,837,609); 2025 dividend 1.94 EUR per share"
    ws["A14"] = "Value per share"; ws["B14"] = '=IF($B$3=0,"",B12/B13)'
    ws["A15"] = "Current price"; ws["B15"] = 7.10
    ws["C15"] = "29 Dec 2026 close (Euronext Brussels), book snapshot"
    ws["A16"] = "Upside / (downside)"; ws["B16"] = '=IF(OR($B$3=0,$B$15=""),"",B14/B15-1)'
    ws["E2"] = "Period"; ws["F2"] = "Discount factor"; ws["G2"] = "Discounted FCFF"
    for i in range(5):
        r = 3 + i
        ws.cell(r, 5, 0.5 + i)
        ws.cell(r, 6, f'=IF($B$3=0,"",1/(1+$B$3)^E{r})')
        ws.cell(r, 7, f'=IF($B$3=0,"",FCFF!{L(FC0 + i)}19*F{r})')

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
    ws["C4"] = "Damodaran Global Telecom Services unlevered 0.37 relevered at own market D/E"
    ws["B6"] = 0.038
    ws["C6"] = ("Average rate on financial debt: finance costs 174 over gross debt 4,609 = "
                "3.8 pct (basis report_average)")
    ws["B7"] = 0.25
    ws["B5"] = "=B2+B4*B3"
    ws["B8"] = "=B6*(1-B7)"
    ws["B9"] = ("=(DCF!B15*DCF!B13)/((DCF!B15*DCF!B13)+('Balance Sheet'!F25"
                "+'Balance Sheet'!F26+'Balance Sheet'!F35+'Balance Sheet'!F36))")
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
    ws["B2"] = 0.63
    ws["C2"] = ("Damodaran Global Telecom Services, 39 firms, Jan 2026: levered beta 0.63 "
                "(book convention: industry beta is the base)")
    ws["B3"] = 0.37
    ws["C3"] = "Damodaran Global Telecom Services unlevered beta 0.37"
    ws["B4"] = ("=('Balance Sheet'!F25+'Balance Sheet'!F26+'Balance Sheet'!F35"
                "+'Balance Sheet'!F36)/(DCF!B15*DCF!B13)")
    ws["C4"] = "Market D/E: gross debt 4,609 (incl. leases) over market cap 7.10 x 322.838 = 2,292"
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
