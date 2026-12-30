#!/usr/bin/env python3
"""Delta Air Lines institutional reference model (v2): driver tree, scenarios, reverse DCF.

History FY2021-FY2025 from the 10-Ks (operating statistics tables of the 2021-2025 filings)
and from the XBRL company facts. Forecast block driven by capacity, load factor, yield,
fuel price and unit cost rather than revenue growth and margins.
"""
import json

import openpyxl
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter as L

FIN = "/root/.hermes/profiles/thesis/workspace/goldset/DAL/dal_financials.json"
OUT = "/root/.hermes/profiles/thesis/workspace/goldset/DAL/DAL_model_v3.xlsx"
YEARS = ["FY2021", "FY2022", "FY2023", "FY2024", "FY2025"]
H0, NH, STAT0, FC0 = 2, 5, 8, 12
FC_YEARS = [f"FY{y}E" for y in range(2026, 2031)]

# 10-K operating statistics tables (2021 10-K, 2022 10-K, 2023 10-K, 2024 10-K, 2025 10-K)
OPS = {
    "rpm": [134692, 195480, 232241, 246145, 249578],
    "asm": [194474, 233226, 272033, 288394, 298045],
    "lf": [0.69, 0.84, 0.85, 0.85, 0.84],
    "yield_c": [16.72, 20.57, 21.06, 20.68, 20.74],
    "casm_c": [14.40, 20.12, 19.31, 19.30, 19.31],
    "casmex_c": [12.12, 12.87, 13.17, 13.54, 13.86],
    "gallons": [2778, 3412, 3926, 4114, 4269],
    "fuel_price": [2.02, 3.36, 2.82, 2.57, 2.30],
    "employees": [83000, 95000, 103000, 103000, 103000],
}
# passenger revenue by year: reported totals; cargo and other revenue by year from the same filings
REV = {
    "pax": [22519, 40218, 48909, 50894, 51768],
    "cargo": [1032, 1050, 723, 822, 900],
    "other": [6348, 9314, 8416, 9927, 10696],
}
SCEN = {
    "bear": dict(asm=0.0, lf=0.81, yld=0.00, fuel=3.00, casmex=0.035, prob=0.25),
    "base": dict(asm=0.035, lf=0.84, yld=0.012, fuel=2.60, casmex=0.02, prob=0.50),
    "bull": dict(asm=0.05, lf=0.87, yld=0.025, fuel=2.35, casmex=0.01, prob=0.25),
}


def main():
    D = json.load(open(FIN))
    Y = D["years"]
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    bold = Font(bold=True)

    def head(ws, label, fcols=True):
        ws.cell(1, 1, label).font = bold
        for i, fy in enumerate(YEARS):
            ws.cell(2, H0 + i - 1) if False else None
        for i, fy in enumerate(YEARS):
            ws.cell(1, H0 + i, fy)
        if fcols:
            for i, fy in enumerate(FC_YEARS):
                ws.cell(1, FC0 + i, fy)
            for j, h in enumerate(["Avg 5Y", "Median", "Last"]):
                ws.cell(1, STAT0 + j, h)

    # ---------------- Read me ----------------
    ws = wb.create_sheet("Read me")
    ws["A1"] = "Delta Air Lines, institutional reference model"
    ws["A1"].font = Font(bold=True)
    lines = [
        "Purpose: the reference institutional model of the book. One name built the way a fundamental",
        "analyst builds it: operating drivers, scenarios, a price target, a reverse DCF, comparables.",
        "",
        "Sheets: Operating Stats (capacity, traffic, yield, unit cost, fuel), Revenue (segments),",
        "Costs (fuel, labour, D&A, other), P&L (consolidated), Balance Sheet (debt and leases),",
        "Forecasts (drivers), Build (driver-driven forecast to free cash flow), Scenarios,",
        "DCF (value and reverse DCF), Multiples, Consensus (free street proxy), Roll 2026",
        "(nine months reported plus a Q4 stub, rebased DCF), Peers.",
        "",
        "Sources: 10-K FY2021 to FY2025 operating statistics tables (Item 7 MD&A) and the XBRL",
        "company facts for the statements. Market inputs frozen on the 29 December 2026 snapshot.",
        "",
        "How to read the value: base case is the weighted scenario; the price target is the",
        "base scenario rounded by the multiple cross-check, not the raw DCF output.",
    ]
    for i, t in enumerate(lines, start=3):
        ws.cell(i, 1, t)

    # ---------------- Operating Stats ----------------
    ws = wb.create_sheet("Operating Stats")
    head(ws, "Operating metric")
    for col, (k, lab, scale) in enumerate([
            ("rpm", "Revenue passenger miles (m)", 1),
            ("asm", "Available seat miles (m)", 1),
            ("lf", "Passenger load factor", 1),
            ("yield_c", "Passenger mile yield (cents)", 1),
            ("casm_c", "Cost per available seat mile, CASM (cents)", 1),
            ("casmex_c", "CASM excluding fuel (cents)", 1),
            ("gallons", "Fuel gallons consumed (m)", 1),
            ("fuel_price", "Average fuel price per gallon (USD)", 1),
            ("employees", "Full-time equivalent employees", 1)], start=2):
        ws.cell(col, 1, lab)
        for i, v in enumerate(OPS[k]):
            ws.cell(col, H0 + i, v)
    ws.cell(11, 1, "Loaded seat factor check (RPM / ASM)")
    for i in range(NH):
        ws.cell(11, H0 + i, f"={L(H0 + i)}2/{L(H0 + i)}3")
    ws.cell(12, 1, "Fuel expense implied (gallons x price, USD m)")
    for i in range(NH):
        ws.cell(12, H0 + i, f"={L(H0 + i)}8*{L(H0 + i)}9")
    ws.cell(13, 1, "Non-fuel cost implied (CASM-Ex x ASM / 100, USD m)")
    for i in range(NH):
        ws.cell(13, H0 + i, f"={L(H0 + i)}7*{L(H0 + i)}3/100")
    for r in range(2, 14):
        rng = f"{L(H0)}{r}:{L(H0 + NH - 1)}{r}"
        if r == 12:
            continue
        ws.cell(r, STAT0, f"=AVERAGE({rng})")
        ws.cell(r, STAT0 + 1, f"=MEDIAN({rng})")
        ws.cell(r, STAT0 + 2, f"={L(H0 + NH - 1)}{r}")
    ws.cell(15, 1, "Capacity growth")
    for i in range(1, NH):
        ws.cell(15, H0 + i, f"={L(H0 + i)}3/{L(H0 + i - 1)}3-1")
    ws.cell(16, 1, "Yield growth")
    for i in range(1, NH):
        ws.cell(16, H0 + i, f"={L(H0 + i)}5/{L(H0 + i - 1)}5-1")
    ws.cell(17, 1, "CASM-Ex growth")
    for i in range(1, NH):
        ws.cell(17, H0 + i, f"={L(H0 + i)}7/{L(H0 + i - 1)}7-1")

    # ---------------- Revenue ----------------
    ws = wb.create_sheet("Revenue")
    head(ws, "Revenue line")
    ws.cell(2, 1, "Passenger revenue")
    ws.cell(3, 1, "Cargo revenue")
    ws.cell(4, 1, "Other revenue (refinery, loyalty, ancillary, other)")
    ws.cell(5, 1, "Total operating revenue")
    ws.cell(6, 1, "Passenger revenue per ASM (PRASM, cents)")
    ws.cell(7, 1, "Total revenue per ASM (TRASM, cents)")
    for i in range(NH):
        c, cl = H0 + i, L(H0 + i)
        for r, key in ((2, "pax"), (3, "cargo"), (4, "other")):
            v = REV[key][i]
            if v is not None:
                ws.cell(r, c, v)
        tot = Y[YEARS[i]]["income_statement"].get("revenue")
        if tot is not None:
            ws.cell(5, c, round(tot / 1e6, 0))
        if REV["pax"][i] is not None:
            ws.cell(6, c, f"={cl}2/'Operating Stats'!{cl}3*100")
            ws.cell(7, c, f"={cl}5/'Operating Stats'!{cl}3*100")

    # ---------------- Costs ----------------
    ws = wb.create_sheet("Costs")
    head(ws, "Cost line")
    ws.cell(2, 1, "Aircraft fuel and related taxes")
    ws.cell(3, 1, "Salaries and related costs")
    ws.cell(4, 1, "Depreciation and amortization")
    ws.cell(5, 1, "Other operating expenses")
    ws.cell(6, 1, "Total operating expenses")
    ws.cell(7, 1, "Fuel cost per gallon (USD)")
    ws.cell(8, 1, "Non-fuel unit cost, labour and other per ASM (cents)")
    for i in range(NH):
        c, cl = H0 + i, L(H0 + i)
        ist = Y[YEARS[i]]["income_statement"]
        for r, key in ((2, "fuel_costs"), (3, "labor"), (4, "depreciation"), (6, "costs_and_expenses")):
            v = ist.get(key)
            if v is not None:
                ws.cell(r, c, round(v / 1e6, 0))
        ws.cell(5, c, f"={cl}6-{cl}2-{cl}3-{cl}4")
        if ist.get("fuel_costs") and OPS["gallons"][i]:
            ws.cell(7, c, f"={cl}2/'Operating Stats'!{cl}8")
        ws.cell(8, c, f"=('Costs'!{cl}3+'Costs'!{cl}5)/'Operating Stats'!{cl}3*100")
    for r in (2, 3, 4, 6):
        rng = f"{L(H0)}{r}:{L(H0 + NH - 1)}{r}"
        ws.cell(r, STAT0, f"=AVERAGE({rng})")
        ws.cell(r, STAT0 + 1, f"=MEDIAN({rng})")
        ws.cell(r, STAT0 + 2, f"={L(H0 + NH - 1)}{r}")

    # ---------------- Forecasts (drivers) ----------------
    ws = wb.create_sheet("Forecasts")
    ws.cell(1, 1, "Driver").font = bold
    for k in range(5):
        ws.cell(1, 2 + k, FC_YEARS[k])
    ws.cell(1, 7, "Basis")
    drv = [
        (2, "Capacity growth (ASM)", 0.035, "analyst: mid single digit fleet plan"),
        (3, "Load factor", 0.84, "analyst: FY2025 level held"),
        (4, "Yield growth (passenger mile yield)", 0.012, "analyst: 1.2 pct pricing net of mix"),
        (5, "Fuel price per gallon (USD)", 2.45, "analyst: between the FY2025 average and the forward curve; the 10-K publishes USD 40m of annual cost per cent per gallon"),
        (6, "Non-fuel unit cost growth (all-in, ex fuel)", 0.02, "analyst: 10-K CASM-Ex target, applied to the all-in non-fuel unit cost"),
        (7, "Other revenue growth", 0.04, "analyst: loyalty and refinery growth"),
        (8, "D&A % of revenue", None, "median 5Y"),
        (9, "Capex (USD m)", 5000, "analyst: fleet and product spend"),
        (10, "Effective tax rate", None, "median 5Y"),
    ]
    for r, lab, val, note in drv:
        ws.cell(r, 1, lab).font = bold
        for k in range(5):
            if val is not None:
                ws.cell(r, 2 + k, val)
        ws.cell(r, 7, note)
    for k in range(5):
        ws.cell(8, 2 + k, "=Costs!$I$4/Costs!$I$6")
        ws.cell(10, 2 + k, "='P&L'!$I$9")

    # ---------------- P&L consolidated ----------------
    ws = wb.create_sheet("P&L")
    head(ws, "Income statement line", fcols=False)
    rows = [(2, "Total operating revenue", "revenue"),
            (3, "Aircraft fuel and related taxes", "fuel_costs"),
            (4, "Salaries and related costs", "labor"),
            (5, "Depreciation and amortization", "depreciation"),
            (6, "Other operating expenses", None),
            (7, "Total operating expenses", "costs_and_expenses"),
            (8, "Operating income", None),
            (9, "Effective tax rate", None),
            (10, "Non-operating income (expense), net", "nonoperating"),
            (11, "Pre-tax income", None),
            (12, "Income tax expense", "income_tax"),
            (13, "Net income", None),
            (14, "Diluted EPS (USD)", "eps_diluted"),
            (15, "Diluted shares (m)", "shares_diluted")]
    for r, lab, key in rows:
        ws.cell(r, 1, lab).font = bold
        for i in range(NH):
            c, cl = H0 + i, L(H0 + i)
            ist = Y[YEARS[i]]["income_statement"]
            if key:
                v = ist.get(key)
                if v is not None:
                    if key in ("eps_diluted",):
                        ws.cell(r, c, v)
                    elif key == "shares_diluted":
                        ws.cell(r, c, round(v / 1e6, 1))
                    else:
                        ws.cell(r, c, round(v / 1e6, 0))
            elif r == 6:
                ws.cell(r, c, f"={cl}7-{cl}3-{cl}4-{cl}5")
            elif r == 8:
                ws.cell(r, c, f"={cl}2-{cl}7")
            elif r == 9:
                ws.cell(r, c, f"=IF({cl}11=0,0,{cl}12/{cl}11)")
            elif r == 11:
                ws.cell(r, c, f"={cl}8+{cl}10")
            elif r == 13:
                ws.cell(r, c, f"={cl}11-{cl}12")
        if r == 9:
            ws.cell(r, 9, f"=MEDIAN({L(H0)}9:{L(H0 + NH - 1)}9)")

    # ---------------- Balance sheet ----------------
    ws = wb.create_sheet("Balance Sheet")
    head(ws, "Balance sheet line", fcols=False)
    bs = [(2, "Cash and cash equivalents", "cash"),
          (3, "Accounts receivable", "receivables"),
          (4, "Inventories", "inventory"),
          (5, "Total current assets", "current_assets"),
          (6, "Property, plant and equipment, net", "ppe"),
          (7, "Operating lease right-of-use assets", "rou_assets"),
          (8, "Total assets", "total_assets"),
          (9, "Total current liabilities", "current_liabilities"),
          (10, "Long-term debt", "debt_noncurrent"),
          (11, "Current maturities of long-term debt", "debt_current"),
          (12, "Finance lease liabilities (current)", "lease_current"),
          (13, "Finance lease liabilities (non-current)", "lease_noncurrent"),
          (14, "Total stockholders equity", "equity")]
    for r, lab, key in bs:
        ws.cell(r, 1, lab).font = bold
        for i in range(NH):
            v = Y[YEARS[i]]["balance_sheet"].get(key)
            if v is not None:
                ws.cell(r, H0 + i, round(v / 1e6, 0))
    ws.cell(19, 1, "Accounts payable").font = bold
    for i in range(NH):
        v = Y[YEARS[i]]["balance_sheet"].get("accounts_payable")
        if v is not None:
            ws.cell(19, H0 + i, round(v / 1e6, 0))
    ws.cell(20, 1, "Net working capital (receivables + inventory - payables)").font = bold
    ws.cell(21, 1, "Net working capital % of revenue").font = bold
    for i in range(NH):
        c, cl = H0 + i, L(H0 + i)
        ws.cell(20, c, f"={cl}3+{cl}4-{cl}19")
        ws.cell(21, c, f"={cl}20/'P&L'!{cl}2")
    ws.cell(16, 1, "Gross debt (debt plus finance leases)").font = bold
    ws.cell(17, 1, "Net debt").font = bold
    ws.cell(18, 1, "Net debt / EBITDA").font = bold
    for i in range(NH):
        c, cl = H0 + i, L(H0 + i)
        ws.cell(16, c, f"={cl}10+{cl}11+{cl}12+{cl}13")
        ws.cell(17, c, f"={cl}16-{cl}2")
        ws.cell(18, c, f"={cl}17/('P&L'!{cl}8+'P&L'!{cl}5)")

    # ---------------- Build (driver forecast) ----------------
    ws = wb.create_sheet("Build")
    head(ws, "Driver-driven forecast")
    HIST = L(H0 + NH - 1)
    for k in range(5):
        c, cl = FC0 + k, L(FC0 + k)
        prev = HIST if k == 0 else L(c - 1)
        base = f"'Operating Stats'!{HIST}3" if k == 0 else f"{prev}2"
        ws.cell(2, c, f"={base}*(1+Forecasts!{L(2 + k)}2)")
        ws.cell(3, c, f"={cl}2*Forecasts!{L(2 + k)}3")
        ws.cell(4, c, f"={cl}3*'Operating Stats'!{HIST}5*(1+Forecasts!{L(2 + k)}4)/100")
        ws.cell(5, c, f"={cl}4/{cl}2*100")
        base6 = f"'Revenue'!{HIST}3" if k == 0 else f"{prev}6"
        ws.cell(6, c, f"={base6}*(1+Forecasts!{L(2 + k)}7)")
        base7 = f"'Revenue'!{HIST}4" if k == 0 else f"{prev}7"
        ws.cell(7, c, f"={base7}*(1+Forecasts!{L(2 + k)}7)")
        ws.cell(8, c, f"={cl}4+{cl}6+{cl}7")
        ws.cell(9, c, f"={cl}2*('Operating Stats'!{HIST}8/'Operating Stats'!{HIST}3)"
                      f"*Forecasts!{L(2 + k)}5")
        ws.cell(10, c, f"={cl}2*'Costs'!{HIST}8*(1+Forecasts!{L(2 + k)}6)/100")
        ws.cell(11, c, f"={cl}8*Forecasts!{L(2 + k)}8")
        ws.cell(12, c, f"={cl}8-{cl}9-{cl}10-{cl}11")
        ws.cell(13, c, f"=MAX(0,{cl}12)*Forecasts!{L(2 + k)}10")
        ws.cell(14, c, f"={cl}12-{cl}13")
        ws.cell(15, c, f"=Forecasts!{L(2 + k)}9")
        ws.cell(23, c, f"={cl}8*'Balance Sheet'!{HIST}21")
        base_prev = f"'Balance Sheet'!{HIST}20" if k == 0 else f"{prev}23"
        ws.cell(24, c, f"={cl}23-{base_prev}")
        ws.cell(16, c, f"={cl}24")
        ws.cell(17, c, f"={cl}14+{cl}11-{cl}15-{cl}16")
    labels = {2: "Available seat miles (m)", 3: "Revenue passenger miles (m)",
              4: "Passenger revenue (USD m)", 5: "Passenger revenue per ASM (cents)",
              6: "Cargo revenue", 7: "Other revenue", 8: "Total operating revenue",
              9: "Aircraft fuel", 10: "Non-fuel unit cost (CASM-Ex x ASM)",
              11: "Depreciation and amortization", 12: "EBIT", 13: "Taxes on EBIT",
              14: "NOPAT", 15: "Capex", 16: "Change in net working capital",
              17: "Free cash flow to the firm"}
    for r, lab in labels.items():
        ws.cell(r, 1, lab).font = bold

    # ---------------- Scenarios ----------------
    ws = wb.create_sheet("Scenarios")
    ws.cell(1, 1, "Scenario").font = bold
    for j, name in enumerate(["bear", "base", "bull"], start=2):
        ws.cell(1, j, name)
    ws.cell(1, 5, "Weight")
    rows = [(2, "Capacity growth (ASM)", "asm"), (3, "Load factor", "lf"),
            (4, "Yield growth", "yld"), (5, "Fuel price per gallon", "fuel"),
            (6, "CASM-Ex growth", "casmex"), (7, "Probability", "prob")]
    for r, lab, key in rows:
        ws.cell(r, 1, lab).font = bold
        for j, name in enumerate(["bear", "base", "bull"], start=2):
            ws.cell(r, j, SCEN[name][key])

    # ---------------- DCF ----------------
    ws = wb.create_sheet("DCF")
    ws["A1"] = "Item"; ws["B1"] = "Value"; ws["C1"] = "Source / note"
    ws["A2"] = "WACC"; ws["B2"] = 0.0774
    ws["C2"] = "no change from v1: beta 0.836, CoE 8.57 pct, kd 6.0 pct, equity weight 79.4 pct"
    ws["A3"] = "Terminal growth"; ws["B3"] = 0.02
    ws["C3"] = "discounting mid-year, book convention (exponents 0.5 to 4.5); the end-of-year value of the same forecast is shown below as a sensitivity"
    ws["A5"] = "Year"; ws["B5"] = "FCFF"; ws["C5"] = "Discount factor"; ws["D5"] = "PV"
    for i in range(5):
        r = 6 + i
        ws.cell(r, 1, 2026 + i)
        ws.cell(r, 2, f"='Build'!{L(FC0 + i)}17")
        ws.cell(r, 3, f"=1/(1+$B$2)^{i + 0.5}")
        ws.cell(r, 4, f"=B{r}*C{r}")
    ws["A12"] = "Sum of discounted FCFF"; ws["B12"] = "=SUM(D6:D10)"
    ws["A13"] = "Terminal value"; ws["B13"] = "=B10*(1+$B$3)/($B$2-$B$3)"
    ws["A14"] = "Discounted terminal value"; ws["B14"] = "=B13/(1+$B$2)^5"
    ws["A15"] = "Enterprise value"; ws["B15"] = "=B12+B14"
    ws["A16"] = "Net debt (FY2025)"; ws["B16"] = "='Balance Sheet'!F17"
    ws["A17"] = "Equity value"; ws["B17"] = "=B15-B16"
    ws["A18"] = "Shares (m)"; ws["B18"] = 653.130708
    ws["A19"] = "Value per share"; ws["B19"] = "=B17/B18"
    ws["A20"] = "Price"; ws["B20"] = 83.14
    ws["A21"] = "Upside / (downside)"; ws["B21"] = "=B19/B20-1"
    ws["A23"] = "Reverse DCF at the market price"
    ws["A24"] = "Implied enterprise value"; ws["B24"] = "=B20*B18+B16"
    ws["A25"] = "Implied terminal growth"
    ws["B25"] = "=((B24-B12)*(1+B2)^5*B2-B10)/((B24-B12)*(1+B2)^5+B10)"
    ws["C25"] = "closed form: EV less explicit PV = FCFF2030 x (1+g) / ((w - g) x (1+w)^5)"
    ws["A26"] = "Implied FCFF margin at the price (growth held at 2 pct)"
    ws["B26"] = "=B24/((1+$B$3)/($B$2-$B$3)*1/(1+$B$2)^5+(SUM($C$6:$C$10)))/'Build'!P8"
    ws["C26"] = "rough: EV per unit of FCFF margin, computed on the same discount factors"
    ws["A27"] = "Value per share, mid-year convention (book convention)"
    ws["B27"] = "=B19"
    ws["A28"] = "Value per share, end-of-year convention (sensitivity)"
    ws["B28"] = "=((B6/(1+B2)^1+B7/(1+B2)^2+B8/(1+B2)^3+B9/(1+B2)^4+B10/(1+B2)^5)+B14-B16)/B18"
    ws["C28"] = "same forecast discounted end-of-year (exponents 1 to 5) instead of the book mid-year convention"

    # ---------------- Multiples ----------------
    ws = wb.create_sheet("Multiples")
    ws["A1"] = "Multiple"; ws["B1"] = "FY2025"; ws["C1"] = "Comment"
    ws["A2"] = "Share price"; ws["B2"] = 83.14
    ws["A3"] = "Shares (m)"; ws["B3"] = 653.130708
    ws["A4"] = "Market capitalisation"; ws["B4"] = "=B2*B3"
    ws["A5"] = "Net debt"; ws["B5"] = "='Balance Sheet'!F17"
    ws["A6"] = "Enterprise value"; ws["B6"] = "=B4+B5"
    ws["A7"] = "EBITDA (FY2025)"; ws["B7"] = "='P&L'!F8+'P&L'!F5"
    ws["A8"] = "EV / EBITDA"; ws["B8"] = "=B6/B7"
    ws["A9"] = "EBIT (FY2025)"; ws["B9"] = "='P&L'!F8"
    ws["A10"] = "EV / EBIT"; ws["B10"] = "=B6/B9"
    ws["A11"] = "EPS (FY2025)"; ws["B11"] = "='P&L'!F14"
    ws["A12"] = "P / E"; ws["B12"] = "=B2/B11"
    ws["A13"] = "Free cash flow to the firm (FY2025)"; ws["B13"] = "='Build'!F17"
    ws["A14"] = "EV / FCFF"; ws["B14"] = "=B6/B13"
    ws["A16"] = "Value at the base scenario FCFF and a peer multiple"
    ws["A17"] = "Base case EV / EBITDA"; ws["B17"] = 6.5
    ws["C17"] = "analyst: cycle-average for a network carrier, to overwrite from Peers"
    ws["A18"] = "Base case EBITDA (FY2026E)"; ws["B18"] = "='Build'!L12+'Build'!L11"
    ws["A19"] = "Implied enterprise value"; ws["B19"] = "=B17*B18"
    ws["A20"] = "Implied value per share"; ws["B20"] = "=(B19-B5)/B3"
    ws["C20"] = "the multiple cross-check: the DCF and the multiple should land in the same range"
    ws["A22"] = "Price target bridge"
    ws["A23"] = "DCF value per share"; ws["B23"] = "=DCF!B19"
    ws["A24"] = "Multiple value per share"; ws["B24"] = "=B20"
    ws["A25"] = "Price target (average of the two)"; ws["B25"] = "=AVERAGE(B23,B24)"
    ws["A26"] = "Upside to the price target"; ws["B26"] = "=B25/B2-1"



    # ---------------- Roll to FY2026E (nine months actual plus a fourth-quarter stub) ----------------
    ws = wb.create_sheet("Roll 2026")
    ws["A1"] = "Roll to FY2026E: nine months reported plus a fourth-quarter stub"
    ws["A1"].font = bold
    ws["A2"] = ("Source: 10-Q XBRL facts (9M 2026 and 9M 2025), FY2025 10-K; stub grown at the "
                "Q3 year-over-year rate; discounting mid-year, book convention (exponents 0.5 to 4.5), as in the DCF sheet")
    data = [
        (4, "Total operating revenue", 63364, 47361, 55797, 16003, 16673, 20186),
        (5, "Aircraft fuel", 9819, 7439, 11202, 2380, 2570, 4351),
        (6, "Salaries and related costs", 17520, 12928, 14124, 4592, 4443, 4822),
        (7, "Depreciation and amortization", 2443, 1823, 1964, 620, 614, 673),
        (8, "Total operating expenses", 57542, 43006, 51978, 14536, 14989, 18732),
    ]
    ws.cell(3, 1, "Line (USD m)").font = bold
    for j, h in enumerate(["FY2025", "9M 2025", "9M 2026", "Q4 2025", "Q3 2025", "Q3 2026",
                           "Q3 y/y", "Q4 2026E stub", "FY2026E"], start=2):
        ws.cell(3, j, h)
    for r, lab, fy25, m9_25, m9_26, q4_25, q3_25, q3_26 in data:
        ws.cell(r, 1, lab)
        for j, v in enumerate([fy25, m9_25, m9_26, q4_25, q3_25, q3_26], start=2):
            ws.cell(r, j, v)
        ws.cell(r, 8, f"=G{r}/F{r}-1")
        ws.cell(r, 9, f"=E{r}*(1+H{r})")
        ws.cell(r, 10, f"=D{r}+I{r}")
    ws.cell(10, 1, "Operating income").font = bold
    ws.cell(11, 1, "Net income").font = bold
    ws.cell(12, 1, "Diluted EPS (USD)").font = bold
    ws.cell(13, 1, "EBIT margin").font = bold
    for j, v in zip(range(2, 8), [5822, 4355, 3819, 1467, 1684, 1454]):
        ws.cell(10, j, v)
    for j, v in zip(range(2, 8), [5005, 3786, 2070, 1219, 1417, 756]):
        ws.cell(11, j, v)
    ws.cell(10, 8, "=G10/F10-1")
    ws.cell(11, 8, "=G11/F11-1")
    ws.cell(10, 9, "=E10*(1+H10)")
    ws.cell(11, 9, "=E11*(1+H11)")
    ws.cell(10, 10, "=D10+I10")
    ws.cell(11, 10, "=D11+I11")
    ws.cell(12, 10, "=J11/DCF!B18")
    ws.cell(13, 10, "=J10/J4")
    ws.cell(15, 1, "Comparison with the street (free proxy, 30 Dec 2026)").font = bold
    ws.cell(16, 1, "Street consensus revenue FY2026E"); ws.cell(16, 2, 75410)
    ws.cell(17, 1, "Our FY2026E revenue (9M actual plus stub)"); ws.cell(17, 2, "=J4")
    ws.cell(18, 1, "Gap"); ws.cell(18, 2, "=B17/B16-1")
    ws.cell(19, 1, "Street consensus EPS FY2026E (adjusted)"); ws.cell(19, 2, 5.32)
    ws.cell(20, 1, "Our FY2026E EPS (GAAP)"); ws.cell(20, 2, "=J12")
    ws.cell(21, 1, "Street price target (average)"); ws.cell(21, 2, 101.90)
    ws.cell(23, 1, "Rebased forecast from FY2026E (five years, then terminal)").font = bold
    ws.cell(24, 1, "Driver"); ws.cell(24, 2, "Value"); ws.cell(24, 3, "Note")
    rebased = [(25, "Revenue growth", 0.03, "analyst: nominal GDP"),
               (26, "EBIT margin", "=J13", "held at the FY2026E level"),
               (27, "D&A % of revenue", 0.035, "FY2026E level"),
               (28, "Capex (USD m)", 5000, "analyst: fleet plan"),
               (29, "Tax rate", 0.22, "median 5Y"),
               (30, "NWC % of revenue", "='Balance Sheet'!F21", "negative, the float of the loyalty programme"),
               (31, "WACC", "=DCF!B2", "unchanged"),
               (32, "Terminal growth", 0.02, "unchanged")]
    for r, lab, v, note in rebased:
        ws.cell(r, 1, lab)
        ws.cell(r, 2, v)
        ws.cell(r, 3, note)
    ws.cell(34, 1, "Year"); ws.cell(34, 2, "Revenue"); ws.cell(34, 3, "EBIT"); ws.cell(34, 4, "NOPAT")
    ws.cell(34, 5, "D&A"); ws.cell(34, 6, "Capex"); ws.cell(34, 7, "Change in NWC"); ws.cell(34, 8, "FCFF")
    ws.cell(34, 9, "Discount factor"); ws.cell(34, 10, "PV")
    for k in range(5):
        r = 35 + k
        cl = L(2)
        ws.cell(r, 1, 2027 + k)
        if k == 0:
            ws.cell(r, 2, "=$J$4*(1+$B$25)")
        else:
            ws.cell(r, 2, f"=B{r-1}*(1+$B$25)")
        ws.cell(r, 3, f"=B{r}*$B$26")
        ws.cell(r, 4, f"=C{r}*(1-$B$29)")
        ws.cell(r, 5, f"=B{r}*$B$27")
        ws.cell(r, 6, "=$B$28")
        prev = "=$J$4*$B$30" if k == 0 else f"=B{r-1}*$B$30"
        ws.cell(r, 7, f"=B{r}*$B$30-({'$J$4*$B$30' if k == 0 else f'B{r-1}*$B$30'})")
        ws.cell(r, 8, f"=D{r}+E{r}-F{r}-G{r}")
        ws.cell(r, 9, f"=1/(1+$B$31)^{k + 0.5}")
        ws.cell(r, 10, f"=H{r}*I{r}")
    ws.cell(41, 1, "Sum of discounted FCFF").font = bold; ws.cell(41, 2, "=SUM(J35:J39)")
    ws.cell(42, 1, "Terminal value"); ws.cell(42, 2, "=H39*(1+B32)/(B31-B32)")
    ws.cell(43, 1, "Discounted terminal value"); ws.cell(43, 2, "=B42/(1+B31)^5")
    ws.cell(44, 1, "Enterprise value"); ws.cell(44, 2, "=B41+B43")
    ws.cell(45, 1, "Net debt (FY2025 balance sheet)"); ws.cell(45, 2, "='Balance Sheet'!F17")
    ws.cell(46, 1, "Equity value"); ws.cell(46, 2, "=B44-B45")
    ws.cell(47, 1, "Value per share (rebased, USD)"); ws.cell(47, 2, "=B46/DCF!B18")
    ws.cell(48, 1, "Price"); ws.cell(48, 2, "=DCF!B20")
    ws.cell(49, 1, "Upside / (downside)"); ws.cell(49, 2, "=B47/B48-1")
    ws.cell(51, 1, "Reverse: implied terminal growth at the price (rebased FCFF)")
    ws.cell(51, 2, "=(((B48*DCF!B18+B45)-B41)*(1+B31)^5*B31-H39)/(((B48*DCF!B18+B45)-B41)*(1+B31)^5+H39)")
    ws.cell(52, 1, "Value per share, mid-year convention (book convention)")
    ws.cell(52, 2, "=B47")
    ws.cell(53, 1, "Value per share, end-of-year convention (sensitivity)")
    ws.cell(53, 2, "=((H35/(1+B31)^1+H36/(1+B31)^2+H37/(1+B31)^3+H38/(1+B31)^4+H39/(1+B31)^5)+B43-B45)/DCF!B18")

    # ---------------- Consensus (free proxy) ----------------
    ws = wb.create_sheet("Consensus")
    ws["A1"] = "Consensus and expectations (free proxy, not a paid estimates feed)"
    ws["A1"].font = bold
    ws["A2"] = "Source: stockanalysis.com/stocks/dal/forecast, read 30 Dec 2026; 25 analysts rated"
    ws["A3"] = "Note: the street EPS figures are non-GAAP adjusted, the model is GAAP"
    rows_c = [
        (5, "Street consensus revenue FY2026E (USD m)", 75410),
        (6, "Street consensus revenue FY2027E (USD m)", 77380),
        (7, "Street consensus revenue growth FY2027E", "=B6/B5-1"),
        (8, "Street consensus EPS FY2026E (USD, adjusted)", 5.32),
        (9, "Street consensus EPS FY2027E (USD, adjusted)", 7.50),
        (10, "Street price target, average (USD)", 101.90),
        (11, "Street price target, median (USD)", 104.30),
        (12, "Street price target, high (USD)", 125.0),
        (13, "Street price target, low (USD)", 53.0),
        (14, "Analysts contributing", 25),
        (16, "Facts already reported: 9M 2026 revenue (USD m)", 55797),
        (17, "Facts already reported: 9M 2026 operating income (USD m)", 3819),
        (18, "Facts already reported: 9M 2026 net income (USD m)", 2070),
        (20, "Our base case revenue FY2026E (USD m)", "='Build'!L8"),
        (21, "Our base case EBIT FY2026E (USD m)", "='Build'!L12"),
        (22, "Our base case EPS FY2026E (USD)", "=('Build'!L12*(1-'P&L'!I9))/DCF!B18"),
        (24, "Gap: street revenue less our base 2026E", "=B5-B20"),
        (25, "Gap: street revenue growth 2026 vs our capacity-led 2026E",
         "=B5/'P&L'!F2-1-('Build'!L8/'P&L'!F2-1)"),
        (26, "Gap: street price target less our DCF value", "=B10-DCF!B19"),
        (27, "Gap: street price target less our multiple cross-check", "=B10-Multiples!B24"),
    ]
    for r, lab, v in rows_c:
        ws.cell(r, 1, lab)
        ws.cell(r, 2, v)
    ws["A29"] = ("Read: the FY2025-anchored driver tree sits 13 pct below the street on 2026 "
                 "revenue and 20 pct below its price target. The gap is a forecast gap, not a "
                 "valuation dispute: nine months of 2026 are already reported. Roll 2026 rebases "
                 "the model on those nine months plus a fourth-quarter stub and lands within "
                 "0.3 pct of street revenue; the remaining disagreement is the margin.")
    order_extra = []

    # ---------------- Peers ----------------
    ws = wb.create_sheet("Peers")
    ws["A1"] = "Peer"; ws["A1"].font = bold
    for j, h in enumerate(["Ticker", "EV / EBITDA", "P / E", "FCF yield", "Source"], start=2):
        ws.cell(1, j, h)
    for i, (name, tick) in enumerate([("United Airlines", "UAL"), ("American Airlines", "AAL"),
                                      ("Southwest Airlines", "LUV"), ("JetBlue", "JBLU")],
                                     start=2):
        ws.cell(i, 1, name)
        ws.cell(i, 2, tick)

    order = ["Read me", "Operating Stats", "Revenue", "Costs", "P&L", "Balance Sheet",
             "Forecasts", "Build", "Scenarios", "DCF", "Multiples", "Consensus", "Roll 2026", "Peers"]
    wb._sheets = [wb[n] for n in order]
    wb.save(OUT)
    print("saved", OUT)


if __name__ == "__main__":
    main()
