#!/usr/bin/env python3
"""Quatremille exhibit style helpers (charte arretee le 30 Dec 2026, Desk).

Margins 5 pt (row 1 and column A empty), title in B2 with a gold medium bottom
rule, one 4 pt spacer row, then the navy band (FF16243B) with white bold text,
grey section bands (FFD9D9D9), Arial 9 body, Arial 10 bold title, colour code
blue input / black formula / green cross-sheet link, years 0\\A and 0\\E,
tab colours: base 16243B, bear C00000, bull 548235, support C1A05C.
"""
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

NAVY = "FF16243B"
GOLD = "FFC1A05C"
GREY = "FFD9D9D9"
WHITE = "FFFFFFFF"
BLUE = "FF0000FF"
GREEN = "FF006100"
BLACK = "FF000000"
RED = "FFC00000"
TAB_BASE = "FF16243B"
TAB_SUPPORT = "FFC1A05C"

MONEY = '#,##0;(#,##0);"-"'
MONEY1 = '#,##0.0;(#,##0.0);"-"'
MONEY2 = '#,##0.00;(#,##0.00);"-"'
PCT1 = '0.0%;(0.0%);"-"'
PCT2 = '0.00%;(0.00%);"-"'
PCT0 = '0%;(0%);"-"'
YEAR_A = '0\\A'
YEAR_E = '0\\E'
FACTOR = '0.0000'
MULT = '0.0"x"'
PRICE = '#,##0.00'
EPS = '#,##0.00'
SHARES = '#,##0.0'

NAVY_FILL = PatternFill("solid", fgColor=NAVY)
GREY_FILL = PatternFill("solid", fgColor=GREY)
THIN = Side(style="thin", color="FF000000")
GOLD_MED = Side(style="medium", color=GOLD)
HAIR = Side(style="hair", color="FF000000")
HAIR_B = Side(style="thin", color="FF000000")
MED_B = Side(style="medium", color="FF000000")

F_TITLE = Font(name="Arial", size=10, bold=True, color=BLACK)
F_BAND = Font(name="Arial", size=9, bold=True, color=WHITE)
F_BODY = Font(name="Arial", size=9, color=BLACK)
F_LABEL = Font(name="Arial", size=9, color=BLACK)
F_TOTAL = Font(name="Arial", size=9, bold=True, color=BLACK)
F_RATIO = Font(name="Arial", size=9, italic=True, color=BLACK)
F_SOURCE = Font(name="Arial", size=9, bold=True, color=BLACK)
F_SECTION = Font(name="Arial", size=9, bold=True, color=BLACK)
F_INPUT = Font(name="Arial", size=9, color=BLUE)
F_LINK = Font(name="Arial", size=9, color=GREEN)


def setup(ws, title, last_col, tab_color=TAB_SUPPORT, title_col="B"):
    """5 pt margins, title with gold rule, 4 pt spacer. Returns first body row (4)."""
    ws.sheet_view.showGridLines = False
    ws.row_dimensions[1].height = 5
    ws.column_dimensions["A"].width = 2.2  # renders as ~5 pt margin
    ws.sheet_properties.tabColor = tab_color
    c = ws[f"{title_col}2"]
    c.value = title
    c.font = F_TITLE
    c.alignment = Alignment(horizontal="left", vertical="center")
    c.border = Border(bottom=GOLD_MED)
    ws.row_dimensions[2].height = 15
    ws.row_dimensions[3].height = 4.0
    ws.column_dimensions["B"].width = 46
    return 4


def band(ws, row, first_col, last_col, values=None, height=16.5):
    """Navy band row; values is a list (first goes to first_col)."""
    ws.row_dimensions[row].height = height
    for col in range(first_col, last_col + 1):
        cell = ws.cell(row, col)
        cell.fill = NAVY_FILL
        cell.font = F_BAND
        cell.alignment = Alignment(horizontal="right" if col > first_col else "left",
                                   vertical="center")
    if values:
        for i, v in enumerate(values):
            if v is None:
                continue
            cell = ws.cell(row, first_col + i, v)
            cell.fill = NAVY_FILL
            cell.font = F_BAND


def section(ws, row, first_col, last_col, text):
    ws.row_dimensions[row].height = 14.25
    for col in range(first_col, last_col + 1):
        cell = ws.cell(row, col)
        if col == first_col:
            cell.value = text
        else:
            cell.value = None
        cell.fill = GREY_FILL
        cell.font = F_SECTION
        cell.alignment = Alignment(horizontal="left", vertical="center")


def source(ws, row, last_col, text):
    c = ws.cell(row, 2, text)
    c.font = F_SOURCE
    c.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[row].height = 14.25


def blank(ws, row, h=4.0):
    ws.row_dimensions[row].height = h


def put(ws, coord, value, kind="formula", fmt=None, bold=False, italic=False,
        indent=0, align=None, size=9):
    """Write a cell with the house colour and font rules.

    kind: input (blue constant) | formula (black formula) | link (green cross-sheet)
          | text | total (bold black) | ratio (italic)
    """
    cell = ws[coord]
    cell.value = value
    if kind == "input":
        font = Font(name="Arial", size=size, color=BLUE, bold=bold)
    elif kind == "link":
        font = Font(name="Arial", size=size, color=GREEN, bold=bold)
    elif kind == "total":
        font = Font(name="Arial", size=size, bold=True, color=BLACK)
    elif kind == "ratio":
        font = Font(name="Arial", size=size, italic=True, color=BLACK, bold=bold)
    elif kind == "text":
        font = Font(name="Arial", size=size, color=BLACK, bold=bold)
    else:
        font = Font(name="Arial", size=size, color=BLACK, bold=bold)
    cell.font = font
    if fmt:
        cell.number_format = fmt
    if align is None:
        align = "left" if isinstance(value, str) and not str(value).startswith("=") else "right"
    cell.alignment = Alignment(horizontal=align, vertical="center", indent=indent)
    return cell


def fmt_year(y, forecast):
    ws_format = YEAR_E if forecast else YEAR_A
    return ws_format


def finish(ws, last_col, last_row, landscape=True):
    ws.print_area = f"B2:{L(last_col)}{last_row}"
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.freeze_panes = None
    # default row height for body rows written without explicit height
    for r in range(4, last_row + 1):
        if ws.row_dimensions[r].height is None:
            ws.row_dimensions[r].height = 14.25
