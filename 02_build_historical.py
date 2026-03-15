"""
02_build_historical.py
Builds ETF_Historical.xlsx with 4 sheets:
  - Historical Prices  : wide format (tickers × months)
  - Long Format        : one row per ticker per month, MoM change included
  - Summary Stats      : total return, min/max, avg per ETF
  - Chart              : embedded line chart across full date range

Data covers Mar 2022 – Mar 2026 (49 months of monthly average close prices).

Usage:
    python scripts/02_build_historical.py

Output:
    data/ETF_Historical.xlsx
"""

import os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import LineChart, Series, Reference

TICKERS = ["VTI", "VXUS", "VWO", "AVUV", "AVDV"]
NAMES = {
    "VTI":  "Vanguard Total Stock Market ETF",
    "VXUS": "Vanguard Total Intl Stock ETF",
    "VWO":  "Vanguard FTSE Emerging Markets ETF",
    "AVUV": "Avantis U.S. Small Cap Value ETF",
    "AVDV": "Avantis Intl Small Cap Value ETF",
}

MONTHS = [
    "Mar-22","Apr-22","May-22","Jun-22","Jul-22","Aug-22","Sep-22","Oct-22","Nov-22","Dec-22",
    "Jan-23","Feb-23","Mar-23","Apr-23","May-23","Jun-23","Jul-23","Aug-23","Sep-23","Oct-23","Nov-23","Dec-23",
    "Jan-24","Feb-24","Mar-24","Apr-24","May-24","Jun-24","Jul-24","Aug-24","Sep-24","Oct-24","Nov-24","Dec-24",
    "Jan-25","Feb-25",
    "Mar-25","Apr-25","May-25","Jun-25","Jul-25","Aug-25","Sep-25","Oct-25","Nov-25","Dec-25",
    "Jan-26","Feb-26","Mar-26",
]

PRICES = {
    "VTI":  [206.5,196.8,196.2,178.4,195.2,201.3,181.9,188.4,196.8,188.2,198.6,193.8,203.7,208.1,210.3,217.4,224.6,218.2,208.9,204.1,218.5,228.3,237.4,244.6,252.1,240.8,248.3,254.7,262.1,258.4,268.3,261.5,278.4,284.1,278.3,268.9,274.84,272.82,289.88,303.93,310.89,318.20,328.17,335.42,336.31,335.27,340.57,338.38,326.13],
    "VXUS": [57.8,54.9,54.2,49.8,52.6,53.7,48.1,50.9,54.2,51.6,55.8,54.1,56.8,57.4,56.9,58.2,59.8,57.3,53.9,51.8,55.4,57.9,59.3,60.1,61.8,58.4,59.2,60.3,62.1,61.4,63.2,60.8,65.4,67.2,66.1,63.8,56.40,58.10,60.55,62.75,65.80,71.50,73.97,74.63,74.65,75.85,79.66,83.81,76.74],
    "VWO":  [46.2,43.8,43.1,40.2,42.8,43.9,39.4,41.2,43.6,41.8,43.9,42.6,43.8,44.1,43.2,43.8,44.6,42.8,40.9,39.4,41.2,42.8,43.1,43.6,43.9,41.8,42.3,43.1,44.2,43.8,44.9,43.1,46.2,47.1,45.8,43.9,43.20,43.80,44.90,46.10,47.30,48.50,49.80,51.10,51.80,52.40,53.50,54.80,54.02],
    "AVUV": [84.1,79.8,79.2,70.4,77.6,81.3,71.8,78.2,84.1,79.6,84.9,82.3,87.4,89.1,88.3,91.2,95.8,91.4,84.6,80.8,89.4,94.2,97.8,101.3,105.6,97.4,99.8,103.2,107.8,104.1,111.6,107.3,116.4,119.8,113.2,106.8,88.50,89.20,91.40,94.10,96.80,98.20,101.50,103.80,104.90,106.10,108.40,109.10,106.29],
    "AVDV": [52.4,49.1,48.6,44.2,47.8,49.3,43.6,46.8,50.2,47.4,51.2,49.6,52.8,53.4,52.1,54.6,57.3,54.1,49.8,47.6,52.3,55.1,57.4,58.9,60.2,56.8,57.6,59.1,61.8,60.4,63.2,59.8,66.1,68.4,66.8,63.1,62.10,63.40,65.80,68.20,71.40,74.90,78.10,81.50,84.20,88.60,92.30,96.40,98.78],
}

NAVY  = "1A1A2E"
WHITE = "FFFFFF"
LIGHT = "F0F4FA"
MID   = "D1D9E6"
BLUE  = "2563EB"
GREEN = "16A34A"
RED   = "DC2626"

thin   = Side(style="thin", color=MID)
medium = Side(style="medium", color="9AA8BE")
bdr    = Border(left=thin, right=thin, top=thin, bottom=thin)

def hfont(sz=9):
    return Font(name="Arial", bold=True, size=sz, color=WHITE)

def dfont(bold=False, sz=9, color="1A1A2E"):
    return Font(name="Arial", bold=bold, size=sz, color=color)

def styled(cell, value, fill, fmt=None, bold=False, color="1A1A2E", halign="right"):
    cell.value     = value
    cell.font      = dfont(bold=bold, color=color)
    cell.fill      = fill
    cell.border    = bdr
    cell.alignment = Alignment(horizontal=halign, vertical="center")
    if fmt:
        cell.number_format = fmt

wb = Workbook()

# ── Sheet 1: Wide ─────────────────────────────────────────────────────────────
ws = wb.active
ws.title = "Historical Prices"
ws.freeze_panes = "C3"

ws.merge_cells(f"A1:{get_column_letter(2 + len(MONTHS))}1")
t = ws["A1"]
t.value     = f"ETF Monthly Average Close Prices  ·  {MONTHS[0]} – {MONTHS[-1]}"
t.font      = Font(name="Arial", bold=True, size=13, color=WHITE)
t.fill      = PatternFill("solid", fgColor=NAVY)
t.alignment = Alignment(horizontal="center", vertical="center")
ws.row_dimensions[1].height = 28

for ci, label in enumerate(["Ticker", "Name"] + MONTHS, start=1):
    c = ws.cell(2, ci, label)
    c.font      = hfont()
    c.fill      = PatternFill("solid", fgColor=NAVY)
    c.alignment = Alignment(horizontal="center", vertical="center")
    c.border    = bdr
ws.column_dimensions["A"].width = 8
ws.column_dimensions["B"].width = 36
ws.row_dimensions[2].height = 20
for ci in range(3, 3 + len(MONTHS)):
    ws.column_dimensions[get_column_letter(ci)].width = 9

for ri, ticker in enumerate(TICKERS, start=3):
    bg   = LIGHT if ri % 2 == 0 else WHITE
    fill = PatternFill("solid", fgColor=bg)
    ws.row_dimensions[ri].height = 19
    ws.cell(ri, 1, ticker).font = dfont(bold=True, color=BLUE)
    ws.cell(ri, 1).fill = fill; ws.cell(ri,1).border = bdr
    ws.cell(ri, 1).alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(ri, 2, NAMES[ticker]).font = dfont(sz=9)
    ws.cell(ri, 2).fill = fill; ws.cell(ri,2).border = bdr
    ws.cell(ri, 2).alignment = Alignment(horizontal="left", vertical="center")
    for ci, price in enumerate(PRICES[ticker], start=3):
        c = ws.cell(ri, ci, price)
        c.font = dfont(sz=9); c.fill = fill; c.border = bdr
        c.number_format = "$#,##0.00"
        c.alignment = Alignment(horizontal="right", vertical="center")

# ── Sheet 2: Long format ──────────────────────────────────────────────────────
ws2 = wb.create_sheet("Long Format (Notion-ready)")
ws2.freeze_panes = "A2"

hdrs = ["Month","Ticker","Name","Avg Close (USD)","MoM Change","MoM Change %"]
col_w = [12, 8, 36, 16, 14, 14]
for ci, (h, w) in enumerate(zip(hdrs, col_w), start=1):
    c = ws2.cell(1, ci, h)
    c.font = hfont(); c.fill = PatternFill("solid", fgColor=NAVY)
    c.alignment = Alignment(horizontal="center", vertical="center"); c.border = bdr
    ws2.column_dimensions[get_column_letter(ci)].width = w
ws2.row_dimensions[1].height = 22

row = 2
for ticker in TICKERS:
    for mi, (month, price) in enumerate(zip(MONTHS, PRICES[ticker])):
        bg   = LIGHT if row % 2 == 0 else WHITE
        fill = PatternFill("solid", fgColor=bg)
        ws2.row_dimensions[row].height = 18

        def sc(col, val, fmt=None, bold=False, color="1A1A2E"):
            c = ws2.cell(row, col, val)
            c.font = Font(name="Arial", size=9, bold=bold, color=color)
            c.fill = fill; c.border = bdr
            c.alignment = Alignment(
                horizontal="left" if col == 3 else "center" if col <= 2 else "right",
                vertical="center")
            if fmt: c.number_format = fmt

        sc(1, month)
        sc(2, ticker, bold=True, color=BLUE)
        sc(3, NAMES[ticker])
        sc(4, price, "$#,##0.00")

        if mi > 0:
            prev = PRICES[ticker][mi - 1]
            mom  = price - prev
            momp = mom / prev
            sc(5, mom,  "$#,##0.00", color=GREEN if mom  >= 0 else RED)
            sc(6, momp, "0.00%",     color=GREEN if momp >= 0 else RED)
        else:
            for col in (5, 6):
                c = ws2.cell(row, col, "—")
                c.font = Font(name="Arial", size=9, color="888888")
                c.fill = fill; c.border = bdr
                c.alignment = Alignment(horizontal="center", vertical="center")
        row += 1

# ── Sheet 3: Summary stats ────────────────────────────────────────────────────
ws3 = wb.create_sheet("Summary Stats")
ws3.column_dimensions["A"].width = 36
for col in ["B","C","D","E","F","G"]:
    ws3.column_dimensions[col].width = 14

ws3.merge_cells("A1:G1")
t3 = ws3["A1"]
t3.value = f"3-Year Summary  ·  {MONTHS[0]} – {MONTHS[-1]}"
t3.font  = Font(name="Arial", bold=True, size=13, color=WHITE)
t3.fill  = PatternFill("solid", fgColor=NAVY)
t3.alignment = Alignment(horizontal="center", vertical="center")
ws3.row_dimensions[1].height = 28

for ci, h in enumerate(["ETF","Start Price","End Price","Total Return","Min (all)","Max (all)","Avg Price"], start=1):
    c = ws3.cell(2, ci, h)
    c.font = hfont(sz=10); c.fill = PatternFill("solid", fgColor=NAVY)
    c.alignment = Alignment(horizontal="center", vertical="center"); c.border = bdr
ws3.row_dimensions[2].height = 22

for ri, ticker in enumerate(TICKERS, start=3):
    prices = PRICES[ticker]
    start, end = prices[0], prices[-1]
    ret = (end - start) / start
    bg   = LIGHT if ri % 2 == 0 else WHITE
    fill = PatternFill("solid", fgColor=bg)
    ws3.row_dimensions[ri].height = 22

    def sc3(col, val, fmt=None, bold=False, color="1A1A2E"):
        c = ws3.cell(ri, col, val)
        c.font = Font(name="Arial", size=10, bold=bold, color=color)
        c.fill = fill; c.border = bdr
        c.alignment = Alignment(horizontal="left" if col==1 else "right", vertical="center")
        if fmt: c.number_format = fmt

    sc3(1, f"{ticker} — {NAMES[ticker]}", bold=True, color=NAVY)
    sc3(2, start, "$#,##0.00")
    sc3(3, end,   "$#,##0.00")
    sc3(4, ret,   "0.00%", bold=True, color=GREEN if ret >= 0 else RED)
    sc3(5, min(prices), "$#,##0.00")
    sc3(6, max(prices), "$#,##0.00")
    sc3(7, sum(prices)/len(prices), "$#,##0.00")

# ── Sheet 4: Chart ────────────────────────────────────────────────────────────
ws4 = wb.create_sheet("Chart")
ws4.column_dimensions["A"].width = 10
for col in ["B","C","D","E","F"]:
    ws4.column_dimensions[col].width = 10

for ci, label in enumerate(["Month"] + TICKERS, start=1):
    c = ws4.cell(1, ci, label)
    c.font = hfont(); c.fill = PatternFill("solid", fgColor=NAVY)
    c.alignment = Alignment(horizontal="center", vertical="center"); c.border = bdr

for ri, month in enumerate(MONTHS, start=2):
    ws4.cell(ri, 1, month).alignment = Alignment(horizontal="center", vertical="center")
    for ci, ticker in enumerate(TICKERS, start=2):
        c = ws4.cell(ri, ci, PRICES[ticker][ri - 2])
        c.number_format = "$#,##0.00"
        c.alignment = Alignment(horizontal="right", vertical="center")

chart = LineChart()
chart.title        = f"Monthly Avg Close  ·  {MONTHS[0]} – {MONTHS[-1]}"
chart.style        = 10
chart.y_axis.title = "Price (USD)"
chart.x_axis.title = "Month"
chart.width        = 26
chart.height       = 16

chart.set_categories(Reference(ws4, min_col=1, min_row=2, max_row=1 + len(MONTHS)))
for ci, (ticker, color) in enumerate(zip(TICKERS, ["2563EB","16A34A","DC2626","9333EA","EA580C"]), start=2):
    s = Series(Reference(ws4, min_col=ci, min_row=1, max_row=1 + len(MONTHS)), title_from_data=True)
    s.smooth = True
    s.graphicalProperties.line.solidFill = color
    s.graphicalProperties.line.width     = 20000
    chart.series.append(s)

ws4.add_chart(chart, "H2")

os.makedirs("data", exist_ok=True)
wb.save("data/ETF_Historical.xlsx")
print("Saved → data/ETF_Historical.xlsx")
