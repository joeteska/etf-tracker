"""
03_update_historical.py
Appends new monthly price rows to an existing ETF_Historical.xlsx.
Edit NEW_MONTHS and NEW_PRICES below, then run:

    python scripts/03_update_historical.py

The script updates all 4 sheets:
  - Historical Prices  : new columns appended
  - Long Format        : new rows appended with MoM change
  - Summary Stats      : totals recomputed across full range
  - Chart              : rebuilt with extended date range

Output: data/ETF_Historical.xlsx (overwritten in place)
"""

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import LineChart, Series, Reference

# ── Edit this section when adding new months ──────────────────────────────────
NEW_MONTHS = [
    # "Apr-26", "May-26", ...
]

NEW_PRICES = {
    "VTI":  [],
    "VXUS": [],
    "VWO":  [],
    "AVUV": [],
    "AVDV": [],
}
# ─────────────────────────────────────────────────────────────────────────────

if not NEW_MONTHS:
    print("No new months defined — edit NEW_MONTHS and NEW_PRICES in this script.")
    raise SystemExit(0)

TICKERS = ["VTI", "VXUS", "VWO", "AVUV", "AVDV"]
NAMES = {
    "VTI":  "Vanguard Total Stock Market ETF",
    "VXUS": "Vanguard Total Intl Stock ETF",
    "VWO":  "Vanguard FTSE Emerging Markets ETF",
    "AVUV": "Avantis U.S. Small Cap Value ETF",
    "AVDV": "Avantis Intl Small Cap Value ETF",
}

NAVY  = "1A1A2E"
WHITE = "FFFFFF"
LIGHT = "F0F4FA"
MID   = "D1D9E6"
BLUE  = "2563EB"
GREEN = "16A34A"
RED   = "DC2626"

thin = Side(style="thin", color=MID)
bdr  = Border(left=thin, right=thin, top=thin, bottom=thin)

def hfont():
    return Font(name="Arial", bold=True, size=9, color=WHITE)

def dfont(bold=False, sz=9, color="1A1A2E"):
    return Font(name="Arial", bold=bold, size=sz, color=color)

wb   = load_workbook("data/ETF_Historical.xlsx")
ws   = wb["Historical Prices"]
ws2  = wb["Long Format (Notion-ready)"]
ws3  = wb["Summary Stats"]
ws4  = wb["Chart"]

# ── Sheet 1: append new month columns ────────────────────────────────────────
next_col = ws.max_column + 1

for ci, month in enumerate(NEW_MONTHS, start=next_col):
    c = ws.cell(2, ci, month)
    c.font = hfont(); c.fill = PatternFill("solid", fgColor=NAVY)
    c.alignment = Alignment(horizontal="center", vertical="center"); c.border = bdr
    ws.column_dimensions[get_column_letter(ci)].width = 9

    for ri, ticker in enumerate(TICKERS, start=3):
        bg   = LIGHT if ri % 2 == 0 else WHITE
        fill = PatternFill("solid", fgColor=bg)
        c = ws.cell(ri, ci, NEW_PRICES[ticker][ci - next_col])
        c.font = dfont(); c.fill = fill; c.border = bdr
        c.number_format = "$#,##0.00"
        c.alignment = Alignment(horizontal="right", vertical="center")

last_month = NEW_MONTHS[-1]
first_month_cell = ws.cell(2, 3).value
ws.merge_cells(f"A1:{get_column_letter(next_col + len(NEW_MONTHS) - 1)}1")
ws["A1"].value = f"ETF Monthly Average Close Prices  ·  {first_month_cell} – {last_month}"

# ── Sheet 2: append long-format rows ─────────────────────────────────────────
last_price = {}
for row in ws2.iter_rows(min_row=2, values_only=True):
    if row[1] in TICKERS and isinstance(row[3], (int, float)):
        last_price[row[1]] = row[3]

row_idx = ws2.max_row + 1
for ticker in TICKERS:
    prev = last_price.get(ticker)
    for mi, (month, price) in enumerate(zip(NEW_MONTHS, NEW_PRICES[ticker])):
        bg   = LIGHT if row_idx % 2 == 0 else WHITE
        fill = PatternFill("solid", fgColor=bg)
        ws2.row_dimensions[row_idx].height = 18

        def sc(col, val, fmt=None, bold=False, color="1A1A2E"):
            c = ws2.cell(row_idx, col, val)
            c.font = Font(name="Arial", size=9, bold=bold, color=color)
            c.fill = fill; c.border = bdr
            c.alignment = Alignment(
                horizontal="left" if col==3 else "center" if col<=2 else "right",
                vertical="center")
            if fmt: c.number_format = fmt

        sc(1, month)
        sc(2, ticker, bold=True, color=BLUE)
        sc(3, NAMES[ticker])
        sc(4, price, "$#,##0.00")

        if prev is not None:
            mom  = price - prev
            momp = mom / prev
            sc(5, mom,  "$#,##0.00", color=GREEN if mom  >= 0 else RED)
            sc(6, momp, "0.00%",     color=GREEN if momp >= 0 else RED)
        else:
            for col in (5, 6):
                c = ws2.cell(row_idx, col, "—")
                c.font = Font(name="Arial", size=9, color="888888")
                c.fill = fill; c.border = bdr
                c.alignment = Alignment(horizontal="center", vertical="center")

        prev = price
        row_idx += 1

# ── Sheet 3: recompute summary stats ─────────────────────────────────────────
all_prices = {t: [] for t in TICKERS}
for ri, ticker in enumerate(TICKERS, start=3):
    for ci in range(3, ws.max_column + 1):
        v = ws.cell(ri, ci).value
        if isinstance(v, (int, float)):
            all_prices[ticker].append(v)

for ri, ticker in enumerate(TICKERS, start=3):
    prices = all_prices[ticker]
    if not prices: continue
    start, end = prices[0], prices[-1]
    ret = (end - start) / start
    bg   = LIGHT if ri % 2 == 0 else WHITE
    fill = PatternFill("solid", fgColor=bg)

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

first_month_cell = ws.cell(2, 3).value
ws3["A1"].value = f"Summary  ·  {first_month_cell} – {last_month}"

# ── Sheet 4: extend chart data & rebuild chart ────────────────────────────────
chart_last_row = ws4.max_row
for mi, month in enumerate(NEW_MONTHS):
    r = chart_last_row + 1 + mi
    ws4.cell(r, 1, month).alignment = Alignment(horizontal="center", vertical="center")
    for ci, ticker in enumerate(TICKERS, start=2):
        c = ws4.cell(r, ci, NEW_PRICES[ticker][mi])
        c.number_format = "$#,##0.00"
        c.alignment = Alignment(horizontal="right", vertical="center")

ws4._charts.clear()
total_rows = ws4.max_row

chart = LineChart()
chart.title        = f"Monthly Avg Close  ·  {first_month_cell} – {last_month}"
chart.style        = 10
chart.y_axis.title = "Price (USD)"
chart.x_axis.title = "Month"
chart.width        = 26
chart.height       = 16

chart.set_categories(Reference(ws4, min_col=1, min_row=2, max_row=total_rows))
for ci, (ticker, color) in enumerate(zip(TICKERS, ["2563EB","16A34A","DC2626","9333EA","EA580C"]), start=2):
    s = Series(Reference(ws4, min_col=ci, min_row=1, max_row=total_rows), title_from_data=True)
    s.smooth = True
    s.graphicalProperties.line.solidFill = color
    s.graphicalProperties.line.width     = 20000
    chart.series.append(s)

ws4.add_chart(chart, "H2")

wb.save("data/ETF_Historical.xlsx")
print(f"Updated → data/ETF_Historical.xlsx  ({len(NEW_MONTHS)} new months × {len(TICKERS)} tickers)")
