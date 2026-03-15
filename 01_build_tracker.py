"""
01_build_tracker.py
Creates ETF_Tracker.xlsx — a Google Sheets-ready live price tracker.
All price cells use GOOGLEFINANCE() formulas that auto-refresh every ~15 min
when the file is open in Google Sheets.

Usage:
    python scripts/01_build_tracker.py

Output:
    output/ETF_Tracker.xlsx
"""

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

TICKERS = ["VTI", "VXUS", "VWO", "AVUV", "AVDV"]
NAMES = [
    "Vanguard Total Stock Market ETF",
    "Vanguard Total Intl Stock ETF",
    "Vanguard FTSE Emerging Markets ETF",
    "Avantis U.S. Small Cap Value ETF",
    "Avantis Intl Small Cap Value ETF",
]

HEADER_BG = "1A1A2E"
HEADER_FG = "FFFFFF"
ROW_ODD   = "F7F9FC"
ROW_EVEN  = "FFFFFF"
BORDER_CLR = "D1D9E6"

thin   = Side(style="thin", color=BORDER_CLR)
border = Border(left=thin, right=thin, top=thin, bottom=thin)

wb = Workbook()
ws = wb.active
ws.title = "ETF Tracker"

headers    = ["Ticker", "Name", "Price (USD)", "% Change (Day)", "52W High", "52W Low", "Volume", "Market Cap", "Last Update"]
col_widths = [10, 38, 14, 16, 12, 12, 16, 18, 22]

ws.row_dimensions[1].height = 30
for col_idx, (header, width) in enumerate(zip(headers, col_widths), start=1):
    cell = ws.cell(row=1, column=col_idx, value=header)
    cell.font      = Font(bold=True, color=HEADER_FG, size=11, name="Arial")
    cell.fill      = PatternFill("solid", fgColor=HEADER_BG)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border    = border
    ws.column_dimensions[get_column_letter(col_idx)].width = width

for row_idx, (ticker, name) in enumerate(zip(TICKERS, NAMES), start=2):
    bg   = ROW_ODD if row_idx % 2 == 0 else ROW_EVEN
    fill = PatternFill("solid", fgColor=bg)
    ws.row_dimensions[row_idx].height = 22

    formulas = [
        ticker,
        name,
        f'=IFERROR(GOOGLEFINANCE($A{row_idx},"price"),"")',
        f'=IFERROR(GOOGLEFINANCE($A{row_idx},"changepct"),"")',
        f'=IFERROR(GOOGLEFINANCE($A{row_idx},"high52"),"")',
        f'=IFERROR(GOOGLEFINANCE($A{row_idx},"low52"),"")',
        f'=IFERROR(GOOGLEFINANCE($A{row_idx},"volume"),"")',
        f'=IFERROR(GOOGLEFINANCE($A{row_idx},"marketcap"),"")',
        f'=IF($C{row_idx}="","",NOW())',
    ]
    for col_idx, value in enumerate(formulas, start=1):
        cell = ws.cell(row=row_idx, column=col_idx, value=value)
        cell.fill      = fill
        cell.border    = border
        cell.font      = Font(name="Arial", size=10)
        cell.alignment = Alignment(
            vertical="center",
            horizontal="left" if col_idx == 2 else "center",
        )

    ws.cell(row_idx, 3).number_format = "$#,##0.00"
    ws.cell(row_idx, 4).number_format = "0.00%"
    ws.cell(row_idx, 5).number_format = "$#,##0.00"
    ws.cell(row_idx, 6).number_format = "$#,##0.00"
    ws.cell(row_idx, 7).number_format = "#,##0"
    ws.cell(row_idx, 8).number_format = '$#,##0,,,"B"'
    ws.cell(row_idx, 9).number_format = "yyyy-mm-dd hh:mm"

ws.freeze_panes = "C2"

ws2 = wb.create_sheet("Instructions")
ws2.column_dimensions["A"].width = 70
notes = [
    ("ETF Live Price Tracker — Instructions", True),
    ("", False),
    ("1. Import this file into Google Sheets (File → Import → Upload).", False),
    ("2. GOOGLEFINANCE formulas only work inside Google Sheets, not Excel.", False),
    ("3. Prices refresh automatically every ~15–20 min while the sheet is open.", False),
    ("   Force refresh: Ctrl+Shift+F9 (Win) or Cmd+Shift+F9 (Mac).", False),
    ("", False),
    ("4. To add tickers: type a symbol in column A (row 7+), copy row 6 formulas down.", False),
    ("5. Market Cap may be blank for some ETFs — normal behaviour.", False),
    ("6. For exchange-explicit tickers use: NYSEARCA:VTI (usually not needed).", False),
    ("", False),
    ("NOTION SYNC (optional):", True),
    ("  Join key : Notion 'Ticker' property  →  Sheet column A", False),
    ("  Push     : Sheet 'Price (USD)'       →  Notion 'Current Price USD'", False),
    ("  Tool     : Make.com or Zapier — Google Sheets trigger → Notion update", False),
]
for i, (text, bold) in enumerate(notes, start=1):
    cell = ws2.cell(row=i, column=1, value=text)
    cell.font      = Font(name="Arial", size=10, bold=bold)
    cell.alignment = Alignment(wrap_text=True)

import os
os.makedirs("output", exist_ok=True)
wb.save("output/ETF_Tracker.xlsx")
print("Saved → output/ETF_Tracker.xlsx")
