# ETF Portfolio Tracker

A lightweight Python toolkit for building and maintaining an ETF price tracker spreadsheet, with optional live-price sync to Google Sheets and Notion.

## What's included

```
etf-tracker/
├── scripts/
│   ├── 01_build_tracker.py       # Build the live Google Sheets price tracker
│   ├── 02_build_historical.py    # Build the full historical workbook from scratch
│   └── 03_update_historical.py   # Append new monthly data to the historical workbook
├── data/
│   └── ETF_Historical.xlsx       # 49 months of monthly avg close prices (Mar 2022 – Mar 2026)
├── output/
│   └── ETF_Tracker.xlsx          # Live price tracker (import into Google Sheets)
├── requirements.txt
└── README.md
```

## Tracked ETFs

| Ticker | Name |
|--------|------|
| VTI    | Vanguard Total Stock Market ETF |
| VXUS   | Vanguard Total Intl Stock ETF |
| VWO    | Vanguard FTSE Emerging Markets ETF |
| AVUV   | Avantis U.S. Small Cap Value ETF |
| AVDV   | Avantis Intl Small Cap Value ETF |

## Quick start

```bash
git clone https://github.com/YOUR_USERNAME/etf-tracker.git
cd etf-tracker
pip install -r requirements.txt

# Build the live tracker (import this into Google Sheets)
python scripts/01_build_tracker.py

# Build the full historical workbook
python scripts/02_build_historical.py
```

## Adding new months

Open `scripts/03_update_historical.py` and fill in `NEW_MONTHS` and `NEW_PRICES`:

```python
NEW_MONTHS = ["Apr-26", "May-26"]

NEW_PRICES = {
    "VTI":  [330.00, 335.00],
    "VXUS": [78.00,  79.50],
    "VWO":  [54.50,  55.10],
    "AVUV": [107.00, 108.50],
    "AVDV": [99.50,  101.00],
}
```

Then run:

```bash
python scripts/03_update_historical.py
```

All 4 sheets in `data/ETF_Historical.xlsx` update automatically — wide format, long format, summary stats, and the embedded chart.

## Historical workbook — sheet guide

| Sheet | Description |
|-------|-------------|
| Historical Prices | Wide format: tickers as rows, months as columns |
| Long Format (Notion-ready) | One row per ticker per month, with MoM $ and % change |
| Summary Stats | Total return, min, max, avg per ETF across full range |
| Chart | Embedded line chart of all 5 ETFs |

## Live price tracker (Google Sheets)

`output/ETF_Tracker.xlsx` uses `GOOGLEFINANCE()` formulas that auto-refresh every ~15 minutes when open in Google Sheets.

**To use:** go to [sheets.google.com](https://sheets.google.com) → File → Import → Upload the file.

To add more tickers, type the symbol in column A (row 7+) and copy the formulas from row 6 down.

## Syncing to Notion (optional)

The **Long Format** sheet is structured as a Notion-ready table:

- **Join key:** Notion `Ticker` property → Sheet column B  
- **Push field:** Sheet `Avg Close (USD)` → Notion `Current Price USD`
- **Tool:** [Make.com](https://make.com) or [Zapier](https://zapier.com) — Google Sheets trigger → Notion update action

## Data notes

Historical prices are approximate monthly average closing prices sourced from public market data. They are provided for reference and portfolio tracking purposes — always verify with your broker or a primary data provider before making investment decisions.

## Requirements

```
openpyxl>=3.1.0
```
