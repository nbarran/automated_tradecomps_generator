# Automated Trading Comps Generator

A Python CLI tool that pulls live financial data from Yahoo Finance and generates institutional-style trading comparables tables, complete with implied share price analysis, exportable as formatted Excel or CSV.

---

## Features

### Data Pipeline
- Pulls 3 fiscal years (2023–2025) of financial data via `yfinance`, plus a TTM (trailing twelve months) mode built from the last 4 quarters of quarterly filings
- Retrieves: Revenue, EBITDA, EBIT, Net Income, FCF (Operating Cash Flow − CapEx), EPS, Current Price, Shares Outstanding, Enterprise Value, Market Cap, Cash, Total Debt, 52-Week High %

### Trading Multiples Table
- Calculates any combination of EV-based and price-based multiples: `EV/Revenue`, `EV/EBITDA`, `EV/EBIT`, `EV/FCF`, `P/E`, `P/FCF`, `P/Revenue`, `P/EBITDA`
- Three required multiples (`EV/Revenue`, `EV/EBITDA`, `P/E`) are always appended automatically for use in the implied price matrix
- Mean and Median summary rows appended to the bottom of the comps table
- YoY revenue growth, EBITDA margin, and profit margin calculated per period

### Implied Share Price Matrix
- Derives implied share price for each ticker across **4 scenarios** (Minimum, Mean, Median, Maximum) using peer group multiples
- EV-bridge math: `Implied EV = Multiple × Metric` → `Implied Equity Value = Implied EV − Debt + Cash` → `Implied Price = Implied Equity Value / Shares`
- P/E bridge: `Implied Market Cap = Multiple × Net Income` → `Implied Price = Implied Market Cap / Shares`
- NaN-safe: suppresses meaningless multiples (zero or negative denominators)

### Flexible Input Parsing
- **Alias system** maps shorthand inputs to canonical metric names (e.g., `ev/r` → `EV/Revenue`, `p/fcf` → `P/FCF`)
- Case-insensitive multiple parsing via a normalized alias dictionary
- Gracefully skips unrecognized tickers or multiples with a warning rather than crashing

### Export Options
| Format | Description |
|--------|-------------|
| `.xlsx` | Fully formatted Excel workbook with color-coded headers, conditional formatting (color scales) on multiple columns, frozen panes, and number formatting |
| `.csv` | Flat export with three labeled sections: Trading Multiples, Implied Share Price Matrix, Raw Financial Database |

---

## Installation

```bash
pip install yfinance pandas openpyxl xlsxwriter numpy
```

**Python 3.8+** required.

---

## Usage

```bash
python trading_comps_v20.py
```

You will be prompted for:

```
Enter ticker symbols (comma-separated):         e.g. AAPL, MSFT, GOOGL
Enter additional trading multiples (e.g. EV/EBIT, P/FCF):
Select period mode (fy | ttm) [Default: fy]:
Select output format (xlsx or csv) [Default: xlsx]:
Choose a custom save location? (y/N) [Default: No]:
```

Output is saved as `Trading_Comps_<TICKERS>_<MODE>.<ext>` in the current directory, or a custom path if specified.

---

## Output Structure

### Sheet 1 — Trading Comps (Excel) / Sections (CSV)

**Trading Multiples Table**
| Column Group | Contents |
|---|---|
| Header | Ticker, Company Name, Price, Shares, EV, Mkt Cap, 52Wk% |
| Financials | Revenue, EBITDA, EBIT, Net Income, FCF, EPS (per period) |
| Growth & Margins | YoY Revenue Growth, EBITDA Margin, Profit Margin |
| Multiples | All requested + required multiples per period |
| Summary | Mean and Median rows |

**Implied Share Price Matrix**
- Per-ticker rows for each scenario (Min / Mean / Median / Max)
- Shows the applied multiple, base metric, implied EV or equity value, and final implied price vs. current price

**Raw Financial Database**
- Full 3-year (or TTM) data pull including all balance sheet and income statement items in $mm

---

## Supported Multiples & Aliases

| Input | Resolves To |
|---|---|
| `ev/r`, `ev/rev`, `ev/revenue` | EV/Revenue |
| `ev/ebitda` | EV/EBITDA |
| `ev/ebit` | EV/EBIT |
| `ev/fcf` | EV/FCF |
| `p/e`, `mc/ni` | P/E |
| `p/fcf` | P/FCF |
| `p/revenue`, `p/r` | P/Revenue |
| `p/ebitda` | P/EBITDA |

---

## Known Limitations

- **Data source**: Yahoo Finance (`yfinance`) is a free, unofficial API. Data may differ from Bloomberg or Capital IQ, particularly for fiscal year alignment and EBITDA (which yfinance may not always report directly)
- **Fiscal year misalignment**: Companies with non-December fiscal year-ends (e.g., WMT, COST) will have FY labels that don't match calendar years
- **EBITDA gaps**: If yfinance does not report EBITDA for a given year, the field will be `NaN` — EBIT is available as an alternative
- **Rate limiting**: Pulling large ticker lists may hit yfinance's unofficial rate limits; the tool prints per-ticker status so failures are visible

---

## Dependencies

| Library | Purpose |
|---|---|
| `yfinance` | Financial data API |
| `pandas` | Data wrangling and DataFrame construction |
| `numpy` | NaN handling and numeric operations |
| `openpyxl` | Excel workbook creation and formatting |
| `xlsxwriter` | Excel color scale conditional formatting |

---

## Author

Nick Barran — University of Washington, Foster School of Business
