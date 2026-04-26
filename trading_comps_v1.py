"""
Trading Comps Generator
Author: Nick Barran
"""

import sys
import warnings
from typing import Optional, List, Dict, Tuple
warnings.filterwarnings("ignore")

try:
    import yfinance as yf
    import pandas as pd
    import numpy as np
except ImportError as e:
    print(f"Missing dependency: {e}")
    print("Install with: pip install yfinance pandas openpyxl xlsxwriter")
    sys.exit(1)

# ─────────────────────────────────────────────
#  ALIAS / METRIC RESOLUTION
# ─────────────────────────────────────────────

ALIAS = {
    # Enterprise Value
    "ev": "Enterprise Value",
    "enterprise value": "Enterprise Value",
    "enterprisevalue": "Enterprise Value",
    # Revenue
    "r": "Revenue",
    "rev": "Revenue",
    "revenue": "Revenue",
    "sales": "Revenue",
    # EBITDA
    "ebitda": "EBITDA",
    # EBIT
    "ebit": "EBIT",
    # Net Income
    "ni": "Net Income",
    "netincome": "Net Income",
    "net income": "Net Income",
    # FCF
    "fcf": "FCF",
    "freecashflow": "FCF",
    "free cash flow": "FCF",
    # Price / Market Cap
    "p": "Current Price",
    "price": "Current Price",
    "current price": "Current Price",
    "mc": "Market Cap",
    "marketcap": "Market Cap",
    "market cap": "Market Cap",
    # EPS
    "eps": "EPS",
    # Share Count
    "shares": "Share Count",
    "sharecount": "Share Count",
    "share count": "Share Count",
}

# Required multiples that must always be present (for Implied Share Price)
REQUIRED_MULTIPLES = ["EV/Revenue", "EV/EBITDA", "P/E"]

# Map multiple string -> (numerator_col, denominator_col)
MULTIPLE_FORMULA = {
    "EV/Revenue":  ("Enterprise Value", "Revenue"),
    "EV/EBITDA":   ("Enterprise Value", "EBITDA"),
    "EV/EBIT":     ("Enterprise Value", "EBIT"),
    "EV/FCF":      ("Enterprise Value", "FCF"),
    "P/E":         ("Market Cap",       "Net Income"),
    "P/FCF":       ("Market Cap",       "FCF"),
    "P/Revenue":   ("Market Cap",       "Revenue"),
    "P/EBITDA":    ("Market Cap",       "EBITDA"),
}

FISCAL_YEARS = [2023, 2024, 2025]
YR = {2023: "'23", 2024: "'24", 2025: "'25"}


# ─────────────────────────────────────────────
#  HELPERS
# ─────────────────────────────────────────────

def resolve_multiple(raw: str) -> Optional[str]:
    """
    Parse user-typed multiple (e.g. 'ev/r', 'EV/Revenue') into canonical key.
    Returns None if unparseable.
    """
    parts = raw.strip().split("/")
    if len(parts) != 2:
        return None
    num_raw, den_raw = parts[0].strip().lower(), parts[1].strip().lower()
    num = ALIAS.get(num_raw)
    den = ALIAS.get(den_raw)
    if not num or not den:
        return None
    # Build canonical multiple name
    num_short = {
        "Enterprise Value": "EV",
        "Market Cap": "P",
        "Current Price": "P",
    }.get(num, num)
    den_short = "E" if den == "Net Income" else {
        "Revenue": "Revenue", "EBITDA": "EBITDA", "EBIT": "EBIT",
        "FCF": "FCF", "EPS": "EPS",
    }.get(den, den)
    canonical = f"{num_short}/{den_short}"
    # Map to standard key
    lookup = {
        "EV/Revenue": "EV/Revenue",
        "EV/EBITDA": "EV/EBITDA",
        "EV/EBIT": "EV/EBIT",
        "EV/FCF": "EV/FCF",
        "P/E": "P/E",
        "P/FCF": "P/FCF",
        "P/Revenue": "P/Revenue",
        "P/EBITDA": "P/EBITDA",
    }
    return lookup.get(canonical)


def fmt_millions(val):
    """Format number in millions."""
    if pd.isna(val) or val is None:
        return None
    return round(val / 1e6, 2)


def safe_div(a, b):
    """Return a/b, suppressing NaN, zero, and negative denominators (meaningless multiples)."""
    if pd.isna(a) or pd.isna(b) or b == 0 or b < 0:
        return np.nan
    return a / b


# ─────────────────────────────────────────────
#  DATA PULL
# ─────────────────────────────────────────────

def pull_ttm_metrics(t: "yf.Ticker") -> dict:
    """Sum last 4 quarters for each income/cashflow metric to get TTM figures."""
    result = {}
    try:
        q_inc = t.quarterly_financials
        qtrs = q_inc.columns[:4]

        def ttm_sum(df, candidates):
            for cand in candidates:
                if cand in df.index:
                    vals = [df.loc[cand, c] for c in qtrs if pd.notna(df.loc[cand, c])]
                    if vals:
                        return float(sum(vals))
            return np.nan

        result["Revenue"]    = ttm_sum(q_inc, ["Total Revenue", "Revenue"])
        result["EBITDA"]     = ttm_sum(q_inc, ["EBITDA", "Normalized EBITDA"])
        result["EBIT"]       = ttm_sum(q_inc, ["EBIT", "Operating Income"])
        result["Net Income"] = ttm_sum(q_inc, ["Net Income", "Net Income Common Stockholders"])
        result["EPS"]        = ttm_sum(q_inc, ["Diluted EPS", "Basic EPS"])

    except Exception:
        for k in ["Revenue", "EBITDA", "EBIT", "Net Income", "EPS"]:
            result[k] = np.nan

    try:
        q_cf = t.quarterly_cashflow
        qtrs_cf = q_cf.columns[:4]

        def ttm_cf(candidates):
            for cand in candidates:
                if cand in q_cf.index:
                    vals = [q_cf.loc[cand, c] for c in qtrs_cf if pd.notna(q_cf.loc[cand, c])]
                    if vals:
                        return float(sum(vals))
            return np.nan

        ocf   = ttm_cf(["Operating Cash Flow", "Cash Flow From Continuing Operating Activities"])
        capex = ttm_cf(["Capital Expenditure", "Purchase Of PPE"])
        result["FCF"] = (ocf + capex) if not pd.isna(ocf) and not pd.isna(capex) else (ocf if not pd.isna(ocf) else np.nan)

    except Exception:
        result["FCF"] = np.nan

    return result


def pull_ticker_data(ticker: str) -> dict:
    """Pull 3-year financial data + TTM for a ticker via yfinance."""
    t = yf.Ticker(ticker)
    info = t.info

    # ── Price / market data ──
    current_price = info.get("currentPrice") or info.get("regularMarketPrice") or np.nan
    shares_outstanding = info.get("sharesOutstanding") or np.nan  # raw
    shares_mm = shares_outstanding / 1e6 if not pd.isna(shares_outstanding) else np.nan

    week52_high = info.get("fiftyTwoWeekHigh") or np.nan
    week52_pct = safe_div(current_price, week52_high) if not pd.isna(week52_high) else np.nan

    # ── Balance sheet items ──
    cash = info.get("totalCash") or np.nan
    total_debt = info.get("totalDebt") or np.nan

    # ── Market cap and EV calculated from database values, not pulled from yfinance ──
    market_cap = (current_price * shares_outstanding
                  if not pd.isna(current_price) and not pd.isna(shares_outstanding)
                  else np.nan)
    enterprise_value = (market_cap + total_debt - cash
                        if not pd.isna(market_cap) and not pd.isna(total_debt) and not pd.isna(cash)
                        else market_cap)  # fallback to market cap if balance sheet items missing

    # ── Annual financials ──
    try:
        income   = t.financials
        cashflow = t.cashflow
    except Exception:
        income, cashflow = pd.DataFrame(), pd.DataFrame()

    def get_metric(df: pd.DataFrame, candidates: list, year: int):
        if df.empty:
            return np.nan
        for col in df.columns:
            if hasattr(col, 'year') and col.year == year:
                for cand in candidates:
                    if cand in df.index:
                        val = df.loc[cand, col]
                        if pd.notna(val):
                            return float(val)
        return np.nan

    rows = {}
    for yr in FISCAL_YEARS:
        revenue    = get_metric(income, ["Total Revenue", "Revenue"], yr)
        ebitda     = get_metric(income, ["EBITDA", "Normalized EBITDA"], yr)
        ebit       = get_metric(income, ["EBIT", "Operating Income"], yr)
        net_income = get_metric(income, ["Net Income", "Net Income Common Stockholders"], yr)
        eps        = get_metric(income, ["Diluted EPS", "Basic EPS", "EPS"], yr)
        if pd.isna(eps) and not pd.isna(net_income) and not pd.isna(shares_outstanding):
            eps = net_income / shares_outstanding

        ocf   = get_metric(cashflow, ["Operating Cash Flow", "Cash Flow From Continuing Operating Activities"], yr)
        capex = get_metric(cashflow, ["Capital Expenditure", "Purchase Of PPE"], yr)
        if not pd.isna(ocf) and not pd.isna(capex):
            fcf = ocf + capex
        elif not pd.isna(ocf):
            fcf = ocf
        else:
            fcf = np.nan

        rows[yr] = {
            "Revenue": revenue, "EBITDA": ebitda, "EBIT": ebit,
            "Net Income": net_income, "FCF": fcf, "EPS": eps,
        }

    # ── TTM ──
    rows["TTM"] = pull_ttm_metrics(t)

    return {
        "ticker": ticker.upper(),
        "name": info.get("longName") or info.get("shortName") or ticker.upper(),
        "current_price": current_price,
        "shares_mm": shares_mm,
        "enterprise_value": enterprise_value,
        "market_cap": market_cap,
        "week52_pct": week52_pct,
        "cash": cash,
        "total_debt": total_debt,
        "years": rows,
    }


# ─────────────────────────────────────────────
#  COMPS TABLE BUILD
# ─────────────────────────────────────────────

def build_comps_table(tickers: List[str], multiples: List[str],
                      period_mode: str = "fy") -> Tuple[pd.DataFrame, List[dict]]:
    """
    Build the Trading Multiples table.
    period_mode: 'fy'  -> 3 fiscal years (2023/2024/2025)
                 'ttm' -> current TTM only
    """
    all_data = []
    raw_list = []

    print("\nPulling data from yfinance...")
    for tk in tickers:
        print(f"  → {tk.upper()}", end="", flush=True)
        try:
            d = pull_ticker_data(tk)
            all_data.append(d)
            raw_list.append(d)
            print(" ✓")
        except Exception as e:
            print(f" ✗  ({e})")

    if not all_data:
        raise ValueError("No data was retrieved. Check tickers and internet connection.")

    # Determine which periods to show
    if period_mode == "ttm":
        periods = ["TTM"]
        period_labels = {"TTM": "TTM"}
    else:
        periods = FISCAL_YEARS
        period_labels = YR

    rows = []
    for d in all_data:
        row = {
            "Ticker": d["ticker"],
            "Company Name": d["name"],
            "Current Price": d["current_price"],
            "Share Count": d["shares_mm"],
            "Enterprise Value": d["enterprise_value"] / 1e6 if not pd.isna(d["enterprise_value"]) else np.nan,
            "Market Cap": d["market_cap"] / 1e6 if not pd.isna(d["market_cap"]) else np.nan,
            "52 Week High %": d["week52_pct"],
        }

        for period in periods:
            lbl = period_labels[period]
            fy = d["years"][period]
            row[f"Revenue {lbl}"]    = fmt_millions(fy["Revenue"])
            row[f"EBITDA {lbl}"]     = fmt_millions(fy["EBITDA"])
            row[f"EBIT {lbl}"]       = fmt_millions(fy["EBIT"])
            row[f"Net Income {lbl}"] = fmt_millions(fy["Net Income"])
            row[f"FCF {lbl}"]        = fmt_millions(fy["FCF"])
            row[f"EPS {lbl}"]        = fy["EPS"]

        # Growth & margins — only meaningful with multiple FY periods
        if period_mode == "fy":
            rev23 = fmt_millions(d["years"][2023]["Revenue"])
            rev24 = fmt_millions(d["years"][2024]["Revenue"])
            rev25 = fmt_millions(d["years"][2025]["Revenue"])
            row["Rev Growth '23-'24"] = safe_div(rev24 - rev23, abs(rev23)) if not pd.isna(rev23) and not pd.isna(rev24) else np.nan
            row["Rev Growth '24-'25"] = safe_div(rev25 - rev24, abs(rev24)) if not pd.isna(rev24) and not pd.isna(rev25) else np.nan
            row["EBITDA Margin '24"]  = safe_div(fmt_millions(d["years"][2024]["EBITDA"]), fmt_millions(d["years"][2024]["Revenue"]))
            row["EBITDA Margin '25"]  = safe_div(fmt_millions(d["years"][2025]["EBITDA"]), fmt_millions(d["years"][2025]["Revenue"]))
            row["Profit Margin '24"]  = safe_div(fmt_millions(d["years"][2024]["Net Income"]), fmt_millions(d["years"][2024]["Revenue"]))
            row["Profit Margin '25"]  = safe_div(fmt_millions(d["years"][2025]["Net Income"]), fmt_millions(d["years"][2025]["Revenue"]))
        else:
            ttm = d["years"]["TTM"]
            row["EBITDA Margin TTM"] = safe_div(fmt_millions(ttm["EBITDA"]), fmt_millions(ttm["Revenue"]))
            row["Profit Margin TTM"] = safe_div(fmt_millions(ttm["Net Income"]), fmt_millions(ttm["Revenue"]))

        # Trading multiples
        ev = row["Enterprise Value"]
        mc = row["Market Cap"]
        for mult in multiples:
            if mult not in MULTIPLE_FORMULA:
                continue
            _, den_name = MULTIPLE_FORMULA[mult]
            num_base = ev if "EV" in mult else mc
            for period in periods:
                lbl = period_labels[period]
                if den_name == "Net Income":
                    den_val = row.get(f"Net Income {lbl}")
                elif den_name == "EPS":
                    den_val = row.get(f"EPS {lbl}")
                else:
                    den_val = row.get(f"{den_name} {lbl}")
                row[f"{mult} {lbl}"] = safe_div(num_base, den_val) if den_val is not None else np.nan

        rows.append(row)

    df = pd.DataFrame(rows)

    # Mean / Median summary rows
    stat_cols = []
    if period_mode == "fy":
        stat_cols = [
            "Rev Growth '23-'24", "Rev Growth '24-'25",
            "EBITDA Margin '24", "EBITDA Margin '25",
            "Profit Margin '24", "Profit Margin '25",
        ]
    else:
        stat_cols = ["EBITDA Margin TTM", "Profit Margin TTM"]

    for mult in multiples:
        for period in periods:
            col = f"{mult} {period_labels[period]}"
            if col in df.columns:
                stat_cols.append(col)

    mean_row   = {"Ticker": "Mean",   "Company Name": ""}
    median_row = {"Ticker": "Median", "Company Name": ""}
    for col in stat_cols:
        if col in df.columns:
            numeric = pd.to_numeric(df[col], errors="coerce").replace([np.inf, -np.inf], np.nan)
            valid = numeric.dropna()
            mean_row[col]   = valid.mean()   if len(valid) > 0 else np.nan
            median_row[col] = valid.median() if len(valid) > 0 else np.nan

    comps_df = pd.concat([df, pd.DataFrame([mean_row, median_row])], ignore_index=True)
    return comps_df, raw_list


# ─────────────────────────────────────────────
#  IMPLIED SHARE PRICE
# ─────────────────────────────────────────────

def build_implied_price_matrix(raw_list: List[dict], comps_df: pd.DataFrame,
                               period_mode: str = "fy") -> List[dict]:
    """
    Compute implied share price using Min/Mean/Median/Max multiples.
    Uses TTM metrics when period_mode='ttm', otherwise FY2025.
    """
    period_key = "TTM" if period_mode == "ttm" else 2025
    period_lbl = "TTM" if period_mode == "ttm" else YR[2025]

    mean_row   = comps_df[comps_df["Ticker"] == "Mean"].iloc[0]   if "Mean"   in comps_df["Ticker"].values else None
    median_row = comps_df[comps_df["Ticker"] == "Median"].iloc[0] if "Median" in comps_df["Ticker"].values else None
    company_rows = comps_df[~comps_df["Ticker"].isin(["Mean", "Median"])]

    results = []
    for d in raw_list:
        tk  = d["ticker"]
        row = company_rows[company_rows["Ticker"] == tk]
        if row.empty:
            continue
        row = row.iloc[0]

        fy      = d["years"][period_key]
        rev     = fmt_millions(fy["Revenue"])
        ebitda  = fmt_millions(fy["EBITDA"])
        ni      = fmt_millions(fy["Net Income"])
        cash    = d["cash"]    / 1e6 if not pd.isna(d["cash"])       else 0
        debt    = d["total_debt"] / 1e6 if not pd.isna(d["total_debt"]) else 0
        shares  = d["shares_mm"]

        def implied_price_ev(mult_val, metric_val):
            # metric_val, cash, debt in $mm; shares in mm → $mm / mm = $/share
            if pd.isna(mult_val) or pd.isna(metric_val) or not shares or pd.isna(shares):
                return np.nan
            return (mult_val * metric_val - debt + cash) / shares

        def implied_price_pe(mult_val, ni_val):
            # ni_val in $mm; shares in mm → $mm / mm = $/share
            if pd.isna(mult_val) or pd.isna(ni_val) or ni_val <= 0 or not shares or pd.isna(shares):
                return np.nan
            return (mult_val * ni_val) / shares

        mult_scenarios = {}
        for mult, den_name in [("EV/Revenue", "Revenue"), ("EV/EBITDA", "EBITDA"), ("P/E", "Net Income")]:
            col_lbl = f"{mult} {period_lbl}"
            comp_vals = (
                pd.to_numeric(company_rows[col_lbl], errors="coerce")
                .replace([np.inf, -np.inf], np.nan).dropna()
                if col_lbl in company_rows.columns else pd.Series([], dtype=float)
            )
            scenarios = {}
            if len(comp_vals) > 0:
                scenarios["Minimum"] = comp_vals.min()
                scenarios["Maximum"] = comp_vals.max()
            if mean_row   is not None and col_lbl in mean_row.index:   scenarios["Mean"]   = mean_row[col_lbl]
            if median_row is not None and col_lbl in median_row.index: scenarios["Median"] = median_row[col_lbl]

            metric_val = {"Revenue": rev, "EBITDA": ebitda, "Net Income": ni}[den_name]
            prices = {}
            for scen, mv in scenarios.items():
                prices[scen] = implied_price_pe(mv, metric_val) if mult == "P/E" else implied_price_ev(mv, metric_val)

            mult_scenarios[mult] = {"multiple_scenarios": scenarios, "implied_price": prices, "metric": metric_val}

        results.append({
            "ticker": tk, "name": d["name"],
            "current_price": d["current_price"],
            "cash": cash, "debt": debt, "shares": shares,
            "period_lbl": period_lbl,
            "metrics": {"Revenue": rev, "EBITDA": ebitda, "Net Income": ni},
            "multiples": mult_scenarios,
        })

    return results


# ─────────────────────────────────────────────
#  XLSX EXPORT
# ─────────────────────────────────────────────

def export_xlsx(comps_df: pd.DataFrame, implied_list: List[dict], raw_list: List[dict],
                multiples: List[str], output_path: str, period_mode: str = "fy"):
    """Write formatted Excel file."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.formatting.rule import ColorScaleRule
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    ws = wb.active
    ws.title = "Trading Comps"

    # ── Color palette ──
    HEADER_FILL    = PatternFill("solid", fgColor="FF1F4E79")
    SUBHEADER_FILL = PatternFill("solid", fgColor="FF2E75B6")
    MEAN_MED_FILL  = PatternFill("solid", fgColor="FFF2F2F2")
    WHITE_FILL     = PatternFill("solid", fgColor="FFFFFFFF")
    TICKER_FILL    = PatternFill("solid", fgColor="FFEBF3FB")
    IMPLIED_HDR_FILL = PatternFill("solid", fgColor="FF375623")
    IMPLIED_SUB_FILL = PatternFill("solid", fgColor="FF70AD47")
    IMPLIED_ROW_FILL = PatternFill("solid", fgColor="FFE2EFDA")

    WHITE_FONT   = Font(name="Arial", bold=True, color="FFFFFFFF", size=9)
    DARK_FONT    = Font(name="Arial", size=9)
    BOLD_DARK    = Font(name="Arial", bold=True, size=9)

    CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
    LEFT = Alignment(horizontal="left", vertical="center")
    RIGHT = Alignment(horizontal="right", vertical="center")


    def write(ws, row, col, value, font=None, fill=None, align=None, num_fmt=None, border=None):
        cell = ws.cell(row=row, column=col, value=value)
        if font:   cell.font = font
        if fill:   cell.fill = fill
        if align:  cell.alignment = align
        if num_fmt: cell.number_format = num_fmt
        if border: cell.border = border
        return cell

    # ═══════════════════════════════════════════
    #  SECTION 1 – HEADER
    # ═══════════════════════════════════════════
    r = 1
    ws.row_dimensions[r].height = 20
    write(ws, r, 1, "Trading Comps Model", Font(name="Arial", bold=True, size=13, color="FF1F4E79"), align=LEFT)
    r += 1
    write(ws, r, 1, f"Date: {pd.Timestamp.today().strftime('%B %d, %Y')}", DARK_FONT, align=LEFT)
    r += 1
    write(ws, r, 1, "Currency: USD | Values in ($mm) unless noted", Font(name="Arial", size=8, italic=True, color="FF808080"), align=LEFT)
    r += 1
    write(ws, r, 1, "Nick Barran  |  nbarran@uw.edu", Font(name="Arial", size=8, italic=True, color="FF808080"), align=LEFT)
    r += 1
    write(ws, r, 1, "Data sourced from yfinance / Yahoo Finance", Font(name="Arial", size=8, italic=True, color="FF808080"), align=LEFT)
    r += 2  # blank row

    # ═══════════════════════════════════════════
    #  SECTION 2 – TRADING MULTIPLES TABLE
    # ═══════════════════════════════════════════
    company_rows = comps_df[~comps_df["Ticker"].isin(["Mean", "Median"])]
    summary_rows = comps_df[comps_df["Ticker"].isin(["Mean", "Median"])]

    # --- Column layout definition ---
    FIXED_COLS = [
        ("Ticker",            "Ticker",           10, "@"),
        ("Company Name",      "Company Name",     28, "@"),
        ("Current\nPrice",    "Current Price",    10, '$#,##0.00'),
        ("Share Count\n(mm)", "Share Count",      11, '#,##0.0'),
        ("Enterprise\nValue ($mm)", "Enterprise Value", 14, '#,##0'),
        ("Market\nCap ($mm)",       "Market Cap",       13, '#,##0'),
        ("52-Wk\nHigh %",     "52 Week High %",   10, '0.0%'),
    ]

    periods = ["TTM"] if period_mode == "ttm" else FISCAL_YEARS
    period_labels_map = {"TTM": "TTM"} if period_mode == "ttm" else YR

    def lbl(p):
        return period_labels_map[p]

    rev_cols    = [(f"{lbl(p)}\n($mm)", f"Revenue {lbl(p)}",    12, '#,##0') for p in periods]
    ebitda_cols = [(f"{lbl(p)}\n($mm)", f"EBITDA {lbl(p)}",     12, '#,##0') for p in periods]
    ebit_cols   = [(f"{lbl(p)}\n($mm)", f"EBIT {lbl(p)}",       12, '#,##0') for p in periods]
    ni_cols     = [(f"{lbl(p)}\n($mm)", f"Net Income {lbl(p)}", 12, '#,##0') for p in periods]
    fcf_cols    = [(f"{lbl(p)}\n($mm)", f"FCF {lbl(p)}",        12, '#,##0') for p in periods]

    if period_mode == "fy":
        growth_cols = [
            ("'23-'24\n%",       "Rev Growth '23-'24", 10, '0.0%'),
            ("'24-'25\n%",       "Rev Growth '24-'25", 10, '0.0%'),
            ("EBITDA Mgn\n'24",  "EBITDA Margin '24",  11, '0.0%'),
            ("EBITDA Mgn\n'25",  "EBITDA Margin '25",  11, '0.0%'),
            ("Profit Mgn\n'24",  "Profit Margin '24",  11, '0.0%'),
            ("Profit Mgn\n'25",  "Profit Margin '25",  11, '0.0%'),
        ]
    else:
        growth_cols = [
            ("EBITDA\nMgn", "EBITDA Margin TTM", 12, '0.0%'),
            ("Profit\nMgn", "Profit Margin TTM", 12, '0.0%'),
        ]

    mult_cols = []
    for mult in multiples:
        mult_cols += [(lbl(p), f"{mult} {lbl(p)}", 12, '0.0x') for p in periods]

    ALL_COLS = FIXED_COLS + rev_cols + ebitda_cols + ebit_cols + ni_cols + fcf_cols + growth_cols + mult_cols

    n_fin_cols = len(periods)
    n_growth   = len(growth_cols)  # no spacer to subtract

    # --- Super-header row (no "Trading Multiples" title above it) ---
    def span_merge(ws, r, start_col, end_col, text, fill, font, border=None):
        if start_col == end_col:
            cell = ws.cell(row=r, column=start_col, value=text)
        else:
            ws.merge_cells(start_row=r, start_column=start_col,
                           end_row=r, end_column=end_col)
            cell = ws.cell(row=r, column=start_col, value=text)
        cell.fill = fill
        cell.font = font
        cell.alignment = CENTER
        if border:
            cell.border = border

    super_r = r
    ws.row_dimensions[super_r].height = 18

    col_idx = 1
    span_merge(ws, super_r, col_idx, col_idx + len(FIXED_COLS) - 1, "Company Overview", HEADER_FILL, WHITE_FONT)
    col_idx += len(FIXED_COLS)

    for grp_label in ["Revenue", "EBITDA", "EBIT", "Net Income", "FCF"]:
        span_merge(ws, super_r, col_idx, col_idx + n_fin_cols - 1, grp_label, HEADER_FILL, WHITE_FONT)
        col_idx += n_fin_cols

    if period_mode == "fy":
        n_rev_growth = 2   # '23-'24 and '24-'25
        n_margins    = 4   # EBITDA x2 + Profit x2
        span_merge(ws, super_r, col_idx, col_idx + n_rev_growth - 1,
                   "Revenue Growth", HEADER_FILL, WHITE_FONT)
        col_idx += n_rev_growth
        span_merge(ws, super_r, col_idx, col_idx + n_margins - 1,
                   "Margins", HEADER_FILL, WHITE_FONT)
        col_idx += n_margins
    else:
        span_merge(ws, super_r, col_idx, col_idx + n_growth - 1,
                   "Growth & Margins", HEADER_FILL, WHITE_FONT)
        col_idx += n_growth

    for mult in multiples:
        span_merge(ws, super_r, col_idx, col_idx + n_fin_cols - 1, mult, SUBHEADER_FILL, WHITE_FONT)
        col_idx += n_fin_cols

    r += 1
    ws.row_dimensions[r].height = 32

    # --- Sub-header row ---
    # Build super-header width map: col_index -> max char width of super-header label
    super_hdr_widths = {}
    col_idx = 1
    def _measure(text):
        # Each \n in the super-header means it spans a group; use longest line
        return max((len(line) for line in text.split("\n")), default=0)

    super_groups = (
        [("Company Overview", len(FIXED_COLS))]
        + [(grp, n_fin_cols) for grp in ["Revenue", "EBITDA", "EBIT", "Net Income", "FCF"]]
    )
    if period_mode == "fy":
        super_groups += [("Revenue Growth", 2), ("Margins", 4)]
    else:
        super_groups += [("Growth & Margins", n_growth)]
    super_groups += [(m, n_fin_cols) for m in multiples]

    _ci = 1
    for grp_text, span in super_groups:
        per_col_w = (_measure(grp_text) / span) * 1.1 + 1
        for _ in range(span):
            super_hdr_widths[_ci] = per_col_w
            _ci += 1

    for ci, (hdr, key, width, fmt) in enumerate(ALL_COLS, start=1):
        cell = write(ws, r, ci, hdr, WHITE_FONT, SUBHEADER_FILL, CENTER)
        cell.border = Border(bottom=Side(style="medium", color="FFFFFFFF"))
        # Width = max of: hardcoded minimum, sub-header text, pro-rated super-header text
        sub_w = max(len(line) for line in hdr.split("\n")) * 1.05 + 1
        sup_w = super_hdr_widths.get(ci, 0)
        ws.column_dimensions[get_column_letter(ci)].width = max(width, sub_w, sup_w)

    r += 1

    # --- Data rows ---
    def write_data_row(ws, row_num, row_data, fill):
        for ci, (hdr, key, width, fmt) in enumerate(ALL_COLS, start=1):
            val = row_data.get(key, np.nan)
            if isinstance(val, float) and np.isnan(val):
                val = None
            if ci == 1:
                write(ws, row_num, ci, val, Font(name="Arial", bold=True, size=9), fill, LEFT)
            elif ci == 2:
                write(ws, row_num, ci, val, DARK_FONT, fill, LEFT)
            else:
                write(ws, row_num, ci, val, DARK_FONT, fill, RIGHT, fmt)
        ws.row_dimensions[row_num].height = 15

    first_data_row = r
    for i, (_, row_data) in enumerate(company_rows.iterrows()):
        fill = WHITE_FILL if i % 2 == 0 else TICKER_FILL
        write_data_row(ws, r, row_data.to_dict(), fill)
        r += 1

    last_data_row = r - 1

    for _, row_data in summary_rows.iterrows():
        write_data_row(ws, r, row_data.to_dict(), MEAN_MED_FILL)
        # Bold ticker label
        ws.cell(row=r, column=1).font = BOLD_DARK
        r += 1

    # --- Conditional formatting on multiples columns ---
    mult_data_cols = []
    growth_data_cols = []
    for ci, (hdr, key, width, fmt) in enumerate(ALL_COLS, start=1):
        if any(key == f"{m} {lbl(p)}" for m in multiples for p in periods):
            mult_data_cols.append(ci)
        growth_keys = (
            ["Rev Growth '23-'24", "Rev Growth '24-'25",
             "EBITDA Margin '24", "EBITDA Margin '25",
             "Profit Margin '24", "Profit Margin '25"]
            if period_mode == "fy"
            else ["EBITDA Margin TTM", "Profit Margin TTM"]
        )
        if key in growth_keys:
            growth_data_cols.append(ci)

    # Green-yellow-red scale for multiples (low multiple = good/green)
    for abs_col in mult_data_cols:
        col_letter = get_column_letter(abs_col)
        rng = f"{col_letter}{first_data_row}:{col_letter}{last_data_row}"
        ws.conditional_formatting.add(rng, ColorScaleRule(
            start_type="min",      start_color="FF63BE7B",
            mid_type="percentile", mid_value=50, mid_color="FFFFEB84",
            end_type="max",        end_color="FFF8696B",
        ))

    # Green-yellow-red scale for Growth & Margins (high growth/margin = good/green)
    for abs_col in growth_data_cols:
        col_letter = get_column_letter(abs_col)
        rng = f"{col_letter}{first_data_row}:{col_letter}{last_data_row}"
        ws.conditional_formatting.add(rng, ColorScaleRule(
            start_type="min",      start_color="FFF8696B",   # red = low
            mid_type="percentile", mid_value=50, mid_color="FFFFEB84",
            end_type="max",        end_color="FF63BE7B",     # green = high
        ))

    r += 2  # spacing after table

    # ═══════════════════════════════════════════
    #  SECTION 3 – IMPLIED SHARE PRICE MATRIX
    # ═══════════════════════════════════════════
    # Section title
    impl_title_cols = 20
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=impl_title_cols)
    cell = ws.cell(row=r, column=1, value="Implied Share Price Analysis")
    cell.fill = HEADER_FILL
    cell.font = Font(name="Arial", bold=True, size=11, color="FFFFFFFF")
    cell.alignment = LEFT
    ws.row_dimensions[r].height = 20
    r += 2  # title + one blank

    for impl in implied_list:
        tk   = impl["ticker"]
        name = impl["name"]
        period_lbl = impl["period_lbl"]

        impl_headers = [
            ("", 15), ("Scenario", 12),
            ("EV/Rev\nMultiple", 14), ("Revenue\n($mm)", 16), ("Impl. EV\nRev ($mm)", 16),
            ("EV/EBITDA\nMultiple", 16), ("EBITDA\n($mm)", 14), ("Impl. EV\nEBITDA ($mm)", 18),
            ("P/E\nMultiple", 12), ("Net Income\n($mm)", 16),
            ("Cash\n($mm)", 12), ("Debt\n($mm)", 12), ("Shares\n(mm)", 12),
            ("Impl. Equity\nRev ($mm)", 16), ("Impl. Equity\nEBITDA ($mm)", 18), ("Impl. Equity\nP/E ($mm)", 16),
            ("Impl. Price\nRev", 13), ("Impl. Price\nEBITDA", 14), ("Impl. Price\nP/E", 13),
            ("Current\nPrice", 12),
        ]
        n_impl_cols = len(impl_headers)

        ws.row_dimensions[r].height = 18
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=n_impl_cols)
        cell = ws.cell(row=r, column=1,
                       value=f"Implied Share Price – {tk} ({name})  [{period_lbl}]")
        cell.fill  = IMPLIED_HDR_FILL
        cell.font  = Font(name="Arial", bold=True, size=10, color="FFFFFFFF")
        cell.alignment = LEFT
        r += 1

        ws.row_dimensions[r].height = 30
        for ci, (h, w) in enumerate(impl_headers, start=1):
            cell = ws.cell(row=r, column=ci, value=h)
            cell.fill  = IMPLIED_SUB_FILL
            cell.font  = Font(name="Arial", bold=True, size=8, color="FFFFFFFF")
            cell.alignment = CENTER
        r += 1

        rev    = impl["metrics"]["Revenue"]
        ebitda = impl["metrics"]["EBITDA"]
        ni     = impl["metrics"]["Net Income"]
        cash   = impl["cash"]
        debt   = impl["debt"]
        shares = impl["shares"]
        cur_px = impl["current_price"]

        rev_m_scen = impl["multiples"].get("EV/Revenue", {}).get("multiple_scenarios", {})
        ebd_m_scen = impl["multiples"].get("EV/EBITDA", {}).get("multiple_scenarios", {})
        pe_m_scen  = impl["multiples"].get("P/E", {}).get("multiple_scenarios", {})

        for scen in ["Minimum", "Mean", "Median", "Maximum"]:
            ws.row_dimensions[r].height = 14
            rev_m = rev_m_scen.get(scen, np.nan)
            ebd_m = ebd_m_scen.get(scen, np.nan)
            pe_m  = pe_m_scen.get(scen,  np.nan)

            def _safe(val):
                return None if (isinstance(val, float) and np.isnan(val)) else val

            ie_rev  = (rev_m  * rev    - debt + cash) if not pd.isna(rev_m)  and not pd.isna(rev)    else None
            ie_ebd  = (ebd_m  * ebitda - debt + cash) if not pd.isna(ebd_m)  and not pd.isna(ebitda) else None
            ie_pe   = (pe_m   * ni)                    if not pd.isna(pe_m)   and not pd.isna(ni) and ni > 0 else None
            # ie_* in $mm; shares in mm → $mm / mm = $/share
            ip_rev  = (ie_rev  / shares) if ie_rev  is not None and shares else None
            ip_ebd  = (ie_ebd  / shares) if ie_ebd  is not None and shares else None
            ip_pe   = (ie_pe   / shares) if ie_pe   is not None and shares else None

            row_vals = [
                "", scen,
                _safe(rev_m), rev, rev_m * rev if not pd.isna(rev_m) and not pd.isna(rev) else None,
                _safe(ebd_m), ebitda, ebd_m * ebitda if not pd.isna(ebd_m) and not pd.isna(ebitda) else None,
                _safe(pe_m),  ni,
                cash, debt, shares,
                ie_rev, ie_ebd, ie_pe,
                ip_rev, ip_ebd, ip_pe,
                cur_px,
            ]
            fmts = [
                "@", "@",
                "0.0x", '#,##0', '#,##0',
                "0.0x", '#,##0', '#,##0',
                "0.0x", '#,##0',
                '#,##0', '#,##0', '#,##0.0',
                '#,##0', '#,##0', '#,##0',
                '$#,##0.00', '$#,##0.00', '$#,##0.00',
                '$#,##0.00',
            ]
            for ci, (val, fmt) in enumerate(zip(row_vals, fmts), start=1):
                cell = ws.cell(row=r, column=ci, value=val)
                cell.fill   = IMPLIED_ROW_FILL
                cell.font   = DARK_FONT
                cell.alignment = RIGHT if ci > 2 else LEFT
                cell.number_format = fmt
            ws.cell(row=r, column=2).font = BOLD_DARK
            r += 1

        r += 1

    # ═══════════════════════════════════════════
    #  SECTION 4 – RAW FINANCIAL DATABASE
    # ═══════════════════════════════════════════
    r += 2  # spacing before section

    # Build headers first so we know the total column count for the merge
    raw_headers = [
        "Ticker", "Company Name", "Price ($)",
        "Shares (mm)", "Mkt Cap ($mm)", "EV ($mm)",
        "Cash ($mm)", "Debt ($mm)", "52-Wk High %",
    ]
    db_periods = ["TTM"] + FISCAL_YEARS
    db_labels  = {**{"TTM": "TTM"}, **YR}
    for p in db_periods:
        s = db_labels[p]
        raw_headers += [
            f"Revenue {s} ($mm)", f"EBITDA {s} ($mm)", f"EBIT {s} ($mm)",
            f"NI {s} ($mm)", f"FCF {s} ($mm)", f"EPS {s}",
        ]
    n_raw_cols = len(raw_headers)

    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=n_raw_cols)
    cell = ws.cell(row=r, column=1, value="Raw Financial Database")
    cell.fill = HEADER_FILL
    cell.font = Font(name="Arial", bold=True, size=11, color="FFFFFFFF")
    cell.alignment = LEFT
    ws.row_dimensions[r].height = 20
    r += 1

    ws.row_dimensions[r].height = 28
    for ci, h in enumerate(raw_headers, start=1):
        cell = ws.cell(row=r, column=ci, value=h)
        cell.fill = SUBHEADER_FILL
        cell.font = WHITE_FONT
        cell.alignment = CENTER
        ws.column_dimensions[get_column_letter(ci)].width = max(
            ws.column_dimensions[get_column_letter(ci)].width, len(h) * 0.9 + 2)
    r += 1

    raw_fmts = [
        "@", "@", "$#,##0.00",
        "#,##0.0", "#,##0", "#,##0",
        "#,##0", "#,##0", "0.0%",
    ]
    for _ in db_periods:
        raw_fmts += ["#,##0", "#,##0", "#,##0", "#,##0", "#,##0", "0.00"]

    for i, d in enumerate(raw_list):
        fill = WHITE_FILL if i % 2 == 0 else TICKER_FILL
        ws.row_dimensions[r].height = 14
        vals = [
            d["ticker"], d["name"], d["current_price"],
            d["shares_mm"],
            d["market_cap"]    / 1e6 if not pd.isna(d["market_cap"])    else None,
            d["enterprise_value"] / 1e6 if not pd.isna(d["enterprise_value"]) else None,
            d["cash"]          / 1e6 if not pd.isna(d["cash"])          else None,
            d["total_debt"]    / 1e6 if not pd.isna(d["total_debt"])    else None,
            d["week52_pct"],
        ]
        for p in db_periods:
            fy = d["years"][p]
            vals += [
                fmt_millions(fy["Revenue"]),
                fmt_millions(fy["EBITDA"]),
                fmt_millions(fy["EBIT"]),
                fmt_millions(fy["Net Income"]),
                fmt_millions(fy["FCF"]),
                fy["EPS"],
            ]
        for ci, (val, fmt) in enumerate(zip(vals, raw_fmts), start=1):
            if isinstance(val, float) and np.isnan(val):
                val = None
            cell = ws.cell(row=r, column=ci, value=val)
            cell.fill = fill
            cell.font = DARK_FONT
            cell.alignment = RIGHT if ci > 2 else LEFT
            cell.number_format = fmt
        r += 1

    ws.freeze_panes = "C8"  # freeze columns A-B and rows 1-7
    wb.save(output_path)
    print(f"\n✅  Excel file saved: {output_path}")


# ─────────────────────────────────────────────
#  CSV EXPORT
# ─────────────────────────────────────────────

def export_csv(comps_df: pd.DataFrame, implied_list: List[dict], raw_list: List[dict],
               multiples: List[str], output_path: str, period_mode: str = "fy"):
    """Export flat CSV without styling."""
    import csv

    rows_out = []
    rows_out.append(["=== TRADING MULTIPLES TABLE ==="])
    rows_out.append(list(comps_df.columns))
    for _, row in comps_df.iterrows():
        rows_out.append([row[c] if not (isinstance(row[c], float) and np.isnan(row[c])) else ""
                         for c in comps_df.columns])
    rows_out.append([])

    rows_out.append(["=== IMPLIED SHARE PRICE MATRIX ==="])
    impl_header = ["Ticker", "Scenario",
                   "EV/Rev Multiple", "Revenue ($mm)", "Impl EV Rev ($mm)",
                   "EV/EBITDA Multiple", "EBITDA ($mm)", "Impl EV EBITDA ($mm)",
                   "P/E Multiple", "Net Income ($mm)",
                   "Cash ($mm)", "Debt ($mm)", "Shares (mm)",
                   "Impl Equity Rev ($mm)", "Impl Equity EBITDA ($mm)", "Impl Equity PE ($mm)",
                   "Impl Price Rev ($)", "Impl Price EBITDA ($)", "Impl Price PE ($)", "Current Price ($)"]
    rows_out.append(impl_header)

    for impl in implied_list:
        tk     = impl["ticker"]
        rev    = impl["metrics"]["Revenue"]
        ebitda = impl["metrics"]["EBITDA"]
        ni     = impl["metrics"]["Net Income"]
        cash   = impl["cash"]
        debt   = impl["debt"]
        shares = impl["shares"]
        cur_px = impl["current_price"]

        rev_m_scen = impl["multiples"].get("EV/Revenue", {}).get("multiple_scenarios", {})
        ebd_m_scen = impl["multiples"].get("EV/EBITDA", {}).get("multiple_scenarios", {})
        pe_m_scen  = impl["multiples"].get("P/E", {}).get("multiple_scenarios", {})

        for scen in ["Minimum", "Mean", "Median", "Maximum"]:
            rev_m = rev_m_scen.get(scen, "")
            ebd_m = ebd_m_scen.get(scen, "")
            pe_m  = pe_m_scen.get(scen, "")

            try:
                ie_rev = rev_m * rev - debt + cash
                ip_rev = ie_rev / shares
            except Exception:
                ie_rev = ip_rev = ""

            try:
                ie_ebd = ebd_m * ebitda - debt + cash
                ip_ebd = ie_ebd / shares
            except Exception:
                ie_ebd = ip_ebd = ""

            try:
                ie_pe = pe_m * ni if ni > 0 else ""
                ip_pe = ie_pe / shares if ie_pe != "" else ""
            except Exception:
                ie_pe = ip_pe = ""

            rows_out.append([
                tk, scen,
                rev_m, rev, rev_m * rev if rev_m != "" and rev else "",
                ebd_m, ebitda, ebd_m * ebitda if ebd_m != "" and ebitda else "",
                pe_m, ni, cash, debt, shares,
                ie_rev, ie_ebd, ie_pe,
                ip_rev, ip_ebd, ip_pe,
                cur_px,
            ])
    rows_out.append([])

    rows_out.append(["=== RAW FINANCIAL DATABASE ==="])
    raw_hdr = ["Ticker", "Company", "Price", "Shares(mm)", "Mkt Cap($mm)", "EV($mm)",
               "Cash($mm)", "Debt($mm)", "52Wk%"]
    all_periods = (["TTM"] + FISCAL_YEARS) if period_mode == "ttm" else FISCAL_YEARS
    period_labels_map = {"TTM": "TTM"}
    period_labels_map.update(YR)
    for p in all_periods:
        s = period_labels_map[p]
        raw_hdr += [f"Rev{s}($mm)", f"EBITDA{s}($mm)", f"EBIT{s}($mm)",
                    f"NI{s}($mm)", f"FCF{s}($mm)", f"EPS{s}"]
    rows_out.append(raw_hdr)

    for d in raw_list:
        row = [d["ticker"], d["name"], d["current_price"], d["shares_mm"],
               d["market_cap"] / 1e6 if not pd.isna(d["market_cap"]) else "",
               d["enterprise_value"] / 1e6 if not pd.isna(d["enterprise_value"]) else "",
               d["cash"] / 1e6 if not pd.isna(d["cash"]) else "",
               d["total_debt"] / 1e6 if not pd.isna(d["total_debt"]) else "",
               d["week52_pct"]]
        for p in all_periods:
            fy = d["years"][p]
            row += [fmt_millions(fy["Revenue"]), fmt_millions(fy["EBITDA"]),
                    fmt_millions(fy["EBIT"]), fmt_millions(fy["Net Income"]),
                    fmt_millions(fy["FCF"]), fy["EPS"]]
        rows_out.append(row)

    with open(output_path, "w", newline="") as f:
        csv.writer(f).writerows(rows_out)

    print(f"\n✅  CSV file saved: {output_path}")


# ─────────────────────────────────────────────
#  SAVE DIALOG
# ─────────────────────────────────────────────

def get_save_path(default_name: str, output_fmt: str) -> Optional[str]:
    """
    Prompt the user to enter a custom save path via the terminal.
    Returns the entered path, or default_name if the user presses Enter.
    """
    ext = ".csv" if output_fmt == "csv" else ".xlsx"
    print(f"\n  Enter full save path (or press Enter to save as '{default_name}' in current directory):")
    entered = input("  Path: ").strip()

    if not entered:
        return default_name

    # Ensure the correct extension is present
    if not entered.lower().endswith(ext):
        entered += ext

    return entered


# ─────────────────────────────────────────────
#  MAIN
# ─────────────────────────────────────────────

def main():
    print("=" * 60)
    print("  Trading Comps Generator")
    print("=" * 60)

    # 1. Ticker input
    ticker_input = input("\nEnter ticker symbols (comma-separated): ").strip()
    tickers = [t.strip().upper() for t in ticker_input.split(",") if t.strip()]
    if not tickers:
        print("No tickers entered. Exiting.")
        sys.exit(1)

    # 2. Additional multiples
    mult_input = input("Enter additional trading multiples (e.g. EV/EBIT, P/FCF): ").strip()
    user_multiples = []
    if mult_input:
        for raw in mult_input.split(","):
            raw = raw.strip()
            resolved = resolve_multiple(raw)
            if resolved:
                user_multiples.append(resolved)
            else:
                print(f"  ⚠ Could not parse multiple '{raw}' – skipping.")

    # 3. Period mode
    period_input = input("Select period mode (fy = 3 fiscal years | ttm = trailing twelve months) [Default: fy]: ").strip().lower()
    period_mode = "ttm" if period_input == "ttm" else "fy"

    # 4. Output format
    fmt_input = input("Select output format (xlsx or csv) [Default: xlsx]: ").strip().lower()
    output_fmt = "csv" if fmt_input == "csv" else "xlsx"

    # 5. Custom save path (opt-in, default = No)
    save_dialog_input = input("Choose a custom save location? (y/N) [Default: No]: ").strip().lower()
    use_save_dialog = save_dialog_input in ("y", "yes")

    # 6. Build full multiples list (user + required, deduplicated, required appended)
    all_multiples = list(dict.fromkeys(user_multiples + REQUIRED_MULTIPLES))

    print(f"\nTickers:   {', '.join(tickers)}")
    print(f"Multiples: {', '.join(all_multiples)}")
    print(f"Period:    {period_mode.upper()}")
    print(f"Format:    {output_fmt.upper()}")

    # 7. Pull & build
    comps_df, raw_list = build_comps_table(tickers, all_multiples, period_mode)

    # 8. Implied share price
    implied_list = build_implied_price_matrix(raw_list, comps_df, period_mode)

    # 9. Resolve output path
    default_name = f"Trading_Comps_{'_'.join(tickers)}_{period_mode.upper()}.{output_fmt}"

    if use_save_dialog:
        print("\nOpening save dialog…")
        output_path = get_save_path(default_name, output_fmt)
        if output_path is None:
            print("  ⚠  Save cancelled by user. No file written.")
            sys.exit(0)
    else:
        output_path = default_name   # saves to current working directory

    # 10. Export
    if output_fmt == "xlsx":
        export_xlsx(comps_df, implied_list, raw_list, all_multiples, output_path, period_mode)
    else:
        export_csv(comps_df, implied_list, raw_list, all_multiples, output_path, period_mode)

    print(f"\nDone! Output saved as: {output_path}")


if __name__ == "__main__":
    main()
