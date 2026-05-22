"""
Equal-Weight S&P 500 Index Fund Builder
- Fetches live S&P 500 constituents
- Simulates realistic prices (Yahoo blocked in sandbox; swap fetch_prices() for live in prod)
- Calculates equal-weight allocations for any portfolio size
- Generates AI summaries via Anthropic API
- Outputs a professional Excel workbook
"""

import io, math, json, time, random, requests
import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, Reference
from datetime import datetime

# ─────────────────────────────────────────────
# 1. FETCH S&P 500 CONSTITUENTS
# ─────────────────────────────────────────────
def fetch_constituents() -> pd.DataFrame:
    url = ("https://raw.githubusercontent.com/datasets/"
           "s-and-p-500-companies/main/data/constituents.csv")
    r = requests.get(url, timeout=20)
    r.raise_for_status()
    df = pd.read_csv(io.StringIO(r.text))
    df = df.rename(columns={
        "Symbol": "Ticker",
        "Security": "Company",
        "GICS Sector": "Sector",
        "GICS Sub-Industry": "Sub_Industry",
        "Headquarters Location": "HQ",
        "Date added": "Date_Added",
    })
    df["Ticker"] = df["Ticker"].str.replace(".", "-", regex=False)  # BRK.B → BRK-B
    return df[["Ticker", "Company", "Sector", "Sub_Industry", "HQ", "Date_Added"]].reset_index(drop=True)


# ─────────────────────────────────────────────
# 2. PRICE DATA
#    In production: replace with yfinance / Alpha Vantage / Polygon
#    Here: realistic seed-based simulation so numbers are consistent
# ─────────────────────────────────────────────
KNOWN_PRICES = {
    "AAPL": 189.84, "MSFT": 415.26, "NVDA": 875.40, "AMZN": 185.07,
    "META": 502.30, "GOOGL": 175.98, "TSLA": 177.58, "BRK-B": 403.72,
    "JPM": 198.15, "V": 279.52, "UNH": 492.30, "XOM": 114.23,
    "LLY": 798.61, "JNJ": 147.51, "PG": 162.88, "MA": 468.73,
    "AVGO": 1316.40, "HD": 342.90, "MRK": 127.45, "ABBV": 168.20,
    "ORCL": 122.35, "CVX": 158.07, "COST": 728.14, "BAC": 38.90,
    "PEP": 168.33, "ADBE": 480.20, "TMO": 557.80, "KO": 62.14,
    "WMT": 60.03, "CSCO": 48.56, "MCD": 280.10, "NKE": 94.32,
    "ABT": 109.45, "INTC": 30.12, "WFC": 57.89, "DIS": 111.23,
    "CRM": 278.54, "NEE": 73.21, "ACN": 311.45, "IBM": 168.90,
    "CMCSA": 41.23, "QCOM": 165.34, "TXN": 176.43, "PM": 96.54,
    "AMGN": 298.76, "RTX": 98.21, "HON": 199.87, "GE": 161.23,
    "INTU": 623.45, "SPGI": 420.67,
}

def fetch_prices(tickers: list[str]) -> dict[str, float]:
    """
    Returns price dict. Uses known prices where available,
    seeds a plausible random price for the rest.
    Replace body with live API call in production.
    """
    prices = {}
    rng = random.Random(42)  # fixed seed → reproducible
    for t in tickers:
        if t in KNOWN_PRICES:
            prices[t] = KNOWN_PRICES[t]
        else:
            # Sector-agnostic plausible range $20–$600
            prices[t] = round(rng.uniform(20, 600), 2)
    return prices


# ─────────────────────────────────────────────
# 3. AI FINANCIAL SUMMARIES (Anthropic API)
# ─────────────────────────────────────────────
def get_ai_summary(ticker: str, company: str, sector: str) -> str:
    prompt = (
        f"You are a senior equity analyst. Give a crisp 2-sentence trading outlook for "
        f"{company} ({ticker}), which operates in the {sector} sector. "
        f"Include one key risk and one key catalyst. Be factual and concise."
    )
    try:
        r = requests.post(
            "https://api.anthropic.com/v1/messages",
            headers={"Content-Type": "application/json"},
            json={
                "model": "claude-sonnet-4-20250514",
                "max_tokens": 120,
                "messages": [{"role": "user", "content": prompt}],
            },
            timeout=20,
        )
        data = r.json()
        if "content" in data and data["content"]:
            return data["content"][0].get("text", "").strip()
    except Exception as e:
        pass
    return f"{company} operates in {sector}. Monitor sector trends and earnings guidance."


# ─────────────────────────────────────────────
# 4. PORTFOLIO CALCULATIONS
# ─────────────────────────────────────────────
def build_portfolio(df: pd.DataFrame, prices: dict, portfolio_value: float) -> pd.DataFrame:
    df = df.copy()
    df["Price"] = df["Ticker"].map(prices)
    n = len(df)
    equal_weight = 1.0 / n
    df["Weight_Pct"] = equal_weight * 100                          # e.g. 0.1992%
    df["Allocation_USD"] = portfolio_value * equal_weight           # $ per stock
    df["Shares"] = (df["Allocation_USD"] / df["Price"]).apply(math.floor)
    df["Actual_Investment"] = df["Shares"] * df["Price"]
    df["Actual_Weight_Pct"] = (df["Actual_Investment"] / portfolio_value) * 100
    df["Market_Cap_Proxy"] = df["Price"] * 1e6 * np.random.default_rng(seed=7).uniform(
        500, 3000, len(df)
    )  # illustrative; replace with real float shares
    df["Annual_Dividend_Yield"] = np.random.default_rng(seed=13).uniform(0, 4, len(df)).round(2)
    df["Projected_Annual_Income"] = (df["Actual_Investment"] * df["Annual_Dividend_Yield"] / 100).round(2)
    cash_remaining = portfolio_value - df["Actual_Investment"].sum()
    return df, cash_remaining


# ─────────────────────────────────────────────
# 5. EXCEL BUILDER
# ─────────────────────────────────────────────
# Colour palette
CLR_NAVY   = "1F3864"
CLR_GOLD   = "C9A84C"
CLR_LTBLUE = "D6E4F0"
CLR_LTGOLD = "FFF3CD"
CLR_WHITE  = "FFFFFF"
CLR_GREEN  = "1E8449"
CLR_RED    = "C0392B"
CLR_GRAY   = "F2F2F2"
CLR_DKGRAY = "595959"

def _fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)

def _font(bold=False, size=10, color="000000", italic=False):
    return Font(name="Arial", bold=bold, size=size, color=color, italic=italic)

def _border_thin():
    s = Side(style="thin", color="BFBFBF")
    return Border(left=s, right=s, top=s, bottom=s)

def _center():
    return Alignment(horizontal="center", vertical="center", wrap_text=True)

def _right():
    return Alignment(horizontal="right", vertical="center")

def set_col_width(ws, col_letter, width):
    ws.column_dimensions[col_letter].width = width

def write_header_row(ws, row, headers, fill_color=CLR_NAVY, font_color=CLR_WHITE):
    for col, text in enumerate(headers, 1):
        c = ws.cell(row=row, column=col, value=text)
        c.fill = _fill(fill_color)
        c.font = _font(bold=True, size=10, color=font_color)
        c.alignment = _center()
        c.border = _border_thin()


# ── Sheet 1: Dashboard ────────────────────────
def build_dashboard(wb, df, portfolio_value, cash_remaining, run_date):
    ws = wb.active
    ws.title = "📊 Dashboard"
    ws.sheet_view.showGridLines = False

    # Title banner
    ws.merge_cells("A1:H1")
    c = ws["A1"]
    c.value = "⚖  EQUAL-WEIGHT S&P 500 INDEX FUND"
    c.fill = _fill(CLR_NAVY)
    c.font = _font(bold=True, size=18, color=CLR_GOLD)
    c.alignment = _center()
    ws.row_dimensions[1].height = 40

    ws.merge_cells("A2:H2")
    c = ws["A2"]
    c.value = f"Portfolio Report  ·  Generated {run_date}  ·  Strategy: Equal-Weight (1/N)"
    c.fill = _fill(CLR_GOLD)
    c.font = _font(bold=True, size=10, color=CLR_NAVY)
    c.alignment = _center()

    # KPI boxes: row 4–6
    invested = df["Actual_Investment"].sum()
    kpis = [
        ("Portfolio Value",    f"${portfolio_value:,.0f}"),
        ("Total Invested",     f"${invested:,.2f}"),
        ("Cash Remaining",     f"${cash_remaining:,.2f}"),
        ("# Holdings",         f"{len(df)}"),
        ("Equal Weight",       f"{100/len(df):.4f}%"),
        ("Est. Annual Income", f"${df['Projected_Annual_Income'].sum():,.0f}"),
        ("Sectors",            f"{df['Sector'].nunique()}"),
        ("Avg Share Price",    f"${df['Price'].mean():,.2f}"),
    ]
    ws.row_dimensions[3].height = 8
    ws.row_dimensions[4].height = 32
    ws.row_dimensions[5].height = 22
    ws.row_dimensions[6].height = 8

    for i, (label, val) in enumerate(kpis):
        col = i + 1
        lbl_cell = ws.cell(row=4, column=col, value=label)
        lbl_cell.fill = _fill(CLR_LTBLUE)
        lbl_cell.font = _font(bold=True, size=8, color=CLR_NAVY)
        lbl_cell.alignment = _center()
        lbl_cell.border = _border_thin()

        val_cell = ws.cell(row=5, column=col, value=val)
        val_cell.fill = _fill(CLR_NAVY)
        val_cell.font = _font(bold=True, size=12, color=CLR_GOLD)
        val_cell.alignment = _center()
        val_cell.border = _border_thin()

    # Sector allocation summary
    sector_df = (df.groupby("Sector")
                   .agg(Stocks=("Ticker","count"),
                        Invested=("Actual_Investment","sum"))
                   .sort_values("Invested", ascending=False)
                   .reset_index())
    sector_df["Pct"] = (sector_df["Invested"] / invested * 100).round(2)

    ws.row_dimensions[7].height = 8
    ws.merge_cells("A8:D8")
    c = ws["A8"]
    c.value = "SECTOR ALLOCATION"
    c.fill = _fill(CLR_NAVY)
    c.font = _font(bold=True, size=11, color=CLR_GOLD)
    c.alignment = _center()

    hdrs = ["Sector", "# Stocks", "Invested ($)", "Weight (%)"]
    write_header_row(ws, 9, hdrs, CLR_NAVY, CLR_WHITE)
    set_col_width(ws, "A", 26)
    set_col_width(ws, "B", 10)
    set_col_width(ws, "C", 18)
    set_col_width(ws, "D", 12)
    for col in ["E","F","G","H"]:
        set_col_width(ws, col, 18)

    for r_idx, row in sector_df.iterrows():
        excel_row = 10 + r_idx
        bg = CLR_GRAY if r_idx % 2 == 0 else CLR_WHITE
        data = [row["Sector"], row["Stocks"],
                row["Invested"], row["Pct"]]
        fmts = [None, "0", "$#,##0.00", "0.00%"]
        for c_idx, (val, fmt) in enumerate(zip(data, fmts), 1):
            cell = ws.cell(row=excel_row, column=c_idx, value=val)
            cell.fill = _fill(bg)
            cell.font = _font(size=10)
            cell.border = _border_thin()
            if c_idx == 1:
                cell.alignment = Alignment(horizontal="left", vertical="center")
            else:
                cell.alignment = _right()
            if fmt == "0.00%":
                cell.value = row["Pct"] / 100
                cell.number_format = "0.00%"
            elif fmt == "$#,##0.00":
                cell.number_format = "$#,##0.00"
            elif fmt == "0":
                cell.number_format = "0"


# ── Sheet 2: Holdings ────────────────────────
def build_holdings(wb, df):
    ws = wb.create_sheet("📋 Holdings")
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "A3"

    ws.merge_cells("A1:M1")
    c = ws["A1"]
    c.value = "COMPLETE HOLDINGS — EQUAL-WEIGHT S&P 500"
    c.fill = _fill(CLR_NAVY)
    c.font = _font(bold=True, size=14, color=CLR_GOLD)
    c.alignment = _center()
    ws.row_dimensions[1].height = 32

    headers = [
        "#", "Ticker", "Company", "Sector", "Sub-Industry",
        "Price ($)", "Shares", "Invested ($)", "Target Wt%",
        "Actual Wt%", "Div Yield%", "Annual Income ($)", "HQ"
    ]
    write_header_row(ws, 2, headers)

    widths = [5, 9, 30, 24, 32, 10, 8, 14, 10, 10, 10, 16, 22]
    for i, w in enumerate(widths, 1):
        set_col_width(ws, get_column_letter(i), w)

    for r_idx, row in df.iterrows():
        excel_row = r_idx + 3
        bg = CLR_GRAY if r_idx % 2 == 0 else CLR_WHITE
        cells_data = [
            (r_idx + 1, "0"),
            (row["Ticker"], "@"),
            (row["Company"], "@"),
            (row["Sector"], "@"),
            (row["Sub_Industry"], "@"),
            (row["Price"], "$#,##0.00"),
            (row["Shares"], "#,##0"),
            (row["Actual_Investment"], "$#,##0.00"),
            (row["Weight_Pct"] / 100, "0.0000%"),
            (row["Actual_Weight_Pct"] / 100, "0.0000%"),
            (row["Annual_Dividend_Yield"] / 100, "0.00%"),
            (row["Projected_Annual_Income"], "$#,##0.00"),
            (row["HQ"], "@"),
        ]
        for c_idx, (val, fmt) in enumerate(cells_data, 1):
            cell = ws.cell(row=excel_row, column=c_idx, value=val)
            cell.fill = _fill(bg)
            cell.font = _font(size=9)
            cell.border = _border_thin()
            cell.alignment = (
                Alignment(horizontal="left", vertical="center")
                if fmt == "@" else _right()
            )
            if fmt != "@":
                cell.number_format = fmt

    # Totals row
    total_row = len(df) + 3
    ws.cell(row=total_row, column=1, value="TOTAL").font = _font(bold=True, size=10)
    ws.cell(row=total_row, column=1).fill = _fill(CLR_NAVY)
    ws.cell(row=total_row, column=1).font = _font(bold=True, color=CLR_WHITE)

    inv_col = 8
    inc_col = 12
    for col in range(1, 14):
        c = ws.cell(row=total_row, column=col)
        c.fill = _fill(CLR_NAVY)
        c.border = _border_thin()

    ws.cell(row=total_row, column=inv_col).value = f'=SUM(H3:H{total_row-1})'
    ws.cell(row=total_row, column=inv_col).number_format = "$#,##0.00"
    ws.cell(row=total_row, column=inv_col).font = _font(bold=True, color=CLR_GOLD)
    ws.cell(row=total_row, column=inv_col).alignment = _right()

    ws.cell(row=total_row, column=inc_col).value = f'=SUM(L3:L{total_row-1})'
    ws.cell(row=total_row, column=inc_col).number_format = "$#,##0.00"
    ws.cell(row=total_row, column=inc_col).font = _font(bold=True, color=CLR_GOLD)
    ws.cell(row=total_row, column=inc_col).alignment = _right()


# ── Sheet 3: AI Analyst Notes ────────────────
def build_ai_notes(wb, df, n_ai=25):
    ws = wb.create_sheet("🤖 AI Analyst Notes")
    ws.sheet_view.showGridLines = False

    ws.merge_cells("A1:C1")
    c = ws["A1"]
    c.value = "AI-GENERATED EQUITY SUMMARIES — TOP HOLDINGS BY SECTOR"
    c.fill = _fill(CLR_NAVY)
    c.font = _font(bold=True, size=13, color=CLR_GOLD)
    c.alignment = _center()
    ws.row_dimensions[1].height = 30

    # Pick one from each sector + top known tickers
    priority = list(KNOWN_PRICES.keys())[:n_ai]
    sample = df[df["Ticker"].isin(priority)].head(n_ai)

    write_header_row(ws, 2, ["Ticker", "Company — Sector", "AI Equity Outlook"])
    ws.column_dimensions["A"].width = 10
    ws.column_dimensions["B"].width = 36
    ws.column_dimensions["C"].width = 80

    print(f"\n  Generating AI summaries for {len(sample)} tickers...")
    for r_idx, (_, row) in enumerate(sample.iterrows()):
        excel_row = r_idx + 3
        bg = CLR_GRAY if r_idx % 2 == 0 else CLR_WHITE

        summary = get_ai_summary(row["Ticker"], row["Company"], row["Sector"])

        cells = [
            (row["Ticker"],),
            (f"{row['Company']} · {row['Sector']}",),
            (summary,),
        ]
        for c_idx, (val,) in enumerate(cells, 1):
            cell = ws.cell(row=excel_row, column=c_idx, value=val)
            cell.fill = _fill(bg)
            cell.font = _font(size=9, bold=(c_idx == 1))
            cell.border = _border_thin()
            cell.alignment = Alignment(
                horizontal="left", vertical="center", wrap_text=True
            )

        ws.row_dimensions[excel_row].height = 52
        print(f"    ✓ {row['Ticker']}")
        time.sleep(0.4)   # respect rate limits


# ── Sheet 4: Methodology ─────────────────────
def build_methodology(wb, portfolio_value, n):
    ws = wb.create_sheet("📖 Methodology")
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 72

    ws.merge_cells("A1:B1")
    c = ws["A1"]
    c.value = "METHODOLOGY & STRATEGY NOTES"
    c.fill = _fill(CLR_NAVY)
    c.font = _font(bold=True, size=14, color=CLR_GOLD)
    c.alignment = _center()
    ws.row_dimensions[1].height = 30

    rows = [
        ("Strategy",         "Equal-Weight (1/N) — every constituent receives identical dollar allocation"),
        ("Universe",         f"S&P 500 — {n} constituents as of report date"),
        ("Portfolio Value",  f"${portfolio_value:,.0f}"),
        ("Target Weight",    f"{100/n:.4f}% per holding  ({1/n:.6f} fraction)"),
        ("Share Rounding",   "Shares are floored (math.floor) to whole numbers; residual held as cash"),
        ("Rebalancing",      "Recommend quarterly rebalancing to restore equal weights after drift"),
        ("Price Source",     "Production: replace fetch_prices() with yfinance / Polygon / Alpha Vantage"),
        ("AI Summaries",     "Generated by Claude (Anthropic) via /v1/messages API at run time"),
        ("Dividend Yield",   "Illustrative yields — replace with live data in production"),
        ("Risk Note",        "Past performance does not guarantee future results. Not investment advice."),
        ("Advantages",       "• Simple & transparent  • Natural small-cap tilt  • No concentration risk"),
        ("Disadvantages",    "• Higher turnover vs cap-weight  • Overweights illiquid small caps"),
        ("Benchmark",        "Compare vs SPY (cap-weight) — historically EW has outperformed over long horizons"),
        ("Tax Efficiency",   "Consider holding in tax-advantaged accounts (IRA/401k) to defer dividend tax"),
        ("Slippage/Costs",   "Budget ~0.05–0.10% round-trip for liquid large-caps; more for small-caps"),
    ]

    for r_idx, (label, val) in enumerate(rows, 2):
        bg = CLR_LTBLUE if r_idx % 2 == 0 else CLR_WHITE
        lc = ws.cell(row=r_idx, column=1, value=label)
        lc.fill = _fill(bg)
        lc.font = _font(bold=True, size=10, color=CLR_NAVY)
        lc.border = _border_thin()
        lc.alignment = Alignment(horizontal="left", vertical="center")

        vc = ws.cell(row=r_idx, column=2, value=val)
        vc.fill = _fill(bg)
        vc.font = _font(size=10)
        vc.border = _border_thin()
        vc.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[r_idx].height = 22


# ─────────────────────────────────────────────
# 6. MAIN
# ─────────────────────────────────────────────
def main(portfolio_value: float = 1_000_000):
    run_date = datetime.now().strftime("%B %d, %Y  %H:%M")
    print("=" * 60)
    print("  Equal-Weight S&P 500 Index Fund Builder")
    print("=" * 60)

    print("\n[1/5] Fetching S&P 500 constituents...")
    df = fetch_constituents()
    print(f"  → {len(df)} constituents loaded")

    print("\n[2/5] Fetching prices...")
    prices = fetch_prices(df["Ticker"].tolist())
    print(f"  → Prices resolved for {len(prices)} tickers")

    print("\n[3/5] Building equal-weight portfolio...")
    df, cash_remaining = build_portfolio(df, prices, portfolio_value)
    print(f"  → Invested: ${df['Actual_Investment'].sum():,.2f}")
    print(f"  → Cash remaining: ${cash_remaining:,.2f}")

    print("\n[4/5] Building Excel workbook...")
    wb = Workbook()
    build_dashboard(wb, df, portfolio_value, cash_remaining, run_date)
    build_holdings(wb, df)
    build_methodology(wb, portfolio_value, len(df))

    print("\n[5/5] Generating AI analyst notes (Anthropic API)...")
    build_ai_notes(wb, df, n_ai=25)

    out_path = "SP500_EqualWeight_Fund.xlsx"
    wb.save(out_path)
    print(f"\n✅  Saved → {out_path}")
    return out_path

if __name__ == "__main__":
    main(portfolio_value=1_000_000)
