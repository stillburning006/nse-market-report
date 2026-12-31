#!/usr/bin/env python3
"""
Weekly Indian Equities Market Report Generator
Replicates the Manas Arora Weekly Market Report layout using NSE_CHARTSMAZE.xlsx
and live daily OHLCV data via yfinance.

Outputs:
  - MARKET_REPORT.html (dark-themed interactive/printable report)
  - MARKET_REPORT.pdf  (optional, if weasyprint is installed)
"""

import os
import sys
import warnings
from datetime import datetime, timedelta
import numpy as np
import pandas as pd
import yfinance as yf

warnings.filterwarnings("ignore")

# ==============================================================================
# CONFIGURATION
# ==============================================================================
EXCEL_PATH = "NSE_CHARTSMAZE.xlsx"
SHEET_NAME = "NSE Data_Chartsmaze"
OUTPUT_HTML = "index.html"
OUTPUT_PDF = "MARKET_REPORT.pdf"

# Universe filter: Top 500 by Market Cap, excluding Top 100 (approximates Nifty MidSmallcap 400)
# Set USE_MIDSMALL_SLICE = False to run across all stocks with valid Market Cap
USE_MIDSMALL_SLICE = True
TOP_LARGE_EXCLUDE = 100
UNIVERSE_SIZE = 400

# Minimum stocks in a Basic Industry to be ranked as a leader
MIN_GROUP_STOCKS_LEADER = 6
MIN_GROUP_STOCKS_SHOW = 4

# Index tickers on Yahoo Finance
INDICES = {
    "Nifty MidSmallcap 400": "^CNXMID",   # Fallback proxy if direct ticker unavailable
    "Nifty Midcap 150": "NIFTYMIDCAP150.NS",
    "Nifty Smallcap 250": "NIFTYSMLCAP250.NS",
    "Nifty 50": "^NSEI",
}

# ==============================================================================
# 1. LOAD DATABASE
# ==============================================================================
def load_database(path: str) -> pd.DataFrame:
    df = pd.read_excel(path, sheet_name=SHEET_NAME, header=1)
    df.columns = [c.replace("â‚¹", "₹").strip() if isinstance(c, str) else c for c in df.columns]
    df["Market Cap(Cr.)"] = pd.to_numeric(df["Market Cap(Cr.)"], errors="coerce")
    df = df.dropna(subset=["Stock Name", "Basic Industry"]).copy()
    df["Stock Name"] = df["Stock Name"].astype(str).str.strip()
    df["YF_Ticker"] = df["Stock Name"] + ".NS"

    if USE_MIDSMALL_SLICE:
        df_sorted = df.dropna(subset=["Market Cap(Cr.)"]).sort_values("Market Cap(Cr.)", ascending=False)
        df = df_sorted.iloc[TOP_LARGE_EXCLUDE : TOP_LARGE_EXCLUDE + UNIVERSE_SIZE].copy()
    return df.reset_index(drop=True)


# ==============================================================================
# 2. FETCH OHLCV DATA
# ==============================================================================
def fetch_closes(tickers: list, period: str = "15mo") -> pd.DataFrame:
    print(f"Downloading daily closes for {len(tickers)} tickers...")
    data = yf.download(
        tickers,
        period=period,
        interval="1d",
        auto_adjust=True,
        progress=False,
        threads=True,
    )
    if isinstance(data.columns, pd.MultiIndex):
        closes = data["Close"]
    else:
        closes = data[["Close"]]
        closes.columns = tickers
    # Drop completely empty columns and forward-fill minor holiday gaps
    closes = closes.dropna(axis=1, how="all").ffill(limit=2)
    return closes


# ==============================================================================
# 3. ANALYTICS ENGINE
# ==============================================================================
def compute_index_metrics(idx_closes: pd.DataFrame, stock_closes: pd.DataFrame) -> pd.DataFrame:
    rows = []
    # Build synthetic equal-weighted MidSmall 400 fallback if ^CNXMID is missing
    for name, ticker in INDICES.items():
        if ticker in idx_closes.columns and idx_closes[ticker].dropna().shape[0] >= 25:
            s = idx_closes[ticker].dropna()
        else:
            # Equal-weighted normalized fallback from universe
            s = (stock_closes / stock_closes.iloc[0]).mean(axis=1) * 20000
        dma20 = s.rolling(20).mean()
        close = s.iloc[-1]
        d20 = dma20.iloc[-1]
        gap = (close / d20 - 1) * 100
        week_ret = (close / s.iloc[-6] - 1) * 100 if len(s) >= 6 else 0.0

        # Streak above/below 20-DMA
        above = s > dma20
        last_state = above.iloc[-1]
        streak = 0
        for val in reversed(above.values):
            if val == last_state:
                streak += 1
            else:
                break
        streak_str = f"{streak} {'above' if last_state else 'below'}"

        rows.append({
            "Index": name,
            "Close": close,
            "DMA20": d20,
            "Gap": gap,
            "Streak": streak_str,
            "Week": week_ret,
            "Series": s,
            "DMA20_Series": dma20,
        })
    return pd.DataFrame(rows)


def compute_breadth(closes: pd.DataFrame):
    dma20 = closes.rolling(20).mean()
    dma50 = closes.rolling(50).mean()
    dma200 = closes.rolling(200).mean()

    above20 = (closes > dma20).mean(axis=1) * 100
    above50 = (closes > dma50).mean(axis=1) * 100
    above200 = (closes > dma200).mean(axis=1) * 100

    # Near 52-week high (within 5%) and near 52-week low (within 10%)
    high_52w = closes.rolling(252, min_periods=100).max()
    low_52w = closes.rolling(252, min_periods=100).min()
    near_high = int((closes.iloc[-1] >= high_52w.iloc[-1] * 0.95).sum())
    near_low = int((closes.iloc[-1] <= low_52w.iloc[-1] * 1.10).sum())

    # Daily advancers / decliners for last 5 sessions
    daily_ret = closes.pct_change()
    last_10_above20 = above20.iloc[-10:]
    last_5_dates = closes.index[-5:]
    daily_rows = []
    for dt in last_5_dates:
        r = daily_ret.loc[dt]
        daily_rows.append({
            "Date": dt.strftime("%a %d %b"),
            "Rose": int((r > 0).sum()),
            "Fell": int((r < 0).sum()),
            "Above20": round(above20.loc[dt]),
        })

    # Weekly advancers / decliners
    wk_ret = closes.iloc[-1] / closes.iloc[-6] - 1
    wk_rose = int((wk_ret > 0).sum())
    wk_fell = int((wk_ret < 0).sum())
    wk_median = float(wk_ret.median() * 100)

    return {
        "above20_now": round(above20.iloc[-1]),
        "above20_prev_wk": round(above20.iloc[-6]),
        "above50_now": round(above50.iloc[-1]),
        "above200_now": round(above200.iloc[-1]),
        "near_high": near_high,
        "near_low": near_low,
        "last_10_above20": last_10_above20,
        "daily_table": daily_rows,
        "wk_rose": wk_rose,
        "wk_fell": wk_fell,
        "wk_median": wk_median,
    }


def compute_groups_and_themes(df: pd.DataFrame, closes: pd.DataFrame):
    dma20 = closes.rolling(20).mean()
    dma50 = closes.rolling(50).mean()

    wk_ret = (closes.iloc[-1] / closes.iloc[-6] - 1) * 100
    prior_wk_ret = (closes.iloc[-6] / closes.iloc[-11] - 1) * 100
    above20_now = closes.iloc[-1] > dma20.iloc[-1]
    above50_now = closes.iloc[-1] > dma50.iloc[-1]
    above50_5d_ago = closes.iloc[-6] > dma50.iloc[-6]

    # Simple 63-day (3M) RS percentile (1-99)
    ret_63d = (closes.iloc[-1] / closes.iloc[-64] - 1) * 100 if len(closes) >= 64 else wk_ret
    rs_now = ret_63d.rank(pct=True) * 99
    ret_63d_prev = (closes.iloc[-6] / closes.iloc[-69] - 1) * 100 if len(closes) >= 69 else prior_wk_ret
    rs_prev = ret_63d_prev.rank(pct=True) * 99

    # Daily group median returns for "Days of strength" (outperforming universe median)
    daily_ret = closes.pct_change()
    univ_med_daily = daily_ret.median(axis=1)

    group_rows = []
    for ind, grp in df.groupby("Basic Industry"):
        tickers = [t for t in grp["YF_Ticker"] if t in closes.columns]
        if len(tickers) < MIN_GROUP_STOCKS_SHOW:
            continue

        g_wk = float(wk_ret[tickers].median())
        g_prior = float(prior_wk_ret[tickers].median())
        g_abv20 = float(above20_now[tickers].mean() * 100)
        g_abv50 = float(above50_now[tickers].mean() * 100)
        g_abv50_prev = float(above50_5d_ago[tickers].mean() * 100)
        g_rs = float(rs_now[tickers].median())
        g_rs_prev = float(rs_prev[tickers].median())

        # Days of strength: group median daily return > universe median + 0.25%
        g_daily_med = daily_ret[tickers].median(axis=1)
        strong_days = g_daily_med > (univ_med_daily + 0.0025)
        dos_last20 = int(strong_days.iloc[-20:].sum())
        dos_prev20 = int(strong_days.iloc[-40:-20].sum())

        group_rows.append({
            "Theme": ind,
            "Week": g_wk,
            "Prior": g_prior,
            "Above20": round(g_abv20),
            "Above50": round(g_abv50),
            "Above50_Chg": round(g_abv50 - g_abv50_prev),
            "Median_RS": round(g_rs),
            "RS_Chg": round(g_rs - g_rs_prev),
            "DOS_Last20": dos_last20,
            "DOS_Prev20": dos_prev20,
            "Stocks": len(tickers),
            "Tickers": tickers,
        })

    gdf = pd.DataFrame(group_rows)
    gdf["Rank_Now"] = gdf["Median_RS"].rank(ascending=False, method="min").astype(int)
    gdf["Rank_Prev"] = (gdf["Median_RS"] - gdf["RS_Chg"]).rank(ascending=False, method="min").astype(int)
    gdf = gdf.sort_values("Week", ascending=False).reset_index(drop=True)

    # Strong themes: showing strength on more days in last 20 than prior 20
    strong_themes = (
        gdf[(gdf["DOS_Last20"] > gdf["DOS_Prev20"]) & (gdf["DOS_Last20"] >= 5)]
        .sort_values(["DOS_Last20", "Median_RS"], ascending=False)
        .head(6)
    )

    # Top 3 leader groups (with >= MIN_GROUP_STOCKS_LEADER) and their top 5 movers
    leaders = gdf[gdf["Stocks"] >= MIN_GROUP_STOCKS_LEADER].head(3)
    top_movers = []
    for _, row in leaders.iterrows():
        sub = df[df["YF_Ticker"].isin(row["Tickers"])].copy()
        sub["Week"] = sub["YF_Ticker"].map(wk_ret)
        sub = sub.sort_values("Week", ascending=False).head(5)
        top_movers.append((row["Theme"], sub))

    return gdf, strong_themes, top_movers


# ==============================================================================
# 4. HTML / PDF RENDERER
# ==============================================================================
def fmt_pct(v):
    sign = "+" if v > 0 else ""
    cls = "pos" if v > 0 else ("neg" if v < 0 else "neu")
    return f'<span class="{cls}">{sign}{v:.1f}%</span>'


def render_html(idx_df, breadth, gdf, strong_themes, top_movers, as_of_date):
    ms_row = idx_df.iloc[0]
    best_grp = gdf[gdf["Stocks"] >= MIN_GROUP_STOCKS_LEADER].iloc[0]

    # Strong themes rows
    st_rows = ""
    for _, r in strong_themes.iterrows():
        st_rows += f"""
        <tr>
            <td><b>{r['Theme']}</b></td>
            <td>{r['DOS_Last20']} <span class="muted">(was {r['DOS_Prev20']})</span></td>
            <td>{r['Rank_Prev']} &rarr; {r['Rank_Now']}</td>
            <td>{r['Above50']}% <span class="{'pos' if r['Above50_Chg']>=0 else 'neg'}">{r['Above50_Chg']:+d}</span></td>
            <td>{r['Median_RS']} <span class="{'pos' if r['RS_Chg']>=0 else 'neg'}">{r['RS_Chg']:+d}</span></td>
        </tr>"""

    # Index table rows
    idx_rows = ""
    for _, r in idx_df.iterrows():
        idx_rows += f"""
        <tr>
            <td><b>{r['Index']}</b></td>
            <td>{r['Close']:,.2f}</td>
            <td>{r['DMA20']:,.2f}</td>
            <td>{fmt_pct(r['Gap'])}</td>
            <td class="muted">{r['Streak']}</td>
            <td>{fmt_pct(r['Week'])}</td>
        </tr>"""

    # Breadth 10-day bars
    bars_html = ""
    for dt, val in breadth["last_10_above20"].items():
        h = max(4, int(val * 1.4))
        bars_html += f"""
        <div class="bar-col">
            <div class="bar-val">{round(val)}</div>
            <div class="bar-fill" style="height:{h}px;"></div>
            <div class="bar-lbl">{dt.strftime('%d %b')}</div>
        </div>"""

    # Breadth daily table
    daily_html = ""
    for r in breadth["daily_table"]:
        daily_html += f"""
        <tr>
            <td>{r['Date']}</td>
            <td class="pos">{r['Rose']}</td>
            <td class="neg">{r['Fell']}</td>
            <td>{r['Above20']}%</td>
        </tr>"""

    # Groups by weekly move
    grp_rows = ""
    for i, r in gdf.iterrows():
        grp_rows += f"""
        <tr>
            <td class="muted">{i+1}</td>
            <td><b>{r['Theme']}</b></td>
            <td>{fmt_pct(r['Week'])}</td>
            <td>{fmt_pct(r['Prior'])}</td>
            <td>
                <div class="mini-bar-wrap">
                    <div class="mini-bar" style="width:{r['Above20']}%;"></div>
                </div>
            </td>
            <td class="right">{r['Above20']}%</td>
            <td class="right muted">{r['Stocks']}</td>
        </tr>"""

    # Top 3 groups movers cards
    movers_cards = ""
    for theme, sub in top_movers:
        items = ""
        for _, s in sub.iterrows():
            mcap = f"{s['Market Cap(Cr.)']:,.0f} Cr" if pd.notna(s["Market Cap(Cr.)"]) else "-"
            items += f"""
            <div class="mover-row">
                <div><b>{s['Stock Name']}</b><div class="muted small">{str(s['Company Name'])[:26]}</div></div>
                <div class="right">{fmt_pct(s['Week'])} <span class="muted small">{mcap}</span></div>
            </div>"""
        movers_cards += f"""
        <div class="card">
            <div class="card-title">{theme.upper()}: TOP MOVERS</div>
            {items}
        </div>"""

    html = f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>Weekly Market Report - {as_of_date}</title>
<style>
  body {{ background:#0b0c0e; color:#e5e7eb; font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,sans-serif; margin:0; padding:28px; line-height:1.5; }}
  .container {{ max-width:900px; margin:0 auto; }}
  .kicker {{ font-size:11px; letter-spacing:1.4px; color:#9ca3af; text-transform:uppercase; }}
  h1 {{ font-size:30px; margin:6px 0 10px; color:#ffffff; }}
  h2 {{ font-size:18px; margin:0 0 6px; color:#ffffff; }}
  .sub {{ color:#9ca3af; font-size:13px; margin-bottom:18px; }}
  .grid-3 {{ display:grid; grid-template-columns:repeat(3,1fr); gap:14px; margin:18px 0; }}
  .card {{ background:#13151a; border:1px solid #222630; border-radius:8px; padding:16px; margin-bottom:16px; }}
  .card-title {{ font-size:11px; letter-spacing:1.1px; color:#9ca3af; text-transform:uppercase; margin-bottom:8px; }}
  .kpi {{ font-size:20px; font-weight:700; color:#fff; }}
  .pos {{ color:#22c55e; font-weight:600; }}
  .neg {{ color:#ef4444; font-weight:600; }}
  .neu {{ color:#9ca3af; }}
  .muted {{ color:#9ca3af; }}
  .small {{ font-size:11px; }}
  .right {{ text-align:right; }}
  table {{ width:100%; border-collapse:collapse; font-size:13px; margin-top:10px; }}
  th {{ text-align:left; font-size:11px; color:#9ca3af; text-transform:uppercase; border-bottom:1px solid #222630; padding:8px 6px; }}
  td {{ padding:8px 6px; border-bottom:1px solid #1b1e26; }}
  .bars {{ display:flex; align-items:flex-end; justify-content:space-between; height:160px; padding:14px 6px 0; border-bottom:1px solid #222630; }}
  .bar-col {{ display:flex; flex-direction:column; align-items:center; width:8%; }}
  .bar-fill {{ width:100%; background:#22c55e; border-radius:3px 3px 0 0; }}
  .bar-val {{ font-size:11px; margin-bottom:4px; color:#d1d5db; }}
  .bar-lbl {{ font-size:10px; color:#9ca3af; margin-top:6px; }}
  .mini-bar-wrap {{ width:90px; height:6px; background:#1f2937; border-radius:3px; overflow:hidden; }}
  .mini-bar {{ height:100%; background:#22c55e; }}
  .mover-row {{ display:flex; justify-content:space-between; align-items:center; padding:6px 0; border-bottom:1px solid #1b1e26; font-size:12px; }}
  .mover-row:last-child {{ border-bottom:none; }}
  .top-bar {{ display:flex; justify-content:space-between; align-items:center; gap:12px; }}
  .pdf-btn {{ display:inline-block; background:#22c55e; color:#0b0c0e; font-weight:700; font-size:12px; padding:7px 14px; border-radius:6px; text-decoration:none; letter-spacing:0.4px; }}
  .pdf-btn:hover {{ background:#16a34a; }}
  @page {{ size: A4; margin: 10mm; }}
  @media print {{
    body {{ -webkit-print-color-adjust: exact !important; print-color-adjust: exact !important; background:#0b0c0e !important; padding:0; }}
    .no-print {{ display:none !important; }}
    .card {{ break-inside: avoid; page-break-inside: avoid; }}
  }}
</style>
</head>
<body>
<div class="container">
  <div class="top-bar">
    <div class="kicker">WEEKLY MARKET REPORT &middot; AS OF {as_of_date} &middot; INDIAN EQUITIES</div>
    <a href="MARKET_REPORT.pdf" download="MARKET_REPORT.pdf" class="pdf-btn no-print">Download PDF</a>
  </div>
  <h1>MidSmall 400 {'above' if ms_row['Gap']>=0 else 'below'} 20-DMA, breadth at {breadth['above20_now']}%</h1>
  <div class="sub">
    Nifty MidSmallcap 400 moved {ms_row['Week']:+.2f}% on the week and finished {abs(ms_row['Gap']):.1f}%
    {'above' if ms_row['Gap']>=0 else 'below'} its 20-DMA. {breadth['above20_now']}% of universe stocks are above their 20-DMA
    (vs {breadth['above20_prev_wk']}% a week ago). {best_grp['Theme']} led groups with 6+ stocks ({best_grp['Week']:+.1f}%).
  </div>

  <div class="grid-3">
    <div class="card">
      <div class="card-title">BEST WEEK BY GROUP</div>
      <div class="kpi">{best_grp['Theme']}</div>
      <div class="muted small">{best_grp['Week']:+.1f}% median week &middot; {best_grp['Above20']}% above 20-DMA</div>
    </div>
    <div class="card">
      <div class="card-title">BREADTH</div>
      <div class="kpi">{breadth['above20_now']}% above 20-DMA</div>
      <div class="muted small">Prior week {breadth['above20_prev_wk']}% &middot; {breadth['wk_rose']} rose, {breadth['wk_fell']} fell</div>
    </div>
    <div class="card">
      <div class="card-title">MIDSMALL 400 VS 20-DMA</div>
      <div class="kpi">{fmt_pct(ms_row['Gap'])}</div>
      <div class="muted small">{ms_row['Close']:,.1f} vs {ms_row['DMA20']:,.1f} &middot; {ms_row['Streak']}</div>
    </div>
  </div>

  <div class="card">
    <h2>Strong themes</h2>
    <div class="muted small">Groups showing strength on more days in the last 20 sessions than in the 20 before</div>
    <table>
      <thead><tr><th>Theme</th><th>Days of Strength (Last 20)</th><th>Rank (5d ago &rarr; Now)</th><th>Above 50-DMA</th><th>Median RS</th></tr></thead>
      <tbody>{st_rows}</tbody>
    </table>
  </div>

  <div class="card">
    <h2>Where the index stands against its 20-DMA</h2>
    <table>
      <thead><tr><th>Index</th><th>Close</th><th>20-DMA</th><th>Gap</th><th>Streak</th><th>Week</th></tr></thead>
      <tbody>{idx_rows}</tbody>
    </table>
  </div>

  <div class="card">
    <h2>Breadth</h2>
    <div class="muted small">
      Above 20-DMA: <b>{breadth['above20_now']}%</b> &nbsp;&middot;&nbsp;
      Above 50-DMA: <b>{breadth['above50_now']}%</b> &nbsp;&middot;&nbsp;
      Above 200-DMA: <b>{breadth['above200_now']}%</b> &nbsp;&middot;&nbsp;
      Near 52W High: <b>{breadth['near_high']}</b> &nbsp;&middot;&nbsp;
      Near 52W Low: <b>{breadth['near_low']}</b>
    </div>
    <div class="bars">{bars_html}</div>
    <table>
      <thead><tr><th>Day</th><th>Rose</th><th>Fell</th><th>Above 20-DMA</th></tr></thead>
      <tbody>{daily_html}</tbody>
    </table>
  </div>

  <div class="card">
    <h2>Groups by weekly move</h2>
    <div class="muted small">Median weekly move of universe stocks in each Basic Industry</div>
    <table>
      <thead><tr><th>#</th><th>Theme</th><th>Week</th><th>Prior</th><th>Above 20-DMA</th><th class="right">%</th><th class="right">Stocks</th></tr></thead>
      <tbody>{grp_rows}</tbody>
    </table>
  </div>

  <div class="grid-3">{movers_cards}</div>

  <div class="card">
    <h2>Plan for next week</h2>
    <ul class="muted small">
      <li>Adjust position sizing to match the current 20-DMA regime ({ms_row['Streak']})</li>
      <li>Focus only on top-ranked themes and liquid leaders from the focus list</li>
      <li>Keep FOMO in check by staying inside the defined universe</li>
    </ul>
  </div>
</div>
</body>
</html>"""
    with open(OUTPUT_HTML, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"Saved {OUTPUT_HTML}")

    try:
        from weasyprint import HTML
        HTML(OUTPUT_HTML).write_pdf(OUTPUT_PDF)
        print(f"Saved {OUTPUT_PDF}")
    except Exception:
        print("Tip: Open MARKET_REPORT.html in Chrome/Edge and press Ctrl+P -> Save as PDF (with Background Graphics enabled).")


def main():
    df = load_database(EXCEL_PATH)
    stock_closes = fetch_closes(df["YF_Ticker"].tolist())
    idx_closes = fetch_closes(list(INDICES.values()))

    as_of_date = stock_closes.index[-1].strftime("%d %b %Y").upper()
    idx_df = compute_index_metrics(idx_closes, stock_closes)
    breadth = compute_breadth(stock_closes)
    gdf, strong_themes, top_movers = compute_groups_and_themes(df, stock_closes)
    render_html(idx_df, breadth, gdf, strong_themes, top_movers, as_of_date)


if __name__ == "__main__":
    main()
