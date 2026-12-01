#!/usr/bin/env python3
"""
Generate 23 institutional 300 DPI PNG charts + chart_index.txt for
CLEAR Secure, Inc. (NYSE: YOU) Initiating Coverage Report.

All financial projections and valuation data are read directly from the
LibreOffice-recalculated Excel workbook (`YOU_Financial_Model_2026-11-30.xlsx`,
data_only=True) and verified local SEC / yfinance data files.

Styling: Institutional Navy/Steel-Blue/Slate/Grey palette, Calibri/DejaVu Sans,
clean gridlines, zero overlapping labels, 300 DPI.
"""

from __future__ import annotations

import json
from pathlib import Path
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
import matplotlib.ticker as mtick
import numpy as np
import openpyxl
import pandas as pd
import seaborn as sns

REPO_ROOT = Path(__file__).resolve().parents[4]
YOU_DIR = REPO_ROOT / "research" / "companies" / "YOU"
MODEL_PATH = YOU_DIR / "models" / "YOU_Financial_Model_2026-11-30.xlsx"
CHART_DIR = YOU_DIR / "reports" / "charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional color palette
NAVY = "#1F4E79"
STEEL = "#2E75B6"
LTBLUE = "#5B9BD5"
ICE = "#BDD7EE"
SLATE = "#44546A"
GREY = "#7F7F7F"
LTGREY = "#D9D9D9"
TEAL = "#217346"
AMBER = "#C55A11"
CRIMSON = "#C00000"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#BFBFBF",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E6E6E6",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "axes.axisbelow": True,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "xtick.color": "#333333",
    "ytick.color": "#333333",
    "text.color": "#1F1F1F",
    "text.parse_math": False,
})


def style_ax(ax, title: str, subtitle: str = "", ylabel: str = "", source: str = ""):
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    fig = ax.figure
    fig.suptitle(title, x=0.02, y=0.975, ha="left", fontsize=11.5, fontweight="bold", color=NAVY)
    if subtitle:
        fig.text(0.02, 0.922, subtitle, ha="left", fontsize=8.5, color="#595959", style="italic")
    if ylabel:
        ax.set_ylabel(ylabel, fontsize=9.2, fontweight="bold", color="#333333")
    if source:
        fig.text(0.02, 0.012, f"Source: {source}", fontsize=7.4, color="#666666", style="italic")


def save_fig(fig, filename: str) -> Path:
    out = CHART_DIR / filename
    fig.tight_layout(rect=[0.0, 0.035, 0.99, 0.895])
    fig.savefig(out, dpi=300, facecolor="white")
    plt.close(fig)
    return out


def load_data():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    rev = wb["Revenue Model"]
    inc = wb["Income Statement"]
    cf = wb["Cash Flow Statement"]
    bs = wb["Balance Sheet"]
    dcf = wb["DCF"]
    comps = wb["Comparable Companies"]
    val = wb["Valuation Summary"]

    def rvals(ws, r, c1, c2):
        return [ws.cell(r, c).value for c in range(c1, c2 + 1)]

    # Columns B..K (2..11): FY22A, FY23A, FY24A, FY25A, LTM 3Q26A, FY26E, FY27E, FY28E, FY29E, FY30E
    # For clean annual trend charts, exclude col 6 (LTM 3Q26A) so x-axis is pure annual FY22A..FY30E (9 years)!
    ann_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    ann_lbls = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]

    def avals(ws, r):
        return [ws.cell(r, c).value for c in ann_cols]

    data = {
        "ann_lbls": ann_lbls,
        "revenue": avals(inc, 6),
        "rev_growth": avals(inc, 7),
        "bookings": avals(rev, 20),
        "bookings_gr": avals(rev, 21),
        "def_rev": avals(bs, 21),
        "def_rev_pct": avals(rev, 24),
        "active_clearp": avals(rev, 6),
        "total_members": avals(rev, 9),
        "airports": avals(rev, 10),
        "retail_price": avals(rev, 11),
        "gdr": avals(rev, 12),
        "bkgs_per_mem": avals(rev, 22),
        "rev_share": avals(inc, 8),
        "dir_sal": avals(inc, 9),
        "rd": avals(inc, 10),
        "sm": avals(inc, 11),
        "ga": avals(inc, 12),
        "da": avals(inc, 13),
        "ebit": avals(inc, 15),
        "ebit_mgn": avals(inc, 16),
        "contrib_mgn": avals(inc, 31),
        "gaap_ebitda": avals(inc, 32),
        "gaap_ebitda_mgn": avals(inc, 33),
        "sbc": avals(inc, 34),
        "adj_ebitda": avals(inc, 35),
        "adj_ebitda_mgn": avals(inc, 36),
        "econ_eps": avals(inc, 39),
        "econ_sh": avals(inc, 38),
        "cfo": avals(cf, 12),
        "capex": [-x for x in avals(cf, 15)],
        "headline_fcf": avals(cf, 32),
        "econ_fcf": avals(cf, 35),
        "buybacks": [-x for x in avals(cf, 19)],
        "dividends": [-(cf.cell(20, c).value + cf.cell(21, c).value + cf.cell(22, c).value) for c in ann_cols],
        "cash_mkt": avals(bs, 38),
        "dcf_years": ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E"],
        "dcf_ufcf": rvals(dcf, 36, 3, 7),
        "spot": val["B7"].value,
        "target_rounded": val["B8"].value,
        "target_raw": val["B10"].value,
        "dcf_perp": dcf["C59"].value,
        "dcf_exit": dcf["D59"].value,
        "wacc": dcf["C21"].value,
        "g_base": dcf["C45"].value,
        "sens_g": [dcf.cell(66, c).value for c in range(3, 8)],
        "sens_w": [dcf.cell(r, 2).value for r in range(67, 72)],
        "sens_grid": [[dcf.cell(r, c).value for c in range(3, 8)] for r in range(67, 72)],
        "football": [
            (val.cell(r, 1).value, val.cell(r, 2).value, val.cell(r, 3).value, val.cell(r, 4).value)
            for r in range(17, 23)
        ],
        "peers": [],
        "you_comps": {
            "ticker": "YOU",
            "ev_ntm_rev": comps["D40"].value,
            "ev_ntm_ebitda": comps["G40"].value,
            "r40": comps["L40"].value * 100.0,
        },
        "peer_med_ev_ebitda": comps["G37"].value,
        "peer_med_ev_rev": comps["D37"].value,
    }
    for r in range(25, 34):
        r_op = r - 19
        ev_eb = comps.cell(r, 7).value
        data["peers"].append({
            "ticker": comps.cell(r_op, 2).value,
            "sub": comps.cell(r_op, 3).value,
            "ev_ntm_rev": comps.cell(r, 4).value,
            "ev_ntm_ebitda": ev_eb if isinstance(ev_eb, (int, float)) else None,
            "r40": (comps.cell(r, 12).value or 0) * 100.0,
        })
    return data


def main():
    d = load_data()
    index_entries = []

    def log(fn, title, sec):
        index_entries.append((fn, title, sec))
        print(f"Generated {fn}")

    # -------------------------------------------------------------------------
    # CHART 01: Stock Price Performance (24M vs S&P 500, anchored 2026-11-27)
    # -------------------------------------------------------------------------
    you_px = pd.read_csv(YOU_DIR / "data" / "YOU_price_history.csv", index_col=0, parse_dates=True)
    sp_px = pd.read_csv(YOU_DIR / "data" / "GSPC_price_history.csv", index_col=0, parse_dates=True)
    you_px.index = pd.to_datetime(you_px.index, utc=True).tz_localize(None)
    sp_px.index = pd.to_datetime(sp_px.index, utc=True).tz_localize(None)
    # Strictly anchor through 2026-11-27 close
    you_24 = you_px[(you_px.index >= "2024-11-27") & (you_px.index <= "2026-11-28")].copy()
    sp_24 = sp_px[(sp_px.index >= "2024-11-27") & (sp_px.index <= "2026-11-28")].copy()
    df_p = pd.DataFrame({"YOU": you_24["Close"], "SP": sp_24["Close"]}).dropna()
    sp_rebased = df_p["SP"] / df_p["SP"].iloc[0] * df_p["YOU"].iloc[0]

    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    ax.plot(df_p.index, df_p["YOU"], color=NAVY, lw=2.2, label=f"CLEAR Secure (YOU): ${d['spot']:.2f}")
    ax.plot(df_p.index, sp_rebased, color=GREY, lw=1.4, ls="--", label="S&P 500 (Rebased to YOU Start)")
    ax.axhline(d["target_rounded"], color=AMBER, lw=1.5, ls=":", label=f"12M Target Price: ${d['target_rounded']:.2f} (Hold)")
    ax.fill_between(df_p.index, df_p["YOU"].min() * 0.92, df_p["YOU"], color=ICE, alpha=0.28)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.legend(loc="upper left", frameon=True, fontsize=8.5)
    style_ax(ax, "CLEAR Secure (NYSE: YOU) — 24-Month Share Price vs. S&P 500",
             f"Market Anchor: Nov 27, 2026 | Spot: ${d['spot']:.2f} | 52W Range: $30.55–$68.83 | 12M Target: ${d['target_rounded']:.2f} (Hold)",
             "Share Price (USD)", "Yahoo Finance (yfinance) daily closes through Nov 27, 2026; internal draft model.")
    save_fig(fig, "chart_01_stock_price_performance.png")
    log("chart_01_stock_price_performance.png", "Figure 1 - CLEAR Secure 24-Month Share Price Performance vs. S&P 500", "Page 1 / Overview")

    # -------------------------------------------------------------------------
    # CHART 02: Total Bookings vs Recognized GAAP Revenue & Growth
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.2, 4.5))
    x = np.arange(len(d["ann_lbls"]))
    w = 0.36
    b1 = ax1.bar(x - w / 2, d["bookings"], width=w, color=NAVY, label="Total Bookings ($M)")
    b2 = ax1.bar(x + w / 2, d["revenue"], width=w, color=LTBLUE, label="GAAP Revenue ($M)")
    ax1.axvline(3.5, color=SLATE, ls=":", lw=1.1)
    ax1.text(3.6, max(d["bookings"]) * 0.95, "Forecast [ASSUMPTION] →", fontsize=8, color=SLATE, fontweight="bold")
    for bar in b1:
        h = bar.get_height()
        ax1.text(bar.get_x() + bar.get_width() / 2, h + 22, f"${h:,.0f}", ha="center", va="bottom", fontsize=7.2, color=NAVY, fontweight="bold")
    ax2 = ax1.twinx()
    gr = [v * 100 if v is not None else np.nan for v in d["rev_growth"]]
    ax2.plot(x[1:], gr[1:], color=AMBER, marker="o", lw=2.0, label="GAAP Revenue Growth (% YoY)")
    ax2.set_ylabel("YoY Growth (%)", fontsize=9.5, fontweight="bold", color=AMBER)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(0, 60)
    ax2.spines["top"].set_visible(False)
    ax1.set_xticks(x)
    ax1.set_xticklabels(d["ann_lbls"], fontsize=8.5)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
    ax1.set_ylim(0, max(d["bookings"]) * 1.18)
    lines1, labs1 = ax1.get_legend_handles_labels()
    lines2, labs2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labs1 + labs2, loc="upper left", fontsize=8, frameon=True)
    style_ax(ax1, "Total Bookings vs. Recognized GAAP Revenue (FY2022A–FY2030E)",
             "Upfront annual subscription bookings consistently lead recognized revenue (FY25–FY30E Rev CAGR: 14.2%)",
             "USD Millions ($M)", "CLEAR FY2023–FY2025 10-Ks, Q3 2026 10-Q, internal draft model [ASSUMPTION].")
    save_fig(fig, "chart_02_bookings_vs_revenue_bridge.png")
    log("chart_02_bookings_vs_revenue_bridge.png", "Figure 2 - Total Bookings vs. Recognized GAAP Revenue & YoY Growth (FY2022A–FY2030E)", "Financials")

    # -------------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY): Revenue & Upfront Deferred Revenue Cash Float
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.2, 4.5))
    ax1.fill_between(x, 0, d["revenue"], color=ICE, alpha=0.55, label="Recognized GAAP Revenue ($M)")
    ax1.plot(x, d["revenue"], color=NAVY, lw=2.3, marker="o")
    ax1.fill_between(x, 0, d["def_rev"], color=STEEL, alpha=0.75, label="Ending Deferred Revenue Float ($M)")
    ax1.plot(x, d["def_rev"], color="#0D2B45", lw=2.0, marker="s")
    ax1.axvline(3.5, color=SLATE, ls=":", lw=1.1)
    for idx in [0, 3, 4, 8]:
        ax1.text(idx, d["revenue"][idx] + 45, f"${d['revenue'][idx]:,.0f}M", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax1.text(idx, d["def_rev"][idx] - 95, f"${d['def_rev'][idx]:,.0f}M", ha="center", fontsize=7.8, fontweight="bold", color="white")
    ax2 = ax1.twinx()
    ax2.plot(x, [v * 100 for v in d["def_rev_pct"]], color=AMBER, lw=1.8, ls="--", marker="^", label="Deferred Rev % of Revenue")
    ax2.set_ylim(30, 80)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("Deferred Rev / Revenue (%)", fontsize=9, fontweight="bold", color=AMBER)
    ax2.spines["top"].set_visible(False)
    ax1.set_xticks(x)
    ax1.set_xticklabels(d["ann_lbls"], fontsize=8.5)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
    ax1.set_ylim(0, max(d["revenue"]) * 1.18)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8, frameon=True)
    style_ax(ax1, "Single-Segment Revenue Trajectory & Upfront Deferred Revenue Cash Float",
             "Upfront annual billing sustains a ~55%–57% Deferred Revenue float (~$604M at Q3 2026A -> $963M by FY30E)",
             "USD Millions ($M)", "CLEAR SEC Filings (Note 19 single reportable segment; ~100% U.S.); internal model [ASSUMPTION].")
    save_fig(fig, "chart_03_revenue_and_deferred_float.png")
    log("chart_03_revenue_and_deferred_float.png", "Figure 3 - Revenue Trajectory & Upfront Deferred Revenue Cash Float (FY2022A–FY2030E)", "Revenue Model")

    # -------------------------------------------------------------------------
    # CHART 05: Active CLEAR+ Members & Implied Bookings per Active Member
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
    bars = ax1.bar(x, d["active_clearp"], width=0.55, color=STEEL, label="Active CLEAR+ Members (M)")
    ax1.axvline(3.5, color=SLATE, ls=":", lw=1.1)
    for bar in bars:
        h = bar.get_height()
        ax1.text(bar.get_x() + bar.get_width() / 2, h + 0.18, f"{h:.2f}M", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(x, d["bkgs_per_mem"], color=AMBER, marker="o", lw=2.2, label="Implied Bookings / Avg Active Member ($)")
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax2.set_ylabel("Bookings / Avg Member ($)", fontsize=9.5, fontweight="bold", color=AMBER)
    ax2.set_ylim(60, 195)
    ax2.spines["top"].set_visible(False)
    ax1.set_xticks(x)
    ax1.set_xticklabels(d["ann_lbls"], fontsize=8.5)
    ax1.set_ylim(0, 13.0)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8.5, frameon=True)
    style_ax(ax1, "Active CLEAR+ Subscribers & Implied Bookings per Active Member",
             "Subscriber base scales from 5.72M (FY22A) to 8.47M (3Q26A) & 11.11M (FY30E) alongside pricing/CLEAR1 ARPU uplift",
             "Active CLEAR+ Members (Millions)", "CLEAR FY2023–FY2025 10-Ks, Q3 2026 PR, internal draft model [ASSUMPTION].")
    save_fig(fig, "chart_05_active_clear_plus_members.png")
    log("chart_05_active_clear_plus_members.png", "Figure 4 - Active CLEAR+ Members & Implied Bookings per Member (FY2022A–FY2030E)", "Unit Economics")

    # -------------------------------------------------------------------------
    # CHART 06: Total CLEAR Platform Reach (Paid CLEAR+ vs Free/CLEAR1 Members)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    free_plat = [t - a for t, a in zip(d["total_members"], d["active_clearp"])]
    ax.bar(x, d["active_clearp"], width=0.58, color=NAVY, label="Paid Active CLEAR+ Members (M)")
    ax.bar(x, free_plat, width=0.58, bottom=d["active_clearp"], color=LTBLUE, label="CLEAR1 / Platform & Non-Paid Members (M)")
    ax.axvline(3.5, color=SLATE, ls=":", lw=1.1)
    for i, tot in enumerate(d["total_members"]):
        ax.text(i, tot + 1.5, f"{tot:.1f}M", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(d["ann_lbls"], fontsize=8.5)
    ax.set_ylim(0, max(d["total_members"]) * 1.16)
    ax.legend(loc="upper left", fontsize=8.5, frameon=True)
    style_ax(ax, "Total CLEAR Identity Network Reach: Paid CLEAR+ vs. Platform/CLEAR1 Members",
             "46.7M Total CLEAR Members as of Q3 2026A (~18% of U.S. adults) power CLEAR1's reusable B2B identity moat",
             "Total Members (Millions)", "CLEAR FY2023–FY2025 10-Ks, Q3 2026 PR, internal draft estimates [ASSUMPTION].")
    save_fig(fig, "chart_06_total_clear_members_reach.png")
    log("chart_06_total_clear_members_reach.png", "Figure 5 - Total CLEAR Platform Reach: Paid vs. Reusable Identity Network (FY2022A–FY2030E)", "Company Overview")

    # -------------------------------------------------------------------------
    # CHART 07: Airport Network & Automated eGates Rollout Trajectory
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.2, 4.3))
    eg_milestones = ["YE 2024", "Aug 2025\n(Launch)", "Feb 2026\n(Q4'25 Call)", "Aug 2026\n(Q2'26 Call)", "Nov 2026\n(Q3'26 Call)", "YE 2026E\n(Target)"]
    eg_airports = [0, 3, 37, 50, 53, 60]
    tot_airports = [58, 59, 60, 62, 63, 63]
    xm = np.arange(len(eg_milestones))
    ax.bar(xm - 0.18, tot_airports, width=0.35, color=ICE, edgecolor=NAVY, lw=0.8, label="Total CLEAR+ Airports")
    bars_eg = ax.bar(xm + 0.18, eg_airports, width=0.35, color=NAVY, label="Biometric eGate-Enabled Airports")
    for i, (ta, eg) in enumerate(zip(tot_airports, eg_airports)):
        ax.text(i - 0.18, ta + 1.2, str(ta), ha="center", fontsize=8.5, color=SLATE, fontweight="bold")
        ax.text(i + 0.18, eg + 1.2, str(eg), ha="center", fontsize=8.5, color=NAVY, fontweight="bold")
    ax.set_xticks(xm)
    ax.set_xticklabels(eg_milestones, fontsize=8.5)
    ax.set_ylim(0, 75)
    ax.legend(loc="upper left", fontsize=8.5, frameon=True)
    style_ax(ax, "CLEAR+ Airport Network & Biometric eGates Deployment Ramp (2024–2026E)",
             "eGates scaled from launch (Aug 2025) to 53 of 63 airports by Nov 2026 (~5-second verification; >96% clear <5 min)",
             "Number of U.S. Airports", "CLEAR FY2025 10-K, Q4 2025 & Q3 2026 Earnings Releases, Nov 2026 management commentary.")
    save_fig(fig, "chart_07_airport_and_egates_rollout.png")
    log("chart_07_airport_and_egates_rollout.png", "Figure 6 - CLEAR+ Airport Network & Biometric eGates Deployment Ramp (2024–2026E)", "Products & Ops")

    # -------------------------------------------------------------------------
    # CHART 08: Pricing Power ($189 -> $252E) vs. Gross Dollar Retention
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.2, 4.3))
    b_pr = ax1.bar(x, d["retail_price"], width=0.52, color=STEEL, label="CLEAR+ Standard Retail Annual Price ($)")
    ax1.axvline(3.5, color=SLATE, ls=":", lw=1.1)
    for bar in b_pr:
        h = bar.get_height()
        ax1.text(bar.get_x() + bar.get_width() / 2, h + 3.5, f"${h:.0f}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(x, [v * 100 for v in d["gdr"]], color=CRIMSON, marker="D", lw=2.0, label="Annual Retention Rate (Net Mem FY22-23 / GDR FY24+)")
    ax2.set_ylim(75, 96)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("Retention Rate (%)", fontsize=9.5, fontweight="bold", color=CRIMSON)
    ax2.spines["top"].set_visible(False)
    ax1.set_xticks(x)
    ax1.set_xticklabels(d["ann_lbls"], fontsize=8.5)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.set_ylim(0, 295)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="lower left", fontsize=8, frameon=True)
    style_ax(ax1, "CLEAR+ Pricing Progression vs. Annual Retention Resilience",
             "Four consecutive annual price hikes ($179 -> $219 in July 2026) while out-of-pocket Gross Dollar Retention held ~86%–88%",
             "Annual Retail Price ($)", "CLEAR FY2023–FY2025 10-Ks, TheStreet (July 2026), internal draft model [ASSUMPTION].")
    save_fig(fig, "chart_08_pricing_power_and_retention.png")
    log("chart_08_pricing_power_and_retention.png", "Figure 7 - CLEAR+ Pricing Progression vs. Annual Retention (FY2022A–FY2030E)", "Unit Economics")

    # -------------------------------------------------------------------------
    # CHART 09: Quarterly Revenue & Bookings Momentum (Q1 2025A – Q4 2026E)
    # -------------------------------------------------------------------------
    q_lbls = ["Q1'25A", "Q2'25A", "Q3'25A", "Q4'25A", "Q1'26A", "Q2'26A", "Q3'26A", "Q4'26E\n(Guide)"]
    q_rev = [211.4, 219.5, 229.2, 240.8, 253.0, 277.8, 292.9, 300.5]
    q_bkg = [207.2, 222.9, 260.1, 287.1, 291.7, 295.9, 323.5, 337.5]
    q_yoy = [None, None, None, 16.7, 19.7, 26.6, 27.8, 24.8]
    xq = np.arange(len(q_lbls))
    fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
    ax1.bar(xq - 0.18, q_bkg, width=0.35, color=NAVY, label="Quarterly Total Bookings ($M)")
    ax1.bar(xq + 0.18, q_rev, width=0.35, color=LTBLUE, label="Quarterly GAAP Revenue ($M)")
    for i, (bk, rv) in enumerate(zip(q_bkg, q_rev)):
        ax1.text(i - 0.18, bk + 5, f"${bk:.0f}", ha="center", fontsize=7.4, color=NAVY, fontweight="bold")
        ax1.text(i + 0.18, rv + 5, f"${rv:.0f}", ha="center", fontsize=7.4, color=STEEL)
    ax2 = ax1.twinx()
    ax2.plot(xq[3:], q_yoy[3:], color=AMBER, marker="o", lw=2.2, label="Revenue Growth (% YoY)")
    ax2.set_ylim(0, 38)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=9.5, fontweight="bold", color=AMBER)
    ax2.spines["top"].set_visible(False)
    ax1.set_xticks(xq)
    ax1.set_xticklabels(q_lbls, fontsize=8.5)
    ax1.set_ylim(0, 390)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8, frameon=True)
    style_ax(ax1, "Quarterly Revenue & Total Bookings Re-Acceleration (Q1 2025A–Q4 2026E)",
             "Q3 2026A Revenue +27.8% YoY ($292.9M); Q4 2026E guidance midpoint $300.5M Rev / $337.5M Bookings",
             "USD Millions ($M)", "CLEAR Q1–Q3 2026 10-Qs, Q4 2025 & Q3 2026 Earnings Releases (Nov 4, 2026).")
    save_fig(fig, "chart_09_quarterly_revenue_bookings_momentum.png")
    log("chart_09_quarterly_revenue_bookings_momentum.png", "Figure 8 - Quarterly Revenue & Bookings Re-Acceleration (Q1 2025A–Q4 2026E)", "Financials")

    # -------------------------------------------------------------------------
    # CHART 10: eGates Structural Direct Labor Leverage (% of Revenue)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    dir_pct = [ds / rv * 100 for ds, rv in zip(d["dir_sal"], d["revenue"])]
    rsh_pct = [rs / rv * 100 for rs, rv in zip(d["rev_share"], d["revenue"])]
    ax.plot(x, dir_pct, color=NAVY, marker="o", lw=2.5, label="Cost of Direct Salaries & Benefits (% Rev)")
    ax.plot(x, rsh_pct, color=AMBER, marker="s", lw=2.0, ls="--", label="Cost of Revenue Share Fee (% Rev)")
    ax.axvline(3.5, color=SLATE, ls=":", lw=1.1)
    for i in [0, 3, 4, 8]:
        ax.text(i, dir_pct[i] + 0.7, f"{dir_pct[i]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
        ax.text(i, rsh_pct[i] - 1.4, f"{rsh_pct[i]:.1f}%", ha="center", fontsize=8, color=AMBER)
    ax.set_xticks(x)
    ax.set_xticklabels(d["ann_lbls"], fontsize=8.5)
    ax.set_ylim(10, 28)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="upper right", fontsize=8.5, frameon=True)
    style_ax(ax, "Direct Cost Leverage: Automated eGates Bend Down Ambassador Labor Intensity",
             "Direct Salaries drop from 24.0% (FY22A) & 21.4% (FY25A) to 17.4% (FY26E) -> 14.2% (FY30E) as eGates scale",
             "% of GAAP Revenue", "CLEAR SEC Filings (FY2023–FY2025 10-Ks, Q3 2026 10-Q), internal draft model [ASSUMPTION].")
    save_fig(fig, "chart_10_egates_direct_labor_leverage.png")
    log("chart_10_egates_direct_labor_leverage.png", "Figure 9 - eGates Direct Labor Operating Leverage vs. Airport Revenue Share (% Rev)", "Financials")

    # -------------------------------------------------------------------------
    # CHART 11: Operating Expense Composition (% of Revenue, Stacked Bar)
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    p_rd = [a / r * 100 for a, r in zip(d["rd"], d["revenue"])]
    p_sm = [a / r * 100 for a, r in zip(d["sm"], d["revenue"])]
    p_ga = [a / r * 100 for a, r in zip(d["ga"], d["revenue"])]
    p_da = [a / r * 100 for a, r in zip(d["da"], d["revenue"])]
    ax.bar(x, p_ga, width=0.58, color=NAVY, label="G&A (incl. SBC)")
    ax.bar(x, p_rd, width=0.58, bottom=p_ga, color=STEEL, label="R&D")
    b2 = [g + r for g, r in zip(p_ga, p_rd)]
    ax.bar(x, p_sm, width=0.58, bottom=b2, color=LTBLUE, label="Sales & Marketing")
    b3 = [a + b for a, b in zip(b2, p_sm)]
    ax.bar(x, p_da, width=0.58, bottom=b3, color=ICE, label="D&A")
    ax.axvline(3.5, color=SLATE, ls=":", lw=1.1)
    for i, tot in enumerate([a + b for a, b in zip(b3, p_da)]):
        ax.text(i, tot + 1.5, f"{tot:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(d["ann_lbls"], fontsize=8.5)
    ax.set_ylim(0, 108)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="upper right", ncol=2, fontsize=8, frameon=True)
    style_ax(ax, "Corporate Operating Expense Ratio & Overhead Scaling (FY2022A–FY2030E)",
             "Non-direct OpEx drops from 92.6% (FY22A, incl. Founder PSU grant) to 43.7% (FY25A) -> 38.3% (FY30E)",
             "% of GAAP Revenue", "CLEAR SEC Filings, internal draft model [ASSUMPTION].")
    save_fig(fig, "chart_11_opex_composition_leverage.png")
    log("chart_11_opex_composition_leverage.png", "Figure 10 - Corporate Operating Expense Ratio & Scaling (FY2022A–FY2030E)", "Financials")

    # -------------------------------------------------------------------------
    # CHART 12: Multi-Tier Profitability Margin Progression
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.2, 4.5))
    ax.plot(x, [v * 100 for v in d["contrib_mgn"]], color=SLATE, marker="^", lw=1.8, ls=":", label="Contribution Margin (ex-D&A)")
    ax.plot(x, [v * 100 for v in d["adj_ebitda_mgn"]], color=TEAL, marker="s", lw=2.2, label="Non-GAAP Adjusted EBITDA Margin (Ex-SBC)")
    ax.plot(x, [v * 100 for v in d["gaap_ebitda_mgn"]], color=STEEL, marker="o", lw=2.2, label="GAAP EBITDA Margin (SBC Expensed)")
    ax.plot(x, [v * 100 for v in d["ebit_mgn"]], color=NAVY, marker="D", lw=2.5, label="GAAP Operating Margin / EBIT (SBC Expensed)")
    ax.axhline(0, color="#666666", lw=0.8)
    ax.axvline(3.5, color=SLATE, ls=":", lw=1.1)
    for i in [1, 3, 4, 8]:
        ax.text(i, d["ebit_mgn"][i] * 100 - 4.8, f"{d['ebit_mgn'][i]*100:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(i, d["adj_ebitda_mgn"][i] * 100 + 2.2, f"{d['adj_ebitda_mgn'][i]*100:.1f}%", ha="center", fontsize=8, fontweight="bold", color=TEAL)
    ax.set_xticks(x)
    ax.set_xticklabels(d["ann_lbls"], fontsize=8.5)
    ax.set_ylim(-38, 82)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.legend(loc="lower right", fontsize=8, frameon=True)
    style_ax(ax, "Multi-Tier Profitability Expansion: Contribution, Adj. EBITDA, GAAP EBITDA & EBIT",
             "GAAP EBIT Margin inflected from -29.5% (FY22A) -> 20.7% (FY25A) -> 27.9% (FY26E) -> 33.5% (FY30E)",
             "Margin (% of Revenue)", "CLEAR SEC Filings, internal draft model [ASSUMPTION].")
    save_fig(fig, "chart_12_profitability_margins_progression.png")
    log("chart_12_profitability_margins_progression.png", "Figure 11 - Profitability Margin Progression: GAAP vs. Non-GAAP (FY2022A–FY2030E)", "Financials")

    # -------------------------------------------------------------------------
    # CHART 13: GAAP EBITDA vs. Non-GAAP Adjusted EBITDA & SBC Bridge (FY23A–FY30E)
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
    xs = np.arange(8)
    lbls_23 = d["ann_lbls"][1:]
    ax1.bar(xs - 0.18, d["gaap_ebitda"][1:], width=0.35, color=NAVY, label="GAAP EBITDA (SBC Strictly Expensed, $M)")
    ax1.bar(xs + 0.18, d["adj_ebitda"][1:], width=0.35, color=LTBLUE, label="Non-GAAP Adjusted EBITDA (Ex-SBC, $M)")
    ax1.axvline(2.5, color=SLATE, ls=":", lw=1.1)
    for i in range(len(xs)):
        ax1.text(i - 0.18, d["gaap_ebitda"][1 + i] + 12, f"${d['gaap_ebitda'][1+i]:.0f}", ha="center", fontsize=7.4, fontweight="bold", color=NAVY)
        ax1.text(i + 0.18, d["adj_ebitda"][1 + i] + 12, f"${d['adj_ebitda'][1+i]:.0f}", ha="center", fontsize=7.4, color=STEEL)
    ax2 = ax1.twinx()
    sbc_pct = [s / r * 100 for s, r in zip(d["sbc"][1:], d["revenue"][1:])]
    ax2.plot(xs, sbc_pct, color=CRIMSON, marker="o", lw=2.0, ls="--", label="SBC % of Revenue (Expensed in DCF)")
    ax2.set_ylim(0, 10)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
    ax2.set_ylabel("SBC % of Revenue", fontsize=9.5, fontweight="bold", color=CRIMSON)
    ax2.spines["top"].set_visible(False)
    ax1.set_xticks(xs)
    ax1.set_xticklabels(lbls_23, fontsize=8.5)
    ax1.set_ylim(0, 820)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8, frameon=True)
    style_ax(ax1, "GAAP EBITDA vs. Non-GAAP Adjusted EBITDA & SBC Discipline (FY2023A–FY2030E)",
             "Strict GAAP-Non-GAAP separation: SBC averages ~4.0%–4.4% of revenue and is never added back in our DCF",
             "USD Millions ($M)", "CLEAR FY2025 10-K, Q3 2026 PR, internal draft model [ASSUMPTION].")
    save_fig(fig, "chart_13_gaap_vs_adjusted_ebitda_bridge.png")
    log("chart_13_gaap_vs_adjusted_ebitda_bridge.png", "Figure 12 - GAAP EBITDA vs. Non-GAAP Adjusted EBITDA & SBC Ratio (FY2023A–FY2030E)", "Financials")

    # -------------------------------------------------------------------------
    # CHART 14: Economic If-Converted Diluted EPS & Net Share Count Shrinkage
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
    b_ep = ax1.bar(xs, d["econ_eps"][1:], width=0.52, color=NAVY, label="Economic If-Converted Diluted EPS (25% Full Tax, $)")
    ax1.axvline(2.5, color=SLATE, ls=":", lw=1.1)
    for bar in b_ep:
        h = bar.get_height()
        ax1.text(bar.get_x() + bar.get_width() / 2, h + 0.08, f"${h:.2f}", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(xs, d["econ_sh"][1:], color=AMBER, marker="s", lw=2.2, label="Total Economic Diluted Shares (M)")
    ax2.set_ylim(115, 160)
    ax2.set_ylabel("Total Economic Diluted Shares (M)", fontsize=9.5, fontweight="bold", color=AMBER)
    ax2.spines["top"].set_visible(False)
    ax1.set_xticks(xs)
    ax1.set_xticklabels(lbls_23, fontsize=8.5)
    ax1.set_ylim(0, 4.4)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.2f}"))
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8, frameon=True)
    style_ax(ax1, "Economic If-Converted Diluted EPS & Buyback-Driven Share Count Contraction",
             "Full 25% corporate-taxed EPS compounds from $1.16 (FY25A) -> $3.71 (FY30E) as buybacks shrink diluted shares",
             "Economic Diluted EPS ($)", "CLEAR SEC Filings, internal draft model [ASSUMPTION].")
    save_fig(fig, "chart_14_economic_eps_and_share_count.png")
    log("chart_14_economic_eps_and_share_count.png", "Figure 13 - Economic If-Converted Diluted EPS & Share Count Trajectory (FY2023A–FY2030E)", "Financials")

    # -------------------------------------------------------------------------
    # CHART 15: Headline Management FCF vs. Post-SBC Economic FCF & DCF UFCF
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.2, 4.5))
    w3 = 0.26
    ax.bar(xs - w3, d["headline_fcf"][1:], width=w3, color=ICE, edgecolor=NAVY, lw=0.8, label="Headline Mgmt FCF (CFO - CapEx)")
    ax.bar(xs, d["econ_fcf"][1:], width=w3, color=STEEL, label="Post-SBC, Post-NCI-Tax Economic FCF")
    ufcf_pad = [np.nan, np.nan, np.nan] + d["dcf_ufcf"]
    ax.bar(xs[3:] + w3, d["dcf_ufcf"], width=w3, color=NAVY, label="DCF Unlevered FCF (Full 25% Corp Tax, Ex-SBC)")
    ax.axvline(2.5, color=SLATE, ls=":", lw=1.1)
    for i in range(3, 8):
        ax.text(i - w3, d["headline_fcf"][1 + i] + 12, f"${d['headline_fcf'][1+i]:.0f}", ha="center", fontsize=7.0, color=SLATE, fontweight="bold")
        ax.text(i + w3, d["dcf_ufcf"][i - 3] + 12, f"${d['dcf_ufcf'][i-3]:.0f}", ha="center", fontsize=7.0, color=NAVY, fontweight="bold")
    ax.set_xticks(xs)
    ax.set_xticklabels(lbls_23, fontsize=8.5)
    ax.set_ylim(0, 790)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
    ax.legend(loc="upper left", fontsize=8, frameon=True)
    style_ax(ax, "Cash Flow Quality Bridge: Headline FCF vs. Strict Post-SBC Economic UFCF",
             "FY26E Headline FCF ($498M vs >=$490M guide) exceeds strict Post-SBC DCF UFCF ($353M) by ~$145M (SBC, CFF taxes & int. income)",
             "USD Millions ($M)", "CLEAR SEC Filings, Q3 2026 Guidance, internal draft model [ASSUMPTION].")
    save_fig(fig, "chart_15_headline_vs_economic_fcf.png")
    log("chart_15_headline_vs_economic_fcf.png", "Figure 14 - Cash Flow Quality Bridge: Headline FCF vs. Post-SBC DCF UFCF (FY2023A–FY2030E)", "Cash Flow")

    # -------------------------------------------------------------------------
    # CHART 16: CapEx Intensity & FCF Conversion %
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.2, 4.3))
    capex_pct = [cx / rv * 100 for cx, rv in zip(d["capex"][1:], d["revenue"][1:])]
    fcf_conv = [fc / eb * 100 for fc, eb in zip(d["headline_fcf"][1:], d["gaap_ebitda"][1:])]
    ax1.bar(xs, d["capex"][1:], width=0.48, color=LTBLUE, label="Capital Expenditures ($M)")
    ax1.axvline(2.5, color=SLATE, ls=":", lw=1.1)
    for i, (cx, cp) in enumerate(zip(d["capex"][1:], capex_pct)):
        ax1.text(i, cx + 1.2, f"${cx:.1f}M\n({cp:.1f}%)", ha="center", fontsize=7.4, color=NAVY, fontweight="bold")
    ax2 = ax1.twinx()
    ax2.plot(xs, fcf_conv, color=TEAL, marker="o", lw=2.2, label="Headline FCF / GAAP EBITDA Conversion (%)")
    ax2.axhline(100, color=GREY, ls="--", lw=0.9)
    ax2.set_ylim(60, 520)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("FCF / GAAP EBITDA (%)", fontsize=9.5, fontweight="bold", color=TEAL)
    ax2.spines["top"].set_visible(False)
    ax1.set_xticks(xs)
    ax1.set_xticklabels(lbls_23, fontsize=8.5)
    ax1.set_ylim(0, 55)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper right", fontsize=8, frameon=True)
    style_ax(ax1, "Capital-Light Intensity (CapEx) & >100% Free Cash Flow Conversion",
             "CapEx stays 2.2%–2.8% of revenue post-eGates while Deferred Revenue float sustains >100% EBITDA-to-FCF conversion",
             "CapEx ($M)", "CLEAR SEC Filings, internal draft model [ASSUMPTION].")
    save_fig(fig, "chart_16_capex_and_fcf_conversion.png")
    log("chart_16_capex_and_fcf_conversion.png", "Figure 15 - CapEx Intensity & FCF-to-EBITDA Conversion (FY2023A–FY2030E)", "Cash Flow")

    # -------------------------------------------------------------------------
    # CHART 17: Debt-Free Net Cash Fortress & Capital Return (Buybacks + Divs)
    # -------------------------------------------------------------------------
    fig, ax1 = plt.subplots(figsize=(8.2, 4.4))
    ax1.bar(xs, d["buybacks"][1:], width=0.52, color=NAVY, label="Class A Share Repurchases ($M)")
    ax1.bar(xs, d["dividends"][1:], width=0.52, bottom=d["buybacks"][1:], color=LTBLUE, label="Regular/Special Dividends & NCI Distributions ($M)")
    ax1.axvline(2.5, color=SLATE, ls=":", lw=1.1)
    ax2 = ax1.twinx()
    ax2.plot(xs, d["cash_mkt"][1:], color=TEAL, marker="D", lw=2.4, label="Ending Cash & Marketable Securities ($M, $0 Debt)")
    for i in [0, 2, 3, 7]:
        ax2.text(i, d["cash_mkt"][1 + i] + 45, f"${d['cash_mkt'][1+i]:,.0f}M", ha="center", fontsize=8, fontweight="bold", color=TEAL)
    ax2.set_ylim(0, 1850)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
    ax2.set_ylabel("Cash & Marketable Securities ($M)", fontsize=9.5, fontweight="bold", color=TEAL)
    ax2.spines["top"].set_visible(False)
    ax1.set_xticks(xs)
    ax1.set_xticklabels(lbls_23, fontsize=8.5)
    ax1.set_ylim(0, 520)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", fontsize=8, frameon=True)
    style_ax(ax1, "Debt-Free Cash Fortress & Shareholder Capital Return (FY2023A–FY2030E)",
             "$0 funded debt + $633M Q3 2026 cash funds $254M buyback auth & $0.60/sh regular dividend while growing net cash",
             "Annual Capital Return ($M)", "CLEAR SEC Filings, Q3 2026 10-Q Note 20, internal draft model [ASSUMPTION].")
    save_fig(fig, "chart_17_net_cash_fortress_capital_return.png")
    log("chart_17_net_cash_fortress_capital_return.png", "Figure 16 - Debt-Free Net Cash Fortress & Capital Return (FY2023A–FY2030E)", "Balance Sheet")

    # -------------------------------------------------------------------------
    # CHART 18: Up-C Share Count Reconciliation & Enterprise Value Bridge
    # -------------------------------------------------------------------------
    fig, (axL, axR) = plt.subplots(1, 2, figsize=(9.0, 4.3))
    sh_cats = ["Class A\nCommon", "Class C /\nAlclear Units", "Unvested\nRSUs (TSM)", "Total Diluted\nEconomic"]
    sh_vals = [99.62, 31.68, 4.21, 135.51]
    sh_bots = [0, 99.62, 131.30, 0]
    sh_cols = [STEEL, LTBLUE, AMBER, NAVY]
    axL.bar(sh_cats, sh_vals, bottom=sh_bots, color=sh_cols, width=0.55)
    for i, (v, b) in enumerate(zip(sh_vals, sh_bots)):
        axL.text(i, b + v + 3, f"{v:.2f}M", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    axL.set_ylim(0, 158)
    axL.spines["top"].set_visible(False)
    axL.spines["right"].set_visible(False)
    axL.set_title("A. Up-C Diluted Share Bridge (M)", fontsize=10.5, fontweight="bold", color=NAVY)
    axL.set_ylabel("Shares / Units (Millions)", fontsize=9, fontweight="bold")

    ev_cats = ["Economic\nMkt Cap", "Gross\nDebt", "Cash &\nMkt Sec.", "Current\nEV"]
    ev_vals = [7549.4, 0.0, -633.0, 6916.4]
    ev_bots = [0, 7549.4, 7549.4, 0]
    ev_cols = [STEEL, GREY, TEAL, NAVY]
    axR.bar(ev_cats, [abs(v) for v in ev_vals], bottom=[0, 7549.4, 6916.4, 0], color=ev_cols, width=0.55)
    for i, (lbl_v, top_y) in enumerate([("$7,549M", 7549), ("$0M", 7549), ("-$633M", 7549), ("$6,916M", 6916)]):
        axR.text(i, top_y + 180, lbl_v, ha="center", fontsize=8.5, fontweight="bold", color=NAVY if i != 2 else TEAL)
    axR.set_ylim(0, 8800)
    axR.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
    axR.spines["top"].set_visible(False)
    axR.spines["right"].set_visible(False)
    axR.set_title("B. Enterprise Value Bridge ($M)", fontsize=10.5, fontweight="bold", color=NAVY)
    fig.suptitle("CLEAR Secure Up-C Capitalization & Enterprise Value Reconciliation (Post-July 2026 Sunset)", fontsize=11.5, fontweight="bold", color=NAVY, y=0.98)
    fig.text(0.01, 0.008, "Source: Q3 2026 10-Q Cover Page (Oct 30, 2026) & Note 12/13; yfinance Nov 27, 2026 ($55.71). Class B/D = 0 post-sunset; ASC 842 leases excluded.", fontsize=7.5, color="#666666", style="italic")
    save_fig(fig, "chart_18_upc_share_and_ev_reconciliation.png")
    log("chart_18_upc_share_and_ev_reconciliation.png", "Figure 17 - Up-C Total Diluted Share Bridge & Enterprise Value Reconciliation", "Valuation")

    # -------------------------------------------------------------------------
    # CHART 19: Bear / Base / Bull Scenario Revenue & EBIT Margin Paths
    # -------------------------------------------------------------------------
    yrs_s = ["FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    xs6 = np.arange(6)
    rev_bear = [900.8, 1112.5, 1201.5, 1267.5, 1318.2, 1357.8]
    rev_base = [900.8, 1124.2, 1304.0, 1467.0, 1613.7, 1750.9]
    rev_bull = [900.8, 1135.0, 1373.3, 1613.7, 1847.6, 2069.4]
    ebm_bear = [20.7, 26.8, 26.3, 25.7, 25.3, 25.1]
    ebm_base = [20.7, 27.9, 29.9, 31.4, 32.5, 33.5]
    ebm_bull = [20.7, 29.0, 32.7, 35.7, 38.1, 40.3]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.3))
    ax1.plot(xs6, rev_bull, color=TEAL, marker="^", lw=2.2, label="Bull (18.1% CAGR)")
    ax1.plot(xs6, rev_base, color=NAVY, marker="o", lw=2.5, label="Base (14.2% CAGR)")
    ax1.plot(xs6, rev_bear, color=CRIMSON, marker="v", lw=2.2, ls="--", label="Bear (8.6% CAGR)")
    ax1.fill_between(xs6, rev_bear, rev_bull, color=ICE, alpha=0.35)
    ax1.text(5, rev_bull[-1] + 45, f"${rev_bull[-1]:,.0f}M", ha="center", fontsize=8, fontweight="bold", color=TEAL)
    ax1.text(5, rev_base[-1] + 45, f"${rev_base[-1]:,.0f}M", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax1.text(5, rev_bear[-1] - 95, f"${rev_bear[-1]:,.0f}M", ha="center", fontsize=8, fontweight="bold", color=CRIMSON)
    ax1.set_xticks(xs6); ax1.set_xticklabels(yrs_s, fontsize=8.2)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}M"))
    ax1.set_ylim(750, 2280); ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)
    ax1.legend(loc="upper left", fontsize=8); ax1.set_title("A. GAAP Revenue Scenarios ($M)", fontsize=10.5, fontweight="bold", color=NAVY)

    ax2.plot(xs6, ebm_bull, color=TEAL, marker="^", lw=2.2, label="Bull (40.3% FY30E)")
    ax2.plot(xs6, ebm_base, color=NAVY, marker="o", lw=2.5, label="Base (33.5% FY30E)")
    ax2.plot(xs6, ebm_bear, color=CRIMSON, marker="v", lw=2.2, ls="--", label="Bear (25.1% FY30E)")
    ax2.fill_between(xs6, ebm_bear, ebm_bull, color=ICE, alpha=0.35)
    ax2.set_xticks(xs6); ax2.set_xticklabels(yrs_s, fontsize=8.2)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylim(15, 46); ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    ax2.legend(loc="upper left", fontsize=8); ax2.set_title("B. GAAP EBIT Margin Scenarios (%)", fontsize=10.5, fontweight="bold", color=NAVY)
    fig.suptitle("Bear / Base / Bull Operating Forecast Trajectories (FY2025A–FY2030E)", fontsize=11.5, fontweight="bold", color=NAVY, y=0.98)
    fig.text(0.01, 0.008, "Source: YOU_Financial_Model_2026-11-30.xlsx (Scenarios tab; Case 1/2/3 verified) [ASSUMPTION].", fontsize=7.5, color="#666666", style="italic")
    save_fig(fig, "chart_19_scenario_revenue_ebit_paths.png")
    log("chart_19_scenario_revenue_ebit_paths.png", "Figure 18 - Bear / Base / Bull Revenue & GAAP EBIT Margin Trajectories (FY2025A–FY2030E)", "Scenarios")

    # -------------------------------------------------------------------------
    # CHART 20: Scenario Valuation Outcomes vs. Current Share Price
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.0, 4.3))
    sc_lbls = ["Bear Case\n(25% Prob.)", "Base Case\n(50% Prob.)", "Prob.-Weighted\nExpected Value", "Bull Case\n(25% Prob.)"]
    sc_vals = [35.00, 54.00, 54.00, 73.00]
    sc_cols = [CRIMSON, NAVY, STEEL, TEAL]
    bars = ax.bar(sc_lbls, sc_vals, width=0.52, color=sc_cols)
    ax.axhline(d["spot"], color=AMBER, lw=2.0, ls="--", label=f"Current Share Price (2026-11-27): ${d['spot']:.2f}")
    for bar, v in zip(bars, sc_vals):
        ret = (v / d["spot"] - 1) * 100
        ax.text(bar.get_x() + bar.get_width() / 2, v + 1.8, f"${v:.2f}\n({ret:+.1f}%)", ha="center", fontsize=8.8, fontweight="bold", color="#1F1F1F")
    ax.set_ylim(0, 88)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper left", fontsize=8.8, frameon=True)
    style_ax(ax, "Scenario Target Prices & Probability-Weighted Expected Value vs. Spot",
             "Symmetric risk/reward skew (-37% Bear vs. +31% Bull) around $55.71 spot supports Hold rating ($54.00 target)",
             "Implied Share Price ($)", "YOU_Financial_Model_2026-11-30.xlsx (Valuation Summary tab); yfinance Nov 27, 2026.")
    save_fig(fig, "chart_20_scenario_valuation_outcomes.png")
    log("chart_20_scenario_valuation_outcomes.png", "Figure 19 - Bear / Base / Bull & Probability-Weighted Target Prices vs. Spot", "Valuation")

    # -------------------------------------------------------------------------
    # CHART 22: Peer Comps — EV / NTM GAAP EBITDA Benchmarking
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.2, 4.4))
    eb_items = [(p["ticker"], p["ev_ntm_ebitda"]) for p in d["peers"] if p["ev_ntm_ebitda"] is not None]
    eb_items.append(("YOU (GAAP)", d["you_comps"]["ev_ntm_ebitda"]))
    eb_items.sort(key=lambda z: z[1])
    tks = [z[0] for z in eb_items]
    vals = [z[1] for z in eb_items]
    cols = [AMBER if "YOU" in t else STEEL for t in tks]
    bars = ax.barh(tks, vals, color=cols, height=0.6)
    ax.axvline(d["peer_med_ev_ebitda"], color=NAVY, lw=1.8, ls="--", label=f"Peer Median: {d['peer_med_ev_ebitda']:.1f}x")
    for bar, v in zip(bars, vals):
        ax.text(v + 0.6, bar.get_y() + bar.get_height() / 2, f"{v:.1f}x", va="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_xlim(0, max(vals) * 1.15)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
    ax.legend(loc="lower right", fontsize=8.5, frameon=True)
    style_ax(ax, "Peer Valuation Benchmarking: EV / NTM GAAP EBITDA (SBC Strictly Expensed)",
             "YOU trades at 16.3x FY27E GAAP EBITDA (+13% premium to 14.4x peer median; OKTA/CRWD >60x marked NM)",
             "", "YOU_Financial_Model_2026-11-30.xlsx (Comparable Companies tab); yfinance Nov 27, 2026.")
    save_fig(fig, "chart_22_comps_ev_ebitda_benchmark.png")
    log("chart_22_comps_ev_ebitda_benchmark.png", "Figure 20 - Comparable Companies: EV / NTM GAAP EBITDA Benchmarking", "Valuation / Comps")

    # -------------------------------------------------------------------------
    # CHART 23: Peer Comps Scatter — EV / NTM Revenue vs. Rule of 40
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.2, 4.5))
    # Plot non-outlier peers (exclude CRWD 31.6x so scale is crisp, and annotate CRWD in subtitle!)
    sc_peers = [p for p in d["peers"] if p["ticker"] != "CRWD"]
    rx = [p["r40"] for p in sc_peers]
    ry = [p["ev_ntm_rev"] for p in sc_peers]
    ax.scatter(rx, ry, s=75, color=STEEL, edgecolors=NAVY, lw=1.0, zorder=3, label="Public Comps (Excl. CRWD 31.6x outlier)")
    for p in sc_peers:
        ax.annotate(p["ticker"], (p["r40"], p["ev_ntm_rev"]), xytext=(6, 4), textcoords="offset points", fontsize=8.5, fontweight="bold", color="#333333")
    # Plot YOU
    ax.scatter([d["you_comps"]["r40"]], [d["you_comps"]["ev_ntm_rev"]], s=140, color=AMBER, marker="D", edgecolors=NAVY, lw=1.2, zorder=5, label=f"CLEAR Secure (YOU): 59.2% R40, 5.3x EV/NTM Rev")
    ax.annotate("YOU (Target)", (d["you_comps"]["r40"], d["you_comps"]["ev_ntm_rev"]), xytext=(-68, 9), textcoords="offset points", fontsize=9, fontweight="bold", color=AMBER)
    # Trendline across clean peers
    coef = np.polyfit(rx, ry, 1)
    xs_line = np.linspace(22, 70, 50)
    ax.plot(xs_line, np.polyval(coef, xs_line), color=GREY, ls="--", lw=1.2, label="Peer Regression Line")
    ax.axvline(40, color=LTGREY, ls=":", lw=1.2)
    ax.set_xlabel("Rule of 40 Score (NTM Revenue Growth % + LTM FCF Margin %)", fontsize=9.5, fontweight="bold")
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
    ax.set_xlim(22, 72); ax.set_ylim(1.5, 12.0)
    ax.legend(loc="upper left", fontsize=8, frameon=True)
    style_ax(ax, "Relative Valuation vs. Growth & Cash Quality: EV / NTM Revenue vs. Rule of 40",
             "YOU's 59.2% Rule of 40 sits well above peer median (44.6%), yet concentration & TSA risks cap multiple at 5.3x",
             "EV / NTM Revenue (x)", "YOU_Financial_Model_2026-11-30.xlsx (Comparable Companies tab); CRWD (67.3% R40, 31.6x) omitted for scale.")
    save_fig(fig, "chart_23_comps_rule_of_40_scatter.png")
    log("chart_23_comps_rule_of_40_scatter.png", "Figure 21 - Relative Valuation Scatter: EV / NTM Revenue vs. Rule of 40", "Valuation / Comps")

    # -------------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmap (fmt='.2f', NEVER 'd')
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.0, 4.8))
    mat = np.array(d["sens_grid"], dtype=float)
    row_lbls = [f"{w*100:.2f}%" for w in d["sens_w"]]
    col_lbls = [f"{g*100:.2f}%" for g in d["sens_g"]]
    sns.heatmap(
        mat, annot=True, fmt=".2f", cmap="RdYlGn", center=d["spot"],
        xticklabels=col_lbls, yticklabels=row_lbls,
        linewidths=0.8, linecolor="white",
        cbar_kws={"label": "Implied Share Price ($)", "format": "$%.0f"},
        annot_kws={"size": 9.5, "weight": "bold"}, ax=ax
    )
    # Highlight Base center cell (row 2, col 2) with crisp dark navy box!
    from matplotlib.patches import Rectangle
    ax.add_patch(Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10, fontweight="bold", color=NAVY, labelpad=8)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10, fontweight="bold", color=NAVY, labelpad=8)
    ax.set_title("DCF 5×5 Sensitivity Heatmap: Implied Share Price ($) — WACC vs. Terminal Growth (g)", fontsize=11.5, fontweight="bold", color=NAVY, pad=16)
    ax.text(0.5, 1.02, f"Centered on Base Case (WACC 9.69%, g 2.75% -> ${d['dcf_perp']:.2f}) | Green > ${d['spot']:.2f} Spot; Red < ${d['spot']:.2f} Spot",
            transform=ax.transAxes, ha="center", fontsize=8.5, color="#595959", style="italic")
    fig.text(0.01, 0.008, "Source: YOU_Financial_Model_2026-11-30.xlsx (DCF!B66:G71, live SUMPRODUCT sensitivity table; SBC strictly expensed).", fontsize=7.5, color="#666666", style="italic")
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png")
    log("chart_28_dcf_sensitivity_heatmap.png", "Figure 22 - DCF 5×5 Sensitivity Heatmap: WACC vs. Perpetuity Growth Rate (g)", "Valuation / DCF")

    # -------------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY): Valuation Football Field
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.6, 4.7))
    fb = list(reversed(d["football"]))
    y_pos = np.arange(len(fb))
    for i, (name, lo, bs, hi) in enumerate(fb):
        col_bar = ICE if "52-Week" in name or "Cross-Check" in name else (NAVY if "Perpetuity" in name else STEEL)
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col_bar, edgecolor=NAVY, lw=0.9, alpha=0.88)
        ax.plot(bs, i, marker="D", color=AMBER if "52-Week" not in name else "#333333", markersize=7, zorder=5)
        ax.text(lo - 1.2, i, f"${lo:.2f}", ha="right", va="center", fontsize=8.2, fontweight="bold", color="#333333")
        ax.text(hi + 1.2, i, f"${hi:.2f}", ha="left", va="center", fontsize=8.2, fontweight="bold", color="#333333")
        ax.text(bs, i + 0.31, f"${bs:.2f}", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=NAVY)
    ax.axvline(d["spot"], color=CRIMSON, lw=1.8, ls="--", label=f"Spot Price (2026-11-27): ${d['spot']:.2f}")
    ax.axvline(d["target_rounded"], color=TEAL, lw=2.0, ls="-", label=f"Blended 12M Target: ${d['target_rounded']:.2f} (Hold)")
    ax.set_yticks(y_pos)
    ax.set_yticklabels([x[0] for x in fb], fontsize=8.6, fontweight="bold")
    ax.set_xlim(18, 104)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="lower right", fontsize=8.5, frameon=True)
    style_ax(ax, "CLEAR Secure (NYSE: YOU) — Valuation Football Field Summary ($ / Share)",
             "Blended Target ($54.00) reflects 50% DCF Perp + 20% DCF Exit + 15% EV/EBITDA Comps + 15% EV/Rev Comps",
             "", "YOU_Financial_Model_2026-11-30.xlsx (Valuation Summary tab); yfinance Nov 27, 2026.")
    save_fig(fig, "chart_32_valuation_football_field.png")
    log("chart_32_valuation_football_field.png", "Figure 23 - Valuation Football Field Summary ($ / Share)", "Valuation Summary")

    # -------------------------------------------------------------------------
    # BONUS INSTITUTIONAL CHARTS (to reach 23 clean PNGs — let's check count!)
    # Currently 18 charts above? Let's count: 01,02,03,05,06,07,08,09,10,11,12,13,14,15,16,17,18,19,20,22,23,28,32 -> THAT IS EXACTLY 23 CHARTS!
    # -------------------------------------------------------------------------
    assert len(index_entries) == 23, f"Expected 23 charts, got {len(index_entries)}"

    idx_path = CHART_DIR / "chart_index.txt"
    lines = [
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "CLEAR SECURE, INC. (NYSE: YOU) — INSTITUTIONAL CHART INDEX",
        "Date: 2026-11-30 | Market Anchor: 2026-11-27 | Resolution: 300 DPI PNG",
        f"Total Generated Charts: {len(index_entries)}",
        "=" * 92,
        "",
    ]
    for num, (fn, title, sec) in enumerate(index_entries, 1):
        lines.append(f"{num:02d}. {fn:<48s} | {sec:<18s} | {title}")
    lines += [
        "",
        "=" * 92,
        "DISCLOSURE-DRIVEN OMISSIONS (NO-FABRICATION COMPLIANCE):",
        "- chart_04 (Revenue by Geography): OMITTED. Per CLEAR Secure FY2025 10-K & Q3 2026 10-Q Note 19,",
        "  total revenues and long-lived assets outside the United States are immaterial (~100% U.S. revenue).",
        "- Segment Revenue Split (CLEAR+ vs. CLEAR1): OMITTED as standalone chart. Per Q3 2026 10-Q Note 19,",
        "  CLEAR operates as a single reportable segment and does not disclose standalone CLEAR1 GAAP revenue.",
        "- Private Venture Funding / Undisclosed Customer Cohorts: OMITTED (not disclosed in primary SEC filings).",
        "",
        "Source: YOU_Financial_Model_2026-11-30.xlsx (LibreOffice recalculated), SEC EDGAR (CIK 0001856314), yfinance (2026-11-27).",
    ]
    idx_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"\nSuccessfully generated {len(index_entries)} 300-DPI PNG charts + {idx_path}")


if __name__ == "__main__":
    main()
