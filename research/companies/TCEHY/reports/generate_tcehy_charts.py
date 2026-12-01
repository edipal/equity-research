"""Generate 20 institutional 300 DPI charts for Tencent Holdings Limited (TCEHY / 0700.HK)."""

from __future__ import annotations

import json
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.dates as mdates
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import numpy as np
import openpyxl
import pandas as pd

# Institutional color palette (Navy / Steel / Teal / Amber / Coral / Slate)
NAVY = "#1F4E79"
STEEL = "#2E75B6"
LIGHT_BLUE = "#5B9BD5"
PALE_BLUE = "#9DC3E6"
TEAL = "#1B7F79"
AMBER = "#D97706"
CORAL = "#C0392B"
SLATE = "#4A5568"
GREY = "#8C96A0"
BG_LIGHT = "#F8FAFC"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["DejaVu Sans", "Arial", "Helvetica"],
    "axes.edgecolor": "#CBD5E1",
    "axes.linewidth": 0.8,
    "grid.color": "#E2E8F0",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "savefig.dpi": 300,
    "savefig.bbox": "tight",
    "savefig.pad_inches": 0.18,
    "text.parse_math": False,
})

ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/TCEHY")
MODEL_PATH = ROOT / "models" / "TCEHY_Financial_Model_2026-11-30.xlsx"
SNAP_PATH = ROOT / "data" / "model_snapshot.json"
OUT_DIR = ROOT / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)


def add_header_footer(fig, ax, title: str, subtitle: str, source: str):
    fig.suptitle(title, x=0.04, y=0.99, ha="left", fontsize=13.0, fontweight="bold", color=NAVY)
    fig.text(0.04, 0.912, subtitle, ha="left", fontsize=9.0, color=SLATE, style="italic")
    fig.text(0.04, 0.01, f"Source: {source}", ha="left", fontsize=7.6, color=GREY)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)


def main():
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    snap = json.loads(SNAP_PATH.read_text())
    base = snap["base"]
    bear = snap["bear"]
    bull = snap["bull"]

    ws_r = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_d = wb["DCF"]
    ws_c = wb["Comparable Companies"]

    # Annual columns on REV/IS/BS: B=2(FY22A), C=3(FY23A), D=4(FY24A), E=5(FY25A), G=7(FY26E)..K=11(FY30E)
    ann_cols = [2, 3, 4, 5, 7, 8, 9, 10, 11]
    years = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    x = np.arange(len(years))

    def row_vals(ws, r, cols=ann_cols, scale=1.0):
        return np.array([(ws.cell(r, c).value or 0.0) / scale for c in cols], dtype=float)

    cf_cols = list(range(2, 11))  # B=FY22A .. J=FY30E

    # -------------------------------------------------------------------------
    # CHART 01: 24-Month Indexed Stock Performance (TCEHY vs S&P 500, HSI, KWEB)
    # -------------------------------------------------------------------------
    def load_close(fname):
        df = pd.read_csv(ROOT / "data" / fname)
        dcol = df.columns[0]
        df[dcol] = pd.to_datetime(df[dcol], utc=True).dt.tz_localize(None)
        df = df.set_index(dcol)["Close"].dropna()
        return df

    s_tcehy = load_close("hist_TCEHY.csv")
    s_gspc = load_close("hist_GSPC.csv")
    s_hsi = load_close("hist_HSI.csv")
    s_kweb = load_close("hist_KWEB.csv")

    df_px = pd.DataFrame({"TCEHY": s_tcehy, "S&P 500": s_gspc, "Hang Seng": s_hsi, "KWEB": s_kweb}).ffill().dropna()
    cutoff = pd.Timestamp("2024-11-27")
    df_24 = df_px[df_px.index >= cutoff]
    df_idx = df_24 / df_24.iloc[0] * 100.0

    fig, ax = plt.subplots(figsize=(8.6, 4.4))
    ax.plot(df_idx.index, df_idx["TCEHY"], color=NAVY, lw=2.4, label=f"Tencent ADR (TCEHY): {df_idx['TCEHY'].iloc[-1]-100:+.1f}%")
    ax.plot(df_idx.index, df_idx["S&P 500"], color=TEAL, lw=1.6, ls="--", label=f"S&P 500 (^GSPC): {df_idx['S&P 500'].iloc[-1]-100:+.1f}%")
    ax.plot(df_idx.index, df_idx["Hang Seng"], color=AMBER, lw=1.6, ls="-.", label=f"Hang Seng (^HSI): {df_idx['Hang Seng'].iloc[-1]-100:+.1f}%")
    ax.plot(df_idx.index, df_idx["KWEB"], color=CORAL, lw=1.5, ls=":", label=f"China Internet (KWEB): {df_idx['KWEB'].iloc[-1]-100:+.1f}%")
    ax.axhline(100, color=GREY, lw=0.8, ls="-")

    # Annotate 52W High and 3Q26 AI CapEx selloff with clean spacing
    peak_dt = df_idx["TCEHY"].idxmax()
    peak_val = df_idx["TCEHY"].max()
    ax.annotate(f"52W High: $82.47 ({peak_dt.strftime('%b %y')})",
                xy=(peak_dt, peak_val), xytext=(peak_dt - pd.Timedelta(days=20), peak_val + 8),
                arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.0), fontsize=7.8, fontweight="bold", color=NAVY)
    last_dt = df_idx.index[-1]
    last_val = df_idx["TCEHY"].iloc[-1]
    ax.scatter([last_dt], [last_val], color=CORAL, s=45, zorder=5)
    ax.annotate("Current: $45.29\n(-45.1% off high)", xy=(last_dt, last_val),
                xytext=(last_dt - pd.Timedelta(days=260), 67),
                arrowprops=dict(arrowstyle="->", color=CORAL, lw=1.1), fontsize=7.8, fontweight="bold", color=CORAL,
                bbox=dict(boxstyle="round,pad=0.25", fc="#FEF2F2", ec=CORAL, lw=0.8))

    ax.set_ylabel("Indexed Return (Nov 2024 = 100)", fontsize=9.0, color=SLATE)
    ax.set_ylim(60, 195)
    ax.set_xlim(df_idx.index[0] - pd.Timedelta(days=10), df_idx.index[-1] + pd.Timedelta(days=25))
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.grid(True, axis="y")
    ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor="#E2E8F0", fontsize=7.6, ncol=2)
    add_header_footer(fig, ax,
                      "Tencent (TCEHY) 24-Month Relative Performance",
                      "Indexed Return (Nov 27, 2024 = 100) vs. S&P 500, Hang Seng & KWEB through Nov 27, 2026",
                      "Yahoo Finance (yfinance) daily closes through 2026-11-27. TCEHY = $45.29; 0700.HK = HK$352.00.")
    plt.subplots_adjust(top=0.83, bottom=0.14)
    fig.savefig(OUT_DIR / "chart_01_stock_performance.png")
    plt.close(fig)

    # -------------------------------------------------------------------------
    # CHART 02: Total Revenue & YoY Growth (FY22A - FY30E)
    # -------------------------------------------------------------------------
    rev = row_vals(ws_r, 14, scale=1000.0)
    rev_g = np.array([np.nan] + [(rev[i] / rev[i - 1] - 1) * 100 for i in range(1, len(rev))])

    fig, ax1 = plt.subplots(figsize=(8.6, 4.5))
    colors = [NAVY if i < 4 else STEEL for i in range(len(years))]
    bars = ax1.bar(x, rev, width=0.58, color=colors, edgecolor="white", zorder=3)
    for idx_b, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 18, f"{rev[idx_b]:,.0f}", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.axvline(3.5, color=GREY, ls="--", lw=1.0)
    ax1.text(3.58, max(rev) * 0.96, "Forecast →", fontsize=8.2, color=SLATE, style="italic")
    ax1.set_xticks(x); ax1.set_xticklabels(years, fontsize=9)
    ax1.set_ylabel("Total Revenue (RMB Billions)", fontsize=9.5, color=NAVY)
    ax1.set_ylim(0, max(rev) * 1.18)
    ax1.grid(True, axis="y")

    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_g[1:], color=AMBER, marker="o", lw=2.2, ms=6, label="YoY Growth (%)", zorder=5)
    for i in range(1, len(years)):
        ax2.text(x[i], rev_g[i] + 0.9, f"{rev_g[i]:.1f}%", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=AMBER)
    ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=9.5, color=AMBER)
    ax2.set_ylim(0, 22)
    ax2.spines["top"].set_visible(False)

    add_header_footer(fig, ax1,
                      "Consolidated Revenue Trajectory & YoY Growth (FY2022A–FY2030E)",
                      "Base Case Projection: +9.3% FY25A–FY30E Revenue CAGR Driven by Marketing Services & AI Cloud Inflection",
                      "Tencent Holdings Audited Annual Reports (FY22–FY25); 3Q2026 Release; Analyst Base Case Estimates [ASSUMPTION].")
    plt.subplots_adjust(top=0.86, bottom=0.14)
    fig.savefig(OUT_DIR / "chart_02_revenue_growth.png")
    plt.close(fig)

    # -------------------------------------------------------------------------
    # CHART 03 (CORE PRIORITY): Revenue Breakdown by Segment (Stacked Area)
    # -------------------------------------------------------------------------
    vas = row_vals(ws_r, 10, scale=1000.0)
    mkt = row_vals(ws_r, 11, scale=1000.0)
    fbs = row_vals(ws_r, 12, scale=1000.0)
    oth = row_vals(ws_r, 13, scale=1000.0)

    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    ax.stackplot(x, vas, fbs, mkt, oth,
                 labels=["Value-Added Services (VAS)", "FinTech & Business Services (FBS)", "Marketing Services (Online Ads)", "Others"],
                 colors=[NAVY, TEAL, AMBER, GREY], alpha=0.90)
    ax.axvline(3, color="white", ls="--", lw=1.4)
    ax.text(3.08, 1080, "Forecast →", fontsize=8.5, color=SLATE, fontweight="bold")
    # Annotate FY25A & FY30E mix shares
    ax.annotate(f"FY25A: RMB {rev[3]:,.0f}B\nVAS 49% | FBS 31% | Ads 19%", xy=(3, rev[3]), xytext=(1.2, 920),
                arrowprops=dict(arrowstyle="->", color=NAVY), fontsize=8.2, fontweight="bold", color=NAVY,
                bbox=dict(boxstyle="round,pad=0.3", fc="white", ec="#CBD5E1"))
    ax.annotate(f"FY30E: RMB {rev[-1]:,.0f}B\nVAS 41% | FBS 34% | Ads 25%", xy=(8, rev[-1]), xytext=(5.5, 1190),
                arrowprops=dict(arrowstyle="->", color=NAVY), fontsize=8.2, fontweight="bold", color=NAVY,
                bbox=dict(boxstyle="round,pad=0.3", fc="white", ec="#CBD5E1"))
    ax.set_xticks(x); ax.set_xticklabels(years, fontsize=9)
    ax.set_ylabel("Consolidated Revenue (RMB Billions)", fontsize=9.5, color=SLATE)
    ax.set_ylim(0, 1340)
    ax.grid(True, axis="y")
    ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor="#E2E8F0", fontsize=8.5)
    add_header_footer(fig, ax,
                      "Revenue Mix by Operating Segment (FY2022A–FY2030E)",
                      "High-Margin Marketing Services Expands from 14.9% (FY22A) to 24.7% (FY30E); FBS Cloud Drives 33.8% Share",
                      "Tencent Holdings Audited HKEX Filings (FY22A–FY25A); Model 'Revenue Model' Tab [ASSUMPTION].")
    plt.subplots_adjust(top=0.86, bottom=0.14)
    fig.savefig(OUT_DIR / "chart_03_revenue_by_segment.png")
    plt.close(fig)

    # -------------------------------------------------------------------------
    # CHART 04 (CORE PRIORITY): Geographic Revenue Breakdown (Stacked Bar)
    # -------------------------------------------------------------------------
    geo_cn = row_vals(ws_r, 39, scale=1000.0)
    geo_intl = row_vals(ws_r, 40, scale=1000.0)
    intl_pct = geo_intl / (geo_cn + geo_intl) * 100.0

    fig, ax = plt.subplots(figsize=(8.6, 4.5))
    ax.bar(x, geo_cn, width=0.58, color=NAVY, label="Chinese Mainland Revenue")
    ax.bar(x, geo_intl, width=0.58, bottom=geo_cn, color=TEAL, label="International (Outside Chinese Mainland)")
    for i in range(len(years)):
        tot = geo_cn[i] + geo_intl[i]
        ax.text(x[i], tot + 16, f"{intl_pct[i]:.1f}% Intl", ha="center", va="bottom", fontsize=7.9, fontweight="bold", color=TEAL)
        ax.text(x[i], geo_cn[i] * 0.5, f"{geo_cn[i]:,.0f}B", ha="center", va="center", fontsize=7.8, color="white", fontweight="bold")
    ax.axvline(3.5, color=GREY, ls="--", lw=1.0)
    ax.set_xticks(x); ax.set_xticklabels(years, fontsize=9)
    ax.set_ylabel("Revenue (RMB Billions)", fontsize=9.5, color=SLATE)
    ax.set_ylim(0, max(geo_cn + geo_intl) * 1.17)
    ax.grid(True, axis="y")
    ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor="#E2E8F0", fontsize=8.8)
    add_header_footer(fig, ax,
                      "Geographic Revenue Mix: Chinese Mainland vs. International (FY2022A–FY2030E)",
                      "International Share Jumped to 11.9% in FY25A (+38.3% YoY) via Riot Games, Supercell & Overseas Cloud",
                      "Tencent FY2025 Annual Report Note 6(a) (p. 194, Audited IFRS); Model 'Revenue Model' Tab [ASSUMPTION].")
    plt.subplots_adjust(top=0.86, bottom=0.14)
    fig.savefig(OUT_DIR / "chart_04_revenue_by_geography.png")
    plt.close(fig)

    # -------------------------------------------------------------------------
    # CHART 05: VAS Sub-Segments (Domestic Games, Intl Games, Social Networks)
    # -------------------------------------------------------------------------
    dom_g = row_vals(ws_r, 7, scale=1000.0)
    intl_g = row_vals(ws_r, 8, scale=1000.0)
    soc = row_vals(ws_r, 9, scale=1000.0)

    fig, ax = plt.subplots(figsize=(8.6, 4.5))
    w = 0.26
    ax.bar(x - w, dom_g, width=w, color=NAVY, label="Domestic Games")
    ax.bar(x, soc, width=w, color=STEEL, label="Social Networks")
    ax.bar(x + w, intl_g, width=w, color=TEAL, label="International Games")
    for i in [0, 3, 4, 8]:
        ax.text(x[i] - w, dom_g[i] + 4, f"{dom_g[i]:.0f}", ha="center", va="bottom", fontsize=7.6, color=NAVY, fontweight="bold")
        ax.text(x[i] + w, intl_g[i] + 4, f"{intl_g[i]:.0f}", ha="center", va="bottom", fontsize=7.6, color=TEAL, fontweight="bold")
    ax.axvline(3.5, color=GREY, ls="--", lw=1.0)
    ax.set_xticks(x); ax.set_xticklabels(years, fontsize=9)
    ax.set_ylabel("Segment Revenue (RMB Billions)", fontsize=9.5, color=SLATE)
    ax.set_ylim(0, max(dom_g) * 1.18)
    ax.grid(True, axis="y")
    ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor="#E2E8F0", fontsize=8.8, ncol=3)
    add_header_footer(fig, ax,
                      "Value-Added Services (VAS) Sub-Segment Breakdown (FY2022A–FY2030E)",
                      "Evergreen Franchises (Delta Force, Honor of Kings, Riot/Supercell) Anchor Durable Mid-Single-Digit VAS Compounding",
                      "Tencent Audited HKEX Filings (FY22A–FY25A); 3Q2026 Results Release; Model 'Revenue Model' Tab [ASSUMPTION].")
    plt.subplots_adjust(top=0.86, bottom=0.14)
    fig.savefig(OUT_DIR / "chart_05_vas_subsegments.png")
    plt.close(fig)

    # -------------------------------------------------------------------------
    # CHART 06: Segment & Consolidated Gross Margin Evolution
    # -------------------------------------------------------------------------
    gm_tot = row_vals(ws_r, 32) * 100.0
    gm_vas = row_vals(ws_r, 33) * 100.0
    gm_mkt = row_vals(ws_r, 34) * 100.0
    gm_fbs = row_vals(ws_r, 35) * 100.0

    fig, ax = plt.subplots(figsize=(8.6, 4.5))
    ax.plot(x, gm_vas, color=NAVY, marker="s", lw=2.2, label="VAS Gross Margin")
    ax.plot(x, gm_tot, color=CORAL, marker="o", lw=2.6, label="Consolidated Gross Margin")
    ax.plot(x, gm_mkt, color=AMBER, marker="^", lw=2.0, ls="--", label="Marketing Services GM")
    ax.plot(x, gm_fbs, color=TEAL, marker="D", lw=2.0, ls="-.", label="FinTech & Business Services GM")
    for idx_pt in [0, 3, 5, 8]:
        ax.text(x[idx_pt], gm_tot[idx_pt] + 1.2, f"{gm_tot[idx_pt]:.1f}%", ha="center", fontsize=8.0, fontweight="bold", color=CORAL)
        ax.text(x[idx_pt], gm_vas[idx_pt] + 1.2, f"{gm_vas[idx_pt]:.1f}%", ha="center", fontsize=7.8, color=NAVY)
    ax.axvline(3.5, color=GREY, ls="--", lw=1.0)
    ax.set_xticks(x); ax.set_xticklabels(years, fontsize=9)
    ax.set_ylabel("Gross Margin (%)", fontsize=9.5, color=SLATE)
    ax.set_ylim(28, 72)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.grid(True, axis="y")
    ax.legend(loc="lower right", frameon=True, facecolor="white", edgecolor="#E2E8F0", fontsize=8.4, ncol=2)
    add_header_footer(fig, ax,
                      "Structural Gross Margin Expansion Across Operating Segments (FY2022A–FY2030E)",
                      "Consolidated GM Expanded +1,310 bps (FY22A–FY25A); Brief FY27E GPU Depreciation Dip Precedes 59.6% by FY30E",
                      "Tencent Holdings Audited HKEX Filings (FY22A–FY25A); Model 'Revenue Model' Tab [ASSUMPTION].")
    plt.subplots_adjust(top=0.86, bottom=0.14)
    fig.savefig(OUT_DIR / "chart_06_segment_gross_margins.png")
    plt.close(fig)

    # -------------------------------------------------------------------------
    # CHART 07: IFRS vs Non-IFRS Operating Margin & AI Drag Trough
    # -------------------------------------------------------------------------
    om_ifrs = row_vals(ws_is, 16) * 100.0
    om_non = row_vals(ws_is, 40) * 100.0
    ebitda_m = row_vals(ws_is, 36) * 100.0

    fig, ax = plt.subplots(figsize=(8.6, 4.5))
    ax.plot(x, ebitda_m, color=TEAL, marker="D", lw=2.1, ls="--", label="IFRS Operating EBITDA Margin (SBC Expensed)")
    ax.plot(x, om_non, color=STEEL, marker="s", lw=2.3, label="Non-IFRS Operating Margin")
    ax.plot(x, om_ifrs, color=NAVY, marker="o", lw=2.6, label="IFRS Operating Margin (EBIT, SBC Expensed)")
    ax.axvspan(3.7, 5.3, color="#FEF3C7", alpha=0.55, label="AI Investment & GPU Depreciation Trough (FY26–27E)")
    for i in range(len(years)):
        ax.text(x[i], om_ifrs[i] - 2.3, f"{om_ifrs[i]:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
        ax.text(x[i], ebitda_m[i] + 1.1, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=7.6, color=TEAL)
    ax.set_xticks(x); ax.set_xticklabels(years, fontsize=9)
    ax.set_ylabel("Margin (% of Revenue)", fontsize=9.5, color=SLATE)
    ax.set_ylim(14, 55)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.grid(True, axis="y")
    ax.legend(loc="lower right", frameon=True, facecolor="white", edgecolor="#E2E8F0", fontsize=8.2)
    add_header_footer(fig, ax,
                      "IFRS vs. Non-IFRS Operating & EBITDA Margin Trajectory (FY2022A–FY2030E)",
                      "IFRS Operating Margin Troughs at 30.2% in FY27E Before Inflecting to 36.3% by FY30E (3Q26 Ex-New AI OM = 40%)",
                      "Tencent Audited HKEX Filings (FY22A–FY25A); 3Q2026 Release; Model 'Income Statement' Tab [ASSUMPTION].")
    plt.subplots_adjust(top=0.86, bottom=0.14)
    fig.savefig(OUT_DIR / "chart_07_operating_margins_ifrs_nonifrs.png")
    plt.close(fig)

    # -------------------------------------------------------------------------
    # CHART 08: AI CapEx Supercycle vs CFO & FCF J-Curve (FY22A - FY30E)
    # -------------------------------------------------------------------------
    cfo = row_vals(ws_cf, 13, cols=cf_cols, scale=1000.0)
    capex = -row_vals(ws_cf, 16, cols=cf_cols, scale=1000.0)
    fcf = row_vals(ws_cf, 37, cols=cf_cols, scale=1000.0)

    fig, ax = plt.subplots(figsize=(8.6, 4.6))
    w = 0.27
    ax.bar(x - w, cfo, width=w, color=NAVY, label="Operating Cash Flow (CFO)")
    ax.bar(x, capex, width=w, color=CORAL, label="CapEx Paid (AI GPUs & Data Centers)")
    ax.bar(x + w, fcf, width=w, color=TEAL, label="Free Cash Flow (Tencent Def.)")
    ax.axhline(0, color=SLATE, lw=0.9)
    for i in [3, 4, 5, 6, 8]:
        ax.text(x[i], capex[i] + 8, f"{capex[i]:.0f}B", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=CORAL)
        yoff = fcf[i] + 8 if fcf[i] >= 0 else fcf[i] - 24
        ax.text(x[i] + w, yoff, f"{fcf[i]:.0f}B", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=TEAL)
    ax.annotate("Peak AI CapEx & ~RMB 86B\nCompute Prepayments Trough", xy=(4 + w, fcf[4]), xytext=(0.45, -78),
                arrowprops=dict(arrowstyle="->", color=CORAL, lw=1.2), fontsize=8.0, fontweight="bold", color=CORAL,
                bbox=dict(boxstyle="round,pad=0.3", fc="#FEF2F2", ec=CORAL))
    ax.set_xticks(x); ax.set_xticklabels(years, fontsize=9)
    ax.set_ylabel("RMB Billions", fontsize=9.5, color=SLATE)
    ax.set_ylim(-105, 610)
    ax.grid(True, axis="y")
    ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor="#E2E8F0", fontsize=8.4)
    add_header_footer(fig, ax,
                      "The AI CapEx Supercycle & Free Cash Flow J-Curve (FY2022A–FY2030E)",
                      "Cash CapEx Peaks at ~RMB 220B/yr in FY26–27E Before Normalizing; FCF Rebounds to RMB 282B (FY28E) & RMB 379B (FY30E)",
                      "Tencent Audited Cash Flow Statements (FY22A–FY25A); 3Q2026 Release; Model 'Cash Flow Statement' Tab [ASSUMPTION].")
    plt.subplots_adjust(top=0.86, bottom=0.14)
    fig.savefig(OUT_DIR / "chart_08_ai_capex_vs_cfo_fcf.png")
    plt.close(fig)

    # -------------------------------------------------------------------------
    # CHART 09: R&D, S&M & G&A Ex-R&D Intensity (% of Revenue)
    # -------------------------------------------------------------------------
    sm_pct = row_vals(ws_is, 11) / row_vals(ws_is, 7) * 100.0
    rd_pct = row_vals(ws_is, 13) / row_vals(ws_is, 7) * 100.0
    ga_ex_rd_pct = (row_vals(ws_is, 12) - row_vals(ws_is, 13)) / row_vals(ws_is, 7) * 100.0

    fig, ax = plt.subplots(figsize=(8.6, 4.4))
    ax.bar(x, rd_pct, width=0.55, color=NAVY, label="R&D Expense (% of Rev)")
    ax.bar(x, ga_ex_rd_pct, width=0.55, bottom=rd_pct, color=STEEL, label="G&A Ex-R&D (% of Rev)")
    ax.bar(x, sm_pct, width=0.55, bottom=rd_pct + ga_ex_rd_pct, color=AMBER, label="Selling & Marketing (% of Rev)")
    tot_opex = rd_pct + ga_ex_rd_pct + sm_pct
    for i in range(len(years)):
        ax.text(x[i], tot_opex[i] + 0.5, f"{tot_opex[i]:.1f}%", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=NAVY)
        ax.text(x[i], rd_pct[i] / 2, f"{rd_pct[i]:.1f}%", ha="center", va="center", fontsize=7.6, color="white", fontweight="bold")
    ax.axvline(3.5, color=GREY, ls="--", lw=1.0)
    ax.set_xticks(x); ax.set_xticklabels(years, fontsize=9)
    ax.set_ylabel("% of Consolidated Revenue", fontsize=9.5, color=SLATE)
    ax.set_ylim(0, 32)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.grid(True, axis="y")
    ax.legend(loc="upper right", frameon=True, facecolor="white", edgecolor="#E2E8F0", fontsize=8.4, ncol=3)
    add_header_footer(fig, ax,
                      "Operating Expense Intensity & AI R&D Investment Wave (FY2022A–FY2030E)",
                      "R&D Peaks at 14.0% of Revenue in FY27E (Hy4/WorkBuddy/Agentic AI) Before Operating Leverage Compresses OpEx to 23.3%",
                      "Tencent Audited HKEX Filings (FY22A–FY25A); 3Q2026 Release; Model 'Income Statement' Tab [ASSUMPTION].")
    plt.subplots_adjust(top=0.86, bottom=0.14)
    fig.savefig(OUT_DIR / "chart_09_rd_and_opex_intensity.png")
    plt.close(fig)

    # -------------------------------------------------------------------------
    # CHART 10: Operating EBITDA, IFRS Net Profit & Non-IFRS Net Profit
    # -------------------------------------------------------------------------
    ebitda = row_vals(ws_is, 35, scale=1000.0)
    ni_ifrs = row_vals(ws_is, 26, scale=1000.0)
    ni_non = row_vals(ws_is, 43, scale=1000.0)

    fig, ax = plt.subplots(figsize=(8.6, 4.5))
    w = 0.26
    ax.bar(x - w, ebitda, width=w, color=NAVY, label="IFRS Operating EBITDA (SBC Expensed)")
    ax.bar(x, ni_non, width=w, color=TEAL, label="Non-IFRS Net Profit Attributable")
    ax.bar(x + w, ni_ifrs, width=w, color=LIGHT_BLUE, label="IFRS Net Profit Attributable")
    for i in [0, 3, 5, 8]:
        ax.text(x[i] - w, ebitda[i] + 8, f"{ebitda[i]:.0f}", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=NAVY)
        ax.text(x[i], ni_non[i] + 8, f"{ni_non[i]:.0f}", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=TEAL)
    ax.axvline(3.5, color=GREY, ls="--", lw=1.0)
    ax.set_xticks(x); ax.set_xticklabels(years, fontsize=9)
    ax.set_ylabel("RMB Billions", fontsize=9.5, color=SLATE)
    ax.set_ylim(0, max(ebitda) * 1.18)
    ax.grid(True, axis="y")
    ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor="#E2E8F0", fontsize=8.4)
    add_header_footer(fig, ax,
                      "Profitability Scaling: IFRS EBITDA vs. IFRS & Non-IFRS Net Profit (FY2022A–FY2030E)",
                      "IFRS Operating EBITDA Expands at +13.0% FY25A–FY30E CAGR; Non-IFRS Net Profit Reaches RMB 415.3B by FY30E",
                      "Tencent Audited HKEX Filings (Note: FY22 IFRS NI included RMB 116B JD/Meituan distribution gains); Model [ASSUMPTION].")
    plt.subplots_adjust(top=0.86, bottom=0.14)
    fig.savefig(OUT_DIR / "chart_10_ebitda_and_net_profit.png")
    plt.close(fig)

    # -------------------------------------------------------------------------
    # CHART 11: Diluted Share Shrinkage vs Non-IFRS Diluted EPS (USD/ADR)
    # -------------------------------------------------------------------------
    shares = row_vals(ws_is, 29, scale=1000.0)  # Billions of shares
    eps_usd = row_vals(ws_is, 45)  # USD/ADR

    fig, ax1 = plt.subplots(figsize=(8.6, 4.4))
    ax1.bar(x, eps_usd, width=0.52, color=NAVY, label="Non-IFRS Diluted EPS (USD / ADR)")
    for i in range(len(years)):
        ax1.text(x[i], eps_usd[i] + 0.16, f"${eps_usd[i]:.2f}", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.set_xticks(x); ax1.set_xticklabels(years, fontsize=9)
    ax1.set_ylabel("Non-IFRS Diluted EPS (USD / TCEHY ADR)", fontsize=9.5, color=NAVY)
    ax1.set_ylim(0, 8.6)
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
    ax1.grid(True, axis="y")

    ax2 = ax1.twinx()
    ax2.plot(x, shares, color=CORAL, marker="o", lw=2.3, label="Weighted Avg. Diluted Shares (Billions)")
    for i in [0, 3, 5, 8]:
        ax2.text(x[i], shares[i] + 0.06, f"{shares[i]:.2f}B", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=CORAL)
    ax2.set_ylabel("Diluted Share Count (Billions)", fontsize=9.5, color=CORAL)
    ax2.set_ylim(8.0, 10.2)
    ax2.spines["top"].set_visible(False)

    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=True, facecolor="white", edgecolor="#E2E8F0", fontsize=8.5)
    add_header_footer(fig, ax1,
                      "Per-Share Earnings Compounding & Share Count Shrinkage (FY2022A–FY2030E)",
                      "Buyback-Driven Share Shrinkage (-11.8% FY22A–FY30E) Amplifies Non-IFRS EPS from $4.21 (FY25A) to $7.29 (FY30E)",
                      "Tencent Audited HKEX Filings; Model 'Income Statement' Tab at spot 6.6640 CNY/USD [ASSUMPTION].")
    plt.subplots_adjust(top=0.86, bottom=0.14)
    fig.savefig(OUT_DIR / "chart_11_eps_and_share_count.png")
    plt.close(fig)

    # -------------------------------------------------------------------------
    # CHART 12: Capital Return (Buybacks + Dividends) & Dividend Per Share (HKD)
    # -------------------------------------------------------------------------
    buybacks = -row_vals(ws_cf, 24, cols=cf_cols, scale=1000.0)
    dividends = -row_vals(ws_cf, 25, cols=cf_cols, scale=1000.0)
    tot_ret = buybacks + dividends

    fig, ax = plt.subplots(figsize=(8.6, 4.4))
    ax.bar(x, dividends, width=0.56, color=TEAL, label="Cash Dividends Paid (Shareholders + NCI)")
    ax.bar(x, buybacks, width=0.56, bottom=dividends, color=NAVY, label="Share Repurchases Paid")
    for i in range(len(years)):
        ax.text(x[i], tot_ret[i] + 3.5, f"{tot_ret[i]:.0f}B", ha="center", va="bottom", fontsize=8.1, fontweight="bold", color=NAVY)
    ax.axvline(3.5, color=GREY, ls="--", lw=1.0)
    ax.annotate("FY26–27E Buybacks Moderated\nto Fund AI Compute; Re-Accelerate FY28E+",
                xy=(4, tot_ret[4]), xytext=(2.1, 165),
                arrowprops=dict(arrowstyle="->", color=AMBER, lw=1.2), fontsize=8.1, fontweight="bold", color=AMBER,
                bbox=dict(boxstyle="round,pad=0.3", fc="#FFFBEB", ec=AMBER))
    ax.set_xticks(x); ax.set_xticklabels(years, fontsize=9)
    ax.set_ylabel("Capital Returned (RMB Billions)", fontsize=9.5, color=SLATE)
    ax.set_ylim(0, 210)
    ax.grid(True, axis="y")
    ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor="#E2E8F0", fontsize=8.6)
    add_header_footer(fig, ax,
                      "Shareholder Capital Returns: Buybacks & Rising Dividends (FY2022A–FY2030E)",
                      "Cash Dividends Grew +18% to HK$5.30/sh (FY25); Total Annual Returns Reach RMB 180B (~6.5% Yield) by FY30E",
                      "Tencent Audited Cash Flow Statements (FY22A–FY25A); 3Q2026 Release; Model 'Cash Flow Statement' Tab [ASSUMPTION].")
    plt.subplots_adjust(top=0.86, bottom=0.14)
    fig.savefig(OUT_DIR / "chart_12_capital_return_vs_prosus.png")
    plt.close(fig)

    # -------------------------------------------------------------------------
    # CHART 13: Balance Sheet Liquidity — Cash & Term Dep vs Gross Debt & Net Cash
    # -------------------------------------------------------------------------
    bs_cols_all = [2, 3, 4, 5, 6, 7, 8, 9, 10, 11]
    bs_labels = ["FY22A", "FY23A", "FY24A", "FY25A", "3Q26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    xb = np.arange(len(bs_labels))
    cash_td = row_vals(ws_bs, 47, cols=bs_cols_all, scale=1000.0)
    g_debt = row_vals(ws_bs, 46, cols=bs_cols_all, scale=1000.0)
    net_c = row_vals(ws_bs, 48, cols=bs_cols_all, scale=1000.0)

    fig, ax = plt.subplots(figsize=(8.8, 4.5))
    w = 0.34
    ax.bar(xb - w / 2, cash_td, width=w, color=TEAL, label="Cash & Term Deposits (Ex-FVPL Treasury)")
    ax.bar(xb + w / 2, g_debt, width=w, color=CORAL, alpha=0.85, label="Total Gross Debt (Borrowings + Notes)")
    ax.plot(xb, net_c, color=NAVY, marker="o", lw=2.4, label="Net Cash / (Net Debt) Trajectory", zorder=5)
    ax.axhline(0, color=SLATE, lw=0.9)
    for i in [3, 4, 6, 9]:
        off = 25 if net_c[i] >= 0 else -42
        ax.text(xb[i], net_c[i] + off, f"{net_c[i]:+.0f}B", ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
    ax.axvline(4.5, color=GREY, ls="--", lw=1.0)
    ax.set_xticks(xb); ax.set_xticklabels(bs_labels, fontsize=8.8)
    ax.set_ylabel("RMB Billions", fontsize=9.5, color=SLATE)
    ax.set_ylim(-110, 1050)
    ax.grid(True, axis="y")
    ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor="#E2E8F0", fontsize=8.4)
    add_header_footer(fig, ax,
                      "Balance Sheet Strength: Cash, Gross Debt & Net Cash Recovery (FY2022A–FY2030E)",
                      "Temporary 3Q26–FY26E Net Debt (-RMB 13.7B incl. Treasury) Quickly De-Levers to +RMB 518B Net Cash by FY30E",
                      "Tencent Audited Balance Sheets (FY22A–FY25A); 3Q2026 Balance Sheet; Model 'Balance Sheet' Tab [ASSUMPTION].")
    plt.subplots_adjust(top=0.86, bottom=0.14)
    fig.savefig(OUT_DIR / "chart_13_balance_sheet_net_cash.png")
    plt.close(fig)

    # -------------------------------------------------------------------------
    # CHART 14: Strategic Investment Portfolio Valuation & SOTP Discount Bridge
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.0, 4.3), gridspec_kw={"width_ratios": [1.05, 1.25]})
    # Left: Gross Portfolio Breakdown (3Q26A)
    cats = ["Listed Investees\n(Fair Value)", "Unlisted Investees\n(Carrying Value)", "Gross Portfolio\nTotal", "Net SOTP Value\n(30% Holdco Disc.)"]
    vals_rmb = [505.4, 397.2, 902.6, 631.8]
    vals_usd = [v / 6.6640 for v in vals_rmb]
    bcols = [NAVY, STEEL, SLATE, TEAL]
    bars = ax1.bar(range(4), vals_rmb, width=0.58, color=bcols)
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 18,
                 f"RMB {vals_rmb[i]:.1f}B\n(${vals_usd[i]:.1f}B)", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=bcols[i])
    ax1.set_xticks(range(4)); ax1.set_xticklabels(cats, fontsize=7.8)
    ax1.set_ylabel("RMB Billions (3Q2026A)", fontsize=9.0, color=SLATE)
    ax1.set_ylim(0, 1080)
    ax1.grid(True, axis="y")
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)
    ax1.set_title("3Q26A Strategic Portfolio Bridge", fontsize=10, fontweight="bold", color=NAVY, pad=8)

    # Right: Per-ADR Value Sensitivity to Holdco Discount (10% to 50%)
    discs = [10, 20, 30, 40, 50]
    per_adr = [(902.6 * (1 - d / 100.0) / 6.6640) / 9.1295 for d in discs]
    b2 = ax2.barh([f"{d}% Disc." for d in discs], per_adr, color=[LIGHT_BLUE, STEEL, TEAL, AMBER, CORAL], height=0.55)
    for i, b in enumerate(b2):
        lbl = f" ${per_adr[i]:.2f}/ADR" + (" (Base)" if discs[i] == 30 else (" (Bear)" if discs[i] == 40 else ""))
        ax2.text(b.get_width() + 0.15, b.get_y() + b.get_height() / 2, lbl, va="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax2.set_xlabel("Implied Portfolio Value per TCEHY ADR (USD)", fontsize=9.0, color=SLATE)
    ax2.set_xlim(0, 17.5)
    ax2.grid(True, axis="x")
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    ax2.set_title("Per-ADR Value vs. Holdco Discount", fontsize=10, fontweight="bold", color=NAVY, pad=8)

    fig.suptitle("Strategic Investment Portfolio: RMB 902.6B ($135.4B) Gross Value Cushion", x=0.04, y=0.98, ha="left", fontsize=13, fontweight="bold", color=NAVY)
    fig.text(0.04, 0.915, "Listed Fair Value (PDD, Sea, Spotify, Kuaishou, Snap) + Unlisted Book Value (Epic Games, AI/FinTech) = $10.39/ADR Net at 30% Disc.", ha="left", fontsize=8.8, color=SLATE, style="italic")
    fig.text(0.04, 0.01, "Source: Tencent 3Q2026 Results Release (2026-11-18); Model 'DCF' Tab (converted at 6.6640 CNY/USD & 9,129.5M diluted shares).", ha="left", fontsize=7.8, color=GREY)
    plt.subplots_adjust(top=0.81, bottom=0.14, wspace=0.28)
    fig.savefig(OUT_DIR / "chart_14_strategic_investment_portfolio.png")
    plt.close(fig)

    # -------------------------------------------------------------------------
    # CHART 15: Ecosystem Operating KPIs (Weixin MAU, QQ Mobile MAU, VAS Subs)
    # -------------------------------------------------------------------------
    wx_mau = row_vals(ws_r, 47)
    qq_mau = row_vals(ws_r, 48)
    vas_sub = row_vals(ws_r, 49)

    fig, ax1 = plt.subplots(figsize=(8.6, 4.4))
    ax1.plot(x, wx_mau, color=NAVY, marker="o", lw=2.5, label="Weixin & WeChat Combined MAU (Millions)")
    ax1.plot(x, qq_mau, color=STEEL, marker="s", lw=2.0, ls="--", label="QQ Mobile Device MAU (Millions)")
    for i in [0, 3, 4, 8]:
        ax1.text(x[i], wx_mau[i] + 28, f"{wx_mau[i]:,.0f}M", ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
        ax1.text(x[i], qq_mau[i] + 28, f"{qq_mau[i]:,.0f}M", ha="center", fontsize=7.8, color=STEEL)
    ax1.set_xticks(x); ax1.set_xticklabels(years, fontsize=9)
    ax1.set_ylabel("Monthly Active Users (Millions)", fontsize=9.5, color=NAVY)
    ax1.set_ylim(200, 1700)
    ax1.grid(True, axis="y")

    ax2 = ax1.twinx()
    ax2.bar(x, vas_sub, width=0.42, color=TEAL, alpha=0.35, label="Fee-Based VAS Subscriptions (Right Axis, M)")
    for i in [0, 3, 4, 8]:
        ax2.text(x[i], vas_sub[i] + 5, f"{vas_sub[i]:.0f}M", ha="center", fontsize=7.8, fontweight="bold", color=TEAL)
    ax2.set_ylabel("Fee-Based VAS Subscriptions (Millions)", fontsize=9.5, color=TEAL)
    ax2.set_ylim(0, 620)
    ax2.spines["top"].set_visible(False)

    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", edgecolor="#E2E8F0", fontsize=8.3)
    add_header_footer(fig, ax1,
                      "Weixin Super-App Reach & Ecosystem User KPIs (FY2022A–FY2030E)",
                      "Weixin/WeChat Reached 1,449M MAU in 3Q26 (+2% YoY) Providing Zero-CAC Distribution for Video Accounts & AI Agents",
                      "Tencent Audited Annual Reports (FY22–FY25); 3Q2026 Results Release (2026-11-18); Model Estimates [ASSUMPTION].")
    plt.subplots_adjust(top=0.86, bottom=0.14)
    fig.savefig(OUT_DIR / "chart_15_operating_kpis_weixin.png")
    plt.close(fig)

    # -------------------------------------------------------------------------
    # CHART 16: Bear / Base / Bull Scenario Comparison
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.0, 4.4), gridspec_kw={"width_ratios": [1.3, 1.0]})
    fy_f = ["FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    xf = np.arange(len(fy_f))
    # rev_fy22_30 indices: 3=FY25A, 5=FY26E, 6=FY27E, 7=FY28E, 8=FY29E, 9=FY30E
    idxs = [3, 5, 6, 7, 8, 9]
    r_bear = [bear["rev_fy22_30"][i] / 1000.0 for i in idxs]
    r_base = [base["rev_fy22_30"][i] / 1000.0 for i in idxs]
    r_bull = [bull["rev_fy22_30"][i] / 1000.0 for i in idxs]

    ax1.plot(xf, r_bull, color=TEAL, marker="^", lw=2.3, label=f"Bull Case (FY30E: {r_bull[-1]:,.0f}B)")
    ax1.plot(xf, r_base, color=NAVY, marker="o", lw=2.6, label=f"Base Case (FY30E: {r_base[-1]:,.0f}B)")
    ax1.plot(xf, r_bear, color=CORAL, marker="v", lw=2.2, ls="--", label=f"Bear Case (FY30E: {r_bear[-1]:,.0f}B)")
    ax1.fill_between(xf, r_bear, r_bull, color=PALE_BLUE, alpha=0.22)
    ax1.set_xticks(xf); ax1.set_xticklabels(fy_f, fontsize=8.8)
    ax1.set_ylabel("Consolidated Revenue (RMB Billions)", fontsize=9.2, color=SLATE)
    ax1.set_ylim(680, 1480)
    ax1.grid(True, axis="y")
    ax1.legend(loc="upper left", fontsize=8.0, frameon=True, facecolor="white", edgecolor="#E2E8F0")
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)
    ax1.set_title("Revenue Trajectory by Scenario", fontsize=10, fontweight="bold", color=NAVY)

    # Right: Blended Target Price Bear / Base / Bull vs Current
    sc_names = ["Bear Case\n(-7.3%)", "Base Case\n(+63.4%)", "Bull Case\n(+147.3%)"]
    sc_vals = [bear["target_rounded_usd"], base["target_rounded_usd"], bull["target_rounded_usd"]]
    sc_cols = [CORAL, NAVY, TEAL]
    b_sc = ax2.bar(range(3), sc_vals, width=0.55, color=sc_cols)
    ax2.axhline(base["current_price_usd"], color=AMBER, ls="--", lw=1.8, label=f"Current: ${base['current_price_usd']:.2f}")
    for i, b in enumerate(b_sc):
        ax2.text(b.get_x() + b.get_width() / 2, b.get_height() + 2.5, f"${sc_vals[i]:.0f}", ha="center", va="bottom", fontsize=9.5, fontweight="bold", color=sc_cols[i])
    ax2.set_xticks(range(3)); ax2.set_xticklabels(sc_names, fontsize=8.6)
    ax2.set_ylabel("Blended 12M Target (USD / ADR)", fontsize=9.2, color=SLATE)
    ax2.set_ylim(0, 130)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
    ax2.grid(True, axis="y")
    ax2.legend(loc="upper left", fontsize=8.2)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    ax2.set_title("Asymmetric Risk / Reward (~9:1)", fontsize=10, fontweight="bold", color=NAVY)

    fig.suptitle("Scenario Analysis: Bear ($42) / Base ($74) / Bull ($112) Outcomes", x=0.04, y=0.98, ha="left", fontsize=13, fontweight="bold", color=NAVY)
    fig.text(0.04, 0.915, "Dynamic 3-Scenario Financial Model Demonstrates Tight Bear Downside (-7.3%) vs. Substantial Base (+63.4%) & Bull (+147.3%) Upside", ha="left", fontsize=8.8, color=SLATE, style="italic")
    fig.text(0.04, 0.01, "Source: Model 'Scenarios' & 'Valuation Summary' Tabs (Case=1 Bear, Case=2 Base, Case=3 Bull; as of 2026-11-27 close).", ha="left", fontsize=7.8, color=GREY)
    plt.subplots_adjust(top=0.81, bottom=0.14, wspace=0.25)
    fig.savefig(OUT_DIR / "chart_16_scenario_comparison.png")
    plt.close(fig)

    # -------------------------------------------------------------------------
    # CHART 17: Peer Multiples — EV / LTM EBITDA (Highlighting TCEHY Consol vs Core)
    # -------------------------------------------------------------------------
    peer_rows = list(range(7, 16))
    p_names = [ws_c.cell(r, 1).value.split("(")[-1].replace(")", "") for r in peer_rows]
    p_ev_eb = [ws_c.cell(r, 15).value for r in peer_rows]
    p_pe = [ws_c.cell(r, 16).value for r in peer_rows]
    p_gr = [ws_c.cell(r, 10).value * 100.0 for r in peer_rows]
    p_tier = [ws_c.cell(r, 2).value for r in peer_rows]

    names_all = p_names + ["TCEHY\n(Consol)", "TCEHY\n(Core Ex-Inv)"]
    ev_eb_all = p_ev_eb + [ws_c["O24"].value, ws_c["O25"].value]
    order = np.argsort(ev_eb_all)
    names_s = [names_all[i] for i in order]
    vals_s = [ev_eb_all[i] for i in order]
    cols_s = []
    for n in names_s:
        if "Core" in n:
            cols_s.append(TEAL)
        elif "TCEHY" in n:
            cols_s.append(NAVY)
        elif n in ("BABA", "NTES", "PDD", "JD", "BIDU"):
            cols_s.append(LIGHT_BLUE)
        else:
            cols_s.append(GREY)

    fig, ax = plt.subplots(figsize=(8.8, 4.6))
    bars = ax.barh(range(len(names_s)), vals_s, color=cols_s, height=0.62)
    med_all = ws_c["O19"].value
    med_cn = ws_c["O22"].value
    ax.axvline(med_all, color=AMBER, ls="--", lw=1.6, label=f"All-9 Peer Median: {med_all:.2f}x")
    ax.axvline(med_cn, color=CORAL, ls=":", lw=1.6, label=f"China 5-Peer Median: {med_cn:.2f}x")
    for i, b in enumerate(bars):
        ax.text(b.get_width() + 0.25, b.get_y() + b.get_height() / 2, f"{vals_s[i]:.2f}x", va="center", fontsize=8.3,
                fontweight="bold" if "TCEHY" in names_s[i] else "normal", color=NAVY if "TCEHY" in names_s[i] else SLATE)
    ax.set_yticks(range(len(names_s))); ax.set_yticklabels(names_s, fontsize=8.6)
    ax.set_xlabel("Enterprise Value / LTM EBITDA (x)", fontsize=9.5, color=SLATE)
    ax.set_xlim(0, 21.0)
    ax.grid(True, axis="x")
    ax.legend(loc="lower right", frameon=True, facecolor="white", edgecolor="#E2E8F0", fontsize=8.5)
    add_header_footer(fig, ax,
                      "Comparable Companies: Enterprise Value / LTM EBITDA Benchmarking",
                      "Stripping Discounted Strategic Portfolio ($94.8B), Tencent Trades at Just 6.81x Core EV/EBITDA vs. 8.42x All-Peer Median",
                      "Yahoo Finance (2026-11-27); SEC 20-F/10-K & HKEX Filings; Model 'Comparable Companies' Tab.")
    plt.subplots_adjust(top=0.86, bottom=0.14)
    fig.savefig(OUT_DIR / "chart_17_peer_multiples_ev_ebitda.png")
    plt.close(fig)

    # -------------------------------------------------------------------------
    # CHART 18: Peer Valuation Scatter — LTM P/E vs. LTM Revenue Growth
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(8.6, 4.5))
    for i in range(len(p_names)):
        is_cn = "China" in p_tier[i]
        c = STEEL if is_cn else GREY
        mk = "s" if is_cn else "^"
        ax.scatter(p_gr[i], p_pe[i], color=c, marker=mk, s=95, zorder=4,
                   label="China Peers" if i == 0 else ("Global Peers" if i == 5 else None))
        dx, dy = 0.6, 0.5
        if p_names[i] == "BABA":
            dx, dy = -2.2, -1.6
        elif p_names[i] == "NTES":
            dx, dy = 0.7, 0.4
        elif p_names[i] == "META":
            dx, dy = -2.8, -1.6
        ax.text(p_gr[i] + dx, p_pe[i] + dy, f"{p_names[i]} ({p_pe[i]:.1f}x)", fontsize=8.1, color=SLATE)

    # Plot Tencent IFRS & Non-IFRS
    t_gr = ws_c["J24"].value * 100.0
    t_pe_ifrs = ws_c["P24"].value
    t_pe_non = ws_c["P25"].value
    ax.scatter(t_gr, t_pe_ifrs, color=NAVY, marker="*", s=260, zorder=6, label="Tencent (LTM IFRS P/E: 11.7x)")
    ax.scatter(t_gr, t_pe_non, color=TEAL, marker="D", s=110, zorder=6, label="Tencent (LTM Non-IFRS P/E: 10.3x)")
    ax.annotate(f"TCEHY IFRS: {t_pe_ifrs:.1f}x", xy=(t_gr, t_pe_ifrs), xytext=(t_gr + 1.8, t_pe_ifrs - 0.3),
                fontsize=8.5, fontweight="bold", color=NAVY)
    ax.annotate(f"TCEHY Non-IFRS: {t_pe_non:.1f}x", xy=(t_gr, t_pe_non), xytext=(t_gr + 1.8, t_pe_non - 1.3),
                fontsize=8.5, fontweight="bold", color=TEAL)

    ax.axhline(ws_c["P19"].value, color=AMBER, ls="--", lw=1.2, alpha=0.8)
    ax.text(21.5, ws_c["P19"].value + 0.4, f"All-Peer Median P/E: {ws_c['P19'].value:.1f}x", fontsize=8.0, color=AMBER, fontweight="bold")
    ax.set_xlabel("LTM Revenue Growth (%)", fontsize=9.5, color=SLATE)
    ax.set_ylabel("LTM Price / Earnings Multiple (x)", fontsize=9.5, color=SLATE)
    ax.set_xlim(-6, 31); ax.set_ylim(6, 31)
    ax.grid(True)
    ax.legend(loc="upper left", frameon=True, facecolor="white", edgecolor="#E2E8F0", fontsize=8.2)
    add_header_footer(fig, ax,
                      "Relative Valuation Map: LTM P/E Multiple vs. Revenue Growth",
                      "Tencent Trades at a 14%–24% P/E Discount Even to China Peers (13.6x Median) Despite Superior 56.5% Gross Margin",
                      "Yahoo Finance (2026-11-27); SEC 20-F/10-K & HKEX Filings; Model 'Comparable Companies' Tab.")
    plt.subplots_adjust(top=0.86, bottom=0.14)
    fig.savefig(OUT_DIR / "chart_18_peer_pe_vs_growth.png")
    plt.close(fig)

    # -------------------------------------------------------------------------
    # CHART 28 (CORE PRIORITY): 5x5 DCF Sensitivity Heatmap (WACC x Terminal g)
    # -------------------------------------------------------------------------
    grid_vals = np.array(base["sens_wacc_g"], dtype=float)
    wacc_ax = [f"{w:.2f}%" for w in base["sens_wacc_axes"]]
    g_ax = [f"{g:.2f}%" for g in base["sens_g_axes"]]

    fig, ax = plt.subplots(figsize=(8.2, 4.6))
    im = ax.imshow(grid_vals, cmap="YlGnBu", aspect="auto", vmin=58, vmax=112)
    cbar = fig.colorbar(im, ax=ax, fraction=0.04, pad=0.03)
    cbar.set_label("Implied USD / TCEHY ADR", fontsize=8.8, color=SLATE)

    for i in range(5):
        for j in range(5):
            val = grid_vals[i, j]
            is_c = (i == 2 and j == 2)
            txt_color = "white" if val >= 84 else "#0F172A"
            ax.text(j, i, f"${val:.2f}", ha="center", va="center",
                    fontsize=10.5 if is_c else 9.5, fontweight="bold" if is_c else "semibold", color=txt_color)
            if is_c:
                rect = plt.Rectangle((j - 0.5, i - 0.5), 1, 1, fill=False, edgecolor=AMBER, lw=2.8)
                ax.add_patch(rect)

    ax.set_xticks(range(5)); ax.set_xticklabels(g_ax, fontsize=9.2, fontweight="bold")
    ax.set_yticks(range(5)); ax.set_yticklabels(wacc_ax, fontsize=9.2, fontweight="bold")
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=9.8, fontweight="bold", color=NAVY, labelpad=8)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=9.8, fontweight="bold", color=NAVY, labelpad=8)
    fig.suptitle("DCF Valuation Sensitivity Matrix: WACC vs. Terminal Growth Rate (USD / ADR)", x=0.04, y=0.98, ha="left", fontsize=12.8, fontweight="bold", color=NAVY)
    fig.text(0.04, 0.918, "Base Case Center Cell = $79.57/ADR (9.51% WACC, 2.50% g) | Entire 5×5 Grid ($64.19–$107.17) Exceeds Current $45.29 by +42% to +137%", ha="left", fontsize=8.6, color=SLATE, style="italic")
    fig.text(0.04, 0.01, "Source: Model 'DCF' Tab Live SUMPRODUCT 5×5 Sensitivity Table (Center Check = 0.00; Spot FX 6.6640 CNY/USD).", ha="left", fontsize=7.8, color=GREY)
    plt.subplots_adjust(top=0.84, bottom=0.16)
    fig.savefig(OUT_DIR / "chart_28_dcf_sensitivity_heatmap.png")
    plt.close(fig)

    # -------------------------------------------------------------------------
    # CHART 32 (CORE PRIORITY): Valuation Football Field (USD per TCEHY ADR)
    # -------------------------------------------------------------------------
    ff = base["football_field"]
    methods = [
        "52-Week Trading Range\n(Nov 2025 – Nov 2026)",
        "Trading Comps: Fwd P/E\n(11.5x–17.5x FY27E Non-IFRS)",
        "SOTP Comps: Core EV/EBITDA\n(7.5x–11.0x + $94.8B Portfolio)",
        "DCF — Perpetuity Growth\n(±50bps WACC / ±50bps g)",
        "DCF — Exit Multiple Check\n(10.0x FY30E Op. EBITDA ±15%)",
        "Blended 12-Month Target\n(60% DCF / 40% Comps)",
    ]
    lows = [41.43, ff["fwd_pe"][0], ff["sotp_ebitda"][0], ff["dcf_perp"][0], ff["dcf_exit"][0], ff["blended"][0]]
    mids = [45.29, ff["fwd_pe"][1], ff["sotp_ebitda"][1], ff["dcf_perp"][1], ff["dcf_exit"][1], base["target_rounded_usd"]]
    highs = [82.47, ff["fwd_pe"][2], ff["sotp_ebitda"][2], ff["dcf_perp"][2], ff["dcf_exit"][2], ff["blended"][2]]
    bar_cols = [GREY, LIGHT_BLUE, STEEL, NAVY, TEAL, AMBER]

    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    y = np.arange(len(methods))
    for i in range(len(methods)):
        ax.barh(y[i], highs[i] - lows[i], left=lows[i], height=0.52, color=bar_cols[i], alpha=0.88, edgecolor="white")
        ax.scatter([mids[i]], [y[i]], color="white", edgecolor=NAVY, s=65, zorder=5, lw=1.6)
        ax.text(lows[i] - 1.2, y[i], f"${lows[i]:.2f}", ha="right", va="center", fontsize=8.2, fontweight="bold", color=SLATE)
        ax.text(highs[i] + 1.2, y[i], f"${highs[i]:.2f}", ha="left", va="center", fontsize=8.2, fontweight="bold", color=SLATE)
        if i > 0:
            ax.text(mids[i], y[i] + 0.31, f"${mids[i]:.2f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)

    ax.axvline(base["current_price_usd"], color=CORAL, ls="--", lw=2.0, label=f"Current Price: ${base['current_price_usd']:.2f} (HK$352)")
    ax.axvline(base["target_rounded_usd"], color=NAVY, ls="-.", lw=2.0, label=f"12M Target Price: ${base['target_rounded_usd']:.2f} (HK$580, +63.4%)")
    ax.set_yticks(y); ax.set_yticklabels(methods, fontsize=8.5, fontweight="bold")
    ax.set_xlabel("Implied Equity Value per TCEHY ADR (USD, 1:1 Ordinary Share Parity)", fontsize=9.5, color=SLATE)
    ax.set_xlim(28, 108)
    ax.set_ylim(-0.6, 5.85)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
    ax.grid(True, axis="x")
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.13), ncol=2, frameon=True, facecolor="white", edgecolor="#E2E8F0", fontsize=8.4)
    add_header_footer(fig, ax,
                      "Valuation Football Field: Implied Value per TCEHY ADR Across Methodologies",
                      "All Fundamental Methodologies Converge Between $65 and $82/ADR — Supporting Our $74.00 Blended 12-Month Price Target (+63.4%)",
                      "Model 'Valuation Summary', 'DCF' & 'Comparable Companies' Tabs; Yahoo Finance 52W Range (2026-11-27).")
    plt.subplots_adjust(top=0.77, bottom=0.14)
    fig.savefig(OUT_DIR / "chart_32_valuation_football_field.png")
    plt.close(fig)

    # Write chart_index.txt
    chart_manifest = [
        ("chart_01_stock_performance.png", "Figure 1", "24-Month Indexed Relative Stock Performance (TCEHY vs. S&P 500, HSI, KWEB)", "Yahoo Finance daily OHLCV through 2026-11-27"),
        ("chart_02_revenue_growth.png", "Figure 2", "Consolidated Revenue Trajectory & YoY Growth (FY2022A–FY2030E)", "Audited HKEX Filings & Model 'Revenue Model'"),
        ("chart_03_revenue_by_segment.png", "Figure 3 [CORE PRIORITY]", "Revenue Mix by Operating Segment — Stacked Area (VAS, FBS, Marketing, Others)", "Audited HKEX Filings & Model 'Revenue Model'"),
        ("chart_04_revenue_by_geography.png", "Figure 4 [CORE PRIORITY]", "Geographic Revenue Mix: Chinese Mainland vs. International (FY2022A–FY2030E)", "FY2025 Annual Report Note 6(a) & Model 'Revenue Model'"),
        ("chart_05_vas_subsegments.png", "Figure 5", "VAS Sub-Segment Breakdown (Domestic Games, International Games, Social Networks)", "Audited HKEX Filings & Model 'Revenue Model'"),
        ("chart_06_segment_gross_margins.png", "Figure 6", "Structural Gross Margin Expansion by Segment & Consolidated (FY2022A–FY2030E)", "Audited HKEX Filings & Model 'Revenue Model'"),
        ("chart_07_operating_margins_ifrs_nonifrs.png", "Figure 7", "IFRS vs. Non-IFRS Operating & EBITDA Margin Trajectory (AI Trough Highlighted)", "Audited HKEX Filings & Model 'Income Statement'"),
        ("chart_08_ai_capex_vs_cfo_fcf.png", "Figure 8", "AI CapEx Supercycle vs. CFO & Free Cash Flow J-Curve (FY2022A–FY2030E)", "Audited Cash Flows & Model 'Cash Flow Statement'"),
        ("chart_09_rd_and_opex_intensity.png", "Figure 9", "Operating Expense Intensity & AI R&D Investment Wave (% of Revenue)", "Audited HKEX Filings & Model 'Income Statement'"),
        ("chart_10_ebitda_and_net_profit.png", "Figure 10", "IFRS Operating EBITDA vs. IFRS & Non-IFRS Net Profit Attributable", "Audited HKEX Filings & Model 'Income Statement'"),
        ("chart_11_eps_and_share_count.png", "Figure 11", "Non-IFRS Diluted EPS (USD/ADR) & Diluted Share Shrinkage", "Audited HKEX Filings & Model 'Income Statement'"),
        ("chart_12_capital_return_vs_prosus.png", "Figure 12", "Shareholder Capital Returns: Share Buybacks & Cash Dividends (FY2022A–FY2030E)", "Audited Cash Flows & Model 'Cash Flow Statement'"),
        ("chart_13_balance_sheet_net_cash.png", "Figure 13", "Balance Sheet Liquidity: Cash & Term Deposits vs. Gross Debt & Net Cash", "Audited Balance Sheets, 3Q26A BS & Model 'Balance Sheet'"),
        ("chart_14_strategic_investment_portfolio.png", "Figure 14", "Strategic Investment Portfolio SOTP Bridge (RMB 902.6B Gross) & Holdco Discount", "3Q2026 Release (2026-11-18) & Model 'DCF'"),
        ("chart_15_operating_kpis_weixin.png", "Figure 15", "Weixin/WeChat Combined MAU, QQ Mobile MAU & Fee-Based VAS Subscriptions", "Audited Annual Reports & 3Q2026 Release"),
        ("chart_16_scenario_comparison.png", "Figure 16", "Scenario Comparison: Bear ($42) / Base ($74) / Bull ($112) Revenue & Target Price", "Model 'Scenarios' & 'Valuation Summary' (Cases 1/2/3)"),
        ("chart_17_peer_multiples_ev_ebitda.png", "Figure 17", "Comparable Companies: EV / LTM EBITDA (TCEHY Consolidated vs. Core Ex-Portfolio)", "Yahoo Finance (2026-11-27) & Model 'Comparable Companies'"),
        ("chart_18_peer_pe_vs_growth.png", "Figure 18", "Relative Valuation Map: LTM P/E Multiple vs. LTM Revenue Growth", "Yahoo Finance (2026-11-27) & Model 'Comparable Companies'"),
        ("chart_28_dcf_sensitivity_heatmap.png", "Figure 19 [CORE PRIORITY]", "5×5 DCF Valuation Sensitivity Heatmap (WACC × Terminal Growth g, USD/ADR)", "Model 'DCF' Live SUMPRODUCT Sensitivity Table"),
        ("chart_32_valuation_football_field.png", "Figure 20 [CORE PRIORITY]", "Valuation Football Field Across Methodologies ($45.29 Current vs. $74.00 Target)", "Model 'Valuation Summary', 'DCF' & 'Comparable Companies'"),
    ]
    lines = [
        "TENCENT HOLDINGS LIMITED (OTCMKTS: TCEHY | HKEX: 0700.HK) — CHART INDEX",
        "Report Date: 2026-11-30 | Market Close Anchor: 2026-11-27 | Total Charts: 20 (all 300 DPI PNG)",
        "Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "=" * 96,
        "",
    ]
    for fn, fig_no, desc, src in chart_manifest:
        lines.append(f"{fig_no:26s} | {fn:44s} | {desc}")
        lines.append(f"{'':26s} | Source: {src}")
        lines.append("")
    lines.extend([
        "=" * 96,
        "OMITTED NON-DISCLOSED METRICS (PER RESEARCH INTEGRITY POLICY):",
        "- Pure-play SaaS ARR/NDR/GRR cohort retention charts omitted (Tencent does not disclose SaaS ARR/NDR).",
        "- Individual game title exact revenue breakdown omitted (management discloses Domestic/Intl totals & evergreen qualitative milestones only).",
        "- Standalone WeChat Pay TPV exact RMB figures omitted (not disclosed in HKEX quarterly/annual filings).",
    ])
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n")
    print(f"Generated {len(chart_manifest)} charts at 300 DPI in {OUT_DIR} and wrote chart_index.txt")


if __name__ == "__main__":
    main()
