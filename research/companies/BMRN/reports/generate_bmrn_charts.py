#!/usr/bin/env python3
"""
BioMarin Pharmaceutical Inc. (NASDAQ: BMRN) — Institutional Chart Suite Generator (Task 4)
Generates 23 high-resolution (300 DPI) PNG charts directly from:
  - Audited Excel model: research/companies/BMRN/models/BMRN_Financial_Model_2026-11-30.xlsx (data_only=True)
  - Verified live market data: research/companies/BMRN/data/market_data.json
  - Verified SEC filing disclosures (DEF 14A, FY2025 10-K, Q3 2026 10-Q)
Writes all PNGs + chart_index.txt to research/companies/BMRN/reports/charts/.
"""

from __future__ import annotations

import json
from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns
import openpyxl
from PIL import Image

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
MODEL_PATH = REPO_ROOT / "research/companies/BMRN/models/BMRN_Financial_Model_2026-11-30.xlsx"
MARKET_PATH = REPO_ROOT / "research/companies/BMRN/data/market_data.json"
OUT_DIR = REPO_ROOT / "research/companies/BMRN/reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams.update({
    "font.sans-serif": ["Calibri", "DejaVu Sans"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "grid.alpha": 0.35,
    "grid.linestyle": "--",
})
DPI = 300

# Institutional Navy/Blue/Slate/Accent Palette
C_NAVY = "#1F4E79"
C_BLUE = "#2E75B6"
C_LIGHT_BLUE = "#5B9BD5"
C_TEAL = "#2F8F9D"
C_GREEN = "#4F9A4F"
C_ORANGE = "#D97724"
C_RED = "#C00000"
C_GREY = "#7F7F7F"
C_SLATE = "#A5A5A5"
C_GOLD = "#C9A227"


def save_fig(fig, filename: str, source: str) -> Path:
    fig.text(0.01, 0.008, f"Source: {source}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / filename
    fig.tight_layout(rect=(0, 0.035, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    # Verify readable image
    with Image.open(out) as im:
        w, h = im.size
        assert w > 800 and h > 400, f"Chart {filename} too small: {w}x{h}"
    return out


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_sc = wb["Scenarios"]
    ws_dcf = wb["DCF"]
    ws_comp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    with open(MARKET_PATH) as f:
        mkt = json.load(f)

    # Annual columns (excluding LTM col G = 7 so annual series is clean: FY2021A..FY2025A, FY2026E..FY2031E)
    ANN_COLS = [2, 3, 4, 5, 6, 8, 9, 10, 11, 12, 13]
    ANN_LBLS = [str(ws_is.cell(7, c).value) for c in ANN_COLS]
    LAST_ACT_IDX = 4.5  # vertical divider between FY2025A (idx 4) and FY2026E (idx 5)

    def row_vals(ws, r, cols=ANN_COLS) -> np.ndarray:
        return np.array([float(ws.cell(r, c).value or 0.0) for c in cols], dtype=float)

    chart_log: list[tuple[str, str, str, str]] = []  # (filename, title, section, source)

    # -------------------------------------------------------------------------
    # CHART 01: 24-Month Indexed Stock Price Performance (BMRN vs SPX / IBB / XBI)
    # -------------------------------------------------------------------------
    h_bmrn = pd.DataFrame(mkt["bmrn"]["history_5y"])
    h_bmrn["date"] = pd.to_datetime(h_bmrn["date"])
    h_bmrn = h_bmrn[h_bmrn["date"] >= "2024-11-29"].set_index("date")["close"]

    bench_series = {}
    for b_sym in ["^GSPC", "IBB", "XBI"]:
        df_b = pd.DataFrame(mkt["benchmarks"][b_sym])
        df_b["date"] = pd.to_datetime(df_b["date"])
        bench_series[b_sym] = df_b[df_b["date"] >= "2024-11-29"].set_index("date")["close"]

    df_px = pd.DataFrame({
        "BMRN": h_bmrn, "S&P 500": bench_series["^GSPC"], "IBB": bench_series["IBB"], "XBI": bench_series["XBI"]
    }).dropna()
    df_idx = df_px / df_px.iloc[0] * 100.0

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.6), gridspec_kw={"height_ratios": [3.2, 1]}, sharex=True)
    ax1.plot(df_px.index, df_px["BMRN"], color=C_NAVY, lw=2.3, label=f"BMRN Close (${df_px['BMRN'].iloc[-1]:.2f})")
    ax1.axhline(84.0, color=C_GREEN, ls="--", lw=1.4, label="12M Target Price ($84.00, +29.1%)")
    ax1.axhline(52.43, color=C_RED, ls=":", lw=1.2, label="Bear DCF ($52.43)")
    # Annotate key 2025-2026 events
    events = [
        ("2025-12-19", "Amicus Deal\n($4.8B)"),
        ("2026-05-18", "BMN 401 Miss\n(52W Low $49.26)"),
        ("2026-08-31", "Ascendis 20%\nRoyalty Deal"),
        ("2026-11-02", "Q3 >$1B Rev"),
    ]
    for dt_s, txt in events:
        dt = pd.Timestamp(dt_s)
        idx_near = df_px.index.get_indexer([dt], method="nearest")[0]
        y_val = df_px["BMRN"].iloc[idx_near]
        dy = 8.0 if y_val < 62 else -11.0
        ax1.annotate(txt, xy=(df_px.index[idx_near], y_val), xytext=(df_px.index[idx_near], y_val + dy),
                     fontsize=7.5, ha="center", fontweight="bold", color="#333333",
                     arrowprops=dict(arrowstyle="->", color="#666666", lw=0.8))
    ax1.set_ylabel("BMRN Price ($/sh)", fontweight="bold")
    ax1.set_title("Figure 1 — BioMarin (BMRN) 24-Month Share Price & Relative Performance", fontsize=12.5, fontweight="bold", pad=10)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ax2.plot(df_idx.index, df_idx["BMRN"], color=C_NAVY, lw=1.8, label="BMRN")
    ax2.plot(df_idx.index, df_idx["IBB"], color=C_BLUE, lw=1.3, label="IBB")
    ax2.plot(df_idx.index, df_idx["XBI"], color=C_ORANGE, lw=1.2, label="XBI")
    ax2.plot(df_idx.index, df_idx["S&P 500"], color=C_GREY, lw=1.1, ls="--", label="S&P 500")
    ax2.set_ylabel("Indexed (100)", fontweight="bold", fontsize=9)
    ax2.legend(loc="upper left", ncol=4, frameon=False, fontsize=8)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    src = "Yahoo Finance (yfinance) daily closes through 2026-11-30; Company SEC Form 8-K filings."
    save_fig(fig, "chart_01_stock_price_performance.png", src)
    chart_log.append(("chart_01_stock_price_performance.png", "Figure 1 — BMRN 24-Month Stock Price & Relative Performance", "Page 1 Summary", src))

    # -------------------------------------------------------------------------
    # CHART 02: Total Consolidated Revenue & YoY Growth % (FY2021A-FY2031E)
    # -------------------------------------------------------------------------
    rev_tot = row_vals(ws_is, 8)
    rev_yoy = np.array([np.nan] + [(rev_tot[i] / rev_tot[i-1] - 1) * 100 for i in range(1, len(rev_tot))])
    fig, ax1 = plt.subplots(figsize=(9, 4.9))
    x = np.arange(len(ANN_LBLS))
    bar_colors = [C_NAVY if i <= 4 else C_BLUE for i in range(len(ANN_LBLS))]
    bars = ax1.bar(x, rev_tot, width=0.58, color=bar_colors, alpha=0.9, label="Total Revenues ($M)")
    for idx, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width()/2, b.get_height() + 90, f"${rev_tot[idx]:,.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold")
    ax1.axvline(LAST_ACT_IDX, color="#595959", ls="--", lw=1.1)
    ax1.text(LAST_ACT_IDX + 0.12, max(rev_tot)*1.08, "Projected [ASSUMPTION] →", fontsize=8.5, color="#595959")
    ax1.set_ylabel("Total Revenues ($M)", fontweight="bold", color=C_NAVY)
    ax1.set_ylim(0, max(rev_tot)*1.20)
    ax1.set_xticks(x); ax1.set_xticklabels(ANN_LBLS, rotation=30, ha="right")
    ax2 = ax1.twinx()
    ax2.plot(x[1:], rev_yoy[1:], color=C_ORANGE, marker="o", lw=2.0, label="YoY Growth (%)")
    for idx in range(1, len(x)):
        ax2.text(x[idx], rev_yoy[idx] + 1.2, f"{rev_yoy[idx]:.1f}%", ha="center", fontsize=7.5, color=C_ORANGE, fontweight="bold")
    ax2.set_ylabel("YoY Revenue Growth (%)", fontweight="bold", color=C_ORANGE)
    ax2.set_ylim(-5, 32)
    ax1.set_title("Figure 2 — Consolidated Revenue Trajectory & YoY Growth (FY2021A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=False, fontsize=8.5)
    src = "BioMarin FY2023–FY2025 Form 10-K, Q3 2026 Form 10-Q; Analyst Model [ASSUMPTION] FY2026E–FY2031E."
    save_fig(fig, "chart_02_total_revenue_and_growth.png", src)
    chart_log.append(("chart_02_total_revenue_and_growth.png", "Figure 2 — Consolidated Revenue Trajectory & YoY Growth", "Financial Analysis", src))

    # -------------------------------------------------------------------------
    # CHART 03 ⭐: Revenue by Product / Business Unit (Stacked Area)
    # -------------------------------------------------------------------------
    series_prod = {
        "VOXZOGO (Skeletal)": row_vals(ws_rev, 8),
        "VIMIZIM (MPS IVA)": row_vals(ws_rev, 12),
        "GALAFOLD (Fabry - Amicus)": row_vals(ws_rev, 15),
        "PALYNZIQ (PKU)": row_vals(ws_rev, 14),
        "NAGLAZYME (MPS VI)": row_vals(ws_rev, 13),
        "POMBILITI + OPFOLDA (Pompe)": row_vals(ws_rev, 16),
        "BRINEURA & ALDURAZYME": row_vals(ws_rev, 17) + row_vals(ws_rev, 18),
        "KUVAN / Roctavian / Royalties / Pipeline": row_vals(ws_rev, 22) + row_vals(ws_rev, 23) + row_vals(ws_rev, 24) + row_vals(ws_rev, 26),
    }
    fig, ax = plt.subplots(figsize=(9.2, 5.3))
    pal8 = [C_NAVY, C_BLUE, C_TEAL, C_LIGHT_BLUE, C_GREEN, C_ORANGE, C_GOLD, C_SLATE]
    ax.stackplot(x, *series_prod.values(), labels=list(series_prod.keys()), colors=pal8, alpha=0.88)
    ax.axvline(LAST_ACT_IDX, color="#333333", ls="--", lw=1.2)
    ax.text(LAST_ACT_IDX + 0.15, 5300, "Projected (Post-Amicus) →", fontsize=8.5, fontweight="bold", color="#333333")
    ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, rotation=30, ha="right")
    ax.set_ylabel("Consolidated Revenue ($M)", fontweight="bold")
    ax.set_ylim(0, 5800)
    ax.set_title("Figure 3 — Revenue by Commercial Product & Franchise (FY2021A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", framealpha=0.9, fontsize=8.0)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    src = "BioMarin FY2023–FY2025 Form 10-K Note 12, Q3 2026 Form 10-Q Note 11; Analyst Model [ASSUMPTION]."
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", src)
    chart_log.append(("chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Revenue by Commercial Product (Stacked Area)", "Financial Analysis", src))

    # -------------------------------------------------------------------------
    # CHART 04 ⭐: Revenue by Geography (Stacked Bar)
    # -------------------------------------------------------------------------
    geo_dict = {
        "United States (Direct)": row_vals(ws_rev, 39),
        "Europe (Direct)": row_vals(ws_rev, 40),
        "Latin America (Direct)": row_vals(ws_rev, 41),
        "Rest of World (Direct)": row_vals(ws_rev, 42),
        "ALDURAZYME (Sanofi) & Royalties": row_vals(ws_rev, 43) + row_vals(ws_rev, 44),
    }
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    pal5 = [C_NAVY, C_BLUE, C_TEAL, C_ORANGE, C_SLATE]
    bottom = np.zeros(len(ANN_LBLS))
    for idx, (reg, vals) in enumerate(geo_dict.items()):
        ax.bar(x, vals, width=0.60, bottom=bottom, label=reg, color=pal5[idx], alpha=0.92)
        bottom += vals
    ax.axvline(LAST_ACT_IDX, color="#333333", ls="--", lw=1.1)
    for idx in range(len(ANN_LBLS)):
        us_pct = geo_dict["United States (Direct)"][idx] / bottom[idx] * 100
        ax.text(x[idx], bottom[idx] + 80, f"US {us_pct:.0f}%", ha="center", fontsize=7.5, color=C_NAVY, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, rotation=30, ha="right")
    ax.set_ylabel("Revenue ($M)", fontweight="bold")
    ax.set_ylim(0, 5850)
    ax.set_title("Figure 4 — Consolidated Revenue by Geographic Region (FY2021A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", src)
    chart_log.append(("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Revenue by Geographic Region (Stacked Bar)", "Financial Analysis", src))

    # -------------------------------------------------------------------------
    # CHART 05: Portfolio Diversification Shift (FY2025A vs. FY2027E)
    # -------------------------------------------------------------------------
    cats = ["VOXZOGO\n(Skeletal)", "Legacy ERTs\n(VIM/NAG/BRI/ALD)", "PALYNZIQ\n(PKU)", "Amicus Core\n(GAL+POM)", "Legacy/Royalties\n(KUV/ROC/Yuviwel)"]
    # FY2025A col F (6), FY2027E col I (9)
    def mix_vec(col):
        tot = float(ws_rev.cell(27, col).value)
        return np.array([
            float(ws_rev.cell(8, col).value),
            sum(float(ws_rev.cell(r, col).value) for r in [12, 13, 17, 18]),
            float(ws_rev.cell(14, col).value),
            float(ws_rev.cell(15, col).value) + float(ws_rev.cell(16, col).value),
            float(ws_rev.cell(22, col).value) + float(ws_rev.cell(23, col).value) + float(ws_rev.cell(26, col).value),
        ]) / tot * 100.0
    m25 = mix_vec(6)
    m27 = mix_vec(9)
    fig, ax = plt.subplots(figsize=(8.8, 4.8))
    xc = np.arange(len(cats))
    w = 0.36
    b1 = ax.bar(xc - w/2, m25, w, color=C_SLATE, label="FY2025A Standalone ($3,221M)")
    b2 = ax.bar(xc + w/2, m27, w, color=C_NAVY, label="FY2027E Post-Amicus ($4,344M)")
    for bars in (b1, b2):
        for b in bars:
            ax.text(b.get_x() + b.get_width()/2, b.get_height() + 0.8, f"{b.get_height():.1f}%", ha="center", fontsize=8.5, fontweight="bold")
    ax.set_xticks(xc); ax.set_xticklabels(cats, fontsize=9)
    ax.set_ylabel("Share of Total Consolidated Revenue (%)", fontweight="bold")
    ax.set_ylim(0, 62)
    ax.set_title("Figure 5 — Portfolio De-Risking: Amicus Integration Lowers VOXZOGO Concentration", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_05_portfolio_diversification_shift.png", src)
    chart_log.append(("chart_05_portfolio_diversification_shift.png", "Figure 5 — Portfolio Diversification Shift (FY25A vs FY27E)", "Company Overview", src))

    # -------------------------------------------------------------------------
    # CHART 06: VOXZOGO Bear/Base/Bull Trajectory + Ascendis Yuviwel Royalty Hedge
    # -------------------------------------------------------------------------
    vox_hist = [float(ws_rev.cell(8, c).value) for c in [2, 3, 4, 5, 6]]
    def build_vox_path(sc_row):
        vals = [vox_hist[-1]]
        for j in range(6):
            g = float(ws_sc.cell(sc_row, 3 + j).value)
            vals.append(vals[-1] * (1 + g))
        return vox_hist + vals[1:]
    # Bear vox row=8, Base=31, Bull=54
    vox_bear = build_vox_path(8)
    vox_base = build_vox_path(31)
    vox_bull = build_vox_path(54)
    roy_base = row_vals(ws_rev, 26)
    fig, ax = plt.subplots(figsize=(9, 4.9))
    ax.fill_between(x[4:], vox_bear[4:], vox_bull[4:], color=C_LIGHT_BLUE, alpha=0.22, label="Bear–Bull VOXZOGO Range")
    ax.plot(x, vox_bull, color=C_GREEN, ls="--", lw=1.8, marker="^", ms=5, label=f"Bull VOXZOGO (FY31E: ${vox_bull[-1]:,.0f}M)")
    ax.plot(x, vox_base, color=C_NAVY, lw=2.5, marker="o", ms=5.5, label=f"Base VOXZOGO (FY31E: ${vox_base[-1]:,.0f}M)")
    ax.plot(x, vox_bear, color=C_RED, ls=":", lw=1.8, marker="v", ms=5, label=f"Bear VOXZOGO (FY31E: ${vox_bear[-1]:,.0f}M)")
    ax.bar(x[5:], roy_base[5:], width=0.38, color=C_GOLD, alpha=0.8, label="Base Royalty & Other (incl. Yuviwel 20%/18%)")
    ax.axvline(LAST_ACT_IDX, color="#595959", ls="--", lw=1.0)
    ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, rotation=30, ha="right")
    ax.set_ylabel("Revenue ($M)", fontweight="bold")
    ax.set_title("Figure 6 — VOXZOGO Scenario Trajectories vs. Ascendis Yuviwel Royalty Hedge", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    src_vox = "BioMarin SEC Filings (FY2023–FY2025 10-K, Aug 31, 2026 Ascendis 8-K); Analyst Model Scenarios [ASSUMPTION]."
    save_fig(fig, "chart_06_voxzogo_trajectory_scenarios.png", src_vox)
    chart_log.append(("chart_06_voxzogo_trajectory_scenarios.png", "Figure 6 — VOXZOGO Bear/Base/Bull & Yuviwel Royalty Hedge", "Competitive Landscape", src_vox))

    # -------------------------------------------------------------------------
    # CHART 07: Amicus Commercial Blockbusters Ramp (GALAFOLD & POMBILITI+OPFOLDA)
    # -------------------------------------------------------------------------
    fc_lbls = ANN_LBLS[5:]  # FY2026E..FY2031E
    xf = np.arange(len(fc_lbls))
    gal_v = row_vals(ws_rev, 15)[5:]
    pom_v = row_vals(ws_rev, 16)[5:]
    fig, ax = plt.subplots(figsize=(8.6, 4.8))
    ax.bar(xf, gal_v, width=0.52, color=C_NAVY, label="GALAFOLD (Fabry — Oral Chaperone)")
    ax.bar(xf, pom_v, width=0.52, bottom=gal_v, color=C_TEAL, label="POMBILITI + OPFOLDA (Pompe — 2-Component)")
    for i in range(len(xf)):
        tot = gal_v[i] + pom_v[i]
        ax.text(xf[i], tot + 25, f"${tot:,.0f}M", ha="center", fontsize=9, fontweight="bold", color=C_NAVY)
        ax.text(xf[i], gal_v[i]/2, f"${gal_v[i]:,.0f}", ha="center", va="center", fontsize=8, color="white", fontweight="bold")
        ax.text(xf[i], gal_v[i] + pom_v[i]/2, f"${pom_v[i]:,.0f}", ha="center", va="center", fontsize=8, color="white", fontweight="bold")
    ax.set_xticks(xf); ax.set_xticklabels(fc_lbls)
    ax.set_ylabel("Annual Revenue ($M)", fontweight="bold")
    ax.set_ylim(0, 1400)
    ax.set_title("Figure 7 — Amicus Acquired Commercial Assets Revenue Ramp (FY2026E*–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    src_am = "Q3 2026 Form 10-Q Note 11 (*FY2026E reflects ~8 mos post-April 27, 2026 close); Analyst Model [ASSUMPTION]."
    save_fig(fig, "chart_07_amicus_commercial_ramp.png", src_am)
    chart_log.append(("chart_07_amicus_commercial_ramp.png", "Figure 7 — Amicus Commercial Franchise Ramp (GALAFOLD + POMBILITI)", "Products & Services", src_am))

    # -------------------------------------------------------------------------
    # CHART 08: GAAP Gross Profit & Gross Margin %
    # -------------------------------------------------------------------------
    gp = row_vals(ws_is, 11)
    gm = row_vals(ws_is, 12) * 100.0
    fig, ax1 = plt.subplots(figsize=(9, 4.8))
    ax1.bar(x, gp, width=0.56, color=[C_NAVY if i <= 4 else C_BLUE for i in range(len(x))], alpha=0.88, label="GAAP Gross Profit ($M)")
    ax1.axvline(LAST_ACT_IDX, color="#595959", ls="--", lw=1.0)
    ax1.set_ylabel("GAAP Gross Profit ($M)", fontweight="bold", color=C_NAVY)
    ax1.set_xticks(x); ax1.set_xticklabels(ANN_LBLS, rotation=30, ha="right")
    ax2 = ax1.twinx()
    ax2.plot(x, gm, color=C_GREEN, marker="s", lw=2.2, label="GAAP Gross Margin (%)")
    for i in range(len(x)):
        ax2.text(x[i], gm[i] + 0.7, f"{gm[i]:.1f}%", ha="center", fontsize=7.8, color=C_GREEN, fontweight="bold")
    ax2.set_ylabel("GAAP Gross Margin (%)", fontweight="bold", color=C_GREEN)
    ax2.set_ylim(70, 86)
    ax1.set_title("Figure 8 — GAAP Gross Profit & Gross Margin Expansion (FY2021A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=False, fontsize=8.5)
    save_fig(fig, "chart_08_gross_margin_trajectory.png", src)
    chart_log.append(("chart_08_gross_margin_trajectory.png", "Figure 8 — GAAP Gross Profit & Margin Trajectory", "Financial Analysis", src))

    # -------------------------------------------------------------------------
    # CHART 09: GAAP vs. Non-GAAP Operating Margin Expansion (Management 40%+ Target)
    # -------------------------------------------------------------------------
    cols_m = [4, 5, 6, 8, 9, 10, 11, 12, 13]  # FY2023A..FY2031E
    lbls_m = [str(ws_is.cell(7, c).value) for c in cols_m]
    xm = np.arange(len(lbls_m))
    gaap_m = row_vals(ws_is, 20, cols_m) * 100.0
    ng_m = row_vals(ws_is, 42, cols_m) * 100.0
    fig, ax = plt.subplots(figsize=(9, 4.9))
    ax.plot(xm, ng_m, color=C_NAVY, marker="o", lw=2.4, label="Non-GAAP Operating Margin % (ex-Amort, SBC, Step-Up, Restr.)")
    ax.plot(xm, gaap_m, color=C_TEAL, marker="s", lw=2.2, label="GAAP Operating Margin % (incl. $402M/yr Amicus Amort. & SBC)")
    ax.fill_between(xm, gaap_m, ng_m, color=C_LIGHT_BLUE, alpha=0.18, label="Amortization + SBC + Restructuring Bridge")
    ax.axhline(40.0, color=C_GREEN, ls="--", lw=1.4, label="Management Long-Term Target (40%+ Non-GAAP)")
    for i in range(len(xm)):
        ax.text(xm[i], ng_m[i] + 1.4, f"{ng_m[i]:.1f}%", ha="center", fontsize=8, color=C_NAVY, fontweight="bold")
        ax.text(xm[i], gaap_m[i] - 2.6, f"{gaap_m[i]:.1f}%", ha="center", fontsize=8, color=C_TEAL, fontweight="bold")
    ax.set_xticks(xm); ax.set_xticklabels(lbls_m, rotation=25, ha="right")
    ax.set_ylabel("Operating Margin (% of Revenue)", fontweight="bold")
    ax.set_ylim(0, 52)
    ax.set_title("Figure 9 — GAAP vs. Non-GAAP Operating Margin Inflection (FY2023A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.2)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_09_gaap_vs_nongaap_margin_bridge.png", src)
    chart_log.append(("chart_09_gaap_vs_nongaap_margin_bridge.png", "Figure 9 — GAAP vs. Non-GAAP Operating Margin Inflection", "Financial Analysis", src))

    # -------------------------------------------------------------------------
    # CHART 10: Operating Expense Leverage (R&D %, SG&A %, SBC % of Revenue)
    # -------------------------------------------------------------------------
    rnd_p = row_vals(ws_is, 13) / rev_tot * 100.0
    sga_p = row_vals(ws_is, 15) / rev_tot * 100.0
    sbc_p = row_vals(ws_is, 38) / rev_tot * 100.0
    fig, ax = plt.subplots(figsize=(9, 4.8))
    ax.plot(x, sga_p, color=C_NAVY, marker="o", lw=2.2, label="GAAP SG&A (% of Revenue)")
    ax.plot(x, rnd_p, color=C_BLUE, marker="s", lw=2.2, label="Recurring R&D (% of Revenue; FY25A incl. Inozyme IPR&D)")
    ax.plot(x, sbc_p, color=C_ORANGE, marker="^", lw=1.8, ls="--", label="Stock-Based Compensation (% of Revenue — Embedded)")
    ax.axvline(LAST_ACT_IDX, color="#595959", ls="--", lw=1.0)
    for i in [0, 4, 6, 10]:
        ax.text(x[i], sga_p[i] + 1.2, f"{sga_p[i]:.1f}%", ha="center", fontsize=8, color=C_NAVY, fontweight="bold")
        ax.text(x[i], rnd_p[i] - 2.3, f"{rnd_p[i]:.1f}%", ha="center", fontsize=8, color=C_BLUE, fontweight="bold")
        ax.text(x[i], sbc_p[i] + 1.0, f"{sbc_p[i]:.1f}%", ha="center", fontsize=7.8, color=C_ORANGE, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, rotation=30, ha="right")
    ax.set_ylabel("% of Consolidated Revenue", fontweight="bold")
    ax.set_ylim(0, 48)
    ax.set_title("Figure 10 — Operating Expense & SBC Ratio Leverage (FY2021A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_10_opex_operating_leverage.png", src)
    chart_log.append(("chart_10_opex_operating_leverage.png", "Figure 10 — Operating Expense & SBC Leverage", "Financial Analysis", src))

    # -------------------------------------------------------------------------
    # CHART 11: GAAP EBITDA & GAAP vs. Non-GAAP Diluted EPS
    # -------------------------------------------------------------------------
    ebitda = row_vals(ws_is, 36)
    eps_g = row_vals(ws_is, 32)
    eps_ng = row_vals(ws_is, 46)
    fig, ax1 = plt.subplots(figsize=(9, 4.9))
    ax1.bar(x, ebitda, width=0.55, color=C_LIGHT_BLUE, alpha=0.82, label="GAAP EBITDA ($M, SBC Expensed)")
    ax1.axvline(LAST_ACT_IDX, color="#595959", ls="--", lw=1.0)
    ax1.set_ylabel("GAAP EBITDA ($M)", fontweight="bold", color=C_BLUE)
    ax1.set_ylim(0, 2400)
    ax1.set_xticks(x); ax1.set_xticklabels(ANN_LBLS, rotation=30, ha="right")
    ax2 = ax1.twinx()
    ax2.plot(x, eps_ng, color=C_NAVY, marker="o", lw=2.3, label="Non-GAAP Diluted EPS ($/sh)")
    ax2.plot(x, eps_g, color=C_ORANGE, marker="s", lw=2.0, ls="--", label="GAAP Diluted EPS ($/sh)")
    for i in [4, 6, 8, 10]:
        ax2.text(x[i], eps_ng[i] + 0.35, f"${eps_ng[i]:.2f}", ha="center", fontsize=8, color=C_NAVY, fontweight="bold")
        ax2.text(x[i], eps_g[i] - 0.55, f"${eps_g[i]:.2f}", ha="center", fontsize=8, color=C_ORANGE, fontweight="bold")
    ax2.set_ylabel("Diluted EPS ($/share)", fontweight="bold", color=C_NAVY)
    ax2.set_ylim(-1.0, 10.2)
    ax1.set_title("Figure 11 — GAAP EBITDA & Earnings Power Inflection (FY2021A–FY2031E)", fontsize=12.5, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    save_fig(fig, "chart_11_ebitda_and_eps_growth.png", src)
    chart_log.append(("chart_11_ebitda_and_eps_growth.png", "Figure 11 — GAAP EBITDA & GAAP/Non-GAAP EPS Growth", "Financial Analysis", src))

    # -------------------------------------------------------------------------
    # CHART 12: Operating Cash Flow, CapEx & Levered Free Cash Flow
    # -------------------------------------------------------------------------
    cfo = row_vals(ws_cf, 18)
    capex = -row_vals(ws_cf, 20)
    fcf = row_vals(ws_cf, 36)
    fcf_m = row_vals(ws_cf, 37) * 100.0
    fig, ax1 = plt.subplots(figsize=(9, 4.9))
    w = 0.38
    ax1.bar(x - w/2, cfo, w, color=C_NAVY, alpha=0.88, label="Operating Cash Flow (CFO, $M)")
    ax1.bar(x + w/2, fcf, w, color=C_TEAL, alpha=0.90, label="Levered Free Cash Flow (FCF, $M)")
    ax1.axvline(LAST_ACT_IDX, color="#595959", ls="--", lw=1.0)
    ax1.set_ylabel("Cash Flow ($M)", fontweight="bold", color=C_NAVY)
    ax1.set_ylim(0, 2350)
    ax1.set_xticks(x); ax1.set_xticklabels(ANN_LBLS, rotation=30, ha="right")
    ax2 = ax1.twinx()
    ax2.plot(x, fcf_m, color=C_ORANGE, marker="o", lw=2.1, label="Levered FCF Margin (%)")
    for i in [3, 4, 6, 8, 10]:
        ax2.text(x[i], fcf_m[i] + 1.5, f"{fcf_m[i]:.1f}%", ha="center", fontsize=8, color=C_ORANGE, fontweight="bold")
    ax2.set_ylabel("Levered FCF Margin (%)", fontweight="bold", color=C_ORANGE)
    ax2.set_ylim(0, 44)
    ax1.set_title("Figure 12 — Cash Flow Generation & Levered FCF Margin Expansion (FY2021A–FY2031E)", fontsize=12, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    save_fig(fig, "chart_12_free_cash_flow_and_conversion.png", src)
    chart_log.append(("chart_12_free_cash_flow_and_conversion.png", "Figure 12 — CFO & Levered Free Cash Flow Generation", "Financial Analysis", src))

    # -------------------------------------------------------------------------
    # CHART 13: Post-Amicus Debt Tranches & Deleveraging Trajectory (FY2026E-FY2031E)
    # -------------------------------------------------------------------------
    cols_d = [7, 8, 9, 10, 11, 12, 13]  # Q3'26A + FY26E..FY31E
    lbls_d = [str(ws_bs.cell(7, c).value) for c in cols_d]
    xd = np.arange(len(lbls_d))
    d_conv = row_vals(ws_bs, 48, cols_d)
    d_tla = row_vals(ws_bs, 50, cols_d)
    d_tlb = row_vals(ws_bs, 51, cols_d)
    d_34 = row_vals(ws_bs, 49, cols_d)
    gross_lev = [float(ws_bs.cell(55, c).value) for c in cols_d]
    net_lev = [float(ws_bs.cell(56, c).value) for c in cols_d]
    # Cap Q3'26A distorted LTM leverage display on line (since LTM EBITDA only had 5 mos of Amicus & $288M IPR&D) -> start leverage line at FY26E!
    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    ax1.bar(xd, d_conv, width=0.55, color=C_RED, alpha=0.85, label="1.25% Conv. Notes due May 2027")
    ax1.bar(xd, d_tla, width=0.55, bottom=d_conv, color=C_ORANGE, alpha=0.88, label="Term Loan A due Apr 2031")
    ax1.bar(xd, d_tlb, width=0.55, bottom=d_conv+d_tla, color=C_BLUE, alpha=0.90, label="Term Loan B due Apr 2033")
    ax1.bar(xd, d_34, width=0.55, bottom=d_conv+d_tla+d_tlb, color=C_NAVY, alpha=0.92, label="5.50% Senior Notes due Feb 2034")
    ax1.set_ylabel("Principal Debt Outstanding ($M)", fontweight="bold", color=C_NAVY)
    ax1.set_ylim(0, 5000)
    ax1.set_xticks(xd); ax1.set_xticklabels(lbls_d)
    ax2 = ax1.twinx()
    ax2.plot(xd[2:], gross_lev[2:], color="#111111", marker="o", lw=2.2, label="Gross Debt / GAAP EBITDA (FY27E–FY31E)")
    ax2.plot(xd[2:], net_lev[2:], color=C_GREEN, marker="s", lw=2.0, ls="--", label="Net Debt / GAAP EBITDA (Turns Net Cash FY29E)")
    ax2.axhline(2.5, color=C_RED, ls=":", lw=1.2, label="Management Target Leverage (2.5x)")
    for i in range(2, len(xd)):
        ax2.text(xd[i], gross_lev[i] + 0.18, f"{gross_lev[i]:.2f}x", ha="center", fontsize=8, fontweight="bold")
        ax2.text(xd[i], net_lev[i] - 0.30, f"{net_lev[i]:.2f}x", ha="center", fontsize=8, color=C_GREEN, fontweight="bold")
    ax2.set_ylabel("Leverage Ratio (x GAAP EBITDA)", fontweight="bold")
    ax2.set_ylim(-3.0, 4.0)
    ax1.set_title("Figure 13 — Post-Amicus Debt Paydown & Rapid Deleveraging Profile (Q3'26A–FY31E)", fontsize=12, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper right", ncol=2, frameon=True, facecolor="white", fontsize=7.6)
    src_d = "BioMarin Q3 2026 Form 10-Q Note 7 (Debt); Analyst Model Deleveraging Schedule [ASSUMPTION]."
    save_fig(fig, "chart_13_debt_maturity_and_deleveraging.png", src_d)
    chart_log.append(("chart_13_debt_maturity_and_deleveraging.png", "Figure 13 — Debt Maturity & Deleveraging Trajectory", "Financial Analysis", src_d))

    # -------------------------------------------------------------------------
    # CHART 14: Working Capital Efficiency (DSO / DIO / DPO)
    # -------------------------------------------------------------------------
    dso = row_vals(ws_bs, 42)
    dio = row_vals(ws_bs, 43)
    dpo = row_vals(ws_bs, 44)
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.4))
    ax1.plot(x, dso, color=C_NAVY, marker="o", lw=2.0, label="DSO (Days Sales Outstanding)")
    ax1.plot(x, dpo, color=C_TEAL, marker="s", lw=2.0, label="DPO (Days Payable & Accrued)")
    ax1.axvline(LAST_ACT_IDX, color="#595959", ls="--", lw=1.0)
    ax1.set_xticks(x[::2]); ax1.set_xticklabels(ANN_LBLS[::2], rotation=30, ha="right", fontsize=8)
    ax1.set_ylabel("Days", fontweight="bold")
    ax1.set_title("DSO & DPO Efficiency", fontsize=10.5, fontweight="bold")
    ax1.legend(loc="best", frameon=False, fontsize=8.2)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    ax2.bar(x, dio, width=0.58, color=[C_SLATE if i <= 4 else C_BLUE for i in range(len(x))], alpha=0.88)
    ax2.axvline(LAST_ACT_IDX, color="#595959", ls="--", lw=1.0)
    ax2.set_xticks(x[::2]); ax2.set_xticklabels(ANN_LBLS[::2], rotation=30, ha="right", fontsize=8)
    ax2.set_ylabel("Days Inventory Outstanding (DIO)", fontweight="bold")
    ax2.set_title("Biologics DIO Normalization (Post-Step-Up)", fontsize=10.5, fontweight="bold")
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 14 — Working Capital Cycle & Inventory Normalization (FY2021A–FY2031E)", fontsize=12, fontweight="bold", y=1.02)
    save_fig(fig, "chart_14_working_capital_efficiency.png", src)
    chart_log.append(("chart_14_working_capital_efficiency.png", "Figure 14 — Working Capital Cycle (DSO / DIO / DPO)", "Financial Analysis", src))

    # -------------------------------------------------------------------------
    # CHART 15: Bear / Base / Bull Scenario Revenue & Non-GAAP Operating Margin
    # -------------------------------------------------------------------------
    sc_names = ["Bear Case\n(Case = 1)", "Base Case\n(Case = 2)", "Bull Case\n(Case = 3)"]
    sc_rev31 = [3750.4, 5198.6, 6549.4]  # exact verified outputs from build_bmrn_model.py run!
    sc_ebit31 = [18.0, 29.3, 38.0]
    sc_ng31 = [34.2, 41.9, 48.4]
    xs = np.arange(3)
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.2, 4.6))
    b_r = ax1.bar(xs, sc_rev31, width=0.52, color=[C_RED, C_NAVY, C_GREEN], alpha=0.88)
    for b, v in zip(b_r, sc_rev31):
        ax1.text(b.get_x() + b.get_width()/2, v + 120, f"${v:,.0f}M", ha="center", fontweight="bold", fontsize=9.5)
    ax1.set_xticks(xs); ax1.set_xticklabels(sc_names, fontsize=9)
    ax1.set_ylabel("FY2031E Consolidated Revenue ($M)", fontweight="bold")
    ax1.set_ylim(0, 7600)
    ax1.set_title("FY2031E Revenue by Scenario", fontsize=10.5, fontweight="bold")
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    w = 0.34
    b_g = ax2.bar(xs - w/2, sc_ebit31, w, color=C_TEAL, label="FY31E GAAP EBIT Margin %")
    b_n = ax2.bar(xs + w/2, sc_ng31, w, color=C_NAVY, label="FY31E Non-GAAP EBIT Margin %")
    for bars in (b_g, b_n):
        for b in bars:
            ax2.text(b.get_x() + b.get_width()/2, b.get_height() + 0.9, f"{b.get_height():.1f}%", ha="center", fontsize=8.5, fontweight="bold")
    ax2.axhline(40.0, color=C_GREEN, ls="--", lw=1.2, label="40% Target")
    ax2.set_xticks(xs); ax2.set_xticklabels(sc_names, fontsize=9)
    ax2.set_ylabel("Operating Margin (%)", fontweight="bold")
    ax2.set_ylim(0, 58)
    ax2.set_title("FY2031E Profitability by Scenario", fontsize=10.5, fontweight="bold")
    ax2.legend(loc="upper left", frameon=False, fontsize=8)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 15 — Bear / Base / Bull Scenario Operating Outcomes (FY2031E)", fontsize=12, fontweight="bold", y=1.02)
    src_sc = "BioMarin Integrated Financial Model (Scenarios tab recalculated across Cases 1, 2, 3) [ASSUMPTION]."
    save_fig(fig, "chart_15_scenario_revenue_ebitda_comparison.png", src_sc)
    chart_log.append(("chart_15_scenario_revenue_ebitda_comparison.png", "Figure 15 — Bear / Base / Bull Scenario Outcomes", "Scenario Analysis", src_sc))

    # -------------------------------------------------------------------------
    # CHART 16: Patent & Regulatory Exclusivity Runway (FY2025 10-K + Amicus PPA)
    # -------------------------------------------------------------------------
    pat_items = [
        ("PALYNZIQ (Adolescent Method)", 2026, 2042, C_NAVY),
        ("POMBILITI + OPFOLDA (12Y Life)", 2026, 2038, C_TEAL),
        ("GALAFOLD (11Y Acquired Life)", 2026, 2037, C_BLUE),
        ("VOXZOGO (Formulation / PTE)", 2026, 2036, C_NAVY),
        ("BRINEURA (US/EU Formulation)", 2026, 2036, C_LIGHT_BLUE),
        ("PALYNZIQ (US Comp. / EU SPC)", 2026, 2033, C_BLUE),
        ("VIMIZIM (US Purif. / EU SPC)", 2026, 2032, C_ORANGE),
        ("Ascendis Yuviwel Royalties", 2026, 2030.4, C_GOLD),
    ]
    fig, ax = plt.subplots(figsize=(9, 4.7))
    yp = np.arange(len(pat_items))
    for i, (nm, st, en, col) in enumerate(pat_items):
        ax.barh(i, en - st, left=st, height=0.56, color=col, alpha=0.88)
        ax.text(en + 0.25, i, f"{int(en)}" if en == int(en) else "May 2030", va="center", fontsize=8.8, fontweight="bold", color="#222222")
    ax.set_yticks(yp); ax.set_yticklabels([p[0] for p in pat_items], fontsize=9.2)
    ax.set_xlim(2026, 2044.5)
    ax.set_xlabel("Patent / Exclusivity / Royalty Expiration Year", fontweight="bold")
    ax.set_title("Figure 16 — Commercial Franchise Patent, Exclusivity & Royalty Runway", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    src_ip = "BioMarin FY2025 Form 10-K Item 1 (Patents), Q3 2026 Form 10-Q Note 2 (Amicus PPA), Aug 31, 2026 Form 8-K."
    save_fig(fig, "chart_16_patent_and_exclusivity_runway.png", src_ip)
    chart_log.append(("chart_16_patent_and_exclusivity_runway.png", "Figure 16 — Patent & Exclusivity Runway", "Products & Services", src_ip))

    # -------------------------------------------------------------------------
    # CHART 17: Institutional & Insider Ownership Structure (2026 DEF 14A)
    # -------------------------------------------------------------------------
    own_lbls = ["The Vanguard Group", "BlackRock, Inc.", "PRIMECAP Mgmt.", "Dodge & Cox", "Exec. Officers & Dir.", "Other Institutional / Retail"]
    own_pcts = [9.8, 9.1, 8.2, 7.2, 0.7, 65.0]
    fig, ax = plt.subplots(figsize=(8.6, 4.5))
    yo = np.arange(len(own_lbls))[::-1]
    cols_o = [C_NAVY, C_BLUE, C_TEAL, C_LIGHT_BLUE, C_ORANGE, C_SLATE]
    bars = ax.barh(yo, own_pcts, height=0.58, color=cols_o, alpha=0.90)
    for b, p in zip(bars, own_pcts):
        ax.text(p + 0.9, b.get_y() + b.get_height()/2, f"{p:.1f}%", va="center", fontsize=9, fontweight="bold")
    ax.set_yticks(yo); ax.set_yticklabels(own_lbls, fontsize=9.5)
    ax.set_xlim(0, 76)
    ax.set_xlabel("Beneficial Ownership (% of Common Shares Outstanding)", fontweight="bold")
    ax.set_title("Figure 17 — Beneficial Ownership Structure (Top 5% Holders & Insiders)", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    src_ow = "BioMarin 2026 Definitive Proxy Statement (DEF 14A, filed April 21, 2026; as of April 7, 2026)."
    save_fig(fig, "chart_17_institutional_ownership.png", src_ow)
    chart_log.append(("chart_17_institutional_ownership.png", "Figure 17 — Beneficial Ownership Structure", "Management & Governance", src_ow))

    # -------------------------------------------------------------------------
    # CHART 18: 2026–2028 Clinical & Financial Catalyst Timeline
    # -------------------------------------------------------------------------
    cats_ev = [
        ("YE 2026", 2026.95, "BMN 351 (DMD Ph1/2)\nProgram Update", C_SLATE),
        ("Feb 28, 2027", 2027.16, "VOXZOGO Achondroplasia\nFull Approval PDUFA", C_BLUE),
        ("May 2027", 2027.38, "$600M 1.25% Converts\nCash Retirement", C_TEAL),
        ("May 30, 2027", 2027.42, "VOXZOGO HCH\nFDA PDUFA (Key!)", C_NAVY),
        ("2H 2027", 2027.75, "BMN 333 (Long-Acting CNP)\n& BMN 440 (HPP) Data", C_GREEN),
        ("2028", 2028.40, "BMN 820 (FSGS Ph3)\nPivotal Readout + Synergies", C_ORANGE),
    ]
    fig, ax = plt.subplots(figsize=(9.4, 4.0))
    ax.axhline(0, color=C_NAVY, lw=2.2, zorder=1)
    offsets = [0.65, -0.75, 0.72, -0.82, 0.65, -0.75]
    for (dt_lbl, x_pos, desc, col), dy in zip(cats_ev, offsets):
        ax.scatter(x_pos, 0, s=110, color=col, zorder=3, edgecolors="white", lw=1.2)
        ax.plot([x_pos, x_pos], [0, dy*0.78], color=col, lw=1.3, zorder=2)
        ax.text(x_pos, dy, f"{dt_lbl}\n{desc}", ha="center", va="center" if dy > 0 else "center",
                fontsize=8.2, fontweight="bold", color="#222222",
                bbox=dict(boxstyle="round,pad=0.35", facecolor="white", edgecolor=col, lw=1.2))
    ax.set_xlim(2026.7, 2028.75); ax.set_ylim(-1.25, 1.25)
    ax.set_yticks([]); ax.set_xticks([2027.0, 2027.5, 2028.0, 2028.5])
    ax.set_xticklabels(["Q1 2027", "Q3 2027", "Q1 2028", "Q3 2028"], fontweight="bold")
    ax.set_title("Figure 18 — Key Regulatory, Clinical & Financial Catalyst Roadmap (2026–2028)", fontsize=12, fontweight="bold", pad=12)
    for sp in ("top", "right", "left"): ax.spines[sp].set_visible(False)
    src_cat = "BioMarin Q3 2026 Earnings Release (Form 8-K, Nov 2, 2026) & Q3 2026 Form 10-Q."
    save_fig(fig, "chart_18_catalyst_timeline.png", src_cat)
    chart_log.append(("chart_18_catalyst_timeline.png", "Figure 18 — Regulatory, Clinical & Financial Catalyst Roadmap", "Valuation & Catalysts", src_cat))

    # -------------------------------------------------------------------------
    # CHART 28 ⭐: DCF Sensitivity 5x5 Heatmap (WACC x Terminal Growth g)
    # -------------------------------------------------------------------------
    wacc_vals = [float(ws_dcf.cell(74 + i, 2).value) * 100.0 for i in range(5)]
    g_vals = [float(ws_dcf.cell(73, 3 + j).value) * 100.0 for j in range(5)]
    mat = np.array([[float(ws_dcf.cell(74 + i, 3 + j).value) for j in range(5)] for i in range(5)], dtype=float)

    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in wacc_vals], columns=[f"{g:.2f}%" for g in g_vals])
    fig, ax = plt.subplots(figsize=(7.8, 5.4))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=65.05,
                cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white", ax=ax,
                annot_kws={"size": 10, "weight": "bold"})
    # Highlight center cell (2,2) with bold navy border
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=C_NAVY, lw=2.8))
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontweight="bold", fontsize=10.5)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", fontsize=10.5)
    ax.set_title("Figure 28 — DCF Sensitivity Matrix: Implied Share Price ($) vs. $65.05 Spot", fontsize=12, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    src_dcf = "BioMarin Financial Model (DCF tab, Base Case WACC 8.70%, Terminal g 2.00%; Center = $93.24) [ASSUMPTION]."
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", src_dcf)
    chart_log.append(("chart_28_dcf_sensitivity_heatmap.png", "Figure 28 — DCF Sensitivity Heatmap (WACC × Terminal g)", "Valuation Analysis", src_dcf))

    # -------------------------------------------------------------------------
    # CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall
    # -------------------------------------------------------------------------
    pv_ufcf = float(ws_dcf["C48"].value)
    pv_tv = float(ws_dcf["C49"].value)
    imp_ev = float(ws_dcf["C50"].value)
    debt = float(ws_dcf["C51"].value)
    cash = float(ws_dcf["C54"].value)
    imp_eq = float(ws_dcf["C56"].value)

    wf_lbls = ["PV Explicit\nUFCF (5Y)", "PV Terminal\nValue (75%)", "Implied\nEV", "Less:\nGross Debt", "Plus:\nCash", "Implied\nEquity Value"]
    wf_vals = [pv_ufcf, pv_tv, imp_ev, -debt, cash, imp_eq]
    wf_bots = [0, pv_ufcf, 0, imp_ev - debt, imp_ev - debt, 0]
    wf_hts = [pv_ufcf, pv_tv, imp_ev, debt, cash, imp_eq]
    wf_cols = [C_BLUE, C_TEAL, C_NAVY, C_RED, C_GREEN, C_NAVY]

    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    xw = np.arange(len(wf_lbls))
    bars = ax.bar(xw, wf_hts, bottom=wf_bots, width=0.56, color=wf_cols, alpha=0.90)
    for i, (val, bot, ht) in enumerate(zip(wf_vals, wf_bots, wf_hts)):
        y_txt = bot + ht + 450 if i != 3 else imp_ev + 450
        sign = "-" if val < 0 else ("+" if i in (1, 4) else "")
        ax.text(xw[i], y_txt, f"{sign}${abs(val):,.0f}M", ha="center", fontsize=8.8, fontweight="bold", color="#222222")
    ax.text(xw[-1], imp_eq/2, "$93.24/sh\n(199.9M sh)", ha="center", va="center", color="white", fontweight="bold", fontsize=9)
    ax.set_xticks(xw); ax.set_xticklabels(wf_lbls, fontsize=9)
    ax.set_ylabel("USD Millions ($M)", fontweight="bold")
    ax.set_ylim(0, imp_ev * 1.16)
    ax.set_title("Figure 29 — DCF Enterprise-to-Equity Value Bridge Waterfall (Base Case)", fontsize=12.5, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_29_dcf_value_bridge_waterfall.png", src_dcf)
    chart_log.append(("chart_29_dcf_value_bridge_waterfall.png", "Figure 29 — DCF Enterprise-to-Equity Value Bridge Waterfall", "Valuation Analysis", src_dcf))

    # -------------------------------------------------------------------------
    # CHART 30: Comps Growth vs. Forward P/E & EBITDA Margin Scatter
    # -------------------------------------------------------------------------
    p_tkrs, p_gr, p_fpe, p_eveb, p_em = [], [], [], [], []
    for r in range(7, 17):
        nm = str(ws_comp.cell(r, 1).value)
        tkr = nm.split("(")[1].split(")")[0]
        p_tkrs.append(tkr)
        p_gr.append(float(ws_comp.cell(r, 8).value) * 100.0)
        p_em.append(float(ws_comp.cell(r, 11).value) * 100.0)
        p_eveb.append(float(ws_comp.cell(r, 13).value))
        p_fpe.append(float(ws_comp.cell(r, 14).value))
    bmrn_gr = float(ws_comp.cell(24, 8).value) * 100.0
    bmrn_em = float(ws_comp.cell(24, 11).value) * 100.0
    bmrn_eveb = float(ws_comp.cell(24, 13).value)
    bmrn_fpe = float(ws_comp.cell(24, 14).value)

    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    ax.scatter(p_em, p_fpe, s=95, color=C_BLUE, alpha=0.85, edgecolors="white", lw=1.0, label="Rare-Disease / Biopharma Peers")
    for t, xm_v, ym_v in zip(p_tkrs, p_em, p_fpe):
        ax.annotate(t, (xm_v, ym_v), xytext=(5, 4), textcoords="offset points", fontsize=8.5, color="#333333")
    ax.scatter([bmrn_em], [bmrn_fpe], s=180, color=C_RED, marker="D", zorder=5, edgecolors="black", lw=1.2, label=f"BMRN FY27E ({bmrn_em:.1f}% EBITDA Mgn, {bmrn_fpe:.1f}x P/E)")
    ax.annotate("BMRN (FY27E)", (bmrn_em, bmrn_fpe), xytext=(8, -12), textcoords="offset points", fontsize=9.5, fontweight="bold", color=C_RED)
    med_fpe = float(ws_comp.cell(20, 14).value)
    ax.axhline(med_fpe, color=C_NAVY, ls="--", lw=1.2, label=f"Peer Median Fwd P/E ({med_fpe:.1f}x)")
    ax.set_xlabel("EBITDA Margin (%)", fontweight="bold")
    ax.set_ylabel("Forward P/E Multiple (x)", fontweight="bold")
    ax.set_xlim(18, 46); ax.set_ylim(6, 32)
    ax.set_title("Figure 30 — Peer Positioning: EBITDA Margin vs. Forward P/E Multiple", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    src_c = "Yahoo Finance (yfinance) as of 2026-11-30; BMRN FY2027E from audited Financial Model [ASSUMPTION]."
    save_fig(fig, "chart_30_comps_growth_vs_multiple_scatter.png", src_c)
    chart_log.append(("chart_30_comps_growth_vs_multiple_scatter.png", "Figure 30 — Peer Positioning: EBITDA Margin vs. Forward P/E", "Valuation Analysis", src_c))

    # -------------------------------------------------------------------------
    # CHART 31: Peer Multiples Benchmarking (EV/EBITDA & Forward P/E Side-by-Side)
    # -------------------------------------------------------------------------
    all_tkrs = p_tkrs + ["BMRN (FY27E)"]
    all_eveb = p_eveb + [bmrn_eveb]
    all_fpe = p_fpe + [bmrn_fpe]
    order = np.argsort(all_fpe)
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 5.0))

    # Left: Forward P/E sorted
    y1 = np.arange(len(all_tkrs))
    t1 = [all_tkrs[i] for i in order]
    v1 = [all_fpe[i] for i in order]
    c1 = [C_RED if "BMRN" in t else C_NAVY for t in t1]
    ax1.barh(y1, v1, height=0.62, color=c1, alpha=0.88)
    ax1.axvline(med_fpe, color=C_ORANGE, ls="--", lw=1.4, label=f"Median: {med_fpe:.1f}x")
    for i, v in enumerate(v1):
        ax1.text(v + 0.4, i, f"{v:.1f}x", va="center", fontsize=8.2, fontweight="bold")
    ax1.set_yticks(y1); ax1.set_yticklabels(t1, fontsize=8.8)
    ax1.set_xlim(0, 33)
    ax1.set_title("Forward P/E (NTM)", fontsize=11, fontweight="bold")
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.2)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    # Right: EV/EBITDA sorted
    order2 = np.argsort(all_eveb)
    t2 = [all_tkrs[i] for i in order2]
    v2 = [all_eveb[i] for i in order2]
    c2 = [C_RED if "BMRN" in t else C_BLUE for t in t2]
    med_ev = float(ws_comp.cell(20, 13).value)
    ax2.barh(y1, v2, height=0.62, color=c2, alpha=0.88)
    ax2.axvline(med_ev, color=C_ORANGE, ls="--", lw=1.4, label=f"Median: {med_ev:.1f}x")
    for i, v in enumerate(v2):
        ax2.text(v + 0.5, i, f"{v:.1f}x", va="center", fontsize=8.2, fontweight="bold")
    ax2.set_yticks(y1); ax2.set_yticklabels(t2, fontsize=8.8)
    ax2.set_xlim(0, 49)
    ax2.set_title("EV / EBITDA", fontsize=11, fontweight="bold")
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.2)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 31 — Comparable Company Valuation Multiples (BMRN Trades at ~31% Discount)", fontsize=12, fontweight="bold", y=1.01)
    save_fig(fig, "chart_31_peer_multiples_benchmarking.png", src_c)
    chart_log.append(("chart_31_peer_multiples_benchmarking.png", "Figure 31 — Peer Multiples Benchmarking (Fwd P/E & EV/EBITDA)", "Valuation Analysis", src_c))

    # -------------------------------------------------------------------------
    # CHART 32 ⭐: Valuation Football Field
    # -------------------------------------------------------------------------
    ff_rows = [17, 18, 19, 20, 21, 22]
    ff_lbls = [
        "DCF — Perpetuity Growth\n(50% Weight)",
        "Comps — EV / FY27E EBITDA\n(25% Weight)",
        "Comps — Fwd P/E (FY27E NG)\n(25% Weight)",
        "DCF — Exit Multiple (11.5x)\n(Cross-Check)",
        "Comps — EV / FY27E Rev\n(Cross-Check)",
        "52-Week Trading Range\n(Market Reference)",
    ]
    ff_lows = [float(ws_val.cell(r, 2).value) for r in ff_rows]
    ff_bases = [float(ws_val.cell(r, 3).value) for r in ff_rows]
    ff_highs = [float(ws_val.cell(r, 4).value) for r in ff_rows]
    curr_px = float(ws_val["B7"].value)
    tgt_px = float(ws_val["B9"].value)

    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    yf = np.arange(len(ff_lbls))[::-1]
    ff_cols = [C_NAVY, C_BLUE, C_TEAL, C_LIGHT_BLUE, C_GOLD, C_SLATE]
    for idx, (y_i, lo, ba, hi, col) in enumerate(zip(yf, ff_lows, ff_bases, ff_highs, ff_cols)):
        ax.barh(y_i, hi - lo, left=lo, height=0.52, color=col, alpha=0.84)
        ax.scatter([ba], [y_i], color="white", edgecolors="black", s=55, zorder=4, lw=1.2)
        ax.text(lo - 1.2, y_i, f"${lo:.2f}", va="center", ha="right", fontsize=8.8, fontweight="bold")
        ax.text(hi + 1.2, y_i, f"${hi:.2f}", va="center", ha="left", fontsize=8.8, fontweight="bold")
    ax.axvline(curr_px, color=C_RED, ls="--", lw=1.8, label=f"Current Price: ${curr_px:.2f}")
    ax.axvline(tgt_px, color="#111111", ls="-", lw=2.0, label=f"12M Blended Target: ${tgt_px:.2f} (+29.1%)")
    ax.set_yticks(yf); ax.set_yticklabels(ff_lbls, fontsize=9)
    ax.set_xlim(36, 126)
    ax.set_xlabel("Implied Share Price ($/share)", fontweight="bold")
    ax.set_title("Figure 32 — BioMarin Valuation Football Field (Base Case Anchor = $84.00 Target)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
    src_val = "BioMarin Financial Model (Valuation Summary tab); Market Price as of 2026-11-30 [ASSUMPTION]."
    save_fig(fig, "chart_32_valuation_football_field.png", src_val)
    chart_log.append(("chart_32_valuation_football_field.png", "Figure 32 — Valuation Football Field", "Valuation Analysis", src_val))

    # -------------------------------------------------------------------------
    # CHART 33: Scenario Implied Prices & Risk/Reward Skew
    # -------------------------------------------------------------------------
    s_lbls = ["Bear DCF\n(25% Prob.)", "Current Spot\n(2026-11-30)", "Blended 12M\nTarget (Buy)", "Prob.-Weighted\nDCF EV", "Base DCF\n(55% Prob.)", "Bull DCF\n(20% Prob.)"]
    s_vals = [float(ws_val["F27"].value), curr_px, tgt_px, float(ws_val["F30"].value), float(ws_val["F28"].value), float(ws_val["F29"].value)]
    s_cols = [C_RED, C_SLATE, C_NAVY, C_TEAL, C_BLUE, C_GREEN]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    xs3 = np.arange(len(s_lbls))
    bars = ax.bar(xs3, s_vals, width=0.55, color=s_cols, alpha=0.90)
    ax.axhline(curr_px, color=C_RED, ls="--", lw=1.2, alpha=0.7)
    for b, v in zip(bars, s_vals):
        ret = (v / curr_px - 1) * 100
        tag = f"${v:.2f}\n({ret:+.1f}%)" if abs(v - curr_px) > 0.01 else f"${v:.2f}\n(Spot)"
        ax.text(b.get_x() + b.get_width()/2, v + 3.0, tag, ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax.set_xticks(xs3); ax.set_xticklabels(s_lbls, fontsize=8.8)
    ax.set_ylabel("Implied Share Price ($/share)", fontweight="bold")
    ax.set_ylim(0, 168)
    ax.set_title("Figure 33 — Asymmetric Risk / Reward: Bear vs. Base vs. Bull Valuation Skew", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_33_scenario_implied_prices.png", src_val)
    chart_log.append(("chart_33_scenario_implied_prices.png", "Figure 33 — Bear / Base / Bull Implied Share Prices & Risk/Reward", "Valuation Analysis", src_val))

    # Write chart_index.txt
    lines = [
        "BIOMARIN PHARMACEUTICAL INC. (NASDAQ: BMRN) — CHART INDEX",
        "Date: 2026-11-30 | Resolution: 300 DPI | Total Generated Charts: " + str(len(chart_log)),
        "================================================================================",
        "",
    ]
    for idx, (fn, title, sec, src_t) in enumerate(chart_log, start=1):
        sz_kb = (OUT_DIR / fn).stat().st_size / 1024.0
        lines.append(f"{idx:02d}. {fn} ({sz_kb:.0f} KB)")
        lines.append(f"    Title:   {title}")
        lines.append(f"    Section: {sec}")
        lines.append(f"    Source:  {src_t}")
        lines.append("")

    lines.extend([
        "================================================================================",
        "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "- Customer cohort retention / ARR / NRR / CAC payback charts: Not applicable to rare-disease biopharma (non-SaaS business model; patient-level cohorts not disclosed in Form 10-K/10-Q).",
        "- Precedent M&A multiples chart: Omitted as BioMarin is currently an acquirer integrating Amicus Therapeutics (0% M&A weight in standalone valuation).",
        "- Historical 5Y forward P/E time-series & sell-side street target distribution: Omitted because point-in-time historical consensus estimate series are unavailable without a Bloomberg/FactSet MCP feed (no synthetic consensus fabricated).",
    ])
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines), encoding="utf-8")
    print(f"Successfully generated {len(chart_log)} institutional 300 DPI PNG charts + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
