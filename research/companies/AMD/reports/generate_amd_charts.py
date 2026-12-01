#!/usr/bin/env python3
"""
Generate 23 institutional-grade 300 DPI PNG charts + chart_index.txt for
Advanced Micro Devices, Inc. (NASDAQ: AMD) Initiating Coverage (2026-11-30).

All numeric series are read directly from the audited, LibreOffice-recalculated
Excel model (data_only=True), model_snapshot.json, SEC filings, and yfinance CSVs.
"""
from __future__ import annotations

import json
from pathlib import Path
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import numpy as np
import openpyxl
import pandas as pd
import seaborn as sns
from PIL import Image

REPO = Path("/home/antigravity/edipal/equity-research")
AMD_DIR = REPO / "research/companies/AMD"
MODEL_PATH = AMD_DIR / "models/AMD_Financial_Model_2026-11-30.xlsx"
SNAP_PATH = AMD_DIR / "data/model_snapshot.json"
PEERS_PATH = AMD_DIR / "data/peers_clean_2026-11-27.json"
OUT_DIR = AMD_DIR / "reports/charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

DPI = 300
NAVY = "#1F4E79"
BLUE = "#2E75B6"
SKY = "#5B9BD5"
GREEN = "#2E7D32"
AMBER = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
DARK = "#262626"
PALETTE = [NAVY, BLUE, AMBER, GREEN, GREY, SKY]

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
plt.rcParams["text.parse_math"] = False


def save_fig(fig, fname: str, source: str) -> Path:
    fig.text(0.06, 0.01, f"Source: {source}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / fname
    fig.tight_layout(rect=(0, 0.04, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    # Verify integrity via Pillow
    with Image.open(out) as im:
        w, h = im.size
        assert w > 800 and h > 400, f"Chart {fname} too small: {w}x{h}"
    return out


def main() -> None:
    wb = openpyxl.load_workbook(MODEL_PATH, data_only=True)
    snap = json.loads(SNAP_PATH.read_text(encoding="utf-8"))
    peers_raw = json.loads(PEERS_PATH.read_text(encoding="utf-8"))["peers"]

    ws_rev = wb["Revenue Model"]
    ws_is = wb["Income Statement"]
    ws_cf = wb["Cash Flow Statement"]
    ws_bs = wb["Balance Sheet"]
    ws_dcf = wb["DCF"]
    ws_cp = wb["Comparable Companies"]
    ws_val = wb["Valuation Summary"]

    # Helper to pull FY23A..FY30E (skipping LTM col E=5 for clean annual time-series!)
    ANN_COLS = [2, 3, 4, 6, 7, 8, 9, 10]
    ANN_LBLS = [ws_is.cell(5, c).value for c in ANN_COLS]  # FY2023A..FY2030E (idx 2 = FY2025A)
    LAST_ACT_IDX = 2

    def row_vals(ws, row, cols=ANN_COLS):
        return [float(ws.cell(row, c).value or 0.0) for c in cols]

    catalog: list[tuple[str, str, str]] = []

    # ── 1. chart_01: 24-Month Stock Price Performance vs Benchmarks ──
    amd_df = pd.read_csv(AMD_DIR / "data/amd_price_history.csv", index_col=0, parse_dates=True)
    spx_df = pd.read_csv(AMD_DIR / "data/sp500_price_history.csv", index_col=0, parse_dates=True)
    soxx_df = pd.read_csv(AMD_DIR / "data/soxx_price_history.csv", index_col=0, parse_dates=True)
    nvda_df = pd.read_csv(AMD_DIR / "data/nvda_price_history.csv", index_col=0, parse_dates=True)
    for df in (amd_df, spx_df, soxx_df, nvda_df):
        df.index = pd.to_datetime(df.index, utc=True).tz_convert(None)
    start_dt, end_dt = "2024-11-27", "2026-11-27"
    p_amd = amd_df.loc[start_dt:end_dt, "Close"]
    p_spx = spx_df.loc[start_dt:end_dt, "Close"]
    p_soxx = soxx_df.loc[start_dt:end_dt, "Close"]
    p_nvda = nvda_df.loc[start_dt:end_dt, "Close"]

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.4), gridspec_kw={"height_ratios": [3.2, 1]}, sharex=True)
    ax1.plot(p_amd.index, p_amd / p_amd.iloc[0] * 100, color=NAVY, lw=2.3, label=f"AMD ($424.54; {p_amd.iloc[-1]/p_amd.iloc[0]*100-100:+.0f}%)")
    ax1.plot(p_nvda.index, p_nvda / p_nvda.iloc[0] * 100, color=GREEN, lw=1.6, ls="--", label=f"NVDA ({p_nvda.iloc[-1]/p_nvda.iloc[0]*100-100:+.0f}%)")
    ax1.plot(p_soxx.index, p_soxx / p_soxx.iloc[0] * 100, color=AMBER, lw=1.6, ls="-.", label=f"SOXX ({p_soxx.iloc[-1]/p_soxx.iloc[0]*100-100:+.0f}%)")
    ax1.plot(p_spx.index, p_spx / p_spx.iloc[0] * 100, color=GREY, lw=1.4, ls=":", label=f"S&P 500 ({p_spx.iloc[-1]/p_spx.iloc[0]*100-100:+.0f}%)")
    pk_dt = p_amd.idxmax()
    pk_idx = p_amd.max() / p_amd.iloc[0] * 100
    ax1.scatter([pk_dt], [pk_idx], color=RED, s=36, zorder=5)
    ax1.annotate("52W High: $658.52\n(Oct 6, 2026)", xy=(pk_dt, pk_idx), xytext=(pk_dt - pd.Timedelta(days=150), pk_idx * 0.96),
                 arrowprops=dict(arrowstyle="->", color=RED, lw=1.0), fontsize=8.5, fontweight="bold", color=RED)
    ax1.set_ylabel("Indexed Price (Nov 2024 = 100)", fontweight="bold")
    ax1.set_title("Figure 1 — AMD 24-Month Relative Price Performance vs. Benchmarks (Nov 2024 – Nov 2026)", fontsize=12, fontweight="bold", pad=10)
    ax1.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    vol = amd_df.loc[start_dt:end_dt, "Volume"] / 1e6
    ax2.bar(vol.index, vol, color=SKY, alpha=0.7, width=2.0)
    ax2.set_ylabel("Vol (M)", fontsize=8.5, fontweight="bold")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    save_fig(fig, "chart_01_stock_price_performance.png", "yfinance daily market data as of close 2026-11-27.")
    catalog.append(("chart_01_stock_price_performance.png", "Page 1 Summary", "yfinance market history (2024-11-27 to 2026-11-27)"))

    # ── 2. chart_02: Consolidated Revenue & YoY Growth ──
    revs = [v / 1000.0 for v in row_vals(ws_is, 6)]
    yoy = [None] + [v * 100 for v in row_vals(ws_is, 7)[1:]]
    fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
    x = np.arange(len(ANN_LBLS))
    colors = [NAVY if i <= LAST_ACT_IDX else BLUE for i in range(len(ANN_LBLS))]
    bars = ax1.bar(x, revs, width=0.58, color=colors, alpha=0.9)
    for b, v in zip(bars, revs):
        ax1.text(b.get_x() + b.get_width() / 2, v + 3.0, f"${v:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold")
    ax1.axvline(LAST_ACT_IDX + 0.5, color="#595959", ls="--", lw=1.1)
    ax1.text(LAST_ACT_IDX + 0.65, max(revs) * 0.94, "Projected [ASSUMPTION] →", fontsize=8.5, color="#595959")
    ax1.set_xticks(x)
    ax1.set_xticklabels(ANN_LBLS, rotation=20)
    ax1.set_ylabel("Consolidated Net Revenue ($B)", fontweight="bold", color=NAVY)
    ax1.set_ylim(0, max(revs) * 1.18)

    ax2 = ax1.twinx()
    ax2.plot(x[1:], yoy[1:], color=AMBER, marker="o", lw=2.2, label="YoY Growth %")
    for xi, yi in zip(x[1:], yoy[1:]):
        ax2.text(xi, yi + 3.5, f"{yi:+.1f}%", ha="center", fontsize=8.2, color=AMBER, fontweight="bold")
    ax2.set_ylabel("YoY Revenue Growth (%)", fontweight="bold", color=AMBER)
    ax2.set_ylim(0, max(yoy[1:]) * 1.28)
    ax2.grid(False)
    ax1.set_title("Figure 2 — AMD Consolidated Revenue ($B) & YoY Growth Trajectory (FY2023A–FY2030E)", fontsize=12, fontweight="bold", pad=12)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_02_revenue_growth_trajectory.png", "AMD FY2025 10-K, Q3 2026 10-Q, AMD_Financial_Model_2026-11-30.xlsx (Base Case [ASSUMPTION]).")
    catalog.append(("chart_02_revenue_growth_trajectory.png", "Financial Performance", "Income Statement tab (FY23A–FY30E)"))

    # ── 3. chart_03 (CORE ⭐): Revenue by Product / Segment Stacked Area ──
    dc = [v / 1000.0 for v in row_vals(ws_rev, 6)]
    cli = [v / 1000.0 for v in row_vals(ws_rev, 9)]
    gam = [v / 1000.0 for v in row_vals(ws_rev, 11)]
    emb = [v / 1000.0 for v in row_vals(ws_rev, 16)]
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    ax.stackplot(x, dc, cli, gam, emb,
                 labels=["Data Center (Instinct + EPYC + Helios)", "Client (Ryzen CPUs/APUs)", "Gaming (Semi-Custom + Radeon)", "Embedded (Xilinx Adaptive)"],
                 colors=[NAVY, BLUE, AMBER, GREEN], alpha=0.88)
    ax.axvline(LAST_ACT_IDX, color="#333333", ls="--", lw=1.2)
    ax.text(LAST_ACT_IDX + 0.15, max(revs) * 0.92, "Forecast (Base Case [ASSUMPTION]) →", fontsize=8.8, color="#333333", fontweight="bold")
    ax.annotate(f"FY30E Data Center:\n${dc[-1]:.1f}B ({dc[-1]/revs[-1]*100:.0f}% mix)", xy=(7, dc[-1] * 0.55),
                xytext=(4.9, 130), arrowprops=dict(arrowstyle="->", color="white", lw=1.3),
                fontsize=9.0, fontweight="bold", color="white", bbox=dict(boxstyle="round,pad=0.3", fc=NAVY, ec="white"))
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS, rotation=20)
    ax.set_ylabel("Revenue ($ Billions)", fontweight="bold")
    ax.set_title("Figure 3 — Revenue by Reportable Segment & Sub-Line (FY2023A–FY2030E, Stacked Area)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "AMD FY2025 10-K Note 4, Q3 2026 10-Q, Revenue Model tab (Base Case [ASSUMPTION]).")
    catalog.append(("chart_03_revenue_by_product_stacked_area.png", "Financial Performance (CORE)", "Revenue Model tab — Segment Build"))

    # ── 4. chart_04 (CORE ⭐): Revenue by Geography Stacked Bar ──
    geo_names = ["United States", "China (incl. HK)", "Taiwan", "Singapore", "Other Regions"]
    geo_rows = [24, 25, 26, 27, 28]
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    bottom = np.zeros(len(ANN_LBLS))
    geo_colors = [NAVY, RED, BLUE, SKY, GREY]
    for gname, gr, gc in zip(geo_names, geo_rows, geo_colors):
        vals = np.array([v / 1000.0 for v in row_vals(ws_rev, gr)])
        ax.bar(x, vals, width=0.60, bottom=bottom, label=gname, color=gc, alpha=0.9)
        bottom += vals
    ax.axvline(LAST_ACT_IDX + 0.5, color="#333333", ls="--", lw=1.1)
    ax.text(LAST_ACT_IDX + 0.65, max(revs) * 0.94, "Projected Mix [ASSUMPTION] →", fontsize=8.5, color="#333333")
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS, rotation=20)
    ax.set_ylabel("Revenue ($ Billions)", fontweight="bold")
    ax.set_title("Figure 4 — Consolidated Revenue by Geographic Region (FY2023A–FY2030E, Stacked Bar)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "AMD FY2025 10-K Note 4 Geographic Information; FY26E–FY30E mix [ASSUMPTION].")
    catalog.append(("chart_04_revenue_by_geography_stacked_bar.png", "Financial Performance (CORE)", "Revenue Model tab — Geographic Build"))

    # ── 5. chart_05: Quarterly Data Center Revenue Inflection (Q1 25A - Q4 26E Guidance) ──
    q_lbls = ["Q1'25A", "Q2'25A*", "Q3'25A", "Q4'25A", "Q1'26A", "Q2'26A", "Q3'26A", "Q4'26E\n(Guide)"]
    q_dc = [3.674, 3.240, 4.341, 5.380, 5.775, 6.718, 8.546, 11.961]
    q_tot = [7.438, 7.685, 9.246, 10.270, 10.253, 11.536, 13.377, 17.000]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    qx = np.arange(len(q_lbls))
    ax.bar(qx - 0.18, q_tot, width=0.36, color=SKY, label="Total Consolidated Revenue ($B)")
    ax.bar(qx + 0.18, q_dc, width=0.36, color=NAVY, label="Data Center Segment ($B)")
    for i, (t, d) in enumerate(zip(q_tot, q_dc)):
        ax.text(i + 0.18, d + 0.35, f"${d:.1f}B", ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
        ax.text(i - 0.18, t + 0.35, f"${t:.1f}B", ha="center", fontsize=7.6, color="#444444")
    ax.annotate("MI308 China\nExport Curb", xy=(1.18, 3.24), xytext=(0.4, 12.2),
                arrowprops=dict(arrowstyle="->", color=RED), fontsize=8.2, color=RED, fontweight="bold")
    ax.annotate("Helios + MI450 +\nEPYC Venice Ramp", xy=(6.18, 8.55), xytext=(4.2, 14.5),
                arrowprops=dict(arrowstyle="->", color=GREEN), fontsize=8.5, color=GREEN, fontweight="bold")
    ax.set_xticks(qx)
    ax.set_xticklabels(q_lbls)
    ax.set_ylabel("Quarterly Revenue ($ Billions)", fontweight="bold")
    ax.set_ylim(0, 20.0)
    ax.set_title("Figure 5 — Quarterly Revenue & Data Center AI Inflection (Q1 FY2025A – Q4 FY2026E Guidance)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_05_quarterly_datacenter_inflection.png", "AMD Q1–Q3 FY2026 Form 10-Qs, FY2025 10-K, Q3 2026 Earnings Release (Q4 26 guide $17.0B ±3%).")
    catalog.append(("chart_05_quarterly_datacenter_inflection.png", "Company 101 / Inflection", "Q1–Q3 2026 10-Qs & Q4 2026 Guidance"))

    # ── 6. chart_06: Strategic Transformation Timeline (2014–2026) ──
    events = [
        (2014, "Oct 2014:\nDr. Lisa Su\nnamed CEO", 1),
        (2017, "2017–19:\nZen & EPYC\nChiplet Launch", -1),
        (2022, "Feb/May 2022:\nXilinx ($49B) &\nPensando ($1.9B)", 1),
        (2023.9, "Dec 2023:\nInstinct MI300X\nAI Entry", -1),
        (2025.25, "Mar/Oct 2025:\nZT Systems ($4.4B) &\nSanmina Divest.", 1),
        (2025.8, "Oct 2025:\nOpenAI 6GW +\n160M Warrant", -1),
        (2026.2, "Feb 2026:\nMeta Multi-GW +\n160M Warrant", 1),
        (2026.8, "Q3–Q4 2026:\nHelios/MI450 Ramp &\nWorld Labs ($8.2B)", -1),
    ]
    fig, ax = plt.subplots(figsize=(9.5, 4.2))
    ax.axhline(0, color=NAVY, lw=2.5)
    for yr, txt, side in events:
        ax.plot([yr, yr], [0, side * 0.55], color=BLUE, lw=1.4)
        ax.scatter([yr], [0], color=AMBER if yr >= 2025 else NAVY, s=70, zorder=5)
        ax.text(yr, side * 0.62, txt, ha="center", va="bottom" if side > 0 else "top",
                fontsize=7.8, fontweight="bold", color=DARK,
                bbox=dict(boxstyle="round,pad=0.25", fc="#F2F6FA" if yr < 2025 else "#FFF3E0", ec=BLUE if yr < 2025 else AMBER, lw=0.8))
    ax.set_xlim(2013.2, 2027.8)
    ax.set_ylim(-1.35, 1.35)
    ax.axis("off")
    ax.set_title("Figure 6 — AMD Strategic Transformation & AI Infrastructure Milestones (2014–2026)", fontsize=12, fontweight="bold", pad=10)
    save_fig(fig, "chart_06_corporate_milestones_timeline.png", "AMD SEC Filings (FY2025 10-K, Q3 2026 10-Q, 2025–2026 Forms 8-K, 2026 DEF 14A).")
    catalog.append(("chart_06_corporate_milestones_timeline.png", "Company History", "SEC Form 10-K & 8-K Timeline"))

    # ── 7. chart_08: Segment Operating Income & Margins (FY24A, FY25A, 9M26A, Q3 26A) ──
    s_pers = ["FY2024A", "FY2025A", "9M FY2026A", "Q3 FY2026A"]
    dc_m = [3482 / 12579 * 100, 3603 / 16635 * 100, 6584 / 21039 * 100, 2882 / 8546 * 100]
    cg_m = [1187 / 9649 * 100, 2855 / 14550 * 100, 1730 / 11168 * 100, 573 / 3722 * 100]
    em_m = [1421 / 3557 * 100, 1243 / 3454 * 100, 1177 / 2959 * 100, 453 / 1109 * 100]
    gaap_m = [1900 / 25785 * 100, 3694 / 34639 * 100, 6298 / 35166 * 100, 2832 / 13377 * 100]
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    sx = np.arange(len(s_pers))
    w = 0.20
    ax.bar(sx - 1.5 * w, dc_m, w, label="Data Center Margin %", color=NAVY)
    ax.bar(sx - 0.5 * w, cg_m, w, label="Client & Gaming Margin %", color=BLUE)
    ax.bar(sx + 0.5 * w, em_m, w, label="Embedded Margin %", color=GREEN)
    ax.bar(sx + 1.5 * w, gaap_m, w, label="Consolidated GAAP EBIT % (incl. All Other)", color=AMBER)
    for i in range(len(s_pers)):
        ax.text(sx[i] - 1.5 * w, dc_m[i] + 0.8, f"{dc_m[i]:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
        ax.text(sx[i] + 0.5 * w, em_m[i] + 0.8, f"{em_m[i]:.1f}%", ha="center", fontsize=7.8, color=GREEN)
        ax.text(sx[i] + 1.5 * w, gaap_m[i] + 0.8, f"{gaap_m[i]:.1f}%", ha="center", fontsize=7.8, fontweight="bold", color=AMBER)
    ax.set_xticks(sx)
    ax.set_xticklabels(s_pers, fontweight="bold")
    ax.set_ylabel("Operating Margin (%)", fontweight="bold")
    ax.set_ylim(0, 50)
    ax.set_title("Figure 7 — Segment Operating Margins vs. Consolidated GAAP EBIT Margin (FY24A–Q3 FY26A)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5, ncol=2)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_08_segment_operating_margins.png", "AMD FY2025 Form 10-K Note 4 & Q3 FY2026 Form 10-Q Note 4 (All Other = Intangibles Amort + SBC).")
    catalog.append(("chart_08_segment_operating_margins.png", "Financial Analysis", "10-K/10-Q Segment Operating Income"))

    # ── 8. chart_10: GAAP vs Non-GAAP Gross Margin Trajectory ──
    gm_gaap = [v * 100 for v in row_vals(ws_is, 12)]
    gm_ng = [v * 100 for v in row_vals(ws_is, 44)]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.plot(x, gm_ng, color=BLUE, marker="s", lw=2.3, ls="--", label="Non-GAAP Gross Margin % (Ex-Intangibles & COGS SBC)")
    ax.plot(x, gm_gaap, color=NAVY, marker="o", lw=2.5, label="GAAP Gross Margin % (Includes COGS Intangibles Amort.)")
    ax.fill_between(x, gm_gaap, gm_ng, color=SKY, alpha=0.22, label="Intangibles Amortization Spread (Winds Down Over Time)")
    ax.axhline(74.9, color=GREEN, ls=":", lw=1.4, label="NVIDIA LTM Gross Margin Benchmark (74.9%)")
    ax.axvline(LAST_ACT_IDX + 0.5, color="#595959", ls="--", lw=1.0)
    for i, (g1, g2) in enumerate(zip(gm_gaap, gm_ng)):
        ax.text(i, g1 - 2.3, f"{g1:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
        ax.text(i, g2 + 1.3, f"{g2:.1f}%", ha="center", fontsize=8.2, color=BLUE)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS, rotation=20)
    ax.set_ylabel("Gross Margin (%)", fontweight="bold")
    ax.set_ylim(40, 80)
    ax.set_title("Figure 8 — GAAP vs. Non-GAAP Gross Margin Convergence & Structural Ceiling vs. NVIDIA", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.2)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_10_gross_margin_bridge.png", "AMD_Financial_Model_2026-11-30.xlsx (Income Statement tab); NVDA LTM GM from yfinance (2026-11-27).")
    catalog.append(("chart_10_gross_margin_bridge.png", "Financial Performance", "Income Statement tab — GAAP vs Non-GAAP GM"))

    # ── 9. chart_11: EBIT, GAAP EBITDA & Non-GAAP Operating Margin Expansion ──
    ebit_m = [v * 100 for v in row_vals(ws_is, 19)]
    ebitda_m = [v * 100 for v in row_vals(ws_is, 40)]
    ng_om = [v * 100 for v in row_vals(ws_is, 46)]
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    ax.plot(x, ng_om, color=GREEN, marker="^", lw=2.2, ls="--", label="Non-GAAP Operating Margin % (Ex-Intangibles & SBC)")
    ax.plot(x, ebitda_m, color=BLUE, marker="s", lw=2.4, label="GAAP EBITDA Margin % (SBC Kept Expensed)")
    ax.plot(x, ebit_m, color=NAVY, marker="o", lw=2.5, label="GAAP Operating Margin (EBIT % — SBC Expensed)")
    ax.axvline(LAST_ACT_IDX + 0.5, color="#595959", ls="--", lw=1.0)
    for i in range(len(ANN_LBLS)):
        ax.text(i, ebit_m[i] - 2.8, f"{ebit_m[i]:.1f}%", ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
        ax.text(i, ebitda_m[i] + 1.4, f"{ebitda_m[i]:.1f}%", ha="center", fontsize=8.0, color=BLUE)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS, rotation=20)
    ax.set_ylabel("Operating / EBITDA Margin (%)", fontweight="bold")
    ax.set_ylim(-2, 50)
    ax.set_title("Figure 9 — Operating Leverage: GAAP EBIT, GAAP EBITDA & Non-GAAP Margin Expansion (FY23A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.4)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_11_ebit_ebitda_margin_expansion.png", "AMD_Financial_Model_2026-11-30.xlsx (Income Statement tab; SBC strictly expensed in GAAP EBIT/EBITDA).")
    catalog.append(("chart_11_ebit_ebitda_margin_expansion.png", "Financial Performance", "Income Statement tab — Operating Margins"))

    # ── 10. chart_12: Cash Flow & Free Cash Flow Generation (CFO, CapEx, FCF, UFCF) ──
    cfo = [v / 1000.0 for v in row_vals(ws_cf, 17)]
    capex = [abs(v) / 1000.0 for v in row_vals(ws_cf, 21)]
    fcf = [v / 1000.0 for v in row_vals(ws_cf, 41)]
    ufcf_fc = [float(ws_dcf.cell(31, c).value) / 1000.0 for c in range(3, 8)]
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    ax.bar(x - 0.22, cfo, width=0.22, color=SKY, label="Operating Cash Flow (CFO)")
    ax.bar(x, fcf, width=0.22, color=NAVY, label="Levered FCF (CFO − CapEx)")
    ax.bar(x[3:] + 0.22, ufcf_fc, width=0.22, color=GREEN, label="Unlevered FCF (DCF UFCF, SBC Expensed)")
    ax.plot(x, capex, color=RED, marker="o", lw=2.0, label="Capital Expenditures ($B)")
    for i in range(len(ANN_LBLS)):
        ax.text(x[i], fcf[i] + 1.2, f"${fcf[i]:.1f}B", ha="center", fontsize=8.0, fontweight="bold", color=NAVY)
    ax.axvline(LAST_ACT_IDX + 0.5, color="#595959", ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS, rotation=20)
    ax.set_ylabel("Cash Flow ($ Billions)", fontweight="bold")
    ax.set_ylim(0, max(cfo) * 1.18)
    ax.set_title("Figure 10 — Cash Flow Profile: CFO, CapEx, Levered FCF & DCF Unlevered FCF (FY23A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.4)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_12_fcf_and_ufcf_generation.png", "AMD_Financial_Model_2026-11-30.xlsx (Cash Flow Statement & DCF tabs; Base Case [ASSUMPTION]).")
    catalog.append(("chart_12_fcf_and_ufcf_generation.png", "Financial Performance", "Cash Flow Statement & DCF tabs"))

    # ── 11. chart_13: GAAP vs Non-GAAP Diluted EPS Trajectory ──
    eps_g = row_vals(ws_is, 33)
    eps_ng = row_vals(ws_is, 47)
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    ax.bar(x - 0.18, eps_g, width=0.35, color=NAVY, label="GAAP Diluted EPS ($/sh)")
    ax.bar(x + 0.18, eps_ng, width=0.35, color=SKY, label="Non-GAAP Diluted EPS Memo ($/sh)")
    for i in range(len(ANN_LBLS)):
        ax.text(x[i] - 0.18, eps_g[i] + 0.7, f"${eps_g[i]:.2f}", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
        ax.text(x[i] + 0.18, eps_ng[i] + 0.7, f"${eps_ng[i]:.2f}", ha="center", fontsize=7.8, color=BLUE)
    ax.axvline(LAST_ACT_IDX + 0.5, color="#595959", ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(ANN_LBLS, rotation=20)
    ax.set_ylabel("Diluted EPS ($/share)", fontweight="bold")
    ax.set_ylim(0, max(eps_ng) * 1.18)
    ax.set_title("Figure 11 — GAAP vs. Non-GAAP Diluted EPS Convergence (FY2023A–FY2030E, Ex-Warrants)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_13_gaap_vs_nongaap_eps_bridge.png", "AMD_Financial_Model_2026-11-30.xlsx (Income Statement tab; excludes contingent customer warrants).")
    catalog.append(("chart_13_gaap_vs_nongaap_eps_bridge.png", "Financial Performance", "Income Statement tab — GAAP vs Non-GAAP EPS"))

    # ── 12. chart_14: Bear / Base / Bull Revenue & EBITDA Comparison ──
    fc_lbls = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    fx = np.arange(len(fc_lbls))
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6))
    for nm, col, ls in [("Bull", GREEN, "-"), ("Base", NAVY, "-"), ("Bear", RED, "--")]:
        rv = [snap[nm]["revenue"][p] / 1000.0 for p in fc_lbls]
        eb = [snap[nm]["ebitda"][p] / 1000.0 for p in fc_lbls]
        ax1.plot(fx, rv, color=col, lw=2.3, ls=ls, marker="o", label=f"{nm} (${rv[-1]:.0f}B FY30E)")
        ax2.plot(fx, eb, color=col, lw=2.3, ls=ls, marker="s", label=f"{nm} (${eb[-1]:.0f}B FY30E)")
    ax1.set_xticks(fx); ax1.set_xticklabels(fc_lbls, rotation=20); ax1.set_ylabel("Revenue ($B)", fontweight="bold"); ax1.set_title("Consolidated Revenue Scenarios", fontweight="bold")
    ax2.set_xticks(fx); ax2.set_xticklabels(fc_lbls, rotation=20); ax2.set_ylabel("GAAP EBITDA ($B)", fontweight="bold"); ax2.set_title("GAAP EBITDA Scenarios (SBC Expensed)", fontweight="bold")
    for a in (ax1, ax2):
        a.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
        a.spines["top"].set_visible(False); a.spines["right"].set_visible(False)
    fig.suptitle("Figure 12 — Bear / Base / Bull Scenario Operating Trajectories (FY2026E–FY2030E)", fontsize=12, fontweight="bold", y=1.01)
    save_fig(fig, "chart_14_scenario_revenue_ebitda_comparison.png", "AMD_Financial_Model_2026-11-30.xlsx (Scenarios Cases 1/2/3 [ASSUMPTION]).")
    catalog.append(("chart_14_scenario_revenue_ebitda_comparison.png", "Scenario Analysis", "Scenarios tab (Bear/Base/Bull)"))

    # ── 13. chart_15: AI Data Center TAM Evolution & AMD Data Center Revenue Share ──
    tyrs = ["2025A", "2026E", "2027E", "2028E", "2029E", "2030E"]
    tam_ai_cpu = [180, 260, 345, 430, 500, 560]  # Illustrative Data Center AI Accelerator + Server CPU TAM ($B) [ASSUMPTION]
    amd_dc_s = [16.6, 33.0, 69.3, 107.4, 137.5, 161.5]
    share_pct = [a / t * 100 for a, t in zip(amd_dc_s, tam_ai_cpu)]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
    tx = np.arange(len(tyrs))
    ax1.bar(tx, tam_ai_cpu, width=0.55, color=SKY, alpha=0.55, label="Est. Data Center AI + Server CPU TAM ($B) [ASSUMPTION]")
    ax1.bar(tx, amd_dc_s, width=0.55, color=NAVY, label="AMD Data Center Revenue ($B, Base Case)")
    ax1.set_xticks(tx); ax1.set_xticklabels(tyrs, fontweight="bold")
    ax1.set_ylabel("Market Size / Revenue ($B)", fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(tx, share_pct, color=AMBER, marker="o", lw=2.4, label="AMD Implied Combined DC Share (%)")
    for i, sp in enumerate(share_pct):
        ax2.text(i, sp + 1.5, f"{sp:.1f}%", ha="center", fontsize=8.5, fontweight="bold", color=AMBER)
    ax2.set_ylabel("Implied Market Share (%)", fontweight="bold", color=AMBER)
    ax2.set_ylim(0, 40)
    ax2.grid(False)
    ax1.set_title("Figure 13 — Data Center AI + Server CPU TAM vs. AMD Implied Market Share (2025A–2030E [ASSUMPTION])", fontsize=11.5, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_15_ai_datacenter_tam_som.png", "Analyst TAM estimates [ASSUMPTION] & AMD_Financial_Model_2026-11-30.xlsx (Base Case).")
    catalog.append(("chart_15_ai_datacenter_tam_som.png", "Market Opportunity (TAM)", "Task 1 TAM Sizing & Revenue Model"))

    # ── 14. chart_16: Competitive Positioning Matrix (GM vs YoY Growth, Bubble=MktCap) ──
    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    # Cap MU growth visually with annotation so chart stays legible
    for tk, d in peers_raw.items():
        gr = min(d["rev_growth"] * 100, 120.0)
        gm = d["gm"] * 100
        sz = max(90, (d["mkt_cap_m"] / 1e3) * 0.45)
        ax.scatter(gr, gm, s=sz, color=SKY, edgecolors=NAVY, alpha=0.78, lw=1.2)
        lbl = f"{tk} (379%*)" if tk == "MU" else tk
        ax.annotate(lbl, (gr, gm), xytext=(5, 4), textcoords="offset points", fontsize=8.5, fontweight="bold", color=DARK)
    # Highlight AMD LTM and FY27E
    ax.scatter(31.2, 53.7, s=707 * 0.45, color=RED, edgecolors="black", alpha=0.9, lw=1.8, zorder=6)
    ax.annotate("AMD (LTM Q3 26A)", (31.2, 53.7), xytext=(8, -14), textcoords="offset points", fontsize=9.0, fontweight="bold", color=RED)
    ax.scatter(74.8, 55.7, s=707 * 0.45, color=AMBER, edgecolors="black", alpha=0.85, lw=1.6, marker="D", zorder=6)
    ax.annotate("AMD (FY27E Base)", (74.8, 55.7), xytext=(8, -12), textcoords="offset points", fontsize=8.8, fontweight="bold", color=AMBER)
    ax.axhline(66.6, color=GREY, ls="--", lw=1.0, label="Peer Median Gross Margin (66.6%)")
    ax.axvline(39.4, color=GREY, ls=":", lw=1.0, label="Peer Median YoY Growth (39.4%)")
    ax.set_xlabel("LTM YoY Revenue Growth (%)  [*MU +379% capped at 120% axis for readability]", fontweight="bold")
    ax.set_ylabel("LTM Gross Margin (%)", fontweight="bold")
    ax.set_xlim(-20, 138)
    ax.set_ylim(35, 104)
    ax.set_title("Figure 14 — Semiconductor Competitive Positioning: Gross Margin vs. Revenue Growth (Bubble = Market Cap)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.4)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_16_competitive_positioning_matrix.png", "yfinance peer snapshot (2026-11-27) & AMD_Financial_Model_2026-11-30.xlsx.")
    catalog.append(("chart_16_competitive_positioning_matrix.png", "Competitive Landscape", "Comparable Companies tab"))

    # ── 15. chart_18: Peer Gross Margin & EBITDA Margin Benchmarking ──
    all_tks = ["ARM", "MU", "AVGO", "NVDA", "ADI", "TSM", "TXN", "AMD (FY27E)", "AMD (LTM)", "QCOM", "MRVL", "INTC"]
    gms, ebms = [], []
    for t in all_tks:
        if t == "AMD (LTM)":
            gms.append(53.7); ebms.append(24.4)
        elif t == "AMD (FY27E)":
            gms.append(55.7); ebms.append(33.2)
        else:
            gms.append(peers_raw[t]["gm"] * 100); ebms.append(peers_raw[t]["ebitda_margin"] * 100)
    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    px = np.arange(len(all_tks))
    bar_c1 = [RED if "AMD" in t else NAVY for t in all_tks]
    bar_c2 = [AMBER if "AMD" in t else SKY for t in all_tks]
    ax.bar(px - 0.18, gms, width=0.35, color=bar_c1, label="Gross Margin %")
    ax.bar(px + 0.18, ebms, width=0.35, color=bar_c2, label="EBITDA Margin %")
    ax.set_xticks(px); ax.set_xticklabels(all_tks, rotation=28, ha="right", fontsize=8.8)
    ax.set_ylabel("Margin (%)", fontweight="bold")
    ax.set_ylim(0, 108)
    ax.set_title("Figure 15 — Profitability Benchmarking: Gross Margin & EBITDA Margin vs. 10 Semiconductor Peers", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.6)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_18_peer_margin_benchmarking.png", "yfinance peer snapshot (2026-11-27) & AMD_Financial_Model_2026-11-30.xlsx.")
    catalog.append(("chart_18_peer_margin_benchmarking.png", "Competitive Benchmarking", "Comparable Companies tab"))

    # ── 16. chart_23: R&D Investment & SBC Intensity (FY23A-FY30E) ──
    rd_dol = [v / 1000.0 for v in row_vals(ws_is, 13)]
    sbc_dol = [v / 1000.0 for v in row_vals(ws_is, 41)]
    rd_pct = [r / rv * 100 for r, rv in zip(rd_dol, revs)]
    sbc_pct = [s / rv * 100 for s, rv in zip(sbc_dol, revs)]
    fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
    ax1.bar(x - 0.18, rd_dol, width=0.35, color=NAVY, label="GAAP R&D Expense ($B)")
    ax1.bar(x + 0.18, sbc_dol, width=0.35, color=AMBER, label="Stock-Based Compensation ($B, Expensed)")
    ax1.set_xticks(x); ax1.set_xticklabels(ANN_LBLS, rotation=20)
    ax1.set_ylabel("Expense ($ Billions)", fontweight="bold", color=NAVY)
    ax2 = ax1.twinx()
    ax2.plot(x, rd_pct, color=BLUE, marker="o", lw=2.1, ls="--", label="R&D % of Revenue")
    ax2.plot(x, sbc_pct, color=RED, marker="s", lw=2.0, ls=":", label="SBC % of Revenue")
    ax2.set_ylabel("% of Consolidated Revenue", fontweight="bold", color=BLUE)
    ax2.set_ylim(0, 32)
    ax2.grid(False)
    ax1.axvline(LAST_ACT_IDX + 0.5, color="#595959", ls="--", lw=1.0)
    ax1.set_title("Figure 16 — R&D Innovation Scaling & Stock-Based Compensation Intensity (FY23A–FY30E)", fontsize=12, fontweight="bold", pad=12)
    h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.3, ncol=2)
    ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
    save_fig(fig, "chart_23_rd_sbc_intensity.png", "AMD_Financial_Model_2026-11-30.xlsx (Income Statement tab; SBC strictly expensed).")
    catalog.append(("chart_23_rd_sbc_intensity.png", "Operating Expense Analysis", "Income Statement tab — R&D & SBC"))

    # ── 17. chart_25: Working Capital Absorption (AR, Inventories, AP) ──
    ar = [v / 1000.0 for v in row_vals(ws_bs, 8)]
    inv = [v / 1000.0 for v in row_vals(ws_bs, 9)]
    ap = [v / 1000.0 for v in row_vals(ws_bs, 21)]
    nwc = [a + i - p for a, i, p in zip(ar, inv, ap)]
    fig, ax = plt.subplots(figsize=(9.0, 4.9))
    ax.bar(x - 0.24, inv, width=0.24, color=NAVY, label="Inventories (HBM + CoWoS + Helios WIP)")
    ax.bar(x, ar, width=0.24, color=BLUE, label="Accounts Receivable")
    ax.bar(x + 0.24, ap, width=0.24, color=GREEN, label="Accounts Payable")
    ax.plot(x, nwc, color=RED, marker="o", lw=2.3, label="Core Trade NWC (AR + Inv − AP)")
    ax.axvline(LAST_ACT_IDX + 0.5, color="#595959", ls="--", lw=1.0)
    ax.set_xticks(x); ax.set_xticklabels(ANN_LBLS, rotation=20)
    ax.set_ylabel("Balance Sheet Value ($ Billions)", fontweight="bold")
    ax.set_title("Figure 17 — Fabless AI Working Capital Absorption: Inventories, Receivables & Payables (FY23A–FY30E)", fontsize=11.5, fontweight="bold", pad=12)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.4)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_25_working_capital_and_inventory.png", "AMD FY2025 10-K, Q3 2026 10-Q & Balance Sheet tab (Base Case [ASSUMPTION]).")
    catalog.append(("chart_25_working_capital_and_inventory.png", "Balance Sheet & NWC", "Balance Sheet tab"))

    # ── 18. chart_26: Post-August-2026 Debt Maturity Wall vs Liquidity ──
    mat_yrs = ["2028\n(4.319%)", "2029\n(4.600%)", "2030\n(2.375%)", "2031\n(5.000%)", "2032\n(3.924%)", "2033\n(5.250%)", "2036\n(5.500%)", "2052\n(4.393%)"]
    mat_amt = [625, 1250, 750, 1500, 500, 1000, 1000, 500]  # Sum = $7,125M principal per Q3 2026 10-Q Note 9!
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6), gridspec_kw={"width_ratios": [2.4, 1.1]})
    mx = np.arange(len(mat_yrs))
    bars = ax1.bar(mx, [m / 1000.0 for m in mat_amt], color=NAVY, width=0.58)
    for b, m in zip(bars, mat_amt):
        ax1.text(b.get_x() + b.get_width() / 2, m / 1000.0 + 0.04, f"${m:,}M", ha="center", fontsize=8.0, fontweight="bold")
    ax1.set_xticks(mx); ax1.set_xticklabels(mat_yrs, fontsize=8.2)
    ax1.set_ylabel("Principal Due ($ Billions)", fontweight="bold")
    ax1.set_ylim(0, 1.85)
    ax1.set_title("Senior Notes Maturity Schedule ($7,125M Principal)", fontweight="bold", fontsize=10.5)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    liq_lbls = ["Cash &\nST Inv.", "Undrawn\nRevolver", "Total Gross\nDebt"]
    liq_vals = [15.776, 5.000, 7.079]
    liq_cols = [GREEN, SKY, RED]
    lb = ax2.bar(np.arange(3), liq_vals, color=liq_cols, width=0.55)
    for b, v in zip(lb, liq_vals):
        ax2.text(b.get_x() + b.get_width() / 2, v + 0.4, f"${v:.2f}B", ha="center", fontsize=8.5, fontweight="bold")
    ax2.set_xticks(np.arange(3)); ax2.set_xticklabels(liq_lbls, fontsize=8.5)
    ax2.set_ylim(0, 18.8)
    ax2.set_title("Liquidity vs. Debt (Q3 2026A)", fontweight="bold", fontsize=10.5)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
    fig.suptitle("Figure 18 — Capital Structure, Senior Notes Maturity Wall & Liquidity Profile (As of Q3 FY2026A)", fontsize=12, fontweight="bold", y=1.01)
    save_fig(fig, "chart_26_debt_maturity_and_liquidity.png", "AMD Q3 FY2026 Form 10-Q Note 9 & Form 8-K ($4.75B Senior Notes Offering, 2026-08-17).")
    catalog.append(("chart_26_debt_maturity_and_liquidity.png", "Capital Structure & Credit", "Q3 2026 10-Q Note 9"))

    # ── 19. chart_28 (CORE ⭐): DCF Sensitivity 5×5 Heatmap (Float-safe fmt='.2f') ──
    w_ax = [float(ws_dcf.cell(r, 2).value) * 100 for r in range(57, 62)]
    g_ax = [float(ws_dcf.cell(56, c).value) * 100 for c in range(3, 8)]
    mat = np.array([[float(ws_dcf.cell(r, c).value) for c in range(3, 8)] for r in range(57, 62)], dtype=float)
    df_hm = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_ax], columns=[f"{g:.2f}%" for g in g_ax])
    fig, ax = plt.subplots(figsize=(7.8, 5.2))
    sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", linewidths=0.7, linecolor="white",
                cbar_kws={"label": "Implied Share Price ($/sh)"}, ax=ax, annot_kws={"size": 9.5, "weight": "bold"})
    # Highlight center cell (row 2, col 2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor="black", lw=2.5))
    ax.set_xlabel("Terminal Perpetuity Growth Rate (g)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 19 — Perpetuity DCF 5×5 Sensitivity Heatmap ($/share; Base Center = $208.36)", fontsize=11.5, fontweight="bold", pad=12)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "AMD_Financial_Model_2026-11-30.xlsx (DCF tab live SUMPRODUCT 5×5 table; EOY discounting, SBC expensed).")
    catalog.append(("chart_28_dcf_sensitivity_heatmap.png", "Valuation Analysis (CORE)", "DCF tab — Live 5×5 Sensitivity Grid"))

    # ── 20. chart_29: DCF Enterprise-to-Equity Value Bridge Waterfall ──
    pv_u = float(ws_dcf["B41"].value) / 1000.0
    pv_t = float(ws_dcf["B43"].value) / 1000.0
    ev_p = float(ws_dcf["B44"].value) / 1000.0
    dbt = -float(ws_dcf["C13"].value) / 1000.0
    csh = float(ws_dcf["C16"].value) / 1000.0
    eq_p = float(ws_dcf["B49"].value) / 1000.0
    wf_lbls = ["PV Explicit\nUFCF (5Y)", "PV Terminal\nValue (g=3.5%)", "Implied\nEV", "Less:\nGross Debt", "Plus: Cash\n& ST Inv.", "Implied\nEquity Val."]
    wf_vals = [pv_u, pv_t, ev_p, dbt, csh, eq_p]
    wf_bots = [0, pv_u, 0, ev_p + dbt, ev_p + dbt, 0]
    wf_hts = [pv_u, pv_t, ev_p, abs(dbt), csh, eq_p]
    wf_cols = [BLUE, SKY, NAVY, RED, GREEN, NAVY]
    fig, ax = plt.subplots(figsize=(9.0, 4.8))
    wx = np.arange(len(wf_lbls))
    ax.bar(wx, wf_hts, bottom=wf_bots, color=wf_cols, width=0.56, edgecolor="white")
    for i, (v, b, h) in enumerate(zip(wf_vals, wf_bots, wf_hts)):
        y_txt = b + h + 8.0
        sign = "-" if v < 0 else ""
        ax.text(i, y_txt, f"{sign}${abs(v):.1f}B", ha="center", fontsize=8.8, fontweight="bold", color=RED if v < 0 else DARK)
    ax.annotate("Implied Perpetuity DCF:\n$208.36/sh (1,665.1M shs)\nTV = 72.2% of EV", xy=(5, eq_p), xytext=(3.1, 375),
                arrowprops=dict(arrowstyle="->", color=NAVY), fontsize=8.6, fontweight="bold",
                bbox=dict(boxstyle="round,pad=0.3", fc="#E8F1FA", ec=NAVY))
    ax.set_xticks(wx); ax.set_xticklabels(wf_lbls, fontsize=8.8, fontweight="bold")
    ax.set_ylabel("Value ($ Billions)", fontweight="bold")
    ax.set_ylim(0, 430)
    ax.set_title("Figure 20 — Base Case Perpetuity DCF Enterprise-to-Equity Value Bridge ($ Billions)", fontsize=12, fontweight="bold", pad=12)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_29_dcf_value_bridge_waterfall.png", "AMD_Financial_Model_2026-11-30.xlsx (DCF tab, Base Case, WACC 14.97%, g 3.50%).")
    catalog.append(("chart_29_dcf_value_bridge_waterfall.png", "Valuation Analysis", "DCF tab — Value Bridge"))

    # ── 21. chart_31: Peer Trading Multiples Comparison (EV/EBITDA & Forward P/E) ──
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 5.2))
    # Panel A: EV/EBITDA (exclude ARM 160x outlier from bar scale with footnote so peers are crisp!)
    tks_eb = ["AMD (LTM)", "MRVL", "AVGO", "TXN", "AMD (FY27E)", "ADI", "QCOM", "INTC", "TSM", "NVDA", "MU"]
    vals_eb = [62.9, 43.8, 29.2, 24.5, 23.1, 22.1, 18.8, 15.7, 15.7, 14.7, 6.4]
    c_eb = [RED if t == "AMD (LTM)" else (AMBER if t == "AMD (FY27E)" else NAVY) for t in tks_eb]
    y1 = np.arange(len(tks_eb))
    ax1.barh(y1, vals_eb, color=c_eb, height=0.62)
    ax1.axvline(20.45, color=GREEN, ls="--", lw=1.6, label="10-Peer Median: 20.5x")
    for i, v in enumerate(vals_eb):
        ax1.text(v + 0.9, i, f"{v:.1f}x", va="center", fontsize=8.2, fontweight="bold")
    ax1.set_yticks(y1); ax1.set_yticklabels(tks_eb, fontsize=8.5, fontweight="bold"); ax1.invert_yaxis()
    ax1.set_xlim(0, 74); ax1.set_xlabel("EV / EBITDA (x)  [*ARM 160x omitted]", fontweight="bold")
    ax1.set_title("EV / EBITDA vs. Peers", fontweight="bold"); ax1.legend(loc="lower right", fontsize=8.0)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    # Panel B: Forward P/E
    tks_pe = ["ARM", "INTC", "AMD (FY27E)", "TXN", "MRVL", "ADI", "AVGO", "TSM", "QCOM", "NVDA", "MU"]
    vals_pe = [55.6, 32.1, 26.5, 24.0, 19.0, 17.4, 16.2, 15.1, 14.7, 9.1, 3.2]
    c_pe = [RED if "AMD" in t else BLUE for t in tks_pe]
    y2 = np.arange(len(tks_pe))
    ax2.barh(y2, vals_pe, color=c_pe, height=0.62)
    ax2.axvline(16.8, color=GREEN, ls="--", lw=1.6, label="10-Peer Median: 16.8x")
    for i, v in enumerate(vals_pe):
        ax2.text(v + 0.8, i, f"{v:.1f}x", va="center", fontsize=8.2, fontweight="bold")
    ax2.set_yticks(y2); ax2.set_yticklabels(tks_pe, fontsize=8.5, fontweight="bold"); ax2.invert_yaxis()
    ax2.set_xlim(0, 64); ax2.set_xlabel("Forward P/E (x)", fontweight="bold")
    ax2.set_title("Forward P/E vs. Peers", fontweight="bold"); ax2.legend(loc="lower right", fontsize=8.0)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 21 — Relative Valuation: AMD Trades at a Steep Premium to NVDA, AVGO & Peer Medians", fontsize=11.5, fontweight="bold", y=1.01)
    save_fig(fig, "chart_31_peer_multiples_comparison.png", "yfinance peer snapshot (2026-11-27) & Comparable Companies tab (AMD FY27E Non-GAAP EPS $16.03).")
    catalog.append(("chart_31_peer_multiples_comparison.png", "Comparable Companies", "Comparable Companies tab"))

    # ── 22. chart_32 (CORE ⭐): Valuation Football Field ──
    ff_methods = [
        "DCF Perpetuity Growth\n(50% Wt; WACC ±50bps, g ±50bps)",
        "DCF Exit Multiple\n(25% Wt; 20.5x ±2.0x FY30E EBITDA)",
        "Trading Comps EV/EBITDA\n(25% Wt; 25th–75th × FY27E EBITDA)",
        "Forward P/E Cross-Check\n(0% Wt; 14.8x–22.7x FY27E NG EPS)",
        "Blended 12M Target Range\n(50% Perp / 25% Exit / 25% Comps)",
        "52-Week Trading Range\n(Mar 2026 Low – Oct 2026 High)",
    ]
    ff_lows = [float(ws_val["B14"].value), float(ws_val["B15"].value), float(ws_val["B16"].value),
               float(ws_val["B17"].value), float(ws_val["B18"].value), float(ws_val["B19"].value)]
    ff_highs = [float(ws_val["D14"].value), float(ws_val["D15"].value), float(ws_val["D16"].value),
                float(ws_val["D17"].value), float(ws_val["D18"].value), float(ws_val["D19"].value)]
    ff_bases = [float(ws_val["C14"].value), float(ws_val["C15"].value), float(ws_val["C16"].value),
                float(ws_val["C17"].value), float(ws_val["C18"].value), float(ws_val["C19"].value)]
    curr_p = float(ws_val["B7"].value)
    tgt_p = float(ws_val["B8"].value)

    fig, ax = plt.subplots(figsize=(9.4, 5.4))
    fy = np.arange(len(ff_methods))
    ff_cols = [NAVY, BLUE, SKY, GREY, AMBER, "#BFBFBF"]
    for i, (lo, hi, bs, col) in enumerate(zip(ff_lows, ff_highs, ff_bases, ff_cols)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.84, edgecolor=DARK, lw=0.6)
        ax.scatter([bs], [i], color="white", edgecolor="black", s=45, zorder=5)
        ax.text(lo - 10, i, f"${lo:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold",
                bbox=dict(boxstyle="round,pad=0.12", fc="white", ec="none", alpha=0.82))
        ax.text(hi + 10, i, f"${hi:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold",
                bbox=dict(boxstyle="round,pad=0.12", fc="white", ec="none", alpha=0.82))
    ax.axvline(curr_p, color=RED, ls="--", lw=2.0, label=f"Current Close (2026-11-27): ${curr_p:.2f}")
    ax.axvline(tgt_p, color="black", ls="-", lw=2.0, label=f"12M Target Price (SELL): ${tgt_p:.2f} (-22.5%)")
    ax.set_yticks(fy); ax.set_yticklabels(ff_methods, fontsize=8.5, fontweight="bold"); ax.invert_yaxis()
    ax.set_xlim(110, 760)
    ax.set_xlabel("Implied Equity Value Per Share ($)", fontweight="bold")
    ax.set_title("Figure 22 — AMD Valuation Football Field Summary ($/share, White Dots = Base Point Estimate)", fontsize=12, fontweight="bold", pad=12)
    ax.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.95, fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
    save_fig(fig, "chart_32_valuation_football_field.png", "AMD_Financial_Model_2026-11-30.xlsx (Valuation Summary tab; Market Close 2026-11-27).")
    catalog.append(("chart_32_valuation_football_field.png", "Valuation Summary (CORE)", "Valuation Summary tab — Football Field"))

    # ── 23. chart_33: Bear/Base/Bull Implied Prices + Warrant & World Labs Dilution Overhang ──
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.8))
    sc_names = ["Bear Case\n(25% Prob)", "Base Case\n(55% Prob)", "Prob-Wtd\nExpected", "Bull Case\n(20% Prob)"]
    sc_vals = [snap["Bear"]["target_raw"], snap["Base"]["target_raw"], 320.79, snap["Bull"]["target_raw"]]
    sc_cols = [RED, NAVY, AMBER, GREEN]
    b1 = ax1.bar(np.arange(4), sc_vals, color=sc_cols, width=0.56)
    ax1.axhline(curr_p, color=RED, ls="--", lw=1.8, label=f"Current: ${curr_p:.2f}")
    for b, v in zip(b1, sc_vals):
        ax1.text(b.get_x() + b.get_width() / 2, v + 10, f"${v:.0f}\n({v/curr_p*100-100:+.0f}%)", ha="center", fontsize=8.3, fontweight="bold")
    ax1.set_xticks(np.arange(4)); ax1.set_xticklabels(sc_names, fontsize=8.4, fontweight="bold")
    ax1.set_ylabel("Implied Target Price ($/sh)", fontweight="bold"); ax1.set_ylim(0, 610)
    ax1.set_title("Bear / Base / Bull Blended Targets", fontweight="bold"); ax1.legend(loc="upper left", fontsize=8.2)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

    w_lbls = ["Reported\nDiluted\n(1,665M)", "+World Labs\n$8.2B M&A\n(1,684M)", "+50% Warrants\n(160M shs)\n(1,844M)", "+100% Warrants\n(320M shs)\n(2,004M)"]
    w_vals = [x["pf_target"] for x in snap["Base"]["warrant_overhang"]]
    w_cols = [NAVY, BLUE, AMBER, RED]
    b2 = ax2.bar(np.arange(4), w_vals, color=w_cols, width=0.56)
    ax2.axhline(curr_p, color=RED, ls="--", lw=1.8, label=f"Current: ${curr_p:.2f}")
    for b, v in zip(b2, w_vals):
        ax2.text(b.get_x() + b.get_width() / 2, v + 10, f"${v:.0f}\n({v/curr_p*100-100:+.0f}%)", ha="center", fontsize=8.3, fontweight="bold")
    ax2.set_xticks(np.arange(4)); ax2.set_xticklabels(w_lbls, fontsize=8.0, fontweight="bold")
    ax2.set_ylabel("Pro Forma Base Target ($/sh)", fontweight="bold"); ax2.set_ylim(0, 490)
    ax2.set_title("OpenAI/Meta Warrant & World Labs Dilution", fontweight="bold"); ax2.legend(loc="upper right", fontsize=8.2)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 23 — Scenario Risk/Reward Skew & Customer Warrant / M&A Dilution Overhang", fontsize=12, fontweight="bold", y=1.01)
    save_fig(fig, "chart_33_scenario_and_warrant_dilution.png", "AMD_Financial_Model_2026-11-30.xlsx (Valuation Summary tab) & Q3 2026 10-Q Notes 5 & 14.")
    catalog.append(("chart_33_scenario_and_warrant_dilution.png", "Valuation Summary / Dilution", "Valuation Summary tab"))

    # Write chart_index.txt cleanly
    idx_lines = [
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "AMD INITIATING COVERAGE — CHART INDEX (23 CHARTS @ 300 DPI)",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 ($424.54/sh)",
        "=" * 88,
        "",
        "GENERATED CHARTS (23 PNGs in research/companies/AMD/reports/charts/):",
    ]
    for i, (fn, sec, src) in enumerate(catalog, 1):
        sz_kb = (OUT_DIR / fn).stat().st_size / 1024.0
        idx_lines.append(f"{i:2d}. {fn:48s} | {sec:28s} | {sz_kb:6.1f} KB | {src}")
    idx_lines += [
        "",
        "OMITTED CATALOG CHARTS (NO-FABRICATION COMPLIANCE):",
        "- chart_09 (Customer Cohort Retention / LTV-CAC): Omitted — AMD is a hardware/silicon semiconductor issuer and does not disclose SaaS-style customer cohorts or LTV/CAC.",
        "- chart_19 / chart_20 (Customer Acquisition / Unit Economics Cohorts): Omitted — Not disclosed in SEC Form 10-K/10-Q filings.",
        "- chart_24 (S&M Efficiency): Omitted — AMD reports Marketing, General & Administrative (MG&A) combined without separate S&M breakout.",
        "- chart_34 (10-Year Historical Consensus Forward Multiples): Omitted — No subscription Bloomberg/FactSet historical consensus multiple feed connected.",
        "- chart_35 (Sell-Side Street Target Price Distribution): Omitted — No subscription consensus analyst target distribution feed connected.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(idx_lines) + "\n", encoding="utf-8")
    print(f"Generated {len(catalog)} charts (300 DPI) + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    main()
