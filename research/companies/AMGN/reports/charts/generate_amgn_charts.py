#!/usr/bin/env python3
"""
Generate 21 institutional 300 DPI PNG charts + chart_index.txt for Amgen Inc. (NASDAQ: AMGN).
All figures pulled programmatically from reconciled model_snapshot.json & market_data.json.
"""

from __future__ import annotations

import json
from datetime import datetime
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.dates as mdates
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import numpy as np
import pandas as pd
import seaborn as sns
from PIL import Image

REPO_ROOT = Path("/home/antigravity/edipal/equity-research")
AMGN_DIR = REPO_ROOT / "research" / "companies" / "AMGN"
OUT_DIR = AMGN_DIR / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

SNAP = json.loads((AMGN_DIR / "data" / "model_snapshot.json").read_text(encoding="utf-8"))
MKT = json.loads((AMGN_DIR / "data" / "market_data.json").read_text(encoding="utf-8"))

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["text.parse_math"] = False
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
PALE = "#BDD7EE"
GREEN = "#2E8B57"
TEAL = "#1B9E77"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
DARK = "#262626"
GOLD = "#D4A017"
PURPLE = "#6A3D9A"

CHART_INDEX: list[tuple[str, str, str, str]] = []


def save_fig(fig, filename: str, section: str, caption: str, source: str) -> None:
    fig.text(0.06, 0.012, f"Source: {source}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / filename
    fig.tight_layout(rect=(0.0, 0.035, 1.0, 1.0))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    with Image.open(out) as im:
        w, h = im.size
    size_kb = out.stat().st_size / 1024.0
    CHART_INDEX.append((filename, section, caption, f"{source} ({w}x{h}px, {size_kb:.0f} KB)"))


def style_ax(ax) -> None:
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis="y", alpha=0.35, linestyle="--")
    ax.grid(axis="x", visible=False)


def build_all_charts() -> None:
    hl = SNAP["headline"]
    periods_all = SNAP["periods"]  # 11: FY21A..FY25A, LTM Q3 26, FY26E..FY30E
    # Annual 10 periods (exclude LTM Q3 26 index 5 for clean annual time-series!)
    ann_idx = [0, 1, 2, 3, 4, 6, 7, 8, 9, 10]
    ann_lbl = [periods_all[i] for i in ann_idx]
    # FY23A..FY30E (indices 2,3,4, 6,7,8,9,10)
    p8_idx = [2, 3, 4, 6, 7, 8, 9, 10]
    p8_lbl = [periods_all[i] for i in p8_idx]

    # -------------------------------------------------------------------------
    # CHART 01: 12-Month Stock Price Performance vs. 50D/200D MA & Target
    # -------------------------------------------------------------------------
    hist = [r for r in MKT["tickers"]["AMGN"]["history"] if r["date"] <= "2026-11-27"]
    df_px = pd.DataFrame(hist)
    df_px["date"] = pd.to_datetime(df_px["date"])
    df_px["ma50"] = df_px["close"].rolling(50).mean()
    df_px["ma200"] = df_px["close"].rolling(200).mean()
    df_1y = df_px[df_px["date"] >= pd.Timestamp("2025-11-27")].copy()

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    ax.plot(df_1y["date"], df_1y["close"], color=NAVY, lw=2.2, label=f"AMGN Close (${hl['current_price']:.2f})")
    ax.plot(df_1y["date"], df_1y["ma50"], color=ORANGE, lw=1.3, linestyle="--", label="50-Day MA")
    ax.plot(df_1y["date"], df_1y["ma200"], color=GREY, lw=1.3, linestyle=":", label="200-Day MA")
    ax.axhline(hl["target_rounded"], color=GREEN, lw=1.6, linestyle="-.", label=f"12M Target: ${hl['target_rounded']:.0f} (+12.4%, HOLD)")
    ax.fill_between(df_1y["date"], df_1y["close"].min() * 0.96, df_1y["close"], color=PALE, alpha=0.25)
    ax.set_ylabel("Share Price ($)", fontweight="bold", fontsize=10.5)
    ax.set_title("Figure 1 — Amgen Inc. (NASDAQ: AMGN) 12-Month Share Price vs. 12M Target", fontweight="bold", fontsize=12.5, pad=12, color=NAVY)
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    style_ax(ax)
    save_fig(fig, "chart_01_stock_price_1y.png", "Page 1 Summary",
             "Figure 1 — AMGN 12-Month Share Price Performance vs. Moving Averages & 12M Target",
             "Yahoo Finance (daily closes through 2026-11-27) & Analyst Estimates [ASSUMPTION].")

    # -------------------------------------------------------------------------
    # CHART 02: 12-Month Relative Performance vs. S&P 500, IBB & XLV
    # -------------------------------------------------------------------------
    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    amgn_s = df_1y.set_index("date")["close"]
    amgn_idx = amgn_s / amgn_s.iloc[0] * 100.0
    ax.plot(amgn_idx.index, amgn_idx.values, color=NAVY, lw=2.4, label=f"AMGN ({amgn_idx.iloc[-1]-100:+.1f}%)")
    for bm, col, lbl in [("^GSPC", BLUE, "S&P 500"), ("IBB", GREEN, "IBB Biotech ETF"), ("XLV", ORANGE, "XLV Healthcare ETF")]:
        bh = [r for r in MKT["benchmarks"][bm]["history"] if "2025-11-27" <= r["date"] <= "2026-11-27"]
        bdf = pd.DataFrame(bh)
        bdf["date"] = pd.to_datetime(bdf["date"])
        bs = bdf.set_index("date")["close"]
        bidx = bs / bs.iloc[0] * 100.0
        ax.plot(bidx.index, bidx.values, color=col, lw=1.6, linestyle="--" if bm != "^GSPC" else "-", label=f"{lbl} ({bidx.iloc[-1]-100:+.1f}%)")
    ax.axhline(100, color="#888888", lw=0.9, linestyle=":")
    ax.set_ylabel("Indexed Price (Nov 2025 = 100)", fontweight="bold", fontsize=10.5)
    ax.set_title("Figure 2 — 12-Month Relative Performance: AMGN vs. S&P 500, IBB & XLV", fontweight="bold", fontsize=12.5, pad=12, color=NAVY)
    ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    style_ax(ax)
    save_fig(fig, "chart_02_relative_performance_1y.png", "Page 1 / Market",
             "Figure 2 — 12-Month Relative Stock Performance (Rebased to 100)",
             "Yahoo Finance daily closing prices through 2026-11-27.")

    # -------------------------------------------------------------------------
    # CHART 03 ⭐: Revenue by Commercial Pillar & Pipeline (Stacked Area)
    # -------------------------------------------------------------------------
    rp = SNAP["rev_pillars"]
    pillar_keys = [
        ("General Medicine (Repatha, EVENITY, Prolia)", "General Medicine", NAVY),
        ("Rare Disease (TEPEZZA, KRYSTEXXA — excl. UPLIZNA in Other)", "Rare Disease (Tepezza/Krystexxa)", BLUE),
        ("Inflammation (TEZSPIRE, Otezla, ENBREL)", "Inflammation", LTBLUE),
        ("Oncology, Biosimilars & Established (incl. UPLIZNA/IMDELLTRA/PAVBLU)", "Oncology, Biosimilars & UPLIZNA/IMDELLTRA", TEAL),
        ("Late-Stage Pipeline (MariTide + Olpasiran/Dazodalibep/Xaluritamig) [ASSUMPTION]", "MariTide & Late-Stage Pipeline [ASSUMPTION]", ORANGE),
        ("Other Revenues (Royalties & Collaboration)", "Other Revenues", GREY),
    ]
    x = np.arange(len(p8_lbl))
    stacks = [[(rp[k][i] or 0) / 1000.0 for i in p8_idx] for k, _, _ in pillar_keys]
    fig, ax = plt.subplots(figsize=(9.5, 5.2))
    ax.stackplot(x, *stacks, labels=[lbl for _, lbl, _ in pillar_keys], colors=[c for _, _, c in pillar_keys], alpha=0.88)
    ax.axvline(2.5, color=DARK, linestyle="--", lw=1.3)
    ax.text(2.62, 52.0, "Projected (Base Case) →", fontsize=9.2, fontweight="bold", color=DARK)
    totals = [sum(s[i] for s in stacks) for i in range(len(p8_lbl))]
    for i, t in enumerate(totals):
        ax.text(i, t + 0.8, f"${t:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(p8_lbl, fontsize=9.5)
    ax.set_ylim(0, 59)
    ax.set_ylabel("Total Revenue ($ Billions)", fontweight="bold", fontsize=10.5)
    ax.set_title("Figure 3 — Revenue by Commercial Pillar & Late-Stage Pipeline (FY2023A–FY2030E)", fontweight="bold", fontsize=12.5, pad=12, color=NAVY)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.2)
    style_ax(ax)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "Financial Analysis (Core ⭐)",
             "Figure 3 — Revenue by Commercial Pillar & Pipeline (Stacked Area, FY2023A–FY2030E)",
             "FY2025 10-K Note 3, Q3 2026 10-Q Note 3 & AMGN Financial Model [ASSUMPTION].")

    # -------------------------------------------------------------------------
    # CHART 04 ⭐: Revenue by Geography (U.S. vs. ROW Stacked Bar)
    # -------------------------------------------------------------------------
    us_vals = [(SNAP["rev_geo"]["US"][i] or 0) / 1000.0 for i in p8_idx]
    row_vals = [(SNAP["rev_geo"]["ROW"][i] or 0) / 1000.0 for i in p8_idx]
    us_pct = [(SNAP["rev_geo"]["US_pct"][i] or 0) * 100.0 for i in p8_idx]

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    w = 0.58
    ax.bar(x, us_vals, width=w, color=NAVY, label="United States (U.S.)")
    ax.bar(x, row_vals, width=w, bottom=us_vals, color=LTBLUE, label="Rest of World (ROW)")
    ax.axvline(2.5, color=DARK, linestyle="--", lw=1.2)
    for i, (u, rw, p) in enumerate(zip(us_vals, row_vals, us_pct)):
        ax.text(i, u + rw + 0.7, f"${u+rw:.1f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
        ax.text(i, u / 2, f"{p:.1f}%", ha="center", va="center", fontsize=8.5, color="white", fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(p8_lbl, fontsize=9.5)
    ax.set_ylim(0, 60)
    ax.set_ylabel("Total Revenue ($ Billions)", fontweight="bold", fontsize=10.5)
    ax.set_title("Figure 4 — Revenue by Geography: U.S. vs. Rest of World (FY2023A–FY2030E)", fontweight="bold", fontsize=12.5, pad=12, color=NAVY)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
    style_ax(ax)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Financial Analysis (Core ⭐)",
             "Figure 4 — Revenue by Geography: U.S. vs. ROW (Stacked Bar, FY2023A–FY2030E)",
             "FY2025 10-K Note 3, Q3 2026 10-Q Note 3 & AMGN Financial Model [ASSUMPTION].")

    # -------------------------------------------------------------------------
    # CHART 05: Portfolio Transformation — Growth Engines vs. LOE/IRA Cliff
    # -------------------------------------------------------------------------
    prods = SNAP["rev_products"]
    p6_idx = [4, 6, 7, 8, 9, 10]  # FY25A..FY30E
    p6_lbl = [periods_all[i] for i in p6_idx]
    loe_keys = ["Prolia (denosumab — LOE)", "XGEVA (denosumab — LOE)", "ENBREL (etanercept — IRA '26)", "Otezla (apremilast — IRA '27)"]
    grow_keys = ["Repatha (evolocumab)", "EVENITY (romosozumab)", "TEZSPIRE (tezepelumab — U.S.)", "BLINCYTO (blinatumomab)",
                 "TEPEZZA (teprotumumab)", "KRYSTEXXA (pegloticase)", "Other Products (UPLIZNA, IMDELLTRA, PAVBLU, Biosim, TAVNEOS)"]
    pipe_keys = ["MariTide (maridebart cafraglutide — Obesity/T2D) [ASSUMPTION]",
                 "Other Late-Stage Pipeline (Olpasiran/Dazodalibep/Xaluritamig/Biosim) [ASSUMPTION]"]
    loe_s = [sum(prods[k][i] for k in loe_keys) / 1000.0 for i in p6_idx]
    grow_s = [sum(prods[k][i] for k in grow_keys) / 1000.0 for i in p6_idx]
    pipe_s = [sum(prods[k][i] for k in pipe_keys) / 1000.0 for i in p6_idx]

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    x6 = np.arange(len(p6_lbl))
    bw = 0.27
    ax.bar(x6 - bw, grow_s, width=bw, color=NAVY, label="Core Growth Franchises (Repatha, Evenity, Tezspire, Blincyto, Rare, Other/Biosim)")
    ax.bar(x6, loe_s, width=bw, color=RED, alpha=0.85, label="LOE / IRA Headwinds (Prolia, XGEVA, ENBREL, Otezla)")
    ax.bar(x6 + bw, pipe_s, width=bw, color=GREEN, label="MariTide & Late-Stage Pipeline [ASSUMPTION]")
    for i in range(len(p6_lbl)):
        ax.text(i - bw, grow_s[i] + 0.5, f"${grow_s[i]:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(i, loe_s[i] + 0.5, f"${loe_s[i]:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=RED)
        if pipe_s[i] > 0.05:
            ax.text(i + bw, pipe_s[i] + 0.5, f"${pipe_s[i]:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=GREEN)
    ax.set_xticks(x6)
    ax.set_xticklabels(p6_lbl, fontsize=9.5)
    ax.set_ylim(0, 42)
    ax.set_ylabel("Product Sales ($ Billions)", fontweight="bold", fontsize=10.5)
    ax.set_title("Figure 5 — Portfolio Inflection: Core Growth & Pipeline Overpowering LOE/IRA Cliff", fontweight="bold", fontsize=12.2, pad=12, color=NAVY)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
    style_ax(ax)
    save_fig(fig, "chart_05_growth_engines_vs_loe_bridge.png", "Company 101 / Products",
             "Figure 5 — Core Growth Engines & Pipeline vs. LOE/IRA Erosion (FY2025A–FY2030E)",
             "FY2025 10-K Note 3 & AMGN Financial Model (Base Case) [ASSUMPTION].")

    # -------------------------------------------------------------------------
    # CHART 06: Q3 2026 YoY Product Growth Across 16 Franchises
    # -------------------------------------------------------------------------
    q3_data = [
        ("UPLIZNA", 191, 451), ("IMDELLTRA", 128, 406), ("TEZSPIRE", 43, 538), ("PAVBLU", 41, 300),
        ("EVENITY", 39, 751), ("Repatha", 37, 1085), ("WEZLANA", 36, 60), ("KRYSTEXXA", 31, 419),
        ("BLINCYTO", 27, 496), ("AMJEVITA", 24, 191), ("Vectibix", 18, 335), ("ENBREL", 5, 611),
        ("TEPEZZA", -6, 526), ("KYPROLIS", -8, 330), ("Otezla", -18, 481), ("Prolia", -45, 632), ("XGEVA", -47, 288),
    ]
    q3_data = q3_data[::-1]
    fig, ax = plt.subplots(figsize=(9.2, 5.8))
    ys = np.arange(len(q3_data))
    vals = [d[1] for d in q3_data]
    cols = [GREEN if v >= 20 else (BLUE if v >= 0 else RED) for v in vals]
    ax.barh(ys, vals, color=cols, height=0.68, alpha=0.88)
    ax.axvline(0, color=DARK, lw=1.0)
    for i, (nm, g, rev) in enumerate(q3_data):
        if g >= 0:
            ax.text(g + 3, i, f"+{g}% (${rev:,}M)", va="center", ha="left", fontsize=8.3, fontweight="bold", color=DARK)
        else:
            ax.text(g - 3, i, f"{g}% (${rev:,}M)", va="center", ha="right", fontsize=8.3, fontweight="bold", color=RED)
    ax.set_yticks(ys)
    ax.set_yticklabels([d[0] for d in q3_data], fontsize=9.2, fontweight="bold")
    ax.set_xlim(-82, 232)
    ax.set_xlabel("Q3 2026 YoY Product Sales Growth (%)", fontweight="bold", fontsize=10.5)
    ax.set_title("Figure 6 — Q3 2026 YoY Sales Growth by Product (17 Products Growing Double Digits)", fontweight="bold", fontsize=12.2, pad=12, color=NAVY)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    save_fig(fig, "chart_06_q3_2026_product_growth_bars.png", "Company 101 / Products",
             "Figure 6 — Q3 2026 YoY Product Sales Growth & Revenue Scale",
             "Amgen Inc. Q3 2026 Earnings Release (2026-11-03) & Q3 2026 Form 10-Q Note 3.")

    # -------------------------------------------------------------------------
    # CHART 07: Quarterly Revenue & GAAP Operating Margin Inflection (Q1 '25 – Q3 '26)
    # -------------------------------------------------------------------------
    q_lbls = ["Q1 '25", "Q2 '25", "Q3 '25", "Q4 '25", "Q1 '26", "Q2 '26", "Q3 '26"]
    # Q4 25 = FY25 - 9M25: Rev = 36,751 - 26,885 = 9,866; EBIT = 9,080 - 6,360 = 2,720
    q_revs = [8.149, 9.179, 9.557, 9.866, 8.618, 10.054, 10.365]
    q_ebit_m = [1178/8149*100, 2656/9179*100, 2526/9557*100, 2720/9866*100, 2666/8618*100, 3514/10054*100, 3710/10365*100]

    fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
    xq = np.arange(len(q_lbls))
    bars = ax1.bar(xq, q_revs, width=0.55, color=[LTBLUE]*4 + [NAVY]*3, label="Quarterly Total Revenue ($B)")
    for i, v in enumerate(q_revs):
        ax1.text(i, v + 0.18, f"${v:.2f}B", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 12.2)
    ax1.set_ylabel("Total Revenue ($ Billions)", fontweight="bold", fontsize=10.5, color=NAVY)
    ax1.set_xticks(xq)
    ax1.set_xticklabels(q_lbls, fontsize=9.5, fontweight="bold")
    style_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(xq, q_ebit_m, color=ORANGE, marker="o", lw=2.4, markersize=7, label="GAAP Operating Margin (%)")
    for i, m in enumerate(q_ebit_m):
        ax2.text(i, m + 1.4, f"{m:.1f}%", ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=ORANGE)
    ax2.set_ylim(0, 46)
    ax2.set_ylabel("GAAP Operating Margin (%)", fontweight="bold", fontsize=10.5, color=ORANGE)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 7 — Quarterly Revenue Scale & GAAP Operating Margin Inflection (Q1 '25 – Q3 '26)", fontweight="bold", fontsize=12.0, pad=12, color=NAVY)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    save_fig(fig, "chart_07_quarterly_inflection_2025_2026.png", "Financial Performance",
             "Figure 7 — Quarterly Revenue & GAAP Operating Margin Inflection (Q1 2025 – Q3 2026)",
             "Amgen Inc. FY2025 Form 10-K & Q1–Q3 2026 Form 10-Q SEC filings.")

    # -------------------------------------------------------------------------
    # CHART 08: Consolidated Revenue ($B) & YoY Growth % (FY21A–FY30E)
    # -------------------------------------------------------------------------
    revs_10 = [SNAP["is"]["total_rev"][i] / 1000.0 for i in ann_idx]
    gr_10 = [(SNAP["is"]["rev_growth"][i] or 0) * 100.0 for i in ann_idx]

    fig, ax1 = plt.subplots(figsize=(9.4, 5.0))
    x10 = np.arange(len(ann_lbl))
    ax1.bar(x10, revs_10, width=0.58, color=[NAVY]*5 + [BLUE]*5, label="Total Revenue ($B)")
    ax1.axvline(4.5, color=DARK, linestyle="--", lw=1.2)
    for i, v in enumerate(revs_10):
        ax1.text(i, v + 0.8, f"${v:.1f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 62)
    ax1.set_ylabel("Total Revenue ($ Billions)", fontweight="bold", fontsize=10.5, color=NAVY)
    ax1.set_xticks(x10)
    ax1.set_xticklabels(ann_lbl, fontsize=9, rotation=20)
    style_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x10[1:], gr_10[1:], color=ORANGE, marker="s", lw=2.2, markersize=6, label="YoY Revenue Growth (%)")
    for i in range(1, len(ann_lbl)):
        ax2.text(i, gr_10[i] + 0.9, f"{gr_10[i]:+.1f}%", ha="center", va="bottom", fontsize=8, fontweight="bold", color=ORANGE)
    ax2.set_ylim(0, 26)
    ax2.set_ylabel("YoY Growth (%)", fontweight="bold", fontsize=10.5, color=ORANGE)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 8 — Consolidated Revenue & YoY Growth Trajectory (FY2021A–FY2030E)", fontweight="bold", fontsize=12.2, pad=12, color=NAVY)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    save_fig(fig, "chart_08_revenue_and_growth_trajectory.png", "Financial Projections",
             "Figure 8 — Consolidated Total Revenue & YoY Growth (FY2021A–FY2030E)",
             "SEC XBRL FY2021–FY2025 10-Ks & AMGN Financial Model (Base Case) [ASSUMPTION].")

    # -------------------------------------------------------------------------
    # CHART 09: Structural Margin Expansion (Gross, EBIT, EBITDA, Non-GAAP Op)
    # -------------------------------------------------------------------------
    gm_10 = [SNAP["is"]["gross_margin"][i] * 100.0 for i in ann_idx]
    ebit_10 = [SNAP["is"]["ebit_margin"][i] * 100.0 for i in ann_idx]
    ebitda_10 = [SNAP["is"]["ebitda_margin"][i] * 100.0 for i in ann_idx]
    ng_op_10 = [SNAP["is"]["ng_opinc"][i] / SNAP["is"]["total_rev"][i] * 100.0 for i in ann_idx]

    fig, ax = plt.subplots(figsize=(9.4, 5.0))
    ax.plot(x10, gm_10, marker="o", lw=2.2, color=NAVY, label="GAAP Gross Margin (%)")
    ax.plot(x10, ebitda_10, marker="s", lw=2.2, color=TEAL, label="GAAP EBITDA Margin (%, SBC Expensed)")
    ax.plot(x10, ng_op_10, marker="^", lw=2.0, linestyle="--", color=ORANGE, label="Non-GAAP Operating Margin (%)")
    ax.plot(x10, ebit_10, marker="D", lw=2.4, color=BLUE, label="GAAP EBIT Margin (%)")
    ax.axvline(4.5, color=DARK, linestyle="--", lw=1.1)
    for i in (0, 4, 5, 9):
        ax.text(i, ebit_10[i] - 3.2, f"{ebit_10[i]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=BLUE)
        ax.text(i, gm_10[i] + 1.6, f"{gm_10[i]:.1f}%", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax.set_xticks(x10)
    ax.set_xticklabels(ann_lbl, fontsize=9, rotation=20)
    ax.set_ylim(15, 86)
    ax.set_ylabel("Margin (% of Total Revenues)", fontweight="bold", fontsize=10.5)
    ax.set_title("Figure 9 — Structural Margin Expansion & GAAP-to-Non-GAAP Convergence (FY21A–FY30E)", fontweight="bold", fontsize=12.0, pad=12, color=NAVY)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.6)
    style_ax(ax)
    save_fig(fig, "chart_09_margin_expansion_convergence.png", "Financial Projections",
             "Figure 9 — Profitability Margins: Gross, GAAP EBIT, GAAP EBITDA & Non-GAAP Operating",
             "FY2025 10-K, Q3 2026 10-Q Note 8 & AMGN Financial Model [ASSUMPTION].")

    # -------------------------------------------------------------------------
    # CHART 10: Intangible Amortization Step-Down & GAAP vs. Non-GAAP EPS
    # -------------------------------------------------------------------------
    amort_10 = [SNAP["is"]["amort"][i] / 1000.0 for i in ann_idx]
    geps_10 = [SNAP["is"]["gaap_eps"][i] for i in ann_idx]
    ngeps_10 = [SNAP["is"]["ng_eps"][i] for i in ann_idx]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.6))
    ax1.bar(x10, amort_10, width=0.6, color=[GREY]*5 + [LTBLUE]*5)
    ax1.axvline(4.5, color=DARK, linestyle="--", lw=1.1)
    for i, v in enumerate(amort_10):
        ax1.text(i, v + 0.12, f"${v:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax1.set_xticks(x10)
    ax1.set_xticklabels([l.replace("FY20", "'") for l in ann_lbl], fontsize=8.5)
    ax1.set_ylim(0, 5.7)
    ax1.set_ylabel("Intangible Amortization ($B)", fontweight="bold", fontsize=10)
    ax1.set_title("Acquired Intangible Amort. Step-Down (Note 8)", fontweight="bold", fontsize=10.8, color=NAVY)
    style_ax(ax1)

    ax2.plot(x10, ngeps_10, marker="s", lw=2.2, color=NAVY, label="Non-GAAP Diluted EPS ($)")
    ax2.plot(x10, geps_10, marker="o", lw=2.2, color=TEAL, label="GAAP Diluted EPS ($)")
    ax2.fill_between(x10, geps_10, ngeps_10, color=PALE, alpha=0.4, label="GAAP/Non-GAAP Gap")
    ax2.axvline(4.5, color=DARK, linestyle="--", lw=1.1)
    for i in (4, 5, 9):
        ax2.text(i, ngeps_10[i] + 1.0, f"${ngeps_10[i]:.2f}", ha="center", fontsize=8, fontweight="bold", color=NAVY)
        ax2.text(i, geps_10[i] - 2.3, f"${geps_10[i]:.2f}", ha="center", fontsize=8, fontweight="bold", color=TEAL)
    ax2.set_xticks(x10)
    ax2.set_xticklabels([l.replace("FY20", "'") for l in ann_lbl], fontsize=8.5)
    ax2.set_ylim(4, 43)
    ax2.set_ylabel("Diluted EPS ($/share)", fontweight="bold", fontsize=10)
    ax2.set_title("GAAP vs. Non-GAAP Diluted EPS Convergence", fontweight="bold", fontsize=10.8, color=NAVY)
    ax2.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
    style_ax(ax2)
    fig.suptitle("Figure 10 — Horizon Intangible Amortization Roll-Off Drives GAAP Earnings Convergence", fontweight="bold", fontsize=12.0, color=NAVY, y=1.01)
    save_fig(fig, "chart_10_intangible_amort_stepdown.png", "Financial Projections",
             "Figure 10 — Acquired Intangible Amortization Schedule & GAAP vs. Non-GAAP EPS",
             "Q3 2026 Form 10-Q Note 8 Schedule & AMGN Financial Model [ASSUMPTION].")

    # -------------------------------------------------------------------------
    # CHART 11: R&D Intensity (MARITIME Phase 3 Peak) & SBC Discipline
    # -------------------------------------------------------------------------
    rd_pct = [SNAP["is"]["rd"][i] / SNAP["is"]["total_rev"][i] * 100.0 for i in ann_idx]
    sbc_pct = [SNAP["is"]["sbc"][i] / SNAP["is"]["total_rev"][i] * 100.0 for i in ann_idx]
    rd_b = [SNAP["is"]["rd"][i] / 1000.0 for i in ann_idx]

    fig, ax1 = plt.subplots(figsize=(9.2, 4.8))
    ax1.bar(x10, rd_b, width=0.55, color=[LTBLUE]*5 + [NAVY]*5, alpha=0.85, label="R&D Expense ($B)")
    ax1.axvline(4.5, color=DARK, linestyle="--", lw=1.1)
    for i, v in enumerate(rd_b):
        ax1.text(i, v + 0.2, f"${v:.1f}B", ha="center", fontsize=8.2, fontweight="bold", color=NAVY)
    ax1.set_ylim(0, 12.0)
    ax1.set_ylabel("R&D Expense ($ Billions)", fontweight="bold", fontsize=10.5, color=NAVY)
    ax1.set_xticks(x10)
    ax1.set_xticklabels(ann_lbl, fontsize=9, rotation=20)
    style_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x10, rd_pct, color=ORANGE, marker="o", lw=2.2, label="R&D % of Revenue")
    ax2.plot(x10, sbc_pct, color=GREEN, marker="s", lw=2.0, linestyle="--", label="SBC % of Revenue (Strictly Expensed)")
    ax2.set_ylim(0, 26)
    ax2.set_ylabel("% of Total Revenues", fontweight="bold", fontsize=10.5)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 11 — R&D Investment Peak (MARITIME Phase 3) & Disciplined SBC Intensity", fontweight="bold", fontsize=12.0, pad=12, color=NAVY)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.6)
    save_fig(fig, "chart_11_rd_and_sbc_intensity.png", "Financial Analysis",
             "Figure 11 — R&D Expense ($B & % of Revenue) and Stock-Based Compensation Intensity",
             "FY2025 10-K, Q3 2026 10-Q & AMGN Financial Model [ASSUMPTION].")

    # -------------------------------------------------------------------------
    # CHART 12: Operating Cash Flow, CapEx & Levered Free Cash Flow
    # -------------------------------------------------------------------------
    cfo_10 = [SNAP["cf"]["cfo"][i] / 1000.0 for i in ann_idx]
    capex_10 = [abs(SNAP["cf"]["capex"][i]) / 1000.0 for i in ann_idx]
    fcf_10 = [SNAP["cf"]["fcf"][i] / 1000.0 for i in ann_idx]
    fcf_m10 = [SNAP["cf"]["fcf_margin"][i] * 100.0 for i in ann_idx]

    fig, ax1 = plt.subplots(figsize=(9.4, 5.0))
    bw = 0.28
    ax1.bar(x10 - bw, cfo_10, width=bw, color=NAVY, label="Operating Cash Flow ($B)")
    ax1.bar(x10, fcf_10, width=bw, color=TEAL, label="Levered Free Cash Flow ($B)")
    ax1.bar(x10 + bw, capex_10, width=bw, color=ORANGE, alpha=0.85, label="Capital Expenditures ($B)")
    ax1.axvline(4.5, color=DARK, linestyle="--", lw=1.1)
    for i, v in enumerate(fcf_10):
        ax1.text(i, v + 0.35, f"${v:.1f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=TEAL)
    ax1.set_ylim(0, 26)
    ax1.set_ylabel("Cash Flow ($ Billions)", fontweight="bold", fontsize=10.5)
    ax1.set_xticks(x10)
    ax1.set_xticklabels(ann_lbl, fontsize=9, rotation=20)
    style_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x10, fcf_m10, color=BLUE, marker="D", lw=2.0, linestyle="--", label="FCF Margin (%)")
    ax2.set_ylim(0, 48)
    ax2.set_ylabel("FCF Margin (%)", fontweight="bold", fontsize=10.5, color=BLUE)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 12 — Cash Flow Engine: CFO, CapEx & Levered Free Cash Flow (FY21A–FY30E)", fontweight="bold", fontsize=12.0, pad=12, color=NAVY)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.4)
    save_fig(fig, "chart_12_fcf_and_conversion.png", "Cash Flow Analysis",
             "Figure 12 — Operating Cash Flow, Capital Expenditures & Levered Free Cash Flow",
             "FY2025 10-K, Q3 2026 10-Q & AMGN Financial Model [ASSUMPTION].")

    # -------------------------------------------------------------------------
    # CHART 13: Post-Horizon Deleveraging Trajectory (Gross Debt, Cash, Net Debt/EBITDA)
    # -------------------------------------------------------------------------
    gd_10 = [SNAP["bs"]["gross_debt"][i] / 1000.0 for i in ann_idx]
    cash_10 = [SNAP["bs"]["cash"][i] / 1000.0 for i in ann_idx]
    nd_10 = [SNAP["bs"]["net_debt"][i] / 1000.0 for i in ann_idx]
    nlev_10 = [SNAP["bs"]["net_lev"][i] for i in ann_idx]

    fig, ax1 = plt.subplots(figsize=(9.4, 5.0))
    bw = 0.28
    ax1.bar(x10 - bw, gd_10, width=bw, color=NAVY, label="Total Gross Debt ($B)")
    ax1.bar(x10, nd_10, width=bw, color=RED, alpha=0.80, label="Net Debt ($B)")
    ax1.bar(x10 + bw, cash_10, width=bw, color=GREEN, alpha=0.85, label="Cash & Equivalents ($B)")
    ax1.axvline(4.5, color=DARK, linestyle="--", lw=1.1)
    ax1.set_ylim(0, 74)
    ax1.set_ylabel("Balance Sheet Debt / Cash ($ Billions)", fontweight="bold", fontsize=10.5)
    ax1.set_xticks(x10)
    ax1.set_xticklabels(ann_lbl, fontsize=9, rotation=20)
    style_ax(ax1)

    ax2 = ax1.twinx()
    ax2.plot(x10, nlev_10, color=ORANGE, marker="o", lw=2.5, markersize=7, label="Net Debt / GAAP EBITDA (x)")
    for i, lv in enumerate(nlev_10):
        ax2.text(i, lv + 0.16, f"{lv:.1f}x", ha="center", fontsize=8.2, fontweight="bold", color=ORANGE)
    ax2.set_ylim(0, 5.6)
    ax2.set_ylabel("Net Leverage (Net Debt / EBITDA)", fontweight="bold", fontsize=10.5, color=ORANGE)
    ax2.spines["top"].set_visible(False)
    ax2.grid(False)
    ax1.set_title("Figure 13 — Rapid Post-Horizon Deleveraging: Net Leverage Falls from 4.5x to 0.6x", fontweight="bold", fontsize=12.0, pad=12, color=NAVY)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True, facecolor="white", fontsize=8.4)
    save_fig(fig, "chart_13_deleveraging_and_debt_profile.png", "Balance Sheet & Credit",
             "Figure 13 — Post-Horizon Balance Sheet Repair: Debt, Cash & Net Leverage",
             "FY2025 10-K, Q3 2026 10-Q Note 9 & AMGN Financial Model [ASSUMPTION].")

    # -------------------------------------------------------------------------
    # CHART 14: Senior Note Maturity Wall (Q3 2026 10-Q Note 9)
    # -------------------------------------------------------------------------
    # Exact principal maturities from Q3 2026 10-Q Note 9 (as of 2026-09-30):
    mat_yrs = ["Q4 '26", "2027", "2028", "2029", "2030", "2031", "2032", "2033", "2036–40", "2041–50", "2051–97"]
    mat_amt = [0.630, 2.724, 4.984, 2.929, 4.000, 2.250, 1.987, 5.000, 4.666, 7.285, 19.310]  # Total = $55.765B principal!
    fig, ax = plt.subplots(figsize=(9.4, 4.7))
    xm = np.arange(len(mat_yrs))
    m_cols = [RED if i < 5 else (BLUE if i < 8 else NAVY) for i in range(len(mat_yrs))]
    ax.bar(xm, mat_amt, width=0.62, color=m_cols, alpha=0.9)
    for i, v in enumerate(mat_amt):
        ax.text(i, v + 0.35, f"${v:.1f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=DARK)
    ax.set_xticks(xm)
    ax.set_xticklabels(mat_yrs, fontsize=9, fontweight="bold")
    ax.set_ylim(0, 22.5)
    ax.set_ylabel("Principal Maturing ($ Billions)", fontweight="bold", fontsize=10.5)
    ax.set_title("Figure 14 — Long-Dated Debt Maturity Profile ($55.8B Principal as of Sept 30, 2026)", fontweight="bold", fontsize=12.0, pad=12, color=NAVY)
    ax.text(0.02, 0.88, "Red = 2026–2030 ($15.3B) | Well-laddered; >55% matures 2041–2097; $4.0B undrawn revolver",
            transform=ax.transAxes, fontsize=8.8, bbox=dict(boxstyle="round,pad=0.35", facecolor="#F2F2F2", edgecolor="#CCCCCC"))
    style_ax(ax)
    save_fig(fig, "chart_14_debt_maturity_wall.png", "Balance Sheet & Credit",
             "Figure 14 — Senior Note Maturity Wall ($55.8B Principal, Q3 2026 10-Q Note 9)",
             "Amgen Inc. Q3 2026 Form 10-Q, Note 9 (Financing Arrangements, as of 2026-09-30).")

    # -------------------------------------------------------------------------
    # CHART 15: Capital Allocation — Dividends, Buybacks & Net Debt Reduction
    # -------------------------------------------------------------------------
    divs_10 = [abs(SNAP["cf"]["dividends"][i]) / 1000.0 for i in ann_idx]
    bb_10 = [abs(SNAP["cf"]["buybacks"][i]) / 1000.0 for i in ann_idx]
    dpay_10 = [max(0, -SNAP["cf"]["net_debt_cf"][i]) / 1000.0 for i in ann_idx]

    fig, ax = plt.subplots(figsize=(9.4, 4.9))
    ax.bar(x10, divs_10, width=0.58, color=NAVY, label="Dividends Paid ($B)")
    ax.bar(x10, bb_10, width=0.58, bottom=divs_10, color=TEAL, label="Share Repurchases ($B)")
    ax.bar(x10, dpay_10, width=0.58, bottom=[d + b for d, b in zip(divs_10, bb_10)], color=ORANGE, alpha=0.85, label="Net Debt Repayment ($B)")
    ax.axvline(4.5, color=DARK, linestyle="--", lw=1.1)
    for i in range(len(ann_lbl)):
        tot = divs_10[i] + bb_10[i] + dpay_10[i]
        ax.text(i, tot + 0.3, f"${tot:.1f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
    ax.set_xticks(x10)
    ax.set_xticklabels(ann_lbl, fontsize=9, rotation=20)
    ax.set_ylim(0, 16.5)
    ax.set_ylabel("Capital Deployed ($ Billions)", fontweight="bold", fontsize=10.5)
    ax.set_title("Figure 15 — Capital Allocation: Dividend Growth, Deleveraging & Buyback Resumption", fontweight="bold", fontsize=12.0, pad=12, color=NAVY)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    style_ax(ax)
    save_fig(fig, "chart_15_capital_allocation_waterfall.png", "Cash Flow & Capital Allocation",
             "Figure 15 — Capital Allocation: Dividends, Buybacks & Net Debt Paydown (FY21A–FY30E)",
             "FY2025 10-K, Q3 2026 10-Q & AMGN Financial Model (Base Case) [ASSUMPTION].")

    # -------------------------------------------------------------------------
    # CHART 16: Peer Comps Scatter — EBITDA Margin vs. EV/LTM EBITDA
    # -------------------------------------------------------------------------
    comps = SNAP["comps"]
    fig, ax = plt.subplots(figsize=(9.0, 5.0))
    for c in comps:
        is_amgn = c["ticker"] == "AMGN"
        x_v = c["ebitda_m"] * 100.0
        y_v = c["ev_ebitda"]
        sz = max(70, min(650, c["mcap"] / 900.0))
        ax.scatter(x_v, y_v, s=sz, color=RED if is_amgn else NAVY, alpha=0.88 if is_amgn else 0.72,
                   edgecolors="black" if is_amgn else "white", linewidths=1.5 if is_amgn else 0.8, zorder=5 if is_amgn else 3)
        dx, dy = (0.6, 0.5)
        if c["ticker"] == "GILD": dx, dy = (0.7, -1.2)
        if c["ticker"] == "REGN": dx, dy = (0.7, 0.6)
        ax.text(x_v + dx, y_v + dy, f"{c['ticker']} ({y_v:.1f}x)", fontsize=9.0,
                fontweight="bold" if is_amgn else "normal", color=RED if is_amgn else DARK)
    med_eb = SNAP["comps_stats"]["Median"]["ev_ebitda"]
    med_em = SNAP["comps_stats"]["Median"]["ebitda_m"] * 100.0
    ax.axhline(med_eb, color=GREY, linestyle="--", lw=1.1, label=f"Peer Median EV/EBITDA: {med_eb:.1f}x")
    ax.axvline(med_em, color=GREY, linestyle=":", lw=1.1, label=f"Peer Median EBITDA Margin: {med_em:.1f}%")
    ax.set_xlabel("LTM EBITDA Margin (%)", fontweight="bold", fontsize=10.5)
    ax.set_ylabel("EV / LTM EBITDA (x)", fontweight="bold", fontsize=10.5)
    ax.set_xlim(29, 58)
    ax.set_ylim(5, 31)
    ax.set_title("Figure 16 — Large-Cap Biopharma Comps: EBITDA Margin vs. EV/EBITDA (Bubble = Mkt Cap)", fontweight="bold", fontsize=11.8, pad=12, color=NAVY)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    style_ax(ax)
    save_fig(fig, "chart_16_comps_growth_vs_multiple.png", "Valuation — Comparable Companies",
             "Figure 16 — Peer Benchmarking: EBITDA Margin vs. EV/LTM EBITDA (9 Peers + AMGN)",
             "Yahoo Finance (2026-11-27/30) & AMGN Financial Model (Comparable Companies tab).")

    # -------------------------------------------------------------------------
    # CHART 17: Peer Valuation Multiples — Forward P/E & EV/LTM EBITDA
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.8))
    cs_pe = sorted(comps, key=lambda c: c["fwd_pe"])
    ax1.barh([c["ticker"] for c in cs_pe], [c["fwd_pe"] for c in cs_pe],
             color=[RED if c["ticker"] == "AMGN" else BLUE for c in cs_pe], height=0.65)
    med_pe = SNAP["comps_stats"]["Median"]["fwd_pe"]
    ax1.axvline(med_pe, color=DARK, linestyle="--", lw=1.3, label=f"Peer Median: {med_pe:.1f}x")
    for i, c in enumerate(cs_pe):
        ax1.text(c["fwd_pe"] + 0.4, i, f"{c['fwd_pe']:.1f}x", va="center", fontsize=8.5, fontweight="bold" if c["ticker"] == "AMGN" else "normal")
    ax1.set_xlim(0, 32)
    ax1.set_xlabel("Forward P/E (x)", fontweight="bold", fontsize=10)
    ax1.set_title("Forward P/E (NTM / FY27E)", fontweight="bold", fontsize=11, color=NAVY)
    ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False); ax1.grid(axis="x", alpha=0.35, linestyle="--")

    cs_ev = sorted(comps, key=lambda c: c["ev_ebitda"])
    ax2.barh([c["ticker"] for c in cs_ev], [c["ev_ebitda"] for c in cs_ev],
             color=[RED if c["ticker"] == "AMGN" else NAVY for c in cs_ev], height=0.65)
    ax2.axvline(med_eb, color=DARK, linestyle="--", lw=1.3, label=f"Peer Median: {med_eb:.1f}x")
    for i, c in enumerate(cs_ev):
        ax2.text(c["ev_ebitda"] + 0.4, i, f"{c['ev_ebitda']:.1f}x", va="center", fontsize=8.5, fontweight="bold" if c["ticker"] == "AMGN" else "normal")
    ax2.set_xlim(0, 32)
    ax2.set_xlabel("EV / LTM EBITDA (x)", fontweight="bold", fontsize=10)
    ax2.set_title("EV / LTM EBITDA", fontweight="bold", fontsize=11, color=NAVY)
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False); ax2.grid(axis="x", alpha=0.35, linestyle="--")

    fig.suptitle("Figure 17 — Relative Valuation: AMGN Trades at a Modest Premium to Large-Cap Biopharma Medians", fontweight="bold", fontsize=11.8, color=NAVY, y=1.01)
    save_fig(fig, "chart_17_peer_forward_pe_and_ev_ebitda.png", "Valuation — Comparable Companies",
             "Figure 17 — Peer Multiples: Forward P/E & EV/LTM EBITDA vs. Peer Medians",
             "Yahoo Finance (2026-11-27/30) & AMGN Financial Model (Comparable Companies tab).")

    # -------------------------------------------------------------------------
    # CHART 28 ⭐: DCF 5x5 Sensitivity Heatmap — WACC vs. Terminal Growth (g)
    # -------------------------------------------------------------------------
    sp = SNAP["sens_perp"]
    df_sp = pd.DataFrame(
        np.array(sp["matrix"], dtype=float),
        index=[f"{w*100:.2f}%" for w in sp["wacc_axis"]],
        columns=[f"{g*100:.2f}%" for g in sp["g_axis"]],
    )
    fig, ax = plt.subplots(figsize=(8.0, 5.4))
    sns.heatmap(
        df_sp, annot=True, fmt=".2f", cmap="RdYlGn", center=hl["current_price"],
        cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white",
        annot_kws={"fontsize": 10, "fontweight": "bold"}, ax=ax,
    )
    # Highlight Base center cell (2,2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
    ax.set_xlabel("Terminal Growth Rate (g)", fontweight="bold", fontsize=11)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", fontsize=11)
    ax.set_title(f"Figure 28 — DCF Perpetuity Sensitivity ($/sh) | Base: ${hl['dcf_perp_price']:.2f} vs. Current: ${hl['current_price']:.2f}",
                 fontweight="bold", fontsize=11.8, pad=12, color=NAVY)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "Valuation — DCF (Core ⭐)",
             "Figure 28 — DCF Perpetuity 5x5 Sensitivity Heatmap (WACC vs. Terminal Growth g)",
             "AMGN Financial Model (DCF Tab, Live SUMPRODUCT Grid; EOY t=5.0) [ASSUMPTION].")

    # -------------------------------------------------------------------------
    # CHART 29: DCF 5x5 Sensitivity Heatmap — WACC vs. Exit EV/EBITDA Multiple
    # -------------------------------------------------------------------------
    se = SNAP["sens_exit"]
    df_se = pd.DataFrame(
        np.array(se["matrix"], dtype=float),
        index=[f"{w*100:.2f}%" for w in se["wacc_axis"]],
        columns=[f"{m:.1f}x" for m in se["mult_axis"]],
    )
    fig, ax = plt.subplots(figsize=(8.0, 5.4))
    sns.heatmap(
        df_se, annot=True, fmt=".2f", cmap="RdYlGn", center=hl["current_price"],
        cbar_kws={"label": "Implied Share Price ($)"}, linewidths=0.8, linecolor="white",
        annot_kws={"fontsize": 10, "fontweight": "bold"}, ax=ax,
    )
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
    ax.set_xlabel("Terminal Exit EV / FY30E EBITDA Multiple", fontweight="bold", fontsize=11)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", fontsize=11)
    ax.set_title(f"Figure 29 — DCF Exit Multiple Sensitivity ($/sh) | Base: ${hl['dcf_exit_price']:.2f} vs. Current: ${hl['current_price']:.2f}",
                 fontweight="bold", fontsize=11.8, pad=12, color=NAVY)
    plt.yticks(rotation=0)
    save_fig(fig, "chart_29_dcf_exit_mult_heatmap.png", "Valuation — DCF",
             "Figure 29 — DCF Exit Multiple 5x5 Sensitivity Heatmap (WACC vs. Exit EV/EBITDA)",
             "AMGN Financial Model (DCF Tab, Live SUMPRODUCT Grid; EOY t=5.0) [ASSUMPTION].")

    # -------------------------------------------------------------------------
    # CHART 30: Bear / Base / Bull Scenario Payoff & IRS Tax Court Sensitivity
    # -------------------------------------------------------------------------
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.7))
    sc_lbls = ["Bear Case\n(25% Prob)", "Current\nPrice", "Base Target\n(50% Prob)", "Prob-Wtd\nExpected", "Bull Case\n(25% Prob)"]
    sc_vals = [hl["bear_price"], hl["current_price"], hl["base_price"], hl["prob_weighted_price"], hl["bull_price"]]
    sc_cols = [RED, GREY, NAVY, BLUE, GREEN]
    ax1.bar(np.arange(len(sc_lbls)), sc_vals, width=0.58, color=sc_cols, alpha=0.9)
    ax1.axhline(hl["current_price"], color=DARK, linestyle="--", lw=1.1)
    for i, v in enumerate(sc_vals):
        pct = (v / hl["current_price"] - 1.0) * 100.0
        lbl = f"${v:.0f}\n({pct:+.1f}%)" if i != 1 else f"${v:.2f}"
        ax1.text(i, v + 12, lbl, ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=sc_cols[i])
    ax1.set_xticks(np.arange(len(sc_lbls)))
    ax1.set_xticklabels(sc_lbls, fontsize=8.6)
    ax1.set_ylim(0, 790)
    ax1.set_ylabel("Implied Share Price ($)", fontweight="bold", fontsize=10)
    ax1.set_title("Bear / Base / Bull Scenario Payoff", fontweight="bold", fontsize=11, color=NAVY)
    style_ax(ax1)

    irs_lbls = ["Amgen Wins\n($0B Net Hit)", "Compromise\n($2.5B Hit)", "Partial Adverse\n($4.7B Hit)", "Full Adverse+Int\n($9.6B Hit)"]
    irs_adj = [533.00, 528.45, 524.44, 515.51]
    irs_hit = [0.00, -4.55, -8.56, -17.49]
    ax2.bar(np.arange(len(irs_lbls)), irs_adj, width=0.55, color=[GREEN, BLUE, ORANGE, RED], alpha=0.88)
    ax2.axhline(hl["current_price"], color=DARK, linestyle="--", lw=1.1, label=f"Current: ${hl['current_price']:.2f}")
    for i, (v, h) in enumerate(zip(irs_adj, irs_hit)):
        ax2.text(i, v + 4, f"${v:.2f}\n({h:+.2f}/sh)", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=DARK)
    ax2.set_xticks(np.arange(len(irs_lbls)))
    ax2.set_xticklabels(irs_lbls, fontsize=8.4)
    ax2.set_ylim(450, 560)
    ax2.set_ylabel("IRS-Adjusted 12M Target ($)", fontweight="bold", fontsize=10)
    ax2.set_title("IRS Tax Court Direct Cash Sensitivity", fontweight="bold", fontsize=11, color=NAVY)
    ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    style_ax(ax2)

    fig.suptitle("Figure 30 — Asymmetric Scenario Range ($389–$691) & IRS Puerto Rico Tax Court Stress Test", fontweight="bold", fontsize=11.8, color=NAVY, y=1.01)
    save_fig(fig, "chart_30_scenario_and_irs_payoff.png", "Valuation — Scenarios & Risks",
             "Figure 30 — Bear/Base/Bull Payoff Profile & IRS Tax Court Sensitivity",
             "AMGN Financial Model (Scenarios & Valuation Summary tabs) & Q3 2026 10-Q Note 4 [ASSUMPTION].")

    # -------------------------------------------------------------------------
    # CHART 32 ⭐: Valuation Football Field
    # -------------------------------------------------------------------------
    methods = [
        "DCF — Perpetuity Growth (40% wt)\n(7.15%–8.15% WACC, 2.25%–2.75% g)",
        "DCF — Exit EV/EBITDA (25% wt)\n(14.5x–16.5x FY30E EBITDA)",
        "Trading Comps — EV/EBITDA (20% wt)\n(14.5x–17.5x FY27E EBITDA)",
        "Trading Comps — Forward P/E (15% wt)\n(16.5x–20.5x FY27E Non-GAAP)",
        "Street Analyst Target Range (Ref.)\n(n=30, Mean $440.78)",
        "52-Week Trading Range (Ref.)\n($312.39 – $483.99)",
    ][::-1]
    lows = [hl["dcf_perp_low"], hl["dcf_exit_low"], hl["comps_ev_ebitda_low"], hl["comps_pe_low"], 230.00, 312.39][::-1]
    highs = [hl["dcf_perp_high"], hl["dcf_exit_high"], hl["comps_ev_ebitda_high"], hl["comps_pe_high"], 550.00, 483.99][::-1]
    mids = [hl["dcf_perp_price"], hl["dcf_exit_price"], hl["comps_ev_ebitda_base"], hl["comps_pe_base"], 440.78, hl["current_price"]][::-1]
    f_cols = [GREY, LTBLUE, TEAL, BLUE, NAVY, NAVY][::-1]

    fig, ax = plt.subplots(figsize=(9.6, 5.2))
    yp = np.arange(len(methods))
    for i, (lo, hi, mid, col) in enumerate(zip(lows, highs, mids, f_cols)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.82)
        ax.plot(mid, i, marker="D", color="white", markeredgecolor=DARK, markersize=6.5, zorder=5)
        ax.text(lo - 7, i, f"${lo:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold", color=DARK)
        ax.text(hi + 7, i, f"${hi:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold", color=DARK)

    ax.axvline(hl["current_price"], color=RED, linestyle="--", lw=1.9, label=f"Current Price: ${hl['current_price']:.2f} (2026-11-27)")
    ax.axvline(hl["target_rounded"], color=DARK, linestyle="-", lw=2.0, label=f"12M Blended Target: ${hl['target_rounded']:.0f} (+12.4%, HOLD)")
    ax.set_xlim(175, 735)
    ax.set_yticks(yp)
    ax.set_yticklabels(methods, fontsize=8.8)
    ax.set_xlabel("Implied Valuation Per Share ($)", fontweight="bold", fontsize=10.5)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_title("Figure 32 — Amgen Inc. (NASDAQ: AMGN) Valuation Football Field", fontweight="bold", fontsize=12.5, pad=12, color=NAVY)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, linestyle="--")
    save_fig(fig, "chart_32_valuation_football_field.png", "Valuation Summary (Core ⭐)",
             "Figure 32 — Valuation Football Field Across DCF, Trading Comps & Market References",
             "AMGN Financial Model (Valuation Summary Tab) & Yahoo Finance (2026-11-27) [ASSUMPTION].")

    # -------------------------------------------------------------------------
    # WRITE chart_index.txt
    # -------------------------------------------------------------------------
    lines = [
        "AMGEN INC. (NASDAQ: AMGN) — CHART INDEX (TASK 4 DELIVERABLE)",
        f"Generated: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI | Total Charts: {len(CHART_INDEX)}",
        "=" * 96,
        "",
        "GENERATED CHARTS:",
    ]
    for idx, (fn, sec, cap, src) in enumerate(CHART_INDEX, 1):
        lines.append(f"{idx:02d}. {fn}")
        lines.append(f"    Section : {sec}")
        lines.append(f"    Caption : {cap}")
        lines.append(f"    Source  : {src}")
    lines += [
        "",
        "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "- Customer Cohort Retention / ARR / LTV-CAC Charts: Not applicable / not disclosed — Amgen is a commercial biopharmaceutical company selling biologics through three pharmaceutical wholesalers (77% of gross sales) rather than a subscription SaaS business.",
        "- Precedent M&A Football Field Bar: Omitted from weighted valuation (0% weight) because Amgen ($260B market cap) is a strategic acquirer rather than a takeover target.",
        "- Private Funding / Venture Round Timeline: Not applicable — Amgen has been publicly traded on NASDAQ since 1983.",
    ]
    (OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Successfully generated {len(CHART_INDEX)} charts at 300 DPI + chart_index.txt in {OUT_DIR}")


if __name__ == "__main__":
    build_all_charts()
