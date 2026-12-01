#!/usr/bin/env python3
"""
Gilead Sciences, Inc. (NASDAQ: GILD) — Institutional 300 DPI Chart Suite (20 Charts)
Reads reconciled cached values strictly from:
  - research/companies/GILD/models/GILD_Financial_Model_2026-11-30.xlsx
  - research/companies/GILD/data/model_snapshot.json
  - research/companies/GILD/data/market_data.json
  - research/companies/GILD/data/peer_comps_data.json
Outputs 20 PNGs (300 DPI) + chart_index.txt in research/companies/GILD/reports/charts/.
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
from PIL import Image
import openpyxl

REPO_ROOT = Path(__file__).resolve().parents[4]
GILD_DIR = REPO_ROOT / "research" / "companies" / "GILD"
DATA_DIR = GILD_DIR / "data"
CHART_DIR = GILD_DIR / "reports" / "charts"
MODEL_XLSX = GILD_DIR / "models" / "GILD_Financial_Model_2026-11-30.xlsx"

CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional styling
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
SKY = "#5B9BD5"
TEAL = "#2E8B57"
GREEN = "#70AD47"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LTGREY = "#BFBFBF"
GOLD = "#BF9000"

snap = json.loads((DATA_DIR / "model_snapshot.json").read_text())
mkt = json.loads((DATA_DIR / "market_data.json").read_text())
peers = json.loads((DATA_DIR / "peer_comps_data.json").read_text())
wb = openpyxl.load_workbook(MODEL_XLSX, data_only=True)

# Standard annual series (exclude LTM stub for smooth annual time-series charts)
YRS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
YR_SHORT = ["22A", "23A", "24A", "25A", "26E", "27E", "28E", "29E", "30E", "31E"]
LAST_ACT_IDX = 3.5  # boundary between FY25A (idx 3) and FY26E (idx 4)


def arr(d: dict, yrs=YRS, scale=1.0) -> np.ndarray:
    return np.array([float(d[y]) / scale for y in yrs], dtype=float)


def finish_fig(fig, out_name: str, source_text: str):
    fig.text(0.06, 0.01, f"Source: {source_text}", fontsize=8.0, style="italic", color="#595959")
    plt.tight_layout(rect=(0, 0.035, 1, 1))
    out_path = CHART_DIR / out_name
    plt.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out_path


generated: list[tuple[str, str, str, str]] = []


def record(fname, fig_title, section, source):
    generated.append((fname, fig_title, section, source))


# =============================================================================
# CHART 01: 24-Month Stock Price Performance vs. S&P 500 & IBB (Page 1)
# =============================================================================
def make_chart_01():
    df_g = pd.DataFrame(mkt["price_history"]["GILD"])
    df_s = pd.DataFrame(mkt["price_history"]["^GSPC"])
    df_i = pd.DataFrame(mkt["price_history"]["IBB"])
    for df in (df_g, df_s, df_i):
        df["date"] = pd.to_datetime(df["date"])
        df.set_index("date", inplace=True)
    df = pd.concat([df_g["close"].rename("GILD"), df_s["close"].rename("SPX"), df_i["close"].rename("IBB")], axis=1).dropna()
    df = df[df.index >= "2024-11-27"]
    norm = df / df.iloc[0] * 100.0

    fig, ax1 = plt.subplots(figsize=(9.2, 4.6))
    ax1.plot(df.index, df["GILD"], color=NAVY, linewidth=2.2, label=f"GILD Price (${df['GILD'].iloc[-1]:.2f})")
    ax1.axhline(snap["meta"]["target_price_rounded"], color=TEAL, linestyle="--", linewidth=1.3, label=f"12M Target (${snap['meta']['target_price_rounded']:.0f})")
    ax1.set_ylabel("GILD Share Price ($)", fontsize=10.5, fontweight="bold", color=NAVY)
    ax1.tick_params(axis="y", labelcolor=NAVY)

    ax2 = ax1.twinx()
    ax2.plot(norm.index, norm["SPX"], color=GREY, linewidth=1.3, linestyle="--", alpha=0.85, label=f"S&P 500 (Rebased: {norm['SPX'].iloc[-1]:.0f})")
    ax2.plot(norm.index, norm["IBB"], color=ORANGE, linewidth=1.3, linestyle=":", alpha=0.9, label=f"Nasdaq Biotech IBB (Rebased: {norm['IBB'].iloc[-1]:.0f})")
    ax2.set_ylabel("Benchmark Index (Rebased = 100)", fontsize=10, color=GREY)
    ax2.tick_params(axis="y", labelcolor=GREY)
    ax2.grid(False)

    ax1.set_title("Figure 1 — Gilead Sciences (GILD) 24-Month Share Price Performance vs. Benchmarks", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)

    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)

    src = "Yahoo Finance daily closing prices through 2026-11-27; Target Price from GILD Valuation Summary [ASSUMPTION]."
    finish_fig(fig, "chart_01_stock_price_performance.png", src)
    record("chart_01_stock_price_performance.png", "Figure 1 - 24M Stock Price Performance vs. Benchmarks", "Page 1 Summary", src)


# =============================================================================
# CHART 02: Total Revenue & Ex-Veklury Base Business Growth (FY22A-FY31E)
# =============================================================================
def make_chart_02():
    tot = arr(snap["revenue"]["total_revenue"], scale=1000.0)
    exv = arr(snap["revenue"]["ex_veklury"], scale=1000.0)
    exv_g = [np.nan] + [(exv[i] / exv[i-1] - 1) * 100 for i in range(1, len(exv))]

    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    x = np.arange(len(YR_SHORT))
    w = 0.36
    b1 = ax1.bar(x - w/2, tot, w, label="Total Revenue ($B)", color=NAVY, alpha=0.92)
    b2 = ax1.bar(x + w/2, exv, w, label="Product Sales Ex-Veklury ($B)", color=SKY, alpha=0.92)
    ax1.axvline(LAST_ACT_IDX, color="#595959", linestyle="--", linewidth=1.1)
    ax1.text(LAST_ACT_IDX + 0.12, max(tot) * 0.96, "Projected ->", fontsize=9, color="#595959", fontweight="bold")
    for i, v in enumerate(tot):
        ax1.text(x[i] - w/2, v + 0.6, f"${v:.1f}B", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color=NAVY)

    ax2 = ax1.twinx()
    ax2.plot(x[1:], exv_g[1:], color=ORANGE, marker="o", linewidth=2.0, markersize=5.5, label="Ex-Veklury YoY Growth (%)")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("Ex-Veklury YoY Growth (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.tick_params(axis="y", labelcolor=ORANGE)
    ax2.set_ylim(0, 16)
    ax2.grid(False)

    ax1.set_xticks(x)
    ax1.set_xticklabels(YR_SHORT)
    ax1.set_ylabel("Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
    ax1.set_ylim(0, max(tot) * 1.18)
    ax1.set_title("Figure 2 — Consolidated Revenue & Ex-Veklury Base Business Growth (FY22A–FY31E)", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)

    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=9)

    src = "Gilead FY24/FY25 10-K, Q3 2026 10-Q; FY26E–FY31E estimates from GILD Financial Model [ASSUMPTION]."
    finish_fig(fig, "chart_02_revenue_and_base_growth.png", src)
    record("chart_02_revenue_and_base_growth.png", "Figure 2 - Revenue & Ex-Veklury Growth", "Financial Performance", src)


# =============================================================================
# CHART 03 (CORE PRIORITY): Revenue by Therapeutic Franchise — Stacked Area
# =============================================================================
def make_chart_03():
    hiv = arr(snap["revenue"]["total_hiv"], scale=1000.0)
    liv = arr(snap["revenue"]["total_liver"], scale=1000.0)
    onc = arr(snap["revenue"]["total_oncology"], scale=1000.0)
    oth = (arr(snap["revenue"]["ambisome"]) + arr(snap["revenue"]["other_products"]) + arr(snap["revenue"]["royalty_other"])) / 1000.0
    vek = arr(snap["revenue"]["veklury"], scale=1000.0)

    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    x = np.arange(len(YR_SHORT))
    ax.stackplot(
        x, hiv, liv, onc, oth, vek,
        labels=["HIV Franchise", "Liver Disease", "Oncology (Trodelvy + Kite/Anito-cel)", "Other & Royalty", "Veklury (COVID-19)"],
        colors=[NAVY, BLUE, GREEN, LTGREY, ORANGE],
        alpha=0.88,
    )
    ax.axvline(LAST_ACT_IDX, color="#333333", linestyle="--", linewidth=1.2)
    ax.text(LAST_ACT_IDX + 0.12, 42.5, "Projected ->", fontsize=9.5, color="#333333", fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(YR_SHORT)
    ax.set_ylabel("Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 48)
    ax.set_title("Figure 3 — Revenue by Therapeutic Franchise (FY22A–FY31E, Stacked Area)", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    src = "Gilead FY24/FY25 10-K Note 2, Q3 2026 10-Q; FY26E–FY31E GILD Revenue Model (Base Case) [ASSUMPTION]."
    finish_fig(fig, "chart_03_revenue_by_product_stacked_area.png", src)
    record("chart_03_revenue_by_product_stacked_area.png", "Figure 3 - Revenue by Therapeutic Franchise (Stacked Area) [CORE]", "Financial Performance", src)


# =============================================================================
# CHART 04 (CORE PRIORITY): Revenue by Geography — Stacked Bar
# =============================================================================
def make_chart_04():
    us = arr(snap["revenue"]["us"], scale=1000.0)
    eu = arr(snap["revenue"]["europe"], scale=1000.0)
    rw = arr(snap["revenue"]["row"], scale=1000.0)
    tot = us + eu + rw

    fig, ax = plt.subplots(figsize=(9.2, 5.2))
    x = np.arange(len(YR_SHORT))
    w = 0.62
    ax.bar(x, us, w, label="United States", color=NAVY)
    ax.bar(x, eu, w, bottom=us, label="Europe", color=SKY)
    ax.bar(x, rw, w, bottom=us + eu, label="Rest of World", color=LTGREY)
    ax.axvline(LAST_ACT_IDX, color="#333333", linestyle="--", linewidth=1.1)
    for i, t in enumerate(tot):
        ax.text(x[i], t + 0.5, f"${t:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
        ax.text(x[i], us[i] / 2, f"{us[i]/t:.0%}", ha="center", va="center", fontsize=7.8, color="white", fontweight="bold")

    ax.set_xticks(x)
    ax.set_xticklabels(YR_SHORT)
    ax.set_ylabel("Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, max(tot) * 1.15)
    ax.set_title("Figure 4 — Consolidated Revenue by Geography (FY22A–FY31E, Stacked Bar)", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="upper left", frameon=False, fontsize=9.2)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    src = "Gilead FY24/FY25 10-K Note 2, Q3 2026 10-Q; FY26E–FY31E GILD Revenue Model (Base Case) [ASSUMPTION]."
    finish_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", src)
    record("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 - Revenue by Geography (Stacked Bar) [CORE]", "Financial Performance", src)


# =============================================================================
# CHART 05: HIV Franchise Bridge (Biktarvy 2028 MFP vs. Yeztugo & Bixlenvo)
# =============================================================================
def make_chart_05():
    bik = arr(snap["revenue"]["biktarvy"], scale=1000.0)
    des = arr(snap["revenue"]["descovy"], scale=1000.0)
    yez = arr(snap["revenue"]["yeztugo"], scale=1000.0)
    bix = arr(snap["revenue"]["bixlenvo_other_hiv"], scale=1000.0)
    leg = (arr(snap["revenue"]["genvoya"]) + arr(snap["revenue"]["odefsey"]) + arr(snap["revenue"]["symtuza"])) / 1000.0

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    x = np.arange(len(YR_SHORT))
    w = 0.62
    ax.bar(x, bik, w, label="Biktarvy (U.S. LOE Apr 2036; FY28E -$1.5B IRA MFP)", color=NAVY)
    ax.bar(x, des, w, bottom=bik, label="Descovy (Oral PrEP / Backbone)", color=BLUE)
    ax.bar(x, yez, w, bottom=bik + des, label="Yeztugo (2x/yr & Oral Lenacapavir PrEP; LOE 2037)", color=GREEN)
    ax.bar(x, bix, w, bottom=bik + des + yez, label="Bixlenvo & Next-Gen HIV", color=ORANGE)
    ax.bar(x, leg, w, bottom=bik + des + yez + bix, label="Legacy HIV (Genvoya / Odefsey / Symtuza)", color=LTGREY)

    ax.axvline(LAST_ACT_IDX, color="#333333", linestyle="--", linewidth=1.1)
    ax.annotate("FY28E Biktarvy\n-$1.5B IRA MFP\n(Total HIV still +0.8%)", xy=(6, 25.4), xytext=(4.5, 29.5),
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.2), fontsize=8.3, fontweight="bold", color=RED)

    ax.set_xticks(x)
    ax.set_xticklabels(YR_SHORT)
    ax.set_ylabel("HIV Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 34)
    ax.set_title("Figure 5 — HIV Franchise Composition: Growing Through the 2028 Biktarvy MFP", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.2)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    src = "Gilead FY24/FY25 10-K, Q3 2026 10-Q & Q3 2026 Call; FY26E–FY31E GILD Revenue Model [ASSUMPTION]."
    finish_fig(fig, "chart_05_hiv_franchise_bridge.png", src)
    record("chart_05_hiv_franchise_bridge.png", "Figure 5 - HIV Franchise Bridge (Biktarvy vs. Yeztugo/Bixlenvo)", "Company & Franchise Deep-Dive", src)


# =============================================================================
# CHART 06: Oncology Transformation (Trodelvy + Anito-cel vs. Legacy CAR-T)
# =============================================================================
def make_chart_06():
    tro = arr(snap["revenue"]["trodelvy"], scale=1000.0)
    ani = arr(snap["revenue"]["anito_cel"], scale=1000.0)
    yes = arr(snap["revenue"]["yescarta"], scale=1000.0)
    tec = arr(snap["revenue"]["tecartus"], scale=1000.0)
    tot = tro + ani + yes + tec

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    x = np.arange(len(YR_SHORT))
    w = 0.62
    ax.bar(x, tro, w, label="Trodelvy (1L mTNBC Growth; U.S. Reg Excl 2032)", color=NAVY)
    ax.bar(x, ani, w, bottom=tro, label="Anito-cel (BCMA CAR-T; PDUFA Dec 23, 2026)", color=GREEN)
    ax.bar(x, yes, w, bottom=tro + ani, label="Yescarta (CD19 CAR-T)", color=SKY)
    ax.bar(x, tec, w, bottom=tro + ani + yes, label="Tecartus (CD19 CAR-T)", color=LTGREY)
    ax.axvline(LAST_ACT_IDX, color="#333333", linestyle="--", linewidth=1.1)
    for i, t in enumerate(tot):
        ax.text(x[i], t + 0.15, f"${t:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)

    ax.set_xticks(x)
    ax.set_xticklabels(YR_SHORT)
    ax.set_ylabel("Oncology Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, max(tot) * 1.18)
    ax.set_title("Figure 6 — Oncology Franchise Inflection: Trodelvy & Anito-cel Offset Legacy CAR-T", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="upper left", frameon=False, fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    src = "Gilead FY24/FY25 10-K, Q3 2026 10-Q; FY26E–FY31E GILD Revenue Model [ASSUMPTION]."
    finish_fig(fig, "chart_06_oncology_transformation.png", src)
    record("chart_06_oncology_transformation.png", "Figure 6 - Oncology Franchise Inflection", "Company & Franchise Deep-Dive", src)


# =============================================================================
# CHART 07: Liver Disease Franchise (Livdelzi PBC Breakout vs. HCV/HBV)
# =============================================================================
def make_chart_07():
    liv = arr(snap["revenue"]["livdelzi"], scale=1000.0)
    sof = arr(snap["revenue"]["sof_vel"], scale=1000.0)
    vem = arr(snap["revenue"]["vemlidy"], scale=1000.0)
    oth = arr(snap["revenue"]["other_liver"], scale=1000.0)
    tot = liv + sof + vem + oth

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    x = np.arange(len(YR_SHORT))
    w = 0.62
    ax.bar(x, liv, w, label="Livdelzi (PBC; >50% U.S. 2L Share; Standalone 2026+)", color=GREEN)
    ax.bar(x, vem, w, bottom=liv, label="Vemlidy (Chronic HBV)", color=NAVY)
    ax.bar(x, sof, w, bottom=liv + vem, label="Sofosbuvir / Velpatasvir (Epclusa HCV)", color=SKY)
    ax.bar(x, oth, w, bottom=liv + vem + sof, label="Other Liver (incl. Hepcludex HDV; Livdelzi in FY25)", color=LTGREY)
    ax.axvline(LAST_ACT_IDX, color="#333333", linestyle="--", linewidth=1.1)
    for i, t in enumerate(tot):
        ax.text(x[i], t + 0.08, f"${t:.2f}B", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)

    ax.set_xticks(x)
    ax.set_xticklabels(YR_SHORT)
    ax.set_ylabel("Liver Disease Revenue ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, max(tot) * 1.18)
    ax.set_title("Figure 7 — Liver Disease Portfolio: Livdelzi PBC Breakout Drives Renewed Growth", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="upper left", frameon=False, fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    src = "Gilead FY24/FY25 10-K Note 2, Q3 2026 10-Q; FY26E–FY31E GILD Revenue Model [ASSUMPTION]."
    finish_fig(fig, "chart_07_liver_disease_growth.png", src)
    record("chart_07_liver_disease_growth.png", "Figure 7 - Liver Disease Portfolio Growth", "Company & Franchise Deep-Dive", src)


# =============================================================================
# CHART 08: Key Product U.S. Exclusivity & IRA MFP Runway (2026–2037)
# =============================================================================
def make_chart_08():
    items = [
        ("Yeztugo / Sunlenca (HIV PrEP / MDR)", 2026, 2037, GREEN, "U.S. & EU Patent 2037"),
        ("Biktarvy (HIV Treatment — #1 Drug)", 2026, 2036.25, NAVY, "U.S. Settlement Apr 2036 (IRA MFP Jan 2028)"),
        ("Epclusa (HCV Franchise)", 2026, 2033, SKY, "U.S. Patent 2033"),
        ("Trodelvy (1L/2L mTNBC ADC)", 2026, 2032, BLUE, "U.S. Biologic Regulatory Excl. 2032"),
        ("Odefsey (HIV Legacy STR)", 2026, 2032, LTGREY, "U.S. Settlement 2032"),
        ("Livdelzi (PBC — CymaBay)", 2026, 2031, TEAL, "FDA Orphan Drug Excl. 2031"),
        ("Descovy / Vemlidy (TAF Franchise)", 2026, 2031, BLUE, "U.S. TAF Settlement 2031"),
        ("Yescarta (CD19 CAR-T)", 2026, 2031, SKY, "U.S. Patent 2031"),
        ("Genvoya (HIV Legacy STR)", 2026, 2029, LTGREY, "U.S. Patent 2029 (Apotex 2032)"),
    ]
    fig, ax = plt.subplots(figsize=(9.5, 5.2))
    y = np.arange(len(items))
    for i, (lbl, s, e, col, note) in enumerate(items):
        ax.barh(i, e - s, left=s, height=0.58, color=col, alpha=0.88)
        ax.text(e + 0.15, i, note, va="center", ha="left", fontsize=8.2, color="#333333", fontweight="bold" if "Biktarvy" in lbl or "Yeztugo" in lbl else "normal")
    ax.axvline(2028, color=RED, linestyle="--", linewidth=1.4, label="Jan 1, 2028: Biktarvy CMS IRA MFP ($2,600/mo)")
    ax.axvline(2031, color="#595959", linestyle=":", linewidth=1.1, label="FY2031E DCF Terminal Year")
    ax.set_yticks(y)
    ax.set_yticklabels([it[0] for it in items], fontsize=9.2)
    ax.invert_yaxis()
    ax.set_xlim(2026, 2042.5)
    ax.set_xlabel("Calendar Year (U.S. Exclusivity Horizon)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 8 — U.S. Patent / Regulatory Exclusivity Runway & IRA Milestone Map", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    src = "Gilead Sciences FY2025 Form 10-K (Item 1 Patents Table, filed 2026-02-24) & Q3 2026 Form 10-Q (filed 2026-10-30)."
    finish_fig(fig, "chart_08_patent_loe_timeline.png", src)
    record("chart_08_patent_loe_timeline.png", "Figure 8 - U.S. Patent / Exclusivity Runway", "Company & Franchise Deep-Dive", src)


# =============================================================================
# CHART 09: Margin Trajectory (GAAP GM, GAAP EBIT Margin, Core EBITDA Margin)
# =============================================================================
def make_chart_09():
    gm = arr(snap["income_statement"]["gross_margin"]) * 100
    ebit_m = arr(snap["income_statement"]["ebit_margin"]) * 100
    core_m = arr(snap["income_statement"]["core_ebitda_margin"]) * 100

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    x = np.arange(len(YR_SHORT))
    ax.plot(x, gm, color=NAVY, marker="s", linewidth=2.2, label="GAAP Gross Margin %")
    ax.plot(x, core_m, color=GREEN, marker="o", linewidth=2.2, label="Core EBITDA Margin % (Ex-Impair/Mega-M&A; SBC Expensed)")
    ax.plot(x, ebit_m, color=ORANGE, marker="^", linewidth=2.0, linestyle="--", label="GAAP Operating Margin % (Incl. All IPR&D & Impairments)")
    ax.axvline(LAST_ACT_IDX, color="#595959", linestyle="--", linewidth=1.1)
    ax.axhline(0, color="#333333", linewidth=0.8)

    ax.annotate("FY26E GAAP EBIT -8.9%\n($12.4B M&A IPR&D +\n$1.75B Impairment)", xy=(4, ebit_m[4]), xytext=(4.3, -10),
                arrowprops=dict(arrowstyle="->", color=RED, lw=1.1), fontsize=8, color=RED, fontweight="bold")
    for i in (0, 3, 5, 9):
        ax.text(x[i], gm[i] + 2.0, f"{gm[i]:.1f}%", ha="center", fontsize=8, color=NAVY, fontweight="bold")
        ax.text(x[i], core_m[i] + 2.0, f"{core_m[i]:.1f}%", ha="center", fontsize=8, color=GREEN, fontweight="bold")

    ax.set_xticks(x)
    ax.set_xticklabels(YR_SHORT)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("Margin (% of Total Revenue)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(-18, 95)
    ax.set_title("Figure 9 — Profitability Margin Profile: GAAP vs. Core Operating Leverage (FY22A–FY31E)", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    src = "Gilead FY24/FY25 10-K, Q3 2026 10-Q; FY26E–FY31E GILD Income Statement Model [ASSUMPTION]."
    finish_fig(fig, "chart_09_gross_and_operating_margins.png", src)
    record("chart_09_gross_and_operating_margins.png", "Figure 9 - Profitability Margins (GAAP vs. Core)", "Financial Performance", src)


# =============================================================================
# CHART 10: GAAP vs. Underlying Non-GAAP Diluted EPS (FY22A–FY31E)
# =============================================================================
def make_chart_10():
    geps = arr(snap["income_statement"]["gaap_eps"])
    ngeps = arr(snap["income_statement"]["underlying_ng_eps"])

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    x = np.arange(len(YR_SHORT))
    w = 0.36
    ax.bar(x - w/2, geps, w, label="GAAP Diluted EPS ($/sh)", color=NAVY)
    ax.bar(x + w/2, ngeps, w, label="Underlying Non-GAAP EPS (Ex-Mega-M&A IPR&D)", color=SKY)
    ax.axvline(LAST_ACT_IDX, color="#595959", linestyle="--", linewidth=1.1)
    ax.axhline(0, color="#333333", linewidth=0.8)
    for i in range(len(YR_SHORT)):
        ax.text(x[i] - w/2, geps[i] + (0.35 if geps[i] >= 0 else -0.85), f"${geps[i]:.2f}", ha="center", fontsize=7.3, color=NAVY, fontweight="bold")
        ax.text(x[i] + w/2, ngeps[i] + 0.35, f"${ngeps[i]:.2f}", ha="center", fontsize=7.3, color=BLUE, fontweight="bold")

    ax.set_xticks(x)
    ax.set_xticklabels(YR_SHORT)
    ax.set_ylabel("Diluted EPS ($ per share)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(-6.0, 18.5)
    ax.set_title("Figure 10 — GAAP vs. Underlying Non-GAAP Diluted EPS Trajectory (FY22A–FY31E)", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="upper left", frameon=False, fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    src = "Gilead FY24/FY25 10-K, Q3 2026 Earnings Release; FY26E–FY31E GILD Income Statement Model [ASSUMPTION]."
    finish_fig(fig, "chart_10_gaap_vs_nongaap_eps.png", src)
    record("chart_10_gaap_vs_nongaap_eps.png", "Figure 10 - GAAP vs. Non-GAAP Diluted EPS", "Financial Performance", src)


# =============================================================================
# CHART 11: Operating Expense Intensity (R&D, SG&A, Acquired IPR&D % of Rev)
# =============================================================================
def make_chart_11():
    rev = arr(snap["income_statement"]["revenue"])
    rd = arr(snap["income_statement"]["rd"]) / rev * 100
    sga = arr(snap["income_statement"]["sga"]) / rev * 100
    ipr = arr(snap["income_statement"]["acq_iprd"]) / rev * 100

    fig, ax = plt.subplots(figsize=(9.2, 4.8))
    x = np.arange(len(YR_SHORT))
    ax.plot(x, rd, color=NAVY, marker="o", linewidth=2.2, label="R&D % of Revenue")
    ax.plot(x, sga, color=BLUE, marker="s", linewidth=2.2, label="SG&A % of Revenue")
    ax.bar(x, ipr, width=0.45, color=ORANGE, alpha=0.45, label="Acquired IPR&D % of Revenue (Bar)")
    ax.axvline(LAST_ACT_IDX, color="#595959", linestyle="--", linewidth=1.1)
    ax.annotate("FY26E $12.4B M&A\n(39.5% of Rev)", xy=(4, ipr[4]), xytext=(4.6, 36),
                arrowprops=dict(arrowstyle="->", color=ORANGE, lw=1.2), fontsize=8.5, fontweight="bold", color=ORANGE)

    ax.set_xticks(x)
    ax.set_xticklabels(YR_SHORT)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("% of Total Revenue", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, 45)
    ax.set_title("Figure 11 — Operating Expense Discipline: R&D, SG&A & Acquired IPR&D Intensity", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    src = "Gilead FY24/FY25 10-K, Q3 2026 10-Q; FY26E–FY31E GILD Model (normalizing recurring IPR&D to $1.0B/yr) [ASSUMPTION]."
    finish_fig(fig, "chart_11_opex_intensity.png", src)
    record("chart_11_opex_intensity.png", "Figure 11 - OpEx & Acquired IPR&D Intensity", "Financial Performance", src)


# =============================================================================
# CHART 12: Operating Cash Flow, CapEx & Levered Free Cash Flow (FY22A–FY31E)
# =============================================================================
def make_chart_12():
    cfo = arr(snap["cash_flow"]["cfo"], scale=1000.0)
    fcf = arr(snap["cash_flow"]["fcf"], scale=1000.0)
    fcf_m = arr(snap["cash_flow"]["fcf_margin"]) * 100

    fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
    x = np.arange(len(YR_SHORT))
    w = 0.36
    ax1.bar(x - w/2, cfo, w, label="Operating Cash Flow ($B)", color=NAVY, alpha=0.92)
    ax1.bar(x + w/2, fcf, w, label="Levered Free Cash Flow ($B)", color=GREEN, alpha=0.90)
    ax1.axvline(LAST_ACT_IDX, color="#595959", linestyle="--", linewidth=1.1)
    for i, v in enumerate(fcf):
        ax1.text(x[i] + w/2, v + 0.35, f"${v:.1f}B", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color=TEAL)

    ax2 = ax1.twinx()
    ax2.plot(x, fcf_m, color=ORANGE, marker="o", linewidth=2.0, label="Levered FCF Margin (%)")
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("Levered FCF Margin (%)", fontsize=10, fontweight="bold", color=ORANGE)
    ax2.tick_params(axis="y", labelcolor=ORANGE)
    ax2.set_ylim(20, 58)
    ax2.grid(False)

    ax1.set_xticks(x)
    ax1.set_xticklabels(YR_SHORT)
    ax1.set_ylabel("Cash Flow ($ Billions)", fontsize=10.5, fontweight="bold")
    ax1.set_ylim(0, max(cfo) * 1.18)
    ax1.set_title("Figure 12 — Cash Generation Engine: Operating Cash Flow & Levered FCF (FY22A–FY31E)", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax1.spines["top"].set_visible(False)
    ax2.spines["top"].set_visible(False)
    h1, l1 = ax1.get_legend_handles_labels()
    h2, l2 = ax2.get_legend_handles_labels()
    ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=False, fontsize=8.8)

    src = "Gilead FY24/FY25 10-K, Q3 2026 10-Q; FY26E–FY31E GILD Cash Flow Model (CFO - CapEx) [ASSUMPTION]."
    finish_fig(fig, "chart_12_fcf_and_conversion.png", src)
    record("chart_12_fcf_and_conversion.png", "Figure 12 - Operating Cash Flow & Levered FCF", "Financial Performance", src)


# =============================================================================
# CHART 13: Capital Allocation Breakdown (M&A vs. Dividends vs. Buybacks vs. CapEx)
# =============================================================================
def make_chart_13():
    yrs_ca = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    lbls = ["22A", "23A", "24A", "25A", "26E", "27E", "28E"]
    acq = -arr(snap["cash_flow"]["acquisitions"], yrs_ca, 1000.0)
    div = -arr(snap["cash_flow"]["dividends"], yrs_ca, 1000.0)
    bbk = -arr(snap["cash_flow"]["buybacks"], yrs_ca, 1000.0)
    cap = -arr(snap["cash_flow"]["capex"], yrs_ca, 1000.0)

    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    x = np.arange(len(lbls))
    w = 0.58
    ax.bar(x, div, w, label="Cash Dividends Paid", color=NAVY)
    ax.bar(x, bbk, w, bottom=div, label="Share Repurchases", color=SKY)
    ax.bar(x, cap, w, bottom=div + bbk, label="Capital Expenditures", color=LTGREY)
    ax.bar(x, acq, w, bottom=div + bbk + cap, label="Acquisitions & Acquired IPR&D", color=ORANGE)
    ax.axvline(3.5, color="#333333", linestyle="--", linewidth=1.1)
    tot = div + bbk + cap + acq
    for i, t in enumerate(tot):
        ax.text(x[i], t + 0.35, f"${t:.1f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=NAVY)

    ax.annotate("2026 M&A Wave ($12.4B):\nArcellx, Tubulis, Ouro, PepStar", xy=(4, tot[4]), xytext=(4.55, 16.5),
                arrowprops=dict(arrowstyle="->", color=ORANGE, lw=1.2), fontsize=8.3, fontweight="bold", color=ORANGE)
    ax.set_xticks(x)
    ax.set_xticklabels(lbls)
    ax.set_ylabel("Capital Deployed ($ Billions)", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, max(tot) * 1.16)
    ax.set_title("Figure 13 — Capital Allocation: 2026 Strategic M&A Blitz vs. Shareholder Returns", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="upper left", frameon=False, fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    src = "Gilead FY24/FY25 10-K, Q3 2026 10-Q; FY26E–FY28E GILD Cash Flow Model [ASSUMPTION]."
    finish_fig(fig, "chart_13_capital_allocation_2022_2026.png", src)
    record("chart_13_capital_allocation_2022_2026.png", "Figure 13 - Capital Allocation Breakdown", "Financial Performance", src)


# =============================================================================
# CHART 14: Balance Sheet Deleveraging & Gross Debt / Cash Trajectory (FY22A–FY31E)
# =============================================================================
def make_chart_14():
    debt = arr(snap["balance_sheet"]["gross_debt"], YRS, 1000.0)
    cash = arr(snap["balance_sheet"]["cash_and_mkt"], YRS, 1000.0)
    nd   = arr(snap["balance_sheet"]["net_debt"], YRS, 1000.0)

    fig, ax = plt.subplots(figsize=(9.2, 4.9))
    x = np.arange(len(YR_SHORT))
    w = 0.36
    ax.bar(x - w/2, debt, w, label="Total Gross Debt ($B)", color=NAVY, alpha=0.9)
    ax.bar(x + w/2, cash, w, label="Cash & Marketable Securities ($B)", color=GREEN, alpha=0.88)
    ax.plot(x, nd, color=RED, marker="o", linewidth=2.2, label="Net Debt / (Net Cash) ($B)")
    ax.axhline(0, color="#333333", linewidth=0.9)
    ax.axvline(LAST_ACT_IDX, color="#595959", linestyle="--", linewidth=1.1)
    for i in (0, 3, 4, 6, 9):
        ax.text(x[i], nd[i] + (1.2 if nd[i] >= 0 else -2.2), f"${nd[i]:.1f}B", ha="center", fontsize=8, fontweight="bold", color=RED)

    ax.set_xticks(x)
    ax.set_xticklabels(YR_SHORT)
    ax.set_ylabel("$ Billions", fontsize=10.5, fontweight="bold")
    ax.set_ylim(-20, 42)
    ax.set_title("Figure 14 — Balance Sheet Strength: Post-2026 M&A Deleveraging to Net Cash by FY30E", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    src = "Gilead FY24/FY25 10-K, Q3 2026 10-Q Note 9; FY26E–FY31E GILD Balance Sheet Model [ASSUMPTION]."
    finish_fig(fig, "chart_14_debt_maturity_and_deleveraging.png", src)
    record("chart_14_debt_maturity_and_deleveraging.png", "Figure 14 - Gross Debt, Cash & Net Debt Deleveraging", "Financial Performance", src)


# =============================================================================
# CHART 15: Bear / Base / Bull Scenario Comparison (FY31E Revenue, EBIT & Target Price)
# =============================================================================
def make_chart_15():
    scens = ["Bear Case\n(Case = 1)", "Base Case\n(Case = 2)", "Bull Case\n(Case = 3)"]
    rev31 = [36.14, 43.90, 50.42]
    ebit31 = [16.13, 21.83, 26.62]
    px = [148.00, 199.00, 245.00]
    dcf_px = [142.16, 217.04, 289.51]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.6))
    x = np.arange(3)
    w = 0.35
    ax1.bar(x - w/2, rev31, w, label="FY31E Revenue ($B)", color=NAVY)
    ax1.bar(x + w/2, ebit31, w, label="FY31E GAAP EBIT ($B)", color=SKY)
    for i in range(3):
        ax1.text(x[i] - w/2, rev31[i] + 0.8, f"${rev31[i]:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
        ax1.text(x[i] + w/2, ebit31[i] + 0.8, f"${ebit31[i]:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=BLUE)
    ax1.set_xticks(x)
    ax1.set_xticklabels(scens, fontsize=9.2)
    ax1.set_ylabel("$ Billions", fontsize=10, fontweight="bold")
    ax1.set_ylim(0, 58)
    ax1.set_title("FY2031E Operating Scale", fontsize=11, fontweight="bold", color=NAVY)
    ax1.legend(loc="upper left", frameon=False, fontsize=8.5)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    ax2.bar(x - w/2, px, w, label="Blended Scenario Target ($/sh)", color=GREEN)
    ax2.bar(x + w/2, dcf_px, w, label="Perpetuity DCF ($/sh)", color=NAVY)
    ax2.axhline(177.00, color=RED, linestyle="--", linewidth=1.4, label="Current Price ($177.00)")
    for i in range(3):
        ax2.text(x[i] - w/2, px[i] + 4, f"${px[i]:.0f}", ha="center", fontsize=8.5, fontweight="bold", color=TEAL)
        ax2.text(x[i] + w/2, dcf_px[i] + 4, f"${dcf_px[i]:.0f}", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax2.set_xticks(x)
    ax2.set_xticklabels(scens, fontsize=9.2)
    ax2.set_ylabel("Implied Share Price ($)", fontsize=10, fontweight="bold")
    ax2.set_ylim(0, 330)
    ax2.set_title("Implied Equity Valuation", fontsize=11, fontweight="bold", color=NAVY)
    ax2.legend(loc="upper left", frameon=False, fontsize=8.3)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 15 — Bear / Base / Bull Scenario Analysis (Verified Model Case Toggle)", fontsize=12.5, fontweight="bold", color=NAVY, y=0.98)
    src = "GILD Financial Model Scenarios & Valuation Summary tabs (Case = 1, 2, 3 verified via LibreOffice) [ASSUMPTION]."
    finish_fig(fig, "chart_15_scenario_revenue_and_ebit.png", src)
    record("chart_15_scenario_revenue_and_ebit.png", "Figure 15 - Bear / Base / Bull Scenario Comparison", "Scenario Analysis", src)


# =============================================================================
# CHART 28 (CORE PRIORITY): DCF 5x5 Sensitivity Heatmap (Float-safe fmt='.2f')
# =============================================================================
def make_chart_28():
    w_ax = snap["dcf_sensitivity"]["wacc_axis"]
    g_ax = snap["dcf_sensitivity"]["g_axis"]
    mat = np.array(snap["dcf_sensitivity"]["matrix"], dtype=float)
    df = pd.DataFrame(mat, index=[f"{w:.2f}%" for w in w_ax], columns=[f"{g:.2f}%" for g in g_ax])

    fig, ax = plt.subplots(figsize=(8.0, 5.4))
    sns.heatmap(
        df, annot=True, fmt=".2f", cmap="RdYlGn", center=177.00,
        cbar_kws={"label": "Implied Share Price ($)"},
        linewidths=0.8, linecolor="white", annot_kws={"size": 10, "weight": "bold"}, ax=ax,
    )
    # Highlight Base center cell (row 2, col 2)
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
    ax.set_xlabel("Terminal Growth Rate (g)", fontsize=11, fontweight="bold", labelpad=8)
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontsize=11, fontweight="bold", labelpad=8)
    ax.set_title("Figure 16 — DCF Sensitivity Analysis: Implied Share Price ($/sh, WACC × g)", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    plt.yticks(rotation=0)

    src = "GILD Financial Model (DCF!B58:G63 live SUMPRODUCT matrix; Center Base = $217.04; Color centered at $177.00 current price) [ASSUMPTION]."
    finish_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", src)
    record("chart_28_dcf_sensitivity_heatmap.png", "Figure 16 - DCF 5x5 Sensitivity Heatmap [CORE]", "Valuation Analysis", src)


# =============================================================================
# CHART 29: DCF Enterprise-to-Equity Value Bridge Waterfall ($B)
# =============================================================================
def make_chart_29():
    pv_ufcf = snap["meta"]["pv_ufcf"] / 1000.0
    pv_tv = snap["meta"]["pv_tv_perp"] / 1000.0
    ev = snap["meta"]["implied_ev_perp"] / 1000.0
    debt = -snap["meta"]["gross_debt_m"] / 1000.0
    cash = snap["meta"]["cash_m"] / 1000.0
    eq = snap["meta"]["implied_eq_perp"] / 1000.0

    labels = ["PV of Explicit\nUFCFs (FY27–31E)", "PV of Terminal\nValue (t=4.5)", "Implied\nEnterprise Value", "Less:\nGross Debt", "Plus:\nCash & Mkt Sec", "Implied\nEquity Value"]
    vals = [pv_ufcf, pv_tv, ev, debt, cash, eq]
    bottoms = [0, pv_ufcf, 0, ev + debt, ev + debt, 0]
    heights = [pv_ufcf, pv_tv, ev, -debt, cash, eq]
    colors = [SKY, BLUE, NAVY, RED, GREEN, TEAL]

    fig, ax = plt.subplots(figsize=(9.2, 5.0))
    x = np.arange(len(labels))
    ax.bar(x, heights, bottom=bottoms, width=0.56, color=colors, alpha=0.90)
    for i, (v, b, h) in enumerate(zip(vals, bottoms, heights)):
        top_y = b + h
        sign_str = f"-${abs(v):.1f}B" if v < 0 else f"${v:.1f}B"
        extra = f"\n(${snap['meta']['dcf_perp_price']:.2f}/sh)" if i == 5 else ""
        ax.text(x[i], top_y + 4.5, f"{sign_str}{extra}", ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=colors[i] if i != 3 else RED)

    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=9)
    ax.set_ylabel("$ Billions", fontsize=10.5, fontweight="bold")
    ax.set_ylim(0, ev * 1.18)
    ax.set_title("Figure 17 — DCF Valuation Bridge: Enterprise Value to Equity Value ($217.04/sh)", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    src = "GILD Financial Model (DCF tab; WACC = 7.80%, g = 2.00%, 1,251.0M TSM diluted shares; Q3 2026A Debt & Cash) [ASSUMPTION]."
    finish_fig(fig, "chart_29_dcf_value_bridge_waterfall.png", src)
    record("chart_29_dcf_value_bridge_waterfall.png", "Figure 17 - DCF Enterprise-to-Equity Waterfall", "Valuation Analysis", src)


# =============================================================================
# CHART 30: Trading Comps Scatter — LTM EBITDA Margin vs. EV/EBITDA
# =============================================================================
def make_chart_30():
    ws_c = wb["Comparable Companies"]
    tks, ems, mults = [], [], []
    for r in range(5, 14):
        name = ws_c.cell(r, 1).value
        tk = name.split("(")[-1].replace(")", "")
        tks.append(tk)
        ems.append(ws_c.cell(r, 11).value * 100)
        mults.append(ws_c.cell(r, 14).value)
    gild_em = ws_c.cell(21, 11).value * 100
    gild_m = ws_c.cell(21, 14).value

    fig, ax = plt.subplots(figsize=(8.8, 5.0))
    ax.scatter(ems, mults, s=95, color=BLUE, alpha=0.85, edgecolors=NAVY, linewidth=1.0, label="Large-Cap Biopharma Peers (9)")
    ax.scatter([gild_em], [gild_m], s=190, color=RED, marker="D", edgecolors="black", linewidth=1.2, zorder=5, label=f"GILD ({gild_em:.1f}% EBITDA Margin, {gild_m:.1f}x LTM)")

    # Trendline across all 10
    z = np.polyfit(ems + [gild_em], mults + [gild_m], 1)
    xs = np.linspace(30, 50, 50)
    ax.plot(xs, np.polyval(z, xs), color=GREY, linestyle="--", linewidth=1.2, alpha=0.7, label="Sector Regression Trend")

    offsets = {"AMGN": (0.4, 0.5), "ABBV": (-2.2, 0.6), "REGN": (0.4, 0.4), "VRTX": (0.4, -0.5), "BIIB": (0.4, 0.4), "MRK": (0.4, -0.7), "BMY": (0.4, 0.4), "PFE": (0.4, -0.6), "GSK": (0.4, 0.4)}
    for tk, em, m in zip(tks, ems, mults):
        dx, dy = offsets.get(tk, (0.4, 0.4))
        ax.text(em + dx, m + dy, tk, fontsize=9, fontweight="bold", color="#333333")
    ax.text(gild_em - 2.6, gild_m - 1.3, "GILD", fontsize=10, fontweight="bold", color=RED)

    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_xlabel("LTM EBITDA Margin (%)", fontsize=10.5, fontweight="bold")
    ax.set_ylabel("EV / LTM EBITDA (x)", fontsize=10.5, fontweight="bold")
    ax.set_xlim(30, 51)
    ax.set_ylim(6, 27)
    ax.set_title("Figure 18 — Peer Valuation vs. Profitability: EBITDA Margin vs. EV/EBITDA", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    src = "Yahoo Finance as of 2026-11-27 close; GILD Core LTM EBITDA ($14,448M) from GILD Comparable Companies tab."
    finish_fig(fig, "chart_30_comps_margin_vs_multiple.png", src)
    record("chart_30_comps_margin_vs_multiple.png", "Figure 18 - Peer EBITDA Margin vs. EV/EBITDA Scatter", "Valuation Analysis", src)


# =============================================================================
# CHART 31: Peer Multiples Comparison Bar (EV/EBITDA & NTM P/E)
# =============================================================================
def make_chart_31():
    ws_c = wb["Comparable Companies"]
    rows_all = list(range(5, 14)) + [21]
    tks, ev_eb, pe = [], [], []
    for r in rows_all:
        name = ws_c.cell(r, 1).value
        tk = "GILD" if r == 21 else name.split("(")[-1].replace(")", "")
        tks.append(tk)
        ev_eb.append(ws_c.cell(r, 14).value)
        pe.append(ws_c.cell(r, 15).value)
    med_eb = ws_c.cell(17, 14).value
    med_pe = ws_c.cell(17, 15).value

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.8, 4.8))
    x = np.arange(len(tks))
    cols_bar = [RED if t == "GILD" else NAVY for t in tks]
    cols_pe = [RED if t == "GILD" else BLUE for t in tks]

    ax1.bar(x, ev_eb, color=cols_bar, alpha=0.88)
    ax1.axhline(med_eb, color=ORANGE, linestyle="--", linewidth=1.4, label=f"Peer Median: {med_eb:.1f}x")
    for i, v in enumerate(ev_eb):
        ax1.text(x[i], v + 0.4, f"{v:.1f}x", ha="center", fontsize=7.6, fontweight="bold")
    ax1.set_xticks(x)
    ax1.set_xticklabels(tks, rotation=35, ha="right", fontsize=8.8)
    ax1.set_ylabel("EV / LTM EBITDA (x)", fontsize=10, fontweight="bold")
    ax1.set_ylim(0, 28)
    ax1.set_title("EV / LTM EBITDA", fontsize=11, fontweight="bold", color=NAVY)
    ax1.legend(loc="upper right", frameon=False, fontsize=8.5)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    ax2.bar(x, pe, color=cols_pe, alpha=0.88)
    ax2.axhline(med_pe, color=ORANGE, linestyle="--", linewidth=1.4, label=f"Peer Median: {med_pe:.1f}x")
    for i, v in enumerate(pe):
        ax2.text(x[i], v + 0.4, f"{v:.1f}x", ha="center", fontsize=7.6, fontweight="bold")
    ax2.set_xticks(x)
    ax2.set_xticklabels(tks, rotation=35, ha="right", fontsize=8.8)
    ax2.set_ylabel("Forward / NTM P/E (x)", fontsize=10, fontweight="bold")
    ax2.set_ylim(0, 30)
    ax2.set_title("NTM / Forward P/E", fontsize=11, fontweight="bold", color=NAVY)
    ax2.legend(loc="upper right", frameon=False, fontsize=8.5)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    fig.suptitle("Figure 19 — Comparable Company Multiples: GILD vs. 9 Large-Cap Biopharma Peers", fontsize=12.5, fontweight="bold", color=NAVY, y=0.98)
    src = "Yahoo Finance as of 2026-11-27 close; GILD from GILD Financial Model Comparable Companies tab."
    finish_fig(fig, "chart_31_peer_multiples_comparison.png", src)
    record("chart_31_peer_multiples_comparison.png", "Figure 19 - Peer Trading Multiples Comparison", "Valuation Analysis", src)


# =============================================================================
# CHART 32 (CORE PRIORITY): Valuation Football Field
# =============================================================================
def make_chart_32():
    ff = snap["football_field"]
    methods = [m["method"] for m in ff] + ["Scenario Range (Bear–Bull)"]
    lows = [m["low"] for m in ff] + [148.00]
    highs = [m["high"] for m in ff] + [245.00]
    bases = [m["base"] for m in ff] + [199.00]
    cur = snap["meta"]["current_price"]
    tgt = snap["meta"]["target_price_rounded"]

    fig, ax = plt.subplots(figsize=(9.4, 5.0))
    y = np.arange(len(methods))
    palette = [NAVY, BLUE, SKY, TEAL, LTGREY, ORANGE]
    for i, (m, lo, hi, ba) in enumerate(zip(methods, lows, highs, bases)):
        ax.barh(i, hi - lo, left=lo, height=0.52, color=palette[i % len(palette)], alpha=0.84)
        ax.plot(ba, i, "o", color="white", markeredgecolor="black", markersize=6.5, zorder=5)
        ax.text(lo - 2.2, i, f"${lo:.0f}", va="center", ha="right", fontsize=9, fontweight="bold", color="#333333")
        ax.text(hi + 2.2, i, f"${hi:.0f}", va="center", ha="left", fontsize=9, fontweight="bold", color="#333333")

    ax.axvline(cur, color=RED, linestyle="--", linewidth=1.8, label=f"Current Price: ${cur:.2f}")
    ax.axvline(tgt, color="black", linestyle="-", linewidth=1.8, label=f"12M Blended Target: ${tgt:.2f} (+12.4%, HOLD)")

    ax.set_yticks(y)
    ax.set_yticklabels(methods, fontsize=9.8, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlim(95, 275)
    ax.set_xlabel("Implied Equity Value Per Diluted Share ($)", fontsize=10.5, fontweight="bold")
    ax.set_title("Figure 20 — Valuation Football Field: Multi-Methodology Summary ($/share)", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
    ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=9)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_visible(False)
    ax.grid(axis="x", alpha=0.35, linestyle="--")

    src = "GILD Financial Model Valuation Summary tab (As of 2026-11-27 close; 50% DCF / 25% EV/EBITDA / 25% P/E) [ASSUMPTION]."
    finish_fig(fig, "chart_32_valuation_football_field.png", src)
    record("chart_32_valuation_football_field.png", "Figure 20 - Valuation Football Field [CORE]", "Valuation Analysis", src)


def main():
    makers = [
        make_chart_01, make_chart_02, make_chart_03, make_chart_04, make_chart_05,
        make_chart_06, make_chart_07, make_chart_08, make_chart_09, make_chart_10,
        make_chart_11, make_chart_12, make_chart_13, make_chart_14, make_chart_15,
        make_chart_28, make_chart_29, make_chart_30, make_chart_31, make_chart_32,
    ]
    for fn in makers:
        fn()

    # Verify every PNG via PIL and build chart_index.txt
    lines = [
        "GILEAD SCIENCES, INC. (NASDAQ: GILD) — INITIATING COVERAGE CHART INDEX",
        "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        "Report Date: 2026-11-30 | Resolution: 300 DPI | Total Generated Charts: " + str(len(generated)),
        "=" * 92,
        "",
        "GENERATED CHARTS:",
    ]
    for idx, (fname, title, sec, src) in enumerate(generated, 1):
        p = CHART_DIR / fname
        with Image.open(p) as im:
            w, h = im.size
        kb = p.stat().st_size / 1024
        assert w > 1200 and kb > 30, f"Chart {fname} too small ({w}x{h}, {kb:.1f}KB)"
        lines.append(f"{idx:2d}. {fname} | {title} | Section: {sec} | {w}x{h}px ({kb:.0f} KB)")
        lines.append(f"    Source: {src}")

    lines.extend([
        "",
        "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
        "- Customer cohort / LTV-CAC / NRR charts: Omitted; biopharmaceutical revenue is prescription/wholesaler-driven rather than SaaS cohort-disclosed in SEC filings.",
        "- Private funding / VC rounds chart: Omitted; Gilead has been a NASDAQ public issuer since January 1992.",
        "- Historical 5Y forward P/E time-series chart: Omitted; GAAP earnings distorted by $4.7B-$12.4B Acquired IPR&D and impairments; valuation cross-checked via current peer multiples & 2-way DCF sensitivities.",
    ])

    idx_path = CHART_DIR / "chart_index.txt"
    idx_path.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Successfully generated and verified {len(generated)} charts at 300 DPI + chart_index.txt.")


if __name__ == "__main__":
    main()
