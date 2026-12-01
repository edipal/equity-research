#!/usr/bin/env python3
"""
Johnson & Johnson (NYSE: JNJ) — Task 4 Institutional Chart Suite Generator
Generates 22 publication-grade 300 DPI PNG charts + chart_index.txt directly from
the audited Excel model snapshot (data/model_snapshot.json) and verified yfinance CSVs.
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

# Paths
REPO_ROOT = Path(__file__).resolve().parents[4]
JNJ_DIR = REPO_ROOT / "research" / "companies" / "JNJ"
DATA_DIR = JNJ_DIR / "data"
CHART_DIR = JNJ_DIR / "reports" / "charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

SNAP = json.loads((DATA_DIR / "model_snapshot.json").read_text())

# Institutional Palette
NAVY = "#1F4E79"
STEEL = "#2E75B6"
SKY = "#5B9BD5"
LIGHT_BLUE = "#9DC3E6"
AMBER = "#D97706"
CRIMSON = "#B91C1C"
GREEN = "#15803D"
TEAL = "#0F766E"
SLATE = "#64748B"
LIGHT_GRAY = "#E2E8F0"
DARK_TEXT = "#1E293B"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CBD5E1",
    "axes.linewidth": 0.8,
    "axes.titlesize": 12.5,
    "axes.titleweight": "bold",
    "axes.titlecolor": NAVY,
    "axes.labelsize": 10,
    "axes.labelcolor": DARK_TEXT,
    "xtick.labelsize": 9,
    "ytick.labelsize": 9,
    "xtick.color": DARK_TEXT,
    "ytick.color": DARK_TEXT,
    "legend.fontsize": 8.8,
    "legend.frameon": True,
    "legend.facecolor": "white",
    "legend.edgecolor": "#E2E8F0",
    "figure.facecolor": "white",
    "axes.facecolor": "white",
    "grid.color": "#E2E8F0",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
})

YEARS = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
YLBL = ["FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
FCST_YRS = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
FCST_LBL = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]

CHART_LOG: list[tuple[str, str, str]] = []


def save_fig(fig, filename: str, title: str, source: str) -> None:
    fig.text(0.015, 0.01, f"Source: {source} | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY", fontsize=7.5, color="#64748B", style="italic")
    plt.tight_layout(rect=[0, 0.035, 1, 0.98])
    out = CHART_DIR / filename
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    CHART_LOG.append((filename, title, source))
    print(f"Saved {filename}")


def get_series(dct: dict, yrs=YEARS, div=1000.0) -> list[float]:
    return [float(dct[y]) / div for y in yrs]


# ---------------------------------------------------------------------------
# Chart 01: Stock Price Performance vs S&P 500 & XLV (Page 1 Tear Sheet Figure 1)
# ---------------------------------------------------------------------------
def make_chart_01():
    jnj = pd.read_csv(DATA_DIR / "hist_JNJ.csv", index_col=0, parse_dates=True)
    sp = pd.read_csv(DATA_DIR / "hist_GSPC.csv", index_col=0, parse_dates=True)
    xlv = pd.read_csv(DATA_DIR / "hist_XLV.csv", index_col=0, parse_dates=True)
    for df in (jnj, sp, xlv):
        df.index = pd.to_datetime(df.index, utc=True).tz_localize(None)
    cutoff = pd.Timestamp("2023-11-27")
    df = pd.DataFrame({
        "JNJ": jnj["Close"],
        "SP500": sp["Close"],
        "XLV": xlv["Close"],
    }).dropna()
    df = df[df.index >= cutoff]

    fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.5, 5.4), gridspec_kw={"height_ratios": [1.35, 1.0]}, sharex=True)
    ax1.plot(df.index, df["JNJ"], color=NAVY, lw=2.2, label="JNJ Share Price ($)")
    ax1.axhline(SNAP["meta"]["target_price_rounded"], color=AMBER, ls="--", lw=1.6, label=f"12M Target: ${SNAP['meta']['target_price_rounded']:.0f} (HOLD)")
    ax1.axhline(SNAP["meta"]["week52_high"], color=SLATE, ls=":", lw=1.0, alpha=0.8, label=f"52W High: ${SNAP['meta']['week52_high']:.2f}")
    ax1.axhline(SNAP["meta"]["week52_low"], color=CRIMSON, ls=":", lw=1.0, alpha=0.7, label=f"52W Low: ${SNAP['meta']['week52_low']:.2f}")
    ax1.scatter([df.index[-1]], [df["JNJ"].iloc[-1]], color=NAVY, s=45, zorder=5)
    ax1.annotate(f"${df['JNJ'].iloc[-1]:.2f}\n(2026-11-27)", xy=(df.index[-1], df["JNJ"].iloc[-1]),
                 xytext=(-78, -26), textcoords="offset points", fontsize=8.5, fontweight="bold", color=NAVY,
                 bbox=dict(boxstyle="round,pad=0.25", fc="#EFF6FF", ec=NAVY, lw=0.8))
    ax1.set_title("Johnson & Johnson (NYSE: JNJ) — 3-Year Share Price & Relative Performance")
    ax1.set_ylabel("Share Price (USD)")
    ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax1.grid(True, alpha=0.5)
    ax1.legend(loc="upper left", ncol=2, fontsize=8)

    reb_jnj = df["JNJ"] / df["JNJ"].iloc[0] * 100
    reb_sp = df["SP500"] / df["SP500"].iloc[0] * 100
    reb_xlv = df["XLV"] / df["XLV"].iloc[0] * 100
    ax2.plot(df.index, reb_jnj, color=NAVY, lw=2.0, label=f"JNJ ({reb_jnj.iloc[-1]-100:+.1f}%)")
    ax2.plot(df.index, reb_sp, color=STEEL, lw=1.6, ls="--", label=f"S&P 500 ({reb_sp.iloc[-1]-100:+.1f}%)")
    ax2.plot(df.index, reb_xlv, color=TEAL, lw=1.6, ls="-.", label=f"Health Care XLV ({reb_xlv.iloc[-1]-100:+.1f}%)")
    ax2.axhline(100, color="#94A3B8", lw=0.8)
    ax2.set_ylabel("Rebased (Nov 2023 = 100)")
    ax2.grid(True, alpha=0.5)
    ax2.legend(loc="upper left", ncol=3, fontsize=8.3)
    save_fig(fig, "chart_01_stock_price_performance.png", "3-Year Share Price & Relative Performance vs. S&P 500 and XLV", "yfinance market data through 2026-11-27; Analyst Model")


# ---------------------------------------------------------------------------
# Chart 02: Consolidated Revenue Trajectory & YoY Growth
# ---------------------------------------------------------------------------
def make_chart_02():
    rev = get_series(SNAP["is"]["revenue"])
    gr = [None] + [SNAP["is"]["rev_growth"][y] * 100 for y in YEARS[1:]]
    x = np.arange(len(YLBL))
    fig, ax1 = plt.subplots(figsize=(9.5, 4.8))
    colors = [NAVY if i < 4 else STEEL for i in range(len(YLBL))]
    bars = ax1.bar(x, rev, color=colors, width=0.58, zorder=3)
    ax1.axvline(3.5, color=SLATE, ls="--", lw=1.1)
    ax1.text(3.62, max(rev) * 0.96, "Forecast [ASSUMPTION] →", fontsize=8.5, color=SLATE, fontweight="bold")
    for i, b in enumerate(bars):
        ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 1.8, f"${rev[i]:.1f}B", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=DARK_TEXT)
    ax1.set_ylim(0, max(rev) * 1.18)
    ax1.set_ylabel("Consolidated Revenue ($ Billions)")
    ax1.set_xticks(x)
    ax1.set_xticklabels(YLBL)
    ax1.grid(True, axis="y", alpha=0.5)

    ax2 = ax1.twinx()
    ax2.plot(x[1:], gr[1:], color=AMBER, marker="o", lw=2.2, ms=6, label="YoY Growth %", zorder=4)
    for i in range(1, len(x)):
        ax2.text(x[i], gr[i] + 0.55, f"{gr[i]:+.1f}%", ha="center", va="bottom", fontsize=8.2, color=AMBER, fontweight="bold")
    ax2.set_ylim(0, 13.5)
    ax2.set_ylabel("YoY Revenue Growth (%)", color=AMBER)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax1.set_title("Consolidated Revenue Trajectory & Post-Stelara Growth Acceleration (FY22A–FY30E)")
    save_fig(fig, "chart_02_revenue_trajectory_growth.png", "Consolidated Revenue Trajectory & YoY Growth (FY22A–FY30E)", "JNJ FY23/FY25 10-K, Q3 26 10-Q, Analyst Model [ASSUMPTION]")


# ---------------------------------------------------------------------------
# Chart 03 (CORE PRIORITY): Revenue by Segment & Therapeutic Pillar (Stacked Area)
# ---------------------------------------------------------------------------
def make_chart_03():
    onc = get_series(SNAP["rev"]["Total Oncology"])
    imm = get_series(SNAP["rev"]["Total Immunology"])
    neu = get_series(SNAP["rev"]["Total Neuroscience"])
    oth_im = get_series(SNAP["rev"]["Total PH, ID & CVM / Other"])
    cv = get_series(SNAP["rev"]["Total Cardiovascular"])
    su = get_series(SNAP["rev"]["Total Surgery"])
    vi = get_series(SNAP["rev"]["Total Vision"])
    or_s = get_series(SNAP["rev"]["Total Orthopaedics (DePuy Synthes)"])

    x = np.arange(len(YLBL))
    fig, ax = plt.subplots(figsize=(9.8, 5.2))
    ax.stackplot(
        x, onc, imm, neu, oth_im, cv, su, vi, or_s,
        labels=[
            "IM: Oncology", "IM: Immunology", "IM: Neuroscience", "IM: PH/ID/CVM",
            "MedTech: Cardiovascular", "MedTech: Surgery", "MedTech: Vision", "MedTech: Orthopaedics"
        ],
        colors=[NAVY, STEEL, SKY, LIGHT_BLUE, TEAL, GREEN, AMBER, SLATE],
        alpha=0.92
    )
    ax.axvline(3.5, color="white", ls="--", lw=1.5)
    ax.axvline(3.5, color=DARK_TEXT, ls=":", lw=1.2)
    tot = get_series(SNAP["is"]["revenue"])
    for i in [0, 3, 4, 8]:
        ax.text(x[i], tot[i] + 2.5, f"${tot[i]:.1f}B", ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
    ax.set_xticks(x)
    ax.set_xticklabels(YLBL)
    ax.set_ylim(0, max(tot) * 1.15)
    ax.set_ylabel("Revenue ($ Billions)")
    ax.set_title("Revenue Mix Evolution by Segment & Therapeutic Pillar (FY22A–FY30E)")
    ax.legend(loc="upper left", ncol=2, fontsize=8.3)
    ax.grid(True, axis="y", alpha=0.4)
    save_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "Revenue by Segment & Therapeutic Pillar (Stacked Area, FY22A–FY30E)", "JNJ FY23/FY25 10-K, Analyst Model [ASSUMPTION]")


# ---------------------------------------------------------------------------
# Chart 04 (CORE PRIORITY): Revenue by Geography (Stacked Bar)
# ---------------------------------------------------------------------------
def make_chart_04():
    us = get_series(SNAP["rev"]["United States"])
    eu = get_series(SNAP["rev"]["Europe"])
    ap = get_series(SNAP["rev"]["Asia-Pacific & Africa"])
    wh = get_series(SNAP["rev"]["Western Hemisphere (ex-U.S.)"])
    x = np.arange(len(YLBL))

    fig, ax = plt.subplots(figsize=(9.6, 5.0))
    b1 = ax.bar(x, us, width=0.58, color=NAVY, label="United States")
    b2 = ax.bar(x, eu, width=0.58, bottom=us, color=STEEL, label="Europe")
    b3 = ax.bar(x, ap, width=0.58, bottom=np.array(us) + np.array(eu), color=TEAL, label="Asia-Pacific & Africa")
    b4 = ax.bar(x, wh, width=0.58, bottom=np.array(us) + np.array(eu) + np.array(ap), color=AMBER, label="Western Hemisphere (ex-U.S.)")
    ax.axvline(3.5, color=SLATE, ls="--", lw=1.1)
    tot = np.array(us) + np.array(eu) + np.array(ap) + np.array(wh)
    for i in range(len(x)):
        us_pct = us[i] / tot[i] * 100
        ax.text(x[i], tot[i] + 1.8, f"${tot[i]:.1f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=DARK_TEXT)
        ax.text(x[i], us[i] / 2, f"{us_pct:.0f}%", ha="center", va="center", fontsize=8.0, color="white", fontweight="bold")
    ax.set_ylim(0, max(tot) * 1.16)
    ax.set_xticks(x)
    ax.set_xticklabels(YLBL)
    ax.set_ylabel("Revenue ($ Billions)")
    ax.set_title("Worldwide Revenue by Geographic Region (FY22A–FY30E) — U.S. Share Annotated")
    ax.legend(loc="upper left", ncol=4, fontsize=8.5)
    ax.grid(True, axis="y", alpha=0.4)
    save_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Worldwide Revenue by Geographic Region (Stacked Bar, FY22A–FY30E)", "JNJ FY23/FY25 10-K Note 18, Q3 26 10-Q, Analyst Model [ASSUMPTION]")


# ---------------------------------------------------------------------------
# Chart 05: Overcoming the STELARA Cliff (STELARA vs Top Growth Blockbusters)
# ---------------------------------------------------------------------------
def make_chart_05():
    yrs_s = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E"]
    xl = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E"]
    stel = get_series(SNAP["rev"]["STELARA"], yrs_s)
    growth_keys = ["DARZALEX / FASPRO", "TREMFYA", "CARVYKTI", "SPRAVATO", "CAPLYTA (Intra-Cellular)", "RYBREVANT / LAZCLUZE", "TECVAYLI", "TALVEY"]
    growth_sum = [sum(SNAP["rev"][k][y] for k in growth_keys) / 1000.0 for y in yrs_s]

    x = np.arange(len(xl))
    w = 0.36
    fig, ax = plt.subplots(figsize=(9.5, 4.8))
    b1 = ax.bar(x - w / 2, stel, width=w, color=CRIMSON, label="STELARA (Biosimilar Cliff + IRA MFP)")
    b2 = ax.bar(x + w / 2, growth_sum, width=w, color=NAVY, label="Top 8 Growth Blockbusters (Darzalex, Tremfya, Carvykti, Spravato, Caplyta, Rybrevant, Tecvayli, Talvey)")
    for b in b1:
        ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.8, f"${b.get_height():.1f}B", ha="center", fontsize=8.3, color=CRIMSON, fontweight="bold")
    for b in b2:
        ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.8, f"${b.get_height():.1f}B", ha="center", fontsize=8.3, color=NAVY, fontweight="bold")
    ax.set_xticks(x)
    ax.set_xticklabels(xl)
    ax.set_ylim(0, max(growth_sum) * 1.18)
    ax.set_ylabel("Annual Revenue ($ Billions)")
    ax.set_title("Absorbing the STELARA Patent Cliff: STELARA Decline vs. Next-Gen Growth Blockbusters")
    ax.legend(loc="upper left", fontsize=8.3)
    ax.grid(True, axis="y", alpha=0.45)
    save_fig(fig, "chart_05_stelara_cliff_vs_growth_engines.png", "STELARA Patent Cliff vs. Top 8 Innovative Medicine Growth Engines", "JNJ FY25 10-K, Q3 26 10-Q, Analyst Model [ASSUMPTION]")


# ---------------------------------------------------------------------------
# Chart 06: Oncology Franchise Build
# ---------------------------------------------------------------------------
def make_chart_06():
    x = np.arange(len(YLBL))
    darz = get_series(SNAP["rev"]["DARZALEX / FASPRO"])
    erle = get_series(SNAP["rev"]["ERLEADA"])
    carv = get_series(SNAP["rev"]["CARVYKTI"])
    ryb = get_series(SNAP["rev"]["RYBREVANT / LAZCLUZE"])
    bisp = [a + b for a, b in zip(get_series(SNAP["rev"]["TECVAYLI"]), get_series(SNAP["rev"]["TALVEY"]))]
    imbr = get_series(SNAP["rev"]["IMBRUVICA"])
    tot = get_series(SNAP["rev"]["Total Oncology"])
    oth = [max(0, t - (a + b + c + d + e + f)) for t, a, b, c, d, e, f in zip(tot, darz, erle, carv, ryb, bisp, imbr)]

    fig, ax = plt.subplots(figsize=(9.5, 4.9))
    bottom = np.zeros(len(YLBL))
    for vals, lbl, col in [
        (darz, "DARZALEX / FASPRO", NAVY),
        (carv, "CARVYKTI (CAR-T)", TEAL),
        (erle, "ERLEADA", STEEL),
        (ryb, "RYBREVANT / LAZCLUZE", GREEN),
        (bisp, "TECVAYLI + TALVEY", AMBER),
        (imbr, "IMBRUVICA", CRIMSON),
        (oth, "Other Oncology (Akeega/Inlexzo)", SLATE),
    ]:
        ax.bar(x, vals, width=0.58, bottom=bottom, label=lbl, color=col)
        bottom += np.array(vals)
    for i, t in enumerate(tot):
        ax.text(x[i], t + 0.8, f"${t:.1f}B", ha="center", fontsize=8.3, fontweight="bold", color=DARK_TEXT)
    ax.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(YLBL)
    ax.set_ylim(0, max(tot) * 1.18)
    ax.set_ylabel("Oncology Revenue ($ Billions)")
    ax.set_title("Innovative Medicine Oncology Powerhouse Build (FY22A–FY30E)")
    ax.legend(loc="upper left", ncol=2, fontsize=8.2)
    ax.grid(True, axis="y", alpha=0.45)
    save_fig(fig, "chart_06_oncology_franchise_build.png", "Oncology Franchise Revenue Breakdown (FY22A–FY30E)", "JNJ FY23/FY25 10-K, Q3 26 10-Q, Analyst Model [ASSUMPTION]")


# ---------------------------------------------------------------------------
# Chart 07: Immunology Inflection (TREMFYA & Next-Gen vs STELARA)
# ---------------------------------------------------------------------------
def make_chart_07():
    x = np.arange(len(YLBL))
    trem = get_series(SNAP["rev"]["TREMFYA"])
    stel = get_series(SNAP["rev"]["STELARA"])
    tot = get_series(SNAP["rev"]["Total Immunology"])
    oth_next = [max(0, t - tr - st) for t, tr, st in zip(tot, trem, stel)]

    fig, ax = plt.subplots(figsize=(9.5, 4.8))
    ax.plot(x, trem, color=NAVY, marker="o", lw=2.4, label="TREMFYA (IL-23; SubQ UC/CD Surge)")
    ax.plot(x, stel, color=CRIMSON, marker="s", lw=2.2, ls="--", label="STELARA (Biosimilar Cliff)")
    ax.plot(x, tot, color=TEAL, marker="^", lw=2.2, label="Total Immunology Franchise")
    ax.fill_between(x, trem, alpha=0.10, color=NAVY)
    for i in [0, 3, 4, 8]:
        ax.text(x[i], trem[i] + 0.5, f"${trem[i]:.1f}B", ha="center", fontsize=8.2, color=NAVY, fontweight="bold")
        ax.text(x[i], stel[i] + 0.5, f"${stel[i]:.1f}B", ha="center", fontsize=8.2, color=CRIMSON, fontweight="bold")
    ax.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(YLBL)
    ax.set_ylim(0, max(tot) * 1.18)
    ax.set_ylabel("Revenue ($ Billions)")
    ax.set_title("Immunology Inflection: TREMFYA & Next-Gen (IMAAVY/ICOTYDE) Surpass STELARA")
    ax.legend(loc="upper left", fontsize=8.6)
    ax.grid(True, alpha=0.45)
    save_fig(fig, "chart_07_immunology_inflection.png", "Immunology Franchise Inflection — TREMFYA vs. STELARA", "JNJ FY23/FY25 10-K, Q3 26 10-Q, Analyst Model [ASSUMPTION]")


# ---------------------------------------------------------------------------
# Chart 08: Neuroscience Growth Pillar (SPRAVATO + CAPLYTA)
# ---------------------------------------------------------------------------
def make_chart_08():
    x = np.arange(len(YLBL))
    spr = get_series(SNAP["rev"]["SPRAVATO"])
    cap = get_series(SNAP["rev"]["CAPLYTA (Intra-Cellular)"])
    tot = get_series(SNAP["rev"]["Total Neuroscience"])
    legacy = [max(0, t - s - c) for t, s, c in zip(tot, spr, cap)]

    fig, ax = plt.subplots(figsize=(9.5, 4.8))
    ax.bar(x, spr, width=0.56, color=NAVY, label="SPRAVATO (TRD Monotherapy)")
    ax.bar(x, cap, width=0.56, bottom=spr, color=TEAL, label="CAPLYTA (Intra-Cellular Acq., Apr 2025)")
    ax.bar(x, legacy, width=0.56, bottom=np.array(spr) + np.array(cap), color=LIGHT_BLUE, label="INVEGA Franchise & Other CNS")
    for i, t in enumerate(tot):
        ax.text(x[i], t + 0.3, f"${t:.1f}B", ha="center", fontsize=8.3, fontweight="bold", color=DARK_TEXT)
    ax.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(YLBL)
    ax.set_ylim(0, max(tot) * 1.18)
    ax.set_ylabel("Neuroscience Revenue ($ Billions)")
    ax.set_title("Neuroscience Growth Pillar: SPRAVATO & CAPLYTA Reshaping CNS Mix (FY22A–FY30E)")
    ax.legend(loc="upper left", fontsize=8.6)
    ax.grid(True, axis="y", alpha=0.45)
    save_fig(fig, "chart_08_neuroscience_growth_pillar.png", "Neuroscience Revenue Mix — SPRAVATO & CAPLYTA Ramp", "JNJ FY23/FY25 10-K, Q3 26 10-Q, Analyst Model [ASSUMPTION]")


# ---------------------------------------------------------------------------
# Chart 09: MedTech Franchise Mix & Orthopaedics Separation View
# ---------------------------------------------------------------------------
def make_chart_09():
    x = np.arange(len(YLBL))
    cv = get_series(SNAP["rev"]["Total Cardiovascular"])
    su = get_series(SNAP["rev"]["Total Surgery"])
    vi = get_series(SNAP["rev"]["Total Vision"])
    or_s = get_series(SNAP["rev"]["Total Orthopaedics (DePuy Synthes)"])
    tot = get_series(SNAP["rev"]["TOTAL MEDTECH REVENUE"])

    fig, ax = plt.subplots(figsize=(9.5, 4.9))
    ax.bar(x, cv, width=0.58, color=NAVY, label="Cardiovascular (EP, Abiomed, Shockwave)")
    ax.bar(x, su, width=0.58, bottom=cv, color=STEEL, label="Surgery (Ethicon + OTTAVA Robotics)")
    ax.bar(x, vi, width=0.58, bottom=np.array(cv) + np.array(su), color=TEAL, label="Vision (ACUVUE / TECNIS)")
    ax.bar(x, or_s, width=0.58, bottom=np.array(cv) + np.array(su) + np.array(vi), color=SLATE, alpha=0.75, hatch="//", edgecolor="white", label="Orthopaedics (DePuy Synthes — Planned Mid-2027 Sep.)")
    for i, t in enumerate(tot):
        ax.text(x[i], t + 0.7, f"${t:.1f}B", ha="center", fontsize=8.3, fontweight="bold", color=DARK_TEXT)
    ax.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(YLBL)
    ax.set_ylim(0, max(tot) * 1.18)
    ax.set_ylabel("MedTech Revenue ($ Billions)")
    ax.set_title("MedTech Franchise Mix: High-Growth Interventional Pivot vs. Planned Orthopaedics Separation")
    ax.legend(loc="upper left", ncol=2, fontsize=8.2)
    ax.grid(True, axis="y", alpha=0.45)
    save_fig(fig, "chart_09_medtech_franchise_mix.png", "MedTech Franchise Mix & DePuy Synthes Separation Scope", "JNJ FY23/FY25 10-K, Q3 26 10-Q, Analyst Model [ASSUMPTION]")


# ---------------------------------------------------------------------------
# Chart 10: Cardiovascular MedTech Growth Engine
# ---------------------------------------------------------------------------
def make_chart_10():
    x = np.arange(len(YLBL))
    ep = get_series(SNAP["rev"]["Electrophysiology (Biosense Webster)"])
    ab = get_series(SNAP["rev"]["Abiomed (Impella)"])
    sw = get_series(SNAP["rev"]["Shockwave Medical (IVL)"])
    tot = get_series(SNAP["rev"]["Total Cardiovascular"])
    oth = [max(0, t - e - a - s) for t, e, a, s in zip(tot, ep, ab, sw)]

    fig, ax = plt.subplots(figsize=(9.5, 4.8))
    ax.bar(x, ep, width=0.56, color=NAVY, label="Electrophysiology (Biosense Webster)")
    ax.bar(x, ab, width=0.56, bottom=ep, color=STEEL, label="Abiomed (Impella, Acq. Dec 2022)")
    ax.bar(x, sw, width=0.56, bottom=np.array(ep) + np.array(ab), color=AMBER, label="Shockwave Medical (IVL, Acq. May 2024)")
    ax.bar(x, oth, width=0.56, bottom=np.array(ep) + np.array(ab) + np.array(sw), color=SLATE, label="Other Cardiovascular")
    for i, t in enumerate(tot):
        ax.text(x[i], t + 0.25, f"${t:.1f}B", ha="center", fontsize=8.3, fontweight="bold", color=DARK_TEXT)
    ax.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(YLBL)
    ax.set_ylim(0, max(tot) * 1.18)
    ax.set_ylabel("Cardiovascular Revenue ($ Billions)")
    ax.set_title("MedTech Cardiovascular Engine: EP + Abiomed + Shockwave Scaling Past $13B+")
    ax.legend(loc="upper left", ncol=2, fontsize=8.3)
    ax.grid(True, axis="y", alpha=0.45)
    save_fig(fig, "chart_10_cardiovascular_medtech_growth.png", "MedTech Cardiovascular Interventional Sub-Franchise Growth", "JNJ FY23/FY25 10-K, Q3 26 10-Q, Analyst Model [ASSUMPTION]")


# ---------------------------------------------------------------------------
# Chart 11: Profitability & Operating Margin Progression
# ---------------------------------------------------------------------------
def make_chart_11():
    x = np.arange(len(YLBL))
    gm = [SNAP["is"]["gross_margin"][y] * 100 for y in YEARS]
    ebm = [SNAP["is"]["ebit_margin"][y] * 100 for y in YEARS]
    ebdm = [SNAP["is"]["ebitda_margin"][y] * 100 for y in YEARS]

    fig, ax = plt.subplots(figsize=(9.5, 4.8))
    ax.plot(x, gm, color=NAVY, marker="o", lw=2.3, label="GAAP Gross Margin %")
    ax.plot(x, ebdm, color=TEAL, marker="s", lw=2.3, label="GAAP EBITDA Margin % (SBC Expensed)")
    ax.plot(x, ebm, color=AMBER, marker="^", lw=2.3, label="Core GAAP EBIT Margin %")
    for i in [0, 3, 4, 8]:
        ax.text(x[i], gm[i] + 1.2, f"{gm[i]:.1f}%", ha="center", fontsize=8.2, color=NAVY, fontweight="bold")
        ax.text(x[i], ebdm[i] + 1.2, f"{ebdm[i]:.1f}%", ha="center", fontsize=8.2, color=TEAL, fontweight="bold")
        ax.text(x[i], ebm[i] - 2.4, f"{ebm[i]:.1f}%", ha="center", fontsize=8.2, color=AMBER, fontweight="bold")
    ax.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(YLBL)
    ax.set_ylim(18, 76)
    ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.set_ylabel("Margin (% of Revenue)")
    ax.set_title("Profitability & Post-Stelara Margin Expansion Trajectory (FY22A–FY30E)")
    ax.legend(loc="center left", fontsize=8.6)
    ax.grid(True, alpha=0.45)
    save_fig(fig, "chart_11_margin_progression.png", "Gross, Core GAAP EBIT & GAAP EBITDA Margin Progression", "JNJ FY23/FY25 10-K, Analyst Model [ASSUMPTION]")


# ---------------------------------------------------------------------------
# Chart 12: Segment Pre-Tax Operating Profit & Margins
# ---------------------------------------------------------------------------
def make_chart_12():
    x = np.arange(len(YLBL))
    im_ebt = get_series(SNAP["rev"]["Innovative Medicine Segment Pre-Tax Income"])
    mt_ebt = get_series(SNAP["rev"]["MedTech Segment Pre-Tax Income"])
    im_rev = get_series(SNAP["rev"]["TOTAL INNOVATIVE MEDICINE REVENUE"])
    mt_rev = get_series(SNAP["rev"]["TOTAL MEDTECH REVENUE"])
    im_m = [a / b * 100 for a, b in zip(im_ebt, im_rev)]
    mt_m = [a / b * 100 for a, b in zip(mt_ebt, mt_rev)]

    fig, ax1 = plt.subplots(figsize=(9.5, 4.8))
    w = 0.36
    ax1.bar(x - w / 2, im_ebt, width=w, color=NAVY, label="Innovative Medicine Pre-Tax Income ($B)")
    ax1.bar(x + w / 2, mt_ebt, width=w, color=TEAL, label="MedTech Pre-Tax Income ($B)")
    ax1.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(YLBL)
    ax1.set_ylabel("Segment Pre-Tax Income ($ Billions)")
    ax1.set_ylim(0, max(im_ebt) * 1.22)
    ax1.grid(True, axis="y", alpha=0.45)

    ax2 = ax1.twinx()
    ax2.plot(x, im_m, color=SKY, marker="o", lw=2.0, ls="--", label="IM Pre-Tax Margin %")
    ax2.plot(x, mt_m, color=AMBER, marker="s", lw=2.0, ls="--", label="MedTech Pre-Tax Margin %")
    ax2.set_ylim(0, 48)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("Segment Pre-Tax Margin (%)")
    lines1, labels1 = ax1.get_legend_handles_labels()
    lines2, labels2 = ax2.get_legend_handles_labels()
    ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", ncol=2, fontsize=8.2)
    ax1.set_title("Segment Pre-Tax Operating Income & Margin Profile: Innovative Medicine vs. MedTech")
    save_fig(fig, "chart_12_segment_profitability.png", "Segment Pre-Tax Income & Margin Profile (IM vs. MedTech)", "JNJ FY23/FY25 10-K Note 18, Analyst Model [ASSUMPTION]")


# ---------------------------------------------------------------------------
# Chart 13: GAAP vs. Non-GAAP Adjusted Diluted EPS
# ---------------------------------------------------------------------------
def make_chart_13():
    x = np.arange(len(YLBL))
    gaap = [SNAP["is"]["eps_dil"][y] for y in YEARS]
    adj = [SNAP["is"]["adj_eps"][y] for y in YEARS]
    w = 0.36
    fig, ax = plt.subplots(figsize=(9.5, 4.9))
    b1 = ax.bar(x - w / 2, gaap, width=w, color=SKY, label="GAAP Diluted EPS (Total)")
    b2 = ax.bar(x + w / 2, adj, width=w, color=NAVY, label="Non-GAAP Adjusted Diluted EPS (Excl. Intang. Amort & Special Items)")
    for i in range(len(x)):
        ax.text(x[i] - w / 2, gaap[i] + 0.35, f"${gaap[i]:.2f}", ha="center", fontsize=7.6, color=STEEL, fontweight="bold")
        ax.text(x[i] + w / 2, adj[i] + 0.35, f"${adj[i]:.2f}", ha="center", fontsize=7.8, color=NAVY, fontweight="bold")
    ax.annotate("Kenvue Gain\n(+$8.52)", xy=(1 - w / 2, gaap[1]), xytext=(0.45, 16.2),
                arrowprops=dict(arrowstyle="->", color=SLATE), fontsize=7.8, color=SLATE, fontweight="bold")
    ax.annotate("Q1 Talc Reversal\n(~$7B)", xy=(3 - w / 2, gaap[3]), xytext=(2.45, 15.2),
                arrowprops=dict(arrowstyle="->", color=SLATE), fontsize=7.8, color=SLATE, fontweight="bold")
    ax.annotate("Q3 Talc Charge\n($5.5B)", xy=(4 - w / 2, gaap[4]), xytext=(3.85, 2.2),
                arrowprops=dict(arrowstyle="->", color=CRIMSON), fontsize=7.8, color=CRIMSON, fontweight="bold")
    ax.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax.set_xticks(x)
    ax.set_xticklabels(YLBL)
    ax.set_ylim(0, 19.2)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.0f}"))
    ax.set_ylabel("Diluted EPS ($/share)")
    ax.set_title("GAAP vs. Non-GAAP Adjusted Diluted EPS Reconciliation Trajectory (FY22A–FY30E)")
    ax.legend(loc="upper left", fontsize=8.5)
    ax.grid(True, axis="y", alpha=0.45)
    save_fig(fig, "chart_13_gaap_vs_adjusted_eps.png", "GAAP Diluted EPS vs. Non-GAAP Adjusted Diluted EPS (FY22A–FY30E)", "JNJ FY23/FY25 10-K, Q3 26 Ex. 99.2, Analyst Model [ASSUMPTION]")


# ---------------------------------------------------------------------------
# Chart 14: Operating Cash Flow, CapEx & Levered Free Cash Flow
# ---------------------------------------------------------------------------
def make_chart_14():
    x = np.arange(len(YLBL))
    cfo = get_series(SNAP["cf"]["cfo"])
    capex = [-v for v in get_series(SNAP["cf"]["capex"])]
    fcf = get_series(SNAP["cf"]["fcf"])
    fcf_m = [SNAP["cf"]["fcf_margin"][y] * 100 for y in YEARS]

    fig, ax1 = plt.subplots(figsize=(9.5, 4.8))
    w = 0.27
    ax1.bar(x - w, cfo, width=w, color=STEEL, label="Operating Cash Flow (CFO)")
    ax1.bar(x, fcf, width=w, color=NAVY, label="Levered Free Cash Flow (FCF)")
    ax1.bar(x + w, capex, width=w, color=SLATE, label="Capital Expenditures (CapEx)")
    for i in range(len(x)):
        ax1.text(x[i], fcf[i] + 0.8, f"${fcf[i]:.1f}B", ha="center", fontsize=7.8, fontweight="bold", color=NAVY)
    ax1.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(YLBL)
    ax1.set_ylim(0, max(cfo) * 1.22)
    ax1.set_ylabel("Cash Flow ($ Billions)")
    ax1.grid(True, axis="y", alpha=0.45)

    ax2 = ax1.twinx()
    ax2.plot(x, fcf_m, color=AMBER, marker="o", lw=2.1, label="FCF Margin %")
    ax2.set_ylim(10, 38)
    ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax2.set_ylabel("FCF Margin (%)", color=AMBER)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", ncol=2, fontsize=8.3)
    ax1.set_title("Cash Generation Engine: CFO, CapEx & Levered Free Cash Flow (FY22A–FY30E)")
    save_fig(fig, "chart_14_fcf_and_conversion.png", "Operating Cash Flow, CapEx & Levered FCF (FY22A–FY30E)", "JNJ FY23/FY25 10-K, Q3 26 10-Q, Analyst Model [ASSUMPTION]")


# ---------------------------------------------------------------------------
# Chart 15: Talc Litigation Reserve & Scheduled Cash Outflow Timeline
# ---------------------------------------------------------------------------
def make_chart_15():
    yrs_t = ["FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    xl_t = ["FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    rsv = [SNAP["bs"]["talc_reserve"][y] / 1000.0 for y in yrs_t]
    out_at = [0, 0, 0.79, 2.37, 1.975, 1.185, 0.0]

    x = np.arange(len(xl_t))
    fig, ax = plt.subplots(figsize=(9.5, 4.7))
    b1 = ax.bar(x - 0.18, rsv, width=0.35, color=NAVY, label="Ending Balance Sheet Talc Reserve (PV, $B)")
    b2 = ax.bar(x + 0.18, out_at, width=0.35, color=CRIMSON, label="Annual After-Tax Talc Cash Outflow in DCF ($B)")
    for b in b1:
        if b.get_height() > 0.05:
            ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.18, f"${b.get_height():.1f}B", ha="center", fontsize=8.2, color=NAVY, fontweight="bold")
    for b in b2:
        if b.get_height() > 0.05:
            ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.18, f"${b.get_height():.2f}B", ha="center", fontsize=8.2, color=CRIMSON, fontweight="bold")
    ax.text(6, 1.2, "FY30E Terminal Year:\n$0 Talc Outflow\n(Clean Terminal UFCF)", ha="center", fontsize=8.5, fontweight="bold", color=GREEN,
            bbox=dict(boxstyle="round,pad=0.3", fc="#F0FDF4", ec=GREEN, lw=0.9))
    ax.set_xticks(x)
    ax.set_xticklabels(xl_t)
    ax.set_ylim(0, 10.8)
    ax.set_ylabel("USD Billions ($B)")
    ax.set_title("Talc Litigation Resolution: Q3 2026 $9.0B Reserve & Explicit After-Tax Cash Payout Schedule")
    ax.legend(loc="upper right", fontsize=8.5)
    ax.grid(True, axis="y", alpha=0.45)
    save_fig(fig, "chart_15_talc_reserve_cash_schedule.png", "Talc Reserve Roll-Forward & Explicit DCF Cash Settlement Outflows", "JNJ Form 8-K (2026-07-28), Q3 26 10-Q Note 11, Analyst Model [ASSUMPTION]")


# ---------------------------------------------------------------------------
# Chart 16: AAA Balance Sheet & Deleveraging Trajectory
# ---------------------------------------------------------------------------
def make_chart_16():
    bs_yrs = ["FY2022A", "FY2023A", "FY2024A", "FY2025A", "Q3 2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
    bs_lbl = ["FY22A", "FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
    gd = [SNAP["bs"]["gross_debt"][y] / 1000.0 for y in bs_yrs]
    cash = [SNAP["bs"]["total_cash"][y] / 1000.0 for y in bs_yrs]
    nd_eb = [SNAP["bs"]["nd_ebitda"][y] for y in bs_yrs]

    x = np.arange(len(bs_lbl))
    fig, ax1 = plt.subplots(figsize=(9.6, 4.8))
    w = 0.35
    ax1.bar(x - w / 2, gd, width=w, color=NAVY, label="Total Gross Debt ($B)")
    ax1.bar(x + w / 2, cash, width=w, color=TEAL, label="Cash & Marketable Securities ($B)")
    ax1.axvline(4.5, color=SLATE, ls="--", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(bs_lbl)
    ax1.set_ylabel("USD Billions ($B)")
    ax1.set_ylim(0, max(max(gd), max(cash)) * 1.2)
    ax1.grid(True, axis="y", alpha=0.45)

    ax2 = ax1.twinx()
    ax2.plot(x, nd_eb, color=AMBER, marker="o", lw=2.2, label="Net Debt / GAAP EBITDA (x)")
    ax2.axhline(0, color="#94A3B8", lw=0.9, ls=":")
    for i in [0, 3, 4, 6, 9]:
        ax2.text(x[i], nd_eb[i] + 0.08, f"{nd_eb[i]:.2f}x", ha="center", fontsize=8.2, color=AMBER, fontweight="bold")
    ax2.set_ylabel("Net Debt / EBITDA (x)", color=AMBER)
    ax2.set_ylim(-1.2, 1.5)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", ncol=2, fontsize=8.3)
    ax1.set_title("AAA/Aaa Balance Sheet Fortress: Post-M&A Deleveraging & Net Cash Inflection by FY28E")
    save_fig(fig, "chart_16_aaa_balance_sheet_deleveraging.png", "AAA Balance Sheet Deleveraging & Net Debt / EBITDA (FY22A–FY30E)", "JNJ FY23/FY25 10-K, Q3 26 10-Q, Analyst Model [ASSUMPTION]")


# ---------------------------------------------------------------------------
# Chart 17: 64-Year Dividend King & Capital Return (Dividends vs Buybacks)
# ---------------------------------------------------------------------------
def make_chart_17():
    x = np.arange(len(YLBL))
    divs = [-v for v in get_series(SNAP["cf"]["dividends"])]
    bb = [-v for v in get_series(SNAP["cf"]["buybacks"])]
    dps = [SNAP["is"]["dps"][y] for y in YEARS]

    fig, ax1 = plt.subplots(figsize=(9.5, 4.8))
    ax1.bar(x, divs, width=0.56, color=NAVY, label="Cash Dividends Paid ($B)")
    ax1.bar(x, bb, width=0.56, bottom=divs, color=SKY, label="Share Repurchases ($B)")
    for i in range(len(x)):
        ax1.text(x[i], divs[i] + bb[i] + 0.5, f"${divs[i]+bb[i]:.1f}B", ha="center", fontsize=8.0, fontweight="bold", color=DARK_TEXT)
    ax1.axvline(3.5, color=SLATE, ls="--", lw=1.0)
    ax1.set_xticks(x)
    ax1.set_xticklabels(YLBL)
    ax1.set_ylim(0, max(np.array(divs) + np.array(bb)) * 1.22)
    ax1.set_ylabel("Annual Shareholder Return ($ Billions)")
    ax1.grid(True, axis="y", alpha=0.45)

    ax2 = ax1.twinx()
    ax2.plot(x, dps, color=AMBER, marker="o", lw=2.3, label="Dividends Per Share ($/sh)")
    for i in [0, 3, 4, 8]:
        ax2.text(x[i], dps[i] + 0.18, f"${dps[i]:.2f}", ha="center", fontsize=8.3, color=AMBER, fontweight="bold")
    ax2.set_ylim(3.5, 7.6)
    ax2.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:.2f}"))
    ax2.set_ylabel("Dividends Per Share ($/sh)", color=AMBER)
    l1, lb1 = ax1.get_legend_handles_labels()
    l2, lb2 = ax2.get_legend_handles_labels()
    ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", ncol=2, fontsize=8.4)
    ax1.set_title("Dividend King Capital Return: 64 Consecutive Years of Increases & Disciplined Buybacks")
    save_fig(fig, "chart_17_dividend_king_capital_return.png", "64-Year Dividend King DPS Growth & Total Capital Return", "JNJ FY23/FY25 10-K, Q3 26 10-Q, Analyst Model [ASSUMPTION]")


# ---------------------------------------------------------------------------
# Chart 20: Hybrid Comps Scatter (Revenue Growth vs EV/LTM EBITDA)
# ---------------------------------------------------------------------------
def make_chart_20():
    peers = SNAP["comps"]["peers"]
    fig, ax = plt.subplots(figsize=(9.4, 5.0))
    for p in peers:
        tkr = p["ticker"]
        gx, ey = p["rev_growth"], p["ev_ebitda"]
        if tkr == "JNJ":
            ax.scatter(gx, ey, s=220, color=CRIMSON, marker="*", edgecolor="black", lw=0.8, zorder=6, label="JNJ (Target — 21.3x Core EV/EBITDA)")
            ax.annotate("JNJ", (gx, ey), xytext=(8, 6), textcoords="offset points", fontsize=9.5, fontweight="bold", color=CRIMSON)
        elif p["subsector"] == "Biopharma":
            ax.scatter(gx, ey, s=95, color=NAVY, alpha=0.85, zorder=4)
            ax.annotate(tkr, (gx, ey), xytext=(6, 4), textcoords="offset points", fontsize=8.8, fontweight="bold", color=NAVY)
        else:
            ax.scatter(gx, ey, s=95, color=TEAL, marker="D", alpha=0.85, zorder=4)
            ax.annotate(tkr, (gx, ey), xytext=(6, -10 if tkr == "BSX" else 4), textcoords="offset points", fontsize=8.8, fontweight="bold", color=TEAL)

    # Legend proxies
    ax.scatter([], [], s=90, color=NAVY, label="Large-Cap Biopharma Peers (6)")
    ax.scatter([], [], s=90, color=TEAL, marker="D", label="Large-Cap MedTech Peers (4)")
    ax.axhline(SNAP["comps"]["median_all_ev_ebitda"], color=SLATE, ls="--", lw=1.1, label=f"10-Peer Median EV/EBITDA ({SNAP['comps']['median_all_ev_ebitda']:.1f}x)")
    ax.set_xlabel("Revenue Growth Rate (YoY %)")
    ax.set_ylabel("EV / LTM EBITDA (x)")
    ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("{x:.0f}x"))
    ax.set_xlim(-3, 43)
    ax.set_ylim(5, 31)
    ax.set_title("Hybrid Valuation Positioning: Revenue Growth vs. EV / LTM EBITDA (JNJ vs. 10 Peers)")
    ax.legend(loc="lower right", fontsize=8.5)
    ax.grid(True, alpha=0.45)
    save_fig(fig, "chart_20_comps_growth_vs_ev_ebitda.png", "Hybrid Peer Scatter — Revenue Growth vs. EV / LTM EBITDA", "yfinance market data as of 2026-11-27; Analyst Model")


# ---------------------------------------------------------------------------
# Chart 21: Hybrid Peer Multiples Bar Comparison (EV/EBITDA & Forward P/E)
# ---------------------------------------------------------------------------
def make_chart_21():
    peers = sorted(SNAP["comps"]["peers"], key=lambda p: p["ev_ebitda"], reverse=True)
    tkrs = [p["ticker"] for p in peers]
    eveb = [p["ev_ebitda"] for p in peers]
    fpe = [p["fwd_pe"] for p in peers]
    cols_eb = [CRIMSON if t == "JNJ" else (NAVY if p["subsector"] == "Biopharma" else TEAL) for t, p in zip(tkrs, peers)]

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.8))
    y = np.arange(len(tkrs))
    ax1.barh(y, eveb, color=cols_eb, height=0.62)
    ax1.axvline(SNAP["comps"]["median_all_ev_ebitda"], color=AMBER, ls="--", lw=1.5, label=f"10-Peer Median: {SNAP['comps']['median_all_ev_ebitda']:.1f}x")
    for i, v in enumerate(eveb):
        ax1.text(v + 0.4, y[i], f"{v:.1f}x", va="center", fontsize=8.3, fontweight="bold" if tkrs[i] == "JNJ" else "normal")
    ax1.set_yticks(y)
    ax1.set_yticklabels(tkrs)
    ax1.invert_yaxis()
    ax1.set_xlim(0, 32)
    ax1.set_title("EV / LTM EBITDA (x)")
    ax1.legend(loc="lower right", fontsize=8.2)
    ax1.grid(True, axis="x", alpha=0.45)

    peers_pe = sorted(SNAP["comps"]["peers"], key=lambda p: p["fwd_pe"], reverse=True)
    tkrs2 = [p["ticker"] for p in peers_pe]
    fpe2 = [p["fwd_pe"] for p in peers_pe]
    cols_pe = [CRIMSON if t == "JNJ" else (NAVY if p["subsector"] == "Biopharma" else TEAL) for t, p in zip(tkrs2, peers_pe)]
    ax2.barh(y, fpe2, color=cols_pe, height=0.62)
    ax2.axvline(SNAP["comps"]["median_all_fwd_pe"], color=AMBER, ls="--", lw=1.5, label=f"10-Peer Median: {SNAP['comps']['median_all_fwd_pe']:.1f}x")
    for i, v in enumerate(fpe2):
        ax2.text(v + 0.4, y[i], f"{v:.1f}x", va="center", fontsize=8.3, fontweight="bold" if tkrs2[i] == "JNJ" else "normal")
    ax2.set_yticks(y)
    ax2.set_yticklabels(tkrs2)
    ax2.invert_yaxis()
    ax2.set_xlim(0, 32)
    ax2.set_title("Forward P/E (NTM / FY27E)")
    ax2.legend(loc="lower right", fontsize=8.2)
    ax2.grid(True, axis="x", alpha=0.45)

    fig.suptitle("Hybrid Peer Valuation Benchmark — JNJ Trades at 30%–35% Premium to Peer Medians", fontsize=12, fontweight="bold", color=NAVY, y=0.99)
    save_fig(fig, "chart_21_comps_valuation_multiples.png", "Hybrid Peer EV/EBITDA & Forward P/E Comparison", "yfinance market data as of 2026-11-27; Analyst Model")


# ---------------------------------------------------------------------------
# Chart 25: Sum-of-the-Parts (SOTP) Valuation Waterfall Bridge
# ---------------------------------------------------------------------------
def make_chart_25():
    sotp = SNAP["sotp"]
    labels = ["Innovative\nMedicine\n(17.5x)", "Core MedTech\nex-Ortho\n(18.5x)", "DePuy Synthes\nOrthopaedics\n(12.0x)", "Corporate\nOverhead\n(15.0x)", "Total SOTP\nEV\n(17.5x)", "Net Debt &\nAfter-Tax\nTalc PV", "SOTP\nEquity Value\n($258.83/sh)"]
    vals = [
        sotp["rows"][0]["ev_base"] / 1000.0,
        sotp["rows"][1]["ev_base"] / 1000.0,
        sotp["rows"][2]["ev_base"] / 1000.0,
        sotp["rows"][3]["ev_base"] / 1000.0,
        sotp["total_ev_base"] / 1000.0,
        sotp["net_debt_talc_adj"] / 1000.0,
        sotp["eq_base"] / 1000.0,
    ]
    bottoms = [0, vals[0], vals[0] + vals[1], vals[0] + vals[1] + vals[2] + vals[3], 0, vals[4] + vals[5], 0]
    heights = [vals[0], vals[1], vals[2], abs(vals[3]), vals[4], abs(vals[5]), vals[6]]
    colors = [NAVY, TEAL, SKY, CRIMSON, STEEL, AMBER, GREEN]

    x = np.arange(len(labels))
    fig, ax = plt.subplots(figsize=(9.8, 5.0))
    bars = ax.bar(x, heights, bottom=bottoms, width=0.58, color=colors, edgecolor="white")
    for i in range(len(labels)):
        top = bottoms[i] + heights[i]
        txt = f"${vals[i]:,.1f}B" if vals[i] >= 0 else f"-${abs(vals[i]):,.1f}B"
        ax.text(x[i], top + 12, txt, ha="center", va="bottom", fontsize=8.5, fontweight="bold", color=DARK_TEXT)
    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=8.3)
    ax.set_ylim(0, max(vals[4], vals[0] + vals[1] + vals[2]) * 1.16)
    ax.set_ylabel("USD Billions ($B)")
    ax.set_title("Sum-of-the-Parts (SOTP) Valuation Bridge — Valuing DePuy Synthes Separation & Talc PV")
    ax.grid(True, axis="y", alpha=0.45)
    save_fig(fig, "chart_25_sotp_valuation_bridge.png", "Sum-of-the-Parts Valuation Bridge (FY27E EBITDA Basis)", "JNJ Analyst Model [ASSUMPTION]")


# ---------------------------------------------------------------------------
# Chart 28 (CORE PRIORITY): 5x5 DCF Sensitivity Heatmap (WACC x Terminal g)
# ---------------------------------------------------------------------------
def make_chart_28():
    sg = SNAP["dcf"]["sens_wacc_g"]
    mat = np.array(sg["grid"])
    row_lbls = [f"{w:.2f}%" for w in sg["waccs"]]
    col_lbls = [f"{g:.2f}%" for g in sg["gs"]]

    fig, ax = plt.subplots(figsize=(8.6, 5.2))
    cmap = sns.diverging_palette(10, 145, s=70, l=55, as_cmap=True)
    sns.heatmap(
        mat, annot=True, fmt=".2f", cmap=cmap, center=SNAP["meta"]["current_price"],
        xticklabels=col_lbls, yticklabels=row_lbls, linewidths=1.0, linecolor="white",
        cbar_kws={"label": "Implied Share Price ($)"}, ax=ax,
        annot_kws={"size": 10, "weight": "bold"}
    )
    # Highlight Base center cell (2, 2) with crisp dark navy box
    ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0, clip_on=False))
    # Prefix $ to annotations cleanly
    for txt in ax.texts:
        txt.set_text(f"${txt.get_text()}")
    ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontweight="bold")
    ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold")
    ax.set_title(f"DCF Sensitivity Analysis: Implied Share Price ($) — WACC vs. Terminal Growth (Base: ${mat[2,2]:.2f} vs. Current: ${SNAP['meta']['current_price']:.2f})")
    save_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "5x5 DCF Sensitivity Heatmap (WACC x Terminal Growth g)", "JNJ Financial Model DCF Tab (Live SUMPRODUCT Formulas) [ASSUMPTION]")


# ---------------------------------------------------------------------------
# Chart 32 (CORE PRIORITY): Institutional Valuation Football Field
# ---------------------------------------------------------------------------
def make_chart_32():
    methods = SNAP["valuation_methods"][:-1]  # Exclude blended total row, plot separately at bottom
    blended = SNAP["valuation_methods"][-1]
    all_rows = methods + [blended]
    labels = [
        "DCF — Perpetuity Growth\n(35% Weight | g=2.50%)",
        "DCF — Exit Multiple\n(15% Weight | 16.5x EBITDA)",
        "Trading Comparables\n(25% Weight | FY27E Mults)",
        "Sum-of-the-Parts (SOTP)\n(25% Weight | Incl. Ortho Sep.)",
        "52-Week Trading Range\n(0% Weight | Reference)",
        "Street Consensus Target\n(0% Weight | 22 Analysts)",
        "BLENDED 12M TARGET\n(100% Weighted Range)",
    ]
    lows = [r["low"] for r in all_rows]
    bases = [r["base"] for r in all_rows]
    highs = [r["high"] for r in all_rows]
    colors = [NAVY, STEEL, TEAL, SKY, SLATE, "#94A3B8", AMBER]

    y = np.arange(len(labels))
    fig, ax = plt.subplots(figsize=(10.0, 5.4))
    for i in range(len(labels)):
        ax.barh(y[i], highs[i] - lows[i], left=lows[i], height=0.52, color=colors[i], alpha=0.85, edgecolor="white")
        ax.scatter(bases[i], y[i], color="white", edgecolor=DARK_TEXT, s=55, zorder=5, lw=1.4)
        ax.text(lows[i] - 3.0, y[i], f"${lows[i]:.0f}", ha="right", va="center", fontsize=8.5, fontweight="bold", color=DARK_TEXT)
        ax.text(highs[i] + 3.0, y[i], f"${highs[i]:.0f}", ha="left", va="center", fontsize=8.5, fontweight="bold", color=DARK_TEXT)
        ax.text(bases[i], y[i] - 0.34, f"${bases[i]:.2f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=DARK_TEXT)

    cur = SNAP["meta"]["current_price"]
    tgt = SNAP["meta"]["target_price_rounded"]
    ax.axvline(cur, color=CRIMSON, ls="--", lw=1.8, label=f"Current Price: ${cur:.2f} (2026-11-27)")
    ax.axvline(tgt, color=GREEN, ls="-", lw=2.0, label=f"12M Target Price: ${tgt:.2f} (HOLD, {SNAP['meta']['implied_return_pct']:+.1f}%)")

    ax.set_yticks(y)
    ax.set_yticklabels(labels, fontsize=8.6)
    ax.invert_yaxis()
    ax.set_ylim(len(labels) - 0.35, -0.85)
    ax.set_xlim(165, 355)
    ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.set_xlabel("Implied Share Price (USD)")
    ax.set_title("Johnson & Johnson (NYSE: JNJ) — Institutional Valuation Football Field", pad=24)
    ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.07), ncol=2, fontsize=8.6, frameon=True)
    ax.grid(True, axis="x", alpha=0.45)
    save_fig(fig, "chart_32_valuation_football_field.png", "Valuation Football Field — DCF, Comps, SOTP & Market References", "JNJ Financial Model Valuation Summary Tab; yfinance 2026-11-27 [ASSUMPTION]")


# ---------------------------------------------------------------------------
# Main Runner & chart_index.txt Writer
# ---------------------------------------------------------------------------
def main():
    make_chart_01()
    make_chart_02()
    make_chart_03()
    make_chart_04()
    make_chart_05()
    make_chart_06()
    make_chart_07()
    make_chart_08()
    make_chart_09()
    make_chart_10()
    make_chart_11()
    make_chart_12()
    make_chart_13()
    make_chart_14()
    make_chart_15()
    make_chart_16()
    make_chart_17()
    make_chart_20()
    make_chart_21()
    make_chart_25()
    make_chart_28()
    make_chart_32()

    idx_lines = [
        "JOHNSON & JOHNSON (NYSE: JNJ) — INSTITUTIONAL CHART INDEX (TASK 4)",
        "Report Date: 2026-11-30 | Market Close: 2026-11-27 ($275.51) | Rating: HOLD | Target: $268.00",
        "Status: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
        f"Total Charts Generated: {len(CHART_LOG)} (All 300 DPI PNGs)",
        "=" * 92,
        "",
    ]
    for i, (fn, title, src) in enumerate(CHART_LOG, 1):
        star = " [CORE PRIORITY]" if any(fn.startswith(p) for p in ("chart_03", "chart_04", "chart_28", "chart_32")) else ""
        idx_lines.append(f"{i:02d}. {fn}{star}")
        idx_lines.append(f"    Title : {title}")
        idx_lines.append(f"    Source: {src}")
        idx_lines.append("")

    idx_lines.extend([
        "=" * 92,
        "OMITTED NON-DISCLOSED CHARTS (NO-FABRICATION COMPLIANCE):",
        "- SaaS / Customer Cohort Retention / ARR Bridge / Unit Economics: Not applicable to large-cap biopharma & MedTech.",
        "- Private Funding Rounds / Valuation Step-Ups: Public company since 1944 (NYSE: JNJ).",
        "- Precedent M&A Takeover Multiple Chart: Omitted from target weighting (0% weight; $679B Dow 30 blue-chip takeover unlikely).",
    ])
    (CHART_DIR / "chart_index.txt").write_text("\n".join(idx_lines))
    print(f"\nWrote chart_index.txt ({len(CHART_LOG)} charts logged).")


if __name__ == "__main__":
    main()
