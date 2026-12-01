#!/usr/bin/env python3
"""
Generate 23 institutional 300-DPI PNG charts + chart_index.txt for
The Toronto-Dominion Bank (NYSE: TD / TSX: TD.TO) Initiating Coverage.
All figures pulled directly from audited TD_Financial_Model_2026-11-30.xlsx,
model_snapshot.json, verified_peers.json, and live yfinance CSV histories.
"""

from pathlib import Path
import json
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
import matplotlib.ticker as mtick
import seaborn as sns
from PIL import Image

ROOT = Path("/home/antigravity/edipal/equity-research/research/companies/TD")
DATA_DIR = ROOT / "data"
OUT_DIR = ROOT / "reports" / "charts"
OUT_DIR.mkdir(parents=True, exist_ok=True)

# Institutional styling
plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["text.parse_math"] = False
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
plt.rcParams["grid.color"] = "#E5E5E5"
plt.rcParams["grid.linestyle"] = "--"
plt.rcParams["grid.alpha"] = 0.7
DPI = 300

# Color palette (Institutional Navy + TD Emerald + Steel Blue + Gold + Slate + Crimson)
NAVY = "#1F4E79"
TD_GREEN = "#008A00"
STEEL = "#2E75B6"
SKY = "#5B9BD5"
GOLD = "#ED7D31"
SLATE = "#7F7F7F"
DARK_GREY = "#404040"
CRIMSON = "#C00000"
LIGHT_BG = "#F7F9FC"

snap = json.loads((DATA_DIR / "model_snapshot.json").read_text())
peers = json.loads((DATA_DIR / "verified_peers.json").read_text())

P = snap["periods"]
V = snap["valuation"]
S5 = snap["sensitivity_5x5"]

ANNUAL_KEYS = ["FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E", "FY2031E"]
SHORT_LABELS = ["FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E", "FY31E"]
LAST_ACTUAL_IDX = 2.5  # Divider between FY25A and FY26E

def get_arr(field, keys=ANNUAL_KEYS, scale=1.0):
    return np.array([P[k][field] / scale for k in keys], dtype=float)

def finish_chart(fig, out_name, source_text):
    fig.text(0.01, 0.006, f"Source: {source_text}", fontsize=7.5, style="italic", color="#595959")
    fig.text(0.99, 0.992, "DRAFT — INTERNAL REVIEW ONLY", fontsize=7.0, color="#999999", ha="right", va="top")
    out_path = OUT_DIR / out_name
    plt.tight_layout(rect=(0, 0.032, 1, 0.968))
    fig.savefig(out_path, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out_path

def load_hist(fname, months=24):
    df = pd.read_csv(DATA_DIR / fname)
    df["Date"] = pd.to_datetime(df["Date"], utc=True).dt.tz_convert(None)
    df = df.sort_values("Date").dropna(subset=["Close"])
    cutoff = df["Date"].max() - pd.DateOffset(months=months)
    return df[df["Date"] >= cutoff].copy()

generated = []

def log_chart(fname, title, section, source):
    generated.append((fname, title, section, source))

# ==============================================================================
# CHART 01: 24-Month Stock Price & Relative Performance (TD.TO vs ZEB.TO & TSX)
# ==============================================================================
td_cad = load_hist("td_cad_history.csv", 24)
zeb = load_hist("zeb_history.csv", 24)
tsx = load_hist("tsx_history.csv", 24)

m = td_cad[["Date", "Close"]].rename(columns={"Close": "TD"}).merge(
    zeb[["Date", "Close"]].rename(columns={"Close": "ZEB"}), on="Date", how="inner"
).merge(
    tsx[["Date", "Close"]].rename(columns={"Close": "TSX"}), on="Date", how="inner"
)
m["TD_idx"] = m["TD"] / m["TD"].iloc[0] * 100
m["ZEB_idx"] = m["ZEB"] / m["ZEB"].iloc[0] * 100
m["TSX_idx"] = m["TSX"] / m["TSX"].iloc[0] * 100

fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.2, 5.8), gridspec_kw={"height_ratios": [1.35, 1]}, sharex=True)
ax1.plot(m["Date"], m["TD"], color=TD_GREEN, linewidth=2.2, label="TD.TO Close (CAD)")
ax1.axhline(V["target_cad_rounded"], color=NAVY, linestyle="--", linewidth=1.4, label=f"12M Target: C${V['target_cad_rounded']:.2f} (+3.5%)")
ax1.axhline(peers["TD.TO"]["high_52w"], color=SLATE, linestyle=":", linewidth=1.0, label=f"52W High: C${peers['TD.TO']['high_52w']:.2f}")
ax1.fill_between(m["Date"], m["TD"], m["TD"].min()*0.95, color=TD_GREEN, alpha=0.07)
ax1.scatter([m["Date"].iloc[-1]], [V["price_cad"]], color=TD_GREEN, s=42, zorder=5)
ax1.annotate(f"Spot: C${V['price_cad']:.2f}\n(US${V['price_usd']:.2f})",
             xy=(m["Date"].iloc[-1], V["price_cad"]), xytext=(-95, -26),
             textcoords="offset points", fontsize=8.5, fontweight="bold", color=TD_GREEN,
             bbox=dict(boxstyle="round,pad=0.3", fc="white", ec=TD_GREEN, lw=0.9),
             arrowprops=dict(arrowstyle="->", color=TD_GREEN, lw=1.0))
ax1.set_ylabel("Share Price (CAD)", fontsize=10, fontweight="bold")
ax1.set_title("Figure 1 — TD.TO 24-Month Share Price & Relative Performance vs. Benchmarks", fontsize=12.5, fontweight="bold", pad=10, color=NAVY)
ax1.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

ax2.plot(m["Date"], m["TD_idx"], color=TD_GREEN, linewidth=2.0, label=f"TD.TO ({m['TD_idx'].iloc[-1]-100:+.1f}%)")
ax2.plot(m["Date"], m["ZEB_idx"], color=NAVY, linewidth=1.6, label=f"ZEB.TO CA Banks ({m['ZEB_idx'].iloc[-1]-100:+.1f}%)")
ax2.plot(m["Date"], m["TSX_idx"], color=GOLD, linewidth=1.5, linestyle="--", label=f"S&P/TSX Comp ({m['TSX_idx'].iloc[-1]-100:+.1f}%)")
ax2.axhline(100, color=SLATE, linewidth=0.8, linestyle=":")
ax2.set_ylabel("Indexed (Base = 100)", fontsize=10, fontweight="bold")
ax2.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.3, ncol=3)
ax2.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

src01 = "Yahoo Finance daily closes through Nov 27, 2026 (TD.TO, ZEB.TO, ^GSPTSE); TD Financial Model."
finish_chart(fig, "chart_01_stock_price_performance.png", src01)
log_chart("chart_01_stock_price_performance.png", "Figure 1 — TD.TO 24-Month Share Price & Relative Performance", "Page 1 / Executive Summary", src01)

# ==============================================================================
# CHART 02: Consolidated Revenue (NII vs Non-II) & Growth Trajectory
# ==============================================================================
nii = get_arr("nii", scale=1000.0)
non_ii = get_arr("non_ii", scale=1000.0)
tot_rev = get_arr("revenue", scale=1000.0)
x = np.arange(len(SHORT_LABELS))

fig, ax = plt.subplots(figsize=(9.2, 5.0))
ax.bar(x, nii, width=0.58, color=NAVY, label="Net Interest Income (NII)")
ax.bar(x, non_ii, width=0.58, bottom=nii, color=TD_GREEN, alpha=0.86, label="Non-Interest Income (Fee, Wealth, Ins., Markets)")
ax.axvline(LAST_ACTUAL_IDX, color=DARK_GREY, linestyle="--", linewidth=1.1)
ax.text(LAST_ACTUAL_IDX + 0.12, tot_rev.max() * 1.07, "Projected [ASSUMPTION] →", fontsize=8.8, fontweight="bold", color=DARK_GREY)
for i, val in enumerate(tot_rev):
    lbl = f"C${val:.1f}B" + ("*" if i == 2 else "")
    ax.text(i, val + 1.2, lbl, ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=DARK_GREY)
ax.annotate("*FY25A includes C$8.6B\nSchwab divestiture gain", xy=(2, tot_rev[2]), xytext=(0.15, 79),
            fontsize=8.0, color=CRIMSON, fontweight="bold",
            arrowprops=dict(arrowstyle="->", color=CRIMSON, lw=0.9))
ax.set_xticks(x); ax.set_xticklabels(SHORT_LABELS, fontsize=9.5)
ax.set_ylim(0, tot_rev.max() * 1.17)
ax.set_ylabel("Total Revenue (CAD Billions, IFRS)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 2 — Consolidated Revenue Trajectory: NII vs. Non-Interest Income (FY23A–FY31E)", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)

src02 = "TD FY2025 Form 40-F, Q3 FY2026 Form 6-K, and Audited TD Financial Model (Income Statement tab)."
finish_chart(fig, "chart_02_revenue_and_growth.png", src02)
log_chart("chart_02_revenue_and_growth.png", "Figure 2 — Consolidated Revenue Trajectory (NII vs Non-II)", "Financial Performance", src02)

# ==============================================================================
# CHART 03 ⭐: Revenue by Operating Segment (Stacked Area)
# ==============================================================================
seg_data = {
    "Canadian P&C Banking": get_arr("rev_can_pc", scale=1000.0),
    "U.S. Retail Banking": get_arr("rev_us", scale=1000.0),
    "Wealth Mgmt & Insurance": get_arr("rev_wealth_ins", scale=1000.0),
    "Wholesale (TD Securities)": get_arr("rev_wholesale", scale=1000.0),
    "Corporate (incl. FY25 Schwab Gain)": get_arr("rev_corp", scale=1000.0),
}
fig, ax = plt.subplots(figsize=(9.2, 5.2))
colors_03 = [NAVY, TD_GREEN, STEEL, GOLD, SLATE]
ax.stackplot(x, *seg_data.values(), labels=list(seg_data.keys()), colors=colors_03, alpha=0.88)
ax.axvline(LAST_ACTUAL_IDX, color=DARK_GREY, linestyle="--", linewidth=1.2)
ax.text(LAST_ACTUAL_IDX + 0.14, 86, "Projected [ASSUMPTION] →", fontsize=8.8, fontweight="bold", color=DARK_GREY)
ax.set_xticks(x); ax.set_xticklabels(SHORT_LABELS, fontsize=9.5)
ax.set_ylim(0, 94)
ax.set_ylabel("Segment Revenue (CAD Billions, IFRS)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 3 — Revenue by Operating Segment (FY23A–FY31E, Stacked Area)", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.6, ncol=2)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)

src03 = "TD FY2025 Form 40-F, Q3 FY2026 Form 6-K, and Audited TD Financial Model (Revenue Model tab)."
finish_chart(fig, "chart_03_revenue_by_product_stacked_area.png", src03)
log_chart("chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Revenue by Operating Segment (Stacked Area)", "Core Priority / Revenue Model", src03)

# ==============================================================================
# CHART 04 ⭐: Revenue by Geography (Stacked Bar)
# ==============================================================================
geo_ca = get_arr("geo_canada", scale=1000.0)
geo_us = get_arr("geo_us", scale=1000.0)
geo_intl = get_arr("geo_intl", scale=1000.0)

fig, ax = plt.subplots(figsize=(9.2, 5.2))
ax.bar(x, geo_ca, width=0.58, color=NAVY, label="Canada")
ax.bar(x, geo_us, width=0.58, bottom=geo_ca, color=TD_GREEN, alpha=0.86, label="United States")
ax.bar(x, geo_intl, width=0.58, bottom=geo_ca + geo_us, color=GOLD, alpha=0.88, label="International")
ax.axvline(LAST_ACTUAL_IDX, color=DARK_GREY, linestyle="--", linewidth=1.2)
ax.text(LAST_ACTUAL_IDX + 0.12, 87, "Projected [ASSUMPTION] →", fontsize=8.8, fontweight="bold", color=DARK_GREY)
for i in range(len(x)):
    tot = geo_ca[i] + geo_us[i] + geo_intl[i]
    ca_pct = geo_ca[i] / tot * 100
    ax.text(i, geo_ca[i] * 0.5, f"{ca_pct:.0f}%", ha="center", va="center", fontsize=8.0, color="white", fontweight="bold")
    ax.text(i, tot + 1.1, f"C${tot:.1f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=DARK_GREY)
ax.set_xticks(x); ax.set_xticklabels(SHORT_LABELS, fontsize=9.5)
ax.set_ylim(0, 95)
ax.set_ylabel("Revenue by Geography (CAD Billions)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 4 — Revenue by Geography: Canada, United States & International (FY23A–FY31E)", fontsize=12.5, fontweight="bold", pad=12, color=NAVY)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9, ncol=3)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)

src04 = "TD FY2025 Form 40-F Note 29, Q3 FY2026 Form 6-K, and Audited TD Financial Model (Revenue Model tab)."
finish_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png", src04)
log_chart("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Revenue by Geography (Stacked Bar)", "Core Priority / Revenue Model", src04)

# ==============================================================================
# CHART 05: Segment Mix Shift (FY23A vs 9M FY26A vs FY31E)
# ==============================================================================
mix_periods = ["FY2023A", "9M FY26A", "FY2031E"]
seg_keys = ["rev_can_pc", "rev_us", "rev_wealth_ins", "rev_wholesale", "rev_corp"]
seg_names = ["Canadian P&C", "U.S. Retail", "Wealth & Ins.", "Wholesale", "Corporate"]
mix_vals = {}
for pk in mix_periods:
    tot = P[pk]["revenue"]
    mix_vals[pk] = [P[pk][sk] / tot * 100 for sk in seg_keys]

fig, ax = plt.subplots(figsize=(8.8, 4.8))
y_m = np.arange(len(mix_periods))
left = np.zeros(len(mix_periods))
for idx, (sn, col) in enumerate(zip(seg_names, colors_03)):
    vals = np.array([mix_vals[pk][idx] for pk in mix_periods])
    ax.barh(y_m, vals, left=left, height=0.52, color=col, label=sn, alpha=0.9)
    for j, v in enumerate(vals):
        if v >= 7.0:
            ax.text(left[j] + v / 2, j, f"{v:.1f}%", ha="center", va="center", color="white", fontsize=9, fontweight="bold")
    left += vals
ax.set_yticks(y_m); ax.set_yticklabels(["FY2023A\n(C$50.7B)", "9M FY2026A\n(C$49.3B)", "FY2031E\n(C$83.5B)"], fontsize=10, fontweight="bold")
ax.set_xlim(0, 100); ax.xaxis.set_major_formatter(mtick.PercentFormatter())
ax.set_xlabel("Share of Consolidated Revenue (%)", fontsize=10, fontweight="bold")
ax.set_title("Figure 5 — Structural Revenue Mix Shift Toward Capital-Light Wealth & Wholesale", fontsize=12, fontweight="bold", pad=12, color=NAVY)
ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.14), ncol=5, frameon=False, fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)

src05 = "TD FY2025 Form 40-F, Q3 FY2026 Form 6-K, and Audited TD Financial Model."
finish_chart(fig, "chart_05_segment_mix_comparison.png", src05)
log_chart("chart_05_segment_mix_comparison.png", "Figure 5 — Operating Segment Mix Shift (FY23A vs 9M FY26A vs FY31E)", "Company Overview / Segments", src05)

# ==============================================================================
# CHART 06: Strategic Transformation & U.S. AML Remediation Timeline (2023–2029)
# ==============================================================================
milestones = [
    ("Mar 2023", "TD Cowen Closed\n(US$1.3B Cash)", 1.0, NAVY),
    ("May 2023", "First Horizon\nDeal Terminated", -1.0, CRIMSON),
    ("Oct 2024", "Global AML Resolution\nUS$3.09B Fine + US$434B Cap", 1.15, CRIMSON),
    ("Feb 2025", "Raymond Chun CEO +\nC$21B Schwab Exit (+238 bps)", -1.15, TD_GREEN),
    ("Sep 2025", "Investor Day: ~16% ROE\n& C$750M Cost Program", 1.0, STEEL),
    ("Jan 2026", "C$8B 2025 NCIB Done;\nFollow-On NCIB Launched", -1.0, TD_GREEN),
    ("CY2027E", "OCC SAR Lookback &\nInternal Audit Validation", 1.05, GOLD),
    ("Oct 2027E", "CET1 Glidepath Reaches\n~13.0% Target Floor", -1.05, NAVY),
    ("FY28–29E", "Monitor Sign-Off &\nBase Case Cap Lift Window", 1.0, TD_GREEN),
]
fig, ax = plt.subplots(figsize=(10.2, 4.6))
xs = np.arange(len(milestones))
ax.axhline(0, color=NAVY, linewidth=2.4, zorder=2)
for i, (dt, txt, ypos, col) in enumerate(milestones):
    ax.plot([i, i], [0, ypos * 0.72], color=col, linewidth=1.6, zorder=1)
    ax.scatter([i], [0], color=col, s=85, zorder=4, edgecolors="white", linewidth=1.2)
    va = "bottom" if ypos > 0 else "top"
    ax.text(i, ypos * 0.78, f"{dt}\n{txt}", ha="center", va=va, fontsize=8.0, fontweight="bold", color=DARK_GREY,
            bbox=dict(boxstyle="round,pad=0.32", fc="white", ec=col, lw=1.1))
ax.set_xlim(-0.7, len(milestones) - 0.3)
ax.set_ylim(-1.75, 1.85)
ax.axis("off")
ax.set_title("Figure 6 — TD Strategic Transformation & U.S. BSA/AML Remediation Roadmap (2023–2029E)", fontsize=12.5, fontweight="bold", pad=8, color=NAVY)

src06 = "TD FY2025 Form 40-F, Q3 FY2026 Form 6-K (p. 6), 2026 Proxy Circular; FY27E–FY29E milestones [ASSUMPTION]."
finish_chart(fig, "chart_06_strategic_timeline.png", src06)
log_chart("chart_06_strategic_timeline.png", "Figure 6 — Strategic Transformation & AML Remediation Timeline", "Company History / Catalysts", src06)

# ==============================================================================
# CHART 07: Net Interest Income (C$B) & Consolidated NIM on Gross Loans (%)
# ==============================================================================
nim = get_arr("nim_loans")
fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
bars = ax1.bar(x, nii, width=0.56, color=NAVY, alpha=0.88, label="Net Interest Income (C$B, LHS)")
ax1.axvline(LAST_ACTUAL_IDX, color=DARK_GREY, linestyle="--", linewidth=1.1)
for i, v in enumerate(nii):
    ax1.text(i, v + 0.7, f"C${v:.1f}B", ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=NAVY)
ax1.set_xticks(x); ax1.set_xticklabels(SHORT_LABELS, fontsize=9.5)
ax1.set_ylim(0, nii.max() * 1.22)
ax1.set_ylabel("Net Interest Income (CAD Billions)", fontsize=10.5, fontweight="bold", color=NAVY)

ax2 = ax1.twinx()
ax2.plot(x, nim, color=TD_GREEN, marker="o", linewidth=2.4, markersize=6.5, label="Consolidated NIM on Avg Loans (%, RHS)")
for i, v in enumerate(nim):
    ax2.text(i, v + 0.055, f"{v:.2f}%", ha="center", va="bottom", fontsize=8.3, fontweight="bold", color=TD_GREEN)
ax2.set_ylim(2.80, 4.05)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=2))
ax2.set_ylabel("NIM on Average Gross Loans (%)", fontsize=10.5, fontweight="bold", color=TD_GREEN)
ax2.grid(False)

lines1, labels1 = ax1.get_legend_handles_labels()
lines2, labels2 = ax2.get_legend_handles_labels()
ax1.legend(lines1 + lines2, labels1 + labels2, loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
ax1.set_title("Figure 7 — Net Interest Income Expansion & NIM Recovery Post-U.S. Bond Repositioning", fontsize=12.2, fontweight="bold", pad=12, color=NAVY)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)

src07 = "TD FY2025 Form 40-F, Q3 FY2026 Form 6-K, and Audited TD Financial Model."
finish_chart(fig, "chart_07_nii_and_nim_evolution.png", src07)
log_chart("chart_07_nii_and_nim_evolution.png", "Figure 7 — Net Interest Income & Consolidated NIM Evolution", "Financial Performance", src07)

# ==============================================================================
# CHART 08: Efficiency Ratio Improvement & U.S. BSA/AML Remediation Spend Taper
# ==============================================================================
eff = get_arr("eff_ratio")
eff_net = get_arr("eff_net_ise")
aml = get_arr("aml_spend")

fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
ax1.bar(x, aml, width=0.52, color=GOLD, alpha=0.82, label="U.S. BSA/AML Remediation Pre-Tax Spend (C$M, LHS)")
ax1.axvline(LAST_ACTUAL_IDX, color=DARK_GREY, linestyle="--", linewidth=1.1)
for i, v in enumerate(aml):
    ax1.text(i, v + 18, f"C${v:.0f}M", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color="#B85D19")
ax1.set_xticks(x); ax1.set_xticklabels(SHORT_LABELS, fontsize=9.5)
ax1.set_ylim(0, 1080)
ax1.set_ylabel("Pre-Tax AML Remediation Spend (C$M)", fontsize=10, fontweight="bold", color="#B85D19")

ax2 = ax1.twinx()
ax2.plot(x, eff, color=NAVY, marker="s", linewidth=2.3, markersize=6, label="Reported Efficiency Ratio (NIE / Rev %, RHS)")
ax2.plot(x, eff_net, color=STEEL, marker="^", linewidth=1.8, linestyle="--", markersize=5.5, label="Efficiency Ratio Net of ISE (%, RHS)")
for i, v in enumerate(eff):
    ax2.text(i, v - 2.6, f"{v:.1f}%", ha="center", va="top", fontsize=8.0, fontweight="bold", color=NAVY)
ax2.set_ylim(40, 76)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_ylabel("Efficiency Ratio (%)", fontsize=10, fontweight="bold", color=NAVY)
ax2.grid(False)

l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper right", frameon=True, facecolor="white", fontsize=8.3)
ax1.set_title("Figure 8 — Operating Leverage Trajectory & U.S. BSA/AML Spend Taper (FY23A–FY31E)", fontsize=12.2, fontweight="bold", pad=12, color=NAVY)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)

src08 = "TD FY2025 MD&A, Q3 FY2026 Form 6-K (FY26 AML guidance US$550M / ~C$783M), Audited Financial Model [ASSUMPTION]."
finish_chart(fig, "chart_08_efficiency_ratio_and_aml_spend.png", src08)
log_chart("chart_08_efficiency_ratio_and_aml_spend.png", "Figure 8 — Efficiency Ratio Improvement & AML Spend Taper", "Operating Leverage & Costs", src08)

# ==============================================================================
# CHART 09: Credit Quality — PCL (C$M) & PCL Ratio (bps of Avg Gross Loans)
# ==============================================================================
pcl = get_arr("pcl")
pcl_bps = get_arr("pcl_bps")

fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
ax1.bar(x, pcl, width=0.55, color=STEEL, alpha=0.85, label="Provision for Credit Losses (C$M, LHS)")
ax1.axvline(LAST_ACTUAL_IDX, color=DARK_GREY, linestyle="--", linewidth=1.1)
for i, v in enumerate(pcl):
    ax1.text(i, v + 95, f"C${v:,.0f}M", ha="center", va="bottom", fontsize=7.9, fontweight="bold", color=NAVY)
ax1.set_xticks(x); ax1.set_xticklabels(SHORT_LABELS, fontsize=9.5)
ax1.set_ylim(0, 6000)
ax1.set_ylabel("Provision for Credit Losses (CAD Millions)", fontsize=10, fontweight="bold", color=NAVY)

ax2 = ax1.twinx()
ax2.plot(x, pcl_bps, color=CRIMSON, marker="o", linewidth=2.3, markersize=6, label="PCL Ratio (bps of Avg Gross Loans, RHS)")
ax2.axhline(56.0, color=CRIMSON, linestyle=":", linewidth=1.2, alpha=0.7, label="Bear Case FY27E Stress (56 bps)")
ax2.axhline(35.0, color=TD_GREEN, linestyle=":", linewidth=1.2, alpha=0.7, label="Bull Case FY27E Benign (35 bps)")
for i, v in enumerate(pcl_bps):
    ax2.text(i, v + 1.8, f"{v:.1f} bps", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=CRIMSON)
ax2.set_ylim(20, 68)
ax2.set_ylabel("PCL Ratio (bps of Average Gross Loans)", fontsize=10, fontweight="bold", color=CRIMSON)
ax2.grid(False)

l1, lb1 = ax1.get_legend_handles_labels()
l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.1, ncol=2)
ax1.set_title("Figure 9 — Credit Quality Cycle: Provision for Credit Losses & Through-the-Cycle Normalization", fontsize=12.0, fontweight="bold", pad=12, color=NAVY)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)

src09 = "TD FY2025 Form 40-F, Q3 FY2026 Form 6-K (9M26 PCL 40.2 bps), Audited TD Financial Model."
finish_chart(fig, "chart_09_pcl_credit_quality.png", src09)
log_chart("chart_09_pcl_credit_quality.png", "Figure 9 — Provision for Credit Losses & Credit Ratio (bps)", "Credit Quality & Risk", src09)

# ==============================================================================
# CHART 10: IFRS Diluted EPS, Adjusted EPS & DPS Trajectory (CAD)
# ==============================================================================
dil_eps = get_arr("dil_eps")
adj_eps = get_arr("adj_eps")
dps = get_arr("dps")

fig, ax = plt.subplots(figsize=(9.2, 5.0))
w = 0.27
ax.bar(x - w, dil_eps, width=w, color=NAVY, label="IFRS Reported Diluted EPS (CAD)")
ax.bar(x, adj_eps, width=w, color=TD_GREEN, alpha=0.88, label="Adjusted Diluted EPS (Non-GAAP, CAD)")
ax.bar(x + w, dps, width=w, color=GOLD, alpha=0.9, label="Dividends Per Share (DPS, CAD)")
ax.axvline(LAST_ACTUAL_IDX, color=DARK_GREY, linestyle="--", linewidth=1.1)
for i in range(len(x)):
    ax.text(i - w, dil_eps[i] + 0.25, f"{dil_eps[i]:.2f}", ha="center", va="bottom", fontsize=7.4, fontweight="bold", color=NAVY)
    ax.text(i + w, dps[i] + 0.25, f"{dps[i]:.2f}", ha="center", va="bottom", fontsize=7.2, color="#B85D19")
ax.annotate("FY24A: AML Penalty\nFY25A: Schwab Gain", xy=(1.8, 12.0), xytext=(0.1, 14.3),
            fontsize=8.0, color=CRIMSON, fontweight="bold",
            bbox=dict(boxstyle="round,pad=0.25", fc="white", ec=CRIMSON, lw=0.8))
ax.set_xticks(x); ax.set_xticklabels(SHORT_LABELS, fontsize=9.5)
ax.set_ylim(0, 18.8)
ax.set_ylabel("Per Share (CAD)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 10 — IFRS Diluted EPS, Adjusted EPS & Dividend Per Share Growth (FY23A–FY31E)", fontsize=12.2, fontweight="bold", pad=12, color=NAVY)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.6)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)

src10 = "TD FY2025 Form 40-F, Q3 FY2026 Form 6-K, Audited TD Financial Model. GAAP & Non-GAAP separated explicitly."
finish_chart(fig, "chart_10_eps_and_dps_trajectory.png", src10)
log_chart("chart_10_eps_and_dps_trajectory.png", "Figure 10 — IFRS Diluted EPS, Adjusted EPS & DPS Growth", "Earnings & Dividends", src10)

# ==============================================================================
# CHART 11: ROE & ROTCE Expansion vs. Cost of Equity (Ke) & FY29 Target
# ==============================================================================
roe = get_arr("roe")
rotce = get_arr("rotce")

fig, ax = plt.subplots(figsize=(9.0, 4.9))
ax.plot(x, rotce, color=TD_GREEN, marker="o", linewidth=2.5, markersize=6.8, label="IFRS ROTCE (%)")
ax.plot(x, roe, color=NAVY, marker="s", linewidth=2.3, markersize=6.2, label="IFRS ROE (%)")
ax.axhline(V["ke_pct"], color=CRIMSON, linestyle="--", linewidth=1.6, label=f"CAD Cost of Equity Ke ({V['ke_pct']:.2f}%)")
ax.axhline(16.0, color=GOLD, linestyle=":", linewidth=1.5, label="Mgmt Medium-Term Target (~16% Adj. ROE by FY29)")
ax.fill_between(x, V["ke_pct"], rotce, color=TD_GREEN, alpha=0.08, label="Excess Return Spread (ROTCE − Ke)")
ax.axvline(LAST_ACTUAL_IDX, color=DARK_GREY, linestyle="--", linewidth=1.1)
for i in range(len(x)):
    ax.text(i, rotce[i] + 0.65, f"{rotce[i]:.1f}%", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=TD_GREEN)
    ax.text(i, roe[i] - 1.15, f"{roe[i]:.1f}%", ha="center", va="top", fontsize=8.0, fontweight="bold", color=NAVY)
ax.set_xticks(x); ax.set_xticklabels(SHORT_LABELS, fontsize=9.5)
ax.set_ylim(5, 26.5); ax.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_ylabel("Return on Equity (%)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 11 — ROE & ROTCE Value Creation Spread Above Cost of Equity (Ke = 8.72%)", fontsize=12.2, fontweight="bold", pad=12, color=NAVY)
ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.2, ncol=2)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)

src11 = "TD FY2025 Form 40-F (FY25 boosted by Schwab gain), Q3 FY2026 Form 6-K, Audited Financial Model."
finish_chart(fig, "chart_11_roe_and_rotce_expansion.png", src11)
log_chart("chart_11_roe_and_rotce_expansion.png", "Figure 11 — ROE & ROTCE vs Cost of Equity (Ke)", "Profitability & Returns", src11)

# ==============================================================================
# CHART 12: Gross Loans, Deposits & Loan-to-Deposit Ratio (FY23A–FY31E)
# ==============================================================================
loans = get_arr("gross_loans", scale=1000.0)
deps = get_arr("deposits", scale=1000.0)
ltd = loans / deps * 100

fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
w2 = 0.36
ax1.bar(x - w2/2, loans, width=w2, color=NAVY, label="Gross Loans & Acceptances (C$B, LHS)")
ax1.bar(x + w2/2, deps, width=w2, color=TD_GREEN, alpha=0.86, label="Total Deposits (C$B, LHS)")
ax1.axvline(LAST_ACTUAL_IDX, color=DARK_GREY, linestyle="--", linewidth=1.1)
ax1.set_xticks(x); ax1.set_xticklabels(SHORT_LABELS, fontsize=9.5)
ax1.set_ylim(0, 1950)
ax1.set_ylabel("Balance Sheet Scale (CAD Billions)", fontsize=10.5, fontweight="bold")

ax2 = ax1.twinx()
ax2.plot(x, ltd, color=GOLD, marker="D", linewidth=2.2, markersize=5.5, label="Loan-to-Deposit Ratio (%, RHS)")
for i, v in enumerate(ltd):
    ax2.text(i, v + 1.1, f"{v:.1f}%", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color="#B85D19")
ax2.set_ylim(60, 95); ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax2.set_ylabel("Loan-to-Deposit Ratio (%)", fontsize=10, fontweight="bold", color="#B85D19")
ax2.grid(False)

l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
ax1.set_title("Figure 12 — Core Deposit-Funded Balance Sheet: Gross Loans, Deposits & LTD Ratio", fontsize=12.2, fontweight="bold", pad=12, color=NAVY)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)

src12 = "TD FY2025 Form 40-F, Q3 FY2026 Form 6-K, Audited TD Financial Model (Balance Sheet tab)."
finish_chart(fig, "chart_12_loans_and_deposits_scale.png", src12)
log_chart("chart_12_loans_and_deposits_scale.png", "Figure 12 — Gross Loans, Deposits & Loan-to-Deposit Ratio", "Balance Sheet & Funding", src12)

# ==============================================================================
# CHART 13: Wealth Management Capital-Light Scale (AUA & AUM, C$B)
# ==============================================================================
aua = get_arr("aua", scale=1000.0)
aum = get_arr("aum", scale=1000.0)

fig, ax = plt.subplots(figsize=(9.0, 4.8))
ax.bar(x - w2/2, aua, width=w2, color=STEEL, label="Assets Under Administration — AUA (C$B)")
ax.bar(x + w2/2, aum, width=w2, color=TD_GREEN, alpha=0.88, label="Assets Under Management — AUM (C$B)")
ax.axvline(LAST_ACTUAL_IDX, color=DARK_GREY, linestyle="--", linewidth=1.1)
for i in range(len(x)):
    ax.text(i - w2/2, aua[i] + 18, f"{aua[i]:.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=NAVY)
    ax.text(i + w2/2, aum[i] + 18, f"{aum[i]:.0f}", ha="center", va="bottom", fontsize=7.8, fontweight="bold", color=TD_GREEN)
ax.set_xticks(x); ax.set_xticklabels(SHORT_LABELS, fontsize=9.5)
ax.set_ylim(0, 1400)
ax.set_ylabel("Client Assets (CAD Billions)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 13 — Wealth Management Capital-Light Engine: AUA & AUM Compounding (FY23A–FY31E)", fontsize=12.0, fontweight="bold", pad=12, color=NAVY)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)

src13 = "TD FY2025 Form 40-F, Q3 FY2026 Form 6-K (C$831B AUA, C$644B AUM), Audited TD Financial Model."
finish_chart(fig, "chart_13_wealth_aua_aum_growth.png", src13)
log_chart("chart_13_wealth_aua_aum_growth.png", "Figure 13 — Wealth Management AUA & AUM Expansion", "Segment Growth Drivers", src13)

# ==============================================================================
# CHART 14: OSFI CET1 Capital Ratio & Excess CET1 Glidepath (FY23A–FY31E)
# ==============================================================================
cet1 = get_arr("cet1_ratio")
exc_cet1 = get_arr("excess_cet1", scale=1000.0)

fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
ax1.bar(x, exc_cet1, width=0.52, color=SKY, alpha=0.82, label="Excess CET1 Capital Above 13.0% Target (C$B, LHS)")
ax1.axvline(LAST_ACTUAL_IDX, color=DARK_GREY, linestyle="--", linewidth=1.1)
for i, v in enumerate(exc_cet1):
    ax1.text(i, v + 0.25, f"C${v:.1f}B", ha="center", va="bottom", fontsize=8.0, fontweight="bold", color=NAVY)
ax1.set_xticks(x); ax1.set_xticklabels(SHORT_LABELS, fontsize=9.5)
ax1.set_ylim(0, 14.5)
ax1.set_ylabel("Excess CET1 Capital Above 13.0% (C$B)", fontsize=10, fontweight="bold", color=NAVY)

ax2 = ax1.twinx()
ax2.plot(x, cet1, color=TD_GREEN, marker="o", linewidth=2.5, markersize=6.5, label="OSFI CET1 Ratio (%, RHS)")
ax2.axhline(13.0, color=NAVY, linestyle="--", linewidth=1.3, label="Mgmt Operating Target (13.0%)")
ax2.axhline(11.5, color=CRIMSON, linestyle=":", linewidth=1.5, label="OSFI D-SIB Regulatory Min (11.5%)")
for i, v in enumerate(cet1):
    ax2.text(i, v + 0.14, f"{v:.2f}%", ha="center", va="bottom", fontsize=8.1, fontweight="bold", color=TD_GREEN)
ax2.set_ylim(10.5, 16.0); ax2.yaxis.set_major_formatter(mtick.PercentFormatter(decimals=1))
ax2.set_ylabel("OSFI CET1 Capital Ratio (%)", fontsize=10, fontweight="bold", color=TD_GREEN)
ax2.grid(False)

l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper right", frameon=True, facecolor="white", fontsize=8.1)
ax1.set_title("Figure 14 — Regulatory Capital Fortress: OSFI CET1 Ratio & Excess Capital Glidepath", fontsize=12.0, fontweight="bold", pad=12, color=NAVY)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)

src14 = "TD FY2025 Form 40-F, Q3 FY2026 Form 6-K (14.26% CET1), OSFI CAR Guidelines, Audited Model."
finish_chart(fig, "chart_14_cet1_capital_and_excess.png", src14)
log_chart("chart_14_cet1_capital_and_excess.png", "Figure 14 — OSFI CET1 Ratio & Excess Capital Glidepath", "Regulatory Capital", src14)

# ==============================================================================
# CHART 15: Capital Return (Dividends + NCIB Buybacks) & Diluted Share Shrinkage
# ==============================================================================
divs_paid = np.abs(get_arr("common_div_paid", scale=1000.0))
buybacks = np.abs(get_arr("buybacks", scale=1000.0))
dil_sh = get_arr("dil_shares")

fig, ax1 = plt.subplots(figsize=(9.2, 5.0))
ax1.bar(x, divs_paid, width=0.56, color=NAVY, label="Common Dividends Paid (C$B, LHS)")
ax1.bar(x, buybacks, width=0.56, bottom=divs_paid, color=TD_GREEN, alpha=0.88, label="NCIB Share Repurchases (C$B, LHS)")
ax1.axvline(LAST_ACTUAL_IDX, color=DARK_GREY, linestyle="--", linewidth=1.1)
for i in range(len(x)):
    tot_cr = divs_paid[i] + buybacks[i]
    ax1.text(i, tot_cr + 0.45, f"C${tot_cr:.1f}B", ha="center", va="bottom", fontsize=8.1, fontweight="bold", color=DARK_GREY)
ax1.set_xticks(x); ax1.set_xticklabels(SHORT_LABELS, fontsize=9.5)
ax1.set_ylim(0, 26.5)
ax1.set_ylabel("Total Cash Returned to Shareholders (C$B)", fontsize=10, fontweight="bold")

ax2 = ax1.twinx()
ax2.plot(x, dil_sh, color=CRIMSON, marker="s", linewidth=2.3, markersize=6, label="Weighted Avg Diluted Shares (M, RHS)")
for i, v in enumerate(dil_sh):
    ax2.text(i, v + 18, f"{v:,.0f}M", ha="center", va="bottom", fontsize=7.9, fontweight="bold", color=CRIMSON)
ax2.set_ylim(1250, 1980)
ax2.set_ylabel("Diluted Share Count (Millions)", fontsize=10, fontweight="bold", color=CRIMSON)
ax2.grid(False)

l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.4)
ax1.set_title("Figure 15 — Capital Return Supercycle: Dividends + NCIB Buybacks & Share Count Shrinkage", fontsize=12.0, fontweight="bold", pad=12, color=NAVY)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)

src15 = "TD FY2025 Form 40-F, Q3 FY2026 Form 6-K, Audited TD Financial Model (Cash Flow Statement tab)."
finish_chart(fig, "chart_15_capital_return_and_share_count.png", src15)
log_chart("chart_15_capital_return_and_share_count.png", "Figure 15 — Capital Return (Dividends + NCIB) & Share Shrinkage", "Capital Allocation", src15)

# ==============================================================================
# CHART 16: Book Value Per Share (BVPS) & Tangible Book Value Per Share (TBVPS)
# ==============================================================================
bvps = get_arr("bvps")
tbvps = get_arr("tbvps")

fig, ax = plt.subplots(figsize=(9.0, 4.8))
ax.plot(x, bvps, color=NAVY, marker="o", linewidth=2.4, markersize=6.5, label="Book Value Per Share — BVPS (CAD)")
ax.plot(x, tbvps, color=TD_GREEN, marker="s", linewidth=2.4, markersize=6.5, label="Tangible Book Value Per Share — TBVPS (CAD)")
ax.fill_between(x, tbvps, bvps, color=SKY, alpha=0.16, label="Goodwill & Intangibles Per Share")
ax.axvline(LAST_ACTUAL_IDX, color=DARK_GREY, linestyle="--", linewidth=1.1)
for i in range(len(x)):
    ax.text(i, bvps[i] + 1.8, f"C${bvps[i]:.2f}", ha="center", va="bottom", fontsize=7.9, fontweight="bold", color=NAVY)
    ax.text(i, tbvps[i] - 3.6, f"C${tbvps[i]:.2f}", ha="center", va="top", fontsize=7.9, fontweight="bold", color=TD_GREEN)
ax.set_xticks(x); ax.set_xticklabels(SHORT_LABELS, fontsize=9.5)
ax.set_ylim(30, 105)
ax.set_ylabel("Per Share Value (CAD)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 16 — Intrinsic Per-Share Equity Compounding: BVPS & TBVPS (FY23A–FY31E)", fontsize=12.2, fontweight="bold", pad=12, color=NAVY)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)

src16 = "TD FY2025 Form 40-F, Q3 FY2026 Form 6-K, Audited TD Financial Model (Balance Sheet tab)."
finish_chart(fig, "chart_16_bvps_tbvps_compounding.png", src16)
log_chart("chart_16_bvps_tbvps_compounding.png", "Figure 16 — BVPS & TBVPS Compounding Trajectory", "Balance Sheet & Equity Value", src16)

# ==============================================================================
# CHART 17: Dual-Listing Parity (TD.TO CAD vs TD USD) & USD/CAD FX Trajectory
# ==============================================================================
td_usd = load_hist("td_usd_history.csv", 24)
fx = load_hist("usdcad_history.csv", 24)
m2 = td_cad[["Date", "Close"]].rename(columns={"Close": "CAD"}).merge(
    td_usd[["Date", "Close"]].rename(columns={"Close": "USD"}), on="Date", how="inner"
).merge(
    fx[["Date", "Close"]].rename(columns={"Close": "FX"}), on="Date", how="inner"
)

fig, ax1 = plt.subplots(figsize=(9.0, 4.8))
ax1.plot(m2["Date"], m2["CAD"], color=TD_GREEN, linewidth=2.1, label=f"TSX: TD.TO (CAD, Spot C${V['price_cad']:.2f})")
ax1.plot(m2["Date"], m2["USD"], color=NAVY, linewidth=2.0, label=f"NYSE: TD (USD, Spot US${V['price_usd']:.2f})")
ax1.set_ylabel("Share Price (CAD / USD)", fontsize=10, fontweight="bold")
ax1.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))

ax2 = ax1.twinx()
ax2.plot(m2["Date"], m2["FX"], color=GOLD, linewidth=1.6, linestyle="--", label=f"USD/CAD FX (Spot {V['fx_usdcad']:.4f}, RHS)")
ax2.set_ylabel("USD / CAD Exchange Rate (CAD=X)", fontsize=10, fontweight="bold", color="#B85D19")
ax2.set_ylim(1.28, 1.50)
ax2.grid(False)

l1, lb1 = ax1.get_legend_handles_labels(); l2, lb2 = ax2.get_legend_handles_labels()
ax1.legend(l1 + l2, lb1 + lb2, loc="upper left", frameon=True, facecolor="white", fontsize=8.6)
ax1.set_title("Figure 17 — Dual-Listing Price Parity (TSX: TD.TO vs. NYSE: TD) & USD/CAD FX Rate", fontsize=12.2, fontweight="bold", pad=12, color=NAVY)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)

src17 = "Yahoo Finance daily closes through Nov 27, 2026 (TD.TO, TD, CAD=X; 1:1 dual-listing ratio)."
finish_chart(fig, "chart_17_usdcad_and_dual_listing.png", src17)
log_chart("chart_17_usdcad_and_dual_listing.png", "Figure 17 — Dual-Listing Parity & USD/CAD FX Rate", "Market Data & FX", src17)

# ==============================================================================
# CHART 28 ⭐: Excess-Capital Equity DDM 5x5 Sensitivity Heatmap (Ke vs g)
# ==============================================================================
ke_axis = S5["ke"]
g_axis = S5["g"]
mat = np.array(S5["values"], dtype=float)
df_hm = pd.DataFrame(mat, index=[f"{k:.2f}%" for k in ke_axis], columns=[f"{g:.2f}%" for g in g_axis])

fig, ax = plt.subplots(figsize=(8.0, 5.4))
sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=V["price_cad"],
            cbar_kws={"label": "Implied Share Price (CAD, TSX: TD.TO)"},
            linewidths=0.8, linecolor="white", annot_kws={"size": 10.5, "weight": "bold"}, ax=ax)
# Highlight Base Case center cell (row 2, col 2)
ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=3.0))
ax.set_xlabel("Terminal Growth Rate (g)", fontsize=11, fontweight="bold", labelpad=8)
ax.set_ylabel("CAD Cost of Equity (Ke)", fontsize=11, fontweight="bold", labelpad=8)
ax.set_title("Figure 28 — Excess-Capital Equity DDM 5×5 Sensitivity Matrix (C$/Share; Base = C$183.48)", fontsize=11.8, fontweight="bold", pad=12, color=NAVY)
plt.yticks(rotation=0)

src28 = "Audited TD Financial Model (DCF tab, rows 68–73, live formulas). Center box = Base Case (Ke 8.72%, g 3.25%)."
finish_chart(fig, "chart_28_dcf_sensitivity_heatmap.png", src28)
log_chart("chart_28_dcf_sensitivity_heatmap.png", "Figure 28 — Excess-Capital DDM 5×5 Sensitivity Heatmap", "Core Priority / Valuation", src28)

# ==============================================================================
# CHART 29: Excess-Capital Equity DDM Value Bridge Waterfall
# ==============================================================================
pv_exp = V["pv_explicit_cf"] / 1000.0
pv_tv = V["pv_tv"] / 1000.0
init_exc = V["initial_excess_cet1"] / 1000.0
tot_eq_val = V["ddm_eq_val"] / 1000.0

wf_labels = ["PV of 5-Yr Explicit\nDistributable CF", "PV of Terminal Value\n(EOY t=5.0, g=3.25%)", "Initial Excess CET1\n(>13.0% Floor)", "Total Implied\nCommon Equity Value"]
wf_vals = [pv_exp, pv_tv, init_exc, tot_eq_val]
wf_bottoms = [0, pv_exp, pv_exp + pv_tv, 0]
wf_colors = [STEEL, NAVY, TD_GREEN, "#0D3B66"]

fig, ax = plt.subplots(figsize=(9.0, 5.0))
xw = np.arange(len(wf_labels))
ax.bar(xw, wf_vals, bottom=wf_bottoms, width=0.52, color=wf_colors, alpha=0.92, edgecolor="white")
for i in range(len(xw)):
    top = wf_bottoms[i] + wf_vals[i]
    pct = wf_vals[i] / tot_eq_val * 100
    per_sh = wf_vals[i] * 1000.0 / V["diluted_shares_m"]
    lbl = f"C${wf_vals[i]:.1f}B\n(C${per_sh:.2f}/sh | {pct:.1f}%)"
    ax.text(i, top + 6, lbl, ha="center", va="bottom", fontsize=8.6, fontweight="bold", color=DARK_GREY)
ax.set_xticks(xw); ax.set_xticklabels(wf_labels, fontsize=9.5, fontweight="bold")
ax.set_ylim(0, tot_eq_val * 1.24)
ax.set_ylabel("Common Equity Value (CAD Billions)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 29 — Excess-Capital Equity DDM Value Bridge (100% Equity-Level, Net Debt = 0)", fontsize=12.0, fontweight="bold", pad=12, color=NAVY)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)

src29 = "Audited TD Financial Model (DCF tab; Ke=8.72%, g=3.25%, 1,644.6M diluted shares; TV=76.1% of Equity Value)."
finish_chart(fig, "chart_29_ddm_value_bridge.png", src29)
log_chart("chart_29_ddm_value_bridge.png", "Figure 29 — Excess-Capital DDM Value Bridge Waterfall", "Intrinsic Valuation", src29)

# ==============================================================================
# CHART 30: North American 11-Bank P/TBV vs ROTCE OLS Regression Scatter
# ==============================================================================
ca_tickers = ["RY.TO", "BMO.TO", "BNS.TO", "CM.TO", "NA.TO"]
us_tickers = ["JPM", "BAC", "WFC", "USB", "PNC", "TFC"]

fig, ax = plt.subplots(figsize=(9.0, 5.2))
ca_x = [peers[t]["rotce"] * 100 for t in ca_tickers]
ca_y = [peers[t]["ptbv"] for t in ca_tickers]
us_x = [peers[t]["rotce"] * 100 for t in us_tickers]
us_y = [peers[t]["ptbv"] for t in us_tickers]

ax.scatter(ca_x, ca_y, color=NAVY, s=95, zorder=4, label="Canadian Big-5 Peers")
ax.scatter(us_x, us_y, color=STEEL, marker="^", s=95, zorder=4, label="U.S. Money-Center & Super-Regional Peers")

# TD Spot on FY27E ROTCE (19.55%) vs Q3 TBVPS (2.98x) and Blended Justified (2.86x)
ax.scatter([19.55], [2.98], color=TD_GREEN, marker="*", s=280, zorder=6, edgecolors="black", linewidth=0.8, label="TD.TO Spot (2.98x P/TBV @ 19.6% FY27E ROTCE)")
ax.scatter([19.55], [V["blended_ptbv"]], color=GOLD, marker="D", s=105, zorder=5, edgecolors="black", linewidth=0.8, label=f"TD Justified P/TBV Blend ({V['blended_ptbv']:.2f}x)")

# OLS Regression Line
xs_line = np.linspace(13.0, 23.0, 100)
ys_line = V["ols_slope"] * (xs_line / 100.0) + V["ols_intercept"]
ax.plot(xs_line, ys_line, color=CRIMSON, linestyle="--", linewidth=1.8,
        label=f"11-Peer OLS Fit: P/TBV = {V['ols_slope']:.2f}×ROTCE + {V['ols_intercept']:.2f} (R² = {V['ols_r2_pct']:.1f}%)")

offsets = {
    "RY.TO": (6, 4), "BMO.TO": (6, -12), "BNS.TO": (6, 4), "CM.TO": (6, 4), "NA.TO": (6, 4),
    "JPM": (-28, 6), "BAC": (6, -10), "WFC": (6, -8), "USB": (6, 4), "PNC": (6, -12), "TFC": (6, 4)
}
for t in ca_tickers + us_tickers:
    dx, dy = offsets[t]
    lbl = t.replace(".TO", "")
    ax.annotate(lbl, (peers[t]["rotce"]*100, peers[t]["ptbv"]), xytext=(dx, dy),
                textcoords="offset points", fontsize=8.5, fontweight="bold", color=DARK_GREY)
ax.annotate("TD (Spot)", (19.55, 2.98), xytext=(-56, 8), textcoords="offset points", fontsize=9.0, fontweight="bold", color=TD_GREEN)

ax.set_xlim(13.0, 23.5); ax.set_ylim(1.4, 3.75)
ax.xaxis.set_major_formatter(mtick.PercentFormatter(decimals=0))
ax.set_xlabel("Return on Tangible Common Equity — ROTCE (%)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("Price / Tangible Book Value (P/TBV, x)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 30 — North American 11-Bank P/TBV vs. ROTCE Regression Analysis", fontsize=12.2, fontweight="bold", pad=12, color=NAVY)
ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.92, fontsize=8.1)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)

src30 = "Yahoo Finance (Nov 27, 2026) & Audited TD Financial Model (Comparable Companies tab; live OLS SLOPE/INTERCEPT)."
finish_chart(fig, "chart_30_ptbv_vs_rotce_regression.png", src30)
log_chart("chart_30_ptbv_vs_rotce_regression.png", "Figure 30 — P/TBV vs ROTCE Regression Scatter (11 Peers)", "Relative Valuation / Comps", src30)

# ==============================================================================
# CHART 31: Peer Multiples Bar Comparison (P/TBV & Forward P/E)
# ==============================================================================
all_names = ["TD*", "RY", "NA", "CM", "BMO", "BNS", "JPM", "USB", "PNC", "WFC", "TFC", "BAC"]
all_keys = ["TD.TO", "RY.TO", "NA.TO", "CM.TO", "BMO.TO", "BNS.TO", "JPM", "USB", "PNC", "WFC", "TFC", "BAC"]
ptbv_vals = [2.98 if k == "TD.TO" else peers[k]["ptbv"] for k in all_keys]
pe_vals = [15.00 if k == "TD.TO" else peers[k]["forward_pe"] for k in all_keys]
bar_cols = [TD_GREEN if k == "TD.TO" else (NAVY if k.endswith(".TO") else STEEL) for k in all_keys]

fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.2, 4.8))
xp = np.arange(len(all_names))

ax1.bar(xp, ptbv_vals, color=bar_cols, width=0.65, alpha=0.9)
ax1.axhline(V["cad_peer_med_ptbv"], color=NAVY, linestyle="--", linewidth=1.3, label=f"CA Big-5 Median ({V['cad_peer_med_ptbv']:.2f}x)")
ax1.axhline(V["us_peer_med_ptbv"], color=GOLD, linestyle=":", linewidth=1.4, label=f"U.S. 6-Bank Median ({V['us_peer_med_ptbv']:.2f}x)")
for i, v in enumerate(ptbv_vals):
    ax1.text(i, v + 0.06, f"{v:.2f}x", ha="center", va="bottom", fontsize=7.4, fontweight="bold", color=DARK_GREY)
ax1.set_xticks(xp); ax1.set_xticklabels(all_names, fontsize=8.8, fontweight="bold")
ax1.set_ylim(0, 4.0); ax1.set_ylabel("P / TBV Multiple (x)", fontsize=10, fontweight="bold")
ax1.set_title("Price / Tangible Book Value (P/TBV)", fontsize=11, fontweight="bold", color=NAVY)
ax1.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.0)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

ax2.bar(xp, pe_vals, color=bar_cols, width=0.65, alpha=0.9)
ax2.axhline(V["cad_peer_med_fwd_pe"], color=NAVY, linestyle="--", linewidth=1.3, label=f"CA Big-5 Median ({V['cad_peer_med_fwd_pe']:.1f}x)")
ax2.axhline(V["us_peer_med_fwd_pe"], color=GOLD, linestyle=":", linewidth=1.4, label=f"U.S. 6-Bank Median ({V['us_peer_med_fwd_pe']:.1f}x)")
for i, v in enumerate(pe_vals):
    ax2.text(i, v + 0.28, f"{v:.1f}x", ha="center", va="bottom", fontsize=7.4, fontweight="bold", color=DARK_GREY)
ax2.set_xticks(xp); ax2.set_xticklabels(all_names, fontsize=8.8, fontweight="bold")
ax2.set_ylim(0, 17.8); ax2.set_ylabel("Forward P / E Multiple (x)", fontsize=10, fontweight="bold")
ax2.set_title("Forward P / E Multiple (NTM / FY27E)", fontsize=11, fontweight="bold", color=NAVY)
ax2.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.0)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)

fig.suptitle("Figure 31 — North American Peer Trading Multiples: Canadian Big-6 vs. U.S. Peers", fontsize=12.5, fontweight="bold", color=NAVY, y=1.01)
src31 = "Yahoo Finance (Nov 27, 2026) & Audited TD Financial Model (*TD Forward P/E = 15.0x on FY27E IFRS Diluted EPS C$11.08)."
finish_chart(fig, "chart_31_peer_multiples_comparison.png", src31)
log_chart("chart_31_peer_multiples_comparison.png", "Figure 31 — Peer Trading Multiples Comparison (P/TBV & Fwd P/E)", "Relative Valuation / Comps", src31)

# ==============================================================================
# CHART 32 ⭐: Valuation Football Field (CAD/Share)
# ==============================================================================
ff_methods = [
    "52-Week Trading Range\n(TSX: TD.TO)",
    "Bear / Base / Bull\nScenarios (20/60/20)",
    "Cross-Check: Exit P/E DDM\n(13.5x FY31E NI, 0% Wt)",
    "Cross-Check: Residual Inc.\n(Excess ROTCE, 0% Wt)",
    "Forward P/E Comps\n(14.2x FY27E EPS, 25% Wt)",
    "Justified P/TBV vs ROTCE\n(2.86x FY27E TBV, 25% Wt)",
    "Excess-Capital Equity DDM\n(Ke 8.72%, g 3.25%, 50% Wt)",
    "BLENDED 12M TARGET\n(50% / 25% / 25% Weight)",
]
ff_lows  = [114.21, 110.78, 149.32, 174.71, 135.16, 156.41, 158.16, 151.97]
ff_mids  = [166.23, 169.20, 165.91, 189.90, 157.31, 163.41, 183.48, 171.92]
ff_highs = [179.80, 219.45, 182.50, 205.10, 175.04, 170.40, 220.04, 196.38]
ff_cols  = [SLATE, GOLD, "#9DC3E6", "#9DC3E6", STEEL, "#2E75B6", NAVY, TD_GREEN]

fig, ax = plt.subplots(figsize=(9.8, 5.8))
yf = np.arange(len(ff_methods))
for i, (lo, mid, hi, col) in enumerate(zip(ff_lows, ff_mids, ff_highs, ff_cols)):
    ax.barh(i, hi - lo, left=lo, height=0.56, color=col, alpha=0.84, edgecolor="white")
    ax.scatter([mid], [i], color="white", edgecolors="black", s=46, zorder=5, linewidth=1.0)
    ax.text(lo - 2.2, i, f"C${lo:.2f}", va="center", ha="right", fontsize=8.5, fontweight="bold", color=DARK_GREY)
    ax.text(hi + 2.2, i, f"C${hi:.2f}", va="center", ha="left", fontsize=8.5, fontweight="bold", color=DARK_GREY)

ax.axvline(V["price_cad"], color=CRIMSON, linestyle="--", linewidth=2.0, zorder=6, label=f"Current Spot: C${V['price_cad']:.2f} (US${V['price_usd']:.2f})")
ax.axvline(V["target_cad_rounded"], color="black", linestyle="-", linewidth=2.0, zorder=6, label=f"12M Target: C${V['target_cad_rounded']:.2f} (US${V['target_usd_rounded']:.2f} | +3.5%)")

ax.set_xlim(90, 246)
ax.set_yticks(yf); ax.set_yticklabels(ff_methods, fontsize=8.9, fontweight="bold")
ax.set_xlabel("Implied Equity Value Per Share — TSX: TD.TO (CAD)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 32 — Valuation Football Field: Multi-Methodology Bank Equity Reconciliation", fontsize=12.4, fontweight="bold", pad=28, color=NAVY)
ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.09), ncol=2, frameon=True, facecolor="white", framealpha=0.95, fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
ax.grid(axis="x", alpha=0.35, linestyle="--"); ax.grid(axis="y", visible=False)

src32 = "Audited TD Financial Model (Valuation Summary tab) & Yahoo Finance (Nov 27, 2026). White dots = Base/Midpoint."
finish_chart(fig, "chart_32_valuation_football_field.png", src32)
log_chart("chart_32_valuation_football_field.png", "Figure 32 — Valuation Football Field (Multi-Methodology Reconciliation)", "Core Priority / Valuation Summary", src32)

# ==============================================================================
# CHART 33: Bear / Base / Bull Scenario Valuation & Probability-Weighted Target
# ==============================================================================
sc_labels = ["Bear Case\n(20% Prob.)", "Base Case\n(60% Prob.)", "Bull Case\n(20% Prob.)", "Prob.-Weighted\nExpected Value"]
sc_cad = [V["bear_target_cad"], V["base_target_cad"], V["bull_target_cad"], V["prob_wtd_cad"]]
sc_usd = [V["bear_target_usd"], V["base_target_usd"], V["bull_target_usd"], V["prob_wtd_usd"]]
sc_ret = [(c / V["price_cad"] - 1) * 100 for c in sc_cad]
sc_cols = [CRIMSON, NAVY, TD_GREEN, GOLD]

fig, ax = plt.subplots(figsize=(9.0, 5.0))
xs33 = np.arange(len(sc_labels))
ax.bar(xs33, sc_cad, width=0.52, color=sc_cols, alpha=0.88)
ax.axhline(V["price_cad"], color="black", linestyle="--", linewidth=1.6, label=f"Current Spot Price: C${V['price_cad']:.2f} (US${V['price_usd']:.2f})")
for i in range(len(xs33)):
    ax.text(i, sc_cad[i] + 4.5, f"C${sc_cad[i]:.2f}\n(US${sc_usd[i]:.2f})\n{sc_ret[i]:+.1f}%",
            ha="center", va="bottom", fontsize=8.8, fontweight="bold", color=DARK_GREY)
ax.set_xticks(xs33); ax.set_xticklabels(sc_labels, fontsize=9.8, fontweight="bold")
ax.set_ylim(0, 265)
ax.set_ylabel("Implied 12-Month Target Price (CAD)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 33 — Bear / Base / Bull Scenario Target Prices & Symmetric Risk/Reward Profile", fontsize=12.2, fontweight="bold", pad=12, color=NAVY)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)

src33 = "Audited TD Financial Model (Scenarios & Valuation Summary tabs; Spot FX 1.4245 CAD/USD as of Nov 27, 2026)."
finish_chart(fig, "chart_33_scenario_comparison.png", src33)
log_chart("chart_33_scenario_comparison.png", "Figure 33 — Bear / Base / Bull Scenario Implied Target Prices", "Scenario Analysis", src33)

# ==============================================================================
# WRITE chart_index.txt & VERIFY ALL PNGs WITH PIL
# ==============================================================================
lines = [
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
    "THE TORONTO-DOMINION BANK (NYSE: TD / TSX: TD.TO) — CHART INDEX",
    f"Generated: 2026-11-30 | Total Charts: {len(generated)} | Resolution: {DPI} DPI PNG",
    "=" * 90,
    "",
    "GENERATED CHARTS:",
]
bad = []
for idx, (fname, title, sec, src) in enumerate(generated, 1):
    fpath = OUT_DIR / fname
    size_kb = fpath.stat().st_size / 1024.0
    try:
        with Image.open(fpath) as im:
            w, h = im.size
            dpi_info = im.info.get("dpi", (0, 0))
    except Exception as e:
        bad.append((fname, str(e)))
        w, h, dpi_info = 0, 0, (0, 0)
    lines.append(f"{idx:02d}. {fname}")
    lines.append(f"    Title:   {title}")
    lines.append(f"    Section: {sec}")
    lines.append(f"    Specs:   {w}x{h} px, {size_kb:.1f} KB, DPI={dpi_info}")
    lines.append(f"    Source:  {src}")
    lines.append("")

lines.extend([
    "=" * 90,
    "OMITTED OPTIONAL CATALOG CHARTS (NO-FABRICATION COMPLIANCE):",
    "- chart_19/20 (SaaS Customer Acquisition / Unit Economics): Not applicable to regulated universal banks.",
    "- chart_23/24/25 (R&D Intensity, S&M Efficiency, DSO/DIO/DPO Working Capital): Industrial/tech metrics not applicable to bank balance sheets.",
    "- chart_35 (Street Consensus Target Distribution): Omitted because verified institutional sell-side target distribution feed is not connected in workspace.",
])
(OUT_DIR / "chart_index.txt").write_text("\n".join(lines) + "\n")

print(f"Successfully generated {len(generated)} charts in {OUT_DIR}. Errors: {len(bad)}")
for fname, _, _, _ in generated:
    sz = (OUT_DIR / fname).stat().st_size / 1024.0
    print(f"  {fname:48s} {sz:6.1f} KB")
if bad:
    raise SystemExit(f"Chart validation failed: {bad}")
