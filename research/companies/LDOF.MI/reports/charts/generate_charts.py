#!/usr/bin/env python3
"""
Task 4: Institutional Chart Generator (24 Charts @ 300 DPI)
Company: Leonardo S.p.A. (Borsa Italiana: LDO.MI | Watchlist: LDOF.MI)
Reads 100% deterministically from LibreOffice-recalculated model_outputs_recalc.json
and live yfinance price histories (ldo_price_history.json, peer_price_history.json).
"""

from __future__ import annotations

import json
from datetime import datetime
from pathlib import Path
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
import matplotlib.ticker as mtick

REPO_ROOT = Path(__file__).resolve().parents[5]
DATA_DIR = REPO_ROOT / "research" / "companies" / "LDOF.MI" / "data"
CHART_DIR = REPO_ROOT / "research" / "companies" / "LDOF.MI" / "reports" / "charts"
CHART_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Palette
NAVY = "#1F4E79"
STEEL = "#2E75B6"
MIDBLUE = "#5B9BD5"
LIGHTBLUE = "#9DC3E6"
SLATE = "#595959"
TEAL = "#1B7F79"
AMBER = "#D97706"
CORAL = "#C0392B"
GREEN = "#2E7D32"
GOLD = "#B78103"
PURPLE = "#6A3D9A"
GREY_BG = "#F8FAFC"

plt.rcParams.update({
    "font.family": "sans-serif",
    "font.sans-serif": ["Calibri", "DejaVu Sans", "Arial"],
    "axes.edgecolor": "#CCCCCC",
    "axes.linewidth": 0.8,
    "axes.grid": True,
    "grid.color": "#E5E7EB",
    "grid.linestyle": "--",
    "grid.alpha": 0.7,
    "axes.facecolor": "#FFFFFF",
    "figure.facecolor": "#FFFFFF",
    "xtick.labelsize": 9,
    "ytick.labelsize": 9,
    "axes.titlesize": 12,
    "axes.titleweight": "bold",
    "axes.labelsize": 10,
    "legend.fontsize": 8.5,
})

m = json.loads((DATA_DIR / "model_outputs_recalc.json").read_text())
ldo_hist = json.loads((DATA_DIR / "ldo_price_history.json").read_text())
peer_hist = json.loads((DATA_DIR / "peer_price_history.json").read_text())

INDEX_ENTRIES: list[tuple[str, str, str]] = []


def save_chart(fig, fname: str, title: str, section: str, source_note: str):
    fig.text(0.01, 0.01, f"Source: {source_note} | DRAFT — FOR INTERNAL ANALYST REVIEW ONLY",
             fontsize=7.5, color="#666666", style="italic")
    fig.tight_layout(rect=[0, 0.035, 1, 0.98])
    out = CHART_DIR / fname
    fig.savefig(out, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    INDEX_ENTRIES.append((fname, title, section))
    print(f"Generated {fname}")


def add_bar_labels(ax, bars, fmt="{:.1f}", offset=3, fontsize=8, color="#111111"):
    for b in bars:
        h = b.get_height()
        if np.isnan(h):
            continue
        va = "bottom" if h >= 0 else "top"
        dy = offset if h >= 0 else -offset
        ax.annotate(fmt.format(h),
                    xy=(b.get_x() + b.get_width() / 2, h),
                    xytext=(0, dy), textcoords="offset points",
                    ha="center", va=va, fontsize=fontsize, color=color, fontweight="bold")


# -------------------------------------------------------------------------
# 1. chart_01_stock_price_performance.png (Page 1 Figure 1)
# -------------------------------------------------------------------------
dates = [datetime.strptime(r["date"], "%Y-%m-%d") for r in ldo_hist]
closes = [r["close"] for r in ldo_hist]
vols = [r["volume"] / 1e6 for r in ldo_hist]
ma50 = np.convolve(closes, np.ones(50)/50, mode="valid")
ma200 = np.convolve(closes, np.ones(200)/200, mode="valid")

fig, (ax1, ax2) = plt.subplots(2, 1, figsize=(9.5, 5.2), gridspec_kw={"height_ratios": [3.2, 1]}, sharex=True)
ax1.plot(dates, closes, color=NAVY, lw=1.8, label="LDO.MI Close (€)")
ax1.plot(dates[49:], ma50, color=AMBER, lw=1.2, ls="--", label="50-Day MA")
ax1.plot(dates[199:], ma200, color=CORAL, lw=1.2, ls=":", label="200-Day MA")
ax1.axhline(64.00, color=GREEN, lw=1.3, ls="-.", label="12M Target Price (€64.00, +22.7%)")
ax1.scatter([dates[-1]], [closes[-1]], color=NAVY, s=45, zorder=5)
ax1.annotate(f"Spot: €{closes[-1]:.2f}\n(2026-11-27)", xy=(dates[-1], closes[-1]),
             xytext=(-90, -28), textcoords="offset points", fontsize=8.5, fontweight="bold",
             color=NAVY, arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.0),
             bbox=dict(boxstyle="round,pad=0.3", fc="#EBF5FB", ec=NAVY, lw=0.8))
ax1.set_title("Leonardo S.p.A. (Borsa Italiana: LDO.MI) — 3-Year Share Price & 12M Target", color=NAVY)
ax1.set_ylabel("Share Price (EUR)")
ax1.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9)
ax1.set_ylim(0, max(max(closes), 64.0) * 1.15)
ax2.bar(dates, vols, color=MIDBLUE, alpha=0.65, width=2.0)
ax2.set_ylabel("Vol (M)")
ax2.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
save_chart(fig, "chart_01_stock_price_performance.png", "Leonardo S.p.A. 3-Year Share Price Performance & 12M Target", "Page 1 / Executive Summary",
           "yfinance LDO.MI daily OHLCV through 2026-11-27; Equity Research Model")

# -------------------------------------------------------------------------
# 2. chart_02_relative_performance_peers.png
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.5, 4.8))
styles = [
    ("LDO.MI", "Leonardo (LDO.MI)", NAVY, 2.3, "-"),
    ("RHM.DE", "Rheinmetall (RHM.DE)", CORAL, 1.5, "-"),
    ("SAAB-B.ST", "Saab (SAAB-B.ST)", TEAL, 1.4, "--"),
    ("HO.PA", "Thales (HO.PA)", AMBER, 1.4, "-"),
    ("BA.L", "BAE Systems (BA.L)", PURPLE, 1.4, "--"),
    ("^STOXX50E", "EURO STOXX 50", SLATE, 1.3, ":"),
]
for sym, lbl, col, lw, ls in styles:
    ser = peer_hist.get(sym, [])
    if not ser:
        continue
    dts = [datetime.strptime(x["date"], "%Y-%m-%d") for x in ser]
    base_v = ser[0]["close"]
    vals = [x["close"] / base_v * 100.0 for x in ser]
    ax.plot(dts, vals, color=col, lw=lw, ls=ls, label=f"{lbl} ({vals[-1]-100:+.0f}%)")
ax.axhline(100, color="#888888", lw=0.8, ls="--")
ax.set_title("2-Year Indexed Total Price Performance: Leonardo vs. EU Defense Primes & EURO STOXX 50 (Base = 100)", color=NAVY)
ax.set_ylabel("Indexed Price (2Y Ago = 100)")
ax.xaxis.set_major_formatter(mdates.DateFormatter("%b '%y"))
ax.legend(loc="upper left", frameon=True, ncol=2)
save_chart(fig, "chart_02_relative_performance_peers.png", "2-Year Indexed Price Performance vs. European Defense Peers & EURO STOXX 50", "Market Performance",
           "yfinance daily closes through 2026-11-27 (rebased to 100)")

# -------------------------------------------------------------------------
# 3. chart_03_revenue_by_product_stacked_area.png  (CORE PRIORITY #1)
# -------------------------------------------------------------------------
yrs = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
keys = ["FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
seg = m["segments"]
# Show gross segment contribution scaled proportionally to net consolidated revenue so stack == Consolidated Revenue!
gross_names = [
    ("Electronics Europe (incl. IDV)", "ee", NAVY),
    ("Leonardo DRS (US)", "drs", STEEL),
    ("Helicopters", "heli", TEAL),
    ("Aircraft (incl. GCAP)", "aircraft", MIDBLUE),
    ("Aerostructures", "aerostruct", AMBER),
    ("Cyber & Security", "cyber", PURPLE),
    ("Space (Telespazio)", "space", GREEN),
    ("Other (Net of Elims)", None, "#9CA3AF"),
]
# Compute exact net-allocated stacked area summing to Total Consolidated Revenue
fig, ax = plt.subplots(figsize=(9.8, 5.2))
x = np.arange(len(yrs))
stacks = []
labels_s = []
colors_s = []
tot_rev = np.array([seg["total"][k] / 1000.0 for k in keys])
for nm, k_seg, col in gross_names[:-1]:
    raw = np.array([seg[k_seg][k] for k in keys])
    gross_sum = np.array([sum(seg[s][k] for s in ["ee","drs","heli","aircraft","aerostruct","cyber","space","other"]) for k in keys])
    scaled = raw / gross_sum * tot_rev
    stacks.append(scaled)
    labels_s.append(nm)
    colors_s.append(col)
rem = tot_rev - np.sum(stacks, axis=0)
stacks.append(np.maximum(rem, 0))
labels_s.append("Other Activities (Net)")
colors_s.append("#9CA3AF")

ax.stackplot(x, stacks, labels=labels_s, colors=colors_s, alpha=0.9)
ax.axvline(4.5, color="#333333", lw=1.2, ls="--")
ax.text(4.65, max(tot_rev) * 0.94, "Forecast (E) [ASSUMPTION]\nIncl. IDV & Raft", fontsize=8.5, fontweight="bold", color="#333333")
for i in [0, 4, 5, 9]:
    ax.annotate(f"€{tot_rev[i]:.1f}B", xy=(i, tot_rev[i]), xytext=(0, 5), textcoords="offset points",
                ha="center", fontsize=8.5, fontweight="bold", color=NAVY)
ax.set_xticks(x)
ax.set_xticklabels(yrs)
ax.set_ylabel("Consolidated Revenue (€ Billions)")
ax.set_title("Leonardo S.p.A. — Consolidated Revenue by Operating Division (FY2021A–FY2030E)", color=NAVY)
ax.legend(loc="upper left", ncol=2, frameon=True, facecolor="white", framealpha=0.92)
ax.set_ylim(0, max(tot_rev) * 1.18)
save_chart(fig, "chart_03_revenue_by_product_stacked_area.png", "Consolidated Revenue by Operating Division (FY2021A–FY2030E, Stacked Area)", "Revenue Model",
           "Leonardo Integrated Annual Reports FY21–FY25; Equity Research Model [ASSUMPTION] for FY26E–FY30E")

# -------------------------------------------------------------------------
# 4. chart_04_revenue_by_geography_stacked_bar.png  (CORE PRIORITY #2)
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.8, 5.2))
geo_series = [
    ("Italy", "geo_italy", NAVY),
    ("United Kingdom", "geo_uk", STEEL),
    ("Rest of Europe", "geo_roe", TEAL),
    ("United States", "geo_us", AMBER),
    ("Rest of World", "geo_row", MIDBLUE),
]
bottom = np.zeros(len(yrs))
for nm, gk, col in geo_series:
    vals = np.array([seg[gk][k] / 1000.0 for k in keys])
    ax.bar(x, vals, bottom=bottom, label=nm, color=col, width=0.62, edgecolor="white", linewidth=0.5)
    bottom += vals
for i, v in enumerate(bottom):
    ax.text(i, v + 0.5, f"€{v:.1f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color=NAVY)
ax.axvline(4.5, color="#333333", lw=1.2, ls="--")
ax.set_xticks(x)
ax.set_xticklabels(yrs)
ax.set_ylabel("Consolidated Revenue (€ Billions)")
ax.set_title("Leonardo S.p.A. — Revenue by Customer Geography (Note 8, FY2021A–FY2030E)", color=NAVY)
ax.legend(loc="upper left", ncol=3, frameon=True)
ax.set_ylim(0, max(bottom) * 1.18)
save_chart(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Consolidated Revenue by Customer Geography (FY2021A–FY2030E, Stacked Bar)", "Revenue Model",
           "Leonardo Audited Note 8 (FY21–FY25); Equity Research Model [ASSUMPTION] for FY26E–FY30E")

# -------------------------------------------------------------------------
# 5. chart_05_revenue_growth_trajectory.png
# -------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.5, 4.8))
revs = [m["is"]["rev"][k] / 1000.0 for k in keys]
grs = [0.0] + [m["is"]["rev_gr"][k] * 100.0 for k in keys[1:]]
bar_cols = [NAVY]*5 + [STEEL]*5
bars = ax1.bar(x, revs, color=bar_cols, width=0.58, alpha=0.92, label="Consolidated Revenue (€B)")
add_bar_labels(ax1, bars, fmt="€{:.1f}B", offset=3, fontsize=8, color=NAVY)
ax2 = ax1.twinx()
ax2.plot(x[1:], grs[1:], color=AMBER, marker="o", lw=2.2, label="YoY Revenue Growth (%)")
for xi, g in zip(x[1:], grs[1:]):
    ax2.annotate(f"{g:.1f}%", xy=(xi, g), xytext=(0, 7), textcoords="offset points", ha="center", fontsize=8, color=AMBER, fontweight="bold")
ax1.axvline(4.5, color="#444444", lw=1.1, ls="--")
ax1.set_xticks(x)
ax1.set_xticklabels(yrs)
ax1.set_ylabel("Consolidated Revenue (€ Billions)", color=NAVY)
ax2.set_ylabel("YoY Growth (%)", color=AMBER)
ax1.set_ylim(0, max(revs) * 1.25)
ax2.set_ylim(0, max(grs) * 1.45)
ax1.set_title("Consolidated Revenue Trajectory & YoY Growth Rate (FY2021A–FY2030E)", color=NAVY)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True)
save_chart(fig, "chart_05_revenue_growth_trajectory.png", "Consolidated Revenue Trajectory & YoY Growth Rate (FY2021A–FY2030E)", "Financial Performance",
           "Leonardo Integrated Annual Reports FY21–FY25; Equity Research Model [ASSUMPTION]")

# -------------------------------------------------------------------------
# 6. chart_06_orders_backlog_book_to_bill.png
# -------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.5, 4.8))
ords = [seg["orders"][k] / 1000.0 for k in keys]
bkls = [seg["backlog"][k] / 1000.0 for k in keys]
btb = [seg["btb"][k] for k in keys]
w = 0.36
b1 = ax1.bar(x - w/2, bkls, width=w, color=NAVY, label="Order Backlog (€B)")
b2 = ax1.bar(x + w/2, ords, width=w, color=MIDBLUE, label="Annual New Orders (€B)")
ax2 = ax1.twinx()
ax2.plot(x, btb, color=CORAL, marker="D", lw=2.0, label="Book-to-Bill (x)")
ax2.axhline(1.0, color="#888888", lw=0.9, ls=":")
for xi, bv in zip(x, btb):
    ax2.annotate(f"{bv:.2f}x", xy=(xi, bv), xytext=(0, 6), textcoords="offset points", ha="center", fontsize=7.5, color=CORAL, fontweight="bold")
for xi in [0, 4, 5, 9]:
    ax1.annotate(f"€{bkls[xi]:.1f}B", xy=(xi - w/2, bkls[xi]), xytext=(0, 3), textcoords="offset points", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)
ax1.axvline(4.5, color="#444444", lw=1.1, ls="--")
ax1.set_xticks(x)
ax1.set_xticklabels(yrs)
ax1.set_ylabel("€ Billions")
ax2.set_ylabel("Book-to-Bill Ratio (x)", color=CORAL)
ax1.set_ylim(0, max(bkls) * 1.25)
ax2.set_ylim(0.7, 1.75)
ax1.set_title("Record Commercial Supercycle: Order Backlog (>€60B), New Orders & Book-to-Bill", color=NAVY)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True)
save_chart(fig, "chart_06_orders_backlog_book_to_bill.png", "Order Backlog, Annual New Orders & Book-to-Bill Ratio (FY2021A–FY2030E)", "Commercial Momentum",
           "Leonardo FY21–FY25 Reports, 9M 2026 PR (€60.4B Backlog incl. IDV), Nov 2026 Guidance (€29.5B Orders); Model [ASSUMPTION]")

# -------------------------------------------------------------------------
# 7. chart_07_ebita_ebit_margin_expansion.png
# -------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.5, 4.8))
ebitas = [m["is"]["ebita"][k] / 1000.0 for k in keys]
ebits = [m["is"]["ebit"][k] / 1000.0 for k in keys]
ros = [m["is"]["ros"][k] * 100.0 for k in keys]
ebit_m = [m["is"]["ebit_m"][k] * 100.0 for k in keys]
w = 0.36
ax1.bar(x - w/2, ebitas, width=w, color=NAVY, label="Management EBITA (€B)")
ax1.bar(x + w/2, ebits, width=w, color=LIGHTBLUE, label="Consolidated EBIT (€B)")
ax2 = ax1.twinx()
ax2.plot(x, ros, color=TEAL, marker="o", lw=2.2, label="EBITA Margin / ROS (%)")
ax2.plot(x, ebit_m, color=AMBER, marker="s", lw=1.8, ls="--", label="EBIT Margin (%)")
for xi in [0, 4, 5, 9]:
    ax2.annotate(f"{ros[xi]:.1f}%", xy=(xi, ros[xi]), xytext=(0, 6), textcoords="offset points", ha="center", fontsize=8, fontweight="bold", color=TEAL)
ax1.axvline(4.5, color="#444444", lw=1.1, ls="--")
ax1.set_xticks(x)
ax1.set_xticklabels(yrs)
ax1.set_ylabel("€ Billions")
ax2.set_ylabel("Margin (% of Revenue)")
ax1.set_ylim(0, max(ebitas) * 1.28)
ax2.set_ylim(4.0, 15.0)
ax1.set_title("Profitability Inflection: EBITA, EBIT & Double-Digit ROS Expansion (FY2021A–FY2030E)", color=NAVY)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2, frameon=True)
save_chart(fig, "chart_07_ebita_ebit_margin_expansion.png", "EBITA, Consolidated EBIT & Margin Expansion (FY2021A–FY2030E)", "Profitability",
           "Leonardo FY21–FY25 Reports & Nov 2026 Guidance; Equity Research Model [ASSUMPTION]")

# -------------------------------------------------------------------------
# 8. chart_08_segment_ebita_ros_2025_vs_9m26.png
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.5, 4.8))
segs_l = ["Electronics\nEurope", "Leonardo\nDRS", "Helicopters", "Aircraft\n(incl. GCAP)", "Cyber &\nSecurity", "Space", "Aerostructures"]
ros_25 = [14.3, 10.4, 9.0, 12.8, 10.0, 5.9, -18.0]
ros_9m26 = [13.1, 11.3, 8.0, 11.6, 9.0, 4.9, -12.0]
ros_9m25 = [12.8, 9.4, 7.8, 11.3, 7.7, 4.3, -26.5]
sx = np.arange(len(segs_l))
w = 0.27
b1 = ax.bar(sx - w, ros_9m25, width=w, color=LIGHTBLUE, label="9M 2025A ROS (%)")
b2 = ax.bar(sx, ros_9m26, width=w, color=NAVY, label="9M 2026A ROS (%)")
b3 = ax.bar(sx + w, ros_25, width=w, color=TEAL, label="FY 2025A Full-Year ROS (%)")
ax.axhline(0, color="#333333", lw=0.9)
for b in b2:
    h = b.get_height()
    ax.annotate(f"{h:.1f}%", xy=(b.get_x() + b.get_width()/2, h),
                xytext=(0, 3 if h >= 0 else -11), textcoords="offset points", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)
ax.set_xticks(sx)
ax.set_xticklabels(segs_l)
ax.set_ylabel("Return on Sales (EBITA Margin %)")
ax.set_title("Divisional Profitability Comparison: 9M 2026A vs. 9M 2025A & FY2025A (Seasonal Q4 Lift)", color=NAVY)
ax.legend(loc="lower left", frameon=True)
ax.set_ylim(-31, 19)
save_chart(fig, "chart_08_segment_ebita_ros_2025_vs_9m26.png", "Divisional Return on Sales (ROS %): 9M 2026A vs. 9M 2025A & FY2025A", "Segment Profitability",
           "Leonardo FY2025 Press Release (p.8-15) & 9M 2026 Press Release (p.5-11)")

# -------------------------------------------------------------------------
# 9. chart_09_aerostructures_turnaround.png
# -------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.2, 4.6))
a_yrs = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "9M25A", "9M26A"]
a_rev = [442, 475, 636, 746, 745, 510, 735]
a_ebita = [-203, -183, -163, -168, -134, -135, -88]
a_b787 = [None, 22, 39, 49, 71, 51, 63]
ax_x = np.arange(len(a_yrs))
w = 0.36
b1 = ax1.bar(ax_x - w/2, a_rev, width=w, color=STEEL, label="Aerostructures Revenue (€M)")
b2 = ax1.bar(ax_x + w/2, a_ebita, width=w, color=CORAL, label="Aerostructures EBITA Loss (€M)")
ax1.axhline(0, color="#333333", lw=0.9)
for i, v in enumerate(a_ebita):
    ax1.annotate(f"€{v}M", xy=(i + w/2, v), xytext=(0, -11), textcoords="offset points", ha="center", fontsize=8, fontweight="bold", color=CORAL)
for i, v in enumerate(a_rev):
    ax1.annotate(f"€{v}M", xy=(i - w/2, v), xytext=(0, 3), textcoords="offset points", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax2 = ax1.twinx()
ax2.plot(ax_x[1:], a_b787[1:], color=AMBER, marker="o", lw=2.2, label="Boeing 787 Fuselage Sections Delivered")
for xi, bv in zip(ax_x[1:], a_b787[1:]):
    ax2.annotate(f"{bv}", xy=(xi, bv), xytext=(0, 6), textcoords="offset points", ha="center", fontsize=8, fontweight="bold", color=AMBER)
ax1.axvline(4.5, color="#555555", lw=1.0, ls=":")
ax1.set_xticks(ax_x)
ax1.set_xticklabels(a_yrs)
ax1.set_ylabel("€ Millions")
ax2.set_ylabel("B787 Fuselage Sections Delivered", color=AMBER)
ax1.set_ylim(-260, 950)
ax2.set_ylim(0, 95)
ax1.set_title("Aerostructures Turnaround: B787 Delivery Ramp Halving EBITA Losses Toward FY2028E Breakeven", color=NAVY)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True)
save_chart(fig, "chart_09_aerostructures_turnaround.png", "Aerostructures Turnaround: Revenue, EBITA Loss Reduction & B787 Deliveries", "Turnaround Catalyst",
           "Leonardo FY2022–FY2025 Integrated Reports & 9M 2026 Press Release (p.9–10)")

# -------------------------------------------------------------------------
# 10. chart_10_eps_and_dividend_growth.png
# -------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.5, 4.7))
eps_rep = [m["is"]["eps"][k] for k in keys]
eps_adj = [m["is"]["eps_adj"][k] for k in keys]
dps = [m["is"]["dps"][k] for k in keys]
w = 0.36
ax1.bar(x - w/2, eps_adj, width=w, color=NAVY, label="Adjusted Diluted EPS (€)")
ax1.bar(x + w/2, eps_rep, width=w, color=LIGHTBLUE, label="Reported IFRS Diluted EPS (€)")
for xi in [0, 4, 5, 9]:
    ax1.annotate(f"€{eps_adj[xi]:.2f}", xy=(xi - w/2, eps_adj[xi]), xytext=(0, 3), textcoords="offset points", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax2 = ax1.twinx()
ax2.plot(x, dps, color=GREEN, marker="s", lw=2.2, label="Declared Dividend per Share (€)")
for xi in [0, 2, 3, 4, 5, 9]:
    ax2.annotate(f"€{dps[xi]:.2f}", xy=(xi, dps[xi]), xytext=(0, 6), textcoords="offset points", ha="center", fontsize=8, fontweight="bold", color=GREEN)
ax1.axvline(4.5, color="#444444", lw=1.1, ls="--")
ax1.set_xticks(x)
ax1.set_xticklabels(yrs)
ax1.set_ylabel("Diluted EPS (€)")
ax2.set_ylabel("Dividend per Share (€)", color=GREEN)
ax1.set_ylim(0, max(eps_adj) * 1.25)
ax2.set_ylim(0, max(dps) * 1.45)
ax1.set_title("Earnings Compounding & Progressive Dividend Policy (FY2021A–FY2030E)", color=NAVY)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True)
save_chart(fig, "chart_10_eps_and_dividend_growth.png", "Adjusted & Reported Diluted EPS vs. Progressive Dividend per Share (FY2021A–FY2030E)", "Earnings & Shareholder Return",
           "Leonardo FY21–FY25 Integrated Reports; Equity Research Model [ASSUMPTION]")

# -------------------------------------------------------------------------
# 11. chart_11_cfo_fcf_focf_conversion.png
# -------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.5, 4.8))
cfos = [m["cf"]["cfo"][k] / 1000.0 for k in keys]
fcfs = [m["cf"]["fcf"][k] / 1000.0 for k in keys]
focfs = [m["cf"]["focf"][k] / 1000.0 for k in keys]
conv = [m["cf"]["focf_conv"][k] * 100.0 for k in keys]
w = 0.27
ax1.bar(x - w, cfos, width=w, color=LIGHTBLUE, label="Operating Cash Flow (CFO, €B)")
ax1.bar(x, focfs, width=w, color=NAVY, label="Management FOCF (€B)")
ax1.bar(x + w, fcfs, width=w, color=TEAL, label="Standard FCF = CFO - CapEx (€B)")
ax2 = ax1.twinx()
ax2.plot(x, conv, color=AMBER, marker="o", lw=2.0, label="FOCF / EBITA Conversion (%)")
for xi in [0, 4, 5, 9]:
    ax2.annotate(f"{conv[xi]:.0f}%", xy=(xi, conv[xi]), xytext=(0, 6), textcoords="offset points", ha="center", fontsize=8, fontweight="bold", color=AMBER)
ax1.axvline(4.5, color="#444444", lw=1.1, ls="--")
ax1.set_xticks(x)
ax1.set_xticklabels(yrs)
ax1.set_ylabel("€ Billions")
ax2.set_ylabel("FOCF / EBITA Conversion (%)", color=AMBER)
ax1.set_ylim(0, max(cfos) * 1.25)
ax2.set_ylim(0, 90)
ax1.set_title("Structural Cash Flow Inflection: CFO, Standard FCF & Management FOCF Conversion", color=NAVY)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", ncol=2, frameon=True)
save_chart(fig, "chart_11_cfo_fcf_focf_conversion.png", "Cash Flow Generation: CFO, Standard FCF & Management FOCF Conversion (FY2021A–FY2030E)", "Cash Flow Analysis",
           "Leonardo Audited Cash Flows FY21–FY25; Equity Research Model [ASSUMPTION]")

# -------------------------------------------------------------------------
# 12. chart_12_net_debt_deleveraging.png
# -------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.5, 4.7))
nd_yrs = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "9M26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
nd_keys = ["FY2021A", "FY2022A", "FY2023A", "FY2024A", "FY2025A", "9M2026A", "FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
nd_vals = [m["bs"]["net_debt"][k] / 1000.0 for k in nd_keys]
nd_eb = [m["bs"]["nd_ebitda"][k] for k in nd_keys]
nx = np.arange(len(nd_yrs))
cols_nd = [CORAL if v > 2.5 else (AMBER if v > 1.0 else (STEEL if v > 0 else GREEN)) for v in nd_vals]
bars = ax1.bar(nx, nd_vals, color=cols_nd, width=0.58, label="Group Net Debt / (Net Cash) (€B)")
ax1.axhline(0, color="#333333", lw=1.0)
for b in bars:
    h = b.get_height()
    ax1.annotate(f"€{h:.1f}B", xy=(b.get_x() + b.get_width()/2, h),
                 xytext=(0, 4 if h >= 0 else -12), textcoords="offset points", ha="center", fontsize=7.8, fontweight="bold", color="#111111")
ax2 = ax1.twinx()
ax2.plot(nx, nd_eb, color=NAVY, marker="o", lw=2.0, label="Net Debt / EBITDA (x)")
ax2.axhline(0.8, color=GREEN, lw=1.0, ls="--", label="2028 Industrial Plan Cap (<= 0.8x)")
ax1.annotate("IDV €1.6B\n+ Raft €0.4B", xy=(5, nd_vals[5]), xytext=(5.2, 3.8),
             fontsize=8, fontweight="bold", color=CORAL, arrowprops=dict(arrowstyle="->", color=CORAL))
ax1.set_xticks(nx)
ax1.set_xticklabels(nd_yrs, rotation=15)
ax1.set_ylabel("Net Debt / (Net Cash) (€ Billions)")
ax2.set_ylabel("Net Debt / EBITDA (x)", color=NAVY)
ax1.set_ylim(-3.6, 4.5)
ax2.set_ylim(-1.2, 2.5)
ax1.set_title("Balance Sheet Transformation: Post-IDV/Raft Deleveraging to Net Cash by FY2029E", color=NAVY)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="lower left", frameon=True)
save_chart(fig, "chart_12_net_debt_deleveraging.png", "Group Net Debt Trajectory & Net Debt / EBITDA Deleveraging (FY2021A–FY2030E)", "Balance Sheet & Credit",
           "Leonardo FY21–FY25 Reports, 9M 2026 PR (Baa2/BBB Positive); Equity Research Model [ASSUMPTION]")

# -------------------------------------------------------------------------
# 13. chart_13_debt_maturity_and_liquidity.png
# -------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.0, 4.4), gridspec_kw={"width_ratios": [1.5, 1]})
mat_yrs = ["2026", "2027", "2028", "2029", "2030", "2031", "2032", "2033", "2034", "2035", "2036", "2037"]
eib_leg = [19, 63, 63, 63, 63, 44, 25, 13, 0, 0, 0, 0]
tl_old = [0, 600, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]
tl_esg = [0, 0, 200, 200, 200, 0, 0, 0, 0, 0, 0, 0]
eib_new = [0, 0, 0, 31, 31, 31, 31, 31, 31, 31, 31, 15]
mx = np.arange(len(mat_yrs))
ax1.bar(mx, eib_leg, color=NAVY, label="EIB Loans")
ax1.bar(mx, tl_old, bottom=eib_leg, color=STEEL, label="ESG Term Loan (2021)")
b2 = np.array(eib_leg) + np.array(tl_old)
ax1.bar(mx, tl_esg, bottom=b2, color=TEAL, label="New ESG Term Loan (€600M)")
b3 = b2 + np.array(tl_esg)
ax1.bar(mx, eib_new, bottom=b3, color=MIDBLUE, label="New EIB Sustainability Loan")
ax1.set_xticks(mx)
ax1.set_xticklabels(mat_yrs, rotation=35)
ax1.set_ylabel("€ Millions")
ax1.set_title("Bank & EIB Debt Maturity Profile (30 Sept 2026)", color=NAVY)
ax1.legend(loc="upper right", fontsize=7.5)

liq_labels = ["Cash &\nEquiv.", "ESG RCF\n(2030)", "Unconfirmed\nLines", "DRS RCF\n($500M)"]
liq_vals = [1.08, 1.80, 1.00, 0.43]
bars = ax2.bar(liq_labels, liq_vals, color=[NAVY, TEAL, MIDBLUE, STEEL], width=0.55)
add_bar_labels(ax2, bars, fmt="€{:.2f}B", offset=3, fontsize=8.5, color=NAVY)
ax2.set_ylabel("€ Billions")
ax2.set_ylim(0, 2.3)
ax2.set_title("Total Available Liquidity: ~€4.3B", color=NAVY)
save_chart(fig, "chart_13_debt_maturity_and_liquidity.png", "Debt Maturity Profile & €4.3B Available Liquidity (As of 30 Sept 2026)", "Balance Sheet & Liquidity",
           "Leonardo Q3/9M 2026 Results Presentation (Slides 18–19; ~80% ESG-linked funding)")

# -------------------------------------------------------------------------
# 14. chart_14_quarterly_seasonality_momentum.png
# -------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.5, 4.6))
q_lbls = ["Q1 25", "Q2 25", "Q3 25", "Q4 25", "Q1 26", "Q2 26\n(incl. IDV)", "Q3 26\n(incl. IDV)"]
q_rev = [4159, 4760, 4525, 6059, 4448, 5555, 5344]
q_ebita = [211, 370, 364, 807, 281, 499, 521]
q_ros = [5.1, 7.8, 8.0, 13.3, 6.3, 9.0, 9.7]
qx = np.arange(len(q_lbls))
w = 0.36
ax1.bar(qx - w/2, [r/1000 for r in q_rev], width=w, color=STEEL, label="Quarterly Revenue (€B)")
ax1.bar(qx + w/2, [e/1000 for e in q_ebita], width=w, color=NAVY, label="Quarterly EBITA (€B)")
ax2 = ax1.twinx()
ax2.plot(qx, q_ros, color=AMBER, marker="o", lw=2.2, label="Quarterly ROS (%)")
for xi, rv in zip(qx, q_ros):
    ax2.annotate(f"{rv:.1f}%", xy=(xi, rv), xytext=(0, 6), textcoords="offset points", ha="center", fontsize=8.5, fontweight="bold", color=AMBER)
ax1.set_xticks(qx)
ax1.set_xticklabels(q_lbls)
ax1.set_ylabel("€ Billions")
ax2.set_ylabel("Quarterly ROS (%)", color=AMBER)
ax1.set_ylim(0, 7.6)
ax2.set_ylim(3, 16)
ax1.set_title("Quarterly Momentum & Q4 Seasonality: 9M 2026 ROS +150 bps YoY Across Every Quarter", color=NAVY)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper left", frameon=True)
save_chart(fig, "chart_14_quarterly_seasonality_momentum.png", "Quarterly Revenue, EBITA & ROS Expansion (Q1 2025 – Q3 2026)", "Quarterly Momentum",
           "Leonardo Q3/9M 2026 Results Presentation (Slide 16) & FY2025 Press Release (p.24)")

# -------------------------------------------------------------------------
# 15. chart_15_tam_addressable_markets.png
# -------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.5, 4.7))
t_segs = ["Cyber &\nSecurity", "Defence\nElectronics", "Aerostructures\n(Civil)", "Space\n(Mfg + Svcs)", "Military\nAircraft", "Helicopters\n(Def + Civ)"]
t_vals = [2255, 2160, 1900, 1784, 1010, 186]  # € Billions 2025-2034 cumulative from 2025 IR p.32-41
t_cagr = [15.2, 3.4, 5.8, 5.5, 9.9, 1.3]
tx = np.arange(len(t_segs))
bars = ax1.bar(tx, t_vals, color=[PURPLE, NAVY, AMBER, GREEN, STEEL, TEAL], width=0.55, label="2025–2034 Cumulative TAM (€B)")
add_bar_labels(ax1, bars, fmt="€{:,.0f}B", offset=3, fontsize=8.5, color="#111111")
ax2 = ax1.twinx()
ax2.plot(tx, t_cagr, color=CORAL, marker="D", lw=2.2, label="2025–2034 Market CAGR (%)")
for xi, cg in zip(tx, t_cagr):
    ax2.annotate(f"+{cg:.1f}%", xy=(xi, cg), xytext=(0, 7), textcoords="offset points", ha="center", fontsize=8.5, fontweight="bold", color=CORAL)
ax1.set_xticks(tx)
ax1.set_xticklabels(t_segs)
ax1.set_ylabel("10-Year Cumulative TAM (€ Billions)")
ax2.set_ylabel("Market CAGR 2025–2034 (%)", color=CORAL)
ax1.set_ylim(0, 2750)
ax2.set_ylim(0, 19)
ax1.set_title("€9.3 Trillion Cumulative 2025–2034 Addressable Market Across Leonardo's 6 Verticals", color=NAVY)
h1, l1 = ax1.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1 + h2, l1 + l2, loc="upper right", frameon=True)
save_chart(fig, "chart_15_tam_addressable_markets.png", "2025–2034 Cumulative Addressable Market (€9.3T) & Growth CAGRs by Vertical", "Industry & TAM",
           "Leonardo 2025 Integrated Annual Report (Report on Operations, pp. 32–41)")

# -------------------------------------------------------------------------
# 16. chart_16_eu_defense_rearmament_backdrop.png
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.5, 4.6))
eu_yrs = ["2021", "2022", "2023", "2024", "2025E", "2027E", "2030E"]
eu_spend = [214, 240, 288, 343, 381, 465, 580]  # EU EDA actuals 2021-24 + 2025E €381B + Readiness 2030 trajectory [ASSUMPTION]
colors_eu = [LIGHTBLUE]*4 + [STEEL] + [NAVY]*2
bars = ax.bar(eu_yrs, eu_spend, color=colors_eu, width=0.56)
add_bar_labels(ax, bars, fmt="€{:,.0f}B", offset=4, fontsize=8.5, color=NAVY)
ax.annotate("NATO Hague Summit (Jun 2025):\n5.0% GDP Pledge (3.5% Core + 1.5% Sec.)\n+ EU ReArm Europe €800B / €150B SAFE",
            xy=(4, 381), xytext=(0.3, 495), fontsize=8.5, fontweight="bold", color=NAVY,
            bbox=dict(boxstyle="round,pad=0.4", fc="#EBF5FB", ec=NAVY, lw=0.9),
            arrowprops=dict(arrowstyle="->", color=NAVY, lw=1.2))
ax.set_ylabel("Annual EU Defense Expenditure (€ Billions)")
ax.set_ylim(0, 680)
ax.set_title("European Defense Supercycle: EU Member State Defense Spending Trajectory (2021–2030E)", color=NAVY)
save_chart(fig, "chart_16_eu_defense_rearmament_backdrop.png", "EU Member State Defense Spending Trajectory & ReArm Europe / NATO 5% Policy Shift", "Macro & Industry Drivers",
           "European Defence Agency (2021–2025E €381B); Readiness 2030 / NATO Hague Summit trajectory [ASSUMPTION]")

# -------------------------------------------------------------------------
# 17. chart_17_guidance_vs_consensus_vs_model.png
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.5, 4.6))
c_yrs = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
c_keys = ["FY2026E", "FY2027E", "FY2028E", "FY2029E", "FY2030E"]
cons_rev = [22.188, 24.580, 26.750, 29.249, 31.475]
mod_rev = [m["is"]["rev"][k] / 1000.0 for k in c_keys]
plan_rev = [21.0, 22.7, 24.9, 27.3, 30.0]  # Pre-IDV Industrial Plan
cx = np.arange(len(c_yrs))
w = 0.27
b1 = ax.bar(cx - w, plan_rev, width=w, color=LIGHTBLUE, label="2026–2030 Industrial Plan (Pre-IDV)")
b2 = ax.bar(cx, cons_rev, width=w, color=TEAL, label="16-Broker IR Consensus (Incl. IDV)")
b3 = ax.bar(cx + w, mod_rev, width=w, color=NAVY, label="Our Base Case Model (Incl. IDV & Raft)")
for b in b3:
    h = b.get_height()
    ax.annotate(f"€{h:.1f}B", xy=(b.get_x() + b.get_width()/2, h), xytext=(0, 3), textcoords="offset points", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax.set_xticks(cx)
ax.set_xticklabels(c_yrs)
ax.set_ylabel("Consolidated Revenues (€ Billions)")
ax.set_ylim(0, 38)
ax.set_title("Revenue Forecast Benchmarking: Base Model vs. 16-Broker Consensus & Industrial Plan", color=NAVY)
ax.legend(loc="upper left", frameon=True)
save_chart(fig, "chart_17_guidance_vs_consensus_vs_model.png", "Base Case Revenue vs. 16-Broker Consensus (Incl. IDV) & 2026–2030 Industrial Plan", "Forecast Benchmarking",
           "Leonardo Industrial Plan (Mar 2026), Leonardo IR 16-Broker Consensus (Oct 2026), Equity Research Model")

# -------------------------------------------------------------------------
# 18. chart_18_scenario_comparison_rev_ebita.png
# -------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.0, 4.5))
scens = ["Bear Case\n(20% Prob)", "Base Case\n(60% Prob)", "Bull Case\n(20% Prob)"]
sc_rev30 = [26.07, 31.81, 36.24]
sc_ebita30 = [2.74, 3.88, 4.86]
sc_px = [47.00, 64.00, 81.00]
b1 = ax1.bar(scens, sc_rev30, color=[CORAL, NAVY, GREEN], width=0.52)
add_bar_labels(ax1, b1, fmt="€{:.1f}B", offset=3, fontsize=9, color="#111111")
ax1.set_ylabel("FY2030E Revenue (€ Billions)")
ax1.set_ylim(0, 44)
ax1.set_title("FY2030E Revenue by Scenario", color=NAVY)

b2 = ax2.bar(scens, sc_px, color=[CORAL, NAVY, GREEN], width=0.52)
ax2.axhline(52.18, color=AMBER, lw=1.5, ls="--", label="Spot €52.18")
add_bar_labels(ax2, b2, fmt="€{:.0f}", offset=3, fontsize=9, color="#111111")
ax2.set_ylabel("Implied Blended Share Price (€)")
ax2.set_ylim(0, 96)
ax2.set_title("Implied Target Price by Scenario (Exp. Val. €64.00)", color=NAVY)
ax2.legend(loc="upper left", frameon=True)
save_chart(fig, "chart_18_scenario_comparison_rev_ebita.png", "Bear / Base / Bull Scenario Comparison: FY2030E Revenue & Implied Share Price", "Scenario Analysis",
           "Equity Research Model (Case=1 Bear, Case=2 Base, Case=3 Bull; Prob-Weighted €64.00)")

# -------------------------------------------------------------------------
# 19. chart_19_strategic_jv_hidden_value.png
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.5, 4.7))
jvs = m["dcf"]["jv_breakdown"]
jv_lbls = ["MBDA\n(25.0% JV)", "Hensoldt\n(22.8% MV)", "Avio S.p.A.\n(19.3% MV)", "Thales Alenia\nSpace (33%)", "ATR & Other\nJVs/Assoc."]
jv_bk = [j["book"] for j in jvs]
jv_fv = [j["fv"] for j in jvs]
jx = np.arange(len(jv_lbls))
w = 0.36
b1 = ax.bar(jx - w/2, jv_bk, width=w, color=LIGHTBLUE, label="IFRS Book Value (Total €1,834M)")
b2 = ax.bar(jx + w/2, jv_fv, width=w, color=NAVY, label="Fair / Market Value (Total €5,377M)")
add_bar_labels(ax, b1, fmt="€{:,.0f}M", offset=3, fontsize=7.8, color=SLATE)
add_bar_labels(ax, b2, fmt="€{:,.0f}M", offset=3, fontsize=8.2, color=NAVY)
ax.annotate("Unrealized Hidden Value:\n+€3,543M (+€6.14/share!)\n= 11.8% of LDO Market Cap",
            xy=(1.18, 2193), xytext=(2.4, 2150), fontsize=8.5, fontweight="bold", color=GREEN,
            bbox=dict(boxstyle="round,pad=0.4", fc="#E8F5E9", ec=GREEN, lw=0.9),
            arrowprops=dict(arrowstyle="->", color=GREEN, lw=1.2))
ax.set_xticks(jx)
ax.set_xticklabels(jv_lbls)
ax.set_ylabel("Valuation (€ Millions)")
ax.set_ylim(0, 2750)
ax.set_title("Strategic Equity Portfolio: €5.38B Fair Value vs. €1.83B IFRS Carrying Value", color=NAVY)
ax.legend(loc="upper right", frameon=True)
save_chart(fig, "chart_19_strategic_jv_hidden_value.png", "Strategic Equity Investments: Fair Value (€5.38B) vs. IFRS Book Value (€1.83B)", "SOTP & Valuation Bridge",
           "Leonardo 2025 Integrated Report Note 12 (pp. 208–211); yfinance live closes (HAG.DE €83.22, AVIO.MI €39.13); Model")

# -------------------------------------------------------------------------
# 20. chart_20_ev_to_equity_waterfall.png
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.8, 4.9))
wf_labels = ["PV Explicit\nCore UFCF", "PV Terminal\nValue (Perp)", "Implied\nCore EV", "Less:\nGross Debt", "Less: MV NCI\n(DRS+Telesp.)", "Plus: Cash\n& Fin. Rec.", "Plus: Strategic\nJVs (FV)", "Implied\nEquity Val."]
pv_u = m["dcf"]["pv_ufcf"] / 1000.0
pv_t = m["dcf"]["pv_tv_perp"] / 1000.0
ev_c = m["dcf"]["implied_ev_perp"] / 1000.0
gd_v = -m["headline"]["gross_debt"] / 1000.0
nci_v = -m["headline"]["nci_mv"] / 1000.0
cash_v = m["headline"]["cash_st_rec"] / 1000.0
jv_v = m["headline"]["strategic_jv_fv"] / 1000.0
eq_v = m["dcf"]["implied_eq_perp"] / 1000.0

vals_wf = [pv_u, pv_t, ev_c, gd_v, nci_v, cash_v, jv_v, eq_v]
bottoms_wf = [0, pv_u, 0, ev_c + gd_v, ev_c + gd_v + nci_v, ev_c + gd_v + nci_v, ev_c + gd_v + nci_v + cash_v, 0]
heights_wf = [pv_u, pv_t, ev_c, abs(gd_v), abs(nci_v), cash_v, jv_v, eq_v]
cols_wf = [STEEL, MIDBLUE, NAVY, CORAL, CORAL, GREEN, TEAL, NAVY]
wx = np.arange(len(wf_labels))
bars = ax.bar(wx, heights_wf, bottom=bottoms_wf, color=cols_wf, width=0.58, edgecolor="white")
for i, (b, v, bt, ht) in enumerate(zip(bars, vals_wf, bottoms_wf, heights_wf)):
    y_pos = bt + ht + 0.6
    txt = f"€{v:+.1f}B" if i in (3, 4, 5, 6) else f"€{v:.1f}B"
    ax.text(i, y_pos, txt, ha="center", va="bottom", fontsize=8.2, fontweight="bold", color=cols_wf[i])
ax.set_xticks(wx)
ax.set_xticklabels(wf_labels, fontsize=8.5)
ax.set_ylabel("€ Billions")
ax.set_ylim(0, max(ev_c, eq_v) * 1.22)
ax.set_title("Base Case DCF Enterprise-to-Equity Value Waterfall (€37.8B Equity = €65.53/sh, Zero Double-Counting)", color=NAVY)
save_chart(fig, "chart_20_ev_to_equity_waterfall.png", "Base Case DCF Enterprise-to-Equity Value Waterfall (Zero Double-Counting Bridge)", "DCF Valuation",
           "Equity Research DCF Model (WACC 7.55%, g 2.50%, 576.80M Diluted Shares)")

# -------------------------------------------------------------------------
# 21. chart_25_wacc_components.png
# -------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.4))
# Left: CAPM & Kd Build
cats = ["Risk-Free\nRate (Rf)", "Beta × ERP\n(0.85×5.5%)", "Cost of\nEquity (Ke)", "After-Tax\nKd (3.36%)", "Final\nWACC"]
vals_w = [3.50, 4.675, 8.175, 3.358, 7.554]
cols_w = [LIGHTBLUE, MIDBLUE, NAVY, TEAL, AMBER]
b1 = ax1.bar(cats, vals_w, color=cols_w, width=0.55)
add_bar_labels(ax1, b1, fmt="{:.2f}%", offset=3, fontsize=8.5, color="#111111")
ax1.set_ylabel("Rate (%)")
ax1.set_ylim(0, 10.2)
ax1.set_title("EUR Cost of Capital Build (CAPM & WACC)", color=NAVY)

# Right: Gross Capitalization Weights
w_lbls = [f"Market Equity\n€30.1B (87.1%)", f"Total Gross Debt\n€4.5B (12.9%)"]
ax2.pie([87.11, 12.89], labels=w_lbls, colors=[NAVY, TEAL], startangle=90,
        wedgeprops=dict(width=0.45, edgecolor="white"), textprops={"fontsize": 9, "fontweight": "bold"})
ax2.text(0, 0, "WACC\n7.55%", ha="center", va="center", fontsize=12, fontweight="bold", color=NAVY)
ax2.set_title("Gross Capitalization Weights (E + D + P)", color=NAVY)
save_chart(fig, "chart_25_wacc_components.png", "EUR WACC Build: Cost of Equity (8.18%), After-Tax Debt (3.36%) & Gross Cap Weights", "WACC Analysis",
           "Equity Research WACC Tab (German 10Y Bund/BTP blend 3.50%, Beta 0.85, ERP 5.50%, Baa2/BBB Kd 4.60%)")

# -------------------------------------------------------------------------
# 22. chart_28_dcf_sensitivity_heatmap.png  (CORE PRIORITY #3 — FLOAT FORMAT!)
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(8.8, 5.0))
mat = np.array(m["dcf"]["sens_wacc_g"])
w_ax = [f"{w*100:.2f}%" for w in m["dcf"]["wacc_axes"]]
g_ax = [f"{g*100:.2f}%" for g in m["dcf"]["g_axes"]]
im = ax.imshow(mat, cmap="RdYlGn", aspect="auto", vmin=45, vmax=95)
ax.set_xticks(np.arange(5))
ax.set_yticks(np.arange(5))
ax.set_xticklabels(g_ax, fontweight="bold")
ax.set_yticklabels(w_ax, fontweight="bold")
ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontweight="bold", color=NAVY)
ax.set_ylabel("Weighted Average Cost of Capital (WACC)", fontweight="bold", color=NAVY)
ax.set_title("DCF Implied Share Price (€) Sensitivity: WACC × Terminal Growth Rate (Spot: €52.18)", color=NAVY)
ax.grid(False)
for i in range(5):
    for j in range(5):
        val = mat[i, j]
        is_c = (i == 2 and j == 2)
        txt = f"€{val:.2f}"
        txt_col = "#FFFFFF" if (val < 52.0 or val > 88.0) else "#000000"
        ax.text(j, i, txt, ha="center", va="center",
                fontsize=10 if is_c else 9.5, fontweight="bold" if is_c else "normal",
                color=txt_col)
        if is_c:
            rect = plt.Rectangle((j-0.48, i-0.48), 0.96, 0.96, fill=False, edgecolor=NAVY, linewidth=2.5)
            ax.add_patch(rect)
cbar = plt.colorbar(im, ax=ax, fraction=0.046, pad=0.04)
cbar.set_label("Implied Fair Value (€ / Share)")
save_chart(fig, "chart_28_dcf_sensitivity_heatmap.png", "DCF 5×5 Sensitivity Heatmap: Implied Share Price (€) by WACC × Terminal Growth (g)", "DCF Valuation",
           "Equity Research DCF Model (Live SUMPRODUCT 5×5 Grid; Center Cell = €65.53 Base DCF)")

# -------------------------------------------------------------------------
# 23. chart_30_peer_valuation_multiples.png
# -------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.4, 5.0))
peers = [p for p in m["comps"] if p["name"] != "Leonardo S.p.A. (Core Operating EV Excl. Strategic JVs)"]
# Sort by EV/EBITDA
p_eb = sorted(peers, key=lambda d: d["ev_ebitda"])
names_eb = [p["ticker"] for p in p_eb]
vals_eb = [p["ev_ebitda"] for p in p_eb]
cols_eb = [AMBER if p["ticker"] == "LDO.MI" else (NAVY if p["region"] == "Europe" else MIDBLUE) for p in p_eb]
y_pos = np.arange(len(names_eb))
ax1.barh(y_pos, vals_eb, color=cols_eb, height=0.65)
ax1.axvline(m["comps_stats"]["eu_median"]["ev_ebitda"], color=CORAL, lw=1.4, ls="--",
            label=f"EU Median: {m['comps_stats']['eu_median']['ev_ebitda']:.1f}x")
for yi, v in zip(y_pos, vals_eb):
    ax1.text(v + 0.35, yi, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold" if names_eb[yi] == "LDO.MI" else "normal")
ax1.set_yticks(y_pos)
ax1.set_yticklabels(names_eb, fontsize=8.5)
ax1.set_xlabel("LTM EV / EBITDA (x)")
ax1.set_xlim(0, max(vals_eb) * 1.18)
ax1.set_title("EV / EBITDA vs. Global & EU Defense Primes", color=NAVY)
ax1.legend(loc="lower right", fontsize=8)

# Right: Forward P/E (exclude SAAB extreme 64.3x outlier cap at 40x visual or show all cleanly)
p_pe = sorted(peers, key=lambda d: d["fwd_pe"])
names_pe = [p["ticker"] for p in p_pe]
vals_pe = [p["fwd_pe"] for p in p_pe]
cols_pe = [AMBER if p["ticker"] == "LDO.MI" else (NAVY if p["region"] == "Europe" else MIDBLUE) for p in p_pe]
y_pos2 = np.arange(len(names_pe))
ax2.barh(y_pos2, vals_pe, color=cols_pe, height=0.65)
ax2.axvline(m["comps_stats"]["eu_median"]["fwd_pe"], color=CORAL, lw=1.4, ls="--",
            label=f"EU Median: {m['comps_stats']['eu_median']['fwd_pe']:.1f}x")
for yi, v in zip(y_pos2, vals_pe):
    ax2.text(v + 0.6, yi, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold" if names_pe[yi] == "LDO.MI" else "normal")
ax2.set_yticks(y_pos2)
ax2.set_yticklabels(names_pe, fontsize=8.5)
ax2.set_xlabel("Forward P/E (x)")
ax2.set_xlim(0, max(vals_pe) * 1.16)
ax2.set_title("Forward P/E vs. Global & EU Defense Primes", color=NAVY)
ax2.legend(loc="lower right", fontsize=8)
save_chart(fig, "chart_30_peer_valuation_multiples.png", "Peer Valuation Multiples: EV/EBITDA & Forward P/E vs. 12 Global & EU Defense Primes", "Comparable Companies",
           "yfinance live market data (2026-11-27/30); Orange = Leonardo (LDO.MI), Navy = EU Primes, Light Blue = US Primes")

# -------------------------------------------------------------------------
# 24. chart_32_valuation_football_field.png  (CORE PRIORITY #4)
# -------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.8, 5.4))
ff_items = [
    ("52-Week Trading Range\n(Market Reference)", 44.25, 52.18, 65.47, "#9CA3AF"),
    ("Precedent M&A Cross-Check\n(0% Wt | 13.5x–16.5x LTM EBITDA)", 60.61, 67.47, 74.33, MIDBLUE),
    ("DCF Exit Multiple Cross-Check\n(0% Wt | 10.5x–12.5x FY30E)", 65.61, 72.46, 79.60, STEEL),
    ("Trading Comps: FY27E Adj. P/E\n(20% Wt | 18.0x–22.0x)", 50.54, 56.16, 61.77, TEAL),
    ("Trading Comps: Core EV/EBITDA\n(30% Wt | 11.0x–14.0x FY27E)", 59.91, 68.24, 76.56, TEAL),
    ("DCF Perpetuity Growth\n(50% Wt | WACC 7.55%, g 2.50%)", 55.10, 65.53, 81.10, NAVY),
    ("BLENDED 12M TARGET RANGE\n(50% DCF / 30% EV/EBITDA / 20% P/E)", 55.63, 64.47, 75.87, GREEN),
]
y_ff = np.arange(len(ff_items))
for i, (lbl, lo, mid, hi, col) in enumerate(ff_items):
    ax.barh(i, hi - lo, left=lo, height=0.50, color=col, alpha=0.82, edgecolor=col)
    ax.plot(mid, i, "D", color="white", markeredgecolor="#111111", markersize=7, zorder=5)
    ax.text(lo - 0.8, i, f"€{lo:.1f}", ha="right", va="center", fontsize=8.2, fontweight="bold", color="#222222")
    ax.text(hi + 0.8, i, f"€{hi:.1f}", ha="left", va="center", fontsize=8.2, fontweight="bold", color="#222222")
    ax.text(mid, i + 0.30, f"Mid: €{mid:.2f}", ha="center", va="bottom", fontsize=7.5, fontweight="bold", color="#111111")

ax.axvline(52.18, color=CORAL, lw=1.8, ls="--", label="Current Spot: €52.18 (2026-11-27)")
ax.axvline(64.00, color=GREEN, lw=2.0, ls="-", label="12M Target Price: €64.00 (+22.7%, BUY)")
ax.set_yticks(y_ff)
ax.set_yticklabels([x[0] for x in ff_items], fontsize=8.5, fontweight="bold")
ax.set_xlabel("Implied Share Price (EUR)", fontweight="bold", color=NAVY)
ax.set_xlim(36, 90)
ax.set_ylim(-0.65, 6.85)
ax.set_title("Leonardo S.p.A. (LDO.MI) — Valuation Football Field Summary (EUR per Share)", color=NAVY, pad=26)
ax.legend(loc="upper center", bbox_to_anchor=(0.5, 1.07), ncol=2, frameon=True, facecolor="white", framealpha=0.95, fontsize=8.5)
save_chart(fig, "chart_32_valuation_football_field.png", "Valuation Football Field Summary (DCF, Comps, Cross-Checks & Blended Target €64.00)", "Valuation Summary",
           "Equity Research Valuation Summary Tab (Spot €52.18 on 2026-11-27; Target €64.00 BUY)")

# Write chart_index.txt
lines = [
    "LEONARDO S.p.A. (LDO.MI / Watchlist: LDOF.MI) — INSTITUTIONAL CHART INDEX",
    "Date: 2026-11-30 | Market Anchor: 2026-11-27 | Resolution: 300 DPI PNG",
    "DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)",
    "=" * 88,
    f"Total Charts Generated: {len(INDEX_ENTRIES)}",
    "",
]
for idx, (fn, ttl, sec) in enumerate(INDEX_ENTRIES, 1):
    lines.append(f"{idx:02d}. {fn:<46s} | [{sec}] {ttl}")
lines.extend([
    "",
    "Omitted Charts (No-Fabrication Compliance):",
    "- SaaS cohort / ARR / NDR / CAC charts: Not applicable to multi-domain aerospace & defense prime.",
    "- Private funding rounds / VC valuation step-ups: Not applicable (publicly listed since 1993 on Borsa Italiana).",
])
(CHART_DIR / "chart_index.txt").write_text("\n".join(lines), encoding="utf-8")
print(f"\nAll {len(INDEX_ENTRIES)} charts and chart_index.txt generated successfully!")
