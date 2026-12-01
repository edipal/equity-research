#!/usr/bin/env python3
"""
Waters Corporation (NYSE: WAT) — Task 4 Institutional Chart Generator (22 Charts at 300 DPI)
Reads directly from audited WAT_Financial_Model_2026-11-30.xlsx, audited_model_summary.json,
wat_history.csv, sp500_history.csv, and peers_2026-11-27.json.
"""

from pathlib import Path
import json
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.ticker as mtick
import seaborn as sns
from PIL import Image

DATA_DIR = Path("research/companies/WAT/data")
OUT_DIR = Path("research/companies/WAT/reports/charts")
OUT_DIR.mkdir(parents=True, exist_ok=True)

plt.style.use("seaborn-v0_8-whitegrid")
plt.rcParams["font.sans-serif"] = ["Calibri", "DejaVu Sans", "Arial"]
plt.rcParams["axes.edgecolor"] = "#CCCCCC"
plt.rcParams["axes.linewidth"] = 0.8
DPI = 300

NAVY = "#1F4E79"
BLUE = "#2E75B6"
LTBLUE = "#5B9BD5"
TEAL = "#2B8CBE"
GREEN = "#548235"
ORANGE = "#ED7D31"
RED = "#C00000"
GREY = "#7F7F7F"
LTGREY = "#BFBFBF"
GOLD = "#BF9000"

with open(DATA_DIR / "audited_model_summary.json") as f:
    SUMMARY = json.load(f)
BASE = SUMMARY["base"]
BEAR = SUMMARY["bear"]
BULL = SUMMARY["bull"]

with open(DATA_DIR / "peers_2026-11-27.json") as f:
    PEERS_RAW = json.load(f)

# Indices in 11-column model arrays:
# 0:FY21A, 1:FY22A, 2:FY23A, 3:FY24A, 4:FY25A, 5:9M26A/Q326A, 6:FY26E, 7:FY27E, 8:FY28E, 9:FY29E, 10:FY30E
ANN_IDX = [0, 1, 2, 3, 4, 6, 7, 8, 9, 10]
ANN_LBL = ["FY21A", "FY22A", "FY23A", "FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
PROJ_LBL = ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]

def pick(arr, idxs=ANN_IDX):
    return [arr[i] for i in idxs]

def finish_fig(fig, fname: str, source: str):
    fig.text(0.01, 0.01, f"Source: {source}", fontsize=8.0, style="italic", color="#595959")
    out = OUT_DIR / fname
    fig.tight_layout(rect=(0, 0.035, 1, 1))
    fig.savefig(out, dpi=DPI, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return out

chart_log = []

def log_chart(fname, title, section, source):
    chart_log.append((fname, title, section, source))

# ---------------------------------------------------------------------------
# 1. chart_01_stock_price_performance.png
# ---------------------------------------------------------------------------
wat_h = pd.read_csv(DATA_DIR / "wat_history.csv", parse_dates=["Date"]).set_index("Date")
sp_h = pd.read_csv(DATA_DIR / "sp500_history.csv", parse_dates=["Date"]).set_index("Date")
# Filter through 2026-11-27 close (exclude intraday 11-30)
wat_h.index = pd.to_datetime(wat_h.index, utc=True).tz_convert(None)
sp_h.index = pd.to_datetime(sp_h.index, utc=True).tz_convert(None)
wat_h = wat_h[wat_h.index <= "2026-11-27"]
sp_h = sp_h[sp_h.index <= "2026-11-27"]
df_px = pd.DataFrame({"WAT": wat_h["Close"], "SP500": sp_h["Close"]}).dropna()
df_px["SP500_scaled"] = df_px["SP500"] / df_px["SP500"].iloc[0] * df_px["WAT"].iloc[0]

fig, ax = plt.subplots(figsize=(9.0, 4.8))
ax.plot(df_px.index, df_px["WAT"], color=NAVY, lw=2.2, label="Waters Corp. (NYSE: WAT)")
ax.plot(df_px.index, df_px["SP500_scaled"], color=GREY, lw=1.4, ls="--", label="S&P 500 (Rebased to WAT)")
ax.axhline(425.00, color=RED, ls=":", lw=1.6, label="12M Price Target: $425.00 (Hold)")
ax.axhline(460.88, color=BLUE, ls="-.", lw=1.0, alpha=0.65, label="Current Close (11/27/26): $460.88")
# Annotate Feb 9, 2026 BDS RMT Close
bds_dt = pd.Timestamp("2026-02-09")
if bds_dt >= df_px.index[0]:
    bds_px = df_px.loc[df_px.index.asof(bds_dt), "WAT"]
    ax.annotate("BDS RMT Close\n(Feb 9, 2026)", xy=(bds_dt, bds_px), xytext=(pd.Timestamp("2026-04-20"), bds_px - 100),
                arrowprops=dict(arrowstyle="->", color=ORANGE, lw=1.2), fontsize=8.5, fontweight="bold", color=ORANGE)
ax.set_ylabel("Share Price ($)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 1 — Waters Corporation (WAT) 24-Month Share Price vs. S&P 500", fontsize=12.5, fontweight="bold", pad=12)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_01_stock_price_performance.png", "yfinance daily closes through 2026-11-27; Target Price per WAT Financial Model (2026-11-30).")
log_chart("chart_01_stock_price_performance.png", "Figure 1 — 24-Month Stock Price Performance vs. S&P 500", "Page 1 Summary", "yfinance (2026-11-27)")

# ---------------------------------------------------------------------------
# 2. chart_02_revenue_and_growth.png
# ---------------------------------------------------------------------------
revs = pick(BASE["rev_total"])
grs = pick(BASE["rev_growth"])
fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
x = np.arange(len(ANN_LBL))
colors = [NAVY]*5 + [BLUE]*5
bars = ax1.bar(x, revs, width=0.58, color=colors, alpha=0.9, label="Total Revenue ($M)")
ax1.axvline(4.5, color="#595959", ls="--", lw=1.1)
ax1.text(4.65, max(revs)*0.93, "Post-BDS Combined\n& Projected [ASSUMPTION] →", fontsize=8.5, color="#444444", fontweight="bold")
for xi, v in zip(x, revs):
    ax1.text(xi, v + 130, f"${v/1000:.2f}B", ha="center", va="bottom", fontsize=8, fontweight="bold", color="#222222")
ax1.set_ylabel("Consolidated Revenue ($M)", fontsize=10.5, fontweight="bold")
ax1.set_ylim(0, max(revs)*1.16)
ax1.set_xticks(x); ax1.set_xticklabels(ANN_LBL)
ax2 = ax1.twinx()
# Cap FY26E 105% spike label cleanly
gr_plot = [g if g is not None else np.nan for g in grs]
ax2.plot(x[1:], gr_plot[1:], color=ORANGE, marker="o", lw=2.0, label="YoY Growth % (Right Axis)")
ax2.set_ylabel("YoY Revenue Growth (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
ax2.set_ylim(-15, 125)
ax2.yaxis.set_major_formatter(mtick.PercentFormatter())
ax1.set_title("Figure 2 — Consolidated Revenue & YoY Growth Trajectory (FY2021A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
lines1, l1 = ax1.get_legend_handles_labels(); lines2, l2 = ax2.get_legend_handles_labels()
ax1.legend(lines1+lines2, l1+l2, loc="upper left", frameon=False, fontsize=8.5)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
finish_fig(fig, "chart_02_revenue_and_growth.png", "Waters FY21–FY25 10-Ks, Q3 2026 10-Q, and Analyst Model (FY26E–FY30E [ASSUMPTION]).")
log_chart("chart_02_revenue_and_growth.png", "Figure 2 — Consolidated Revenue & YoY Growth (FY21A–FY30E)", "Financial Performance", "10-K/10-Q & Financial Model")

# ---------------------------------------------------------------------------
# 3. chart_03_revenue_by_product_stacked_area.png (CORE PRIORITY ⭐)
# ---------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.0, 5.2))
x = np.arange(len(ANN_LBL))
s_asd = pick(BASE["rev_asd"])
s_msd = pick(BASE["rev_msd"])
s_wbd = pick(BASE["rev_wbd"])
s_adx = pick(BASE["rev_adx"])
ax.stackplot(x, s_asd, s_msd, s_wbd, s_adx,
             labels=["Analytical Sciences (ASD)", "Materials Sciences (MSD/TA)", "Biosciences (WBD, ex-BD)", "Advanced Diagnostics (ADx)"],
             colors=[NAVY, LTBLUE, GREEN, ORANGE], alpha=0.88)
ax.axvline(4.5, color="#333333", ls="--", lw=1.2)
ax.text(4.65, max(revs)*0.92, "BDS Close (Feb 2026)\nProjected [ASSUMPTION] →", fontsize=8.5, fontweight="bold", color="#333333")
ax.set_xticks(x); ax.set_xticklabels(ANN_LBL, rotation=25, ha="right")
ax.set_ylabel("Revenue ($M)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 3 — Revenue by Operating Division / Segment (FY2021A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_03_revenue_by_product_stacked_area.png", "Waters 10-K/10-Q ASC 280 Segment Disclosures & Analyst Model (FY26E–FY30E [ASSUMPTION]).")
log_chart("chart_03_revenue_by_product_stacked_area.png", "Figure 3 — Revenue by Operating Division / Segment (Stacked Area)", "Financial Performance ⭐", "10-K/10-Q & Revenue Model")

# ---------------------------------------------------------------------------
# 4. chart_04_revenue_by_geography_stacked_bar.png (CORE PRIORITY ⭐)
# ---------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(9.0, 5.2))
x = np.arange(len(ANN_LBL))
g_us = np.array(pick(BASE["geo_us"]))
g_amo = np.array(pick(BASE["geo_amoth"]))
g_eur = np.array(pick(BASE["geo_eur"]))
g_chn = np.array(pick(BASE["geo_chn"]))
g_aso = np.array(pick(BASE["geo_asoth"]))
w = 0.60
b = np.zeros(len(x))
for vals, lbl, col in [
    (g_us, "United States", NAVY),
    (g_amo, "Americas Other", LTBLUE),
    (g_eur, "Europe", BLUE),
    (g_chn, "China", ORANGE),
    (g_aso, "Asia Other (incl. India & Japan)", GREEN),
]:
    ax.bar(x, vals, w, bottom=b, label=lbl, color=col, alpha=0.90)
    b += vals
ax.axvline(4.5, color="#333333", ls="--", lw=1.1)
ax.set_xticks(x); ax.set_xticklabels(ANN_LBL, rotation=25, ha="right")
ax.set_ylabel("Revenue ($M)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 4 — Consolidated Revenue by Geography (FY2021A–FY2030E)", fontsize=12.5, fontweight="bold", pad=12)
ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.9, fontsize=8.5)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_04_revenue_by_geography_stacked_bar.png", "Waters FY21–FY25 10-Ks, Q3 2026 10-Q Table 59, and Analyst Model [ASSUMPTION].")
log_chart("chart_04_revenue_by_geography_stacked_bar.png", "Figure 4 — Consolidated Revenue by Geography (Stacked Bar)", "Financial Performance ⭐", "10-K/10-Q & Revenue Model")

# ---------------------------------------------------------------------------
# 5. chart_05_recurring_vs_instruments_mix.png
# ---------------------------------------------------------------------------
fig, ax1 = plt.subplots(figsize=(9.0, 4.9))
x = np.arange(len(ANN_LBL))
s_inst = np.array(pick(BASE["rev_inst"]))
s_cons = np.array(pick(BASE["rev_cons"]))
s_svc = np.array(pick(BASE["rev_svc"]))
rec_pct = pick(BASE["rev_rec_pct"])
ax1.bar(x, s_cons, 0.58, label="Chemistry & Diagnostic Consumables (Recurring)", color=NAVY)
ax1.bar(x, s_svc, 0.58, bottom=s_cons, label="Service Revenue (Recurring)", color=BLUE)
ax1.bar(x, s_inst, 0.58, bottom=s_cons+s_svc, label="Instruments Systems", color=LTGREY)
ax1.set_ylabel("Revenue ($M)", fontsize=10.5, fontweight="bold")
ax1.set_xticks(x); ax1.set_xticklabels(ANN_LBL)
ax1.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax2 = ax1.twinx()
ax2.plot(x, rec_pct, color=ORANGE, marker="s", lw=2.2, label="Recurring % of Total Revenue (Right)")
for xi, rp in zip(x, rec_pct):
    ax2.text(xi, rp + 1.8, f"{rp:.0f}%", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
ax2.set_ylabel("Recurring Mix (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
ax2.set_ylim(40, 82); ax2.yaxis.set_major_formatter(mtick.PercentFormatter())
ax1.set_title("Figure 5 — Razor-and-Blade Mix Shift: Recurring Revenue Reaches ~70%+ Post-BDS", fontsize=12.0, fontweight="bold", pad=12)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.0)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
finish_fig(fig, "chart_05_recurring_vs_instruments_mix.png", "Waters 10-Ks, Q3 2026 10-Q, and Analyst Model (`Revenue Model` tab) [ASSUMPTION].")
log_chart("chart_05_recurring_vs_instruments_mix.png", "Figure 5 — Recurring Revenue vs. Instruments Mix Shift", "Company 101 / Business Model", "10-K/10-Q & Revenue Model")

# ---------------------------------------------------------------------------
# 6. chart_06_company_milestones_timeline.png
# ---------------------------------------------------------------------------
milestones = [
    (1958, "Founded by\nJim Waters", 1.0),
    (1972, "Commercial HPLC\n(Harvard Vit. B12)", -1.0),
    (1995, "NYSE IPO\n(WAT)", 1.0),
    (1996, "TA Instruments &\nMicromass (1997)", -1.0),
    (2004, "ACQUITY UPLC\nBreakthrough", 1.0),
    (2020, "CEO Dr. Udit Batra\nTurnaround", -1.0),
    (2023, "Wyatt Tech ($1.3B)\n& Alliance iS", 1.0),
    (2026, "BD BDS RMT ($16.9B)\n& MOBILion ($108M)", -1.0),
]
fig, ax = plt.subplots(figsize=(9.5, 4.2))
xs = np.linspace(0, 10, len(milestones))
ax.axhline(0, color=NAVY, lw=2.5, zorder=1)
for xi, (yr, lbl, side) in zip(xs, milestones):
    col = ORANGE if yr == 2026 else NAVY
    ax.scatter(xi, 0, s=110, color=col, zorder=3)
    ax.plot([xi, xi], [0, side*0.55], color=col, lw=1.3, zorder=2)
    va = "bottom" if side > 0 else "top"
    ax.text(xi, side*0.62, f"{yr}\n{lbl}", ha="center", va=va, fontsize=8.5, fontweight="bold" if yr>=2020 else "normal",
            bbox=dict(boxstyle="round,pad=0.3", facecolor="#FFF2CC" if yr==2026 else "#F2F6FA", edgecolor=col, lw=0.9))
ax.set_ylim(-1.45, 1.45); ax.set_xlim(-0.8, 10.8)
ax.axis("off")
ax.set_title("Figure 6 — Waters Corporation 68-Year Strategic Transformation (1958–2026)", fontsize=12.5, fontweight="bold", pad=10)
finish_fig(fig, "chart_06_company_milestones_timeline.png", "Waters Corporation FY2025 10-K, Q3 2026 10-Q, and Corporate History.")
log_chart("chart_06_company_milestones_timeline.png", "Figure 6 — Strategic Transformation & M&A Milestones Timeline", "Company History", "10-K & Q3 2026 10-Q")

# ---------------------------------------------------------------------------
# 7. chart_07_end_market_mix_evolution.png
# ---------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.0, 4.4))
# Legacy FY25A exact 10-K: Pharma 59.2%, Industrial 30.4%, Academic & Gov 10.4%
ax1.pie([59.2, 30.4, 10.4], labels=["Pharmaceutical\n59.2%", "Industrial\n30.4%", "Academic &\nGov. 10.4%"],
        colors=[NAVY, LTBLUE, GREY], startangle=140, wedgeprops=dict(width=0.45, edgecolor="white"), textprops=dict(fontsize=9))
ax1.set_title("Standalone Waters (FY2025A)\n$3.17B Revenue", fontsize=10.5, fontweight="bold")
# Combined FY27E [ASSUMPTION]: Pharma ~38%, Clinical & Diagnostics ~32%, Industrial ~16%, Academic/Biotech ~14%
ax2.pie([38.0, 32.0, 16.0, 14.0], labels=["Pharma &\nBiopharma\n~38%", "Clinical Hospitals\n& Dx Labs\n~32%", "Industrial &\nMaterials\n~16%", "Academic &\nResearch\n~14%"],
        colors=[NAVY, ORANGE, LTBLUE, GREEN], startangle=140, wedgeprops=dict(width=0.45, edgecolor="white"), textprops=dict(fontsize=8.5))
ax2.set_title("Combined Waters + BDS (FY2027E)\n$7.25B Revenue [ASSUMPTION]", fontsize=10.5, fontweight="bold")
fig.suptitle("Figure 7 — End-Market Diversification: Adding a ~32% Clinical Diagnostics Pillar", fontsize=12.2, fontweight="bold", y=1.01)
finish_fig(fig, "chart_07_end_market_mix_evolution.png", "Waters FY2025 10-K (p. 47) & Analyst Post-BDS End-Market Estimates [ASSUMPTION].")
log_chart("chart_07_end_market_mix_evolution.png", "Figure 7 — End-Market Mix Evolution (FY25A vs. Combined FY27E)", "Customers & End Markets", "FY25 10-K & Estimates")

# ---------------------------------------------------------------------------
# 8. chart_08_segment_operating_margins.png
# ---------------------------------------------------------------------------
segs = ["Biosciences\n(WBD)", "Analytical &\nMaterials (A&MS)", "Advanced\nDiagnostics (ADx)", "Consolidated\nSegment Total"]
q3_m = [36.6, 35.3, 26.4, 32.7]
m9_m = [35.5, 35.0, 23.6, 31.6]
fig, ax = plt.subplots(figsize=(8.8, 4.6))
x = np.arange(len(segs)); w = 0.34
b1 = ax.bar(x - w/2, q3_m, w, label="Q3 2026A Segment Op. Margin", color=NAVY)
b2 = ax.bar(x + w/2, m9_m, w, label="9M 2026A Segment Op. Margin", color=LTBLUE)
for bars in (b1, b2):
    for bar in bars:
        h = bar.get_height()
        ax.text(bar.get_x() + bar.get_width()/2, h + 0.6, f"{h:.1f}%", ha="center", fontsize=8.5, fontweight="bold")
ax.set_xticks(x); ax.set_xticklabels(segs, fontsize=9.5)
ax.set_ylabel("Segment Operating Margin (%)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, 44); ax.yaxis.set_major_formatter(mtick.PercentFormatter())
ax.set_title("Figure 8 — Post-Merger Reportable Segment Profitability (Q3 & 9M 2026A)", fontsize=12.2, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_08_segment_operating_margins.png", "Waters Q3 2026 Form 10-Q Note 13 / Tables 62 & 64 (filed 2026-11-10).")
log_chart("chart_08_segment_operating_margins.png", "Figure 8 — Segment Operating Margin Profile (Q3 & 9M 2026A)", "Segment Profitability", "Q3 2026 10-Q")

# ---------------------------------------------------------------------------
# 9. chart_10_gross_margin_trajectory.png
# ---------------------------------------------------------------------------
gaap_gm = pick(BASE["is_gm"])
# Adj Gross Margin (ex-$333M FY26E inv step-up)
adj_gm = [round((1 - (BASE["is_cogs"][i] - (333.0 if i == 6 else 0.0)) / BASE["rev_total"][i])*100, 1) for i in ANN_IDX]
fig, ax = plt.subplots(figsize=(9.0, 4.8))
x = np.arange(len(ANN_LBL))
ax.plot(x, adj_gm, color=NAVY, marker="o", lw=2.3, label="Adjusted Gross Margin % (Excl. FY26E Inv. Step-Up)")
ax.plot(x, gaap_gm, color=ORANGE, marker="s", lw=2.0, ls="--", label="GAAP Gross Margin % (Incl. $333M FY26E Inv. Step-Up)")
ax.axvline(4.5, color="#595959", ls=":", lw=1.1)
for xi, (ag, gg) in enumerate(zip(adj_gm, gaap_gm)):
    ax.text(xi, ag + 0.65, f"{ag:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    if abs(ag - gg) > 1.0:
        ax.text(xi, gg - 1.4, f"{gg:.1f}%", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
ax.set_xticks(x); ax.set_xticklabels(ANN_LBL)
ax.set_ylabel("Gross Margin (%)", fontsize=10.5, fontweight="bold")
ax.set_ylim(47, 63); ax.yaxis.set_major_formatter(mtick.PercentFormatter())
ax.set_title("Figure 9 — GAAP vs. Adjusted Gross Margin Trajectory (FY2021A–FY2030E)", fontsize=12.2, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.5)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_10_gross_margin_trajectory.png", "Waters 10-Ks, Q3 2026 10-Q, and Analyst Model (`Income Statement` tab) [ASSUMPTION].")
log_chart("chart_10_gross_margin_trajectory.png", "Figure 9 — GAAP vs. Adjusted Gross Margin Trajectory (FY21A–FY30E)", "Profitability", "10-K/10-Q & Income Statement")

# ---------------------------------------------------------------------------
# 10. chart_11_ebit_ebitda_margins.png
# ---------------------------------------------------------------------------
gaap_ebit_m = pick(BASE["is_ebit_m"])
adj_ebit_m = pick(BASE["is_adj_ebit_m"])
adj_ebitda_m = pick(BASE["is_adj_ebitda_m"])
fig, ax = plt.subplots(figsize=(9.0, 4.9))
x = np.arange(len(ANN_LBL))
ax.plot(x, adj_ebitda_m, color=GREEN, marker="^", lw=2.2, label="Adjusted EBITDA Margin % (SBC Expensed)")
ax.plot(x, adj_ebit_m, color=NAVY, marker="o", lw=2.3, label="Adjusted Operating Margin % (SBC Expensed)")
ax.plot(x, gaap_ebit_m, color=ORANGE, marker="s", lw=1.8, ls="--", label="GAAP Operating Margin % (Incl. Purchase Amort. & Step-Up)")
ax.axvline(4.5, color="#595959", ls=":", lw=1.1)
for xi in [0, 4, 5, 6, 9]:
    ax.text(xi, adj_ebitda_m[xi] + 1.0, f"{adj_ebitda_m[xi]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=GREEN)
    ax.text(xi, adj_ebit_m[xi] - 2.3, f"{adj_ebit_m[xi]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=NAVY)
ax.text(5, gaap_ebit_m[5] + 1.1, f"{gaap_ebit_m[5]:.1f}%", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
ax.set_xticks(x); ax.set_xticklabels(ANN_LBL)
ax.set_ylabel("Margin (% of Revenue)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, 42); ax.yaxis.set_major_formatter(mtick.PercentFormatter())
ax.set_title("Figure 10 — GAAP vs. Adjusted Operating & EBITDA Margins (FY2021A–FY2030E)", fontsize=12.2, fontweight="bold", pad=12)
ax.legend(loc="lower left", frameon=True, facecolor="white", fontsize=8.3)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_11_ebit_ebitda_margins.png", "Waters 10-Ks, Q3 2026 Ex-99.1, and Analyst Model (`Income Statement` tab) [ASSUMPTION].")
log_chart("chart_11_ebit_ebitda_margins.png", "Figure 10 — Operating & EBITDA Margin Trajectory (FY21A–FY30E)", "Profitability", "10-K/10-Q & Income Statement")

# ---------------------------------------------------------------------------
# 11. chart_12_free_cash_flow_conversion.png
# ---------------------------------------------------------------------------
cfo = pick(BASE["cf_cfo"])
capex = [abs(v) for v in pick(BASE["cf_capex"])]
fcf = pick(BASE["cf_fcf"])
fcf_m = pick(BASE["cf_fcf_m"])
fig, ax1 = plt.subplots(figsize=(9.0, 5.0))
x = np.arange(len(ANN_LBL)); w = 0.35
ax1.bar(x - w/2, cfo, w, label="Operating Cash Flow (CFO)", color=LTBLUE)
ax1.bar(x + w/2, fcf, w, label="Levered Free Cash Flow (CFO − CapEx)", color=NAVY)
ax1.axvline(4.5, color="#595959", ls="--", lw=1.1)
for xi, fv in zip(x, fcf):
    ax1.text(xi + w/2, fv + 45, f"${fv:,.0f}", ha="center", fontsize=7.5, fontweight="bold", color=NAVY)
ax1.set_xticks(x); ax1.set_xticklabels(ANN_LBL)
ax1.set_ylabel("Cash Flow ($M)", fontsize=10.5, fontweight="bold")
ax1.set_ylim(0, max(cfo)*1.18)
ax2 = ax1.twinx()
ax2.plot(x, fcf_m, color=ORANGE, marker="o", lw=2.0, label="FCF Margin % (Right)")
ax2.set_ylabel("FCF Margin (%)", fontsize=10.5, fontweight="bold", color=ORANGE)
ax2.set_ylim(0, 36); ax2.yaxis.set_major_formatter(mtick.PercentFormatter())
ax1.set_title("Figure 11 — Cash Flow Inflection: CFO, Levered FCF & FCF Margin (FY2021A–FY2030E)", fontsize=12.0, fontweight="bold", pad=12)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.3)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
finish_fig(fig, "chart_12_free_cash_flow_conversion.png", "Waters 10-Ks, Q3 2026 10-Q, and Analyst Model (`Cash Flow Statement` tab) [ASSUMPTION].")
log_chart("chart_12_free_cash_flow_conversion.png", "Figure 11 — CFO, Levered FCF & FCF Margin Trajectory", "Cash Flow Analysis", "10-K/10-Q & Cash Flow Statement")

# ---------------------------------------------------------------------------
# 12. chart_14_scenario_revenue_ebitda.png
# ---------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6))
xp = np.arange(len(PROJ_LBL))
for d, lbl, col, ls in [(BULL, "Bull Case (Case=3)", GREEN, "-"), (BASE, "Base Case (Case=2)", NAVY, "-"), (BEAR, "Bear Case (Case=1)", RED, "--")]:
    ax1.plot(xp, d["rev_total"][6:], marker="o", lw=2.2, color=col, ls=ls, label=lbl)
    ax2.plot(xp, d["is_adj_ebitda"][6:], marker="s", lw=2.2, color=col, ls=ls, label=lbl)
ax1.set_title("Revenue by Scenario ($M)", fontsize=11, fontweight="bold")
ax2.set_title("Adjusted EBITDA by Scenario ($M)", fontsize=11, fontweight="bold")
for ax in (ax1, ax2):
    ax.set_xticks(xp); ax.set_xticklabels(PROJ_LBL)
    ax.yaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
    ax.legend(loc="upper left", frameon=False, fontsize=8.5)
    ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
fig.suptitle("Figure 12 — Bear / Base / Bull Scenario Projections (FY2026E–FY2030E)", fontsize=12.5, fontweight="bold", y=1.01)
finish_fig(fig, "chart_14_scenario_revenue_ebitda.png", "Analyst Model (`Scenarios` tab — Live Case Switch 1=Bear, 2=Base, 3=Bull) [ASSUMPTION].")
log_chart("chart_14_scenario_revenue_ebitda.png", "Figure 12 — Bear / Base / Bull Revenue & EBITDA Scenarios", "Scenario Analysis", "Financial Model (Scenarios)")

# ---------------------------------------------------------------------------
# 13. chart_15_tam_market_opportunity.png
# ---------------------------------------------------------------------------
tam_cats = ["LC/MS &\nAnalytical\nConsumables", "Clinical Micro,\nMolecular & POC\n(ADx)", "Flow Cytometry\n& Multiomics\n(WBD)", "Thermal &\nMaterials\n(MSD)"]
tam_26 = [17.5, 14.5, 6.5, 2.5]
tam_30 = [22.5, 18.2, 8.8, 3.1]
fig, ax = plt.subplots(figsize=(8.8, 4.7))
x = np.arange(len(tam_cats)); w = 0.35
b1 = ax.bar(x - w/2, tam_26, w, label="2026E Global TAM ($41.0B Total)", color=NAVY)
b2 = ax.bar(x + w/2, tam_30, w, label="2030E Global TAM ($52.6B Total)", color=LTBLUE)
for bars in (b1, b2):
    for bar in bars:
        h = bar.get_height()
        ax.text(bar.get_x() + bar.get_width()/2, h + 0.35, f"${h:.1f}B", ha="center", fontsize=8.5, fontweight="bold")
ax.set_xticks(x); ax.set_xticklabels(tam_cats, fontsize=9.2)
ax.set_ylabel("Addressable Market Size ($ Billions)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, 26)
ax.set_title("Figure 13 — Combined $41B+ Total Addressable Market Expansion (2026E vs. 2030E)", fontsize=12.0, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=False, fontsize=9)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_15_tam_market_opportunity.png", "Waters S-4 Registration Statement (2025-12-19), FY25 10-K, and Analyst Market Sizing [ASSUMPTION].")
log_chart("chart_15_tam_market_opportunity.png", "Figure 13 — Combined $41B+ Total Addressable Market Sizing", "Market Opportunity (TAM)", "S-4 & Analyst Sizing")

# ---------------------------------------------------------------------------
# 14. chart_18_peer_margin_benchmarking.png
# ---------------------------------------------------------------------------
peer_list = [
    ("WAT (FY27E)", 57.2, 32.7),
    ("DHR", 59.4, 32.2),
    ("RVTY", 55.9, 30.7),
    ("MTD", 59.2, 29.8),
    ("A", 54.6, 26.2),
    ("TMO", 41.3, 25.6),
    ("ILMN", 67.7, 25.2),
    ("BIO", 52.2, 15.8),
    ("BRKR", 49.1, 15.7),
]
fig, ax = plt.subplots(figsize=(9.0, 4.9))
names = [p[0] for p in peer_list]
gms = [p[1] for p in peer_list]
ems = [p[2] for p in peer_list]
x = np.arange(len(names)); w = 0.36
c_gm = [ORANGE if "WAT" in n else LTBLUE for n in names]
c_em = [RED if "WAT" in n else NAVY for n in names]
ax.bar(x - w/2, gms, w, color=c_gm, label="Gross Margin %")
ax.bar(x + w/2, ems, w, color=c_em, label="EBITDA Margin %")
for xi, em in zip(x, ems):
    ax.text(xi + w/2, em + 0.8, f"{em:.1f}%", ha="center", fontsize=7.8, fontweight="bold")
ax.axhline(25.9, color=GREY, ls="--", lw=1.1, label="Peer Median EBITDA Margin (25.9%)")
ax.set_xticks(x); ax.set_xticklabels(names, rotation=20, ha="right", fontsize=9)
ax.set_ylabel("Margin (%)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, 76); ax.yaxis.set_major_formatter(mtick.PercentFormatter())
ax.set_title("Figure 14 — Life Sciences Tools Peer Profitability Benchmarking (WAT Leads EBITDA Margin)", fontsize=11.8, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.3)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_18_peer_margin_benchmarking.png", "yfinance LTM Peer Data (2026-11-27) & WAT FY2027E Adjusted Model (SBC Expensed) [ASSUMPTION].")
log_chart("chart_18_peer_margin_benchmarking.png", "Figure 14 — Peer Gross & EBITDA Margin Benchmarking", "Competitive Landscape", "yfinance & Comps Tab")

# ---------------------------------------------------------------------------
# 15. chart_23_rd_and_capex_intensity.png
# ---------------------------------------------------------------------------
rd_m = pick(BASE["is_rd"])
rd_pct = [r/rv*100 for r, rv in zip(rd_m, revs)]
cx_pct = [c/rv*100 for c, rv in zip(capex, revs)]
fig, ax1 = plt.subplots(figsize=(9.0, 4.7))
x = np.arange(len(ANN_LBL)); w = 0.36
ax1.bar(x - w/2, rd_m, w, label="R&D Expense ($M)", color=NAVY)
ax1.bar(x + w/2, capex, w, label="CapEx & Software Cap. ($M)", color=LTBLUE)
ax1.set_xticks(x); ax1.set_xticklabels(ANN_LBL)
ax1.set_ylabel("Annual Investment ($M)", fontsize=10.5, fontweight="bold")
ax2 = ax1.twinx()
ax2.plot(x, rd_pct, color=ORANGE, marker="o", lw=2.0, label="R&D % of Revenue (Right)")
ax2.plot(x, cx_pct, color=GREEN, marker="s", lw=1.8, ls="--", label="CapEx % of Revenue (Right)")
ax2.set_ylabel("% of Consolidated Revenue", fontsize=10.5, fontweight="bold")
ax2.set_ylim(0, 10.5); ax2.yaxis.set_major_formatter(mtick.PercentFormatter())
ax1.set_title("Figure 15 — Sustained Innovation & Low Capital Intensity: R&D and CapEx (FY2021A–FY2030E)", fontsize=11.8, fontweight="bold", pad=12)
h1, l1 = ax1.get_legend_handles_labels(); h2, l2 = ax2.get_legend_handles_labels()
ax1.legend(h1+h2, l1+l2, loc="upper left", frameon=True, facecolor="white", fontsize=8.2)
ax1.spines["top"].set_visible(False); ax2.spines["top"].set_visible(False)
finish_fig(fig, "chart_23_rd_and_capex_intensity.png", "Waters 10-Ks, Q3 2026 10-Q, and Analyst Model (`Income Statement` & `Cash Flow Statement`) [ASSUMPTION].")
log_chart("chart_23_rd_and_capex_intensity.png", "Figure 15 — R&D Expense & CapEx Intensity (FY21A–FY30E)", "Capital Allocation & Innovation", "10-K/10-Q & Financial Model")

# ---------------------------------------------------------------------------
# 16. chart_25_working_capital_dio_dso.png
# ---------------------------------------------------------------------------
# Include Q3 2026A (idx 5) to show exact 160d DIO post-BDS spike!
wc_idx = [2, 3, 4, 5, 6, 7, 8, 9, 10]
wc_lbl = ["FY23A", "FY24A", "FY25A", "Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
dio_vals = [BASE["bs_dio"][i] for i in wc_idx]
dso_vals = [BASE["bs_dso"][i] for i in wc_idx]
fig, ax = plt.subplots(figsize=(8.8, 4.6))
x = np.arange(len(wc_lbl))
ax.plot(x, dio_vals, color=NAVY, marker="o", lw=2.3, label="Days Inventory Outstanding (DIO, Adj. COGS)")
ax.plot(x, dso_vals, color=ORANGE, marker="s", lw=2.0, label="Days Sales Outstanding (DSO)")
ax.axvline(3.5, color="#595959", ls="--", lw=1.1)
for xi, (di, ds) in enumerate(zip(dio_vals, dso_vals)):
    ax.text(xi, di + 4, f"{di:.0f}d", ha="center", fontsize=8, fontweight="bold", color=NAVY)
    ax.text(xi, ds - 9, f"{ds:.0f}d", ha="center", fontsize=8, fontweight="bold", color=ORANGE)
ax.set_xticks(x); ax.set_xticklabels(wc_lbl)
ax.set_ylabel("Days", fontsize=10.5, fontweight="bold")
ax.set_ylim(50, 195)
ax.set_title("Figure 16 — Post-BDS Working Capital Normalization: DIO & DSO Trajectory", fontsize=12.0, fontweight="bold", pad=12)
ax.legend(loc="upper right", frameon=True, facecolor="white", fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_25_working_capital_dio_dso.png", "Waters 10-Ks, Q3 2026 10-Q & Call, and Analyst Model (`Balance Sheet` tab) [ASSUMPTION].")
log_chart("chart_25_working_capital_dio_dso.png", "Figure 16 — Working Capital Cycle Normalization (DIO & DSO)", "Balance Sheet & Cash Flow", "Q3 2026 10-Q & Balance Sheet")

# ---------------------------------------------------------------------------
# 17. chart_26_debt_maturity_and_deleveraging.png
# ---------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.6))
# Left: Q3 2026 Note 6 Debt Maturity Ladder ($M)
mat_yrs = ["2027\n(4.32%)", "2028\n(TL+P)", "2029\n(4.40%/M)", "2030\n(RCF+Q)", "2031\n(4.66%/O)", "2033\n(4.95%)", "2036\n(5.25%)"]
mat_amt = [650, 475, 900, 550, 1150, 750, 750]  # Note 6 Senior Notes + Legacy Notes + TL + RCF (~$5.2B face / $5.13B net of unamort costs)
ax1.bar(np.arange(len(mat_yrs)), mat_amt, color=NAVY, width=0.58)
for xi, v in enumerate(mat_amt):
    ax1.text(xi, v + 25, f"${v}", ha="center", fontsize=7.8, fontweight="bold")
ax1.set_xticks(np.arange(len(mat_yrs))); ax1.set_xticklabels(mat_yrs, fontsize=7.5)
ax1.set_ylabel("Principal Maturing ($M)", fontsize=9.5, fontweight="bold")
ax1.set_title("Q3 2026 Debt Maturity Profile ($M)", fontsize=10.5, fontweight="bold")
ax1.set_ylim(0, 1350)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

# Right: Net Debt / Adjusted EBITDA Deleveraging Path (Q3 26A -> FY30E)
lev_lbl = ["Q3 26A", "FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]
lev_vals = [2.20, 1.87, 0.95, 0.26, -0.29, -0.77]
cols_l = [ORANGE if v > 1.5 else (BLUE if v > 0 else GREEN) for v in lev_vals]
ax2.bar(np.arange(len(lev_lbl)), lev_vals, color=cols_l, width=0.55)
ax2.axhline(0, color="#333333", lw=1.0)
for xi, v in enumerate(lev_vals):
    ax2.text(xi, v + (0.08 if v >= 0 else -0.18), f"{v:.2f}x", ha="center", fontsize=8.2, fontweight="bold")
ax2.set_xticks(np.arange(len(lev_lbl))); ax2.set_xticklabels(lev_lbl, fontsize=8.5)
ax2.set_ylabel("Net Debt / Adjusted EBITDA (x)", fontsize=9.5, fontweight="bold")
ax2.set_title("Rapid Post-BDS Deleveraging Path", fontsize=10.5, fontweight="bold")
ax2.set_ylim(-1.1, 2.65)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 17 — Staggered Investment-Grade Debt Maturity Ladder & Rapid Deleveraging", fontsize=12.0, fontweight="bold", y=1.01)
finish_fig(fig, "chart_26_debt_maturity_and_deleveraging.png", "Waters Q3 2026 10-Q Note 6, FY25 10-K Note 8, and Analyst Model (`Balance Sheet` tab) [ASSUMPTION].")
log_chart("chart_26_debt_maturity_and_deleveraging.png", "Figure 17 — Debt Maturity Schedule & Deleveraging Trajectory", "Balance Sheet & Credit", "Q3 10-Q Note 6 & Balance Sheet")

# ---------------------------------------------------------------------------
# 18. chart_28_dcf_sensitivity_heatmap.png (CORE PRIORITY ⭐ — FLOAT-SAFE!)
# ---------------------------------------------------------------------------
w_axis = BASE["dcf"]["sens_pgr_wacc"]
g_axis = BASE["dcf"]["sens_pgr_g"]
grid_pgr = np.array(BASE["dcf"]["sens_pgr_grid"], dtype=float)
df_hm = pd.DataFrame(grid_pgr, index=[f"{w:.2f}%" for w in w_axis], columns=[f"{g:.2f}%" for g in g_axis])

fig, ax = plt.subplots(figsize=(7.8, 5.2))
sns.heatmap(df_hm, annot=True, fmt=".2f", cmap="RdYlGn", center=258.83,
            cbar_kws={"label": "Implied Share Price ($/share)"}, linewidths=0.7, linecolor="white", ax=ax,
            annot_kws={"size": 9.5, "weight": "bold"})
# Highlight center cell (2,2)
ax.add_patch(plt.Rectangle((2, 2), 1, 1, fill=False, edgecolor=NAVY, lw=2.8))
ax.set_xlabel("Perpetuity Terminal Growth Rate (g)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("WACC (Gross-Cap E + D + P)", fontsize=10.5, fontweight="bold")
ax.set_title("Figure 18 — DCF Sensitivity Matrix: Perpetuity Growth ($/share, EOY t = 5.0)", fontsize=12.0, fontweight="bold", pad=12)
plt.yticks(rotation=0)
finish_fig(fig, "chart_28_dcf_sensitivity_heatmap.png", "Analyst Model (`DCF` tab, Live SUMPRODUCT Sensitivity Grid; Base Center = $258.83) [ASSUMPTION].")
log_chart("chart_28_dcf_sensitivity_heatmap.png", "Figure 18 — DCF 2-Way Sensitivity Heatmap (WACC × Terminal g)", "Valuation Analysis ⭐", "Financial Model (DCF Tab)")

# ---------------------------------------------------------------------------
# 19. chart_29_dcf_value_bridge_waterfall.png
# ---------------------------------------------------------------------------
# Clean Enterprise-to-Equity Waterfall for DCF Exit Multiple ($455.41) vs Perpetuity Growth ($258.83)
fig, ax = plt.subplots(figsize=(9.0, 4.9))
steps = ["PV of Explicit\nUFCF (FY26–30E)", "PV of Terminal\nValue (21.5x EOY)", "Implied Enterprise\nValue (EV)", "Less: Gross\nDebt (Q3 26)", "Plus: Cash &\nEquiv. (Q3 26)", "Implied Equity\nValue ($455.41/sh)"]
vals = [6.982, 42.622, 49.604, -5.133, 0.593, 45.064]
bottoms = [0, 6.982, 0, 49.604 - 5.133, 44.471, 0]
heights = [6.982, 42.622, 49.604, 5.133, 0.593, 45.064]
cols_wf = [BLUE, LTBLUE, NAVY, RED, GREEN, NAVY]
x = np.arange(len(steps))
ax.bar(x, heights, bottom=bottoms, color=cols_wf, width=0.55, edgecolor="white")
for xi, (v, b_v, h_v) in enumerate(zip(vals, bottoms, heights)):
    lbl = f"${v:,.2f}B" if v >= 0 else f"-${abs(v):,.2f}B"
    ax.text(xi, b_v + h_v + 1.0, lbl, ha="center", fontsize=8.5, fontweight="bold", color="#222222")
ax.set_xticks(x); ax.set_xticklabels(steps, fontsize=8.5)
ax.set_ylabel("Value ($ Billions)", fontsize=10.5, fontweight="bold")
ax.set_ylim(0, 56)
ax.set_title("Figure 19 — DCF Enterprise-to-Equity Value Bridge (Exit Multiple Method: $455.41/sh)", fontsize=12.0, fontweight="bold", pad=12)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_29_dcf_value_bridge_waterfall.png", "Analyst Model (`DCF` tab; 98.931M TSM Diluted Shares; PGR Equity Value = $25.62B / $258.83/sh) [ASSUMPTION].")
log_chart("chart_29_dcf_value_bridge_waterfall.png", "Figure 19 — DCF Enterprise-to-Equity Value Bridge Waterfall", "Valuation Analysis", "Financial Model (DCF Tab)")

# ---------------------------------------------------------------------------
# 20. chart_30_comps_growth_vs_multiple.png
# ---------------------------------------------------------------------------
peers_sc = [
    ("A", 26.2, 26.6), ("TMO", 25.6, 23.8), ("DHR", 32.2, 22.2), ("MTD", 29.8, 28.3),
    ("BRKR", 15.7, 18.8), ("RVTY", 30.7, 21.1), ("BIO", 15.8, 18.5), ("ILMN", 25.2, 28.1),
]
fig, ax = plt.subplots(figsize=(8.6, 4.9))
px_x = [p[1] for p in peers_sc]; px_y = [p[2] for p in peers_sc]
ax.scatter(px_x, px_y, s=95, color=NAVY, alpha=0.85, label="Life Sciences Tools Peers (LTM)")
for tk, mx, my in peers_sc:
    off = (0.45, 0.35) if tk not in ("RVTY", "BIO") else (0.45, -0.75)
    ax.annotate(tk, (mx, my), xytext=(mx + off[0], my + off[1]), fontsize=9, fontweight="bold", color=NAVY)
# Highlight WAT FY27E
ax.scatter([32.7], [21.1], s=150, color=RED, marker="D", zorder=5, label="Waters Corp. (WAT FY27E: 32.7% Mgn, 21.1x)")
ax.annotate("WAT (FY27E)", (32.7, 21.1), xytext=(30.2, 19.3), fontsize=9.5, fontweight="bold", color=RED,
            arrowprops=dict(arrowstyle="->", color=RED, lw=1.1))
# Regression trendline
z = np.polyfit(px_x, px_y, 1); p_fn = np.poly1d(z)
x_line = np.linspace(14, 34, 50)
ax.plot(x_line, p_fn(x_line), color=GREY, ls="--", lw=1.2, alpha=0.75, label="Peer Trendline (Margin vs. Multiple)")
ax.set_xlabel("EBITDA Margin (%)", fontsize=10.5, fontweight="bold")
ax.set_ylabel("EV / EBITDA Multiple (x)", fontsize=10.5, fontweight="bold")
ax.set_xlim(13, 36); ax.set_ylim(16, 31)
ax.set_title("Figure 20 — Relative Valuation Regression: EBITDA Margin vs. EV/EBITDA Multiple", fontsize=12.0, fontweight="bold", pad=12)
ax.legend(loc="upper left", frameon=True, facecolor="white", fontsize=8.5)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False)
finish_fig(fig, "chart_30_comps_growth_vs_multiple.png", "yfinance Peer Data (2026-11-27) & Analyst Model (`Comparable Companies` tab) [ASSUMPTION].")
log_chart("chart_30_comps_growth_vs_multiple.png", "Figure 20 — Peer Regression: EBITDA Margin vs. EV/EBITDA", "Comparable Companies", "yfinance & Comps Tab")

# ---------------------------------------------------------------------------
# 21. chart_31_peer_valuation_multiples.png
# ---------------------------------------------------------------------------
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.4, 4.7))
all_tks = ["MTD", "ILMN", "A", "TMO", "DHR", "WAT\n(FY27E)", "RVTY", "BRKR", "BIO"]
ev_ebs = [28.3, 28.1, 26.6, 23.8, 22.2, 21.1, 21.1, 18.8, 18.5]
cols_1 = [ORANGE if "WAT" in t else NAVY for t in all_tks]
ax1.barh(all_tks[::-1], ev_ebs[::-1], color=cols_1[::-1], height=0.62)
ax1.axvline(23.0, color=RED, ls="--", lw=1.3, label="Peer Median: 23.0x")
for i, v in enumerate(ev_ebs[::-1]):
    ax1.text(v + 0.4, i, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold")
ax1.set_xlim(0, 33); ax1.set_xlabel("EV / EBITDA (x)", fontsize=9.5, fontweight="bold")
ax1.set_title("EV / EBITDA Comparison", fontsize=10.5, fontweight="bold")
ax1.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8)
ax1.spines["top"].set_visible(False); ax1.spines["right"].set_visible(False)

pe_tks = ["BIO", "ILMN", "MTD", "WAT\n(FY27E)", "RVTY", "TMO", "DHR", "A", "BRKR"]
pes = [36.5, 33.3, 31.6, 28.2, 25.4, 24.6, 24.6, 23.8, 23.6]
cols_2 = [ORANGE if "WAT" in t else BLUE for t in pe_tks]
ax2.barh(pe_tks[::-1], pes[::-1], color=cols_2[::-1], height=0.62)
ax2.axvline(25.0, color=RED, ls="--", lw=1.3, label="Peer Median: 25.0x")
for i, v in enumerate(pes[::-1]):
    ax2.text(v + 0.5, i, f"{v:.1f}x", va="center", fontsize=8, fontweight="bold")
ax2.set_xlim(0, 42); ax2.set_xlabel("Forward P/E (x)", fontsize=9.5, fontweight="bold")
ax2.set_title("Forward P/E Comparison", fontsize=10.5, fontweight="bold")
ax2.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8)
ax2.spines["top"].set_visible(False); ax2.spines["right"].set_visible(False)
fig.suptitle("Figure 21 — Life Sciences Tools Trading Multiples Benchmarking (as of 2026-11-27)", fontsize=12.0, fontweight="bold", y=1.01)
finish_fig(fig, "chart_31_peer_valuation_multiples.png", "yfinance Market Close 2026-11-27 & Analyst Model (`Comparable Companies` tab) [ASSUMPTION].")
log_chart("chart_31_peer_valuation_multiples.png", "Figure 21 — Peer EV/EBITDA & Forward P/E Multiples Comparison", "Comparable Companies", "yfinance & Comps Tab")

# ---------------------------------------------------------------------------
# 22. chart_32_valuation_football_field.png (CORE PRIORITY ⭐)
# ---------------------------------------------------------------------------
ff_methods = [
    "52-Week Trading Range\n(Market Reference)",
    "Bear / Base / Bull\nScenario Range",
    "Trading Comps:\nFY27E Adj. P/E (20% wt)",
    "Trading Comps:\nFY27E EV/EBITDA (30% wt)",
    "DCF: Exit Multiple\n21.5x FY30E (30% wt)",
    "DCF: Perpetuity Growth\ng=2.75%, WACC=9.46% (20% wt)",
]
ff_lows = [282.77, 282.00, 359.15, 397.42, 415.32, 221.89]
ff_highs = [483.33, 558.00, 506.08, 565.16, 497.17, 308.62]
ff_bases = [460.88, 425.00, 440.78, 493.27, 455.41, 258.83]
ff_cols = [LTGREY, GOLD, LTBLUE, BLUE, NAVY, TEAL]

fig, ax = plt.subplots(figsize=(9.2, 5.2))
y = np.arange(len(ff_methods))
for i, (lo, hi, bs, col) in enumerate(zip(ff_lows, ff_highs, ff_bases, ff_cols)):
    ax.barh(i, hi - lo, left=lo, height=0.52, color=col, alpha=0.84, edgecolor="white")
    ax.scatter([bs], [i], color="white", edgecolor="#111111", s=45, zorder=5)
    ax.text(lo - 7, i, f"${lo:.0f}", va="center", ha="right", fontsize=8.8, fontweight="bold")
    ax.text(hi + 7, i, f"${hi:.0f}", va="center", ha="left", fontsize=8.8, fontweight="bold")

ax.axvline(460.88, color=RED, ls="--", lw=1.8, label="Current Price (11/27/26): $460.88")
ax.axvline(425.00, color="#111111", ls="-", lw=2.0, label="12M Target Price (Hold): $425.00 (-7.8%)")
ax.set_xlim(170, 625)
ax.set_yticks(y); ax.set_yticklabels(ff_methods, fontsize=9.0, fontweight="bold")
ax.set_xlabel("Implied Share Price ($/share)", fontsize=10.5, fontweight="bold")
ax.xaxis.set_major_formatter(mtick.StrMethodFormatter("${x:,.0f}"))
ax.set_title("Figure 22 — Waters Corporation (WAT) Valuation Football Field", fontsize=12.5, fontweight="bold", pad=12)
ax.legend(loc="lower right", frameon=True, facecolor="white", fontsize=8.8)
ax.spines["top"].set_visible(False); ax.spines["right"].set_visible(False); ax.spines["left"].set_visible(False)
ax.grid(axis="x", alpha=0.35, ls="--")
finish_fig(fig, "chart_32_valuation_football_field.png", "Analyst Model (`Valuation Summary` tab; white dots = Base midpoint per method; 2026-11-27 close) [ASSUMPTION].")
log_chart("chart_32_valuation_football_field.png", "Figure 22 — Valuation Football Field (All Methodologies)", "Valuation Summary ⭐", "Financial Model (Valuation Summary)")

# Verify every generated PNG with Pillow and write chart_index.txt
lines = [
    "WATERS CORPORATION (NYSE: WAT) — CHART INDEX",
    "Report Date: 2026-11-30 | Market Close: 2026-11-27 | Resolution: 300 DPI",
    f"Total Charts Generated: {len(chart_log)}",
    "=" * 78,
    "",
]
for idx, (fname, title, sec, src) in enumerate(chart_log, start=1):
    fpath = OUT_DIR / fname
    with Image.open(fpath) as im:
        w_px, h_px = im.size
    sz_kb = fpath.stat().st_size / 1024.0
    assert sz_kb > 30, f"Chart too small: {fname} ({sz_kb:.1f} KB)"
    lines.append(f"{idx:02d}. {fname}")
    lines.append(f"    Title:   {title}")
    lines.append(f"    Section: {sec}")
    lines.append(f"    Source:  {src}")
    lines.append(f"    Image:   {w_px}x{h_px} px ({sz_kb:.1f} KB, 300 DPI)")
    lines.append("")

lines += [
    "=" * 78,
    "OMITTED CATALOG CHARTS (NO-FABRICATION DISCLOSURE):",
    "- Customer cohort / net dollar retention charts (chart_19/20): Not applicable / not disclosed in SEC filings for an analytical instrumentation & diagnostics manufacturer.",
    "- Private funding history: Not applicable (public NYSE issuer since 1995).",
    "- Precedent M&A multiples scatter: Omitted because M&A is assigned 0% weight (Waters is a post-merger integrator, not a takeout target).",
]
(OUT_DIR / "chart_index.txt").write_text("\n".join(lines), encoding="utf-8")
print(f"Generated and verified {len(chart_log)} 300-DPI charts + chart_index.txt successfully!")
