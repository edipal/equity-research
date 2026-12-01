# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

**VALUATION ANALYSIS: Take-Two Interactive Software, Inc. (NASDAQ: TTWO)**
**Date:** November 30, 2026 (Market Close: November 27, 2026)
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]
**Source Model:** `research/companies/TTWO/models/TTWO_Financial_Model_2026-11-30.xlsx` (1,471 live formulas; `recalc_xlsx.py` & `validate_dcf.py` PASS)

---

## 1. Executive Valuation Summary & Rating

We initiate coverage on **Take-Two Interactive Software, Inc. (`NASDAQ: TTWO`)** with a **`HOLD`** rating and a **12-month Price Target of `$212.00`** (unrounded blended value: `$212.14`), representing **`-7.9%` implied downside** from the November 27, 2026 closing price of **`$230.22`** (within our standardized `-10.0%` to `+15.0%` `HOLD` band; `BUY >= +15.0%`, `SELL <= -10.0%`).

| Headline Metric | Value | Source / Basis |
|---|---:|---|
| **Investment Rating** | **HOLD** | Standardized scale: Buy >= +15%, Hold -10% to +15%, Sell <= -10% |
| **Current Share Price (2026-11-27)** | **$230.22** | NASDAQ close (Yahoo Finance); 52-Week Range: **$183.86 – $265.94** |
| **12-Month Price Target** | **$212.00** | Unrounded: `$212.14` (50% DCF Perp / 25% DCF Exit / 25% Trading Comps) |
| **Implied 12-Month Return** | **-7.9%** | `($212.00 / $230.22) - 1 = -7.91%` |
| **Fully Diluted Shares (TSM)** | **192.0M** | 187.213M basic (Q2 FY27 10-Q) + 4.787M TSM RSUs (Q3 FY27 guidance) |
| **Market Capitalization (Diluted)** | **$44,202.2M** | `$230.22 × 192.0M` diluted shares (`$44.2B`) |
| **Total Gross Debt (Carrying)** | **$2,519.8M** | Q2 FY27 10-Q (`$629.2M` ST + `$1,890.6M` LT; excl. `$391.6M` ASC 842 leases) |
| **Less: Unrestricted Cash & ST Inv.** | **($1,673.6M)** | Q2 FY27 10-Q (`$1,149.4M` cash + `$524.2M` ST investments; excl. `$83.0M` restricted) |
| **Less: Non-Operating Equity Inv.** | **($27.9M)** | Q2 FY27 10-Q Note 4 (`$24.0M` private equity + `$3.9M` mutual funds) |
| **Current Enterprise Value (EV)** | **$45,020.5M** | `$44,202.2M + $2,519.8M - $1,673.6M - $27.9M` (`$45.0B`) |
| **WACC / Base Terminal Growth (`g`)** | **9.42% / 3.00%** | Gross-debt WACC (`Rf 4.94%`, `Beta 0.95`, `ERP 5.00%`); Base `g = 3.00%` |
| **Probability-Weighted Expected Value** | **$220.59** | 20% Bear (`$108.25`) / 55% Base (`$212.14`) / 25% Bull (`$329.04`) |

### The Core Valuation Call: Historic *GTA VI* Execution Is Already Priced In at $230.22

Our `HOLD` rating is deliberately **contrarian to Wall Street consensus** (`$285.48` mean target across 29 analysts, Yahoo Finance as of November 27, 2026) — yet **decisively bullish on Take-Two's near-term operating trajectory**. Following Rockstar Games' November 19, 2026 launch of *Grand Theft Auto VI* and November 20 Form 8-K disclosing **$3.79 billion in Day-One worldwide retail sales** and **32.5 million pre-release units** (99 Metacritic), our Base Case projects **FY2027E Net Bookings of `$11,049.9M`** (+64.4% YoY) and **GAAP Net Revenue of `$9,549.9M`** (+43.5% YoY) — sitting **+$2.95 billion** and **+$1.47 billion** above management's stale November 9 pre-launch guidance (`$8.0B–$8.2B` Net Bookings / `$7.98B–$8.18B` GAAP revenue) `[ASSUMPTION]`.

Despite this impending Q3 FY2027 beat-and-raise, three institutional valuation guardrails prevent us from chasing `TTWO` at `$230.22` (`$45.0B` EV):
1. **Strict Stock-Based Compensation (SBC) Expense Discipline:** Wall Street's "Adjusted EBITDA" multiples routinely add back **`$462M–$485M/yr` of SBC**. Treating SBC strictly as a real economic expense in GAAP EBIT and Unlevered Free Cash Flow (`UFCF`) reduces intrinsic equity value by ~$32/share relative to SBC-adjusted frameworks.
2. **No Peak-Year Terminal Extrapolation & Realistic Mobile UA Economics:** We refuse to extrapolate Year-1 *GTA VI* launch cash flows (`$3,244.6M` FY27E UFCF, boosted by `+$1,500M` deferred revenue build) into perpetuity. Our model explicitly captures the **FY2029E post-launch normalization** (`-4.4%` GAAP revenue dip), ongoing **Zynga mobile performance-marketing UA spend** (`~19.5%–21.5%` consolidated S&M), and **Rockstar internal profit-sharing royalties**, arriving at a sustainable mid-cycle **FY2031E GAAP EBIT margin of `27.6%`** (`$3,369.3M` EBIT; `$3,659.3M` GAAP-basis EBITDA; `$2,731.6M` normalized UFCF) `[ASSUMPTION]`.
3. **Elevated Risk-Free Rate (`4.94%` 10Y Treasury):** Discounting normalized cash flows at a live **`9.42%` WACC** yields a Base Perpetuity DCF of **`$201.01/sh`** (`-12.7%`), partially offset by our Exit Multiple DCF (**`$249.22/sh`** at `16.5x` FY31E GAAP EBITDA) and Trading Comps (**`$197.31/sh`** at `15.5x` Blended FY27E–FY28E EBITDA), converging on our **`$212.00` Target (`-7.9%`, `HOLD`)**.

---

## 2. Financial Projections Summary (Base Case, FY2024A–FY2031E)

*GAAP vs. Non-GAAP Reconciliation Notice:* All Income Statement lines below follow **US GAAP** (matching FY2025/FY2026 Form 10-K and Q2 FY2027 Form 10-Q). **GAAP-Basis EBITDA** is defined consistently with Take-Two's Non-GAAP EBITDA framework (GAAP Operating Income + Fixed Asset Depreciation + Acquired Intangibles Amortization + Goodwill Impairment), **keeping Stock-Based Compensation strictly expensed** and keeping recurring Software Development Amortization inside COGS.

| Metric ($M, except EPS & %) | FY2024A | FY2025A | FY2026A | LTM Q2 FY27 | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| **Net Bookings (Cash KPI)** | **$5,333.0** | **$5,648.0** | **$6,721.0** | **$6,324.6** | **$11,049.9** | **$10,850.2** | **$10,701.0** | **$11,603.3** | **$12,247.8** |
| **Total GAAP Net Revenue** | **$5,349.6** | **$5,633.6** | **$6,656.4** | **$6,409.7** | **$9,549.9** | **$11,450.2** | **$10,951.0** | **$11,553.3** | **$12,197.8** |
| YoY Revenue Growth (%) | 0.0% | +5.3% | +18.2% | -3.7% | +43.5% | +19.9% | -4.4% | +5.5% | +5.6% |
| GAAP Gross Profit | $2,241.8 | $3,062.2 | $3,809.7 | $3,627.1 | $5,444.5 | $7,384.5 | $7,359.3 | $7,946.1 | $8,483.5 |
| GAAP Gross Margin (%) | 41.9% | 54.4% | 57.2% | 56.6% | 57.0% | 64.5% | 67.2% | 68.8% | 69.5% |
| **GAAP Operating Income (EBIT)** | **($3,590.6)** | **($4,391.1)** | **($104.2)** | **($180.8)** | **$1,035.6** | **$2,625.2** | **$2,649.4** | **$3,042.0** | **$3,369.3** |
| GAAP EBIT Margin (%) | -67.1% | -77.9% | -1.6% | -2.8% | 10.8% | 22.9% | 24.2% | 26.3% | 27.6% |
| **GAAP-Basis EBITDA (SBC Exp.)** | **$305.9** | **$230.6** | **$787.9** | **$680.7** | **$1,833.6** | **$3,160.2** | **$3,044.4** | **$3,362.0** | **$3,659.3** |
| GAAP-Basis EBITDA Margin (%) | 5.7% | 4.1% | 11.8% | 10.6% | 19.2% | 27.6% | 27.8% | 29.1% | 30.0% |
| *Memo: SBC (Expensed in EBIT)* | *$335.6* | *$324.0* | *$305.3* | *$344.7* | *$462.0* | *$480.0* | *$460.0* | *$470.0* | *$485.0* |
| **GAAP Net Income / (Loss)** | **($3,744.2)** | **($4,478.9)** | **($298.2)** | **($240.5)** | **$818.4** | **$2,244.3** | **$2,289.8** | **$2,632.8** | **$2,968.6** |
| **GAAP Diluted EPS ($)** | **($22.01)** | **($25.58)** | **($1.62)** | **($1.29)** | **$4.32** | **$11.66** | **$11.86** | **$13.68** | **$15.50** |
| Cash from Operations (CFO) | ($16.1) | ($45.2) | $624.3 | $367.1 | $3,966.2 | $2,916.3 | $2,884.8 | $3,435.6 | $3,767.4 |
| Less: Capital Expenditures | ($141.7) | ($169.4) | ($162.8) | ($269.1) | ($290.3) | ($263.4) | ($240.9) | ($242.6) | ($244.0) |
| **Levered Free Cash Flow (LFCF)** | **($157.8)** | **($214.6)** | **$461.5** | **$98.0** | **$3,675.8** | **$2,653.0** | **$2,643.9** | **$3,193.0** | **$3,523.4** |
| Net Debt / (Net Cash) | $2,306.9 | $2,195.6 | $528.7 | $846.2 | ($3,197.1) | ($5,500.1) | ($7,444.0) | ($9,837.0) | ($12,460.4) |
| Capitalized Software Dev (BS) | $1,534.8 | $1,973.4 | $2,346.3 | $2,577.3 | $1,920.3 | $1,695.6 | $1,697.1 | $1,744.6 | $1,781.7 |
| Current Deferred Revenue (BS) | $1,059.5 | $1,083.5 | $1,159.9 | $1,017.1 | $2,659.9 | $2,059.9 | $1,809.9 | $1,859.9 | $1,909.9 |

*Source: Historicals per Take-Two FY2025/FY2026 Form 10-K & Q2 FY2027 Form 10-Q; FY2027E–FY2031E internal draft projections `[ASSUMPTION]` from `TTWO_Financial_Model_2026-11-30.xlsx`.*

---

## 3. Discounted Cash Flow (DCF) Valuation

### A. WACC Build (Gross Capitalization `E + D + P`)

We compute WACC strictly on **gross capitalization** (`E + D + P = $44,202.2M + $2,519.8M + $0.0M = $46,722.0M`), excluding ASC 842 operating lease liabilities (`$391.6M`) because operating lease rent is fully expensed in UFCF:
- **Risk-Free Rate (`Rf`):** **`4.94%`** — Live 10-Year U.S. Treasury yield (`^TNX`, `4.936%` close on 2026-11-27).
- **Equity Beta:** **`0.95`** — Blume-adjusted (`0.67 × 0.918 + 0.33 × 1.00`) from Yahoo Finance 5-year monthly raw beta of `0.918` `[ASSUMPTION]`.
- **Equity Risk Premium (`ERP`):** **`5.00%`** — Institutional U.S. implied market risk premium `[ASSUMPTION]`.
- **Cost of Equity (`Ke`):** `4.94% + (0.95 × 5.00%)` = **`9.69%`**.
- **Pre-Tax Cost of Debt (`Kd`):** **`6.10%`** — 10Y UST (`4.94%`) + ~116 bps BBB-/Baa3 investment-grade credit spread (vs. 4.61% embedded weighted average Senior Notes coupon per Q2 FY27 10-Q) `[ASSUMPTION]`.
- **Marginal Tax Rate:** **`24.0%`** (21% US Federal + 3% blended state) → **After-Tax `Kd = 4.64%`** (`4.636%`).
- **Gross-Cap Weights:** Equity `94.61%` (`$44,202.2M`), Debt `5.39%` (`$2,519.8M`), Preferred `0.00%` (Sum = `100.00%`).
- **Weighted Average Cost of Capital (`WACC`):** `(94.61% × 9.69%) + (5.39% × 4.64%)` = **`9.42%`**.

### B. Unlevered Free Cash Flow (UFCF) & Discounting

Explicit annual UFCFs (`FY2027E–FY2031E`) are discounted using the **mid-year convention** (`t = 0.5, 1.5, 2.5, 3.5, 4.5`). **Perpetuity Growth Terminal Value** (`g = 3.00%` Base Case, `<= 3.5%` long-term nominal GDP cap) is discounted consistently at **mid-year `N - 0.5 = 4.5`**, while **Exit Multiple Terminal Value** (`16.5x` FY31E GAAP EBITDA) is discounted strictly at **end-of-year `N = 5.0`**.

| DCF UFCF Build ($M) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5Y Total |
|---|---:|---:|---:|---:|---:|---:|
| GAAP Operating Income (EBIT — SBC Expensed) | $1,035.6 | $2,625.2 | $2,649.4 | $3,042.0 | $3,369.3 | $12,721.5 |
| Less: Cash Taxes on EBIT (18% → 21% ETR) | ($186.4) | ($472.5) | ($529.9) | ($638.8) | ($707.6) | ($2,535.2) |
| **NOPAT** | **$849.2** | **$2,152.7** | **$2,119.5** | **$2,403.2** | **$2,661.7** | **$10,186.3** |
| Plus: Fixed Asset Depreciation | $175.0 | $195.0 | $205.0 | $215.0 | $225.0 | $1,015.0 |
| Plus: Amortization of Acquired Intangibles | $623.0 | $340.0 | $190.0 | $105.0 | $65.0 | $1,323.0 |
| Plus: Software Development Amortization | $1,146.0 | $984.7 | $788.5 | $762.5 | $792.9 | $4,474.6 |
| Less: Cash Capitalized Software Dev Spend | ($720.0) | ($760.0) | ($790.0) | ($810.0) | ($830.0) | ($3,910.0) |
| Less: Capital Expenditures (Fixed Assets) | ($290.3) | ($263.4) | ($240.9) | ($242.6) | ($244.0) | ($1,281.2) |
| Plus/(Less): Change in NWC & Deferred Revenue | $1,461.8 | ($567.6) | ($258.4) | $60.2 | $61.0 | $756.9 |
| **Unlevered Free Cash Flow (UFCF)** | **$3,244.6** | **$2,081.4** | **$2,013.6** | **$2,493.3** | **$2,731.6** | **$12,564.5** |
| Mid-Year Discount Period (`t - 0.5`) | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 | — |
| Discount Factor (`WACC = 9.42%`) | 0.9560 | 0.8737 | 0.7985 | 0.7298 | 0.6670 | — |
| **Present Value of Explicit UFCF** | **$3,101.8** | **$1,818.5** | **$1,607.9** | **$1,819.6** | **$1,821.9** | **$10,169.8** |

### C. Terminal Value, Equity Bridge & Diagnostic Disclosure

| Enterprise-to-Equity Valuation Bridge ($M, except per-share) | Perpetuity Method (Primary, `g = 3.00%`) | Exit Multiple Method (Cross-Check, `16.5x`) |
|---|---:|---:|
| Sum of PV of Explicit UFCFs (`FY27E–FY31E`) | $10,169.8 | $10,169.8 |
| Undiscounted Terminal Value | $43,842.9 | $60,379.1 |
| Discount Period (`Mid-Year 4.5` vs. `Strict EOY 5.0`) | 4.5 yrs | 5.0 yrs |
| **Present Value of Terminal Value (`PV of TV`)** | **$29,242.2** | **$38,499.4** |
| **Implied Enterprise Value (`EV`)** | **$39,411.9** | **$48,669.2** |
| *Diagnostic: Terminal Value % of Enterprise Value* | *74.2%* | *79.1%* |
| Less: Total Gross Debt (Carrying, Q2 FY27 10-Q) | ($2,519.8) | ($2,519.8) |
| Less: Preferred Stock & Non-Controlling Interest | $0.0 | $0.0 |
| Plus: Unrestricted Cash & Short-Term Investments | $1,673.6 | $1,673.6 |
| Plus: Non-Operating Equity Investments (Note 4) | $27.9 | $27.9 |
| **Implied Equity Value** | **$38,593.6** | **$47,850.9** |
| Fully Diluted Shares Outstanding (TSM) | 192.0M | 192.0M |
| **Implied Intrinsic Share Price ($/share)** | **$201.01** | **$249.22** |
| **Implied Upside / (Downside) vs. $230.22** | **-12.7%** | **+8.3%** |
| Implied Terminal FY31E EV/EBITDA / Implied `g` | 12.0x EV/EBITDA | 4.68% Implied `g` |

*Terminal Value Concentration Diagnostic Disclosure:* Under the Base Perpetuity DCF, Terminal Value accounts for **`74.2%` of Enterprise Value** — slightly above the `50%–70%` mature-company diagnostic benchmark. Rather than artificially tuning WACC or `g` to clear this warning, we retain our fundamental assumptions and explicitly disclose the economic driver: Take-Two is a multi-decade durable IP compounder transitioning into a permanently higher post-*GTA VI* live-services plateau (`$2.73B` normalized FY31E UFCF), with `12.0x` implied exit EV/EBITDA representing a conservative discount to pure-play AAA peers Capcom (`16.3x`) and Nintendo (`19.0x`).

### D. Live 5×5 DCF Sensitivity Matrix (WACC × Terminal Growth, `$/share`)

| WACC \ Terminal `g` | **2.50%** | **2.75%** | **3.00% (Base)** | **3.25%** | **3.50%** |
|---|---:|---:|---:|---:|---:|
| **8.42%** (-100 bps) | $221.12 | $229.11 | $237.84 | $247.42 | $257.97 |
| **8.92%** (-50 bps) | $203.97 | $210.64 | $217.87 | $225.73 | $234.32 |
| **9.42% (Base)** | $189.31 | $194.94 | **$201.01** | $207.57 | $214.68 |
| **9.92%** (+50 bps) | $176.63 | $181.44 | $186.59 | $192.13 | $198.10 |
| **10.42%** (+100 bps) | $165.56 | $169.70 | $174.12 | $178.85 | $183.92 |

*Key Takeaway:* Even if 10-Year Treasury yields ease by -50 bps (`WACC = 8.92%`) and terminal growth rises +25 bps to `3.25%`, intrinsic perpetuity DCF reaches **`$225.73`** — still slightly below the current `$230.22` market price.

---

## 4. Comparable Company Analysis & Precedent M&A Cross-Check

We benchmark Take-Two against **8 publicly traded global interactive entertainment peers** (FX-adjusted to USD as of November 27, 2026). Electronic Arts (`EA`) is explicitly **excluded** from active trading comps following completion of its $55.0 billion ($210/share) take-private buyout on August 4, 2026, and is instead analyzed in our Precedent M&A cross-check below.

| Company | Ticker | Mkt Cap ($M) | EV ($M) | LTM Rev ($M) | Rev Gr (%) | Gross Mgn (%) | LTM EBITDA ($M) | EBITDA Mgn (%) | EV/LTM Rev | EV/LTM EBITDA |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Nintendo Co., Ltd. | NTDOY | $65,900.8 | $53,818.5 | $13,655.4 | +108.9% | 45.7% | $2,829.7 | 20.7% | 3.9x | 19.0x |
| Roblox Corporation | RBLX | $41,067.6 | $39,781.6 | $5,897.6 | +47.8% | 27.3% | ($769.5) | -13.0% | 6.7x | NM |
| Sony Group Corp. | SONY | $163,016.2 | $163,501.9 | $81,557.5 | +2.9% | 33.4% | $14,412.1 | 17.7% | 2.0x | 11.3x |
| Tencent Holdings | TCEHY | $407,818.7 | $418,934.9 | $120,909.8 | +14.6% | 56.6% | $44,798.0 | 37.1% | 3.5x | 9.4x |
| NetEase, Inc. | NTES | $68,410.5 | $42,696.9 | $17,482.1 | +8.4% | 68.2% | $6,697.6 | 38.3% | 2.4x | 6.4x |
| Capcom Co., Ltd. | CCOEY | $11,387.3 | $10,437.2 | $1,473.0 | +18.3% | 57.2% | $638.8 | 43.4% | 7.1x | 16.3x |
| Playtika Holding Corp. | PLTK | $914.6 | $2,813.1 | $2,828.4 | +8.7% | 73.6% | $691.7 | 24.5% | 1.0x | 4.1x |
| Ubisoft Entertainment | UBI.PA | $466.7 | $1,312.0 | $1,539.4 | -31.8% | 88.4% | ($1,282.9) | -83.3% | 0.9x | NM |
| **Maximum** | — | — | — | — | **+108.9%** | **88.4%** | — | **43.4%** | **7.1x** | **19.0x** |
| **75th Percentile** | — | — | — | — | **+25.7%** | **69.5%** | — | **37.4%** | **4.6x** | **15.1x** |
| **Peer Group Median** | — | — | — | — | **+11.6%** | **56.9%** | — | **22.6%** | **3.0x** | **10.3x** |
| **25th Percentile** | — | — | — | — | **+7.0%** | **42.7%** | — | **10.0%** | **1.7x** | **7.1x** |
| **Minimum** | — | — | — | — | **-31.8%** | **27.3%** | — | **-83.3%** | **0.9x** | **4.1x** |
| **TTWO (LTM Pre-GTA VI)** | **TTWO** | **$44,202.2** | **$45,020.5** | **$6,409.7** | **-3.7%** | **56.6%** | **$680.7** | **10.6%** | **7.0x** | **66.1x** |
| **TTWO (FY2027E Launch)** | **TTWO** | **$44,202.2** | **$45,020.5** | **$9,549.9** | **+43.5%** | **57.0%** | **$1,833.6** | **19.2%** | **4.7x** | **24.6x** |
| **TTWO (FY2028E Full-Yr)** | **TTWO** | **$44,202.2** | **$45,020.5** | **$11,450.2** | **+19.9%** | **64.5%** | **$3,160.2** | **27.6%** | **3.9x** | **14.2x** |

*Source: Yahoo Finance market data as of November 27, 2026 (USD-converted at spot FX); TTWO LTM per Q2 FY27 Form 10-Q; FY27E–FY28E internal draft model `[ASSUMPTION]`.*

### Trading Comps Valuation Application
Because FY2027E captures only 4.3 months of *GTA VI* while FY2028E captures the full-year PC/Online peak + deferred revenue unwind, we apply a **premium AAA peer multiple range of `13.5x – 15.5x – 17.5x`** (anchored above the broad peer median of `10.3x` and bracketing pure-play AAA leaders **Capcom at `16.3x`** and **Nintendo at `19.0x`**, tempered by Zynga's mobile mix vs. Playtika at `4.1x`) to **TTWO's Blended FY2027E–FY2028E Average GAAP-Basis EBITDA of `$2,496.9M`** (`($1,833.6M + $3,160.2M) / 2`):
- **Low (`13.5x`):** Implied EV `$33,708.0M` → **`$171.30/share`**
- **Base (`15.5x`):** Implied EV `$38,701.8M` → **`$197.31/share`**
- **High (`17.5x`):** Implied EV `$43,695.6M` → **`$223.32/share`**

### Precedent M&A Transactions Cross-Check (`0%` Weight — Takeover Floor Only)
Five landmark interactive entertainment acquisitions establish an M&A **median of `4.5x` EV/Revenue and `18.5x` EV/EBITDA**: **EA** ($55.0B, Aug 2026, `7.0x` Rev / `20.0x` EBITDA), **Activision Blizzard** ($68.7B, Oct 2023, `7.8x` Rev / `21.8x` EBITDA), **Scopely** ($4.9B, Jul 2023, `4.1x` Rev / `15.8x` EBITDA), **Bungie** ($3.6B, Jul 2022, `7.2x` Rev / `24.0x` EBITDA `[ASSUMPTION]`), and **Zynga** ($12.7B, May 2022, `4.5x` Rev / `20.4x` EBITDA). Applying `16.0x–20.5x` (midpoint `18.5x`) to TTWO's Blended FY27E–FY28E EBITDA implies a **takeover floor of `$203.81 – $236.33 – $262.34/share`**. Per institutional guardrails, because Take-Two is unlikely to pursue a near-term sale during the *GTA VI* launch window (despite PIF's 6.1% stake), we assign **`0%` weight** to Precedent M&A in our standalone 12-month Price Target.

---

## 5. Valuation Reconciliation, Football Field & Scenario Cross-Check

| Valuation Methodology | Low ($) | Base ($) | High ($) | Weight | Weighted Base ($) |
|---|---:|---:|---:|---:|---:|
| **DCF — Perpetuity Growth (`WACC 9.42%`, `g 3.00%`)** | $181.44 | $201.01 | $225.73 | 50% | $100.50 |
| **DCF — Exit EV/EBITDA (`16.5x` FY31E, EOY `t = 5.0`)** | $226.35 | $249.22 | $273.07 | 25% | $62.31 |
| **Trading Comps — Forward EV/EBITDA (`13.5x–17.5x`)** | $171.30 | $197.31 | $223.32 | 25% | $49.33 |
| Trading Comps — Forward EV/Revenue (`3.7x–5.5x`, Cross-Check) | $198.08 | $241.83 | $296.52 | 0% | $0.00 |
| Precedent M&A — EV/EBITDA (`16.0x–20.5x`, Takeover Floor) | $203.81 | $236.33 | $262.34 | 0% | $0.00 |
| 52-Week Trading Range (Reference) | $183.86 | $230.22 | $265.94 | 0% | $0.00 |
| **Blended 12-Month Target Price (Weighted Average)** | **$190.13** | **$212.14** | **$236.96** | **100%** | **$212.14 → $212.00** |

### Bear / Base / Bull Probability-Weighted Scenario Cross-Check

| Scenario (`Case` Switch) | Prob. | FY26–31 Rev CAGR | FY31E GAAP EBIT Mgn | DCF Perp ($) | DCF Exit ($) | Blended Value ($) | Weighted Contrib. ($) |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case = 1`)** | 20% | 7.6% | 18.9% | $97.14 | $120.95 | $108.25 | $21.65 |
| **Base Case (`Case = 2`)** | 55% | 12.9% | 27.6% | $201.01 | $249.22 | $212.14 | $116.68 |
| **Bull Case (`Case = 3`)** | 25% | 17.2% | 35.3% | $318.78 | $410.76 | $329.04 | $82.26 |
| **Probability-Weighted Expected Value** | **100%** | — | — | — | — | — | **$220.59 (-4.2%)** |

*Exact Arithmetic Verification:* `0.20 × $108.25 + 0.55 × $212.14 + 0.25 × $329.04 = $21.65 + $116.68 + $82.26 = $220.59`, tightly confirming our `$212.00` Base 12-month Price Target and `HOLD` stance.

---

## 6. Key Catalysts & Risks to Price Target

### Upcoming Dated Catalysts (Next 12–18 Months)
1. **Q3 FY2027 Earnings Release & FY2027 Guidance Revision (Est. Early February 2027):** First official GAAP & Net Bookings readout incorporating *GTA VI*'s November–December holiday quarter; we expect management to raise FY2027 Net Bookings guidance substantially above its pre-launch $8.0B–$8.2B range.
2. ***GTA VI Online* Launch & Early RCS Monetization Readout (Q4 FY2027 / Spring 2027):** First concrete metrics on *GTA VI Online* MAUs, `GTA+` subscriber conversion, and FiveM creator-server monetization — the single biggest swing factor between our Base (`$212`) and Bull (`$329`) cases.
3. **FY2027 Full-Year Results & Initial FY2028 Guidance (May 2027):** Critical milestone for Street calibration of FY2028E GAAP EPS (`$11.66` Base) and *GTA VI* PC launch timing.
4. **Debt Retirement & Buyback Initiation (April 2027 – March 2028):** Cash retirement of $600M 2027 Notes (April 2027) and $800M 2028 Notes (March 2028), transitioning TTWO into multi-billion-dollar net cash and enabling deployment of its 10.0M share repurchase authorization.
5. ***GTA VI* PC Release Announcement & Launch (Est. H2 CY2027 / FY2028E `[ASSUMPTION]`):** Second major high-margin full-game + PC UGC sales wave.

### Risks to Our `HOLD` Rating
- **Upside Risks (Could Drive Upgrade to `BUY`):** *GTA VI Online* + FiveM UGC scaling past `$3.0B+/yr` steady-state RCS, Zynga DTC web-shops surpassing 45% of mobile bookings, 10-Year Treasury yields falling below `4.25%` (`WACC < 8.75%`), or strategic M&A interest (e.g., sovereign/mega-cap tech) triggering a takeover premium toward `$260–$300+`.
- **Downside Risks (Could Drive Downgrade to `SELL`):** *GTA VI Online* engagement/monetization falling short of elevated expectations, persistent Zynga mobile revenue contraction (H1 FY27 was `-8.0%` YoY), further increases in 10Y Treasury yields above `5.50%`, or post-launch "sell-the-news" multiple compression ahead of FY2029E's tough YoY comps.

---
*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). Reconciled to `TTWO_Financial_Model_2026-11-30.xlsx` as of November 30, 2026.*
