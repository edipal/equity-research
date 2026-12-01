# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: McDonald's Corporation (NYSE: MCD)

**Date:** November 30, 2026  
**Market Close Reference:** November 27, 2026  
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`

| Headline Valuation Metric | Value | Source / Basis |
|---|---|---|
| **Investment Rating** | **Hold** | Standardized Scale (`Buy >= +15%`, `Hold -10% to +15%`, `Sell <= -10%`) |
| **Current Share Price (2026-11-27)** | **$282.62** | Yahoo Finance close (`52W Range: $229.20 – $341.75`) |
| **12-Month Price Target** | **$313.00** | Rounded from `$312.70` blended (70% DCF / 30% Trading Comps) |
| **Implied 12-Month Price Return** | **+10.7%** | `+13.5%` Total Return incl. `$7.72` (`2.73%`) indicated annual dividend |
| **Diluted Shares (TSM) / Market Cap** | **708.7M / $200,287M** | `705.8M` basic (Q3 2026 10-Q) + `1.2M` RSUs + `1.7M` option TSM |
| **Net Financial Debt / Current EV** | **$38,627M / $238,914M** | `$39,820M` gross financial debt - `$1,193M` cash (excl. `$14,715M` ASC 842 leases) |
| **Bear / Base / Bull Implied Value** | **$236.00 / $313.00 / $380.00** | Probability-weighted cross-check (`20/60/20`): **`$310.86`** |

---

## 1. Executive Valuation Summary

We initiate coverage on **McDonald's Corporation (`NYSE: MCD`)** with a **`Hold`** rating and a **12-month Price Target of `$313.00`**, implying **`+10.7%` price upside** (and **`+13.5%` total return** including McDonald's `$7.72/share`, `2.73%` Dividend King payout) from the November 27, 2026 closing price of `$282.62`.

Following a `17.3%` pullback from its 52-week high (`$341.75`), McDonald's trades at **`15.6x` LTM EV/EBITDA** (financial-debt basis: `$238,914M` EV ÷ `$15,317M` LTM GAAP EBITDA), **`14.4x` FY2027E EV/EBITDA** (`$16,564M`), and **`20.5x` FY2027E Diluted EPS** (`$13.77`)—a discount to both its 8-peer global QSR/restaurant median (`17.4x` LTM EV/EBITDA, `22.2x` Forward P/E) and its own 5-year historical average. While this valuation reset creates a constructive long-term risk/reward skew (`+34.5%` Bull Case upside vs. `-16.5%` Bear Case downside), near-term U.S. guest-count softness (`-0.2%` Q3 2026 U.S. comps), China macro deflation, elevated unit-development CapEx (`$3.7B` guided for FY2026E), and a higher risk-free rate (`4.94%` 10Y UST) cap near-term intrinsic upside inside our **`Hold`** band (`-10%` to `+15%`).

All valuation outputs reconcile directly to live Excel formulas in `research/companies/MCD/models/MCD_Financial_Model_2026-11-30.xlsx` (`WACC`, `DCF`, `Comparable Companies`, and `Valuation Summary` tabs).

---

## 2. Capital Structure, Diluted Share Count & ASC 842 Accounting Treatment

Institutional valuation of McDonald's requires precise handling of three balance-sheet nuances disclosed in the Q3 2026 Form 10-Q (filed 2026-11-06) and FY2025 Form 10-K (filed 2026-02-24):

1. **Treasury Stock Method (TSM) Diluted Shares (`708.7M`):** Starting from `705.785M` basic common shares outstanding on the Q3 2026 Form 10-Q cover page, we add `1.200M` unvested RSUs/PSUs (`$0` strike, 100% dilutive; FY2025 10-K p. 62) and `1.695M` net dilutive shares from `8.800M` stock options at a `$228.19` weighted-average exercise price (`8.800 - 8.800 × 228.19 / 282.62`), yielding **`708.680M` fully diluted shares** (tracking Q3 2026 GAAP weighted-average diluted shares of `708.3M` within `0.05%`). Diluted Market Capitalization is **`$200,287M`**.
2. **ASC 842 Operating Leases Explicitly Separated from Financial Debt:** At September 30, 2026, McDonald's reported `$39,820M` of Long-Term Financial Debt, `$1,193M` of Cash and Equivalents (**Net Financial Debt = `$38,627M`**), `$0` Preferred Stock, and `$0` Noncontrolling Interest. Separately, MCD carries **`$14,715M` of ASC 842 Lease Liabilities** (`$686M` current + `$14,029M` non-current; `$14,442M` offsetting ROU Asset). Because our DCF Unlevered Free Cash Flow (`UFCF`) and GAAP EBITDA already deduct operating lease rent expense (`$1,631M` in FY2025), deducting ASC 842 lease liabilities from Enterprise Value would double-count the obligation. We therefore compute Enterprise Value strictly on a **financial-debt basis (`$238,914M`)** and disclose the `$14,715M` lease liabilities transparently (`3.48x` total debt + leases / LTM EBITDA vs. `2.52x` Net Financial Debt / LTM EBITDA). Note also that MCD's November 17, 2026 issuance of `$1,200M` Medium-Term Notes (`$600M` 5.20% 2031s + `$600M` 5.60% 2036s; Form 8-K filed 2026-11-17) increases gross debt and cash equally, leaving Net Financial Debt unchanged (`$0M` EV impact).
3. **Unconsolidated Affiliates Excluded from EV Deduction (Zero Double-Counting):** At September 30, 2026, McDonald's held `$2,985M` in `Investments in affiliates` (primarily `48%` of Grand Foods Holding / McDonald's China at `$2,177M` carrying value and `35%` of McDonald's Japan Holdings at `$700M` carrying value / `$2,252M` Level 1 public fair value). Because McDonald's records `Equity in earnings of unconsolidated affiliates` (`$190M` in FY2025; `$157M` in 9M 2026) directly inside *Other operating (income) expense, net* **above Operating Income (EBIT)**, those cash-generative earnings are already capitalized inside consolidated EBIT, EBITDA, and DCF UFCF. We therefore set `Equity Investments = $0M` in the EV bridge to prevent double-counting.

---

## 3. WACC Build (`7.27%`)

We derive McDonald's Weighted Average Cost of Capital on **gross-capitalization weights (`E + D + P`)** per institutional standards (`WACC` tab):

| WACC Component | Symbol | Input / Formula | Value | Primary Source / Rationale |
|---|---|---|---:|---|
| Risk-Free Rate | `Rf` | Live 10Y US Treasury (`^TNX`) | **4.94%** | Yahoo Finance `^TNX` close `4.936%` on 2026-11-27 |
| Equity Beta | `β` | Blume-adjusted 5Y monthly | **0.65** | `[ASSUMPTION]` Raw Yahoo Finance 5Y beta `0.431` -> Blume `0.62`, rounded to `0.65` |
| Equity Risk Premium | `ERP` | US Implied ERP | **4.50%** | `[ASSUMPTION]` Damodaran / institutional US ERP consensus |
| **Cost of Equity** | **`Ke`** | `Rf + β × ERP` | **7.86%** | `4.936% + 0.65 × 4.50% = 7.861%` |
| Pre-Tax Cost of Debt | `Kd` | Primary Market IG MTN Yield | **5.50%** | Form 8-K (2026-11-17): `5.20%` 2031s / `5.60%` 2036s (`BBB+`/`Baa1`) |
| Marginal Tax Rate | `t` | Management ETR Midpoint | **22.00%** | Q3 2026 Ex. 99.2 Outlook (`21%–23%` FY2026E ETR guidance) |
| **After-Tax Cost of Debt** | **`Kd(1-t)`** | `5.50% × (1 - 22.0%)` | **4.29%** | Tax-effected marginal borrowing cost |
| Diluted Market Cap (`E`) | `E` | `$282.62 × 708.68M` | `$200,287M` | **83.42%** Gross Capitalization Weight (`E / (E + D + P)`) |
| Gross Financial Debt (`D`) | `D` | Q3 2026 Form 10-Q BS | `$39,820M` | **16.58%** Gross Capitalization Weight (`D / (E + D + P)`) |
| Preferred Stock (`P`) | `P` | Q3 2026 Form 10-Q BS | `$0M` | **0.00%** Weight (Total Weights = `100.00%`) |
| **Weighted Average Cost of Capital** | **`WACC`** | **`We×Ke + Wd×Kd(1-t)`** | **7.27%** | **`83.42% × 7.861% + 16.58% × 4.290% = 7.27%`** |

---

## 4. Discounted Cash Flow (DCF) Valuation

### Base Case Operating & UFCF Projections (`FY2026E–FY2030E`) `[ASSUMPTION]`

All explicit cash flows link live from the integrated 3-statement model (`Income Statement`, `Cash Flow Statement`, `Balance Sheet`) with **Stock-Based Compensation strictly expensed** inside GAAP EBIT and UFCF, discounted on a strict **end-of-year (EOY) basis (`t = 1.0, 2.0, 3.0, 4.0, 5.0` and Terminal Value at `t = 5.0`)**:

| UFCF Build ($M, Base Case) | FY2025A | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 5Y CAGR |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Total Consolidated Revenues** | $26,885 | $28,037 | $29,233 | $30,529 | $31,841 | $33,161 | **+4.3%** |
| *YoY Revenue Growth (%)* | *+3.7%* | *+4.3%* | *+4.3%* | *+4.4%* | *+4.3%* | *+4.1%* | — |
| **Operating Income (GAAP EBIT; SBC Exp.)** | $12,393 | $13,209 | $14,074 | $15,032 | $15,990 | $16,950 | **+6.5%** |
| *GAAP EBIT Margin (%)* | *46.1%* | *47.1%* | *48.1%* | *49.2%* | *50.2%* | *51.1%* | *+500 bps* |
| Less: Cash Taxes on EBIT (`21.8%–22.0%`) | — | ($2,880) | ($3,096) | ($3,307) | ($3,518) | ($3,729) | — |
| **NOPAT (EBIAT)** | — | **$10,329** | **$10,977** | **$11,725** | **$12,472** | **$13,221** | — |
| Plus: Total D&A | $2,199 | $2,317 | $2,491 | $2,666 | $2,839 | $3,006 | +6.4% |
| Less: Capital Expenditures | ($3,365) | ($3,701) | ($3,742) | ($3,663) | ($3,566) | ($3,482) | +0.7% |
| Less: Change in Net Working Capital (`-ΔNWC`) | — | ($70) | ($15) | ($15) | ($14) | ($14) | — |
| **Unlevered Free Cash Flow (UFCF)** | — | **$8,875** | **$9,711** | **$10,712** | **$11,730** | **$12,732** | **+9.4%*** |
| *Memo: GAAP EBITDA (SBC Expensed)* | *$14,592* | *$15,525* | *$16,564* | *$17,698* | *$18,828* | *$19,957* | *+6.5%* |
| *Memo: GAAP Diluted EPS ($)* | *$11.95* | *$12.78* | *$13.77* | *$14.95* | *$16.19* | *$17.49* | *+7.9%* |
| EOY Discount Factor (`WACC = 7.27%`) | — | `0.9322` | `0.8691` | `0.8102` | `0.7553` | `0.7041` | — |
| **PV of Explicit UFCF ($M)** | — | **$8,274** | **$8,439** | **$8,679** | **$8,860** | **$8,965** | **Sum: $43,216** |

*\*UFCF CAGR shown across FY2026E–FY2030E (4-year compounding). Source: `MCD_Financial_Model_2026-11-30.xlsx` (`Income Statement`, `Cash Flow Statement`, `DCF` tabs).*

### Primary Perpetuity Growth vs. Exit Multiple Cross-Check (`EOY t = 5.0`)

| DCF Valuation Bridge ($M, except per-share) | Perpetuity Growth (Primary) | Exit EV/EBITDA Cross-Check |
|---|---:|---:|
| Terminal Assumption (Active Base Case) | **`g = 2.75%`** (`< 3.5%`, `< WACC`) | **`16.5x` FY30E EBITDA** (`$19,957M`) |
| Sum of PV of Explicit UFCFs (`FY26E–FY30E`, EOY `t=1..5`) | `$43,216` | `$43,216` |
| Undiscounted Terminal Value (`FY30E`) | `$289,499` | `$329,283` |
| **PV of Terminal Value (`EOY t = 5.0`, DF = `0.7041`)** | **`$203,840`** | **`$231,853`** |
| **Implied Enterprise Value ($M)** | **`$247,056`** | **`$275,069`** |
| *Terminal Value % of Implied Enterprise Value* | *82.5%* | *84.3%* |
| *Implied Exit EV / FY30E EBITDA* | *14.5x* | *16.5x* |
| Less: Total Gross Financial Debt (Q3 2026 10-Q) | `($39,820)` | `($39,820)` |
| Plus: Cash & Equivalents (Q3 2026 10-Q) | `$1,193` | `$1,193` |
| **Implied Equity Value ($M)** | **`$208,429`** | **`$236,442`** |
| Fully Diluted Shares (TSM, M) | `708.7` | `708.7` |
| **Implied Share Price ($/share)** | **`$294.11`** | **`$333.63`** |
| **Implied Upside vs. `$282.62`** | **`+4.1%`** | **`+18.0%`** |

**Terminal Value Concentration Diagnostic Disclosure:** Terminal Value accounts for **`82.5%`** of Implied Enterprise Value under the Perpetuity Growth method (exceeding the `50%–70%` mature-company rule-of-thumb benchmark). Rather than artificially tuning WACC or `g` to force TV/EV inside `50%–70%`, we retain fundamental inputs and explicitly note the two economic drivers: (1) McDonald's near-term CapEx cycle (`$3.7B` in FY26E–FY27E for the 50,000-unit milestone) temporarily suppresses Years 1–3 explicit UFCF before tapering toward `10.5%` of revenue by FY30E; and (2) MCD's 95.9%-franchised real estate + brand royalty stream has multi-decade duration with a low `7.27%` WACC. Notably, the Perpetuity DCF implies a conservative **`14.5x` exit EV/FY30E EBITDA**—below both MCD's current `15.6x` multiple and the `17.4x` peer median—confirming that our `g = 2.75%` assumption is disciplined rather than aggressive.

### 5×5 Live-Formula DCF Sensitivity Matrix (`WACC × Terminal Growth g`, $/share)

| WACC \ Terminal `g` | `2.25%` | `2.50%` | **`2.75%` (Base)** | `3.00%` | `3.25%` |
|---|---:|---:|---:|---:|---:|
| **`6.27%` (-100 bps)** | `$345.52` | `$368.77` | `$395.33` | `$425.95` | `$461.64` |
| **`6.77%` (-50 bps)** | `$300.35` | `$318.27` | `$338.41` | `$361.23` | `$387.30` |
| **`7.27%` (Base WACC)** | `$264.19` | `$278.37` | **`$294.11`** | `$311.70` | `$331.47` |
| **`7.77%` (+50 bps)** | `$234.60` | `$246.05` | `$258.65` | `$272.56` | `$288.01` |
| **`8.27%` (+100 bps)** | `$209.94` | `$219.35` | `$229.62` | `$240.86` | `$253.22` |

*Source: `MCD_Financial_Model_2026-11-30.xlsx` (`DCF` tab, live `SUMPRODUCT` sensitivity grid `C65:G69`; center cell `E67 = $294.11` matches `DCF!C51` exactly).*

---

## 5. Comparable Company Analysis

We benchmark McDonald's against **8 publicly traded global QSR, fast-casual, and restaurant peers** (`Comparable Companies` tab; Yahoo Finance market data as of `2026-11-27`):

| Company (Ticker) | Price ($) | Market Cap ($M) | EV ($M) | LTM Rev ($M) | LTM EBITDA ($M) | EBITDA Margin | NTM Rev Growth | EV/LTM Rev | EV/LTM EBITDA | Fwd P/E (NTM) | Div Yield |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Yum! Brands (`YUM`) | $166.97 | $44,791 | $55,437 | $8,797 | $3,060 | 34.8% | 6.8% | 6.3x | 18.1x | 24.9x | 1.7% |
| Restaurant Brands (`QSR`) | $76.66 | $35,088 | $42,955 | $9,775 | $2,947 | 30.1% | 5.2% | 4.4x | 14.6x | 17.3x | 3.3% |
| Domino's Pizza (`DPZ`) | $358.30 | $11,787 | $16,679 | $5,066 | $1,043 | 20.6% | 5.5% | 3.3x | 16.0x | 17.4x | 1.9% |
| The Wendy's Co. (`WEN`) | $8.75 | $1,673 | $5,352 | $2,201 | $425 | 19.3% | 1.2% | 2.4x | 12.6x | 17.6x | 6.4% |
| Wingstop (`WING`) | $156.75 | $4,241 | $5,411 | $730 | $236 | 32.3% | 17.1% | 7.4x | 22.9x | 31.3x | 0.7% |
| Chipotle (`CMG`) | $37.32 | $47,209 | $51,905 | $12,713 | $2,261 | 17.8% | 13.1% | 4.1x | 23.0x | 28.2x | 0.0% |
| Starbucks (`SBUX`) | $108.80 | $124,043 | $142,622 | $37,911 | $5,746 | 15.2% | 6.5% | 3.8x | 24.8x | 29.2x | 2.3% |
| Darden Restaurants (`DRI`) | $243.26 | $27,523 | $35,893 | $13,367 | $2,142 | 16.0% | 8.8% | 2.7x | 16.8x | 19.6x | 2.4% |
| **Maximum** | — | — | — | — | — | **34.8%** | **17.1%** | **7.4x** | **24.8x** | **31.3x** | **6.4%** |
| **75th Percentile** | — | — | — | — | — | **30.7%** | **9.9%** | **4.9x** | **22.9x** | **28.5x** | **2.6%** |
| **Median** | — | — | — | — | — | **19.9%** | **6.7%** | **3.9x** | **17.4x** | **22.3x** | **2.1%** |
| **25th Percentile** | — | — | — | — | — | **17.3%** | **5.4%** | **3.1x** | **15.6x** | **17.6x** | **1.5%** |
| **Minimum** | — | — | — | — | — | **15.2%** | **1.2%** | **2.4x** | **12.6x** | **17.3x** | **0.0%** |
| **McDonald's (`MCD`)* ** | **$282.62** | **$200,287** | **$238,914** | **$27,782** | **$15,317** | **55.1%** | **4.3%** | **8.6x** | **15.6x** | **20.5x** | **2.7%** |

*\*MCD EV shown on Financial-Debt basis (`$238,914M`, excluding `$14,715M` ASC 842 leases; note Yahoo Finance reports `$252.8B` EV / `16.8x` EV/EBITDA inclusive of leases). MCD NTM Rev Growth and Forward P/E reference our FY2027E Base Case model (`$29,233M` rev, `$13.77` EPS).*

**Relative Valuation Takeaways:**
- **Margins vs. Growth Trade-Off:** McDonald's **`55.1%` EBITDA margin** towers over the peer median (`19.9%`) and even best-in-class pure-play franchisors (`YUM` `34.8%`, `WING` `32.3%`) due to its real estate ownership model. However, MCD's mature top-line growth (`4.3%` FY27E vs. `6.7%` peer median) keeps its multiple anchored near the 25th–50th percentile (`15.6x` EV/EBITDA, `20.5x` Forward P/E).
- **Implied Peer Valuation Ranges (Applied to MCD FY2027E Metrics):**
  - **EV / FY2027E EBITDA (`$16,564M`):** Peer 25th (`15.6x`) → **`$311.00`** | Peer Median (`17.4x`) → **`$353.05`** | Upper-Mid (`20.2x`) → **`$417.31`**. *(Pure-play franchisor subset `YUM`/`QSR`/`DPZ`/`WEN` median `15.3x` implies `$302.79/sh`, closely corroborating our Perpetuity DCF!)*
  - **Forward P/E (FY2027E Diluted EPS `$13.77`):** Peer 25th (`17.6x`) → **`$241.71`** | Peer Median (`22.3x`) → **`$306.45`** | Peer 75th (`28.5x`) → **`$391.84`**.

---

## 6. Valuation Reconciliation, Football Field & Scenario Cross-Check

We assign **70% weight to intrinsic DCF** (`50%` Perpetuity Growth + `20%` Exit EV/EBITDA Multiple) and **30% weight to relative Trading Comps** (`15%` EV/EBITDA + `15%` Forward P/E). Precedent M&A transactions receive **`0%` weight** because McDonald's `$239B` enterprise value makes a strategic takeover infeasible.

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base |
|---|---:|---:|---:|---:|---:|
| DCF — Perpetuity Growth (`EOY t=5.0`, Primary) | `$272.56` | **`$294.11`** | `$318.27` | **50%** | `$147.05` |
| DCF — Exit EV/EBITDA Multiple (`16.5x`, `EOY t=5.0`) | `$292.62` | **`$333.63`** | `$379.48` | **20%** | `$66.73` |
| Trading Comps — EV / FY2027E EBITDA | `$311.00` | **`$353.05`** | `$417.31` | **15%** | `$52.96` |
| Trading Comps — Forward P/E (FY2027E EPS) | `$241.71` | **`$306.45`** | `$391.84` | **15%** | `$45.97` |
| 52-Week Trading Range (Market Reference) | `$229.20` | `$282.62` | `$341.75` | 0% | `$0.00` |
| **Blended 12-Month Implied Valuation** | **`$280.36`** | **`$312.70`** | **`$353.01`** | **100%** | **`$312.70`** |
| **Rounded 12-Month Price Target / Rating** | — | **`$313.00`** | — | — | **`+10.7%` -> `Hold`** |

At **`$313.00`**, McDonald's trades at **`15.7x` FY2027E EV/EBITDA** (`$260.4B` implied EV ÷ `$16,564M`) and **`22.7x` FY2027E Diluted EPS** (`$13.77`)—aligned tightly with the `22.3x` peer median Forward P/E.

### Bear / Base / Bull Scenario Probability-Weighted Cross-Check

| Scenario | Probability | FY25–30E Rev CAGR | FY30E EBIT Margin | FY30E Diluted EPS | Implied Blended Value | Weighted Contrib. |
|---|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case = 1`)** | 20% | +1.6% | 46.8% | $12.88 | `$236.05` (`$236`) | `$47.21` |
| **Base Case (`Case = 2`)** | 60% | +4.3% | 51.1% | $17.49 | `$312.70` (`$313`) | `$187.62` |
| **Bull Case (`Case = 3`)** | 20% | +6.0% | 53.1% | $20.69 | `$380.14` (`$380`) | `$76.03` |
| **Probability-Weighted Expected Value** | **100%** | — | — | — | — | **`$310.86`** |

The probability-weighted expected value of **`$310.86`** confirms our **`$313.00`** blended target within `0.7%`.

---

## 7. Key Upcoming Catalysts & What Changes Our Rating

### Upcoming Catalysts (Next 12 Months)
1. **Q4 FY2026 Earnings & FY2027 Guidance (Early February 2027):** Critical proof point on whether Q3 2026 late-quarter U.S. value momentum translated into positive Q4 U.S. comparable sales (`> +1.5%`) and whether FY2027 CapEx begins stabilizing after FY2026's `$3.7B` peak.
2. **Menu > NEXT Chicken & Cold Beverage Rollouts (1H 2027):** National launches of expanded chicken tenders/wraps and CosMc's-derived specialty cold beverages in U.S. & IOM drive-thrus to track progress toward the `+1.5pp` 2030 category share target.
3. **ArchIQ Gen-AI Restaurant Deployment Milestones (2027):** Initial store-level franchisee cash flow and Company-op margin evidence supporting management's `~250 bps` gross restaurant efficiency target.
4. **China Macro & IDL Unit Cadence (Quarterly 2027):** Signs of China comparable sales inflecting positive alongside sustained `~1,000` annual China store openings.
5. **Q3 2027 Annual Dividend Hike (October/November 2027):** 51st consecutive annual dividend increase reinforcing income-floor support.

### Upgrade / Downgrade Triggers
- **Upgrade to `Buy` (`>= +15%` upside):** Sustained U.S. comparable guest-count inflection (`+2%–3%` comps without margin-dilutive discounting), CapEx discipline post-2027 lifting FCF conversion above `88%`, or a further market pullback below **`~$272/share`** (`~19.7x` FY27E P/E) creating `>15%` upside to `$313`.
- **Downgrade to `Sell` (`<= -10%` downside):** Protracted U.S. negative guest counts triggering franchisee rent deferrals, China affiliate impairment, or 10Y Treasury yields spiking above `5.50%` (`WACC > 7.8%`).

---
*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). Prepared for review by `[ANALYST NAME — REVIEW REQUIRED]`.*
