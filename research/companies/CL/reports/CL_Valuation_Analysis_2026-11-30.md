**DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**

# VALUATION ANALYSIS: Colgate-Palmolive Company (NYSE: CL)

**Date:** 2026-11-30  
**Market Close Reference:** 2026-11-27  
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`  
**Linked Financial Model:** `research/companies/CL/models/CL_Financial_Model_2026-11-30.xlsx`

---

## 1. EXECUTIVE VALUATION SUMMARY

| Headline Metric | Value | Context / Benchmark |
|---|---|---|
| **Standardized Investment Rating** | **Hold** | Thresholds: Buy `>= +15.0%` \| Hold `-10.0% to +15.0%` \| Sell `<= -10.0%` |
| **Current Share Price (2026-11-27)** | **$99.76** | 52-Week Range: `$75.96 – $101.81` (trading at 98% of 52W High) |
| **12-Month Target Price** | **$103.00** | Raw Weighted Blend: `$103.45` (50% Perp. DCF / 25% Exit DCF / 25% Comps) |
| **Implied 12-Month Return** | **+3.25%** | Price Return: `+3.25%` \| Total Return: `+5.38%` (incl. `2.13%` Dividend Yield) |
| **Fully Diluted Shares (TSM)** | **800.19M** | `794.92M` basic + `2.99M` RSUs/PSUs + `2.28M` ITM option TSM |
| **Market Capitalization (Diluted)** | **$79,827M** | `$79.8B` (Basic Market Cap: `$79,301M` per Yahoo Finance) |
| **Enterprise Value (Current)** | **$86,283M** | `$86.3B` (`+$7,716M` Gross Debt, `+$352M` Book NCI, `-$1,612M` Cash & Mkt Sec) |
| **Valuation Anchors (Base Case)** | **WACC 7.38% \| g 2.75% \| Exit 16.0x** | FY27E GAAP EPS `$4.08` (`24.5x` P/E) \| FY27E EBITDA `$5,421M` (`15.9x` EV/EBITDA) |

**Headline Valuation Call:** We initiate coverage of **Colgate-Palmolive Company (`NYSE: CL`)** with a **Hold** rating and a **12-month Target Price of $103.00 (+3.25% price upside; +5.38% total return)**. Colgate-Palmolive is executing cleanly on its 2030 Strategy—delivering four consecutive quarters of sequential global volume acceleration (reaching `+1.7%` volume and `+3.6%` organic sales in Q3 2026), expanding GAAP gross margin to `60.8%` in 9M 2026 (+70 bps YoY), exiting low-margin private-label pet food at Hill's, and raising FY2026 Base Business EPS growth guidance to `+5%–7%` (Q3 2026 Form 8-K, filed 2026-10-30). However, following a +31% rally off its 52-week low (`$75.96`), shares at **$99.76** already trade at **24.5x FY2027E GAAP EPS** (an 18.5% premium to the 20.6x peer median) and **15.9x FY2027E EV/EBITDA**, with an indicated dividend yield (`2.13%`) sitting **281 bps below the 4.94% 10-Year US Treasury yield**. All three standalone valuation lenses converge tightly around `$102–$106`, indicating balanced risk/reward at current levels.

---

## 2. WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD

Per institutional DCF standards, WACC weights are computed on a **gross capitalization basis (`E + D + P`)**—excluding Noncontrolling Interests (`$352M` book value, deducted separately in the equity bridge) and avoiding negative net-debt weights:

| WACC Component | Symbol | Value | Basis & Primary Source |
|---|---|---|---|
| Risk-Free Rate (10Y US Treasury) | `Rf` | **4.94%** | Yahoo Finance `^TNX` close = `4.936%` on 2026-11-27 |
| Equity Beta (Blume-Adjusted) | `β` | **0.55** | 5Y monthly raw beta vs. S&P 500 = `0.286` (yf `0.308`); Blume `0.524` → `0.55` `[ASSUMPTION]` |
| Equity Risk Premium (US Market) | `ERP` | **5.00%** | Institutional US equity risk premium `[ASSUMPTION]` |
| **Cost of Equity (`Rf + β × ERP`)** | **`Ke`** | **7.69%** | CAPM Cost of Equity |
| Marginal Pre-Tax Cost of Debt | `Kd` | **5.45%** | 10Y UST `4.94%` + ~51 bps Aa3/A+ IG credit spread `[ASSUMPTION]` *(embedded coupon 2.9%)* |
| Normalized Marginal Tax Rate | `t` | **23.50%** | Aligned with CL FY25 Non-GAAP (`23.1%`) & 9M26 (`23.3%–23.8%`) ETR `[ASSUMPTION]` |
| **After-Tax Cost of Debt (`Kd × (1 - t)`)** | **`Kd(1-t)`** | **4.17%** | Tax-shielded marginal debt cost |
| Market Value of Equity (`E`) | `We` | **91.19%** | `$79,827M / $87,543M` gross capitalization |
| Total Gross Debt (`D`) | `Wd` | **8.81%** | `$7,716M / $87,543M` (`$532M` current + `$7,184M` LT debt; Q3 2026 10-Q) |
| Preferred Stock (`P`) | `Wp` | **0.00%** | `$0M` Preferred Stock outstanding (sum of weights = `100.00%`) |
| **Weighted Average Cost of Capital** | **`WACC`** | **7.38%** | `(91.19% × 7.69%) + (8.81% × 4.17%) = 7.38%` |

---

## 3. DISCOUNTED CASH FLOW (DCF) VALUATION

### Base Case Explicit Unlevered Free Cash Flow (FY2026E–FY2030E)

Explicit projections link live from the integrated 3-statement model (`Income Statement`, `Cash Flow Statement`, `Balance Sheet`), with **Stock-Based Compensation strictly expensed** in GAAP EBIT and UFCF, and **End-of-Year (EOY) discounting (`t = 1.0, 2.0, 3.0, 4.0, 5.0`)** applied consistently across explicit UFCFs and Terminal Value (`t = 5.0`):

| UFCF Build ($M) — Base Case `[ASSUMPTION]` | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E |
|---|---|---|---|---|---|
| Consolidated Net Sales | $21,347 | $22,314 | $23,328 | $24,361 | $25,425 |
| YoY Revenue Growth (%) | +4.7% | +4.5% | +4.5% | +4.4% | +4.4% |
| **GAAP Operating Profit (EBIT — SBC Expensed)** | **$4,153** | **$4,751** | **$5,175** | **$5,568** | **$5,915** |
| GAAP Operating Margin (%) | 19.5% | 21.3% | 22.2% | 22.9% | 23.3% |
| Less: Cash Taxes on EBIT (23.6%→23.5%) | ($980) | ($1,117) | ($1,216) | ($1,308) | ($1,390) |
| **NOPAT (EBIAT)** | **$3,174** | **$3,635** | **$3,959** | **$4,259** | **$4,525** |
| Plus: Depreciation & Amortization (3.0% of sales) | $640 | $669 | $700 | $731 | $763 |
| Less: Capital Expenditures (2.8% of sales) | ($598) | ($625) | ($653) | ($682) | ($712) |
| Less: Change in Operating NWC (`-ΔNWC`, source positive) | $109 | $110 | $122 | $127 | $132 |
| **Unlevered Free Cash Flow (UFCF)** | **$3,325** | **$3,790** | **$4,127** | **$4,435** | **$4,708** |
| Memo: GAAP EBITDA (SBC Expensed) | $4,794 | $5,421 | $5,875 | $6,299 | $6,678 |
| EOY Discount Period (`t`) | 1.0 | 2.0 | 3.0 | 4.0 | 5.0 |
| Discount Factor (`1 / (1 + 7.38%)^t`) | 0.9313 | 0.8673 | 0.8077 | 0.7522 | 0.7005 |
| **Present Value of Explicit UFCF ($M)** | **$3,097** | **$3,287** | **$3,333** | **$3,336** | **$3,298** |

*(Note: Individual year figures rounded to nearest `$1M`; exact unrounded sum of PV of explicit UFCFs = `$16,275.9M` on `DCF!C39`.)*

### Terminal Value, Enterprise-to-Equity Bridge & TV% Disclosure

| Valuation Component ($M, except per-share) | Perpetuity Growth Method (Primary) | Exit Multiple Method (Cross-Check) |
|---|---|---|
| Terminal Parameter `[ASSUMPTION]` | **`g = 2.75%`** (`< WACC`, `<= 3.5%`) | **`16.0x` FY2030E EBITDA** |
| Sum of PV of Explicit UFCFs (FY26E–FY30E) | `$16,276` | `$16,276` |
| Undiscounted Terminal Value | `$103,841` | `$106,851` |
| PV of Terminal Value (EOY `t = 5.0` @ `7.38%`) | `$72,742` | `$74,850` |
| **Implied Enterprise Value** | **$89,017** | **$91,126** |
| Terminal Value % of Enterprise Value | **81.7%** *(see diagnostic note below)* | **82.1%** |
| Cross-Check Implied Metric | Implied Exit Multiple: **`15.6x` EBITDA** | Implied Terminal `g`: **`2.88%`** |
| Less: Total Gross Debt (Q3 2026A BS) | `($7,716)` | `($7,716)` |
| Less: Preferred Stock | `$0` | `$0` |
| Less: Noncontrolling Interests (Book Value, Q3 2026A BS) | `($352)` | `($352)` |
| Plus: Cash, Equivalents & Marketable Securities | `+$1,612` | `+$1,612` |
| **Implied Equity Value** | **$82,561** | **$84,670** |
| Fully Diluted Shares (TSM, M) | `800.19` | `800.19` |
| **Implied Share Price ($)** | **$103.18** (`+3.4%`) | **$105.81** (`+6.1%`) |

**Diagnostic Disclosure on Terminal Value Concentration (`81.7%` of EV):** Present Value of Terminal Value accounts for `81.7%` of Enterprise Value—above the generic `50%–70%` mature-company diagnostic benchmark—reflecting Colgate-Palmolive's 220-year brand longevity, low beta/WACC (`7.38%`), and recurring daily-use staples cash flows extending far beyond a 5-year explicit forecast window. Per institutional valuation discipline, we retain fundamental WACC (`7.38%`) and `g` (`2.75%`) without artificial tuning and cross-check the perpetuity TV (`15.6x` implied FY30E EBITDA) directly against Exit Multiple DCF (`16.0x` → `$105.81`) and live peer EV/EBITDA (`16.0x` median → `$100.56`).

**Institutional Nuance — Colgate-Palmolive (India) Noncontrolling Interest (NCI):** Our standard GAAP equity bridge deducts September 30, 2026 Balance Sheet book NCI of **`$352 million`**. However, Colgate's primary NCI represents the **49% public float of NSE/BSE-listed Colgate-Palmolive (India) Limited** (total market cap ₹48,141 Cr / ~$5,212M at USD/INR 92.37 on 2026-11-27; 49% minority market value ≈ **`$2,554 million`**). Deducting market-value NCI instead of book NCI would reduce implied equity value by `~$2,202 million` (**`-$2.75/share`**, lowering Base Perpetuity DCF from `$103.18` to **`$100.43`** and reinforcing our disciplined **Hold** stance).

### Live-Formula 5×5 DCF Sensitivity Matrix (WACC × Terminal Growth `g`)

| Implied Share Price ($) | `g = 1.75%` | `g = 2.25%` | **`g = 2.75%`** | `g = 3.25%` | `g = 3.75%` |
|---|---|---|---|---|---|
| **WACC 6.38%** (`-100 bps`) | $107.19 | $119.13 | $134.36 | $154.46 | $182.20 |
| **WACC 6.88%** (`-50 bps`) | $95.73 | $105.16 | $116.88 | $131.83 | $151.55 |
| **WACC 7.38% (Base)** | $86.30 | $93.92 | **[$103.18]** | $114.68 | $129.35 |
| **WACC 7.88%** (`+50 bps`) | $78.42 | $84.67 | $92.15 | $101.24 | $112.53 |
| **WACC 8.38%** (`+100 bps`) | $71.73 | $76.94 | $83.08 | $90.42 | $99.34 |

*Perpetuity DCF Core Valuation Range (`±50 bps` WACC and `±50 bps` g): **`$84.67 – $103.18 – $131.83`**.*

---

## 4. COMPARABLE COMPANY ANALYSIS (TRADING MULTIPLES)

We benchmark Colgate-Palmolive against **8 active global Household/Personal Care and Pet Nutrition peers** (`PG`, `UL`, `CHD`, `CLX`, `EL`, `GIS`, `FRPT`, and `KMB`) using live market data as of **2026-11-27** (Yahoo Finance). Note: **Kenvue (`KVUE`)** was delisted in 2026 following its acquisition by **Kimberly-Clark (`KMB`)**; accordingly, `KMB`'s pre-merger LTM EV multiples are marked `"NM"` while its post-merger consensus NTM P/E (`15.3x`) is retained. **Unilever (`UL`)** LTM revenue and EBITDA are converted from EUR to USD at live `EUR/USD = 1.0927`.

| Company | Ticker | Price ($) | Mkt Cap ($M) | EV ($M) | LTM Rev ($M) | Gross Margin | EBITDA Margin | EV / LTM Rev | EV / LTM EBITDA | NTM P/E |
|---|---|---|---|---|---|---|---|---|---|---|
| Procter & Gamble | `PG` | $172.86 | $400,652 | $425,198 | $87,922 | 50.6% | 28.5% | 4.8x | 16.9x | 23.3x |
| Unilever PLC (USD) | `UL` | $66.42 | $143,027 | $171,302 | $55,312 | 47.1% | 21.5% | 3.1x | 14.4x | 17.2x |
| Church & Dwight | `CHD` | $112.62 | $26,582 | $28,509 | $6,246 | 45.7% | 22.3% | 4.6x | 20.5x | 27.8x |
| The Clorox Company | `CLX` | $111.26 | $13,479 | $19,049 | $7,196 | 41.9% | 18.0% | 2.6x | 14.7x | 18.0x |
| Estée Lauder | `EL` | $112.02 | $40,588 | $46,590 | $15,283 | 76.0% | 17.0% | 3.0x | 17.9x | 27.6x |
| General Mills | `GIS` | $35.85 | $19,169 | $32,364 | $18,297 | 33.7% | 18.7% | 1.8x | 9.5x | 11.4x |
| Freshpet, Inc. | `FRPT` | $64.29 | $3,108 | $3,255 | $1,206 | 42.6% | 16.8% | 2.7x | 16.0x | 32.5x |
| Kimberly-Clark* | `KMB` | $109.11 | $66,958 | $71,597 | $16,566 | 37.3% | 21.3% | NM | NM | 15.3x |
| **Maximum** | — | — | — | — | — | **76.0%** | **28.5%** | **4.8x** | **20.5x** | **32.5x** |
| **75th Percentile** | — | — | — | — | — | **48.0%** | **21.7%** | **3.8x** | **17.4x** | **27.6x** |
| **Peer Median** | — | — | — | — | — | **44.2%** | **20.0%** | **3.0x** | **16.0x** | **20.6x** |
| **25th Percentile** | — | — | — | — | — | **40.8%** | **17.8%** | **2.7x** | **14.6x** | **16.7x** |
| **Minimum** | — | — | — | — | — | **33.7%** | **16.8%** | **1.8x** | **9.5x** | **11.4x** |
| **Colgate-Palmolive (Base LTM / FY27E P/E)** | **`CL`** | **$99.76** | **$79,827** | **$86,283** | **$21,285** | **60.6%** | **23.8%** | **4.1x** | **17.0x** | **24.5x** |

*Source: Yahoo Finance (2026-11-27); CL LTM Base Business EBITDA = `$5,064M` (ex-$919M FY25 impairment & SGPP); CL FY27E GAAP EPS = `$4.08`.*

**Relative Multiple Assessment:** Colgate-Palmolive commands a **+1,645 bps gross margin advantage** (`60.6%` vs. `44.2%` peer median) and a **+380 bps EBITDA margin advantage** (`23.8%` Base LTM vs. `20.0%` peer median), anchored by 41.4% global toothpaste share and Hill's veterinary moat. Applying unadjusted peer medians (`16.0x` EV/EBITDA to FY27E EBITDA `$5,421M` → **`$100.56`**; `20.6x` NTM P/E to FY27E EPS `$4.08` → **`$84.22`**) and incorporating a justified **`+10%` structural quality premium** `[ASSUMPTION]` yields a Quality-Adjusted Trading Comps range of **`$87.26 – $101.63 – $122.53`**.

---

## 5. VALUATION RECONCILIATION, SCENARIO ANALYSIS & CATALYSTS

### Multi-Methodology Valuation Summary (Football Field Anchor)

| Methodology | Parameters | Low ($) | Base ($) | High ($) | Weight | Weighted Base |
|---|---|---|---|---|---|---|
| **DCF — Perpetuity Growth (Primary)** | WACC `7.38%`, `g = 2.75%` (`±50bps`) | $84.67 | **$103.18** | $131.83 | **50%** | $51.59 |
| **DCF — Exit EV/EBITDA Multiple** | WACC `7.38%`, `16.0x` FY30E (`±1.0x/50bps`) | $97.66 | **$105.81** | $114.29 | **25%** | $26.45 |
| **Trading Comps — Quality-Adj. Blend** | 50/50 FY27E EV/EBITDA & P/E (`+10%` prem.) | $87.26 | **$101.63** | $122.53 | **25%** | $25.41 |
| *Trading Comps — Unadj. FY27E EV/EBITDA* | *Peer 25th / Med / 75th (Cross-Check)* | *$90.51* | *$100.56* | *$110.04* | *0%* | *$0.00* |
| *52-Week Trading Range (Reference)* | *NYSE: CL 52W Range (Cross-Check)* | *$75.96* | *$99.76* | *$101.81* | *0%* | *$0.00* |
| **Blended 12-Month Target Price** | **Standalone Weight = 100%** | **$88.57** | **$103.45** | **$125.12** | **100%** | **$103.45 → $103.00** |

*(Precedent M&A transactions receive `0%` weight because Colgate-Palmolive's ~$86B enterprise value makes near-term takeover highly unlikely.)*

### Bear / Base / Bull Scenario Cross-Check

| Scenario `[ASSUMPTION]` | Prob. | FY26E–30E Rev CAGR | FY30E GAAP EBIT Margin | FY30E GAAP EPS | Perp. DCF | Blended Target | Weighted Contrib. |
|---|---|---|---|---|---|---|---|
| **Bear Case (`Case = 1`)** | 20% | +2.2% | 19.2% | $3.76 | $67.77 | **$72.85** (`$73`) | $14.57 |
| **Base Case (`Case = 2`)** | 60% | +4.5% | 23.3% | $5.43 | $103.18 | **$103.45** (`$103`) | $62.07 |
| **Bull Case (`Case = 3`)** | 20% | +6.3% | 25.8% | $6.80 | $139.39 | **$132.04** (`$132`) | $26.41 |
| **Probability-Weighted Expected Value** | **100%** | — | — | — | — | — | **$103.05** |

### Key Upcoming Catalysts & Risks to Price Target

1. **Q4 2026 Earnings & FY2027 Initial Guidance (Late January 2027):** Confirmation that full-year 2026 net sales hit `+4%–5%` and Base Business EPS hits `+5%–7%`, alongside initial FY2027 organic growth (`+3%–5%`) and Strategic Growth & Productivity Program savings pacing.
2. **North America Volume Inflection (1H 2027):** Stabilization of North America organic volumes (vs. `-3.6%` in 9M 2026) under new Americas COO Shane Grant is the single most important near-term multiple-expansion catalyst.
3. **Hill's Post-Private-Label Acceleration (Q1–Q2 2027):** Full lapping of the inherited Red Collar private-label pet food exit should unveil mid-to-high single-digit branded Hill's volume growth and >24% segment operating margins.
4. **Annual Dividend Announcement (March 2027):** Expected 64th consecutive annual dividend increase (+4%–5% to ~$2.20–$2.22/sh).
5. **Key Downside Risks to Target:** Renewed U.S. dollar appreciation reversing Latin America's +8.1% FX tailwind, raw material inflation stalling gross margin above 60%, or 10Y Treasury yields moving above 5.50% (each +50 bps WACC trims Perpetuity DCF by ~$11/share).
