DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: Comcast Corporation (NASDAQ: CMCSA)

**Date:** 2026-11-30 (Market Anchor: 2026-11-30 NASDAQ Close)
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]
**Linked Model:** `research/companies/CMCSA/models/CMCSA_Financial_Model_2026-11-30.xlsx`

---

## 1. EXECUTIVE VALUATION SUMMARY & RECOMMENDATION

| Valuation Metric | Value | Basis / Source |
|---|---|---|
| **Recommendation / Rating** | **Buy** | Standardized Scale (`>= +15.0%` Buy; `-10.0%` to `+15.0%` Hold; `<= -10.0%` Sell) |
| **Current Share Price (2026-11-30)** | **$25.60** | NASDAQ Close via `yfinance` (52-Week Range: `$20.48 – $32.86`) |
| **12-Month Target Price (Rounded)** | **$41.00** | Unrounded Blended Target: `$41.45` (`40%` DCF / `30%` SOTP / `30%` Comps) |
| **Implied 12-Month Price Return** | **+60.2%** | `$41.00 / $25.60 - 1` (`+61.9%` unrounded) |
| **Annual Cash Dividend & Yield** | **$1.32 / 5.16%** | `$0.33/qtr` (`Q3 2026 10-Q`); **Total 12M Expected Return: +65.3%** |
| **Market Capitalization** | **$91,139.6M** | `3,560.1M` TSM diluted shares × `$25.60` (`3,549.1M` Basic + `11.0M` RSUs; options OTM) |
| **Enterprise Value (Current EV)** | **$163,185.6M** | Mkt Cap + `$87,366M` Gross Debt + `$138M` NCI - `$7,596M` Cash - `$7,860M` Non-Op Inv |
| **Gross-Cap WACC / Terminal `g`** | **7.33% / 1.25%** | `Rf 4.92%`, `βL 0.95`, `ERP 5.50%`, `Kd 5.85%`, `We 51.1%` / `Wd 48.9%` |
| **DCF Implied Share Price (Perp / Exit)** | **$50.44 / $38.63** | Perpetuity `g = 1.25%` (`7.47x` implied exit); Exit Multiple `6.00x` FY30E Adj. EBITDA |
| **SOTP Implied Share Price (Net)** | **$34.56** | Mid-2027 NBCUniversal + Sky spin-off SOTP (`$38.40` pre-haircut; `10%` dual-class discount) |
| **Trading Comps Implied Share Price** | **$36.36** | 50/50 blend of FY27E EV/EBITDA (`6.25x` -> `$38.60`) & Adj. P/E (`9.0x` -> `$34.13`) |
| **Scenario Range (Bear / Base / Bull)** | **$33.08 / $41.45 / $51.34** | Probability-Weighted Expected Value (20/60/20): `$41.75` (`+63.1%`) |

We initiate coverage of **Comcast Corporation (`NASDAQ: CMCSA`)** with a **Buy** rating and a **$41.00 12-Month Target Price**, implying **+60.2% price upside** (**+65.3% total return** including the well-covered **5.16% cash dividend yield**). At `$25.60/sh`, Comcast trades at **4.82x LTM Adjusted EBITDA**, **6.79x LTM Adjusted P/E**, and an extraordinary **18.7% LTM Management FCF yield** (`$17.1B` LTM FCF; `15.4%` FY27E continuing FCF yield post-Versant)—pricing the stock at our Bear Case exit valuation (`$24.49/sh` at `5.25x` Bear FY30E EBITDA) and assigning virtually zero value to three concrete 2026–2027 value-unlocking inflections:
1. **Mid-2027 Tax-Free Spin-Off of NBCUniversal & Sky (`Form 8-K`, 2026-06-29):** Separates pure-play North American Connectivity & Platforms (led by returning CEO **Michael J. Angelakis**) from standalone global media/theme-parks leader **NBCUniversal + Sky** (led by **Michael J. Cavanagh**), while retaining up to a `19.9%` monetizable stake—directly attacking Comcast's ~2.5x–3.5x conglomerate multiple discount.
2. **Peacock Profitability & Studio/Parks Execution:** Following the January 2, 2026 Versant (`VSNT`) cable-networks spin-off and May 31, 2026 Sky Germany exit, **Peacock achieved two consecutive profitable quarters** (`+$189M` Q2 and `+$261M` Q3 2026 EBITDA at `48M` paid subs), Universal Studios crossed **$5 billion** at the 2026 global box office (*The Odyssey* ~$1.8B), and **Universal Epic Universe** provides multi-year attendance and hotel-rate runway once 2026 launch promotions normalize.
3. **Rapid Deleveraging Ahead of Separation:** Management retired **$11.6 billion of gross debt** in 9M 2026 (`$98.9B` -> `$87.4B`, Net Debt/EBITDA `2.36x` heading to `1.94x` by FY2030E), positioning both post-spin entities with pristine investment-grade balance sheets and enabling share buyback resumption (`$3.5B–$8.0B/yr`) in H2 2027–FY2030E.

---

## 2. DISCOUNTED CASH FLOW (DCF) VALUATION

### A. 3-Tranche Gross-Capitalization WACC Build (`WACC` Tab)
We compute WACC strictly on **gross capitalization** (`Market Cap E + Total Gross Debt D + Preferred Stock P`, excluding NCI, which is deducted separately in the equity bridge):

| WACC Component | Symbol | Value | Basis / Primary Source |
|---|---|---|---|
| Risk-Free Rate (10Y U.S. Treasury) | `Rf` | **4.92%** | Live `^TNX` (`4.923%`) via `yfinance` as of 2026-11-30 |
| Levered Equity Beta | `βL` | **0.95** | 5Y monthly empirical `0.68`, Blume `0.79`; conservatively set to `0.95` for broadband competition & leverage `[ASSUMPTION]` |
| U.S. Equity Risk Premium | `ERP` | **5.50%** | Institutional U.S. mature-market ERP `[ASSUMPTION]` |
| **Cost of Equity (CAPM)** | **`Ke`** | **10.15%** | `4.923% + 0.95 × 5.50%` |
| Pre-Tax Marginal Cost of Debt | `Kd` | **5.85%** | `4.92%` 10Y UST + `93 bps` A-/A3 IG refinancing spread (vs. `4.0%` historical coupon) `[ASSUMPTION]` |
| Marginal Corporate Tax Rate | `t` | **25.00%** | Combined U.S. federal (21%) + state/local (~4%) `[ASSUMPTION]` |
| **After-Tax Cost of Debt** | **`Kd(1-t)`** | **4.39%** | `5.85% × (1 - 25.0%)` |
| Equity Market Capitalization (`E`) | `E` | **$91,139.6M** | `3,560.1M` TSM diluted shares × `$25.60` (`We = 51.06%`) |
| Total Gross Debt (`D`) | `D` | **$87,366.0M** | Q3 2026 10-Q BS (`$3,560M` current + `$83,806M` noncurrent; `Wd = 48.94%`) |
| Preferred Stock (`P`) | `P` | **$0.0M** | Zero preferred stock issued (`Wp = 0.00%`) |
| **Weighted Average Cost of Capital** | **`WACC`** | **7.33%** | `(51.06% × 10.15%) + (48.94% × 4.39%) = 7.329%` |

### B. 5-Year Explicit Unlevered Free Cash Flow (UFCF) Projections (`DCF` Tab — Base Case `[ASSUMPTION]`)
Stock-Based Compensation (`~$1.4B/yr`) is **strictly expensed** in GAAP Operating Income (EBIT) and UFCF. Both PP&E CapEx (`9.4%` of rev) and Capitalized Software & Intangibles (`2.1%` of rev) are deducted as true economic maintenance/growth reinvestment:

| ($M) | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 5Y Total / Avg |
|---|---:|---:|---:|---:|---:|---:|
| **Consolidated Revenue** | **$121,175** | **$117,398** | **$118,743** | **$117,841** | **$118,412** | **$593,569** |
| **GAAP Operating Income (EBIT — SBC Expensed)** | **$18,506** | **$19,004** | **$19,478** | **$19,858** | **$20,394** | **$97,240** |
| *GAAP EBIT Margin (%)* | *15.3%* | *16.2%* | *16.4%* | *16.9%* | *17.2%* | *16.4%* |
| Less: Cash Taxes on EBIT (25.0%) | (4,626) | (4,751) | (4,870) | (4,965) | (5,099) | (24,310) |
| **NOPAT** | **$13,879** | **$14,253** | **$14,609** | **$14,894** | **$15,296** | **$72,930** |
| Plus: Depreciation & Amortization | 15,113 | 14,359 | 14,278 | 14,063 | 13,960 | 71,773 |
| Less: PP&E CapEx | (11,390) | (11,035) | (11,162) | (11,077) | (11,131) | (55,795) |
| Less: Capitalized Software & Intangibles | (2,484) | (2,465) | (2,494) | (2,475) | (2,487) | (12,405) |
| Plus / (Less): Change in NWC & Film/TV | 1,823 | (774) | (93) | (406) | (225) | 325 |
| **Unlevered Free Cash Flow (UFCF)** | **$16,941** | **$14,337** | **$15,138** | **$14,999** | **$15,413** | **$76,828** |
| *UFCF Margin (% of Revenue)* | *14.0%* | *12.2%* | *12.7%* | *12.7%* | *13.0%* | *12.9%* |
| Mid-Year Discount Period (`t - 0.5`) | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 | — |
| Mid-Year Discount Factor (`7.33%` WACC) | 0.9652 | 0.8993 | 0.8379 | 0.7807 | 0.7274 | — |
| **Present Value of Explicit UFCF** | **$16,352** | **$12,894** | **$12,684** | **$11,709** | **$11,212** | **$64,853** |

### C. Terminal Value & Enterprise-to-Equity Bridge (Dual Method)
- **Primary Perpetuity Growth Method (`g = 1.25%` Base, mid-year perpetuity discounting at `N - 0.5 = 4.5`):**
  - Undiscounted TV = `$15,413.4M × (1.0125) / (0.07329 - 0.0125) = $256,721.8M` -> **PV of TV = `$186,752.7M`**
  - **Implied Enterprise Value = `$64,852.7M + $186,752.7M = $251,605.3M`** (Implied Terminal Exit EV/FY30E EBITDA = **`7.47x`**, right in line with Cable/Telecom peers `7.1x–7.8x`!).
  - *TV `%` of EV Disclosure:* PV of Terminal Value represents **`74.2%`** of total DCF Enterprise Value (above the `50%–70%` mature-company diagnostic benchmark solely because `WACC = 7.33%` reflects Comcast's investment-grade ~49% debt capitalization and stable post-Epic Universe UFCF stream; per research integrity rules, we **do not artificially tune WACC or `g`** to suppress this diagnostic warning, and instead cross-check explicitly via Exit Multiple TV, SOTP, and Trading Comps).
- **Exit Multiple Cross-Check (`6.00x` FY30E Adj. EBITDA `$34,354M`, strictly end-of-year discounting at `N = 5.0`):**
  - Undiscounted Exit TV = `$206,124.0M` -> **PV of Exit TV (`1 / 1.07329^5.0`) = `$144,724.5M`** -> **Implied EV = `$209,577.1M`** -> **Implied Equity Value = `$137,531.1M`** -> **`$38.63/sh`** (`+50.9%` vs. spot).
- **Complete Equity Bridge (Perpetuity Primary):**
  - Implied EV **`$251,605.3M`** - Total Gross Debt **`$87,366.0M`** - Preferred **`$0.0M`** - NCI **`$138.0M`** (`$171M` Redeemable NCI - `$33M` Permanent NCI) + Cash **`$7,596.0M`** + Non-Operating Equity Investments **`$7,860.0M`** (primarily `$5.2B` Atairos) = **Implied Equity Value `$179,559.3M`** ÷ `3,560.1M` TSM diluted shares = **`$50.44/sh`** (`+97.0%` vs. `$25.60`). *(ASC 842 operating lease liabilities are excluded from EV debt because operating lease rent is fully expensed in UFCF.)*

### D. Live-Formula 5×5 DCF Sensitivity Matrices (`DCF` Tab)

**Table 1: Implied Share Price ($) — WACC vs. Perpetuity Terminal Growth (`g`)** *(Center cell = `$50.44`)*

| WACC \ Terminal Growth (`g`) | 0.25% | 0.75% | **1.25% (Base)** | 1.75% | 2.25% |
|---|---:|---:|---:|---:|---:|
| **6.33% (-100 bps)** | $52.55 | $57.70 | $63.87 | $71.38 | $80.73 |
| **6.83% (-50 bps)** | $47.19 | $51.48 | $56.55 | $62.61 | $70.00 |
| **7.33% (Base WACC)** | $42.58 | $46.21 | **[$50.44]** | $55.42 | $61.39 |
| **7.83% (+50 bps)** | $38.58 | $41.68 | $45.25 | $49.41 | $54.31 |
| **8.33% (+100 bps)** | $35.08 | $37.75 | $40.80 | $44.31 | $48.40 |

**Table 2: Implied Share Price ($) — WACC vs. Exit EV/EBITDA Multiple (EOY `N=5.0`)** *(Center cell = `$38.63`)*

| WACC \ Exit Multiple | 5.00x | 5.50x | **6.00x (Base)** | 6.50x | 7.00x |
|---|---:|---:|---:|---:|---:|
| **6.33% (-100 bps)** | $33.88 | $37.43 | $40.98 | $44.53 | $48.08 |
| **6.83% (-50 bps)** | $32.86 | $36.32 | $39.79 | $43.26 | $46.73 |
| **7.33% (Base WACC)** | $31.86 | $35.24 | **[$38.63]** | $42.02 | $45.41 |
| **7.83% (+50 bps)** | $30.88 | $34.19 | $37.50 | $40.81 | $44.12 |
| **8.33% (+100 bps)** | $29.93 | $33.17 | $36.40 | $39.64 | $42.87 |

---

## 3. SUM-OF-THE-PARTS (SOTP) VALUATION — MID-2027 SPIN-OFF CATALYST

Because Comcast formally announced on June 29, 2026 its intention to execute a tax-free spin-off of **NBCUniversal and Sky** in mid-2027, Sum-of-the-Parts is an indispensable valuation lens (`Valuation Summary` Tab):

| Segment / Asset | FY2027E Adj. EBITDA ($M) | Low Mult | Base Mult | High Mult | Base EV ($M) | Benchmark Rationale `[ASSUMPTION]` |
|---|---:|---:|---:|---:|---:|---|
| **Connectivity & Platforms (C&P)** | $30,254 | 5.00x | **5.75x** | 6.50x | **$173,962** | ~20% discount to Cable/Telco peer median (`7.23x`) for broadband competition |
| **Theme Parks (Universal / Epic Univ.)** | $3,145 | 8.50x | **10.50x** | 12.00x | **$33,024** | In line with Disney (`10.7x`) & United Parks (`8.4x`) destination scarcity |
| **Media (ex-Versant) & Studios** | $2,146 | 5.00x | **6.50x** | 8.00x | **$13,949** | Discount to Fox (`8.4x`) reflecting NBA amortization & Peacock scale |
| **Less: Corporate, C&E HQ & Elims** | $(2,033) | 6.50x | **6.00x** | 5.50x | **$(12,196)** | Capitalized corporate overhead drag |
| **Total Operating SOTP EV** | **$33,513** | **5.41x** | **6.23x** | **7.06x** | **$208,740** | Blended `6.23x` FY27E EBITDA (vs. `4.82x` spot) |
| Plus: Non-Op Investments (Atairos) & Cash | — | — | 1.0x | — | **+$15,456** | `$7,860M` Investments + `$7,596M` Cash |
| Less: Gross Debt & NCI | — | — | 1.0x | — | **$(87,504)** | `$87,366M` Debt + `$138M` NCI |
| **Pre-Discount SOTP Equity Value** | — | — | — | — | **$136,694** | **`$38.40/sh`** (`+50.0%` vs. spot) |
| Less: Dual-Class / Spin-Off Haircut | — | -15.0% | **-10.0%** | -5.0% | **$(13,669)** | Accounts for Class B control replication & separation friction |
| **Net SOTP Equity Value / Per Share** | — | **$24.71** | **$34.56** | **$44.92** | **$123,025** | **`$34.56/sh`** (`+35.0%` vs. spot) |

---

## 4. COMPARABLE COMPANY ANALYSIS (`Comparable Companies` Tab)

All peer financials are verified directly from SEC EDGAR XBRL filings (LTM Q3 2026 / FY2026 10-K) paired with live `2026-11-30` closing prices (`yfinance`):

| Company (Ticker) | Cohort | Price ($) | Mkt Cap ($M) | EV ($M) | LTM Rev ($M) | Rev YoY | LTM EBITDA ($M) | EBITDA Mgn | EV / EBITDA | LTM P/E | FCF Yield |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Charter (`CHTR`) | Cable / Telecom | $150.23 | $20,206 | $145,522 | $55,646 | +1.6% | $21,017* | 37.8% | 6.9x | 14.5x | 19.4% |
| Verizon (`VZ`) | Cable / Telecom | $47.25 | $196,021 | $358,269 | $139,387 | +0.9% | $48,589 | 34.9% | 7.4x | 11.9x | 11.5% |
| AT&T (`T`) | Cable / Telecom | $23.10 | $159,713 | $309,126 | $128,852 | +2.5% | $43,617 | 33.9% | 7.1x | 12.2x | 12.1% |
| T-Mobile (`TMUS`) | Cable / Telecom | $169.10 | $182,560 | $264,430 | $93,816 | +6.2% | $33,843 | 36.1% | 7.8x | 16.2x | 10.2% |
| Walt Disney (`DIS`) | Media / Parks | $128.59 | $226,190 | $271,089 | $102,344 | +8.4% | $25,333 | 24.8% | 10.7x | 22.8x | 4.7% |
| Fox Corp (`FOXA`) | Media / Parks | $66.83 | $27,534 | $29,710 | $17,959 | +4.9% | $3,541 | 19.7% | 8.4x | 13.3x | 8.0% |
| Netflix (`NFLX`) | Media / Parks | $61.58 | $261,241 | $268,150 | $49,735 | +10.1% | $15,957 | 32.1% | 16.8x | 17.7x | 4.4% |
| United Parks (`PRKS`) | Media / Parks | $39.01 | $1,861 | $4,100 | $1,642 | -1.3% | $487 | 29.7% | 8.4x | 14.9x | 8.1% |
| **Maximum** | — | — | — | — | — | **+10.1%** | — | **37.8%** | **16.8x** | **22.8x** | **19.4%** |
| **75th Percentile** | — | — | — | — | — | **+6.8%** | — | **35.2%** | **9.0x** | **16.5x** | **11.7%** |
| **Median (All 8 Peers)** | — | — | — | — | — | **+3.7%** | — | **33.0%** | **8.1x** | **14.7x** | **9.1%** |
| **25th Percentile** | — | — | — | — | — | **+1.4%** | — | **28.4%** | **7.3x** | **13.0x** | **7.2%** |
| **Minimum** | — | — | — | — | — | **-1.3%** | — | **19.7%** | **6.9x** | **11.9x** | **4.4%** |
| *Median — Cable/Telco (4)* | — | — | — | — | — | *+2.1%* | — | *35.5%* | *7.2x* | *13.4x* | *11.8%* |
| *Median — Media/Parks (4)* | — | — | — | — | — | *+6.7%* | — | *27.2%* | *9.6x* | *16.3x* | *6.3%* |
| **Comcast (`CMCSA`) LTM** | **Subject** | **$25.60** | **$91,140** | **$163,186** | **$123,005** | **-0.6%** | **$33,838** | **27.5%** | **4.8x** | **6.8x†** | **18.7%** |

*\*CHTR LTM Operating EBITDA adds back $6,326M non-cash 9M 2026 franchise impairment. †CMCSA LTM P/E uses Adjusted Net Income ($13,499M). Memo: Spun-off Versant Media Group (`VSNT`, excluded from continuing stats) trades at $35.83 (~3.2x EV/EBITDA, ~7.0x P/E).*

**Implied Comps Valuation (`FY2027E` Continuing Metrics):**
- **EV / FY2027E Adjusted EBITDA (`$33,513M`):** Applying **`5.50x / 6.25x / 7.00x`** (a ~14% Base discount to the `7.23x` Cable/Telco median and ~23% discount to the `8.10x` all-peer median) yields **`$31.54 / $38.60 / $45.66`**.
- **Forward P/E (`FY2027E` Adjusted EPS `$3.79`):** Applying **`7.5x / 9.0x / 10.5x`** (a ~25% Base discount to `VZ`/`T` `12.0x–12.2x`) yields **`$28.44 / $34.13 / $39.82`**.
- **Blended Trading Comps (50/50):** **`$29.99 / $36.36 / $42.74`**.

---

## 5. TARGET PRICE RECONCILIATION, SCENARIOS & CATALYSTS

### Weighted Valuation Reconciliation (`Valuation Summary` Tab)

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base | Implied vs. $25.60 |
|---|---:|---:|---:|---:|---:|---:|
| **DCF — Perpetuity Growth (`7.33%` WACC, `1.25%` g)** | $41.68 | **$50.44** | $62.61 | **40%** | **$20.18** | +97.0% |
| **Sum-of-the-Parts (SOTP — Mid-2027 Spin-Off, -10% Haircut)** | $24.71 | **$34.56** | $44.92 | **30%** | **$10.37** | +35.0% |
| **Trading Comparables (50/50 FY27E EV/EBITDA & Adj. P/E)** | $29.99 | **$36.36** | $42.74 | **30%** | **$10.91** | +42.0% |
| *DCF — Exit Multiple Cross-Check (`6.00x` FY30E, EOY `N=5.0`)* | *$34.19* | *$38.63* | *$43.26* | *0%* | *$0.00* | *+50.9%* |
| *52-Week Trading Range (NASDAQ: CMCSA)* | *$20.48* | *$25.60* | *$32.86* | *0%* | *$0.00* | *0.0%* |
| **Blended 12-Month Target Price (Unrounded)** | **$33.08** | **$41.45** | **$51.34** | **100%** | **$41.45** | **+61.9%** |
| **Headline 12-Month Target Price (Rounded)** | **$33.00** | **$41.00** | **$51.00** | — | **$41.00** | **+60.2% (+65.3% Total)** |

### Probability-Weighted Scenario Cross-Check
- **Bear Case (20% Probability | `$33.08` Blended Low; Standalone `Case=1` Exit DCF `$24.49` / Perp `$30.82`):** Domestic broadband revenue declines `-3.5%/yr` on persistent FWA/fiber losses (`-400k/yr`), C&P margin slips to `34.0%`, Parks margin stalls at `27.0%`, and spin-off friction triggers a 15% governance haircut. Weighted contribution: `$6.62`.
- **Base Case (60% Probability | `$41.45` Blended Base):** 5-year price guarantees narrow broadband churn toward zero by FY29E, Xfinity Mobile scales from `10.6M` to `16.4M+` lines, Peacock compounds EBITDA (`+$240M` FY26E -> `+$1.35B` FY30E), and mid-2027 NBCUniversal + Sky spin-off unlocks standalone valuation. Weighted contribution: `$24.87`.
- **Bull Case (20% Probability | `$51.34` Blended High; Standalone `Case=3` Exit DCF `$55.49` / Perp `$77.47`):** DOCSIS 4.0 returns domestic broadband to positive net adds (`+200k/yr`), Theme Parks hit `35.5%` EBITDA margin on Epic Universe operating leverage, and clean spin-off narrows governance discount to 5%. Weighted contribution: `$10.27`.
- **Probability-Weighted Expected Value:** `$6.62 + $24.87 + $10.27 =` **`$41.75/sh`** (`+63.1%`), tightly corroborating our **$41.00** rounded 12-month target price!

### Key Catalysts (Next 12–18 Months)
1. **Q4 2026 Earnings & FY2027 Outlook (Late January 2027):** First clean full-year post-Versant financial baseline, broadband net-loss stabilization confirmation, and updated balance-sheet debt allocation details for the NBCUniversal spin-off.
2. **Form 10 Filing for NBCUniversal + Sky Spin-Off (Q1–Q2 2027):** Discloses exact standalone historicals, capital structure/leverage allocation between RemainCo Comcast and SpinCo NBCUniversal, and 19.9% retained-stake monetization structure.
3. **Completion of Tax-Free NBCUniversal + Sky Spin-Off & CEO Transition (Mid-2027):** Michael Angelakis assumes CEO of pure-play RemainCo Comcast; Michael Cavanagh launches standalone NBCUniversal + Sky; share repurchase suspension lifts.
4. **Epic Universe Year-2 Normalization & Universal Kids Resort (Frisco, TX) Launch (2027):** Theme Parks EBITDA margin inflection as initial launch expenses and promotional admissions lap.
5. **Resumption of Share Repurchases (`$3.5B–$8.0B/yr`, H2 2027):** Restores a 4%–8% annual share-count tailwind atop the 5.16% cash dividend yield.

### Key Risks to Target Price
- **Broadband Net Loss Re-Acceleration:** Every `-100 bps` of annual domestic broadband revenue shortfall trims FY30E EBITDA by ~$200M (~`$0.50–$0.70/sh` equity impact).
- **Spin-Off Delay, Cancellation, or Unfavorable Tax Ruling:** Failure to execute the mid-2027 separation would re-entrench the conglomerate discount toward `4.5x–5.0x` EV/EBITDA (`$22–$26/sh`).
- **Interest Rate Spike (+100 bps WACC to `8.33%`):** Lowers Base Perpetuity DCF from `$50.44` to `$40.80` (`-19%`) and raises long-term refinancing costs on Comcast's `$87.4B` gross debt load.
- **Peacock / NBA Cost Overruns or Box Office Slump:** Could push Media EBITDA back toward breakeven in non-Olympic FY2027E.

---
*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). All forward projections are tagged `[ASSUMPTION]`.*
