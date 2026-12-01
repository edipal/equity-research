DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)
VALUATION ANALYSIS: Lockheed Martin Corporation (NYSE: LMT)
Date: 2026-11-30 (Market Data as of 2026-11-27 Close)
Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]

---

## 1. EXECUTIVE VALUATION SUMMARY & RATING

We initiate coverage on **Lockheed Martin Corporation (NYSE: LMT)** with a **HOLD** rating and a **12-Month Price Target of $664** (blended unrounded **$664.02**), implying **+9.6% price upside** from the November 27, 2026 NYSE closing price of **$605.88** (and **+12.0% total expected return** inclusive of LMT's $14.40 annualized dividend, yielding 2.38%). Under our standardized institutional rating scale (**BUY >= +15.0%**, **HOLD -10.0% to +15.0%**, **SELL <= -10.0%**), Lockheed Martin's risk-reward sits firmly in **HOLD** territory after a +30.9% trailing 12-month rally ($437.25–$692.00 52-week range) that has already priced in much of its record $292.0 billion backlog inflection.

| Headline Valuation Metric | Value | Source / Basis |
|---|---:|---|
| **Rating (Standardized Scale)** | **HOLD** | Implied price return +9.6% (within -10.0% to +15.0% HOLD band) |
| **Current Share Price (2026-11-27 Close)** | **$605.88** | NYSE / Yahoo Finance close on 2026-11-27 |
| **12-Month Price Target (Rounded / Raw)** | **$664** ($664.02) | 50% DCF Perpetuity + 25% EV/FY27E EBITDA + 25% FY27E P/E |
| **Implied 12-Month Price / Total Return** | **+9.6% / +12.0%** | Includes $14.40/sh annualized dividend (2.38% yield) |
| **52-Week Trading Range** | **$437.25 – $692.00** | NYSE / Yahoo Finance intraday 52W range through 2026-11-27 |
| **Fully Diluted Shares (TSM)** | **232.005M** | 231.005M basic (Oct 19, 2026 10-Q) + 1.000M RSUs/PSUs (0 options) |
| **Diluted Market Capitalization** | **$140,567M** | $605.88 × 232.005M fully diluted shares |
| **Total Gross Financial Debt** | **$20,498M** | Q3 2026 Form 10-Q (excl. ASC 842 operating leases) |
| **Cash & Cash Equivalents (Reported Q3 2026)** | **$5,960M** | Q3 2026 Form 10-Q ($3.45B Ultra Maritime closed Oct 26, 2026 — see note) |
| **Current Enterprise Value (EV)** | **$155,105M** | Market Cap + Gross Debt ($20,498M) - Cash ($5,960M) |
| **WACC / Terminal Growth Rate (g)** | **7.68% / 2.50%** | Gross-cap WACC (87.27% E / 12.73% D); EOY discounting (t = 5.0) |
| **Exit EV/EBITDA Cross-Check Multiple** | **13.5x** | Applied to FY2030E GAAP EBITDA ($14,795M), discounted at EOY t = 5.0 |

*Note on Ultra Maritime Solutions ($3,450M, closed October 26, 2026): Because Ultra Maritime was a private Advent International portfolio company whose standalone audited financials have not yet been disaggregated by Lockheed Martin, our intrinsic DCF values LMT's standalone organic cash flows against Q3 2026 reported balance-sheet cash ($5,960M)—effectively treating the $3.45B cash deployment as NPV-neutral at closing cost (zero double-counting of cash vs. acquired EBITDA). On our 3-statement Balance Sheet and Cash Flow Statement, the $3,450M outflow is reflected in FY2026E Investing Cash Flow and Goodwill/Intangibles ($2,450M/$1,000M [ASSUMPTION]).*

---

## 2. WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD

We construct LMT's WACC strictly on a **gross-capitalization basis (`E + D + P`)** per institutional standards, ensuring non-negative weights summing to 100.00% (`WACC` tab of `LMT_Financial_Model_2026-11-30.xlsx`):

| WACC Component | Value | Source / Methodology |
|---|---:|---|
| **Risk-Free Rate (Rf)** | **4.94%** | U.S. 10-Year Treasury Yield (`^TNX` close 4.936% on 2026-11-27) |
| Raw 5Y Monthly Beta (Memo) | 0.105x | Distorted low by counter-cyclical geopolitical defense rallies (yfinance: 0.081x) |
| **Applied Equity Beta** | **0.65x** | Blume/sector-normalized defense-prime fundamental beta `[ASSUMPTION]` |
| **Equity Risk Premium (ERP)** | **5.00%** | Institutional U.S. implied ERP (Damodaran / Kroll benchmark) `[ASSUMPTION]` |
| **Cost of Equity (Ke = Rf + Beta × ERP)** | **8.19%** | 4.94% + (0.65 × 5.00%) |
| **Pre-Tax Marginal Cost of Debt (Kd)** | **5.45%** | 4.94% 10Y UST + 51 bps A-/A3 credit spread (July 2025 10Y notes @ 5.00%) `[ASSUMPTION]` |
| **Marginal Corporate Tax Rate** | **23.00%** | 21.0% federal statutory + 2.0% net state tax shield `[ASSUMPTION]` |
| **After-Tax Cost of Debt** | **4.20%** | 5.45% × (1 - 23.00%) |
| **Equity Weight (`E / (E + D + P)`)** | **87.27%** | $140,567M Market Cap / $161,065M Gross Capitalization |
| **Gross Debt Weight (`D / (E + D + P)`)** | **12.73%** | $20,498M Gross Debt / $161,065M Gross Capitalization |
| **Preferred Weight (`P / (E + D + P)`)** | **0.00%** | $0M Preferred Stock (FY2025 10-K, Note 12) |
| **Weighted Average Cost of Capital (WACC)** | **7.68%** | `(87.27% × 8.19%) + (12.73% × 4.20%)` |

---

## 3. DISCOUNTED CASH FLOW (DCF) VALUATION

### Explicit 5-Year Unlevered Free Cash Flow Projections (Base Case, $M) `[ASSUMPTION]`

All explicit UFCF lines link directly to our integrated 3-statement model (`Income Statement`, `Cash Flow Statement`, `Balance Sheet`). **Stock-Based Compensation (SBC, ~0.44% of revenue / $357M–$453M/yr) is kept strictly expensed in GAAP EBIT and UFCF**—never added back. Explicit UFCFs and Terminal Value are discounted using **End-of-Year (EOY) discounting (`t = 1.0 .. 5.0`; Terminal Value at `t = 5.0`)**:

| UFCF Bridge ($M) | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 5Y CAGR / Sum |
|---|---:|---:|---:|---:|---:|---:|
| **Total Revenue** | **$81,246** | **$87,108** | **$92,571** | **$97,874** | **$102,886** | **+6.1%** (4Y) / **+6.5%** (5Y) |
| **GAAP Operating Income (EBIT — SBC Expensed)** | **$9,607** | **$10,322** | **$11,123** | **$11,857** | **$12,532** | **+6.9%** |
| *GAAP EBIT Margin %* | *11.8%* | *11.9%* | *12.0%* | *12.1%* | *12.2%* | *+35 bps* |
| Effective Tax Rate % | 15.6% | 16.0% | 16.5% | 16.5% | 16.5% | — |
| Less: Cash Taxes on EBIT | ($1,499) | ($1,652) | ($1,835) | ($1,956) | ($2,068) | — |
| **NOPAT** | **$8,109** | **$8,671** | **$9,288** | **$9,901** | **$10,464** | **+6.6%** |
| Plus: Depreciation & Amortization | $1,755 | $1,969 | $2,092 | $2,192 | $2,263 | — |
| *Memo: GAAP EBITDA (EBIT + D&A)* | *$11,362* | *$12,291* | *$13,215* | *$14,050* | *$14,795* | *+6.8%* |
| Less: Capital Expenditures (Munitions Ramp) | ($2,202) | ($2,613) | ($2,685) | ($2,545) | ($2,469) | — |
| Less: Increase / (Decrease) in Net Working Capital (-ΔNWC) | ($154) | ($75) | ($3) | $40 | $89 | — |
| **Unlevered Free Cash Flow (UFCF)** | **$7,508** | **$7,951** | **$8,693** | **$9,588** | **$10,347** | **+8.4%** |
| *UFCF Margin % of Revenue* | *9.2%* | *9.1%* | *9.4%* | *9.8%* | *10.1%* | — |
| EOY Discount Period (`t`) | 1.0 | 2.0 | 3.0 | 4.0 | 5.0 | — |
| Discount Factor (`1 / (1 + 7.68%)^t`) | 0.9287 | 0.8624 | 0.8009 | 0.7438 | 0.6907 | — |
| **Present Value of Explicit UFCF** | **$6,972** | **$6,857** | **$6,962** | **$7,131** | **$7,147** | **$35,069** |

*Source: `LMT_Financial_Model_2026-11-30.xlsx` (`DCF` tab). All forward figures are `[ASSUMPTION]`.*

### Terminal Value, TV Concentration Disclosure & Equity Bridge

| Valuation Bridge ($M, except $/sh) | Perpetuity Growth (Primary, g = 2.50%) | Exit Multiple (Cross-Check, 13.5x) |
|---|---:|---:|
| PV of Explicit 5-Year UFCFs (FY2026E–FY2030E) | $35,069 | $35,069 |
| Undiscounted Terminal Value (at EOY t = 5.0) | $204,674 | $199,732 |
| Terminal Value Discount Factor (EOY `t = 5.0`) | 0.6907x | 0.6907x |
| **Present Value of Terminal Value (PV of TV)** | **$141,368** | **$137,955** |
| **Implied Enterprise Value (EV)** | **$176,437** | **$173,024** |
| *Terminal Value % of Enterprise Value (Diagnostic)* | *80.1%* | *79.7%* |
| *Implied Terminal EV/EBITDA / Implied Perpetual g* | *13.8x* | *2.38%* |
| Less: Total Gross Financial Debt (Q3 2026 10-Q) | ($20,498) | ($20,498) |
| Less: Preferred Stock & NCI | $0 | $0 |
| Plus: Cash & Cash Equivalents (Q3 2026 10-Q) | $5,960 | $5,960 |
| **Implied Equity Value** | **$161,899** | **$158,486** |
| Fully Diluted Shares Outstanding (M) | 232.005 | 232.005 |
| **Implied Share Price ($/sh)** | **$697.83** | **$683.11** |
| **Implied Upside vs. Current Price ($605.88)** | **+15.2%** | **+12.8%** |

*Source: `LMT_Financial_Model_2026-11-30.xlsx` (`DCF` tab). All forward figures are `[ASSUMPTION]`.*

### Terminal Value Concentration Diagnostic Disclosure
Per institutional modeling discipline, **Terminal Value represents 80.1% of Implied Enterprise Value** in our Perpetuity Growth DCF—exceeding the generic 50%–70% mature-company benchmark. **We intentionally retain our fundamental WACC (7.68%) and terminal growth rate (2.50%, well below the 4.94% 10-Year U.S. Treasury yield) rather than artificially tuning parameters to clear a diagnostic warning.** The elevated TV share reflects two fundamental defense-prime realities: (1) front-loaded FY2026E–FY2028E munitions factory CapEx ($2.2B–$2.7B/yr, peaking at 3.0% of revenue) depresses near-term explicit cash flows before post-2029 FCF inflects past $10B+/yr, and (2) Lockheed Martin's core franchises (F-35 40-year sustainment, Trident II D5 past 2040, 8.8-year MFC backlog) have multi-decade cash-flow duration. Crucially, our independent **Exit EV/EBITDA cross-check (13.5x FY30E EBITDA, EOY t=5.0) yields $683.11/sh** (implying a conservative 2.38% perpetual `g`—within 2.1% of Perpetuity DCF's $697.83/sh), confirming the economic soundness of our terminal valuation.

### 5×5 Live DCF Sensitivity Matrix — WACC vs. Terminal Growth Rate (`$/sh`)

| WACC \ Terminal g | **2.00%** | **2.25%** | **2.50% (Base)** | **2.75%** | **3.00%** |
|---|---:|---:|---:|---:|---:|
| **6.68%** (-100 bps) | $795.99 | $837.48 | $883.93 | $936.28 | $995.74 |
| **7.18%** (-50 bps) | $711.27 | $744.33 | $780.92 | $821.64 | $867.23 |
| **7.68% (Base)** | $641.49 | $668.36 | **$697.83** | $730.28 | $766.19 |
| **8.18%** (+50 bps) | $583.03 | $605.23 | $629.39 | $655.76 | $684.68 |
| **8.68%** (+100 bps) | $533.35 | $551.94 | $572.04 | $593.84 | $617.55 |

*Source: `LMT_Financial_Model_2026-11-30.xlsx` (`DCF` tab, live `SUMPRODUCT` cells `C55:G59`). Highlighted center cell `$697.83` matches Base Case DCF exactly (`$0.00` variance). Core ±50 bps WACC / ±25 bps g range = **$605.23 – $821.64**.*

---

## 4. COMPARABLE COMPANY ANALYSIS (CORE DEFENSE PRIMES)

We benchmark Lockheed Martin against **seven core global defense prime peers** (`NOC`, `GD`, `RTX`, `LHX`, `HII`, `LDOS`, `BAESY`), using market data as of the November 27, 2026 close (Yahoo Finance). **The Boeing Company (`BA`)** is displayed for reference only and excluded from quartile statistics due to commercial aerospace turnaround distortions (2.1% EBITDA margin, 80.8x forward P/E).

| Company (Ticker) | Price ($) | Market Cap ($M) | EV ($M) | LTM Rev ($M) | FY27E Rev ($M) | LTM EBITDA Margin | EV / LTM Rev | EV / LTM EBITDA | EV / FY27E EBITDA | FY27E Fwd P/E |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Northrop Grumman (`NOC`) | $561.47 | $79,765 | $93,420 | $43,591 | $46,910 | 16.8% | 2.14x | 12.8x | 11.9x | 18.8x |
| General Dynamics (`GD`) | $363.36 | $98,188 | $102,683 | $56,520 | $59,850 | 12.1% | 1.82x | 15.1x | 14.2x | 19.1x |
| RTX Corporation (`RTX`) | $198.48 | $267,837 | $299,280 | $95,987 | $105,140 | 17.7% | 3.12x | 17.6x | 16.1x | 24.5x |
| L3Harris (`LHX`) | $266.09 | $49,546 | $59,495 | $23,333 | $25,280 | 18.2% | 2.55x | 14.0x | 12.9x | 19.5x |
| Huntington Ingalls (`HII`) | $304.48 | $11,998 | $14,540 | $13,530 | $14,500 | 9.2% | 1.07x | 11.7x | 10.9x | 14.8x |
| Leidos (`LDOS`) | $131.78 | $16,076 | $22,063 | $17,795 | $18,530 | 13.5% | 1.24x | 9.2x | 8.8x | 11.1x |
| BAE Systems (`BAESY`) | $100.96 | $73,759 | $80,668 | $29,380 | $36,260 | 12.8% | 2.75x | 21.5x | 17.4x | 19.5x |
| **Maximum** | — | — | — | — | — | **18.2%** | **3.12x** | **21.5x** | **17.42x** | **24.53x** |
| **75th Percentile** | — | — | — | — | — | **17.2%** | **2.65x** | **16.4x** | **15.16x** | **19.48x** |
| **Median (Core Defense Primes)** | — | — | — | — | — | **13.5%** | **2.14x** | **14.0x** | **12.95x** | **19.13x** |
| **25th Percentile** | — | — | — | — | — | **12.4%** | **1.53x** | **12.2x** | **11.40x** | **16.80x** |
| **Minimum** | — | — | — | — | — | **9.2%** | **1.07x** | **9.2x** | **8.79x** | **11.15x** |
| **Lockheed Martin (`LMT` — Model)** | **$605.88** | **$140,567** | **$155,105** | **$79,116** | **$87,108** | **13.9%** | **1.96x** | **14.1x** | **12.62x** | **18.20x** |
| *Boeing (`BA` — Ref., Excl.)* | *$167.24* | *$132,529* | *$160,341* | *$94,913* | *$109,270* | *2.1%* | *1.69x* | *79.7x* | *69.2x* | *80.8x* |

*Source: Yahoo Finance market data as of 2026-11-27 close; `LMT_Financial_Model_2026-11-30.xlsx` (`Comparable Companies` tab).*

### Relative Multiple Assessment
Lockheed Martin currently trades at **12.62x EV/FY27E EBITDA** and **18.20x FY27E Forward P/E**—a modest **-2.5% discount to peer median EV/FY27E EBITDA (12.95x)** and a **-4.9% discount to peer median FY27E P/E (19.13x)**. Applying Core Defense Prime quartiles to LMT's Base Case FY27E EBITDA ($12,291M) and FY27E Diluted EPS ($33.30, matching consensus $33.30 exact) yields:
- **EV / FY27E EBITDA (25th / Median / 75th = 11.40x / 12.95x / 15.16x):** **$541.35 – $623.34 – $740.69**
- **FY27E Forward P/E (25th / Median / 75th = 16.80x / 19.13x / 19.48x):** **$559.22 – $637.10 – $648.78**

We assign peer-median multiples without an aggressive premium because LMT's superior $292.0 billion backlog visibility is balanced by (a) Executive Order 14372's buyback freeze, (b) lower consolidated EBITDA margins (13.9% vs. RTX 17.7%, LHX 18.2%, NOC 16.8%), and (c) residual fixed-price classified execution overhang after FY2024–FY2025 losses.

---

## 5. MULTI-METHODOLOGY VALUATION RECONCILIATION & SCENARIO CROSS-CHECK

### Blended 12-Month Price Target (Football Field Inputs)

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight % | Weighted Base ($) | Role |
|---|---:|---:|---:|---:|---:|---|
| **DCF — Perpetuity Growth (7.68% WACC, 2.50% g, EOY)** | $605.23 | **$697.83** | $821.64 | **50%** | $348.92 | Primary Intrinsic |
| DCF — Exit EV/EBITDA Multiple (13.5x FY30E, EOY) | $624.37 | $683.11 | $744.34 | 0% | $0.00 | Cross-Check |
| **Trading Comps — Core Defense EV / FY27E EBITDA** | $541.35 | **$623.34** | $740.69 | **25%** | $155.84 | Primary Relative |
| **Trading Comps — Core Defense FY27E Forward P/E** | $559.22 | **$637.10** | $648.78 | **25%** | $159.28 | Primary Relative |
| 52-Week Trading Range (Through 2026-11-27) | $437.25 | $605.88 | $692.00 | 0% | $0.00 | Market Reference |
| Precedent A&D M&A (13.0x–16.0x LTM EBITDA)* | $553.82 | $624.95 | $696.08 | 0% | $0.00 | Cross-Check Only |
| **Blended 12-Month Price Target (Weighted)** | **$577.76** | **$664.02** | **$758.18** | **100%** | **$664.02 → $664** | **HOLD (+9.6%)** |

*\*Precedent A&D M&A (UTC/Raytheon, L3/Harris, NOC/Orbital ATK) is assigned 0% weight because U.S. antitrust policy strictly precludes a mega-cap defense prime takeover of Lockheed Martin.*

### Bear / Base / Bull Probability-Weighted Scenario Cross-Check

| Scenario (Dynamic `Case` Switch) | Prob. % | FY25–30E Rev CAGR | FY30E Seg. OM % | DCF Perp ($/sh) | Blended Value ($/sh) | Weighted Contrib. ($) | Implied Return % |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case = 1`)** | 25% | 3.65% | 10.35% | $467.83 | **$500.44** | $125.11 | -17.4% |
| **Base Case (`Case = 2`)** | 50% | 6.51% | 11.69% | $697.83 | **$664.02** | $332.01 | +9.6% |
| **Bull Case (`Case = 3`)** | 25% | 8.57% | 12.79% | $939.02 | **$818.37** | $204.59 | +35.1% |
| **Probability-Weighted Expected Value** | **100%** | **6.31%** | **11.63%** | **$693.13** | **$661.71** | **$661.71** | **+9.2%** |

*Source: `LMT_Financial_Model_2026-11-30.xlsx` (`Valuation Summary` & `Scenarios` tabs). Probability-weighted expected value ($661.71) aligns within 0.35% ($2.31/sh) of our Blended 12-Month Price Target ($664.02) and tightly corroborates Street consensus ($660.86 across 22 analysts).*

---

## 6. CATALYSTS & RISKS TO PRICE TARGET

### Key 12-Month Catalysts
1. **Q4 2026 Earnings & Initial FY2027 Guidance (Late January 2027):** First consolidated financial outlook incorporating **Ultra Maritime Solutions** (closed October 26, 2026), FY2027 CapEx peak trajectory, and updated EO 14372 capital-return posture.
2. **F-35 Lots 20–22 Contract Definitization (H1 2027):** Resolving the Q3 2026 Lot 20 advance acquisition funding shortfall will unlock trapped Contract Assets ($16.90B) and remove a primary cash-flow overhang.
3. **FY2027 U.S. NDAA & Defense Appropriations Enactment (Q4 2026 – Q1 2027):** Final Congressional resolution on F-35 procurement quantities, Golden Dome funding allocations ($24.4B mandatory seed + FY27 appropriations), and multi-year munitions authorities.
4. **PAC-3 MSE / THAAD / PrSM Production Ramp Milestones (FY2027):** Demonstrating quarterly MFC delivery acceleration toward 2,000 PAC-3/yr while holding segment margins >= 14.2%.
5. **EO 14372 Buyback Relief / Dividend Growth (H2 2027 – FY2028):** Any regulatory clarity allowing partial resumption of share repurchases alongside sustained 4%–5% annual dividend growth would catalyze multiple re-rating toward 19.5x–20.0x P/E.

### Key Upside & Downside Risks to Target
- **Downside Risks (Bear Case $500):** Renewed fixed-price reach-forward losses on classified Aeronautics/MFC programs; full-year FY2027 Continuing Resolution trimming F-35 buys; prolonged F-35 Lot 20 working capital drag; solid rocket motor supply bottlenecks capping MFC growth below 10%; or additional ULA JV cash injections beyond the $750M debt guarantee.
- **Upside Risks (Bull Case $818):** Faster-than-modeled MFC factory throughput lifting FY27E–FY28E revenue >$90B/$98B with MFC margins >15%; major Golden Dome Space/RMS interceptor awards; accretive Ultra Maritime synergies; or earlier EO 14372 buyback resumption in FY2027E.
