DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)
VALUATION ANALYSIS: Vertex Pharmaceuticals Incorporated (NASDAQ: VRTX)
Date: November 28, 2026
Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]
Model Reference: `research/companies/VRTX/models/VRTX_Financial_Model_2026-11-28.xlsx`

---

## 1. EXECUTIVE VALUATION SUMMARY & RATING

We initiate coverage of **Vertex Pharmaceuticals Incorporated (NASDAQ: VRTX)** with a **HOLD** rating and a **12-month Price Target of $510.00** (blended unrounded value: $508.65), implying **-4.6% expected total return** from the November 27, 2026 closing share price of **$534.57** (standardized rating scale: **Buy** >= +15.0%, **Hold** -10.0% to +15.0%, **Sell** <= -10.0%).

Vertex possesses arguably the widest single-disease moat in large-cap biopharma—a virtual monopoly in cystic fibrosis (CF) protected by composition-of-matter patents through 2037 (TRIKAFTA) and 2039 (ALYFTREK)—and is executing a bold five-pillar diversification across gene editing (CASGEVY), non-opioid pain (JOURNAVX), rare endocrinology (PALSONIFY/atumelnant via the $10.0B Crinetics acquisition closed September 1, 2026), and nephrology (povetacicept/inaxaplin). However, at **$534.57** (~27.2x our FY2027E Non-GAAP EPS of $19.62 and 10.2x LTM EV/Revenue vs. large-cap biopharma peer medians of 16.9x Forward P/E and 6.6x EV/Revenue), the stock already prices in clean multi-franchise execution. With 10-year U.S. Treasury yields elevated at **4.94%** (driving an **8.56% WACC**), **$9.06 billion** in net cash just deployed for Crinetics alongside a **$4.50 billion** floating-rate term loan, and the FDA's November 25, 2026 **three-month PDUFA extension for povetacicept** in IgA nephropathy (to February 28, 2027), near-term risk/reward is balanced. We view pullbacks toward our intrinsic Perpetuity DCF value (~$470–$485/share) or clean de-risking of 2027 clinical/regulatory catalysts (povetacicept approval, inaxaplin interim analysis, JOURNAVX DPN Phase 3) as more compelling entry points.

### Headline Valuation Snapshot

| Valuation Parameter | Value | Source / Basis |
|---|---|---|
| **Standardized Rating** | **HOLD** | Implied 12M return -4.6% (within -10% to +15% band) |
| **Current Share Price (2026-11-27)** | **$534.57** | NASDAQ closing price (Yahoo Finance) |
| **12-Month Price Target** | **$510.00** | Rounded from $508.65 weighted blended valuation |
| **52-Week Trading Range** | **$412.27 – $571.75** | Yahoo Finance as of November 27, 2026 |
| **TSM Fully Diluted Shares** | **257.56M** | 253.50M basic + 3.274M RSUs/PSUs + 0.786M TSM options |
| **Implied Market Capitalization (E)** | **$137,683.8M ($137.7B)** | $534.57 × 257.56M diluted shares |
| **Total Gross Debt (D, excl. OpLeases)** | **$4,598.6M ($4.6B)** | Q3'26 10-Q: $4,496.6M Term Loan + $102.0M Finance Leases |
| **Cash, Cash Equiv. & Marketable Sec.** | **$9,821.2M ($9.8B)** | Q3'26 10-Q: $4,979.3M Cash + $1,324.0M ST + $3,517.9M LT |
| **Strategic Equity Investments** | **$88.0M** | Q3'26 10-Q Note F (non-marketable equity securities) |
| **Net Debt / (Net Cash)** | **$(5,310.6)M ($5.3B Net Cash)** | Gross Debt less Cash/Mkt Sec & Strategic Equity Inv. |
| **Current Enterprise Value (EV)** | **$132,373.2M ($132.4B)** | MCap + Gross Debt - Cash/Mkt Sec - Equity Investments |
| **Bear / Base / Bull 12M Targets** | **$385 / $510 / $630** | Verified Case 1 ($383.68) / Case 2 ($508.65) / Case 3 ($628.59) |
| **Probability-Weighted Expected Value** | **$507.39 (-5.1%)** | 25% Bear / 50% Base / 25% Bull (`SUMPRODUCT` reconciled) |

---

## 2. WEIGHTED AVERAGE COST OF CAPITAL (WACC)

Per institutional DCF standards (`WACC` tab of `VRTX_Financial_Model_2026-11-28.xlsx`), we construct Vertex's WACC on a **3-tranche gross-capitalization basis (`E + D + P`)**, strictly avoiding negative net-debt weights and excluding ASC 842 operating lease liabilities ($1,981.8M LT operating leases as of Q3 2026) because lease rent is already expensed inside GAAP EBIT and UFCF.

| WACC Component | Value | Source / Methodology Rationale |
|---|---|---|
| Risk-Free Rate (`Rf`) | **4.94%** | U.S. 10-Year Treasury Yield (`^TNX`) close on November 27, 2026 |
| Raw 5-Year Historical Beta (Memo) | 0.28 | Yahoo Finance 5Y monthly beta (low correlation with tech-heavy S&P 500) |
| Blume-Adjusted Beta (Memo) | 0.52 | Standard Blume formula (`0.67 × 0.28 + 0.33`) |
| **Applied Large-Cap Biopharma Beta** | **0.75** | `[ASSUMPTION]` Institutional sector beta pricing patent-cliff, binary clinical & IRA risk |
| Equity Risk Premium (`ERP`) | **5.00%** | `[ASSUMPTION]` U.S. implied ERP (Damodaran/Kroll institutional benchmark) |
| **Cost of Equity (`Ke`)** | **8.69%** | `4.94% + (0.75 × 5.00%)` |
| Pre-Tax Cost of Debt (`Kd`) | **5.75%** | Q3 2026 10-Q Note M: 2026 Term Loan at SOFR (~4.50%) + 125 bps spread |
| Marginal Corporate Tax Rate | **21.00%** | `[ASSUMPTION]` U.S. federal statutory corporate rate |
| **After-Tax Cost of Debt** | **4.54%** | `5.75% × (1 - 21.0%)` |
| Cost of Preferred Stock (`Kp`) | **0.00%** | $0 preferred stock outstanding per Q3 2026 10-Q |
| Equity Weight (`E / (E + D + P)`) | **96.77%** | `$137,683.8M / $142,282.4M` |
| Debt Weight (`D / (E + D + P)`) | **3.23%** | `$4,598.6M / $142,282.4M` |
| Preferred Weight (`P / (E + D + P)`) | **0.00%** | `$0.0M / $142,282.4M` (Weights Sum = **100.00%**) |
| **Weighted Average Cost of Capital (`WACC`)** | **8.56%** | `(96.77% × 8.69%) + (3.23% × 4.54%)` |

*Analytical Note on Beta:* Using Vertex's raw 5-year statistical beta of 0.28 would produce a 6.34% Cost of Equity—only 140 bps above the risk-free 10Y Treasury—grossly understating biopharma regulatory, binary pipeline, and long-term LOE risk. Applying a fundamental large-cap biopharma beta of 0.75 yields a disciplined 8.56% WACC, while our 5×5 sensitivity grid explicitly brackets WACC from 7.56% to 9.56%.

---

## 3. DISCOUNTED CASH FLOW (DCF) VALUATION

Our 5-year explicit DCF (`DCF` tab) rolls forward to **FY2027E–FY2031E** because the valuation date (November 28, 2026) sits within one month of FY2026 year-end (with Q1–Q3 2026 actuals already realized on the September 30, 2026 balance sheet). All explicit UFCF inputs link live from our integrated 3-statement model (`Income Statement`, `Cash Flow Statement`, `Balance Sheet`) and single workbook `Case` selector (`Scenarios!C4`). **Stock-Based Compensation (SBC) is strictly retained as a real operating expense inside GAAP EBIT and UFCF**—never added back.

### Base Case 5-Year Explicit UFCF Projections ($M) `[ASSUMPTION]`

| Line Item ($M) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5-Year Sum |
|---|---|---|---|---|---|---|
| Total Revenue | $14,430.0 | $16,130.0 | $18,140.0 | $20,230.0 | $22,150.0 | $91,080.0 |
| **GAAP EBIT (SBC Expensed)** | **$5,232.4** | **$6,334.3** | **$7,668.3** | **$8,994.0** | **$10,282.6** | **$38,511.6** |
| Effective Tax Rate (%) | 21.0% | 21.0% | 21.0% | 21.0% | 21.0% | — |
| Less: Cash Taxes on EBIT | $(1,098.8) | $(1,330.2) | $(1,610.3) | $(1,888.7) | $(2,159.3) | $(8,087.4) |
| **NOPAT** | **$4,133.6** | **$5,004.1** | **$6,058.0** | **$7,105.3** | **$8,123.3** | **$30,424.2** |
| Plus: D&A (incl. $205M/yr Crinetics Amort.) | $450.0 | $480.0 | $510.0 | $540.0 | $570.0 | $2,550.0 |
| *Memo: GAAP EBITDA* | *$5,682.4* | *$6,814.3* | *$8,178.3* | *$9,534.0* | *$10,852.6* | *$41,061.6* |
| Less: Capital Expenditures (3.3% of Rev) | $(476.2) | $(532.3) | $(598.6) | $(667.6) | $(731.0) | $(3,005.6) |
| Less: Change in Net Working Capital (ΔNWC) | $(384.7) | $(121.1) | $(218.7) | $(241.1) | $(315.5) | $(1,281.2) |
| **Unlevered Free Cash Flow (UFCF)** | **$3,722.7** | **$4,830.7** | **$5,750.6** | **$6,736.6** | **$7,646.8** | **$28,687.4** |
| *UFCF Margin (%)* | *25.8%* | *29.9%* | *31.7%* | *33.3%* | *34.5%* | — |
| Mid-Year Discount Period (`t - 0.5`) | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 | — |
| Discount Factor (`WACC = 8.56%`) | 0.9598 | 0.8841 | 0.8144 | 0.7502 | 0.6911 | — |
| **Present Value of Explicit UFCF** | **$3,572.9** | **$4,270.9** | **$4,683.4** | **$5,053.9** | **$5,285.6** | **$22,866.7** |

### Terminal Value & Enterprise-to-Equity Bridge ($M, except per share)

| Bridge Line Item | Perpetuity Growth (Primary) | Exit Multiple (Cross-Check) |
|---|---|---|
| PV of Explicit 5-Year UFCFs (FY2027E–FY2031E) | $22,866.7 | $22,866.7 |
| Terminal Assumption (`[ASSUMPTION]`) | **g = 2.75%** | **16.5x FY31E EBITDA** |
| Undiscounted Terminal Value | $135,332.0 | $179,067.9 |
| Discount Period | **4.5 yrs** (Mid-Year `N - 0.5`) | **5.0 yrs** (Strict End-of-Year `N`) |
| **PV of Terminal Value** | **$93,528.5** | **$118,795.4** |
| **Implied Enterprise Value (EV)** | **$116,395.2** | **$141,662.1** |
| *PV of Terminal Value % of EV (Diagnostic)* | *80.4%* | *83.9%* |
| Less: Total Gross Debt (Term Loan + Fin. Leases) | $(4,598.6) | $(4,598.6) |
| Less: Preferred Stock & Non-Controlling Interest | $0.0 | $0.0 |
| Plus: Cash, Cash Equiv. & Total Marketable Sec. | $9,821.2 | $9,821.2 |
| Plus: Strategic Equity Investments (Q3'26 10-Q) | $88.0 | $88.0 |
| **Implied Equity Value** | **$121,705.8** | **$146,972.7** |
| Fully Diluted Shares — TSM (M) | 257.56 | 257.56 |
| **Implied Share Price ($)** | **$472.53** | **$570.58** |
| **Implied Upside / (Downside) vs. $534.57** | **-11.6%** | **+6.7%** |
| Cross-Check Metric | Implied Exit Multiple: **12.5x** | Implied Perpetuity g: **4.11%** |

**Diagnostic Disclosure on Terminal Value Concentration (80.4% of EV):** Perpetuity Terminal Value represents **80.4%** of implied Enterprise Value, above the `50%–70%` mature-company diagnostic benchmark. Rather than artificially tuning WACC or terminal growth `g`, we retain our fundamental assumptions and explicitly disclose the economic driver: Vertex's non-CF franchises (povetacicept, inaxaplin, JOURNAVX DPN, PALSONIFY/atumelnant) are launching across 2027E–2030E, causing UFCF to more than double from $3.72B in FY2027E to $7.65B by FY2031E while CF patents run through 2039. Importantly, the Perpetuity method implies a conservative **12.5x** terminal EV/EBITDA multiple (well below the 16.7x large-cap biopharma peer median), whereas applying the peer-aligned **16.5x** Exit Multiple cross-check lifts implied value to **$570.58** (+6.7%). Blending both DCF approaches captures this intrinsic range cleanly.

### Live 5×5 DCF Sensitivity Tables (Implied Share Price, $)

**Table A — Perpetuity Growth Method: WACC vs. Terminal Growth Rate (`g`)** *(Center cell `$472.53` matches Base DCF exactly)*

| WACC \ Terminal `g` | 2.25% | 2.50% | **2.75% (Base)** | 3.00% | 3.25% |
|---|---|---|---|---|---|
| **7.56%** | $523.88 | $545.32 | $568.99 | $595.26 | $624.58 |
| **8.06%** | $479.46 | $497.01 | $516.20 | $537.30 | $560.59 |
| **8.56% (Base)** | $442.11 | $456.70 | **[$472.53]** | $489.80 | $508.69 |
| **9.06%** | $410.28 | $422.56 | $435.81 | $450.16 | $465.75 |
| **9.56%** | $382.81 | $393.28 | $404.51 | $416.59 | $429.64 |

**Table B — Exit Multiple Cross-Check: WACC vs. Terminal FY31E EV/EBITDA Multiple**

| WACC \ Exit Multiple | 14.5x | 15.5x | **16.5x (Base)** | 17.5x | 18.5x |
|---|---|---|---|---|---|
| **7.56%** | $536.12 | $565.39 | $594.67 | $623.94 | $653.21 |
| **8.06%** | $525.26 | $553.86 | $582.46 | $611.07 | $639.67 |
| **8.56% (Base)** | $514.68 | $542.63 | **[$570.58]** | $598.53 | $626.48 |
| **9.06%** | $504.39 | $531.71 | $559.02 | $586.34 | $613.65 |
| **9.56%** | $494.37 | $521.07 | $547.77 | $574.46 | $601.16 |

---

## 4. COMPARABLE COMPANY ANALYSIS

We benchmark Vertex against **8 large-cap biopharma and specialty biotechnology peers** (`Comparable Companies` tab; market data from Yahoo Finance as of November 27, 2026):

| Company (Ticker) | Market Cap ($B) | EV ($B) | LTM Rev ($B) | LTM Growth | EBITDA Margin | EV / LTM Rev | EV / LTM EBITDA | Forward P/E |
|---|---|---|---|---|---|---|---|---|
| Regeneron (`REGN`) | $102.6 | $93.0 | $16.9 | 36.3% | 33.4% | 5.5x | 16.5x | 13.7x |
| Amgen (`AMGN`) | $256.4 | $297.3 | $38.9 | 8.5% | 45.3% | 7.6x | 16.9x | 18.9x |
| Gilead Sciences (`GILD`) | $219.5 | $237.7 | $31.0 | 6.8% | 47.3% | 7.7x | 16.2x | 17.4x |
| Biogen (`BIIB`) | $39.1 | $45.6 | $10.3 | 10.6% | 32.1% | 4.4x | 13.8x | 16.3x |
| Bristol Myers (`BMY`) | $124.9 | $157.2 | $50.0 | 6.9% | 36.5% | 3.1x | 8.6x | 9.1x |
| AbbVie (`ABBV`) | $515.9 | $586.5 | $66.0 | 10.3% | 48.2% | 8.9x | 18.4x | 18.0x |
| Eli Lilly (`LLY`) | $1,240.3 | $1,284.9 | $86.5 | 38.6% | 53.8% | 14.9x | 27.6x | 27.3x |
| Alnylam (`ALNY`) | $21.8 | $21.2 | $5.0 | 16.7% | 20.6% | 4.2x | 20.5x | 16.4x |
| **Maximum** | **$1,240.3** | **$1,284.9** | **$86.5** | **38.6%** | **53.8%** | **14.9x** | **27.6x** | **27.3x** |
| **75th Percentile** | **$321.3** | **$369.6** | **$54.0** | **21.6%** | **47.5%** | **8.0x** | **18.9x** | **18.2x** |
| **Peer Median** | **$172.2** | **$197.4** | **$34.9** | **10.5%** | **40.9%** | **6.6x** | **16.7x** | **16.9x** |
| **25th Percentile** | **$86.7** | **$81.1** | **$15.2** | **8.1%** | **33.1%** | **4.4x** | **15.6x** | **15.6x** |
| **Minimum** | **$21.8** | **$21.2** | **$5.0** | **6.8%** | **20.6%** | **3.1x** | **8.6x** | **9.1x** |
| **Vertex (`VRTX`)** | **$137.7** | **$132.4** | **$13.0** | **10.0% (FY26E)** | **35.1% (LTM GAAP)*** | **10.2x** | **29.2x (LTM) / 23.3x (FY27E)** | **27.2x (FY27E NG)** |

*\*VRTX LTM GAAP EBITDA ($4,541.1M) includes $502.0M one-time Q3 2026 Crinetics acquisition costs; normalized FY2027E GAAP EBITDA is $5,682.4M (23.3x current EV).*

**Applied Multiple Justification:** Vertex merits a meaningful premium over the peer median (16.7x EV/EBITDA, 16.9x Forward P/E) due to its unmatched 85%+ GAAP gross margins, net-cash balance sheet ($5.3B net cash vs. heavily levered peers AMGN/ABBV/BMY), 2039 CF exclusivity runway, and ~10.9% 5-year revenue CAGR. However, Vertex should trade at a modest discount to Eli Lilly (27.6x EV/EBITDA, 27.3x Forward P/E, 38.6% growth) given CF's 95% current concentration and execution risk on new launches. Applying **20.0x–22.5x–25.0x FY2027E GAAP EBITDA ($5,682.4M)** yields **$461.87 – $517.02 – $572.18/sh**, while **22.0x–25.0x–28.0x FY2027E Non-GAAP EPS ($19.62)** yields **$431.69 – $490.55 – $549.42/sh**.

---

## 5. VALUATION RECONCILIATION, SCENARIOS & CATALYSTS

### Blended 12-Month Price Target Reconciliation (`Valuation Summary` Tab)

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base |
|---|---|---|---|---|---|
| **DCF — Perpetuity Growth (Primary)** | $422.56 | $472.53 | $537.30 | 40% | $189.01 |
| **DCF — Exit EV/EBITDA Multiple (16.5x)** | $531.71 | $570.58 | $611.07 | 25% | $142.65 |
| **Trading Comps — FY27E EV/EBITDA (22.5x)** | $461.87 | $517.02 | $572.18 | 20% | $103.40 |
| **Trading Comps — FY27E Non-GAAP P/E (25.0x)** | $431.69 | $490.55 | $549.42 | 15% | $73.58 |
| *Trading Comps — FY27E EV/Revenue (Cross-Check)* | *$468.83* | *$524.85* | *$608.89* | *0%* | *$0.00* |
| *52-Week Trading Range (Reference)* | *$412.27* | *$534.57* | *$571.75* | *0%* | *$0.00* |
| **Blended 12-Month Valuation** | **$459.08** | **$508.65** | **$564.53** | **100%** | **$508.65** |
| **Rounded 12-Month Price Target / Rating** | | **$510.00** | **(-4.6% vs. $534.57)** | | **HOLD** |

*(Precedent M&A transactions are assigned 0% weight and omitted from target weighting because Vertex is a $138B acquirer rather than a near-term takeout candidate.)*

### Scenario Probability-Weighted Cross-Check (Verified via Live `Case=1, 2, 3` Runs)

| Scenario | Prob. | FY26E–31E Rev CAGR | FY31E GAAP EBIT Margin | Terminal `g` | Exit Multiple | Implied Blended Value | Weighted Contrib. |
|---|---|---|---|---|---|---|---|
| **Bear Case (`Case=1`)** | 25% | 6.7% | 42.3% | 2.00% | 14.0x | **$383.68** (~$385) | $95.92 |
| **Base Case (`Case=2`)** | 50% | 10.9% | 46.4% | 2.75% | 16.5x | **$508.65** (~$510) | $254.32 |
| **Bull Case (`Case=3`)** | 25% | 13.9% | 49.3% | 3.00% | 19.5x | **$628.59** (~$630) | $157.15 |
| **Expected Value** | **100%** | | | | | **$507.39 (-5.1%)** | **$507.39** |

### Key Upcoming Catalysts (Next 12–18 Months)

1. **February 28, 2027 (No Later Than) — FDA PDUFA Decision on Povetacicept in IgA Nephropathy:** The single largest near-term catalyst following the November 25, 2026 three-month major-amendment extension. Clean label approval unlocks Vertex's fifth commercial pillar ($3.45B Base renal revenue by FY31E).
2. **Early 2027 — Inaxaplin (VX-147) AMPLITUDE Phase 3 Interim Analysis in AMKD:** Potential U.S. accelerated approval filing on 48-week proteinuria endpoint; Breakthrough Therapy & PRIME designated.
3. **Q1 2027 — Atumelnant Phase 3 CAH Enrollment Completion & CFO Transition (Jan 1, 2027):** Smooth handover of CFO duties to Jonathan Poole (Charles Wagner continuing as COO) alongside enrollment completion for Crinetics' flagship pipeline asset ($5.12B IPR&D value).
4. **H1 2027 — Povetacicept Phase 2 gMG Readout & VX-017 Pivotal Initiation (T1D):** Demonstrates "pipeline-in-a-product" breadth beyond renal disease and advances universal-donor T1D islet therapy.
5. **Mid-2027 — Suzetrigine (JOURNAVX) Dual Phase 3 DPN & VX-993 Phase 2 DPN Readouts:** Binary multi-billion-dollar inflection point for Vertex's chronic neuropathic pain franchise.

### Key Risks to Price Target
- **Downside Risks (toward Bear ~$385):** Povetacicept CRL or restrictive safety label; Phase 3 DPN failure (placebo response); persistent JOURNAVX GTN compression; Crinetics integration/atumelnant Phase 3 disappointment; or biopharma P/E compression toward 18x–20x.
- **Upside Risks (toward Bull ~$630):** Clean early povetacicept approval + rapid IgAN capture; decisive Phase 3 DPN victory unlocking multi-billion chronic pain TAM; faster ALYFTREK royalty savings; or falling 10Y Treasury yields compressing WACC toward 7.5%–8.0%.

---
*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). QA Verified: `recalc_xlsx.py` PASS (1,307 formulas, 0 errors, 0 uncached), `validate_dcf.py` PASS (0 errors).*
