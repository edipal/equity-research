# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

**VALUATION ANALYSIS: Meta Platforms, Inc. (NASDAQ: META)**  
**Date:** 2026-11-28  
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`  
**Model Source:** `research/companies/META/models/META_Financial_Model_2026-11-28.xlsx` (LibreOffice recalculated; `recalc_xlsx.py` PASS / `validate_dcf.py` PASS)

---

## 1. EXECUTIVE VALUATION SUMMARY & RECOMMENDATION

| Metric | Value | Basis / Source |
|---|---|---|
| **Rating (Standardized)** | **HOLD** | Buy >= +15.0% \| Hold -10.0% to +15.0% \| Sell <= -10.0% |
| **Current Share Price (2026-11-27)** | **$628.96** | Yahoo Finance close (NASDAQ: META) |
| **12-Month Target Price** | **$690.00** | Exact blended model output $687.98 rounded to nearest $5 |
| **Implied Price Return / Total Return** | **+9.7% / +10.0%** | Includes 0.33% indicated dividend yield (~$2.10/sh) |
| **52-Week Trading Range** | **$520.26 – $779.82** | Yahoo Finance (2026-11-27) |
| **Bear / Base / Bull Targets** | **$420 / $690 / $890** | Exact blended case outputs: $422.43 / $687.98 / $890.83 |
| **Probability-Weighted Value (20/60/20)** | **$675.44 (+7.4%)** | Cross-checks within 1.8% of $687.98 blended target |
| **WACC / Terminal Growth (`g`) / Exit Mult** | **10.92% / 3.25% / 11.0x** | Gross-cap 3-tranche WACC (`E+D+P`); `g <= Rf` (4.94%) |

We initiate coverage on **Meta Platforms, Inc. (NASDAQ: META)** with a **HOLD** rating and a **12-month Target Price of $690.00**, representing **+9.7% price upside** and **+10.0% expected total return** (including Meta's ~0.33% indicated dividend yield) from the November 27, 2026 closing price of **$628.96**.

Our **HOLD** rating reflects a sharp institutional tug-of-war between Meta's extraordinary **Family of Apps (FoA)** core advertising engine and its unprecedented **AI infrastructure capital-intensity cycle**:
- **Fundamental Strength (Why We Do Not Rate META a Sell):** Core advertising revenue surged **+29% YoY** in 9M 2026 ($177.45B) and **+26% YoY** in Q3 2026 ($63.06B), driven by a structural pivot to AI-powered pricing (+14% average price per ad YoY) and Advantage+ ROAS gains across 3.64 billion Daily Active People (Q3 2026 Form 10-Q). At 15.2x Pro Forma FY2026E EV/EBITDA and 19.6x FY2027E EPS ($32.04), META trades at a discount to Mega-Cap AI/Ad peers (17.6x EV/EBITDA; 20.3x Fwd P/E).
- **Capital Intensity & Governance Overhang (Why We Do Not Rate META a Buy):** FY2026E CapEx has doubled to **$135B–$145B** (turning Q3 2026 FCF negative at -$2.12B and FY2026E levered FCF to -$2.8B), off-balance-sheet contractual commitments reached **$454.52 billion** alongside **$355.73 billion** of uncommenced leases, pro forma gross debt jumped to **$108.4 billion** (+$12.5B 6.50% Mandatory Convertible Preferred Stock + 46M forward Class A shares), and Meta's planned $60B Class C ATM equity raise is frozen by Delaware Court of Chancery litigation until at least April 2027 (Q3 2026 Form 10-Q; Forms 8-K, Oct–Nov 2026). Elevated U.S. rates (10Y Treasury at **4.94%**) push Meta's WACC to **10.92%**, anchoring our Perpetuity DCF at **$579.62/sh (-7.8%)** even as Exit Multiple DCF (**$793.39/sh, +26.1%**) and Trading Comps (**$651.70–$728.68/sh**) capture terminal FoA earnings power.

---

## 2. WACC CONSTRUCTION (3-TRANCHE GROSS CAPITALIZATION: `E + D + P`)

Consistent with institutional valuation standards, we calculate Meta's WACC on a **gross-capitalization basis (`V = E + D + P`)** incorporating Meta's post-Q3 2026 pro forma capital structure as of November 28, 2026 (Q3 2026 Form 10-Q + Oct 29, Nov 5, and Nov 12, 2026 Forms 8-K). Non-controlling interest ($0) is excluded from parent WACC, and ASC 842 operating lease liabilities are excluded from financial debt because operating lease rent is already expensed inside GAAP EBIT and UFCF.

| WACC Component | Value | Source / Methodology |
|---|---|---|
| Share Price (2026-11-27 Close) | $628.96 | Yahoo Finance (NASDAQ: META) |
| Fully Diluted Shares | 2,573.0M | Q3 2026 Form 10-Q diluted shares |
| **Market Value of Equity (`E`)** | **$1,618,314M** | `$628.96 × 2,573.0M` (**93.05%** weight) |
| **Pro Forma Total Gross Debt (`D`)** | **$108,369M** | `$83,669M` Q3 carrying + `$15.0B` Nov 5 USD + `€9.0B ($9.87B)` Nov 12 EUR net (**6.23%** weight) |
| **Preferred Stock (`P`)** | **$12,500M** | 6.50% Series A Mandatory Convertible (`METAM`, Oct 29, 2026 8-K) (**0.72%** weight) |
| **Total Gross Capitalization (`V = E+D+P`)** | **$1,739,183M** | Weight sum = **100.00%** (all weights bounded `0%–100%`) |
| Risk-Free Rate (`Rf`, 10Y Treasury `^TNX`) | 4.94% | Yahoo Finance `^TNX` (4.936% on 2026-11-27) |
| Equity Beta (5Y Monthly) | 1.28 | Yahoo Finance (1.279 on 2026-11-27) |
| Equity Risk Premium (`ERP`) | 5.00% | Institutional U.S. ERP benchmark `[ASSUMPTION]` |
| **Cost of Equity (`Ke`)** | **11.34%** | `4.94% + 1.28 × 5.00%` |
| Pre-Tax Cost of Debt (`Kd`) | 6.45% | Marginal 7–10Y USD Senior Notes yield (Nov 5, 2026 8-K: 10Y at 6.55%) |
| Marginal Tax Rate | 21.00% | U.S. Federal statutory corporate tax rate |
| **After-Tax Cost of Debt** | **5.10%** | `6.45% × (1 - 21.0%)` |
| **Cost of Preferred (`Kp`)** | **6.50%** | Stated dividend rate on Series A Mandatory Convertible (non-tax-deductible) |
| **Weighted Average Cost of Capital (WACC)** | **10.92%** | `(93.05% × 11.34%) + (6.23% × 5.10%) + (0.72% × 6.50%)` |

---

## 3. DISCOUNTED CASH FLOW (DCF) VALUATION (FY2027E–FY2031E)

Because 11 months of FY2026 have already elapsed as of November 28, 2026, our explicit 5-year DCF horizon covers **FY2027E–FY2031E** anchored on our pro forma year-end FY2026E Balance Sheet (which fully incorporates the Oct–Nov 2026 preferred and debt financings). All UFCF components flow via live cross-sheet links from our 3-statement model with **Stock-Based Compensation (SBC) strictly expensed inside GAAP EBIT** (never added back to UFCF).

### Explicit 5-Year Unlevered Free Cash Flow Schedule (Base Case, $M) `[ASSUMPTION]`

| Line Item ($M) | FY2026E Base | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5Y Sum / CAGR |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Total Revenue** | **$256,212** | **$303,642** | **$349,379** | **$393,120** | **$434,177** | **$472,681** | **13.0% CAGR** |
| GAAP Operating Income (EBIT) | $79,212 | $103,846 | $118,789 | $138,378 | $164,119 | $190,491 | 19.2% CAGR |
| *GAAP EBIT Margin (%)* | *30.9%* | *34.2%* | *34.0%* | *35.2%* | *37.8%* | *40.3%* | *+940 bps* |
| Less: Cash Taxes on EBIT (17.0% normalized) | ($4,357) | ($17,654) | ($20,194) | ($23,524) | ($27,900) | ($32,383) | — |
| **NOPAT** | **$74,855** | **$86,192** | **$98,595** | **$114,854** | **$136,219** | **$158,108** | — |
| Plus: Depreciation & Amortization (15.5% Beg. Net PP&E) | $27,600 | $44,144 | $59,657 | $70,447 | $77,199 | $81,048 | — |
| Less: Capital Expenditures (PP&E) | ($136,000) | ($144,230) | ($129,270) | ($114,005) | ($102,032) | ($93,591) | ($583,128) |
| Less: Increase in Net Working Capital (Operating WC Δ) | $10,899 | $1,625 | ($217) | ($1,610) | ($1,729) | ($1,467) | — |
| **Unlevered Free Cash Flow (UFCF)** | **($22,646)** | **($12,268)** | **$28,765** | **$69,686** | **$109,657** | **$144,098** | **$344,762** |
| *Memo: GAAP EBITDA (EBIT + D&A)* | *$106,812* | *$147,990* | *$178,446* | *$208,826* | *$241,318* | *$271,538* | *20.5% CAGR* |
| Mid-Year Discount Period (`t - 0.5`) | — | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 | — |
| **Present Value of Explicit UFCF (at 10.92% WACC)** | — | **($11,648)** | **$24,625** | **$53,785** | **$76,304** | **$90,400** | **$237,045** |

*(Note: Individual year NWC figures above summarize exact Excel sheet calculation; exact cached 5-year UFCF sum is **$344,762M** and PV of Explicit UFCFs is **$237,045M** per `DCF!H23` and `DCF!H27`. D&A converges to **$81.0B** vs. **$93.6B** CapEx in FY2031E — a sustainable `1.15x` CapEx/D&A steady-state ratio.)*

### Terminal Value & Complete Enterprise-to-Equity Bridge (Base Case, $M)

| Valuation Bridge Line ($M except per-share) | Perpetuity Growth Method (`g = 3.25%`) | Exit Multiple Method (`11.0x FY31E EBITDA`) | Discounting & Accounting Basis |
|---|---:|---:|---|
| PV of Explicit 5-Year UFCFs (`FY2027E–FY2031E`) | $237,045 | $237,045 | Mid-year (`t = 0.5, 1.5, 2.5, 3.5, 4.5`) |
| Undiscounted Terminal Value (`FY2031E`) | $1,959,408 | $2,986,922 | Perp: `UFCF_5×(1+g)/(WACC-g)` \| Exit: `EBITDA_5×11.0x` |
| Terminal Value Discount Period | 4.5 years | 5.0 years | Mid-year perpetuity (`N-0.5`); strict end-of-year exit (`N`) |
| **Present Value of Terminal Value** | **$1,229,275** | **$1,779,306** | — |
| **Implied Enterprise Value (EV)** | **$1,466,319** | **$2,016,351** | Sum of PV Explicit + PV TV |
| *Terminal Value % of EV (Diagnostic Disclosure)* | *83.8%* | *88.2%* | *See TV Concentration Disclosure below* |
| *Cross-Check: Implied Exit Mult / Implied `g`* | *7.2x EBITDA* | *5.76% `g`* | — |
| Less: Pro Forma Total Gross Debt (`FY2026E`) | ($108,369) | ($108,369) | Includes Nov 2026 USD + EUR Senior Notes |
| Less: Preferred Stock (`6.50% Series A Mandatory Conv.`) | ($12,500) | ($12,500) | Oct 29, 2026 Form 8-K (no conversion double-count) |
| Less: Non-Controlling Interest (NCI) | $0 | $0 | Zero NCI on Q3 2026 Balance Sheet |
| Plus: Pro Forma Cash & Marketable Securities (`FY2026E`) | $113,281 | $113,281 | Linked to BS FY2026E |
| Plus: Non-Operating Equity Investments | $32,624 | $32,624 | Scale AI ($13.8B), Jio ($5.8B), Hyperion JV & other |
| **Net Equity Bridge Adjustment** | **+$25,036** | **+$25,036** | — |
| **Implied Equity Value** | **$1,491,356** | **$2,041,387** | — |
| Fully Diluted Shares (M) | 2,573.0 | 2,573.0 | Q3 2026 Form 10-Q |
| **Implied Share Price ($)** | **$579.62** | **$793.39** | **Perp: -7.8% \| Exit: +26.1% vs. $628.96** |

> **Terminal Value Concentration Disclosure:** Present Value of Terminal Value accounts for **83.8%** of Enterprise Value under the Perpetuity Growth method (and 88.2% under Exit Multiple), above the `50%–70%` mature-company diagnostic benchmark. Rather than artificially tuning WACC or `g` to clear a diagnostic warning, we retain our fundamental inputs and highlight the exact economic driver: Meta is executing a front-loaded **$280B+ two-year AI CapEx buildout across FY2026E–FY2027E** that temporarily drives explicit FY2027E UFCF negative before cash conversion inflects above $140B by FY2031E. Weighting both Perpetuity (30%) and Exit Multiple (30%) alongside Trading Comps (40%) mitigates single-method terminal sensitivity.

### Live-Formula 5×5 Sensitivity Matrices (Implied Share Price, $)

**Table A — Perpetuity Growth Method: WACC vs. Terminal Growth Rate (`g`)** *(Center Base = **$579.62**)*

| WACC \ `g` | 2.25% | 2.75% | **3.25% (Base)** | 3.75% | 4.25% |
|---|---:|---:|---:|---:|---:|
| **9.92%** | $597.71 | $634.68 | $677.18 | $726.59 | $784.71 |
| **10.42%** | $556.65 | $588.57 | $624.95 | $666.79 | $715.42 |
| **10.92% (Base)** | $520.39 | $548.19 | **$579.62** | $615.43 | $656.61 |
| **11.42%** | $488.16 | $512.54 | $539.91 | $570.84 | $606.09 |
| **11.92%** | $459.33 | $480.84 | $504.84 | $531.78 | $562.24 |

*Perpetuity DCF ±50bps WACC / ±50bps `g` Valuation Range:* **$512.54 – $579.62 – $666.79**.

**Table B — Exit Multiple Method: WACC vs. Exit EV/FY2031E EBITDA** *(Center Base = **$793.39**)*

| WACC \ Exit Multiple | 9.0x | 10.0x | **11.0x (Base)** | 12.0x | 13.0x |
|---|---:|---:|---:|---:|---:|
| **9.92%** | $696.91 | $762.69 | $828.46 | $894.24 | $960.02 |
| **10.42%** | $682.09 | $746.39 | $810.69 | $874.99 | $939.30 |
| **10.92% (Base)** | $667.66 | $730.52 | **$793.39** | $856.25 | $919.12 |
| **11.42%** | $653.60 | $715.07 | $776.54 | $838.01 | $899.47 |
| **11.92%** | $639.91 | $700.02 | $760.13 | $820.23 | $880.34 |

*Exit Multiple DCF ±50bps WACC / ±1.0x Multiple Range:* **$715.07 – $793.39 – $874.99**.

---

## 4. COMPARABLE COMPANY ANALYSIS (AS OF 2026-11-27)

We benchmark Meta against **8 public peers** spanning Mega-Cap AI/Digital Ad Hyperscalers (`GOOGL`, `AMZN`, `MSFT`, `AAPL`, `NFLX`) and Pure-Play Social/Digital Advertising platforms (`RDDT`, `PINS`, `SNAP`). All peer metrics are sourced from Yahoo Finance as of November 27, 2026; sub-scale GAAP EBITDA outliers (`SNAP` 54.5x, `PINS` 38.4x) are flagged `"NM"` in the EV/EBITDA column to avoid distorting peer quartiles.

| Company | Ticker | Price ($) | Mkt Cap ($B) | EV ($B) | LTM Rev ($B) | Rev YoY % | EBITDA Mgn | EV / Rev | EV / EBITDA | Fwd P/E |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Alphabet Inc. | GOOGL | $274.96 | $3,380.4 | $3,265.6 | $471.1 | 24.7% | 39.4% | 6.9x | 17.6x | 18.0x |
| Amazon.com, Inc. | AMZN | $254.12 | $2,747.8 | $2,938.4 | $797.5 | 12.1% | 23.0% | 3.7x | 16.0x | 23.3x |
| Microsoft Corp. | MSFT | $492.85 | $3,660.0 | $3,729.4 | $346.4 | 18.8% | 59.4% | 10.8x | 18.1x | 20.3x |
| Apple Inc. | AAPL | $358.54 | $5,210.4 | $5,248.2 | $478.8 | 11.7% | 35.8% | 11.0x | 30.6x | 33.9x |
| Netflix, Inc. | NFLX | $60.93 | $250.2 | $259.5 | $49.7 | 11.8% | 32.2% | 5.2x | 16.2x | 16.2x |
| Reddit, Inc. | RDDT | $93.83 | $18.1 | $15.1 | $3.1 | 53.0% | 29.0% | 4.9x | 16.8x | 10.3x |
| Pinterest, Inc. | PINS | $20.32 | $11.7 | $11.4 | $4.7 | 11.9% | 6.4% | 2.4x | NM | 9.0x |
| Snap Inc. | SNAP | $5.19 | $9.0 | $10.3 | $6.6 | 14.3% | 3.0% | 1.6x | NM | 6.6x |
| **Peer Maximum** | | | **$5,210.4** | **$5,248.2** | **$797.5** | **53.0%** | **59.4%** | **11.0x** | **30.6x** | **33.9x** |
| **Peer 75th Percentile** | | | **$3,450.3** | **$3,381.6** | **$473.0** | **20.3%** | **36.7%** | **7.9x** | **18.0x** | **21.1x** |
| **Peer Median (All 8)** | | | **$1,499.0** | **$1,599.0** | **$198.1** | **13.2%** | **30.6%** | **5.0x** | **17.2x** | **17.1x** |
| **Peer 25th Percentile** | | | **$16.5** | **$14.2** | **$6.1** | **11.9%** | **18.9%** | **3.4x** | **16.4x** | **10.0x** |
| **Peer Minimum** | | | **$9.0** | **$10.3** | **$3.1** | **11.7%** | **3.0%** | **1.6x** | **16.0x** | **6.6x** |
| **Mega-Cap Median (Top 5)** | | | **$3,380.4** | **$3,265.6** | **$471.1** | **12.1%** | **35.8%** | **6.9x** | **17.6x** | **20.3x** |
| **Meta Platforms (Pro Forma FY26E)** | **META** | **$628.96** | **$1,618.3** | **$1,625.9** | **$256.2** | **27.5%** | **41.7%** | **6.3x** | **15.2x** | **19.6x** |

### Relative Valuation Application
- **EV / FY2027E (NTM) EBITDA (`$147,990M`):** Although Meta leads Mega-Cap peers in revenue growth (+27.5% FY26E) and boasts a 41.7% FY26E (48.7% FY27E) EBITDA margin, its 47.5% FY2027E CapEx-to-Revenue ratio and dual-class governance warrant a ~29% discount to the 17.6x Mega-Cap LTM EV/EBITDA median. Applying **11.0x – 12.5x – 14.0x** to FY2027E EBITDA yields **$642.41 – $728.68 – $814.96/sh**.
- **Forward P/E (`$32.04` FY2027E Diluted EPS):** Applying the All-8 Peer Median (**17.1x**), Mega-Cap Peer Median (**20.3x**), and Peer 75th Percentile (**21.1x**) directly to FY2027E EPS yields **$546.80 – $651.70 – $675.00/sh**.
- **Precedent M&A Transactions:** Assigned **0% weight** as Meta's ~$1.62 trillion market capitalization and Mark Zuckerberg's 60.8% voting control render an acquisition practically impossible.

---

## 5. VALUATION RECONCILIATION & SCENARIO CROSS-CHECK

| Valuation Methodology | Low ($) | Base ($) | High ($) | Weight | Weighted Base ($) | Implied Return |
|---|---:|---:|---:|---:|---:|---:|
| DCF — Perpetuity Growth (`g = 3.25%`) | $512.54 | $579.62 | $666.79 | 30% | $173.89 | -7.8% |
| DCF — Exit EV/EBITDA (`11.0x FY31E`) | $715.07 | $793.39 | $874.99 | 30% | $238.02 | +26.1% |
| Trading Comps — EV / FY2027E EBITDA (`12.5x`) | $642.41 | $728.68 | $814.96 | 20% | $145.74 | +15.9% |
| Trading Comps — Forward P/E (`20.3x FY27E EPS`) | $546.80 | $651.70 | $675.00 | 20% | $130.34 | +3.6% |
| *Trading Comps — EV / FY27E Revenue (Memo)* | *$605.23* | *$827.77* | *$940.89* | *0%* | *$0.00* | *+31.6%* |
| *52-Week Trading Range (Market Reference)* | *$520.26* | *$628.96* | *$779.82* | *0%* | *$0.00* | *0.0%* |
| **BLENDED 12-MONTH PRICE TARGET** | **$606.13** | **$687.98** | **$760.53** | **100%** | **$687.98** | **+9.4%** |
| **Rounded 12M Target Price (+0.33% Div Yield)** | | **$690.00** | | | **+10.0% Total Return** | **HOLD** |

### Bear / Base / Bull Scenario Probability-Weighted Cross-Check

| Scenario | Probability | FY26–31E Rev CAGR | FY31E EBIT Margin | Blended Implied Value ($) | Weighted Contrib. ($) | Implied Return |
|---|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case = 1`)** | 20% | 7.6% | 28.0% | $422.43 | $84.49 | -32.8% |
| **Base Case (`Case = 2`)** | 60% | 13.0% | 40.3% | $687.98 | $412.79 | +9.4% |
| **Bull Case (`Case = 3`)** | 20% | 16.8% | 46.1% | $890.83 | $178.17 | +41.6% |
| **Probability-Weighted Value** | **100%** | — | — | **$675.44** | **$675.44** | **+7.4%** |

*(Arithmetic verified: `0.20 × $422.43 + 0.60 × $687.98 + 0.20 × $890.83 = $84.49 + $412.79 + $178.17 = $675.44`, closely corroborating our `$690.00` Target Price and **HOLD** rating.)*

---

## 6. KEY CATALYSTS & UPSIDE / DOWNSIDE RISKS TO TARGET PRICE

### Upcoming Catalysts (Next 12 Months)
1. **Q4 2026 Earnings & Formal FY2027 Expense / CapEx Guidance (Late January 2027):** Most consequential near-term catalyst; clarity on whether FY2027 CapEx plateaus near ~$140B–$150B (bullish) or accelerates above $170B+ (bearish).
2. **Delaware Court of Chancery Trial — Class C Reclassification Litigation (Scheduled April 19, 2027):** Judicial outcome determines whether Meta can execute its paused $60B non-voting Class C ATM equity program or must rely on debt/Class A equity.
3. **Muse / Muse Wonder & WhatsApp Business AI Monetization Milestones (H1–H2 2027):** Evidence that frontier AI drives incremental FoA Other revenue (>45% YoY) and sustains >10% ad price-per-ad growth.
4. **Settlement of 46M Forward Class A Equity Agreements (On or Before November 19, 2027):** Inflow of ~$28.75B cash proceeds supporting balance-sheet liquidity through peak CapEx.

### Quantified Upside / Downside Risks
- **Upside Risk to Target (+$150 to +$200/sh):** Faster CapEx moderation in FY2027E–FY2028E (if CapEx/Rev drops 500 bps faster than Base, Perpetuity DCF rises >$90/sh), sustained +18%–20% FoA ad growth, or a ~100 bps decline in 10Y Treasury yields (reducing WACC to 9.92% lifts Perpetuity DCF from $579.62 to **$677.18/sh**).
- **Downside Risk to Target (-$150 to -$265/sh):** A macroeconomic ad recession or U.S.–China tariff shock slowing FoA ad growth to high single digits while fixed AI depreciation ($60B–$83B/yr) and $454.5B commitments compress EBIT margins to 24%–28% (Bear Case **$420/sh**), or adverse EU DMA/antitrust remedies.
