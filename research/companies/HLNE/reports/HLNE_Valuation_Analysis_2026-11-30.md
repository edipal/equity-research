> **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**
> Prepared for Review By: `[ANALYST NAME — REVIEW REQUIRED]` | Report Date: November 30, 2026 | Market Close: November 27, 2026

# VALUATION ANALYSIS: Hamilton Lane Incorporated (NASDAQ: HLNE)

## Executive Valuation Summary

We initiate coverage on **Hamilton Lane Incorporated (`NASDAQ: HLNE`)** with a **BUY** rating and a **12-Month Price Target of $117.00** (exact blended value: **$117.32**), implying **+33.9% price upside** (+33.87% exact) from the November 27, 2026 closing price of **$87.40**—and **+36.6% expected total return** including the targeted FY2027 annual dividend of **$2.40 per share** (2.75% forward yield). Following a 44% drawdown from its 52-week intraday high of **$155.66** (52-week range: **$71.88 – $155.66**), HLNE trades at just **12.0x Headline EV / Q2'27 LTM Reported FRE** ($399.0M) and **12.3x FY2028E Non-GAAP EPS** ($7.12)—an unwarranted discount to both its direct private markets solutions peer StepStone (`STEP`, 14.1x) and the 10-peer alternative asset manager median (12.8x), despite possessing the highest FRE margin (51.2% LTM), highest GAAP EBIT margin (43.7% LTM), a net-cash corporate balance sheet ($67.5M net cash), $854.6M in GP/technology balance-sheet investments, and the premier open-architecture Evergreen private wealth platform (~$21B AUM, +42% YoY).

| Headline Valuation Metric | Value | Source / Basis |
|---|---|---|
| **Investment Rating** | **BUY** | Standardized scale (`Buy >= +15%`, `Hold -10% to +15%`, `Sell <= -10%`) |
| **Current Share Price (2026-11-27 Close)** | **$87.40** | `yfinance` NASDAQ close (52W range: $71.88 – $155.66) |
| **12-Month Target Price** | **$117.00** | Exact blended $117.32 (40% DCF Perp / 35% FRE-PRE SOTP / 25% Comps) |
| **Implied 12-Month Price Return** | **+33.9%** | `($117.00 / $87.40) - 1 = +33.87%` (+36.6% total return incl. $2.40 div.) |
| **Total Diluted Economic Shares** | **55.764M** | 44.003M Class A (incl. 2.83M unvested RSAs) + 11.761M Class B HLA units (Q2 FY27 10-Q) |
| **Total Economic Market Cap** | **$4,873.8M ($4.87B)** | `$87.40 × 55.764M` (100% economic equity; avoids Class A-only error) |
| **Corporate Gross Debt / Unrestricted Cash** | **$268.7M / $336.2M** | Q2 FY27 10-Q (`Net Cash = $67.5M`; debt principal = $270.6M) |
| **Current Headline Enterprise Value** | **$4,806.3M ($4.81B)** | `Mkt Cap $4,873.8M + Debt $268.7M + Pref $0 + Econ NCI $0 − Cash $336.2M` |
| **Gross-Cap WACC / Terminal Growth (`g`)** | **10.20% / 3.00%** | `^TNX` Rf 4.94% + 1.12 Blume Beta × 5.00% ERP; `Kd(1-T)` 3.94%; EOY discounting |
| **Bear / Base / Bull Blended Targets** | **$71 / $117 / $181** | Probability-weighted expected value (20% / 60% / 20%): **$120.60** (+38.0%) |

---

## 1. Up-C Capital Structure, TRA Liability & Balance Sheet Investments Rigor

Alternative asset managers structured as **Up-C partnerships** routinely produce distorted valuations when analysts mix Class A-only market caps with 100% consolidated earnings or double-deduct partnership non-controlling interest. Our valuation model enforces strict Up-C accounting hygiene across `HLNE_Financial_Model_2026-11-30.xlsx`:

1. **Total Economic Share Count (`55.764M`) & Zero NCI Double-Deduction:** As of September 30, 2026 (Q2 FY2027 Form 10-Q Balance Sheet), Hamilton Lane had **44,002,633** shares of Class A common stock issued and outstanding (including ~2.83M unvested restricted stock and performance awards) and **11,761,471** shares of Class B common stock paired 1:1 with exchangeable Class B units in Hamilton Lane Advisors, L.L.C. ("HLA"). Combining both yields **55.764M Total Economic Shares** and a **Total Economic Market Cap of $4,873.8M ($4.87B)** at $87.40. *(For comparison, Q2 FY27 GAAP/Non-GAAP weighted-average diluted shares per Note 12 were 53.733M, which adds ~0.519M Class C units and excludes 1.484M unvested performance awards and 0.400M Guardian Life warrants; using 55.764M conservatively prices all issued unvested employee equity upfront.)* Because 100% of HLA LLC economic units are included in 55.764M shares, **Economic NCI is set to $0.0M** in the Enterprise Value bridge (excluding HLA LLC GAAP NCI of $246.4M), and Consolidated Funds VIE assets ($839.4M), liabilities ($18.8M), and VIE NCI ($679.4M) are cleanly deconsolidated.
2. **Corporate GP Co-Investments & Technology Stakes ($854.6M Book → $683.7M Credited):** Per Q2 FY27 Form 10-Q Note 4, corporate (non-VIE) investments totaled **$854.6M** as of September 30, 2026, consisting of **$626.2M** in equity-method investments in Hamilton Lane's own funds (GP co-investments and Evergreen seeds), **$21.2M** in fair-value public securities, and **$207.2M** in measurement-alternative technology/strategic stakes (including Russell Investments—slated for ~$50M cash exit in Q1 CY27—Novata, TIFIN, and fintech partners). In both our DCF and SOTP bridges, we apply a conservative **20% after-tax / illiquidity haircut** to credit **$683.7M ($12.26/sh)** `[ASSUMPTION]`, while conservatively assigning **$0** to HLNE's ~$141M net economic stake inside Consolidated Funds as unmodeled upside optionality.
3. **Tax Receivable Agreement (`TRA`) Liability ($219.6M Nominal → -$125.0M PV Deducted):** Under the Up-C TRA, HLI remits 85% of realized tax savings from Section 754 basis step-ups ($272.9M DTA on Balance Sheet) to legacy unitholders (~$12.0M paid in FY26; $15.95M paid in H1 FY27). Discounting ~$16.0M/yr of TRA cash obligations over ~14 years at 8.0% yields a **Present Value of -$125.0M (-$2.24/sh)** `[ASSUMPTION]`, which we explicitly deduct in both our DCF and SOTP equity bridges—even though our DCF taxes 100% of EBIT at the full 23.4% corporate statutory rate without crediting the offsetting 100% DTA cash shield, making this treatment doubly conservative.
4. **Stock-Based Compensation (`SBC`) Strictly Expensed:** GAAP SBC expanded from $12.1M (FY24) to $50.9M (FY26) and $52.3M (Q2'27 LTM, 6.0% of GAAP revenue). While management excludes SBC from Reported FRE ($399.0M LTM), our **Unlevered DCF** and **Economic FRE SOTP** keep SBC strictly expensed (`6.0%` of revenue in Base Case, $55.6M in FY27E rising to $85.2M in FY31E `[ASSUMPTION]`), separating true economic cash flow from Non-GAAP presentation.

---

## 2. Discounted Cash Flow (DCF) Analysis — 40% Target Weight

### Gross-Capitalization WACC Build (`10.20%` Base Case)

| WACC Component | Bear (Case 1) | Base (Case 2) | Bull (Case 3) | Source / Methodology |
|---|---:|---:|---:|---|
| Risk-Free Rate (`Rf`) | 4.94% | **4.94%** | 4.94% | Spot US 10Y Treasury (`^TNX` 2026-11-27 close: 4.936%) |
| Equity Risk Premium (`ERP`) | 5.00% | **5.00%** | 5.00% | Institutional US long-term ERP `[ASSUMPTION]` |
| Blume-Adjusted Equity Beta | 1.22 | **1.12** | 1.02 | `yfinance` 5Y beta 1.174 → Blume `(2/3)*1.174 + (1/3)*1.0 = 1.12` |
| **Cost of Equity (`Ke`)** | **11.04%** | **10.54%** | **10.04%** | `Rf + Beta × ERP` |
| Pre-Tax Cost of Debt (`Kd`) | 5.15% | **5.15%** | 5.15% | Actual Sep-26 wtd-avg coupon 4.80% + 35 bps refi spread (10-Q Note 7) |
| Statutory Corporate Tax Rate | 24.5% | **23.4%** | 22.5% | Q2 FY27 ER statutory rate (21.0% fed + 2.4% state net) |
| **After-Tax Cost of Debt (`Kd(1-T)`)** | **3.89%** | **3.94%** | **3.99%** | `Kd × (1 - Tax Rate)` |
| Gross Equity Weight (`E / (E+D)`) | 94.77% | **94.77%** | 94.77% | `$4,873.8M / ($4,873.8M + $268.7M)` (Preferred = $0) |
| Gross Debt Weight (`D / (E+D)`) | 5.23% | **5.23%** | 5.23% | Gross-cap weights strictly bounded 0%–100%, sum = 100.00% |
| **Weighted Average Cost of Capital (WACC)** | **10.67%** | **10.20%** | **9.72%** | Linked live from `WACC!C24` (`DCF_WACC`) |

### 5-Year Explicit Unlevered Free Cash Flow Projections (Base Case, EOY Discounting, $M)

| Line Item ($M) `[ASSUMPTION]` | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5Y Total |
|---|---:|---:|---:|---:|---:|---:|
| Total GAAP Revenues | $927.3 | $996.1 | $1,117.9 | $1,258.1 | $1,419.8 | $5,719.1 |
| **Operating Income (GAAP EBIT — SBC Expensed)** | **$426.5** | **$454.5** | **$510.5** | **$575.0** | **$649.5** | **$2,616.0** |
| Less: Fully-Converted Corporate Taxes (23.4%) | (99.8) | (106.4) | (119.5) | (134.6) | (152.0) | (612.1) |
| **NOPAT (EBIAT)** | **$326.7** | **$348.2** | **$391.0** | **$440.5** | **$497.5** | **$2,003.8** |
| Plus: Depreciation & Amortization | 10.7 | 11.5 | 12.9 | 14.5 | 16.3 | 65.8 |
| Less: CapEx (FF&E) & ΔWorking Capital | (28.6) | (16.0) | (23.0) | (26.1) | (29.9) | (123.5) |
| **Unlevered Free Cash Flow (UFCF)** | **$308.7** | **$343.6** | **$380.9** | **$428.8** | **$484.0** | **$1,946.1** |
| EOY Discount Factor (`1 / (1 + 10.20%)^t`) | 0.9075 | 0.8235 | 0.7473 | 0.6782 | 0.6154 | — |
| **Present Value of Explicit UFCF** | **$280.2** | **$283.0** | **$284.7** | **$290.8** | **$297.9** | **$1,436.5** |
| *Memo: GAAP EBITDA (SBC Strictly Expensed)* | *$437.1* | *$466.0* | *$523.3* | *$589.5* | *$665.8* | *$2,681.7* |

### Terminal Value, TV Concentration Disclosure & Enterprise-to-Equity Bridge

| Bridge Line Item ($M, except per-share) | Perpetuity Growth (Primary, `g = 3.00%`) | Exit Multiple (Cross-Check, `12.5x EBITDA`) |
|---|---:|---:|
| PV of Explicit 5-Year UFCFs (FY27E–FY31E) | $1,436.5 | $1,436.5 |
| Undiscounted Terminal Value (FY31E) | $6,928.6 | $8,322.9 |
| **PV of Terminal Value (EOY `(1+WACC)^5`)** | **$4,264.1** | **$5,122.2** |
| **Implied Operating Enterprise Value** | **$5,700.6** | **$6,558.7** |
| *Terminal Value % of Operating EV (Diagnostic)* | *74.8%* | *78.1%* |
| *Implied Exit EV / FY31E GAAP EBITDA* | *10.4x* | *12.5x* |
| Plus: Corporate Unrestricted Cash & Equivalents | +336.2 | +336.2 |
| Less: Corporate Gross Debt (Carrying) | (268.7) | (268.7) |
| Plus: Net GP Co-Investments & Tech Stakes (80% of $854.6M) | +683.7 | +683.7 |
| Less: Present Value of TRA Liability (85% Tax Share @ 8.0%) | (125.0) | (125.0) |
| **Implied Total Economic Equity Value** | **$6,326.8** | **$7,184.9** |
| Divided by: Total Economic Diluted Shares (M) | 55.764 | 55.764 |
| **Implied Value Per Share ($)** | **$113.46** | **$128.84** |
| **Implied Upside vs. Current ($87.40)** | **+29.8%** | **+47.4%** |

*Terminal Value Concentration Diagnostic:* Terminal Value accounts for **74.8%** of Operating Enterprise Value under our Base Case Perpetuity DCF—modestly above the 50%–70% mature-company diagnostic benchmark flagged by `validate_dcf.py`. We intentionally **do not** tune WACC or terminal growth to force TV% inside 50%–70%: the 74.8% share is economically warranted by Hamilton Lane's ultra-capital-light 12%+ compounding profile (CapEx just 1.1% of revenue, Evergreen FEAUM growing 18.5%/yr) and conservative 10.20% WACC. Importantly, our Perpetuity TV implies a highly conservative **10.4x FY31E GAAP EBITDA** exit multiple—well below our 12.5x Exit Multiple cross-check ($128.84/sh) and below current peer valuations.

### Live 5×5 DCF Sensitivity Matrix (WACC × Terminal Growth `g`, Implied $/Share)

| WACC \ Terminal `g` | 2.00% | 2.50% | **3.00% (Base)** | 3.50% | 4.00% |
|---|---:|---:|---:|---:|---:|
| **9.20%** (-100 bps) | $116.97 | $123.31 | $130.66 | $139.32 | $149.63 |
| **9.70%** (-50 bps) | $109.78 | $115.19 | $121.42 | $128.64 | $137.14 |
| **10.20% (Base WACC)** | $103.47 | $108.14 | **$113.46** | $119.57 | $126.66 |
| **10.70%** (+50 bps) | $97.90 | $101.95 | $106.54 | $111.76 | $117.76 |
| **11.20%** (+100 bps) | $92.93 | $96.48 | $100.47 | $104.97 | $110.10 |

*(Even at the punitive +100 bps WACC / -100 bps `g` corner [11.20% WACC / 2.00% `g`], HLNE's intrinsic DCF value is **$92.93/sh**—still **+6.3% above** the current $87.40 share price, illustrating asymmetric downside protection!)*

---

## 3. Alt-Manager Sum-of-the-Parts (SOTP) Valuation — 35% Target Weight

Because institutional investors value recurring, high-margin Fee-Related Earnings differently from cyclical Carried Interest and balance-sheet investments, our SOTP values each earnings stream distinctly on a forward **FY2028E** basis:

| SOTP Component (FY2028E Forward Basis) | Metric ($M) | Target Multiple | Implied Value ($M) | $ / Share | % of Value |
|---|---:|---:|---:|---:|---:|
| **Economic Pre-Tax FRE (FY28E, SBC Strictly Expensed)** | **$372.6** | **17.0x** | **$6,333.8** | **$113.58** | **84.5%** |
| Net Realized Carried Interest / PRE (FY28E, Ex-FRPR) | $81.9 | 6.5x | $532.6 | $9.55 | 7.1% |
| Corporate Net Cash (Cash $336.2M − Debt $268.7M) | $67.5 | 1.0x | $67.5 | $1.21 | 0.9% |
| Corporate GP Co-Investments & Tech Stakes (80% Book) | $854.6 | 0.8x | $683.7 | $12.26 | 9.1% |
| Less: Present Value of TRA Liability (85% Tax Share) | ($125.0) | 1.0x | ($125.0) | ($2.24) | (1.7%) |
| **Total SOTP Implied Economic Equity Value** | — | — | **$7,492.5** | **$134.36** | **100.0%** |

*Multiple Justification:* Valuing **SBC-expensed** Economic Pre-Tax FRE ($372.6M) at **17.0x** equates to just **14.6x Management Reported Pre-Tax FRE** ($432.3M)—a disciplined multiple relative to high-FRE alt managers (`ARES`, `BX`, `BAM` at 18x–24x pre-tax FRE) and justified by HLNE's 14%+ recurring fee CAGR and 51%+ FRE margins. Net Carry / PRE ($81.9M, ex-FRPR) is conservatively capitalized at **6.5x** (range 5.0x–8.0x).

---

## 4. Comparable Company Analysis (10 Alt-Manager Peers) — 25% Target Weight

We benchmark HLNE against all **10 publicly traded U.S. alternative asset managers** as of the November 27, 2026 market close, separating the three direct private markets solutions peers (`STEP`, `GCMG`, `RPC` [formerly `P10`]) from seven scaled global alt managers (`ARES`, `BX`, `KKR`, `APO`, `TPG`, `CG`, `OWL`):

| Company (Ticker) | Sub-Sector | Close ($) | Mkt Cap ($M) | EV ($M) | LTM Rev ($M) | Op. Margin | Fwd EPS ($) | Fwd P/E | EV / LTM Rev | Div Yield |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| StepStone Group (`STEP`) | Solutions | $49.46 | $6,381 | $7,256 | $2,327 | (25.4%) | $3.52 | 14.1x | 3.1x | 2.7% |
| GCM Grosvenor (`GCMG`) | Solutions | $13.32 | $816 | $1,145 | $579 | 27.2% | $1.08 | 12.3x | 2.0x | 3.6% |
| Ridgepost Capital, ex-P10 (`RPC`) | Solutions | $9.92 | $1,231 | $1,691 | $326 | 31.7% | $1.14 | 8.7x | 5.2x | 1.6% |
| Ares Management (`ARES`) | Global Alts | $136.46 | $45,299 | $50,140 | $4,981 | 7.2% | $6.98 | 19.6x | 10.1x | 4.0% |
| Blackstone (`BX`) | Global Alts | $121.96 | $150,550 | $121,285 | $15,468 | 49.3% | $7.36 | 16.6x | 7.8x | 4.2% |
| KKR & Co. (`KKR`) | Global Alts | $95.78 | $87,935 | $143,500 | $23,821 | 25.0% | $7.19 | 13.3x | 6.0x | 0.8% |
| Apollo Global (`APO`) | Global Alts | $122.97 | $72,606 | $97,514 | $30,494 | 9.2% | $10.59 | 11.6x | 3.2x | 1.8% |
| TPG Inc. (`TPG`) | Global Alts | $48.59 | $18,702 | $13,077 | $4,649 | 13.9% | $3.60 | 13.5x | 2.8x | 4.8% |
| Carlyle Group (`CG`) | Global Alts | $40.70 | $14,403 | $28,543 | $2,774 | 21.6% | $4.84 | 8.4x | 10.3x | 3.4% |
| Blue Owl Capital (`OWL`) | Private Credit | $9.37 | $14,760 | $13,579 | $3,069 | 30.2% | $0.98 | 9.6x | 4.4x | 9.8% |
| **Maximum** | — | — | — | — | — | **49.3%** | — | **19.6x** | **10.3x** | **9.8%** |
| **75th Percentile** | — | — | — | — | — | **29.5%** | — | **13.9x** | **7.4x** | **4.1%** |
| **Median (10 Peers)** | — | — | — | — | — | **23.3%** | — | **12.8x** | **4.8x** | **3.5%** |
| **25th Percentile** | — | — | — | — | — | **10.4%** | — | **10.1x** | **3.1x** | **2.0%** |
| **Minimum** | — | — | — | — | — | **(25.4%)** | — | **8.4x** | **2.0x** | **0.8%** |
| **Hamilton Lane (`HLNE`)** | **Solutions** | **$87.40** | **$4,874** | **$4,806** | **$872** | **43.7%** | **$7.12** | **12.3x** | **5.5x** | **2.7%** |

*Comps Implied Valuation:* Applying our target **14.0x** multiple (`[ASSUMPTION]`, inline with direct peer `STEP` at 14.1x and the 75th percentile 13.9x—warranted by HLNE's 43.7% GAAP EBIT margin, 51% FRE margin, and net cash balance sheet) to **FY2028E Non-GAAP EPS of $7.12** yields **$99.66/sh** (+14.0% upside; 25th–75th peer quartile range: **$71.88 – $99.07**).

---

## 5. Blended 12-Month Target Price, Scenarios & Catalysts

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base ($) |
|---|---:|---:|---:|---:|---:|
| Unlevered DCF — Perpetuity Growth (EOY, SBC-Expensed) | $101.95 | **$113.46** | $128.64 | **40%** | $45.38 |
| Alt-Manager FRE / PRE Sum-of-the-Parts (FY28E) | $115.55 | **$134.36** | $153.17 | **35%** | $47.03 |
| Trading Comps (10 Alt-Manager Peers, P / FY28E EPS) | $71.88 | **$99.66** | $99.07 | **25%** | $24.92 |
| Unlevered DCF — Exit Multiple (12.5x FY31E EBITDA, Cross-Check) | $115.61 | $128.84 | $143.62 | 0% | $0.00 |
| **Blended 12-Month Target Price (Exact → Rounded)** | **$99.19** | **$117.32 → $117.00** | **$129.83** | **100%** | **$117.32** |

### Probability-Weighted Scenario Matrix (Bear 20% / Base 60% / Bull 20%)

| Scenario | Prob. | Evergreen FEAUM CAGR | WACC / `g` | FY28E Non-GAAP EPS | Blended Target | Implied Return | Weighted Contrib. |
|---|---:|---:|---|---:|---:|---:|---:|
| **Bear Case** (Higher-for-Longer / Wealth Slowdown) | 20% | 9.0% | 10.67% / 2.50% | $5.08 | **$71.00** | (18.8%) | $14.20 |
| **Base Case** (Secular Evergreen & Solutions Compounding) | 60% | 18.5% | 10.20% / 3.00% | $7.12 | **$117.00** | +33.9% | $70.20 |
| **Bull Case** (Accelerated Wealth & Carry Recovery) | 20% | 26.0% | 9.72% / 3.50% | $9.35 | **$181.00** | +107.1% | $36.20 |
| **Probability-Weighted Expected Value** | **100%** | — | — | — | — | **+38.0%** | **$120.60** |

### Key Upcoming Catalysts (Next 12 Months)
1. **Q3 FY2027 Earnings (Feb 2027):** First full quarter under the Rogers / Delgado-Moreira Co-CEO structure; watch Evergreen net inflows (> $800M/qtr) and FRE margin durability (>50%).
2. **Russell Investments Sale Closing (Expected Q1 CY2027):** Expected realization of ~$50M cash proceeds and ~$18M gain while retaining commercial distribution partnership.
3. **Secondary Fund VII & GP-Led Secondaries Subsequent Closes (FY27–FY28):** Additional fee-earning closes generating retroactive catch-up fees on committed capital following July 2026's $1.3B first close.
4. **Guardian Life / Park Avenue Securities Ramp (CY2027):** Scaling of $500M/yr insurance commitments, $250M Evergreen seed deployment, and wealth distribution across 2,400+ PAS advisors.
5. **Opportunistic Buyback Execution & Dividend Hike (May 2027):** Deployment of remaining $30M buyback authorization at ~12x FRE and potential 10th consecutive annual dividend increase at Q4 FY27 earnings.
