DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: NVIDIA Corporation (NASDAQ: NVDA)

**Date:** November 28, 2026  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Rating:** **BUY** *(Standardized Scale: Buy >= +15.0% | Hold -10.0% to +15.0% | Sell <= -10.0%)*  
**Current Share Price (Nov 27, 2026 Close):** **$150.49**  
**12-Month Price Target:** **$193.00** *(+28.2% Price Return | +28.9% Total Return incl. 0.66% Fwd Dividend Yield)*  
**Scenario Targets (Blended):** Bear **$115.00** (-23.6%) | Base **$193.00** (+28.2%) | Bull **$272.00** (+80.7%)  
**Probability-Weighted Expected Value (25% / 55% / 20%):** **$189.78** (+26.1%)  
**Reconciled Model:** `research/companies/NVDA/models/NVDA_Financial_Model_2026-11-28.xlsx` *(QA Verified: `recalc_xlsx.py` 0 errors / 0 uncached formulas; `validate_dcf.py` PASS, 0 errors / 0 warnings)*

---

## 1. EXECUTIVE VALUATION SUMMARY

We initiate coverage on NVIDIA Corporation (**NASDAQ: NVDA**) with a **BUY** rating and a **12-month Price Target of $193.00**, representing **+28.2% price upside** (**+28.9% total return** including the $1.00 annualized cash dividend) from the November 27, 2026 closing price of **$150.49** (S&P Global Market Intelligence, Nov 28, 2026).

NVIDIA's shares have corrected **-38.2%** from their October 6, 2026 52-week high of **$243.37**—and **-30.1%** over the past month—following three converging shocks: (1) an extraordinary 11-day corporate governance crisis in November 2026 (co-founder Jensen Huang's abrupt November 11 resignation and unanimous Board reinstatement on November 22/23 amid foreign-intelligence and export-control scrutiny), (2) investor concern over **$518 billion** in multi-year supply/lease commitments and **$118.0 billion** in third-party credit support guarantees (led by $105.0 billion supporting SB Energy/OpenAI's 4.25 GW Ohio campus), and (3) a jump in the 10-year U.S. Treasury yield to **4.94%** alongside Q4 FY2027 gross margin guidance of 71.0%–72.0% during the initial Vera Rubin NVL72 ramp (Form 8-Ks filed Nov 12, Nov 17, Nov 23, 2026).

At **$150.49**, however, the market is pricing NVIDIA at just **11.8x our conservative FY2028E GAAP EPS ($12.70)**, **14.7x LTM EV/EBITDA**, and **6.1x FY2028E EV/Revenue**—a **37% P/E discount** and **50% LTM EV/EBITDA discount** to our seven-company AI semiconductor peer median (18.6x NTM P/E; 29.3x LTM EV/EBITDA), despite NVIDIA delivering **67.2% LTM GAAP EBITDA margins**, **144.6% ROIC**, and **+103% YoY Q3 FY2027 revenue growth**. Crucially, our valuation does **not** rely on aggressive Street forecasts ($726.2B consensus FY2028E revenue vs. our conservative **$584.8B** Base Case [ASSUMPTION]) or peak margins: we embed **-600 bps of GAAP gross margin compression** (74.0% FY27E → 68.0% FY32E), **-800 bps of GAAP EBIT margin compression** (65.0% → 57.0%), a stringent **12.00% WACC**, full expensing of stock-based compensation ("SBC") in UFCF, and zero credit for future non-operating equity gains. Even under these disciplined assumptions—and well below the Street consensus target of $242.43 (+61.1%; 63 analysts, S&P Global Nov 24, 2026)—NVIDIA offers compelling risk-adjusted upside.

### Blended Valuation Summary (Reconciled to `Valuation Summary` Tab)

| Valuation Methodology | Low ($) | Base ($) | High ($) | Weight | Weighted Base ($) | Key Parameters & Basis |
|---|---:|---:|---:|---:|---:|---|
| **DCF — Perpetuity Growth** | $158.90 | **$173.87** | $192.66 | 40% | $69.55 | WACC 12.00%, g 3.25% (±50 bps range); mid-year UFCF & TV |
| **DCF — Exit EV/EBITDA Multiple** | $198.11 | **$213.80** | $230.13 | 20% | $42.76 | 13.0x FY32E EBITDA (12.0x–14.0x); end-of-year discounted |
| **Trading Comps — EV / NTM EBITDA** | $165.71 | **$196.35** | $226.99 | 20% | $39.27 | 10.5x / 12.5x / 14.5x FY28E EBITDA ($370.5B) |
| **Trading Comps — NTM P/E** | $177.81 | **$209.56** | $236.62 | 20% | $41.91 | 14.0x / 16.5x / 18.6x (peer median) FY28E GAAP EPS ($12.70) |
| *52-Week Trading Range (Reference)* | *$124.50* | *$150.49* | *$243.37* | *0%* | *$0.00* | *Market reference only (Nov 2025 – Nov 2026)* |
| **Blended Implied Value (Unrounded)** | **$171.89** | **$193.49** | **$215.81** | **100%** | **$193.49** | **60% Intrinsic DCF / 40% Trading Comps** |
| **12-Month Target Price (Rounded)** | — | **$193.00** | — | — | — | **+28.2% Price Upside / +28.9% Total Return → BUY** |

*(Note on Precedent Transactions: Given NVIDIA's $3.63 trillion equity market capitalization, a strategic M&A buyout is effectively impossible; accordingly, Precedent Transactions receive 0% weight and are omitted as non-applicable.)*

---

## 2. WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD

We construct a 3-tranche **gross-capitalization WACC** (`Total Capital = Market Cap [E] + Total Gross Debt [D] + Preferred Stock [P]`) on the `WACC` tab, excluding operating lease liabilities ($5,777M LT as of Q3 FY27A) because operating lease rent is already expensed inside GAAP EBIT and UFCF.

| WACC Component | Value | Weight / Detail | Primary Source & Methodology |
|---|---:|---:|---|
| Current Share Price | $150.49 | — | NASDAQ close Nov 27, 2026 (S&P Global Market Intelligence) |
| Fully Diluted Shares (Q3 FY27) | 24,186M | — | Q3 FY2027 Form 8-K (24,106M basic + 80M dilutive RSUs/PSUs) |
| **Market Value of Equity (E)** | **$3,639,751M** | **99.12%** | Diluted Market Cap ($3.64T) |
| **Total Gross Debt (D)** | **$32,371M** | **0.88%** | Q3 FY27A LT Debt ($32,371M) + ST Debt ($0); excl. op. leases |
| **Preferred Stock (P)** | **$0M** | **0.00%** | None issued per Q3 FY2027 Form 8-K |
| **Total Gross Capitalization (E+D+P)** | **$3,672,122M** | **100.00%** | Gross-capitalization weighting (NCI = $0) |
| Risk-Free Rate (`Rf`) | 4.94% | — | 10-Year US Treasury Constant Maturity yield, Nov 27, 2026 (YCharts/FRED) |
| Equity Risk Premium (`ERP`) | 4.75% | — | [ASSUMPTION] Implied US ERP consistent with ~4.9% UST yield environment |
| Forward Equity Beta | 1.50 | — | [ASSUMPTION] Peer-anchored / Blume-adjusted forward beta (see note below) |
| **Cost of Equity (`Ke`)** | **12.07%** | `Rf + Beta × ERP` | `4.94% + 1.50 × 4.75% = 12.065%` |
| Pre-Tax Marginal Cost of Debt (`Kd`) | 5.55% | — | 10Y UST (4.94%) + 61 bps AA-/Aa2 spread (matches June 2026 senior notes) |
| Effective Tax Rate | 17.00% | — | Linked to `Income Statement` (midpoint of FY27 16%–18% guidance) |
| **After-Tax Cost of Debt** | **4.61%** | `Kd × (1 - t)` | `5.55% × (1 - 17.0%) = 4.607%` |
| **Weighted Average Cost of Capital (WACC)** | **12.00%** | **Active Rate** | `99.12% × 12.065% + 0.88% × 4.607% = 11.9993%` |

**Beta Methodology & Sensitivity Disclosure:** S&P Global Market Intelligence reports a raw 5-year historical equity beta of **2.25** for NVDA, which is heavily upward-skewed by NVDA's 10x multi-year parabolic equity appreciation (2023–2026) and the idiosyncratic November 2026 CEO resignation/reinstatement shock. Because a $3.6T mega-cap cash-generative semiconductor platform exhibits mean-reverting systematic risk over a 5-year DCF horizon, we apply a forward-looking beta of **1.50** [ASSUMPTION]—closely matching profitable mega-cap AI semiconductor peer **Broadcom (AVGO, 1.51)** and sitting above **TSMC (1.23)**. For complete transparency, applying an unadjusted raw historical beta of 2.25 would lift WACC to ~15.5% and reduce Perpetuity DCF value to ~$118/share—reinforcing why our sensitivity grid spans up to 13.00% WACC and our Bear Case sits at $115.

---

## 3. DISCOUNTED CASH FLOW (DCF) ANALYSIS

### Explicit 5-Year Forward Horizon & Valuation Date Alignment
Because NVIDIA is already 10 months into FY2027 (with 9M FY2027 actual revenue of $293.7B and Q3 FY2027 balance sheet reported as of October 25, 2026, and FY2027 ending January 31, 2027—just two months from our November 28, 2026 valuation date), our DCF models **five full forward fiscal years (`FY2028E–FY2032E`)** anchored on the **Q3 FY2027A actual Balance Sheet** bridge. This avoids double-counting 9M FY2027 cash flows already reflected in Q3 cash while remaining slightly conservative by excluding ~2 months of Q4 FY2027 stub FCF.

### Base Case Unlevered Free Cash Flow (UFCF) Build (`FY2028E–FY2032E`, $ in millions) [ASSUMPTION]

| Line Item ($M) | FY2028E | FY2029E | FY2030E | FY2031E | FY2032E | 5Y Total / CAGR |
|---|---:|---:|---:|---:|---:|---:|
| **Revenue** | **$584,835** | **$691,304** | **$767,784** | **$822,999** | **$865,765** | *10.3% (FY28–32)* |
| *YoY Revenue Growth (%)* | *38.0%* | *18.2%* | *11.1%* | *7.2%* | *5.2%* | *15.4% (FY27–32)* |
| **GAAP Operating Income (EBIT; SBC Expensed)** | **$363,183** | **$418,930** | **$454,528** | **$475,693** | **$493,486** | **$2,205,820** |
| *GAAP EBIT Margin (%)* | *62.1%* | *60.6%* | *59.2%* | *57.8%* | *57.0%* | *Avg: 59.3%* |
| Less: Cash Taxes on EBIT (17.0%) | (61,741) | (71,218) | (77,270) | (80,868) | (83,893) | (374,989) |
| **NOPAT (EBIAT)** | **$301,442** | **$347,712** | **$377,258** | **$394,825** | **$409,593** | **$1,830,830** |
| Plus: Depreciation & Amortization | 7,310 | 9,678 | 11,901 | 13,991 | 16,017 | 58,897 |
| Less: Capital Expenditures (3.0% of Rev) | (17,545) | (20,739) | (23,034) | (24,690) | (25,973) | (111,981) |
| Less: Increase in Net Working Capital (-ΔNWC) | (18,287) | (10,274) | (7,545) | (5,496) | (5,557) | (47,158) |
| **Unlevered Free Cash Flow (UFCF)** | **$272,920** | **$326,377** | **$358,580** | **$378,631** | **$394,080** | **$1,730,588** |
| *Memo: GAAP EBITDA (EBIT + D&A)* | *$370,493* | *$428,608* | *$466,429* | *$489,684* | *$509,503* | *$2,264,717* |
| Mid-Year Discount Period (`t - 0.5`) | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 | — |
| Discount Factor (`1 / (1 + 12.00%)^(t-0.5)`) | 0.9449 | 0.8437 | 0.7533 | 0.6726 | 0.6006 | — |
| **PV of Explicit UFCF** | **$257,889** | **$275,361** | **$270,119** | **$254,668** | **$236,639** | **$1,294,675** |

*(Critical Accounting Integrity Note: Stock-based compensation—modeled at 2.00%–2.30% of revenue, or $11.7B in FY28E rising to $19.9B in FY32E—is strictly retained as a real operating cash expense in GAAP EBIT and UFCF, consistent with institutional valuation best practices and NVIDIA's own Q1 FY2027 decision to include SBC in Non-GAAP reporting.)*

### Terminal Value & Enterprise-to-Equity Bridge ($ in millions, except per share)

| Bridge Component | Perpetuity Growth (`g = 3.25%`) | Exit Multiple (`13.0x FY32E EBITDA`) | Discounting & Bridge Convention |
|---|---:|---:|---|
| PV of Explicit 5-Year UFCFs (`FY28E–FY32E`) | $1,294,675 | $1,294,675 | Mid-year (`t = 0.5..4.5`) at 12.00% WACC |
| Undiscounted Terminal Value | $4,650,234 | $6,623,543 | Perp: `$394.1B × 1.0325 / (12.00% - 3.25%)` |
| **PV of Terminal Value** | **$2,792,773** | **$3,758,497** | **Perp: `(1+WACC)^4.5`; Exit Mult: `(1+WACC)^5.0`** |
| **Implied Enterprise Value (EV)** | **$4,087,449** | **$5,053,172** | Sum of explicit PV + PV of TV |
| *TV as % of Enterprise Value (Diagnostic)* | *68.3%* | *74.4%* | *Perpetuity TV/EV 68.3% sits inside 50%–70% benchmark* |
| Plus: Cash & Marketable Securities (Q3 FY27A) | $97,731 | $97,731 | Cash $29,089M + Mkt Debt $24,423M + Mkt Equity $44,219M |
| Plus: Non-Marketable Equity Investments (80%) | $52,422 | $52,422 | Q3 FY27A carrying value $65,528M × 80% net-of-tax/illiquidity |
| Less: Total Gross Debt (Q3 FY27A) | $(32,371) | $(32,371) | Long-Term Debt $32,371M; ST Debt $0; op. leases excluded |
| Less: Preferred Stock & NCI | $0 | $0 | Zero preferred; zero non-controlling interest |
| **Implied Equity Value** | **$4,205,231** | **$5,170,955** | Net non-operating bridge = +$117,782M (+$4.87/sh) |
| Fully Diluted Shares (M) | 24,186 | 24,186 | Q3 FY2027 Form 8-K |
| **Implied Share Price ($)** | **$173.87** | **$213.80** | **+15.5% (Perp) / +42.1% (Exit Mult) vs. $150.49** |
| *Cross-Check (Implied Exit Mult / Implied g)* | *9.1x FY32E EBITDA* | *5.71% implied g* | *Perpetuity implies a highly conservative 9.1x exit multiple* |

### Centered 5×5 DCF Sensitivity Matrices (Live `SUMPRODUCT` Formulas on `DCF` Tab)

**Table 3A — Implied Share Price ($): WACC vs. Terminal Growth Rate (`g`) — Perpetuity Growth Method**

| WACC \ Terminal `g` | 2.25% | 2.75% | **3.25% (Base)** | 3.75% | 4.25% |
|---|---:|---:|---:|---:|---:|
| **11.00%** | $178.66 | $186.49 | $195.33 | $205.40 | $216.96 |
| **11.50%** | $169.36 | $176.24 | $183.95 | $192.66 | $202.57 |
| **12.00% (Base)** | $161.02 | $167.10 | **[$173.87]** | $181.46 | $190.03 |
| **12.50%** | $153.50 | $158.90 | $164.88 | $171.55 | $179.02 |
| **13.00%** | $146.68 | $151.50 | $156.81 | $162.70 | $169.27 |

**Table 3B — Implied Share Price ($): WACC vs. Exit EV/EBITDA Multiple — Exit Multiple Method**

| WACC \ Exit Multiple | 11.0x | 12.0x | **13.0x (Base)** | 14.0x | 15.0x |
|---|---:|---:|---:|---:|---:|
| **11.00%** | $197.12 | $209.62 | $222.12 | $234.62 | $247.13 |
| **11.50%** | $193.46 | $205.68 | $217.91 | $230.13 | $242.36 |
| **12.00% (Base)** | $189.89 | $201.85 | **[$213.80]** | $225.75 | $237.71 |
| **12.50%** | $186.42 | $198.11 | $209.80 | $221.49 | $233.18 |
| **13.00%** | $183.03 | $194.46 | $205.89 | $217.33 | $228.76 |

Notably, across 24 of 25 cells in the Perpetuity Growth grid—and all 25 cells in the Exit Multiple grid—NVIDIA's intrinsic value exceeds the November 27, 2026 closing price of $150.49.

---

## 4. COMPARABLE COMPANY ANALYSIS (`Comparable Companies` Tab)

We benchmark NVIDIA against **seven public AI semiconductor, foundry, memory, and networking peers** using S&P Global Market Intelligence data as of November 27–28, 2026 (`stockanalysis.com`). Intel (`INTC`, -$12.0B LTM net loss) is excluded from peer multiple medians to avoid distressed-earnings distortion, though discussed qualitatively in Task 1.

| Company (Ticker) | Price ($) | Mkt Cap ($B) | EV ($B) | LTM Rev ($B) | LTM EBITDA Margin | EV / LTM Rev | EV / NTM Rev | EV / LTM EBITDA | NTM P/E | 3Y Rev CAGR (Est.) |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Broadcom (`AVGO`) | $312.34 | $1,490.0 | $1,530.0 | $89.1 | 58.7% | 17.2x | 9.7x | 29.3x | 18.0x | 62.9% |
| AMD (`AMD`) | $424.54 | $703.2 | $696.6 | $45.4 | 24.5% | 15.3x | 8.3x | 62.5x | 28.2x | 57.1% |
| TSMC (`TSM`) | $353.34 | $1,710.0 | $1,620.0 | $155.2 | 72.8% | 10.4x | 7.3x | 14.3x | 17.0x | 36.9% |
| Marvell Tech (`MRVL`) | $140.54 | $115.0 | $116.3 | $9.5 | 30.2% | 12.3x | 7.4x | 40.8x | 23.2x | 47.3% |
| QUALCOMM (`QCOM`) | $179.27 | $191.8 | $200.1 | $43.1 | 24.6% | 4.6x | 4.4x | 18.8x | 18.6x | 13.2% |
| Arm Holdings (`ARM`) | $171.55 | $183.6 | $180.4 | $5.5 | 20.7% | 33.0x | 25.6x | 159.7x | 66.7x | 31.2% |
| Micron Tech (`MU`) | $646.95 | $734.3 | $666.0 | $133.2 | 81.7% | 5.0x | 2.4x | 6.1x | 3.7x | 33.6% |
| **Peer Maximum** | — | $1,710.0 | $1,620.0 | $155.2 | 81.7% | 33.0x | 25.6x | 159.7x | 66.7x | 62.9% |
| **Peer 75th Percentile** | — | $1,112.1 | $1,113.3 | $111.1 | 65.7% | 16.3x | 9.0x | 51.7x | 25.7x | 52.2% |
| **Peer Median** | — | **$703.2** | **$666.0** | **$45.4** | **30.2%** | **12.3x** | **7.4x** | **29.3x** | **18.6x** | **36.9%** |
| **Peer 25th Percentile** | — | $187.7 | $190.3 | $26.3 | 24.6% | 7.7x | 5.9x | 16.6x | 17.5x | 32.4% |
| **Peer Minimum** | — | $115.0 | $116.3 | $5.5 | 20.7% | 4.6x | 2.4x | 6.1x | 3.7x | 13.2% |
| **NVIDIA (`NVDA` — Model Base)** | **$150.49** | **$3,639.8** | **$3,574.4** | **$361.8** | **67.2%** | **9.9x** | **6.1x** | **14.7x** | **11.8x** | **47.4%** |

*(Source: S&P Global Market Intelligence via Stock Analysis as of Nov 27–28, 2026; NVDA subject multiples computed live from `Comparable Companies` tab.)*

**Relative Valuation Framing:** Despite commanding more than 2x the peer median EBITDA margin (67.2% vs. 30.2%) and higher revenue growth (47.4% modeled FY26–29E CAGR vs. 36.9% peer median), NVDA trades at a steep discount across every multiple due to hyperscaler CapEx peak-earnings skepticism, its $518B/$118B commitment/guarantee overhang, and the November 2026 CEO governance shock. Rather than assuming NVDA re-rates to a premium over peers, we apply **deliberately conservative discounts to peer medians**:
- **NTM (FY28E) EV/EBITDA of 12.5x** (range 10.5x–14.5x vs. peer LTM median 29.3x and TSMC 14.3x): Applied to FY28E EBITDA of $370,493M plus +$117,782M net cash/investments bridge yields **$196.35/share** (range $165.71–$226.99).
- **NTM (FY28E) P/E of 16.5x** (range 14.0x–18.6x peer median; below AVGO 18.0x, TSM 17.0x, AMD 28.2x): Applied to FY28E GAAP EPS of $12.70 yields **$209.56/share** (range $177.81–$236.62).

---

## 5. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED CROSS-CHECK

All three scenarios are live-switchable via the single `Case` cell (`Scenarios!B5`) across the entire workbook:

| Scenario | Prob. | FY27–32E Rev CAGR | FY32E EBIT Margin | DCF Perp. ($) | Blended Target ($) | Weighted Contrib. ($) | Core Scenario Narrative |
|---|---:|---:|---:|---:|---:|---:|---|
| **Bear Case (Case = 1)** | 25% | 4.1% | 47.5% | $87.79 | **$115.46** | $28.87 | FY29E -5.2% CapEx digestion dip; GM falls to 62%; ASIC share loss; 2.5% g / 10x exit |
| **Base Case (Case = 2)** | 55% | 15.4% | 57.0% | $173.87 | **$193.49** | $106.42 | Vera Rubin ramp (+38% FY28E) then decelerates to 5%; GM compresses -600 bps to 68% |
| **Bull Case (Case = 3)** | 20% | 23.3% | 61.9% | $259.91 | **$272.48** | $54.50 | Sustained AI factory + Sovereign + Physical AI cycle ($1.2T FY32E rev); 71.5% GM |
| **Probability-Weighted** | **100%** | **14.1%** | **55.6%** | **$169.56** | **$189.78** | **$189.78** | **+26.1% Expected Return — Tightly Validates $193.00 Target** |

---

## 6. KEY CATALYSTS & RISKS TO PRICE TARGET

### Upcoming 12-Month Catalysts
1. **Q3 FY2027 Form 10-Q Filing & Independent Investigation Conclusion (Dec 2026 – Q1 CY2027):** Formal filing of the delayed Q3 FY2027 Form 10-Q, appointment of NVIDIA's first Chief Compliance Officer, and clean closure of the independent Board committee investigation should materially compress the November 2026 governance discount.
2. **Q4 FY2027 Earnings Release (Late February 2027):** Execution against the $130.0B (±3%) 14-week Q4 revenue outlook and clarity on Vera Rubin NVL72 gross margin recovery trajectory beyond the 71.0%–72.0% launch trough.
3. **GTC 2027 Keynote (March 2027):** Jensen Huang's return to the global stage showcasing Rubin Ultra (H2 2027, 1 MW racks), Feynman (2028) architecture details, standalone Vera CPU wins, and Physical AI / Cosmos / DRIVE Thor commercial ramps.
4. **Accelerated Capital Return Deployment ($227.3B Authorization):** Aggressive opportunistic share repurchases around $150/share (~11.8x FY28E P/E) funded by ~$200B+ FY27E FCF provide strong downside technical support and EPS accretion.
5. **Hyperscaler CY2027 CapEx Guidance Prints (Jan–Feb 2027):** Confirmation of sustained 2027 AI infrastructure budgets from Microsoft, Amazon, Alphabet, Meta, and Oracle would refute near-term digestion fears.

### Quantified Downside Risks to Target Price
1. **Adverse Investigation or Export-Control Penalty (-$20 to -$35/sh):** Any unexpected finding from the independent Board committee or DOJ/BIS enforcement action affecting senior leadership or imposing broad geographic licensing caps.
2. **Hyperscaler CapEx Digestion & Margin Compression (Bear Case: -$35/sh to $115):** A 12-month pause in cloud GPU orders combined with HBM4/ASIC margin compression toward 62%–65% gross margin and supply-commitment write-downs ($390B book).
3. **Counterparty Distress on Neocloud / OpenAI Credit Guarantees (-$10 to -$25/sh):** Default or financing failure among neoclouds ($32B commitments) or SB Energy/OpenAI ($105B phased guarantees starting FY29) triggering balance-sheet charges or equity write-downs on the $109.7B investment book.
4. **Higher-for-Longer Interest Rates (+100 bps WACC = -$17/sh):** Further rise in 10-year U.S. Treasury yields above 5.5% pushing WACC from 12.0% to 13.0% lowers Perpetuity DCF fair value from $173.87 to $156.81.
5. **Taiwan Strait Geopolitical Shock (Tail Risk):** Any disruption to TSMC wafer/CoWoS production would halt global AI hardware deliveries across NVIDIA's entire Data Center franchise.
