DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)
VALUATION ANALYSIS: Dollar General Corporation (NYSE: DG)
Date: 2026-11-30 | Market Anchor: 2026-11-30 Close ($137.97/sh)
Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]

# EXECUTIVE VALUATION SUMMARY

We initiate coverage on **Dollar General Corporation (NYSE: DG)** with a **Buy** rating and a **12-month Price Target of $166.00**, representing **+20.3% price upside** from the November 30, 2026 closing price of **$137.97** (and **+22.0% total return** including the well-covered $2.36/share annual dividend yielding 1.7%). Our valuation is anchored on an integrated, 9-tab live-formula financial model (`research/companies/DG/models/DG_Financial_Model_2026-11-30.xlsx`, 1,325 formulas, zero errors) combining a primary **5-Year Mid-Year Perpetuity DCF (50% weight)** with two peer-benchmarked **Trading Comparables methodologies (30% FY2026E Funded EV/EBITDA; 20% FY2027E Forward P/E)** — all three of which converge tightly around **$166–$167/share**.

| Headline Metric | Value | Source / Basis |
|---|---|---|
| **Rating** | **Buy** | Standardized scale (`>= +15.0%` 12M expected return) |
| **Current Share Price (2026-11-30)** | **$137.97** | NYSE / `yfinance` close (52W Range: `$99.57 – $158.23`) |
| **12-Month Price Target** | **$166.00** | Blended raw `$166.46` -> rounded `$166.00` (`+20.3%` upside) |
| **Annual Dividend / Total Return** | **$2.36 (1.7%) / +22.0%** | Quarterly `$0.59/sh` per Q2 FY26 10-Q |
| **Fully Diluted Shares (TSM)** | **222.54M** | `220.62M` basic (Aug 25, 2026) + `1.92M` RSUs/PSUs (`0` ITM options) |
| **Diluted Market Cap** | **$30,703.3M** | `$137.97 × 222.54M` (`$30,438.5M` basic Mkt Cap) |
| **Gross Funded Debt / Cash (Q2 FY26A)** | **$4,570.8M / $1,589.6M** | Excl. `$11,202.3M` ASC 842 operating lease liabilities |
| **Current Funded Enterprise Value** | **$33,684.5M** | `$30,703.3M + $4,570.8M - $1,589.6M` (`9.6x` LTM EBITDA / `9.3x` FY26E) |
| **WACC / Base Terminal Growth (`g`)** | **8.45% / 2.50%** | Gross-Cap `E+D+P`; `Rf = 4.92%`, `Beta = 0.75`, `ERP = 5.50%` |
| **Bear / Base / Bull Blended Targets** | **$116.48 / $166.00 / $200.01** | Prob-Weighted EV (`20%/60%/20%`): **$162.90** (`+18.1%`) |

---

## 1. RETAIL LEASE ACCOUNTING & BALANCE SHEET BRIDGE DISCIPLINE

A critical institutional nuance in valuing small-box U.S. discount retailers is **ASC 842 Operating Lease consistency**. As of July 31, 2026 (Q2 FY2026 Form 10-Q), Dollar General carried **$11,202.3 million** in operating lease liabilities (`$1,572.0M` current + `$9,630.3M` non-current) alongside **$4,570.8 million** in funded debt obligations (`$12.7M` current + `$4,558.1M` long-term senior notes & finance leases). Because GAAP Operating Income (EBIT), GAAP EBITDA, and DCF Unlevered Free Cash Flow (UFCF) **already deduct $1.99B–$2.03B of annual store operating lease rent**, adding operating lease liabilities to Enterprise Value or WACC debt weights would double-count the lease obligation and distort valuation multiples.

Accordingly, throughout our **WACC, DCF Equity Bridge, and 11-Peer Comparable Companies analysis**, we consistently use **Funded Debt / Funded Enterprise Value** (strictly excluding ASC 842 operating leases across DG and every single peer), while transparently tracking **Lease-Adjusted Debt / GAAP EBITDAR** on the Balance Sheet to monitor investment-grade credit health:
- **FY2024A (Trough):** Funded Debt `$6,238.5M` + Operating Leases `$11,224.9M` = `$17,463.4M` / FY24 EBITDAR `$4,575.8M` = **`3.82x`** (triggered Moody's downgrade to `Baa3` and March 2025 Covenant Relief Period pausing buybacks).
- **FY2025A:** Funded Debt slashed `-$1,658.2M` to `$4,580.3M` -> Lease-Adjusted Debt / EBITDAR improved to **`3.00x`**.
- **LTM Q2 FY2026A:** Funded Debt `$4,570.8M` + Leases `$11,202.3M` = `$15,773.1M` / LTM EBITDAR `$5,549.8M` = **`2.84x`** — **below management's ~3.0x IG target**, unlocking up to `$700M` in resumed 2H FY2026 buybacks and projecting further deleveraging to **`2.21x` by FY2030E** even while returning `$5.4B` in cumulative 5-year share repurchases `[ASSUMPTION]`.

---

## 2. WEIGHTED AVERAGE COST OF CAPITAL (WACC)

We construct WACC on a **3-tranche gross-capitalization basis (`E + D + P`)** per `dcf-model` standards (`WACC` tab):

| WACC Component | Symbol | Value | Basis / Source |
|---|---|---|---|
| Risk-Free Rate (10Y US Treasury) | `Rf` | **4.92%** | Live CBOE `^TNX` close (`4.923%`) on `2026-11-30` |
| Equity Beta (Peer-Informed) | `β` | **0.75** | `[ASSUMPTION]` Peer-informed defensive discount retail beta (vs. raw 5Y `0.191` distorted by DG's idiosyncratic 2023–2024 drawdown; peers: DLTR `0.69`, FIVE `0.91`, WMT `0.53`, TGT `0.93`, ROST `0.85`) |
| US Equity Risk Premium | `ERP` | **5.50%** | `[ASSUMPTION]` Damodaran / Kroll institutional US ERP benchmark |
| **Cost of Equity (CAPM)** | **`Ke`** | **9.05%** | `4.923% + 0.75 × 5.50% = 9.048%` |
| Pre-Tax Cost of Debt | `Kd` | **5.85%** | `[ASSUMPTION]` BBB / Baa3 10Y IG corporate bond yield (`4.92%` UST + `~93 bps` spread; S&P BBB Stable / Moody's Baa3 Stable) |
| Effective / Marginal Tax Rate | `t` | **24.50%** | Guided FY26E ETR post-WOTC expiration (Q2 FY26 Release) |
| **After-Tax Cost of Debt** | **`Kd(1-t)`** | **4.42%** | `5.85% × (1 - 24.50%) = 4.417%` |
| Diluted Equity Market Cap (`E`) | `E` | **$30,703.3M** | Weight `We = 87.04%` |
| Gross Funded Debt (`D`) | `D` | **$4,570.8M** | Weight `Wd = 12.96%` |
| Preferred Stock (`P`) | `P` | **$0.0M** | Weight `Wp = 0.00%` (Sum Check `= 100.00%`) |
| **Weighted Average Cost of Capital** | **`WACC`** | **8.45%** | **`87.04% × 9.048% + 12.96% × 4.417% = 8.448%`** |

---

## 3. DISCOUNTED CASH FLOW (DCF) VALUATION

### Base Case 5-Year Unlevered Free Cash Flow (UFCF) Projection `[ASSUMPTION]`

All explicit UFCF lines link live from `Income Statement`, `Cash Flow Statement`, and `Balance Sheet` (`DCF` tab). **Stock-Based Compensation (`~$102M–$120M/yr`) is treated strictly as a real economic operating expense** inside GAAP EBIT and is **NOT** added back to UFCF.

| UFCF Schedule ($M) | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 5Y Total |
|---|---:|---:|---:|---:|---:|---:|
| Net Sales | 44,520.5 | 46,459.8 | 48,382.4 | 50,280.6 | 52,111.7 | 241,755.0 |
| Operating Income (EBIT; SBC Expensed) | 2,506.5 | 2,787.6 | 3,096.5 | 3,368.8 | 3,569.6 | 15,329.0 |
| *EBIT Margin (%)* | *5.63%* | *6.00%* | *6.40%* | *6.70%* | *6.85%* | *+169 bps vs. FY25A* |
| Less: Cash Taxes on EBIT (24.5%) | (614.1) | (683.0) | (758.6) | (825.4) | (874.6) | (3,755.6) |
| **NOPAT** | **1,892.4** | **2,104.6** | **2,337.8** | **2,543.4** | **2,695.1** | **11,573.4** |
| Plus: Depreciation & Amortization | 1,121.9 | 1,198.7 | 1,257.9 | 1,307.3 | 1,344.5 | 6,230.3 |
| Less: Capital Expenditures | (1,451.4) | (1,486.7) | (1,475.7) | (1,458.1) | (1,459.1) | (7,331.0) |
| Less: Change in Net Working Capital (+Use/-Source) | (140.7) | (192.8) | (173.1) | (84.6) | (23.4) | *(source)* |
| **Unlevered Free Cash Flow (UFCF)** | **1,703.6** | **2,009.4** | **2,293.2** | **2,477.2** | **2,603.9** | **11,087.3** |
| *Memo: GAAP EBITDA* | *3,628.4* | *3,986.2* | *4,354.4* | *4,676.1* | *4,914.1* | *21,559.3* |
| Mid-Year Discount Period (`t - 0.5`) | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 | — |
| Discount Factor (`WACC = 8.45%`) | 0.9603 | 0.8855 | 0.8165 | 0.7529 | 0.6942 | — |
| **PV of Explicit UFCF** | **1,635.9** | **1,779.2** | **1,872.4** | **1,865.1** | **1,807.7** | **8,960.3** |

*Note on Working Capital row sign:* Negative ΔNWC values above represent a working-capital **source of cash** (driven by Inventory DIO improving from `78.0` days in FY25A to `69.5` days by FY30E alongside stable ~50–51 day DPO), thereby adding to UFCF (`NOPAT + D&A - CapEx - (-Source)`).

### Terminal Value, Discounting Convention & Equity Bridge

| Valuation Bridge Component ($M, except per share) | Perpetuity Growth (Primary) | Exit Multiple (Cross-Check) |
|---|---:|---:|
| PV of Explicit 5-Year UFCFs (`t = 0.5..4.5`) | $8,960.3 | $8,960.3 |
| Terminal Parameter (`g = 2.50%` vs. `11.0x` FY30E EBITDA) | 2.50% | 11.0x |
| Undiscounted Terminal Value | $44,871.9 | $54,055.3 |
| Terminal Value Discount Factor (`N - 0.5 = 4.5` vs. `EOY N = 5.0`) | 0.6942 | 0.6666 |
| **Present Value of Terminal Value** | **$31,151.9** | **$36,035.9** |
| **Implied Enterprise Value ($M)** | **$40,112.1** | **$44,996.1** |
| *Terminal Value % of EV (Diagnostic Disclosure)* | *77.7%* | *80.1%* |
| *Cross-Check: Implied FY30E Exit EV/EBITDA / Implied Perp `g`* | *9.1x* | *3.46%* |
| Less: Total Gross Funded Debt (Q2 FY26A) | (4,570.8) | (4,570.8) |
| Less: Preferred Stock & Non-Controlling Interest | 0.0 | 0.0 |
| Plus: Cash & Equivalents (Q2 FY26A) & Equity Investments | 1,589.6 | 1,589.6 |
| **Implied Equity Value ($M)** | **$37,130.9** | **$42,014.9** |
| Fully Diluted Shares (TSM: `220.62M` basic + `1.92M` RSUs/PSUs) | 222.54M | 222.54M |
| **Implied Share Price ($/share)** | **$166.85** | **$188.80** |
| **Implied Upside vs. Current Price ($137.97)** | **+20.9%** | **+36.8%** |

**Terminal Value Diagnostic Disclosure:** At **77.7% of Enterprise Value**, our Perpetuity TV share sits modestly above the 50%–70% mature-company rule-of-thumb (`validate_dcf.py` informational warning). Consistent with institutional discipline, we **do not artificially tune WACC or terminal growth `g`** to compress TV/EV. The 77.7% concentration is economically driven by Dollar General's elevated near-term Project Renovate/Elevate remodel CapEx (`$1.45B–$1.49B/yr` in FY26E–FY27E) and ongoing multi-year operating margin recovery from 5.16% (FY25A) to 6.85% (FY30E), which back-loads free cash flow toward the outer years. Crucially, our Perpetuity TV implies a **highly conservative `9.1x` FY30E EV/EBITDA exit multiple** — a full `4.0x` discount to the 11-peer median (`13.1x`) and below DG's own `9.6x` LTM multiple — while the Exit Multiple cross-check (`11.0x` discounted strictly at EOY `N=5.0`) yields `$188.80/sh` (`+36.8%`), confirming substantial valuation cushion.

### Live-Formula 5×5 DCF Sensitivity Matrices (Perpetuity Growth & Exit Multiple)

**Table 1: Implied Share Price ($/sh) — WACC vs. Terminal Growth Rate (`g`)** *(Center Cell: `$166.85`)*

| WACC \ Terminal `g` | 2.00% | 2.25% | **2.50% (Base)** | 2.75% | 3.00% |
|---|---:|---:|---:|---:|---:|
| **7.45%** (-100 bps) | $186.39 | $194.43 | $203.27 | $213.06 | $223.95 |
| **7.95%** (-50 bps) | $169.58 | $176.18 | $183.39 | $191.29 | $200.00 |
| **8.45% (Base)** | $155.37 | $160.88 | **$166.85** | $173.35 | $180.45 |
| **8.95%** (+50 bps) | $143.21 | $147.87 | $152.88 | $158.31 | $164.19 |
| **9.45%** (+100 bps) | $132.69 | $136.66 | $140.93 | $145.51 | $150.45 |

*(Exact workbook cached center cell `DCF!E61 = $166.85`; ±50 bps WACC & ±25 bps `g` DCF Low/High range = **`$147.87 – $191.29`**; exact sensitivity matrix values read directly from `DCF!C59:G63`.)*

**Table 2: Implied Share Price ($/sh) — WACC vs. Exit EV/EBITDA Multiple (EOY `N=5.0`)** *(Center Cell: `$188.80`)*

| WACC \ Exit Mult | 9.0x | 10.0x | **11.0x (Base)** | 12.0x | 13.0x |
|---|---:|---:|---:|---:|---:|
| **7.45%** (-100 bps) | $166.60 | $182.02 | $197.44 | $212.86 | $228.28 |
| **7.95%** (-50 bps) | $162.93 | $178.00 | $193.06 | $208.13 | $223.19 |
| **8.45% (Base)** | $159.36 | $174.08 | **$188.80** | $203.52 | $218.24 |
| **8.95%** (+50 bps) | $155.88 | $170.26 | $184.65 | $199.04 | $213.42 |
| **9.45%** (+100 bps) | $152.49 | $166.55 | $180.61 | $194.67 | $208.73 |

---

## 4. COMPARABLE COMPANY ANALYSIS (FUNDED EV BASIS)

We benchmark Dollar General against **11 public discount, dollar, mass-merchant, grocery, and off-price peers** (`Comparable Companies` tab, market close November 30, 2026; `DOL.TO` converted to USD at `0.7011` CAD/USD; Funded EV strictly excludes ASC 842 / IFRS 16 operating lease liabilities across all 12 companies):

| Company | Ticker | Sub-Sector | Mkt Cap ($M) | Funded EV ($M) | LTM Rev ($M) | Gross Margin | EBITDA Margin | Funded EV/EBITDA | Fwd P/E | LTM FCF Yield |
|---|---|---|---:|---:|---:|---:|---:|---:|---:|---:|
| Dollar Tree, Inc. | DLTR | Dollar / Discount | 27,388 | 29,974 | 19,213 | 35.8% | 13.0% | 12.0x | 18.4x | 7.2% |
| Five Below, Inc. | FIVE | Dollar / Discount | 11,895 | 10,707 | 4,768 | 36.1% | 17.2% | 13.1x | 19.4x | 5.0% |
| Ollie's Bargain Outlet | OLLI | Dollar / Discount | 5,659 | 5,473 | 2,528 | 40.9% | 14.8% | 14.7x | 19.1x | 3.9% |
| Dollarama Inc. (USD) | DOL.TO | Dollar / Discount | 41,675 | 43,436 | 4,845 | 45.4% | 27.8% | 32.2x | 37.8x | 2.7% |
| Walmart Inc. | WMT | Mass Merchant | 1,034,789 | 1,071,768 | 703,061 | 24.9% | 6.9% | 22.0x | 40.3x | 1.3% |
| Target Corporation | TGT | Mass Merchant | 77,414 | 88,307 | 104,784 | 28.0% | 8.5% | 10.0x | 17.5x | 5.8% |
| The Kroger Co. | KR | Grocery | 39,605 | 53,296 | 147,427 | 23.7% | 5.5% | 6.6x | 12.2x | 6.0% |
| Albertsons Companies | ACI | Grocery | 5,778 | 14,815 | 81,580 | 27.4% | 4.2% | 4.3x | 7.4x | 8.8% |
| The TJX Companies | TJX | Off-Price | 152,621 | 150,882 | 60,367 | 31.1% | 14.8% | 16.9x | 24.4x | 3.9% |
| Ross Stores, Inc. | ROST | Off-Price | 69,452 | 66,291 | 22,520 | 28.2% | 17.9% | 16.4x | 24.0x | 4.0% |
| Burlington Stores | BURL | Off-Price | 15,039 | 16,558 | 11,512 | 43.9% | 12.5% | 11.5x | 18.4x | 2.6% |
| **Maximum** | | | — | — | — | **45.4%** | **27.8%** | **32.2x** | **40.3x** | **8.8%** |
| **75th Percentile** | | | — | — | — | **38.5%** | **16.0%** | **16.6x** | **24.2x** | **5.9%** |
| **Median (11 Peers)** | | | — | — | — | **31.1%** | **13.0%** | **13.1x** | **19.1x** | **4.0%** |
| **25th Percentile** | | | — | — | — | **27.7%** | **7.7%** | **10.8x** | **18.0x** | **3.3%** |
| **Minimum** | | | — | — | — | **23.7%** | **4.2%** | **4.3x** | **7.4x** | **1.3%** |
| **Dollar General (Target, LTM)** | **DG** | **Dollar / Rural** | **30,703** | **33,685** | **43,638** | **31.2%** | **8.1%** | **9.6x** | **17.3x*** | **6.5%** |

*\*DG Forward P/E shown on FY26E model EPS ($7.97) = 17.3x (14.9x FY27E EPS $9.24). Source: yfinance & SEC/SEDAR filings as of 2026-11-30; DG model.*

**Relative Valuation Takeaway & Discount Justification:** At `9.6x` LTM Funded EV/EBITDA (`9.3x` FY26E) and `14.9x` FY27E P/E, Dollar General trades at a steep **-3.5x discount** to the 11-peer Funded EV/EBITDA median (`13.1x`) and **-2.4x below** direct dollar peer Dollar Tree (`12.0x`), despite delivering **+20.2% 1H FY26 EBIT growth** and a **6.5% LTM FCF yield** (top-quartile vs. 4.0% peer median). Rather than assuming full convergence to the 13.1x peer median, we apply a disciplined discount reflecting DG's 82% consumables mix and FTC litigation overhang:
- **Funded EV / FY2026E EBITDA (`$3,628.4M`):** **`11.0x` Base** (`10.0x` Low / `12.5x` High — a `-2.1x` discount to the 13.1x peer median) -> **`$165.96/sh`** (Range: `$149.65 – $190.41`).
- **Forward P/E on FY2027E EPS (`$9.24` normalized post-tariff):** **`18.0x` Base** (`16.0x` Low / `20.0x` High — a `-1.1x` discount to the 19.1x peer median, aligned with DLTR/BURL at `18.4x`) -> **`$166.25/sh`** (Range: `$147.77 – $184.72`).

---

## 5. VALUATION RECONCILIATION, SCENARIOS & CATALYSTS

### Blended 12-Month Price Target & Football Field Summary

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base | Implied Upside |
|---|---:|---:|---:|---:|---:|---:|
| **DCF — Perpetuity Growth (Primary)** | $147.87 | **$166.85** | $191.29 | **50%** | $83.43 | +20.9% |
| **Trading Comps — Funded EV / FY26E EBITDA** | $149.65 | **$165.96** | $190.41 | **30%** | $49.79 | +20.3% |
| **Trading Comps — Forward P/E (FY27E EPS)** | $147.77 | **$166.25** | $184.72 | **20%** | $33.25 | +20.5% |
| *DCF — Exit Multiple Cross-Check (`11.0x` EOY)* | *$170.26* | *$188.80* | *$208.13* | *0%* | *$0.00* | *+36.8%* |
| *52-Week Trading Range (Reference)* | *$99.57* | *$137.97* | *$158.23* | *0%* | *$0.00* | *0.0%* |
| **Blended 12-Month Price Target** | **$148.38** | **$166.46** | **$189.72** | **100%** | **$166.46 -> $166.00** | **+20.3%** |

*(Precedent M&A transactions are assigned `0%` weight because Dollar General is an independent ~$34B EV public retailer with no active M&A catalyst.)*

### Bear / Base / Bull Scenario Probability-Weighted Cross-Check

| Scenario | Probability | FY25-30E Rev CAGR | FY30E EBIT Margin | FY30E EPS | Pure DCF Perp | Blended Target | Weighted Contrib. |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (Case = 1)** | 20% | 2.43% | 4.80% | $7.89 | $88.57 | **$116.48** | $23.30 |
| **Base Case (Case = 2)** | 60% | 4.05% | 6.85% | $13.51 | $166.85 | **$166.00** | $99.60 |
| **Bull Case (Case = 3)** | 20% | 5.00% | 8.00% | $17.49 | $215.19 | **$200.01** | $40.00 |
| **Probability-Weighted Expected Value** | **100%** | — | — | — | — | — | **$162.90 (+18.1%)** |

### Key Catalysts (Next 12 Months)
1. **Q3 FY2026 Earnings Release (Early December 2026):** Confirmation of 2H gross margin expansion ex-tariff refunds, sustained shrink decline (<1.35%), positive all-4-category comps, and initial execution on the up-to-$700M 2H share repurchase program.
2. **Q4 FY2026 Results & Initial FY2027 Guidance (March 2027):** Proof that EBIT margin crosses the **6.0% threshold** in FY2027E with double-digit EPS compounding (`~$9.24` Base) after lapping Q2 FY26's `$0.25` tariff refund.
3. **FTC / State AG Shelf-Pricing Litigation Resolution (1H–2H 2027):** A manageable monetary settlement (benchmarked against Family Dollar's `$63M` Nov 2026 deal) removing the primary legal valuation overhang.
4. **DG Media Network & Project Elevate Readouts (Ongoing FY2027):** Scaling retail media volume past `$250M–$300M` and sustained `~3%` / `~6%` comp lifts across >4,250 annual remodeled stores.

### Principal Downside Risks to Price Target
- **FTC / 30-State Adverse Judgment or Heavy Structural Labor Mandate:** A >$350M fine plus permanent +30–50 bps store labor mandate could compress Base DCF by ~$12–$18/sh.
- **Macro / SNAP Contraction & Walmart Share Loss:** If SSS decelerates to ~1.0%–1.5% and EBIT margin stalls below 5.0% (Bear Case), shares face downside toward `$116` blended / `$89` pure DCF.
- **Shrink Relapse or Tariff Pass-Through Shock:** Reversal of the -80 bps shrink progress or renewed tariff-driven discretionary demand destruction.
