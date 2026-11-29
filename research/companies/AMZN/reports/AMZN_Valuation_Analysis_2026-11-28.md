DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: Amazon.com, Inc. (NASDAQ: AMZN)

**Date:** 2026-11-28  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Rating:** **BUY** *(Standardized Scale: Buy >= +15.0% | Hold -10.0% to +15.0% | Sell <= -10.0%)*  
**Current Price (NASDAQ Close 2026-11-27):** **$254.12** | **12-Month Target Price:** **$295.00** (**+16.1%** Implied Return)  
**52-Week Range:** $196.00 – $287.20 | **Fully Diluted Market Cap (11,036.4M TSM+RSU Shares):** $2,804,580M ($2,804.6B)  
**Headline EV (Excl. AI Equity Stakes):** $2,894,527M ($2,894.5B) | **Core Operating EV (Net of $200B AI Stakes):** $2,694,527M ($2,694.5B)  
**Linked Audited Workbook:** `research/companies/AMZN/models/AMZN_Financial_Model_2026-11-28.xlsx` (`recalc_xlsx.py`: 0 errors / 0 uncached across 1,534 formulas; `validate_dcf.py`: PASS)

---

## 1. EXECUTIVE VALUATION SUMMARY

We initiate coverage on **Amazon.com, Inc. (NASDAQ: AMZN)** with a **BUY** rating and a **12-month Price Target of $295.00**, representing **+16.1%** upside from the November 27, 2026 closing price of $254.12. Markets have penalized Amazon over the past quarter for its unprecedented AI capital expenditure surge—cash CapEx guided to **~$220 billion in FY2026** (with management signaling "meaningfully more" in FY2027), which drove LTM Q3 2026 Free Cash Flow to **$(42.4) billion** and required **$115.1 billion** of 9M 2026 debt issuance. Yet this near-term FCF trough masks three powerful structural value drivers: (1) **AWS revenue re-accelerated to +39.3% YoY in Q3 2026** ($183.9B annualized run rate, 38.7% operating margin) backed by a **$578 billion contract backlog** (up 2.9x YoY, 6.1-year weighted-average life), (2) **Amazon holds $290.3 billion in gross carrying value of Anthropic ($238.7B, post-Nov 18, 2026 IPO) and OpenAI ($50.0B) equity investments**—worth **$200.0 billion** even after deducting ~$50.8B of embedded deferred taxes (23%) and a ~16.6% lock-up/concentration haircut `[ASSUMPTION]`, and (3) **Core Operating EV ($2,694.5B)** trades at just **14.7x LTM GAAP EBITDA** and **10.7x FY2027E GAAP EBITDA ($251.6B)**—a ~18%–35% discount to Big Tech peers (16.5x LTM median) and blue-chip retail peers (WMT 23.2x, COST 34.0x).

Our **$295.00** 12-month price target blends four live-formula methodologies anchored directly to our audited 9-tab financial model (55% Intrinsic DCF / 45% Forward Trading Comparables & Sum-of-the-Parts):

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base | Implied Return | Key Parameter Basis |
|---|---:|---:|---:|---:|---:|---:|---|
| **DCF — Perpetuity Growth (Mid-Year)** | $201.63 | **$223.76** | $251.32 | **25%** | $55.94 | -11.9% | WACC 10.13% (±50bps), g 3.25% (±25bps); conservative ~6.5x implied FY31E EBITDA |
| **DCF — Exit EV/EBITDA Multiple (End-of-Yr)** | $287.81 | **$320.55** | $354.69 | **30%** | $96.17 | +26.1% | FY31E EBITDA ($475.3B) × 10.5x (9.5x–11.5x), strictly discounted at N = 5.0 |
| **Trading Comps — EV / FY27E GAAP EBITDA** | $283.54 | **$317.74** | $351.93 | **25%** | $79.43 | +25.0% | 12.0x / 13.5x / 15.0x FY27E EBITDA ($251.6B; discount to 16.5x Big Tech median) |
| **Sum-of-the-Parts (AWS + Ads + Retail + AI)** | $281.81 | **$326.92** | $372.03 | **20%** | $65.38 | +28.6% | AWS 23x FY27E EBIT + Ads 6.5x Rev + Retail 1.2x Rev + Net Cash & $200B AI Stakes |
| *Cross-Check: Trading Comps — FY27E Core P/E* | *$250.64* | *$290.74* | *$330.84* | *0%* | *$0.00* | *+14.4%* | *25.0x–33.0x FY27E Core EPS ($10.03; burdened by peak 5Y AI server depreciation)* |
| *Reference: 52-Week Market Trading Range* | *$196.00* | *$254.12* | *$287.20* | *0%* | *$0.00* | *0.0%* | *NASDAQ 52W Range (Close Nov 27, 2026 = $254.12)* |
| **Blended 12M Target Price (Unrounded)** | **$263.99** | **$296.92** | **$331.62** | **100%** | **$296.92** | **+16.8%** | **Rounded to Nearest $5: $295.00 (+16.1%) → BUY** |

*Precedent M&A Transactions are assigned 0% weight (omitted as a standalone target driver) given Amazon's $2.80T market capitalization and zero likelihood of near-term strategic acquisition.*

---

## 2. CRITICAL FORENSIC ACCOUNTING & EQUITY BRIDGE ADJUSTMENTS

Valuing Amazon rigorously in late 2026 requires four non-negotiable balance-sheet and cash-flow disciplines grounded in the Q3 2026 Form 10-Q (filed 2026-10-30):

1. **ASC 842 Operating Lease Exclusion ($100.3B Excluded from Gross Debt):** Per Q3 2026 10-Q Note 3, Amazon carried **$100,288M** present value of operating lease liabilities ($14,093M current + $86,195M non-current). Because GAAP EBIT and Unlevered Free Cash Flow already expense operating lease rent ($12,323M in 9M 2026; ~$16.4B annualized), deducting operating lease liabilities from Enterprise Value would double-count the obligation. We include only true **Gross Financial Debt of $204,173M** ($173,125M long-term debt carrying value + $6,827M current portion of LT debt per Note 5 + $14,495M finance lease PV per Note 3 + $9,726M financing obligations ex-interest per Note 4 fn 1; $0 commercial paper or revolver drawn).
2. **Anthropic & OpenAI Non-Operating Equity Investments ($290.3B Gross → $200.0B Net Realizable):** Per Q3 2026 10-Q Note 2, Amazon holds **$238.7B** in Anthropic ($92.5B nonvoting preferred stock + $146.2B convertible notes, with $220.7B unrealized gain vs. $18.0B cost; Anthropic subsequently IPO'd Nov 18, 2026 at $83.00/sh), **$50.0B** in OpenAI Series C preferred stock (at cost), and **$1.6B** in other private/equity-method holdings—totaling **$290.3B** gross carrying value. Rather than crediting raw pre-tax book value (which ignores deferred taxes) or ignoring $290B of assets entirely, our Base Equity Bridge deducts **~$50.8B** of embedded deferred tax liability (23% on $220.7B unrealized Anthropic gains) and applies a conservative **~$39.5B (~16.6%) lock-up, 12% ownership-cap & concentration haircut**, crediting **$200,000M ($18.12/share)** `[ASSUMPTION]`. We explicitly report operating-only stress checks ($0 AI stake credit) below.
3. **Stock-Based Compensation (SBC) Retained as Real Expense + Full RSU Dilution:** SBC ($19.5B FY2025; $19.9B LTM Q3 2026; modeled at 2.5% → 2.0% of revenue) is strictly retained as a real operating expense inside GAAP EBIT and DCF UFCF (never added back). Furthermore, our diluted share count includes **100% of all 223.3M unvested RSUs** ($0 strike; Q3 2026 10-Q Note 7) on top of 10,813.14M basic shares (Oct 21, 2026 cover page) = **11,036.4M fully diluted shares**.
4. **Capitalized Video Content & Other Operating Asset Spend Inside UFCF:** Amazon's Cash Flow Statement includes a recurring operating cash outflow in `Other assets` (-$15.6B FY25; -$18.4B LTM Q3 26) driven primarily by capitalized Prime Video/NFL/NBA content additions whose amortization sits inside D&A. Our model deducts `-2.0%` of revenue inside both CFO (`CF!Row 16`) and DCF UFCF (`DCF!Row 36`) so we never overstate cash generation by adding back content amortization without deducting content spend.

---

## 3. DISCOUNTED CASH FLOW (DCF) ANALYSIS

### A. Gross-Capitalization WACC Build (`WACC` Tab — Named Range `DCF_WACC = 10.13%`)

| WACC Component | Value | Source / Methodology |
|---|---:|---|
| Risk-Free Rate (`Rf`) | **4.94%** | 10-Year US Treasury Yield (FRED DGS10 / ^TNX close 2026-11-27) |
| Adjusted Equity Beta | **1.25** | `[ASSUMPTION]` Blume-adjusted beta vs. S&P 500 (TradingView 1.24; GNG 1Y 1.23; 5Y raw 1.50) |
| Equity Risk Premium (`ERP`) | **4.50%** | `[ASSUMPTION]` Damodaran implied US ERP in ~4.9% Treasury yield regime |
| **Cost of Equity (`Ke`)** | **10.57%** | `4.94% + 1.25 × 4.50% = 10.565%` |
| Pre-Tax Cost of Debt (`Kd`) | 5.30% | Q3 2026 10-Q Note 5: July 2026 10Y USD Senior Notes (5.30% coupon; S&P `AA` rating) |
| Normalized Marginal Tax Rate (`t`) | 21.00% | `[ASSUMPTION]` U.S. federal statutory corporate rate |
| **After-Tax Cost of Debt (`Kd_at`)** | **4.19%** | `5.30% × (1 - 21.0%) = 4.187%` |
| Fully Diluted Market Cap (`E`) | $2,804,580M | `$254.12 × 11,036.44M` fully diluted shares (`We = 93.21%`) |
| Total Gross Financial Debt (`D`) | $204,173M | Q3 2026 gross financial debt ex-operating leases (`Wd = 6.79%`) |
| Preferred Stock (`P`) | $0M | Q3 2026 10-Q (`Wp = 0.00%`; sum check `We + Wd + Wp = 100.00%`) |
| **Weighted Average Cost of Capital (`WACC`)** | **10.13%** | `93.21% × 10.565% + 6.79% × 4.187% = 10.132%` (`WACC!C30`) |

### B. Explicit 5-Year Unlevered Free Cash Flow (`FY2027E–FY2031E`, Base Case `[ASSUMPTION]`)

| Line Item ($M) | FY2026E (Base) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5Y CAGR / Sum |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Total Net Sales** | $828,394 | $956,660 | $1,087,881 | $1,217,427 | $1,339,607 | $1,453,352 | **11.9%** |
| *YoY Revenue Growth (%)* | *+15.6%* | *+15.5%* | *+13.7%* | *+11.9%* | *+10.0%* | *+8.5%* | — |
| **GAAP Operating Income (EBIT)** | **$111,005** | **$138,716** | **$172,973** | **$211,832** | **$254,525** | **$295,031** | **21.6%** |
| *GAAP EBIT Margin (%)* | *13.4%* | *14.5%* | *15.9%* | *17.4%* | *19.0%* | *20.3%* | *+690 bps* |
| Less: Cash Taxes on EBIT | $(23,866) | $(24,969) | $(32,000) | $(41,307) | $(52,178) | $(61,956) | — |
| **NOPAT** | **$87,139** | **$113,747** | **$140,973** | **$170,525** | **$202,348** | **$233,074** | **21.7%** |
| Plus: D&A (incl. content/leases) | $83,668 | $112,886 | $143,600 | $165,570 | $176,828 | $180,216 | — |
| *Memo: GAAP EBITDA (SBC Retained)* | *$194,673* | *$251,602* | *$316,573* | *$377,402* | *$431,353* | *$475,246* | *19.5%* |
| Less: Net Capital Expenditures | $(215,853) | $(248,515) | $(239,773) | $(220,224) | $(202,639) | $(191,203) | — |
| Plus/(Less): ΔNWC & Content Spend | $1,089 | $(1,916) | $(5,221) | $(8,255) | $(11,648) | $(15,074) | — |
| **Unlevered Free Cash Flow (UFCF)** | **$(43,957)** | **$(23,798)** | **$39,579** | **$107,616** | **$164,889** | **$207,013** | **$495,299** |
| Mid-Year Discount Period (`t - 0.5`) | — | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 | — |
| **Present Value of Explicit UFCF** | — | **$(22,677)** | **$34,244** | **$84,545** | **$117,620** | **$134,087** | **$347,819** |

### C. Terminal Value, Equity Bridge & Diagnostic Disclosure

| Valuation Bridge ($M except per-share) | Method 1: Perpetuity Growth (`g = 3.25%`) | Method 2: Exit Multiple (`10.5x` FY31E EBITDA) |
|---|---:|---:|
| PV of Explicit 5-Year UFCFs (`t = 0.5..4.5`) | $347,819 | $347,819 |
| Undiscounted Terminal Value | $3,105,495 | $4,990,085 |
| Discounting Convention | Mid-Year `(1 + 10.13%)^4.5` | Strict End-of-Year `(1 + 10.13%)^5.0` |
| **PV of Terminal Value** | **$2,011,643** | **$3,079,900** |
| **Implied Enterprise Value (EV)** | **$2,359,462** | **$3,427,719** |
| *Terminal Value % of EV (Diagnostic)* | *85.3%* | *89.9%* |
| *Implied Terminal EV / FY31E EBITDA* | *6.5x* | *10.5x* |
| Less: Total Gross Financial Debt (Excl. Op Leases) | $(204,173) | $(204,173) |
| Plus: Cash & Marketable Securities | $114,226 | $114,226 |
| Plus: Net Realizable AI Equity Stakes (`Anthropic + OpenAI`) | $200,000 | $200,000 |
| **Implied Equity Value** | **$2,469,515** | **$3,537,772** |
| **Implied Share Price (`11,036.4M` Shares)** | **$223.76 (-11.9%)** | **$320.55 (+26.1%)** |
| *Stress Check: Excl. AI Equity Stakes ($0 Credit)* | *$205.64 (-19.1%)* | *$302.43 (+19.0%)* |

**Diagnostic Disclosure on Terminal Value Concentration (`85.3%` of EV):** `validate_dcf.py` issues a standard mature-company diagnostic warning that Perpetuity PV of TV represents `85.3%` of EV (above the `50%–70%` mature benchmark). Per institutional discipline, we **do not** artificially tune WACC or `g` to silence this warning. The elevated TV share is purely economic: Amazon is traversing a historic **$474 billion 2-year CapEx peak** (FY26E $220.4B + FY27E $253.5B) that pushes Year 1 UFCF negative ($(23.8)B) before FCF harvests to $207.0B in Year 5 (`FY2031E`), when Amazon is still growing revenue at 8.5% and AWS at 13.0%. Truncating Year 6 growth immediately to `3.25%` implies a severely punitive **6.5x FY31E EBITDA** exit multiple—less than half of Big Tech peers—which explains why Perpetuity DCF ($223.76) acts as a conservative floor while our Exit Multiple DCF at a still-conservative **10.5x FY31E EBITDA** yields **$320.55/share** (and **$302.43/share** even assigning $0 value to Anthropic and OpenAI).

### D. Live-Formula 5×5 Sensitivity Matrices (`DCF` Tab — Center Cells Match Exact Base Prices)

**Table A: Perpetuity Growth DCF — WACC vs. Terminal Growth Rate (`g`, Center = `$223.76`):**

| WACC \ Terminal g | 2.75% | 3.00% | **3.25% (Base)** | 3.50% | 3.75% |
|---|---:|---:|---:|---:|---:|
| **9.13%** | $246.35 | $255.17 | $264.75 | $275.17 | $286.57 |
| **9.63%** | $227.16 | $234.60 | $242.63 | $251.32 | $260.74 |
| **10.13% (Base)** | $210.59 | $216.95 | **$223.76** | $231.09 | $238.99 |
| **10.63%** | $196.15 | $201.63 | $207.47 | $213.72 | $220.43 |
| **11.13%** | $183.46 | $188.22 | $193.27 | $198.66 | $204.41 |

**Table B: Exit Multiple DCF — WACC vs. FY2031E Exit EV/EBITDA Multiple (`N = 5.0`, Center = `$320.55`):**

| WACC \ Exit Multiple | 8.5x | 9.5x | **10.5x (Base)** | 11.5x | 12.5x |
|---|---:|---:|---:|---:|---:|
| **9.13%** | $279.00 | $306.82 | $334.64 | $362.46 | $390.28 |
| **9.63%** | $273.12 | $300.31 | $327.50 | $354.69 | $381.88 |
| **10.13% (Base)** | $267.40 | $293.97 | **$320.55** | $347.13 | $373.71 |
| **10.63%** | $261.82 | $287.81 | $313.79 | $339.77 | $365.75 |
| **11.13%** | $256.39 | $281.80 | $307.20 | $332.60 | $358.01 |

---

## 4. COMPARABLE COMPANY ANALYSIS (`Comparable Companies` Tab)

We benchmark Amazon against **8 verified public peers** spanning hyperscale cloud/digital advertising (`MSFT`, `GOOGL`, `META`, `ORCL`) and scaled global retail/e-commerce (`WMT`, `COST`, `SHOP`, `MELI`), using November 27, 2026 closing prices and primary 2026 SEC filings:

| Company | Ticker | Price ($) | Market Cap ($M) | Enterprise Value ($M) | LTM Rev ($M) | YoY Growth | Gross Margin | EBITDA Margin | EV / LTM Rev | EV / LTM EBITDA | Fwd P/E |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Microsoft Corp. | MSFT | $492.85 | $3,660,397 | $3,631,369 | $346,445 | 15.4% | 67.7% | 59.4% | 10.5x | 17.7x | 23.8x |
| Alphabet Inc. | GOOGL | $274.96 | $3,380,358 | $3,241,378 | $471,098 | 18.2% | 60.9% | 39.3% | 6.9x | 17.5x | 20.0x |
| Meta Platforms | META | $628.96 | $1,612,653 | $1,613,873 | $241,605 | 22.5% | 80.5% | 43.2% | 6.7x | 15.5x | 19.4x |
| Oracle Corp. | ORCL | $107.13 | $334,000 | $419,265 | $71,776 | 18.5% | 70.2% | 47.3% | 5.8x | 12.4x | 12.6x |
| Walmart Inc. | WMT | $133.13 | $1,059,459 | $1,127,179 | $745,179 | 5.5% | 25.0% | 6.5% | 1.5x | 23.2x | 41.2x |
| Costco Wholesale | COST | $1,097.81 | $488,817 | $488,389 | $303,154 | 10.1% | 13.0% | 4.7% | 1.6x | 34.0x | 49.7x |
| Shopify Inc. | SHOP | $141.78 | $183,611 | $172,911 | $14,167 | 33.0% | 47.0% | 18.3% | 12.2x | 66.8x | 57.6x |
| MercadoLibre | MELI | $1,532.92 | $77,715 | $71,822 | $38,523 | 33.0% | 42.0% | 10.2% | 1.9x | 18.2x | 21.6x |
| **Maximum** | — | — | — | — | — | **33.0%** | **80.5%** | **59.4%** | **12.2x** | **66.8x** | **57.6x** |
| **75th Percentile** | — | — | — | — | — | **25.1%** | **68.3%** | **44.2%** | **7.8x** | **25.9x** | **43.3x** |
| **Median (All 8)** | — | — | — | — | — | **18.4%** | **54.0%** | **28.8%** | **6.3x** | **17.9x** | **22.7x** |
| **25th Percentile** | — | — | — | — | — | **14.1%** | **37.8%** | **9.3%** | **1.8x** | **17.0x** | **19.9x** |
| **Minimum** | — | — | — | — | — | **5.5%** | **13.0%** | **4.7%** | **1.5x** | **12.4x** | **12.6x** |
| **Big Tech Median** | *4 Peers* | — | — | — | — | *18.4%* | *69.0%* | *45.2%* | *6.8x* | *16.5x* | *19.7x* |
| **Amazon (Core EV*)** | **AMZN** | **$254.12** | **$2,804,580** | **$2,694,527** | **$797,455** | **15.6%** | **51.4%** | **23.0%** | **3.4x** | **14.7x** | **25.4x** |

*Implied Valuation:* Applying a conservative **12.0x / 13.5x / 15.0x** EV/EBITDA band (~18% Base discount to the 16.5x Big Tech LTM median and ~42% discount to Walmart's 23.2x) to AMZN's **FY2027E GAAP EBITDA ($251,602M)** plus Net Cash & AI Stakes (+$110,053M) implies **$283.54 / $317.74 / $351.93 per share**.

---

## 5. SUM-OF-THE-PARTS (SOTP) VALUATION (`Valuation Summary` Tab)

Because Amazon combines three structurally distinct profit engines, SOTP provides an essential intrinsic cross-check:

| Operating Pillar / Asset | FY2027E Metric | Multiple Band (Low / Base / High) | Implied EV Low ($M) | Implied EV Base ($M) | Implied EV High ($M) |
|---|---:|---:|---:|---:|---:|
| **Amazon Web Services (AWS)** | $92,541M FY27E EBIT | 20.0x / **23.0x** / 26.0x EBIT | $1,850,815 | **$2,128,438** | $2,406,060 |
| **Advertising Services** | $96,214M FY27E Rev | 5.5x / **6.5x** / 7.5x Sales | $529,177 | **$625,390** | $721,604 |
| **Core Retail, 3P & Prime (Ex-AWS/Ads)** | $620,082M FY27E Rev | 1.0x / **1.2x** / 1.4x Sales | $620,082 | **$744,099** | $868,115 |
| **Total Operating SOTP Enterprise Value** | — | — | **$3,000,074** | **$3,497,927** | **$3,995,779** |
| Plus: Cash + Net AI Stakes - Gross Debt | — | — | $110,053 | $110,053 | $110,053 |
| **Implied Equity Value ($M)** | — | — | **$3,110,127** | **$3,607,980** | **$4,105,832** |
| **SOTP Implied Share Price (`$/share`)** | — | — | **$281.81** | **$326.92** | **$372.03** |

*Note:* Even assigning **$0 value** to Anthropic and OpenAI stakes, Base SOTP still yields **$308.80/share (+21.5% upside)**, confirming that AWS + Advertising + Retail alone justify a BUY rating.

---

## 6. SCENARIO ANALYSIS & PROBABILITY-WEIGHTED EXPECTED VALUE

| Scenario | Probability | FY26–31E Rev CAGR | FY31E EBIT Margin | FY31E Lev FCF ($M) | Implied Target ($/sh) | Weighted Contrib. | Key Drivers `[ASSUMPTION]` |
|---|---:|---:|---:|---:|---:|---:|---|
| **Bear Case (Case = 1)** | 20% | 7.8% | 12.5% | $97,359 | $190.00 (-25.2%) | $38.00 | AI digestion, prolonged >16% CapEx, AWS share loss & FTC remedies |
| **Base Case (Case = 2)** | 60% | 11.9% | 20.3% | $240,010 | **$295.00 (+16.1%)** | $177.00 | Backlog conversion, AWS 23% CAGR, Trainium scale & CapEx to 13.5% |
| **Bull Case (Case = 3)** | 20% | 15.2% | 24.8% | $356,468 | $390.00 (+53.5%) | $78.00 | AWS >40% in FY27-28, external Trainium ramp & Prime Video ads |
| **Expected Value** | **100%** | — | — | — | **$293.00 (+15.3%)** | **$293.00** | Corroborates **$295.00** Blended 12M Target & **BUY** rating |

---

## 7. KEY CATALYSTS & RISKS TO PRICE TARGET

**Upcoming 12-Month Catalysts:**
1. **Q4 2026 Earnings & FY2027 CapEx / AWS Guidance (Early Feb 2027):** Proof that AWS sustains ~38%–40%+ YoY growth and Advertising rebounds to high-teens growth while clarifying FY2027 peak CapEx pacing.
2. **Trainium3 Multi-Gigawatt Ramp & External Sales Visibility (H1–H2 2027):** Commercial deployment of ~1+ GW Trainium2/3 capacity for Anthropic and ~2 GW Trainium ramp for OpenAI, plus late-2027 external Trainium chip sales roadmap.
3. **Anthropic Post-IPO Lock-Up Expiration & OpenAI IPO Visibility (H1–H2 2027):** Public-market transparency on Amazon's $238.7B Anthropic holding (IPO'd Nov 18, 2026) and potential 2027 OpenAI listing ($50B stake).
4. **Amazon Leo Commercial Launch & Globalstar Close (2027):** Initial commercial broadband availability and regulatory closing of the $10.9B Globalstar acquisition.

**Key Downside Risks to Target:** (1) Prolonged FY2027–FY2028 CapEx >$260B/yr delaying FCF inflection and pressuring AWS ROIC/margins; (2) Adverse liability or structural remedies in the **California state antitrust trial (Jan 2027)**, **federal FTC monopoly trial (Mar 2027)**, or **Aug 2026 FTC/22-state sponsored-ad auction complaint**; (3) Customer concentration or equity valuation drawdowns at Anthropic/OpenAI; (4) Escalating tariffs on China-sourced 1P/3P retail merchandise.
