DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: IDEXX Laboratories, Inc. (NASDAQ: IDXX)

**Date:** November 28, 2026  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Rating:** **SELL** *(Standardized Scale: Buy >= +15.0%, Hold -10.0% to +15.0%, Sell <= -10.0%)*  
**Current Share Price (Close 2026-11-27):** **$719.23** (52-Week Range: $500.61 – $746.77)  
**12-Month Price Target:** **$583.00** (**-18.9%** Implied Downside)  
**Market Capitalization (TSM Diluted):** $57,216.5M ($57.2B) | **Enterprise Value:** $57,867.9M ($57.9B)  
**Primary Financial Model:** `research/companies/IDXX/models/IDXX_Financial_Model_2026-11-28.xlsx` (Verified via `recalc_xlsx.py` — 1,494 formulas, 0 errors, 0 uncached; `validate_dcf.py` — PASS)

---

## 1. EXECUTIVE VALUATION SUMMARY & RECOMMENDATION

We initiate coverage of **IDEXX Laboratories, Inc. (NASDAQ: IDXX)** with a **SELL** rating and a **12-Month Price Target of $583.00**, implying **-18.9% downside** from the November 27, 2026 closing price of **$719.23**.

Our negative rating is **strictly a valuation and risk/reward call—not an indictment of business quality**. IDEXX remains arguably the highest-moat diagnostic compounder in global healthcare: >85% recurring annuity revenue, high-90s% customer retention, 63%+ GAAP gross margins, 32%–33% GAAP operating margins, ~100%+ free cash flow conversion, and a vibrant 2025–2026 innovation cycle led by inVue Dx (~11,000 placements), Cancer Dx (>5,500 clinics), Catalyst proBNP/Cortisol, and CoVetAI. Following a strong Q3 2026 earnings beat ($1,214.2M revenue, +10% organic; $4.01 diluted EPS, +18% reported) and raised FY2026 guidance ($4,741M–$4,767M revenue; $14.96–$15.16 EPS), IDXX shares surged ~22% in early November to near 52-week highs.

At **$719.23**, however, the market is pricing IDEXX beyond perfection in a **4.94% 10-year U.S. Treasury** interest-rate regime:
- **Extreme Multiples vs. Peers & Rates:** IDXX trades at **42.6x FY2027E GAAP EPS ($16.88)**, **30.5x FY2027E GAAP EBITDA ($1,897.3M)**, **11.1x FY2027E Revenue**, and a **2.3% Levered FCF yield**—less than half the 4.94% risk-free Treasury yield and an **840 bps / +43% EV/EBITDA premium** above our 8-peer Animal Health & Diagnostics median (**21.4x NTM EV/EBITDA**, **24.6x Forward P/E**).
- **Even Generous Quality Multiples Imply Downside:** Awarding IDEXX an elite **28.0x FY2027E EV/EBITDA** (~31% above peer median and above highest-margin precision-instrument peer Mettler-Toledo at 26.7x) yields **$659.61/sh (-8.3%)**. Pairing that with an elite **26.0x FY2031E Exit EV/EBITDA DCF** (**$617.48/sh, -14.1%**) and a 15%-weighted **Perpetuity Growth DCF** floor (**$276.73/sh, -61.5%** at 10.83% WACC / 3.25% `g`) produces our **$583.00** blended target (implying a still-premium **34.5x FY2027E P/E** and **24.8x FY2027E EV/EBITDA**), closely corroborated by our **$580.93** (-19.2%) probability-weighted Bear/Base/Bull expected value.

---

## 2. WACC BUILD (GROSS CAPITALIZATION BASIS)

Consistent with institutional valuation standards (`WACC` tab), we compute IDEXX's Weighted Average Cost of Capital on a **gross capitalization (`E + D + P`) basis** using live market data as of November 27, 2026 and Q3 2026 Form 10-Q balance sheet gross debt (excluding ASC 842 operating lease liabilities, as lease rent is already expensed in UFCF):

| WACC Component | Value | Source / Methodology |
|---|---|---|
| Risk-Free Rate (`Rf`) | **4.94%** | 10-Year U.S. Treasury yield (`^TNX` close 4.936%, 2026-11-27) |
| Equity Beta (5Y Monthly, Blume-Adjusted) | **1.26x** | 5Y monthly OLS regression vs. S&P 500 = 1.383x; Blume-adjusted (`0.67*1.383 + 0.33*1.0`) `[ASSUMPTION]` |
| Equity Risk Premium (`ERP`) | **4.75%** | Damodaran implied long-run U.S. ERP `[ASSUMPTION]` |
| **Cost of Equity (`Ke`)** | **10.93%** | `4.94% + 1.26 × 4.75%` |
| Pre-Tax Marginal Cost of Debt (`Kd`) | **5.60%** | 4.94% 10Y UST + ~66 bps IG spread (Q3'26 Credit Facility eff. rate 4.7%) `[ASSUMPTION]` |
| Effective Marginal Tax Rate | **23.0%** | 21% U.S. federal statutory + ~2% blended state/intl marginal shield `[ASSUMPTION]` |
| **After-Tax Cost of Debt (`Kd × (1-t)`)** | **4.31%** | `5.60% × (1 - 23.0%)` |
| Cost of Preferred Stock (`Kp`) | **0.00%** | $0.0M Preferred Stock outstanding (Q3 2026 Form 10-Q) |
| Market Value of Equity (`E`) | **$57,216.5M** | `$719.23 × 79.552M` TSM Fully Diluted Shares (**98.54%** weight) |
| Total Gross Debt (`D`) | **$848.9M** | Q3 2026 10-Q: $474.0M Credit Facility + $75.0M Current + $299.9M LT Notes (**1.46%** weight) |
| Preferred Stock (`P`) | **$0.0M** | **0.00%** weight |
| Total Capitalization (`E + D + P`) | **$58,065.4M** | Capital Weight Sum Check = **100.00%** |
| **WEIGHTED AVERAGE COST OF CAPITAL (WACC)** | **10.83%** | `(10.93% × 98.54%) + (4.31% × 1.46%)` |

---

## 3. DISCOUNTED CASH FLOW (DCF) VALUATION

### Explicit 5-Year Unlevered Free Cash Flow Projections (`FY2027E–FY2031E`)
All explicit UFCF lines (`DCF` tab) link live to our integrated 3-statement model (`Income Statement`, `Cash Flow Statement`, `Balance Sheet`) and single workbook `Scenarios!Case` selector. Stock-Based Compensation (~1.4% of revenue, ~$67M–$102M/yr) is **retained as a real economic operating expense** in GAAP EBIT and UFCF (not added back).

| Base Case UFCF Build ($M) `[ASSUMPTION]` | FY2026E (Base) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E |
|---|---|---|---|---|---|---|
| **Total Revenue** | **$4,753.9** | **$5,212.4** | **$5,701.8** | **$6,209.2** | **$6,733.1** | **$7,269.3** |
| *YoY Revenue Growth %* | *10.5%* | *9.6%* | *9.4%* | *8.9%* | *8.4%* | *8.0%* |
| **GAAP EBIT (Operating Income)** | **$1,530.8** | **$1,720.1** | **$1,921.5** | **$2,129.8** | **$2,343.1** | **$2,558.8** |
| *GAAP EBIT Margin %* | *32.2%* | *33.0%* | *33.7%* | *34.3%* | *34.8%* | *35.2%* |
| Less: Unlevered Cash Taxes (21.5% FY27E–31E) | (313.8) | (369.8) | (413.1) | (457.9) | (503.8) | (550.1) |
| **NOPAT** | **$1,217.0** | **$1,350.3** | **$1,508.4** | **$1,671.9** | **$1,839.3** | **$2,008.7** |
| Plus: Depreciation & Amortization | 161.6 | 177.2 | 193.9 | 211.1 | 228.9 | 247.2 |
| *Memo: GAAP EBITDA* | *$1,692.4* | *$1,897.3* | *$2,115.4* | *$2,340.9* | *$2,572.0* | *$2,806.0* |
| Less: Capital Expenditures | (160.2) | (177.2) | (193.9) | (211.1) | (228.9) | (247.2) |
| Less: Change in Net Working Capital | (14.4) | (60.3) | (67.1) | (66.8) | (81.0) | (82.4) |
| **Unlevered Free Cash Flow (UFCF)** | **$1,204.0** | **$1,290.0** | **$1,441.3** | **$1,605.1** | **$1,758.3** | **$1,926.3** |
| Mid-Year Discount Period (`t - 0.5`) | — | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 |
| Mid-Year Discount Factor (`@ 10.83% WACC`) | — | 0.9499 | 0.8571 | 0.7734 | 0.6978 | 0.6296 |
| **Present Value of Explicit UFCF** | — | **$1,225.4** | **$1,235.4** | **$1,241.3** | **$1,226.9** | **$1,212.8** |

**Sum of PV of Explicit UFCFs (FY2027E–FY2031E):** **$6,141.7M**

### Terminal Value, Discounting Convention & Enterprise-to-Equity Bridge
We apply strict discounting symmetry: **mid-year discounting `(1 + WACC)^(4.5)`** for Perpetuity Growth Terminal Value and **strict end-of-year discounting `(1 + WACC)^5.0`** for Exit Multiple Terminal Value.

- **Diluted Share Count (Treasury Stock Method):** `78.786M` Basic Shares (Q3 2026 10-Q cover page, Oct 28, 2026) `+ 0.200M` $0-strike Unvested RSUs/PBRSUs/DSUs (FY2025 10-K Note 5 & Q3 2026 BS) `+ 0.566M` ITM Option TSM dilution (`1.116M` options at `$354.19` WAEP at `$719.23` share price) = **`79.552M` Fully Diluted Shares**.
- **Balance Sheet Bridge (Q3 2026 Form 10-Q, Sep 30, 2026):** Less Gross Debt `-$848.9M`, Less Preferred `$0.0M`, Less NCI `$0.0M`, Plus Cash `+$197.5M`, Plus Equity Investments `$0.0M` -> **Net Debt Adjustment = `-$651.3M`**.

| Valuation Bridge ($M, except per share) | Perpetuity Growth (`g = 3.25%`) | Exit Multiple (`26.0x FY31E EBITDA`) |
|---|---|---|
| Sum of PV of Explicit UFCFs (FY27E–FY31E) | $6,141.7 | $6,141.7 |
| Undiscounted Terminal Value | $26,245.5 | $72,955.6 |
| Terminal Discount Factor | `0.6296x` (`1 / 1.1083^4.5`) | `0.5980x` (`1 / 1.1083^5.0`) |
| **PV of Terminal Value** | **$16,523.8** | **$43,629.5** |
| **Implied Enterprise Value** | **$22,665.6** | **$49,771.2** |
| *TV % of Enterprise Value (Diagnostic)* | *72.9%* | *87.7%* |
| Less: Total Gross Debt (Q3 2026A) | (848.9) | (848.9) |
| Plus: Cash & Marketable Securities (Q3 2026A) | 197.5 | 197.5 |
| **Implied Equity Value** | **$22,014.2** | **$49,119.9** |
| Fully Diluted Shares (TSM, M) | 79.552 | 79.552 |
| **Implied Share Price ($)** | **$276.73** | **$617.48** |
| **Implied Upside / (Downside) vs. $719.23** | **-61.5%** | **-14.1%** |

**TV % of EV Diagnostic Disclosure:** Under Perpetuity Growth (`g = 3.25%`, `WACC = 10.83%`), Terminal Value accounts for **72.9%** of Enterprise Value—slightly above the 50%–70% mature-company diagnostic band. Per institutional best practice, we **do not** artificially tune WACC or `g` to force TV/EV below 70%. The elevated TV weight reflects IDEXX's durable high-single-digit compounding trajectory and high capital efficiency, and highlights why **a 5-year Gordon Growth cutoff implies only ~9.8x Year-5 Exit EV/EBITDA** (`$26,245.5M × 1.1083^0.5 / $2,806.0M`), severely understating IDEXX's residual franchise value in an <20% penetrated $45B TAM. Accordingly, we weight the **Exit Multiple DCF (45%)** as our primary intrinsic method and retain the **Perpetuity Growth DCF (15%)** as a disciplined rate-sensitive fundamental floor.

### Centered 5×5 Live Sensitivity Matrices (`DCF` Tab)

**Table A: Perpetuity Growth Implied Share Price ($) — WACC vs. Terminal Growth (`g`)**

| WACC \ Terminal `g` | 2.75% | 3.00% | **3.25%** | 3.50% | 3.75% |
|---|---|---|---|---|---|
| **9.83%** | $301.31 | $310.33 | $320.03 | $330.51 | $341.84 |
| **10.33%** | $280.85 | $288.57 | $296.85 | $305.73 | $315.28 |
| **10.83% (Base)** | $262.93 | $269.61 | **[$276.73]** | $284.33 | $292.48 |
| **11.33%** | $247.10 | $252.92 | $259.10 | $265.68 | $272.69 |
| **11.83%** | $233.03 | $238.13 | $243.54 | $249.27 | $255.35 |

**Table B: Exit Multiple Implied Share Price ($) — WACC vs. FY2031E Exit EV/EBITDA Multiple**

| WACC \ Exit Mult | 22.0x | 24.0x | **26.0x** | 28.0x | 30.0x |
|---|---|---|---|---|---|
| **9.83%** | $556.39 | $600.53 | $644.68 | $688.82 | $732.97 |
| **10.33%** | $544.59 | $587.74 | $630.90 | $674.05 | $717.21 |
| **10.83% (Base)** | $533.10 | $575.29 | **[$617.48]** | $659.67 | $701.86 |
| **11.33%** | $521.91 | $563.16 | $604.41 | $645.66 | $686.91 |
| **11.83%** | $511.01 | $551.35 | $591.69 | $632.02 | $672.36 |

*Key Takeaway:* Even at an aggressive **30.0x Year-5 Exit EV/EBITDA** and **10.83% WACC**, IDEXX's implied value is **$701.86/sh**—still **-2.4% below** the current **$719.23** stock price! To justify `$719.23` today under Base Case cash flows requires BOTH a `~29.5x–30.0x` terminal exit multiple five years from now AND a lower WACC (`~10.0%–10.3%`).

---

## 4. COMPARABLE COMPANY TRADING ANALYSIS

We benchmark IDEXX against **8 institutional peers** spanning pure-play Animal Health (`ZTS`, `ELAN`) and high-moat Diagnostics / Life Science Instrumentation (`TMO`, `DHR`, `A`, `MTD`, `BIO`, `RVTY`) as of November 27, 2026 (`Comparable Companies` tab; Waters Corp. `WAT` excluded due to 2026 corporate-action MCap/EV distortion).

| Company | Ticker | Price ($) | Market Cap ($M) | EV ($M) | NTM Rev ($M) | NTM EBITDA ($M) | EBITDA Margin | NTM EV/Rev | NTM EV/EBITDA | Fwd P/E |
|---|---|---|---|---|---|---|---|---|---|---|
| Zoetis Inc. | ZTS | $82.45 | $33,500.8 | $41,224.8 | $9,334.3 | $3,964.2 | 42.5% | 4.4x | 10.4x | 12.9x |
| Elanco Animal Health | ELAN | $26.13 | $13,060.5 | $16,611.5 | $5,449.2 | $1,129.4 | 20.7% | 3.0x | 14.7x | 20.2x |
| Thermo Fisher Scientific | TMO | $683.04 | $253,077.2 | $288,386.2 | $50,520.1 | $12,943.8 | 25.6% | 5.7x | 22.3x | 24.6x |
| Danaher Corporation | DHR | $228.89 | $161,031.2 | $183,131.2 | $28,272.9 | $9,115.2 | 32.2% | 6.5x | 20.1x | 24.6x |
| Agilent Technologies | A | $180.05 | $50,747.0 | $52,550.0 | $8,628.7 | $2,260.3 | 26.2% | 6.1x | 23.2x | 23.8x |
| Mettler-Toledo Int'l | MTD | $1,680.49 | $33,425.6 | $35,396.6 | $4,450.9 | $1,325.5 | 29.8% | 8.0x | 26.7x | 31.6x |
| Bio-Rad Laboratories | BIO | $362.17 | $9,739.8 | $9,438.8 | $2,606.9 | $413.1 | 15.8% | 3.6x | 22.8x | 36.6x |
| Revvity, Inc. | RVTY | $151.27 | $16,887.6 | $19,060.6 | $3,035.4 | $932.0 | 30.7% | 6.3x | 20.4x | 25.4x |
| **Maximum** | — | — | **$253,077.2** | **$288,386.2** | **$50,520.1** | **$12,943.8** | **42.5%** | **8.0x** | **26.7x** | **36.6x** |
| **75th Percentile** | — | — | **$83,318.0** | **$85,195.3** | **$14,065.3** | **$5,251.9** | **31.1%** | **6.3x** | **22.9x** | **26.9x** |
| **Median** | — | — | **$33,463.2** | **$38,310.7** | **$7,038.9** | **$1,792.9** | **28.0%** | **5.9x** | **21.4x** | **24.6x** |
| **25th Percentile** | — | — | **$15,930.8** | **$18,448.3** | **$4,097.0** | **$1,080.1** | **24.4%** | **4.2x** | **18.7x** | **22.9x** |
| **Minimum** | — | — | **$9,739.8** | **$9,438.8** | **$2,606.9** | **$413.1** | **15.8%** | **3.0x** | **10.4x** | **12.9x** |
| **IDEXX Laboratories (Base)** | **IDXX** | **$719.23** | **$57,216.5** | **$57,867.9** | **$5,212.4** | **$1,897.3** | **36.4%** | **11.1x** | **30.5x** | **42.6x** |

*Source: Yahoo Finance market data & consensus NTM estimates as of 2026-11-27; IDXX NTM = FY2027E Base Case model.*

### Premium Justification & Implied Comps Valuation
IDEXX clearly warrants a substantial structural premium over the 21.4x peer median NTM EV/EBITDA given its superior EBITDA margin (36.4% vs. 28.0% median), faster organic growth (~9%–10% vs. ~5%–7% peer average), >85% recurring annuity revenue, and >100% FCF conversion. Applying a **28.0x Base NTM EV/EBITDA multiple** (range **26.0x–30.0x**, representing a **+31% premium to peer median** and exceeding elite compounder Mettler-Toledo's 26.7x) to IDEXX's FY2027E EBITDA of `$1,897.3M` implies:
- **Low (26.0x):** `$611.91/sh` (-14.9%)
- **Base (28.0x):** **`$659.61/sh`** (-8.3%)
- **High (30.0x):** `$707.31/sh` (-1.7%)
- *Cross-Checks:* Unadjusted Peer Median (21.4x) implies `$501.37/sh` (-30.3%); Quality-Adjusted 36.0x FY2027E EPS (`$16.88`) implies `$607.75/sh` (-15.5%).

**Precedent Transactions Note:** Strategic M&A (e.g., Mars/Heska at $1.3B in June 2023; Zoetis/Abaxis at $2.0B in 2018) is **excluded from Price Target weighting (0%)** because IDEXX ($57.9B EV) is an industry acquirer rather than a realistic near-term takeover target.

---

## 5. VALUATION RECONCILIATION, SCENARIOS & PRICE TARGET

| Methodology | Low ($) | Base ($) | High ($) | Weight | Weighted Base ($) | vs. $719.23 |
|---|---|---|---|---|---|---|
| DCF — Perpetuity Growth (`10.83% WACC, 3.25% g`) | $252.92 | $276.73 | $305.73 | 15% | $41.51 | -61.5% |
| DCF — Exit Multiple (`24x–26x–28x FY31E EBITDA`) | $575.29 | $617.48 | $659.67 | 45% | $277.87 | -14.1% |
| Trading Comps — Quality-Adj. NTM EV/EBITDA (`26x–30x`) | $611.91 | $659.61 | $707.31 | 40% | $263.85 | -8.3% |
| *Memo: Unadjusted Peer Median EV/EBITDA (25th–75th)* | *$438.88* | *$501.37* | *$539.15* | *0%* | *$0.00* | *-30.3%* |
| *Memo: 52-Week Trading Range* | *$500.61* | *$719.23* | *$746.77* | *0%* | *$0.00* | *0.0%* |
| **Blended 12-Month Target Price (Exact / Rounded)** | **$541.58** | **$583.22** | **$625.63** | **100%** | **$583.00** | **-18.9%** |

### Bear / Base / Bull Probability-Weighted Cross-Check

| Scenario | Probability | FY26E–31E Rev CAGR | FY31E EBIT Margin | Implied Value ($) | Weighted Contrib. ($) | vs. Current |
|---|---|---|---|---|---|---|
| **Bear Case (Case = 1)** | 20% | 5.4% | 32.0% | $399.00 | $79.80 | -44.5% |
| **Base Case (Case = 2)** | 60% | 8.9% | 35.2% | $583.22 | $349.93 | -18.9% |
| **Bull Case (Case = 3)** | 20% | 10.9% | 37.8% | $756.00 | $151.20 | +5.1% |
| **Probability-Weighted Expected Value** | **100%** | — | — | — | **$580.93** | **-19.2%** |

*Risk/Reward Skew:* Even in our **Bull Case** (requiring 10.9% 5-year CAGR, 37.8% operating margin, and a 31x–33x multiple), upside is just **+5.1% ($756)**, whereas our **Bear Case** carries **-44.5% ($399)** downside—an asymmetrically unfavorable ~9:1 downside-to-upside skew at `$719.23`.

---

## 6. CATALYSTS & KEY RISKS TO RATING / PRICE TARGET

### Key Catalysts (Next 12 Months)
1. **January 18, 2027 — VMX Investor & Analyst Session (Orlando, FL):** Unveiling of IDEXX's next point-of-care platform (**IDEXX MultiCue Dx**), offering clarity on 2027–2028 instrument cycle economics.
2. **Early February 2027 — Q4 2026 Earnings & Initial FY2027 Guidance:** First full-year 2027 revenue, margin, and U.S. clinical visit outlook under CEO Dr. Michael Erickson; any FY2027 organic growth guide below 9.5%–10% could trigger multiple compression from 42.6x P/E.
3. **H1 2027 — Multi-Cancer Panel & inVue Dx FNA Adoption Readouts:** Early clinic utilization data for expanded Cancer Dx (mast cell tumor + hemangiosarcoma) and broad FNA cytology rollout.
4. **May 2027 — Annual Meeting & Jay Mazelsky Retirement:** Completion of the one-year Executive Chair transition, leaving Dr. Erickson fully at the helm.
5. **Macro / Interest Rate Prints (10Y UST Trajectory):** Sustained ~4.75%–5.0%+ 10-year yields keep valuation pressure elevated on long-duration 40x+ P/E healthcare compounders.

### Key Upside Risks to Our SELL Rating
- **Faster-than-Expected U.S. Visit Rebound:** If the aging pandemic pet cohort drives U.S. clinical visits back to +2%–3% growth in 2027, CAG recurring revenue could re-accelerate to 13%–15%, sustaining 32x–35x EV/EBITDA multiples (`+$100–$140/sh` upside).
- **Sharp Decline in Long-Term Interest Rates:** A 100 bps decline in 10Y Treasury yields (reducing WACC from 10.83% to ~9.83%) lifts Exit Multiple DCF by `~$27–$45/sh` and supports broader healthcare multiple expansion.
- **Breakout Commercial Success of MultiCue Dx / CoVetAI:** Faster AI software monetization and rapid MultiCue Dx placements could expand operating margins above 37% ahead of our Base Case.
