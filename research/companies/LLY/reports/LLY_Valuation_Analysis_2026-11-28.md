DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: Eli Lilly and Company (NYSE: LLY)

**Date:** November 28, 2026  
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]  
**Investment Rating:** **HOLD** *(Standardized Scale: Buy >= +15.0%, Hold -10.0% to +15.0%, Sell <= -10.0%)*  
**Current Share Price (Nov 27, 2026 NYSE Close):** **$1,392.38** *(52-Week Range: $850.51 – $1,475.25)*  
**12-Month Target Price:** **$1,460.00** *(Blended Model Output: $1,459.64 | Implied Price Return: +4.9% | Total Return incl. 0.50% Dividend Yield: +5.4%)*  
**Scenario Targets (Bear / Base / Bull):** **$920 (-33.9%) / $1,460 (+4.9%) / $1,990 (+42.9%)**  
**Probability-Weighted Expected Value (20% / 60% / 20%):** **$1,457.62 (+4.7%)**  
**Linked Financial Model:** `research/companies/LLY/models/LLY_Financial_Model_2026-11-28.xlsx` *(1,538 live formulas; `recalc_xlsx.py` PASS, 0 errors; `validate_dcf.py` PASS, 0 errors)*  

---

## 1. EXECUTIVE VALUATION SUMMARY

We initiate coverage on **Eli Lilly and Company (NYSE: LLY)** with a **HOLD** rating and a **12-month Target Price of $1,460.00**, representing **+4.9% price upside** (+5.4% total return including the $6.92 annualized dividend) from the November 27, 2026 NYSE close of $1,392.38. Eli Lilly possesses arguably the widest economic moat in global biopharmaceuticals (5.0/5) — combining best-in-class clinical efficacy in cardiometabolic disease (Mounjaro, Zepbound, oral Foundayo, and Phase 3 triple-agonist retatrutide), a $55+ billion U.S./global manufacturing build-out, and a rapidly doubling non-incretin innovation portfolio (Kisunla, Ebglyss, Omvoh, Jaypirca, Inluriyo).

However, following a +30.1% 52-week rally to a **$1.24 trillion market capitalization** ($1.28 trillion enterprise value, ~28.4x our FY2027E Non-GAAP EPS of $49.03 and ~27.6x LTM Core EV/EBITDA), we believe the market already discounts substantial multi-year incretin compounding and operating margin expansion. With the 10-year U.S. Treasury yield at **4.92%** (November 27, 2026), accelerating global GLP-1 net price erosion (-15% YoY in Q3 2026), elevated near-term CapEx ($11.0B LTM; $11.5B–$12.3B/yr in FY26E–FY27E), and a measured initial commercial ramp for oral **Foundayo** ($184M in Q3 2026 vs. >4x higher revenue for Novo Nordisk's oral Wegovy pill), risk/reward is finely balanced at current levels.

### Multi-Methodology Valuation Reconciliation

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base | Implied Return | Rationale / Range Basis |
|---|---:|---:|---:|---:|---:|---:|---|
| **DCF — Perpetuity Growth (Mid-Year)** | $1,178.10 | **$1,362.55** | $1,615.48 | 45% | $613.15 | -2.1% | Primary intrinsic method; WACC 7.78% (±50bps), g 3.00% (±25bps) |
| **DCF — Exit Multiple (End-of-Year t=5)** | $1,458.44 | **$1,635.05** | $1,819.33 | 25% | $408.76 | +17.4% | Cross-check; 20.0x FY31E GAAP EBITDA (±2.0x), WACC ±50bps |
| **Trading Comps — FY2027E EV/Core EBITDA** | $1,324.88 | **$1,496.17** | $1,735.98 | 15% | $224.43 | +7.5% | 20.0x / 22.5x / 26.0x FY27E Core EBITDA ($61,208M) |
| **Trading Comps — FY2027E Non-GAAP P/E** | $1,225.86 | **$1,421.99** | $1,618.13 | 15% | $213.30 | +2.1% | 25.0x / 29.0x / 33.0x FY27E Non-GAAP EPS ($49.03) |
| *52-Week Trading Range (Reference)* | *$850.51* | *$1,392.38* | *$1,475.25* | *0%* | *$0.00* | *0.0%* | *NYSE intraday range (Nov 2025 – Nov 2026)* |
| *Wall Street Consensus Target (Cross-Check)* | *$1,250.00* | *$1,470.06* | *$1,750.00* | *0%* | *$0.00* | *+5.6%* | *S&P Global Market Intelligence mean across 31 analysts* |
| **Blended 12-Month Target Price** | **$1,277.36** | **$1,459.64** | **$1,684.91** | **100%** | **$1,459.64** | **+4.8%** | **Rounded 12M Target: $1,460.00 (+4.9%) → HOLD** |

*Note: Precedent M&A transactions are assigned 0% weight and omitted from standalone target derivation because Eli Lilly's $1.24T market capitalization precludes a control takeover scenario. Source: Internal draft model `LLY_Financial_Model_2026-11-28.xlsx` (`Valuation Summary` tab).*

---

## 2. DISCOUNTED CASH FLOW (DCF) VALUATION

### 2.1 Weighted Average Cost of Capital (WACC = 7.78%)

We calculate Eli Lilly's WACC on a **gross-capitalization basis (`E + D + P`)** per institutional standards, avoiding net-debt distortions and excluding ASC 842 operating lease liabilities ($1,362M at FY2025) from debt because operating lease rent remains fully expensed inside GAAP EBIT and Unlevered FCF.

| WACC Component | Value | Source & Methodology |
|---|---:|---|
| Risk-Free Rate (`Rf`) | **4.92%** | 10-Year US Treasury Yield (DGS10), FRED / YCharts as of Nov 27, 2026 |
| Adjusted Equity Beta (`β`) | **0.60** | Blume-adjusted from 5Y raw S&P 500 beta of 0.39 (S&P Global, Nov 27, 2026): `(2/3)×0.39 + (1/3)×1.00 = 0.593 → 0.60` `[ASSUMPTION]` |
| Equity Risk Premium (`ERP`) | **5.00%** | Institutional US implied ERP (Damodaran 2026 benchmark) `[ASSUMPTION]` |
| **Cost of Equity (`Ke`)** | **7.92%** | `= 4.92% + 0.60 × 5.00%` |
| Pre-Tax Cost of Debt (`Kd`) | **5.45%** | Moody's upgraded LLY to **Aa2 (Stable)** in Nov 2026 (~53 bps over 10Y UST; consistent with May 2026 senior notes at 4.15%–5.70%, Q3 2026 10-Q) |
| Marginal Tax Rate (`t`) | **21.0%** | U.S. federal statutory corporate tax rate |
| **After-Tax Cost of Debt** | **4.31%** | `= 5.45% × (1 - 21.0%)` |
| Cost of Preferred Stock (`Kp`) | **0.00%** | Zero preferred stock issued ($0M, FY2025 10-K Note 13) |
| Market Cap (`E`, Fully Diluted) | **$1,243,465M** | `893.05M` TSM diluted shares × `$1,392.38` (**96.17%** weight) |
| Total Gross Debt (`D`, Q3 2026A) | **$49,503M** | `$2,517M` ST/Current + `$46,986M` LT Debt, Q3 2026 10-Q (**3.83%** weight) |
| Preferred Stock (`P`) | **$0M** | **0.00%** weight (Weight Sum = 100.00%) |
| **Weighted Average Cost of Capital (WACC)** | **7.78%** | `= (7.92% × 96.17%) + (4.31% × 3.83%)` (`WACC!C30`) |

### 2.2 5-Year Unlevered Free Cash Flow Projections (FY2027E–FY2031E)

Because the valuation date is November 28, 2026 (with Q1–Q3 2026 reported and FY2026E anchored on management's $91.0–$92.0B guidance), our explicit DCF forecast spans the **five full forward fiscal years FY2027E–FY2031E** linked live from `Income Statement`, `Cash Flow Statement`, and `Balance Sheet`. Crucially, we treat **both Stock-Based Compensation (SBC) and ongoing Acquired IPR&D (~2.0%–2.6% of revenue in FY27E–FY31E) as real recurring operating expenses** embedded in GAAP EBIT and UFCF — avoiding the common sell-side distortion of excluding recurring biotech licensing/IPR&D cash outflows from intrinsic cash flow.

| Unlevered FCF Build ($M, Base Case) `[ASSUMPTION]` | FY2026E Anchor | FY2027E (Yr 1) | FY2028E (Yr 2) | FY2029E (Yr 3) | FY2030E (Yr 4) | FY2031E (Yr 5) |
|---|---:|---:|---:|---:|---:|---:|
| **Revenue** | **$91,560** | **$108,492** | **$124,488** | **$138,821** | **$153,165** | **$164,661** |
| *YoY Revenue Growth (%)* | *+40.5%* | *+18.5%* | *+14.7%* | *+11.5%* | *+10.3%* | *+7.5%* |
| GAAP Gross Profit | $77,093 | $91,784 | $105,815 | $117,998 | $129,884 | $139,138 |
| *GAAP Gross Margin (%)* | *84.2%* | *84.6%* | *85.0%* | *85.0%* | *84.8%* | *84.5%* |
| Less: R&D Expense | ($16,023) | ($18,444) | ($20,665) | ($22,628) | ($24,660) | ($26,346) |
| Less: SG&A Expense | ($13,185) | ($14,972) | ($16,557) | ($17,908) | ($19,299) | ($20,583) |
| Less: Acquired IPR&D & Special Charges | ($9,888) | ($3,146) | ($3,237) | ($3,332) | ($3,523) | ($3,787) |
| **GAAP EBIT (SBC & IPR&D Retained)** | **$37,997** | **$55,222** | **$65,356** | **$74,131** | **$82,403** | **$88,423** |
| *GAAP EBIT Margin (%)* | *41.5%* | *50.9%* | *52.5%* | *53.4%* | *53.8%* | *53.7%* |
| Less: Cash Taxes on EBIT (20.0% ETR) | ($7,599) | ($11,044) | ($13,071) | ($14,826) | ($16,481) | ($17,685) |
| **NOPAT** | **$30,398** | **$44,178** | **$52,285** | **$59,304** | **$65,922** | **$70,738** |
| Plus: Depreciation & Amortization (D&A) | $2,289 | $2,821 | $3,486 | $4,026 | $4,595 | $5,104 |
| *Memo: GAAP EBITDA* | *$40,286* | *$58,043* | *$68,842* | *$78,156* | *$86,998* | *$93,527* |
| Less: Capital Expenditures (CapEx) | ($11,537) | ($12,151) | ($10,581) | ($9,023) | ($8,424) | ($8,233) |
| Less: Change in Operating NWC (ΔNWC; + = Cash Outflow) | ($1,690) | ($685) | $12 | $441 | ($126) | $206 |
| **Unlevered Free Cash Flow (UFCF)** | **$19,460** | **$34,163** | **$45,201** | **$54,748** | **$61,967** | **$67,816** |
| *UFCF Margin (% of Revenue)* | *21.3%* | *31.5%* | *36.3%* | *39.4%* | *40.5%* | *41.2%* |
| Mid-Year Discount Period (`t - 0.5`) | Anchor | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 |
| Mid-Year Discount Factor (`WACC = 7.78%`) | — | 0.9632 | 0.8937 | 0.8292 | 0.7693 | 0.7138 |
| **PV of Unlevered FCF ($M)** | — | **$32,906** | **$40,395** | **$45,395** | **$47,671** | **$48,404** |

*Source: `LLY_Financial_Model_2026-11-28.xlsx` (`DCF` tab, Base Case `Case = 2`). Sum of PV of Explicit UFCFs (FY2027E–FY2031E) = $214,771M.*

### 2.3 Terminal Value, Equity Bridge & TV Concentration Disclosure

- **Perpetuity Growth Method (Primary — Mid-Year Perpetuity Convention `N - 0.5 = 4.5`):**
  - Terminal Year UFCF (`FY2031E`): **$67,816M** | Base Terminal Growth Rate (`g`): **3.00%** (strictly `<= 3.5%` and `< 7.78%` WACC, reflecting durable global chronic-disease volume growth and patent-protected pipeline cadence) `[ASSUMPTION]`.
  - Undiscounted Perpetuity TV = `$67,816M × (1.030) / (7.7816% - 3.00%)` = **$1,460,813M**.
  - PV of Perpetuity TV (`t = 4.5`) = `$1,460,813M × 0.71375` = **$1,042,662M**.
  - **Implied Enterprise Value (Perpetuity):** `$214,771M + $1,042,662M` = **$1,257,433M**.
  - **Enterprise-to-Equity Bridge (Q3 2026A Actual Balance Sheet):**
    - Less: Total Gross Debt (`-$49,503M`) | Preferred (`$0`) | NCI (`$0`)
    - Plus: Cash & Equivalents (`+$4,885M`) | Noncurrent Equity & Marketable Investments (`+$4,013M`)
    - **Implied Equity Value:** **$1,216,828M** ÷ **893.05M** TSM diluted shares (`890.75M` basic economic shares [940.75M issued less 50.00M Employee Benefit Trust shares] + `2.30M` unvested RSUs + `0` options) = **$1,362.55 / share (-2.1% vs. $1,392.38)**.
- **Terminal Value Diagnostic Disclosure (`TV % of EV = 82.9%`):** Our Perpetuity Terminal Value accounts for **82.9%** of Implied Enterprise Value, above the 50%–70% mature-company diagnostic benchmark (`validate_dcf.py` informational warning). Consistent with institutional discipline, **we do not artificially tune WACC or `g` to force TV/EV into 50%–70%**. The 82.9% TV concentration is economically driven by two transparent factors: (1) front-loaded manufacturing CapEx ($11.5B–$12.2B/yr in FY26E–FY27E) temporarily depresses early-year explicit UFCFs before CapEx tapers to 5.0% of revenue by FY31E, and (2) Lilly's high-growth multi-franchise ramp (Foundayo, retatrutide, Kisunla, Ebglyss, Omvoh) back-end loads steady-state cash generation into the 2030s. Crucially, the implied end-of-year exit multiple from our Perpetuity TV is a highly reasonable **16.2x FY2031E GAAP EBITDA** (right in line with today's mature large-cap pharma median of 15.6x EV/EBITDA!).
- **Exit Multiple Method (Cross-Check — Strict End-of-Year Discounting `N = 5.0`):**
  - Applying **20.0x** to FY2031E GAAP EBITDA (`$93,527M`, reflecting Lilly's superior 2031–2036 patent runway and R&D productivity vs. mature pharma) yields Undiscounted Exit TV of **$1,870,546M**.
  - Discounted strictly at end-of-year `(1 + 7.7816%)^5.0` = **$1,286,012M** PV of Exit TV → Implied EV **$1,500,783M** → Implied Equity Value **$1,460,178M** → **$1,635.05 / share (+17.4%)**.

### 2.4 Live 5×5 DCF Sensitivity Matrix (WACC × Terminal Growth `g`)

| WACC \ Terminal `g` | 2.50% | 2.75% | **3.00% (Base)** | 3.25% | 3.50% |
|---|---:|---:|---:|---:|---:|
| **6.78%** (-100 bps) | $1,554.25 | $1,641.66 | $1,740.63 | $1,853.61 | $1,983.81 |
| **7.28%** (-50 bps) | $1,384.47 | $1,452.98 | $1,529.48 | $1,615.48 | $1,712.84 |
| **7.78% (Base WACC)** | $1,246.89 | $1,301.85 | **$1,362.55** | $1,429.95 | $1,505.22 |
| **8.28%** (+50 bps) | $1,133.16 | $1,178.10 | $1,227.28 | $1,281.35 | $1,341.08 |
| **8.78%** (+100 bps) | $1,037.58 | $1,074.90 | $1,115.45 | $1,159.67 | $1,208.06 |

*Source: `LLY_Financial_Model_2026-11-28.xlsx` (`DCF!B83:G88` live `SUMPRODUCT` grid). Center cell (`$1,362.55`) ties identically to `DCF!C64`. A ±50 bps shift in WACC moves intrinsic value by roughly ±$150/share (~±11%).*

---

## 3. COMPARABLE COMPANIES ANALYSIS

We benchmark Eli Lilly against **8 large-cap global biopharma peers** (`NVO`, `JNJ`, `ABBV`, `MRK`, `NVS`, `AZN`, `AMGN`, `VRTX`) using verified S&P Global Market Intelligence data as of November 25–27, 2026.

| Company (Ticker) | Share Price | Market Cap ($B) | EV ($B) | LTM Rev ($B) | LTM EBITDA Margin | 3Y Rev CAGR | ROIC | LTM EV/Rev | LTM EV/EBITDA | Forward P/E |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Novo Nordisk (NVO) | $41.07 | $181.1 | $194.0 | $50.7 | 54.4% | 2.3% | 48.7% | 3.8x | 7.0x | 12.4x |
| Johnson & Johnson (JNJ) | $275.51 | $663.2 | $690.7 | $99.3 | 34.7% | 7.3% | 22.3% | 7.0x | 20.0x | 24.7x |
| AbbVie (ABBV) | $288.45 | $520.5 | $591.1 | $66.0 | 48.3% | 9.3% | 19.6% | 9.0x | 18.6x | 18.7x |
| Merck & Co. (MRK) | $140.06 | $345.9 | $390.1 | $67.4 | 43.8% | 4.5% | 14.8% | 5.8x | 13.2x | 16.7x |
| Novartis (NVS) | $155.29 | $290.9 | $330.8 | $57.4 | 42.0% | 4.9% | 21.4% | 5.8x | 13.8x | 15.8x |
| AstraZeneca (AZN) | $184.21 | $282.3 | $308.1 | $62.4 | 34.1% | 6.8% | 18.0% | 4.9x | 14.5x | 16.9x |
| Amgen (AMGN) | $473.94 | $253.8 | $294.6 | $38.9 | 45.3% | 5.6% | 20.5% | 7.6x | 16.7x | 19.4x |
| Vertex Pharma (VRTX) | $563.92 | $143.0 | $139.7 | $13.0 | 39.4% | 11.3% | 24.1% | 10.8x | 27.4x | 29.9x |
| **Peer Maximum** | — | **$663.2** | **$690.7** | **$99.3** | **54.4%** | **11.3%** | **48.7%** | **10.8x** | **27.4x** | **29.9x** |
| **Peer 75th Percentile** | — | **$389.5** | **$440.3** | **$66.4** | **46.1%** | **7.8%** | **22.7%** | **7.9x** | **18.9x** | **20.7x** |
| **Peer Median** | — | **$286.6** | **$319.5** | **$59.9** | **42.9%** | **6.2%** | **21.0%** | **6.4x** | **15.6x** | **17.8x** |
| **Peer 25th Percentile** | — | **$235.6** | **$269.5** | **$47.8** | **38.2%** | **4.8%** | **19.2%** | **5.6x** | **13.6x** | **16.5x** |
| **Peer Minimum** | — | **$143.0** | **$139.7** | **$13.0** | **34.1%** | **2.3%** | **14.8%** | **3.8x** | **7.0x** | **12.4x** |
| **Eli Lilly (LLY — Subject)** | **$1,392.38** | **$1,243.5** | **$1,284.1** | **$86.5** | **53.8%*** | **15.5%** | **49.7%** | **14.9x** | **27.6x** | **28.4x** |

*Source: S&P Global Market Intelligence via StockAnalysis (Nov 25–27, 2026) and `Comparable Companies` tab. \*LLY LTM EBITDA Margin (53.8%) and EV/EBITDA (27.6x) reflect Core basis ex-Acquired IPR&D; LLY 3Y Rev CAGR (15.5%) reflects FY26E–FY29E Base model; LLY Forward P/E (28.4x) uses our FY27E Non-GAAP EPS of $49.03.*

**Premium Justification & Relative Valuation:** Eli Lilly clearly warrants a structural valuation premium over mature large-cap pharma medians (15.6x EV/EBITDA, 17.8x Forward P/E) because its 3-year projected revenue growth (15.5% from FY26E; 22.2% consensus 3Y), Core EBITDA margin (53.8%), and ROIC (49.7%) exceed peer medians by 2.4x–2.5x. However, Lilly already trades at **28.4x FY27E Non-GAAP EPS** and **27.6x LTM Core EV/EBITDA** — essentially matching the highest-multiple biopharma growth benchmark (**Vertex at 29.9x Forward P/E and 27.4x EV/EBITDA**). Applying our growth-adjusted multiples of **22.5x FY2027E Core EBITDA ($61,208M)** and **29.0x FY2027E Non-GAAP EPS ($49.03)** yields **$1,496.17/sh** and **$1,421.99/sh**, respectively (blended Comps average **$1,459.08/sh**, +4.8%).

---

## 4. BEAR / BASE / BULL SCENARIO ANALYSIS

| Scenario (`Scenarios!B4`) | Prob. | FY26E–31E Rev CAGR | FY31E Rev ($B) | FY31E GAAP EBITDA Margin | FY31E Non-GAAP EPS | Perp. DCF ($/sh) | Blended Target ($/sh) | Implied Return |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case = 1`)** | 20% | 6.1% | $119.3B | 50.0% | $52.02 | $744.05 | **$921.35 ($920)** | **-33.9%** |
| **Base Case (`Case = 2`)** | 60% | 12.5% | $164.7B | 56.8% | $82.08 | $1,362.55 | **$1,459.64 ($1,460)** | **+4.9%** |
| **Bull Case (`Case = 3`)** | 20% | 17.4% | $207.7B | 60.7% | $111.00 | $1,947.75 | **$1,987.86 ($1,990)** | **+42.9%** |
| **Probability-Weighted EV** | **100%** | **12.2%** | **$164.2B** | **56.2%** | **$81.85** | **$1,355.89** | **$1,457.62** | **+4.7%** |

- **Bull Case ($1,990, +42.9%):** Permanent statutory Medicare obesity coverage beyond Dec 2027; Foundayo accelerates to $23B and retatrutide launches early to $23B by FY31E; GAAP Gross Margin reaches 86.0% with Core Performance Margin near 60%; Exit Multiple holds at 23.0x.
- **Bear Case ($920, -33.9%):** Aggressive PBM/MFN/Medicare price concessions cut tirzepatide pricing faster than volume grows; oral Wegovy and wave-2 entrants (Roche, Amgen MariTide) cap Foundayo ($6.8B) and retatrutide ($6.8B); Gross Margin slips to 81.5%; multiple de-rates toward large-cap pharma median (16.0x exit EV/EBITDA).

---

## 5. KEY CATALYSTS & RISKS TO TARGET PRICE

### Upcoming 12–18 Month Catalysts
1. **Q4 2026 Earnings & Initial FY2027 Guidance (Early February 2027):** Confirmation of $91B–$92B FY2026 delivery, initial FY2027 revenue/EPS guide, and Foundayo Q4 2026 prescription acceleration.
2. **Retatrutide Regulatory Submissions & Potential Priority Review (H1 2027):** NDA/MAA filings following 2026 TRIUMPH-1/-2/-3/-4 readouts (up to 30.3% weight loss) — key catalyst for multi-year terminal growth durability.
3. **Lilly Innovation Day & Foundayo T2D Regulatory Decisions (Late 2026 – H1 2027):** Commercial/clinical updates on EloraTZP (Phase 3 initiation Q4 2026), oncology ADCs/olomorasib, and global Foundayo T2D launches in the U.S./EU/Japan.
4. **Medicare GLP-1 Bridge Enrollment & Permanent Coverage Policy (H2 2027):** Trajectory of Medicare Part D obesity utilization beyond 700K patients and legislative/CMS clarity ahead of the December 31, 2027 demonstration expiration.

### Key Upside & Downside Risks to Rating
- **Upside Risks (Could Trigger Upgrade to Buy):** Faster Foundayo commercial inflection closing the gap with oral Wegovy; sustained <8% U.S. net price erosion; 10Y Treasury yields declining back toward 4.0% (a -100 bps drop in WACC lifts Perpetuity DCF from $1,363 to $1,741/sh); or a market pullback below $1,265/sh (>15% upside to $1,460 target).
- **Downside Risks (Could Trigger Downgrade to Sell):** Sharper-than-modeled GLP-1 net price erosion (>15% U.S. price declines), unexpected post-marketing safety signals for tirzepatide/retatrutide, clinical/manufacturing delays across Lilly's $55B facility build-out, or continued >$8B/year acquired IPR&D cash burn compressing FCF conversion.
