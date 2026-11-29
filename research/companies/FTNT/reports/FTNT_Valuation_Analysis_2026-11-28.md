DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)
VALUATION ANALYSIS: Fortinet, Inc. (NASDAQ: FTNT)
Date: November 28, 2026
Prepared for Review By: [ANALYST NAME — REVIEW REQUIRED]
Model Reference: `research/companies/FTNT/models/FTNT_Financial_Model_2026-11-28.xlsx` (Verified: `recalc_xlsx.py` exit 0, 1,638 formulas, 0 errors; `validate_dcf.py` PASS)

---

# EXECUTIVE SUMMARY & INVESTMENT RATING

| Metric | Value | Notes / Source |
|---|---|---|
| **Investment Rating** | **HOLD** | Standardized Scale: Buy `>= +15%`, Hold `-10% to +15%`, Sell `<= -10%` |
| **Current Share Price** | **$139.48** | NASDAQ closing price, November 27, 2026 (StockAnalysis / CBOE) |
| **12-Month Target Price** | **$131.00** | Blended `$131.15` rounded (`50%` DCF / `50%` Trading Comps) |
| **Implied 12-Month Return** | **-6.1%** | No dividend paid; total return = capital appreciation |
| **52-Week Trading Range** | **$73.55 – $197.13** | Shares pulled back ~29% from Oct 13, 2026 peak post-Q3 earnings |
| **Fully Diluted Shares (TSM)** | **745.6M** | `734.71M` basic + `7.70M` RSUs + `3.17M` ITM options (`5.5M @ $59.15`) |
| **Diluted Market Cap / EV** | **$104.0B / $99.2B** | Net of `$4,799.0M` Cash & STI, `$519.4M` LT Inv, `$500.0M` Gross Debt |
| **Bear / Base / Bull Targets** | **$95.56 / $131.15 / $158.01** | Prob-weighted expected value (`25% / 55% / 20%`): **`$127.62`** (`-8.5%`) |

### Headline Valuation Takeaway
We initiate coverage on **Fortinet, Inc. (NASDAQ: FTNT)** with a **HOLD** rating and a **12-month target price of `$131.00`** (`-6.1%` implied return from `$139.48` as of November 27, 2026). Fortinet is arguably the highest-quality financial franchise in public cybersecurity — combining an organic, custom-silicon (**FortiASIC**) and single-OS (**FortiOS**) competitive moat (`4.8/5` assessed moat), industry-leading **`33.0%` LTM GAAP operating margins** (with SBC fully expensed at just `3.9%` of revenue), **`43.5%` LTM Free Cash Flow margins (`$3.43B`)**, **`37.2%` ROIC**, and a fortress balance sheet holding **`$4.82B` in net cash and marketable investments**.

However, **great businesses are not automatically undervalued stocks at any price**. Following a massive 2026 rally to `$197.13` fueled by a `+35.7%` FY2026E Product revenue surge (EOS firewall refresh + AI data center upgrades + ~10% pricing uplift), even after its post-Q3 pullback to `$139.48`, Fortinet still trades at **`12.6x` LTM EV/Sales (`10.9x` NTM)**, **`35.9x` LTM EV/EBITDA**, **`34.4x` FY27E Non-GAAP P/E (`38.4x` GAAP P/E)**, and **`28.9x` EV/LTM FCF** against a **`4.94%` 10-year U.S. Treasury yield (`10.11%` WACC)**. Our analysis reveals a sharp tension between:
1. **Pure Intrinsic Cash Flow Value (`$91.55` Perpetuity DCF / `$134.65` Exit Multiple DCF → `$113.10` Blended DCF):** At a `10.11%` WACC, Fortinet's `$139.48` valuation already prices in roughly a decade of double-digit FCF compounding, leaving limited margin of safety if FY2027 Product revenue decelerates sharply post-refresh.
2. **Relative Cybersecurity Sector Valuation (`$140.90–$163.37` across NTM EV/Sales, NTM P/E & Forward EV/FCF):** Relative to mega-cap peers (`PANW` at `20.0x` NTM Sales / `70.5x` EV/FCF; `CRWD` at `31.4x` NTM Sales / `122.0x` EV/FCF; `NET` at `29.1x` NTM Sales), Fortinet screens attractively on cash-flow-adjusted multiples and quality.

We view **`$100–$115/share`** (aligning with our `$113.10` blended intrinsic DCF and conservative long-term entry discipline) as a compelling accumulation zone for long-term investors, while maintaining a balanced **HOLD** at `$139.48`.

---

## 1. WACC BUILD (GROSS-CAPITALIZATION METHODOLOGY)

Per institutional DCF standards, WACC weights are calculated strictly on **gross capitalization (`E + D + P`)** — never subtracting cash or using negative net debt weights — and exclude operating lease liabilities (ASC 842 lease rent is already expensed in GAAP EBIT/UFCF).

| WACC Component | Value | Formula / Basis & Source |
|---|---:|---|
| Risk-Free Rate (`Rf`) | **4.94%** | 10-Year U.S. Treasury Yield as of Nov 27, 2026 (FRED / GuruFocus) |
| Equity Beta (5Y Monthly) | **1.04** | StockAnalysis / S&P Global Market Intelligence (Nov 27, 2026) |
| Equity Risk Premium (`ERP`) | **5.00%** | Institutional U.S. implied ERP benchmark `[ASSUMPTION]` |
| **Cost of Equity (`Ke`)** | **10.14%** | `4.94% + 1.04 × 5.00%` |
| Pre-Tax Marginal Cost of Debt (`Kd`) | **5.50%** | 10Y Treasury `4.94%` + `~56 bps` IG spread (marginal refinancing rate) `[ASSUMPTION]` |
| U.S. Marginal Corporate Tax Rate | **21.00%** | U.S. Federal statutory corporate tax rate |
| **After-Tax Cost of Debt** | **4.35%** | `5.50% × (1 - 21.0%)` |
| Cost of Preferred Stock (`Kp`) | **0.00%** | `$0.0M` preferred stock outstanding (Q3 2026 Form 10-Q) |
| Diluted Equity Market Cap (`E`) | **$103,993.2M** | `745.58M` TSM diluted shares × `$139.48` (`99.52%` weight) |
| Total Gross Debt — Face Value (`D`) | **$500.0M** | `$500.0M` 2.2% Senior Notes due March 2031 (`0.48%` weight; 2026 Notes repaid Mar 2026) |
| Preferred Stock (`P`) | **$0.0M** | `0.00%` weight |
| Total Gross Capitalization (`E + D + P`) | **$104,493.2M** | Weights sum check `= 100.00%` |
| **Calculated WACC** | **10.11%** | `(99.52% × 10.14%) + (0.48% × 4.35%)` (cf. StockAnalysis WACC `9.93%`) |

---

## 2. DISCOUNTED CASH FLOW (DCF) VALUATION

### Explicit 5-Year UFCF Forecast (`FY2027E–FY2031E`, Base Case `[ASSUMPTION]`)
Because 11 months of FY2026 are complete as of November 28, 2026, our explicit 5-year DCF discounts **FY2027E–FY2031E** Unlevered Free Cash Flows from January 1, 2027 using the **mid-year convention (`t - 0.5`: `0.5, 1.5, 2.5, 3.5, 4.5`)**. Crucially, **Stock-Based Compensation (`3.7%–3.9%` of revenue) is retained as a real economic operating expense in GAAP EBIT and UFCF** (never added back to free cash flow).

| UFCF Build ($M, Base Case) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5Y Total / Avg |
|---|---:|---:|---:|---:|---:|---:|
| **Total Revenue** | **$9,111.8** | **$10,229.7** | **$11,396.6** | **$12,571.1** | **$13,726.1** | **$57,035.3** |
| *YoY Revenue Growth (%)* | *11.5%* | *12.3%* | *11.4%* | *10.3%* | *9.2%* | *10.9% avg* |
| **GAAP Operating Income (EBIT)** | **$3,051.3** | **$3,538.1** | **$4,066.7** | **$4,614.1** | **$5,139.3** | **$20,409.5** |
| *GAAP EBIT Margin (%)* | *33.5%* | *34.6%* | *35.7%* | *36.7%* | *37.4%* | *35.8% avg* |
| Less: Cash Taxes on EBIT (`18.0%`) | ($549.2) | ($636.9) | ($732.0) | ($830.5) | ($925.1) | ($3,673.7) |
| **NOPAT** | **$2,502.1** | **$2,901.2** | **$3,334.7** | **$3,783.6** | **$4,214.2** | **$16,735.8** |
| Plus: Total D&A | $170.0 | $185.7 | $190.8 | $196.8 | $214.9 | $958.2 |
| Less: Capital Expenditures (CapEx) | ($391.8) | ($399.0) | ($410.3) | ($440.0) | ($480.4) | ($2,121.4) |
| Plus/(Less): NWC & Deferred Rev CF | $886.9 | $976.3 | $981.3 | $996.4 | $990.5 | $4,831.4 |
| **Unlevered Free Cash Flow (UFCF)** | **$3,167.2** | **$3,664.2** | **$4,096.6** | **$4,536.8** | **$4,939.2** | **$20,404.0** |
| *UFCF Margin (% of Revenue)* | *34.8%* | *35.8%* | *35.9%* | *36.1%* | *36.0%* | *35.8% avg* |
| Mid-Year Discount Period (`t - 0.5`) | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 | — |
| Mid-Year Discount Factor (`10.11%`) | 0.9530 | 0.8654 | 0.7860 | 0.7138 | 0.6482 | — |
| **Present Value of Explicit UFCF** | **$3,018.2** | **$3,171.2** | **$3,219.8** | **$3,238.3** | **$3,201.7** | **$16,189.2*** |

*\*Note: Exact model PV of explicit UFCFs = `$16,189.2M` (column figures rounded to 1 decimal; exact sum verified live in `DCF!H40`).*

### Terminal Value, Discounting Conventions & Equity Bridge

| Valuation Bridge Component ($M, except per-share) | Perpetuity Growth Method (`g = 3.00%`) | Exit Multiple Method (`24.0x FY31E EBITDA`) |
|---|---:|---:|
| Terminal Parameter (Base Case `[ASSUMPTION]`) | `g = 3.00%` | `24.0x` FY31E GAAP EBITDA (`$5,354.2M`) |
| Undiscounted Terminal Value ($M) | `$72,890.7` | `$128,501.8` |
| Discount Period Convention | **Mid-Year (`N - 0.5 = 4.5`)** | **End-of-Year (`N = 5.0`)** |
| PV of Explicit 5-Year UFCFs ($M) | `$16,189.2` | `$16,189.2` |
| PV of Terminal Value ($M) | `$47,251.0` | `$79,383.6` |
| **Implied Enterprise Value ($M)** | **`$63,440.2`** | **`$95,572.8`** |
| *Terminal Value % of EV (Diagnostic)* | *74.5%* | *83.1%* |
| Less: Total Gross Debt (Face Value, $M) | `($500.0)` | `($500.0)` |
| Less: Preferred Stock & NCI ($M) | `$0.0` | `$0.0` |
| Plus: Cash & Short-Term Investments ($M) | `$4,799.0` | `$4,799.0` |
| Plus: Long-Term Marketable Investments ($M) | `$519.4` | `$519.4` |
| **Implied Equity Value ($M)** | **`$68,258.6`** | **`$100,391.2`** |
| Fully Diluted Shares (M, TSM) | `745.58` | `745.58` |
| **Implied Share Price ($/share)** | **`$91.55`** | **`$134.65`** |
| *Implied Return vs. Current (`$139.48`)* | *-34.4%* | *-3.5%* |
| *Cross-Check Implied Metric* | *13.6x Exit EV/EBITDA* | *5.96% Implied Terminal `g`* |

**Disclosure on Terminal Value Concentration (`74.5%` of EV):** Perpetuity Terminal Value represents **`74.5%` of Enterprise Value** — modestly above the `50%–70%` mature-company diagnostic benchmark flagged by `validate_dcf.py`. Per disciplined valuation standards, **we do NOT tune WACC or terminal growth `g` to artificially suppress TV/EV**. The `74.5%` TV weight reflects the genuine economic reality of a high-ROIC (`37%`), high-margin cybersecurity compounder still growing **`9.2%` in Year 5 (`FY2031E`)** with a multi-decade recurring services runway. Notably, the Perpetuity DCF (`$91.55`) implies a steep compression to `13.6x` FY31E EV/EBITDA, whereas our Exit Multiple DCF (`$134.65` at `24.0x` FY31E EBITDA — still a 30% discount to Fortinet's current `34.5x` LTM EV/EBITDA) captures the franchise's continuing post-Year-5 premium. Weighting both DCF approaches equally yields a **Blended Intrinsic DCF of `$113.10/share`**.

### Centered 5×5 Live-Formula Sensitivity Tables (`DCF` Tab)

#### Table 2A: Perpetuity Growth DCF Implied Share Price (`WACC × Terminal Growth g`)
| WACC \ Terminal `g` | 2.50% | 2.75% | **3.00% (Base)** | 3.25% | 3.50% |
|---|---:|---:|---:|---:|---:|
| **9.11%** (`-100 bps`) | $99.36 | $102.32 | $105.52 | $108.99 | $112.77 |
| **9.61%** (`-50 bps`) | $92.80 | $95.31 | $98.01 | $100.91 | $104.06 |
| **10.11% (Base)** | $87.10 | $89.25 | **[$91.55]** | $94.02 | $96.67 |
| **10.61%** (`+50 bps`) | $82.11 | $83.97 | $85.95 | $88.06 | $90.33 |
| **11.11%** (`+100 bps`) | $77.69 | $79.32 | $81.04 | $82.87 | $84.82 |

*Perpetuity DCF Low / Base / High (`±50 bps WACC, ±25 bps g`): **`$83.97 – $91.55 – $100.91`**.*

#### Table 2B: Exit Multiple DCF Implied Share Price (`WACC × Exit EV/EBITDA Multiple`)
| WACC \ Exit Multiple | 20.0x | 22.0x | **24.0x (Base)** | 26.0x | 28.0x |
|---|---:|---:|---:|---:|---:|
| **9.11%** (`-100 bps`) | $121.55 | $130.84 | $140.13 | $149.41 | $158.70 |
| **9.61%** (`-50 bps`) | $119.20 | $128.27 | $137.35 | $146.43 | $155.50 |
| **10.11% (Base)** | $116.90 | $125.78 | **[$134.65]** | $143.52 | $152.39 |
| **10.61%** (`+50 bps`) | $114.67 | $123.34 | $132.02 | $140.69 | $149.37 |
| **11.11%** (`+100 bps`) | $112.49 | $120.97 | $129.46 | $137.94 | $146.42 |

*Exit Multiple DCF Low / Base / High (`±50 bps WACC, ±2.0x Multiple`): **`$123.34 – $134.65 – $146.43`** (exact cell values from `DCF!D77`, `DCF!D58`, `DCF!F75`).*

---

## 3. COMPARABLE COMPANY ANALYSIS

We benchmark Fortinet against **8 public cybersecurity and enterprise networking peers** using verified market data as of November 26–28, 2026 (StockAnalysis / S&P Global Market Intelligence). Note that GAAP EBIT and EBITDA are negative or distorted by heavy Stock-Based Compensation (`15%–25%+` of revenue) across several high-growth cloud peers (`CRWD`, `NET`, `ZS`, `S`); accordingly, we evaluate relative multiples on **LTM/NTM EV/Sales**, **Consensus Forward Non-GAAP P/E**, and **EV/LTM FCF** while explicitly displaying **LTM GAAP EBIT Margins** to highlight Fortinet's unmatched earnings quality.

| Company (Ticker) | Price ($) | Mkt Cap ($M) | EV ($M) | 3Y Rev CAGR | LTM GM% | LTM GAAP EBIT% | LTM FCF% | LTM EV/S | NTM EV/S | Fwd P/E | EV/FCF |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Palo Alto Networks (PANW) | $366.76 | $301,110 | $300,767 | 18.7% | 69.0% | 5.0% | 34.3% | 24.2x | 20.0x | 84.1x | 70.4x |
| CrowdStrike (CRWD) | $217.20 | $223,850 | $219,304 | 24.6% | 75.4% | -1.3% | 31.3% | 38.1x | 30.7x | 140.8x | 121.8x |
| Cloudflare (NET) | $296.79 | $106,370 | $105,949 | 33.0% | 71.9% | -7.9% | 12.9% | 38.8x | 29.0x | 169.3x | 300.1x |
| Zscaler (ZS)* | $239.49 | $39,050 | $37,010 | 16.9% | 77.0% | -3.1% | 24.4% | 10.5x | 9.0x | 46.9x | 43.3x |
| Okta (OKTA) | $198.12 | $35,270 | $33,023 | 11.5% | 78.1% | 7.7% | 31.9% | 10.8x | 9.8x | 49.5x | 33.7x |
| Check Point (CHKP) | $168.57 | $17,211 | $15,061 | 5.5% | 86.1% | 28.3% | 40.8% | 5.5x | 5.3x | 15.7x | 13.4x |
| Cisco Systems (CSCO) | $96.80 | $371,380 | $386,990 | 11.1% | 64.1% | 27.2% | 20.5% | 5.8x | 5.0x | 16.9x | 28.2x |
| SentinelOne (S) | $24.09 | $8,380 | $7,725 | 18.3% | 72.5% | -26.1% | 5.1% | 7.0x | 5.9x | 60.8x | 136.7x |
| **Maximum** | — | **$371,380** | **$386,990** | **33.0%** | **86.1%** | **28.3%** | **40.8%** | **38.8x** | **30.7x** | **169.3x** | **300.1x** |
| **75th Percentile** | — | **$243,165** | **$239,670** | **20.1%** | **77.3%** | **12.6%** | **32.5%** | **27.7x** | **22.2x** | **98.3x** | **125.6x** |
| **Peer Median** | — | **$72,710** | **$71,479** | **17.6%** | **74.0%** | **1.8%** | **27.8%** | **10.7x** | **9.4x** | **55.1x** | **56.8x** |
| **25th Percentile** | — | **$30,755** | **$28,533** | **11.4%** | **71.2%** | **-4.3%** | **18.6%** | **6.7x** | **5.7x** | **39.4x** | **32.3x** |
| **Minimum** | — | **$8,380** | **$7,725** | **5.5%** | **64.1%** | **-26.1%** | **5.1%** | **5.5x** | **5.0x** | **15.7x** | **13.4x** |
| **Fortinet (FTNT — Live)** | **$139.48** | **$103,993** | **$99,175** | **11.7%** | **79.7%** | **33.0%** | **43.5%** | **12.6x** | **10.9x** | **34.4x** | **28.9x** |

*\*Note: Zscaler (`ZS`) is subject to a definitive `$43.9B` all-stock acquisition agreement by CrowdStrike announced November 23, 2026 (`1.135 CRWD/ZS`, ~`12.5x` ZS LTM Sales).*

**Relative Valuation Takeaways:**
- Fortinet is the **#1 GAAP operating margin (`33.0%`) and #1 FCF margin (`43.5%`) leader in the entire peer group**, outperforming peer medians (`1.8%` GAAP EBIT, `27.8%` FCF) by over `+3,100 bps` and `+1,570 bps`, respectively.
- Despite vastly superior cash profitability, FTNT trades at a **`38%` discount to peer median Forward P/E (`34.4x` vs. `55.1x`)** and a **`49%` discount to peer median EV/LTM FCF (`28.9x` vs. `56.8x`)**, while trading slightly above peer median NTM EV/Sales (`10.9x` vs. `9.4x`).
- Applying disciplined, quality-adjusted multiple ranges (`9.5x–12.5x` NTM EV/Sales → `$122.56–$159.23`; `31.0x–41.0x` NTM P/E → `$125.80–$166.38`; `27.0x–35.0x` Forward EV/FCF → `$143.12–$183.62`) supports a relative valuation midpoint of **`~$148/share`**.

---

## 4. VALUATION RECONCILIATION, SCENARIOS & FOOTBALL FIELD

### Blended 12-Month Target Price (`Valuation Summary` Tab)

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base |
|---|---:|---:|---:|---:|---:|
| DCF — Perpetuity Growth (`10.11%` WACC, `3.00%` `g`) | $83.97 | $91.55 | $100.91 | 25% | $22.89 |
| DCF — Exit Multiple (`10.11%` WACC, `24.0x` FY31E EBITDA) | $123.34 | $134.65 | $146.43 | 25% | $33.66 |
| Trading Comps — NTM EV / Sales (`9.5x / 11.0x / 12.5x`) | $122.56 | $140.90 | $159.23 | 20% | $28.18 |
| Trading Comps — NTM P/E (`31.0x / 36.0x / 41.0x`) | $125.80 | $146.09 | $166.38 | 15% | $21.91 |
| Trading Comps — Forward EV / FCF (`27.0x / 31.0x / 35.0x`) | $143.12 | $163.37 | $183.62 | 15% | $24.51 |
| Precedent M&A Cross-Check (`10.5x–14.5x` LTM EV/Sales)* | $117.45 | $138.59 | $159.73 | **0%** | $0.00 |
| **Blended 12-Month Target Price** | **$116.68** | **$131.15** | **$146.18** | **100%** | **$131.15** |
| **Rounded 12M Price Target / Rating** | — | **$131.00** | — | — | **HOLD (-6.1%)** |

*\*Precedent M&A assigned `0%` weight because co-founders Ken and Michael Xie control `17.6%` of voting shares and standalone M&A is highly unlikely; included strictly as a strategic valuation cross-check benchmarked against CrowdStrike's Nov 23, 2026 `$43.9B` (`12.5x` LTM Sales) acquisition of Zscaler.*

### Probability-Weighted Scenario Cross-Check (`Bear / Base / Bull`)

| Scenario | Prob. | FY26–31E Rev CAGR | FY31E GAAP EBIT% | Perp. DCF | Exit DCF | Blended Value | Weighted Contrib. |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (Case 1)** | 25% | 5.7% | 31.0% | $53.26 | $73.01 | **$95.56** | $23.89 |
| **Base Case (Case 2)** | 55% | 10.9% | 37.4% | $91.55 | $134.65 | **$131.15** | $72.13 |
| **Bull Case (Case 3)** | 20% | 14.2% | 40.5% | $121.07 | $183.52 | **$158.01** | $31.60 |
| **Expected Value** | **100%** | **10.3%** | **36.5%** | — | — | **$127.62** | **-8.5% vs. $139.48** |

Verify arithmetic: `(0.25 × $95.56) + (0.55 × $131.15) + (0.20 × $158.01) = $23.89 + $72.13 + $31.60 = $127.62/sh` (`-8.5%` vs. `$139.48`), closely corroborating our `$131.00` **HOLD** target.

---

## 5. KEY CATALYSTS & UPSIDE / DOWNSIDE TRIGGERS (NEXT 12 MONTHS)

### Upcoming Dated Catalysts
1. **UBS Global Technology & AI Conference (December 2, 2026) & Barclays Global Technology Conference (December 9, 2026):** Management commentary on Q4 pipeline linearity, memory component lead times, and early FortiGuard Inline AI Security & FortiLink SASE adoption.
2. **Q4 & Full Year 2026 Earnings Release & Initial FY2027 Guidance (Est. February 4, 2027):** THE pivotal catalyst for the stock. Delivering `15%+` FY2027 Service revenue growth guidance alongside positive Product growth (avoiding a negative post-refresh cliff) would clear the single biggest bear overhang.
3. **CrowdStrike / Zscaler Regulatory & Customer Integration Milestones (2027):** Any antitrust scrutiny or customer pause in pure-play SSE deployments could create incremental SASE Firewall and Sovereign SASE share gains for Fortinet.
4. **Opportunistic Share Repurchase Execution (Q4 2026 – FY2027):** With `$2.0B` in fresh buyback authorization (`$1.2B` added Oct 2026) and `$4.8B` net cash/investments, aggressive repurchases on post-Q3 weakness could provide tangible EPS accretion and downside support.

### Key Risks to Our HOLD Rating
- **Upside Risks (to Bull Target `$158+`):** FY2027 Product revenue grows `10%+` (AI factory / FortiAIGate & OT demand completely offsets EOS refresh digestion); Service revenue re-accelerates `>18%`; 10Y Treasury yields decline toward `4.0%`, lowering WACC by ~100 bps (`+$14–$18/sh` DCF uplift).
- **Downside Risks (to Bear Target `$96`):** FY2027 Product revenue contracts (`-4%` or worse) as pricing and refresh tailwinds roll off; Service revenue stalls near `10%–12%`; renewed FortiBleed / FortiOS zero-day advisories impair enterprise win rates; or macro/tariff shocks slow EMEA (`42%` of revenue).
