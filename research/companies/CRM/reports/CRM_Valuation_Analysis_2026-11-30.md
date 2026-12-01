DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: Salesforce, Inc. (NYSE: CRM)

**Report Date:** 2026-11-30  
**Valuation / Market Close Date:** 2026-11-27  
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`  
**Model Reference:** `research/companies/CRM/models/CRM_Financial_Model_2026-11-30.xlsx` (`1,548` live formulas, `0` errors, `validate_dcf.py` PASS)  

---

## 1. EXECUTIVE VALUATION SUMMARY

We initiate coverage on **Salesforce, Inc. (NYSE: CRM)** with a **BUY** rating and a **12-month Price Target of `$252.00`** (`$251.82` unrounded blended), representing **`+27.1%` implied price upside** (`+28.0%` total return including the `$1.76/share` annualized dividend, `0.89%` yield) from the November 27, 2026 NYSE closing price of **`$198.21`** (`52-week range: $146.32–$269.11`).

At `$198.21`, Salesforce trades at just **`13.6x` FY2027E GAAP EV/EBITDA**, **`12.0x` FY2027E Non-GAAP P/E**, and **`10.9x` LTM Levered Free Cash Flow** (`9.2%` LTM FCF yield), pricing in permanent AI-driven seat erosion despite Q2 FY2027 cRPO accelerating to `+14%` YoY (`$33.5 billion`), AI and Data ARR approaching `$4 billion`, and management retiring ~14% of its share base via a `$25.0 billion` Accelerated Share Repurchase (ASR) at `$198.34/share`. Crucially, our `$252.00` target is **`11%` more conservative than Street consensus (`$282.37` mean across 53 analysts, Yahoo Finance)** because we treat `$4.16 billion–$4.87 billion/year` of Stock-Based Compensation (**SBC**) as a **strict real economic expense** in DCF Unlevered Free Cash Flow (zero SBC add-back), apply strict End-of-Year (`t = 1.0–5.0`) discounting at a `9.27%` gross-debt WACC, and apply a `-5%` peer-median valuation discount in Trading Comparables for post-ASR leverage and Informatica/Braze M&A integration risk.

| Headline Metric | Value | Source / Basis |
|---|---|---|
| **Investment Rating** | **BUY** | Standardized scale: `BUY >= +15%`, `HOLD -10%..+15%`, `SELL <= -10%` |
| **Current Share Price (2026-11-27)** | **$198.21** | NYSE Close 2026-11-27 (Yahoo Finance); 52W Range `$146.32–$269.11` |
| **12-Month Target Price** | **$252.00** | Rounded from `$251.82` blended (`50%` DCF Perp / `25%` DCF Exit / `25%` Comps) |
| **Implied 12M Price / Total Return** | **+27.1% / +28.0%** | Includes `$1.76/share` (`0.89%`) annualized dividend |
| **Fully Diluted Shares (TSM Pro-Forma)** | **832.8M** | `823.0M` Basic + `33.0M` RSUs + `0.0M` OTM Options − `23.2M` Prepaid ASR Settlement |
| **Market Capitalization (`E`)** | **$165,068M** | `$198.21 × 832.79M` diluted shares |
| **Total Gross Financial Debt (`D`)** | **$39,288M** | Q2 FY27 10-Q carrying value (`$39.5B` face); **excludes `$2,455M` ASC 842 operating leases** |
| **Cash & Marketable Securities** | **$11,403M** | Q2 FY27 10-Q (`$8,310M` cash + `$3,093M` marketable securities) |
| **Non-Operating Strategic Investments** | **$11,324M** | Q2 FY27 10-Q Salesforce Ventures carrying value (excluded from EBIT/UFCF) |
| **Current Enterprise Value (`EV`)** | **$181,629M** | `$165,068M + $39,288M − $11,403M − $11,324M` (`$0` Pref, `$0` NCI) |
| **Bear / Base / Bull Implied Value** | **$159 / $252 / $349** | `20% / 60% / 20%` Prob-Weighted Expected Value = **`$252.79`** (~3.8:1 skew) |

---

## 2. ENTERPRISE-TO-EQUITY BRIDGE & ACCOUNTING DISCIPLINE

Institutional rigor in valuing Salesforce hinges on four accounting treatments explicitly reconciled in `CRM_Financial_Model_2026-11-30.xlsx`:

1. **Stock-Based Compensation (`$3.5B–$4.9B/yr`) Strictly Expensed:** Management's Non-GAAP operating margin (`34.3%` FY27E guidance) and reported Levered FCF (`$15.0B` FY27E) exclude/add back `$4,162 million` (`9.0%` of revenue) of SBC. In our DCF, **100% of SBC remains expensed inside GAAP EBIT and NOPAT — ZERO SBC is added back to Unlevered Free Cash Flow (`UFCF`)**. This lowers FY2027E explicit UFCF to `$12,600 million` (vs. `$15,001 million` Levered FCF), eliminating the "phantom FCF" overstatement common in sell-side SaaS models.
2. **Salesforce Ventures Strategic Investments (`$11,324M`):** Carrying value surged in H1 FY2027 on `$3,171 million` of private-equity mark-to-market gains (Q2 FY2027 Form 10-Q). Because we exclude all MTM gains from operating EBIT and assume `$0` future gains in FY2028E–FY2031E, we deduct `$11,324 million` in the Current EV bridge and add it back once in the DCF Equity Bridge — guaranteeing zero double-counting. Stress-testing a conservative **`25%` illiquidity/tax haircut** (`-$2,831 million`) reduces intrinsic value by just **`-$3.40/share`** (to `$248.60`, still `+25.4%` upside / BUY).
3. **ASC 842 Operating Lease Exclusion (`$2,455M`):** Because operating lease rent is already expensed inside GAAP EBIT and UFCF, `$531 million` current and `$1,924 million` noncurrent operating lease liabilities are strictly excluded from Financial Debt (`$39,288 million`) to prevent double-counting.
4. **TSM Diluted Shares & Unsettled `$4.6B` ASR Forward Contract:** Per Q2 FY2027 Form 10-Q Note 9, Salesforce paid `$25.0 billion` upfront in March 2026 under ASR agreements (funded by `$25.0 billion` of Senior Notes already sitting in Gross Debt) and received `103 million` initial shares (`~80%`), leaving `$4,600 million` of unsettled prepaid share delivery in APIC (settling in Q3 FY2027). Our TSM share build reflects `823.0M` basic shares (Aug 20, 2026) `+ 33.0M` expected-to-vest RSUs `+ 0.0M` ITM options (`7M` options at `$205.71` strike are OTM at `$198.21`) `− 23.2M` prepaid unsettled ASR shares (`$4,600M / $198.21`) = **`832.8M` fully diluted shares** (tightly aligned with Q3 FY27E `827M` and FY27E `838M` management share guidance).

---

## 3. WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD

We compute WACC on a **gross-capitalization basis (`E + D + P`)** per institutional standards (`WACC` tab):

| WACC Component | Symbol | Value | Source / Basis |
|---|---|---:|---|
| Risk-Free Rate (US 10Y Treasury) | `Rf` | **4.94%** | Yahoo Finance `^TNX` close `4.936%` on 2026-11-27 |
| Equity Beta (5Y Monthly) | `β` | **1.23** | Yahoo Finance 5Y monthly beta (`1.233`) on 2026-11-27 |
| Equity Risk Premium (US Implied) | `ERP` | **4.50%** | Damodaran US implied ERP `[ASSUMPTION]` (`9.44%` market return) |
| **Cost of Equity (`Rf + β × ERP`)** | **`Ke`** | **10.47%** | CAPM Cost of Equity |
| Pre-Tax Cost of Debt | `Kd` | **5.40%** | Weighted market yield on March 2026 Senior Notes (`4.50%–6.70%`) & Term Loan (`4.24%`) |
| Marginal Corporate Tax Rate | `T` | **22.00%** | Aligned with FY2026A `21.7%` effective rate & US federal/state statutory rate |
| **After-Tax Cost of Debt (`Kd × (1-T)`)** | **`Kd(AT)`** | **4.21%** | Tax-adjusted debt cost |
| Market Value of Equity (`E`) | `We` | **80.77%** | `$165,068M / $204,356M` Total Gross Capitalization |
| Total Gross Financial Debt (`D`) | `Wd` | **19.23%** | `$39,288M / $204,356M` Total Gross Capitalization (`P = $0M, 0.00%`) |
| **Weighted Average Cost of Capital** | **`WACC`** | **9.27%** | **`80.77% × 10.47% + 19.23% × 4.21% = 9.27%`** |

---

## 4. DISCOUNTED CASH FLOW (DCF) VALUATION

### Base Case Explicit 5-Year UFCF Projections (`FY2027E–FY2031E`, `$M`, `[ASSUMPTION]`)
Our Base Case anchors FY2027E directly to raised Q2 FY2027 management guidance (`$46,247M` revenue vs. `$46.1B–$46.4B` guided; `20.14%` GAAP EBIT margin vs. `20.1%` guided; `34.34%` Non-GAAP margin vs. `34.3%` guided) and models a `9.05%` 5-year revenue CAGR (`FY26A–FY31E`) as `Agentforce 360 Platform, Slack & Other` compounds at `17.6%` to offset seat maturity in Sales (`4.5%`) and Service (`5.5%`). Operating leverage from S&M (`34.4%` → `31.5%`) and roll-off of acquired intangible amortization expand GAAP EBIT margin to `27.76%` by FY2031E.

| DCF Line Item ($M) | FY2026A | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5Y Sum / CAGR |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Total Revenue** | **$41,525** | **$46,247** | **$50,381** | **$54,727** | **$59,295** | **$64,026** | **+9.1% CAGR** |
| **GAAP Operating Income (EBIT — After SBC)** | **$8,331** | **$9,314** | **$11,193** | **$13,260** | **$15,482** | **$17,774** | **+16.4% CAGR** |
| *GAAP EBIT Margin %* | *20.1%* | *20.1%* | *22.2%* | *24.2%* | *26.1%* | *27.8%* | *+770 bps* |
| Less: Cash Taxes on EBIT (`22.0%` ETR) | (1,805) | (2,049) | (2,462) | (2,917) | (3,406) | (3,910) | — |
| **NOPAT (EBIAT)** | **$6,526** | **$7,265** | **$8,730** | **$10,343** | **$12,076** | **$13,864** | **$52,279** |
| Plus: Total D&A (PP&E + Acquired Intangibles) | 3,631 | 4,023 | 3,980 | 3,831 | 3,676 | 3,521 | 19,032 |
| Less: Capital Expenditures (`1.5%–1.6%` rev) | (594) | (694) | (806) | (876) | (949) | (1,024) | (4,349) |
| Plus / (Less): Net Working Capital & Contract-Cost CF | 1,316 | 2,005 | 1,093 | 1,155 | 1,219 | 1,267 | 6,739 |
| **Unlevered Free Cash Flow (UFCF — SBC Expensed)** | **$10,879** | **$12,600** | **$12,997** | **$14,453** | **$16,023** | **$17,629** | **$73,701** |
| *UFCF Margin %* | *26.2%* | *27.2%* | *25.8%* | *26.4%* | *27.0%* | *27.5%* | — |
| EOY Discount Period (`t`) | — | 1.0 | 2.0 | 3.0 | 4.0 | 5.0 | — |
| Discount Factor (`WACC = 9.27%`) | — | 0.9152 | 0.8376 | 0.7666 | 0.7016 | 0.6421 | — |
| **Present Value of Explicit UFCF** | — | **$11,531** | **$10,886** | **$11,079** | **$11,241** | **$11,319** | **$56,048** |
| *Memo: GAAP EBITDA (= EBIT + D&A)* | *$11,962* | *$13,338* | *$15,173* | *$17,091* | *$19,159* | *$21,296* | *+12.2% CAGR* |
| *Memo: SBC Strictly Expensed Above ($0 Add-Back)* | *$3,509* | *$4,162* | *$4,333* | *$4,488* | *$4,684* | *$4,866* | *$22,533* |

### Terminal Value & Implied Share Price Reconciliation (EOY `t = 5.0`)
- **Perpetuity Growth Method (`g = 2.75%`, strictly `< WACC` and `< Rf`, Primary `50%` weight):**
  - Undiscounted Terminal Value = `$17,628.5M × 1.0275 / (9.27% − 2.75%) = $277,701M`
  - PV of Terminal Value (`EOY t = 5.0` at `9.27%`) = **`$178,306M`**
  - Implied Enterprise Value = `$56,048M + $178,306M` = **`$234,354M`** (`TV % of EV = 76.1%` — explicitly disclosed above the `50%–70%` mature-company diagnostic benchmark due to CRM's durable 9% compounding growth and rising margin trajectory; we do NOT artificially tune WACC or `g` and instead cross-check via Exit Multiple TV and Trading Comps!)
  - Equity Bridge: `$234,354M − $39,288M (Debt) + $11,403M (Cash & Mkt Sec) + $11,324M (Strategic Inv)` = **`$217,793M`** Implied Equity Value ÷ `832.79M` shares = **`$261.52/share`** (`+31.9%` upside).
- **Exit EV/EBITDA Multiple Method (`13.5x` FY31E GAAP EBITDA, Secondary `25%` weight):**
  - Undiscounted Terminal Value = `$21,295.9M × 13.5x = $287,495M` (implies `2.96%` perpetual growth — aligning within `21 bps` of our `2.75%` perpetuity assumption!)
  - PV of Exit TV (`EOY t = 5.0`) = **`$184,594M`** → Implied EV = **`$240,642M`** → Implied Equity = **`$224,081M`** → **`$269.02/share`** (`+35.7%` upside).

### 5×5 DCF Sensitivity Matrix — Implied Share Price (`WACC × Terminal Growth g`)

| WACC \ Terminal `g` | 1.75% | 2.25% | **2.75% (Base)** | 3.25% | 3.75% |
|---|---:|---:|---:|---:|---:|
| **8.27%** (`-100 bps`) | $271.30 | $290.92 | $314.09 | $341.87 | $375.80 |
| **8.77%** (`-50 bps`) | $249.84 | $266.36 | $285.61 | $308.36 | $335.64 |
| **9.27% (Base)** | $231.25 | $245.31 | **$261.52** | $280.43 | $302.76 |
| **9.77%** (`+50 bps`) | $214.98 | $227.07 | $240.87 | $256.79 | $275.36 |
| **10.27%** (`+100 bps`) | $200.64 | $211.11 | $222.98 | $236.54 | $252.17 |

*Every single cell across the entire 25-cell sensitivity grid (`$200.64–$375.80`) sits above the current `$198.21` share price — confirming deep intrinsic margin of safety even at `10.27%` WACC and `1.75%` terminal growth!*

---

## 5. COMPARABLE COMPANY ANALYSIS (`Comparable Companies` Tab)

We benchmark Salesforce against 8 institutional Enterprise Cloud & Application Software peers (`MSFT`, `ORCL`, `SAP`, `NOW`, `ADBE`, `INTU`, `WDAY`, `HUBS`) as of the November 27, 2026 market close (SAP SE EUR financials normalized to USD at `EUR/USD = 1.0884`):

| Company (Ticker) | Mkt Cap ($B) | EV ($B) | NTM Rev Gr. | Gross M | LTM EBITDA M | Rule of 40* | EV/NTM Rev | EV/NTM EBITDA | Fwd Non-GAAP P/E |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Microsoft (MSFT) | $3,673.5 | $3,742.9 | 14.3% | 67.7% | 59.4% | 35.7% | 9.5x | 15.9x | 20.4x |
| Oracle (ORCL) | $342.9 | $475.0 | 26.0% | 64.0% | 48.0% | 37.9% | 5.3x | 10.8x | 9.9x |
| SAP SE (SAP) | $241.2 | $240.7 | 15.1% | 73.6% | 31.1% | 40.5% | 4.9x | 15.0x | 21.9x |
| ServiceNow (NOW) | $95.1 | $98.9 | 24.8% | 73.1% | 21.0% | 62.1% | 5.1x | 21.4x | 19.0x |
| Adobe (ADBE) | $89.5 | $90.6 | 11.8% | 89.3% | 38.2% | 47.8% | 3.1x | 8.0x | 8.4x |
| Intuit (INTU) | $71.5 | $73.9 | 14.1% | 80.6% | 32.8% | 45.7% | 3.0x | 8.7x | 10.5x |
| Workday (WDAY) | $42.5 | $43.0 | 12.6% | 75.9% | 16.4% | 43.3% | 3.7x | 18.8x | 13.5x |
| HubSpot (HUBS) | $9.7 | $8.7 | 14.0% | 83.0% | 6.2% | 32.2% | 2.1x | 20.1x | 11.8x |
| **Peer 75th Percentile** | — | — | **17.5%** | **81.2%** | **40.6%** | **46.2%** | **5.2x** | **19.1x** | **19.4x** |
| **Peer Median** | — | — | **14.2%** | **74.7%** | **32.0%** | **41.9%** | **4.3x** | **15.5x** | **12.7x** |
| **Peer 25th Percentile** | — | — | **13.7%** | **71.7%** | **19.8%** | **37.3%** | **3.1x** | **10.3x** | **10.3x** |
| **Salesforce (CRM)** | **$165.1** | **$181.6** | **+11.4% (FY27E)** | **77.3%** | **28.8%** | **45.9% (FY27E)** | **3.9x** | **13.6x** | **12.0x** |

*\*Rule of 40 defined explicitly as NTM Revenue Growth % + LTM Levered FCF Margin % (`11.4% + 34.5% = 45.9%` for CRM on FY27E YoY basis).*

Salesforce delivers a **above-median Gross Margin (`77.3%` vs. `74.7%`)** and **above-median Rule of 40 (`45.9%` vs. `41.9%`)**, yet trades at a `12%` discount to peer median EV/NTM EBITDA (`13.6x` vs. `15.5x`). Applying a disciplined **`5%` discount** to peer median (`14.68x` applied EV/FY27E GAAP EBITDA — balancing superior FCF conversion against higher post-ASR debt leverage and Informatica/Braze integration) implies **`$215.21/share`** (`$136.71–$270.96` 25th–75th quartile range). Peer-median Forward Non-GAAP P/E (`12.65x × $16.47`) independently cross-checks at **`$208.28/share`** (`0%` weight due to SBC exclusion).

---

## 6. BLENDED 12-MONTH PRICE TARGET & SCENARIO ANALYSIS

### Methodology Weighting & Football Field Reconciliation (`Valuation Summary` Tab)

| Valuation Methodology | Low ($) | Base ($) | High ($) | Weight | Weighted Base ($) | Rationale |
|---|---:|---:|---:|---:|---:|---|
| **DCF — Perpetuity Growth (`9.27%` WACC, `2.75%` `g`)** | $227.07 | **$261.52** | $308.36 | **50%** | **$130.76** | Primary intrinsic value; SBC strictly expensed |
| **DCF — Exit EV/EBITDA Multiple (`13.5x` FY31E)** | $247.06 | **$269.02** | $291.88 | **25%** | **$67.25** | Strict EOY `t = 5.0` intrinsic cross-check |
| **Trading Comps — EV / FY27E GAAP EBITDA (`14.68x`)** | $136.71 | **$215.21** | $270.96 | **25%** | **$53.80** | Relative market anchor (`-5%` vs. peer median) |
| Trading Comps — Forward Non-GAAP P/E (Cross-Check) | $170.41 | $208.28 | $318.60 | 0% | $0.00 | Cross-check only (excludes SBC) |
| Precedent Enterprise Software M&A (`16x–22x` EBITDA) | $236.36 | $284.41 | $332.45 | 0% | $0.00 | `0%` weight (mega-cap CRM unlikely takeout) |
| 52-Week Market Trading Range (Reference) | $146.32 | $198.21 | $269.11 | 0% | $0.00 | Historical trading reference |
| **Blended 12-Month Target Price (Unrounded)** | **$209.47** | **$251.82** | **$294.89** | **100%** | **$251.82** | **Rounded 12M Target: `$252.00` (`+27.1%` / BUY)** |

### Bear / Base / Bull Scenario Framework (`20% / 60% / 20%` Probability-Weighted)

| Scenario (Workbook `Case`) | Prob. | FY26–31E Rev CAGR | FY31E GAAP EBIT M | Term. `g` / Exit | DCF Perp ($) | Blended Value ($) | vs. `$198.21` | Weighted Contrib. |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case = 1`)** | 20% | 4.5% | 20.7% | 2.00% / 11.0x | $147.90 | **$159.14** (`$159`) | -19.8% | $31.83 |
| **Base Case (`Case = 2`)** | 60% | 9.1% | 27.8% | 2.75% / 13.5x | $261.52 | **$251.82** (`$252`) | +27.1% | $151.09 |
| **Bull Case (`Case = 3`)** | 20% | 12.3% | 32.7% | 3.25% / 16.5x | $373.40 | **$349.33** (`$349`) | +76.1% | $69.87 |
| **Probability-Weighted Expected Value** | **100%** | — | — | — | — | **$252.79** | **+27.5%** | **$252.79** |

*Pro-Forma Pending Braze Acquisition Diagnostic:* If the `$5.66 billion` all-cash Braze acquisition closes in FY2028 funded entirely from cash/debt, pro-forma Net Financial Debt / FY2027E GAAP EBITDA increases modestly from `2.09x` to `2.51x` — comfortably covered by `$15.0B–$18.2B` annual Levered FCF (`$11.25B` scheduled 2028–2031 debt paydowns modeled organically in Base Case).

---

## 7. KEY CATALYSTS & VALUATION RISKS

### Near-Term & Medium-Term Catalysts (Dated)
1. **Q3 FY2027 Earnings Release (Early December 2026 — Imminent):** Confirmation of `~14%` cRPO growth, crossing `$4.0 billion` combined AI & Data ARR, and final settlement of the `$25.0 billion` ASR (~23M incremental shares retired).
2. **FY2027 Full-Year Results & Initial FY2028 Guidance (Late February / Early March 2027):** First post-Informatica organic growth baseline and explicit Agentforce consumption mix disclosure.
3. **Braze Shareholder Vote & Regulatory Clearance (H1 Calendar 2027 / FY2028 Close):** Clear integration roadmap for revitalizing Marketing & Commerce growth above mid-single digits.
4. **Organic Deleveraging Milestones (FY2028–FY2029):** Accumulation of `$24B+` cash ahead of `$6.0 billion` March–July 2028 Senior Note maturities eliminates post-ASR leverage overhang.

### Key Downside Risks to Target Price
- **Seat Deflation > AI Consumption:** A slowdown in cRPO growth below `10%` or flat/declining Sales & Service Cloud net retention would push the stock toward our `$159` Bear Case (`-20%`).
- **Higher Discount Rates:** Each `+50 bps` increase in WACC reduces DCF Perpetuity value by `~$20.65/share` (`-$10.33/share` on the 50%-weighted blended target).
- **Private AI Portfolio Mark-Downs:** A `25%–50%` write-down across Salesforce Ventures' `$11.3 billion` portfolio trims equity value by `$3.40–$6.80/share`.
- **M&A Integration Friction:** Margin slippage below `33%` Non-GAAP / `19%` GAAP operating margin during Informatica and Braze integrations would compress trading multiples toward `10x–11x` EBITDA.
