# Universal Music Group N.V. (Euronext Amsterdam: UMG.AS) — Valuation Analysis & Price Target

> **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**
> **Analyst:** [ANALYST NAME — REVIEW REQUIRED]
> **Report Date:** November 30, 2026 | **Valuation Date (Market Close):** November 27, 2026
> **Currency:** Euros (€ / EUR millions, except per-share data) | **Accounting Basis:** IFRS (Primary) with Explicit Non-IFRS Adjusted Reconciliations
> **Model Reference:** `research/companies/UMG.AS/models/UMG.AS_Financial_Model_2026-11-30.xlsx`

---

## 1. Executive Valuation Summary & Headline Recommendation

We initiate coverage on **Universal Music Group N.V. (`Euronext Amsterdam: UMG.AS`)** with a **BUY** rating and a **12-Month Target Price of €25.00** (raw blended value **€24.83**, rounded to the nearest €0.50), representing **+43.3% price upside** (+46.3% total return including the €0.52/share annual cash dividend, or 3.0% yield) from the November 27, 2026 closing price of **€17.44**.

UMG.AS shares have declined `-20.8%` over the past twelve months (underperforming the AEX by `-37.5 pp` and Warner Music Group by `-35.5 pp`), compressing the stock to **11.1x FY2027E Core Operating EV / IFRS EBITDA** (and **10.4x FY2027E Core Operating EV / Adjusted EBITDA**) once UMG's **€2,517M** net after-tax non-operating equity portfolio (Spotify, Tencent Music, Vevo, Chord, NTWRK) is properly stripped from enterprise value. We believe the market is mispricing three temporary 2026 headwinds—(i) the initial margin drag from consolidating Downtown Music Holdings (€720M cash outlay closed February 2026), (ii) the non-cash H1 2026 mark-to-market write-down on Spotify equity and elevated share repurchase leverage (Net Financial Debt/Adj. EBITDA peaking temporarily at ~1.4x–1.5x in H1 2026 before moderating to 1.05x by FY2026E), and (iii) governance overhang following the May 2026 rejection of Pershing Square's SPARC proposal and the August 2026 U.S. listing withdrawal—as permanent structural impairment. In reality, UMG's core subscription streaming engine accelerated to `+9.0%` constant-currency growth in Q3 2026, multi-year "Streaming 2.0" wholesale pricing and Superfan tier agreements are locked in across Spotify, Amazon Music, and Apple Music, and €250M+ of Strategic Organizational Redesign cost savings will expand IFRS Operating Profit margins by +490 bps from 15.2% in FY2026E to 20.1% in FY2030E.

### Headline Valuation & Capitalization Snapshot (As of November 27, 2026)

| Headline Metric | Value | Source / Derivation |
|---|---|---|
| **Investment Rating** | **BUY** | Standardized Scale: `BUY >= +15.0%`, `HOLD -10.0% to +15.0%`, `SELL <= -10.0%` |
| **Current Share Price (2026-11-27)** | **€17.44** | Yahoo Finance (`UMG.AS` Euronext Amsterdam close, 2026-11-27) |
| **12-Month Target Price** | **€25.00** | Blended DCF Perpetuity (50%) + DCF Exit (25%) + Trading Comps (25%); Raw **€24.83** |
| **Implied 12-Month Price Return** | **+43.3%** | `€25.00 / €17.44 - 1` (`+43.35%` exact; raw blended `+42.3%`) |
| **Implied 12-Month Total Return** | **+46.3%** | Includes €0.52/share annual dividend (`2.98%` cash yield at €17.44) |
| **52-Week Trading Range** | **€13.92 – €22.64** | Yahoo Finance (`UMG.AS` 52-week intraday range through 2026-11-27) |
| **Fully Diluted Shares (TSM)** | **1,813.2M** | Basic 1,798.2M (post-2026 €1B buybacks) + 15.0M unvested RSUs/PSUs + 0.0M ITM PSOs |
| **Diluted Market Capitalization** | **€31,622M** | `€17.44 × 1,813.2M` diluted shares |
| **Total Gross Financial Debt** | **€4,618M** | UMG H1 2026 Interim Report Note 9 p. 32 (June 30, 2026); ex-€938M IFRS 16 leases |
| **Less: Cash & Cash Equivalents** | **-€485M** | UMG H1 2026 Balance Sheet p. 20 (Net Financial Debt = €4,133M ex-derivatives) |
| **Plus: Preferred Stock & NCI** | **€22M** | UMG H1 2026 Balance Sheet p. 20 (Preferred €0M + NCI €22M) |
| **Less: Net Non-Operating Equity Investments** | **-€2,517M** | Listed Equities €2,295M + Affiliates €787M = €3,082M less Est. 25% DTL -€565M `[ASSUMPTION]` |
| **Core Operating Enterprise Value (EV)** | **€33,260M** | `€31,622M + €4,618M + €22M - €485M - €2,517M` |
| **Current Valuation Multiples (Core EV)** | **12.7x FY26E / 11.1x FY27E IFRS EBITDA** | `10.4x FY27E Adj. EBITDA` \| `2.3x FY27E Revenue` \| `15.0x FY27E Adj. P/E` |
| **EUR/USD Spot FX Rate** | **1.0972** | Yahoo Finance (`EURUSD=X` close, 2026-11-27); `USD/JPY = 159.28` |
| **Discount Rate (EUR WACC)** | **7.60%** | Gross-debt WACC (`Rf = 3.27%`, `Beta = 0.95`, `ERP = 5.25%`, `Kd_at = 3.08%`) |
| **Terminal Growth (`g`) / Exit Multiple** | **2.50% / 14.5x** | Base Case perpetuity `g` (Bear 2.00%, Bull 3.00%); FY30E IFRS EBITDA Exit Multiple |

---

## 2. Accounting Basis, Capitalization & Non-Operating Portfolio Bridge

Accurate valuation of Universal Music Group requires four institutional accounting adjustments that are frequently mis-specified in consensus screening tools:

1. **Strict Expensing of Stock-Based Compensation (SBC):** UMG incurred €561M of equity-settled SBC in FY2023A (post-IPO executive grants), stepping down to €329M in FY2024A and €227M in FY2025A, and normalizing to ~1.3%–1.6% of revenue (€213M–€225M/year) over FY2026E–FY2030E. While UMG reports Non-IFRS *Adjusted EBITDA* adding back SBC (€2,810M / 22.5% margin in FY2025A), **our DCF Unlevered Free Cash Flow (UFCF) and IFRS EBITDA explicitly keep SBC fully expensed as a real economic cost of talent retention**. Both IFRS EBITDA (SBC expensed) and Adjusted EBITDA (Non-IFRS) are reconciled line-by-line throughout the model and this report.
2. **Organic Free Cash Flow vs. Discretionary Catalogue M&A:** UMG's reported Free Cash Flow before Financing (€1,381M in FY2025A) deducts both maintenance/organic CapEx (€195M) and discretionary catalogue M&A (€345M in FY2025A, plus €720M for Downtown Music in H1 2026). Because catalogue acquisitions are inorganic capital deployment that generate incremental revenue streams beyond our organic forecast, our DCF values UMG's **organic UFCF before catalogue M&A**, while explicitly deducting ongoing **net recoupable royalty advances** (-€320M in FY2026E moderating to -€210M by FY2030E as streaming scale accelerates advance recoupment) and organic CapEx (-1.4% to -1.8% of revenue).
3. **IFRS 16 Lease Treatment (Zero Double-Counting):** As of June 30, 2026, UMG carried €938M of IFRS 16 lease liabilities on its balance sheet alongside €4,618M of financial debt (bonds, term loans, and commercial paper). Rather than adding €938M to gross debt while also deducting lease costs in cash flow, we **exclude €938M of IFRS 16 leases from Gross Financial Debt** and **explicitly deduct cash IFRS 16 lease principal repayments (-€75M to -€85M/year)** inside DCF UFCF, preserving complete capital-structure consistency.
4. **Itemized Non-Operating Equity Portfolio (€2,517M Net After-Tax):** UMG holds passive minority stakes in major streaming platforms and music-adjacent ventures whose mark-to-market revaluations swing GAAP/IFRS Net Income wildly (e.g., +€1,114M revaluation gain in FY2024A vs. -€684M revaluation loss in H1 2026A) but generate zero operating EBIT or UFCF. Per H1 2026 Interim Report Note 10 (p. 34) and Balance Sheet (p. 20), we itemize these assets explicitly in the EV-to-Equity bridge:

| Non-Operating Equity Asset | Carrying / Fair Value (€M) | Ownership / Source (H1 2026 Interim Report, June 30, 2026) |
|---|---:|---|
| **Spotify Technology S.A. (`NYSE: SPOT`)** | €2,199 | 5,487k shares (~2.7% stake; H1 2026 Note 10 p. 34) |
| **Tencent Music Entertainment (`NYSE: TME`)** | €89 | 12,246k ADSs (H1 2026 Note 10 p. 34) |
| **Other Listed Equity Investments** | €7 | Minor listed music-tech holdings (H1 2026 Note 10 p. 34) |
| **Investments Accounted for Using Equity Method** | €787 | Vevo (49.2%), Chord Music Partners (25.5%), NTWRK (34.1%), Excel (BS p. 20) |
| **Gross Non-Operating Equity Portfolio** | **€3,082** | Excluded completely from Operating EBIT and DCF UFCF |
| **Less: Estimated Deferred Tax Liability (25.0%)** | **-€565** | `[ASSUMPTION]` 25.0% tax on €2,259M cumulative unrealized listed gains (Note 10 p. 34) |
| **Net Non-Operating Equity Investments (After-Tax)** | **€2,517** | Added back in EV-to-Equity bridge (`€1.39/diluted share`) |

### Treasury Stock Method (TSM) Diluted Share Count Build

| Share Count Component | Shares (M) | Source / Notes |
|---|---:|---|
| Basic Shares Outstanding (Post-2026 €1B Buybacks) | 1,798.2 | Yahoo Finance (2026-11-27) & H1 2026 Interim Dividend (€432M / €0.24 = 1,800M) |
| Plus: Unvested RSUs & PSUs (€0 Strike — 100% Dilutive) | 15.0 | UMG H1 2026 Interim Report p. 13 (`Potential dilutive effects related to SBC`) |
| Plus: ITM Performance Stock Options (`9.235M @ €20.61 WAEP`) | 0.0 | UMG FY2025 AR Note 24 p. 241 — out-of-the-money at €17.44 (`0.0M` TSM dilution) |
| **Fully Diluted Shares Outstanding (TSM)** | **1,813.2** | Used uniformly across Market Cap, DCF per-share, and Comps per-share |

---

## 3. Cost of Capital (EUR WACC Build)

Because UMG trades in Euros on Euronext Amsterdam, reports IFRS financials in Euros, and funds its balance sheet predominantly through Euro-denominated EMTN Eurobonds (EUR 750M 3.00% due 2027, EUR 750M 3.75% due 2032, EUR 750M 4.00% due 2031, EUR 500M 3.25% due 2033, EUR 500M 3.875% due 2035), we construct a **Euro-denominated gross-capitalization WACC of 7.60%**.

| WACC Component | Symbol | Value | Derivation & Source |
|---|---|---:|---|
| **Risk-Free Rate (German 10Y Bund Yield)** | `Rf` | **3.27%** | Eurozone benchmark 10Y Bund yield (November 27, 2026; within EUR sovereign range) |
| **Equity Beta (Adjusted / Fundamental)** | `Beta` | **0.95** | Blended: Raw 2Y `UMG.AS` beta `0.76` (yfinance) adjusted toward music-IP peer mean (`WMG 1.32`, `SONY 0.84`, `SIRI 0.99`) |
| **Eurozone / Global Equity Risk Premium** | `ERP` | **5.25%** | Damodaran / institutional European large-cap ERP `[ASSUMPTION]` |
| **Cost of Equity (`Rf + Beta × ERP`)** | **`Ke`** | **8.26%** | `3.27% + (0.95 × 5.25%) = 8.2575%` |
| **Pre-Tax Cost of EUR Debt** | `Kd_pre` | **4.15%** | BBB (S&P, Nov 2026) / Baa1 (Moody's) Eurobond yield (~88 bps over 10Y Bund; EMTN coupons 3.00%–4.00%) |
| **Long-Term Effective Corporate Tax Rate** | `Tax` | **25.8%** | Dutch statutory CIT rate (`25.8%`; UMG normalized effective tax rate ~25.5%–25.8%) |
| **After-Tax Cost of Debt (`Kd_pre × (1 - Tax)`)** | **`Kd_at`** | **3.08%** | `4.15% × (1 - 25.8%) = 3.0793%` |
| **Market Value of Equity (Diluted)** | `E` | €31,622.2M | `€17.44 × 1,813.2M` diluted shares |
| **Total Gross Financial Debt (ex-Leases)** | `D` | €4,618.0M | H1 2026 Borrowings at Amortized Cost (gross debt weight per institutional convention) |
| **Preferred Stock** | `P` | €0.0M | H1 2026 Balance Sheet |
| **Total Gross Capitalization (`E + D + P`)** | `V` | €36,240.2M | `100.00%` sum check |
| **Equity Weight (`E / V`)** | `We` | **87.26%** | `€31,622.2M / €36,240.2M` |
| **Gross Debt Weight (`D / V`)** | `Wd` | **12.74%** | `€4,618.0M / €36,240.2M` |
| **Weighted Average Cost of Capital (EUR)** | **`WACC`** | **7.60%** | `(87.26% × 8.26%) + (12.74% × 3.08%) = 7.5978%` |

---

## 4. Discounted Cash Flow (DCF) Valuation — Primary Method (75% Total Weight)

### 4.1 Explicit 5-Year Operating & UFCF Forecast (Base Case, FY2026E–FY2030E)

Our Base Case projects a **6.1% 5-year consolidated revenue CAGR** (FY2025A €12,507M to FY2030E €16,838M), anchored on **8.9% 5-year Recorded Music Subscription Streaming CAGR** (€4,884M to €7,474M) and **6.2% Music Publishing CAGR** (€2,260M to €3,054M). FY2026E revenue (€13,461M, `+7.6%` YoY) is tightly calibrated to reported 9M 2026 actuals (€9,588M, `+7.4%` YoY including €484M of Downtown Music distribution/services revenue). As Downtown's lower-margin initial revenue dilutes FY2026E Adjusted EBITDA margins by -120 bps to 21.3% (IFRS Operating Profit 15.2%), Phase 2 of UMG's Strategic Organizational Redesign (€250M+ run-rate savings by FY2027E) and high-margin Streaming 2.0 wholesale pricing drive **+490 bps of IFRS Operating Margin expansion** to **20.1%** (Adjusted EBITDA margin **24.9%**) by FY2030E.

| Unlevered Free Cash Flow Build (€M, Base Case) | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 5Y Total |
|---|---:|---:|---:|---:|---:|---:|
| **Consolidated Revenue** | **13,461.3** | **14,346.9** | **15,210.8** | **16,038.6** | **16,838.3** | **75,895.9** |
| *YoY Revenue Growth (%)* | *+7.6%* | *+6.6%* | *+6.0%* | *+5.4%* | *+5.0%* | *6.1% CAGR* |
| **IFRS Operating Profit (EBIT — SBC Expensed)** | **2,051.5** | **2,412.0** | **2,774.1** | **3,102.5** | **3,390.4** | **13,730.4** |
| *IFRS Operating Margin (%)* | *15.2%* | *16.8%* | *18.2%* | *19.3%* | *20.1%* | *+490 bps* |
| Less: Cash Operating Taxes (25.5% Effective Rate) | (523.1) | (615.1) | (707.4) | (791.1) | (864.6) | (3,501.3) |
| **Net Operating Profit After Tax (NOPAT)** | **1,528.4** | **1,796.9** | **2,066.7** | **2,311.3** | **2,525.9** | **10,229.2** |
| Plus: Total Depreciation & Amortisation (incl. ROU) | 525.0 | 545.0 | 555.0 | 565.0 | 575.0 | 2,765.0 |
| Less: Organic Capital Expenditures (PP&E & Software) | (242.3) | (229.6) | (228.2) | (224.5) | (235.7) | (1,160.3) |
| Less: Net Recoupable Royalty Advances Outflow | (320.0) | (260.0) | (240.0) | (225.0) | (210.0) | (1,255.0) |
| Plus / (Less): Operational Net Working Capital Change | 302.5 | 240.9 | 235.0 | 225.2 | 217.5 | 1,221.0 |
| Less: IFRS 16 Lease Principal Repayments | (75.0) | (77.0) | (80.0) | (83.0) | (85.0) | (400.0) |
| **Unlevered Free Cash Flow (UFCF — SBC Expensed)** | **1,718.5** | **2,016.3** | **2,308.5** | **2,568.9** | **2,787.7** | **11,399.9** |
| *Memo: IFRS EBITDA (SBC Strictly Expensed)* | *2,629.0* | *2,985.0* | *3,343.1* | *3,674.5* | *3,965.4* | *16,596.9* |
| *Memo: Adjusted EBITDA (Non-IFRS, ex-SBC)* | *2,866.9* | *3,212.2* | *3,562.0* | *3,902.0* | *4,184.3* | *17,727.4* |
| *Discount Period (EOY Convention: `t = 1.0 .. 5.0`)* | *1.0* | *2.0* | *3.0* | *4.0* | *5.0* | *EOY* |
| *Discount Factor (`1 / (1 + 7.60%)^t`)* | *0.9294x* | *0.8638x* | *0.8028x* | *0.7461x* | *0.6934x* | *WACC 7.60%* |
| **Present Value of Explicit UFCFs (€M)** | **1,597.2** | **1,741.6** | **1,853.2** | **1,916.7** | **1,933.0** | **9,041.6** |

### 4.2 Terminal Value, Enterprise-to-Equity Bridge & TV Concentration Diagnostic

We value UMG under both **Perpetuity Growth (`g = 2.50%`, 50% total target-price weight)** and **Exit EV / IFRS EBITDA Multiple (`14.5x` FY2030E IFRS EBITDA, 25% total target-price weight)**, applying strict End-of-Year (EOY) discounting at `t = 5.0` (`DF = 0.6934x`).

| Valuation Bridge (€M, except per-share) | Perpetuity Growth (Primary, 50% Wt.) | Exit Multiple (Cross-Check, 25% Wt.) | Notes / Derivation |
|---|---:|---:|---|
| PV of Explicit 5-Year UFCFs (FY26E–FY30E) | €9,041.6 | €9,041.6 | Sum of discounted organic UFCFs (SBC expensed) |
| Undiscounted Terminal Value (FY2030E) | €56,052.1 | €57,499.0 | Perp: `€2,787.7 × 1.025 / (7.60% - 2.50%)`; Exit: `€3,965.4 × 14.5x` |
| **Present Value of Terminal Value (EOY `t = 5.0`)** | **€38,866.7** | **€39,870.0** | Discounted at `1 / (1.0760)^5 = 0.6934x` |
| **Implied Core Operating Enterprise Value (EV)** | **€47,908.3** | **€48,911.5** | `PV Explicit UFCFs + PV Terminal Value` |
| *Diagnostic: Terminal Value as % of Implied EV* | *81.1%* | *81.5%* | *Disclosed below (long-duration music copyright IP)* |
| *Diagnostic: Implied Terminal EV / FY30E IFRS EBITDA* | *14.1x* | *14.5x* | *Consistent with global music IP scarcity value* |
| Less: Total Gross Financial Debt (ex-Leases) | (4,618.0) | (4,618.0) | H1 2026 Borrowings at Amortized Cost |
| Less: Preferred Stock & Non-Controlling Interests | (22.0) | (22.0) | Preferred €0M + NCI €22M |
| Plus: Cash & Cash Equivalents | +485.0 | +485.0 | H1 2026 Cash & Cash Equivalents |
| Plus: Net Non-Operating Equity Investments (After-Tax) | +2,517.0 | +2,517.0 | Spotify + TME + Affiliates (€3,082M) less DTL (-€565M) |
| **Implied Equity Value (€M)** | **€46,270.3** | **€47,273.5** | `Core EV - Gross Debt - NCI + Cash + Net Non-Op Inv.` |
| Diluted Shares Outstanding (TSM, Millions) | 1,813.2 | 1,813.2 | Basic 1,798.2M + RSUs/PSUs 15.0M + ITM PSOs 0.0M |
| **Implied Share Price (€ / Diluted Share)** | **€25.52** | **€26.07** | **Perpetuity €25.52** \| **Exit Multiple €26.07** |
| **Implied Upside vs. Current Price (€17.44)** | **+46.3%** | **+49.5%** | Both DCF methods signal substantial undervaluation |

> **Terminal Value Concentration Diagnostic Disclosure:** Terminal value represents **81.1%** of Implied Core Operating EV under our Perpetuity Growth method (and **81.5%** under Exit Multiple), above the 50%–70% diagnostic guideline typical of shorter-cycle industrials. Rather than artificially inflating WACC or depressing terminal `g` below long-run Eurozone/global nominal GDP (~2.5%) to compress TV%, we retain economically grounded inputs (`WACC = 7.60%`, `g = 2.50%`) because **UMG's recorded music and publishing copyrights carry 70-to-95+ year statutory protection** and evergreen catalog streams represent >65% of Recorded Music revenue—making UMG an ultra-long-duration IP annuity by design. Crucially, our Perpetuity Terminal Value implies a conservative **14.1x FY2030E IFRS EBITDA exit multiple** (well below Spotify at 39.6x, Live Nation at 21.8x, and Netflix at 16.3x) and aligns within 2.1% of our independent Exit Multiple DCF (€26.07) and within 15% of our Trading Comps Base Case (€22.19).

### 4.3 Live 5×5 DCF Sensitivity Analyses

#### Table 4A: Implied Share Price (€) — EUR WACC vs. Terminal Growth Rate (`g`)

| WACC \ Terminal `g` | 2.00% | 2.25% | **2.50% (Base)** | 2.75% | 3.00% |
|---|---:|---:|---:|---:|---:|
| **6.60%** (-100 bps) | €29.01 | €30.50 | €32.17 | €34.06 | €36.21 |
| **7.10%** (-50 bps) | €25.99 | €27.17 | €28.48 | **€29.94** | €31.58 |
| **7.60% (Base)** | €23.51 | €24.47 | **€25.52** | €26.68 | €27.97 |
| **8.10%** (+50 bps) | €21.44 | **€22.23** | €23.09 | €24.03 | €25.06 |
| **8.60%** (+100 bps) | €19.68 | €20.34 | €21.05 | €21.83 | €22.67 |

*Key Insight:* Even at the most punitive corner of the 5×5 grid (`WACC = 8.60%`, `g = 2.00%`), UMG's implied intrinsic value is **€19.68/share (+12.8% above the €17.44 market price)**, confirming an unusually wide margin of safety at current levels. The Football Field sensitivity band (`±50 bps WACC / ±25 bps g`) spans **€22.23 – €29.94**.

#### Table 4B: Implied Share Price (€) — EUR WACC vs. Exit EV / FY30E IFRS EBITDA Multiple

| WACC \ Exit Multiple | 12.5x | 13.5x | **14.5x (Base)** | 15.5x | 16.5x |
|---|---:|---:|---:|---:|---:|
| **6.60%** (-100 bps) | €24.09 | €25.68 | €27.27 | €28.86 | €30.45 |
| **7.10%** (-50 bps) | €23.56 | €25.11 | €26.66 | **€28.21** | €29.77 |
| **7.60% (Base)** | €23.04 | €24.56 | **€26.07** | €27.59 | €29.10 |
| **8.10%** (+50 bps) | €22.53 | **€24.02** | €25.50 | €26.98 | €28.46 |
| **8.60%** (+100 bps) | €22.04 | €23.49 | €24.94 | €26.39 | €27.83 |

---

## 5. Comparable Company Analysis (25% Weight)

To cross-check intrinsic value against public-market pricing, we benchmark UMG against **eight global music, streaming, and entertainment IP peers** across pure-play recorded/publishing music (`WMG`), music distribution/live ecosystems (`SPOT`, `LYV`, `SIRI`), and scaled multi-format content IP conglomerates (`SONY`, `NFLX`, `DIS`, `RBLX`). All peer financials are converted strictly into **EUR Millions** at live November 27, 2026 spot FX (`EUR/USD = 1.0972`, `USD/JPY = 159.28`, `EUR/JPY = 174.76`) to eliminate cross-currency distortion (specifically correcting `SONY`'s JPY-denominated financials and `SPOT`'s EUR reporting currency vs. USD listing).

### 5.1 Peer Operating Benchmarks & LTM Valuation Multiples (EUR Millions, As of 2026-11-27)

| Company | Ticker | Market Cap (€M) | Net Debt / (Cash) (€M) | Enterprise Value (€M) | LTM Rev. (€M) | Rev. Growth | Gross Margin | LTM EBITDA (€M) | EBITDA Margin | EV / Rev. (LTM) | EV / EBITDA (LTM) |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Warner Music Group | `WMG` | 15,533 | 3,937 | 19,470 | 6,778 | +7.1% | 46.3% | 1,554 | 22.9% | 2.9x | 12.5x |
| Spotify Technology | `SPOT` | 116,208 | (6,631) | 109,577 | 18,810 | +16.3% | 33.1% | 2,767 | 14.7% | 5.8x | 39.6x |
| Sony Group Corp. | `SONY` | 148,575 | 444 | 149,018 | 74,486 | +10.3% | 33.4% | 13,163 | 17.7% | 2.0x | 11.3x |
| Live Nation Ent. | `LYV` | 39,180 | 3,325 | 42,505 | 25,409 | +18.9% | 25.4% | 1,951 | 7.7% | 1.7x | 21.8x |
| Netflix, Inc. | `NFLX` | 228,034 | 8,482 | 236,516 | 45,329 | +11.8% | 50.7% | 14,543 | 32.1% | 5.2x | 16.3x |
| The Walt Disney Co. | `DIS` | 198,077 | 37,557 | 235,633 | 93,277 | +15.5% | 38.0% | 20,560 | 22.0% | 2.5x | 11.5x |
| Roblox Corp. | `RBLX` | 37,430 | (1,172) | 36,257 | 5,375 | +15.6% | 27.3% | (701) | -13.0% | 6.7x | NM |
| SiriusXM Holdings | `SIRI` | 10,123 | 8,473 | 18,597 | 7,835 | -0.3% | 47.5% | 2,315 | 29.5% | 2.4x | 8.0x |
| **Maximum** | — | — | — | — | — | **+18.9%** | **50.7%** | — | **32.1%** | **6.7x** | **39.6x** |
| **75th Percentile** | — | — | — | — | — | **+15.8%** | **46.6%** | — | **24.6%** | **5.4x** | **19.0x** |
| **Median (Benchmark)** | — | — | — | — | — | **+13.7%** | **35.7%** | — | **19.9%** | **2.7x** | **12.5x** |
| **25th Percentile** | — | — | — | — | — | **+9.5%** | **31.7%** | — | **13.0%** | **2.3x** | **11.4x** |
| **Minimum** | — | — | — | — | — | **-0.3%** | **25.4%** | — | **-13.0%** | **1.7x** | **8.0x** |
| **UMG.AS (FY26E IFRS)** | **`UMG.AS`** | **31,622** | **1,638*** | **33,260** | **13,461** | **+7.6%** | **41.6%** | **2,629** | **19.5%** | **2.5x** | **12.7x** |
| **UMG.AS (FY27E IFRS)** | **`UMG.AS`** | **31,622** | **1,638*** | **33,260** | **14,347** | **+6.6%** | **42.3%** | **2,985** | **20.8%** | **2.3x** | **11.1x** |
| **UMG.AS (FY27E Adj.)** | **`UMG.AS`** | **31,622** | **1,638*** | **33,260** | **14,347** | **+6.6%** | **42.3%** | **3,212** | **22.4%** | **2.3x** | **10.4x** |

*\*Note: UMG Net Bridge of €1,638M equals Net Financial Debt (€4,133M) + NCI (€22M) less Net After-Tax Non-Operating Equity Portfolio (€2,517M). Source: Yahoo Finance (`yfinance`) live market data as of 2026-11-27; UMG estimates from `UMG.AS_Financial_Model_2026-11-30.xlsx`.*

### 5.2 Trading Comps Valuation Derivation (Applied to FY2027E IFRS EBITDA = €2,985.0M)

UMG currently trades at **11.1x FY2027E Core Operating EV / IFRS EBITDA** — a **-11% discount** to direct competitor Warner Music Group (`12.5x` LTM despite UMG's ~2x scale advantage, #1 ~32% global recorded share vs. WMG's ~15%, superior UMPG publishing moat, and ~€2.5B liquid equity cushion) and a **-72% discount** to Spotify (`39.6x` LTM), whose subscriber economics depend structurally on UMG's repertoire. We apply three disciplined multiple tiers to FY2027E IFRS EBITDA (€2,985.0M):

| Comps Tier | Applied Multiple | Implied Core EV (€M) | Less: Net Debt & NCI (€M) | Plus: Net Non-Op Inv. (€M) | Implied Equity Value (€M) | Implied Share Price (€) | Upside vs. €17.44 |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Low (Peer 25th Percentile)** | **11.4x** | €34,003 | (€4,155) | +€2,517 | €32,365 | **€17.85** | +2.4% |
| **Base (Peer Median + 1.5x #1 IP Premium)** | **14.0x** | €41,877 | (€4,155) | +€2,517 | €40,239 | **€22.19** | +27.3% |
| **High (Peer 75th Pct, Capped at 17.0x)** | **17.0x** | €50,745 | (€4,155) | +€2,517 | €49,107 | **€27.08** | +55.3% |

---

## 6. Valuation Reconciliation, Football Field & Scenario Cross-Check

### 6.1 Blended 12-Month Target Price Derivation

We weight our intrinsic DCF valuation at **75%** (50% Perpetuity Growth + 25% Exit Multiple) to properly capture UMG's multi-decade IP annuity duration and margin expansion trajectory, and Trading Comparables at **25%** to anchor near-term public-market re-rating discipline. We also include the **May 2026 Pershing Square SPARC takeover proposal** (formally rejected by UMG's Board as materially undervaluing the company) at **0% weight** as a real-world strategic floor cross-check (€19.50–€25.00).

| Valuation Methodology | Weight | Low (€) | Base (€) | High (€) | Weighted Base (€) | Implied Upside (Base) |
|---|---:|---:|---:|---:|---:|---:|
| **DCF — Perpetuity Growth (`7.60% WACC, 2.50% g`)** | **50%** | €22.23 | **€25.52** | €29.94 | €12.76 | +46.3% |
| **DCF — Exit Multiple (`14.5x FY30E IFRS EBITDA`)** | **25%** | €24.02 | **€26.07** | €28.21 | €6.52 | +49.5% |
| **Trading Comps (`FY27E IFRS EBITDA Multiples`)** | **25%** | €17.85 | **€22.19** | €27.08 | €5.55 | +27.3% |
| *Precedent M&A / Takeover Cross-Check (Pershing SPARC)* | *0%* | *€19.50* | *€22.00* | *€25.00* | *€0.00* | *+26.1%* |
| **Blended Raw 12-Month Target Price** | **100%** | **€21.58** | **€24.83** | **€28.80** | **€24.83** | **+42.3%** |
| **Headline 12-Month Target Price (Rounded to €0.50)** | — | — | **€25.00** | — | — | **+43.3% (+46.3% Total)** |

### 6.2 Bear / Base / Bull Scenario Cross-Check (Probability-Weighted)

To stress-test asymmetry around Streaming 2.0 pricing power, Generative AI copyright economics, and margin realization, we model three fully linked end-to-end 3-statement scenarios (`Case = 1/2/3` in `UMG.AS_Financial_Model_2026-11-30.xlsx`):

| Scenario | Prob. | 5Y Rev. CAGR | FY30E Adj. EBITDA Margin | Terminal `g` | DCF Perpetuity (€) | Implied Return | Weighted Value (€) | Core Fundamental Drivers |
|---|---:|---:|---:|---:|---:|---:|---:|---|
| **Bear Case (`Case = 1`)** | 20% | 3.4% | 21.9% | 2.00% | **€15.47** | -11.3% | €3.09 | Streaming 2.0 ARPU stalls; unmonetized AI track dilution erodes DSP royalty pool share; slower OpEx leverage; FY30E Rev €14.8B. |
| **Base Case (`Case = 2`)** | 60% | 6.1% | 24.9% | 2.50% | **€25.52** | +46.3% | €15.31 | 8–10% near-term sub streaming growth; €250M+ cost redesign; clean Downtown integration; modest AI licensing upside; FY30E Rev €16.8B. |
| **Bull Case (`Case = 3`)** | 20% | 8.1% | 27.2% | 3.00% | **€35.52** | +103.7% | €7.10 | Rapid Superfan tier adoption across 15%+ of DSP subscribers; scaled commercial AI licensing royalties; strong operating leverage; FY30E Rev €18.4B. |
| **Probability-Weighted EV** | **100%** | — | — | — | — | **+46.3%** | **€25.51** | **Strongly corroborates €25.00 Target Price (~3.4:1 Bull/Bear skew)** |

The risk/reward profile is highly asymmetric: **Bull upside (+€18.08/sh, +103.7%) exceeds Bear downside (-€1.97/sh, -11.3%) by more than 9-to-1**, largely because €17.44 already prices in near-Bear-case operating performance while assigning minimal value to UMG's €2.5B net equity portfolio and €0.52 annual dividend.

---

## 7. Key Catalysts & Valuation Risks

### Upcoming Catalysts (Next 12–18 Months)
1. **FY2026 Full-Year Results & FY2027 Outlook (March 2027):** First full-year demonstration of consolidated Downtown Music margins, clean Q4 holiday streaming acceleration, and €250M+ Strategic Organizational Redesign run-rate realization.
2. **Spotify / Apple Music / Amazon "Superfan" Tier Commercial Rollout (H1–H2 2027):** Initial paid super-premium tier ARPU uplift ($5–$6/month add-on) flowing directly into Recorded Music Subscription Streaming revenue under UMG's Streaming 2.0 wholesale contracts.
3. **Commercial Generative AI Licensing Settlements & Recurring Royalty Disclosures (2027):** Conversion of legal framework partnerships (Udio, Suno, Klay, Stability AI, YouTube Dream Track) into recurring per-stream/training license royalties in Music Publishing and Recorded Music License & Other.
4. **Capital Allocation Clarity — Deleveraging vs. Share Repurchases / Spotify Stake Monetization (H1 2027):** Management confirmation of Net Debt/Adj. EBITDA returning toward ~1.0x by year-end 2026, potential opportunistic buyback authorization, or partial monetization of the €2.2B Spotify stake.
5. **Bolloré / Vivendi / Tencent Ownership & Liquidity Developments (2027):** Any secondary placement expanding Euronext free float (currently ~43.7%) or governance simplification following the 2026 Pershing Square exit.

### Key Risks to Target Price
- **DSP Pricing & Wholesale Share Pushback:** Slower consumer acceptance of DSP subscription price hikes or Superfan tiers, or DSP attempts to steer listening toward lower-royalty non-music audio (podcasts, audiobooks) and functional AI background tracks.
- **Generative AI Copyright & Royalty Pool Dilution:** Adverse judicial rulings on AI training "fair use" in the U.S./EU, or flooding of DSP libraries with synthetic AI tracks diluting human-artist pro-rata payouts faster than artist-centric royalty models filter them.
- **Downtown Music Margin Dilution & Integration Risk:** Slower-than-planned margin synergy realization from Downtown's lower-margin distribution/services revenue mix, keeping consolidated Adjusted EBITDA margins near ~21% longer than modeled.
- **Concentrated Shareholder Governance & U.S. Listing Overhang:** Bolloré (~18.4%), Vivendi (~12.4%), and Tencent (~11.5%) control ~42.3% of equity, while the August 2026 U.S. listing withdrawal limits passive U.S. index inflows (`S&P 500` / `Russell`).
- **EUR/USD Currency Volatility & Spotify Equity Mark-to-Market Swings:** With ~50% of revenue generated in North America (USD), sustained Euro appreciation against the U.S. dollar creates translation headwinds to reported EUR revenue and EBITDA, while Spotify share price swings affect IFRS Net Income and non-operating NAV.

---

*Draft prepared solely for internal analyst review. All historical figures are sourced from UMG audited FY2023–FY2025 Annual Reports, H1 2026 Interim Report, and Q3/9M 2026 Financial Release; market data sourced from Yahoo Finance (`yfinance`) as of November 27, 2026.*
