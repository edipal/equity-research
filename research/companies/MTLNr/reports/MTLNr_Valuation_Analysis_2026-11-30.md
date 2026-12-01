# Metlen Energy & Metals PLC (`LSE: MTLN.L` / `ASE: MTLN.AT` / Watchlist: `MTLNr`) — Valuation Analysis & 12-Month Price Target

> **DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**
> **Analyst:** `[ANALYST NAME — REVIEW REQUIRED]` | **Date:** November 30, 2026 | **Market Anchor:** November 30, 2026 LSE Close (`MTLN.L`: `€42.16`; prior close Nov 27, 2026: `€41.30`)
> **Rating:** **Buy** | **Current Price:** **€42.16** | **12-Month Target Price:** **€57.00** (**+35.2%** implied return)
> **Reporting & Trading Currency:** Native EUR (`€` millions, audited IFRS; `MTLN.L` trades on the London Stock Exchange Main Market in EUR)
> **Model Source:** `research/companies/MTLNr/models/MTLNr_Financial_Model_2026-11-30.xlsx` (10 live-formula tabs, 1,537 formulas, 0 errors, `PASS` on `recalc_xlsx.py` & `validate_dcf.py`)

---

## 1. Executive Valuation Summary & Rating

We initiate coverage of **Metlen Energy & Metals PLC (`MTLN.L` / `MTLNr`)** with a **Buy** rating and a **12-Month Target Price of €57.00**, implying **+35.2% upside** from the November 30, 2026 London Stock Exchange closing price of **€42.16** (and **+37.6% total return** including our projected `€1.00–€1.36` ordinary dividend per share).

Our **€57.00** target price (rounded from blended unrounded fair value of **€56.71**) synthesizes three complementary, fully reconciled valuation methodologies—**Discounted Cash Flow (40% weight: €60.54)**, **Sum-of-the-Parts on FY2027E Normalized Segment EBITDA (35% weight: €53.47)**, and **9-Peer European Integrated Energy & Aluminum Trading Comparables (25% weight: €55.13)**—and is cross-checked by a **DCF Terminal Exit Multiple** model (**€64.07**, 0% weight to avoid double-counting DCF) and a **Probability-Weighted Bear/Base/Bull Scenario Framework** (**€55.55**, `+31.8%` expected return; skewed **2.4:1** Bull/Bear asymmetry).

| Headline Valuation & Market Metric | Value | Source / Methodology Note |
|---|---|---|
| **Standardized Investment Rating** | **Buy** | Scale: Buy ≥ +15% \| Hold −10% to +15% \| Sell ≤ −10% |
| **Current Share Price (`LSE: MTLN.L`)** | **€42.16** | LSE EUR close Nov 30, 2026 (`yfinance`; Nov 27 close: €41.30) |
| **12-Month Target Price** | **€57.00** | 40% DCF / 35% SOTP / 25% Comps (rounded to nearest €1) |
| **Implied 12-Month Price Return** | **+35.2%** | €57.00 / €42.16 − 1 (Excludes ~2.4%–3.2% ordinary dividend yield) |
| **52-Week Trading Range (`MTLN.L`)** | **€30.50 – €55.00** | Intraday range since Aug 4, 2025 LSE primary listing (`yfinance`) |
| **Fully Diluted Shares Outstanding (TSM)** | **142.549M** | 142.086M basic (`yfinance` Nov 26) + 0.113M Note 11 options + 0.350M VCA accrual `[ASSUMPTION]` |
| **Diluted Equity Market Capitalization** | **€6,009.9M** | €42.16 × 142.549M diluted shares |
| **Consolidated Gross Financial Debt** | **€5,213.1M** | H1 2026 BS (30 Jun 2026): €4,128.1M corporate + €1,085.0M non-recourse PF |
| **Less: Unrestricted Cash & Associates** | **(€2,613.2M)** | €2,591.9M unrestricted cash (excl. €9.1M restricted) + €21.3M associates/JVs |
| **Plus: Non-Controlling Interests (NCI)** | **€99.7M** | H1 2026 BS (primarily 35% minority in Korinthos Power S.A.) |
| **Consolidated Enterprise Value (EV)** | **€8,709.5M** | Mkt Cap + Gross Debt + Pref (€0) + NCI − Unrestricted Cash − Associates |
| **FY2026E / FY2027E EV / Group EBITDA** | **8.0x / 6.5x** | Base Case EBITDA €1,083.0M (FY26E) / €1,333.7M (FY27E) vs. 9.4x 9-peer median |
| **FY2026E / FY2027E Forward P/E (Diluted)** | **11.0x / 8.2x** | Base Case Diluted EPS €3.82 (FY26E) / €5.12 (FY27E) vs. 12.6x 9-peer median |
| **EUR Gross-Cap WACC / Terminal Growth (`g`)** | **8.33% / 2.25%** | Gross-cap weights (53.55% E / 46.45% D); Implied Exit EV/EBITDA = 6.81x |
| **Bear / Base / Bull Scenario Targets** | **€36.00 / €57.00 / €76.00** | Probability-weighted (25% / 55% / 20%) Expected Value = **€55.55** (+31.8%) |

### Why the Market Is Mispricing Metlen
At **€42.16** (`6.5x FY2027E EV/EBITDA` and `8.2x FY2027E P/E`), the market continues to penalize Metlen for its **FY2025 earnings trough (`€752.9M` Group EBITDA, −30% YoY)** caused by >€250M of legacy UK/Poland EPC contract losses and onerous provisions inside M Power Projects (Protos, Grudziądz, Drax) and elevated working-capital absorption during 2023–2025. Crucially, the primary H1 2026 and 9M 2026 filings demonstrate that the inflection is already underway:
1. **Earnings Inflection Confirmed:** H1 2026 Group EBITDA reached a first-half record of **€549.6M (+23% YoY)** and 9M 2026 revenue jumped **+21% YoY to €6,212M**, allowing management to reaffirm full-year FY2026 Group EBITDA guidance of **€1.00–€1.15B** (our Base Case sits prudently at **€1,083.0M** despite the Q3 2026 44-day H-Class CCGT turbine outage resolved October 12, 2026). Both legacy Protos and Grudziądz projects achieved First Fire in Q3 2026, with **€153.4M** of current onerous provisions already booked on the H1 2026 balance sheet to absorb handover completion.
2. **Cash Conversion & Balance-Sheet Inflection:** H1 2026 operating cash flow surged to **€734.9M** (LTM H1 2026 CFO **€1,169.4M**; Levered FCF **+€868.4M**), slashing reported Adjusted Net Debt by **−€728M** in six months to **€1,372M** and cutting Adjusted Net Leverage from **3.1x** to **1.7x** (1.60x on LTM EBITDA)—putting Metlen directly on track for an Investment Grade (`BBB-`) upgrade from its current `BB+ (Stable)` S&P/Fitch ratings.
3. **Unpriced High-Margin Growth Optionality:** Even after applying a conservative **~9% execution haircut** to management's April 2025 Capital Markets Day organic target (`€1.92–€2.08B` medium-term EBITDA; our Base Case models **€1,825.1M** in FY2030E), Metlen's embedded growth pillars—EU Strategic Project **Gallium production** (`50 tpa` starting H2 2027, 41% already contracted with US/Japanese offtakers at spot prices >3x CMD assumptions), the 6-factory **Volos Defence Metallurgy Hub**, **Protergia's** push toward 30% Greek retail share, and **METKA Group's €2B+ backlog** (under review for a value-unlocking Euronext Athens IPO)—are priced at a steep **30% EV/EBITDA discount** (`6.5x` vs. `9.4x` 9-peer median) and **35% P/E discount** (`8.2x` vs. `12.6x` median).

---

## 2. GAAP/IFRS vs. Non-GAAP APM Reconciliation & Modeling Integrity

Per institutional research-integrity standards, our financial model (`MTLNr_Financial_Model_2026-11-30.xlsx`) separates statutory **IFRS** earnings from Metlen's primary management **Alternative Performance Measure (Group EBITDA)** cleanly and consistently:
- **IFRS Operating Profit (EBIT)** is strictly statutory: equity-settled **Stock-Based Compensation (SBC)** (historically `€6.1M` in FY24A, `€15.6M` in FY25A, `€16.4M` LTM H1 26A; projected `~0.22%` of revenue or `€18M–€24M/yr` `[ASSUMPTION]`) is **strictly expensed** inside Administrative Expenses and is **NEVER added back** to EBIT, NOPAT, or DCF Unlevered Free Cash Flow (UFCF).
- **Group EBITDA (APM)** ties 0.00 to Metlen's audited IFRS Note 23 (IAR 2025) and Note 17 (H1 2026 Financial Report): `Group EBITDA = IFRS EBIT + PP&E Depreciation + Intangibles Amortisation + RoU Asset Depreciation (net of government grant amortisation)`.
- **Consolidated Gross Debt vs. Adjusted Net Debt:** Management highlights *Adjusted Net Debt* (`€1,372M` at H1 2026), which excludes `€1,085.0M` of non-recourse Asset Rotation project finance debt and associated project cash. While we track Adjusted Net Leverage (`1.60x` H1 26A -> `0.87x` FY30E) as the key Investment Grade credit catalyst, our **WACC capital structure** and **DCF/SOTP/Comps Enterprise-to-Equity Value Bridge** conservatively include **100% of Consolidated Gross Financial Debt (`€5,213.1M`)** and deduct **only Unrestricted Cash (`€2,591.9M`)** (excluding `€9.1M` restricted cash).
- **Organic CapEx vs. Asset Rotation Discipline:** We do **not** inflate recurring DCF UFCF with one-off debt-funded asset-rotation sales proceeds. All growth and maintenance capital expenditures (`6.5%` of revenue in FY26E–FY27E moderating gently to `6.2%` or `€667.1M` in FY30E `[ASSUMPTION]`) and steady-state working-capital absorption (`~22.8%` net operating working capital intensity stabilized across FY28E–FY30E, absorbing `-€103M` to `-€137M/yr` of cash) are fully charged against UFCF.

### Base Case Consolidated Financial Summary (FY2023A – FY2030E, €M)

| Line Item (€M except EPS/DPS/Margins) | FY2023A | FY2024A | FY2025A | LTM H1 26A | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | '25A–'30E CAGR |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| **Consolidated IFRS Revenue** | **5,491.7** | **5,683.0** | **7,107.0** | **7,486.3** | **8,280.7** | **8,952.4** | **9,709.0** | **10,309.9** | **10,760.4** | **+8.6%** |
| *YoY Revenue Growth (%)* | *-12.9%* | *+3.5%* | *+25.1%* | *+5.3%* | *+16.5%* | *+8.1%* | *+8.5%* | *+6.2%* | *+4.4%* | — |
| **Gross Profit (IFRS)** | **981.1** | **1,019.2** | **465.3** | **612.9** | **944.0** | **1,190.7** | **1,388.4** | **1,525.9** | **1,624.8** | **+28.4%** |
| *Gross Margin (%)* | *17.9%* | *17.9%* | *6.5%* | *8.2%* | *11.4%* | *13.3%* | *14.3%* | *14.8%* | *15.1%* | — |
| **Operating Profit — IFRS EBIT** | **900.2** | **917.3** | **562.7** | **641.0** | **852.9** | **1,083.2** | **1,271.9** | **1,412.5** | **1,506.5** | **+21.8%** |
| *IFRS EBIT Margin (%)* | *16.4%* | *16.1%* | *7.9%* | *8.6%* | *10.3%* | *12.1%* | *13.1%* | *13.7%* | *14.0%* | — |
| **Group EBITDA (APM)** | **1,013.6** | **1,080.1** | **752.9** | **857.2** | **1,083.0** | **1,333.7** | **1,544.2** | **1,707.7** | **1,825.1** | **+19.4%** |
| *Group EBITDA Margin (%)* | *18.5%* | *19.0%* | *10.6%* | *11.5%* | *13.1%* | *14.9%* | *15.9%* | *16.6%* | *17.0%* | — |
| **Net Profit Attributable to Parent (EATam)** | **623.2** | **614.6** | **314.5** | **373.5** | **544.0** | **722.2** | **868.8** | **975.8** | **1,052.6** | **+27.3%** |
| **Diluted EPS (€)** | **€4.44** | **€4.32** | **€2.20** | **€2.62** | **€3.82** | **€5.12** | **€6.23** | **€7.06** | **€7.69** | **+28.4%** |
| **Ordinary Dividend Per Share (€)** | €1.55 | €1.53 | €1.00 | €1.00 | €1.00 | €1.36 | €1.82 | €2.21 | €2.50 | +20.1% |
| **Operating Cash Flow (CFO)** | 156.0 | 409.0 | 445.9 | 1,169.4 | 1,262.1 | 928.4 | 1,065.3 | 1,176.7 | 1,313.7 | +24.1% |
| **Total Organic CapEx (PP&E + Intang.)** | (1,054.3) | (801.3) | (687.5) | (301.0) | (538.2) | (581.9) | (621.4) | (649.5) | (667.1) | — |
| **Levered Free Cash Flow (CFO − CapEx)** | **(898.3)** | **(392.3)** | **(241.6)** | **868.4** | **723.9** | **346.5** | **443.9** | **527.2** | **646.5** | **NM** |
| **Consolidated Net Debt (Gross − Cash)** | 1,710.2 | 2,665.4 | 3,120.4 | 2,621.2 | 2,638.7 | 2,634.8 | 2,596.6 | 2,527.4 | 2,376.2 | — |
| **Adjusted Net Debt / EBITDA (x)** | 1.08x | 1.73x | 2.79x | 1.60x | 1.58x | 1.30x | 1.12x | 1.00x | 0.87x | — |

*Source: Audited Metlen FY2023–FY2025 Integrated Annual Reports, Reviewed H1 2026 Financial Report (published Aug 5, 2026), and Model Projections (`MTLNr_Financial_Model_2026-11-30.xlsx`) `[ASSUMPTION]`.*

---

## 3. Discounted Cash Flow (DCF) Valuation — Primary Intrinsic Anchor (40% Weight)

### 3.1 EUR Gross-Capitalization WACC Build (`8.33%`)

Because Metlen's cash flows are generated and reported natively in **EUR** across Greece, continental Europe, and global renewable/metals export markets, we compute an institutional **EUR 3-tranche Gross-Capitalization WACC** (`E + D + P`, strictly excluding net debt and excluding NCI, which is deducted in the EV-to-Equity bridge):

| WACC Component | Symbol | Value | Derivation & Primary Source |
|---|---|---:|---|
| **EUR Blended Risk-Free Rate** | $R_f$ | **3.55%** | 70% Germany 10Y Bund (3.29%) + 30% Greece 10Y GGB (4.16%), Nov 27–29, 2026 |
| **Blume-Adjusted Levered Beta** | $\beta_L$ | **1.38x** | Bottom-up blended Energy/RES + Aluminium asset beta (0.85) Hamada-levered at 46.5% gross D/Cap + Blume adj. `[ASSUMPTION]` |
| **EUR Equity Risk Premium** | $ERP$ | **6.00%** | Mature Eurozone ERP (5.00%) + 100 bps blended Greece / SE Europe / Chile / Ghana CRP `[ASSUMPTION]` |
| **Cost of Equity ($R_f + \beta_L \times ERP$)** | $K_e$ | **11.83%** | CAPM Cost of Equity in EUR |
| **Pre-Tax Marginal Cost of Debt** | $K_d$ | **5.50%** | Marginal 7–10Y BB+ Eurobond + non-recourse PF refinancing yield (vs. 3.89% embedded legacy coupon) `[ASSUMPTION]` |
| **Marginal Statutory Tax Rate** | $t$ | **22.00%** | Greek statutory corporate income tax rate (IAR 2025 Note 11) |
| **After-Tax Cost of Debt ($K_d(1-t)$)** | $K_d(1-t)$ | **4.29%** | Tax-effected marginal borrowing cost |
| **Cost of Preferred Stock** | $K_p$ | **0.00%** | Zero preferred stock on IFRS Balance Sheet (H1 2026 Report p.24) |
| **Diluted Equity Market Cap (`E`)** | $E$ | **€6,009.9M** | **53.55%** gross-cap weight (€42.16 × 142.549M diluted shares) |
| **Consolidated Gross Financial Debt (`D`)** | $D$ | **€5,213.1M** | **46.45%** gross-cap weight (€4,346.5M LT + €866.6M ST/Curr; incl. €1,085.0M non-recourse PF) |
| **Preferred Stock (`P`)** | $P$ | **€0.0M** | **0.00%** gross-cap weight (Sum of weights = **100.00%**) |
| **Weighted Average Cost of Capital** | **WACC** | **8.33%** | $(53.55\% \times 11.83\%) + (46.45\% \times 4.29\%) = 6.335\% + 1.993\% = \mathbf{8.33\%}$ |

### 3.2 5-Year Unlevered Free Cash Flow (UFCF) Schedule (Base Case, €M)

Explicit UFCFs are discounted using the **mid-year convention** ($t - 0.5$: 0.5, 1.5, 2.5, 3.5, 4.5 years) to reflect continuous year-round industrial and power cash generation. Perpetuity Terminal Value is discounted consistently at **mid-year ($N - 0.5 = 4.5$)**, whereas the Exit Multiple cross-check Terminal Value is discounted strictly at **end-of-year ($N = 5.0$)**.

| UFCF Line Item (€M) | FY2025A (Memo) | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E |
|---|---:|---:|---:|---:|---:|---:|
| Consolidated Revenue | 7,107.0 | 8,280.7 | 8,952.4 | 9,709.0 | 10,309.9 | 10,760.4 |
| Group EBITDA (APM) | 752.9 | 1,083.0 | 1,333.7 | 1,544.2 | 1,707.7 | 1,825.1 |
| **Operating Profit — IFRS EBIT (SBC Expensed)** | **562.7** | **852.9** | **1,083.2** | **1,271.9** | **1,412.5** | **1,506.5** |
| Effective Cash Tax Rate on EBIT (%) | 15.0% | 18.0% | 20.0% | 20.5% | 21.0% | 21.0% |
| Less: Cash Taxes on EBIT | (84.4) | (153.5) | (216.6) | (260.7) | (296.6) | (316.4) |
| **NOPAT (Net Operating Profit After Tax)** | **478.3** | **699.4** | **866.6** | **1,011.2** | **1,115.9** | **1,190.1** |
| Plus: Total D&A (PP&E + Intangibles + RoU) | 190.2 | 230.1 | 250.5 | 272.3 | 295.2 | 318.6 |
| Less: Total Organic CapEx (PP&E + Intangibles) | (687.5) | (538.2) | (581.9) | (621.4) | (649.5) | (667.1) |
| Plus / (Less): Working Capital & Provisions CF ($-\Delta\text{NWC}$) | (215.3) | 458.7 | (78.6) | (114.9) | (137.0) | (102.7) |
| **Unlevered Free Cash Flow (UFCF)** | **(234.3)** | **850.0** | **456.5** | **547.2** | **624.6** | **738.9** |
| *UFCF Margin (% of Revenue)* | *-3.3%* | *10.3%* | *5.1%* | *5.6%* | *6.1%* | *6.9%* |
| Mid-Year Discount Period ($t - 0.5$) | — | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 |
| Discount Factor at 8.33% WACC | — | 0.9608 | 0.8869 | 0.8188 | 0.7558 | 0.6977 |
| **Present Value of Explicit UFCF (€M)** | — | **816.7** | **404.9** | **448.0** | **472.1** | **515.5** |

### 3.3 Terminal Value, Enterprise-to-Equity Bridge & TV% Diagnostic Disclosure

| DCF Valuation Bridge (€M except per-share) | Perpetuity Growth (Primary) | Exit Multiple (Cross-Check) | Methodology & Diagnostic Note |
|---|---:|---:|---|
| **PV of Explicit 5-Year UFCFs (FY26E–FY30E)** | **€2,657.2M** | **€2,657.2M** | Mid-year discounted explicit UFCFs |
| Terminal Assumption | $g = \mathbf{2.25\%}$ | **7.5x** FY30E EBITDA | $g \le$ Eurozone nominal GDP & strictly $< R_f$ (3.55%) |
| Undiscounted Terminal Value | €12,430.7M | €13,688.2M | Perpetuity: $\text{UFCF}_5(1+g)/(\text{WACC}-g)$ \| Exit: $1,825.1 \times 7.5$ |
| **Present Value of Terminal Value (PV of TV)** | **€8,673.0M** | **€9,175.9M** | Perpetuity at $(1+\text{WACC})^{4.5}$ \| Exit strictly at $(1+\text{WACC})^{5.0}$ |
| **Implied Enterprise Value (EV)** | **€11,330.2M** | **€11,833.1M** | PV of Explicit UFCFs + PV of Terminal Value |
| *Terminal Value % of EV (Diagnostic)* | *76.5%* | *77.5%* | *See explicit diagnostic disclosure below* |
| *Cross-Check Sanity Metric* | *Implied Exit: **6.81x*** | *Implied $g$: **2.78%*** | *Highly conservative 6.81x implied exit vs. 9.4x peer median* |
| Less: Total Consolidated Gross Financial Debt | (€5,213.1M) | (€5,213.1M) | Full consolidated debt (incl. €1,085.0M non-recourse PF) |
| Less: Non-Controlling Interests (NCI) | (€99.7M) | (€99.7M) | H1 2026 BS (Korinthos Power minority) |
| Plus: Unrestricted Cash & Cash Equivalents | €2,591.9M | €2,591.9M | Excludes €9.1M restricted cash |
| Plus: Investments in Associates & JVs | €21.3M | €21.3M | Equity-method investments (H1 2026 BS) |
| **Implied Equity Value (€M)** | **€8,630.6M** | **€9,133.5M** | EV − Gross Debt − NCI + Unrestricted Cash + Associates |
| Divided by: Fully Diluted Shares (M) | 142.549M | 142.549M | TSM + conservative Chairman VCA accrual |
| **Implied Intrinsic Share Price (€)** | **€60.54** | **€64.07** | **Perpetuity Primary: €60.54** \| Exit Cross-Check: €64.07 |
| **Implied Upside vs. Spot (€42.16)** | **+43.6%** | **+52.0%** | Both methods confirm >40% intrinsic undervaluation |

> **Terminal Value Concentration Disclosure (`76.5%` of EV):** Our Perpetuity DCF derives **76.5%** of Enterprise Value from Terminal Value (modestly above the 50%–70% mature-company rule-of-thumb flagged as an informational diagnostic by `validate_dcf.py`). Rather than artificially inflating WACC or depressing terminal growth $g$ to suppress this ratio, we disclose the structural driver transparently: Metlen is executing an intensive multi-year capital investment cycle (`€3.06B` cumulative FY26E–FY30E organic CapEx across Alumina expansion, Gallium plant construction, Volos Defence hub, and BESS/RES assets) whose full high-margin cash harvests mature in FY2028E–FY2030E+, while steady-state working capital absorbs `-€433M` across FY27E–FY30E. Crucially, our Perpetuity Terminal Value implies an **exit EV/EBITDA multiple of just 6.81x**—a **28% discount** to the 9-peer European median (`9.4x`)—and converges closely with our independent **FY2027E SOTP (€53.47)** and **Trading Comps (€55.13)** valuations, confirming that the intrinsic value is not inflated by terminal-value aggression.

### 3.4 Live 5×5 DCF Sensitivity Matrices (Implied Share Price, €)

#### Primary Sensitivity: WACC (±50 bps / ±100 bps) vs. Perpetuity Terminal Growth $g$ (±25 bps / ±50 bps)

| WACC \ Terminal $g$ | **1.75%** | **2.00%** | **2.25% (Base)** | **2.50%** | **2.75%** |
|---|---:|---:|---:|---:|---:|
| **7.33% (−100 bps)** | €68.89 | €72.29 | €76.03 | €80.16 | €84.74 |
| **7.83% (−50 bps)** | €61.72 | €64.53 | €67.59 | **€70.94** | €74.62 |
| **8.33% (Base)** | €55.64 | €58.00 | **€60.54** | €63.31 | €66.32 |
| **8.83% (+50 bps)** | €50.43 | **€52.42** | €54.57 | €56.89 | €59.39 |
| **9.33% (+100 bps)** | €45.91 | €47.62 | €49.44 | €51.41 | €53.52 |

*Note: Even at the most punitive corner of the Base Case grid (`WACC = 9.33%`, `g = 1.75%`), intrinsic value stands at **€45.91** (+8.9% above current spot €42.16), underscoring strong valuation floor support once legacy EPC losses roll off.*

#### Secondary Cross-Check Sensitivity: WACC (±50 bps / ±100 bps) vs. Terminal Exit EV/EBITDA (±0.5x / ±1.0x)

| WACC \ Exit Multiple | **6.5x** | **7.0x** | **7.5x (Base)** | **8.0x** | **8.5x** |
|---|---:|---:|---:|---:|---:|
| **7.33% (−100 bps)** | €58.54 | €63.04 | €67.53 | €72.03 | €76.52 |
| **7.83% (−50 bps)** | €57.00 | €61.39 | €65.78 | **€70.17** | €74.56 |
| **8.33% (Base)** | €55.49 | €59.78 | **€64.07** | €68.36 | €72.66 |
| **8.83% (+50 bps)** | €54.02 | **€58.22** | €62.41 | €66.61 | €70.80 |
| **9.33% (+100 bps)** | €52.60 | €56.70 | €60.79 | €64.89 | €68.99 |

---

## 4. Sum-of-the-Parts (SOTP) Valuation — Conglomerate Structure Anchor (35% Weight)

Because Metlen combines four economically distinct operating platforms—regulated/integrated Greek power & gas utility, global renewables/BESS development, vertically integrated lowest-quartile aluminum plus critical metals/defence metallurgy, and a fast-growing Greek PPP/infrastructure contractor (**METKA Group**, currently under strategic review for an Euronext Athens IPO)—a **Sum-of-the-Parts (SOTP)** valuation on **FY2027E normalized segment EBITDA** (first clean post-Protos year) provides an indispensable structural anchor:

| Operating Pillar / Segment | FY2027E EBITDA (€M) | Low Mult | Base Mult | High Mult | Low EV (€M) | Base EV (€M) | High EV (€M) | Peer Benchmark Rationale |
|---|---:|---:|---:|---:|---:|---:|---:|---|
| **Fully Integrated Energy Utility** (CCGTs, Protergia, LNG) | 499.0 | 6.5x | **7.5x** | 8.5x | 3,243.3 | **3,742.3** | 4,241.3 | 20% discount to PPC (9.4x), Enel (9.4x), Engie (9.5x) for thermal/retail mix |
| **M Energy Transition Platform** (M Renewables & BESS) | 321.0 | 7.5x | **9.0x** | 10.5x | 2,407.6 | **2,889.1** | 3,370.6 | Discount to RWE (10.7x) & EDPR (23.5x) for Asset Rotation lumpiness |
| **Metals Sector** (Aluminium + Gallium/CRM + Volos Defence) | 375.7 | 6.5x | **7.5x** | 8.5x | 2,441.9 | **2,817.6** | 3,193.3 | Premium to NHY (4.8x) / AA (3.5x) for 1st-quartile cost + Gallium/Defence ramp |
| **Infrastructure & Concessions** (METKA Group — IPO Candidate) | 163.0 | 5.5x | **6.5x** | 7.5x | 896.5 | **1,059.5** | 1,222.6 | Greek construction/PPP peer range (GEK TERNA / AVAX / AKTOR) |
| Unallocated Corporate Overhead | (25.0) | 7.5x | **7.5x** | 7.5x | (187.5) | **(187.5)** | (187.5) | Capitalized at blended group multiple |
| **Total Implied SOTP Enterprise Value** | **1,333.7** | **6.60x** | **7.74x** | **8.88x** | **8,801.8** | **10,321.0** | **11,840.2** | **Blended SOTP Multiple: 7.74x FY27E EBITDA** |
| Less: Consolidated Net Debt + NCI − Associates | — | — | — | — | (2,699.6) | **(2,699.6)** | (2,699.6) | Gross Debt €5,213.1M + NCI €99.7M − Cash €2,591.9M − Assoc €21.3M |
| **Implied SOTP Equity Value (€M)** | — | — | — | — | **6,102.2** | **7,621.4** | **9,140.6** | — |
| **Implied SOTP Share Price (€ / sh)** | — | — | — | — | **€42.81** | **€53.47** | **€64.12** | **Base SOTP: €53.47 (+26.8% upside vs. €42.16)** |

*Key SOTP Takeaway:* Even at the **Low SOTP** valuation (`6.60x` blended FY27E EBITDA -> **€42.81/sh**), Metlen trades slightly below breakup value—meaning investors at `€42.16` are effectively buying the core Utility, M Renewables, and Metals businesses at distressed multiples while getting the **METKA Group IPO** (~€1.06B EV base) and **post-2027 Gallium/Defence ramp** as free call options.

---

## 5. Comparable Company Analysis — Relative Market Anchor (25% Weight)

We benchmark Metlen against **9 European Integrated Energy, Renewables, and Primary Aluminum peers**, standardized natively in **EUR Millions** using November 30, 2026 spot FX (`EUR/USD = 1.0898`, `EUR/NOK = 10.6993`). Importantly, our data-integrity audit identified and remediated two vendor (`yfinance`) distortions via primary Q3 2026 investor releases:
- **`RWE.DE`:** Vendor trailing EBITDA was distorted (`€1.0B`, `64.3x`) by non-cash derivative mark-to-market accounting; we use RWE's verified **FY2026E Adjusted EBITDA guidance midpoint of €6,050M** (`€5.75–€6.35B`, RWE 9M 2026 Release, Nov 11, 2026 -> **10.66x EV/EBITDA**).
- **`NHY.OL` (Norsk Hydro — Metlen's closest integrated Energy + Aluminum structural peer):** Vendor trailing EBITDA was distorted by legacy items; we use Hydro's verified **LTM Q3 2026 Adjusted EBITDA of NOK 32.3B (`€3,019M`)** per the Norsk Hydro Investor Day (Nov 25, 2026 -> **4.80x EV/EBITDA**).

### 5.1 European Energy & Aluminum Peer Spread (EUR Millions, Nov 30, 2026)

| Company Name | Ticker | Sub-Sector | Mkt Cap (€M) | EV (€M) | Rev (€M) | EBITDA (€M) | EBITDA Mgn | Rev Growth | EV / Rev | EV / EBITDA | Fwd P/E |
|---|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| **Norsk Hydro ASA** | `NHY.OL` | Integrated Energy + Aluminum | 12,314 | 14,483 | 19,274 | 3,019 | 15.7% | +3.1% | 0.75x | **4.80x** | **9.0x** |
| Alcoa Corporation | `AA` | Primary Aluminum / Alumina | 8,836 | 9,212 | 13,131 | 2,624 | 20.0% | +23.7% | 0.70x | **3.51x** | **7.3x** |
| Century Aluminum Co. | `CENX` | Primary Aluminum Smelting | 2,909 | 2,817 | 2,753 | 651 | 23.7% | +52.0% | 1.02x | **4.33x** | **3.0x** |
| **Public Power Corp. (PPC)** | `PPC.AT` | Greek/SEE Integrated Utility | 12,980 | 18,190 | 9,700 | 1,940 | 20.0% | +3.8% | 1.88x | **9.38x** | **14.8x** |
| Enel S.p.A. | `ENEL.MI` | European Integrated Utility | 95,910 | 198,620 | 84,710 | 21,120 | 24.9% | +27.6% | 2.34x | **9.40x** | **12.6x** |
| ENGIE S.A. | `ENGI.PA` | Flexible Gas, LNG & RES | 64,180 | 127,710 | 70,580 | 13,460 | 19.1% | -3.6% | 1.81x | **9.49x** | **11.7x** |
| RWE AG | `RWE.DE` | Flexible Power & Global RES | 45,190 | 64,470 | 16,880 | 6,050 | 35.8% | +18.6% | 3.82x | **10.66x** | **16.9x** |
| Iberdrola S.A. | `IBE.MC` | Regulated Grids & RES | 156,060 | 221,930 | 46,080 | 14,490 | 31.5% | +15.9% | 4.82x | **15.32x** | **21.1x** |
| EDP Renováveis S.A. | `EDPR.LS` | Pure-Play RES + Asset Rot. | 14,200 | 25,420 | 2,220 | 1,080 | 48.6% | +12.7% | 11.45x | **23.54x** | **26.3x** |
| | | | | | | | | | | | |
| **Maximum** | — | — | — | — | — | — | 48.6% | +52.0% | 11.45x | **23.54x** | **26.3x** |
| **75th Percentile** | — | — | — | — | — | — | 31.5% | +23.7% | 3.82x | **10.66x** | **16.9x** |
| **Median (9-Peer Blended)** | — | — | — | — | — | — | **23.7%** | **+15.9%** | **1.88x** | **9.40x** | **12.6x** |
| **25th Percentile** | — | — | — | — | — | — | 20.0% | +3.8% | 1.02x | **4.80x** | **9.0x** |
| **Minimum** | — | — | — | — | — | — | 15.7% | -3.6% | 0.70x | **3.51x** | **3.0x** |
| *Sub-Group: Aluminum Peers (3)* | — | *NHY, AA, CENX* | — | — | — | — | *20.0%* | *+23.7%* | *0.75x* | ***4.33x*** | ***7.3x*** |
| *Sub-Group: Energy/RES Peers (6)* | — | *PPC, ENEL, ENGI, RWE, IBE, EDPR* | — | — | — | — | *28.2%* | *+14.3%* | *3.08x* | ***10.07x*** | ***15.85x*** |
| **METLEN (FY2026E Model)** | **`MTLN.L`** | **Integrated Energy + Metals** | **6,010** | **8,710** | **8,281** | **1,083** | **13.1%** | **+16.5%** | **1.05x** | **8.04x** | **11.05x** |
| **METLEN (FY2027E Model)** | **`MTLN.L`** | **Integrated Energy + Metals** | **6,010** | **8,710** | **8,952** | **1,334** | **14.9%** | **+8.1%** | **0.97x** | **6.53x** | **8.23x** |

*Source: `yfinance` closing prices & market data as of Nov 30, 2026; primary Q3 2026 IR releases for RWE & Norsk Hydro; `MTLNr_Financial_Model_2026-11-30.xlsx`.*

### 5.2 Implied Trading Comparables Valuation for Metlen

Applying a deliberate **15% EV/EBITDA discount** (`8.0x` Base vs. `9.40x` 9-peer median; range `7.0x–9.0x`) and a **2.0x Forward P/E discount** (`10.6x` Base vs. `12.6x` median; range `9.6x–11.6x`) to reflect Metlen's ~28% cyclical Metals exposure, BB+ credit rating, and Greek/SE European footprint yields:
- **FY2027E EV/EBITDA Comps (`€1,333.7M` × 7.0x / 8.0x / 9.0x):** Low **€46.59** | Base **€55.95** | High **€65.31**
- **FY2027E Forward P/E Comps (`€5.12` Diluted EPS × 9.6x / 10.6x / 11.6x):** Low **€49.19** | Base **€54.32** | High **€59.44**
- **Equal-Weighted Blended Trading Comps Implied Price:** Low **€47.89** | **Base €55.13 (+30.8% upside)** | High **€62.37**

---

## 6. Valuation Triangulation, Football Field & Bear/Base/Bull Scenarios

### 6.1 Multi-Methodology Target Price Synthesis

| Valuation Methodology | Low (€) | Base (€) | High (€) | Target Weight | Weighted Base (€) | Key Parameters |
|---|---:|---:|---:|---:|---:|---|
| **DCF — Perpetuity Growth (Primary)** | €52.42 | **€60.54** | €70.94 | **40%** | €24.22 | WACC 8.33% (±50 bps), $g$ 2.25% (±25 bps) |
| **Sum-of-the-Parts (SOTP — FY27E)** | €42.81 | **€53.47** | €64.12 | **35%** | €18.71 | Utility 7.5x, M ETP 9.0x, Metals 7.5x, METKA 6.5x |
| **Trading Comps (FY27E EV/EBITDA & P/E)** | €47.89 | **€55.13** | €62.37 | **25%** | €13.78 | 8.0x EV/EBITDA (−15% vs. med) & 10.6x P/E |
| *DCF — Exit Multiple Cross-Check* | *€58.22* | *€64.07* | *€70.17* | *0%* | *€0.00* | *7.5x FY30E EBITDA, strict N=5.0 discounting* |
| *52-Week Trading Range (Reference)* | *€30.50* | *€42.16* | *€55.00* | *0%* | *€0.00* | *LSE: MTLN.L intraday range since Aug 2025* |
| **Blended 12-Month Target (Unrounded)** | **€47.92** | **€56.71** | **€66.41** | **100%** | **€56.71** | **Tight convergence: €53.47 – €64.07 across all 4 methods** |
| **Headline 12-Month Target Price (Rounded)** | — | **€57.00** | — | — | **+35.2%** | **Standardized Rating: BUY** |

### 6.2 Probability-Weighted Scenario Framework (Live `Case = 1 / 2 / 3` Model Toggle)

| Scenario | Prob. | FY26E EBITDA | FY27E EBITDA | FY30E EBITDA | DCF Perp (€) | SOTP Base (€) | Comps Base (€) | Blended Target (€) | Return vs. €42.16 | Core Drivers |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---|
| **Bear (`Case=1`)** | 25% | €937.8M | €1,055.4M | €1,282.6M | €33.48 | €37.15 | €38.86 | **€36.00** (€36.11) | **−14.6%** | Residual EPC overruns, LME Al $2,400/t, delayed Gallium, persistent 6.5–6.8% CapEx |
| **Base (`Case=2`)** | 55% | €1,083.0M | €1,333.7M | €1,825.1M | €60.54 | €53.47 | €55.13 | **€57.00** (€56.71) | **+35.2%** | Reaffirmed €1.08B FY26E, clean Protos exit, conservative ~9% haircut to €2B CMD, IG upgrade |
| **Bull (`Case=3`)** | 20% | €1,194.4M | €1,542.5M | €2,246.8M | €91.19 | €65.82 | €67.49 | **€76.00** (€76.38) | **+80.3%** | Full €2B+ CMD by 2029, Gallium >$2,000/kg, 6 Volos defence plants full, METKA IPO rerating |
| **Prob.-Weighted** | **100%** | — | — | **€1,773.8M** | — | — | — | **€55.55** | **+31.8%** | **2.4:1 Bull/Bear upside-to-downside skew** |

---

## 7. Key Commodity Sensitivities, Catalysts & Thesis-Invalidation Risks

### 7.1 Annualized Commodity & Macro EBITDA Sensitivities `[ASSUMPTION]`
- **LME 3M Aluminium (`$3,100/t` base):** `±$200/t` = `±€33M` unhedged, reduced to **`±€8M`** in 2026–2027 via comprehensive forward hedging through 2028.
- **European Billet Premium (`$950/t` base):** `±$150/t` = `±€26M` unhedged / **`±€20M`** hedged (meaningful spot tailwind in H2 2026–2027).
- **Dutch TTF Natural Gas (`€48/MWh` base):** `±€10/MWh` = **`±€12M` net** (internal natural hedge: higher gas/power prices lift Thermal/Utility spark spreads while slightly raising Aluminium smelting power costs).
- **EU ETS Carbon (`€72/tCO2` base):** `±€10/t` = **`±€6M` net** (Greek wholesale DAM pass-through + renewable baseload shift).
- **Gallium Realized Price (`$1,250/kg` Base vs. `$1,000/kg` CMD & `>$3,000/kg` Nov 2026 spot):** `±$500/kg` = **`±€22M` annualized EBITDA** at full 50 tpa capacity (starting H2 2027; 41% already contracted via US tech and Japanese chemical offtakes).

### 7.2 Upcoming Re-Rating Catalysts (Next 12–18 Months)
1. **FY2026 Full-Year Results (Feb/Mar 2027):** Delivery inside reaffirmed `€1.00–€1.15B` EBITDA guidance + formal handover/close-out of Protos and Grudziądz EPC contracts.
2. **Investment Grade Credit Upgrade (2027):** Sustained Adjusted Net Leverage `<1.6x` triggering a `BBB-` upgrade from S&P and/or Fitch (currently `BB+ Stable`), compressing refinancing spreads by 50–75 bps.
3. **METKA Group Strategic IPO Decision (H1/H2 2027):** Potential Euronext Athens listing of Infrastructure & Concessions (`€2B+` backlog, `€163M` FY27E EBITDA), crystallizing ~`€1.0B+` EV.
4. **Gallium Commercial Commissioning (H2 2027) & Additional EU/US Offtakes:** First commercial output of `50 tpa` EU Strategic Project gallium alongside commissioning of Volos Defence plants #5–6.
5. **Execution of €600M 5-Year Share Buyback & FTSE-100 Institutional Sponsorship:** Ongoing repurchases at `~6.5x FY27E EV/EBITDA` plus rising UK/US long-only ownership post-FTSE 100 inclusion.

### 7.3 Key Downside Risks & Disconfirming Signals
1. **Legacy EPC Tail Cost Overruns:** Further commissioning delays or liquidated damages on Protos/Grudziądz exceeding the `€153.4M` H1 2026 current provisions.
2. **Asset Rotation Market Freeze or Higher European Rates:** Widening European project-finance spreads depressing multiples on M Renewables mature asset sales (`1.2–1.5 GW/yr` rotation cadence) and re-expanding working capital.
3. **Metals / Alumina Cyclical Reversal Post-2028 Hedges:** Prolonged LME Aluminium slump (`<$2,400/t`) or Chinese export surges compressing post-2028 smelter margins or normalizing gallium prices.
4. **Power-Plant Availability & Greek Regulatory Risk:** Unplanned thermal CCGT outages (as seen in the 44-day Q3 2026 H-Class event) or Greek energy-market clawbacks/windfall interventions.
5. **Governance & Related-Party Scrutiny:** Key-person concentration around Executive Chairman Evangelos Mytilineos (`21.8%` stake) and dilution sensitivity of the 2025 Chairman Value Creation Award (5% of 5-year market-cap appreciation above 2% CAGR).

---

*Disclosures: DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). All model outputs are reconciled 0.00 to `research/companies/MTLNr/models/MTLNr_Financial_Model_2026-11-30.xlsx` (0 formula errors, 0 uncached formulas, 6/6 automated integrity checks PASS across Bear/Base/Bull).*
