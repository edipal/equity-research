DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: Verizon Communications Inc. (NYSE: VZ)

**Date:** 2026-11-30 (Market Anchor: 2026-11-30 NYSE Close)
**Prepared for Review By:** [ANALYST NAME — REVIEW REQUIRED]
**Linked Financial Model:** `research/companies/VZ/models/VZ_Financial_Model_2026-11-30.xlsx`

---

## 1. EXECUTIVE VALUATION SUMMARY & RECOMMENDATION

We initiate coverage of **Verizon Communications Inc. (NYSE: VZ)** with a **BUY** rating and a **12-Month Price Target of $65.00** (unrounded blended valuation: **$64.67**), representing **+37.6% implied price upside** from the November 30, 2026 NYSE closing price of **$47.25** (and **+43.6% implied 12-month total return** inclusive of Verizon's **5.99% forward cash dividend yield** at $2.83/share). At $47.25 (52-week range: $38.68–$51.68), Verizon carries a Market Capitalization of **$196,021.3 million** ($196.02B on 4,148.598M TSM diluted shares) and a full Enterprise Value of **$358,269.3 million** ($358.27B).

| Headline Valuation Metric | Value | Source / Basis |
|---|---|---|
| **Standardized Rating** | **BUY** | Implied Price Return >= +15.0% (`+37.6%`; Total Return `+43.6%`) |
| **Current Share Price (2026-11-30 Close)** | **$47.25** | NYSE Close via `yfinance` (2026-11-30) |
| **12-Month Target Price (Rounded)** | **$65.00** | Unrounded Blended Target: `$64.67` (`Valuation Summary!C11`) |
| **Implied 12-Month Return (Excl. Dividend)** | **+37.6%** | `($65.00 / $47.25) - 1` (`Valuation Summary!C17`) |
| **Forward Annual Dividend Yield** | **5.99%** | `$2.83 / $47.25` (20th consecutive annual dividend hike) |
| **Implied 12-Month Total Return** | **+43.6%** | `+37.6%` price appreciation + `5.99%` cash dividend yield |
| **52-Week Trading Range** | **$38.68 – $51.68** | `yfinance` 52W intraday low/high (2026-11-30) |
| **Fully Diluted Shares (TSM, Q3 2026)** | **4,148.598M** | `4,144.598M` Basic (Q3 10-Q) + `4.000M` RSUs/PSUs (`$0` strike) |
| **Current Market Capitalization** | **$196,021.3M** | `$47.25 × 4,148.598M` diluted shares (`DCF!C14`) |
| **Current Enterprise Value (EV)** | **$358,269.3M** | Mkt Cap + `$166,233.0M` Gross Debt + `$1,306.0M` NCI - `$4,495.0M` Cash - `$796.0M` Eq Inv |
| **WACC / Terminal Growth (`g`) / Exit Mult** | **7.41% / 1.50% / 7.5x** | Gross-Cap WACC (`Rf 4.92%`, `Hamada βL 0.880`, `ERP 5.50%`) |
| **Bear / Base / Bull Blended Targets** | **$43.70 / $64.67 / $85.54** | Prob-Weighted Expected Value (20/60/20): **`$64.65`** (`+36.8%`) |

**Core Valuation Thesis:** At $47.25, the equity market continues to price Verizon as a stagnant, subsidy-trapped legacy carrier—trading at just **7.37x LTM GAAP Operating EBITDA** (**6.79x LTM Adjusted EBITDA**, **6.54x FY2027E GAAP EBITDA**), **9.17x FY2027E Adjusted EPS ($5.15)**, an **11.5% FY2026E Management Free Cash Flow yield** ($22.62B), and a **5.99% cash dividend yield**. This valuation materially lags Verizon's operational inflection under CEO Dan Schulman and the January 20, 2026 closing of the $20B Frontier Communications acquisition: (1) Q3 2026 postpaid phone net additions surged +820% YoY to 406,000 (FY26 guidance raised to 1.1M–1.2M) even as promotional acquisition costs plunged 41% YoY; (2) Consolidated Adjusted EBITDA hit a record $13.80B (40.2% margin, +240 bps YoY); (3) combined fiber passings will exceed 32M by YE2026 en route to 40M–50M with >$1B in targeted Frontier cost synergies; and (4) Verizon resumed capital returns aggressively via a $25B share repurchase authorization ($4.5B FY26E) while tracking cleanly from 2.34x Net Unsecured Leverage toward 2.0x by FY2028E. Crucially, even our stressed **Bear Case ($43.70/sh, -6.9% price / -0.9% total return)** cushions downside through the 6.0% cash yield, while our Base Case ($65.00) and Bull Case ($86.00) offer asymmetric upside across every valuation methodology.

---

## 2. DEBT, LEASE & CAPITAL STRUCTURE BRIDGE (APPLES-TO-APPLES DISCIPLINE)

Institutional telecom valuation requires strict precision separating **Total Carrying Gross Debt**, **Management's Net Unsecured Debt**, and **ASC 842 Operating Lease Liabilities**:

| Capital Structure & EV Bridge Component (Q3 2026, Sept 30, 2026) | Amount ($M) | Treatment in Model & Rationale |
|---|---:|---|
| **Current Market Capitalization (`E`)** | **$196,021.3** | `$47.25 × 4,148.598M` TSM diluted shares |
| Debt Maturing Within One Year (incl. current ABS & Fin. Leases) | $23,889.0 | Included in Total Gross Debt (`Q3 2026 10-Q`) |
| Long-Term Debt (incl. LT ABS, Junior Subordinated Notes & Fin. Leases) | $142,344.0 | Included in Total Gross Debt (`Q3 2026 10-Q`) |
| **Total Carrying Gross Debt (`D` — WACC & EV Bridge)** | **$166,233.0** | **100% deducted in EV bridge; 45.89% weight in Gross-Cap WACC** |
| *Memo: Asset-Backed Securitized (ABS) Debt (Non-Recourse DPP)* | *$30,138.0* | *Included inside $166,233.0M Gross Debt (full consolidated basis)* |
| *Memo: Total Unsecured Debt (incl. $15,758M Junior Subordinated Notes)* | *$136,095.0* | *Used for Verizon management leverage metric* |
| *Memo: 50% Rating-Agency Equity Credit on JSNs* | *($7,879.0)* | *Management credit adjustment only; NOT excluded from DCF debt* |
| **Preferred Stock (`P`)** | **$0.0** | None issued (`Q3 2026 10-Q`) |
| **Noncontrolling Interests (`NCI`)** | **$1,306.0** | Deducted in EV bridge; excluded from parent WACC (`Q3 2026 10-Q`) |
| **Less: Unrestricted Cash & Cash Equivalents** | **($4,495.0)** | Unrestricted cash only (excludes `$569M` ABS restricted cash) |
| **Less: Investments in Unconsolidated Businesses** | **($796.0)** | Non-operating equity-method investments (`Q3 2026 10-Q`) |
| **Full Enterprise Value (EV — Apples-to-Apples)** | **$358,269.3** | **Matches DCF equity bridge & global peer EV definition** |
| *Memo: Management "Net Unsecured Debt"* | *$123,721.0* | *`$136,095M - $7,879M JSN credit - $4,495M cash = 2.34x LTM Adj. EBITDA`* |
| *Memo: ASC 842 Operating Lease Liabilities (`$4,772M ST + $17,963M LT`)* | *$22,735.0* | **EXCLUDED from EV bridge (rent expensed in GAAP EBIT/UFCF)** |

**ASC 842 & SBC Guardrails:** Verizon expensed **$5,731 million** of operating lease costs in FY2025 directly inside Cost of Services and SG&A (FY2025 Form 10-K, Note 6). Deducting $22,735 million of operating lease liabilities from Enterprise Value when UFCF already deducts full operating lease rent would double-count tower/network lease obligations. Similarly, **Stock-Based Compensation** (~$1.05B pre-tax; $815M after-tax in FY2025, Note 10) is retained strictly as a real economic expense in GAAP EBIT and UFCF—never added back. Finally, because spectrum is an indispensable capital input for wireless carriers ($4,384M spent in 9M 2026; $47.6B in 2021 C-Band), our DCF explicitly deducts **$4,500M in FY2026E** and **$2,000M/year in FY2027E–FY2030E** of recurring spectrum license replenishment CapEx directly inside Unlevered Free Cash Flow!

---

## 3. WACC BUILD (GROSS-CAPITALIZATION WEIGHTS)

We compute Verizon's Weighted Average Cost of Capital (**7.41%**) using 3-tranche **Gross-Capitalization Weights** (`E + D + P = $362,254.3M`, excluding NCI per institutional convention):

- **Risk-Free Rate (`Rf` = 4.92%):** Live 10-Year U.S. Treasury Yield (`^TNX`) as of November 30, 2026.
- **Equity Risk Premium (`ERP` = 5.50%):** Institutional U.S. implied ERP [ASSUMPTION].
- **Hamada Re-Levered Equity Beta (`βL` = 0.880):** Raw 5-year monthly `yfinance` beta (`0.260`) severely understates Verizon's economic and financial-leverage risk due to low regression `R²` during the 2022–2023 telecom drawdown while mega-cap tech rallied. Starting from a telecom peer unlevered beta of `0.535` [ASSUMPTION] and re-levering via Hamada for Verizon's gross `D/E = 84.80%` (`0.535 × [1 + (1 - 24.0%) × 0.8480] = 0.880`) produces an economically grounded **Cost of Equity (`Ke`) of 9.76%**.
- **After-Tax Marginal Cost of Debt (`Kd(1-T)` = 4.64%):** Rather than relying on Verizon's historical 5.00% book coupon, we apply a current marginal BBB+/Baa1 refinancing yield of **6.10%** (`Rf 4.92% + 118 bps` spread, consistent with Verizon's 2026 junior subordinated issuances at 6.05%–6.75% and senior curve) tax-effected at a **24.0%** blended federal/state marginal tax rate (`6.10% × 0.76 = 4.64%`).
- **Capitalization Weights & WACC:** Equity Weight `54.11%` (`$196,021.3M / $362,254.3M`) × `9.76%` + Gross Debt Weight `45.89%` (`$166,233.0M / $362,254.3M`) × `4.64%` + Preferred `0.00%` = **`7.41%` WACC** (`WACC!C30`).

---

## 4. DISCOUNTED CASH FLOW (DCF) VALUATION

### Explicit 5-Year Base Case UFCF Projections (`FY2026E – FY2030E`) [ASSUMPTION]

| DCF Line Item ($M) | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E |
|---|---:|---:|---:|---:|---:|
| Total Operating Revenue | $139,730 | $142,159 | $144,939 | $147,645 | $150,147 |
| **GAAP Operating Income (EBIT)** | **$31,544** | **$34,567** | **$36,592** | **$38,123** | **$39,165** |
| Less: Cash Taxes on EBIT (24.0% Marginal) | ($7,571) | ($8,296) | ($8,782) | ($9,150) | ($9,400) |
| **NOPAT** | **$23,974** | **$26,271** | **$27,810** | **$28,973** | **$29,766** |
| Plus: Depreciation & Amortization (D&A) | $19,981 | $20,187 | $20,436 | $20,670 | $21,021 |
| *Memo: GAAP Operating EBITDA (EBIT + D&A)* | *$51,526* | *$54,754* | *$57,029* | *$58,793* | *$60,186* |
| Less: Network & Fiber Capital Expenditures | ($16,209) | ($17,343) | ($17,538) | ($17,570) | ($17,567) |
| Less: Wireless Spectrum Replenishment CapEx | ($4,500) | ($2,000) | ($2,000) | ($2,000) | ($2,000) |
| Less: Working Capital / DPP Receivables Drag | ($3,493) | ($2,985) | ($2,899) | ($2,805) | ($2,853) |
| **Unlevered Free Cash Flow (UFCF)** | **$19,753** | **$24,129** | **$25,810** | **$27,269** | **$28,366** |
| Mid-Year Discount Period (`t - 0.5`) | 0.5 | 1.5 | 2.5 | 3.5 | 4.5 |
| Present Value of Explicit UFCF (`7.41%` WACC) | $19,059 | $21,675 | $21,585 | $21,231 | $20,572 |

### Terminal Value & Equity Bridge Reconciliation

- **Primary Method — Perpetuity Growth (`g = 1.50%`, mid-year `4.5` discounting):**
  - Sum of PV of 5-Year Explicit UFCFs: **$104,122.6M**
  - Undiscounted Terminal Value: `$28,366.4M × (1.0150) / (0.0741 - 0.0150) =` **$487,003.9M** (implying a reasonable **8.09x** FY2030E GAAP EBITDA exit multiple)
  - PV of Terminal Value (`÷ 1.0741^4.5`): **$353,308.5M** (**77.2% of Implied EV**)
  - **TV `%` of EV Disclosure (Non-Tuned Diagnostic):** At `77.2%`, Terminal Value exceeds the `50%–70%` mature-company diagnostic range strictly due to Verizon's elevated FY2026E–FY2028E frontier fiber buildout CapEx ($17.3B–$17.5B/yr) and FY2026E $4.5B spectrum outlay depressing near-term explicit UFCF while long-lived fiber assets generate 30+ years of steady cash flow. Per institutional discipline, we do **not** artificially raise WACC or cut `g` to force TV% below 70%; instead, we cross-check rigorously against Exit Multiple TV and Trading Comps.
  - **Implied Enterprise Value:** `$104,122.6M + $353,308.5M =` **$457,431.2M**
  - Less Gross Debt (`$166,233.0M`) - NCI (`$1,306.0M`) + Cash (`$4,495.0M`) + Equity Inv (`$796.0M`) = **Implied Equity Value: $295,183.2M**
  - **Implied Share Price (Base DCF Perpetuity):** `$295,183.2M / 4,148.598M =` **`$71.15/sh`** (**`+50.6%`** vs. `$47.25`)
- **Cross-Check — Exit Multiple Method (`7.5x` FY30E GAAP EBITDA, strict end-of-year `5.0` discounting):**
  - Undiscounted TV: `$60,186.0M × 7.5x = $451,395.0M` → PV (`÷ 1.0741^5.0`) = `$315,747.9M`
  - Implied EV: `$419,870.5M` → Implied Equity: `$257,622.5M` → **`$62.10/sh`** (**`+31.4%`** vs. `$47.25`), implying a conservative perpetuity `g` of just `0.94%`!

### Live-Formula 5×5 Sensitivity Table (`WACC × Terminal Growth g` — Implied Share Price `$`)

| WACC \ Terminal `g` | 1.00% | 1.25% | **1.50% (Base)** | 1.75% | 2.00% |
|---|---:|---:|---:|---:|---:|
| **6.41% (-100 bps)** | $83.15 | $88.08 | $93.51 | $99.53 | $106.23 |
| **6.91% (-50 bps)** | $72.83 | $76.88 | $81.30 | $86.15 | $91.49 |
| **7.41% (Base WACC)** | $64.12 | $67.49 | **[$71.15]** | $75.13 | $79.48 |
| **7.91% (+50 bps)** | $56.67 | $59.52 | $62.59 | $65.91 | $69.51 |
| **8.41% (+100 bps)** | $50.24 | $52.67 | $55.27 | $58.07 | $61.09 |

*Note: Even under the most punitive grid cell (`8.41%` WACC, `1.00%` terminal growth), DCF implies **$50.24/sh** (+6.3% above spot), underscoring the deep margin of safety embedded at $47.25. On our secondary 5×5 grid (`WACC × Exit Multiple`), implied prices span **$48.39** (`8.41%` / `6.5x`) to **$76.99** (`6.41%` / `8.5x`), centered at **$62.10** (`7.41%` / `7.5x`).*

---

## 5. COMPARABLE COMPANY ANALYSIS (10 U.S. & GLOBAL PEERS)

We benchmark Verizon against **10 U.S. and global telecom/cable peers** (`T`, `TMUS`, `CMCSA`, `CHTR`, `BCE`, `TU`, `RCI`, `DTE.DE`, `VOD.L`, `9432.T`), standardized to USD Millions at live November 30, 2026 spot FX rates (`EUR/USD 1.0894`, `GBP/USD 1.3047`, `USD/JPY 159.62`, `CAD/USD 0.7006`):

| Company (Ticker) | Sub-Sector | Mkt Cap ($M) | EV ($M) | EBITDA Margin | EV / LTM Rev | EV / LTM EBITDA | Forward P/E | Div Yield |
|---|---|---:|---:|---:|---:|---:|---:|---:|
| AT&T Inc. (`T`) | U.S. Integrated | $155,642 | $310,636 | 35.8% | 2.5x | 6.9x | 8.9x | 4.78% |
| T-Mobile US (`TMUS`) | U.S. Wireless | $179,109 | $289,180 | 38.7% | 3.3x | 8.5x | 11.9x | 2.75% |
| Comcast (`CMCSA`) | U.S. Cable/MVNO | $90,948 | $181,648 | 29.8% | 1.5x | 5.0x | 7.3x | 5.06% |
| Charter (`CHTR`) | U.S. Cable/MVNO | $26,862 | $122,400 | 39.2% | 2.2x | 5.7x | NM | 0.00% |
| BCE Inc. (`BCE`) | Canada Integrated | $19,984 | $50,473 | 42.1% | 3.0x | 7.1x | 11.2x | 5.60% |
| TELUS (`TU`) | Canada Integrated | $16,784 | $38,634 | 31.8% | 2.7x | 8.4x | 20.7x | 4.88% |
| Rogers (`RCI`) | Canada Converged | $19,006 | $54,209 | 45.3% | 3.6x | 8.0x | 10.6x | 3.94% |
| Deutsche Telekom (`DTE.DE`) | Europe / TMUS | $141,089 | $292,000 | 39.4% | 2.2x | 5.7x | 10.6x | 3.66% |
| Vodafone (`VOD.L`) | Europe / Global | $31,568 | $89,809 | 26.8% | 2.0x | 7.6x | 10.5x | 3.81% |
| NTT (`9432.T`) | Japan Integrated | $84,870 | $192,243 | 24.4% | 2.2x | 8.9x | 11.5x | 3.20% |
| **Peer Maximum** | | — | — | **45.3%** | **3.6x** | **8.9x** | **20.7x** | **5.60%** |
| **Peer 75th Percentile** | | — | — | **39.3%** | **2.9x** | **8.2x** | **11.5x** | **4.85%** |
| **Peer Median** | | — | — | **37.3%** | **2.4x** | **7.6x** | **10.6x** | **3.88%** |
| **Peer 25th Percentile** | | — | — | **30.3%** | **2.2x** | **6.4x** | **10.5x** | **3.32%** |
| **Peer Minimum** | | — | — | **24.4%** | **1.5x** | **5.0x** | **7.3x** | **0.00%** |
| **Verizon (`VZ` — Target)** | **U.S. Converged** | **$196,021** | **$358,269** | **34.9% GAAP (37.9% Adj)** | **2.6x** | **7.4x GAAP (6.8x Adj)** | **9.2x** | **5.99%** |

*Source: Live `yfinance` data (2026-11-30) & `Comparable Companies` tab of `VZ_Financial_Model_2026-11-30.xlsx`. Note: Charter Forward P/E marked NM due to distorted vendor consensus; Verizon EV/LTM EBITDA shown on strict GAAP Operating EBITDA ($48,589M) in the table (6.8x on Adjusted EBITDA of $52,780M).*

- **EV / FY2027E GAAP Operating EBITDA (`$54,754M`):** Applying Peer 25th (`6.37x`), Median (`7.64x`), and 75th (`8.24x`) multiples implies **`$44.92 / $61.78 / $69.67`** per share.
- **Forward P/E (`$5.15` FY2027E Adjusted EPS):** Applying Peer 25th (`10.45x`), Median (`10.60x`), and 75th (`11.53x`) multiples implies **`$53.81 / $54.58 / $59.37`** per share.
- **Dividend Yield Cross-Check (`$2.89` FY2027E DPS):** Yield compression from 5.99% toward 5.25% (halfway to AT&T's 4.78%) implies **`$55.00/sh`** (range `$46.20–$60.79` at `6.25%–4.75%`).

---

## 6. VALUATION RECONCILIATION, SCENARIOS & CATALYSTS

### Blended 12-Month Target Price Reconciliation

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base |
|---|---:|---:|---:|---:|---:|
| **DCF Analysis (Perpetuity Growth — Primary)** | $59.52 | $71.15 | $86.15 | **50%** | $35.58 |
| **Trading Comps — EV / FY2027E GAAP EBITDA** | $44.92 | $61.78 | $69.67 | **25%** | $15.45 |
| **Trading Comps — Forward P/E (FY2027E Adj. EPS)** | $53.81 | $54.58 | $59.37 | **25%** | $13.64 |
| *DCF Exit Multiple Cross-Check (7.5x FY30E EBITDA)* | *$55.11* | *$62.10* | *$69.39* | *0%* | *$0.00* |
| *Dividend Yield Cross-Check (6.25% / 5.25% / 4.75%)* | *$46.20* | *$55.00* | *$60.79* | *0%* | *$0.00* |
| **BLENDED 12-MONTH TARGET (UNROUNDED)** | **$54.44** | **$64.67** | **$75.34** | **100%** | **$64.67** |
| **ROUNDED 12-MONTH PRICE TARGET** | | **$65.00** | | | **+37.6% Price / +43.6% Total** |

*(Precedent M&A transactions are excluded / 0% weight because Verizon's $358B enterprise value makes a buyout/takeover catalyst unrealistic.)*

### Bear / Base / Bull Probability-Weighted Scenario Check

| Scenario | Prob. | FY25–30E Rev CAGR | FY30E GAAP EBITDA Margin | FY30E Mgmt FCF | Blended Implied Value | Weighted Contrib. |
|---|---:|---:|---:|---:|---:|---:|
| **Bear Case** | 20% | +0.5% | 36.1% | $18,955M | **$43.70** (`-7.5%` / `-1.5%` tot) | $8.74 |
| **Base Case** | 60% | +1.7% | 40.1% | $26,589M | **$64.67** (`+36.9%` / `+42.9%` tot) | $38.80 |
| **Bull Case** | 20% | +2.4% | 43.2% | $33,192M | **$85.54** (`+81.0%` / `+87.0%` tot) | $17.11 |
| **Prob-Weighted Expected Value** | **100%** | | | | | **$64.65 (+36.8%)** |

*(Arithmetic check: `0.20 × $43.70 + 0.60 × $64.67 + 0.20 × $85.54 = $8.74 + $38.80 + $17.11 = $64.65`, aligning within $0.02 of our $64.67 unrounded blended target.)*

### Key 12-Month Catalysts & Quantified Risks
1. **Q4 2026 Earnings & FY2027 Formal Guidance (Late January 2027):** Delivery of raised FY2026 guidance (1.1M–1.2M postpaid phone net adds, ~$22.5B FCF, ~4.0% Q4 Mobility & Broadband service growth, >32M fiber passings) and FY2027 guidance showing clean post-restructuring GAAP EPS inflection ($4.86+ GAAP / $5.15+ Adj. EPS).
2. **Frontier Fiber Synergy & Convergence Proof Points (H1–H2 2027):** Early run-rate tracking toward >$1.0B Frontier cost synergies by 2028, accelerating 1-Gig fiber penetration across Frontier's 25-state footprint, and wireless+fiber converged churn compression.
3. **Accelerated Share Repurchases & Net Unsecured Deleveraging (Ongoing 2026–2027):** Execution of $4.5B FY2026 and $5.0B FY2027 buybacks (under the $25B authorization) alongside Net Unsecured Debt / Adjusted EBITDA crossing below **2.2x** in FY2027E.
4. **BT International Wireline JV Closing (2027):** Regulatory closing removes low-margin international wireline drag from Verizon's financial profile.
5. **Key Downside Risks:** Re-ignition of U.S. wireless promotional subsidy war (-$6–$10/sh impact in Bear Case), 10Y Treasury yields spiking +100 bps toward ~6.0% (-$15.88/sh DCF sensitivity at +100 bps WACC), or Frontier fiber CapEx overruns/integration delays.
