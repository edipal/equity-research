**DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**

# VALUATION ANALYSIS: Prologis, Inc. (NYSE: PLD)

**Date:** November 28, 2026  
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`  
**Rating:** **HOLD** *(Standardized Scale: Buy ≥ +15.0% | Hold -10.0% to +15.0% | Sell ≤ -10.0% 12M Expected Total Return)*  
**Current Share Price:** **$126.95** *(NYSE close as of November 27, 2026)*  
**12-Month Price Target:** **$134.00** *(+5.6% Price Upside | +3.4% Forward Dividend Yield | **+8.9% Expected 12M Total Return**)*  
**Scenario Range:** **Bear $119.34 (-6.0%) | Base $134.17 (+5.7%) | Bull $150.67 (+18.7%)** *(Probability-Weighted Expected Value: **$134.50**)*

---

## 1. Executive Valuation Summary

We initiate coverage on **Prologis, Inc. (NYSE: PLD)** on a standalone basis with a **HOLD** rating and a **12-month Price Target of $134.00**, implying **+5.6% price upside** and **+8.9% expected total return** (inclusive of the **$4.28/share / 3.37%** forward dividend yield) from the November 27, 2026 closing price of **$126.95**.

Prologis is indisputably a wide-moat global real estate franchise (A2/A credit rating, 1.23 billion sq ft O&M footprint across 20 countries, 16% remaining lease mark-to-market worth ~$780 million of embedded NOI, $650M+ asset-light Strategic Capital fees, 5.8 GW data-center power pipeline, and pending £14.0 billion SEGRO plc European expansion). However, with the **10-year U.S. Treasury yield at 4.94%** (November 27, 2026) keeping REIT discount rates elevated (**8.27% WACC**) and industrial cap rates near **5.0%–5.5%**, PLD's current valuation (**20.2x FY2026E Core FFO of $6.27/sh**, **19.1x FY2027E Core FFO of $6.64/sh**, and **17.2x FY2027E EV/Prologis-Share Adjusted EBITDA**) already captures most of its steady **~6%–7% Core FFO/share CAGR** through FY2030E. For long-term investors seeking an asymmetric entry point (≥15% expected total return), a pullback toward our **~$115.00 attractive entry zone** (~17.3x FY2027E Core FFO) or a 50–75 bps decline in 10-year Treasury yields would unlock a compelling **Buy** setup.

### Multi-Methodology Valuation Reconciliation (`Valuation Summary` Tab)

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight (%) | Weighted Base ($/sh) | Upside vs. $126.95 |
|---|---:|---:|---:|---:|---:|---:|
| **DCF — Perpetuity Growth** (8.27% WACC, 3.00% g) | $101.85 | $118.82 | $141.40 | 15% | $17.82 | -6.4% |
| **DCF — Exit Multiple** (18.0x FY30E Consol. EBITDA) | $115.28 | $124.96 | $135.03 | 10% | $12.50 | -1.6% |
| **Trading Comps — P / FY27E Core FFO** (18.0x–20.0x–22.0x) | $117.70 | $132.87 | $146.16 | 30% | $39.86 | +4.7% |
| **Trading Comps — EV / FY27E Adj. EBITDA** (17.5x–19.0x–20.5x) | $129.53 | $143.88 | $158.23 | 25% | $35.97 | +13.3% |
| **Private-Market NAV** (5.75% / 5.25% / 4.75% Cap Rate) | $121.41 | $140.09 | $162.79 | 20% | $28.02 | +10.4% |
| *Memo Cross-Check: P / FY27E AFFO (21.5x–23.5x–25.5x)* | *$127.93* | *$139.80* | *$151.73* | *0%* | *$0.00* | *+10.1%* |
| **Blended 12-Month Target Price (Unrounded)** | **$119.34** | **$134.17** | **$150.67** | **100%** | **$134.17** | **+5.7%** |
| **12-Month Price Target (Rounded)** | — | **$134.00** | — | — | — | **+5.6%** |

*Source: Draft financial model (`PLD_Financial_Model_2026-11-28.xlsx`, audited via `recalc_xlsx.py` and `validate_dcf.py` on November 28, 2026). All forward projections tagged `[ASSUMPTION]`.*

**Methodology Weighting Rationale:** For institutional REITs—especially an UPREIT with **$11.51 billion** of GAAP carrying value in 10 unconsolidated co-investment ventures whose fair market value materially exceeds depreciated historical book cost—relying solely on a consolidated GAAP DCF understates unconsolidated venture NAV by ~$5–$6/share. Accordingly, we weight **P/FY27E Core FFO (30%)** and **EV/FY27E Prologis-Share Adjusted EBITDA (25%)** alongside **Private-Market NAV (20%)** (all of which fully capture Prologis's proportionate share of unconsolidated ventures) and **Consolidated DCF (25% combined: 15% Perpetuity + 10% Exit Multiple)**.

---

## 2. Discounted Cash Flow (DCF) Analysis (`WACC` & `DCF` Tabs)

### WACC Build — 3-Tranche Gross Capitalization (`E + D + P`)

| Component | Value | Weight (%) | Cost (%) | Source / Rationale |
|---|---:|---:|---:|---|
| Market Value of Equity (`E`) | $123,657.6M | 77.02% | 9.31% | $126.95 × 974.065M diluted shares/OP units (Q3 2026 10-Q) |
| Total Gross Debt (`D`) | $36,832.5M | 22.94% | 4.79% | Q3 2026 10-Q gross debt; 5.10% pre-tax Kd × (1 - 6.0% REIT tax) |
| Series Q Preferred Stock (`P`) | $63.9M | 0.04% | 8.54% | Q3 2026 10-Q (1.279M shares × $50 liquidation preference) |
| **Total Gross Capitalization** | **$160,554.0M** | **100.00%** | **8.27%** | **Gross-cap WACC (`DCF_WACC`); 3P NCI deducted in bridge** |

- **Cost of Equity (`Ke = 9.31%`):** Built via CAPM using the live **4.94%** 10-year U.S. Treasury yield (`^TNX`, Nov 27, 2026), **4.75%** implied Equity Risk Premium `[ASSUMPTION]`, and **0.92** blended equity beta `[ASSUMPTION]` (blending PLD's 2-year weekly Blume-adjusted beta of **0.79** with the industrial REIT peer median of **0.99**; raw 5-year monthly beta of 1.29 reflects the 2022–2023 rate-shock outlier).
- **After-Tax Cost of Debt (`4.79%`):** Reflects **5.10%** marginal multi-currency A2/A unsecured borrowing cost `[ASSUMPTION]` (Prologis closed $1.3B of global debt at 4.0% blended in Q3 2026 across USD/EUR/JPY; USD 10Y A-rated REIT bonds yield ~5.8%) tax-effected at Prologis's **6.0%** effective REIT tax rate (TRS and foreign subsidiaries; parent REIT dividends are tax-exempt).

### 5-Year Explicit Unlevered Free Cash Flow (UFCF) Projections (`Base Case`, $M)

In accordance with institutional REIT steady-state DCF conventions, explicit Consolidated UFCF starts from **Consolidated Operating Income including Recurring Realized Development Gains** (with SBC fully expensed as a real economic cost), deducts cash taxes at 6.0%, adds back D&A, deducts recurring maintenance CapEx (**Property Improvements + Turnover Costs / Leasing Commissions**), and adjusts for operating working capital changes. Discretionary growth development and acquisition CapEx are excluded from steady-state maintenance CapEx because Prologis self-funds expansion via capital recycling and co-investment venture contributions.

| DCF Line Item ($M) | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E |
|---|---:|---:|---:|---:|---:|
| Total Consolidated Revenue | $9,556.6 | $10,346.2 | $11,163.0 | $11,982.8 | $12,819.1 |
| GAAP Operating Income (IS Row 21) | $4,741.7 | $5,190.9 | $5,683.0 | $6,176.2 | $6,683.0 |
| Less: Non-Recurring Other Disposition Gains | ($420.0) | ($300.0) | ($300.0) | ($300.0) | ($300.0) |
| Recurring Core EBIT incl. Dev Gains (DCF Basis) | $4,321.7 | $4,890.9 | $5,383.0 | $5,876.2 | $6,383.0 |
| Less: Cash Income Taxes (6.0%) | ($259.3) | ($293.5) | ($323.0) | ($352.6) | ($383.0) |
| **NOPAT** | **$4,062.4** | **$4,597.4** | **$5,060.1** | **$5,523.6** | **$6,000.0** |
| Plus: Depreciation & Amortization | $2,863.4 | $3,018.4 | $3,142.2 | $3,269.9 | $3,398.3 |
| Less: Recurring CapEx (Prop Imp + Turnover) | ($863.5) | ($934.3) | ($1,007.2) | ($1,079.7) | ($1,153.2) |
| Working Capital Cash Flow | ($15.3) | ($15.8) | ($16.3) | ($16.4) | ($16.7) |
| **Unlevered Free Cash Flow (UFCF)** | **$6,047.0** | **$6,665.6** | **$7,178.7** | **$7,697.4** | **$8,228.4** |
| Mid-Year Discount Period (`t - 0.5`) | 0.50 | 1.50 | 2.50 | 3.50 | 4.50 |
| **PV of Explicit UFCF (@ 8.27% WACC)** | **$5,811.3** | **$5,897.3** | **$5,866.5** | **$5,810.2** | **$5,737.0** |

*Source: Draft model (`PLD_Financial_Model_2026-11-28.xlsx`, `DCF` tab) `[ASSUMPTION]`.*

### Terminal Value, TV Concentration Disclosure & Enterprise-to-Equity Bridge

- **PV of Explicit 5-Year UFCF:** **$29,122.3 million**.
- **Perpetuity Growth Method (`g = 3.00%`, mid-year `t = 4.5` discounting):** Undiscounted TV = `$8,228.4M × 1.03 / (8.27% - 3.00%) = $160,234.9M` → **PV of TV = $112,048.0M** → **Implied EV = $141,170.3M** (`TV % of EV = 79.4%`).
- **Exit Multiple Cross-Check (`18.0x` FY30E Consolidated EBITDA of `$9,781.3M`, strict end-of-year `t = 5.0` discounting):** Undiscounted TV = `$175,626.6M` → **PV of TV = $118,025.4M** → **Implied EV = $147,147.7M** (`TV % of EV = 80.2%`).
- **TV Concentration Diagnostic Disclosure:** At **79.4%**, PV of Terminal Value exceeds the 50%–70% mature-company diagnostic benchmark flagged by `validate_dcf.py`. We intentionally retain our fundamental WACC (`8.27%`) and terminal growth (`3.00%`) rather than tuning assumptions to suppress the warning. Long-lived real estate assets (50+ year economic lives, perpetual infill land) structurally derive ~75%–85% of enterprise value beyond Year 5; we mitigate terminal-value sensitivity by weighting DCF at 25% and anchoring 75% on near-term FY2027E Core FFO, Adjusted EBITDA, and Private-Market NAV.
- **Enterprise-to-Equity Bridge (`Q3 2026 Balance Sheet`):**
  - Less: Total Gross Debt (`-$36,832.5M`; ASC 842 operating lease liabilities excluded as rent is already expensed)
  - Less: Series Q Preferred Stock (`-$63.9M`)
  - Less: Third-Party Consolidated Venture NCI (`-$3,312.1M`; exchangeable OP units of `$1,120.5M` / 19.068M units are included in the diluted share denominator to avoid double-counting)
  - Plus: Cash & Equivalents (`$2,273.5M`) + Short-Term Investments (`$1,000.0M`) = `+$3,273.5M`
  - Plus: Investments in Unconsolidated Co-Investment Ventures at GAAP Carrying Value (`+$11,505.5M` — conservative floor vs. estimated `$16–$18B` fair market NAV)
  - **Net Bridge Adjustment:** `-$25,429.5M`
  - **Implied Equity Value:** **$115,740.8M** (Perpetuity) / **$121,718.2M** (Exit Multiple) ÷ **974.065M** diluted shares/units = **$118.82/sh** (Perpetuity) / **$124.96/sh** (Exit Multiple).

### Centered 5×5 DCF Sensitivity Matrix (WACC vs. Terminal Growth Rate `g`, $/sh)

| WACC \ Terminal `g` | 2.50% | 2.75% | **3.00% (Base)** | 3.25% | 3.50% |
|---|---:|---:|---:|---:|---:|
| **7.27%** (-100 bps) | $136.35 | $143.97 | $152.49 | $162.07 | $172.92 |
| **7.77%** (-50 bps) | $121.02 | $127.14 | $133.89 | $141.40 | $149.78 |
| **8.27% (Base)** | $108.35 | $113.35 | **[$118.82]** | $124.84 | $131.49 |
| **8.77%** (+50 bps) | $97.70 | $101.85 | $106.36 | $111.28 | $116.67 |
| **9.27%** (+100 bps) | $88.63 | $92.12 | $95.89 | $99.98 | $104.42 |

*Key Takeaway:* Every **-50 bps decline in WACC** (e.g., if 10-year U.S. Treasury yields ease from 4.94% toward ~4.30%) lifts Prologis's Perpetuity DCF fair value by **+$15.07/sh (+12.7%)**—illustrating why PLD acts as a high-quality duration proxy on long-term interest rates.

---

## 3. Comparable Public REIT Analysis (`Comparable Companies` Tab)

We benchmark Prologis against **8 institutional public REITs** spanning pure-play U.S. industrial peers (`REXR`, `FR`, `EGP`, `STAG`, `TRNO`), cold-storage logistics (`COLD`), and global digital-infrastructure/data-center REITs (`EQIX`, `DLR`) to reflect PLD's dual logistics + 5.8 GW data-center profile (market prices as of November 27, 2026; FFO/AFFO anchored on Q3 2026 earnings releases):

| Ticker | Sub-Sector | Price ($) | Mkt Cap ($M) | EV ($M) | P / FY26E FFO | P / NTM FFO | P / NTM AFFO | EV / NTM EBITDA | Implied Cap Rate |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **REXR** | SoCal Industrial | $36.64 | $7,979 | $10,823 | 15.1x | 14.8x | 17.9x | 17.6x | 6.0% |
| **FR** | Coastal/US Industrial | $55.31 | $7,579 | $10,291 | 17.7x | 16.6x | 19.9x | 15.0x | 5.8% |
| **EGP** | Sunbelt Shallow-Bay | $199.81 | $10,745 | $12,574 | 20.7x | 19.3x | 22.6x | 20.3x | 5.1% |
| **STAG** | US Diversified Ind. | $37.68 | $7,414 | $10,899 | 14.2x | 13.6x | 15.8x | 14.1x | 6.4% |
| **TRNO** | Coastal Infill Ind. | $66.58 | $7,307 | $8,117 | 23.1x | 21.6x | 25.1x | 14.6x | 4.8% |
| **COLD** | Cold-Storage Ind. | $16.04 | $4,602 | $8,103 | 11.1x | 10.6x | 12.2x | 9.6x | 7.5% |
| **EQIX** | Global Data Centers | $984.87 | $97,491 | $121,556 | 23.7x | 21.5x | 22.4x | 21.5x | 4.7% |
| **DLR** | Hyperscale Data Ctr | $167.16 | $64,355 | $87,270 | 20.1x | 18.8x | 22.0x | 26.1x | 4.8% |
| **PLD** | **Global Ind. + DC** | **$126.95** | **$123,658** | **$160,593** | **20.2x** | **19.1x** | **21.3x** | **17.2x** | **5.7%** |
| *Max* | *8 Peers* | — | *$97,491* | *$121,556* | *23.7x* | *21.6x* | *25.1x* | *26.1x* | *7.5%* |
| *75th Pct* | *8 Peers* | — | *$24,147* | *$31,248* | *21.3x* | *19.9x* | *22.5x* | *20.6x* | *6.1%* |
| ***Median*** | ***All 8 Peers*** | — | ***$7,779*** | ***$10,861*** | ***18.9x*** | ***17.7x*** | ***20.9x*** | ***16.3x*** | ***5.4%*** |
| *25th Pct* | *8 Peers* | — | *$7,387* | *$9,747* | *14.9x* | *14.5x* | *17.4x* | *14.5x* | *4.8%* |
| *Min* | *8 Peers* | — | *$4,602* | *$8,103* | *11.1x* | *10.6x* | *12.2x* | *9.6x* | *4.7%* |
| *Median* | *Core 5 Ind. REITs* | — | *$7,579* | *$10,823* | *17.7x* | *16.6x* | *19.9x* | *15.0x* | *5.8%* |

*Source: Yahoo Finance closing prices (November 27, 2026), peer Q3 2026 earnings releases, draft model estimates `[ASSUMPTION]`.*

**Premium Justification:** We apply **20.0x FY2027E Core FFO ($6.64/sh → $132.87)** and **19.0x FY2027E Prologis-Share Adjusted EBITDA ($9,320.2M → $143.88)**—a justified ~10%–15% premium over the 8-peer median (17.7x NTM FFO / 16.3x EV/EBITDA) given Prologis's unmatched $238B scale, A2/A debt cost advantage, Strategic Capital fee stream, and 5.8 GW data-center pipeline—while remaining below pure-play data center REITs (EQIX 21.5x / DLR 26.1x EV/EBITDA) and ultra-infill coastal peer TRNO (21.6x NTM FFO).

---

## 4. Private-Market Net Asset Value (NAV) Cross-Check (`Valuation Summary` Tab)

| NAV Component (FY2027E Run-Rate, $M) | Bear (5.75% Cap) | Base (5.25% Cap) | Bull (4.75% Cap) |
|---|---:|---:|---:|
| FY2027E Prologis-Share Operating Property NOI | $8,400.4 | $8,400.4 | $8,400.4 |
| Implied Operating Real Estate Value (`NOI / Cap Rate`) | $146,094.3 | $160,008.1 | $176,851.0 |
| Plus: Strategic Capital Fee Platform (`12x / 15x / 18x` FY27E SC NOI) | $5,103.3 | $6,379.2 | $7,655.0 |
| Plus: Land Bank, Dev CIP ($8.0B) & 5.8 GW DC Power Bank (`$2.5B–$9.5B`) | $10,500.0 | $13,500.0 | $17,500.0 |
| **Gross Asset Value (GAV)** | **$161,697.6** | **$179,887.2** | **$202,006.0** |
| Less: Consol. Net Debt, Pref & 3P NCI ($36.9B) + Est. Share JV Debt ($6.5B) | ($43,435.0) | ($43,435.0) | ($43,435.0) |
| **Implied Net Asset Value (NAV, $M)** | **$118,262.6** | **$136,452.2** | **$158,571.0** |
| **Implied NAV per Diluted Share ($/sh)** | **$121.41** | **$140.09** | **$162.79** |

*Source: Draft model (`Valuation Summary` tab) `[ASSUMPTION]`. Base cap rate of 5.25% aligns closely with PLD's actual Q3 2026 disposition cap rate (5.1%) and FY2025 dispositions (5.0%).*

At **$126.95**, PLD trades at an approximate **~9% discount to our $140.09 Base NAV**—modestly attractive for long-term holders, though consistent with historical public REIT discounts when 10-year Treasury yields hover near 5%.

---

## 5. Scenario Probability-Weighted Cross-Check & SEGRO Pro Forma Note

| Scenario | Probability | FY25–30E Rev CAGR | FY30E Core FFO/sh | Implied Target ($/sh) | Weighted Contrib. |
|---|---:|---:|---:|---:|---:|
| **Bear Case** | 20% | 5.6% | $7.05 | $119.34 | $23.87 |
| **Base Case** | 60% | 7.8% | $7.89 | $134.17 | $80.50 |
| **Bull Case** | 20% | 9.7% | $8.85 | $150.67 | $30.13 |
| **Probability-Weighted Expected Value** | **100%** | — | — | — | **$134.50** |

*Arithmetic check: `0.20 × $119.34 + 0.60 × $134.17 + 0.20 × $150.67 = $23.87 + $80.50 + $30.13 = $134.50` — closely corroborating our **$134.00** 12-month Price Target.*

**Pending SEGRO plc Acquisition Cross-Check (Not Consolidated in Standalone Base):** Following SEGRO shareholders' 98.1% approval on September 28, 2026, closing of the £14.0 billion (~$18.8 billion) SEGRO acquisition in H1 2027 will add £21.7B of European urban logistics and Slough data-center AUM (lifting combined AUM to ~$269B). Given the 14.4% premium paid over SEGRO's EPRA NTA (902p) and ~39% share-price premium, initial Year-1 Core FFO accretion is likely modest (~1%–2% `[ASSUMPTION]` once G&A synergies and debt mark-to-market settle), while long-term European rent-growth and Slough power-bank optionality reinforce our Bull Case ($150.67).

---

## 6. Key Catalysts & Risks to Price Target

### Upcoming Catalysts (Next 12–18 Months)
1. **FY2026 Full-Year Results & Initial FY2027 Guidance (January 2027):** Confirmation of FY2026 Core FFO ($6.25–$6.29/sh) and visibility into FY2027E Cash SSNOI (5.5%–6.5%), occupancy inflection (>96%), and Southern California leasing recovery.
2. **SEGRO plc Regulatory Clearances, UK Court Sanction & Closing (H1 2027):** Formal completion of the £14B combination, London Stock Exchange secondary listing, and management's quantified synergy and pro forma Core FFO accretion guidance.
3. **Hyperscale Data Center LOI Conversions & Potential Dedicated Data Center Fund (2027):** Converting the ~1.0 GW of active data-center LOIs into firm pre-leased development starts and/or launching a third-party Strategic Capital Data Center co-investment vehicle.
4. **Macro Interest-Rate Inflection (2027):** Any 50–100 bps retreat in the 10-year U.S. Treasury yield from 4.94% toward ~4.00%–4.25% would immediately catalyze multiple expansion (+1.5x–2.5x P/FFO) and lift DCF fair value by +$15–$30/share.

### Key Risks to Target Price
- **Upside Risks (to Bull $150.67):** Faster Fed/Treasury yield easing below 4.25%; rapid 5.8 GW data-center monetization at >30% development margins; stronger-than-expected U.S. industrial rent re-acceleration as 2026–2027 supply hits multi-year lows.
- **Downside Risks (to Bear $119.34):** 10-year Treasury yields breaking persistently above 5.25%–5.50% (driving industrial cap rates to 5.75%+ and accelerating refinancing drag); severe U.S./global import tariff shock depressing West Coast port throughput; SEGRO integration or UK regulatory setbacks.

---
*End of Task 3 Valuation Analysis — `DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)`*
