**DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)**

# VALUATION ANALYSIS: BioMarin Pharmaceutical Inc. (NASDAQ: BMRN)

- **Date:** November 30, 2026
- **Market Anchor Date:** November 30, 2026 (`NASDAQ: BMRN` Close: **$65.05**)
- **Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`
- **Companion Financial Model:** `research/companies/BMRN/models/BMRN_Financial_Model_2026-11-30.xlsx`

---

## 1. EXECUTIVE VALUATION SUMMARY & RECOMMENDATION

| Valuation Metric | Value | Notes / Source |
|---|---:|---|
| **Investment Rating** | **Buy** | Standardized scale: Buy `>= +15.0%` \| Hold `-10.0% to +15.0%` \| Sell `<= -10.0%` |
| **Current Share Price (2026-11-30)** | **$65.05** | NASDAQ close 2026-11-30 (52-Week Range: `$49.26 – $70.98`) |
| **12-Month Target Price (Headline)** | **$84.00** | Rounded from `$84.22` blended target (`50% DCF / 25% EV/EBITDA / 25% Fwd P/E`) |
| **Implied 12-Month Return** | **+29.1%** | Capital appreciation (`0.0%` dividend yield) |
| **Fully Diluted Shares (TSM)** | **199.885M** | `193.677M` basic (Q3'26 10-Q) + `6.208M` unvested RSUs/PRSUs (`5.643M` options OTM at `$81.77`) |
| **Market Capitalization (Diluted)** | **$13,002.5M** | `$65.05 × 199.885M` diluted shares |
| **Total Gross Debt (Q3 2026A)** | **$4,173.7M** | Carrying value (`$658.7M` ST + `$3,515.0M` LT; `$4,235.0M` principal; Q3'26 10-Q Note 7) |
| **Cash & Marketable Securities** | **$736.0M** | Cash & equivalents as of Sept 30, 2026 (`$0.0M` ST/LT marketable securities) |
| **Enterprise Value (Current EV)** | **$16,440.2M** | Market Cap + Gross Debt (`$4,173.7M`) - Cash (`$736.0M`); `$0` Pref / NCI / Eq. Inv. |
| **Base WACC / Terminal Growth (g)** | **8.70% / 2.00%** | Gross-cap WACC (`4.923%` Rf, `0.95` β, `5.25%` ERP, `6.30%` pre-tax Kd) |
| **Bear / Base / Bull DCF Targets** | **$52.43 / $93.24 / $143.36** | Probability-Weighted Expected Value (`25% / 55% / 20%`): **$93.07 (+43.1%)** |

**Core Valuation Thesis:** We initiate coverage on **BioMarin Pharmaceutical Inc. (`BMRN`)** with a **Buy** rating and a **12-Month Target Price of $84.00** (implying **+29.1%** upside from the November 30, 2026 close of `$65.05`). At `11.0x` FY2027E Non-GAAP Diluted EPS (`$5.93`) and `11.3x` FY2027E EV/GAAP EBITDA (`$1,457.3M`), the market values BioMarin at a steep ~31% discount to profitable rare-disease biopharma peers (`16.1x` forward P/E, `16.3x` EV/EBITDA) — effectively pricing in a severe achondroplasia cliff from BridgeBio's oral `infigratinib` (expected U.S. launch early-to-mid 2027) while ignoring three fundamental value drivers: (1) **Portfolio Diversification via Amicus Therapeutics** (`GALAFOLD` and `POMBILITI + OPFOLDA` push Metabolic Conditions to `73.0%` of FY2027E revenue, lowering `VOXZOGO` concentration from `28.8%` to `23.8%`); (2) **Built-In Skeletal Conditions Offsets** (May 30, 2027 FDA PDUFA for `VOXZOGO` in hypochondroplasia + high-margin `20%` U.S. / `18%` ex-U.S. `Yuviwel` settlement royalties from Ascendis Pharma through May 2030); and (3) **Rapid Free Cash Flow Deleveraging** (`$1.14B` FY2027E Levered FCF scaling to `$1.87B` by FY2031E, reducing Gross Debt / GAAP EBITDA from `5.75x` FY2026E to `2.31x` FY2027E and turning **Net Cash by FY2029E**). Even after strictly expensing Stock-Based Compensation (`$228M–$240M/yr`) in DCF UFCF and applying conservative 15%–25% peer multiple discounts, our blended methodology supports `$84.00/sh` with an asymmetric `~2.2:1` bull-to-bear risk/reward skew (`+$78.31` Bull upside vs. `-$12.62` Bear downside).

---

## 2. WEIGHTED AVERAGE COST OF CAPITAL (WACC) BUILD

Per institutional gross-capitalization conventions (`E + D + P`, strictly avoiding negative Net Debt weights), we calculate BioMarin's WACC at **8.70%** (`8.6964%`) as of November 30, 2026:

| WACC Component | Symbol | Value | Basis / Source |
|---|---|---:|---|
| Risk-Free Rate (10-Year U.S. Treasury) | `Rf` | **4.92%** | Live `^TNX` close on 2026-11-30 (`4.923%`) |
| Re-Levered Fundamental Equity Beta | `β` | **0.95** | `[ASSUMPTION]` Reflects post-Amicus `24.3%` debt/cap & oral competition (raw 5Y `0.23` / Blume `0.45` understated) |
| Equity Risk Premium | `ERP` | **5.25%** | `[ASSUMPTION]` Standard institutional U.S. equity risk premium |
| **Cost of Equity (`Rf + β × ERP`)** | **`Ke`** | **9.91%** | `4.923% + (0.95 × 5.25%)` |
| Pre-Tax Marginal Cost of Debt | `Kd` | **6.30%** | `[ASSUMPTION]` Blends 5.50% 2034 Notes (~6.65% YTM at 93.3) & SOFR+margin TLA/TLB (Q3'26 10-Q Note 7) |
| Long-Term Marginal Tax Rate | `t` | **22.00%** | `[ASSUMPTION]` 21% U.S. federal + state offset by Ireland IP & Orphan Drug credits |
| **After-Tax Cost of Debt (`Kd × (1 - t)`)** | **`Kd(1-t)`** | **4.91%** | `6.30% × (1 - 22.0%)` |
| Market Capitalization (`E`) / Weight (`We`) | `E / We` | **$13,002.5M / 75.70%** | `$65.05 × 199.885M` fully diluted shares |
| Total Gross Debt (`D`) / Weight (`Wd`) | `D / Wd` | **$4,173.7M / 24.30%** | Q3 2026A carrying value (`$4,235.0M` face value); `$0` Preferred (`Wp = 0.00%`) |
| **Weighted Average Cost of Capital** | **`WACC`** | **8.70%** | `(75.70% × 9.91%) + (24.30% × 4.91%)` = **8.6964%** |

---

## 3. DISCOUNTED CASH FLOW (DCF) VALUATION

### Explicit 5-Year Unlevered Free Cash Flow (FY2027E–FY2031E, Base Case `[ASSUMPTION]`)

Because our valuation anchor date is November 30, 2026 (11 months into FY2026), we anchor explicit DCF projections on the five full forward fiscal years **FY2027E–FY2031E** (with FY2026E shown as the transition base year reflecting 8 months of Amicus ownership and `$357.7M` of Alesta/`BMN 450` one-time IPR&D). **Stock-Based Compensation (`$234M–$240M/yr`) is strictly expensed inside GAAP EBIT and NEVER added back to UFCF**, whereas non-cash intangible amortization (`$400M–$402M/yr` from the `$4.45B` Amicus commercial intangibles) and PP&E depreciation (`$102M–$118M/yr`) are properly added back as non-cash D&A.

| UFCF Build ($M) | FY2026E (Ref) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 5Y CAGR / Sum |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Total Revenues** | **$3,870.2** | **$4,343.8** | **$4,610.9** | **$4,860.6** | **$5,038.1** | **$5,198.6** | **6.1%** |
| Gross Profit (GAAP) | $3,065.2 | $3,466.4 | $3,702.5 | $3,917.7 | $4,070.8 | $4,210.8 | — |
| *GAAP Gross Margin %* | *79.2%* | *79.8%* | *80.3%* | *80.6%* | *80.8%* | *81.0%* | — |
| Less: R&D (Recurring, incl. SBC) | — | $(842.7) | $(876.1) | $(913.8) | $(937.1) | $(961.7) | — |
| Less: SG&A (incl. SBC & Integration) | — | $(1,268.4) | $(1,254.2) | $(1,283.2) | $(1,299.8) | $(1,325.6) | — |
| Less: Intangible Asset Amortization | — | $(402.0) | $(402.0) | $(402.0) | $(402.0) | $(400.0) | — |
| **Operating Income (GAAP EBIT)** | **$352.2** | **$953.3** | **$1,170.3** | **$1,318.7** | **$1,431.9** | **$1,523.5** | **12.4%** |
| *Memo: Non-GAAP Operating Margin %* | *28.2%* | *39.2%* | *40.7%* | *41.0%* | *41.6%* | *41.9%* | — |
| Less: Cash Taxes on EBIT (at `22.0%`) | — | $(209.7) | $(257.5) | $(290.1) | $(315.0) | $(335.2) | — |
| **NOPAT** | — | **$743.6** | **$912.8** | **$1,028.6** | **$1,116.9** | **$1,188.3** | — |
| Plus: Total D&A (PP&E + Amicus Amort.) | — | $504.0 | $508.0 | $512.0 | $516.0 | $518.0 | — |
| *Memo: GAAP EBITDA (SBC Expensed)* | *$724.2* | *$1,457.3* | *$1,678.3* | *$1,830.7* | *$1,947.9* | *$2,041.5* | *8.8%* |
| Less: Capital Expenditures (CapEx) | — | $(121.6) | $(124.5) | $(126.4) | $(126.0) | $(130.0) | — |
| Less: Change in Net Working Capital (ΔNWC) | — | $(73.2) | $12.3 | $(9.0) | $(1.4) | $5.7 | — |
| **Unlevered Free Cash Flow (UFCF)** | — | **$1,052.7** | **$1,308.7** | **$1,405.2** | **$1,505.5** | **$1,582.0** | **10.7%** |
| Mid-Year Discount Period (`t - 0.5`) | — | 0.50 | 1.50 | 2.50 | 3.50 | 4.50 | — |
| Discount Factor (`1 / (1 + 8.6964%)^t`) | — | 0.9592 | 0.8824 | 0.8118 | 0.7469 | 0.6871 | — |
| **PV of Explicit UFCFs ($M)** | — | **$1,009.7** | **$1,154.8** | **$1,140.8** | **$1,124.4** | **$1,087.0** | **$5,516.7** |

### Enterprise-to-Equity Valuation Bridge & Exit Multiple Cross-Check

- **Perpetuity Growth Method (Primary DCF, `g = 2.00%`, Mid-Year `t = 4.5` Discounting):**
  - Undiscounted Terminal Value = `$1,582.0M × (1.020) / (0.086964 - 0.020) = $24,097.7M`
  - Present Value of Terminal Value (at `t = 4.5`) = `$24,097.7M × 0.6871 = $16,558.0M`
  - **Implied Enterprise Value** = `$5,516.7M + $16,558.0M = $22,074.8M`
  - **Terminal Value % of EV Disclosure:** `75.0%` (`$16,558.0M / $22,074.8M`). This sits modestly above the `50%–70%` mature-company diagnostic benchmark due to BioMarin's multi-year post-Amicus margin/FCF expansion (`$1,053M` FY27E → `$1,582M` FY31E) and long-duration orphan biologic cash flows. Per research discipline, we **do not** artificially tune WACC or `g` to force TV/EV below `70%`; instead, we cross-check rigorously via Exit Multiple DCF and Trading Comps.
  - Less: Total Gross Debt (`$4,173.7M`, Q3 2026A BS; ASC 842 operating leases excluded to avoid double-counting) + Cash & Marketable Securities (`$736.0M`) - Preferred (`$0`) - NCI (`$0`) + Equity Investments (`$0`) = **Implied Equity Value `$18,637.1M`**.
  - Divided by `199.885M` Fully Diluted TSM Shares = **`$93.24 / share`** (`+43.3%` vs. `$65.05`).
- **Exit Multiple Cross-Check (Strict End-of-Year `t = 5.0` Discounting):**
  - Applying an `11.5x` exit EV/EBITDA multiple (`~30%` below current rare-disease peer median `16.3x`) to FY2031E GAAP EBITDA (`$2,041.5M`) yields Undiscounted TV of `$23,477.1M`. Discounted strictly at `N = 5.0` (`1 / 1.086964^5 = 0.6591`) → PV of Exit TV = `$15,472.6M`, Implied EV = `$20,989.4M`, Implied Equity Value = `$17,551.7M`, or **`$87.81 / share`** (`+35.0%` upside) — closely corroborating our `$93.24` perpetuity valuation! (Note: Our perpetuity TV implies a `12.3x` compounded EOY FY2031E EV/EBITDA exit multiple.)

### Live 5×5 DCF Sensitivity Matrix — Implied Share Price (`WACC × Terminal Growth g`)

| WACC \ Terminal `g` | **1.00%** | **1.50%** | **2.00% (Base)** | **2.50%** | **3.00%** |
|---|---:|---:|---:|---:|---:|
| **7.70%** (`-100 bps`) | $96.60 | $103.90 | $112.56 | $122.92 | $135.42 |
| **8.20%** (`-50 bps`) | $88.69 | $94.93 | $102.14 | $110.58 | $120.66 |
| **8.70% (Base)** | $81.81 | $87.11 | **[$93.24]** | $100.39 | $108.73 |
| **9.20%** (`+50 bps`) | $75.75 | $80.26 | $85.56 | $91.61 | $98.58 |
| **9.70%** (`+100 bps`) | $70.39 | $74.38 | $78.90 | $84.08 | $89.99 |

*DCF Perpetuity Valuation Range (`±50 bps WACC`, `±50 bps g`): **$80.26 – $93.24 – $110.58** per share. Notice that even at `9.70%` WACC and `1.00%` terminal growth, Base Case DCF (`$70.39`) remains above the current `$65.05` market price!*

---

## 4. COMPARABLE COMPANY ANALYSIS (RARE DISEASE & PROFITABLE BIOPHARMA PEERS)

We benchmark BioMarin against **10 commercial-stage rare-disease and profitable mid/large-cap biopharma peers** using live `yfinance` market data anchored to November 30, 2026 (Ascendis Pharma EUR financials converted at `1.0933` USD/EUR):

| Company (Ticker) | Price ($) | Market Cap ($M) | Enterprise Value ($M) | LTM Rev ($M) | Rev Gr % | EBITDA Mgn % | EV / LTM Rev | EV / LTM EBITDA | Fwd P/E (NTM) | FCF Yield % |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Vertex Pharmaceuticals (`VRTX`) | $517.73 | $131,264 | $131,439 | $12,952 | 11.8% | 39.4% | 10.1x | 25.8x | 26.0x | 1.8% |
| United Therapeutics (`UTHR`) | $554.35 | $23,609 | $21,541 | $3,188 | 4.1% | 42.4% | 6.8x | 15.9x | 17.4x | 1.9% |
| Alnylam Pharmaceuticals (`ALNY`) | $162.63 | $21,782 | $21,192 | $5,013 | 16.7% | 20.6% | 4.2x | 20.5x | 16.4x | 1.5% |
| Incyte Corporation (`INCY`) | $120.67 | $24,597 | $20,779 | $6,011 | 14.0% | 33.9% | 3.5x | 10.2x | 14.1x | 5.2% |
| argenx SE (`ARGX`) | $997.85 | $62,751 | $57,614 | $5,916 | 52.1% | 32.1% | 9.7x | 30.3x | 28.1x | 0.0% |
| Exelixis, Inc. (`EXEL`) | $67.38 | $16,442 | $15,712 | $2,497 | 10.2% | 41.3% | 6.3x | 15.2x | 15.8x | 4.6% |
| Jazz Pharmaceuticals (`JAZZ`) | $248.02 | $15,920 | $18,709 | $4,718 | 10.4% | 42.6% | 4.0x | 9.3x | 9.3x | 10.6% |
| Ascendis Pharma (`ASND`)* | $277.41 | $18,197 | $17,632 | $1,315 | 73.0% | 31.4% | 13.4x | 42.7x | 21.7x | 0.8% |
| Neurocrine Biosciences (`NBIX`) | $166.82 | $16,885 | $16,599 | $3,702 | 41.2% | 28.9% | 4.5x | 15.5x | 13.6x | 6.0% |
| Regeneron (`REGN`) | $969.60 | $100,303 | $93,709 | $16,896 | 36.3% | 33.4% | 5.5x | 16.6x | 13.4x | 2.6% |
| **Peer Maximum** | — | — | — | — | **73.0%** | **42.6%** | **13.4x** | **42.7x** | **28.1x** | **10.6%** |
| **Peer 75th Percentile** | — | — | — | — | **40.0%** | **40.8%** | **9.0x** | **24.5x** | **20.7x** | **5.1%** |
| **Peer Median** | — | — | — | — | **15.3%** | **33.6%** | **5.9x** | **16.3x** | **16.1x** | **2.2%** |
| **Peer 25th Percentile** | — | — | — | — | **10.7%** | **31.6%** | **4.3x** | **15.3x** | **13.7x** | **1.6%** |
| **Peer Minimum** | — | — | — | — | **4.1%** | **20.6%** | **3.5x** | **9.3x** | **9.3x** | **0.0%** |
| **BioMarin (`BMRN` FY2027E)** | **$65.05** | **$13,003** | **$16,440** | **$4,344** | **12.2%** | **33.5%** | **3.8x** | **11.3x** | **11.0x** | **8.8%** |

*Source: Yahoo Finance (`yfinance`) as of 2026-11-30; BMRN metrics linked to audited FY2027E full-year post-Amicus model (`Income Statement`, `Cash Flow Statement`, `DCF`). Note: BMRN's FY2026E GAAP/Non-GAAP metrics reflect only 8 months of Amicus ownership plus $357.7M non-recurring IPR&D; FY2027E represents the first clean full-year combined run-rate.*

**Multiple Selection & Peer-Discount Rationale `[ASSUMPTION]`:** BioMarin's FY2027E profile (`12.2%` revenue growth, `33.5%` GAAP EBITDA margin, `8.8%` FCF yield) aligns closely with profitable mid-cap peers (`UTHR`, `EXEL`, `NBIX`, `INCY`), yet trades near leveraged `JAZZ` (`9.3x`). To reflect BioMarin's temporary post-Amicus leverage (`2.31x` FY2027E gross leverage) and `VOXZOGO` oral competitive overhang conservatively, we apply a **~25% discount** to peer median EV/EBITDA (`12.0x` Base, `10.0x–14.0x` range on FY2027E GAAP EBITDA of `$1,457.3M` → **`$55.70 – $70.28 – $84.86/sh`**) and a **~15% discount** to peer median Forward P/E (`13.5x` Base, `11.5x–15.5x` range on FY2027E Non-GAAP EPS of `$5.93` → **`$68.23 – $80.10 – $91.96/sh`**).

---

## 5. BLENDED 12-MONTH PRICE TARGET & SCENARIO ANALYSIS

### Valuation Methodology Reconciliation (Football Field Inputs)

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base | Rationale |
|---|---:|---:|---:|---:|---:|---|
| **DCF — Perpetuity Growth (Mid-Year)** | $80.26 | **$93.24** | $110.58 | **50%** | $46.62 | Primary intrinsic value capturing multi-year deleveraging & synergies |
| **Trading Comps — EV / FY27E GAAP EBITDA** | $55.70 | **$70.28** | $84.86 | **25%** | $17.57 | `10.0x – 12.0x – 14.0x` FY27E EBITDA (~25% peer discount) |
| **Trading Comps — Fwd P/E (FY27E Non-GAAP)** | $68.23 | **$80.10** | $91.96 | **25%** | $20.02 | `11.5x – 13.5x – 15.5x` FY27E Non-GAAP EPS (~15% peer discount) |
| *DCF — Exit Multiple Cross-Check (EOY t=5.0)* | *$79.16* | *$87.81* | *$96.81* | *0%* | *$0.00* | *Cross-check (`11.5x` FY31E EBITDA discounted at `N=5.0`)* |
| *Trading Comps — EV / FY27E Revenue* | *$58.85* | *$74.06* | *$91.45* | *0%* | *$0.00* | *Cross-check (`3.5x – 4.2x – 5.0x` FY27E Revenue)* |
| *52-Week Trading Range (Reference Only)* | *$49.26* | *$65.05* | *$70.98* | *0%* | *$0.00* | *Market reference (`2026-05-18` low to `2026-08-12` high)* |
| **Blended 12-Month Target Price (Raw)** | **$71.11** | **$84.22** | **$99.50** | **100%** | **$84.22** | **Headline Rounded Target: $84.00 (+29.1% Upside → BUY)** |

*(Note: Precedent M&A transactions are omitted / assigned `0%` weight because BioMarin is currently an acquirer digesting Amicus Therapeutics rather than a near-term takeover target.)*

### Bear / Base / Bull Scenario Matrix & Probability-Weighted Expected Value

| Scenario | Probability | FY26E–31E Rev CAGR | FY31E GAAP EBIT % | FY31E Non-GAAP EBIT % | DCF Implied Price | Implied Return | Weighted Contrib. |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (Case = 1)** | 25% | 0.0% | 18.0% | 34.2% | **$52.43** | -19.4% | $13.11 |
| **Base Case (Case = 2)** | 55% | 6.1% | 29.3% | 41.9% | **$93.24** | +43.3% | $51.28 |
| **Bull Case (Case = 3)** | 20% | 10.6% | 38.0% | 48.4% | **$143.36** | +120.4% | $28.67 |
| **Probability-Weighted EV** | **100%** | **5.5%** | **28.2%** | **41.3%** | **$93.07** | **+43.1%** | **$93.07** |

- **Bear Case (`$52.43`, `-19.4%`):** BridgeBio's oral `infigratinib` rapidly captures U.S. and EU achondroplasia share (`VOXZOGO` falls `-5%` to `-10%/yr` to `$696M` by FY31E), HCH approval is delayed or modest, Amicus synergies fall short (`34.2%` FY31E Non-GAAP EBIT margin), and terminal `g = 1.50%`. Notably, the `$52.43` Bear floor aligns closely with BioMarin's 52-week trough (`$49.26`), demonstrating robust downside cushioning from the `73%` Metabolic Conditions core and `Yuviwel` royalties.
- **Base Case (`$93.24` DCF / `$84.00` Blended Target, `+29.1%`):** `VOXZOGO` HCH approval (May 30, 2027) and ex-U.S. demand offset U.S. achondroplasia oral pressure (`VOXZOGO` grows modestly from `$1,000M` to `$1,137M` by FY31E); `GALAFOLD` (`$785M`) and `POMBILITI + OPFOLDA` (`$415M`) scale cleanly; `$280M` GAAP synergies lift Non-GAAP operating margins to `40.7%` (FY28E) and `41.9%` (FY31E); Gross Leverage falls to `2.31x` in FY27E and `0.98x` by FY30E.
- **Bull Case (`$143.36`, `+120.4%`):** `VOXZOGO` becomes a blockbuster in HCH while `BMN 333` defends CNP leadership (`$1,605M` Skeletal Conditions by FY31E), `POMBILITI + OPFOLDA` reaches `$575M`, `BMN 820` (FSGS) and `BMN 440` (oral HPP) succeed clinically (`$380M` risk-adjusted pipeline by FY31E), and Non-GAAP operating margins reach `48.4%`.

---

## 6. UPCOMING CATALYSTS & KEY VALUATION RISKS

### Near-Term Catalysts (Next 12–18 Months)
1. **Year-End 2026:** Clinical program update on `BMN 351` (Duchenne muscular dystrophy Phase 1/2).
2. **February 28, 2027 (FDA PDUFA):** Full U.S. FDA approval decision for `VOXZOGO` in achondroplasia incorporating final adult height and multi-year safety data — critical commercial differentiation vs. oral TKI entrants.
3. **Q1 2027 (FY2026 Full-Year Earnings & First Formal FY2027 Guidance):** First full-year combined Amicus + BioMarin guidance confirming `>$4.3B` revenue, `~40%` Non-GAAP operating margin trajectory, and initial `Yuviwel` royalty receipts.
4. **May 2027:** Cash retirement of `$600.0M` `1.25%` Convertible Notes without equity dilution, marking a visible deleveraging inflection point.
5. **May 30, 2027 (FDA PDUFA — Major Re-Rating Catalyst):** U.S. FDA approval decision for `VOXZOGO` in **hypochondroplasia (HCH)** (plus 2027 EMA decision), establishing first-mover commercial access in a major adjacent skeletal dysplasia.
6. **2H 2027:** Dose-response clinical readout for next-generation long-acting CNP **`BMN 333`** and Phase 1/2a data for oral hypophosphatasia candidate **`BMN 440`**.

### Key Valuation Risks (Quantified)
- **Faster-than-modeled `VOXZOGO` erosion:** Every `-$100M` reduction in terminal `VOXZOGO` sales at `~70%` incremental contribution margin reduces DCF intrinsic value by `~$3.50–$4.00/sh`.
- **Interest rate / WACC expansion:** A `+100 bps` rise in WACC (`8.70% → 9.70%`) lowers Base DCF from `$93.24` to `$78.90/sh` (`-15.4%`).
- **Amicus synergy shortfall or `GALAFOLD` / `POMBILITI` deceleration:** A `-300 bps` structural operating margin miss reduces Base DCF by `~$9.50/sh`.
- **HCH PDUFA delay / CRL or DOJ subpoena penalty:** Regulatory delay on May 30, 2027 would remove BioMarin's primary skeletal growth offset just as BridgeBio's oral `infigratinib` enters the U.S. market.
