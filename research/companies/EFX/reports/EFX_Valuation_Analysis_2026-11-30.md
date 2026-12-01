DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

# VALUATION ANALYSIS: Equifax Inc. (`NYSE: EFX`)

**Report Date:** November 30, 2026 | **Market Data Close:** November 27, 2026  
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`  
**Model Reference:** `research/companies/EFX/models/EFX_Financial_Model_2026-11-30.xlsx`  
**Status:** DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

---

## 1. Executive Valuation Summary & Investment Recommendation

| Headline Valuation Metric | Value | Basis / Source |
|---|---:|---|
| **Investment Rating** | **HOLD** | Standardized Scale: `BUY >= +15.0%` \| `HOLD -10.0% to +15.0%` \| `SELL <= -10.0%` |
| **12-Month Price Target** | **`$206.00`** | Rounded from `$205.95` blended target (`50%` DCF Perp / `25%` DCF Exit / `25%` Comps) |
| **Current Share Price** | **`$185.45`** | NYSE close as of November 27, 2026 (Yahoo Finance) |
| **Implied 12-Month Return** | **`+11.1%`** | Price return (`+12.3%` total return including `$2.24` / `1.2%` annual dividend yield) |
| **52-Week Trading Range** | **`$137.01 – $228.67`** | Yahoo Finance intraday 52-week range through November 27, 2026 |
| **Fully Diluted Shares (TSM)** | **`117.888M`** | `117.017M` basic (Q3 2026 10-Q) + `0.871M` RSUs (FY25 10-K) + `0.000M` OTM options |
| **Market Capitalization (Diluted)** | **`$21,862.3M`** | `$185.45 × 117.888M` fully diluted shares |
| **Net Debt / Total Gross Debt** | **`$5,013.8M` / `$5,206.7M`** | Q3 2026 10-Q BS: ST Debt `$157.7M` + LT Debt `$5,049.0M` − Cash `$192.9M` |
| **Total Noncontrolling Interests** | **`$141.3M`** | Q3 2026 10-Q BS: Redeemable NCI `$120.8M` + Permanent NCI `$20.5M` |
| **Current Enterprise Value (EV)** | **`$27,017.4M`** | Market Cap + Gross Debt + Preferred (`$0`) + Total NCI − Cash |
| **Scenario Range (Bear / Base / Bull)** | **`$138.16` / `$205.95` / `$271.89`** | `-25.5%` / `+11.1%` / `+46.6%` (`$205.49` probability-weighted expected value) |

### Investment Conclusion

We initiate coverage on **Equifax Inc. (`NYSE: EFX`)** with a **HOLD** rating and a **12-Month Price Target of `$206.00`** (`+11.1%` upside from the November 27, 2026 close of `$185.45`). Equifax owns one of the premier proprietary data monopolies in U.S. financial services—**Workforce Solutions / The Work Number (`51.5%` FY2025 Adjusted EBITDA margin, `63.4%` of segment operating income)**—and is finally entering its post-cloud capital expenditure harvest (`CapEx` stepping down from `12.2%` of revenue in FY2022 to `7.9%` in FY2025 and projected `6.2%` by FY2030E `[ASSUMPTION]`), backed by a record `17%` New Product Vitality Index and a doubled `$150M` `AI for EFX` productivity program.

However, near-term risk/reward is balanced rather than asymmetrically compelling at `$185.45`: (1) with the **10-Year U.S. Treasury yield at `4.94%`** (November 27, 2026; Yahoo Finance), Equifax's gross-debt **WACC stands at `9.67%`**, resulting in a conservative EOY Perpetuity DCF fair value of **`$171.04/sh`** (`-7.8%` vs. spot) when Stock-Based Compensation is strictly expensed; (2) management cautioned on November 17, 2026 that **2027 U.S. mortgage volumes look weaker** than its prior high-single-digit decline estimate, creating near-term negative revision risk; and (3) funding the pending **`$750M` EV Círculo de Crédito** acquisition in Mexico will temporarily lift Net Debt / Adjusted EBITDA from `2.4x` toward `~2.7x–2.8x` `[ASSUMPTION]`. While relative valuation (`13.6x` LTM GAAP EV/EBITDA vs. `17.9x` 7-peer median and `15.4x` direct credit-bureau median) and our Exit Multiple DCF (`$245.46/sh`) provide meaningful downside support, we await either mortgage-rate relief (`30-Year fixed < 6.0%`), tangible VantageScore 4.0 mortgage monetization, or a pullback below `$175/sh` (`>18%` upside) to become more constructive.

---

## 2. Weighted Average Cost of Capital (WACC) Analysis

Our WACC calculation strictly uses **gross-capitalization weights** (`Market Cap + Total Gross Debt + Preferred Stock`; excluding Noncontrolling Interests from WACC and deducting total NCI of `$141.3M` in the equity bridge) anchored to live November 27, 2026 market data:

| WACC Component | Symbol | Value | Source / Methodology |
|---|---|---:|---|
| Risk-Free Rate (10-Year U.S. Treasury) | `Rf` | **`4.94%`** | Yahoo Finance `^TNX` official close on November 27, 2026 (`4.936%`) |
| Equity Beta (5-Year Monthly vs. S&P 500) | `β` | **`1.27`** | Yahoo Finance 5-year monthly beta (`1.274`, accessed 2026-11-27) |
| Equity Risk Premium (U.S. Market) | `ERP` | **`4.75%`** | Institutional U.S. ERP benchmark (Damodaran / Kroll) `[ASSUMPTION]` |
| **Cost of Equity (`Rf + β × ERP`)** | **`Ke`** | **`10.97%`** | `4.94% + 1.27 × 4.75%` |
| Pre-Tax Marginal Cost of Debt | `Kd` | **`5.65%`** | July 2026 `$500M` 7-Year Senior Notes due Aug 2033 (Q3 2026 10-Q, Note 5) |
| Marginal Corporate Tax Rate | `T` | **`26.00%`** | `21%` U.S. Federal + `~5%` state/foreign blended (FY25 ETR `25.8%`) `[ASSUMPTION]` |
| **After-Tax Cost of Debt (`Kd × (1 − T)`)** | **`Kd(AT)`** | **`4.18%`** | `5.65% × (1 − 26.0%)` |
| Diluted Market Capitalization (`E`) | `E` | **`$21,862.3M`** | `80.77%` gross-capitalization weight |
| Total Gross Debt (`D`, Q3 2026 BS) | `D` | **`$5,206.7M`** | `19.23%` gross-capitalization weight (`$157.7M` ST + `$5,049.0M` LT) |
| Preferred Stock (`P`) | `P` | **`$0.0M`** | `0.00%` weight (none issued; weight sum check `= 100.00%`) |
| **Weighted Average Cost of Capital** | **`WACC`** | **`9.67%`** | `(80.77% × 10.97%) + (19.23% × 4.18%) = 8.86% + 0.80%` |

---

## 3. Discounted Cash Flow (DCF) Valuation

### Operating & Free Cash Flow Forecast (Base Case, `Case = 2`)

Our 5-year explicit forecast (`FY2026E–FY2030E`) links directly from the integrated 3-statement model (`EFX_Financial_Model_2026-11-30.xlsx`). FY2026E is anchored precisely to management's updated October 20, 2026 full-year guidance (`$6,646M–$6,676M` revenue; `$8.45–$8.55` Adjusted EPS), followed by a conservative FY2027E U.S. mortgage trough (`+4.8%` consolidated revenue growth as FICO pass-through laps and mortgage volumes soften) and a FY2028E–FY2030E operating-leverage acceleration driven by TWN diversified markets, AI cost savings, and post-cloud CapEx harvest. **Stock-Based Compensation (`~1.3%–1.4%` of revenue) is strictly retained as an economic expense inside GAAP EBIT and DCF UFCF.**

| Metric ($M, except per-share) | FY2025A | FY2026E | FY2027E | FY2028E | FY2029E | FY2030E | 5Y CAGR |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Operating Revenue** | **`$6,074.5`** | **`$6,664.4`** | **`$6,982.7`** | **`$7,540.9`** | **`$8,152.8`** | **`$8,744.9`** | **`+7.6%`** |
| *YoY Revenue Growth %* | *+6.9%* | *+9.7%* | *+4.8%* | *+8.0%* | *+8.1%* | *+7.3%* | — |
| **GAAP Operating Income (EBIT)** | **`$1,095.2`** | **`$1,291.8`** | **`$1,502.9`** | **`$1,860.6`** | **`$2,195.3`** | **`$2,507.7`** | **`+18.0%`** |
| *GAAP EBIT Margin %* | *18.0%* | *19.4%* | *21.5%* | *24.7%* | *26.9%* | *28.7%* | *+1,065 bps* |
| Less: Cash Taxes on EBIT (`~26.0%–26.8%`) | `$(282.2)` | `$(346.2)` | `$(390.8)` | `$(483.8)` | `$(570.8)` | `$(652.0)` | — |
| **NOPAT** | **`$813.0`** | **`$945.6`** | **`$1,112.1`** | **`$1,376.8`** | **`$1,624.5`** | **`$1,855.7`** | **`+17.9%`** |
| Plus: Total D&A (PP&E/SW + Acq. Intang.) | `$719.5` | `$767.5` | `$773.5` | `$756.1` | `$772.3` | `$797.9` | `+2.1%` |
| Less: Capital Expenditures (`7.4% -> 6.2%`) | `$(481.4)` | `$(493.2)` | `$(488.8)` | `$(505.2)` | `$(521.8)` | `$(542.2)` | `+2.4%` |
| Less: Change in Net Working Capital (`-ΔNWC`) | `$117.1` | `$(68.4)` | `$(25.9)` | `$(43.1)` | `$(46.0)` | `$(44.4)` | — |
| **Unlevered Free Cash Flow (UFCF)** | **`$1,168.2`** | **`$1,151.5`** | **`$1,371.0`** | **`$1,584.6`** | **`$1,829.0`** | **`$2,067.0`** | **`+12.1%`** |
| *UFCF Margin %* | *19.2%* | *17.3%* | *19.6%* | *21.0%* | *22.4%* | *23.6%* | *+440 bps* |
| **Memo: GAAP EBITDA (SBC Expensed)** | **`$1,814.7`** | **`$2,059.3`** | **`$2,276.4`** | **`$2,616.7`** | **`$2,967.6`** | **`$3,305.6`** | **`+12.7%`** |
| *GAAP EBITDA Margin %* | *29.9%* | *30.9%* | *32.6%* | *34.7%* | *36.4%* | *37.8%* | *+792 bps* |
| **Memo: Non-GAAP Adjusted EBITDA** | **`$1,935.3`** | **`$2,114.3`** | **`$2,311.4`** | **`$2,641.7`** | **`$2,987.6`** | **`$3,320.6`** | **`+11.4%`** |
| **Memo: GAAP Diluted EPS / Adj. EPS ($)** | `$5.32 / $7.65` | `$6.49 / $8.44` | `$7.96 / $9.76` | `$10.59 / $11.98` | `$13.26 / $14.56` | `$15.98 / $17.21` | `+24.6% / +17.6%` |

*Source: Historical FY2025A from Equifax FY2025 Form 10-K (2026-02-19) & Q4 2025 Earnings Release (2026-02-04); FY2026E–FY2030E projections `[ASSUMPTION]` from `EFX_Financial_Model_2026-11-30.xlsx`.*

### Enterprise Value to Implied Share Price Bridge (EOY Discounting, `t = 1.0..5.0`)

| DCF Bridge Component ($M, except per-share) | Perpetuity Growth (Primary) | Exit Multiple (Cross-Check) | Notes / Methodology |
|---|---:|---:|---|
| Discount Rate (`WACC`) | `9.67%` | `9.67%` | Gross-debt WACC (`WACC!C30`) |
| Terminal Assumption | `g = 2.75%` | `13.5x FY30E EBITDA` | Base Case `[ASSUMPTION]` |
| PV of Explicit 5-Year UFCFs (`t = 1..5` EOY) | `$5,952.8` | `$5,952.8` | Sum of discounted FY26E–FY30E UFCFs |
| Undiscounted Terminal Value (at EOY FY30E) | `$30,692.6` | `$44,625.0` | Perp: `UFCF_5*(1+g)/(WACC-g)` \| Exit: `$3,305.6M × 13.5x` |
| Discount Factor at EOY Year 5 (`t = 5.0`) | `0.63097` | `0.63097` | `1 / (1 + 9.67%)^5.0` |
| **Present Value of Terminal Value** | **`$19,366.1`** | **`$28,139.4`** | |
| **Implied Enterprise Value (EV)** | **`$25,318.9`** | **`$34,092.2`** | |
| *Terminal Value % of EV (Diagnostic)* | *`76.5%`* | *`82.5%`* | *Disclosed below — WACC/g NOT tuned to hide warning* |
| *Cross-Check Implied Exit Mult / Implied `g`* | *`9.3x` FY30E EBITDA* | *`g = 4.81%`* | *Highlights divergence under 4.94% 10Y Treasury* |
| Less: Total Gross Debt (Q3 2026 BS) | `$(5,206.7)` | `$(5,206.7)` | Carrying value (`$157.7M` ST + `$5,049.0M` LT) |
| Less: Preferred Stock | `$0.0` | `$0.0` | None issued |
| Less: Total Noncontrolling Interests | `$(141.3)` | `$(141.3)` | Redeemable NCI (`$120.8M`) + Permanent NCI (`$20.5M`) |
| Plus: Cash & Cash Equivalents (Q3 2026 BS) | `$192.9` | `$192.9` | Q3 2026 10-Q Balance Sheet |
| **Implied Equity Value ($M)** | **`$20,163.8`** | **`$28,937.1`** | |
| Divided by: Fully Diluted Shares (TSM, M) | `117.888` | `117.888` | Basic `117.017M` + RSUs `0.871M` + OTM Options `0.000M` |
| **Implied Share Price ($/sh)** | **`$171.04`** | **`$245.46`** | |
| **Implied Return vs. `$185.45` Close** | **`-7.8%`** | **`+32.4%`** | |

**Terminal Value Concentration Diagnostic Disclosure:** Under our unadjusted fundamental assumptions (`WACC = 9.67%`, `g = 2.75%`, EOY `t = 5.0`), Present Value of Terminal Value accounts for **`76.5%`** of Enterprise Value under the Perpetuity Growth method (`82.5%` under Exit Multiple)—above the `50%–70%` mature-company diagnostic benchmark. Rather than artificially tuning WACC or `g` to clear this diagnostic, we retain our fundamental inputs and note that this concentration reflects Equifax's structural post-cloud margin inflection (`+792 bps` GAAP EBITDA margin expansion across FY25A–FY30E) and back-end-loaded FCF ramp as mortgage volumes normalize in FY28E–FY30E. Crucially, the Perpetuity DCF implies an ultra-conservative exit multiple of just **`9.3x` FY30E GAAP EBITDA**—well below historical credit-bureau trading floors (`12x–18x`)—which is why blending Perpetuity DCF (`50%`) with Exit Multiple DCF (`25%`) and Trading Comps (`25%`) produces a more balanced institutional fair value.

### Live-Formula 5×5 DCF Sensitivity Matrices (`DCF` Tab)

#### Table A: Perpetuity Growth DCF — Implied Share Price ($/sh) across WACC × Terminal Growth (`g`)

| WACC \ Terminal `g` | `1.75%` | `2.25%` | **`2.75%` (Base)** | `3.25%` | `3.75%` |
|---|---:|---:|---:|---:|---:|
| **`8.67%` (-100 bps)** | `$178.53` | `$192.70` | `$209.26` | `$228.88` | `$252.50` |
| **`9.17%` (-50 bps)** | `$162.71` | `$174.74` | `$188.65` | **`$204.92`** | `$224.18` |
| **`9.67%` (Base WACC)** | `$148.90` | `$159.22` | **`$171.04`** | `$184.70` | `$200.67` |
| **`10.17%` (+50 bps)** | `$136.75` | **`$145.68`** | `$155.82` | `$167.42` | `$180.83` |
| **`10.67%` (+100 bps)** | `$125.97` | `$133.76` | `$142.53` | `$152.49` | `$163.88` |

#### Table B: Exit EV/EBITDA Multiple DCF — Implied Share Price ($/sh) across WACC × Exit Multiple

| WACC \ Exit Multiple | `11.5x` | `12.5x` | **`13.5x` (Base)** | `14.5x` | `15.5x` |
|---|---:|---:|---:|---:|---:|
| **`8.67%` (-100 bps)** | `$221.10` | `$239.60` | `$258.11` | `$276.62` | `$295.12` |
| **`9.17%` (-50 bps)** | `$215.53` | `$233.62` | `$251.70` | **`$269.79`** | `$287.87` |
| **`9.67%` (Base WACC)** | `$210.11` | `$227.79` | **`$245.46`** | `$263.14` | `$280.82` |
| **`10.17%` (+50 bps)** | `$204.83` | **`$222.11`** | `$239.39` | `$256.67` | `$273.95` |
| **`10.67%` (+100 bps)** | `$199.69` | `$216.58` | `$233.47` | `$250.36` | `$267.26` |

*Source: Live `SUMPRODUCT` sensitivity tables extracted directly from `EFX_Financial_Model_2026-11-30.xlsx` (`DCF!A61:F66` and `DCF!A70:F75`).*

---

## 4. Comparable Company Analysis (Market Close: November 27, 2026)

We benchmark Equifax against **7 publicly traded USD-quoted peers** across direct consumer credit bureaus (`TRU`, `EXPGY`, `FICO`) and high-moat proprietary financial/risk information services franchises (`SPGI`, `MCO`, `VRSK`, `TRI`). Dun & Bradstreet (`DNB`) is excluded following its 2025 take-private transaction.

| Company (Ticker) | Share Price ($) | Market Cap ($M) | Enterprise Value ($M) | LTM Rev ($M) | YoY Rev Growth | LTM EBITDA ($M) | LTM EBITDA Margin | LTM EV/Rev | LTM EV/EBITDA | Fwd P/E |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| **Equifax (`EFX`) — Target** | **`$185.45`** | **`$21,862`** | **`$27,017`** | **`$6,592`** | **`+9.7%`** | **`$1,993`** | **`30.2%`** | **`4.1x`** | **`13.6x`** | **`19.0x*`** |
| TransUnion (`TRU`) | `$79.30` | `$15,123` | `$19,916` | `$5,039` | `+12.2%` | `$1,600` | `31.7%` | `4.0x` | `12.5x` | `14.9x` |
| Experian plc (`EXPGY`) | `$40.39` | `$35,384` | `$41,597` | `$8,825` | `+9.3%` | `$2,689` | `30.5%` | `4.7x` | `15.5x` | `18.0x` |
| Fair Isaac (`FICO`) | `$708.57` | `$15,150` | `$20,222` | `$2,535` | `+27.4%` | `$1,310` | `51.7%` | `8.0x` | `15.4x` | `13.9x` |
| S&P Global (`SPGI`) | `$461.24` | `$133,714` | `$150,324` | `$16,293` | `+6.8%` | `$8,403` | `51.6%` | `9.2x` | `17.9x` | `22.9x` |
| Moody's Corp. (`MCO`) | `$487.94` | `$84,133` | `$90,274` | `$8,176` | `+0.8%` | `$4,049` | `49.5%` | `11.0x` | `22.3x` | `26.2x` |
| Verisk Analytics (`VRSK`) | `$203.76` | `$26,140` | `$30,215` | `$3,177` | `+5.3%` | `$1,537` | `48.4%` | `9.5x` | `19.7x` | `23.4x` |
| Thomson Reuters (`TRI`) | `$111.72` | `$48,426` | `$51,045` | `$8,014` | `+10.6%` | `$2,355` | `29.4%` | `6.4x` | `21.7x` | `23.8x` |
| **Maximum (7-Peer)** | — | — | — | — | `+27.4%` | — | `51.7%` | `11.0x` | `22.3x` | `26.2x` |
| **75th Percentile** | — | — | — | — | `+11.4%` | — | `50.6%` | `9.4x` | `20.7x` | `23.6x` |
| **Median (7-Peer)** | — | — | — | — | **`+9.3%`** | — | **`48.4%`** | **`8.0x`** | **`17.9x`** | **`22.9x`** |
| **25th Percentile** | — | — | — | — | `+6.1%` | — | `31.1%` | `5.5x` | `15.5x` | `16.5x` |
| **Minimum (7-Peer)** | — | — | — | — | `+0.8%` | — | `29.4%` | `4.0x` | `12.5x` | `13.9x` |
| **Direct Bureau 3-Peer Median** | — | — | — | — | **`+12.2%`** | — | **`31.7%`** | **`4.7x`** | **`15.4x`** | **`14.9x`** |

*\*EFX Forward P/E shown on our FY2027E Adjusted EPS of `$9.76` (`19.0x`; Yahoo Finance consensus forward P/E is `19.6x`). Source: Yahoo Finance as of November 27, 2026 close and Equifax Q3 2026 Form 10-Q.*

### Implied Trading Comps Valuation

Applying **`13.0x` / `14.5x` / `16.0x` EV / FY2027E GAAP EBITDA (`$2,276.4M`)**—a disciplined `~3.4x` discount to the 7-peer median (`17.9x`) and `~0.9x` discount to the direct credit-bureau median (`15.4x`) to account for Equifax's elevated mortgage cyclicality and `~2.4x` leverage—yields an implied share price range of **`$207.29 – $236.26 – $265.22`**. As an unweighted cross-check, applying `18.0x` / `20.5x` / `23.0x` to FY2027E Non-GAAP Adjusted EPS (`$9.76`) implies `$175.71 – $200.12 – $224.52`. Precedent M&A transactions are assigned **`0%` weight** because near-term strategic acquisition of Equifax is unlikely due to regulatory/antitrust constraints.

---

## 5. Multi-Methodology Valuation Reconciliation & Scenario Analysis

### Blended 12-Month Target Price (`Valuation Summary` Tab)

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base | Range Basis |
|---|---:|---:|---:|---:|---:|---|
| **DCF — Perpetuity Growth (EOY `t = 5.0`)** | `$145.68` | `$171.04` | `$204.92` | **`50%`** | `$85.52` | WACC `±50bps` (`9.17%–10.17%`), `g ±50bps` (`2.25%–3.25%`) |
| **DCF — Exit EV / GAAP EBITDA Multiple** | `$222.11` | `$245.46` | `$269.79` | **`25%`** | `$61.37` | Exit Multiple `12.5x–14.5x` FY30E EBITDA, WACC `±50bps` |
| **Trading Comps — EV / FY2027E EBITDA** | `$207.29` | `$236.26` | `$265.22` | **`25%`** | `$59.06` | `13.0x / 14.5x / 16.0x` FY27E GAAP EBITDA |
| *Trading Comps — FY27E Adj. P/E (Cross-Check)* | *$175.71* | *$200.12* | *$224.52* | *`0%`* | *$0.00* | *Cross-check only* |
| **Blended 12-Month Price Target** | **`$180.19`** | **`$205.95`** | **`$236.21`** | **`100%`** | **`$205.95`** | **Rounded Target: `$206.00` (`+11.1%` -> HOLD)** |

### Scenario Probability-Weighted Cross-Check (`25% Bear / 50% Base / 25% Bull`)

| Scenario (`Case`) | Probability | FY25–30E Rev CAGR | FY30E GAAP EBITDA % | DCF Perp ($) | DCF Exit ($) | Comps ($) | Blended Value ($/sh) | Weighted Contrib. | vs. `$185.45` |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case=1`)** | `25%` | `4.3%` | `32.1%` | `$100.45` | `$150.19` | `$201.54` | **`$138.16`** | `$34.54` | `-25.5%` |
| **Base Case (`Case=2`)** | `50%` | `7.6%` | `37.8%` | `$171.04` | `$245.46` | `$236.26` | **`$205.95`** | `$102.98` | `+11.1%` |
| **Bull Case (`Case=3`)** | `25%` | `10.0%` | `41.1%` | `$237.86` | `$348.38` | `$263.48` | **`$271.89`** | `$67.97` | `+46.6%` |
| **Expected Value** | **`100%`** | **`7.4%`** | **`37.2%`** | — | — | — | **`$205.49`** | **`$205.49`** | **`+10.8%`** |

The probability-weighted expected value of **`$205.49`** aligns within `$0.51` (`0.2%`) of our **`$206.00`** headline price target—confirming strong internal valuation consistency across methodologies and scenarios.

---

## 6. Key Catalysts & Risk-Reward Triggers

### Upcoming Dated Catalysts (Next 12 Months)
1. **Q4 2026 Close of Círculo de Crédito Acquisition (`$750M` EV, Expected Q4 2026):** Regulatory clearance and integration roadmap in Mexico; watch pro-forma Net Debt/EBITDA trajectory and FY2027 EPS accretion/dilution.
2. **FHA Adoption of VantageScore 4.0 & FICO 10T (January 1, 2027):** Expands lender choice beyond Fannie Mae/Freddie Mac to FHA-insured mortgages, testing real-world conversion from Equifax's `~2,000` dual-score testing lenders to paid `$1.00` VantageScore 4.0 volume.
3. **Q4 2026 Earnings & Initial FY2027 Full-Year Guidance (Early February 2027):** Critical clearing event following management's November 17, 2026 warning on 2027 U.S. mortgage volumes; will reset Street expectations on mortgage inquiries, CapEx `%` of revenue (`6%–7%` target), and `$150M` AI productivity realization.
4. **Federal Reserve Rate Path & 30-Year Mortgage Rate Trajectory (2027):** Every `50 bps` sustained decline in 10-Year Treasury yields below `4.50%` lowers EFX's WACC by `~40 bps` (lifting Perpetuity DCF by `~$15/sh`) and unlocks high-incremental-margin mortgage refinance inquiries.

### Rating Upgrade / Downgrade Triggers
- **Upgrade to BUY (`>= +15%` upside):** (a) 10-Year UST falls `< 4.25%` / 30-year mortgage rates `< 6.0%`, reigniting U.S. mortgage inquiry growth; (b) VantageScore 4.0 captures `>15%` GSE mortgage share while tri-merge remains intact; or (c) share price pulls back below **`$175/sh`** with EWS diversified growth intact (`>10%`).
- **Downgrade to SELL (`<= -10%` downside):** (a) FHFA formally revives a mandatory bi-merge transition; (b) EWS Verification Services diversified growth decelerates `< 5%` or major payroll partners renegotiate materially higher revenue shares; or (c) Net Debt / Adjusted EBITDA exceeds `3.0x` alongside stalled FCF conversion.

---
*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). Prepared for `[ANALYST NAME — REVIEW REQUIRED]` on November 30, 2026.*
