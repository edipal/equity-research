# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

**VALUATION ANALYSIS: MERCK & CO., INC. (NYSE: MRK)**  
**Report Date:** 2026-11-30 | **Market Close As-Of:** 2026-11-27 | **SEC CIK:** 0000310158  
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`  
**Companion Model:** `research/companies/MRK/models/MRK_Financial_Model_2026-11-30.xlsx` (`9` canonical tabs, `1,458` live formulas, `0` errors, `0` uncached, `validate_dcf.py`: **`PASS`**)

---

## 1. EXECUTIVE VALUATION SUMMARY & RATING

We initiate coverage on **Merck & Co., Inc. (`NYSE: MRK`)** with a **`HOLD`** rating and a **12-Month Target Price of `$138.00`** (unrounded blended value **`$137.71`**), implying **`-2.3%` price return** (`-2.35%` rounded / `-2.55%` raw) vs. the November 27, 2026 closing price of **`$141.32`**. Inclusive of Merck's well-covered **`$3.40/share`** annualized cash dividend (`$0.85/quarter`, yielding **`2.41%`**), implied 12-month total return is **`+0.1%`**, placing MRK squarely in the center of our standardized **`HOLD` (`-10.0%` to `+15.0%`)** rating band.

### Valuation Discipline at `$141.32/share`: What Is Already Priced In?

Following a **`+47%` share-price rally** from its December 2025 52-week low (`$96.06`), Merck now commands a **`$351.5 billion` diluted market capitalization** and **`$394.2 billion` enterprise value**. Our bottom-up franchise model extending **past the 2028 KEYTRUDA U.S. LOE cliff (`FY2023A–FY2031E`)** confirms that Merck has credibly assembled the commercial and clinical pieces to avoid a severe secular revenue collapse: we project consolidated revenue rising from `$65.0B` (FY2025A) to `$67.1B` (FY2026E, midpoint of `$66.8B–$67.3B` guidance) and peaking at **`$76.0B`** in FY2028E, absorbing a manageable **`-3.5%` trough contraction to `$73.3B` in FY2029E**, and inflecting back to positive growth (`$74.3B` FY2030E → **`$75.9B` FY2031E**, `+2.2%` YoY) as **Ex-KEYTRUDA revenue scales by `+$25.4B`** (`$33.3B` → `$58.7B`, `+9.9%` CAGR).

However, **post-2028 replacement growth is not free**: Merck deployed **`$26.4 billion`** in cash across 2025–2026 M&A (`Verona Pharma $10.4B`, `Cidara $9.2B`, `Terns $6.8B`, `TARGAN $0.6B`), raising Gross Debt to **`$53.8 billion`** (`+$16.7B` vs. YE 2024). When we honestly embed a realistic **`$3.0 billion/year` recurring BD/IPR&D replenishment deduction** inside FY2027E–FY2031E GAAP EBIT and DCF UFCF (less than half Merck's 2023–2026 BD pace) AND keep **Stock-Based Compensation (`~$1.0B–$1.1B/yr`) strictly expensed**, Merck's intrinsic DCF value converges at **`$139.91/share`** (Perpetuity Growth) and **`$127.55/share`** (Exit EV/EBITDA), while global biopharma trading comps imply **`$143.48/share`**. At `$141.32/share`, risk/reward is finely balanced between compelling Bear downside (`$91.00`, `-35.6%`) and Bull upside (`$191.00`, `+35.1%`).

### Headline Capitalization & Valuation Snapshot (As of `2026-11-27`)

| Valuation Metric | Value | Source / Basis |
|---|---:|---|
| **Standardized Investment Rating** | **HOLD** | Buy `>= +15.0%` \| Hold `-10.0%` to `+15.0%` \| Sell `<= -10.0%` |
| **Current Share Price (`2026-11-27` Close)** | **`$141.32`** | Yahoo Finance (`NYSE: MRK`) |
| **52-Week Trading Range** | **`$96.06 – $156.92`** | Yahoo Finance (`2025-11-28` to `2026-11-27`) |
| **12-Month Target Price (Rounded / Raw)** | **`$138.00`** (`$137.71`) | `50%` DCF Perp / `25%` DCF Exit / `25%` Biopharma Comps `[ASSUMPTION]` |
| **Implied 12M Price Return / Total Return** | **`-2.3%` / `+0.1%`** | `-2.35%` price return + `2.41%` forward dividend yield (`$3.40/sh`) |
| **Fully Diluted Shares (TSM)** | **`2,487.5M`** | `2,465.2M` Basic (Q3'26 10-Q) + `17.6M` RSU/PSU + `4.7M` Option TSM |
| **Diluted Market Capitalization (`E`)** | **`$351,535M` (`$351.5B`)** | `$141.32 × 2,487.51M` TSM diluted shares |
| **Total Gross Financial Debt (`D`)** | **`$53,777M` (`$53.8B`)** | Q3 2026 Form 10-Q (`$4,088M` ST + `$49,689M` LT; excl. op. leases) |
| **Preferred Stock (`P`) / NCI** | **`$0M` / `$53M`** | Q3 2026 Form 10-Q (`2026-09-30`) |
| **Less: Cash & ST Investments / Eq. Inv.** | **`$9,650M` / `$1,603M`** | Q3 2026 Form 10-Q (`$9,550M` Cash + `$100M` ST Inv; `$1,603M` Inv.) |
| **Current Enterprise Value (EV)** | **`$394,213M` (`$394.2B`)** | `MCap + Gross Debt + Pref + NCI - Cash & ST Inv - Eq. Inv.` |
| **WACC / Terminal Growth (`g`) / Exit Mult** | **`7.43%` / `2.00%` / `12.5x`** | Gross-Cap WACC (`^TNX 4.94%`, Blume Beta `0.59`, ERP `5.0%`, `A1/A+` Kd `5.50%`) |
| **Scenario Range (Bear / Base / Bull)** | **`$91` / `$138` / `$191`** | Prob-Weighted EV (`25%/50%/25%`): **`$139.47`** (`-1.3%`) |

---

## 2. INTEGRATED FINANCIAL FORECAST SUMMARY (`FY2023A–FY2031E`)

Our 3-statement model (`MRK_Financial_Model_2026-11-30.xlsx`) integrates franchise-level sales across **Pharmaceutical** and **Animal Health**, GAAP-to-Non-GAAP reconciliations, balance-sheet roll-forwards (zero balance check across all periods and all three scenarios), and cash flow generation:

| Base Case Summary ($M, except EPS) | FY23A | FY24A | FY25A | FY26E | FY27E | FY28E | FY29E | FY30E | FY31E |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| **KEYTRUDA IV + QLEX Franchise** | 25,011 | 29,482 | 31,681 | 33,150 | 35,000 | 33,700 | 25,700 | 21,000 | 17,200 |
| *% of Consolidated Sales* | *41.6%* | *45.9%* | *48.7%* | *49.4%* | *48.1%* | *44.4%* | *35.1%* | *28.3%* | *22.7%* |
| **Ex-KEYTRUDA Portfolio (Pharma + AH + Other)** | 35,104 | 34,686 | 33,330 | 33,950 | 37,780 | 42,260 | 47,580 | 53,280 | 58,710 |
| **Total Consolidated Sales** | **60,115** | **64,168** | **65,011** | **67,100** | **72,780** | **75,960** | **73,280** | **74,280** | **75,910** |
| *YoY Revenue Growth (%)* | *+1.4%* | *+6.7%* | *+1.3%* | *+3.2%* | *+8.5%* | *+4.4%* | *-3.5%* | *+1.4%* | *+2.2%* |
| **GAAP Gross Profit** | 43,989 | 48,975 | 48,629 | 49,990 | 55,895 | 58,717 | 54,960 | 55,413 | 57,084 |
| *GAAP Gross Margin (%)* | *73.2%* | *76.3%* | *74.8%* | *74.5%* | *76.8%* | *77.3%* | *75.0%* | *74.6%* | *75.2%* |
| **Total GAAP R&D (incl. BD/IPR&D & SBC)** | 30,531 | 17,938 | 15,789 | 31,204 | 19,739 | 20,167 | 20,001 | 20,084 | 20,156 |
| **GAAP Operating Income (EBIT)** | **2,355** | **19,912** | **21,218** | **6,793** | **23,835** | **26,248** | **22,568** | **22,995** | **24,635** |
| *GAAP EBIT Margin (%)* | *3.9%* | *31.0%* | *32.6%* | *10.1%* | *32.7%* | *34.6%* | *30.8%* | *31.0%* | *32.5%* |
| **GAAP EBITDA (Post-SBC & Post-BD)** | **6,183** | **24,411** | **27,056** | **13,393** | **30,285** | **32,698** | **28,918** | **29,245** | **30,785** |
| *GAAP EBITDA Margin (%)* | *10.3%* | *38.0%* | *41.6%* | *20.0%* | *41.6%* | *43.0%* | *39.5%* | *39.4%* | *40.6%* |
| **GAAP Diluted EPS ($)** | **$0.14** | **$6.74** | **$7.28** | **$1.51** | **$7.61** | **$8.66** | **$7.61** | **$7.95** | **$8.74** |
| **Non-GAAP Diluted EPS ($) — Merck Basis** | **$1.51** | **$7.65** | **$8.98** | **$2.94** | **$9.01** | **$10.00** | **$8.89** | **$9.19** | **$9.92** |
| **Cash from Operations (CFO)** | 13,006 | 21,468 | 16,472 | 24,016 | 25,522 | 27,967 | 25,665 | 25,867 | 27,482 |
| **Levered Free Cash Flow (`CFO - |CapEx|`)** | **9,143** | **18,096** | **12,360** | **20,057** | **21,446** | **23,789** | **21,708** | **21,930** | **23,459** |
| **Total Gross Debt / Cash ($M)** | 35,055 / 6,841 | 37,111 / 13,242 | 49,339 / 14,565 | 53,777 / 10,942 | 51,277 / 17,927 | 48,777 / 26,519 | 46,777 / 33,432 | 44,777 / 40,468 | 42,777 / 48,841 |

*Source: FY2023A–FY2025A per Merck FY2025 Form 10-K (filed 2026-02-24; FY23A D&A aligned to SEC XBRL `$3,828M`); FY2026E–FY2031E internal draft Base Case estimates `[ASSUMPTION]`. Note: FY2026E reflects `$15.1B` disclosed Cidara/Terns/SciBrunch IPR&D charges; FY2027E–FY2031E embed `$3.0B/yr` recurring BD/IPR&D cash replenishment inside GAAP R&D and EBIT.*

---

## 3. DISCOUNTED CASH FLOW (DCF) VALUATION (`75%` COMBINED WEIGHT)

### A. Gross-Capitalization WACC Build (`7.43%`)

We compute WACC strictly on **Gross Capitalization (`Market Cap + Total Gross Debt + Preferred Stock`, never Net Debt)**, excluding Noncontrolling Interests (`$53M`, deducted directly in the equity bridge):

| WACC Component | Value | Weight / Basis | Source / Methodology |
|---|---:|---:|---|
| **Risk-Free Rate (`Rf`)** | **`4.94%`** | `4.936%` | U.S. 10-Year Treasury Yield (`^TNX`) close on `2026-11-27` |
| **Raw / Blume-Adjusted Beta** | `0.39` / **`0.59`** | `2/3(0.388) + 1/3(1.0)` | 2-Year weekly OLS regression vs. S&P 500 (`n=104` wks through `2026-11-27`) |
| **Equity Risk Premium (`ERP`)** | **`5.00%`** | Institutional US ERP | Long-term U.S. equity risk premium `[ASSUMPTION]` |
| **Cost of Equity (`Ke`)** | **`7.90%`** | **`86.73%`** weight (`$351,535M`) | `4.936% + 0.592 × 5.00% = 7.897%` |
| **Pre-Tax Cost of Debt (`Kd`)** | `5.50%` | Moody's `A1` / S&P `A+` | Anchored to May 2026 10Y (`5.20%`) & 20Y/30Y (`5.75%–5.85%`) notes (`~Rf + 56 bps`) |
| **U.S. Statutory Marginal Tax Rate** | `21.00%` | Parent USD debt shield | Applied to U.S.-issued senior unsecured notes |
| **After-Tax Cost of Debt (`Kd_at`)** | **`4.35%`** | **`13.27%`** weight (`$53,777M`) | `5.50% × (1 - 21.0%) = 4.345%` |
| **Preferred Stock (`Kp`)** | `0.00%` | `0.00%` weight (`$0M`) | Zero preferred stock outstanding (Q3 2026 10-Q) |
| **Weighted Average Cost of Capital (WACC)** | **`7.43%`** | **`100.00%`** (`$405,312M` Gross Cap) | `86.73% × 7.90% + 13.27% × 4.35% = 7.425%` |

### B. Explicit 5-Year UFCF (`FY2027E–FY2031E`), EOY Discounting & Equity Bridge

Because our valuation date (`2026-11-27`) sits 11 months into FY2026 — and the **`$15.25B` cash outflow** for Cidara, Terns, and TARGAN is already reflected on the Q3 2026 Balance Sheet (`$53.78B` gross debt, `$9.65B` cash & ST investments) — anchoring explicit forward UFCF on the five full years **`FY2027E–FY2031E`** with **End-of-Year (`EOY`, `t = 1..5`) discounting** cleanly eliminates double-counting of 2026 M&A while capturing the entire 2028–2030 KEYTRUDA LOE trough through 2031E stabilization. Crucially, **SBC is kept strictly expensed** (zero add-back) and **`$3.0B/yr` recurring BD/IPR&D** is deducted in GAAP EBIT and UFCF:

| Base Case DCF Schedule ($M) | FY2027E (`t=1`) | FY2028E (`t=2`) | FY2029E (`t=3`) | FY2030E (`t=4`) | FY2031E (`t=5`) | 5-Year Sum |
|---|---:|---:|---:|---:|---:|---:|
| **Revenue** | 72,760 | 75,960 | 73,280 | 74,280 | 75,910 | 372,190 |
| **GAAP EBIT (Post-SBC & Post-$3.0B/yr BD)** | 23,835 | 26,248 | 22,568 | 22,995 | 24,635 | 120,281 |
| Less: Cash Taxes (`15.5%` ETR) | (3,694) | (4,068) | (3,498) | (3,564) | (3,818) | (18,644) |
| **NOPAT** | **20,141** | **22,180** | **19,070** | **19,431** | **20,817** | **101,638** |
| Plus: Depreciation & Amortization | 6,450 | 6,450 | 6,350 | 6,250 | 6,150 | 31,650 |
| Less: Capital Expenditures | (4,075) | (4,178) | (3,957) | (3,937) | (4,023) | (20,170) |
| Plus / (Less): Change in Net Working Capital | (634) | (352) | 198 | (161) | (134) | (1,083) |
| **Unlevered Free Cash Flow (UFCF)** | **21,883** | **24,100** | **21,661** | **21,583** | **22,809** | **112,035** |
| EOY Discount Factor (`@ 7.43%` WACC) | `0.9309` | `0.8665` | `0.8066` | `0.7509` | `0.6990` | — |
| **Present Value of Explicit UFCF** | **20,370** | **20,883** | **17,473** | **16,206** | **15,943** | **`$90,875M`** |

| Enterprise-to-Equity Valuation Bridge ($M, except per-share) | DCF — Perpetuity Growth (`50%` Wt) | DCF — Exit EV/EBITDA (`25%` Wt) |
|---|---:|---:|
| **PV of Explicit 5-Year UFCFs (`FY2027E–FY2031E`)** | **`$90,875`** | **`$90,875`** |
| Terminal Parameter (`g` / Exit Multiple on FY31E EBITDA `$30,785M`) | `2.00%` | `12.5x` |
| Undiscounted Terminal Value (`FY2031E`) | `$428,814` | `$384,811` |
| **PV of Terminal Value (EOY Discounted `@ (1 + 7.43%)^5`)** | **`$299,732`** | **`$268,975`** |
| **Implied Enterprise Value (EV)** | **`$390,608`** | **`$359,850`** |
| *Terminal Value as % of Implied EV (Diagnostic)* | *`76.7%`* | *`74.7%`* |
| *Cross-Check: Implied Exit EV/EBITDA / Implied Perpetuity `g`* | *`13.9x` FY31E EBITDA* | *`1.42%` implied `g`* |
| Less: Total Gross Financial Debt (`Q3 2026 10-Q`) | `($53,777)` | `($53,777)` |
| Less: Preferred Stock (`$0`) & Noncontrolling Interests (`$53`) | `($53)` | `($53)` |
| Plus: Cash & Short-Term Investments (`$9,550M + $100M`) | `$9,650` | `$9,650` |
| Plus: Non-Operating Equity Investments (`Q3 2026 10-Q`) | `$1,603` | `$1,603` |
| **Implied Equity Value** | **`$348,031`** | **`$317,273`** |
| Divided by: Fully Diluted Shares (TSM) | `2,487.5M` | `2,487.5M` |
| **Implied Share Price ($/share)** | **`$139.91`** | **`$127.55`** |
| **Implied Price Return vs. `$141.32`** | **`-1.0%`** | **`-9.7%`** |

*Note on Terminal Value Concentration (`76.7%` of EV):* `validate_dcf.py` flags TV/EV above the `50%–70%` mature-company diagnostic benchmark. We retain our fundamental `7.43%` WACC and conservative `2.00%` perpetuity growth rate without tuning — TV concentration above `70%` is structurally expected for a mega-cap pharma traversing a 2028–2030 patent-cliff trough whose post-2031 replacement franchises (`WINREVAIR`, `OHTUVAYRE`, `CAPVAXIVE`, `ENFLONSIA`, `sac-TMT`, `Animal Health`) carry mid-to-late 2030s exclusivity. Cross-checking via our `12.5x` Exit Multiple DCF (`$127.55/sh`, `74.7%` TV/EV) and Trading Comps (`$143.48/sh`) validates the intrinsic range.

### C. Dual 5×5 Live-Formula DCF Sensitivity Matrices (`$/share`)

**Table 3A — DCF Perpetuity Growth: WACC vs. Terminal Growth (`g`)** *(Center cell `$139.91` matches Base DCF exactly)*

| WACC \ Terminal `g` | `1.00%` | `1.50%` | **`2.00%` (Base)** | `2.50%` | `3.00%` |
|---|---:|---:|---:|---:|---:|
| **`6.43%` (-100 bps)** | `$145.43` | `$158.81` | `$175.20` | `$195.77` | `$222.35` |
| **`6.93%` (-50 bps)** | `$131.73` | `$142.64` | `$155.77` | `$171.86` | `$192.05` |
| **`7.43%` (Base WACC)** | `$120.16` | `$129.20` | **`[$139.91]`** | `$152.79` | `$168.59` |
| **`7.93%` (+50 bps)** | `$110.26` | `$117.86` | `$126.73` | `$137.24` | `$149.89` |
| **`8.43%` (+100 bps)** | `$101.70` | `$108.15` | `$115.60` | `$124.32` | `$134.63` |

*(±50 bps WACC / ±50 bps `g` sensitivity range: **`$117.86 – $171.86`**; Exit Multiple ±50 bps WACC / ±1.0x Exit range: **`$116.13 – $139.44`**).*

---

## 4. COMPARABLE COMPANY ANALYSIS (`25%` WEIGHT)

We benchmark Merck against **10 global large-cap biopharma peers** (`LLY`, `ABBV`, `JNJ`, `NVS`, `AZN`, `RO.SW`, `AMGN`, `GILD`, `BMY`, `PFE`) aligned to `2026-11-27` market closes:

| Peer Statistic (`10` Global Biopharma Peers) | YoY Rev Growth | Gross Margin | EBITDA Margin | EV / LTM Rev | EV / LTM EBITDA | Forward P/E (NTM) | Dividend Yield |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Maximum** | `39.0%` | `84.0%` | `53.8%` | `14.9x` | `27.6x` | `27.3x` | `6.0%` |
| **75th Percentile** | `8.1%` | `79.5%` | `44.8%` | `8.4x` | `18.3x` | `18.7x` | `3.0%` |
| **Median** | **`6.9%`** | **`74.5%`** | **`40.5%`** | **`6.5x`** | **`15.9x`** | **`17.7x`** | **`2.3%`** |
| **25th Percentile** | `3.3%` | `72.5%` | `36.9%` | `5.2x` | `14.4x` | `16.4x` | `1.9%` |
| **Minimum** | `-1.0%` | `68.0%` | `34.1%` | `3.1x` | `8.5x` | `9.2x` | `0.5%` |
| **Merck & Co. (`MRK` @ `$141.32`)** | **`3.2%`** | **`71.8%`** | **`42.5%`*** | **`5.9x`** | **`13.8x`*** | **`15.7x`** | **`2.4%`** |

*\*MRK LTM Adjusted EBITDA (`$28,645M`, `42.5%` margin) excludes one-time 2026 BD/IPR&D & restructuring; MRK Fwd P/E based on FY2027E Non-GAAP EPS (`$9.01`, post-`$3.0B` recurring BD).*

### Applied Relative Valuation (`$143.48/share` Base Comps)
Because Merck faces a 2028 single-product LOE cliff (`49%` revenue concentration), it structurally warrants a **12%–15% discount to the 10-peer median** (while commanding a decisive premium over acute LOE-distressed peers `BMY` [`8.6x` EBITDA / `9.2x` P/E] and `PFE` [`8.5x` / `9.6x`] thanks to `WINREVAIR`, `OHTUVAYRE`, `KEYTRUDA QLEX`, and `Animal Health`):
* **EV / FY2027E GAAP EBITDA (`$30,285M`, post-SBC & post-`$3.0B` BD):** Applied **`13.5x`** (`-15%` vs. `15.9x` median; range `11.5x–15.5x`) → **`$147.24/share`** (range `$122.89 – $171.59`).
* **Forward P/E on FY2027E Non-GAAP EPS (`$9.01`, post-`$3.0B` BD):** Applied **`15.5x`** (`-12%` vs. `17.7x` median; range `13.0x–18.0x`) → **`$139.72/share`** (range `$117.18 – $162.26`).
* **Blended Trading Comps (`50% / 50%`):** **`$143.48/share`** (range **`$120.04 – $166.92`**).

---

## 5. BLENDED TARGET PRICE, FOOTBALL FIELD & SCENARIO ANALYSIS

| Valuation Methodology | Low ($/sh) | Base ($/sh) | High ($/sh) | Weight | Weighted Base ($/sh) |
|---|---:|---:|---:|---:|---:|
| **DCF — Perpetuity Growth (`2027E–2031E`, EOY)** | `$117.86` | **`$139.91`** | `$171.86` | **`50%`** | `$69.96` |
| **DCF — Exit EV/EBITDA (`12.5x` FY31E, EOY)** | `$116.13` | **`$127.55`** | `$139.44` | **`25%`** | `$31.89` |
| **Global Biopharma Trading Comps (`EV/EBITDA` & `P/E`)** | `$120.04` | **`$143.48`** | `$166.92` | **`25%`** | `$35.87` |
| *52-Week Trading Range (Reference Only)* | *`$96.06`* | *`$141.32`* | *`$156.92`* | *`0%`* | *`$0.00`* |
| **BLENDED 12-MONTH PRICE TARGET** | **`$117.97`** | **`$137.71` → `$138.00`** | **`$162.52`** | **`100%`** | **`$137.71`** |

### Bear / Base / Bull Scenario Probability-Weighted Cross-Check

| Scenario | Prob. | FY31E Rev ($M) | FY31E EBITDA ($M) | DCF Perp ($/sh) | Blended Target ($/sh) | Implied Return | Weighted Contrib. |
|---|---:|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case 1`)** | `25%` | `$61,030` | `$21,363` | `$83.50` | **`$91.12`** (`$91`) | `-35.6%` | `$22.78` |
| **Base Case (`Case 2`)** | `50%` | `$75,910` | `$30,785` | `$139.91` | **`$137.71`** (`$138`) | `-2.3%` | `$68.86` |
| **Bull Case (`Case 3`)** | `25%` | `$92,150` | `$40,955` | `$207.29` | **`$191.33`** (`$191`) | `+35.1%` | `$47.83` |
| **Prob.-Weighted Expected Value** | **`100%`** | **`$76,250`** | **`$30,972`** | **`$142.65`** | **`$139.47`** | **`-1.3%`** | **`$139.47`** |

*Exact Arithmetic Check:* `0.25 × $91.12 + 0.50 × $137.71 + 0.25 × $191.33 = $22.78 + $68.86 + $47.83 = $139.47` — tightly corroborating our `$138.00` blended target and **`HOLD`** rating!

---

## 6. KEY UPCOMING CATALYSTS & RISKS TO TARGET

1. **Q1 2027 (Feb 2027) — FY2026 Earnings & First FY2027 Guidance + CMS IRA Part B IPAY 2028 Drug Selection List:** Definitive clarity on whether CMS selects IV KEYTRUDA alone or aggregates subcutaneous **KEYTRUDA QLEX** into IPAY 2028 negotiation — the single largest binary stock catalyst (`±$18–$25/sh` impact `[ASSUMPTION]`).
2. **March 22, 2027 — FDA PDUFA for `ENFLONSIA` (`SMART` Second-Season Infant RSV sBLA):** Expands pediatric RSV addressable population across two seasons.
3. **April 22, 2027 — FDA PDUFA for `IDVYNSO` (HIV Two-Drug Oral Regimen sNDAs):** Re-establishes Merck's presence in modern HIV therapy.
4. **June 15, 2027 (or earlier) — FDA Priority Review PDUFA for `sac-TMT` (`TroFuse-005` Endometrial Cancer):** First U.S. regulatory approval of Merck's flagship TROP2 ADC platform.
5. **H2 2027 — Phase 3 Readouts (`Enlicitide` CORALreef Lipids/CVOT Updates, `Tulisokibart` IBD, `WINREVAIR` CADENCE PH-LHD, `MK-1406` Universal Flu):** Pivotal de-risking events determining whether Merck shifts toward our `$191` Bull Case or `$91` Bear Case.

*Draft Notice: This valuation analysis is staged solely as an internal draft (`DRAFT — FOR INTERNAL ANALYST REVIEW ONLY`) and does not constitute investment advice. All forward projections represent `[ASSUMPTION]` draft estimates subject to review by `[ANALYST NAME — REVIEW REQUIRED]`.*
