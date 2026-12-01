# DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE)

**VALUATION ANALYSIS: Arm Holdings plc (NASDAQ: ARM)**  
**Report Date:** November 30, 2026 | **Valuation As-Of Date:** November 27, 2026 Close  
**Prepared for Review By:** `[ANALYST NAME — REVIEW REQUIRED]`  
**Model Reference:** `research/companies/ARM/models/ARM_Financial_Model_2026-11-30.xlsx` (`1,424` live formulas; `0` errors; `0` uncached; `validate_dcf.py` PASS)

---

## Executive Valuation Summary

We initiate coverage on **Arm Holdings plc (`NASDAQ: ARM`)** with a **`SELL`** rating and a **12-Month Target Price of `$102.00`** *(unrounded blended target `$102.42`)*, implying **`-40.5%`** downside from the November 27, 2026 closing price of **`$171.55`** (`0.0%` dividend yield; standardized rating scale: `Buy >= +15%`, `Hold -10% to +15%`, `Sell <= -10%`).

| Headline Valuation Metric | Value | Basis / Source |
|---|---:|---|
| **Investment Rating** | **SELL** | Implied Return `-40.5%` (`<= -10.0%` Sell threshold) |
| **Current Share Price** | **$171.55** | NASDAQ close November 27, 2026 (Yahoo Finance) |
| **12-Month Target Price (Rounded)** | **$102.00** | Unrounded blended `$102.42` (`30%` Perp DCF / `35%` Exit DCF / `35%` Comps) |
| **Implied 12-Month Return** | **-40.5%** | `$102.00 / $171.55 - 1` (`0.0%` dividend yield) |
| **52-Week Trading Range (Intraday)** | **$100.02 – $452.70** | Yahoo Finance (`2025-11-28` to `2026-11-27`; `-62.1%` off peak) |
| **Fully Diluted Shares (TSM)** | **1,093.0M** | `1,070.0M` basic (Q2 FY27 6-K) + `23.0M` unvested RSUs/PSUs (`$0` strike) |
| **Fully Diluted Market Capitalization** | **$187,504.2M** | `$171.55 × 1,093.0M` (`$187.5B`) |
| **Total Gross Debt (Finance Leases Only)** | **$54.0M** | `$20.0M` current (Q2 6-K Note 2) + `$34.0M` NC carry `[ASSUMPTION]`; `$0` bank debt |
| **Less: Cash & Short-Term Investments** | **($3,621.0M)** | `$3,251.0M` cash + `$370.0M` ST investments (Q2 FY27 6-K) |
| **Less: Non-Operating Equity Investments** | **($599.0M)** | Public (`$243M`), FVO (`$157M`), & other equity stakes (Q2 FY27 6-K) |
| **Current Enterprise Value (Market EV)** | **$183,338.2M** | `MktCap + GrossDebt - Cash&STI - EquityInv` (ASC 842 Op Leases `$480M` excl.) |
| **WACC / Terminal Growth (`g`) / Exit Multiple** | **11.59% / 3.50% / 28.0x** | Gross-cap WACC (`Rf 4.94%`, `β 1.40`, `ERP 4.75%`); EOY `t = 5.0` TV |
| **Current EV / LTM Q2 FY27A Revenue / EBITDA** | **33.6x / 152.1x** | vs. Peer LTM Median `13.7x` EV/Rev and `32.5x` EV/EBITDA |
| **Current EV / FY2028E Revenue / GAAP EBITDA** | **20.8x / 63.3x** | Even two years out post-AGI CPU ramp, trades at massive premium |

**Core Valuation Thesis:** Arm is an irreplaceable global semiconductor ISA monopoly gaining rapid hyperscaler data center share (`>60%` by year-end CY2026) and launching production silicon (`Arm AGI CPU`). Nevertheless, even after correcting `-62.1%` from its June 2026 `$452.70` peak, **`$171.55` (`$187.5B` diluted market cap) remains fundamentally disconnected from intrinsic cash flows and peer multiples**. Our Base Case already awards Arm aggressive operational success—`25.6%` 5-year revenue CAGR (`$4,920M` FY2026A → `$15,406M` FY2031E), hitting management's `$2.0B` FY2027–FY2028 Arm AGI CPU target and scaling silicon to `$4.0B` by FY2031E while expanding GAAP EBIT margins `+2,390 bps` from `18.3%` to `42.2%` `[ASSUMPTION]`. Yet with Stock-Based Compensation (`$1,052M` FY2026A; `$3,406.6M` unrecognized over `1.5` years) treated honestly as a real economic expense—never added back to UFCF—and AGI CPU structurally diluting gross margin from `97.5%` to `86.2%`, intrinsic Perpetuity DCF yields **`$45.38/sh`**, Exit Multiple DCF (`28.0x` FY2031E GAAP EBITDA) yields **`$119.48/sh`**, and generous forward peer multiples (`18.0x` FY2028E Revenue / `42.0x` FY2028E GAAP EBITDA) yield **`$148.66/sh`** and **`$115.03/sh`**. Even our **Bull Case (`33.0%` CAGR to `$20.5B` revenue!)** implies a blended value of `$160.44/sh`, indicating today's price already bakes in Bull-case execution with asymmetric downside.

---

## 1. Base Case Financial Projections (FY2026A–FY2031E)

Our integrated 3-statement forecast (`ARM_Financial_Model_2026-11-30.xlsx`) anchors FY2027E on H1 FY2027A actuals (`$2,732M` revenue), Q3 FY2027 guidance (`$1,540M ± $50M` midpoint), and initial Q4 FY2027 commercial deliveries of Arm AGI CPU (`$250M` `[ASSUMPTION]`). GAAP and Non-GAAP metrics are explicitly separated and reconciled below.

| Base Case Projections ($M, except per-share) | FY2024A | FY2025A | FY2026A | LTM Q2FY27A | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E | 26A–31E CAGR |
|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Royalty Revenue | $1,802 | $2,168 | $2,613 | $2,793 | $2,961 | $3,730 | $4,700 | $5,734 | $6,766 | +21.0% |
| License & Other Revenue | $1,431 | $1,839 | $2,307 | $2,671 | $2,960 | $3,315 | $3,746 | $4,196 | $4,615 | +14.9% |
| Production Silicon (Arm AGI CPU) | $0 | $0 | $0 | $0 | $250 | $1,750 | $2,800 | $3,500 | $4,025 | N/A |
| **Total Consolidated Revenue** | **$3,233** | **$4,007** | **$4,920** | **$5,464** | **$6,170** | **$8,795** | **$11,246** | **$13,430** | **$15,406** | **+25.6%** |
| *YoY Revenue Growth (%)* | *+20.7%* | *+23.9%* | *+22.8%* | *+11.1%* | *+25.4%* | *+42.5%* | *+27.9%* | *+19.4%* | *+14.7%* | — |
| **GAAP Gross Profit** | **$3,079** | **$3,886** | **$4,799** | **$5,324** | **$5,886** | **$7,758** | **$9,722** | **$11,577** | **$13,276** | **+22.6%** |
| *GAAP Gross Margin (%)* | *95.2%* | *97.0%* | *97.5%* | *97.4%* | *95.4%* | *88.2%* | *86.4%* | *86.2%* | *86.2%* | *-1,130 bps* |
| GAAP R&D (incl. SBC & D&A) | $1,979 | $2,071 | $2,776 | $3,130 | $3,425 | $3,870 | $4,217 | $4,566 | $4,853 | +11.8% |
| GAAP SG&A (incl. SBC & D&A) | $983 | $984 | $1,115 | $1,264 | $1,327 | $1,451 | $1,631 | $1,813 | $1,926 | +11.6% |
| **GAAP Operating Income (EBIT)** | **$111** | **$831** | **$900** | **$915** | **$1,127** | **$2,437** | **$3,874** | **$5,198** | **$6,498** | **+48.5%** |
| *GAAP EBIT Margin (%)* | *3.4%* | *20.7%* | *18.3%* | *16.7%* | *18.3%* | *27.7%* | *34.4%* | *38.7%* | *42.2%* | *+2,390 bps* |
| **GAAP EBITDA (SBC Expensed)** | **$273** | **$1,014** | **$1,149** | **$1,205** | **$1,448** | **$2,894** | **$4,447** | **$5,869** | **$7,268** | **+44.6%** |
| *GAAP EBITDA Margin (%)* | *8.4%* | *25.3%* | *23.4%* | *22.1%* | *23.5%* | *32.9%* | *39.5%* | *43.7%* | *47.2%* | *+2,380 bps* |
| Memo: Stock-Based Compensation | $1,037 | $820 | $1,052 | $1,265 | $1,487 | $1,803 | $1,968 | $2,082 | $2,157 | +15.4% |
| *Non-GAAP Operating Income (Memo)* | *$1,408* | *$1,871* | *$2,115* | *$2,405* | *$2,844* | *$4,510* | *$6,137* | *$7,591* | *$8,978* | *+33.5%* |
| *Non-GAAP Operating Margin (%)* | *43.6%* | *46.7%* | *43.0%* | *44.0%* | *46.1%* | *51.3%* | *54.6%* | *56.5%* | *58.3%* | *+1,530 bps* |
| **GAAP Net Income** | **$306** | **$792** | **$904** | **$936** | **$1,075** | **$2,054** | **$3,263** | **$4,427** | **$5,614** | **+44.1%** |
| **GAAP Diluted EPS ($)** | **$0.29** | **$0.75** | **$0.85** | **$0.87** | **$1.00** | **$1.88** | **$2.97** | **$3.99** | **$5.02** | **+42.8%** |
| *Non-GAAP Diluted EPS ($, Memo)* | *$1.23* | *$1.63* | *$1.77* | *$1.99* | *$2.33* | *$3.63* | *$4.93* | *$6.12* | *$7.28* | *+32.7%* |
| **Operating Cash Flow (CFO)** | **$1,090** | **$397** | **$1,524** | **$1,734** | **$2,688** | **$4,063** | **$5,667** | **$7,099** | **$8,486** | **+41.0%** |
| Capital Expenditures (PP&E) | ($92) | ($219) | ($545) | ($522) | ($586) | ($704) | ($731) | ($739) | ($770) | +7.2% |
| **Free Cash Flow (CFO - CapEx)** | **$998** | **$178** | **$979** | **$1,212** | **$2,102** | **$3,359** | **$4,936** | **$6,360** | **$7,715** | **+51.1%** |
| **DCF UFCF (SBC Strictly Expensed)** | — | — | **($225)** | — | **$490** | **$1,353** | **$2,679** | **$3,851** | **$4,953** | — |

*Source: Historical actuals from FY2026 Form 20-F (2026-05-26) & Q2 FY2027 Form 6-K (2026-11-04); FY2027E–FY2031E Base Case `[ASSUMPTION]` from `ARM_Financial_Model_2026-11-30.xlsx`.*

---

## 2. Gross-Capitalization WACC Build (`11.59%`)

Per institutional valuation standards, we calculate WACC strictly on **gross capitalization (`E + D + P`)**—never deducting cash (`Net Debt / EV`)—using market data as of November 27, 2026:

| WACC Component | Value | Weight / Basis | Source / Rationale |
|---|---:|---:|---|
| Risk-Free Rate (`Rf`) | **4.94%** | US 10Y Treasury | Yahoo Finance `^TNX` (`4.936%` close `2026-11-27`) |
| Equity Beta (`β`) | **1.40** | Fundamental | `[ASSUMPTION]` Peer-anchored (`EDA 1.10–1.15`, `AI Semis 1.45–1.65`); raw IPO weekly beta `2.85` / Blume `2.23` distorted by `13.6%` float |
| Equity Risk Premium (`ERP`) | **4.75%** | US Implied ERP | `[ASSUMPTION]` Institutional US ERP benchmark |
| **Cost of Equity (`Ke = Rf + β × ERP`)** | **11.59%** | **99.97% Weight** | `E = $187,504.2M` diluted market capitalization |
| Pre-Tax Cost of Debt (`Kd`) | 5.80% | Synthetic IG | `[ASSUMPTION]` `Rf 4.94% + 86 bps` (finance leases only; `$0` bank debt) |
| Marginal UK Corporate Tax Rate (`t`) | 25.00% | Statutory | FY2026 Form 20-F Note 16 |
| **After-Tax Cost of Debt (`Kd × (1-t)`)** | **4.35%** | **0.03% Weight** | `D = $54.0M` finance lease liabilities (ASC 842 op leases `$480M` excluded) |
| Preferred Stock (`Kp`) | 0.00% | 0.00% Weight | `P = $0.0M` outstanding |
| **Weighted Average Cost of Capital (WACC)** | **11.59%** | **100.00% Total** | `99.97% × 11.59% + 0.03% × 4.35% = 11.59%` (`11.5879%`) |

*Note:* Had we used Arm's Blume-adjusted empirical weekly beta (`2.23`), Cost of Equity would rise to `15.53%`, compressing Perpetuity DCF below `$30/sh`. Using a conservative, peer-anchored fundamental beta (`1.40`, WACC `11.59%`) gives Arm the benefit of the doubt on float normalization while maintaining institutional discount-rate discipline.

---

## 3. Discounted Cash Flow (DCF) Valuation — Perpetuity Growth & Exit Multiple

### Explicit 5-Year Unlevered Free Cash Flow & EOY Discounting (`t = 1.0..5.0`)

Crucially, **Stock-Based Compensation (`$1,487M` FY2027E → `$2,157M` FY2031E) remains strictly expensed in GAAP EBIT and DCF UFCF**—never added back—because recurring equity grants represent a true economic claim on shareholders (evidenced by `$529M` FY2026A and `$649M` LTM cash tax withholdings on vested RSUs plus ongoing share dilution). All explicit UFCFs and Terminal Values are discounted using **End-of-Year (EOY) discounting (`t = 1.0..5.0`; Terminal Value at `t = 5.0`)**:

| DCF UFCF Schedule ($M) | FY2027E | FY2028E | FY2029E | FY2030E | FY2031E |
|---|---:|---:|---:|---:|---:|
| Total Revenue | $6,170.4 | $8,795.3 | $11,246.2 | $13,429.7 | $15,406.4 |
| GAAP Operating Income (EBIT — SBC Expensed) | $1,127.3 | $2,436.9 | $3,873.7 | $5,197.6 | $6,497.7 |
| Less: Cash Taxes on EBIT (`21.5%` ETR) | ($242.4) | ($523.9) | ($832.8) | ($1,117.5) | ($1,397.0) |
| **Net Operating Profit After Tax (NOPAT)** | **$885.0** | **$1,913.0** | **$3,040.8** | **$4,080.1** | **$5,100.7** |
| Plus: Depreciation & Amortization (D&A) | $320.9 | $457.4 | $573.6 | $671.5 | $770.3 |
| Less: Capital Expenditures (PP&E + Intangibles) | ($629.4) | ($765.2) | ($798.5) | ($819.2) | ($862.8) |
| Plus/(Less): Net Working Capital Cash Impact | ($86.9) | ($251.9) | ($137.4) | ($81.2) | ($55.3) |
| **Unlevered Free Cash Flow (UFCF — SBC Expensed)** | **$489.6** | **$1,353.2** | **$2,678.5** | **$3,851.2** | **$4,952.9** |
| *UFCF Margin (% of Revenue)* | *7.9%* | *15.4%* | *23.8%* | *28.7%* | *32.1%* |
| Memo: GAAP EBITDA (`EBIT + D&A`) | $1,448.2 | $2,894.2 | $4,447.2 | $5,869.1 | $7,268.0 |
| EOY Discount Period (`t`) | 1.00 | 2.00 | 3.00 | 4.00 | 5.00 |
| Discount Factor (`1 / (1 + 11.59%)^t`) | 0.8962 | 0.8031 | 0.7197 | 0.6449 | 0.5780 |
| **Present Value of Explicit UFCF ($M)** | **$438.8** | **$1,086.8** | **$1,927.7** | **$2,483.9** | **$2,862.7** |

### Enterprise-to-Equity Valuation Bridge (`Perpetuity Growth` vs. `Exit Multiple`)

| Valuation Bridge ($M, except per-share) | Perpetuity Growth (`g = 3.50%`) | Exit Multiple (`28.0x FY31E EBITDA`) |
|---|---:|---:|
| PV of Explicit 5-Year UFCFs (`FY27E–FY31E`) | $8,799.8 | $8,799.8 |
| Undiscounted Terminal Value (at FY2031E) | $63,382.1 | $203,503.6 |
| **PV of Terminal Value (EOY `t = 5.0` Discount)** | **$36,633.7** | **$117,621.4** |
| **Implied Enterprise Value (DCF EV)** | **$45,433.5** | **$126,421.2** |
| *Terminal Value % of EV (Diagnostic Disclosure)* | *80.6%* | *93.0%* |
| Less: Total Gross Debt, Preferred & NCI | ($54.0) | ($54.0) |
| Plus: Cash & Short-Term Investments (`$3,621.0M`) + Non-Op Equity Inv (`$599.0M`) | $4,220.0 | $4,220.0 |
| **Implied Equity Value** | **$49,599.5** | **$130,587.2** |
| Fully Diluted Valuation Shares (TSM) | 1,093.0M | 1,093.0M |
| **Implied Share Price ($/ADS)** | **$45.38** | **$119.48** |
| **Implied Return vs. Current Price (`$171.55`)** | **-73.5%** | **-30.4%** |
| Cross-Check: Implied Exit EV/EBITDA / Implied Perpetual `g` | 8.7x FY31E EBITDA | 8.95% Implied `g` |

**Terminal Value Concentration & Valuation Gap Disclosure:** Under our Perpetuity Growth DCF, PV of Terminal Value represents **`80.6%` of Implied EV**—above the `50%–70%` mature-company diagnostic benchmark (`validate_dcf.py` informational warning). Rather than artificially tuning WACC or `g` to force TV/EV inside `50%–70%`, we transparently disclose the economic driver: Arm is a reinvestment-heavy, `25.6%`-CAGR compute franchise whose near-term GAAP UFCF is depressed by `$3.4B` of vesting SBC and elevated AGI CPU CapEx before scaling to `$4.95B` UFCF (`32.1%` margin) by FY2031E. Furthermore, a 5-year Gordon Growth model capped at `g = 3.50%` implies an exit multiple of just `8.7x` FY2031E EBITDA—clearly understating post-Year-5 franchise duration. Consequently, we weight Perpetuity DCF at **`30%`** (cash-flow gravity anchor) and pair it with **`35%` Exit Multiple DCF** (`28.0x` FY2031E GAAP EBITDA → `$119.48/sh`) and **`35%` Forward Trading Comps** (`$131.84/sh` blended).

### Centered 5×5 Live-Formula Sensitivity Tables (`DCF` Sheet)

**Table A — Perpetuity Growth DCF Implied Share Price (`WACC × Terminal Growth g`; Center = `$45.38`):**

| WACC \ Terminal `g` | `2.50%` | `3.00%` | **`3.50%`** | `4.00%` | `4.50%` |
|---:|---:|---:|---:|---:|---:|
| **`10.59%`** | $46.86 | $49.33 | $52.14 | $55.39 | $59.16 |
| **`11.09%`** | $43.97 | $46.11 | $48.53 | $51.30 | $54.49 |
| **`11.59%` (Base)** | $41.40 | $43.28 | **[$45.38]** | $47.76 | $50.48 |
| **`12.09%`** | $39.11 | $40.76 | $42.60 | $44.66 | $47.00 |
| **`12.59%`** | $37.05 | $38.51 | $40.13 | $41.93 | $43.97 |

**Table B — Exit Multiple DCF Implied Share Price (`WACC × Exit EV/EBITDA`; Center = `$119.48`):**

| WACC \ Exit Mult | `22.0x` | `25.0x` | **`28.0x`** | `31.0x` | `34.0x` |
|---:|---:|---:|---:|---:|---:|
| **`10.59%`** | $100.58 | $112.64 | $124.70 | $136.76 | $148.83 |
| **`11.09%`** | $98.47 | $110.26 | $122.05 | $133.85 | $145.64 |
| **`11.59%` (Base)** | $96.42 | $107.95 | **[$119.48]** | $131.01 | $142.54 |
| **`12.09%`** | $94.41 | $105.69 | $116.96 | $128.24 | $139.51 |
| **`12.59%`** | $92.47 | $103.49 | $114.52 | $125.55 | $136.57 |

---

## 4. Comparable Company Analysis (8 Semiconductor IP/EDA & AI Compute Peers)

We benchmark Arm against eight public peers spanning pure-play Semiconductor EDA/IP (`SNPS`, `CDNS`) and leading AI Compute / Custom Silicon / Foundry franchises (`NVDA`, `AVGO`, `AMD`, `QCOM`, `MRVL`, `TSM`) using November 27, 2026 closing prices and primary SEC filing LTM statutory financials:

| Company | Ticker | Price ($) | Market Cap ($M) | Enterprise Value ($M) | LTM Rev ($M) | YoY Rev Growth | Gross Margin | LTM EBITDA Margin | EV / LTM Rev | EV / LTM EBITDA | LTM P/E |
|---|---|---:|---:|---:|---:|---:|---:|---:|---:|---:|---:|
| Synopsys, Inc. | SNPS | $420.07 | $83,804 | $90,234 | $9,417 | +33.5% | 72.4% | 27.8% | 9.6x | 34.5x | 77.8x |
| Cadence Design Systems | CDNS | $303.91 | $83,545 | $84,422 | $6,132 | +15.8% | 86.0% | 35.2% | 13.8x | 39.1x | 60.5x |
| NVIDIA Corporation | NVDA | $150.49 | $3,654,048 | $3,615,849 | $302,970 | +40.3% | 74.7% | 66.4% | 11.9x | 18.0x | 18.9x |
| Broadcom Inc. | AVGO | $312.34 | $1,529,217 | $1,564,661 | $89,104 | +39.5% | 68.8% | 57.7% | 17.6x | 30.4x | 259.4x |
| Advanced Micro Devices | AMD | $424.54 | $705,161 | $696,464 | $45,436 | +31.2% | 53.7% | 23.8% | 15.3x | 64.5x | 92.6x |
| Qualcomm Incorporated | QCOM | $179.27 | $192,357 | $199,289 | $43,120 | -2.6% | 53.1% | 23.9% | 4.6x | 19.4x | 14.1x |
| Marvell Technology | MRVL | $140.54 | $127,020 | $128,050 | $9,450 | +15.3% | 52.2% | 19.7% | 13.5x | 68.6x | 48.1x |
| TSMC (NYSE ADR) | TSM | $353.34 | $1,832,598 | $1,769,098 | $115,714 | +31.6% | 59.9% | 68.9% | 15.3x | 22.2x | 35.5x |
| **Maximum (Peers, n=8)** | — | — | — | — | — | **+40.3%** | **86.0%** | **68.9%** | **17.6x** | **68.6x** | **259.4x** |
| **75th Percentile** | — | — | — | — | — | **+35.0%** | **73.0%** | **59.9%** | **15.3x** | **45.5x** | **81.5x** |
| **Peer Median** | — | — | — | — | — | **+31.4%** | **64.4%** | **31.5%** | **13.7x** | **32.5x** | **54.3x** |
| **25th Percentile** | — | — | — | — | — | **+15.7%** | **53.6%** | **23.8%** | **11.4x** | **21.5x** | **31.4x** |
| **Minimum** | — | — | — | — | — | **-2.6%** | **52.2%** | **19.7%** | **4.6x** | **18.0x** | **14.1x** |
| **Arm Holdings plc (Subject)** | **ARM** | **$171.55** | **$187,504** | **$183,338** | **$5,464** | **+36.4%** | **97.4%** | **22.1%** | **33.6x** | **152.1x** | **200.3x** |

*Source: Yahoo Finance closing prices (2026-11-27); LTM statutory GAAP/IFRS financials from primary SEC filings (`10-K`/`10-Q`/`20-F`).*

**Relative Valuation Takeaways:** Arm trades at **`33.6x` LTM Revenue**—a **`+145%` premium to peer median (`13.7x`)** and **`+91%` above the highest-valued peer (`AVGO` at `17.6x`)**—and **`152.1x` LTM GAAP EBITDA** (`+369%` above peer median `32.5x`), despite generating a **below-median `22.1%` GAAP EBITDA margin** due to heavy R&D and SBC. To give Arm full credit for its FY2028E AGI CPU inflection (`$8,795.3M` revenue, `$2,894.2M` GAAP EBITDA), we apply **scarcity-premium forward multiples** well above peer medians:
- **EV / FY2028E Revenue (`18.0x` Base; `14.0x – 22.0x` range):** Matching `AVGO`'s peak `17.6x` and a `+32%` premium to peer median (`13.7x`), implying **`$148.66/sh`** (`$116.47 – $180.84`).
- **EV / FY2028E GAAP EBITDA (`42.0x` Base; `32.0x – 52.0x` range):** Above `CDNS` (`39.1x`) and `SNPS` (`34.5x`), implying **`$115.03/sh`** (`$88.55 – $141.51`).
- *(Precedent M&A transactions—such as NVIDIA's terminated `$40B` bid in 2020—are assigned `0%` weight because SoftBank's `86.4%` control and global regulatory opposition make a strategic takeover implausible.)*

---

## 5. Blended 12-Month Target Price & Scenario Reconciliation

| Valuation Methodology | Low ($/sh) | Base / Target ($/sh) | High ($/sh) | Weight | Weighted Contrib. | Base Return |
|---|---:|---:|---:|---:|---:|---:|
| **DCF — Perpetuity Growth (`11.59%` WACC, `3.50%` g)** | $40.76 | $45.38 | $51.30 | 30% | $13.61 | -73.5% |
| **DCF — Exit EV/EBITDA (`28.0x` FY31E EBITDA)** | $105.69 | $119.48 | $133.85 | 35% | $41.82 | -30.4% |
| **Trading Comps — EV / FY2028E Revenue (`18.0x`)** | $116.47 | $148.66 | $180.84 | 20% | $29.73 | -13.3% |
| **Trading Comps — EV / FY2028E GAAP EBITDA (`42.0x`)** | $88.55 | $115.03 | $141.51 | 15% | $17.25 | -32.9% |
| **Blended 12-Month Target Price (Unrounded)** | **$85.79** | **$102.42** | **$119.63** | **100%** | **$102.42** | **-40.3%** |
| **Headline 12-Month Target Price (Rounded)** | — | **$102.00** | — | — | **$102.00** | **-40.5%** |

### Bear / Base / Bull Probability-Weighted Cross-Check

| Scenario | Probability | FY26A–31E Rev CAGR | FY31E GAAP EBIT Margin | Blended Value ($/sh) | Implied Return | Weighted Contrib. |
|---|---:|---:|---:|---:|---:|---:|
| **Bear Case (`Case = 1`)** | 25% | 14.9% | 31.8% | $51.72 | -69.9% | $12.93 |
| **Base Case (`Case = 2`)** | 55% | 25.6% | 42.2% | $102.42 | -40.3% | $56.33 |
| **Bull Case (`Case = 3`)** | 20% | 33.0% | 47.1% | $160.44 | -6.5% | $32.09 |
| **Probability-Weighted Expected Value** | **100%** | **24.4%** | **40.6%** | **$101.35** | **-40.9%** | **$101.35** |

*Verification:* `0.25 × $51.72 + 0.55 × $102.42 + 0.20 × $160.44 = $12.93 + $56.33 + $32.09 = $101.35`, aligning within `0.6%` of our rounded **`$102.00`** 12-month target price!

---

## 6. Key Catalysts & Risk/Reward Triggers (Next 12 Months)

1. **Q3 FY2027 Earnings Release (~February 2027):** Test of `$1.54B ± $50M` revenue guidance, whether royalty growth accelerates beyond Q2's modest `+8.1%` YoY pace, and disclosure of SoftBank unbilled contract asset conversion (`$616.4M` balance).
2. **Q4 FY2027 Initial Arm AGI CPU Deliveries & Gross Margin Reset (~May 2027):** First real-world visibility into Arm AGI CPU unit shipments, production silicon gross margin dilution (`97%` → `~90%` trajectory), and FY2028 guidance.
3. **Qualcomm Litigation Decisions (H1 CY2027):** Delaware bench trial ruling on Qualcomm's right to withhold royalties and Third Circuit appellate hearing on the Nuvia ALA termination dispute.
4. **SoftBank Margin-Loan / Secondary Float Events & CEO Retention Vote (H1 CY2027):** Shareholder general meeting vote on Rene Haas's updated retention package and any SoftBank secondary monetization of its `86.4%` (`72.0%` pledged) stake.
5. **BIS China Export Control / Affiliates Rule Finalization (Q4 CY2026–H1 CY2027):** Potential reinstatement of the suspended BIS Affiliates Rule affecting Arm China sublicensing (`14.6%`–`17.8%` of revenue).

---

*DRAFT — FOR INTERNAL ANALYST REVIEW ONLY (NOT INVESTMENT ADVICE). Prepared for review by `[ANALYST NAME — REVIEW REQUIRED]` on November 30, 2026.*
