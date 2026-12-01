# Equity Research AI Harness for Google Antigravity

An institutional-grade **Google Antigravity** AI harness — paired with a **deterministic 3-pillar financial accuracy validation engine** (SEC EDGAR historicals, live market data, and cross-artifact consistency) — for public equity research, financial modeling, sector & competitive analysis, and ongoing coverage management.

This repository started from [`anthropics/financial-services`](https://github.com/anthropics/financial-services) (`@3e32c22`, Apache-2.0) and has been substantially re-architected, hardened, and expanded for Google Antigravity and standalone public-equity workflows.

---

## How This Repo Differs from `anthropics/financial-services`

Here is what changed and what was built from scratch compared to the upstream Claude plugin suite:

| Dimension | `anthropics/financial-services` (`@3e32c22`) | `edipal/equity-research` (This Repo) |
|---|---|---|
| **Target Platform** | Claude Cowork plugins, Claude Code marketplace, Claude Managed Agents (`agent.yaml`), and Microsoft 365 add-in tooling | Native **Google Antigravity** workspace (`AGENTS.md`, trigger-scoped `.agents/rules/`, `.agents/skills/`, `.agents/agents/`) — zero manual plugin install |
| **Domain Scope** | Broad multi-vertical FSI suite (IB, PE, equity research, fund admin, GL recon, KYC/ops, wealth advisory, partner plugins) | Focused, end-to-end **public equity research** harness (equity research + core financial modeling + public-equity unit economics) |
| **Agents & Orchestration** | 10 vertical/ops agents; no dedicated equity-coverage lead coordinator; separate plugin-bundled skill copies | **4 tightly integrated agents** sharing one canonical skill tree, including an original **`equity-analyst`** lead coordinator, single-revision post-earnings flow (`model-update` → `audit-xls` → note), and interactive/subagent review checkpoints |
| **Rules & Guardrails** | Plugin hooks & per-skill prompts; no always-on trigger-scoped rule layer | **3 modular trigger-scoped rules** (`always_on` research integrity, anti-prompt-injection & verification gate; `model_decision` financial modeling standards; `glob` output standards) |
| **Data Sources** | Centered on paid institutional MCP connectors (`financial-analysis/.mcp.json`, LSEG, S&P Global) | **Runs on free public data out of the box** (SEC EDGAR XBRL, official filings/releases, `yfinance`); institutional MCP connectors are opt-in and take priority when configured ([`docs/data-sources.md`](docs/data-sources.md)) |
| **Modeling & Valuation Rigor** | Baseline DCF (`Net Debt / EV` WACC weights), template-first 3-statement, PE-oriented unit economics, Office JS/GUI authoring | **Institutional methodology fixes**: 3-tranche gross-debt WACC (`E+D+P`), mid-year UFCF & perpetuity TV vs. EOY exit-multiple discounting, strict GAAP SBC expensing, ASC 740 NOL/DTA & ASC 842 lease guards, sector-specific methodologies (banks/insurers/HoldCos/Up-C), scratch-build 3-statement, public-equity unit economics |
| **Deliverable Authoring** | Claude / Cowork / Office JS GUI workflows | **Programmatic Python pipeline** (`openpyxl`, `python-docx`, `python-pptx`, `matplotlib`, `seaborn`, `pypdf`) + headless LibreOffice PDF/PNG visual verification |
| **Formula & Accuracy QA** | Basic `validate_dcf.py`; no LibreOffice recalculator, no OOXML safety scanner, no ground-truth verifier | **Full deterministic QA stack**: `recalc_xlsx.py` + `xlsx_scan.py` (non-destructive audit, What-If Data Table & lossy-feature guardrails, `--strip-data-tables` throwaway mode), `build_dcf_skeleton.py`, hardened `validate_dcf.py`, `validate_harness.py`, and **3-pillar `verify_coverage.py`** (SEC EDGAR XBRL + `yfinance` market data + cross-artifact/accounting invariants + issuer registry) |
| **Automated Tests & CI** | Plugin manifest/secret checks | Comprehensive `unittest` & real-LibreOffice integration suite (`tests/test_scripts.py`, `tests/test_verify_coverage.py`) running in GitHub Actions CI with `REQUIRE_FULL_TEST_SUITE=1` |

For the full file-by-file provenance and Apache-2.0 §4(b) modification log, see [`NOTICE`](NOTICE).

---

## Quickstart

### Prerequisites
- **Python 3.12 recommended** (tested in CI; required for modeling, charting, document assembly, and validation scripts — on macOS, prefer Homebrew/python.org over Apple's older system Python 3.9)
- **LibreOffice** (`soffice`) — required for Excel formula recalculation (`scripts/recalc_xlsx.py`), LibreOffice integration tests, and `.docx`/`.pptx` PDF rendering (`sudo apt-get install libreoffice` on Ubuntu/Debian or `brew install --cask libreoffice` on macOS)
- **Poppler** (`pdftoppm`, optional) — used for visual PNG slide/page checks on generated `.pptx`/`.docx` deliverables (`sudo apt-get install poppler-utils` on Ubuntu/Debian or `brew install poppler` on macOS)

### Setup
1. **Open this repository in Google Antigravity** (App, CLI `agy`, or IDE extension). Antigravity automatically discovers `AGENTS.md`, `.agents/rules/`, `.agents/skills/`, and `.agents/agents/` — no manual installation required.
2. **Install Python dependencies** *(can only be skipped if you want Markdown-only drafts with no Python scripts and no `.xlsx`/`.docx`/`.pptx`/chart output)*:
   ```bash
   python3 -m venv .venv   # use python3.12 if your default python3 is older (e.g., macOS 3.9)
   source .venv/bin/activate
   pip install -r requirements.txt
   ```
3. **Export your SEC EDGAR User-Agent** *(required by SEC fair-access policy for automated EDGAR pulls and default online `verify_coverage.py` runs; without it, default live SEC verification returns `UNVERIFIED` / exit `2` unless `--no-verify-sec-live` or `--offline` is passed)*:
   ```bash
   export SEC_EDGAR_USER_AGENT="YourName your.email@example.com"
   ```
4. *(Optional)* **Configure institutional MCP connectors** (FactSet, S&P Global, Daloopa, LSEG, etc.) by copying [`config/mcp_config.example.json`](config/mcp_config.example.json) to `.agents/mcp_config.json` (gitignored) and keeping only vendors you subscribe to — see [`docs/data-sources.md`](docs/data-sources.md). The harness runs on free public sources out of the box (SEC EDGAR, earnings releases, `yfinance`, web research, and local/Drive files) and prioritizes configured MCP connectors when present.
5. **Start researching** by typing a natural prompt or invoking any skill directly as a slash command (e.g., `/sector-overview AI networking`, `/competitive-analysis Cloud Observability`, `/dcf-model MSFT`, `/earnings-analysis NVDA Q3 FY26`), or switch to a specialist agent via `/agents` (or `agy --agent equity-analyst`).

---

## Harness Architecture

```text
equity-research/
├── AGENTS.md                        # Always-on workspace operating guide & canonical file naming
├── LICENSE                          # Apache License 2.0
├── NOTICE                           # Upstream provenance & Apache-2.0 §4(b) modification log
├── requirements.txt                 # Python dependencies for modeling, charts, docs & verification
├── .github/
│   └── workflows/
│       └── validate.yml             # GitHub Actions CI (harness schema + LibreOffice + test suite)
├── .agents/
│   ├── rules/                       # Modular Antigravity rules (trigger-scoped)
│   │   ├── research-integrity.md    # always_on: anti-prompt-injection, citations, drafts-only, verify gate
│   │   ├── financial-modeling.md    # model_decision: Excel formulas, palette, QA gates
│   │   └── research-outputs.md      # glob (research/**/*): directory & formatting standards
│   ├── agents/                      # 4 custom agents (primary or background subagents)
│   │   ├── equity-analyst.md        # Lead coverage analyst & subagent coordinator (original)
│   │   ├── earnings-reviewer.md     # End-to-end post-earnings print & model reviewer
│   │   ├── market-researcher.md     # Sector primer, competitive landscape, comps & ideas
│   │   └── model-builder.md         # Scratch 3-statement, DCF, comps & unit economics builder
│   └── skills/                      # 18 skills (auto-discovered + /<name> slash commands)
│       └── dcf-model/
│           └── scripts/             # build_dcf_skeleton.py & validate_dcf.py
├── config/
│   └── mcp_config.example.json      # Opt-in MCP template (copy to gitignored .agents/mcp_config.json)
├── docs/
│   └── data-sources.md              # Public filings (SEC EDGAR) & optional MCP setup
├── scripts/
│   ├── verify_coverage.py           # 3-pillar deterministic coverage accuracy verification CLI
│   ├── validators/                  # SEC XBRL, yfinance market, cross-artifact & issuer registry engine
│   ├── recalc_xlsx.py               # LibreOffice Excel formula recalculation & error scan
│   ├── xlsx_scan.py                 # Shared low-memory read_only=True OOXML & formula scanner
│   └── validate_harness.py          # Automated Antigravity harness schema validator
├── tests/
│   ├── test_scripts.py              # Harness, OOXML, LibreOffice & DCF integration tests
│   └── test_verify_coverage.py      # Deterministic coverage-validator & regression tests
└── research/                        # Local research staging workspace (or use a separate coverage repo)
```

> **Keeping coverage in a separate repository (recommended):** Store generated models, reports, theses, and primary-source `data/` files in a separate (typically private) coverage repository rather than inside this harness repo. Point [`scripts/verify_coverage.py`](scripts/verify_coverage.py) at it via `--companies-root <path>/companies` or `EQUITY_RESEARCH_COMPANIES_DIR=<path>/companies`. See [`research/README.md`](research/README.md).

---

## Included Skills & Slash Commands (18)

Every folder in `.agents/skills/` is both **semantically discovered** by Antigravity and directly callable via `/<skill-name>` (grouped identically to [`AGENTS.md`](AGENTS.md)):

### Single-Name Coverage & Earnings (7)
| Slash Command | Purpose | Example Prompt |
|---|---|---|
| `/initiating-coverage` | 5-task institutional initiation draft workflow (company research, 5-tab model, 4-tab valuation, charts where disclosed, DOCX report assembly) with templates and quality checklists | *"Run `/initiating-coverage` for `COST` and verify with `verify_coverage.py` before staging."* |
| `/earnings-preview` | Pre-earnings setup with verified consensus benchmarks, KPIs to watch, and bull/base/bear stock reaction scenarios | *"Run `/earnings-preview` for `MSFT` ahead of next week's quarterly release."* |
| `/earnings-analysis` | Fast-turnaround post-earnings update draft (timeliness check, strict pre-print consensus variance, call read, revised estimates, thesis impact) | *"Run `/earnings-analysis` on `NVDA` Q3 FY26 results and earnings call transcript."* |
| `/model-update` | Roll an existing coverage model forward with new quarterly actuals, guidance, and assumption changes | *"Run `/model-update` for `AAPL` with Q4 actuals and updated FY26 guidance."* |
| `/thesis-tracker` | Maintain a living investment thesis with pillars, bull/base/bear cases, and disconfirming evidence checks | *"Run `/thesis-tracker` on `ADBE` — stress-test the bull case and check disconfirming triggers."* |
| `/catalyst-calendar` | Track upcoming earnings dates (`Confirmed` / `Projected [ASSUMPTION]`), investor days, launches, regulatory milestones, and macro prints | *"Run `/catalyst-calendar` to build a 90-day event calendar across my coverage universe."* |
| `/morning-note` | Concise 7am-style morning meeting draft summarizing overnight developments and actionable ideas | *"Write today's `/morning-note` summarizing overnight news and this week's key prints."* |

### Sector, Competitive & Idea Sourcing (3)
| Slash Command | Purpose | Example Prompt |
|---|---|---|
| `/sector-overview` | Comprehensive industry primer (market sizing, value chain, structural drivers, and thematic trends) | *"Run `/sector-overview` on Aerospace & Defense covering TAM, value chain, and top public names."* |
| `/competitive-analysis` | Competitive landscape reports & decks, positioning matrices, competitor deep-dives, and moat synthesis | *"Run `/competitive-analysis` on Cloud Observability comparing `DDOG`, `DT`, and `ESTC`."* |
| `/idea-generation` | Quantitative stock screens (SEC EDGAR XBRL, `yfinance`, Form 4, FINRA short interest) and thematic sweeps (`5–10` candidates) | *"Run `/idea-generation` to screen mid-cap Healthcare stocks with `>15%` ROIC and `<15x` EV/EBITDA."* |

### Valuation, Modeling & Unit Economics (4)
| Slash Command | Purpose | Example Prompt |
|---|---|---|
| `/comps-analysis` | Comparable company trading multiples (full EV, LTM/NTM calendarized `EV/Rev`, `EV/EBITDA`, `P/E`, `"NM"` guards) with Max/75th/Median/25th/Min statistics | *"Run `/comps-analysis` for large-cap payments networks (`V`, `MA`, `ADYEN.AS`, `PYPL`)."* |
| `/dcf-model` | Institutional 2-sheet DCF model (gross-capitalization `E + D + P` WACC, Bear/Base/Bull `INDEX` blocks, mid-year FCF & `N - 0.5` perpetuity TV, end-of-year exit-multiple TV, `IF(WACC<=g,"NM",...)` `SUMPRODUCT` 5×5 live sensitivities) + `build_dcf_skeleton.py` & `validate_dcf.py` | *"Build a `/dcf-model` for `MSFT` with a 5×5 sensitivity table on WACC and terminal growth."* |
| `/three-statement-model` | Scratch-built or template-populated integrated Income Statement, Balance Sheet, and Cash Flow model (ASC 740 NOL/DTA, revolver sweep, equity roll-forwards) | *"Build a `/three-statement-model` from scratch for `ISRG` using its latest 10-K and 10-Q."* |
| `/unit-economics` | Public-equity & SaaS recurring-revenue unit economics (ARR/billings bridge, cohorts/proxies, lagged CAC, NDR/GRR, LTV/CAC, Rule of 40) | *"Run `/unit-economics` on `NOW` to evaluate net retention, CAC payback, SBC, and Rule of 40."* |

### Quality Assurance & Deliverable Authoring (4)
| Slash Command | Purpose | Example Prompt |
|---|---|---|
| `/audit-xls` | Read-only spreadsheet & model audit (non-destructive `recalc_xlsx.py` default / `--check-only`, balance checks, cash tie-out, hardcode detection) | *"Run `/audit-xls` on `research/companies/MSFT/models/` and verify zero formula errors."* |
| `/clean-data-xls` | Clean and normalize raw spreadsheet exports (text-stored numbers, mixed dates, duplicates, errors) | *"Run `/clean-data-xls` on `raw_financials.xlsx` to standardize dates and text-stored numbers."* |
| `/xlsx-author` | Programmatic institutional `.xlsx` creation via `openpyxl` + automated LibreOffice formula verification | *"Use `/xlsx-author` to build a multi-factor portfolio ranking workbook with live formulas."* |
| `/pptx-author` | Programmatic `.pptx` research & pitch deck creation via `python-pptx` + visual PDF/PNG verification | *"Use `/pptx-author` to create a 10-slide initiation pitch deck for `NVDA` with model-linked charts."* |

### Upstream Slash-Command Mapping (`anthropics/financial-services`)
If you are migrating from Anthropic's upstream Claude plugin commands, use the Antigravity skill equivalents:

| Upstream Command | Antigravity Slash Command |
|---|---|
| `/earnings` | `/earnings-analysis` |
| `/dcf` | `/dcf-model` |
| `/comps` | `/comps-analysis` |
| `/initiate` | `/initiating-coverage` |
| `/3-statement-model` | `/three-statement-model` |
| `/debug-model` | `/audit-xls` |
| `/screen` | `/idea-generation` |
| `/sector` | `/sector-overview` |
| `/thesis` | `/thesis-tracker` |
| `/catalysts` | `/catalyst-calendar` |

---

## Custom Agents (4)

Select any agent as your primary session agent (`/agents` in CLI, `agy --agent <name>`, or in the Antigravity App) or let the main agent delegate tracks in parallel:

| Custom Agent | End-to-End Pipeline | Example Prompt |
|---|---|---|
| **`equity-analyst`** | Lead equity analyst for initiating coverage, thesis tracking, catalyst monitoring, and coordinating subagents *(original to this repo)* | *"Use `equity-analyst` to run a quarterly thesis and catalyst review across `MSFT`, `NVDA`, and `GOOGL`."* |
| **`earnings-reviewer`** | End-to-end earnings cycle processor (variance read → `model-update` → `audit-xls` → `earnings-analysis` / `morning-note` → `thesis-tracker`) | *"Use `earnings-reviewer` to process `NVDA`'s latest earnings release end-to-end and update `thesis.md`."* |
| **`market-researcher`** | Sector & thematic researcher (`sector-overview` → `competitive-analysis` → `comps-analysis` → `idea-generation` shortlisting `3–5` high-conviction ideas from `5–10` candidates → optional `pptx-author`) | *"Use `market-researcher` to research Medical Devices & Diagnostics and shortlist the top 3 investment ideas."* |
| **`model-builder`** | Institutional modeler (`three-statement-model`, `dcf-model`, `comps-analysis`, `unit-economics`, `xlsx-author` → `audit-xls`, with human review checkpoint) | *"Use `model-builder` to build an integrated 3-statement + DCF workbook for `COST` and run `/audit-xls`."* |

---

## Validation, Accuracy Auditing & Maintenance

Run the built-in harness validator after editing any rule, skill, or custom agent:

```bash
python3 scripts/validate_harness.py
```

Run the 3-pillar deterministic coverage accuracy verifier against live SEC EDGAR + market data (or offline for local historical/consistency checks). Single-ticker commands expect an existing `research/companies/<TICKER>/` folder, or point at a separate coverage repo via `--companies-root <path>/companies` / `EQUITY_RESEARCH_COMPANIES_DIR`:

```bash
# Live 3-pillar verification for one ticker (requires SEC_EDGAR_USER_AGENT):
python3 scripts/verify_coverage.py --ticker <TICKER>

# Point at a separate coverage repository (or set EQUITY_RESEARCH_COMPANIES_DIR):
python3 scripts/verify_coverage.py --companies-root ../equity-research-coverage/companies --all

# Offline SEC-filer historical + cross-artifact consistency check (no network):
python3 scripts/verify_coverage.py --ticker <TICKER> --pillars historical,consistency --offline
```

Recalculate and audit Excel models for formula errors with `recalc_xlsx.py` (an optional positional timeout in seconds defaults to `30`):
- **Default / `--check-only`:** Non-destructive read-only audit in a temporary directory; leaves the input workbook untouched on disk.
- **`--in-place`:** Atomically replaces a newly Python-generated `.xlsx` file with LibreOffice-recalculated cached values (refuses What-If data tables and LibreOffice-lossy Excel features).
- **`--output <PATH>`:** Writes recalculated cached values to a separate copy (use before running `validate_dcf.py` if you want to keep the original file untouched).

```bash
# Non-destructive read-only audit of an existing workbook:
python3 scripts/recalc_xlsx.py research/companies/<TICKER>/models/<TICKER>_Financial_Model_YYYY-MM-DD.xlsx

# Recalculate a newly openpyxl-generated workbook in place so cached values are populated on disk:
python3 scripts/recalc_xlsx.py research/companies/<TICKER>/models/<TICKER>_Financial_Model_YYYY-MM-DD.xlsx --in-place
python3 .agents/skills/dcf-model/scripts/validate_dcf.py research/companies/<TICKER>/models/<TICKER>_Financial_Model_YYYY-MM-DD.xlsx
```

Run the automated test suite (harness, OOXML, real LibreOffice recalculation, DCF validation, and coverage verification). Pass `REQUIRE_FULL_TEST_SUITE=1` to fail fast if LibreOffice or required Python packages are missing — without it, LibreOffice tests are silently skipped when `soffice` is not installed:

```bash
REQUIRE_FULL_TEST_SUITE=1 python3 -m unittest discover -s tests -v
```

---

## License & Attribution

Licensed under the **Apache License 2.0** (see [`LICENSE`](LICENSE) and [`NOTICE`](NOTICE)). Originally adapted from [`anthropics/financial-services`](https://github.com/anthropics/financial-services) (`@3e32c22`) and substantially expanded for Google Antigravity and deterministic financial verification.