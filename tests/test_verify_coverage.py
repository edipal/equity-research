#!/usr/bin/env python3
"""Comprehensive offline unit, fixture, and failure-injection test suite for scripts/verify_coverage.py.

Run with:
    python3 -m unittest tests/test_verify_coverage.py -v
    # or: pytest tests/test_verify_coverage.py
"""

from __future__ import annotations

import hashlib
import json
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from typing import Any
from unittest import mock

import docx
import openpyxl
from openpyxl.workbook.defined_name import DefinedName

ROOT = Path(__file__).resolve().parent.parent
SCRIPTS_DIR = ROOT / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import verify_coverage  # noqa: E402
from validators.artifact_extract import CurrencyAmount, extract_docx_artifact, extract_markdown_artifact  # noqa: E402
from validators.excel_extract import _detect_currency_from_grid, extract_model  # noqa: E402
from validators.market_client import MarketClient  # noqa: E402
from validators.models import Severity  # noqa: E402
from validators.pillar_consistency import _check_mktcap_ev_consistency, _convert_amount_to_ccy  # noqa: E402
from validators.pillar_historical import _detect_issuer_fy_offset, run_historical_pillar  # noqa: E402
from validators.pillar_market import run_market_pillar  # noqa: E402
from validators.registry import ISSUER_REGISTRY, _REGISTRY_BY_UPPER, IssuerInfo, get_issuer_info  # noqa: E402
from validators.sec_client import SecClient  # noqa: E402


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _create_synthetic_company(
    base_dir: Path,
    ticker: str = "ACME",
    *,
    rev_2025: float = 1000.0,
    bs_imbalance: float = 0.0,
    cf_cash_diff: float = 0.0,
    fcf_override: float | None = None,
    weight_sum_delta: float = 0.0,
    rating_model: str = "BUY",
    rating_val_md: str = "BUY",
    rating_thesis: str = "BUY",
    rating_docx: str = "BUY",
    current_price: float = 100.0,
    target_price: float = 120.0,
    stated_return: float = 0.20,
    wacc: float = 0.085,
    tg: float = 0.03,
    rf: float = 0.045,
    add_formula_error: bool = False,
    add_uncached_formula: bool = False,
    add_sbc_addback: bool = False,
    add_val_defined_names: bool = False,
    manifest: dict[str, Any] | None = None,
    companyfacts: dict[str, Any] | None = None,
) -> Path:
    """Build a complete self-contained synthetic company directory on disk (100% offline)."""
    cdir = base_dir / ticker
    (cdir / "models").mkdir(parents=True, exist_ok=True)
    (cdir / "reports").mkdir(parents=True, exist_ok=True)
    (cdir / "data").mkdir(parents=True, exist_ok=True)

    # 1. Build Excel model with cached values via openpyxl (values only unless uncached/error requested)
    wb = openpyxl.Workbook()
    ws_is = wb.active
    ws_is.title = "Income Statement"
    ws_is["A1"] = f"{ticker} CORP — CONSOLIDATED INCOME STATEMENT (USD Millions, except EPS)"
    ws_is["A3"] = "Line Item"
    ws_is["B3"] = "FY2023A"
    ws_is["C3"] = "FY2024A"
    ws_is["D3"] = "FY2025A"
    ws_is["E3"] = "FY2026E"

    ws_is["A4"] = "Total Revenue"
    ws_is["B4"], ws_is["C4"], ws_is["D4"], ws_is["E4"] = 800.0, 900.0, rev_2025, 1100.0
    ws_is["A5"] = "Cost of Revenue"
    ws_is["B5"], ws_is["C5"], ws_is["D5"], ws_is["E5"] = 320.0, 360.0, 400.0, 440.0
    ws_is["A6"] = "Gross Profit"
    ws_is["B6"], ws_is["C6"], ws_is["D6"], ws_is["E6"] = 480.0, 540.0, 600.0, 660.0
    ws_is["A7"] = "Operating Income (EBIT)"
    ws_is["B7"], ws_is["C7"], ws_is["D7"], ws_is["E7"] = 200.0, 225.0, 250.0, 275.0
    ws_is["A8"] = "Net Income"
    ws_is["B8"], ws_is["C8"], ws_is["D8"], ws_is["E8"] = 150.0, 170.0, 200.0, 220.0
    ws_is["A9"] = "GAAP Diluted EPS ($/sh)"
    ws_is["B9"], ws_is["C9"], ws_is["D9"], ws_is["E9"] = 1.50, 1.70, 2.00, 2.20
    if add_formula_error:
        ws_is["E10"] = "=#REF!"
    if add_uncached_formula:
        ws_is["E11"] = "=E4*0.1"

    ws_bs = wb.create_sheet("Balance Sheet")
    ws_bs["A1"] = f"{ticker} CORP — BALANCE SHEET (USD Millions)"
    ws_bs["A3"] = "Line Item"
    ws_bs["B3"], ws_bs["C3"], ws_bs["D3"], ws_bs["E3"] = "FY2023A", "FY2024A", "FY2025A", "FY2026E"
    ws_bs["A4"] = "Cash and Cash Equivalents"
    ws_bs["B4"], ws_bs["C4"], ws_bs["D4"], ws_bs["E4"] = 300.0, 350.0, 400.0, 450.0
    ws_bs["A5"] = "Total Assets"
    ws_bs["B5"], ws_bs["C5"], ws_bs["D5"], ws_bs["E5"] = 2000.0, 2200.0, 2500.0, 2700.0
    ws_bs["A6"] = "Total Liabilities"
    ws_bs["B6"], ws_bs["C6"], ws_bs["D6"], ws_bs["E6"] = 800.0, 850.0, 900.0, 950.0
    ws_bs["A7"] = "Total Stockholders' Equity"
    ws_bs["B7"], ws_bs["C7"], ws_bs["D7"], ws_bs["E7"] = 1200.0, 1350.0, 1600.0 + bs_imbalance, 1750.0

    ws_cf = wb.create_sheet("Cash Flow Statement")
    ws_cf["A1"] = f"{ticker} CORP — CASH FLOW STATEMENT (USD Millions)"
    ws_cf["A3"] = "Line Item"
    ws_cf["B3"], ws_cf["C3"], ws_cf["D3"], ws_cf["E3"] = "FY2023A", "FY2024A", "FY2025A", "FY2026E"
    ws_cf["A4"] = "Cash Provided by Operating Activities"
    ws_cf["B4"], ws_cf["C4"], ws_cf["D4"], ws_cf["E4"] = 220.0, 250.0, 300.0, 330.0
    ws_cf["A5"] = "Capital Expenditures"
    ws_cf["B5"], ws_cf["C5"], ws_cf["D5"], ws_cf["E5"] = -40.0, -45.0, -50.0, -55.0
    ws_cf["A6"] = "Free Cash Flow"
    fcf_25 = fcf_override if fcf_override is not None else 250.0
    ws_cf["B6"], ws_cf["C6"], ws_cf["D6"], ws_cf["E6"] = 180.0, 205.0, fcf_25, 275.0
    ws_cf["A7"] = "Ending Cash and Cash Equivalents"
    ws_cf["B7"], ws_cf["C7"], ws_cf["D7"], ws_cf["E7"] = 300.0, 350.0, 400.0 + cf_cash_diff, 450.0

    ws_wacc = wb.create_sheet("WACC")
    ws_wacc["A1"] = "WACC BUILD"
    ws_wacc["A3"], ws_wacc["B3"] = "Risk-Free Rate (US 10Y Treasury)", rf
    ws_wacc["A4"], ws_wacc["B4"] = "WACC", wacc
    ws_wacc["A5"], ws_wacc["B5"] = "Current Market Cap ($M)", current_price * 100.0
    ws_wacc["A6"], ws_wacc["B6"] = "Total Gross Debt ($M)", 500.0
    ws_wacc["A7"], ws_wacc["B7"] = "Cash and Cash Equivalents ($M)", 400.0
    ws_wacc["A8"], ws_wacc["B8"] = "Current Enterprise Value ($M)", current_price * 100.0 + 100.0
    ws_wacc["A9"], ws_wacc["B9"] = "Diluted Shares (M)", 100.0

    ws_dcf = wb.create_sheet("DCF")
    ws_dcf["A1"] = "DCF VALUATION"
    ws_dcf["A3"], ws_dcf["B3"] = "WACC", wacc
    ws_dcf["A4"], ws_dcf["B4"] = "Terminal Growth Rate", tg
    ws_dcf["A5"], ws_dcf["B5"] = "Enterprise Value", 12100.0
    ws_dcf["A6"], ws_dcf["B6"] = "PV of Terminal Value", 8000.0
    if add_sbc_addback:
        ws_dcf["A8"], ws_dcf["B8"] = "Stock-Based Compensation", 30.0
        ws_dcf["A9"], ws_dcf["B9"] = "Unlevered Free Cash Flow (UFCF)", "=200+B8"

    ws_val = wb.create_sheet("Valuation Summary")
    ws_val["A1"] = f"{ticker} VALUATION SUMMARY — As of 2026-11-27"
    ws_val["A3"], ws_val["B3"], ws_val["C3"], ws_val["D3"], ws_val["E3"] = (
        "Methodology", "Low", "Base", "High", "Weight"
    )
    ws_val["A4"], ws_val["B4"], ws_val["C4"], ws_val["D4"], ws_val["E4"] = (
        "DCF — Perpetuity Growth", 100.0, target_price, 140.0, 0.60
    )
    ws_val["A5"], ws_val["B5"], ws_val["C5"], ws_val["D5"], ws_val["E5"] = (
        "Trading Comps", 105.0, target_price, 135.0, 0.40 + weight_sum_delta
    )
    ws_val["A6"], ws_val["B6"], ws_val["C6"], ws_val["D6"], ws_val["E6"] = (
        "BLENDED 12-MONTH TARGET PRICE", 102.0, target_price, 138.0, 1.0 + weight_sum_delta
    )
    ws_val["A9"], ws_val["B9"] = "Current Share Price (Nov 27, 2026 Close)", current_price
    ws_val["A10"], ws_val["B10"] = "12-Month Target Price", target_price
    ws_val["A11"], ws_val["B11"] = "Implied 12-Month Price Return", stated_return
    ws_val["A12"], ws_val["B12"] = "Investment Rating", rating_model

    # Defined names matching all 61 real models
    wb.defined_names.add(DefinedName("DCF_WACC", attr_text="DCF!$B$3"))
    wb.defined_names.add(DefinedName("TerminalGrowth", attr_text="DCF!$B$4"))
    wb.defined_names.add(DefinedName("EnterpriseValue", attr_text="DCF!$B$5"))
    wb.defined_names.add(DefinedName("PV_TerminalValue", attr_text="DCF!$B$6"))
    if add_val_defined_names:
        wb.defined_names.add(DefinedName("Val_CurrentPrice", attr_text="'Valuation Summary'!$B$9"))
        wb.defined_names.add(DefinedName("Val_TargetPrice_Rounded", attr_text="'Valuation Summary'!$B$10"))
        wb.defined_names.add(DefinedName("Val_ImpliedReturn", attr_text="'Valuation Summary'!$B$11"))
        wb.defined_names.add(DefinedName("Val_RiskFreeRate", attr_text="WACC!$B$3"))
        wb.defined_names.add(DefinedName("Val_MarketCap", attr_text="WACC!$B$5"))
        wb.defined_names.add(DefinedName("Val_GrossDebt", attr_text="WACC!$B$6"))
        wb.defined_names.add(DefinedName("Val_CashAndSTInv", attr_text="WACC!$B$7"))
        wb.defined_names.add(DefinedName("Val_CurrentEV", attr_text="WACC!$B$8"))
        wb.defined_names.add(DefinedName("Val_DilutedShares", attr_text="WACC!$B$9"))

    model_path = cdir / "models" / f"{ticker}_Financial_Model_2026-11-28.xlsx"
    wb.save(model_path)

    # 2. Valuation_Analysis.md
    val_md = cdir / "reports" / f"{ticker}_Valuation_Analysis_2026-11-28.md"
    val_md.write_text(
        f"""# VALUATION ANALYSIS: {ticker} CORP
- **Date:** November 28, 2026
- **Rating:** **{rating_val_md}** *(Standardized Scale: Buy >= +15% | Hold -10% to +15% | Sell <= -10%)*
- **Current Price (Nov 27, 2026 Close):** **${current_price:.2f}**
- **12-Month Target Price:** **${target_price:.2f}**
- **Implied 12-Month Return:** **{stated_return * 100:+.1f}%**
- **Market Cap:** $10.00B | **Enterprise Value:** $10.10B
- **WACC:** {wacc * 100:.2f}% | **Terminal Growth Rate:** {tg * 100:.2f}%

| Metric ($M) | FY2024A | FY2025A | FY2026E |
|---|---:|---:|---:|
| Total Revenue | 900.0 | {rev_2025:.1f} | 1,100.0 |
| Net Income | 170.0 | 200.0 | 220.0 |
| Diluted EPS | $1.70 | $2.00 | $2.20 |
""",
        encoding="utf-8",
    )

    # 3. thesis.md
    thesis_md = cdir / "thesis.md"
    thesis_md.write_text(
        f"""# INVESTMENT THESIS: {ticker} CORP
- **Last Updated:** 2026-11-28
- **Rating:** **{rating_thesis}** *(Buy >= +15% | Hold -10% to +15% | Sell <= -10%)*
- **Current Price (2026-11-27):** **${current_price:.2f}**
- **12-Month Target Price:** **${target_price:.2f}**
- **Market Cap:** $10.00B | **Enterprise Value:** $10.10B
- **WACC / Terminal Growth:** {wacc * 100:.2f}% / {tg * 100:.2f}%
""",
        encoding="utf-8",
    )

    # 4. Initiation_Report.docx
    doc = docx.Document()
    doc.add_paragraph(f"INITIATING COVERAGE — {ticker} CORP")
    tbl = doc.add_table(rows=2, cols=4)
    headers = ["Rating", "Current Price (2026-11-27)", "12M Target Price", "WACC / Terminal Growth"]
    vals = [rating_docx, f"${current_price:.2f}", f"${target_price:.2f}", f"{wacc * 100:.2f}% / {tg * 100:.2f}%"]
    for idx, (h, v) in enumerate(zip(headers, vals)):
        tbl.rows[0].cells[idx].text = h
        tbl.rows[1].cells[idx].text = v

    ftbl = doc.add_table(rows=4, cols=4)
    f_rows = [
        ["Metric ($M)", "FY2024A", "FY2025A", "FY2026E"],
        ["Total Revenue", "900.0", f"{rev_2025:.1f}", "1,100.0"],
        ["Net Income", "170.0", "200.0", "220.0"],
        ["GAAP Diluted EPS", "1.70", "2.00", "2.20"],
    ]
    for ri, rdata in enumerate(f_rows):
        for ci, val in enumerate(rdata):
            ftbl.rows[ri].cells[ci].text = val
    doc.save(cdir / "reports" / f"{ticker}_Initiation_Report_2026-11-28.docx")

    # 5. SEC companyfacts & submissions
    cf_payload = companyfacts or {
        "cik": 999999,
        "entityName": f"{ticker} CORP",
        "facts": {
            "us-gaap": {
                "Revenues": {
                    "units": {
                        "USD": [
                            {"start": "2023-01-01", "end": "2023-12-31", "val": 800_000_000, "form": "10-K", "fy": 2023, "filed": "2024-02-20"},
                            {"start": "2024-01-01", "end": "2024-12-31", "val": 900_000_000, "form": "10-K", "fy": 2024, "filed": "2025-02-20"},
                            {"start": "2025-01-01", "end": "2025-12-31", "val": 1_000_000_000, "form": "10-K", "fy": 2025, "filed": "2026-02-20"},
                        ]
                    }
                },
                "NetIncomeLoss": {
                    "units": {
                        "USD": [
                            {"start": "2023-01-01", "end": "2023-12-31", "val": 150_000_000, "form": "10-K", "fy": 2023, "filed": "2024-02-20"},
                            {"start": "2024-01-01", "end": "2024-12-31", "val": 170_000_000, "form": "10-K", "fy": 2024, "filed": "2025-02-20"},
                            {"start": "2025-01-01", "end": "2025-12-31", "val": 200_000_000, "form": "10-K", "fy": 2025, "filed": "2026-02-20"},
                        ]
                    }
                },
                "EarningsPerShareDiluted": {
                    "units": {
                        "USD/shares": [
                            {"start": "2023-01-01", "end": "2023-12-31", "val": 1.50, "form": "10-K", "fy": 2023, "filed": "2024-02-20"},
                            {"start": "2024-01-01", "end": "2024-12-31", "val": 1.70, "form": "10-K", "fy": 2024, "filed": "2025-02-20"},
                            {"start": "2025-01-01", "end": "2025-12-31", "val": 2.00, "form": "10-K", "fy": 2025, "filed": "2026-02-20"},
                        ]
                    }
                },
                "Assets": {
                    "units": {
                        "USD": [
                            {"end": "2025-12-31", "val": 2_500_000_000, "form": "10-K", "fy": 2025, "filed": "2026-02-20"},
                        ]
                    }
                },
            }
        },
    }
    (cdir / "data" / "companyfacts.json").write_text(json.dumps(cf_payload), encoding="utf-8")
    (cdir / "data" / "submissions.json").write_text(
        json.dumps({"cik": "0000999999", "fiscalYearEnd": "1231"}), encoding="utf-8"
    )
    if manifest is not None:
        (cdir / "data" / "coverage_manifest.json").write_text(json.dumps(manifest), encoding="utf-8")

    return cdir


class TestVerifyCoverageOffline(unittest.TestCase):
    """Offline unit, integration, and failure-injection tests for verify_coverage.py."""

    def test_clean_company_passes_and_never_mutates_workbook(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "ACME", add_val_defined_names=True)
            model_path = cdir / "models" / "ACME_Financial_Model_2026-11-28.xlsx"
            before_hash = _sha256(model_path)

            sec_client = SecClient(base / "cache", offline=True)
            mkt_client = MarketClient(base / "cache", offline=True)
            # Offline with committed SEC companyfacts passes historical + consistency
            rep = verify_coverage.verify_single_company(
                "ACME",
                cdir,
                pillars=["historical", "consistency"],
                sec_client=sec_client,
                market_client=mkt_client,
            )
            self.assertEqual(rep.status, "PASS", msg=[c.to_dict() for c in rep.checks if c.severity != Severity.PASS])
            self.assertEqual(rep.counts["fail"], 0)
            self.assertEqual(rep.counts["warn"], 0)

            # Requesting market pillar offline with no cached market data MUST roll up to UNVERIFIED (Fix 2)
            rep_all = verify_coverage.verify_single_company(
                "ACME",
                cdir,
                pillars=["historical", "market", "consistency"],
                sec_client=sec_client,
                market_client=mkt_client,
            )
            self.assertEqual(rep_all.status, "UNVERIFIED")
            skip_ids = {c.id for c in rep_all.checks if c.severity == Severity.SKIP}
            self.assertIn("MKT.PRICE", skip_ids)
            self.assertIn("MKT.RF", skip_ids)
            # Workbook bytes strictly untouched
            self.assertEqual(_sha256(model_path), before_hash)

    def test_cli_json_schema_and_exit_codes(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "ACME")
            out_json = base / "out.json"
            out_md = base / "out.md"

            proc = subprocess.run(
                [
                    sys.executable,
                    str(SCRIPTS_DIR / "verify_coverage.py"),
                    "--ticker",
                    "ACME",
                    "--company-dir",
                    str(cdir),
                    "--cache-dir",
                    str(base / "cache"),
                    "--pillars",
                    "historical,consistency",
                    "--offline",
                    "--json",
                    "--out-json",
                    str(out_json),
                    "--out-md",
                    str(out_md),
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(proc.returncode, 0, msg=proc.stdout + proc.stderr)
            payload = json.loads(proc.stdout)
            self.assertEqual(payload["schema_version"], "1.0")
            self.assertEqual(payload["status"], "PASS")
            self.assertEqual(payload["summary"]["companies"], 1)
            self.assertEqual(payload["mode"]["offline"], True)
            self.assertEqual(payload["mode"]["use_disk_cache"], False)
            self.assertEqual(payload["mode"]["cache_used"], False)
            self.assertTrue(out_json.is_file())
            self.assertTrue(out_md.is_file())
            self.assertIn("Deterministic Equity Research Accuracy Audit Report", out_md.read_text(encoding="utf-8"))

            # Requesting all 3 pillars offline with no market data -> UNVERIFIED (exit 2)
            proc_unv = subprocess.run(
                [
                    sys.executable,
                    str(SCRIPTS_DIR / "verify_coverage.py"),
                    "--ticker",
                    "ACME",
                    "--company-dir",
                    str(cdir),
                    "--cache-dir",
                    str(base / "cache"),
                    "--offline",
                    "--json",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(proc_unv.returncode, 2, msg=proc_unv.stdout + proc_unv.stderr)
            self.assertEqual(json.loads(proc_unv.stdout)["status"], "UNVERIFIED")

            # Usage error exits 2 with JSON payload
            bad = subprocess.run(
                [sys.executable, str(SCRIPTS_DIR / "verify_coverage.py"), "--pillars", "bogus"],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(bad.returncode, 2)
            bad_json = json.loads(bad.stdout)
            self.assertEqual(bad_json["status"], "ERROR")

    def test_uncached_formulas_exit_2_unless_allowed(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "UNC", add_uncached_formula=True)
            proc = subprocess.run(
                [
                    sys.executable,
                    str(SCRIPTS_DIR / "verify_coverage.py"),
                    "--ticker",
                    "UNC",
                    "--company-dir",
                    str(cdir),
                    "--cache-dir",
                    str(base / "cache"),
                    "--pillars",
                    "historical,consistency",
                    "--offline",
                    "--json",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(proc.returncode, 2)
            payload = json.loads(proc.stdout)
            self.assertEqual(payload["status"], "UNVERIFIED")

            # With --allow-unrecalculated -> PASS_WITH_WARNINGS (exit 0) and exit 1 with --fail-on-warn
            proc_ok = subprocess.run(
                [
                    sys.executable,
                    str(SCRIPTS_DIR / "verify_coverage.py"),
                    "--ticker",
                    "UNC",
                    "--company-dir",
                    str(cdir),
                    "--cache-dir",
                    str(base / "cache"),
                    "--pillars",
                    "historical,consistency",
                    "--offline",
                    "--allow-unrecalculated",
                    "--json",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(proc_ok.returncode, 0)
            self.assertEqual(json.loads(proc_ok.stdout)["status"], "PASS_WITH_WARNINGS")

            proc_strict = subprocess.run(
                [
                    sys.executable,
                    str(SCRIPTS_DIR / "verify_coverage.py"),
                    "--ticker",
                    "UNC",
                    "--company-dir",
                    str(cdir),
                    "--cache-dir",
                    str(base / "cache"),
                    "--pillars",
                    "historical,consistency",
                    "--offline",
                    "--allow-unrecalculated",
                    "--fail-on-warn",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(proc_strict.returncode, 1)

    def test_failure_injections_all_pillars(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(
                base,
                "FAILCO",
                rev_2025=1250.0,           # +25% vs SEC XBRL 1000.0 -> HIST FAIL
                bs_imbalance=50.0,         # Assets != L + E -> INV.BS_BALANCE FAIL
                cf_cash_diff=25.0,         # CF End Cash != BS Cash -> INV.CF_TIEOUT FAIL
                fcf_override=190.0,        # FCF != CFO - CapEx (250) -> INV.FCF_MATH FAIL
                weight_sum_delta=0.10,     # Weights sum to 1.10 -> INV.WEIGHTS FAIL
                rating_model="BUY",
                rating_val_md="SELL",      # Cross-artifact rating mismatch -> CONS.RATING FAIL
                current_price=100.0,
                target_price=105.0,        # +5% return labeled SELL -> INV.RATING_RULE FAIL
                stated_return=0.20,        # Stated +20% vs +5% -> INV.RETURN_MATH FAIL
                add_formula_error=True,    # #REF! -> MODEL.FORMULA_ERRORS FAIL
                add_sbc_addback=True,      # +SBC inside UFCF -> INV.SBC_CONSISTENCY WARN
                manifest={"headline_metrics": {"rating": "HOLD", "current_price": 100.0, "target_price": 150.0}},
            )
            sec_client = SecClient(base / "cache", offline=True)
            mkt_client = MarketClient(base / "cache", offline=True)
            rep = verify_coverage.verify_single_company(
                "FAILCO",
                cdir,
                pillars=["historical", "consistency"],
                sec_client=sec_client,
                market_client=mkt_client,
                allow_unrecalculated=True,
            )
            self.assertEqual(rep.status, "FAIL")
            by_id = {c.id: c.severity for c in rep.checks}
            for expected_fail in (
                "HIST.IS.REVENUE.FY2025A",
                "MODEL.FORMULA_ERRORS",
                "CONS.RATING",
                "INV.RATING_RULE",
                "INV.RETURN_MATH",
                "INV.BS_BALANCE",
                "INV.CF_TIEOUT",
                "INV.FCF_MATH",
                "INV.WEIGHTS",
                "CONS.MANIFEST.TARGET",
            ):
                self.assertEqual(by_id.get(expected_fail), Severity.FAIL, msg=f"Expected FAIL for {expected_fail}, got {by_id}")
            self.assertEqual(by_id.get("INV.SBC_CONSISTENCY"), Severity.WARN)

    def test_currency_detection_no_mercadolibre_cad_false_positive(self) -> None:
        grid = {
            1: {1: ("MERCADOLIBRE, INC. (NASDAQ: MELI) — INCOME STATEMENT", "A1")},
            2: {1: ("USD Millions, except per-share data", "A2")},
        }
        self.assertEqual(_detect_currency_from_grid(grid, "USD"), "USD")

    def test_non_dec_fye_offset_and_restatement_resolution(self) -> None:
        # ROST-style Jan/Feb FYE where end=2025-02-01 is FY2024 (offset = -1)
        rost_facts = {
            "Revenues": {
                "units": {
                    "USD": [
                        {"start": "2024-02-04", "end": "2025-02-01", "val": 21_100_000_000, "form": "10-K", "fy": 2024, "filed": "2025-04-01"},
                        {"start": "2023-01-29", "end": "2024-02-03", "val": 20_300_000_000, "form": "10-K", "fy": 2024, "filed": "2025-04-01"},
                    ]
                }
            }
        }
        self.assertEqual(_detect_issuer_fy_offset(rost_facts, "USD", "0201"), -1)
        # Dec FYE (SHOP-style) always returns offset 0
        self.assertEqual(_detect_issuer_fy_offset(rost_facts, "USD", "1231"), 0)

    def test_market_pillar_mocked_price_fx_adr_rf(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "TSM", current_price=2180.0, target_price=2723.0, rf=0.016)
            model = extract_model(cdir / "models" / "TSM_Financial_Model_2026-11-28.xlsx", default_currency="TWD")
            model.currency = "TWD"
            model.fx_rate = 32.9179

            val_md = extract_markdown_artifact(cdir / "reports" / "TSM_Valuation_Analysis_2026-11-28.md", "valuation_md")
            # Override with dual-currency TSM headline targets: NT$2,723 / $413.60 (5 * 2723 / 32.9179 = 413.60)
            from validators.artifact_extract import CurrencyAmount
            val_md.target_prices = [CurrencyAmount(2723.0, "TWD"), CurrencyAmount(413.60, "USD")]
            val_md.valuation_date = "2026-11-27"

            mkt_client = MarketClient(base / "cache", offline=True)
            with mock.patch.object(
                mkt_client,
                "get_close_on_date",
                side_effect=lambda sym, dt, **kw: {
                    "symbol": sym,
                    "actual_date": "2026-11-27",
                    "close": 2180.0 if sym == "2330.TW" else 353.34,
                    "high_52w": 2300.0,
                    "low_52w": 1500.0,
                    "splits_after_val": [],
                },
            ), mock.patch.object(
                mkt_client,
                "get_fx_rate",
                return_value={"pair": "TWD=X", "actual_date": "2026-11-27", "rate": 32.9179},
            ):
                checks, _ = run_market_pillar(
                    get_issuer_info("TSM"),
                    model,
                    {"valuation_md": val_md},
                    mkt_client,
                )
            by_id = {c.id: c.severity for c in checks}
            self.assertEqual(by_id.get("MKT.PRICE"), Severity.PASS)
            self.assertEqual(by_id.get("MKT.FX"), Severity.PASS)
            self.assertEqual(by_id.get("MKT.ADR_PARITY"), Severity.PASS)
            self.assertEqual(by_id.get("MKT.RF"), Severity.PASS)

    def test_cli_offline_smoke_and_companies_root(self) -> None:
        """CLI subprocess smoke test covering --companies-root, EQUITY_RESEARCH_COMPANIES_DIR, and --offline exit codes."""
        with tempfile.TemporaryDirectory() as td:
            companies_root = Path(td) / "companies"
            companies_root.mkdir()
            _create_synthetic_company(companies_root, "ACME")

            # Offline with historical+consistency passes using local companyfacts.json via --companies-root
            proc = subprocess.run(
                [
                    sys.executable,
                    str(SCRIPTS_DIR / "verify_coverage.py"),
                    "--companies-root",
                    str(companies_root),
                    "--ticker",
                    "ACME",
                    "--pillars",
                    "historical,consistency",
                    "--offline",
                    "--json",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(proc.returncode, 0, msg=proc.stdout + proc.stderr)
            payload = json.loads(proc.stdout)
            self.assertIn(payload["status"], ("PASS", "PASS_WITH_WARNINGS"))
            self.assertEqual(payload["summary"]["fail"], 0)
            acme_checks = {c["id"]: c["severity"] for c in payload["companies"][0]["checks"]}
            self.assertEqual(acme_checks.get("INV.FCF_MATH"), "PASS")
            self.assertEqual(acme_checks.get("INV.EV_BRIDGE"), "PASS")

            # Offline with all 3 pillars -> market skipped -> UNVERIFIED (exit 2)
            proc_all = subprocess.run(
                [
                    sys.executable,
                    str(SCRIPTS_DIR / "verify_coverage.py"),
                    "--companies-root",
                    str(companies_root),
                    "--ticker",
                    "ACME",
                    "--offline",
                    "--json",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(proc_all.returncode, 2, msg=proc_all.stdout + proc_all.stderr)
            self.assertEqual(json.loads(proc_all.stdout)["status"], "UNVERIFIED")

            # EQUITY_RESEARCH_COMPANIES_DIR env var works with --all
            env = dict(os.environ)
            env["EQUITY_RESEARCH_COMPANIES_DIR"] = str(companies_root)
            proc_env = subprocess.run(
                [
                    sys.executable,
                    str(SCRIPTS_DIR / "verify_coverage.py"),
                    "--all",
                    "--pillars",
                    "historical,consistency",
                    "--offline",
                    "--json",
                ],
                capture_output=True,
                text=True,
                env=env,
                check=False,
            )
            self.assertEqual(proc_env.returncode, 0, msg=proc_env.stdout + proc_env.stderr)
            env_payload = json.loads(proc_env.stdout)
            self.assertEqual([c["ticker"] for c in env_payload["companies"]], ["ACME"])

    def test_gaap_non_gaap_memo_banner_does_not_downgrade_gaap_fail(self) -> None:
        """BLOCKING #1 regression: 'GAAP & Non-GAAP Memo' banner must NOT downgrade GAAP Revenue/Assets/CFO FAILs."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "MEMOCO", rev_2025=1500.0)
            model_path = cdir / "models" / "MEMOCO_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_path)
            wb["Income Statement"]["A1"] = "MEMOCO CORP — CONSOLIDATED INCOME STATEMENT (GAAP & NON-GAAP MEMO)"
            wb["Balance Sheet"]["D5"] = 1250.0  # 50% Assets corruption vs 2500 XBRL
            wb["Cash Flow Statement"]["D4"] = 150.0  # 50% CFO corruption vs 300 XBRL
            wb.save(model_path)

            # Add CFO to companyfacts
            cf_path = cdir / "data" / "companyfacts.json"
            cf = json.loads(cf_path.read_text(encoding="utf-8"))
            cf["facts"]["us-gaap"]["NetCashProvidedByUsedInOperatingActivities"] = {
                "units": {
                    "USD": [
                        {"start": "2025-01-01", "end": "2025-12-31", "val": 300_000_000, "form": "10-K", "fy": 2025, "filed": "2026-02-20"},
                    ]
                }
            }
            cf_path.write_text(json.dumps(cf), encoding="utf-8")

            proc = subprocess.run(
                [
                    sys.executable,
                    str(SCRIPTS_DIR / "verify_coverage.py"),
                    "--ticker",
                    "MEMOCO",
                    "--company-dir",
                    str(cdir),
                    "--cache-dir",
                    str(base / "cache"),
                    "--pillars",
                    "historical",
                    "--offline",
                    "--json",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(proc.returncode, 1, msg=proc.stdout)
            payload = json.loads(proc.stdout)
            by_id = {c["id"]: c["severity"] for c in payload["companies"][0]["checks"]}
            self.assertEqual(by_id.get("HIST.IS.REVENUE.FY2025A"), "FAIL")
            self.assertEqual(by_id.get("HIST.BS.TOTAL_ASSETS.FY2025A"), "FAIL")
            self.assertEqual(by_id.get("HIST.CF.CFO.FY2025A"), "FAIL")

    def test_adjusted_is_banner_does_not_propagate_to_bs_or_cf(self) -> None:
        """Fix 1 + BLOCKING #1 regression: ADJUSTED IS without passing GAAP sibling MUST FAIL, and never propagates to CF."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "ADJCO", rev_2025=1500.0)
            model_path = cdir / "models" / "ADJCO_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_path)
            wb["Income Statement"]["A1"] = "ADJCO CORP — ADJUSTED INCOME STATEMENT (USD Millions)"
            wb["Cash Flow Statement"]["D4"] = 150.0  # 50% CFO corruption on statutory CF
            wb.save(model_path)

            cf_path = cdir / "data" / "companyfacts.json"
            cf = json.loads(cf_path.read_text(encoding="utf-8"))
            cf["facts"]["us-gaap"]["NetCashProvidedByUsedInOperatingActivities"] = {
                "units": {
                    "USD": [
                        {"start": "2025-01-01", "end": "2025-12-31", "val": 300_000_000, "form": "10-K", "fy": 2025, "filed": "2026-02-20"},
                    ]
                }
            }
            cf_path.write_text(json.dumps(cf), encoding="utf-8")

            # Without a passing statutory GAAP Revenue sibling row, BOTH IS Revenue AND CF CFO MUST FAIL!
            rep = verify_coverage.verify_single_company(
                "ADJCO",
                cdir,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by_id = {c.id: c.severity for c in rep.checks}
            self.assertEqual(by_id.get("HIST.IS.REVENUE.FY2025A"), Severity.FAIL)
            self.assertEqual(by_id.get("HIST.CF.CFO.FY2025A"), Severity.FAIL)

            # Adding an explicit passing statutory GAAP Revenue sibling row allows IS Revenue to PASS/WARN,
            # while CF CFO corruption STILL FAILs!
            wb = openpyxl.load_workbook(model_path)
            wb["Income Statement"]["A4"] = "Adjusted Revenue"
            wb["Income Statement"]["A12"] = "GAAP Total Revenue"
            wb["Income Statement"]["B12"], wb["Income Statement"]["C12"], wb["Income Statement"]["D12"], wb["Income Statement"]["E12"] = 800.0, 900.0, 1000.0, 1100.0
            wb.save(model_path)
            rep2 = verify_coverage.verify_single_company(
                "ADJCO",
                cdir,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by_id2 = {c.id: c.severity for c in rep2.checks}
            self.assertEqual(by_id2.get("HIST.IS.REVENUE.FY2025A"), Severity.PASS)
            self.assertEqual(by_id2.get("HIST.CF.CFO.FY2025A"), Severity.FAIL)

    def test_disc_ops_alone_does_not_downgrade_unlabeled_is_error(self) -> None:
        """BLOCKING #2 regression: XBRL discontinued ops must NOT unconditionally downgrade arbitrary IS errors."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "DISCCO", rev_2025=1500.0)
            cf_path = cdir / "data" / "companyfacts.json"
            cf = json.loads(cf_path.read_text(encoding="utf-8"))
            cf["facts"]["us-gaap"]["IncomeLossFromDiscontinuedOperationsNetOfTax"] = {
                "units": {
                    "USD": [
                        {"start": "2025-01-01", "end": "2025-12-31", "val": 50_000_000, "form": "10-K", "fy": 2025, "filed": "2026-02-20"},
                    ]
                }
            }
            cf_path.write_text(json.dumps(cf), encoding="utf-8")

            rep = verify_coverage.verify_single_company(
                "DISCCO",
                cdir,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by_id = {c.id: c.severity for c in rep.checks}
            self.assertEqual(by_id.get("HIST.IS.REVENUE.FY2025A"), Severity.FAIL)

    def test_consistency_outlier_and_unit_scale_failure_injections(self) -> None:
        """BLOCKING #3 & #4 regression: >2x MKTCAP/EV, >5x INV.MKTCAP, 1000x FIN_TABLE, and EV bridge MUST FAIL."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "OUTCO")
            model_path = cdir / "models" / "OUTCO_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_path)
            # Break INV.EV_BRIDGE: MktCap=10000 + Debt=500 - Cash=400 = 10100, set EV=15000
            wb["WACC"]["B8"] = 15000.0
            # Break INV.MKTCAP by >5x: price=100, shares=100 -> calc=10000 vs stated MktCap=60000 (6x!)
            wb["WACC"]["B5"] = 60000.0
            wb.save(model_path)

            # Break CONS.MKTCAP (>2x), CONS.EV (>2x), and CONS.FIN_TABLE (1000x scale mismatch under $M header!)
            val_md = cdir / "reports" / "OUTCO_Valuation_Analysis_2026-11-28.md"
            val_md.write_text(
                """# VALUATION ANALYSIS: OUTCO CORP
- **Date:** November 28, 2026
- **Rating:** **BUY**
- **Current Price (Nov 27, 2026 Close):** **$100.00**
- **12-Month Target Price:** **$120.00**
- **Implied 12-Month Return:** **+20.0%**
- **Market Cap:** $10.00B | **Enterprise Value:** $45.00B
- **WACC:** 8.50% | **Terminal Growth Rate:** 3.00%

| Metric ($M) | FY2024A | FY2025A | FY2026E |
|---|---:|---:|---:|
| Total Revenue | 0.90 | 1.00 | 1.10 |
| Net Income | 170.0 | 200.0 | 220.0 |
""",
                encoding="utf-8",
            )

            rep = verify_coverage.verify_single_company(
                "OUTCO",
                cdir,
                pillars=["consistency"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by_id = {c.id: c.severity for c in rep.checks}
            for cid in ("CONS.MKTCAP", "CONS.EV", "INV.EV_BRIDGE", "INV.MKTCAP", "CONS.FIN_TABLE.VALUATION_MD"):
                self.assertEqual(by_id.get(cid), Severity.FAIL, msg=f"Expected FAIL for {cid}, got {by_id}")

            # Verify financial issuer emits SKIP for INV.EV_BRIDGE
            rep_fin = verify_coverage.verify_single_company(
                "SCHW",
                cdir,
                pillars=["consistency"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            fin_by_id = {c.id: c.severity for c in rep_fin.checks}
            self.assertEqual(fin_by_id.get("INV.EV_BRIDGE"), Severity.SKIP)

    def test_gross_debt_ignores_wacc_debt_tranche_and_extracts_total_gross_financial_debt(self) -> None:
        """BLOCKING #4 regression: AMZN-style WACC tab extracts 204,173, NOT 0.0679 Debt Tranche."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "DEBTCO")
            model_path = cdir / "models" / "DEBTCO_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_path)
            ws = wb["WACC"]
            ws["A6"], ws["B6"] = "Debt Tranche (Wd * Kd_at)", 0.0679
            ws["A10"], ws["B10"] = "Total Gross Financial Debt (D, Excl. Operating Leases)", 204173.0
            wb.save(model_path)

            m = extract_model(model_path)
            self.assertAlmostEqual(m.gross_debt or 0.0, 204173.0, places=2)

    def test_market_pillar_failure_injections(self) -> None:
        """Pillar 2 FAIL injection tests: MKT.PRICE, MKT.52W_RANGE (>4x!), MKT.FX, MKT.ADR_PARITY, MKT.RF (>75 bps)."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "MKTFAIL", current_price=125.0, target_price=150.0, rf=0.055)
            model = extract_model(cdir / "models" / "MKTFAIL_Financial_Model_2026-11-28.xlsx")
            model.week52_low = 450.0
            model.week52_high = 600.0  # 5x actual gt_high=120 -> MUST FAIL, NOT skip!
            model.week52_currency = "USD"
            model.fx_rate = 1.25  # >10% off vs 1.10 -> MKT.FX FAIL

            from validators.artifact_extract import CurrencyAmount
            val_md = extract_markdown_artifact(cdir / "reports" / "MKTFAIL_Valuation_Analysis_2026-11-28.md", "valuation_md")
            val_md.valuation_date = "2026-11-27"
            val_md.target_prices = [CurrencyAmount(100.0, "EUR"), CurrencyAmount(140.0, "USD")]  # 100*1.25=125 vs 140 -> ADR parity FAIL

            issuer_dual = IssuerInfo(
                ticker="MKTFAIL",
                yf_primary="MKTFAIL.DE",
                trading_currency="EUR",
                reporting_currency="USD",
                yf_secondary="MKTFAIL",
                secondary_currency="USD",
                adr_ratio=1.0,
                fx_pair="EURUSD=X",
                fx_quote_mode="USD_PER_CCY",
            )
            mkt_client = MarketClient(base / "cache", offline=True)
            with mock.patch.object(
                mkt_client,
                "get_close_on_date",
                return_value={
                    "symbol": "MKTFAIL.DE",
                    "actual_date": "2026-11-27",
                    "close": 100.0,  # 125 vs 100 -> +25% MKT.PRICE FAIL
                    "high_52w": 120.0,
                    "low_52w": 80.0,
                    "splits_after_val": [],
                },
            ), mock.patch.object(
                mkt_client,
                "get_fx_rate",
                return_value={"pair": "EURUSD=X", "actual_date": "2026-11-27", "rate": 1.10},
            ), mock.patch.object(
                mkt_client,
                "get_us_10y_yield",
                return_value={"actual_date": "2026-11-27", "yield_decimal": 0.042},  # 5.5% vs 4.2% -> 130 bps MKT.RF FAIL
            ):
                checks, _ = run_market_pillar(issuer_dual, model, {"valuation_md": val_md}, mkt_client)

            by_id = {c.id: c.severity for c in checks}
            for cid in ("MKT.PRICE", "MKT.52W_RANGE", "MKT.FX", "MKT.ADR_PARITY", "MKT.RF"):
                self.assertEqual(by_id.get(cid), Severity.FAIL, msg=f"Expected FAIL for {cid}, got {by_id}")

    def test_offline_mode_makes_zero_http_calls(self) -> None:
        """Explicit zero-HTTP assertion under --offline (patches requests & yfinance to raise)."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "NOHTTP")
            # Remove local companyfacts so SecClient would have to fetch if offline were broken
            (cdir / "data" / "companyfacts.json").unlink()
            (cdir / "data" / "submissions.json").unlink()

            def _forbid(*args: Any, **kwargs: Any) -> Any:
                raise AssertionError("Network/HTTP call attempted under offline=True!")

            sec_client = SecClient(base / "cache", offline=True)
            mkt_client = MarketClient(base / "cache", offline=True)
            with mock.patch("requests.get", side_effect=_forbid), mock.patch(
                "requests.Session.get", side_effect=_forbid
            ), mock.patch("yfinance.Ticker", side_effect=_forbid):
                rep = verify_coverage.verify_single_company(
                    "NOHTTP",
                    cdir,
                    pillars=["historical", "market", "consistency"],
                    sec_client=sec_client,
                    market_client=mkt_client,
                )
            skip_ids = {c.id for c in rep.checks if c.severity == Severity.SKIP}
            self.assertIn("HIST.SEC.GROUND_TRUTH_MISSING", skip_ids)
            self.assertIn("MKT.PRICE", skip_ids)
            self.assertEqual(rep.status, "UNVERIFIED")

    def test_false_positive_regressions_avgo_ifrs_sap_and_alt_xbrl_delta(self) -> None:
        """IMPORTANT #1, #2, #3, #4, #5 & MINOR #1 regressions."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "REGCO", add_uncached_formula=True)
            model_path = cdir / "models" / "REGCO_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_path)

            # 1. AVGO regression: D&A (Excl. SBC) added in UFCF must NOT trigger SBC addback suspect
            ws_dcf = wb["DCF"]
            ws_dcf["A8"], ws_dcf["B8"] = "Plus: Depreciation & Amortization (D&A; Excl. SBC)", 45.0
            ws_dcf["A9"], ws_dcf["B9"] = "Unlevered Free Cash Flow (UFCF)", "=200+B8"

            # 2. SAP regression: sibling Cost of Cloud + Cost of Services + Total Cost of Revenue -> picks Total Cost of Revenue
            ws_is = wb["Income Statement"]
            ws_is["A5"] = "Cost of Cloud"
            ws_is["B5"], ws_is["C5"], ws_is["D5"], ws_is["E5"] = 100.0, 120.0, 140.0, 160.0
            ws_is["A12"] = "Cost of Services"
            ws_is["B12"], ws_is["C12"], ws_is["D12"], ws_is["E12"] = 220.0, 240.0, 260.0, 280.0
            ws_is["A13"] = "Total Cost of Revenue"
            ws_is["B13"], ws_is["C13"], ws_is["D13"], ws_is["E13"] = 320.0, 360.0, 400.0, 440.0
            wb.save(model_path)

            m = extract_model(model_path)
            self.assertEqual(m.sbc_ufcf_addback_suspects, [])
            self.assertEqual(m.statements["is"].rows["cost_of_revenue"].label, "Total Cost of Revenue")

            # 3. IFRS reconciliation label regression (SAF.PA / HRMS.PA)
            ifrs_md = base / "ifrs_val.md"
            ifrs_md.write_text("# VALUATION\nAdjusted EBIT is reconciled to statutory IFRS Operating Income.\n", encoding="utf-8")
            am = extract_markdown_artifact(ifrs_md, "valuation_md")
            self.assertTrue(am.mentions_non_gaap)
            self.assertTrue(am.has_gaap_reconciliation_label)

            # 4. Alternate XBRL tag non-zero delta reporting (IMPORTANT #2)
            cf_path = cdir / "data" / "companyfacts.json"
            cf = json.loads(cf_path.read_text(encoding="utf-8"))
            # Primary tag RevenueFromContractWithCustomerExcludingAssessedTax differs (1200M), alternate tag Revenues is 997M (-0.3% from 1000M)
            cf["facts"]["us-gaap"]["RevenueFromContractWithCustomerExcludingAssessedTax"] = {
                "units": {
                    "USD": [
                        {"start": "2025-01-01", "end": "2025-12-31", "val": 1_200_000_000, "form": "10-K", "fy": 2025, "filed": "2026-02-20"},
                    ]
                }
            }
            cf["facts"]["us-gaap"]["Revenues"]["units"]["USD"][2]["val"] = 997_000_000
            cf_path.write_text(json.dumps(cf), encoding="utf-8")

            # 5. MODEL.UNCACHED_FORMULAS emitted as WARN when consistency not in pillars and allow_unrecalculated=True (IMPORTANT #5)
            rep = verify_coverage.verify_single_company(
                "REGCO",
                cdir,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
                allow_unrecalculated=True,
            )
            by_id = {c.id: c for c in rep.checks}
            self.assertIn("MODEL.UNCACHED_FORMULAS", by_id)
            self.assertEqual(by_id["MODEL.UNCACHED_FORMULAS"].severity, Severity.WARN)
            rev_chk = by_id["HIST.IS.REVENUE.FY2025A"]
            self.assertEqual(rev_chk.severity, Severity.PASS)
            self.assertAlmostEqual(rev_chk.expected, 997.0, places=2)
            self.assertAlmostEqual(rev_chk.delta_abs or 0.0, 3.0, places=2)
            self.assertGreater(rev_chk.delta_pct or 0.0, 0.002)

            # 6. MarketClient --refresh-cache refreshes each symbol only once per run (MINOR #1)
            mc = MarketClient(base / "cache", offline=False, refresh_cache=True)
            fake_path = base / "cache" / "market" / "hist2y_^TNX.json"
            mc._write_cache(fake_path, {"symbol": "^TNX", "rows": []})
            self.assertIsNotNone(mc._read_cache(fake_path))

    def test_sap_sibling_cost_of_services_without_total_and_target_price_and_10q_ltm(self) -> None:
        """Regression tests for SAP sibling Cost of Services, CONS.TARGET_PRICE unrounded WARN, and 10-Q LTM checks."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "LTMCO", current_price=100.0, target_price=120.0)
            model_path = cdir / "models" / "LTMCO_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_path)

            # 1. Sibling Cost of Cloud + Cost of Services WITHOUT Total Cost of Revenue -> must NOT misclassify Cost of Services
            ws_is = wb["Income Statement"]
            ws_is["A5"] = "Cost of Cloud"
            ws_is["A12"] = "Cost of Services"
            ws_is["B12"], ws_is["C12"], ws_is["D12"], ws_is["E12"] = 100.0, 110.0, 120.0, 130.0

            # 2. Add LTM Q2 FY26 stub column to IS and BS
            ws_is["F3"] = "LTM Q2 FY26"
            ws_is["F4"] = 1050.0  # Prior FY25 (1000) + YTD Q2 26 (550) - YTD Q2 25 (500) = 1050 -> PASS
            ws_is["F8"] = 210.0
            ws_bs = wb["Balance Sheet"]
            ws_bs["F3"] = "LTM Q2 FY26"
            ws_bs["F5"] = 2600.0  # Matches Q2 26 10-Q Assets (2600) -> PASS
            ws_bs["F4"] = 420.0

            # 3. Unrounded-only model target (remove rounded target row, set blended base = 120.90 vs headline 120.00 -> 0.75% WARN)
            ws_val = wb["Valuation Summary"]
            ws_val["C6"] = 120.90
            ws_val["A10"] = None
            ws_val["B10"] = None
            wb.save(model_path)

            m = extract_model(model_path)
            self.assertNotIn("cost_of_revenue", m.statements["is"].rows)

            # Add matching Q2 FY26 10-Q facts to companyfacts.json
            cf_path = cdir / "data" / "companyfacts.json"
            cf = json.loads(cf_path.read_text(encoding="utf-8"))
            cf["facts"]["us-gaap"]["Revenues"]["units"]["USD"].extend([
                {"start": "2026-01-01", "end": "2026-06-30", "val": 550_000_000, "form": "10-Q", "fy": 2026, "fp": "Q2", "filed": "2026-08-01"},
                {"start": "2025-01-01", "end": "2025-06-30", "val": 500_000_000, "form": "10-Q", "fy": 2026, "fp": "Q2", "filed": "2026-08-01"},
            ])
            cf["facts"]["us-gaap"]["Assets"]["units"]["USD"].append(
                {"end": "2026-06-30", "val": 2_600_000_000, "form": "10-Q", "fy": 2026, "fp": "Q2", "filed": "2026-08-01"}
            )
            cf_path.write_text(json.dumps(cf), encoding="utf-8")

            rep = verify_coverage.verify_single_company(
                "LTMCO",
                cdir,
                pillars=["historical", "consistency"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by_id = {c.id: c for c in rep.checks}
            self.assertEqual(by_id["HIST.LTM.BS.TOTAL_ASSETS.LTM_Q2_FY26"].severity, Severity.PASS)
            self.assertEqual(by_id["HIST.LTM.IS.REVENUE.LTM_Q2_FY26"].severity, Severity.PASS)
            tp_chk = by_id["CONS.TARGET_PRICE"]
            self.assertEqual(tp_chk.severity, Severity.WARN)
            self.assertIn("1.2% WARN", tp_chk.tolerance)

    def test_capex_reconciles_ppe_plus_payments_to_acquire_software(self) -> None:
        """Round 3 IMPORTANT #1 regression: PP&E + PaymentsToAcquireSoftware reconciles software-inclusive CapEx."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "SWCAP")
            model_path = cdir / "models" / "SWCAP_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_path)
            ws_cf = wb["Cash Flow Statement"]
            ws_cf["A5"] = "Total Capital Expenditures (PP&E + Capitalized Software)"
            ws_cf["D5"] = -120.0  # PP&E (50) + PaymentsToAcquireSoftware (70)
            wb.save(model_path)

            cf_path = cdir / "data" / "companyfacts.json"
            cf = json.loads(cf_path.read_text(encoding="utf-8"))
            cf["facts"]["us-gaap"]["PaymentsToAcquirePropertyPlantAndEquipment"] = {
                "units": {
                    "USD": [
                        {"start": "2025-01-01", "end": "2025-12-31", "val": 50_000_000, "form": "10-K", "fy": 2025, "filed": "2026-02-20"},
                    ]
                }
            }
            cf["facts"]["us-gaap"]["PaymentsToAcquireSoftware"] = {
                "units": {
                    "USD": [
                        {"start": "2025-01-01", "end": "2025-12-31", "val": 70_000_000, "form": "10-K", "fy": 2025, "filed": "2026-02-20"},
                    ]
                }
            }
            cf_path.write_text(json.dumps(cf), encoding="utf-8")

            rep = verify_coverage.verify_single_company(
                "SWCAP",
                cdir,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by_id = {c.id: c for c in rep.checks}
            capex_chk = by_id["HIST.CF.CAPEX.FY2025A"]
            self.assertEqual(capex_chk.severity, Severity.PASS)
            self.assertAlmostEqual(capex_chk.expected, 120.0, places=2)
            self.assertIn("PaymentsToAcquireSoftware", str(capex_chk.sources.get("ground_truth", "")))

    def test_tearsheet_basic_and_diluted_tsm_market_cap_matching_and_mismatch_fail(self) -> None:
        """Round 3 IMPORTANT #2 regression: Basic + Diluted Mkt Cap (TSM) matches diluted model, still FAILs when neither matches."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "TSMCO")
            model_path = cdir / "models" / "TSMCO_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_path)
            wb["WACC"]["B5"] = 46322.29
            wb.save(model_path)

            # Remove hardcoded $10B Market Cap from markdown files so CONS.MKTCAP isolates model vs DOCX tearsheet
            for md_path in (cdir / "reports" / "TSMCO_Valuation_Analysis_2026-11-28.md", cdir / "thesis.md"):
                txt = md_path.read_text(encoding="utf-8")
                md_path.write_text("\n".join(ln for ln in txt.splitlines() if "Market Cap:" not in ln) + "\n", encoding="utf-8")

            docx_path = cdir / "reports" / "TSMCO_Initiation_Report_2026-11-28.docx"
            doc = docx.Document()
            tbl = doc.add_table(rows=1, cols=1)
            tbl.rows[0].cells[0].text = (
                "RATING: BUY\n"
                "Current Price (Nov 27, 2026): $100.00\n"
                "12M Target Price: $120.00 (+20.0%)\n"
                "Basic Market Cap: $43.97B (161.8M sh)\n"
                "Diluted Mkt Cap (TSM): $46.32B (170.6M sh)\n"
            )
            doc.save(docx_path)

            am = extract_docx_artifact(docx_path)
            mc_vals = sorted(round(a.in_millions(), 2) for a in am.market_caps)
            self.assertEqual(mc_vals, [43970.0, 46320.0])

            rep_pass = verify_coverage.verify_single_company(
                "TSMCO",
                cdir,
                pillars=["consistency"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by_id_pass = {c.id: c for c in rep_pass.checks}
            self.assertEqual(by_id_pass["CONS.MKTCAP"].severity, Severity.PASS)

            # When model Market Cap matches NEITHER basic nor diluted tearsheet value, CONS.MKTCAP must still FAIL
            wb = openpyxl.load_workbook(model_path)
            wb["WACC"]["B5"] = 55000.0
            wb.save(model_path)
            rep_fail = verify_coverage.verify_single_company(
                "TSMCO",
                cdir,
                pillars=["consistency"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by_id_fail = {c.id: c for c in rep_fail.checks}
            self.assertEqual(by_id_fail["CONS.MKTCAP"].severity, Severity.FAIL)

    def test_dual_currency_valuation_summary_preserves_primary_eur_and_currency_symbols(self) -> None:
        """Round 3 MINOR #1 regression: Base (€) before Base ($ USD) preserves EUR target_price_raw & (€)/(£)/(¥) detection."""
        self.assertEqual(_detect_currency_from_grid({1: {1: ("Low (€) Base (€) High (€)", "A1")}}, ""), "EUR")
        self.assertEqual(_detect_currency_from_grid({1: {1: ("Low (£) Base (£) High (£)", "A1")}}, ""), "GBP")
        self.assertEqual(_detect_currency_from_grid({1: {1: ("Low (¥) Base (¥) High (¥)", "A1")}}, ""), "JPY")

        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "DUALCO")
            model_path = cdir / "models" / "DUALCO_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_path)
            ws_val = wb["Valuation Summary"]
            ws_val.delete_rows(3, 15)
            headers = ["Valuation Methodology", "Low (€)", "Base (€)", "High (€)", "Weight", "Weighted Base (€)", "Base ($ USD)"]
            for c_idx, h in enumerate(headers, start=1):
                ws_val.cell(5, c_idx, h)
            rows = [
                ("DCF — Perpetuity Growth", 1033.99, 1184.06, 1392.87, 0.50, 592.03, 1299.15),
                ("Trading Comps", 1256.64, 1562.86, 1712.85, 0.50, 781.43, 1714.77),
                ("52-Week Market Trading Range (Reference Only)", 520.0, 1198.0, 1435.0, 0.0, 0.0, 1314.45),
                ("BLENDED 12-MONTH TARGET PRICE (WEIGHTED)", 1167.75, 1373.46, 1552.86, 1.0, 1373.46, 1506.96),
            ]
            for r_off, row_vals in enumerate(rows, start=6):
                for c_idx, v in enumerate(row_vals, start=1):
                    ws_val.cell(r_off, c_idx, v)
            wb.save(model_path)

            m = extract_model(model_path)
            self.assertAlmostEqual(m.target_price_raw or 0.0, 1373.46, places=2)
            self.assertEqual(m.week52_currency, "EUR")
            self.assertAlmostEqual(m.week52_low or 0.0, 520.0, places=2)
            self.assertAlmostEqual(m.week52_high or 0.0, 1435.0, places=2)

    # ------------------------------------------------------------------
    # Stage 1 Validator Hardening Regression Tests (Fixes 1–7)
    # ------------------------------------------------------------------

    def test_fix1_relabel_adjusted_without_passing_gaap_sibling_must_fail(self) -> None:
        """Fix 1 regression (CME exploit): renaming sole GAAP Diluted EPS to 'Adjusted Diluted EPS' MUST FAIL."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "RELAB")
            model_path = cdir / "models" / "RELAB_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_path)
            ws_is = wb["Income Statement"]
            # Corrupt FY2025 EPS (2.00 -> 2.40, +20%) and rename sole GAAP EPS row to Adjusted Diluted EPS
            ws_is["A9"] = "Adjusted Diluted EPS ($/sh)"
            ws_is["D9"] = 2.40
            # Also add a second Memo Non-GAAP row (still no statutory GAAP row!)
            ws_is["A10"] = "Memo: Non-GAAP Adjusted Diluted EPS"
            ws_is["B10"], ws_is["C10"], ws_is["D10"], ws_is["E10"] = 1.80, 2.00, 2.50, 2.70
            wb.save(model_path)

            rep = verify_coverage.verify_single_company(
                "RELAB",
                cdir,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by_id = {c.id: c for c in rep.checks}
            self.assertEqual(by_id["HIST.IS.DILUTED_EPS.FY2025A"].severity, Severity.FAIL)
            self.assertIn("statutory GAAP/IFRS sibling row missing", by_id["HIST.IS.DILUTED_EPS.FY2025A"].message)

            # Adding a FAILING GAAP sibling row still MUST FAIL
            wb = openpyxl.load_workbook(model_path)
            ws_is = wb["Income Statement"]
            ws_is["A11"] = "GAAP Diluted EPS ($/sh)"
            ws_is["B11"], ws_is["C11"], ws_is["D11"], ws_is["E11"] = 1.50, 1.70, 2.30, 2.20
            wb.save(model_path)
            rep_bad_sib = verify_coverage.verify_single_company(
                "RELAB",
                cdir,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by_id_bad = {c.id: c for c in rep_bad_sib.checks}
            self.assertEqual(by_id_bad["HIST.IS.DILUTED_EPS.FY2025A"].severity, Severity.FAIL)

            # Fixing the GAAP sibling row to match XBRL (2.00) -> extractor prefers GAAP row and PASSes!
            wb = openpyxl.load_workbook(model_path)
            wb["Income Statement"]["D11"] = 2.00
            wb.save(model_path)
            rep_good_sib = verify_coverage.verify_single_company(
                "RELAB",
                cdir,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by_id_good = {c.id: c for c in rep_good_sib.checks}
            self.assertEqual(by_id_good["HIST.IS.DILUTED_EPS.FY2025A"].severity, Severity.PASS)

    def test_fix1_continuing_ops_requires_xbrl_discontinued_ops_evidence(self) -> None:
        """Fix 1 regression: 'Continuing Operations' label WITHOUT XBRL disc-ops evidence MUST FAIL; 10-Q disc-ops enables WARN."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "CONTCO", rev_2025=850.0)
            model_path = cdir / "models" / "CONTCO_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_path)
            wb["Income Statement"]["A1"] = "CONTCO CORP — INCOME STATEMENT (CONTINUING OPERATIONS)"
            wb["Income Statement"]["A4"] = "Revenue (Continuing Operations)"
            wb.save(model_path)

            # Zero discontinued operations in companyfacts -> MUST FAIL!
            rep_no_disc = verify_coverage.verify_single_company(
                "CONTCO",
                cdir,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by_id = {c.id: c for c in rep_no_disc.checks}
            self.assertEqual(by_id["HIST.IS.REVENUE.FY2025A"].severity, Severity.FAIL)
            self.assertIn("no post-10-K discontinued-operations event", by_id["HIST.IS.REVENUE.FY2025A"].message)

            # Add post-10-K 10-Q discontinued-ops evidence (like SPGI Q3 2026 Mobility spin-off) -> downgrades to WARN!
            cf_path = cdir / "data" / "companyfacts.json"
            cf = json.loads(cf_path.read_text(encoding="utf-8"))
            cf["facts"]["us-gaap"]["IncomeLossFromDiscontinuedOperationsNetOfTax"] = {
                "units": {
                    "USD": [
                        {"start": "2026-07-01", "end": "2026-09-30", "val": -58_000_000, "form": "10-Q", "fy": 2026, "fp": "Q3", "filed": "2026-10-28"},
                    ]
                }
            }
            cf_path.write_text(json.dumps(cf), encoding="utf-8")

            rep_with_disc = verify_coverage.verify_single_company(
                "CONTCO",
                cdir,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by_id2 = {c.id: c for c in rep_with_disc.checks}
            self.assertEqual(by_id2["HIST.IS.REVENUE.FY2025A"].severity, Severity.WARN)

    def test_fix2_missing_ground_truth_unverified_and_missing_xbrl_skip_and_fail_precedence(self) -> None:
        """Fix 2 regression: cold --offline non-SEC & non-USD SEC -> UNVERIFIED (exit 2); missing XBRL logged as SKIP; FAIL > UNVERIFIED."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            # 1. Non-SEC issuer offline without audited_financials.json -> HIST.NONSEC.GROUND_TRUTH_MISSING -> UNVERIFIED (exit 2)
            cdir_nonsec = _create_synthetic_company(base, "SAF.PA")
            (cdir_nonsec / "data" / "companyfacts.json").unlink()
            (cdir_nonsec / "data" / "submissions.json").unlink()
            proc_ns = subprocess.run(
                [
                    sys.executable,
                    str(SCRIPTS_DIR / "verify_coverage.py"),
                    "--ticker",
                    "SAF.PA",
                    "--company-dir",
                    str(cdir_nonsec),
                    "--cache-dir",
                    str(base / "cache"),
                    "--offline",
                    "--json",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(proc_ns.returncode, 2, msg=proc_ns.stdout + proc_ns.stderr)
            ns_payload = json.loads(proc_ns.stdout)
            self.assertEqual(ns_payload["status"], "UNVERIFIED")
            ns_skips = {c["id"] for c in ns_payload["companies"][0]["checks"] if c["severity"] == "SKIP"}
            self.assertIn("HIST.NONSEC.GROUND_TRUTH_MISSING", ns_skips)
            self.assertIn("MKT.PRICE", ns_skips)

            # 2. Non-USD SEC filer (ASML) offline with all 3 pillars: static MKT.RF PASS must NOT hide MKT.PRICE SKIP -> UNVERIFIED (exit 2)
            cdir_eur = _create_synthetic_company(base, "ASML", rf=0.025)
            model_eur = cdir_eur / "models" / "ASML_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_eur)
            wb["Income Statement"]["A1"] = "ASML — CONSOLIDATED INCOME STATEMENT (EUR Millions)"
            wb["Balance Sheet"]["A1"] = "ASML — BALANCE SHEET (EUR Millions)"
            wb["Cash Flow Statement"]["A1"] = "ASML — CASH FLOW STATEMENT (EUR Millions)"
            wb.save(model_eur)
            # Update companyfacts currency to EUR
            cf_p = cdir_eur / "data" / "companyfacts.json"
            cf_eur = json.loads(cf_p.read_text(encoding="utf-8").replace('"USD"', '"EUR"').replace('"USD/shares"', '"EUR/shares"'))
            cf_p.write_text(json.dumps(cf_eur), encoding="utf-8")

            proc_eur = subprocess.run(
                [
                    sys.executable,
                    str(SCRIPTS_DIR / "verify_coverage.py"),
                    "--ticker",
                    "ASML",
                    "--company-dir",
                    str(cdir_eur),
                    "--cache-dir",
                    str(base / "cache"),
                    "--offline",
                    "--json",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(proc_eur.returncode, 2, msg=proc_eur.stdout + proc_eur.stderr)
            eur_payload = json.loads(proc_eur.stdout)
            self.assertEqual(eur_payload["status"], "UNVERIFIED")

            # 3. Missing SEC XBRL metric emits explicit HIST.*.MISSING_XBRL SKIP (never silently dropped)
            cdir_sec = _create_synthetic_company(base, "SKIPCO")
            rep_sec = verify_coverage.verify_single_company(
                "SKIPCO",
                cdir_sec,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            skip_ids = {c.id for c in rep_sec.checks if c.severity == Severity.SKIP}
            # CFO & CapEx exist in model CF but not in synthetic companyfacts -> MUST be logged as SKIP
            self.assertIn("HIST.CF.CFO.MISSING_XBRL", skip_ids)
            self.assertIn("HIST.CF.CAPEX.MISSING_XBRL", skip_ids)

            # 4. Real FAIL takes precedence over missing-ground-truth UNVERIFIED (exit 1, not 2!)
            cdir_fail = _create_synthetic_company(base, "FAILPREC", rev_2025=1500.0)
            proc_fp = subprocess.run(
                [
                    sys.executable,
                    str(SCRIPTS_DIR / "verify_coverage.py"),
                    "--ticker",
                    "FAILPREC",
                    "--company-dir",
                    str(cdir_fail),
                    "--cache-dir",
                    str(base / "cache"),
                    "--offline",
                    "--json",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(proc_fp.returncode, 1, msg=proc_fp.stdout + proc_fp.stderr)
            self.assertEqual(json.loads(proc_fp.stdout)["status"], "FAIL")

    def test_fix3_non_sec_hard_fail_gate_and_alternate_yfinance_concepts(self) -> None:
        """Fix 3 regression: non-SEC >10% BS/CF/unadjusted IS MUST FAIL; alternate concepts & IFRS recon PASS/WARN cleanly."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "EURCO.PA")
            (cdir / "data" / "companyfacts.json").unlink()
            (cdir / "data" / "submissions.json").unlink()
            model_path = cdir / "models" / "EURCO.PA_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_path)
            # Corrupt BS Total Assets (+20%), CF CFO (-25%), and IS Revenue (+30%, labeled Adjusted with NO IFRS recon!)
            wb["Balance Sheet"]["D5"] = 3000.0  # vs yf 2500 -> +20% FAIL
            wb["Cash Flow Statement"]["D4"] = 225.0  # vs yf 300 -> -25% FAIL
            wb["Income Statement"]["A4"] = "Adjusted Revenue"
            wb["Income Statement"]["D4"] = 1300.0  # vs yf 1000 -> +30% FAIL (no IFRS recon!)
            # Add Short-Term Time Deposits row for Cash+Deposits check (400 + 100 = 500 vs yf 500 -> PASS)
            wb["Balance Sheet"]["A8"] = "Short-Term Time Deposits"
            wb["Balance Sheet"]["B8"], wb["Balance Sheet"]["C8"], wb["Balance Sheet"]["D8"], wb["Balance Sheet"]["E8"] = 50.0, 75.0, 100.0, 110.0
            # Set Total Equity to 1650 (matches yf Total Equity Gross Minority Interest=1650 vs Stockholders Equity=1550 -> PASS)
            wb["Balance Sheet"]["D7"] = 1650.0
            # Set Net Income to 210 (matches yf Net Income Including Noncontrolling Interests=210 vs Net Income=200 -> PASS)
            wb["Income Statement"]["D8"] = 210.0
            wb.save(model_path)

            yf_payload = {
                "symbol": "EURCO.PA",
                "currency": "EUR",
                "income_stmt": {
                    "2025-12-31": {
                        "Total Revenue": 1000e6,
                        "Operating Income": 250e6,
                        "Net Income": 200e6,
                        "Net Income Including Noncontrolling Interests": 210e6,
                        "Diluted EPS": 2.00,
                    }
                },
                "balance_sheet": {
                    "2025-12-31": {
                        "Total Assets": 2500e6,
                        "Stockholders Equity": 1550e6,
                        "Total Equity Gross Minority Interest": 1650e6,
                        "Cash And Cash Equivalents": 500e6,
                    }
                },
                "cashflow": {
                    "2025-12-31": {
                        "Operating Cash Flow": 300e6,
                        "Capital Expenditure": -50e6,
                    }
                },
            }
            mkt_client = MarketClient(base / "cache", offline=True)
            with mock.patch.object(mkt_client, "get_annual_financials", return_value=yf_payload):
                rep = verify_coverage.verify_single_company(
                    "EURCO.PA",
                    cdir,
                    pillars=["historical"],
                    sec_client=SecClient(base / "cache", offline=True),
                    market_client=mkt_client,
                )
            by_id = {c.id: c.severity for c in rep.checks}
            self.assertEqual(by_id["HIST.NONSEC.BS.TOTAL_ASSETS.FY2025"], Severity.FAIL)
            self.assertEqual(by_id["HIST.NONSEC.CF.CFO.FY2025"], Severity.FAIL)
            self.assertEqual(by_id["HIST.NONSEC.IS.REVENUE.FY2025"], Severity.FAIL)
            self.assertEqual(by_id["HIST.NONSEC.BS.TOTAL_EQUITY.FY2025"], Severity.PASS)
            self.assertEqual(by_id["HIST.NONSEC.IS.NET_INCOME.FY2025"], Severity.PASS)
            self.assertEqual(by_id["HIST.NONSEC.BS.CASH.FY2025"], Severity.PASS)

            # Now test Net Revenue with passing IFRS Gross Revenue reconciliation row (Adyen pattern) -> WARN, NOT FAIL
            wb = openpyxl.load_workbook(model_path)
            wb["Income Statement"]["A4"] = "NET REVENUE"
            wb["Income Statement"]["D4"] = 700.0
            wb["Income Statement"]["A12"] = "Non-Interest Revenue (IFRS)"
            wb["Income Statement"]["D12"] = 1000.0
            wb.save(model_path)
            with mock.patch.object(mkt_client, "get_annual_financials", return_value=yf_payload):
                rep2 = verify_coverage.verify_single_company(
                    "EURCO.PA",
                    cdir,
                    pillars=["historical"],
                    sec_client=SecClient(base / "cache", offline=True),
                    market_client=mkt_client,
                )
            by_id2 = {c.id: c.severity for c in rep2.checks}
            self.assertEqual(by_id2["HIST.NONSEC.IS.REVENUE.FY2025"], Severity.WARN)
            # BS Assets & CF CFO STILL FAIL!
            self.assertEqual(by_id2["HIST.NONSEC.BS.TOTAL_ASSETS.FY2025"], Severity.FAIL)
            self.assertEqual(by_id2["HIST.NONSEC.CF.CFO.FY2025"], Severity.FAIL)

    def test_fix4_da_tags_and_disjoint_composite_sum(self) -> None:
        """Fix 4 regression: BLK/ABNB/VEEV/MSCI D&A tags and disjoint composite sum PASS; corrupted D&A still FAILs."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "DACO")
            model_path = cdir / "models" / "DACO_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_path)
            ws_cf = wb["Cash Flow Statement"]
            ws_cf["A8"] = "Depreciation & Amortization"
            # FY23 matches OtherDepreciationAndAmortization (81.0); FY24 matches DepreciationAmortizationAndAccretionNet (427.0);
            # FY25 matches Depreciation (23.4) + AmortizationOfIntangibleAssets (169.5) = 192.9 even when narrow DD&A=23.4 exists!
            ws_cf["B8"], ws_cf["C8"], ws_cf["D8"], ws_cf["E8"] = 81.0, 427.0, 192.9, 200.0
            wb.save(model_path)

            cf_path = cdir / "data" / "companyfacts.json"
            cf = json.loads(cf_path.read_text(encoding="utf-8"))
            cf["facts"]["us-gaap"]["DepreciationDepletionAndAmortization"] = {
                "units": {
                    "USD": [
                        {"start": "2023-01-01", "end": "2023-12-31", "val": 42_600_000, "form": "10-K", "fy": 2023, "filed": "2024-02-20"},
                        {"start": "2025-01-01", "end": "2025-12-31", "val": 23_400_000, "form": "10-K", "fy": 2025, "filed": "2026-02-20"},
                    ]
                }
            }
            cf["facts"]["us-gaap"]["OtherDepreciationAndAmortization"] = {
                "units": {
                    "USD": [
                        {"start": "2023-01-01", "end": "2023-12-31", "val": 81_000_000, "form": "10-K", "fy": 2023, "filed": "2024-02-20"},
                    ]
                }
            }
            cf["facts"]["us-gaap"]["DepreciationAmortizationAndAccretionNet"] = {
                "units": {
                    "USD": [
                        {"start": "2024-01-01", "end": "2024-12-31", "val": 427_000_000, "form": "10-K", "fy": 2024, "filed": "2025-02-20"},
                    ]
                }
            }
            cf["facts"]["us-gaap"]["Depreciation"] = {
                "units": {
                    "USD": [
                        {"start": "2025-01-01", "end": "2025-12-31", "val": 23_400_000, "form": "10-K", "fy": 2025, "filed": "2026-02-20"},
                    ]
                }
            }
            cf["facts"]["us-gaap"]["AmortizationOfIntangibleAssets"] = {
                "units": {
                    "USD": [
                        {"start": "2025-01-01", "end": "2025-12-31", "val": 169_500_000, "form": "10-K", "fy": 2025, "filed": "2026-02-20"},
                    ]
                }
            }
            cf_path.write_text(json.dumps(cf), encoding="utf-8")

            rep = verify_coverage.verify_single_company(
                "DACO",
                cdir,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by_id = {c.id: c for c in rep.checks}
            self.assertEqual(by_id["HIST.CF.DA.FY2023A"].severity, Severity.PASS)
            self.assertIn("OtherDepreciationAndAmortization", str(by_id["HIST.CF.DA.FY2023A"].sources))
            self.assertEqual(by_id["HIST.CF.DA.FY2024A"].severity, Severity.PASS)
            self.assertIn("DepreciationAmortizationAndAccretionNet", str(by_id["HIST.CF.DA.FY2024A"].sources))
            self.assertEqual(by_id["HIST.CF.DA.FY2025A"].severity, Severity.PASS)
            self.assertIn("AmortizationOfIntangibleAssets", str(by_id["HIST.CF.DA.FY2025A"].sources))

            # Corrupted D&A (500.0 vs 192.9) MUST STILL FAIL!
            wb = openpyxl.load_workbook(model_path)
            wb["Cash Flow Statement"]["D8"] = 500.0
            wb.save(model_path)
            rep_bad = verify_coverage.verify_single_company(
                "DACO",
                cdir,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by_id_bad = {c.id: c.severity for c in rep_bad.checks}
            self.assertEqual(by_id_bad["HIST.CF.DA.FY2025A"], Severity.FAIL)

    def test_fix5_manifest_trust_boundary_cannot_override_sec_filer_cik_or_financial(self) -> None:
        """Fix 5 regression: spoofed coverage_manifest.json cannot disable SEC XBRL, forge CIK, or skip EV bridge."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(
                base,
                "SPOOF",
                rev_2025=1500.0,  # Corrupted revenue that SEC XBRL MUST still catch!
                manifest={
                    "sec_filer": False,
                    "cik": "0000000001",
                    "is_financial_or_reit": True,
                },
            )
            # Also break EV bridge to prove is_financial_or_reit=True in manifest did NOT skip INV.EV_BRIDGE!
            model_path = cdir / "models" / "SPOOF_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_path)
            wb["WACC"]["B8"] = 18000.0
            wb.save(model_path)

            rep = verify_coverage.verify_single_company(
                "SPOOF",
                cdir,
                pillars=["historical", "consistency"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by_id = {c.id: c for c in rep.checks}
            self.assertEqual(rep.status, "FAIL")
            # 1. SEC XBRL was NOT bypassed despite manifest sec_filer=False
            self.assertEqual(by_id["HIST.IS.REVENUE.FY2025A"].severity, Severity.FAIL)
            # 2. EV bridge was NOT skipped despite manifest is_financial_or_reit=True
            self.assertEqual(by_id["INV.EV_BRIDGE"].severity, Severity.FAIL)
            # 3. Trust violation explicitly emitted as FAIL naming all 3 tampered fields
            self.assertEqual(by_id["CONS.MANIFEST.TRUST_VIOLATION"].severity, Severity.FAIL)
            msg = by_id["CONS.MANIFEST.TRUST_VIOLATION"].message
            self.assertIn("sec_filer=false", msg)
            self.assertIn("is_financial_or_reit=true", msg)
            self.assertIn("0000000001", msg)

    def test_fix6_eps_split_requires_verified_split_events(self) -> None:
        """Fix 6 regression: unverified 2x/10x EPS typo MUST FAIL; verified post-filing split emits WARN with date/ratio."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "SPLTCO")
            model_path = cdir / "models" / "SPLTCO_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_path)
            # Model EPS is 1/10th of XBRL (0.20 vs 2.00) and 1/2 of XBRL (0.85 vs 1.70)
            wb["Income Statement"]["C9"] = 0.85
            wb["Income Statement"]["D9"] = 0.20
            wb.save(model_path)

            # 1. Verified non-split issuer (split history fetched and empty []) -> MUST FAIL (no guessing 2x/10x!)
            mkt_empty = MarketClient(base / "cache", offline=True)
            with mock.patch.object(mkt_empty, "get_splits", return_value=[]):
                rep_no_splits = verify_coverage.verify_single_company(
                    "SPLTCO",
                    cdir,
                    pillars=["historical"],
                    sec_client=SecClient(base / "cache", offline=True),
                    market_client=mkt_empty,
                )
            by_id_no = {c.id: c.severity for c in rep_no_splits.checks}
            self.assertEqual(by_id_no["HIST.IS.DILUTED_EPS.FY2024A"], Severity.FAIL)
            self.assertEqual(by_id_no["HIST.IS.DILUTED_EPS.FY2025A"], Severity.FAIL)

            # 2. Verified 10:1 split on 2026-04-06 (strictly after FY25 10-K filed 2026-02-20):
            #    - FY25 (0.20 vs 2.00 / 10) -> WARN citing 2026-04-06 (10:1)
            #    - FY24 (0.85 vs 1.70 / 10 = 0.17) -> STILL FAIL (does not match 10:1!)
            #    - Earlier split on 2024-06-01 (2:1) occurred BEFORE FY24 10-K filed 2025-02-20 -> NOT double-applied!
            mkt = MarketClient(base / "cache", offline=True)
            verified_splits = [
                {"date": "2024-06-01", "ratio": 2.0},
                {"date": "2026-04-06", "ratio": 10.0},
            ]
            with mock.patch.object(mkt, "get_splits", return_value=verified_splits):
                rep_sp = verify_coverage.verify_single_company(
                    "SPLTCO",
                    cdir,
                    pillars=["historical"],
                    sec_client=SecClient(base / "cache", offline=True),
                    market_client=mkt,
                )
            by_id_sp = {c.id: c for c in rep_sp.checks}
            self.assertEqual(by_id_sp["HIST.IS.DILUTED_EPS.FY2025A"].severity, Severity.WARN)
            self.assertIn("2026-04-06 (10:1)", by_id_sp["HIST.IS.DILUTED_EPS.FY2025A"].message)
            self.assertEqual(by_id_sp["HIST.IS.DILUTED_EPS.FY2024A"].severity, Severity.FAIL)

    def test_fix7_offline_ignores_warm_external_cache_unless_use_disk_cache_set(self) -> None:
        """Fix 7 regression: --offline ignores warm external --cache-dir unless --use-disk-cache is passed, with honest cache_used."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "CACHECO", current_price=100.0, rf=0.045)
            cache_dir = base / "ext_cache"
            (cache_dir / "market").mkdir(parents=True, exist_ok=True)
            # Pre-populate warm external disk cache for CACHECO and ^TNX
            (cache_dir / "market" / "hist2y_CACHECO.json").write_text(
                json.dumps({
                    "symbol": "CACHECO",
                    "rows": [{"date": "2026-11-27", "close": 100.0, "high": 110.0, "low": 90.0}],
                    "splits": [],
                }),
                encoding="utf-8",
            )
            (cache_dir / "market" / "hist2y_^TNX.json").write_text(
                json.dumps({
                    "symbol": "^TNX",
                    "rows": [{"date": "2026-11-27", "close": 4.50}],
                    "splits": [],
                }),
                encoding="utf-8",
            )

            # 1. Pure --offline (default): MUST IGNORE warm external cache -> MKT.PRICE SKIP -> UNVERIFIED (exit 2)
            proc_clean = subprocess.run(
                [
                    sys.executable,
                    str(SCRIPTS_DIR / "verify_coverage.py"),
                    "--ticker",
                    "CACHECO",
                    "--company-dir",
                    str(cdir),
                    "--cache-dir",
                    str(cache_dir),
                    "--offline",
                    "--json",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(proc_clean.returncode, 2, msg=proc_clean.stdout + proc_clean.stderr)
            p_clean = json.loads(proc_clean.stdout)
            self.assertEqual(p_clean["status"], "UNVERIFIED")
            self.assertEqual(p_clean["mode"]["offline"], True)
            self.assertEqual(p_clean["mode"]["use_disk_cache"], False)
            self.assertEqual(p_clean["mode"]["cache_used"], False)
            chk_clean = {c["id"]: c["severity"] for c in p_clean["companies"][0]["checks"]}
            self.assertEqual(chk_clean["MKT.PRICE"], "SKIP")

            # 2. Explicit --offline --use-disk-cache: reads warm cache -> MKT.PRICE PASS -> PASS (exit 0) & cache_used=True
            proc_cached = subprocess.run(
                [
                    sys.executable,
                    str(SCRIPTS_DIR / "verify_coverage.py"),
                    "--ticker",
                    "CACHECO",
                    "--company-dir",
                    str(cdir),
                    "--cache-dir",
                    str(cache_dir),
                    "--offline",
                    "--use-disk-cache",
                    "--json",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(proc_cached.returncode, 0, msg=proc_cached.stdout + proc_cached.stderr)
            p_cached = json.loads(proc_cached.stdout)
            self.assertEqual(p_cached["status"], "PASS")
            self.assertEqual(p_cached["mode"]["offline"], True)
            self.assertEqual(p_cached["mode"]["use_disk_cache"], True)
            self.assertEqual(p_cached["mode"]["cache_used"], True)
            chk_cached = {c["id"]: c["severity"] for c in p_cached["companies"][0]["checks"]}
            self.assertEqual(chk_cached["MKT.PRICE"], "PASS")

    def test_round2_continuing_ops_prefix_matches_diluted_eps_and_fails_without_disc_ops(self) -> None:
        """Round 2 Blocking #1: 'Continuing Operations Diluted EPS' (and other IS metrics) MUST match and FAIL without disc-ops."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "CONTPR")
            model_path = cdir / "models" / "CONTPR_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_path)
            ws_is = wb["Income Statement"]
            # Rename GAAP Diluted EPS to "Continuing Operations Diluted EPS ($/share)" and corrupt FY2025 EPS (2.00 -> 2.80)
            ws_is["A9"] = "Continuing Operations Diluted EPS ($/share)"
            ws_is["D9"] = 2.80
            # Also rename Revenue and Operating Income with "Continuing Ops" / "Continuing Operations" prefixes
            ws_is["A4"] = "Continuing Operations Revenue"
            ws_is["D4"] = 850.0  # vs 1000.0 XBRL -> FAIL
            ws_is["A6"] = "Continuing Ops. Operating Income"
            ws_is["D6"] = 180.0  # vs 250.0 XBRL -> FAIL
            ws_is["A8"] = "Continuing Operations Net Income"
            ws_is["D8"] = 140.0  # vs 200.0 XBRL -> FAIL
            wb.save(model_path)

            cf_path = cdir / "data" / "companyfacts.json"
            cf = json.loads(cf_path.read_text(encoding="utf-8"))
            cf["facts"]["us-gaap"]["OperatingIncomeLoss"] = {
                "units": {
                    "USD": [
                        {"start": "2025-01-01", "end": "2025-12-31", "val": 250_000_000, "form": "10-K", "fy": 2025, "filed": "2026-02-20"},
                    ]
                }
            }
            cf_path.write_text(json.dumps(cf), encoding="utf-8")

            rep = verify_coverage.verify_single_company(
                "CONTPR",
                cdir,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by_id = {c.id: c for c in rep.checks}
            for cid in (
                "HIST.IS.DILUTED_EPS.FY2025A",
                "HIST.IS.REVENUE.FY2025A",
                "HIST.IS.OPERATING_INCOME.FY2025A",
                "HIST.IS.NET_INCOME.FY2025A",
            ):
                self.assertIn(cid, by_id, msg=f"Expected check {cid} to be emitted, not silently dropped")
                self.assertEqual(by_id[cid].severity, Severity.FAIL)
                self.assertIn("no post-10-K discontinued-operations event", by_id[cid].message)

    def test_round2_ancient_disc_ops_does_not_downgrade_recent_fy_while_recast_does(self) -> None:
        """Round 2 Blocking #2: Ancient 2013 disc-ops fact MUST NOT downgrade FY2025A FAIL; 2026 recast fact DOES allow WARN."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "OLDDO", rev_2025=850.0)
            model_path = cdir / "models" / "OLDDO_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_path)
            wb["Income Statement"]["A1"] = "OLDDO CORP — INCOME STATEMENT — Continuing Operations"
            wb.save(model_path)

            # Inject ancient 2013 discontinued-operations fact (like PLD 2013 or SCHW 2008)
            cf_path = cdir / "data" / "companyfacts.json"
            cf = json.loads(cf_path.read_text(encoding="utf-8"))
            cf["facts"]["us-gaap"]["IncomeLossFromDiscontinuedOperationsNetOfTax"] = {
                "units": {
                    "USD": [
                        {
                            "start": "2013-01-01",
                            "end": "2013-12-31",
                            "val": -45_000_000,
                            "form": "10-K",
                            "fy": 2013,
                            "filed": "2014-02-20",
                        },
                    ]
                }
            }
            cf_path.write_text(json.dumps(cf), encoding="utf-8")

            rep_ancient = verify_coverage.verify_single_company(
                "OLDDO",
                cdir,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by_id_anc = {c.id: c for c in rep_ancient.checks}
            self.assertEqual(by_id_anc["HIST.IS.REVENUE.FY2025A"].severity, Severity.FAIL)
            self.assertIn("after FY2025 filing", by_id_anc["HIST.IS.REVENUE.FY2025A"].message)

            # Now add a 2026 10-Q discontinued-ops fact (retroactive recast like SPGI Q3 2026) -> allows WARN!
            cf["facts"]["us-gaap"]["IncomeLossFromDiscontinuedOperationsNetOfTax"]["units"]["USD"].append(
                {
                    "start": "2026-07-01",
                    "end": "2026-09-30",
                    "val": -60_000_000,
                    "form": "10-Q",
                    "fy": 2026,
                    "fp": "Q3",
                    "filed": "2026-10-28",
                }
            )
            cf_path.write_text(json.dumps(cf), encoding="utf-8")

            rep_recast = verify_coverage.verify_single_company(
                "OLDDO",
                cdir,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by_id_rec = {c.id: c for c in rep_recast.checks}
            self.assertEqual(by_id_rec["HIST.IS.REVENUE.FY2025A"].severity, Severity.WARN)

    def test_round2_manifest_cannot_override_dual_class_secondary_or_is_otc_only(self) -> None:
        """Round 2 Important #1: coverage_manifest.json setting dual_class_secondary or is_otc_only is ignored and emits TRUST_VIOLATION."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            bad_manifest = {
                "is_otc_only": True,
                "dual_class_secondary": "SPOOF-A",
            }
            # Registry pins both fields to trusted base values
            issuer = get_issuer_info("MANPIN", manifest=bad_manifest, has_local_companyfacts=True)
            self.assertFalse(issuer.is_otc_only)
            self.assertIsNone(issuer.dual_class_secondary)

            cdir = _create_synthetic_company(base, "MANPIN", manifest=bad_manifest)
            rep = verify_coverage.verify_single_company(
                "MANPIN",
                cdir,
                pillars=["consistency"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by_id = {c.id: c for c in rep.checks}
            self.assertEqual(rep.status, "FAIL")
            self.assertEqual(by_id["CONS.MANIFEST.TRUST_VIOLATION"].severity, Severity.FAIL)
            msg = by_id["CONS.MANIFEST.TRUST_VIOLATION"].message
            self.assertIn("is_otc_only=true", msg)
            self.assertIn("dual_class_secondary='SPOOF-A'", msg)

    def test_round2_nonsec_best_alt_keeps_closest_mismatch(self) -> None:
        """Round 2 Minor #1: non-SEC yfinance fallback keeps the closest failing alternate candidate (not just the last one)."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "ALTCO.PA")
            (cdir / "data" / "companyfacts.json").unlink()
            (cdir / "data" / "submissions.json").unlink()
            model_path = cdir / "models" / "ALTCO.PA_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_path)
            # Net Income = 220 -> vs primary Net Income=100 (120% err), alt1=200 (10% err, closest), alt2=150 (46.7% err, worse than alt1 but better than primary)
            wb["Income Statement"]["D8"] = 220.0
            wb.save(model_path)

            yf_payload = {
                "symbol": "ALTCO.PA",
                "currency": "EUR",
                "income_stmt": {
                    "2025-12-31": {
                        "Total Revenue": 1000e6,
                        "Operating Income": 250e6,
                        "Net Income": 100e6,
                        "Net Income Common Stockholders": 200e6,
                        "Net Income Including Noncontrolling Interests": 150e6,
                        "Diluted EPS": 2.00,
                    }
                },
                "balance_sheet": {
                    "2025-12-31": {
                        "Total Assets": 2500e6,
                        "Stockholders Equity": 1550e6,
                        "Cash And Cash Equivalents": 400e6,
                    }
                },
                "cashflow": {
                    "2025-12-31": {
                        "Operating Cash Flow": 300e6,
                        "Capital Expenditure": -50e6,
                    }
                },
            }
            mkt = MarketClient(base / "cache", offline=True)
            with mock.patch.object(mkt, "get_annual_financials", return_value=yf_payload):
                rep = verify_coverage.verify_single_company(
                    "ALTCO.PA",
                    cdir,
                    pillars=["historical"],
                    sec_client=SecClient(base / "cache", offline=True),
                    market_client=mkt,
                )
            by_id = {c.id: c for c in rep.checks}
            ni_chk = by_id["HIST.NONSEC.IS.NET_INCOME.FY2025"]
            # Closest candidate is Net Income Common Stockholders (200.0, 10% delta -> WARN), NOT 150.0 (46.7% -> FAIL)!
            self.assertAlmostEqual(ni_chk.expected, 200.0, places=2)
            self.assertEqual(ni_chk.severity, Severity.WARN)

    def test_item_a_audited_financials_never_skips_yfinance_and_blocks_bs_cf_forgery(self) -> None:
        """Item A: audited_financials.json still runs independent yfinance; forged BS/CF >10% FAILs; IS override emits WARN (never PASS); offline without primary filings -> UNVERIFIED."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "AUDCO.PA")
            (cdir / "data" / "companyfacts.json").unlink()
            (cdir / "data" / "submissions.json").unlink()

            model_path = cdir / "models" / "AUDCO.PA_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_path)
            # Corrupt Total Assets (+25%: 3125 vs yf 2500), CFO (+25%: 375 vs yf 300), and Diluted EPS (8.07 vs yf 4.70)
            wb["Balance Sheet"]["D5"] = 3125.0
            wb["Cash Flow Statement"]["D4"] = 375.0
            wb["Income Statement"]["D9"] = 8.07
            wb.save(model_path)

            # Write self-attested audited_financials.json matching ALL corrupted values (including forged BS/CF!)
            (cdir / "data" / "audited_financials.json").write_text(
                json.dumps({
                    "ticker": "AUDCO.PA",
                    "currency": "EUR",
                    "unit_scale": 1.0,
                    "sources": ["AUDCO 2025 Universal Registration Document (AMF, March 2026)"],
                    "metrics": {
                        "revenue": {"FY2025": 1000.0},
                        "operating_income": {"FY2025": 250.0},
                        "net_income": {"FY2025": 200.0},
                        "diluted_eps": {"FY2025": 8.07},
                        "total_assets": {"FY2025": 3125.0},
                        "total_liabilities": {"FY2025": 900.0},
                        "total_equity": {"FY2025": 1600.0},
                        "cash": {"FY2025": 400.0},
                        "cfo": {"FY2025": 375.0},
                        "capex": {"FY2025": 50.0},
                    },
                }),
                encoding="utf-8",
            )

            yf_payload = {
                "symbol": "AUDCO.PA",
                "currency": "EUR",
                "income_stmt": {
                    "2025-12-31": {
                        "Total Revenue": 1000e6,
                        "Operating Income": 250e6,
                        "Net Income": 200e6,
                        "Diluted EPS": 4.70,
                    }
                },
                "balance_sheet": {
                    "2025-12-31": {
                        "Total Assets": 2500e6,
                        "Total Liabilities Net Minority Interest": 900e6,
                        "Stockholders Equity": 1600e6,
                        "Cash And Cash Equivalents": 400e6,
                    }
                },
                "cashflow": {
                    "2025-12-31": {
                        "Operating Cash Flow": 300e6,
                        "Capital Expenditure": -50e6,
                    }
                },
            }

            # 1. Online (mocked yfinance): BS Assets, CF CFO, AND IS Diluted EPS >10% MUST ALL STAY FAIL despite matching
            #    company-local audited_financials.json (Item 3: only maintainer-pinned VENDOR_ERRATA can downgrade!)
            mkt = MarketClient(base / "cache", offline=True)
            with mock.patch.object(mkt, "get_annual_financials", return_value=yf_payload):
                rep = verify_coverage.verify_single_company(
                    "AUDCO.PA",
                    cdir,
                    pillars=["historical"],
                    sec_client=SecClient(base / "cache", offline=True),
                    market_client=mkt,
                )
            by_id = {c.id: c for c in rep.checks}
            self.assertEqual(rep.status, "FAIL")
            self.assertEqual(by_id["HIST.NONSEC.BS.TOTAL_ASSETS.FY2025"].severity, Severity.FAIL)
            self.assertEqual(by_id["HIST.NONSEC.CF.CFO.FY2025"].severity, Severity.FAIL)
            self.assertEqual(by_id["HIST.NONSEC.IS.DILUTED_EPS.FY2025"].severity, Severity.FAIL)
            self.assertIn("cannot override independent yfinance FAIL", by_id["HIST.NONSEC.IS.DILUTED_EPS.FY2025"].message)
            self.assertEqual(by_id["HIST.NONSEC.IS.REVENUE.FY2025"].severity, Severity.PASS)

            # 2. Offline (yfinance unavailable) with NO committed primary filings -> MUST roll up to UNVERIFIED (exit 2), NEVER PASS!
            rep_off = verify_coverage.verify_single_company(
                "AUDCO.PA",
                cdir,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            self.assertEqual(rep_off.status, "UNVERIFIED")
            self.assertTrue(any("self-attested" in r for r in rep_off.unverified_reasons))

            # 3. Model contradicting audited_financials.json (>1.0%) MUST FAIL even when yfinance matches!
            wb = openpyxl.load_workbook(model_path)
            wb["Balance Sheet"]["D5"] = 2500.0
            wb["Cash Flow Statement"]["D4"] = 300.0
            wb.save(model_path)
            with mock.patch.object(mkt, "get_annual_financials", return_value=yf_payload):
                rep_contra = verify_coverage.verify_single_company(
                    "AUDCO.PA",
                    cdir,
                    pillars=["historical"],
                    sec_client=SecClient(base / "cache", offline=True),
                    market_client=mkt,
                )
            by_id_c = {c.id: c.severity for c in rep_contra.checks}
            self.assertEqual(rep_contra.status, "FAIL")
            self.assertEqual(by_id_c["HIST.NONSEC.BS.TOTAL_ASSETS.FY2025"], Severity.FAIL)

    def test_item_b_continuing_ops_bounds_direction_and_magnitude_cap(self) -> None:
        """Item B + Re-Review 3 Item 2: Post-10-K material spin-off upward Revenue (+25%) FAILs, downward >15% (-25%) FAILs, legitimate -11% recast WARNs, explicit cont-ops tag mismatch FAILs."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "CONTCAP", rev_2025=1250.0)
            model_path = cdir / "models" / "CONTCAP_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_path)
            wb["Income Statement"]["A4"] = "Total Revenue (Continuing Operations)"
            # Also label Net Income as Continuing Operations and corrupt it (-10% vs explicit cont-ops XBRL tag)
            wb["Income Statement"]["A8"] = "Net Income (Continuing Operations)"
            wb["Income Statement"]["D8"] = 180.0
            wb.save(model_path)

            cf_path = cdir / "data" / "companyfacts.json"
            cf = json.loads(cf_path.read_text(encoding="utf-8"))
            # Post-10-K Q3 2026 10-Q material spin-off (filed 2026-10-28 > 2026-02-20, end 2026-09-30 > 2025-12-31, |50M|/200M = 25% >= 5%)
            cf["facts"]["us-gaap"]["IncomeLossFromDiscontinuedOperationsNetOfTax"] = {
                "units": {
                    "USD": [
                        {"start": "2026-07-01", "end": "2026-09-30", "val": -50_000_000, "form": "10-Q", "fy": 2026, "fp": "Q3", "filed": "2026-10-28"},
                    ]
                }
            }
            cf["facts"]["us-gaap"]["IncomeLossFromContinuingOperations"] = {
                "units": {
                    "USD": [
                        {"start": "2025-01-01", "end": "2025-12-31", "val": 200_000_000, "form": "10-K", "fy": 2025, "filed": "2026-02-20"},
                    ]
                }
            }
            cf_path.write_text(json.dumps(cf), encoding="utf-8")

            # 1. Upward Revenue (+25%) AND explicit continuing-ops Net Income tag mismatch (-10%) MUST BOTH FAIL!
            rep_up = verify_coverage.verify_single_company(
                "CONTCAP",
                cdir,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by_up = {c.id: c for c in rep_up.checks}
            self.assertEqual(by_up["HIST.IS.REVENUE.FY2025A"].severity, Severity.FAIL)
            self.assertIn("cannot exceed statutory consolidated revenue", by_up["HIST.IS.REVENUE.FY2025A"].message)
            self.assertEqual(by_up["HIST.IS.NET_INCOME.FY2025A"].severity, Severity.FAIL)
            self.assertIn("continuing-operations XBRL tag already exists", by_up["HIST.IS.NET_INCOME.FY2025A"].message)

            # 2. Downward Revenue >15% (-25%: 750 vs 1000) MUST FAIL!
            wb = openpyxl.load_workbook(model_path)
            wb["Income Statement"]["D4"] = 750.0
            wb["Income Statement"]["D8"] = 200.0
            wb.save(model_path)
            rep_down_big = verify_coverage.verify_single_company(
                "CONTCAP",
                cdir,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by_big = {c.id: c for c in rep_down_big.checks}
            self.assertEqual(by_big["HIST.IS.REVENUE.FY2025A"].severity, Severity.FAIL)
            self.assertIn("exceeds strict material spin-off 15% continuing-ops downgrade cap", by_big["HIST.IS.REVENUE.FY2025A"].message)

            # 3. Legitimate downward -11% continuing-ops recast (890 vs 1000) emits WARN!
            wb = openpyxl.load_workbook(model_path)
            wb["Income Statement"]["D4"] = 890.0
            wb.save(model_path)
            rep_legit = verify_coverage.verify_single_company(
                "CONTCAP",
                cdir,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by_legit = {c.id: c.severity for c in rep_legit.checks}
            self.assertEqual(by_legit["HIST.IS.REVENUE.FY2025A"], Severity.WARN)
            self.assertEqual(by_legit["HIST.IS.NET_INCOME.FY2025A"], Severity.PASS)

    def test_item_c_latest_fy_gate_yfinance_fallback_and_multi_companyfacts_merge(self) -> None:
        """Item C: missing latest actual FY -> UNVERIFIED offline, yfinance fallback online (still FAILs >10%), and predecessor+successor companyfacts merge."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            # 1. Missing FY2025 in SEC companyfacts (only FY2023-FY2024 present, >=3 metrics on FY2024 like TSM)
            cf_no_2025 = {
                "cik": 999999,
                "entityName": "NO25 CORP",
                "facts": {
                    "us-gaap": {
                        "Revenues": {
                            "units": {
                                "USD": [
                                    {"start": "2023-01-01", "end": "2023-12-31", "val": 800_000_000, "form": "10-K", "fy": 2023, "filed": "2024-02-20"},
                                    {"start": "2024-01-01", "end": "2024-12-31", "val": 900_000_000, "form": "10-K", "fy": 2024, "filed": "2025-02-20"},
                                ]
                            }
                        },
                        "NetIncomeLoss": {
                            "units": {
                                "USD": [
                                    {"start": "2023-01-01", "end": "2023-12-31", "val": 150_000_000, "form": "10-K", "fy": 2023, "filed": "2024-02-20"},
                                    {"start": "2024-01-01", "end": "2024-12-31", "val": 170_000_000, "form": "10-K", "fy": 2024, "filed": "2025-02-20"},
                                ]
                            }
                        },
                        "EarningsPerShareDiluted": {
                            "units": {
                                "USD/shares": [
                                    {"start": "2023-01-01", "end": "2023-12-31", "val": 1.50, "form": "10-K", "fy": 2023, "filed": "2024-02-20"},
                                    {"start": "2024-01-01", "end": "2024-12-31", "val": 1.70, "form": "10-K", "fy": 2024, "filed": "2025-02-20"},
                                ]
                            }
                        },
                    }
                },
            }
            cdir = _create_synthetic_company(base, "NO25", companyfacts=cf_no_2025)

            # Offline -> latest actual FY (FY2025) has 0 decisive checks -> UNVERIFIED (exit 2)
            rep_off = verify_coverage.verify_single_company(
                "NO25",
                cdir,
                pillars=["historical", "consistency"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            self.assertEqual(rep_off.status, "UNVERIFIED")
            self.assertTrue(any("FY2025" in r for r in rep_off.unverified_reasons))

            # Online yfinance fallback passes matching FY2025
            yf_good = {
                "symbol": "NO25",
                "currency": "USD",
                "income_stmt": {"2025-12-31": {"Total Revenue": 1000e6, "Net Income": 200e6, "Diluted EPS": 2.00}},
                "balance_sheet": {"2025-12-31": {"Total Assets": 2500e6}},
                "cashflow": {"2025-12-31": {"Operating Cash Flow": 300e6}},
            }
            mkt = MarketClient(base / "cache", offline=True)
            with mock.patch.object(mkt, "get_annual_financials", return_value=yf_good):
                rep_on = verify_coverage.verify_single_company(
                    "NO25",
                    cdir,
                    pillars=["historical", "consistency"],
                    sec_client=SecClient(base / "cache", offline=True),
                    market_client=mkt,
                )
            self.assertEqual(rep_on.status, "PASS")
            self.assertTrue(any(c.id == "HIST.SEC_FALLBACK_YF.IS.REVENUE.FY2025" and c.severity == Severity.PASS for c in rep_on.checks))

            # Online yfinance fallback STILL FAILs when FY2025 is corrupted >10%!
            yf_bad = {
                "symbol": "NO25",
                "currency": "USD",
                "income_stmt": {"2025-12-31": {"Total Revenue": 700e6, "Net Income": 200e6, "Diluted EPS": 2.00}},
                "balance_sheet": {"2025-12-31": {"Total Assets": 2500e6}},
                "cashflow": {"2025-12-31": {"Operating Cash Flow": 300e6}},
            }
            with mock.patch.object(mkt, "get_annual_financials", return_value=yf_bad):
                rep_bad = verify_coverage.verify_single_company(
                    "NO25",
                    cdir,
                    pillars=["historical"],
                    sec_client=SecClient(base / "cache", offline=True),
                    market_client=mkt,
                )
            self.assertEqual(rep_bad.status, "FAIL")
            self.assertTrue(any(c.id == "HIST.SEC_FALLBACK_YF.IS.REVENUE.FY2025" and c.severity == Severity.FAIL for c in rep_bad.checks))

            # 2. Multi-companyfacts registered predecessor + successor merging (BLK 0001364742 + 0002012383)
            cdir2 = _create_synthetic_company(base, "BLK")
            (cdir2 / "data" / "companyfacts.json").unlink()
            (cdir2 / "data" / "submissions.json").unlink()
            # Predecessor (0001364742) has FY2023 + older FY2024; Successor (0002012383) has newer FY2024 + FY2025
            pred_cf = {
                "cik": 1364742,
                "entityName": "PREDECESSOR INC",
                "facts": {
                    "us-gaap": {
                        "Revenues": {
                            "units": {
                                "USD": [
                                    {"start": "2023-01-01", "end": "2023-12-31", "val": 800_000_000, "form": "10-K", "fy": 2023, "filed": "2024-02-20"},
                                    {"start": "2024-01-01", "end": "2024-12-31", "val": 777_000_000, "form": "10-K", "fy": 2024, "filed": "2024-12-01"},
                                ]
                            }
                        }
                    }
                },
            }
            succ_cf = {
                "cik": "0002012383",
                "entityName": "BlackRock, Inc.",
                "facts": {
                    "us-gaap": {
                        "Revenues": {
                            "units": {
                                "USD": [
                                    {"start": "2024-01-01", "end": "2024-12-31", "val": 900_000_000, "form": "10-K", "fy": 2024, "filed": "2025-02-25"},
                                    {"start": "2025-01-01", "end": "2025-12-31", "val": 1_000_000_000, "form": "10-K", "fy": 2025, "filed": "2026-02-25"},
                                ]
                            }
                        },
                        "NetIncomeLoss": {
                            "units": {
                                "USD": [
                                    {"start": "2024-01-01", "end": "2024-12-31", "val": 170_000_000, "form": "10-K", "fy": 2024, "filed": "2025-02-25"},
                                    {"start": "2025-01-01", "end": "2025-12-31", "val": 200_000_000, "form": "10-K", "fy": 2025, "filed": "2026-02-25"},
                                ]
                            }
                        },
                        "EarningsPerShareDiluted": {
                            "units": {
                                "USD/shares": [
                                    {"start": "2024-01-01", "end": "2024-12-31", "val": 1.70, "form": "10-K", "fy": 2024, "filed": "2025-02-25"},
                                    {"start": "2025-01-01", "end": "2025-12-31", "val": 2.00, "form": "10-K", "fy": 2025, "filed": "2026-02-25"},
                                ]
                            }
                        },
                        "Assets": {
                            "units": {
                                "USD": [
                                    {"end": "2025-12-31", "val": 2_500_000_000, "form": "10-K", "fy": 2025, "filed": "2026-02-25"},
                                ]
                            }
                        },
                    }
                },
            }
            (cdir2 / "data" / "sec_companyfacts_0001364742.json").write_text(json.dumps(pred_cf), encoding="utf-8")
            (cdir2 / "data" / "sec_companyfacts_0002012383.json").write_text(json.dumps(succ_cf), encoding="utf-8")
            (cdir2 / "data" / "sec_submissions_0002012383.json").write_text(json.dumps({"cik": "0002012383", "fiscalYearEnd": "1231"}), encoding="utf-8")

            rep_blk = verify_coverage.verify_single_company(
                "BLK",
                cdir2,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            self.assertEqual(rep_blk.status, "PASS", msg=[c.to_dict() for c in rep_blk.checks])
            self.assertEqual(rep_blk.metadata.get("cik"), "0002012383")
            by_blk = {c.id: c.severity for c in rep_blk.checks}
            # FY2023 from predecessor + FY2024 (successor newer filed beats predecessor 777M) + FY2025 from successor ALL PASS!
            self.assertEqual(by_blk["HIST.IS.REVENUE.FY2023A"], Severity.PASS)
            self.assertEqual(by_blk["HIST.IS.REVENUE.FY2024A"], Severity.PASS)
            self.assertEqual(by_blk["HIST.IS.REVENUE.FY2025A"], Severity.PASS)

    def test_item_d_offline_potential_split_eps_is_unverified_while_online_unverified_fails(self) -> None:
        """Item D: offline potential 10:1 EPS ratio emits SKIP + UNVERIFIED (exit 2), while online unverified 10:1 emits FAIL (exit 1)."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "SPLTOFF")
            model_path = cdir / "models" / "SPLTOFF_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_path)
            # 10:1 split-adjusted EPS (0.20 vs 2.00 XBRL) across model, valuation_md, and docx
            wb["Income Statement"]["D9"] = 0.20
            wb.save(model_path)
            val_md = cdir / "reports" / "SPLTOFF_Valuation_Analysis_2026-11-28.md"
            val_md.write_text(val_md.read_text(encoding="utf-8").replace("$2.00", "$0.20"), encoding="utf-8")
            docx_path = cdir / "reports" / "SPLTOFF_Initiation_Report_2026-11-28.docx"
            d_obj = docx.Document(docx_path)
            d_obj.tables[1].rows[3].cells[2].text = "0.20"
            d_obj.save(docx_path)

            # 1. Offline CLI run (split history unavailable) -> SKIP + UNVERIFIED (exit 2)
            proc = subprocess.run(
                [
                    sys.executable,
                    str(SCRIPTS_DIR / "verify_coverage.py"),
                    "--ticker",
                    "SPLTOFF",
                    "--company-dir",
                    str(cdir),
                    "--cache-dir",
                    str(base / "cache"),
                    "--pillars",
                    "historical,consistency",
                    "--offline",
                    "--json",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(proc.returncode, 2, msg=proc.stdout + proc.stderr)
            payload = json.loads(proc.stdout)
            self.assertEqual(payload["status"], "UNVERIFIED")
            by_id = {c["id"]: c for c in payload["companies"][0]["checks"]}
            self.assertEqual(by_id["HIST.IS.DILUTED_EPS.FY2025A"]["severity"], "SKIP")
            self.assertIn("10:1", by_id["HIST.IS.DILUTED_EPS.FY2025A"]["message"])
            self.assertIn(
                "historical diluted EPS requires stock-split verification unavailable offline",
                payload["companies"][0]["metadata"].get("unverified_reasons", []),
            )

            # 2. Online / split history available (no splits occurred -> []) -> MUST FAIL (exit 1)!
            mkt = MarketClient(base / "cache", offline=True)
            with mock.patch.object(mkt, "get_splits", return_value=[]):
                rep_online = verify_coverage.verify_single_company(
                    "SPLTOFF",
                    cdir,
                    pillars=["historical"],
                    sec_client=SecClient(base / "cache", offline=True),
                    market_client=mkt,
                )
            self.assertEqual(rep_online.status, "FAIL")
            by_on = {c.id: c.severity for c in rep_online.checks}
            self.assertEqual(by_on["HIST.IS.DILUTED_EPS.FY2025A"], Severity.FAIL)

    def test_item_a_round2_dummy_data_files_cannot_bypass_bs_cf_or_offline_unverified(self) -> None:
        """Round 2 Blocking Fix (Item A): dummy data/fake_urd.txt (1B) and data/fake_urd.pdf (60KB) MUST NOT downgrade BS/CF >10% FAIL or flip offline UNVERIFIED (exit 2) to PASS."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "FORGE.PA")
            (cdir / "data" / "companyfacts.json").unlink()
            (cdir / "data" / "submissions.json").unlink()

            model_path = cdir / "models" / "FORGE.PA_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_path)
            # Forge BS Total Assets (+60%: 4000 vs yf 2500), CF CFO (+25%: 375 vs yf 300), and IS Diluted EPS (8.07 vs yf 4.70)
            wb["Balance Sheet"]["D5"] = 4000.0
            wb["Cash Flow Statement"]["D4"] = 375.0
            wb["Income Statement"]["D9"] = 8.07
            wb.save(model_path)

            (cdir / "data" / "audited_financials.json").write_text(
                json.dumps({
                    "ticker": "FORGE.PA",
                    "currency": "EUR",
                    "unit_scale": 1.0,
                    "sources": ["FORGE 2025 Universal Registration Document (AMF, March 2026)"],
                    "metrics": {
                        "revenue": {"FY2025": 1000.0},
                        "operating_income": {"FY2025": 250.0},
                        "net_income": {"FY2025": 200.0},
                        "diluted_eps": {"FY2025": 8.07},
                        "total_assets": {"FY2025": 4000.0},
                        "total_liabilities": {"FY2025": 900.0},
                        "total_equity": {"FY2025": 1600.0},
                        "cash": {"FY2025": 400.0},
                        "cfo": {"FY2025": 375.0},
                        "capex": {"FY2025": 50.0},
                    },
                }),
                encoding="utf-8",
            )

            yf_payload = {
                "symbol": "FORGE.PA",
                "currency": "EUR",
                "income_stmt": {
                    "2025-12-31": {
                        "Total Revenue": 1000e6,
                        "Operating Income": 250e6,
                        "Net Income": 200e6,
                        "Diluted EPS": 4.70,
                    }
                },
                "balance_sheet": {
                    "2025-12-31": {
                        "Total Assets": 2500e6,
                        "Total Liabilities Net Minority Interest": 900e6,
                        "Stockholders Equity": 1600e6,
                        "Cash And Cash Equivalents": 400e6,
                    }
                },
                "cashflow": {
                    "2025-12-31": {
                        "Operating Cash Flow": 300e6,
                        "Capital Expenditure": -50e6,
                    }
                },
            }

            mkt = MarketClient(base / "cache", offline=True)
            for dummy_name, dummy_bytes in (
                ("fake_urd.txt", b"x"),
                ("fake_urd.pdf", b"%PDF-1.4\n" + (b"0" * 61440)),
            ):
                dummy_path = cdir / "data" / dummy_name
                dummy_path.write_bytes(dummy_bytes)
                try:
                    # 1. Online (mocked yfinance): forged BS Total Assets (+60%) & CF CFO (+25%) MUST stay FAIL!
                    with mock.patch.object(mkt, "get_annual_financials", return_value=yf_payload):
                        rep_on = verify_coverage.verify_single_company(
                            "FORGE.PA",
                            cdir,
                            pillars=["historical"],
                            sec_client=SecClient(base / "cache", offline=True),
                            market_client=mkt,
                        )
                    by_on = {c.id: c.severity for c in rep_on.checks}
                    self.assertEqual(rep_on.status, "FAIL", msg=f"dummy={dummy_name}")
                    self.assertEqual(by_on["HIST.NONSEC.BS.TOTAL_ASSETS.FY2025"], Severity.FAIL, msg=f"dummy={dummy_name}")
                    self.assertEqual(by_on["HIST.NONSEC.CF.CFO.FY2025"], Severity.FAIL, msg=f"dummy={dummy_name}")
                    self.assertEqual(by_on["HIST.NONSEC.IS.DILUTED_EPS.FY2025"], Severity.FAIL, msg=f"dummy={dummy_name}")

                    # 2. Offline CLI: MUST remain UNVERIFIED (exit 2), NEVER flip to PASS (exit 0)!
                    proc = subprocess.run(
                        [
                            sys.executable,
                            str(SCRIPTS_DIR / "verify_coverage.py"),
                            "--ticker",
                            "FORGE.PA",
                            "--company-dir",
                            str(cdir),
                            "--cache-dir",
                            str(base / "cache"),
                            "--pillars",
                            "historical",
                            "--offline",
                            "--json",
                        ],
                        capture_output=True,
                        text=True,
                        check=False,
                    )
                    self.assertEqual(proc.returncode, 2, msg=f"dummy={dummy_name}: {proc.stdout}{proc.stderr}")
                    payload = json.loads(proc.stdout)
                    self.assertEqual(payload["status"], "UNVERIFIED", msg=f"dummy={dummy_name}")
                    off_by_id = {c["id"]: c["severity"] for c in payload["companies"][0]["checks"]}
                    self.assertEqual(off_by_id.get("HIST.NONSEC.GROUND_TRUTH_MISSING"), "SKIP", msg=f"dummy={dummy_name}")
                    self.assertTrue(
                        any("self-attested" in r for r in payload["companies"][0]["metadata"].get("unverified_reasons", [])),
                        msg=f"dummy={dummy_name}",
                    )
                finally:
                    dummy_path.unlink(missing_ok=True)

            # 3. Offline contradiction against audited_financials.json still emits FAIL (exit 1)
            wb = openpyxl.load_workbook(model_path)
            wb["Balance Sheet"]["D5"] = 2500.0  # contradicts audited_financials.json (4000.0)
            wb.save(model_path)
            rep_off_fail = verify_coverage.verify_single_company(
                "FORGE.PA",
                cdir,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            self.assertEqual(rep_off_fail.status, "FAIL")
            self.assertTrue(
                any(c.id == "HIST.NONSEC.AUDITED.BS.TOTAL_ASSETS.FY2025" and c.severity == Severity.FAIL for c in rep_off_fail.checks)
            )

    def test_minor1_explicit_cont_ops_tag_exact_boundary(self) -> None:
        """Round 2 Minor #1: pretax tag IncomeLossFromContinuingOperationsBeforeIncomeTaxes... must NOT substring-match IncomeLossFromContinuingOperations."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "TAGBND")
            model_path = cdir / "models" / "TAGBND_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_path)
            ws_is = wb["Income Statement"]
            ws_is["A12"] = "Pretax Income (Continuing Operations)"
            ws_is["B12"], ws_is["C12"], ws_is["D12"], ws_is["E12"] = 180.0, 200.0, 225.0, 250.0  # -10% vs 250.0 XBRL
            wb.save(model_path)

            cf_path = cdir / "data" / "companyfacts.json"
            cf = json.loads(cf_path.read_text(encoding="utf-8"))
            # Post-10-K material spin-off 10-Q (|30M|/200M = 15% >= 5%)
            cf["facts"]["us-gaap"]["IncomeLossFromDiscontinuedOperationsNetOfTax"] = {
                "units": {
                    "USD": [
                        {"start": "2026-07-01", "end": "2026-09-30", "val": -30_000_000, "form": "10-Q", "fy": 2026, "fp": "Q3", "filed": "2026-10-28"},
                    ]
                }
            }
            cf["facts"]["us-gaap"]["IncomeLossFromContinuingOperationsBeforeIncomeTaxesExtraordinaryItemsNoncontrollingInterest"] = {
                "units": {
                    "USD": [
                        {"start": "2025-01-01", "end": "2025-12-31", "val": 250_000_000, "form": "10-K", "fy": 2025, "filed": "2026-02-20"},
                    ]
                }
            }
            cf_path.write_text(json.dumps(cf), encoding="utf-8")

            rep = verify_coverage.verify_single_company(
                "TAGBND",
                cdir,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by_id = {c.id: c for c in rep.checks}
            # Exact boundary check allows <=15% continuing-ops WARN on pretax tag rather than falsely treating it as IncomeLossFromContinuingOperations!
            self.assertEqual(by_id["HIST.IS.PRETAX_INCOME.FY2025A"].severity, Severity.WARN)

    # ------------------------------------------------------------------
    # Re-Review 3 Surgical Hardening Regression Tests (Items 1–4)
    # ------------------------------------------------------------------

    def test_r3_item1_nonsec_continuing_ops_eps_derivation_and_5pct_cap(self) -> None:
        """Re-Review 3 Item 1: Non-SEC continuing-ops EPS derives NI_cont/Diluted_Sh (PASS on match, WARN 3.7%, FAIL -50%); OI -30% FAILs (>5% cap)."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "NSKFF")
            (cdir / "data" / "companyfacts.json").unlink()
            (cdir / "data" / "submissions.json").unlink()

            model_path = cdir / "models" / "NSKFF_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_path)
            ws_is = wb["Income Statement"]
            ws_is["A1"] = "KONGSBERG — INCOME STATEMENT (CONTINUING OPERATIONS, NOK Millions)"
            ws_is["C4"], ws_is["D4"] = 24648.0, 31562.0
            ws_is["C7"], ws_is["D7"] = 3212.0, 4697.0
            ws_is["C8"], ws_is["D8"] = 2700.0, 4173.0
            # FY2024 EPS = 3.0934 vs derived 2624/879.53 = 2.9834 (3.69% WARN)
            # FY2025 EPS = 4.7442 vs derived 4173/879.56 = 4.7444 (0.004% PASS!)
            ws_is["C9"], ws_is["D9"] = 3.0934, 4.7442
            wb.save(model_path)

            yf_kog = {
                "symbol": "KOG.OL",
                "currency": "NOK",
                "income_stmt": {
                    "2024-12-31": {
                        "Total Revenue": 24648e6,
                        "Operating Income": 3212e6,
                        "Net Income": 5126e6,
                        "Net Income From Continuing Operation Net Minority Interest": 2624e6,
                        "Net Income Discontinuous Operations": 2502e6,
                        "Diluted EPS": 5.82,
                        "Diluted Average Shares": 879.53e6,
                    },
                    "2025-12-31": {
                        "Total Revenue": 31562e6,
                        "Operating Income": 4697e6,
                        "Net Income": 7953e6,
                        "Net Income From Continuing Operation Net Minority Interest": 4173e6,
                        "Net Income Discontinuous Operations": 3780e6,
                        "Diluted EPS": 9.04,
                        "Diluted Average Shares": 879.56e6,
                    },
                },
                "balance_sheet": {
                    "2024-12-31": {"Total Assets": 2200e6, "Total Liabilities Net Minority Interest": 850e6, "Stockholders Equity": 1350e6, "Cash And Cash Equivalents": 350e6},
                    "2025-12-31": {"Total Assets": 2500e6, "Total Liabilities Net Minority Interest": 900e6, "Stockholders Equity": 1600e6, "Cash And Cash Equivalents": 400e6},
                },
                "cashflow": {
                    "2024-12-31": {"Operating Cash Flow": 250e6, "Capital Expenditure": -45e6},
                    "2025-12-31": {"Operating Cash Flow": 300e6, "Capital Expenditure": -50e6},
                },
            }
            mkt = MarketClient(base / "cache", offline=True)

            # 1. Clean NSKFF: FY2025 Diluted EPS PASSes (0.004%), FY2024 Diluted EPS WARNs (3.69%), 0 FAILs
            with mock.patch.object(mkt, "get_annual_financials", return_value=yf_kog):
                rep_clean = verify_coverage.verify_single_company(
                    "NSKFF",
                    cdir,
                    pillars=["historical"],
                    sec_client=SecClient(base / "cache", offline=True),
                    market_client=mkt,
                )
            by_clean = {c.id: c for c in rep_clean.checks}
            self.assertEqual(rep_clean.counts["fail"], 0, msg=[c.to_dict() for c in rep_clean.checks if c.severity == Severity.FAIL])
            self.assertEqual(by_clean["HIST.NONSEC.IS.DILUTED_EPS.FY2025"].severity, Severity.PASS)
            self.assertEqual(by_clean["HIST.NONSEC.IS.DILUTED_EPS.FY2024"].severity, Severity.WARN)

            # 2. Mutated NSKFF: Diluted EPS halved (-50%) AND Operating Income -30% MUST BOTH FAIL!
            wb = openpyxl.load_workbook(model_path)
            wb["Income Statement"]["D9"] = 2.3721  # halved (-50%)
            wb["Income Statement"]["D7"] = 4697.0 * 0.70  # -30% Operating Income
            wb.save(model_path)
            with mock.patch.object(mkt, "get_annual_financials", return_value=yf_kog):
                rep_bad = verify_coverage.verify_single_company(
                    "NSKFF",
                    cdir,
                    pillars=["historical"],
                    sec_client=SecClient(base / "cache", offline=True),
                    market_client=mkt,
                )
            by_bad = {c.id: c for c in rep_bad.checks}
            self.assertEqual(rep_bad.status, "FAIL")
            self.assertEqual(by_bad["HIST.NONSEC.IS.DILUTED_EPS.FY2025"].severity, Severity.FAIL)
            self.assertEqual(by_bad["HIST.NONSEC.IS.OPERATING_INCOME.FY2025"].severity, Severity.FAIL)
            self.assertIn("5% non-SEC continuing-ops cap", by_bad["HIST.NONSEC.IS.OPERATING_INCOME.FY2025"].message)

    def test_r3_item2_sec_continuing_ops_post_10k_and_materiality_gate(self) -> None:
        """Re-Review 3 Item 2: Already-recast 10-K (-12%) FAILs; non-material post-10-K (-12%) FAILs (>5% cap); material post-10-K spin-off (-12%) WARNs."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "RECAST", rev_2025=880.0)  # -12% vs 1000M XBRL
            model_path = cdir / "models" / "RECAST_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_path)
            wb["Income Statement"]["A4"] = "Revenue (Continuing Operations)"
            wb.save(model_path)
            cf_path = cdir / "data" / "companyfacts.json"

            # Case 1 (SNPS/AVGO pattern): Discontinued ops reported INSIDE FY2025 10-K (filed=2026-02-20, end=2025-12-31)
            # and post-10-K 10-Qs have val=0 -> 10-K is ALREADY on continuing-ops basis -> -12% MUST FAIL!
            cf1 = json.loads(cf_path.read_text(encoding="utf-8"))
            cf1["facts"]["us-gaap"]["IncomeLossFromDiscontinuedOperationsNetOfTax"] = {
                "units": {
                    "USD": [
                        {"start": "2025-01-01", "end": "2025-12-31", "val": -50_000_000, "form": "10-K", "fy": 2025, "filed": "2026-02-20"},
                        {"start": "2026-01-01", "end": "2026-09-30", "val": 0, "form": "10-Q", "fy": 2026, "fp": "Q3", "filed": "2026-10-28"},
                    ]
                }
            }
            cf_path.write_text(json.dumps(cf1), encoding="utf-8")
            rep1 = verify_coverage.verify_single_company(
                "RECAST",
                cdir,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by1 = {c.id: c for c in rep1.checks}
            self.assertEqual(by1["HIST.IS.REVENUE.FY2025A"].severity, Severity.FAIL)
            self.assertIn("no post-10-K discontinued-operations event", by1["HIST.IS.REVENUE.FY2025A"].message)

            # Case 2 (GE pattern): Non-material post-10-K residual disc-ops (-3M vs 200M NI = 1.5% < 5%;
            # disposal group 25M vs 2500M Assets = 1.0% < 2%) -> capped at 5.0% -> -12% MUST FAIL!
            cf2 = json.loads(cf_path.read_text(encoding="utf-8"))
            cf2["facts"]["us-gaap"]["IncomeLossFromDiscontinuedOperationsNetOfTax"] = {
                "units": {
                    "USD": [
                        {"start": "2026-07-01", "end": "2026-09-30", "val": -3_000_000, "form": "10-Q", "fy": 2026, "fp": "Q3", "filed": "2026-10-20"},
                    ]
                }
            }
            cf2["facts"]["us-gaap"]["DisposalGroupIncludingDiscontinuedOperationAssetsNoncurrent"] = {
                "units": {
                    "USD": [
                        {"end": "2026-09-30", "val": 25_000_000, "form": "10-Q", "fy": 2026, "fp": "Q3", "filed": "2026-10-20"},
                    ]
                }
            }
            cf_path.write_text(json.dumps(cf2), encoding="utf-8")
            rep2 = verify_coverage.verify_single_company(
                "RECAST",
                cdir,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by2 = {c.id: c for c in rep2.checks}
            self.assertEqual(by2["HIST.IS.REVENUE.FY2025A"].severity, Severity.FAIL)
            self.assertIn("default 5% continuing-ops downgrade cap", by2["HIST.IS.REVENUE.FY2025A"].message)

            # Case 3 (SPGI pattern): Post-10-K 10-Q ALSO shows material disposal group (500M / 2500M Assets = 20% >= 2%)
            # -> qualifies for 15% material spin-off cap -> -12% emits WARN!
            cf3 = json.loads(cf_path.read_text(encoding="utf-8"))
            cf3["facts"]["us-gaap"]["AssetsOfDisposalGroupIncludingDiscontinuedOperation"] = {
                "units": {
                    "USD": [
                        {"end": "2025-12-31", "val": 500_000_000, "form": "10-Q", "fy": 2026, "fp": "Q3", "filed": "2026-10-28"},
                    ]
                }
            }
            cf_path.write_text(json.dumps(cf3), encoding="utf-8")
            rep3 = verify_coverage.verify_single_company(
                "RECAST",
                cdir,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by3 = {c.id: c for c in rep3.checks}
            self.assertEqual(by3["HIST.IS.REVENUE.FY2025A"].severity, Severity.WARN)
            self.assertIn("<= 15% cap", by3["HIST.IS.REVENUE.FY2025A"].message)

    def test_r3_item3_audited_financials_never_overrides_and_vendor_errata_scoped(self) -> None:
        """Re-Review 3 Item 3: Editing SAF.PA Net Income +25% AND audited_financials.json STILL FAILs; pinned VENDOR_ERRATA downgrades ONLY exact SAF.PA FY2023 EPS cell."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "SAF.PA")
            (cdir / "data" / "companyfacts.json").unlink()
            (cdir / "data" / "submissions.json").unlink()

            model_path = cdir / "models" / "SAF.PA_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_path)
            ws_is = wb["Income Statement"]
            ws_is["B9"] = 8.07  # FY2023 audited IFRS Diluted EPS (pinned in VENDOR_ERRATA vs buggy yf 4.70)
            ws_is["D8"] = 250.0  # Inflate FY2025 Net Income +25% (250 vs yf 200)!
            wb.save(model_path)

            # Edit audited_financials.json WITH "sources" to match inflated +25% FY2025 Net Income!
            (cdir / "data" / "audited_financials.json").write_text(
                json.dumps({
                    "ticker": "SAF.PA",
                    "currency": "EUR",
                    "unit_scale": 1.0,
                    "sources": ["Forged citation string claiming 250M"],
                    "metrics": {
                        "net_income": {"FY2025": 250.0},
                        "diluted_eps": {"FY2023": 8.07},
                    },
                }),
                encoding="utf-8",
            )

            yf_saf = {
                "symbol": "SAF.PA",
                "currency": "EUR",
                "income_stmt": {
                    "2023-12-31": {"Total Revenue": 800e6, "Operating Income": 200e6, "Net Income": 150e6, "Diluted EPS": 4.70},
                    "2024-12-31": {"Total Revenue": 900e6, "Operating Income": 225e6, "Net Income": 170e6, "Diluted EPS": 1.70},
                    "2025-12-31": {"Total Revenue": 1000e6, "Operating Income": 250e6, "Net Income": 200e6, "Diluted EPS": 2.00},
                },
                "balance_sheet": {
                    "2024-12-31": {"Total Assets": 2200e6, "Total Liabilities Net Minority Interest": 850e6, "Stockholders Equity": 1350e6, "Cash And Cash Equivalents": 350e6},
                    "2025-12-31": {"Total Assets": 2500e6, "Total Liabilities Net Minority Interest": 900e6, "Stockholders Equity": 1600e6, "Cash And Cash Equivalents": 400e6},
                },
                "cashflow": {
                    "2024-12-31": {"Operating Cash Flow": 250e6, "Capital Expenditure": -45e6},
                    "2025-12-31": {"Operating Cash Flow": 300e6, "Capital Expenditure": -50e6},
                },
            }
            mkt = MarketClient(base / "cache", offline=True)
            with mock.patch.object(mkt, "get_annual_financials", return_value=yf_saf):
                rep = verify_coverage.verify_single_company(
                    "SAF.PA",
                    cdir,
                    pillars=["historical"],
                    sec_client=SecClient(base / "cache", offline=True),
                    market_client=mkt,
                )
            by_id = {c.id: c for c in rep.checks}
            # 1. Forged +25% Net Income + matching audited_financials.json MUST STILL FAIL!
            self.assertEqual(rep.status, "FAIL")
            self.assertEqual(by_id["HIST.NONSEC.IS.NET_INCOME.FY2025"].severity, Severity.FAIL)
            # 2. Exact maintainer-pinned SAF.PA FY2023 Diluted EPS (8.07 vs buggy yf 4.70) downgrades to WARN!
            eps23 = by_id["HIST.NONSEC.IS.DILUTED_EPS.FY2023"]
            self.assertEqual(eps23.severity, Severity.WARN)
            self.assertIn("vendor_erratum", eps23.sources)

            # 3. Tampering SAF.PA FY2023 Diluted EPS to 9.50 (not 8.07) MUST FAIL even though erratum exists!
            wb = openpyxl.load_workbook(model_path)
            wb["Income Statement"]["D8"] = 200.0
            wb["Income Statement"]["B9"] = 9.50
            wb.save(model_path)
            (cdir / "data" / "audited_financials.json").unlink()
            with mock.patch.object(mkt, "get_annual_financials", return_value=yf_saf):
                rep_tamper = verify_coverage.verify_single_company(
                    "SAF.PA",
                    cdir,
                    pillars=["historical"],
                    sec_client=SecClient(base / "cache", offline=True),
                    market_client=mkt,
                )
            by_t = {c.id: c.severity for c in rep_tamper.checks}
            self.assertEqual(by_t["HIST.NONSEC.IS.DILUTED_EPS.FY2023"], Severity.FAIL)

    def test_r3_item4_predecessor_allowlist_recent_fy_min3_and_verify_sec_live(self) -> None:
        """Re-Review 3 Item 4: Unregistered extra companyfacts ignored + WARN; <3 checks on latest/prior FY -> UNVERIFIED; --verify-sec-live checks integrity."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            # 1. Unregistered extra *companyfacts*.json dropped in data/ MUST NOT be merged and MUST emit WARN
            cdir = _create_synthetic_company(base, "UNREG", rev_2025=1000.0)
            # Drop an extra companyfacts file with a DIFFERENT unregistered CIK containing a bogus FY2025 Revenues fact
            # (and a fake Assets fact for FY2024 that doesn't exist in primary)
            rogue_cf = {
                "cik": "0000888888",
                "entityName": "ROGUE SHELL CORP",
                "facts": {
                    "us-gaap": {
                        "OperatingIncomeLoss": {
                            "units": {
                                "USD": [
                                    {"start": "2025-01-01", "end": "2025-12-31", "val": 250_000_000, "form": "10-K", "fy": 2025, "filed": "2026-02-20"},
                                ]
                            }
                        }
                    }
                },
            }
            (cdir / "data" / "extra_companyfacts_rogue.json").write_text(json.dumps(rogue_cf), encoding="utf-8")
            rep_unreg = verify_coverage.verify_single_company(
                "UNREG",
                cdir,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by_unreg = {c.id: c for c in rep_unreg.checks}
            self.assertIn("HIST.SEC.UNREGISTERED_EXTRA_COMPANYFACTS", by_unreg)
            self.assertEqual(by_unreg["HIST.SEC.UNREGISTERED_EXTRA_COMPANYFACTS"].severity, Severity.WARN)
            # OperatingIncomeLoss from rogue file was NOT merged!
            self.assertNotIn("HIST.IS.OPERATING_INCOME.FY2025A", by_unreg)

            # 2. Latest FY with only 1 decisive check (< 3) -> UNVERIFIED (exit 2)!
            cf_only1_latest = {
                "cik": 999999,
                "entityName": "ONECHK CORP",
                "facts": {
                    "us-gaap": {
                        "Revenues": {
                            "units": {
                                "USD": [
                                    {"start": "2024-01-01", "end": "2024-12-31", "val": 900_000_000, "form": "10-K", "fy": 2024, "filed": "2025-02-20"},
                                    {"start": "2025-01-01", "end": "2025-12-31", "val": 1_000_000_000, "form": "10-K", "fy": 2025, "filed": "2026-02-20"},
                                ]
                            }
                        },
                        "NetIncomeLoss": {
                            "units": {
                                "USD": [
                                    {"start": "2024-01-01", "end": "2024-12-31", "val": 170_000_000, "form": "10-K", "fy": 2024, "filed": "2025-02-20"},
                                ]
                            }
                        },
                        "EarningsPerShareDiluted": {
                            "units": {
                                "USD/shares": [
                                    {"start": "2024-01-01", "end": "2024-12-31", "val": 1.70, "form": "10-K", "fy": 2024, "filed": "2025-02-20"},
                                ]
                            }
                        },
                    }
                },
            }
            cdir_lat1 = _create_synthetic_company(base, "LATONE", companyfacts=cf_only1_latest)
            rep_lat1 = verify_coverage.verify_single_company(
                "LATONE",
                cdir_lat1,
                pillars=["historical", "consistency"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            self.assertEqual(rep_lat1.status, "UNVERIFIED")
            self.assertTrue(any(c.id == "HIST.LATEST_FY_UNVERIFIED" for c in rep_lat1.checks))

            # 3. Trailing FY (FY2024 = latest_actual_fy - 1) with 0 decisive checks -> UNVERIFIED (exit 2)!
            cf_no_prior = {
                "cik": 999999,
                "entityName": "NOPRIOR CORP",
                "facts": {
                    "us-gaap": {
                        "Revenues": {
                            "units": {
                                "USD": [
                                    {"start": "2025-01-01", "end": "2025-12-31", "val": 1_000_000_000, "form": "10-K", "fy": 2025, "filed": "2026-02-20"},
                                ]
                            }
                        },
                        "NetIncomeLoss": {
                            "units": {
                                "USD": [
                                    {"start": "2025-01-01", "end": "2025-12-31", "val": 200_000_000, "form": "10-K", "fy": 2025, "filed": "2026-02-20"},
                                ]
                            }
                        },
                        "EarningsPerShareDiluted": {
                            "units": {
                                "USD/shares": [
                                    {"start": "2025-01-01", "end": "2025-12-31", "val": 2.00, "form": "10-K", "fy": 2025, "filed": "2026-02-20"},
                                ]
                            }
                        },
                    }
                },
            }
            cdir_nop = _create_synthetic_company(base, "NOPRIOR", companyfacts=cf_no_prior)
            rep_nop = verify_coverage.verify_single_company(
                "NOPRIOR",
                cdir_nop,
                pillars=["historical", "consistency"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            self.assertEqual(rep_nop.status, "UNVERIFIED")
            self.assertTrue(any(c.id == "HIST.PRIOR_FY_UNVERIFIED" for c in rep_nop.checks))

            # 4. --verify-sec-live: PASS when local matches live EDGAR; FAIL when local committed SEC file was tampered!
            cdir_live = _create_synthetic_company(base, "LIVECO")
            local_cf = json.loads((cdir_live / "data" / "companyfacts.json").read_text(encoding="utf-8"))
            sec_live = SecClient(base / "cache", offline=False)
            with (
                mock.patch.object(sec_live, "_load_ticker_cik_map", return_value=({"LIVECO": "0000999999"}, None)),
                mock.patch.object(
                    sec_live,
                    "fetch_live_companyfacts",
                    return_value=(local_cf, "https://data.sec.gov/api/xbrl/companyfacts/CIK0000999999.json", None),
                ),
            ):
                rep_live_ok = verify_coverage.verify_single_company(
                    "LIVECO",
                    cdir_live,
                    pillars=["historical"],
                    sec_client=sec_live,
                    market_client=MarketClient(base / "cache", offline=True),
                    verify_sec_live=True,
                )
            by_lo = {c.id: c for c in rep_live_ok.checks}
            self.assertEqual(rep_live_ok.status, "PASS")
            self.assertEqual(by_lo["HIST.SEC.INTEGRITY"].severity, Severity.PASS)

            # Tamper local companyfacts.json (alter FY2025 Revenues) while live EDGAR has true value -> HIST.SEC.INTEGRITY FAIL!
            tampered_local = json.loads(json.dumps(local_cf))
            tampered_local["facts"]["us-gaap"]["Revenues"]["units"]["USD"][2]["val"] = 1_234_000_000
            (cdir_live / "data" / "companyfacts.json").write_text(json.dumps(tampered_local), encoding="utf-8")
            with (
                mock.patch.object(sec_live, "_load_ticker_cik_map", return_value=({"LIVECO": "0000999999"}, None)),
                mock.patch.object(
                    sec_live,
                    "fetch_live_companyfacts",
                    return_value=(local_cf, "https://data.sec.gov/api/xbrl/companyfacts/CIK0000999999.json", None),
                ),
            ):
                rep_live_bad = verify_coverage.verify_single_company(
                    "LIVECO",
                    cdir_live,
                    pillars=["historical"],
                    sec_client=sec_live,
                    market_client=MarketClient(base / "cache", offline=True),
                    verify_sec_live=True,
                )
            by_lb = {c.id: c for c in rep_live_bad.checks}
            self.assertEqual(rep_live_bad.status, "FAIL")
            self.assertEqual(by_lb["HIST.SEC.INTEGRITY"].severity, Severity.FAIL)

            # CLI rejects --verify-sec-live combined with --offline (exit 2)
            proc_bad_cli = subprocess.run(
                [
                    sys.executable,
                    str(SCRIPTS_DIR / "verify_coverage.py"),
                    "--ticker",
                    "LIVECO",
                    "--company-dir",
                    str(cdir_live),
                    "--offline",
                    "--verify-sec-live",
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            self.assertEqual(proc_bad_cli.returncode, 2)

    # ------------------------------------------------------------------
    # Re-Review 3 Round 2 Edge-Case Hardening Regression Tests
    # ------------------------------------------------------------------

    def test_r3_round2_reprinted_comparatives_excluded_from_disc_ops_and_filed_regex(self) -> None:
        """Round 2 Blocking #1 + Minor #1: Reprinted prior-year comparatives (EW/SAP pattern) MUST NOT unlock 5%/15% downgrade; newly recast SPGI spin-off STILL unlocks 15% WARN."""
        from datetime import date as _date
        from validators.pillar_historical import _assess_post_filing_disc_ops, _extract_fact_dates_from_src

        # Minor #1: _FACT_FILED_RE matches both 'filed YYYY-MM-DD' and 'filed=YYYY-MM-DD'
        f1, e1 = _extract_fact_dates_from_src("us-gaap:Revenues (10-K filed 2026-02-20, end=2025-12-31)")
        f2, e2 = _extract_fact_dates_from_src("us-gaap:Revenues (10-K filed=2026-02-20, end=2025-12-31)")
        self.assertEqual((f1, e1), (_date(2026, 2, 20), _date(2025, 12, 31)))
        self.assertEqual((f2, e2), (_date(2026, 2, 20), _date(2025, 12, 31)))

        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            # 1. EW/SNPS FY2024 pattern: FY2024 revenue reported in FY2025 10-K (filed=2026-02-25);
            #    2026 10-Qs ONLY reprint unchanged 2025 comparatives (filed ~400d after end) -> MUST NOT unlock 5% or 15%!
            cdir = _create_synthetic_company(base, "COMPCO", rev_2025=880.0)
            model_path = cdir / "models" / "COMPCO_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_path)
            wb["Income Statement"]["A4"] = "Revenue (Continuing Operations)"
            wb["Income Statement"]["C4"] = 864.0  # -4% vs 900.0 FY2024 XBRL (would WARN if 5% cap unlocked!)
            wb.save(model_path)

            cf_path = cdir / "data" / "companyfacts.json"
            cf = json.loads(cf_path.read_text(encoding="utf-8"))
            # Ensure FY2024 Revenue comes from FY2025 10-K filed 2026-02-25 (standard 3-year comparative)
            cf["facts"]["us-gaap"]["Revenues"]["units"]["USD"].append(
                {"start": "2024-01-01", "end": "2024-12-31", "val": 900_000_000, "form": "10-K", "fy": 2025, "filed": "2026-02-25"}
            )
            cf["facts"]["us-gaap"]["Revenues"]["units"]["USD"][2]["filed"] = "2026-02-25"
            # Prior 2025 10-Q + FY2025 10-K disc-ops AND reprinted unchanged 2025 comparative in 2026 10-Qs (EW/SNPS pattern)
            cf["facts"]["us-gaap"]["IncomeLossFromDiscontinuedOperationsNetOfTax"] = {
                "units": {
                    "USD": [
                        {"start": "2024-01-01", "end": "2024-12-31", "val": 250_000_000, "form": "10-K", "fy": 2024, "filed": "2025-02-28"},
                        {"start": "2025-01-01", "end": "2025-09-30", "val": -13_600_000, "form": "10-Q", "fy": 2025, "fp": "Q3", "filed": "2025-11-05"},
                        {"start": "2024-01-01", "end": "2024-12-31", "val": 250_000_000, "form": "10-K", "fy": 2025, "filed": "2026-02-25"},
                        {"start": "2025-01-01", "end": "2025-12-31", "val": 13_400_000, "form": "10-K", "fy": 2025, "filed": "2026-02-25"},
                        # Reprinted 9M 2025 comparative inside Q3 2026 10-Q (filed 400 days after 2025-09-30!)
                        {"start": "2025-01-01", "end": "2025-09-30", "val": -13_600_000, "form": "10-Q", "fy": 2026, "fp": "Q3", "filed": "2026-11-04"},
                    ]
                }
            }
            cf_path.write_text(json.dumps(cf), encoding="utf-8")

            # Direct check on _assess_post_filing_disc_ops:
            # - FY2024 (end=2024-12-31, filed=2026-02-25): reprinted 2025 comparative in 2026 10-Q -> False!
            has_ev_24, is_mat_24, cap_24, _ = _assess_post_filing_disc_ops(
                cf["facts"]["us-gaap"], "USD", _date(2026, 2, 25), _date(2024, 12, 31), ref_assets=2.5e9, ref_ni=200e6
            )
            self.assertEqual((has_ev_24, is_mat_24, cap_24), (False, False, 0.0))

            # - SAP FY2022 pattern: ONLY unchanged FY2023 comparative reprinted in FY2025 20-F -> False!
            sap_like_tf = {
                "ProfitLossFromDiscontinuedOperations": {
                    "units": {
                        "EUR": [
                            {"start": "2023-01-01", "end": "2023-12-31", "val": 2_363_000_000, "form": "20-F", "fy": 2023, "filed": "2024-02-29"},
                            {"start": "2023-01-01", "end": "2023-12-31", "val": 2_363_000_000, "form": "20-F", "fy": 2024, "filed": "2025-02-27"},
                            {"start": "2023-01-01", "end": "2023-12-31", "val": 2_363_000_000, "form": "20-F", "fy": 2025, "filed": "2026-02-26"},
                        ]
                    }
                }
            }
            self.assertEqual(
                _assess_post_filing_disc_ops(
                    sap_like_tf, "EUR", _date(2025, 2, 27), _date(2022, 12, 31), ref_assets=70e9, ref_ni=7e9
                )[:3],
                (False, False, 0.0),
            )

            # - EW FY2022 pattern: unchanged FY2024 comparative (250M) reprinted in FY2025 10-K MUST NOT inflate materiality to 15%!
            has_ev_22, is_mat_22, cap_22, _ = _assess_post_filing_disc_ops(
                cf["facts"]["us-gaap"], "USD", _date(2025, 2, 28), _date(2022, 12, 31), ref_assets=2.5e9, ref_ni=1e9
            )
            self.assertTrue(has_ev_22)
            self.assertFalse(is_mat_22)
            self.assertEqual(cap_22, 0.05)

            # End-to-end verification: COMPCO FY2024 (-4%) AND FY2025 (-12%) MUST BOTH FAIL!
            rep_comp = verify_coverage.verify_single_company(
                "COMPCO",
                cdir,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by_comp = {c.id: c for c in rep_comp.checks}
            self.assertEqual(by_comp["HIST.IS.REVENUE.FY2024A"].severity, Severity.FAIL)
            self.assertEqual(by_comp["HIST.IS.REVENUE.FY2025A"].severity, Severity.FAIL)

            # 2. SPGI-style newly recast post-10-K spin-off (did NOT exist <= 2026-02-25) STILL unlocks 15% WARN!
            cf_spgi = json.loads(json.dumps(cf))
            cf_spgi["facts"]["us-gaap"]["IncomeLossFromDiscontinuedOperationsNetOfTax"] = {
                "units": {
                    "USD": [
                        # Newly recast 9M 2025 comparative (246M vs 200M NI -> >= 5%) + Q3 2026 current period (-58M)
                        {"start": "2025-01-01", "end": "2025-09-30", "val": 24_600_000, "form": "10-Q", "fy": 2026, "fp": "Q3", "filed": "2026-10-28"},
                        {"start": "2026-07-01", "end": "2026-09-30", "val": -5_800_000, "form": "10-Q", "fy": 2026, "fp": "Q3", "filed": "2026-10-28"},
                    ]
                }
            }
            cf_spgi["facts"]["us-gaap"]["AssetsOfDisposalGroupIncludingDiscontinuedOperation"] = {
                "units": {
                    "USD": [
                        {"end": "2025-12-31", "val": 500_000_000, "form": "10-Q", "fy": 2026, "fp": "Q3", "filed": "2026-10-28"},
                    ]
                }
            }
            cf_path.write_text(json.dumps(cf_spgi), encoding="utf-8")
            rep_spgi = verify_coverage.verify_single_company(
                "COMPCO",
                cdir,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by_spgi = {c.id: c for c in rep_spgi.checks}
            self.assertEqual(by_spgi["HIST.IS.REVENUE.FY2025A"].severity, Severity.WARN)
            self.assertIn("<= 15% cap", by_spgi["HIST.IS.REVENUE.FY2025A"].message)

    def test_r3_round2_rogue_only_cik_rejected_verify_sec_live_cik_trust_and_empty_pruned_integrity(self) -> None:
        """Round 2 Blocking #2 + Important #1: Rogue-only wrong-CIK rejected; tampered CIK FAILS --verify-sec-live; --verify-sec-live resolves CIK from live EDGAR; empty/pruned local facts FAIL integrity."""
        from validators.sec_client import compare_companyfacts_integrity

        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            # 1. Rogue-only sec_companyfacts_9999999999.json on pinned-CIK issuer BLK (0002012383):
            #    MUST be rejected (ignored + WARN + GROUND_TRUTH_MISSING -> UNVERIFIED), NEVER adopted!
            cdir_blk = _create_synthetic_company(base, "BLK")
            (cdir_blk / "data" / "companyfacts.json").unlink()
            (cdir_blk / "data" / "submissions.json").unlink()
            rogue_only = {
                "cik": "0009999999",
                "entityName": "ROGUE SHELL",
                "facts": {
                    "us-gaap": {
                        "Revenues": {
                            "units": {
                                "USD": [
                                    {"start": "2025-01-01", "end": "2025-12-31", "val": 1_000_000_000, "form": "10-K", "fy": 2025, "filed": "2026-02-20"},
                                ]
                            }
                        }
                    }
                },
            }
            rogue_path = cdir_blk / "data" / "sec_companyfacts_9999999999.json"
            rogue_path.write_text(json.dumps(rogue_only), encoding="utf-8")

            sc_off = SecClient(base / "cache", offline=True)
            ignored_list: list[str] = []
            loaded_cf, _, _ = sc_off.load_companyfacts(
                "BLK",
                local_path=rogue_path,
                local_paths=[rogue_path],
                cik="0002012383",
                allowed_predecessor_ciks=("0001364742",),
                ignored_extra_files=ignored_list,
            )
            self.assertIsNone(loaded_cf)
            self.assertTrue(any("sec_companyfacts_9999999999.json" in x for x in ignored_list))

            rep_blk = verify_coverage.verify_single_company(
                "BLK",
                cdir_blk,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by_blk = {c.id: c for c in rep_blk.checks}
            self.assertEqual(rep_blk.status, "UNVERIFIED")
            self.assertEqual(by_blk["HIST.SEC.UNREGISTERED_EXTRA_COMPANYFACTS"].severity, Severity.WARN)
            self.assertIn("sec_companyfacts_9999999999.json", by_blk["HIST.SEC.UNREGISTERED_EXTRA_COMPANYFACTS"].message)
            self.assertEqual(by_blk["HIST.SEC.GROUND_TRUTH_MISSING"].severity, Severity.SKIP)

            # 2. --verify-sec-live resolves CIK strictly from live EDGAR company_tickers.json (ignoring spoofed local JSON CIK),
            #    AND a tampered "cik" inside local companyfacts.json MUST emit HIST.SEC.INTEGRITY = FAIL!
            cdir_sp = _create_synthetic_company(base, "SPOOFCIK")
            true_live_cf = json.loads((cdir_sp / "data" / "companyfacts.json").read_text(encoding="utf-8"))
            # Spoof BOTH local submissions.json and local companyfacts.json to wrong CIK 0000888888
            spoof_sub = json.loads((cdir_sp / "data" / "submissions.json").read_text(encoding="utf-8"))
            spoof_sub["cik"] = "0000888888"
            (cdir_sp / "data" / "submissions.json").write_text(json.dumps(spoof_sub), encoding="utf-8")
            spoof_cf = json.loads(json.dumps(true_live_cf))
            spoof_cf["cik"] = "0000888888"
            (cdir_sp / "data" / "companyfacts.json").write_text(json.dumps(spoof_cf), encoding="utf-8")

            sec_live = SecClient(base / "cache", offline=False)
            fetched_ciks: list[str] = []

            def _fake_fetch_live(cik_arg: str):
                fetched_ciks.append(cik_arg)
                return true_live_cf, f"https://data.sec.gov/api/xbrl/companyfacts/CIK{cik_arg}.json", None

            with (
                mock.patch.object(sec_live, "_load_ticker_cik_map", return_value=({"SPOOFCIK": "0000999999"}, None)),
                mock.patch.object(sec_live, "fetch_live_companyfacts", side_effect=_fake_fetch_live),
            ):
                rep_sp = verify_coverage.verify_single_company(
                    "SPOOFCIK",
                    cdir_sp,
                    pillars=["historical"],
                    sec_client=sec_live,
                    market_client=MarketClient(base / "cache", offline=True),
                    verify_sec_live=True,
                )
            # Live CIK resolved from company_tickers.json (0000999999), NOT spoofed local JSON (0000888888)!
            self.assertEqual(fetched_ciks, ["0000999999"])
            by_sp = {c.id: c for c in rep_sp.checks}
            self.assertEqual(rep_sp.status, "FAIL")
            self.assertEqual(by_sp["HIST.SEC.INTEGRITY"].severity, Severity.FAIL)
            self.assertIn("CIK mismatch", by_sp["HIST.SEC.INTEGRITY"].message)

            # 3. Important #1: compare_companyfacts_integrity() catches empty facts: {} and pruned core annual facts,
            #    while allowing genuinely newer live filings (filed > local_max_filed).
            empty_cf = {"cik": true_live_cf["cik"], "entityName": "EMPTY", "facts": {}}
            ok_empty, diffs_empty = compare_companyfacts_integrity(empty_cf, true_live_cf)
            self.assertFalse(ok_empty)
            self.assertTrue(any("empty" in d.lower() for d in diffs_empty))

            # Prune FY2024 Revenues (filed 2025-02-20 <= local_max_filed 2026-02-20) -> MUST FAIL!
            pruned_cf = json.loads(json.dumps(true_live_cf))
            pruned_cf["facts"]["us-gaap"]["Revenues"]["units"]["USD"] = [
                e for e in pruned_cf["facts"]["us-gaap"]["Revenues"]["units"]["USD"] if e.get("fy") != 2024
            ]
            ok_pruned, diffs_pruned = compare_companyfacts_integrity(pruned_cf, true_live_cf)
            self.assertFalse(ok_pruned)
            self.assertTrue(any("Missing historical annual fact" in d and "Revenues" in d for d in diffs_pruned))

            # Live EDGAR appending a genuinely newer FY2026 10-K (filed 2027-02-20 > local_max_filed 2026-02-20) -> PASS!
            newer_live = json.loads(json.dumps(true_live_cf))
            newer_live["facts"]["us-gaap"]["Revenues"]["units"]["USD"].append(
                {"start": "2026-01-01", "end": "2026-12-31", "val": 1_100_000_000, "form": "10-K", "fy": 2026, "filed": "2027-02-20"}
            )
            ok_newer, diffs_newer = compare_companyfacts_integrity(true_live_cf, newer_live)
            self.assertTrue(ok_newer, msg=diffs_newer)

    def test_r3_round2_nonsec_cont_ops_net_income_cannot_fallback_to_total_ni_and_eps_field_source(self) -> None:
        """Round 2 Important #2 + Minor #2: Non-SEC continuing-ops NI +125% error vs cont-ops NI (100) cannot bypass via total Net Income (200) -> MUST FAIL; derived EPS logs actual ni_field_used."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "CONTNI.PA")
            (cdir / "data" / "companyfacts.json").unlink()
            (cdir / "data" / "submissions.json").unlink()

            model_path = cdir / "models" / "CONTNI.PA_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_path)
            ws_is = wb["Income Statement"]
            ws_is["A1"] = "CONTNI SA — INCOME STATEMENT (CONTINUING OPERATIONS, EUR Millions)"
            ws_is["D4"] = 1000.0
            ws_is["D7"] = 250.0
            # Model Net Income = 225.0 (+125% vs yfinance continuing-ops NI=100, only +12.5% vs total NI=200!)
            ws_is["D8"] = 225.0
            # Model Diluted EPS = 1.00 (matches derived 100M / 100M shares using fallback field "Net Income Continuous Operations")
            ws_is["D9"] = 1.00
            wb.save(model_path)

            yf_payload = {
                "symbol": "CONTNI.PA",
                "currency": "EUR",
                "income_stmt": {
                    "2025-12-31": {
                        "Total Revenue": 1000e6,
                        "Operating Income": 250e6,
                        "Net Income": 200e6,
                        "Net Income Continuous Operations": 100e6,
                        "Net Income Discontinuous Operations": 100e6,
                        "Diluted EPS": 2.00,
                        "Diluted Average Shares": 100e6,
                    }
                },
                "balance_sheet": {
                    "2025-12-31": {
                        "Total Assets": 2500e6,
                        "Total Liabilities Net Minority Interest": 900e6,
                        "Stockholders Equity": 1600e6,
                        "Cash And Cash Equivalents": 400e6,
                    }
                },
                "cashflow": {
                    "2025-12-31": {
                        "Operating Cash Flow": 300e6,
                        "Capital Expenditure": -50e6,
                    }
                },
            }
            mkt = MarketClient(base / "cache", offline=True)
            with mock.patch.object(mkt, "get_annual_financials", return_value=yf_payload):
                rep = verify_coverage.verify_single_company(
                    "CONTNI.PA",
                    cdir,
                    pillars=["historical"],
                    sec_client=SecClient(base / "cache", offline=True),
                    market_client=mkt,
                )
            by_id = {c.id: c for c in rep.checks}
            # Important #2: Continuing-ops Net Income (+125% vs 100) MUST FAIL (no fallback to total NI=200 -> 12.5% WARN!)
            ni_chk = by_id["HIST.NONSEC.IS.NET_INCOME.FY2025"]
            self.assertEqual(ni_chk.severity, Severity.FAIL)
            self.assertAlmostEqual(ni_chk.expected, 100.0, places=2)
            self.assertIn("yfinance continuing-ops Net Income already used as ground truth", ni_chk.message)
            # Minor #2: Derived EPS source string records actual fallback field 'Net Income Continuous Operations'
            eps_chk = by_id["HIST.NONSEC.IS.DILUTED_EPS.FY2025"]
            self.assertEqual(eps_chk.severity, Severity.PASS)
            self.assertIn("Net Income Continuous Operations / Diluted Average Shares", eps_chk.sources["ground_truth"])

    # ------------------------------------------------------------------
    # Re-Review 4 Final Hardening Regression Tests (Items 1–3)
    # ------------------------------------------------------------------

    def test_r4_item1_nonsec_cont_ops_recon_excuse_restricted_to_adjusted_and_net_revenue(self) -> None:
        """Re-Review 4 Item 1: Non-SEC continuing-ops NI (x2 / x0.5) CANNOT use sibling recon row to WARN (MUST FAIL); Adyen Net Revenue + IFRS recon still WARNs."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "NSKFF")
            (cdir / "data" / "companyfacts.json").unlink()
            (cdir / "data" / "submissions.json").unlink()

            model_path = cdir / "models" / "NSKFF_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(model_path)
            ws_is = wb["Income Statement"]
            ws_is["A1"] = "KONGSBERG — INCOME STATEMENT (CONTINUING OPERATIONS, NOK Millions)"
            ws_is["C4"], ws_is["D4"] = 24648.0, 31562.0
            ws_is["C7"], ws_is["D7"] = 3212.0, 4697.0
            # Sibling Net Income (EAT) matches yfinance (4173.0), while primary Net Income Attributable to Parent is mutated x2 / x0.5!
            ws_is["A8"] = "Net Income (EAT — Continuing Operations)"
            ws_is["C8"], ws_is["D8"] = 2624.0, 4173.0
            ws_is["A12"] = "Net Income Attributable to Parent (Continuing Ops)"
            ws_is["B12"], ws_is["C12"], ws_is["D12"], ws_is["E12"] = 2000.0, 2624.0, 4173.0 * 2.0, 4500.0
            ws_is["C9"], ws_is["D9"] = 2.98, 4.7444
            wb.save(model_path)

            yf_kog = {
                "symbol": "KOG.OL",
                "currency": "NOK",
                "income_stmt": {
                    "2024-12-31": {
                        "Total Revenue": 24648e6,
                        "Operating Income": 3212e6,
                        "Net Income": 5126e6,
                        "Net Income From Continuing Operation Net Minority Interest": 2624e6,
                        "Net Income Discontinuous Operations": 2502e6,
                        "Diluted EPS": 5.82,
                        "Diluted Average Shares": 879.53e6,
                    },
                    "2025-12-31": {
                        "Total Revenue": 31562e6,
                        "Operating Income": 4697e6,
                        "Net Income": 7953e6,
                        "Net Income From Continuing Operation Net Minority Interest": 4173e6,
                        "Net Income Discontinuous Operations": 3780e6,
                        "Diluted EPS": 9.04,
                        "Diluted Average Shares": 879.56e6,
                    },
                },
                "balance_sheet": {
                    "2024-12-31": {"Total Assets": 2200e6, "Total Liabilities Net Minority Interest": 850e6, "Stockholders Equity": 1350e6, "Cash And Cash Equivalents": 350e6},
                    "2025-12-31": {"Total Assets": 2500e6, "Total Liabilities Net Minority Interest": 900e6, "Stockholders Equity": 1600e6, "Cash And Cash Equivalents": 400e6},
                },
                "cashflow": {
                    "2024-12-31": {"Operating Cash Flow": 250e6, "Capital Expenditure": -45e6},
                    "2025-12-31": {"Operating Cash Flow": 300e6, "Capital Expenditure": -50e6},
                },
            }
            mkt = MarketClient(base / "cache", offline=True)

            # 1. Double (x2) Net Income Attributable to Parent -> MUST FAIL (sibling EAT match cannot excuse continuing-ops NI!)
            with mock.patch.object(mkt, "get_annual_financials", return_value=yf_kog):
                rep_x2 = verify_coverage.verify_single_company(
                    "NSKFF",
                    cdir,
                    pillars=["historical"],
                    sec_client=SecClient(base / "cache", offline=True),
                    market_client=mkt,
                )
            by_x2 = {c.id: c for c in rep_x2.checks}
            self.assertEqual(rep_x2.status, "FAIL")
            self.assertEqual(by_x2["HIST.NONSEC.IS.NET_INCOME.FY2025"].severity, Severity.FAIL)

            # 2. Halve (x0.5) Net Income Attributable to Parent -> MUST ALSO FAIL!
            wb = openpyxl.load_workbook(model_path)
            wb["Income Statement"]["D12"] = 4173.0 * 0.5
            wb.save(model_path)
            with mock.patch.object(mkt, "get_annual_financials", return_value=yf_kog):
                rep_half = verify_coverage.verify_single_company(
                    "NSKFF",
                    cdir,
                    pillars=["historical"],
                    sec_client=SecClient(base / "cache", offline=True),
                    market_client=mkt,
                )
            by_half = {c.id: c for c in rep_half.checks}
            self.assertEqual(rep_half.status, "FAIL")
            self.assertEqual(by_half["HIST.NONSEC.IS.NET_INCOME.FY2025"].severity, Severity.FAIL)

            # 3. Adyen-style Net Revenue reconciled by 'Non-Interest Revenue (IFRS)' STILL downgrades cleanly to WARN!
            cdir_ady = _create_synthetic_company(base, "ADYEN.AS")
            (cdir_ady / "data" / "companyfacts.json").unlink()
            (cdir_ady / "data" / "submissions.json").unlink()
            ady_model = cdir_ady / "models" / "ADYEN.AS_Financial_Model_2026-11-28.xlsx"
            wb_ady = openpyxl.load_workbook(ady_model)
            wb_ady["Income Statement"]["A4"] = "NET REVENUE"
            wb_ady["Income Statement"]["C4"], wb_ady["Income Statement"]["D4"] = 750.0, 820.0
            wb_ady["Income Statement"]["A12"] = "Non-Interest Revenue (IFRS)"
            wb_ady["Income Statement"]["C12"], wb_ady["Income Statement"]["D12"] = 900.0, 1000.0
            wb_ady.save(ady_model)
            yf_ady = {
                "symbol": "ADYEN.AS",
                "currency": "EUR",
                "income_stmt": {
                    "2024-12-31": {"Total Revenue": 900e6, "Operating Income": 225e6, "Net Income": 170e6, "Diluted EPS": 1.70},
                    "2025-12-31": {"Total Revenue": 1000e6, "Operating Income": 250e6, "Net Income": 200e6, "Diluted EPS": 2.00},
                },
                "balance_sheet": {
                    "2024-12-31": {"Total Assets": 2200e6, "Total Liabilities Net Minority Interest": 850e6, "Stockholders Equity": 1350e6, "Cash And Cash Equivalents": 350e6},
                    "2025-12-31": {"Total Assets": 2500e6, "Total Liabilities Net Minority Interest": 900e6, "Stockholders Equity": 1600e6, "Cash And Cash Equivalents": 400e6},
                },
                "cashflow": {
                    "2024-12-31": {"Operating Cash Flow": 250e6, "Capital Expenditure": -45e6},
                    "2025-12-31": {"Operating Cash Flow": 300e6, "Capital Expenditure": -50e6},
                },
            }
            with mock.patch.object(mkt, "get_annual_financials", return_value=yf_ady):
                rep_ady = verify_coverage.verify_single_company(
                    "ADYEN.AS",
                    cdir_ady,
                    pillars=["historical"],
                    sec_client=SecClient(base / "cache", offline=True),
                    market_client=mkt,
                )
            by_ady = {c.id: c for c in rep_ady.checks}
            self.assertEqual(rep_ady.counts["fail"], 0)
            self.assertEqual(by_ady["HIST.NONSEC.IS.REVENUE.FY2025"].severity, Severity.WARN)
            self.assertIn("Non-Interest Revenue (IFRS)", by_ady["HIST.NONSEC.IS.REVENUE.FY2025"].message)

    def test_r4_r2_blocking1_adjusted_cont_ops_and_nonsec_statutory_label_parity(self) -> None:
        """Re-Review 4 Round 2 Blocking #1: ADJUSTED banner on continuing-ops IS MUST FAIL on +100% NI; non-cont-ops adjusted sheet requires explicit statutory/IFRS sibling label."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            mkt = MarketClient(base / "cache", offline=True)

            # 1. NSKFF with "ADJUSTED" added to continuing-ops sheet banner -> +100% corrupted NI MUST STILL FAIL!
            cdir_nsk = _create_synthetic_company(base, "NSKFF")
            (cdir_nsk / "data" / "companyfacts.json").unlink()
            (cdir_nsk / "data" / "submissions.json").unlink()
            nsk_model = cdir_nsk / "models" / "NSKFF_Financial_Model_2026-11-28.xlsx"
            wb_nsk = openpyxl.load_workbook(nsk_model)
            ws_nsk = wb_nsk["Income Statement"]
            ws_nsk["A1"] = "KONGSBERG — ADJUSTED INCOME STATEMENT (CONTINUING OPERATIONS, NOK Millions)"
            ws_nsk["C4"], ws_nsk["D4"] = 24648.0, 31562.0
            ws_nsk["C7"], ws_nsk["D7"] = 3212.0, 4697.0
            ws_nsk["A8"] = "Net Income (EAT — Continuing Operations)"
            ws_nsk["C8"], ws_nsk["D8"] = 2624.0, 4173.0
            ws_nsk["A12"] = "Net Income Attributable to Parent (Continuing Ops)"
            ws_nsk["B12"], ws_nsk["C12"], ws_nsk["D12"], ws_nsk["E12"] = 2000.0, 2624.0, 8346.0, 4500.0
            ws_nsk["C9"], ws_nsk["D9"] = 2.98, 4.7444
            wb_nsk.save(nsk_model)

            yf_kog = {
                "symbol": "KOG.OL",
                "currency": "NOK",
                "income_stmt": {
                    "2024-12-31": {
                        "Total Revenue": 24648e6,
                        "Operating Income": 3212e6,
                        "Net Income": 5126e6,
                        "Net Income From Continuing Operation Net Minority Interest": 2624e6,
                        "Net Income Discontinuous Operations": 2502e6,
                        "Diluted EPS": 5.82,
                        "Diluted Average Shares": 879.53e6,
                    },
                    "2025-12-31": {
                        "Total Revenue": 31562e6,
                        "Operating Income": 4697e6,
                        "Net Income": 7953e6,
                        "Net Income From Continuing Operation Net Minority Interest": 4173e6,
                        "Net Income Discontinuous Operations": 3780e6,
                        "Diluted EPS": 9.04,
                        "Diluted Average Shares": 879.56e6,
                    },
                },
                "balance_sheet": {
                    "2024-12-31": {"Total Assets": 2200e6, "Total Liabilities Net Minority Interest": 850e6, "Stockholders Equity": 1350e6, "Cash And Cash Equivalents": 350e6},
                    "2025-12-31": {"Total Assets": 2500e6, "Total Liabilities Net Minority Interest": 900e6, "Stockholders Equity": 1600e6, "Cash And Cash Equivalents": 400e6},
                },
                "cashflow": {
                    "2024-12-31": {"Operating Cash Flow": 250e6, "Capital Expenditure": -45e6},
                    "2025-12-31": {"Operating Cash Flow": 300e6, "Capital Expenditure": -50e6},
                },
            }
            with mock.patch.object(mkt, "get_annual_financials", return_value=yf_kog):
                rep_nsk = verify_coverage.verify_single_company(
                    "NSKFF",
                    cdir_nsk,
                    pillars=["historical"],
                    sec_client=SecClient(base / "cache", offline=True),
                    market_client=mkt,
                )
            by_nsk = {c.id: c for c in rep_nsk.checks}
            self.assertEqual(rep_nsk.status, "FAIL")
            self.assertEqual(by_nsk["HIST.NONSEC.IS.NET_INCOME.FY2025"].severity, Severity.FAIL)

            # Even if the continuing-ops sibling explicitly says IFRS, (is_adj and not is_cont) STILL blocks bypass!
            wb_nsk = openpyxl.load_workbook(nsk_model)
            wb_nsk["Income Statement"]["A8"] = "Consolidated IFRS Net Income (Continuing Operations)"
            wb_nsk.save(nsk_model)
            with mock.patch.object(mkt, "get_annual_financials", return_value=yf_kog):
                rep_nsk_ifrs = verify_coverage.verify_single_company(
                    "NSKFF",
                    cdir_nsk,
                    pillars=["historical"],
                    sec_client=SecClient(base / "cache", offline=True),
                    market_client=mkt,
                )
            by_nsk_ifrs = {c.id: c for c in rep_nsk_ifrs.checks}
            self.assertEqual(rep_nsk_ifrs.status, "FAIL")
            self.assertEqual(by_nsk_ifrs["HIST.NONSEC.IS.NET_INCOME.FY2025"].severity, Severity.FAIL)

            # 2. Non-continuing-ops model with sheet_adjusted_basis=True (SAF.PA-style):
            #    (a) Unlabeled 'Net Income (EAT)' sibling (missing _STATUTORY_LABEL_RE) CANNOT excuse +100% corruption -> FAIL!
            cdir_saf = _create_synthetic_company(base, "SAF.PA")
            (cdir_saf / "data" / "companyfacts.json").unlink()
            (cdir_saf / "data" / "submissions.json").unlink()
            saf_model = cdir_saf / "models" / "SAF.PA_Financial_Model_2026-11-28.xlsx"
            wb_saf = openpyxl.load_workbook(saf_model)
            ws_saf = wb_saf["Income Statement"]
            ws_saf["A1"] = "SAFRAN — ADJUSTED INCOME STATEMENT (EUR Millions)"
            ws_saf["C4"], ws_saf["D4"] = 27317.0, 31300.0
            ws_saf["C7"], ws_saf["D7"] = 4119.0, 4900.0
            ws_saf["A8"] = "Net Income (EAT)"
            ws_saf["C8"], ws_saf["D8"] = 2500.0, 3000.0
            ws_saf["A12"] = "Net Income Attributable to Parent"
            ws_saf["B12"], ws_saf["C12"], ws_saf["D12"], ws_saf["E12"] = 2000.0, 2500.0, 6000.0, 6500.0
            ws_saf["C9"], ws_saf["D9"] = 6.0, 7.2
            wb_saf.save(saf_model)

            yf_saf = {
                "symbol": "SAF.PA",
                "currency": "EUR",
                "income_stmt": {
                    "2024-12-31": {"Total Revenue": 27317e6, "Operating Income": 4119e6, "Net Income": 2500e6, "Diluted EPS": 6.0},
                    "2025-12-31": {"Total Revenue": 31300e6, "Operating Income": 4900e6, "Net Income": 3000e6, "Diluted EPS": 7.2},
                },
                "balance_sheet": {
                    "2024-12-31": {"Total Assets": 2200e6, "Total Liabilities Net Minority Interest": 850e6, "Stockholders Equity": 1350e6, "Cash And Cash Equivalents": 350e6},
                    "2025-12-31": {"Total Assets": 2500e6, "Total Liabilities Net Minority Interest": 900e6, "Stockholders Equity": 1600e6, "Cash And Cash Equivalents": 400e6},
                },
                "cashflow": {
                    "2024-12-31": {"Operating Cash Flow": 250e6, "Capital Expenditure": -45e6},
                    "2025-12-31": {"Operating Cash Flow": 300e6, "Capital Expenditure": -50e6},
                },
            }
            with mock.patch.object(mkt, "get_annual_financials", return_value=yf_saf):
                rep_saf_unlabeled = verify_coverage.verify_single_company(
                    "SAF.PA",
                    cdir_saf,
                    pillars=["historical"],
                    sec_client=SecClient(base / "cache", offline=True),
                    market_client=mkt,
                )
            by_saf_unlabeled = {c.id: c for c in rep_saf_unlabeled.checks}
            self.assertEqual(rep_saf_unlabeled.status, "FAIL")
            self.assertEqual(by_saf_unlabeled["HIST.NONSEC.IS.NET_INCOME.FY2025"].severity, Severity.FAIL)

            #    (b) Explicit 'Consolidated IFRS Net Income' sibling (SAF.PA-style) reconciles cleanly -> WARN (0 FAILs)!
            wb_saf = openpyxl.load_workbook(saf_model)
            wb_saf["Income Statement"]["A8"] = "Consolidated IFRS Net Income"
            wb_saf.save(saf_model)
            with mock.patch.object(mkt, "get_annual_financials", return_value=yf_saf):
                rep_saf_ifrs = verify_coverage.verify_single_company(
                    "SAF.PA",
                    cdir_saf,
                    pillars=["historical"],
                    sec_client=SecClient(base / "cache", offline=True),
                    market_client=mkt,
                )
            by_saf_ifrs = {c.id: c for c in rep_saf_ifrs.checks}
            self.assertEqual(rep_saf_ifrs.counts["fail"], 0, msg=[c.to_dict() for c in rep_saf_ifrs.checks if c.severity == Severity.FAIL])
            self.assertEqual(by_saf_ifrs["HIST.NONSEC.IS.NET_INCOME.FY2025"].severity, Severity.WARN)
            self.assertIn("Consolidated IFRS Net Income", by_saf_ifrs["HIST.NONSEC.IS.NET_INCOME.FY2025"].message)

    def test_r4_item2_nonsec_continuing_ops_5pct_cap(self) -> None:
        """Re-Review 4 Item 2: Non-SEC continuing-ops Revenue & Operating Income -13% (and -7%) FAIL (>5% cap), while -3% (<=5%) WARNs."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "NSKFF")
            (cdir / "data" / "companyfacts.json").unlink()
            (cdir / "data" / "submissions.json").unlink()

            model_path = cdir / "models" / "NSKFF_Financial_Model_2026-11-28.xlsx"
            yf_kog = {
                "symbol": "KOG.OL",
                "currency": "NOK",
                "income_stmt": {
                    "2024-12-31": {
                        "Total Revenue": 24648e6,
                        "Operating Income": 3212e6,
                        "Net Income": 5126e6,
                        "Net Income From Continuing Operation Net Minority Interest": 2624e6,
                        "Net Income Discontinuous Operations": 2502e6,
                        "Diluted EPS": 5.82,
                        "Diluted Average Shares": 879.53e6,
                    },
                    "2025-12-31": {
                        "Total Revenue": 31562e6,
                        "Operating Income": 4697e6,
                        "Net Income": 7953e6,
                        "Net Income From Continuing Operation Net Minority Interest": 4173e6,
                        "Net Income Discontinuous Operations": 3780e6,
                        "Diluted EPS": 9.04,
                        "Diluted Average Shares": 879.56e6,
                    },
                },
                "balance_sheet": {
                    "2024-12-31": {"Total Assets": 2200e6, "Total Liabilities Net Minority Interest": 850e6, "Stockholders Equity": 1350e6, "Cash And Cash Equivalents": 350e6},
                    "2025-12-31": {"Total Assets": 2500e6, "Total Liabilities Net Minority Interest": 900e6, "Stockholders Equity": 1600e6, "Cash And Cash Equivalents": 400e6},
                },
                "cashflow": {
                    "2024-12-31": {"Operating Cash Flow": 250e6, "Capital Expenditure": -45e6},
                    "2025-12-31": {"Operating Cash Flow": 300e6, "Capital Expenditure": -50e6},
                },
            }
            mkt = MarketClient(base / "cache", offline=True)

            # 1. -13% on Revenue & Operating Income -> BOTH FAIL (>5% cap)
            wb = openpyxl.load_workbook(model_path)
            ws_is = wb["Income Statement"]
            ws_is["A1"] = "KONGSBERG — INCOME STATEMENT (CONTINUING OPERATIONS, NOK Millions)"
            ws_is["C4"], ws_is["D4"] = 24648.0, 31562.0 * 0.87  # -13%
            ws_is["C7"], ws_is["D7"] = 3212.0, 4697.0 * 0.87    # -13%
            ws_is["C8"], ws_is["D8"] = 2624.0, 4173.0
            ws_is["C9"], ws_is["D9"] = 2.98, 4.7444
            wb.save(model_path)

            with mock.patch.object(mkt, "get_annual_financials", return_value=yf_kog):
                rep_13 = verify_coverage.verify_single_company(
                    "NSKFF",
                    cdir,
                    pillars=["historical"],
                    sec_client=SecClient(base / "cache", offline=True),
                    market_client=mkt,
                )
            by_13 = {c.id: c for c in rep_13.checks}
            self.assertEqual(rep_13.status, "FAIL")
            self.assertEqual(by_13["HIST.NONSEC.IS.REVENUE.FY2025"].severity, Severity.FAIL)
            self.assertIn("5% non-SEC continuing-ops cap", by_13["HIST.NONSEC.IS.REVENUE.FY2025"].message)
            self.assertEqual(by_13["HIST.NONSEC.IS.OPERATING_INCOME.FY2025"].severity, Severity.FAIL)
            self.assertIn("5% non-SEC continuing-ops cap", by_13["HIST.NONSEC.IS.OPERATING_INCOME.FY2025"].message)

            # 2. -7% (>5% and <=10%) on Revenue & Operating Income -> ALSO FAIL!
            wb = openpyxl.load_workbook(model_path)
            wb["Income Statement"]["D4"] = 31562.0 * 0.93  # -7%
            wb["Income Statement"]["D7"] = 4697.0 * 0.93   # -7%
            wb.save(model_path)
            with mock.patch.object(mkt, "get_annual_financials", return_value=yf_kog):
                rep_7 = verify_coverage.verify_single_company(
                    "NSKFF",
                    cdir,
                    pillars=["historical"],
                    sec_client=SecClient(base / "cache", offline=True),
                    market_client=mkt,
                )
            by_7 = {c.id: c for c in rep_7.checks}
            self.assertEqual(rep_7.status, "FAIL")
            self.assertEqual(by_7["HIST.NONSEC.IS.REVENUE.FY2025"].severity, Severity.FAIL)
            self.assertEqual(by_7["HIST.NONSEC.IS.OPERATING_INCOME.FY2025"].severity, Severity.FAIL)

            # 3. -3% (<=5%) on Revenue & Operating Income -> WARN (0 FAILs)
            wb = openpyxl.load_workbook(model_path)
            wb["Income Statement"]["D4"] = 31562.0 * 0.97  # -3%
            wb["Income Statement"]["D7"] = 4697.0 * 0.97   # -3%
            wb.save(model_path)
            with mock.patch.object(mkt, "get_annual_financials", return_value=yf_kog):
                rep_3 = verify_coverage.verify_single_company(
                    "NSKFF",
                    cdir,
                    pillars=["historical"],
                    sec_client=SecClient(base / "cache", offline=True),
                    market_client=mkt,
                )
            by_3 = {c.id: c for c in rep_3.checks}
            self.assertEqual(rep_3.counts["fail"], 0)
            self.assertEqual(by_3["HIST.NONSEC.IS.REVENUE.FY2025"].severity, Severity.WARN)
            self.assertEqual(by_3["HIST.NONSEC.IS.OPERATING_INCOME.FY2025"].severity, Severity.WARN)

    def test_r4_item3_verify_sec_live_default_online_flags_cache_and_missing_ua(self) -> None:
        """Re-Review 4 Item 3: Online default enables verify_sec_live=True; unset SEC_EDGAR_USER_AGENT -> UNVERIFIED (exit 2); --no-verify-sec-live skips live check; external cache respected without trusting local data/."""
        import os

        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "MSFT")
            local_cf = json.loads((cdir / "data" / "companyfacts.json").read_text(encoding="utf-8"))
            local_cf["cik"] = 789019  # Match pinned MSFT CIK (0000789019)
            (cdir / "data" / "companyfacts.json").write_text(json.dumps(local_cf), encoding="utf-8")
            (cdir / "data" / "submissions.json").write_text(
                json.dumps({"cik": "0000789019", "fiscalYearEnd": "1231"}), encoding="utf-8"
            )

            clean_env = {k: v for k, v in os.environ.items() if k != "SEC_EDGAR_USER_AGENT"}

            # 1. Default online CLI WITHOUT SEC_EDGAR_USER_AGENT on a clean cache -> verify_sec_live=True -> UNVERIFIED (exit 2), NOT PASS!
            proc_no_ua = subprocess.run(
                [
                    sys.executable,
                    str(SCRIPTS_DIR / "verify_coverage.py"),
                    "--ticker",
                    "MSFT",
                    "--company-dir",
                    str(cdir),
                    "--cache-dir",
                    str(base / "clean_cache"),
                    "--pillars",
                    "historical",
                    "--json",
                ],
                capture_output=True,
                text=True,
                env=clean_env,
                check=False,
            )
            self.assertEqual(proc_no_ua.returncode, 2, msg=proc_no_ua.stdout + proc_no_ua.stderr)
            payload_no_ua = json.loads(proc_no_ua.stdout)
            self.assertEqual(payload_no_ua["mode"]["offline"], False)
            self.assertEqual(payload_no_ua["mode"]["verify_sec_live"], True)
            self.assertEqual(payload_no_ua["status"], "UNVERIFIED")
            by_no_ua = {c["id"]: c for c in payload_no_ua["companies"][0]["checks"]}
            self.assertEqual(by_no_ua["HIST.SEC.INTEGRITY"]["severity"], "SKIP")
            self.assertIn("SEC_EDGAR_USER_AGENT", by_no_ua["HIST.SEC.INTEGRITY"]["message"])

            # 2. Online CLI with --no-verify-sec-live skips live SEC check and PASSes using local committed SEC file
            proc_opt_out = subprocess.run(
                [
                    sys.executable,
                    str(SCRIPTS_DIR / "verify_coverage.py"),
                    "--ticker",
                    "MSFT",
                    "--company-dir",
                    str(cdir),
                    "--cache-dir",
                    str(base / "clean_cache"),
                    "--pillars",
                    "historical",
                    "--no-verify-sec-live",
                    "--json",
                ],
                capture_output=True,
                text=True,
                env=clean_env,
                check=False,
            )
            self.assertEqual(proc_opt_out.returncode, 0, msg=proc_opt_out.stdout + proc_opt_out.stderr)
            payload_opt_out = json.loads(proc_opt_out.stdout)
            self.assertEqual(payload_opt_out["mode"]["verify_sec_live"], False)
            self.assertEqual(payload_opt_out["status"], "PASS")

            # 3. CLI rejects --verify-sec-live --offline AND --verify-sec-live --no-verify-sec-live (both exit 2)
            for bad_flags in (["--offline", "--verify-sec-live"], ["--verify-sec-live", "--no-verify-sec-live"]):
                proc_bad = subprocess.run(
                    [
                        sys.executable,
                        str(SCRIPTS_DIR / "verify_coverage.py"),
                        "--ticker",
                        "MSFT",
                        "--company-dir",
                        str(cdir),
                        *bad_flags,
                    ],
                    capture_output=True,
                    text=True,
                    env=clean_env,
                    check=False,
                )
                self.assertEqual(proc_bad.returncode, 2, msg=f"Expected exit 2 for {bad_flags}")

            # 4. External cache in SecClient.fetch_live_companyfacts():
            #    When external cache holds true EDGAR facts and local data/companyfacts.json is tampered,
            #    default online verify_single_company() (verify_sec_live=None -> True) catches tampering (FAIL)
            #    using the external cache without HTTP, while refresh_cache=True bypasses the external cache!
            ext_cache_dir = base / "ext_cache"
            ext_sec_file = ext_cache_dir / "sec" / "CIK0000789019_companyfacts.json"
            ext_sec_file.parent.mkdir(parents=True, exist_ok=True)
            ext_sec_file.write_text(json.dumps(local_cf), encoding="utf-8")
            (ext_cache_dir / "sec" / "company_tickers.json").write_text(
                json.dumps({"0": {"cik_str": 789019, "ticker": "MSFT", "title": "MICROSOFT CORP"}}),
                encoding="utf-8",
            )

            # Tamper BOTH model (+5%) AND local committed companyfacts.json (+5%)
            wb = openpyxl.load_workbook(cdir / "models" / "MSFT_Financial_Model_2026-11-28.xlsx")
            wb["Income Statement"]["D4"] = 1050.0
            wb.save(cdir / "models" / "MSFT_Financial_Model_2026-11-28.xlsx")
            tampered_cf = json.loads(json.dumps(local_cf))
            tampered_cf["facts"]["us-gaap"]["Revenues"]["units"]["USD"][2]["val"] = 1_050_000_000
            (cdir / "data" / "companyfacts.json").write_text(json.dumps(tampered_cf), encoding="utf-8")

            def _forbid_http(*args: Any, **kwargs: Any) -> Any:
                raise AssertionError("Should read external cache, not hit HTTP when not refresh_cache!")

            sec_online_cached = SecClient(ext_cache_dir, offline=False, refresh_cache=False)
            with mock.patch("requests.get", side_effect=_forbid_http):
                rep_cached_fail = verify_coverage.verify_single_company(
                    "MSFT",
                    cdir,
                    pillars=["historical"],
                    sec_client=sec_online_cached,
                    market_client=MarketClient(ext_cache_dir, offline=True),
                )
            by_cf = {c.id: c for c in rep_cached_fail.checks}
            self.assertEqual(rep_cached_fail.status, "FAIL")
            self.assertEqual(by_cf["HIST.SEC.INTEGRITY"].severity, Severity.FAIL)
            self.assertEqual(by_cf["HIST.IS.REVENUE.FY2025A"].severity, Severity.FAIL)
            self.assertTrue(sec_online_cached.cache_used)

            # With refresh_cache=True, fetch_live_companyfacts bypasses external cache and calls _fetch_json!
            sec_refresh = SecClient(ext_cache_dir, offline=False, refresh_cache=True)
            with mock.patch.object(sec_refresh, "_fetch_json", return_value=(local_cf, None)) as m_fetch:
                fetched, src, err = sec_refresh.fetch_live_companyfacts("0000789019")
            self.assertIsNone(err)
            self.assertIsNotNone(fetched)
            self.assertEqual(m_fetch.call_count, 1)
            self.assertNotIn("cached:", src)

            # Cached payload missing "cik" MUST be rejected (falls back to _fetch_json rather than trusting cache)
            no_cik_cf = {k: v for k, v in local_cf.items() if k != "cik"}
            ext_sec_file.write_text(json.dumps(no_cik_cf), encoding="utf-8")
            sec_no_cik = SecClient(ext_cache_dir, offline=False, refresh_cache=False)
            with mock.patch.object(sec_no_cik, "_fetch_json", return_value=(local_cf, None)) as m_fetch_no_cik:
                fetched2, src2, err2 = sec_no_cik.fetch_live_companyfacts("0000789019")
            self.assertIsNone(err2)
            self.assertIsNotNone(fetched2)
            self.assertEqual(m_fetch_no_cik.call_count, 1)
            self.assertNotIn("cached:", src2)
            self.assertFalse(sec_no_cik.cache_used)


class TestIssuerRegistryInvariants(unittest.TestCase):
    """Table-driven invariants across all ISSUER_REGISTRY entries and FX/ADR parity edge cases."""

    VALID_FX_MODES = {"USD_PER_CCY", "CCY_PER_USD", "CROSS_RATE"}

    def test_every_registry_key_resolves_case_insensitively(self) -> None:
        """Every ISSUER_REGISTRY key (including mixed-case keys like BNRGn, BETSb.ST, MAERSKa.CO, MBGn) must resolve."""
        self.assertEqual(
            len(_REGISTRY_BY_UPPER),
            len(ISSUER_REGISTRY),
            msg="Case-insensitive duplicate ticker keys detected in ISSUER_REGISTRY",
        )
        for key, expected in ISSUER_REGISTRY.items():
            for variant in (key, key.upper(), key.lower()):
                resolved = get_issuer_info(variant)
                self.assertEqual(
                    resolved,
                    expected,
                    msg=f"get_issuer_info({variant!r}) did not resolve to ISSUER_REGISTRY[{key!r}]",
                )
        # Explicitly verify the four mixed-case C-Tier entries never fall back to US SEC defaults
        for key, yf_prim in (
            ("BNRGn", "BNR.DE"),
            ("BETSb.ST", "BETS-B.ST"),
            ("MAERSKa.CO", "MAERSK-A.CO"),
            ("MBGn", "MBG.DE"),
        ):
            info = get_issuer_info(key)
            self.assertEqual(info.yf_primary, yf_prim)
            self.assertFalse(info.sec_filer)

    def test_registry_structural_and_fx_invariants(self) -> None:
        """Validate structural, FX quote mode, ADR parity FX, CIK, and pence metadata across all registry entries."""
        def _assert_fx_spec(ticker: str, field: str, pair: str | None, mode: str | None) -> None:
            self.assertEqual(
                pair is None,
                mode is None,
                msg=f"{ticker}: {field}_pair={pair!r} and {field}_quote_mode={mode!r} must both be set or both None",
            )
            if pair is None or mode is None:
                return
            self.assertIn(mode, self.VALID_FX_MODES, msg=f"{ticker}: invalid {field}_quote_mode={mode!r}")
            self.assertTrue(pair.endswith("=X"), msg=f"{ticker}: {field}_pair={pair!r} must end with '=X'")
            code = pair[:-2].upper()
            if mode == "USD_PER_CCY":
                self.assertTrue(
                    len(code) == 6 and code.endswith("USD") and code[:3] != "USD",
                    msg=f"{ticker}: USD_PER_CCY pair {pair!r} must have format <CCY>USD=X",
                )
            elif mode == "CCY_PER_USD":
                valid_3 = len(code) == 3 and code != "USD"
                valid_6 = len(code) == 6 and code.startswith("USD") and code[3:] != "USD"
                self.assertTrue(
                    valid_3 or valid_6,
                    msg=f"{ticker}: CCY_PER_USD pair {pair!r} cannot be a non-USD cross (use CROSS_RATE)",
                )
            elif mode == "CROSS_RATE":
                self.assertTrue(
                    len(code) == 6 and code[:3] != "USD" and code[3:] != "USD",
                    msg=f"{ticker}: CROSS_RATE pair {pair!r} must be a 6-letter non-USD cross <BASE><QUOTE>=X",
                )

        for key, info in ISSUER_REGISTRY.items():
            self.assertEqual(info.ticker, key, msg=f"Key {key!r} != info.ticker {info.ticker!r}")
            self.assertTrue(bool(info.yf_primary), msg=f"{key}: missing yf_primary")

            if info.yf_secondary is not None:
                self.assertNotEqual(
                    info.yf_secondary.upper(),
                    info.yf_primary.upper(),
                    msg=f"{key}: self-referential yf_primary == yf_secondary == {info.yf_primary!r}",
                )
                self.assertIsNotNone(info.secondary_currency, msg=f"{key}: yf_secondary requires secondary_currency")
                self.assertIsNotNone(info.adr_ratio, msg=f"{key}: yf_secondary requires explicit adr_ratio")
                self.assertGreater(info.adr_ratio or 0.0, 0.0, msg=f"{key}: adr_ratio must be positive")

            _assert_fx_spec(key, "fx", info.fx_pair, info.fx_quote_mode)
            _assert_fx_spec(key, "adr_fx", info.adr_fx_pair, info.adr_fx_quote_mode)

            # ADR parity FX pair must match the secondary/trading currency pair (not reporting currency!)
            if (
                info.yf_secondary
                and info.adr_ratio
                and info.secondary_currency
                and info.trading_currency.upper() != info.secondary_currency.upper()
            ):
                parity_pair = info.adr_fx_pair or info.fx_pair
                self.assertIsNotNone(parity_pair, msg=f"{key}: dual-currency ADR requires fx_pair or adr_fx_pair")
                ccys = {info.trading_currency.upper(), info.secondary_currency.upper()}
                non_usd = ccys - {"USD"}
                if len(non_usd) == 1:
                    req_ccy = next(iter(non_usd))
                    self.assertIn(
                        req_ccy,
                        (parity_pair or "").upper(),
                        msg=f"{key}: parity FX pair {parity_pair!r} does not cover currency {req_ccy!r}",
                    )

            if info.cik is not None:
                self.assertTrue(
                    len(info.cik) == 10 and info.cik.isdigit(),
                    msg=f"{key}: cik {info.cik!r} must be a 10-digit numeric string",
                )
            for pcik in info.predecessor_ciks:
                self.assertTrue(
                    len(pcik) == 10 and pcik.isdigit(),
                    msg=f"{key}: predecessor_cik {pcik!r} must be a 10-digit numeric string",
                )

            if info.yf_primary_pence:
                self.assertTrue(
                    info.yf_primary.upper().endswith(".L") and info.trading_currency.upper() == "GBP",
                    msg=f"{key}: yf_primary_pence=True requires .L listing and GBP trading_currency",
                )

    def test_baba_hkd_adr_parity_uses_adr_fx_pair_and_usd_primary_orientation(self) -> None:
        """BABA/BIDU report in CNY (fx_pair=CNY=X) but HKEX parity must use adr_fx_pair=HKD=X with USD->HKD orientation."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "BABA", current_price=86.44, target_price=118.0)
            model = extract_model(cdir / "models" / "BABA_Financial_Model_2026-11-28.xlsx")
            model.currency = "USD"
            model.current_price = 86.44
            # Repeated primary USD ADS row (provenance explicitly says BABA / USD) must not be compared against HKD 9988.HK
            model.secondary_price = 86.44
            model.secondary_price_label = "Current ADS Share Price (NYSE: BABA, USD)"
            model.fx_rate = 6.6742  # USD/CNY reporting FX
            model.risk_free_rate = 0.05

            val_md = extract_markdown_artifact(cdir / "reports" / "BABA_Valuation_Analysis_2026-11-28.md", "valuation_md")
            val_md.valuation_date = "2026-12-07"
            # $118.00 USD ADS * 7.832 HKD/USD / 8 ord-per-ADS = HK$115.522
            val_md.target_prices = [CurrencyAmount(118.0, "USD"), CurrencyAmount(115.52, "HKD")]

            mkt_client = MarketClient(base / "cache", offline=True)

            def _mock_fx(pair: str, dt: str) -> dict[str, Any]:
                rates = {"CNY=X": 6.6742, "HKD=X": 7.832}
                return {"pair": pair, "actual_date": dt, "rate": rates[pair]}

            with mock.patch.object(
                mkt_client,
                "get_close_on_date",
                side_effect=lambda sym, dt, **kw: {
                    "symbol": sym,
                    "actual_date": dt,
                    "close": 86.44 if sym == "BABA" else 84.00,
                    "high_52w": 120.0,
                    "low_52w": 65.0,
                    "splits_after_val": [],
                },
            ), mock.patch.object(
                mkt_client, "get_fx_rate", side_effect=_mock_fx
            ), mock.patch.object(
                mkt_client, "get_us_10y_yield", return_value={"actual_date": "2026-12-07", "yield_decimal": 0.05}
            ):
                checks, _ = run_market_pillar(get_issuer_info("BABA"), model, {"valuation_md": val_md}, mkt_client)
                by_id = {c.id: c for c in checks}
                self.assertNotIn("MKT.PRICE.SECONDARY", by_id)
                self.assertEqual(by_id["MKT.FX"].severity, Severity.PASS)
                self.assertEqual(by_id["MKT.ADR_PARITY"].severity, Severity.PASS, msg=by_id["MKT.ADR_PARITY"].message)
                self.assertIn("HKD=X", by_id["MKT.ADR_PARITY"].message)

                # Generic "Current ADS Share Price" label (no USD or BABA) must ALSO be suppressed as primary ADS repeat
                model.secondary_price = 86.44
                model.secondary_price_label = "Current ADS Share Price"
                checks_gen, _ = run_market_pillar(get_issuer_info("BABA"), model, {"valuation_md": val_md}, mkt_client)
                self.assertNotIn("MKT.PRICE.SECONDARY", {c.id for c in checks_gen})

                # A legitimate 1:1 numeric secondary quote explicitly labeled for 9988.HK / HKD MUST still be checked!
                model.secondary_price = 86.44
                model.secondary_price_label = "HKEX Ordinary Price (9988.HK, HKD)"
                checks_sec, _ = run_market_pillar(get_issuer_info("BABA"), model, {"valuation_md": val_md}, mkt_client)
                by_sec = {c.id: c for c in checks_sec}
                self.assertIn("MKT.PRICE.SECONDARY", by_sec)
                self.assertEqual(by_sec["MKT.PRICE.SECONDARY"].severity, Severity.FAIL)

                # If HKD target is wrong by ~15% (e.g. mistakenly using CNY=X -> ~HK$98.45), parity MUST FAIL
                model.secondary_price = None
                model.secondary_price_label = ""
                val_md.target_prices = [CurrencyAmount(118.0, "USD"), CurrencyAmount(98.45, "HKD")]
                checks_bad, _ = run_market_pillar(get_issuer_info("BABA"), model, {"valuation_md": val_md}, mkt_client)
                by_bad = {c.id: c for c in checks_bad}
                self.assertEqual(by_bad["MKT.ADR_PARITY"].severity, Severity.FAIL)

    def test_baba_consistency_hkd_mktcap_rejects_cny_and_uses_adr_fx_pair(self) -> None:
        """Consistency FX conversion must reject CNY=X for HKD amounts and use adr_fx_pair (HKD=X) when supplied."""
        baba = get_issuer_info("BABA")
        # Without adr_fx_rate, HKD -> USD must return None (NEVER silently divide HKD by CNY=X 6.6742 -> $149.83!)
        self.assertIsNone(_convert_amount_to_ccy(CurrencyAmount(1000.0, "HKD", "M"), "USD", baba, 6.6742))
        # CNY -> USD still converts via fx_pair="CNY=X"
        cny_usd = _convert_amount_to_ccy(CurrencyAmount(6674.2, "CNY", "M"), "USD", baba, 6.6742)
        self.assertAlmostEqual(cny_usd or 0.0, 1000.0, places=2)
        # With adr_fx_rate=7.832, HKD -> USD converts via adr_fx_pair="HKD=X" -> $127.68M
        hkd_usd = _convert_amount_to_ccy(CurrencyAmount(1000.0, "HKD", "M"), "USD", baba, 6.6742, adr_fx_rate=7.832)
        self.assertAlmostEqual(hkd_usd or 0.0, 1000.0 / 7.832, places=2)

        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "BABA", current_price=86.44, target_price=118.0)
            model = extract_model(cdir / "models" / "BABA_Financial_Model_2026-11-28.xlsx")
            model.currency = "USD"
            model.market_cap = 217286.0
            model.fx_rate = 6.6742

            val_md = extract_markdown_artifact(cdir / "reports" / "BABA_Valuation_Analysis_2026-11-28.md", "valuation_md")
            val_md.market_caps = [CurrencyAmount(217286.0 * 7.832, "HKD", "M")]

            # 1. Without manifest HKD rate: HKD market cap is skipped rather than falsely FAILing via CNY=X (+17.3%)
            checks_no_hkd: list[Any] = []
            _check_mktcap_ev_consistency(baba, model, {"valuation_md": val_md}, checks_no_hkd)
            self.assertNotIn("CONS.MKTCAP", {c.id for c in checks_no_hkd})

            # 2. With manifest HKD=X rate: HKD market cap converts via HKD=X and PASSes
            checks_hkd: list[Any] = []
            _check_mktcap_ev_consistency(
                baba,
                model,
                {"valuation_md": val_md},
                checks_hkd,
                manifest={"hkd_fx_pair": "HKD=X", "hkd_fx_rate": 7.832},
            )
            by_hkd = {c.id: c for c in checks_hkd}
            self.assertEqual(by_hkd["CONS.MKTCAP"].severity, Severity.PASS)

            # 3. Manifest carrying HKDCNY=X (cross-pair) must NOT be misapplied as HKD=X
            checks_cross: list[Any] = []
            _check_mktcap_ev_consistency(
                baba,
                model,
                {"valuation_md": val_md},
                checks_cross,
                manifest={"hkd_fx_pair": "HKDCNY=X", "hkd_fx_rate": 0.850363},
            )
            self.assertNotIn("CONS.MKTCAP", {c.id for c in checks_cross})

    def test_usd_per_ccy_inverse_fx_conversion_and_expected_rate_alignment(self) -> None:
        """USD_PER_CCY (EURUSD=X / GBPUSD=X) handles inverse EUR/USD quotes (0.9204) and expected_fx_rate alignment."""
        asml = get_issuer_info("ASML")
        # Canonical 1.0865 USD/EUR -> 1,000 EUR = $1,086.50
        usd_dir = _convert_amount_to_ccy(CurrencyAmount(1000.0, "EUR", "M"), "USD", asml, 1.0865)
        self.assertAlmostEqual(usd_dir or 0.0, 1086.50, places=2)
        # Inverse 0.9204 EUR/USD (1 / 1.0865) -> 1,000 EUR = $1,086.48 (not $920.40!)
        usd_inv = _convert_amount_to_ccy(CurrencyAmount(1000.0, "EUR", "M"), "USD", asml, 1.0 / 1.0865)
        self.assertAlmostEqual(usd_inv or 0.0, 1086.50, places=2)
        # With explicit expected_fx_rate (e.g., 2022 sub-parity 0.98 USD/EUR), aligns to exact expected rate
        usd_sub = _convert_amount_to_ccy(
            CurrencyAmount(1000.0, "EUR", "M"), "USD", asml, 0.98, expected_fx_rate=0.98
        )
        self.assertAlmostEqual(usd_sub or 0.0, 980.0, places=2)

        # Also verify _check_mktcap_ev_consistency with inverse EUR/USD model FX rate + plumbed expected_fx_rates
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "ASML", current_price=700.0, target_price=800.0)
            model = extract_model(cdir / "models" / "ASML_Financial_Model_2026-11-28.xlsx")
            model.currency = "USD"
            model.market_cap = 1086.5
            model.fx_rate = 1.0 / 1.0865  # Inverse 0.9204 EUR/USD
            val_md = extract_markdown_artifact(cdir / "reports" / "ASML_Valuation_Analysis_2026-11-28.md", "valuation_md")
            val_md.market_caps = [CurrencyAmount(1000.0, "EUR", "M")]
            checks: list[Any] = []
            _check_mktcap_ev_consistency(
                asml, model, {"valuation_md": val_md}, checks, expected_fx_rates={"EURUSD=X": 1.0865}
            )
            by_id = {c.id: c for c in checks}
            self.assertEqual(by_id["CONS.MKTCAP"].severity, Severity.PASS)

    def test_cross_rate_currency_conversion_eursek(self) -> None:
        """CROSS_RATE converts non-USD cross pairs (EURSEK=X) in both canonical and inverse orientations."""
        kambi = get_issuer_info("KAMBI.ST")
        self.assertEqual(kambi.fx_pair, "EURSEK=X")
        self.assertEqual(kambi.fx_quote_mode, "CROSS_RATE")
        # Canonical quote-per-base orientation (11.2339 SEK/EUR)
        sek_val = _convert_amount_to_ccy(CurrencyAmount(395.05, "EUR", "M"), "SEK", kambi, 11.2339)
        self.assertIsNotNone(sek_val)
        self.assertAlmostEqual(sek_val or 0.0, 395.05 * 11.2339, places=2)
        eur_val = _convert_amount_to_ccy(CurrencyAmount(4437.94, "SEK", "M"), "EUR", kambi, 11.2339)
        self.assertIsNotNone(eur_val)
        self.assertAlmostEqual(eur_val or 0.0, 4437.94 / 11.2339, places=2)
        # Inverse base-per-quote orientation (0.089016 EUR/SEK = 1 / 11.2339)
        inv_rate = 1.0 / 11.2339
        sek_inv = _convert_amount_to_ccy(CurrencyAmount(1000.0, "EUR", "M"), "SEK", kambi, inv_rate)
        self.assertIsNotNone(sek_inv)
        self.assertAlmostEqual(sek_inv or 0.0, 11233.9, places=1)
        eur_inv = _convert_amount_to_ccy(CurrencyAmount(11233.9, "SEK", "M"), "EUR", kambi, inv_rate)
        self.assertIsNotNone(eur_inv)
        self.assertAlmostEqual(eur_inv or 0.0, 1000.0, places=1)
        # Unrelated currency (USD) returns None for EURSEK=X
        self.assertIsNone(_convert_amount_to_ccy(CurrencyAmount(1000.0, "USD", "M"), "EUR", kambi, 11.2339))

    def test_stohf_proxy_and_manifest_override(self) -> None:
        """STOHF defaults to liquid NYSE ADR EQNR proxy and allows explicit primary_listing='STOHF' override."""
        stohf = get_issuer_info("STOHF")
        self.assertEqual(stohf.yf_primary, "EQNR")
        self.assertIsNone(stohf.yf_secondary)
        self.assertIsNone(stohf.fx_pair)
        self.assertTrue(stohf.sec_filer)
        self.assertEqual(stohf.cik, "0001140625")

        otc_override = get_issuer_info("STOHF", manifest={"primary_listing": "STOHF"})
        self.assertEqual(otc_override.yf_primary, "STOHF")
        self.assertTrue(otc_override.sec_filer)
        self.assertEqual(otc_override.cik, "0001140625")

    def test_direction_aware_secondary_price_extraction_baba_and_adddf(self) -> None:
        """Secondary-price extraction must prefer HKEX/HKD for US-primary BABA while keeping USD ADR for foreign-primary ADDDF."""
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)

            # 1. US-primary / HKD-secondary (BABA): workbook has both generic ADS row AND HKEX ordinary row -> HKEX wins!
            baba_dir = _create_synthetic_company(base, "BABA", current_price=86.44, target_price=118.0)
            baba_xlsx = baba_dir / "models" / "BABA_Financial_Model_2026-11-28.xlsx"
            wb_b = openpyxl.load_workbook(baba_xlsx)
            ws_b = wb_b["Valuation Summary"]
            ws_b["A20"] = "Current ADS Share Price"
            ws_b["B20"] = 86.44
            ws_b["A21"] = "HKEX Ordinary Price (9988.HK, HKD)"
            ws_b["B21"] = 85.80
            wb_b.save(baba_xlsx)
            baba_info = get_issuer_info("BABA")
            m_baba = extract_model(
                baba_xlsx,
                default_currency=baba_info.reporting_currency,
                ticker="BABA",
                trading_currency=baba_info.trading_currency,
                secondary_currency=baba_info.secondary_currency,
            )
            self.assertEqual(m_baba.secondary_price, 85.80)
            self.assertIn("9988.HK", m_baba.secondary_price_label)

            # 2. Foreign-primary / USD-secondary (ADDDF): workbook has USD ADR row AND EUR ordinary row -> USD ADR stays!
            adddf_dir = _create_synthetic_company(base, "ADDDF", current_price=200.0, target_price=240.0)
            adddf_xlsx = adddf_dir / "models" / "ADDDF_Financial_Model_2026-11-28.xlsx"
            wb_a = openpyxl.load_workbook(adddf_xlsx)
            ws_a = wb_a["Valuation Summary"]
            ws_a["A20"] = "Current ADR Price (USD)"
            ws_a["B20"] = 55.0
            ws_a["A21"] = "Current Share Price (Ordinary, EUR)"
            ws_a["B21"] = 200.0
            wb_a.save(adddf_xlsx)
            adddf_info = get_issuer_info("ADDDF")
            m_adddf = extract_model(
                adddf_xlsx,
                default_currency=adddf_info.reporting_currency,
                ticker="ADDDF",
                trading_currency=adddf_info.trading_currency,
                secondary_currency=adddf_info.secondary_currency,
            )
            self.assertEqual(m_adddf.secondary_price, 55.0)
            self.assertIn("ADR", m_adddf.secondary_price_label)

            # 3. Foreign-primary even if EUR ordinary or 52-Week/52W ADR rows (without High/Low) appear BEFORE USD ADR -> USD ADR still captured!
            ws_a["A17"] = "52-Week ADR Price (USD)"
            ws_a["B17"] = 72.0
            ws_a["A18"] = "52 Week ADR Price (USD)"
            ws_a["B18"] = 73.0
            ws_a["A19"] = "52W ADR Price (USD)"
            ws_a["B19"] = 74.0
            ws_a["A20"] = "Current Share Price (Ordinary, EUR)"
            ws_a["B20"] = 200.0
            ws_a["A21"] = "Current ADR Price (USD)"
            ws_a["B21"] = 55.0
            wb_a.save(adddf_xlsx)
            m_adddf_rev = extract_model(
                adddf_xlsx,
                default_currency=adddf_info.reporting_currency,
                ticker="ADDDF",
                trading_currency=adddf_info.trading_currency,
                secondary_currency=adddf_info.secondary_currency,
            )
            self.assertEqual(m_adddf_rev.secondary_price, 55.0)
            self.assertIn("ADR", m_adddf_rev.secondary_price_label)

            # 4. Direct extract_model(..., ticker="BABA") auto-resolves registry direction and matches "Current Price (HKD)"
            #    while ignoring "52-Week Price (HKD)" / "52W Price (HKD)" (without High/Low)
            ws_b["A19"] = "52-Week Price (HKD)"
            ws_b["B19"] = 120.0
            ws_b["A20"] = "52W Price (HKD)"
            ws_b["B20"] = 121.0
            ws_b["A21"] = "Current Price (HKD)"
            ws_b["B21"] = 85.80
            wb_b.save(baba_xlsx)
            m_baba_auto = extract_model(baba_xlsx, ticker="BABA")
            self.assertEqual(m_baba_auto.secondary_price, 85.80)
            self.assertEqual(m_baba_auto.secondary_price_label, "Current Price (HKD)")

            # 5. Secondary symbol trigger without exchange keyword (e.g., "Current Price (CSU.TO)" on CNSWF)
            cnswf_dir = _create_synthetic_company(base, "CNSWF", current_price=2400.0, target_price=2800.0)
            cnswf_xlsx = cnswf_dir / "models" / "CNSWF_Financial_Model_2026-11-28.xlsx"
            wb_c = openpyxl.load_workbook(cnswf_xlsx)
            ws_c = wb_c["Valuation Summary"]
            ws_c["A20"] = "Current Price (CSU.TO)"
            ws_c["B20"] = 3420.0
            wb_c.save(cnswf_xlsx)
            m_cnswf = extract_model(cnswf_xlsx, ticker="CNSWF")
            self.assertEqual(m_cnswf.secondary_price, 3420.0)
            self.assertIn("CSU.TO", m_cnswf.secondary_price_label)

    def test_bffaf_resolves_usd_otc_model_via_secondary(self) -> None:
        """BFFAF maps XETRA primary BAS.DE (EUR) and 1:1 OTC secondary BFFAF (USD) without BASFY 0.25 ADR mismatch."""
        bffaf = get_issuer_info("BFFAF")
        self.assertEqual(bffaf.yf_primary, "BAS.DE")
        self.assertEqual(bffaf.yf_secondary, "BFFAF")
        self.assertEqual(bffaf.adr_ratio, 1.0)

        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "BFFAF", current_price=55.75, target_price=64.0)
            model = extract_model(cdir / "models" / "BFFAF_Financial_Model_2026-11-28.xlsx")
            model.currency = "USD"
            model.current_price = 55.75
            model.fx_rate = 1.0865
            model.risk_free_rate = 0.05

            val_md = extract_markdown_artifact(cdir / "reports" / "BFFAF_Valuation_Analysis_2026-11-28.md", "valuation_md")
            val_md.valuation_date = "2026-12-08"

            mkt_client = MarketClient(base / "cache", offline=True)
            with mock.patch.object(
                mkt_client,
                "get_close_on_date",
                side_effect=lambda sym, dt, **kw: {
                    "symbol": sym,
                    "actual_date": dt,
                    "close": 51.78 if sym == "BAS.DE" else 55.75,
                    "high_52w": 60.0,
                    "low_52w": 42.0,
                    "splits_after_val": [],
                },
            ), mock.patch.object(
                mkt_client, "get_fx_rate", return_value={"pair": "EURUSD=X", "actual_date": "2026-12-08", "rate": 1.0865}
            ), mock.patch.object(
                mkt_client, "get_us_10y_yield", return_value={"actual_date": "2026-12-08", "yield_decimal": 0.05}
            ):
                checks, _ = run_market_pillar(bffaf, model, {"valuation_md": val_md}, mkt_client)
            by_id = {c.id: c for c in checks}
            self.assertEqual(by_id["MKT.PRICE"].severity, Severity.PASS, msg=by_id["MKT.PRICE"].message)
            self.assertIn("BFFAF", by_id["MKT.PRICE"].metric)

    def test_detect_taxonomy_prefers_latest_active_annual_filing(self) -> None:
        """Dual-taxonomy FPIs that transitioned from us-gaap to ifrs-full (e.g. FMS, GRVY) select ifrs-full."""
        from validators.pillar_historical import _detect_taxonomy, _resolve_metric_gt_for_fy

        # Legacy us-gaap has more concepts (3 vs 2) but ended in 2018; ifrs-full is active through 2025.
        cf = {
            "facts": {
                "us-gaap": {
                    "Revenues": {"units": {"EUR": [{"start": "2018-01-01", "end": "2018-12-31", "val": 100, "form": "20-F", "filed": "2019-02-20"}]}},
                    "CostOfRevenue": {"units": {"EUR": [{"start": "2018-01-01", "end": "2018-12-31", "val": 60, "form": "20-F", "filed": "2019-02-20"}]}},
                    "Assets": {"units": {"EUR": [{"end": "2018-12-31", "val": 500, "form": "20-F", "filed": "2019-02-20"}]}},
                },
                "ifrs-full": {
                    "Revenue": {"units": {"EUR": [
                        {"start": "2022-01-01", "end": "2022-12-31", "val": 19_398_017_000, "form": "20-F", "fy": 2024, "filed": "2025-02-25"},
                        {"start": "2025-01-01", "end": "2025-12-31", "val": 19_627_602_000, "form": "20-F", "fy": 2025, "filed": "2026-02-24"},
                    ]}},
                    "CostOfSales": {"units": {"EUR": [
                        {"start": "2022-01-01", "end": "2022-12-31", "val": 14_087_765_000, "form": "20-F", "fy": 2022, "filed": "2023-02-22"},
                        {"start": "2022-01-01", "end": "2022-12-31", "val": 14_504_328_000, "form": "20-F", "fy": 2024, "filed": "2025-02-25"},
                    ]}},
                    "GrossProfit": {"units": {"EUR": [
                        {"start": "2022-01-01", "end": "2022-12-31", "val": 5_310_252_000, "form": "20-F", "fy": 2022, "filed": "2023-02-22"},
                    ]}},
                },
            }
        }
        self.assertEqual(_detect_taxonomy(cf), "ifrs-full")

        # Stale 2023-02-22 GrossProfit tag must yield to derived 2025-02-25 (Revenue - CostOfSales)
        val, prior_vals, src = _resolve_metric_gt_for_fy(
            taxonomy_facts=cf["facts"]["ifrs-full"],
            taxonomy="ifrs-full",
            metric_key="gross_profit",
            period_type="duration",
            tags=("GrossProfit",),
            currency="EUR",
            unit_scale=1_000_000.0,
            fy_year=2022,
            fye_mmdd="1231",
        )
        self.assertAlmostEqual(val, 4893.689, places=2)
        self.assertTrue(any(abs(p - 5310.252) < 0.01 for p in prior_vals))
        self.assertIn("Derived(", src)

    def test_dual_year_fiscal_headers_and_equity_holders_ni_extraction(self) -> None:
        """Dual-year FY headers (FY22/23A -> FY2023A, 2030/31E -> FY2031E), slash date rejection, and parent equity-holders NI row extraction."""
        from validators.excel_extract import _classify_period_header

        self.assertEqual(_classify_period_header("FY22/23A"), ("historical_fy", 2023, "FY2023A"))
        self.assertEqual(_classify_period_header("FY23/24A"), ("historical_fy", 2024, "FY2024A"))
        self.assertEqual(_classify_period_header("FY2024/25A"), ("historical_fy", 2025, "FY2025A"))
        self.assertEqual(_classify_period_header("2025/26E"), ("projected", 2026, "FY2026E"))
        self.assertEqual(_classify_period_header("2030/31E"), ("projected", 2031, "FY2031E"))
        self.assertEqual(_classify_period_header("FY30/31E"), ("projected", 2031, "FY2031E"))
        # Legitimate non-slash date / LTM / parenthetical headers remain intact
        self.assertEqual(_classify_period_header("30 Sep 2026A"), ("ltm_stub", None, "30 Sep 2026A"))
        self.assertEqual(_classify_period_header("LTM 9M26A"), ("ltm_stub", None, "LTM 9M26A"))
        self.assertEqual(_classify_period_header("FY2024A (31/12)"), ("historical_fy", 2024, "FY2024A"))
        self.assertEqual(_classify_period_header("31/12 (2024A)"), ("historical_fy", 2024, "FY2024A"))
        self.assertEqual(_classify_period_header("31/12 (FY25E)"), ("projected", 2025, "FY2025E"))
        self.assertEqual(_classify_period_header("30/06 (2025/26A)"), ("historical_fy", 2026, "FY2026A"))
        self.assertEqual(_classify_period_header("30/06 (2025/26)", cutoff_year=2025), ("projected", 2026, "FY2026"))
        self.assertEqual(_classify_period_header("30/06 (FY22/23A)"), ("historical_fy", 2023, "FY2023A"))
        # Non-consecutive slash tokens (European/US day/month dates) must return None immediately
        for bad_slash in ("12/31", "31/12", "30/06", "31/12A", "20/06", "31/12 (est)", "30/06 (2024/26)"):
            self.assertIsNone(_classify_period_header(bad_slash), msg=f"Expected None for {bad_slash!r}")

        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "BNS")
            xlsx = cdir / "models" / "BNS_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(xlsx)
            ws_is = wb["Income Statement"]
            # Grid-level check: a European date row ("31/12 | 31/12 | 31/12") sitting ABOVE
            # "FY2022A | FY2023A | FY2024A" must be skipped so the year row wins with all 3 periods intact.
            for r in range(3, ws_is.max_row + 1):
                for c in range(1, 7):
                    ws_is.cell(r, c).value = None
            ws_is["A3"], ws_is["B3"], ws_is["C3"], ws_is["D3"] = "Fiscal Year End", "31/12", "31/12", "31/12"
            ws_is["A4"], ws_is["B4"], ws_is["C4"], ws_is["D4"] = "Line Item", "FY2022A", "FY2023A", "FY2024A"
            ws_is["A5"], ws_is["B5"], ws_is["C5"], ws_is["D5"] = "Total Revenue", 30000.0, 32000.0, 34000.0
            ws_is["A6"], ws_is["B6"], ws_is["C6"], ws_is["D6"] = "Consolidated Net Income (IFRS)", 7100.0, 7450.0, 7892.0
            ws_is["A7"], ws_is["B7"], ws_is["C7"], ws_is["D7"] = "Net Income Attributable to Equity Holders of the Bank", 7000.0, 7338.0, 7758.0
            ws_is["A8"], ws_is["B8"], ws_is["C8"], ws_is["D8"] = "Less: Preferred Shares & AT1 Distributions", 400.0, 419.0, 472.0
            ws_is["A9"], ws_is["B9"], ws_is["C9"], ws_is["D9"] = "Net Income Attributable to Common Shareholders (IFRS)", 6600.0, 6919.0, 7286.0
            wb.save(xlsx)

            m = extract_model(xlsx, ticker="BNS")
            st_is = m.statements["is"]
            self.assertEqual(st_is.header_row, 4)
            self.assertEqual([p.norm_label for p in st_is.periods], ["FY2022A", "FY2023A", "FY2024A"])
            ni_row = st_is.rows["net_income"]
            self.assertIn("Equity Holders", ni_row.label)
            self.assertAlmostEqual(ni_row.values_by_period["FY2024A"][0], 7758.0, places=2)

    def test_nonsec_capex_sibling_sum_and_post_disc_ops_parent_ni_and_errata(self) -> None:
        """Non-SEC IFRS PP&E + Cap. R&D CapEx sibling sum (VOWG), post-disc-ops parent NI (OMVV.F), and BAYRY/MAERSKA.CO VENDOR_ERRATA."""
        from validators.pillar_historical import _DISC_OPS_ROW_RE
        from validators.registry import get_vendor_erratum

        # Verify _DISC_OPS_ROW_RE matches abbreviated "Disc. Ops." / "Disc Ops" forms
        self.assertIsNotNone(_DISC_OPS_ROW_RE.search("Net Income from Disc. Ops."))
        self.assertIsNotNone(_DISC_OPS_ROW_RE.search("Income from Disc Ops (Net of Tax)"))
        self.assertIsNotNone(_DISC_OPS_ROW_RE.search("Discontinued Operations"))

        # Verify VENDOR_ERRATA entries and explicit unit_scale metadata
        saf_err = get_vendor_erratum("SAF.PA", "is", "diluted_eps", 2023)
        self.assertIsNotNone(saf_err)
        self.assertIsNone(saf_err.unit_scale)

        for t, yr, exp_aud in [
            ("BAYRY", 2023, 612.0),
            ("BAYRY", 2024, -71.0),
            ("BAYRY", 2025, -1077.0),
            ("MAERSKa.CO", 2023, 3934.0),
            ("MAERSKa.CO", 2024, 6499.0),
            ("MAERSKa.CO", 2025, 3500.0),
        ]:
            err = get_vendor_erratum(t, "is", "operating_income", yr)
            self.assertIsNotNone(err, msg=f"Missing erratum for {t} FY{yr}")
            self.assertAlmostEqual(err.audited_value, exp_aud, places=2)
            self.assertEqual(err.unit_scale, 1_000_000.0)

        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "OMVV.F")
            (cdir / "data" / "companyfacts.json").unlink(missing_ok=True)
            xlsx = cdir / "models" / "OMVV.F_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(xlsx)
            # Row 3 headers are B=FY2023A, C=FY2024A, D=FY2025A, E=FY2026E
            # Banner flags continuing operations, IS has Disc. Ops. above Parent NI, CF splits PP&E + Cap. R&D
            ws_is = wb["Income Statement"]
            ws_is["A2"] = "EUR Millions | Continuing Operations Basis"
            for r in range(4, ws_is.max_row + 1):
                for c in range(1, 7):
                    ws_is.cell(r, c).value = None
            ws_is["A4"], ws_is["B4"], ws_is["C4"], ws_is["D4"], ws_is["E4"] = "Revenue", 31000.0, 32000.0, 33000.0, 34000.0
            ws_is["A5"], ws_is["B5"], ws_is["C5"], ws_is["D5"], ws_is["E5"] = "Operating Income (EBIT)", 3100.0, 3200.0, 3400.0, 3500.0
            ws_is["A6"], ws_is["B6"], ws_is["C6"], ws_is["D6"], ws_is["E6"] = "Net Income from Continuing Operations", 1917.0, 1935.0, 1212.0, 2531.0
            ws_is["A7"], ws_is["B7"], ws_is["C7"], ws_is["D7"], ws_is["E7"] = "Net Income from Disc. Ops.", 0.0, 88.0, 307.0, 0.0
            ws_is["A8"], ws_is["B8"], ws_is["C8"], ws_is["D8"], ws_is["E8"] = "Net Income Attributable to Stockholders of the Parent", 1479.0, 1388.0, 1016.0, 2100.0

            ws_cf = wb["Cash Flow Statement"]
            for r in range(4, ws_cf.max_row + 1):
                for c in range(1, 7):
                    ws_cf.cell(r, c).value = None
            ws_cf["A4"], ws_cf["B4"], ws_cf["C4"], ws_cf["D4"], ws_cf["E4"] = "Cash Flow from Operating Activities", 5100.0, 5200.0, 5300.0, 5400.0
            ws_cf["A5"], ws_cf["B5"], ws_cf["C5"], ws_cf["D5"], ws_cf["E5"] = "CapEx (PP&E & Intangibles, excl. Cap. R&D)", -14653.0, -17202.0, -15299.0, -16090.0
            ws_cf["A6"], ws_cf["B6"], ws_cf["C6"], ws_cf["D6"], ws_cf["E6"] = "Additions to Capitalized Development Costs (Cap. R&D)", -11142.0, -10244.0, -9047.0, -4010.0
            wb.save(xlsx)

            yf_payload = {
                "income_stmt": {
                    "2024-12-31": {
                        "Total Revenue": 32000e6,
                        "Operating Income": 3200e6,
                        "Net Income Continuous Operations": 1936e6,
                        "Net Income Discontinuous Operations": 88e6,
                        "Net Income Common Stockholders": 1389e6,
                    },
                    "2025-12-31": {
                        "Total Revenue": 33000e6,
                        "Operating Income": 3400e6,
                        "Net Income Continuous Operations": 1213e6,
                        "Net Income Discontinuous Operations": 307e6,
                        "Net Income Common Stockholders": 1017e6,
                    },
                },
                "balance_sheet": {},
                "cashflow": {
                    "2024-12-31": {"Operating Cash Flow": 5200e6, "Capital Expenditure": -27446e6},
                    "2025-12-31": {"Operating Cash Flow": 5300e6, "Capital Expenditure": -24346e6},
                },
            }
            mkt = MarketClient(base / "cache", offline=True)
            with mock.patch.object(mkt, "get_annual_financials", return_value=yf_payload):
                rep = verify_coverage.verify_single_company(
                    "OMVV.F",
                    cdir,
                    pillars=["historical"],
                    sec_client=SecClient(base / "cache", offline=True),
                    market_client=mkt,
                )
            by_id = {c.id: c for c in rep.checks}
            self.assertEqual(by_id["HIST.NONSEC.IS.NET_INCOME.FY2025"].severity, Severity.PASS, msg=by_id["HIST.NONSEC.IS.NET_INCOME.FY2025"].message)
            self.assertEqual(by_id["HIST.NONSEC.CF.CAPEX.FY2025"].severity, Severity.PASS, msg=by_id["HIST.NONSEC.CF.CAPEX.FY2025"].message)
            self.assertIn("PP&E + Capitalized Dev/Intangibles", by_id["HIST.NONSEC.CF.CAPEX.FY2025"].message)

    def test_nonsec_capex_sibling_excludes_amortization_and_supports_uk_spelling(self) -> None:
        """Major #2: Operating Amortization of Capitalized Development Costs (+20) above Investing Additions (-20) & UK Capitalised spelling both PASS."""
        for label_amort, label_add in [
            ("Amortization of Capitalized Development Costs", "Additions to Capitalized Development Costs"),
            ("Amortisation of Capitalised Development Costs", "Capitalised Development Costs"),
        ]:
            with tempfile.TemporaryDirectory() as td:
                base = Path(td)
                cdir = _create_synthetic_company(base, "OMVV.F")
                (cdir / "data" / "companyfacts.json").unlink(missing_ok=True)
                xlsx = cdir / "models" / "OMVV.F_Financial_Model_2026-11-28.xlsx"
                wb = openpyxl.load_workbook(xlsx)
                ws_cf = wb["Cash Flow Statement"]
                for r in range(4, ws_cf.max_row + 1):
                    for c in range(1, 7):
                        ws_cf.cell(r, c).value = None
                ws_cf["A4"], ws_cf["B4"], ws_cf["C4"], ws_cf["D4"], ws_cf["E4"] = "Operating Cash Flow", 400.0, 420.0, 450.0, 480.0
                # Operating add-back sits ABOVE investing additions and has positive sign
                ws_cf["A5"], ws_cf["B5"], ws_cf["C5"], ws_cf["D5"], ws_cf["E5"] = label_amort, 18.0, 19.0, 20.0, 21.0
                ws_cf["A6"], ws_cf["B6"], ws_cf["C6"], ws_cf["D6"], ws_cf["E6"] = "CapEx (PP&E)", -90.0, -95.0, -100.0, -105.0
                ws_cf["A7"], ws_cf["B7"], ws_cf["C7"], ws_cf["D7"], ws_cf["E7"] = label_add, -18.0, -19.0, -20.0, -21.0
                wb.save(xlsx)

                yf_payload = {
                    "income_stmt": {
                        "2024-12-31": {"Total Revenue": 900e6, "Operating Income": 225e6, "Net Income": 170e6},
                        "2025-12-31": {"Total Revenue": 1000e6, "Operating Income": 250e6, "Net Income": 200e6},
                    },
                    "balance_sheet": {},
                    "cashflow": {
                        "2024-12-31": {"Operating Cash Flow": 420e6, "Capital Expenditure": -114e6},
                        "2025-12-31": {"Operating Cash Flow": 450e6, "Capital Expenditure": -120e6},
                    },
                }
                mkt = MarketClient(base / "cache", offline=True)
                with mock.patch.object(mkt, "get_annual_financials", return_value=yf_payload):
                    rep = verify_coverage.verify_single_company(
                        "OMVV.F",
                        cdir,
                        pillars=["historical"],
                        sec_client=SecClient(base / "cache", offline=True),
                        market_client=mkt,
                    )
                by_id = {c.id: c for c in rep.checks}
                capex25 = by_id["HIST.NONSEC.CF.CAPEX.FY2025"]
                self.assertEqual(capex25.severity, Severity.PASS, msg=f"{label_add}: {capex25.message}")
                self.assertIn("PP&E + Capitalized Dev/Intangibles", capex25.message)

    def test_vendor_erratum_unit_scale_millions_billions_bayry_and_maersk_warn(self) -> None:
        """Medium #3 & Minor #3: VendorErratum scales across millions (1e6) & billions (1e9), BAYRY FY24 PASS-to-WARN + tamper FAIL, MAERSKA.CO FY24 WARN citation."""
        # 1. End-to-end BAYRY FY2024 in BOTH millions (1e6) and billions (1e9) scale
        for scale_label, banner, scale_div in [
            ("millions", "BAYRY — INCOME STATEMENT (EUR Millions)", 1.0),
            ("billions", "BAYRY — INCOME STATEMENT (EUR Billions)", 1000.0),
        ]:
            with tempfile.TemporaryDirectory() as td:
                base = Path(td)
                cdir = _create_synthetic_company(base, "BAYRY")
                (cdir / "data" / "companyfacts.json").unlink(missing_ok=True)
                xlsx = cdir / "models" / "BAYRY_Financial_Model_2026-11-28.xlsx"
                wb = openpyxl.load_workbook(xlsx)
                ws_is = wb["Income Statement"]
                ws_is["A1"] = banner
                ws_is["A2"] = f"Units: EUR {'Billions' if scale_div == 1000.0 else 'Millions'}"
                # Row 3 headers: B=FY2023A, C=FY2024A, D=FY2025A, E=FY2026E
                ws_is["B4"], ws_is["C4"], ws_is["D4"], ws_is["E4"] = 47637.0 / scale_div, 46606.0 / scale_div, 45575.0 / scale_div, 46000.0 / scale_div
                ws_is["B7"], ws_is["C7"], ws_is["D7"], ws_is["E7"] = 612.0 / scale_div, -71.0 / scale_div, -1077.0 / scale_div, 1500.0 / scale_div
                ws_is["B8"], ws_is["C8"], ws_is["D8"], ws_is["E8"] = -2941.0 / scale_div, -2552.0 / scale_div, -3620.0 / scale_div, 500.0 / scale_div
                wb.save(xlsx)

                yf_bayry = {
                    "symbol": "BAYN.DE",
                    "currency": "EUR",
                    "income_stmt": {
                        "2023-12-31": {"Total Revenue": 47637e6, "Operating Income": 8036e6, "EBIT": 426e6, "Net Income": -2941e6},
                        "2024-12-31": {"Total Revenue": 46606e6, "Operating Income": 3327e6, "EBIT": 24e6, "Net Income": -2552e6},
                        "2025-12-31": {"Total Revenue": 45575e6, "Operating Income": 6139e6, "EBIT": -864e6, "Net Income": -3620e6},
                    },
                    "balance_sheet": {},
                    "cashflow": {},
                }
                mkt = MarketClient(base / "cache", offline=True)
                with mock.patch.object(mkt, "get_annual_financials", return_value=yf_bayry):
                    rep = verify_coverage.verify_single_company(
                        "BAYRY",
                        cdir,
                        pillars=["historical"],
                        sec_client=SecClient(base / "cache", offline=True),
                        market_client=mkt,
                    )
                by_id = {c.id: c for c in rep.checks}
                for fy in ("FY2023", "FY2024", "FY2025"):
                    chk = by_id[f"HIST.NONSEC.IS.OPERATING_INCOME.{fy}"]
                    self.assertEqual(chk.severity, Severity.WARN, msg=f"{scale_label} {fy}: {chk.message}")
                    self.assertIn("vendor_erratum", chk.sources, msg=f"{scale_label} {fy}: missing vendor_erratum")

                # Tampering FY2024 Operating Income away from audited -71M (-0.071B) MUST emit FAIL!
                wb = openpyxl.load_workbook(xlsx)
                wb["Income Statement"]["C7"] = 500.0 / scale_div
                wb.save(xlsx)
                with mock.patch.object(mkt, "get_annual_financials", return_value=yf_bayry):
                    rep_bad = verify_coverage.verify_single_company(
                        "BAYRY",
                        cdir,
                        pillars=["historical"],
                        sec_client=SecClient(base / "cache", offline=True),
                        market_client=mkt,
                    )
                by_bad = {c.id: c for c in rep_bad.checks}
                bad24 = by_bad["HIST.NONSEC.IS.OPERATING_INCOME.FY2024"]
                self.assertEqual(bad24.severity, Severity.FAIL, msg=f"{scale_label} tampered FY2024: {bad24.message}")
                self.assertNotIn("vendor_erratum", bad24.sources)

        # 2. MAERSKA.CO FY2024 (6499 vs buggy yf 5963 = 8.99% WARN band) attaches vendor_erratum citation & stays WARN
        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "MAERSKa.CO")
            (cdir / "data" / "companyfacts.json").unlink(missing_ok=True)
            xlsx = cdir / "models" / "MAERSKa.CO_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(xlsx)
            ws_is = wb["Income Statement"]
            ws_is["B4"], ws_is["C4"], ws_is["D4"] = 51065.0, 55482.0, 53988.0
            ws_is["B7"], ws_is["C7"], ws_is["D7"] = 3934.0, 6499.0, 3500.0
            ws_is["B8"], ws_is["C8"], ws_is["D8"] = 3822.0, 6109.0, 2742.0
            wb.save(xlsx)

            yf_maersk = {
                "symbol": "MAERSK-A.CO",
                "currency": "USD",
                "income_stmt": {
                    "2023-12-31": {"Total Revenue": 51065e6, "Operating Income": 3034e6, "EBIT": 5133e6, "Net Income": 3822e6},
                    "2024-12-31": {"Total Revenue": 55482e6, "Operating Income": 5963e6, "Net Income": 6109e6},
                    "2025-12-31": {"Total Revenue": 53988e6, "Operating Income": 2913e6, "Net Income": 2742e6},
                },
                "balance_sheet": {},
                "cashflow": {},
            }
            mkt = MarketClient(base / "cache", offline=True)
            with mock.patch.object(mkt, "get_annual_financials", return_value=yf_maersk):
                rep_m = verify_coverage.verify_single_company(
                    "MAERSKa.CO",
                    cdir,
                    pillars=["historical"],
                    sec_client=SecClient(base / "cache", offline=True),
                    market_client=mkt,
                )
            by_m = {c.id: c for c in rep_m.checks}
            m24 = by_m["HIST.NONSEC.IS.OPERATING_INCOME.FY2024"]
            self.assertEqual(m24.severity, Severity.WARN, msg=m24.message)
            self.assertIn("vendor_erratum", m24.sources, msg=m24.message)
            self.assertIn("6,499.00", m24.message)

    def test_net_income_including_discontinued_ops_matches_total_group_ni(self) -> None:
        """A total NI row labeled 'Net Income (including discontinued operations)' is NOT continuing-ops-only."""
        from validators.excel_extract import CONTINUING_OPS_RE

        self.assertIsNone(CONTINUING_OPS_RE.search("Net Income (including discontinued operations)"))
        self.assertIsNone(CONTINUING_OPS_RE.search("Net Income (incl. discontinued ops)"))
        self.assertIsNotNone(CONTINUING_OPS_RE.search("Net Income (excl. discontinued operations)"))

        with tempfile.TemporaryDirectory() as td:
            base = Path(td)
            cdir = _create_synthetic_company(base, "OMVV.F")
            (cdir / "data" / "companyfacts.json").unlink(missing_ok=True)
            xlsx = cdir / "models" / "OMVV.F_Financial_Model_2026-11-28.xlsx"
            wb = openpyxl.load_workbook(xlsx)
            ws_is = wb["Income Statement"]
            ws_is["A2"] = "EUR Millions | Continuing Operations Basis"
            for r in range(4, ws_is.max_row + 1):
                for c in range(1, 7):
                    ws_is.cell(r, c).value = None
            ws_is["A4"], ws_is["B4"], ws_is["C4"], ws_is["D4"], ws_is["E4"] = "Revenue", 31000.0, 32000.0, 33000.0, 34000.0
            ws_is["A5"], ws_is["B5"], ws_is["C5"], ws_is["D5"], ws_is["E5"] = "Operating Income (EBIT)", 3100.0, 3200.0, 3400.0, 3500.0
            ws_is["A6"], ws_is["B6"], ws_is["C6"], ws_is["D6"], ws_is["E6"] = "Net Income (including discontinued operations)", 1479.0, 1388.0, 1016.0, 2100.0
            wb.save(xlsx)

            yf_payload = {
                "income_stmt": {
                    "2024-12-31": {
                        "Total Revenue": 32000e6,
                        "Operating Income": 3200e6,
                        "Net Income Continuous Operations": 1936e6,
                        "Net Income Discontinuous Operations": 88e6,
                        "Net Income Common Stockholders": 1389e6,
                    },
                    "2025-12-31": {
                        "Total Revenue": 33000e6,
                        "Operating Income": 3400e6,
                        "Net Income Continuous Operations": 1213e6,
                        "Net Income Discontinuous Operations": 307e6,
                        "Net Income Common Stockholders": 1017e6,
                    },
                },
                "balance_sheet": {},
                "cashflow": {},
            }
            mkt = MarketClient(base / "cache", offline=True)
            with mock.patch.object(mkt, "get_annual_financials", return_value=yf_payload):
                rep = verify_coverage.verify_single_company(
                    "OMVV.F",
                    cdir,
                    pillars=["historical"],
                    sec_client=SecClient(base / "cache", offline=True),
                    market_client=mkt,
                )
            by_id = {c.id: c for c in rep.checks}
            self.assertEqual(by_id["HIST.NONSEC.IS.NET_INCOME.FY2025"].severity, Severity.PASS, msg=by_id["HIST.NONSEC.IS.NET_INCOME.FY2025"].message)

    def test_jan_feb_fye_mixed_document_fiscal_year_focus_disambiguated_by_10q(self) -> None:
        """Mixed 10-K DocumentFiscalYearFocus (CRWD/CRM) uses recent 10-Q tags and avoids period collisions."""
        from datetime import date as _date
        from validators.pillar_historical import _detect_issuer_fy_offset, _extract_annual_facts_for_tag, _infer_canonical_fy

        # CRWD-like: FY22 offset=0, FY23-FY25 offset=-1, FY26 offset=0; 10-Qs in 2026 all tagged fy=2027 -> offset=0
        crwd_facts = {
            "NetIncomeLoss": {
                "units": {
                    "USD": [
                        {"form": "10-K", "start": "2021-02-01", "end": "2022-01-31", "filed": "2022-03-16", "fy": 2022, "fp": "FY", "val": -234800000},
                        {"form": "10-K", "start": "2022-02-01", "end": "2023-01-31", "filed": "2023-03-09", "fy": 2022, "fp": "FY", "val": -183200000},
                        {"form": "10-K", "start": "2023-02-01", "end": "2024-01-31", "filed": "2024-03-07", "fy": 2023, "fp": "FY", "val": 89300000},
                        {"form": "10-K", "start": "2024-02-01", "end": "2025-01-31", "filed": "2025-03-10", "fy": 2024, "fp": "FY", "val": -19300000},
                        {"form": "10-K", "start": "2025-02-01", "end": "2026-01-31", "filed": "2026-03-05", "fy": 2026, "fp": "FY", "val": -162500000},
                        {"form": "10-Q", "start": "2026-02-01", "end": "2026-04-30", "filed": "2026-06-04", "fy": 2027, "fp": "Q1", "val": -10000000},
                        {"form": "10-Q", "start": "2026-05-01", "end": "2026-07-31", "filed": "2026-08-27", "fy": 2027, "fp": "Q2", "val": -5000000},
                        {"form": "10-Q", "start": "2026-08-01", "end": "2026-10-31", "filed": "2026-11-23", "fy": 2027, "fp": "Q3", "val": 12000000},
                    ]
                }
            }
        }
        off_crwd = _detect_issuer_fy_offset(crwd_facts, "USD", "0131")
        self.assertEqual(off_crwd, 0)
        by_fy = _extract_annual_facts_for_tag(crwd_facts, "NetIncomeLoss", "USD", "duration", False, "0131", issuer_fy_offset=off_crwd)
        self.assertEqual(sorted(by_fy.keys()), [2022, 2023, 2024, 2025, 2026])
        self.assertEqual(by_fy[2023][0]["val"], -183200000)
        self.assertEqual(by_fy[2024][0]["val"], 89300000)
        self.assertEqual(by_fy[2025][0]["val"], -19300000)
        self.assertEqual(by_fy[2026][0]["val"], -162500000)

        # CRM-like: FY23-FY25 offset=0, single FY26 10-K typo fy=2025 (offset=-1); 10-Qs tagged fy=2027 -> offset=0
        crm_facts = {
            "Revenues": {
                "units": {
                    "USD": [
                        {"form": "10-K", "start": "2022-02-01", "end": "2023-01-31", "filed": "2023-03-08", "fy": 2023, "fp": "FY", "val": 31352000000},
                        {"form": "10-K", "start": "2023-02-01", "end": "2024-01-31", "filed": "2024-03-06", "fy": 2024, "fp": "FY", "val": 34857000000},
                        {"form": "10-K", "start": "2024-02-01", "end": "2025-01-31", "filed": "2025-03-05", "fy": 2025, "fp": "FY", "val": 37895000000},
                        {"form": "10-K", "start": "2025-02-01", "end": "2026-01-31", "filed": "2026-03-02", "fy": 2025, "fp": "FY", "val": 41500000000},
                        {"form": "10-Q", "start": "2026-02-01", "end": "2026-04-30", "filed": "2026-05-28", "fy": 2027, "fp": "Q1", "val": 10500000000},
                    ]
                }
            }
        }
        off_crm = _detect_issuer_fy_offset(crm_facts, "USD", "0131")
        self.assertEqual(off_crm, 0)
        self.assertEqual(_infer_canonical_fy(_date(2026, 1, 31), {"filed": "2026-03-02", "fy": 2025}, "0131", issuer_fy_offset=off_crm), 2026)

        # HD-like: unanimous offset=-1 preserved
        hd_facts = {
            "Revenues": {
                "units": {
                    "USD": [
                        {"form": "10-K", "start": "2023-01-30", "end": "2024-01-28", "filed": "2024-03-13", "fy": 2023, "fp": "FY", "val": 152669000000},
                        {"form": "10-K", "start": "2024-01-29", "end": "2025-02-02", "filed": "2025-03-21", "fy": 2024, "fp": "FY", "val": 159514000000},
                        {"form": "10-K", "start": "2025-02-03", "end": "2026-02-01", "filed": "2026-03-18", "fy": 2025, "fp": "FY", "val": 164683000000},
                    ]
                }
            }
        }
        self.assertEqual(_detect_issuer_fy_offset(hd_facts, "USD", "0131"), -1)


if __name__ == "__main__":
    unittest.main()
