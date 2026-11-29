#!/usr/bin/env python3
"""Comprehensive offline unit, fixture, and failure-injection test suite for scripts/verify_coverage.py.

Run with:
    python3 -m unittest tests/test_verify_coverage.py -v
    # or: pytest tests/test_verify_coverage.py
"""

from __future__ import annotations

import hashlib
import json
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
from validators.artifact_extract import extract_docx_artifact, extract_markdown_artifact  # noqa: E402
from validators.excel_extract import _detect_currency_from_grid, extract_model  # noqa: E402
from validators.market_client import MarketClient  # noqa: E402
from validators.models import Severity  # noqa: E402
from validators.pillar_historical import _detect_issuer_fy_offset, run_historical_pillar  # noqa: E402
from validators.pillar_market import run_market_pillar  # noqa: E402
from validators.registry import IssuerInfo, get_issuer_info  # noqa: E402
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
            rep = verify_coverage.verify_single_company(
                "ACME",
                cdir,
                pillars=["historical", "market", "consistency"],
                sec_client=sec_client,
                market_client=mkt_client,
            )
            self.assertEqual(rep.status, "PASS", msg=[c.to_dict() for c in rep.checks if c.severity != Severity.PASS])
            self.assertEqual(rep.counts["fail"], 0)
            self.assertEqual(rep.counts["warn"], 0)
            # Market checks cleanly SKIP under offline when uncached
            skip_ids = {c.id for c in rep.checks if c.severity == Severity.SKIP}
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
            self.assertTrue(out_json.is_file())
            self.assertTrue(out_md.is_file())
            self.assertIn("Deterministic Equity Research Accuracy Audit Report", out_md.read_text(encoding="utf-8"))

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

    def test_real_repo_nvda_offline_smoke(self) -> None:
        nvda_dir = ROOT / "research" / "companies" / "NVDA"
        if not nvda_dir.is_dir():
            self.skipTest("NVDA coverage directory not present")
        proc = subprocess.run(
            [
                sys.executable,
                str(SCRIPTS_DIR / "verify_coverage.py"),
                "--ticker",
                "NVDA",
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
        # NVDA LTM Q3 FY27 stub post-dates latest Q2 FY27 10-Q -> must emit WARN
        nvda_checks = {c["id"]: c["severity"] for c in payload["companies"][0]["checks"]}
        self.assertEqual(nvda_checks.get("HIST.LTM.LTM_Q3_FY27"), "WARN")
        self.assertEqual(nvda_checks.get("INV.FCF_MATH"), "PASS")
        self.assertEqual(nvda_checks.get("INV.EV_BRIDGE"), "PASS")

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
        """BLOCKING #1 regression: primary 'ADJUSTED INCOME STATEMENT' never propagates to BS or CF."""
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

            rep = verify_coverage.verify_single_company(
                "ADJCO",
                cdir,
                pillars=["historical"],
                sec_client=SecClient(base / "cache", offline=True),
                market_client=MarketClient(base / "cache", offline=True),
            )
            by_id = {c.id: c.severity for c in rep.checks}
            self.assertEqual(by_id.get("HIST.IS.REVENUE.FY2025A"), Severity.WARN)
            self.assertEqual(by_id.get("HIST.CF.CFO.FY2025A"), Severity.FAIL)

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
            self.assertIn("HIST.SEC.UNAVAILABLE", skip_ids)
            self.assertIn("MKT.PRICE", skip_ids)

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


if __name__ == "__main__":
    unittest.main()
