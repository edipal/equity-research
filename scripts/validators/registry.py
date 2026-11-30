"""Canonical issuer metadata registry for covered tickers and dynamic fallback resolution."""

from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True)
class IssuerInfo:
    """Canonical listing, currency, SEC status, and benchmark metadata for a ticker."""

    ticker: str
    yf_primary: str
    trading_currency: str = "USD"
    reporting_currency: str = "USD"
    sec_filer: bool = True
    yf_secondary: str | None = None
    secondary_currency: str | None = None
    # Number of ordinary shares per 1 ADR/secondary share (e.g., TSM: 5.0 ord per 1 ADR; AZN: 0.5 ord per 1 ADS)
    adr_ratio: float | None = None
    # Yahoo Finance FX ticker (e.g., "EURUSD=X", "TWD=X", "CAD=X", "JPY=X", "NOK=X", "GBPUSD=X")
    fx_pair: str | None = None
    # "USD_PER_CCY" if fx_pair quotes USD per 1 unit of foreign ccy (EURUSD=X, GBPUSD=X),
    # "CCY_PER_USD" if fx_pair quotes foreign ccy per 1 USD (TWD=X, CAD=X, JPY=X, NOK=X)
    fx_quote_mode: str | None = None
    rf_benchmark: str = "US 10Y (^TNX)"
    rf_bounds: tuple[float, float] = (0.02, 0.065)
    is_otc_only: bool = False
    is_financial_or_reit: bool = False
    # True when Yahoo Finance primary quotes in minor units (pence -> GBP / 100)
    yf_primary_pence: bool = False
    # Optional dual-class share ratio (e.g., BRK-A : BRK-B = 1 : 1500)
    dual_class_secondary: str | None = None
    dual_class_divisor: float | None = None
    # Override fiscal year end MMDD if known for non-SEC issuers
    default_fye_mmdd: str | None = None
    # Optional canonical 10-digit SEC CIK (e.g. post-reorg parent holding company CIK)
    cik: str | None = None
    # Registered predecessor 10-digit SEC CIKs permitted for multi-companyfacts merging
    predecessor_ciks: tuple[str, ...] = ()


@dataclass(frozen=True)
class VendorErratum:
    """Maintainer-pinned erratum for a verified third-party financial data vendor bug."""

    audited_value: float
    known_buggy_vendor_value: float
    vendor_source: str
    citation: str


# Trusted, maintainer-pinned vendor-feed errata keyed by (ticker, stmt_key, metric, fy_year).
# Company-local data/audited_financials.json can NEVER override an independent yfinance FAIL;
# genuine vendor data bugs must be verified against primary filings and pinned here.
VENDOR_ERRATA: dict[tuple[str, str, str, int], VendorErratum] = {
    ("SAF.PA", "is", "diluted_eps", 2023): VendorErratum(
        audited_value=8.07,
        known_buggy_vendor_value=4.70,
        vendor_source="yfinance:SAF.PA:Diluted EPS",
        citation=(
            "Safran FY2024 Consolidated Financial Statements (released 2025-02-14) & "
            "FY2025 Consolidated Financial Statements (released 2026-02-13): "
            "audited FY2023 IFRS Diluted EPS = EUR 8.07; Yahoo Finance erroneously "
            "serves Adjusted Diluted EPS EUR 4.70"
        ),
    ),
}


def get_vendor_erratum(
    ticker: str,
    stmt_key: str,
    metric: str,
    fy_year: int,
) -> VendorErratum | None:
    """Look up a maintainer-pinned vendor erratum for (ticker, stmt_key, metric, fy_year)."""
    return VENDOR_ERRATA.get((ticker.upper(), stmt_key.lower(), metric.lower(), int(fy_year)))


# Explicit registry for international, dual-listed, non-SEC, and special-sector tickers.
ISSUER_REGISTRY: dict[str, IssuerInfo] = {
    "TSM": IssuerInfo(
        ticker="TSM",
        yf_primary="2330.TW",
        trading_currency="TWD",
        reporting_currency="TWD",
        sec_filer=True,
        yf_secondary="TSM",
        secondary_currency="USD",
        adr_ratio=5.0,
        fx_pair="TWD=X",
        fx_quote_mode="CCY_PER_USD",
        rf_benchmark="Taiwan 10Y Gov",
        rf_bounds=(0.005, 0.035),
    ),
    "ASML": IssuerInfo(
        ticker="ASML",
        yf_primary="ASML.AS",
        trading_currency="EUR",
        reporting_currency="EUR",
        sec_filer=True,
        yf_secondary="ASML",
        secondary_currency="USD",
        adr_ratio=1.0,
        fx_pair="EURUSD=X",
        fx_quote_mode="USD_PER_CCY",
        rf_benchmark="German 10Y Bund",
        rf_bounds=(0.015, 0.045),
    ),
    "SAF.PA": IssuerInfo(
        ticker="SAF.PA",
        yf_primary="SAF.PA",
        trading_currency="EUR",
        reporting_currency="EUR",
        sec_filer=False,
        fx_pair="EURUSD=X",
        fx_quote_mode="USD_PER_CCY",
        rf_benchmark="German 10Y Bund",
        rf_bounds=(0.015, 0.045),
        default_fye_mmdd="1231",
    ),
    "AIR.PA": IssuerInfo(
        ticker="AIR.PA",
        yf_primary="AIR.PA",
        trading_currency="EUR",
        reporting_currency="EUR",
        sec_filer=False,
        fx_pair="EURUSD=X",
        fx_quote_mode="USD_PER_CCY",
        rf_benchmark="German 10Y Bund",
        rf_bounds=(0.015, 0.045),
        default_fye_mmdd="1231",
    ),
    "ADYEN.AS": IssuerInfo(
        ticker="ADYEN.AS",
        yf_primary="ADYEN.AS",
        trading_currency="EUR",
        reporting_currency="EUR",
        sec_filer=False,
        fx_pair="EURUSD=X",
        fx_quote_mode="USD_PER_CCY",
        rf_benchmark="German 10Y Bund",
        rf_bounds=(0.015, 0.045),
        default_fye_mmdd="1231",
    ),
    "HRMS.PA": IssuerInfo(
        ticker="HRMS.PA",
        yf_primary="RMS.PA",
        trading_currency="EUR",
        reporting_currency="EUR",
        sec_filer=False,
        fx_pair="EURUSD=X",
        fx_quote_mode="USD_PER_CCY",
        rf_benchmark="German 10Y Bund",
        rf_bounds=(0.015, 0.045),
        default_fye_mmdd="1231",
    ),
    "SAP": IssuerInfo(
        ticker="SAP",
        yf_primary="SAP.DE",
        trading_currency="EUR",
        reporting_currency="EUR",
        sec_filer=True,
        yf_secondary="SAP",
        secondary_currency="USD",
        adr_ratio=1.0,
        fx_pair="EURUSD=X",
        fx_quote_mode="USD_PER_CCY",
        rf_benchmark="German 10Y Bund",
        rf_bounds=(0.015, 0.045),
    ),
    "SPOT": IssuerInfo(
        ticker="SPOT",
        yf_primary="SPOT",
        trading_currency="USD",
        reporting_currency="EUR",
        sec_filer=True,
        fx_pair="EURUSD=X",
        fx_quote_mode="USD_PER_CCY",
        rf_benchmark="US 10Y (^TNX) / EUR Bund",
        rf_bounds=(0.015, 0.055),
    ),
    "AZN": IssuerInfo(
        ticker="AZN",
        yf_primary="AZN.L",
        trading_currency="GBP",
        reporting_currency="USD",
        sec_filer=True,
        yf_secondary="AZN",
        secondary_currency="USD",
        adr_ratio=0.5,
        fx_pair="GBPUSD=X",
        fx_quote_mode="USD_PER_CCY",
        rf_benchmark="US 10Y (^TNX)",
        rf_bounds=(0.02, 0.065),
        yf_primary_pence=True,
    ),
    "CP": IssuerInfo(
        ticker="CP",
        yf_primary="CP.TO",
        trading_currency="CAD",
        reporting_currency="CAD",
        sec_filer=True,
        yf_secondary="CP",
        secondary_currency="USD",
        adr_ratio=1.0,
        fx_pair="CAD=X",
        fx_quote_mode="CCY_PER_USD",
        rf_benchmark="Canada 10Y GoC",
        rf_bounds=(0.02, 0.055),
    ),
    "KYCCF": IssuerInfo(
        ticker="KYCCF",
        yf_primary="6861.T",
        trading_currency="JPY",
        reporting_currency="JPY",
        sec_filer=False,
        yf_secondary="KYCCF",
        secondary_currency="USD",
        adr_ratio=1.0,
        fx_pair="JPY=X",
        fx_quote_mode="CCY_PER_USD",
        rf_benchmark="Japan 10Y JGB",
        rf_bounds=(0.005, 0.035),
        default_fye_mmdd="0320",
    ),
    "NSKFF": IssuerInfo(
        ticker="NSKFF",
        yf_primary="KOG.OL",
        trading_currency="NOK",
        reporting_currency="NOK",
        sec_filer=False,
        yf_secondary="NSKFF",
        secondary_currency="USD",
        adr_ratio=1.0,
        fx_pair="NOK=X",
        fx_quote_mode="CCY_PER_USD",
        rf_benchmark="Norway 10Y Gov",
        rf_bounds=(0.025, 0.055),
        default_fye_mmdd="1231",
    ),
    "BRK-A": IssuerInfo(
        ticker="BRK-A",
        yf_primary="BRK-A",
        trading_currency="USD",
        reporting_currency="USD",
        sec_filer=True,
        is_financial_or_reit=True,
        dual_class_secondary="BRK-B",
        dual_class_divisor=1500.0,
    ),
    # Financials, brokers, exchanges, asset managers, insurers, REITs where standard EV/BS checks need nuance
    "PGR": IssuerInfo(ticker="PGR", yf_primary="PGR", is_financial_or_reit=True),
    "SCHW": IssuerInfo(ticker="SCHW", yf_primary="SCHW", is_financial_or_reit=True),
    "BLK": IssuerInfo(
        ticker="BLK",
        yf_primary="BLK",
        is_financial_or_reit=True,
        cik="0002012383",
        predecessor_ciks=("0001364742",),
    ),
    "CME": IssuerInfo(ticker="CME", yf_primary="CME", is_financial_or_reit=True),
    "ICE": IssuerInfo(ticker="ICE", yf_primary="ICE", is_financial_or_reit=True),
    "EQIX": IssuerInfo(ticker="EQIX", yf_primary="EQIX", is_financial_or_reit=True),
    "PLD": IssuerInfo(ticker="PLD", yf_primary="PLD", is_financial_or_reit=True),
}


def get_issuer_info(
    ticker: str,
    manifest: dict | None = None,
    *,
    has_local_companyfacts: bool = False,
) -> IssuerInfo:
    """Resolve IssuerInfo from explicit registry, local SEC evidence, or default US SEC filer.

    Security boundary: `coverage_manifest.json` is declarative cross-check metadata only and
    can NEVER override trusted `sec_filer` or `is_financial_or_reit` flags.
    """
    key = ticker.upper()
    base = ISSUER_REGISTRY.get(key)
    if base is None:
        # Infer basic defaults for unseen international tickers via exchange suffix
        if key.endswith((".PA", ".AS", ".DE", ".MI", ".MC")):
            base = IssuerInfo(
                ticker=key,
                yf_primary=key,
                trading_currency="EUR",
                reporting_currency="EUR",
                sec_filer=False,
                fx_pair="EURUSD=X",
                fx_quote_mode="USD_PER_CCY",
                rf_benchmark="German 10Y Bund",
                rf_bounds=(0.015, 0.045),
            )
        elif key.endswith(".L"):
            base = IssuerInfo(
                ticker=key,
                yf_primary=key,
                trading_currency="GBP",
                reporting_currency="GBP",
                sec_filer=False,
                fx_pair="GBPUSD=X",
                fx_quote_mode="USD_PER_CCY",
                rf_benchmark="UK 10Y Gilt",
                rf_bounds=(0.025, 0.06),
                yf_primary_pence=True,
            )
        elif key.endswith(".T"):
            base = IssuerInfo(
                ticker=key,
                yf_primary=key,
                trading_currency="JPY",
                reporting_currency="JPY",
                sec_filer=False,
                fx_pair="JPY=X",
                fx_quote_mode="CCY_PER_USD",
                rf_benchmark="Japan 10Y JGB",
                rf_bounds=(0.005, 0.035),
            )
        elif key.endswith(".TO"):
            base = IssuerInfo(
                ticker=key,
                yf_primary=key,
                trading_currency="CAD",
                reporting_currency="CAD",
                sec_filer=True,
                fx_pair="CAD=X",
                fx_quote_mode="CCY_PER_USD",
                rf_benchmark="Canada 10Y GoC",
                rf_bounds=(0.02, 0.055),
            )
        else:
            base = IssuerInfo(ticker=key, yf_primary=key)

    trusted_sec_filer = bool(base.sec_filer or has_local_companyfacts)
    trusted_is_financial = bool(base.is_financial_or_reit)

    if not manifest:
        if trusted_sec_filer == base.sec_filer:
            return base
        return IssuerInfo(
            ticker=base.ticker,
            yf_primary=base.yf_primary,
            trading_currency=base.trading_currency,
            reporting_currency=base.reporting_currency,
            sec_filer=trusted_sec_filer,
            yf_secondary=base.yf_secondary,
            secondary_currency=base.secondary_currency,
            adr_ratio=base.adr_ratio,
            fx_pair=base.fx_pair,
            fx_quote_mode=base.fx_quote_mode,
            rf_benchmark=base.rf_benchmark,
            rf_bounds=base.rf_bounds,
            is_otc_only=base.is_otc_only,
            is_financial_or_reit=trusted_is_financial,
            yf_primary_pence=base.yf_primary_pence,
            dual_class_secondary=base.dual_class_secondary,
            dual_class_divisor=base.dual_class_divisor,
            default_fye_mmdd=base.default_fye_mmdd,
            cik=base.cik,
            predecessor_ciks=base.predecessor_ciks,
        )

    return IssuerInfo(
        ticker=key,
        yf_primary=str(manifest.get("primary_listing") or base.yf_primary),
        trading_currency=str(manifest.get("trading_currency") or base.trading_currency).upper(),
        reporting_currency=str(manifest.get("reporting_currency") or base.reporting_currency).upper(),
        sec_filer=trusted_sec_filer,
        yf_secondary=manifest.get("adr_ticker", base.yf_secondary),
        secondary_currency=manifest.get("secondary_currency", base.secondary_currency),
        adr_ratio=float(manifest["adr_ratio"]) if manifest.get("adr_ratio") is not None else base.adr_ratio,
        fx_pair=manifest.get("fx_pair", base.fx_pair),
        fx_quote_mode=manifest.get("fx_quote_mode", base.fx_quote_mode),
        rf_benchmark=manifest.get("rf_benchmark", base.rf_benchmark),
        rf_bounds=base.rf_bounds,
        is_otc_only=base.is_otc_only,
        is_financial_or_reit=trusted_is_financial,
        yf_primary_pence=bool(manifest.get("yf_primary_pence", base.yf_primary_pence)),
        dual_class_secondary=base.dual_class_secondary,
        dual_class_divisor=base.dual_class_divisor,
        default_fye_mmdd=manifest.get("fiscal_year_end", base.default_fye_mmdd),
        cik=base.cik,
        predecessor_ciks=base.predecessor_ciks,
    )
