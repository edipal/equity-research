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
    # "CCY_PER_USD" if fx_pair quotes foreign ccy per 1 USD (TWD=X, CAD=X, JPY=X, NOK=X),
    # "CROSS_RATE" if fx_pair is a non-USD 6-char cross quoting QUOTE per 1 BASE (EURSEK=X, EURPLN=X)
    fx_quote_mode: str | None = None
    # Optional dedicated ADR/secondary parity FX pair when reporting_currency != secondary_currency
    # (e.g., BABA/BIDU/TCEHY/BYDDF report in CNY via fx_pair="CNY=X" while HKEX secondaries trade in HKD)
    adr_fx_pair: str | None = None
    adr_fx_quote_mode: str | None = None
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
    # Scale denominator in which audited_value and known_buggy_vendor_value are expressed:
    # None for per-share/unitless metrics (e.g., Diluted EPS); 1_000_000.0 for millions-denominated monetary figures.
    unit_scale: float | None = None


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
        unit_scale=None,
    ),
    ("BAYRY", "is", "operating_income", 2023): VendorErratum(
        audited_value=612.0,
        known_buggy_vendor_value=426.0,
        vendor_source="yfinance:BAYN.DE:EBIT",
        citation=(
            "Bayer AG Annual Report 2025 (audited IFRS, published 2026-03-04): "
            "statutory FY2023 IFRS EBIT = EUR 612M; Yahoo Finance EBIT (EUR 426M) "
            "includes non-operating financial items and Operating Income (EUR 8,036M) "
            "excludes litigation/impairment special items"
        ),
        unit_scale=1_000_000.0,
    ),
    ("BAYRY", "is", "operating_income", 2024): VendorErratum(
        audited_value=-71.0,
        known_buggy_vendor_value=3327.0,
        vendor_source="yfinance:BAYN.DE:Operating Income",
        citation=(
            "Bayer AG Annual Report 2025 (audited IFRS, published 2026-03-04): "
            "statutory FY2024 IFRS EBIT = EUR -71M; Yahoo Finance Operating Income "
            "(EUR 3,327M) excludes special items and EBIT (EUR 24M) includes non-operating "
            "financial items"
        ),
        unit_scale=1_000_000.0,
    ),
    ("BAYRY", "is", "operating_income", 2025): VendorErratum(
        audited_value=-1077.0,
        known_buggy_vendor_value=-864.0,
        vendor_source="yfinance:BAYN.DE:EBIT",
        citation=(
            "Bayer AG Annual Report 2025 (audited IFRS, published 2026-03-04): "
            "statutory FY2025 IFRS EBIT = EUR -1,077M; Yahoo Finance EBIT (EUR -864M) "
            "includes non-operating financial items and Operating Income (EUR 6,139M) "
            "excludes special items"
        ),
        unit_scale=1_000_000.0,
    ),
    ("MAERSKA.CO", "is", "operating_income", 2023): VendorErratum(
        audited_value=3934.0,
        known_buggy_vendor_value=5133.0,
        vendor_source="yfinance:MAERSK-A.CO:EBIT",
        citation=(
            "A.P. Moller - Maersk Annual Report 2024 (audited IFRS, published 2025-02-06): "
            "statutory FY2023 IFRS EBIT (Profit before financial items) = USD 3,934M "
            "(also corroborated by yfinance Cash Flow starting line USD 3,934M); "
            "Yahoo Finance IS EBIT (USD 5,133M) adds financial income while Operating Income "
            "(USD 3,034M) omits JV/associate share and asset-sale gains"
        ),
        unit_scale=1_000_000.0,
    ),
    ("MAERSKA.CO", "is", "operating_income", 2024): VendorErratum(
        audited_value=6499.0,
        known_buggy_vendor_value=5963.0,
        vendor_source="yfinance:MAERSK-A.CO:Operating Income",
        citation=(
            "A.P. Moller - Maersk Annual Report 2024 / 2025 (audited IFRS): "
            "statutory FY2024 IFRS EBIT (Profit before financial items) = USD 6,499M; "
            "Yahoo Finance Operating Income (USD 5,963M) omits JV/associate share and "
            "asset-sale gains"
        ),
        unit_scale=1_000_000.0,
    ),
    ("MAERSKA.CO", "is", "operating_income", 2025): VendorErratum(
        audited_value=3500.0,
        known_buggy_vendor_value=2913.0,
        vendor_source="yfinance:MAERSK-A.CO:Operating Income",
        citation=(
            "A.P. Moller - Maersk Annual Report 2025 (audited IFRS, published 2026-02-05) & "
            "Q3 2026 Interim Report (published 2026-11-05): statutory FY2025 IFRS EBIT "
            "(Profit before financial items) = USD 3,500M (corroborated by yfinance Cash Flow "
            "starting line USD 3,500M); Yahoo Finance Operating Income (USD 2,913M) omits "
            "JV/associate share and asset-sale gains"
        ),
        unit_scale=1_000_000.0,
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
    # B-Tier SEC reorg & share-class aliases
    "XOM": IssuerInfo(
        ticker="XOM",
        yf_primary="XOM",
        sec_filer=True,
        cik="0002115436",
        predecessor_ciks=("0000034088",),
    ),
    "MKCV": IssuerInfo(
        ticker="MKCV",
        yf_primary="MKC",
        trading_currency="USD",
        reporting_currency="USD",
        sec_filer=True,
        cik="0000063754",
    ),
    # B-Tier international, non-SEC, and watchlist-alias issuers
    "NTDOY": IssuerInfo(
        ticker="NTDOY", yf_primary="7974.T", trading_currency="JPY", reporting_currency="JPY",
        sec_filer=False, yf_secondary="NTDOY", secondary_currency="USD", adr_ratio=0.25,
        fx_pair="JPY=X", fx_quote_mode="CCY_PER_USD", rf_benchmark="Japan 10Y JGB",
        rf_bounds=(0.005, 0.035), default_fye_mmdd="0331",
    ),
    "TCEHY": IssuerInfo(
        ticker="TCEHY", yf_primary="TCEHY", trading_currency="USD", reporting_currency="CNY",
        sec_filer=False, yf_secondary="0700.HK", secondary_currency="HKD", adr_ratio=1.0,
        fx_pair="CNY=X", fx_quote_mode="CCY_PER_USD",
        adr_fx_pair="HKD=X", adr_fx_quote_mode="CCY_PER_USD",
        rf_benchmark="China/HK 10Y",
        rf_bounds=(0.015, 0.055), default_fye_mmdd="1231",
    ),
    "UMG.AS": IssuerInfo(
        ticker="UMG.AS", yf_primary="UMG.AS", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="German 10Y Bund", rf_bounds=(0.015, 0.045), default_fye_mmdd="1231",
    ),
    "LVMH.PA": IssuerInfo(
        ticker="LVMH.PA", yf_primary="MC.PA", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="German 10Y Bund", rf_bounds=(0.015, 0.045), default_fye_mmdd="1231",
    ),
    "CNSWF": IssuerInfo(
        ticker="CNSWF", yf_primary="CNSWF", trading_currency="USD", reporting_currency="USD",
        sec_filer=False, yf_secondary="CSU.TO", secondary_currency="CAD", adr_ratio=1.0,
        fx_pair="CAD=X", fx_quote_mode="CCY_PER_USD", rf_benchmark="US/Canada 10Y",
        rf_bounds=(0.02, 0.065), default_fye_mmdd="1231",
    ),
    "IBE": IssuerInfo(
        ticker="IBE", yf_primary="IBE.MC", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="Eurozone/Spain 10Y", rf_bounds=(0.015, 0.05), default_fye_mmdd="1231",
    ),
    "BAES.L": IssuerInfo(
        ticker="BAES.L", yf_primary="BA.L", trading_currency="GBP", reporting_currency="GBP",
        sec_filer=False, fx_pair="GBPUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="UK 10Y Gilt", rf_bounds=(0.025, 0.06), yf_primary_pence=True, default_fye_mmdd="1231",
    ),
    "RYCEY": IssuerInfo(
        ticker="RYCEY", yf_primary="RR.L", trading_currency="GBP", reporting_currency="GBP",
        sec_filer=False, yf_secondary="RYCEY", secondary_currency="USD", adr_ratio=1.0,
        fx_pair="GBPUSD=X", fx_quote_mode="USD_PER_CCY", rf_benchmark="UK 10Y Gilt",
        rf_bounds=(0.025, 0.06), yf_primary_pence=True, default_fye_mmdd="1231",
    ),
    "MTXGN.DE": IssuerInfo(
        ticker="MTXGN.DE", yf_primary="MTX.DE", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="German 10Y Bund", rf_bounds=(0.015, 0.045), default_fye_mmdd="1231",
    ),
    "DNP.WA": IssuerInfo(
        ticker="DNP.WA", yf_primary="DNP.WA", trading_currency="PLN", reporting_currency="PLN",
        sec_filer=False, fx_pair="EURPLN=X", fx_quote_mode="CROSS_RATE",
        rf_benchmark="Poland 10Y Gov", rf_bounds=(0.035, 0.075), default_fye_mmdd="1231",
    ),
    "NEKG.DE": IssuerInfo(
        ticker="NEKG.DE", yf_primary="NEM.DE", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="German 10Y Bund", rf_bounds=(0.015, 0.045), default_fye_mmdd="1231",
    ),
    "SATG.DE": IssuerInfo(
        ticker="SATG.DE", yf_primary="SRT.DE", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="German 10Y Bund", rf_bounds=(0.015, 0.045), default_fye_mmdd="1231",
    ),
    "RO.S": IssuerInfo(
        ticker="RO.S", yf_primary="RO.SW", trading_currency="CHF", reporting_currency="CHF",
        sec_filer=False, fx_pair="CHF=X", fx_quote_mode="CCY_PER_USD",
        rf_benchmark="Swiss 10Y Gov", rf_bounds=(0.002, 0.03), default_fye_mmdd="1231",
    ),
    "AM.PA": IssuerInfo(
        ticker="AM.PA", yf_primary="AM.PA", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="French/German 10Y", rf_bounds=(0.015, 0.045), default_fye_mmdd="1231",
    ),
    "NSRGF": IssuerInfo(
        ticker="NSRGF", yf_primary="NESN.SW", trading_currency="CHF", reporting_currency="CHF",
        sec_filer=False, yf_secondary="NSRGF", secondary_currency="USD", adr_ratio=1.0,
        fx_pair="CHF=X", fx_quote_mode="CCY_PER_USD", rf_benchmark="Swiss 10Y Gov",
        rf_bounds=(0.002, 0.03), default_fye_mmdd="1231",
    ),
    "DASTY": IssuerInfo(
        ticker="DASTY", yf_primary="DSY.PA", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, yf_secondary="DASTY", secondary_currency="USD", adr_ratio=1.0,
        fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY", rf_benchmark="French/German 10Y",
        rf_bounds=(0.015, 0.045), default_fye_mmdd="1231",
    ),
    "RHMG": IssuerInfo(
        ticker="RHMG", yf_primary="RHM.DE", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="German 10Y Bund", rf_bounds=(0.015, 0.045), default_fye_mmdd="1231",
    ),
    "SAABB.ST": IssuerInfo(
        ticker="SAABB.ST", yf_primary="SAAB-B.ST", trading_currency="SEK", reporting_currency="SEK",
        sec_filer=False, fx_pair="SEK=X", fx_quote_mode="CCY_PER_USD",
        rf_benchmark="Sweden 10Y Gov", rf_bounds=(0.015, 0.045), default_fye_mmdd="1231",
    ),
    "E3G1.F": IssuerInfo(
        ticker="E3G1.F", yf_primary="E3G1.F", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="German/Sweden 10Y", rf_bounds=(0.015, 0.045), default_fye_mmdd="1231",
    ),
    "RBGLY": IssuerInfo(
        ticker="RBGLY", yf_primary="RKT.L", trading_currency="GBP", reporting_currency="GBP",
        sec_filer=False, yf_secondary="RBGLY", secondary_currency="USD", adr_ratio=0.2,
        fx_pair="GBPUSD=X", fx_quote_mode="USD_PER_CCY", rf_benchmark="UK 10Y Gilt",
        rf_bounds=(0.025, 0.06), yf_primary_pence=True, default_fye_mmdd="1231",
    ),
    "SMMNY": IssuerInfo(
        ticker="SMMNY", yf_primary="SHL.DE", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, yf_secondary="SMMNY", secondary_currency="USD", adr_ratio=0.5,
        fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY", rf_benchmark="German 10Y Bund",
        rf_bounds=(0.015, 0.045), default_fye_mmdd="0930",
    ),
    "BYDDF": IssuerInfo(
        ticker="BYDDF", yf_primary="BYDDF", trading_currency="USD", reporting_currency="CNY",
        sec_filer=False, yf_secondary="1211.HK", secondary_currency="HKD", adr_ratio=1.0,
        fx_pair="CNY=X", fx_quote_mode="CCY_PER_USD",
        adr_fx_pair="HKD=X", adr_fx_quote_mode="CCY_PER_USD",
        rf_benchmark="China/US 10Y",
        rf_bounds=(0.015, 0.055), default_fye_mmdd="1231",
    ),
    "ADDDF": IssuerInfo(
        ticker="ADDDF", yf_primary="ADS.DE", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, yf_secondary="ADDDF", secondary_currency="USD", adr_ratio=1.0,
        fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY", rf_benchmark="German 10Y Bund",
        rf_bounds=(0.015, 0.045), default_fye_mmdd="1231",
    ),
    "QTCOM.HE": IssuerInfo(
        ticker="QTCOM.HE", yf_primary="QTCOM.HE", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="Finland/German 10Y", rf_bounds=(0.015, 0.045), default_fye_mmdd="1231",
    ),
    "ELGG": IssuerInfo(
        ticker="ELGG", yf_primary="ELG.DE", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="German 10Y Bund", rf_bounds=(0.015, 0.045), default_fye_mmdd="1231",
    ),
    "PROSY": IssuerInfo(
        ticker="PROSY", yf_primary="PROSY", trading_currency="USD", reporting_currency="USD",
        sec_filer=False, fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY", rf_benchmark="US/EUR 10Y",
        rf_bounds=(0.015, 0.065), default_fye_mmdd="0331",
    ),
    "KDDIY": IssuerInfo(
        ticker="KDDIY", yf_primary="9433.T", trading_currency="JPY", reporting_currency="JPY",
        sec_filer=False, yf_secondary="KDDIY", secondary_currency="USD", adr_ratio=1.0,
        fx_pair="JPY=X", fx_quote_mode="CCY_PER_USD", rf_benchmark="Japan 10Y JGB",
        rf_bounds=(0.005, 0.035), default_fye_mmdd="0331",
    ),
    "LDOF.MI": IssuerInfo(
        ticker="LDOF.MI", yf_primary="LDO.MI", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="Italy/German 10Y", rf_bounds=(0.015, 0.05), default_fye_mmdd="1231",
    ),
    "MTLNR": IssuerInfo(
        ticker="MTLNR", yf_primary="MTLN.L", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="Greece/Eurozone 10Y", rf_bounds=(0.015, 0.05), default_fye_mmdd="1231",
    ),
    "GSK.L": IssuerInfo(
        ticker="GSK.L", yf_primary="GSK.L", trading_currency="GBP", reporting_currency="GBP",
        sec_filer=True, yf_secondary="GSK", secondary_currency="USD", adr_ratio=2.0,
        fx_pair="GBPUSD=X", fx_quote_mode="USD_PER_CCY", rf_benchmark="UK 10Y Gilt",
        rf_bounds=(0.025, 0.06), yf_primary_pence=True, default_fye_mmdd="1231",
        cik="0001131399",
    ),
    "BAWG.VI": IssuerInfo(
        ticker="BAWG.VI", yf_primary="BG.VI", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, is_financial_or_reit=True, fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="Austria/German 10Y", rf_bounds=(0.015, 0.045), default_fye_mmdd="1231",
    ),
    # B-Tier banks, insurers, asset managers, and REITs
    "JPM": IssuerInfo(ticker="JPM", yf_primary="JPM", is_financial_or_reit=True),
    "BAC": IssuerInfo(ticker="BAC", yf_primary="BAC", is_financial_or_reit=True),
    "WFC": IssuerInfo(ticker="WFC", yf_primary="WFC", is_financial_or_reit=True),
    "USB": IssuerInfo(ticker="USB", yf_primary="USB", is_financial_or_reit=True),
    "COF": IssuerInfo(ticker="COF", yf_primary="COF", is_financial_or_reit=True),
    "C": IssuerInfo(ticker="C", yf_primary="C", is_financial_or_reit=True),
    "TD": IssuerInfo(
        ticker="TD", yf_primary="TD.TO", trading_currency="CAD", reporting_currency="CAD",
        sec_filer=True, is_financial_or_reit=True, yf_secondary="TD", secondary_currency="USD",
        adr_ratio=1.0, fx_pair="CAD=X", fx_quote_mode="CCY_PER_USD",
        rf_benchmark="Canada 10Y GoC", rf_bounds=(0.02, 0.055),
    ),
    "BMO": IssuerInfo(
        ticker="BMO", yf_primary="BMO.TO", trading_currency="CAD", reporting_currency="CAD",
        sec_filer=True, is_financial_or_reit=True, yf_secondary="BMO", secondary_currency="USD",
        adr_ratio=1.0, fx_pair="CAD=X", fx_quote_mode="CCY_PER_USD",
        rf_benchmark="Canada 10Y GoC", rf_bounds=(0.02, 0.055),
    ),
    "KSPI": IssuerInfo(
        ticker="KSPI", yf_primary="KSPI", trading_currency="USD", reporting_currency="KZT",
        sec_filer=True, is_financial_or_reit=True, fx_pair="KZT=X", fx_quote_mode="CCY_PER_USD",
    ),
    "SU": IssuerInfo(
        ticker="SU", yf_primary="SU.TO", trading_currency="CAD", reporting_currency="CAD",
        sec_filer=True, yf_secondary="SU", secondary_currency="USD", adr_ratio=1.0,
        fx_pair="CAD=X", fx_quote_mode="CCY_PER_USD", rf_benchmark="Canada 10Y GoC",
        rf_bounds=(0.02, 0.055),
    ),
    "STT": IssuerInfo(ticker="STT", yf_primary="STT", is_financial_or_reit=True),
    "NTRS": IssuerInfo(ticker="NTRS", yf_primary="NTRS", is_financial_or_reit=True),
    "PJT": IssuerInfo(ticker="PJT", yf_primary="PJT", is_financial_or_reit=True),
    "HLNE": IssuerInfo(ticker="HLNE", yf_primary="HLNE", is_financial_or_reit=True),
    "BN": IssuerInfo(ticker="BN", yf_primary="BN", is_financial_or_reit=True),
    "CB": IssuerInfo(ticker="CB", yf_primary="CB", is_financial_or_reit=True),
    "ERIE": IssuerInfo(ticker="ERIE", yf_primary="ERIE", is_financial_or_reit=True),
    "AMT": IssuerInfo(ticker="AMT", yf_primary="AMT", is_financial_or_reit=True),
    "DLR": IssuerInfo(ticker="DLR", yf_primary="DLR", is_financial_or_reit=True),
    # C-Tier non-SEC European/UK/Canadian/Nordic IFRS issuers & aliases
    "HAGG.DE": IssuerInfo(
        ticker="HAGG.DE", yf_primary="HAG.DE", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="German 10Y Bund", rf_bounds=(0.015, 0.045), default_fye_mmdd="1231",
    ),
    "TKMS.F": IssuerInfo(
        ticker="TKMS.F", yf_primary="TKMS.DE", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="German 10Y Bund", rf_bounds=(0.015, 0.045), default_fye_mmdd="0930",
    ),
    "AFXG.DE": IssuerInfo(
        ticker="AFXG.DE", yf_primary="AFX.DE", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="German 10Y Bund", rf_bounds=(0.015, 0.045), default_fye_mmdd="0930",
    ),
    "CTZ.V": IssuerInfo(
        ticker="CTZ.V", yf_primary="CTZ.V", trading_currency="CAD", reporting_currency="CAD",
        sec_filer=False, fx_pair="CAD=X", fx_quote_mode="CCY_PER_USD",
        rf_benchmark="Canada 10Y GoC", rf_bounds=(0.02, 0.055), default_fye_mmdd="1031",
    ),
    "P911.DE": IssuerInfo(
        ticker="P911.DE", yf_primary="P911.DE", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="German 10Y Bund", rf_bounds=(0.015, 0.045), default_fye_mmdd="1231",
    ),
    "TELNY": IssuerInfo(
        ticker="TELNY", yf_primary="TEL.OL", trading_currency="NOK", reporting_currency="NOK",
        sec_filer=False, yf_secondary="TELNY", secondary_currency="USD", adr_ratio=1.0,
        fx_pair="NOK=X", fx_quote_mode="CCY_PER_USD",
        rf_benchmark="Norway 10Y Govt", rf_bounds=(0.02, 0.055), default_fye_mmdd="1231",
    ),
    "IMBBY": IssuerInfo(
        ticker="IMBBY", yf_primary="IMB.L", trading_currency="GBP", reporting_currency="GBP",
        sec_filer=False, yf_secondary="IMBBY", secondary_currency="USD", adr_ratio=1.0,
        fx_pair="GBPUSD=X", fx_quote_mode="USD_PER_CCY", rf_benchmark="UK 10Y Gilt",
        rf_bounds=(0.025, 0.06), yf_primary_pence=True, default_fye_mmdd="0930",
    ),
    "BNRGn": IssuerInfo(
        ticker="BNRGn", yf_primary="BNR.DE", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="German 10Y Bund", rf_bounds=(0.015, 0.045), default_fye_mmdd="1231",
    ),
    "BDRBF": IssuerInfo(
        ticker="BDRBF", yf_primary="BDRBF", trading_currency="USD", reporting_currency="USD",
        sec_filer=False, is_otc_only=True, default_fye_mmdd="1231",
    ),
    "QQ.L": IssuerInfo(
        ticker="QQ.L", yf_primary="QQ.L", trading_currency="GBP", reporting_currency="GBP",
        sec_filer=False, fx_pair="GBPUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="UK 10Y Gilt", rf_bounds=(0.025, 0.06), yf_primary_pence=True,
        default_fye_mmdd="0331",
    ),
    "OMVV.F": IssuerInfo(
        ticker="OMVV.F", yf_primary="OMV.VI", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="Austria/German 10Y", rf_bounds=(0.015, 0.05), default_fye_mmdd="1231",
    ),
    "BC8G": IssuerInfo(
        ticker="BC8G", yf_primary="BC8.DE", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="German 10Y Bund", rf_bounds=(0.015, 0.045), default_fye_mmdd="1231",
    ),
    # Watchlist OTC ordinary alias (1:1) mapped to XETRA primary BAS.DE (matches ADDDF/NSRGF/KYCCF convention)
    "BFFAF": IssuerInfo(
        ticker="BFFAF", yf_primary="BAS.DE", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, yf_secondary="BFFAF", secondary_currency="USD", adr_ratio=1.0,
        fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="German 10Y Bund", rf_bounds=(0.015, 0.045), default_fye_mmdd="1231",
    ),
    "BMWG": IssuerInfo(
        ticker="BMWG", yf_primary="BMW.DE", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="German 10Y Bund", rf_bounds=(0.015, 0.045), default_fye_mmdd="1231",
    ),
    "M7UG.DE": IssuerInfo(
        ticker="M7UG.DE", yf_primary="M7U.DE", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="German 10Y Bund", rf_bounds=(0.015, 0.045), default_fye_mmdd="1231",
    ),
    "BETSb.ST": IssuerInfo(
        ticker="BETSb.ST", yf_primary="BETS-B.ST", trading_currency="SEK", reporting_currency="EUR",
        sec_filer=False, fx_pair="EURSEK=X", fx_quote_mode="CROSS_RATE",
        rf_benchmark="Sweden/EUR 10Y", rf_bounds=(0.015, 0.05), default_fye_mmdd="1231",
    ),
    "KAMBI.ST": IssuerInfo(
        ticker="KAMBI.ST", yf_primary="KAMBI.ST", trading_currency="SEK", reporting_currency="EUR",
        sec_filer=False, fx_pair="EURSEK=X", fx_quote_mode="CROSS_RATE",
        rf_benchmark="Sweden/EUR 10Y", rf_bounds=(0.015, 0.05), default_fye_mmdd="1231",
    ),
    "MAERSKa.CO": IssuerInfo(
        ticker="MAERSKa.CO", yf_primary="MAERSK-A.CO", trading_currency="DKK", reporting_currency="USD",
        sec_filer=False, fx_pair="DKK=X", fx_quote_mode="CCY_PER_USD",
        rf_benchmark="Denmark/US 10Y", rf_bounds=(0.015, 0.055), default_fye_mmdd="1231",
    ),
    "MBGn": IssuerInfo(
        ticker="MBGn", yf_primary="MBG.DE", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="German 10Y Bund", rf_bounds=(0.015, 0.045), default_fye_mmdd="1231",
    ),
    "BAYRY": IssuerInfo(
        ticker="BAYRY", yf_primary="BAYN.DE", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, yf_secondary="BAYRY", secondary_currency="USD", adr_ratio=0.25,
        fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="German 10Y Bund", rf_bounds=(0.015, 0.045), default_fye_mmdd="1231",
    ),
    "TMV": IssuerInfo(
        ticker="TMV", yf_primary="TMV.DE", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="German 10Y Bund", rf_bounds=(0.015, 0.045), default_fye_mmdd="1231",
    ),
    # Watchlist alias maps to Volkswagen's DAX-indexed liquid preference share VOW3.DE
    # (voting ordinary VOW.DE / Refinitiv VOWG.DE trades at a separate class spread)
    "VOWG": IssuerInfo(
        ticker="VOWG", yf_primary="VOW3.DE", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="German 10Y Bund", rf_bounds=(0.015, 0.045), default_fye_mmdd="1231",
    ),
    "LXSG": IssuerInfo(
        ticker="LXSG", yf_primary="LXS.DE", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=False, fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY",
        rf_benchmark="German 10Y Bund", rf_bounds=(0.015, 0.045), default_fye_mmdd="1231",
    ),
    # C-Tier SEC foreign private issuers, dual-listed ADRs, share-class aliases & financial/REIT issuers
    "ENB": IssuerInfo(
        ticker="ENB", yf_primary="ENB.TO", trading_currency="CAD", reporting_currency="CAD",
        sec_filer=True, yf_secondary="ENB", secondary_currency="USD", adr_ratio=1.0,
        fx_pair="CAD=X", fx_quote_mode="CCY_PER_USD", rf_benchmark="Canada 10Y GoC",
        rf_bounds=(0.02, 0.055), cik="0000895728",
    ),
    "BF-B": IssuerInfo(ticker="BF-B", yf_primary="BF-B", cik="0000014693"),
    "BABA": IssuerInfo(
        ticker="BABA", yf_primary="BABA", trading_currency="USD", reporting_currency="CNY",
        sec_filer=True, yf_secondary="9988.HK", secondary_currency="HKD", adr_ratio=8.0,
        fx_pair="CNY=X", fx_quote_mode="CCY_PER_USD",
        adr_fx_pair="HKD=X", adr_fx_quote_mode="CCY_PER_USD",
        cik="0001577552",
    ),
    "PDD": IssuerInfo(
        ticker="PDD", yf_primary="PDD", trading_currency="USD", reporting_currency="CNY",
        sec_filer=True, adr_ratio=4.0, fx_pair="CNY=X", fx_quote_mode="CCY_PER_USD",
        cik="0001737806",
    ),
    "RCI": IssuerInfo(
        ticker="RCI", yf_primary="RCI", trading_currency="USD", reporting_currency="CAD",
        sec_filer=True, yf_secondary="RCI-B.TO", secondary_currency="CAD", adr_ratio=1.0,
        fx_pair="CAD=X", fx_quote_mode="CCY_PER_USD", cik="0000733099",
    ),
    "PBR": IssuerInfo(
        ticker="PBR", yf_primary="PBR", trading_currency="USD", reporting_currency="USD",
        sec_filer=True, adr_ratio=2.0, cik="0001119639",
    ),
    "CM": IssuerInfo(
        ticker="CM", yf_primary="CM.TO", trading_currency="CAD", reporting_currency="CAD",
        sec_filer=True, is_financial_or_reit=True, yf_secondary="CM", secondary_currency="USD",
        adr_ratio=1.0, fx_pair="CAD=X", fx_quote_mode="CCY_PER_USD",
        rf_benchmark="Canada 10Y GoC", rf_bounds=(0.02, 0.055), default_fye_mmdd="1031",
        cik="0001045520",
    ),
    "BP": IssuerInfo(
        ticker="BP", yf_primary="BP", trading_currency="USD", reporting_currency="USD",
        sec_filer=True, adr_ratio=6.0, cik="0000313807",
    ),
    # Watchlist OTC alias for Equinor ASA; defaults to liquid 1:1 NYSE ADR EQNR (USD/USD) as primary proxy.
    # Pink-sheet OTC STOHF prints can diverge >1.5% from EQNR; models quoting OTC STOHF directly should set
    # primary_listing="STOHF" in coverage_manifest.json.
    "STOHF": IssuerInfo(
        ticker="STOHF", yf_primary="EQNR", trading_currency="USD", reporting_currency="USD",
        sec_filer=True, cik="0001140625",
    ),
    "DOO.TO": IssuerInfo(
        ticker="DOO.TO", yf_primary="DOO.TO", trading_currency="CAD", reporting_currency="CAD",
        sec_filer=True, fx_pair="CAD=X", fx_quote_mode="CCY_PER_USD",
        rf_benchmark="Canada 10Y GoC", rf_bounds=(0.02, 0.055), default_fye_mmdd="0131",
        cik="0001748797",
    ),
    "BCE": IssuerInfo(
        ticker="BCE", yf_primary="BCE.TO", trading_currency="CAD", reporting_currency="CAD",
        sec_filer=True, yf_secondary="BCE", secondary_currency="USD", adr_ratio=1.0,
        fx_pair="CAD=X", fx_quote_mode="CCY_PER_USD", rf_benchmark="Canada 10Y GoC",
        rf_bounds=(0.02, 0.055), cik="0000718940",
    ),
    "BNS": IssuerInfo(
        ticker="BNS", yf_primary="BNS.TO", trading_currency="CAD", reporting_currency="CAD",
        sec_filer=True, is_financial_or_reit=True, yf_secondary="BNS", secondary_currency="USD",
        adr_ratio=1.0, fx_pair="CAD=X", fx_quote_mode="CCY_PER_USD",
        rf_benchmark="Canada 10Y GoC", rf_bounds=(0.02, 0.055), default_fye_mmdd="1031",
        cik="0000009631",
    ),
    "PHG": IssuerInfo(
        ticker="PHG", yf_primary="PHIA.AS", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=True, yf_secondary="PHG", secondary_currency="USD", adr_ratio=1.0,
        fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY", rf_benchmark="Eurozone/German 10Y",
        rf_bounds=(0.015, 0.045), cik="0000313216",
    ),
    "TU": IssuerInfo(
        ticker="TU", yf_primary="T.TO", trading_currency="CAD", reporting_currency="CAD",
        sec_filer=True, yf_secondary="TU", secondary_currency="USD", adr_ratio=1.0,
        fx_pair="CAD=X", fx_quote_mode="CCY_PER_USD", rf_benchmark="Canada 10Y GoC",
        rf_bounds=(0.02, 0.055), cik="0000868675",
    ),
    "DCBO.TO": IssuerInfo(
        ticker="DCBO.TO", yf_primary="DCBO.TO", trading_currency="CAD", reporting_currency="USD",
        sec_filer=True, yf_secondary="DCBO", secondary_currency="USD", adr_ratio=1.0,
        fx_pair="CAD=X", fx_quote_mode="CCY_PER_USD", rf_benchmark="Canada 10Y GoC",
        rf_bounds=(0.02, 0.055), cik="0001829959",
    ),
    "FMS": IssuerInfo(
        ticker="FMS", yf_primary="FME.DE", trading_currency="EUR", reporting_currency="EUR",
        sec_filer=True, yf_secondary="FMS", secondary_currency="USD", adr_ratio=0.5,
        fx_pair="EURUSD=X", fx_quote_mode="USD_PER_CCY", rf_benchmark="German 10Y Bund",
        rf_bounds=(0.015, 0.045), cik="0001333141",
    ),
    "OTEX.TO": IssuerInfo(
        ticker="OTEX.TO", yf_primary="OTEX.TO", trading_currency="CAD", reporting_currency="USD",
        sec_filer=True, yf_secondary="OTEX", secondary_currency="USD", adr_ratio=1.0,
        fx_pair="CAD=X", fx_quote_mode="CCY_PER_USD", rf_benchmark="Canada 10Y GoC",
        rf_bounds=(0.02, 0.055), default_fye_mmdd="0630", cik="0001002638",
    ),
    "GRVY": IssuerInfo(
        ticker="GRVY", yf_primary="GRVY", trading_currency="USD", reporting_currency="KRW",
        sec_filer=True, adr_ratio=1.0, fx_pair="KRW=X", fx_quote_mode="CCY_PER_USD",
        cik="0001313310",
    ),
    "BIDU": IssuerInfo(
        ticker="BIDU", yf_primary="BIDU", trading_currency="USD", reporting_currency="CNY",
        sec_filer=True, yf_secondary="9888.HK", secondary_currency="HKD", adr_ratio=8.0,
        fx_pair="CNY=X", fx_quote_mode="CCY_PER_USD",
        adr_fx_pair="HKD=X", adr_fx_quote_mode="CCY_PER_USD",
        cik="0001329099",
    ),
    "GOOS": IssuerInfo(
        ticker="GOOS", yf_primary="GOOS.TO", trading_currency="CAD", reporting_currency="CAD",
        sec_filer=True, yf_secondary="GOOS", secondary_currency="USD", adr_ratio=1.0,
        fx_pair="CAD=X", fx_quote_mode="CCY_PER_USD", rf_benchmark="Canada 10Y GoC",
        rf_bounds=(0.02, 0.055), default_fye_mmdd="0331", cik="0001690511",
    ),
    "O": IssuerInfo(ticker="O", yf_primary="O", is_financial_or_reit=True, cik="0000726728"),
    "TROW": IssuerInfo(ticker="TROW", yf_primary="TROW", is_financial_or_reit=True, cik="0001113169"),
    "HOOD": IssuerInfo(ticker="HOOD", yf_primary="HOOD", is_financial_or_reit=True, cik="0001783879"),
    "COIN": IssuerInfo(ticker="COIN", yf_primary="COIN", is_financial_or_reit=True, cik="0001679788"),
    "CNC": IssuerInfo(ticker="CNC", yf_primary="CNC", is_financial_or_reit=True, cik="0001071739"),
}

# Case-insensitive lookup index so mixed-case canonical keys (e.g., BNRGn, BETSb.ST, MAERSKa.CO, MBGn) resolve reliably.
_REGISTRY_BY_UPPER: dict[str, IssuerInfo] = {k.upper(): v for k, v in ISSUER_REGISTRY.items()}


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
    base = _REGISTRY_BY_UPPER.get(key)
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
            adr_fx_pair=base.adr_fx_pair,
            adr_fx_quote_mode=base.adr_fx_quote_mode,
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
        adr_fx_pair=manifest.get("adr_fx_pair", base.adr_fx_pair),
        adr_fx_quote_mode=manifest.get("adr_fx_quote_mode", base.adr_fx_quote_mode),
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
