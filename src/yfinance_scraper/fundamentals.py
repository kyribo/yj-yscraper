"""Scraper fundamental saham Indonesia (IDX/.JK) dan ekspor ke Excel (.xlsx)."""

from __future__ import annotations

import argparse
import calendar
from collections.abc import Callable
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from datetime import date, datetime, timedelta, timezone
import logging
from pathlib import Path
import random
import sys
import threading
import time
from typing import Any
from zoneinfo import ZoneInfo

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import yfinance as yf
from yfinance.data import YfData

from .scraper import normalize_ticker

JAKARTA_TZ = ZoneInfo("Asia/Jakarta")
LOGGER = logging.getLogger("yfinance_scraper")

REVENUE_KEYS = (
    "Total Revenue",
    "Operating Revenue",
    "Net Interest Income",
    "Interest Income",
)
NET_INCOME_KEYS = (
    "Net Income",
    "Net Income Common Stockholders",
    "Net Income Including Noncontrolling Interests",
)
EQUITY_KEYS = (
    "Stockholders Equity",
    "Common Stock Equity",
    "Total Equity Gross Minority Interest",
)

PERIOD_MONTH_TO_LABEL = {
    3: ("Q1", 1),
    6: ("H1", 2),
    9: ("Q3", 3),
    12: ("FY", 4),
}


@dataclass(frozen=True)
class FundamentalRow:
    ticker: str
    period: str
    basis: str
    period_end: date
    release_date: str
    market_cap_idr: float | None
    revenue_idr: float | None
    net_income_idr: float | None
    per_annualized: float | None
    pbv: float | None
    orig_currency: str
    fx_rate: float | None
    equity_idr: float | None
    equity_date: date | None
    notes: str


def read_tickers(path: Path) -> list[str]:
    """Baca daftar kode saham dari file teks (satu kode per baris, abaikan baris kosong/komentar)."""
    if not path.exists():
        raise FileNotFoundError(f"File daftar saham tidak ditemukan: {path}")
    tickers: list[str] = []
    seen: set[str] = set()
    for line in path.read_text(encoding="utf-8").splitlines():
        raw = line.strip()
        if not raw or raw.startswith("#"):
            continue
        symbol = normalize_ticker(raw)
        if symbol not in seen:
            seen.add(symbol)
            tickers.append(symbol)
    return tickers


def format_tbm(value: float | None) -> str:
    """Format angka ke skala English T / B / M dengan 2 desimal."""
    if value is None or pd.isna(value):
        return "N/A"
    sign = "-" if value < 0 else ""
    abs_val = abs(float(value))
    if round(abs_val / 1e12, 2) >= 1.0:
        return f"{sign}{abs_val / 1e12:,.2f} T"
    if round(abs_val / 1e9, 2) >= 1.0:
        return f"{sign}{abs_val / 1e9:,.2f} B"
    if round(abs_val / 1e6, 2) >= 1.0:
        return f"{sign}{abs_val / 1e6:,.2f} M"
    return f"{sign}{abs_val:,.2f}"


def format_ratio(value: float | None) -> str:
    """Format rasio (PER/PBV) dengan 2 desimal."""
    if value is None or pd.isna(value):
        return "N/A"
    return f"{float(value):,.2f}"


def extract_first_value(df: pd.DataFrame | None, col: Any, keys: tuple[str, ...]) -> tuple[float | None, str | None]:
    """Ambil nilai numerik pertama yang tidak NaN berdasarkan urutan prioritas nama baris."""
    if df is None or df.empty or col not in df.columns:
        return None, None
    for key in keys:
        if key in df.index:
            val = df.at[key, col]
            if isinstance(val, pd.Series):
                val = val.iloc[0]
            if pd.notna(val):
                return float(val), key
    return None, None


def extract_net_income(
    df: pd.DataFrame | None,
    col: Any,
) -> tuple[float | None, str | None]:
    """Ambil Net Income; jika kosong di yfinance, estimasi dari EPS × Average Shares."""
    ni, key = extract_first_value(df, col, NET_INCOME_KEYS)
    if ni is not None:
        return ni, key

    eps_pairs = (
        ("Basic EPS", "Basic Average Shares"),
        ("Diluted EPS", "Diluted Average Shares"),
    )
    for eps_key, shares_key in eps_pairs:
        eps_val, _ = extract_first_value(df, col, (eps_key,))
        shares_val, _ = extract_first_value(df, col, (shares_key,))
        if eps_val is not None and shares_val is not None and shares_val > 0:
            return eps_val * shares_val, f"est:{eps_key}x{shares_key}"
    return None, None


def _subtract_quarter_ends(target_date: date, count: int) -> list[date]:
    """Kembalikan daftar tanggal akhir kuartal mundur sebanyak `count` kuartal dari target_date."""
    result: list[date] = []
    for k in range(count):
        total_months = target_date.year * 12 + (target_date.month - 1) - (k * 3)
        year, month_idx = divmod(total_months, 12)
        month = month_idx + 1
        last_day = calendar.monthrange(year, month)[1]
        result.append(date(year, month, last_day))
    return result


def period_label_for_date(d: date, fy_end_month: int = 12) -> tuple[str, int]:
    """Petakan tanggal akhir periode ke (label Q1/H1/Q3/FY, jumlah kuartal standar)."""
    months_into_fy = ((d.month - fy_end_month - 1) % 12) + 1
    fy_year = d.year if (fy_end_month == 12 or d.month <= fy_end_month) else d.year + 1
    quarter_map = {3: ("Q1", 1), 6: ("H1", 2), 9: ("Q3", 3), 12: ("FY", 4)}
    if months_into_fy in quarter_map:
        label, quarters = quarter_map[months_into_fy]
        return f"{label} {fy_year}", quarters
    q = (months_into_fy - 1) // 3 + 1
    return f"Q{q} {fy_year}", q


def match_release_date(
    period_end: date,
    release_dates: list[date],
    today: date | None = None,
    max_lag_days: int = 150,
    excluded_dates: set[date] | None = None,
) -> tuple[str, date | None]:
    """Cocokkan tanggal rilis laporan keuangan terdekat setelah tanggal akhir periode."""
    if today is None:
        today = datetime.now(JAKARTA_TZ).date()
    excluded = excluded_dates or set()
    candidates = sorted(
        d
        for d in release_dates
        if d not in excluded and period_end < d <= period_end + timedelta(days=max_lag_days)
    )
    if not candidates:
        return "N/A", None
    chosen = candidates[0]
    if chosen > today:
        return f"Est. {chosen.isoformat()}", chosen
    return chosen.isoformat(), chosen


def calculate_annualized_per(
    market_cap_idr: float | None,
    net_income_idr: float | None,
    months_covered: int,
) -> float | None:
    """Hitung PER annualized = Market Cap / (Net Income * 12 / months_covered)."""
    if (
        market_cap_idr is None
        or net_income_idr is None
        or pd.isna(market_cap_idr)
        or pd.isna(net_income_idr)
        or net_income_idr == 0
        or months_covered <= 0
    ):
        return None
    annualized_ni = net_income_idr * (12.0 / months_covered)
    return market_cap_idr / annualized_ni


def calculate_pbv(
    market_cap_idr: float | None,
    equity_idr: float | None,
) -> float | None:
    """Hitung PBV = Market Cap (IDR) / Total Stockholders' Equity (IDR)."""
    if (
        market_cap_idr is None
        or equity_idr is None
        or pd.isna(market_cap_idr)
        or pd.isna(equity_idr)
        or equity_idr == 0
    ):
        return None
    return market_cap_idr / equity_idr


class FxRateProvider:
    """Cache thread-safe dan ambil kurs historis <CCY>IDR=X pada atau sebelum tanggal target."""

    def __init__(self) -> None:
        self._series_cache: dict[str, pd.Series] = {}
        self._pair_locks: dict[str, threading.Lock] = {}
        self._meta_lock = threading.Lock()

    def _get_pair_lock(self, ccy: str) -> threading.Lock:
        with self._meta_lock:
            lock = self._pair_locks.get(ccy)
            if lock is None:
                lock = threading.Lock()
                self._pair_locks[ccy] = lock
            return lock

    def _load_pair(self, currency: str) -> pd.Series:
        ccy = currency.upper()
        cached = self._series_cache.get(ccy)
        if cached is not None:
            return cached
        with self._get_pair_lock(ccy):
            cached = self._series_cache.get(ccy)
            if cached is not None:
                return cached
            pair = f"{ccy}IDR=X"
            hist = yf.Ticker(pair).history(period="6y", interval="1d", auto_adjust=False)
            if hist is None or hist.empty or "Close" not in hist.columns:
                series = pd.Series(dtype="float64")
            else:
                close = hist["Close"].dropna().copy()
                close.index = [ts.date() for ts in close.index]
                series = close[~pd.Index(close.index).duplicated(keep="last")].sort_index()
            self._series_cache[ccy] = series
            return series

    def get_rate(self, currency: str | None, as_of: date) -> float | None:
        """Ambil kurs penutupan currency->IDR pada <= as_of (mundur jika libur/akhir pekan)."""
        if not currency:
            return None
        ccy = currency.upper()
        if ccy == "IDR":
            return 1.0
        series = self._load_pair(ccy)
        if series.empty:
            return None
        idx = series.index
        pos = idx.searchsorted(as_of, side="right") - 1
        if pos >= 0:
            return float(series.iloc[pos])
        return None


def _date_map(df: pd.DataFrame | None) -> dict[date, Any]:
    if df is None or df.empty:
        return {}
    mapping: dict[date, Any] = {}
    for col in df.columns:
        d = col.date() if hasattr(col, "date") else pd.Timestamp(col).date()
        if d not in mapping:
            mapping[d] = col
    return mapping


def _find_equity(
    target_date: date,
    qbs: pd.DataFrame | None,
    abs_: pd.DataFrame | None,
) -> tuple[float | None, date | None, str | None]:
    """Cari nilai ekuitas pada tanggal periode; fallback ke tanggal neraca terdekat <= target_date."""
    qbs_map = _date_map(qbs)
    abs_map = _date_map(abs_)
    combined: dict[date, tuple[pd.DataFrame, Any]] = {}
    for d, col in abs_map.items():
        if abs_ is not None:
            combined[d] = (abs_, col)
    for d, col in qbs_map.items():
        if qbs is not None:
            combined[d] = (qbs, col)

    if target_date in combined:
        df, col = combined[target_date]
        val, key = extract_first_value(df, col, EQUITY_KEYS)
        if val is not None:
            return val, target_date, key

    earlier = sorted((d for d in combined if d < target_date), reverse=True)
    for d in earlier:
        df, col = combined[d]
        val, key = extract_first_value(df, col, EQUITY_KEYS)
        if val is not None:
            return val, d, key
    return None, None, None


def _extract_release_dates(ticker_obj: yf.Ticker) -> list[date]:
    try:
        ed = ticker_obj.earnings_dates
    except Exception:
        return []
    if ed is None or ed.empty:
        return []
    dates: list[date] = []
    for ts in ed.index:
        try:
            if ts.tzinfo is not None:
                dates.append(ts.tz_convert(JAKARTA_TZ).date())
            else:
                dates.append(ts.date())
        except Exception:
            continue
    return sorted(set(dates))


def compute_ytd_metric(
    target_date: date,
    q_values: dict[date, float | None],
    a_values: dict[date, float | None],
    quarters_expected: int,
) -> tuple[float | None, int, str]:
    """Hitung nilai kumulatif YTD (Q1/H1/Q3/FY) atau fallback standalone jika kuartal awal tidak tersedia."""
    if quarters_expected == 4 and target_date in a_values and a_values[target_date] is not None:
        return a_values[target_date], 12, "FY (12M)"

    needed_dates = _subtract_quarter_ends(target_date, quarters_expected)
    if all(d in q_values and q_values[d] is not None for d in needed_dates):
        total = sum(float(q_values[d]) for d in needed_dates)  # type: ignore[arg-type]
        months = quarters_expected * 3
        label = "FY (12M sum Q)" if quarters_expected == 4 else f"YTD ({months}M)"
        return total, months, label

    standalone = q_values.get(target_date)
    if standalone is None and quarters_expected == 4:
        standalone = a_values.get(target_date)
        if standalone is not None:
            return standalone, 12, "FY (12M)"
    if standalone is None:
        return None, 0, "Missing"
    if quarters_expected == 1:
        return standalone, 3, "YTD (3M)"
    return standalone, 3, "Standalone (3M)"


class InfoFetchError(RuntimeError):
    """Error retryable saat t.info kosong/tidak valid (mis. HTTP 401/429 Invalid Crumb)."""


def is_poisoned_crumb(crumb: str | None) -> bool:
    """Deteksi crumb yfinance yang kosong atau berisi respons error HTTP."""
    if not crumb or not isinstance(crumb, str):
        return True
    low = crumb.lower()
    return any(
        bad in low
        for bad in ("too many requests", "<html", "edge:", "unauthorized", "invalid crumb")
    )


class CrumbGuard:
    """Penjaga crumb singleton YfData agar error 429 tidak meracuni seluruh sesi."""

    def __init__(self, cooldown_seconds: float = 5.0) -> None:
        self._lock = threading.Lock()
        self._cooldown_seconds = cooldown_seconds
        self._last_refresh = 0.0

    @staticmethod
    def _clear_poisoned_crumb(yf_data: YfData, clear_cookie: bool = False) -> None:
        with yf_data._cookie_lock:
            if clear_cookie or is_poisoned_crumb(getattr(yf_data, "_crumb", None)):
                yf_data._crumb = None
            if clear_cookie:
                yf_data._cookie = None
                if not getattr(yf_data, "_logged_in", False):
                    try:
                        yf_data._session.cookies.clear()
                    except Exception:
                        pass

    def is_crumb_valid(self) -> bool:
        try:
            yf_data = YfData()
            return not is_poisoned_crumb(getattr(yf_data, "_crumb", None))
        except Exception:
            return False

    def ensure_valid(
        self,
        force_reset: bool = False,
        max_retries: int = 5,
        backoff_base: float = 5.0,
        logger: logging.Logger | None = None,
        sleep_fn: Callable[[float], None] = time.sleep,
    ) -> bool:
        """Pastikan YfData memiliki crumb valid; reset dan retry dengan backoff jika 429/poisoned."""
        log = logger or LOGGER
        with self._lock:
            yf_data = YfData()
            now = time.monotonic()
            current_crumb = getattr(yf_data, "_crumb", None)

            if not force_reset and not is_poisoned_crumb(current_crumb):
                return True
            if (
                force_reset
                and not is_poisoned_crumb(current_crumb)
                and (now - self._last_refresh) < self._cooldown_seconds
            ):
                return True

            for attempt in range(max_retries):
                clear_cookie = force_reset and attempt > 0
                self._clear_poisoned_crumb(yf_data, clear_cookie=clear_cookie)
                try:
                    crumb, strategy = yf_data._get_cookie_and_crumb(timeout=15)
                except Exception as exc:
                    self._clear_poisoned_crumb(yf_data, clear_cookie=False)
                    delay = min(backoff_base * (2**attempt) + random.uniform(0.2, 1.0), 45.0)
                    log.warning(
                        f"[CRUMB RETRY {attempt + 1}/{max_retries}] {type(exc).__name__}: {exc} "
                        f"(sleep {delay:.1f}s)"
                    )
                    if attempt + 1 < max_retries:
                        sleep_fn(delay)
                    continue

                if is_poisoned_crumb(crumb):
                    self._clear_poisoned_crumb(yf_data, clear_cookie=True)
                    delay = min(backoff_base * (2**attempt) + random.uniform(0.2, 1.0), 45.0)
                    log.warning(
                        f"[CRUMB RETRY {attempt + 1}/{max_retries}] Crumb tidak valid/kosong: "
                        f"{str(crumb)[:60]!r} (sleep {delay:.1f}s)"
                    )
                    if attempt + 1 < max_retries:
                        sleep_fn(delay)
                    continue

                self._last_refresh = time.monotonic()
                log.info(f"Crumb Yahoo Finance valid (strategy={strategy})")
                return True

            log.error("Gagal memperoleh crumb Yahoo Finance yang valid setelah semua percobaan.")
            return False


class _YfinanceLogCounter(logging.Handler):
    """Menghitung warning/error internal yfinance secara thread-safe untuk laporan kesehatan."""

    def __init__(self) -> None:
        super().__init__(level=logging.WARNING)
        self._lock = threading.Lock()
        self.counts: dict[str, int] = {
            "429": 0,
            "401": 0,
            "invalid_crumb": 0,
            "no_earnings_dates": 0,
            "other_warning": 0,
            "other_error": 0,
        }

    def emit(self, record: logging.LogRecord) -> None:
        msg = record.getMessage().lower()
        with self._lock:
            matched = False
            if "429" in msg or "rate-limited" in msg or "rate limit" in msg:
                self.counts["429"] += 1
                matched = True
            if "401" in msg or "unauthorized" in msg:
                self.counts["401"] += 1
                matched = True
            if "invalid crumb" in msg or "crumb" in msg:
                self.counts["invalid_crumb"] += 1
                matched = True
            if "no earnings dates found" in msg:
                self.counts["no_earnings_dates"] += 1
                matched = True
            if not matched:
                if record.levelno >= logging.ERROR:
                    self.counts["other_error"] += 1
                else:
                    self.counts["other_warning"] += 1

    def summary(self) -> str:
        with self._lock:
            c = dict(self.counts)
        return (
            f"429={c['429']}, 401={c['401']}, crumb={c['invalid_crumb']}, "
            f"no_earnings_dates={c['no_earnings_dates']}, "
            f"other_warn={c['other_warning']}, other_err={c['other_error']}"
        )


def is_valid_info(info: dict[str, Any] | None) -> bool:
    """Pastikan respons t.info valid dan bukan dict kosong akibat kegagalan crumb."""
    if not info:
        return False
    identity_keys = ("symbol", "quoteType", "shortName", "longName", "currency", "financialCurrency")
    return any(info.get(k) not in (None, "") for k in identity_keys)


def scrape_ticker(
    symbol: str,
    fx_provider: FxRateProvider,
    today: date | None = None,
    skip_release_date: bool = False,
    crumb_guard: CrumbGuard | None = None,
    logger: logging.Logger | None = None,
) -> list[FundamentalRow]:
    """Ambil dan olah seluruh periode Q1/H1/Q3/FY yang tersedia untuk satu emiten IDX."""
    log = logger or LOGGER
    ticker = normalize_ticker(symbol)
    if crumb_guard is not None and not crumb_guard.is_crumb_valid():
        crumb_guard.ensure_valid(force_reset=False, logger=log)

    t = yf.Ticker(ticker)
    info = t.info or {}
    if not is_valid_info(info):
        if crumb_guard is not None:
            crumb_guard.ensure_valid(force_reset=True, logger=log)
        raise InfoFetchError(f"{ticker}: t.info kosong/tidak valid (kemungkinan HTTP 401/429 crumb)")

    if crumb_guard is not None and not crumb_guard.is_crumb_valid():
        crumb_guard.ensure_valid(force_reset=True, logger=log)
        raise InfoFetchError(f"{ticker}: crumb Yahoo Finance poisoned saat fetch t.info")

    quote_ccy = (info.get("currency") or "IDR").upper()
    raw_fin_ccy = info.get("financialCurrency")
    fin_ccy_missing = not raw_fin_ccy
    fin_ccy = (raw_fin_ccy or quote_ccy or "IDR").upper()

    market_cap_raw = info.get("marketCap")
    market_cap_idr: float | None = None
    if market_cap_raw is not None and pd.notna(market_cap_raw):
        ref_date = today or datetime.now(JAKARTA_TZ).date()
        quote_fx = fx_provider.get_rate(quote_ccy, ref_date)
        if quote_fx is not None:
            market_cap_idr = float(market_cap_raw) * quote_fx

    qis = t.quarterly_income_stmt
    ais = t.income_stmt
    qbs = t.quarterly_balance_sheet
    abs_ = t.balance_sheet
    release_dates = [] if skip_release_date else _extract_release_dates(t)

    qis_map = _date_map(qis)
    ais_map = _date_map(ais)

    q_rev: dict[date, float | None] = {}
    q_ni: dict[date, float | None] = {}
    rev_keys_used: dict[date, str | None] = {}
    ni_keys_used: dict[date, str | None] = {}
    for d, col in qis_map.items():
        rv, rk = extract_first_value(qis, col, REVENUE_KEYS)
        nv, nk = extract_net_income(qis, col)
        q_rev[d] = rv
        q_ni[d] = nv
        rev_keys_used[d] = rk
        ni_keys_used[d] = nk

    a_rev: dict[date, float | None] = {}
    a_ni: dict[date, float | None] = {}
    a_rev_keys_used: dict[date, str | None] = {}
    a_ni_keys_used: dict[date, str | None] = {}
    for d, col in ais_map.items():
        rv, rk = extract_first_value(ais, col, REVENUE_KEYS)
        nv, nk = extract_net_income(ais, col)
        a_rev[d] = rv
        a_ni[d] = nv
        a_rev_keys_used[d] = rk
        a_ni_keys_used[d] = nk

    fy_end_month = 12
    last_fy_ts = info.get("lastFiscalYearEnd")
    if isinstance(last_fy_ts, (int, float)) and last_fy_ts > 0:
        try:
            fy_end_month = datetime.fromtimestamp(last_fy_ts, tz=timezone.utc).month
        except (OSError, OverflowError, ValueError):
            fy_end_month = 12

    mrq_date: date | None = None
    mrq_ts = info.get("mostRecentQuarter")
    if isinstance(mrq_ts, (int, float)) and mrq_ts > 0:
        try:
            mrq_date = datetime.fromtimestamp(mrq_ts, tz=timezone.utc).date()
        except (OSError, OverflowError, ValueError):
            mrq_date = None

    # Include all quarterly dates plus annual FY dates (up to most recent 4 FYs for clean output)
    all_dates = sorted(set(qis_map.keys()) | set(ais_map.keys()), reverse=True)
    if not all_dates:
        return [
            FundamentalRow(
                ticker=ticker,
                period="N/A",
                basis="No Data",
                period_end=today or datetime.now(JAKARTA_TZ).date(),
                release_date="N/A",
                market_cap_idr=market_cap_idr,
                revenue_idr=None,
                net_income_idr=None,
                per_annualized=None,
                pbv=None,
                orig_currency=fin_ccy,
                fx_rate=None,
                equity_idr=None,
                equity_date=None,
                notes="Laporan keuangan periodik tidak tersedia di yfinance",
            )
        ]

    rows: list[FundamentalRow] = []
    used_release_dates: set[date] = set()
    newest_stmt_date = all_dates[0]
    for d in all_dates:
        period_str, q_expected = period_label_for_date(d, fy_end_month=fy_end_month)
        rev_raw, rev_months, rev_basis = compute_ytd_metric(d, q_rev, a_rev, q_expected)
        ni_raw, ni_months, ni_basis = compute_ytd_metric(d, q_ni, a_ni, q_expected)

        # Skip completely empty placeholder periods
        if rev_raw is None and ni_raw is None:
            continue

        fx_rate = fx_provider.get_rate(fin_ccy, d)
        notes: list[str] = []
        if fy_end_month != 12:
            notes.append(f"FY end: {calendar.month_abbr[fy_end_month]}")
        if d == newest_stmt_date and mrq_date is not None and d < mrq_date:
            notes.append(f"Stmt tertinggal dari info ({mrq_date.isoformat()})")
        if fin_ccy_missing:
            notes.append(f"finCurrency kosong (pakai {fin_ccy})")
        if fx_rate is None and fin_ccy != "IDR":
            notes.append(f"Kurs {fin_ccy}/IDR tidak ditemukan")

        rev_idr = rev_raw * fx_rate if (rev_raw is not None and fx_rate is not None) else None
        ni_idr = ni_raw * fx_rate if (ni_raw is not None and fx_rate is not None) else None

        eq_raw, eq_date, eq_key = _find_equity(d, qbs, abs_)
        eq_idr: float | None = None
        if eq_raw is not None:
            eq_fx = fx_provider.get_rate(fin_ccy, eq_date) if eq_date is not None else fx_rate
            if eq_fx is not None:
                eq_idr = eq_raw * eq_fx

        per_ann = calculate_annualized_per(market_cap_idr, ni_idr, ni_months)
        pbv = calculate_pbv(market_cap_idr, eq_idr)
        if pbv is None and fin_ccy == "IDR" and info.get("priceToBook") is not None:
            pbv = float(info["priceToBook"])
            notes.append("PBV dari info.priceToBook")

        basis = ni_basis if ni_basis != "Missing" else rev_basis
        if ni_basis != rev_basis and rev_basis != "Missing" and ni_basis != "Missing":
            notes.append(f"Rev={rev_basis}, NI={ni_basis}")

        rev_key = a_rev_keys_used.get(d) if rev_basis.startswith("FY") else rev_keys_used.get(d)
        if rev_key and rev_key != "Total Revenue":
            notes.append(f"Rev key: {rev_key}")
        ni_key = a_ni_keys_used.get(d) if ni_basis.startswith("FY") else ni_keys_used.get(d)
        if ni_key and ni_key.startswith("est:"):
            notes.append(f"NI est. {ni_key[4:].replace('x', ' * ')}")
        if eq_key and eq_key != "Stockholders Equity":
            notes.append(f"Eq key: {eq_key}")
        if eq_date is not None and eq_date != d:
            notes.append(f"Equity per {eq_date.isoformat()}")
        if ni_raw is not None and ni_raw < 0:
            notes.append("Rugi bersih")

        max_lag = 150 if q_expected == 4 else 100
        rel_date, matched_d = match_release_date(
            d,
            release_dates,
            today=today,
            max_lag_days=max_lag,
            excluded_dates=used_release_dates,
        )
        if matched_d is not None:
            used_release_dates.add(matched_d)
        rows.append(
            FundamentalRow(
                ticker=ticker,
                period=period_str,
                basis=basis,
                period_end=d,
                release_date=rel_date,
                market_cap_idr=market_cap_idr,
                revenue_idr=rev_idr,
                net_income_idr=ni_idr,
                per_annualized=per_ann,
                pbv=pbv,
                orig_currency=fin_ccy,
                fx_rate=fx_rate,
                equity_idr=eq_idr,
                equity_date=eq_date,
                notes="; ".join(notes),
            )
        )
    return rows


def _pick_latest_rows(rows: list[FundamentalRow], ticker_order: list[str]) -> list[FundamentalRow]:
    latest: list[FundamentalRow] = []
    by_ticker: dict[str, list[FundamentalRow]] = {}
    for r in rows:
        by_ticker.setdefault(r.ticker, []).append(r)

    for sym in ticker_order:
        items = by_ticker.get(sym, [])
        if not items:
            continue
        sorted_items = sorted(items, key=lambda r: r.period_end, reverse=True)
        # Prefer the newest period that has net income (so PER isn't blank due to partial filing),
        # falling back to the absolute newest row if none has net income.
        with_ni = [r for r in sorted_items if r.net_income_idr is not None]
        chosen = with_ni[0] if with_ni else sorted_items[0]
        latest.append(chosen)
    return latest


def _style_sheet(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    headers: list[str],
    rows_data: list[list[Any]],
    alignments: list[str],
    num_formats: list[str | None] | None = None,
) -> None:
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=10)
    zebra_fill = PatternFill(start_color="F5F8FC", end_color="F5F8FC", fill_type="solid")
    thin = Side(style="thin", color="D9E1EC")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.append(headers)
    for col_idx in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    ws.row_dimensions[1].height = 28

    for row_idx, r_vals in enumerate(rows_data, start=2):
        ws.append(r_vals)
        is_zebra = row_idx % 2 == 1
        for col_idx, val in enumerate(r_vals, start=1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.alignment = Alignment(horizontal=alignments[col_idx - 1], vertical="center")
            cell.border = border
            if is_zebra:
                cell.fill = zebra_fill
            if num_formats and num_formats[col_idx - 1] and val is not None:
                cell.number_format = num_formats[col_idx - 1]  # type: ignore[assignment]

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{max(1, len(rows_data) + 1)}"

    for col_idx, header in enumerate(headers, start=1):
        max_len = len(header)
        for row_idx in range(2, len(rows_data) + 2):
            v = ws.cell(row=row_idx, column=col_idx).value
            if v is not None:
                max_len = max(max_len, len(str(v)))
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 3, 12), 42)


def export_to_xlsx(
    rows: list[FundamentalRow],
    ticker_order: list[str],
    output_path: Path,
    errors: list[tuple[str, str]] | None = None,
) -> Path:
    """Tulis hasil ke file Excel: Latest, All Periods, Raw (IDR), dan Errors (jika ada)."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()

    display_headers = [
        "Ticker",
        "Period",
        "Basis",
        "Period End",
        "Release Date",
        "Market Cap (IDR)",
        "Revenue (IDR)",
        "Net Income (IDR)",
        "PER Annualized",
        "PBV",
        "Orig Currency",
        "FX Rate",
        "Equity Date",
        "Notes",
    ]
    display_align = [
        "center",
        "center",
        "center",
        "center",
        "center",
        "right",
        "right",
        "right",
        "right",
        "right",
        "center",
        "right",
        "center",
        "left",
    ]
    display_num_formats: list[str | None] = [
        None, None, None, None, None, None, None, None, None, None, None, "#,##0.00", None, None,
    ]

    def to_display(r: FundamentalRow) -> list[Any]:
        return [
            r.ticker,
            r.period,
            r.basis,
            r.period_end.isoformat(),
            r.release_date,
            format_tbm(r.market_cap_idr),
            format_tbm(r.revenue_idr),
            format_tbm(r.net_income_idr),
            format_ratio(r.per_annualized),
            format_ratio(r.pbv),
            r.orig_currency,
            round(r.fx_rate, 2) if r.fx_rate is not None else None,
            r.equity_date.isoformat() if r.equity_date is not None else "N/A",
            r.notes,
        ]

    latest_rows = _pick_latest_rows(rows, ticker_order)
    order_idx = {t: i for i, t in enumerate(ticker_order)}
    all_sorted = sorted(
        rows,
        key=lambda r: (order_idx.get(r.ticker, 999), -r.period_end.toordinal()),
    )

    ws_latest = wb.active
    assert ws_latest is not None
    ws_latest.title = "Latest"
    _style_sheet(
        ws_latest,
        display_headers,
        [to_display(r) for r in latest_rows],
        display_align,
        display_num_formats,
    )

    ws_all = wb.create_sheet("All Periods")
    _style_sheet(
        ws_all,
        display_headers,
        [to_display(r) for r in all_sorted],
        display_align,
        display_num_formats,
    )

    raw_headers = [
        "Ticker",
        "Period",
        "Basis",
        "Period End",
        "Release Date",
        "Market Cap (IDR)",
        "Revenue (IDR)",
        "Net Income (IDR)",
        "Equity (IDR)",
        "PER Annualized",
        "PBV",
        "Orig Currency",
        "FX Rate",
        "Equity Date",
        "Notes",
    ]
    raw_align = [
        "center",
        "center",
        "center",
        "center",
        "center",
        "right",
        "right",
        "right",
        "right",
        "right",
        "right",
        "center",
        "right",
        "center",
        "left",
    ]
    raw_num_formats: list[str | None] = [
        None,
        None,
        None,
        None,
        None,
        "#,##0",
        "#,##0",
        "#,##0",
        "#,##0",
        "0.00",
        "0.00",
        None,
        "#,##0.00",
        None,
        None,
    ]
    raw_data = [
        [
            r.ticker,
            r.period,
            r.basis,
            r.period_end.isoformat(),
            r.release_date,
            round(r.market_cap_idr, 0) if r.market_cap_idr is not None else None,
            round(r.revenue_idr, 0) if r.revenue_idr is not None else None,
            round(r.net_income_idr, 0) if r.net_income_idr is not None else None,
            round(r.equity_idr, 0) if r.equity_idr is not None else None,
            round(r.per_annualized, 2) if r.per_annualized is not None else None,
            round(r.pbv, 2) if r.pbv is not None else None,
            r.orig_currency,
            round(r.fx_rate, 2) if r.fx_rate is not None else None,
            r.equity_date.isoformat() if r.equity_date is not None else None,
            r.notes,
        ]
        for r in all_sorted
    ]
    ws_raw = wb.create_sheet("Raw (IDR)")
    _style_sheet(ws_raw, raw_headers, raw_data, raw_align, raw_num_formats)

    if errors:
        order_idx = {t: i for i, t in enumerate(ticker_order)}
        sorted_errors = sorted(errors, key=lambda item: order_idx.get(item[0], 999))
        ws_err = wb.create_sheet("Errors")
        _style_sheet(
            ws_err,
            ["Ticker", "Error"],
            [[t, msg] for t, msg in sorted_errors],
            ["center", "left"],
        )

    wb.save(output_path)
    return output_path


_RETRYABLE_KEYWORDS = (
    "429",
    "too many requests",
    "rate limit",
    "ratelimit",
    "401",
    "invalid crumb",
    "infofetcherror",
    "t.info kosong",
    "crumb",
    "timeout",
    "timed out",
    "connection",
    "temporarily",
    "502",
    "503",
    "504",
    "500",
    "jsondecodeerror",
    "expecting value",
    "curl",
)
_NON_RETRYABLE_KEYWORDS = (
    "no data found",
    "symbol may be delisted",
    "404",
)


def is_retryable_error(exc: Exception) -> bool:
    """Deteksi apakah error bersifat sementara (rate limit / timeout / koneksi / crumb)."""
    if isinstance(exc, (TimeoutError, ConnectionError, InfoFetchError)):
        return True
    exc_name = type(exc).__name__.lower()
    msg = str(exc).lower()
    combined = f"{exc_name} {msg}"
    if any(k in combined for k in _NON_RETRYABLE_KEYWORDS):
        return False
    return any(k in combined for k in _RETRYABLE_KEYWORDS)


class _JakartaFormatter(logging.Formatter):
    """Formatter log dengan timestamp Asia/Jakarta."""

    def formatTime(self, record: logging.LogRecord, datefmt: str | None = None) -> str:
        dt = datetime.fromtimestamp(record.created, tz=JAKARTA_TZ)
        if datefmt:
            return dt.strftime(datefmt)
        return dt.strftime("%Y-%m-%d %H:%M:%S")


def setup_logging(
    log_path: Path,
) -> tuple[logging.Logger, _YfinanceLogCounter, Callable[[], None]]:
    """Konfigurasi logging ke file (.log) dan stdout dengan routing logger yfinance ke file."""
    log_path.parent.mkdir(parents=True, exist_ok=True)
    file_handler = logging.FileHandler(log_path, encoding="utf-8")
    file_handler.setLevel(logging.DEBUG)
    file_handler.setFormatter(
        _JakartaFormatter("%(asctime)s [%(levelname)s] %(name)s: %(message)s")
    )

    console_handler = logging.StreamHandler(sys.stdout)
    console_handler.setLevel(logging.INFO)
    console_handler.setFormatter(logging.Formatter("%(message)s"))

    yf_counter = _YfinanceLogCounter()

    app_logger = logging.getLogger("yfinance_scraper")
    prev_app_handlers = list(app_logger.handlers)
    prev_app_level = app_logger.level
    prev_app_propagate = app_logger.propagate
    app_logger.handlers = [file_handler, console_handler]
    app_logger.setLevel(logging.INFO)
    app_logger.propagate = False

    yf_logger = logging.getLogger("yfinance")
    prev_yf_handlers = list(yf_logger.handlers)
    prev_yf_level = yf_logger.level
    prev_yf_propagate = yf_logger.propagate
    yf_logger.handlers = [file_handler, yf_counter]
    yf_logger.setLevel(logging.WARNING)
    yf_logger.propagate = False

    def cleanup() -> None:
        app_logger.handlers = prev_app_handlers
        app_logger.setLevel(prev_app_level)
        app_logger.propagate = prev_app_propagate
        yf_logger.handlers = prev_yf_handlers
        yf_logger.setLevel(prev_yf_level)
        yf_logger.propagate = prev_yf_propagate
        file_handler.flush()
        file_handler.close()

    return app_logger, yf_counter, cleanup


def scrape_ticker_with_retry(
    ticker: str,
    fx_provider: FxRateProvider,
    today: date,
    retries: int = 3,
    backoff_base: float = 2.0,
    skip_release_date: bool = False,
    scrape_fn: Callable[..., list[FundamentalRow]] | None = None,
    sleep_fn: Callable[[float], None] = time.sleep,
    logger: logging.Logger | None = None,
    crumb_guard: CrumbGuard | None = None,
) -> list[FundamentalRow]:
    """Jalankan scrape_ticker dengan retry dan exponential backoff + jitter untuk error sementara."""
    fn = scrape_fn or scrape_ticker
    log = logger or LOGGER
    attempt = 0
    while True:
        try:
            if scrape_fn is None:
                return fn(
                    ticker,
                    fx_provider,
                    today=today,
                    skip_release_date=skip_release_date,
                    crumb_guard=crumb_guard,
                    logger=log,
                )
            return fn(ticker, fx_provider, today=today, skip_release_date=skip_release_date)
        except Exception as exc:
            if attempt >= retries or not is_retryable_error(exc):
                raise
            delay = backoff_base * (2**attempt) + random.uniform(0.0, 0.5)
            attempt += 1
            log.warning(
                f"[RETRY {attempt}/{retries}] {ticker:<8} | {type(exc).__name__}: {exc} "
                f"(sleep {delay:.1f}s)"
            )
            sleep_fn(delay)


def _error_row(ticker: str, today: date, message: str) -> FundamentalRow:
    return FundamentalRow(
        ticker=ticker,
        period="N/A",
        basis="Error",
        period_end=today,
        release_date="N/A",
        market_cap_idr=None,
        revenue_idr=None,
        net_income_idr=None,
        per_annualized=None,
        pbv=None,
        orig_currency="N/A",
        fx_rate=None,
        equity_idr=None,
        equity_date=None,
        notes=message,
    )


def _format_duration(seconds: float) -> str:
    secs = max(0, int(round(seconds)))
    mins, rem = divmod(secs, 60)
    hrs, mins = divmod(mins, 60)
    if hrs:
        return f"{hrs}h{mins:02d}m{rem:02d}s"
    if mins:
        return f"{mins}m{rem:02d}s"
    return f"{rem}s"


def scrape_tickers_parallel(
    tickers: list[str],
    fx_provider: FxRateProvider,
    today: date,
    workers: int = 4,
    retries: int = 3,
    backoff_base: float = 2.0,
    delay: float = 0.2,
    skip_release_date: bool = False,
    scrape_fn: Callable[..., list[FundamentalRow]] | None = None,
    sleep_fn: Callable[[float], None] = time.sleep,
    logger: logging.Logger | None = None,
    crumb_guard: CrumbGuard | None = None,
) -> tuple[list[FundamentalRow], list[tuple[str, str]]]:
    """Ambil data banyak ticker secara paralel menggunakan ThreadPoolExecutor."""
    log = logger or LOGGER
    total = len(tickers)
    max_workers = max(1, min(workers, total))
    all_rows: list[FundamentalRow] = []
    errors: list[tuple[str, str]] = []
    start_all = time.monotonic()

    def run_one(ticker: str) -> tuple[str, list[FundamentalRow], float, str | None]:
        t0 = time.monotonic()
        if delay > 0:
            sleep_fn(random.uniform(0.0, delay))
        try:
            rows = scrape_ticker_with_retry(
                ticker,
                fx_provider,
                today=today,
                retries=retries,
                backoff_base=backoff_base,
                skip_release_date=skip_release_date,
                scrape_fn=scrape_fn,
                sleep_fn=sleep_fn,
                logger=log,
                crumb_guard=crumb_guard,
            )
            return ticker, rows, time.monotonic() - t0, None
        except Exception as exc:
            err_msg = f"{type(exc).__name__}: {exc}"
            return ticker, [_error_row(ticker, today, err_msg)], time.monotonic() - t0, err_msg

    completed = 0
    ok_count = 0
    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        futures = {executor.submit(run_one, sym): sym for sym in tickers}
        for fut in as_completed(futures):
            ticker, rows, took, err_msg = fut.result()
            completed += 1
            all_rows.extend(rows)
            elapsed = time.monotonic() - start_all
            avg = elapsed / completed
            eta = avg * (total - completed)
            if err_msg is not None:
                errors.append((ticker, err_msg))
                log.error(
                    f"[{completed:>{len(str(total))}}/{total}] {ticker:<8} -> ERROR ({err_msg}) "
                    f"({took:.1f}s) | ok:{ok_count} err:{len(errors)} | ETA {_format_duration(eta)}"
                )
            elif len(rows) == 1 and rows[0].basis == "No Data":
                ok_count += 1
                log.warning(
                    f"[{completed:>{len(str(total))}}/{total}] {ticker:<8} -> No Data "
                    f"({took:.1f}s) | ok:{ok_count} err:{len(errors)} | ETA {_format_duration(eta)}"
                )
            else:
                ok_count += 1
                log.info(
                    f"[{completed:>{len(str(total))}}/{total}] {ticker:<8} -> {len(rows)} periode "
                    f"({took:.1f}s) | ok:{ok_count} err:{len(errors)} | ETA {_format_duration(eta)}"
                )

    return all_rows, errors


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Ambil fundamental saham Indonesia dari daftar kode saham lalu ekspor ke .xlsx."
    )
    parser.add_argument(
        "--input",
        type=Path,
        default=Path("stk-cd.txt"),
        help="File daftar kode saham (1 kode per baris). Default: stk-cd.txt",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=Path("data"),
        help="Folder output file .xlsx. Default: data",
    )
    parser.add_argument(
        "--log-dir",
        type=Path,
        default=Path("logs"),
        help="Folder penyimpanan file log per eksekusi. Default: logs",
    )
    parser.add_argument(
        "--workers",
        type=int,
        default=4,
        help="Jumlah thread paralel (rekomendasi: 3-6 agar aman dari HTTP 429). Default: 4",
    )
    parser.add_argument(
        "--retries",
        type=int,
        default=3,
        help="Jumlah percobaan ulang saat kena rate limit / error sementara. Default: 3",
    )
    parser.add_argument(
        "--delay",
        type=float,
        default=0.2,
        help="Jeda jitter maksimum (detik) sebelum tiap request ticker. Default: 0.2",
    )
    parser.add_argument(
        "--limit",
        type=int,
        default=None,
        help="Batasi hanya N kode saham pertama (berguna untuk uji cepat).",
    )
    parser.add_argument(
        "--skip-release-date",
        action="store_true",
        help="Lewati fetch earnings_dates agar scraping lebih cepat (kolom Release Date jadi N/A).",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> None:
    args = parse_args(argv)
    if args.workers < 1:
        raise SystemExit("--workers harus >= 1")
    if args.retries < 0:
        raise SystemExit("--retries harus >= 0")
    if args.delay < 0:
        raise SystemExit("--delay harus >= 0")
    if args.limit is not None and args.limit < 1:
        raise SystemExit("--limit harus >= 1")

    tickers = read_tickers(args.input)
    if not tickers:
        raise SystemExit(f"Tidak ada kode saham valid di {args.input}")
    if args.limit is not None:
        tickers = tickers[: args.limit]

    now_jkt = datetime.now(JAKARTA_TZ)
    timestamp = now_jkt.strftime("%Y%m%d_%H%M%S")
    output_path = args.output_dir / f"idx_fundamentals_{timestamp}.xlsx"
    log_path = args.log_dir / f"yscrap_{timestamp}.log"
    log, yf_counter, close_logging = setup_logging(log_path)

    try:
        log.info(
            f"Memulai scraping {len(tickers)} kode saham dari {args.input} "
            f"(workers={min(args.workers, len(tickers))}, retries={args.retries}, "
            f"delay={args.delay}, skip_release_date={args.skip_release_date}) ..."
        )
        log.info(f"Log file: {log_path}")

        crumb_guard = CrumbGuard()
        if not crumb_guard.ensure_valid(force_reset=False, max_retries=5, backoff_base=4.0, logger=log):
            log.warning(
                "Crumb Yahoo Finance belum siap di awal; proses tetap jalan dengan retry per ticker."
            )

        fx_provider = FxRateProvider()
        try:
            rate = fx_provider.get_rate("USD", now_jkt.date())
            log.info(
                f"Pre-warm kurs USDIDR=X OK (latest={rate:,.2f})"
                if rate
                else "Pre-warm kurs USDIDR=X kosong"
            )
        except Exception as exc:
            log.warning(
                f"Pre-warm kurs USDIDR=X gagal (akan dicoba ulang saat dibutuhkan): {exc}"
            )

        t_start = time.monotonic()
        all_rows, errors = scrape_tickers_parallel(
            tickers,
            fx_provider,
            today=now_jkt.date(),
            workers=args.workers,
            retries=args.retries,
            delay=args.delay,
            skip_release_date=args.skip_release_date,
            logger=log,
            crumb_guard=crumb_guard,
        )
        total_elapsed = time.monotonic() - t_start

        export_to_xlsx(all_rows, tickers, output_path, errors=errors)
        latest_rows = _pick_latest_rows(all_rows, tickers)
        no_data_count = sum(1 for r in latest_rows if r.basis == "No Data")
        missing_mcap = sum(
            1
            for r in latest_rows
            if r.basis not in ("No Data", "Error") and r.market_cap_idr is None
        )
        missing_fin_ccy = sum(
            1 for r in latest_rows if "finCurrency kosong" in r.notes
        )
        log.info(
            f"Selesai dalam {_format_duration(total_elapsed)}! "
            f"Berhasil: {len(tickers) - len(errors)}/{len(tickers)} "
            f"(No Data: {no_data_count}), Gagal: {len(errors)}."
        )
        log.info(
            f"Kualitas data Latest: missing_mcap={missing_mcap}, "
            f"missing_fin_ccy={missing_fin_ccy}"
        )
        log.info(f"Health yfinance: {yf_counter.summary()}")
        if errors:
            sample = ", ".join(t for t, _ in errors[:20])
            suffix = f" (+{len(errors) - 20} lainnya)" if len(errors) > 20 else ""
            log.warning(f"Ticker gagal (lihat sheet 'Errors' & log): {sample}{suffix}")
        log.info(f"File tersimpan di: {output_path}")
    finally:
        close_logging()
