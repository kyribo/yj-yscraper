"""Scraper fundamental saham Indonesia (IDX/.JK) dan ekspor ke Excel (.xlsx)."""

from __future__ import annotations

import argparse
from collections.abc import Callable
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from pathlib import Path
import random
import threading
import time
from typing import Any
from zoneinfo import ZoneInfo

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd
import yfinance as yf

from .scraper import normalize_ticker

JAKARTA_TZ = ZoneInfo("Asia/Jakarta")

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


def period_label_for_date(d: date) -> tuple[str, int]:
    """Petakan tanggal akhir periode ke (label Q1/H1/Q3/FY, jumlah kuartal standar)."""
    if d.month in PERIOD_MONTH_TO_LABEL:
        label, quarters = PERIOD_MONTH_TO_LABEL[d.month]
        return f"{label} {d.year}", quarters
    q = (d.month - 1) // 3 + 1
    return f"Q{q} {d.year}", q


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

    expected_months = [m for m in (3, 6, 9, 12)[:quarters_expected]]
    needed_dates = [
        date(target_date.year, m, {3: 31, 6: 30, 9: 30, 12: 31}[m]) for m in expected_months
    ]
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


def scrape_ticker(
    symbol: str,
    fx_provider: FxRateProvider,
    today: date | None = None,
    skip_release_date: bool = False,
) -> list[FundamentalRow]:
    """Ambil dan olah seluruh periode Q1/H1/Q3/FY yang tersedia untuk satu emiten IDX."""
    ticker = normalize_ticker(symbol)
    t = yf.Ticker(ticker)
    info = t.info or {}

    quote_ccy = (info.get("currency") or "IDR").upper()
    fin_ccy = (info.get("financialCurrency") or quote_ccy or "IDR").upper()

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
                notes="Laporan keuangan tidak tersedia di yfinance",
            )
        ]

    rows: list[FundamentalRow] = []
    used_release_dates: set[date] = set()
    for d in all_dates:
        period_str, q_expected = period_label_for_date(d)
        rev_raw, rev_months, rev_basis = compute_ytd_metric(d, q_rev, a_rev, q_expected)
        ni_raw, ni_months, ni_basis = compute_ytd_metric(d, q_ni, a_ni, q_expected)

        # Skip completely empty placeholder periods
        if rev_raw is None and ni_raw is None:
            continue

        fx_rate = fx_provider.get_rate(fin_ccy, d)
        notes: list[str] = []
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
    """Deteksi apakah error bersifat sementara (rate limit / timeout / koneksi)."""
    exc_name = type(exc).__name__.lower()
    msg = str(exc).lower()
    combined = f"{exc_name} {msg}"
    if any(k in combined for k in _NON_RETRYABLE_KEYWORDS):
        return False
    if isinstance(exc, (TimeoutError, ConnectionError)):
        return True
    return any(k in combined for k in _RETRYABLE_KEYWORDS)


def scrape_ticker_with_retry(
    ticker: str,
    fx_provider: FxRateProvider,
    today: date,
    retries: int = 3,
    backoff_base: float = 2.0,
    skip_release_date: bool = False,
    scrape_fn: Callable[..., list[FundamentalRow]] | None = None,
    sleep_fn: Callable[[float], None] = time.sleep,
) -> list[FundamentalRow]:
    """Jalankan scrape_ticker dengan retry dan exponential backoff + jitter untuk error sementara."""
    fn = scrape_fn or scrape_ticker
    attempt = 0
    while True:
        try:
            return fn(ticker, fx_provider, today=today, skip_release_date=skip_release_date)
        except Exception as exc:
            if attempt >= retries or not is_retryable_error(exc):
                raise
            delay = backoff_base * (2**attempt) + random.uniform(0.0, 0.5)
            sleep_fn(delay)
            attempt += 1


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
    workers: int = 6,
    retries: int = 3,
    backoff_base: float = 2.0,
    skip_release_date: bool = False,
    scrape_fn: Callable[..., list[FundamentalRow]] | None = None,
    sleep_fn: Callable[[float], None] = time.sleep,
) -> tuple[list[FundamentalRow], list[tuple[str, str]]]:
    """Ambil data banyak ticker secara paralel menggunakan ThreadPoolExecutor."""
    total = len(tickers)
    max_workers = max(1, min(workers, total))
    all_rows: list[FundamentalRow] = []
    errors: list[tuple[str, str]] = []
    print_lock = threading.Lock()
    start_all = time.monotonic()

    def run_one(ticker: str) -> tuple[str, list[FundamentalRow], float, str | None]:
        t0 = time.monotonic()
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
            if err_msg is not None:
                errors.append((ticker, err_msg))
                status = f"ERROR ({err_msg[:80]})"
            else:
                ok_count += 1
                status = f"{len(rows)} periode"

            elapsed = time.monotonic() - start_all
            avg = elapsed / completed
            eta = avg * (total - completed)
            with print_lock:
                print(
                    f"[{completed:>{len(str(total))}}/{total}] {ticker:<8} -> {status} "
                    f"({took:.1f}s) | ok:{ok_count} err:{len(errors)} | ETA {_format_duration(eta)}",
                    flush=True,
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
        "--workers",
        type=int,
        default=6,
        help="Jumlah thread paralel (rekomendasi: 4-8). Default: 6",
    )
    parser.add_argument(
        "--retries",
        type=int,
        default=3,
        help="Jumlah percobaan ulang saat kena rate limit / error sementara. Default: 3",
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
    if args.limit is not None and args.limit < 1:
        raise SystemExit("--limit harus >= 1")

    tickers = read_tickers(args.input)
    if not tickers:
        raise SystemExit(f"Tidak ada kode saham valid di {args.input}")
    if args.limit is not None:
        tickers = tickers[: args.limit]

    now_jkt = datetime.now(JAKARTA_TZ)
    fx_provider = FxRateProvider()
    print(
        f"Memulai scraping {len(tickers)} kode saham "
        f"(workers={min(args.workers, len(tickers))}, retries={args.retries}, "
        f"skip_release_date={args.skip_release_date}) ..."
    )
    try:
        fx_provider.get_rate("USD", now_jkt.date())
    except Exception as exc:
        print(f"[WARN] Pre-warm kurs USDIDR=X gagal (akan dicoba ulang saat dibutuhkan): {exc}")

    t_start = time.monotonic()
    all_rows, errors = scrape_tickers_parallel(
        tickers,
        fx_provider,
        today=now_jkt.date(),
        workers=args.workers,
        retries=args.retries,
        skip_release_date=args.skip_release_date,
    )
    total_elapsed = time.monotonic() - t_start

    timestamp = now_jkt.strftime("%Y%m%d_%H%M%S")
    output_path = args.output_dir / f"idx_fundamentals_{timestamp}.xlsx"
    export_to_xlsx(all_rows, tickers, output_path, errors=errors)
    print(
        f"\nSelesai dalam {_format_duration(total_elapsed)}! "
        f"Berhasil: {len(tickers) - len(errors)}/{len(tickers)}, Gagal: {len(errors)}."
    )
    if errors:
        sample = ", ".join(t for t, _ in errors[:20])
        suffix = f" (+{len(errors) - 20} lainnya)" if len(errors) > 20 else ""
        print(f"Ticker gagal (lihat sheet 'Errors'): {sample}{suffix}")
    print(f"File tersimpan di: {output_path}")
