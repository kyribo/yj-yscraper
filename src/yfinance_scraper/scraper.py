"""Starter scraper untuk data saham Indonesia (IDX) menggunakan yfinance."""

from __future__ import annotations

import argparse
from pathlib import Path

import pandas as pd
import yfinance as yf

DEFAULT_TICKERS = ["^JKSE", "BBCA", "BBRI", "BMRI", "TLKM", "ASII"]


def normalize_ticker(symbol: str) -> str:
    """Pastikan kode saham IDX memakai akhiran .JK (kecuali indeks seperti ^JKSE)."""
    cleaned = symbol.strip().upper()
    if not cleaned:
        raise ValueError("Kode ticker tidak boleh kosong.")
    if cleaned.startswith("^") or "." in cleaned:
        return cleaned
    return f"{cleaned}.JK"


def fetch_history(
    symbol: str,
    period: str = "1mo",
    interval: str = "1d",
) -> pd.DataFrame:
    """Ambil data historis OHLCV dari Yahoo Finance untuk satu ticker."""
    ticker = normalize_ticker(symbol)
    df = yf.Ticker(ticker).history(period=period, interval=interval, auto_adjust=False)
    if df.empty:
        return df
    df.index.name = "Date"
    return df


def save_csv(df: pd.DataFrame, ticker: str, output_dir: Path) -> Path:
    """Simpan DataFrame ke file CSV di folder output."""
    output_dir.mkdir(parents=True, exist_ok=True)
    safe_name = ticker.replace("^", "IDX_").replace(".", "_")
    path = output_dir / f"{safe_name}.csv"
    df.to_csv(path)
    return path


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Ambil data historis saham Indonesia (IDX/.JK) via yfinance."
    )
    parser.add_argument(
        "--tickers",
        nargs="+",
        default=DEFAULT_TICKERS,
        help="Daftar kode saham IDX (contoh: BBCA BBRI ^JKSE). Akhiran .JK ditambahkan otomatis.",
    )
    parser.add_argument(
        "--period",
        default="1mo",
        help="Periode data yfinance (contoh: 5d, 1mo, 3mo, 1y, 5y, max). Default: 1mo",
    )
    parser.add_argument(
        "--interval",
        default="1d",
        help="Interval candle (contoh: 1d, 1wk, 1mo, 1h). Default: 1d",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=Path("data"),
        help="Folder tujuan file CSV. Default: data",
    )
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> None:
    args = parse_args(argv)
    for raw_symbol in args.tickers:
        ticker = normalize_ticker(raw_symbol)
        df = fetch_history(ticker, period=args.period, interval=args.interval)
        if df.empty:
            print(f"[SKIP] {ticker}: tidak ada data ditemukan.")
            continue
        out_path = save_csv(df, ticker, args.output_dir)
        print(f"[OK]   {ticker}: {len(df)} baris -> {out_path}")
