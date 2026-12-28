"""Unit test offline untuk logika perhitungan fundamental IDX."""

from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor
from datetime import date
import logging
from pathlib import Path
import tempfile
import threading
import time
import unittest
from unittest.mock import patch

import openpyxl
import pandas as pd

from yfinance_scraper.fundamentals import (
    CrumbGuard,
    FundamentalRow,
    FxRateProvider,
    InfoFetchError,
    calculate_annualized_per,
    calculate_pbv,
    compute_ytd_metric,
    export_to_xlsx,
    extract_net_income,
    format_ratio,
    format_tbm,
    is_poisoned_crumb,
    is_retryable_error,
    is_valid_info,
    match_release_date,
    period_label_for_date,
    read_tickers,
    scrape_ticker,
    scrape_ticker_with_retry,
    scrape_tickers_parallel,
    setup_logging,
)


class TestFundamentals(unittest.TestCase):
    def test_format_tbm(self) -> None:
        self.assertEqual(format_tbm(734_185_534_783_488), "734.19 T")
        self.assertEqual(format_tbm(12_345_678_901), "12.35 B")
        self.assertEqual(format_tbm(567_890_000), "567.89 M")
        self.assertEqual(format_tbm(999_999_000_000), "1.00 T")
        self.assertEqual(format_tbm(999_999_000), "1.00 B")
        self.assertEqual(format_tbm(-2_500_000_000_000), "-2.50 T")
        self.assertEqual(format_tbm(None), "N/A")

    def test_format_ratio(self) -> None:
        self.assertEqual(format_ratio(12.345), "12.35")
        self.assertEqual(format_ratio(-3.1), "-3.10")
        self.assertEqual(format_ratio(None), "N/A")

    def test_read_tickers(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            p = Path(tmp) / "stk.txt"
            p.write_text("# comment\nASII\n\nbbca\nASII\nADRO.JK\n", encoding="utf-8")
            self.assertEqual(read_tickers(p), ["ASII.JK", "BBCA.JK", "ADRO.JK"])

    def test_period_label_for_date(self) -> None:
        self.assertEqual(period_label_for_date(date(2026, 3, 31)), ("Q1 2026", 1))
        self.assertEqual(period_label_for_date(date(2026, 6, 30)), ("H1 2026", 2))
        self.assertEqual(period_label_for_date(date(2026, 9, 30)), ("Q3 2026", 3))
        self.assertEqual(period_label_for_date(date(2025, 12, 31)), ("FY 2025", 4))
        # Non-December FY end (e.g., AMOR.JK with June 30 FY end)
        self.assertEqual(period_label_for_date(date(2026, 6, 30), fy_end_month=6), ("FY 2026", 4))
        self.assertEqual(period_label_for_date(date(2026, 9, 30), fy_end_month=6), ("Q1 2027", 1))
        self.assertEqual(period_label_for_date(date(2026, 12, 31), fy_end_month=6), ("H1 2027", 2))
        self.assertEqual(period_label_for_date(date(2026, 3, 31), fy_end_month=6), ("Q3 2026", 3))

    def test_compute_ytd_metric(self) -> None:
        q_vals = {
            date(2026, 3, 31): 10.0,
            date(2026, 6, 30): 12.0,
            date(2026, 9, 30): 14.0,
        }
        a_vals = {date(2025, 12, 31): 48.0}
        self.assertEqual(compute_ytd_metric(date(2026, 3, 31), q_vals, a_vals, 1), (10.0, 3, "YTD (3M)"))
        self.assertEqual(compute_ytd_metric(date(2026, 6, 30), q_vals, a_vals, 2), (22.0, 6, "YTD (6M)"))
        self.assertEqual(compute_ytd_metric(date(2026, 9, 30), q_vals, a_vals, 3), (36.0, 9, "YTD (9M)"))
        self.assertEqual(compute_ytd_metric(date(2025, 12, 31), q_vals, a_vals, 4), (48.0, 12, "FY (12M)"))
        # Non-December FY Q3 sum (Mar + Dec + Sep)
        q_june_fy = {
            date(2025, 9, 30): 5.0,
            date(2025, 12, 31): 6.0,
            date(2026, 3, 31): 7.0,
        }
        self.assertEqual(
            compute_ytd_metric(date(2026, 3, 31), q_june_fy, {}, 3),
            (18.0, 9, "YTD (9M)"),
        )
        # Incomplete prior year falls back to standalone
        q_partial = {date(2025, 9, 30): 9.0}
        self.assertEqual(
            compute_ytd_metric(date(2025, 9, 30), q_partial, a_vals, 3),
            (9.0, 3, "Standalone (3M)"),
        )

    def test_per_and_pbv(self) -> None:
        self.assertAlmostEqual(calculate_annualized_per(1200.0, 30.0, 3) or 0, 10.0)
        self.assertAlmostEqual(calculate_annualized_per(1200.0, 60.0, 6) or 0, 10.0)
        self.assertAlmostEqual(calculate_annualized_per(1200.0, 90.0, 9) or 0, 10.0)
        self.assertAlmostEqual(calculate_annualized_per(1200.0, 120.0, 12) or 0, 10.0)
        self.assertIsNone(calculate_annualized_per(1200.0, 0.0, 12))
        self.assertAlmostEqual(calculate_pbv(500.0, 250.0) or 0, 2.0)
        self.assertIsNone(calculate_pbv(500.0, 0.0))

    def test_match_release_date(self) -> None:
        dates = [date(2026, 4, 24), date(2026, 7, 29), date(2026, 10, 30), date(2027, 1, 26)]
        self.assertEqual(
            match_release_date(date(2026, 3, 31), dates, today=date(2026, 12, 28), max_lag_days=100),
            ("2026-04-24", date(2026, 4, 24)),
        )
        self.assertEqual(
            match_release_date(
                date(2026, 6, 30),
                dates,
                today=date(2026, 12, 28),
                max_lag_days=100,
                excluded_dates={date(2026, 10, 30)},
            ),
            ("2026-07-29", date(2026, 7, 29)),
        )
        # Prevent H1 from reusing Q3 release date when H1 release date is missing
        self.assertEqual(
            match_release_date(
                date(2026, 6, 30),
                [date(2026, 10, 30)],
                today=date(2026, 12, 28),
                max_lag_days=100,
                excluded_dates={date(2026, 10, 30)},
            ),
            ("N/A", None),
        )
        self.assertEqual(
            match_release_date(date(2026, 12, 31), dates, today=date(2026, 12, 28), max_lag_days=150),
            ("Est. 2027-01-26", date(2027, 1, 26)),
        )
        self.assertEqual(
            match_release_date(date(2025, 3, 31), dates, today=date(2026, 12, 28), max_lag_days=100),
            ("N/A", None),
        )

    def test_extract_net_income_eps_fallback(self) -> None:
        df = pd.DataFrame(
            {"2026-09-30": [float("nan"), 0.018013, 10_086_050_000.0]},
            index=["Net Income", "Basic EPS", "Basic Average Shares"],
        )
        val, key = extract_net_income(df, "2026-09-30")
        self.assertAlmostEqual(val or 0.0, 181_680_018.65, places=2)
        self.assertEqual(key, "est:Basic EPSxBasic Average Shares")

    def test_fx_provider_thread_safe_single_fetch(self) -> None:
        provider = FxRateProvider()
        calls = 0
        call_lock = threading.Lock()
        dates = pd.to_datetime(["2026-09-29", "2026-09-30", "2026-10-01"])
        fake_hist = pd.DataFrame({"Close": [17980.0, 17736.4, 17884.8]}, index=dates)

        class FakeTicker:
            def __init__(self, _pair: str) -> None:
                pass

            def history(self, **_kwargs: object) -> pd.DataFrame:
                nonlocal calls
                time.sleep(0.05)
                with call_lock:
                    calls += 1
                return fake_hist

        with patch("yfinance_scraper.fundamentals.yf.Ticker", FakeTicker):
            with ThreadPoolExecutor(max_workers=10) as pool:
                results = list(
                    pool.map(lambda _i: provider.get_rate("USD", date(2026, 9, 30)), range(10))
                )

        self.assertEqual(calls, 1)
        self.assertEqual(results, [17736.4] * 10)
        # Weekend fallback picks prior trading day (2026-09-30)
        with patch("yfinance_scraper.fundamentals.yf.Ticker", FakeTicker):
            self.assertEqual(provider.get_rate("USD", date(2026, 10, 4)), 17884.8)

    def test_retry_and_parallel_ordering(self) -> None:
        self.assertTrue(is_retryable_error(RuntimeError("HTTP 429 Too Many Requests")))
        self.assertTrue(is_retryable_error(TimeoutError("read timed out")))
        self.assertFalse(is_retryable_error(RuntimeError("404 Not Found")))
        self.assertFalse(is_retryable_error(RuntimeError("No data found, symbol may be delisted")))

        sleeps: list[float] = []
        attempts: dict[str, int] = {}
        attempts_lock = threading.Lock()

        def fake_scrape(
            ticker: str,
            _fx: FxRateProvider,
            today: date,
            skip_release_date: bool = False,
        ) -> list[FundamentalRow]:
            with attempts_lock:
                attempts[ticker] = attempts.get(ticker, 0) + 1
                n = attempts[ticker]
            # Simulate out-of-order completion
            if ticker == "AAA.JK":
                time.sleep(0.04)
            if ticker == "BBB.JK" and n == 1:
                raise RuntimeError("429 Too Many Requests")
            if ticker == "CCC.JK":
                raise RuntimeError("404 Not Found")
            return [
                FundamentalRow(
                    ticker=ticker,
                    period="Q3 2026",
                    basis="YTD (9M)",
                    period_end=date(2026, 9, 30),
                    release_date="N/A" if skip_release_date else "2026-10-28",
                    market_cap_idr=1e12,
                    revenue_idr=1e11,
                    net_income_idr=1e10,
                    per_annualized=75.0,
                    pbv=2.0,
                    orig_currency="IDR",
                    fx_rate=1.0,
                    equity_idr=5e11,
                    equity_date=date(2026, 9, 30),
                    notes="",
                )
            ]

        fx = FxRateProvider()
        rows = scrape_ticker_with_retry(
            "BBB.JK",
            fx,
            today=date(2026, 12, 28),
            retries=2,
            backoff_base=0.1,
            scrape_fn=fake_scrape,
            sleep_fn=sleeps.append,
        )
        self.assertEqual(len(rows), 1)
        self.assertEqual(len(sleeps), 1)

        attempts.clear()
        tickers = ["AAA.JK", "BBB.JK", "CCC.JK"]
        all_rows, errors = scrape_tickers_parallel(
            tickers,
            fx,
            today=date(2026, 12, 28),
            workers=3,
            retries=2,
            backoff_base=0.01,
            delay=0.0,
            skip_release_date=True,
            scrape_fn=fake_scrape,
            sleep_fn=sleeps.append,
        )
        self.assertEqual(len(errors), 1)
        self.assertEqual(errors[0][0], "CCC.JK")
        self.assertEqual(attempts["CCC.JK"], 1)  # 404 is not retried
        self.assertEqual(attempts["BBB.JK"], 2)  # 429 succeeded on retry

        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "parallel.xlsx"
            export_to_xlsx(all_rows, tickers, out, errors=errors)
            wb = openpyxl.load_workbook(out)
            self.assertEqual(wb.sheetnames, ["Latest", "All Periods", "Raw (IDR)", "Errors"])
            latest_tickers = [wb["Latest"].cell(row=r, column=1).value for r in range(2, 5)]
            self.assertEqual(latest_tickers, ["AAA.JK", "BBB.JK", "CCC.JK"])
            self.assertEqual(wb["Errors"]["A2"].value, "CCC.JK")

    def test_crumb_guard_clears_poisoned_crumb(self) -> None:
        self.assertTrue(is_poisoned_crumb(None))
        self.assertTrue(is_poisoned_crumb(""))
        self.assertTrue(is_poisoned_crumb("Too Many Requests"))
        self.assertTrue(is_poisoned_crumb("<html>error</html>"))
        self.assertFalse(is_poisoned_crumb("abc123XYZ"))

        self.assertFalse(is_valid_info({}))
        self.assertFalse(is_valid_info({"trailingPegRatio": None}))
        self.assertTrue(is_valid_info({"symbol": "AADI.JK", "financialCurrency": "USD"}))
        self.assertTrue(is_retryable_error(InfoFetchError("info kosong")))

        class FakeSession:
            class Cookies:
                def clear(self) -> None:
                    pass

            def __init__(self) -> None:
                self.cookies = self.Cookies()

        class FakeYfData:
            def __init__(self) -> None:
                self._crumb: str | None = "Too Many Requests"
                self._cookie = None
                self._logged_in = False
                self._cookie_lock = threading.Lock()
                self._session = FakeSession()
                self.calls = 0

            def _get_cookie_and_crumb(self, timeout: int = 15) -> tuple[str | None, str]:
                self.calls += 1
                if self.calls == 1:
                    self._crumb = "Too Many Requests"
                    raise RuntimeError("429 Too Many Requests")
                self._crumb = "valid_crumb_123"
                return self._crumb, "basic"

        fake_data = FakeYfData()
        sleeps: list[float] = []
        guard = CrumbGuard(cooldown_seconds=0.0)
        with patch("yfinance_scraper.fundamentals.YfData", return_value=fake_data):
            ok = guard.ensure_valid(
                force_reset=False,
                max_retries=3,
                backoff_base=0.1,
                sleep_fn=sleeps.append,
            )
        self.assertTrue(ok)
        self.assertEqual(fake_data._crumb, "valid_crumb_123")
        self.assertEqual(fake_data.calls, 2)
        self.assertEqual(len(sleeps), 1)

    def test_empty_statements_returns_no_data_not_ttm(self) -> None:
        class FakeTicker:
            def __init__(self, _sym: str) -> None:
                self.info = {
                    "symbol": "AXIO.JK",
                    "currency": "IDR",
                    "financialCurrency": "IDR",
                    "marketCap": 881_860_000_000,
                    "totalRevenue": 1_881_056_870_400,
                    "netIncomeToCommon": 95_765_299_200,
                    "priceToBook": 1.60,
                }
                self.quarterly_income_stmt = pd.DataFrame()
                self.income_stmt = pd.DataFrame()
                self.quarterly_balance_sheet = pd.DataFrame()
                self.balance_sheet = pd.DataFrame()

        with patch("yfinance_scraper.fundamentals.yf.Ticker", FakeTicker):
            rows = scrape_ticker(
                "AXIO.JK",
                FxRateProvider(),
                today=date(2026, 12, 28),
                skip_release_date=True,
            )
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0].basis, "No Data")
        self.assertIsNone(rows[0].revenue_idr)
        self.assertIsNone(rows[0].net_income_idr)
        self.assertIsNone(rows[0].pbv)

    def test_setup_logging_captures_app_and_yfinance(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            log_file = Path(tmp) / "yscrap_test.log"
            logger, yf_counter, cleanup = setup_logging(log_file)
            try:
                logger.info("hello info")
                logger.warning("hello retry warning")
                yf_log = logging.getLogger("yfinance")
                yf_log.warning("Crumb fetch rate-limited (HTTP 429), continuing without crumb")
                yf_log.error("HTTP Error 401: Invalid Crumb")
                yf_log.error("PTRO.JK: No earnings dates found, symbol may be delisted")
            finally:
                cleanup()

            content = log_file.read_text(encoding="utf-8")
            self.assertIn("[INFO] yfinance_scraper: hello info", content)
            self.assertIn("[WARNING] yfinance_scraper: hello retry warning", content)
            self.assertIn("[ERROR] yfinance: PTRO.JK: No earnings dates found", content)
            self.assertEqual(yf_counter.counts["429"], 1)
            self.assertEqual(yf_counter.counts["401"], 1)
            self.assertEqual(yf_counter.counts["invalid_crumb"], 2)
            self.assertEqual(yf_counter.counts["no_earnings_dates"], 1)
            self.assertEqual(logging.getLogger("yfinance").handlers, [])

    def test_export_to_xlsx(self) -> None:
        rows = [
            FundamentalRow(
                ticker="BBCA.JK",
                period="Q3 2026",
                basis="YTD (9M)",
                period_end=date(2026, 9, 30),
                release_date="2026-10-27",
                market_cap_idr=734_185_534_783_488.0,
                revenue_idr=90_000_000_000_000.0,
                net_income_idr=45_000_000_000_000.0,
                per_annualized=12.24,
                pbv=2.59,
                orig_currency="IDR",
                fx_rate=1.0,
                equity_idr=283_419_338_000_000.0,
                equity_date=date(2026, 9, 30),
                notes="Rev key: Operating Revenue",
            )
        ]
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "test.xlsx"
            export_to_xlsx(rows, ["BBCA.JK"], out)
            wb = openpyxl.load_workbook(out)
            self.assertEqual(wb.sheetnames, ["Latest", "All Periods", "Raw (IDR)"])
            self.assertEqual(wb["Latest"]["F2"].value, "734.19 T")
            self.assertEqual(wb["Latest"]["I2"].value, "12.24")
            self.assertEqual(wb["Raw (IDR)"]["F2"].value, 734_185_534_783_488)


if __name__ == "__main__":
    unittest.main()
