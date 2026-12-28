"""Unit test offline untuk logika perhitungan fundamental IDX."""

from __future__ import annotations

from datetime import date
from pathlib import Path
import tempfile
import unittest

import openpyxl
import pandas as pd

from yfinance_scraper.fundamentals import (
    FundamentalRow,
    calculate_annualized_per,
    calculate_pbv,
    compute_ytd_metric,
    export_to_xlsx,
    extract_net_income,
    format_ratio,
    format_tbm,
    match_release_date,
    period_label_for_date,
    read_tickers,
)


class TestFundamentals(unittest.TestCase):
    def test_format_tbm(self) -> None:
        self.assertEqual(format_tbm(734_185_534_783_488), "734.19 T")
        self.assertEqual(format_tbm(12_345_678_901), "12.35 B")
        self.assertEqual(format_tbm(567_890_000), "567.89 M")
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
