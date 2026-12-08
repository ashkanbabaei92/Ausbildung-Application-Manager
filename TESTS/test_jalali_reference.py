"""Tests for the Python reference implementation (run: python3 -m unittest)."""
import datetime
import os
import sys
import unittest

sys.path.insert(0, os.path.dirname(__file__))
import jalali_reference as jr

KNOWN = [
    ((2026, 3, 21), (1405, 1, 1)),
    ((2026, 12, 7), (1405, 9, 16)),
    ((2026, 12, 21), (1405, 9, 30)),
    ((2027, 1, 4), (1405, 10, 14)),
    ((2021, 3, 20), (1399, 12, 30)),
    ((2024, 3, 20), (1403, 1, 1)),
    ((2024, 2, 29), (1402, 12, 10)),
    ((2025, 3, 20), (1403, 12, 30)),
    ((2026, 3, 20), (1404, 12, 29)),
]


class TestReference(unittest.TestCase):
    def test_known_dates(self):
        for g, j in KNOWN:
            with self.subTest(g=g):
                self.assertEqual(jr.gregorian_to_jalali(*g), j)
                self.assertEqual(jr.jalali_to_gregorian(*j), g)

    def test_against_jdatetime(self):
        try:
            import jdatetime
        except ImportError:
            self.skipTest("jdatetime not installed")
        d = datetime.date(1925, 1, 1)
        end = datetime.date(2100, 12, 31)
        n = 0
        while d <= end:
            jd = jdatetime.date.fromgregorian(date=d)
            self.assertEqual(jr.gregorian_to_jalali(d.year, d.month, d.day),
                             (jd.year, jd.month, jd.day), str(d))
            n += 1
            d += datetime.timedelta(days=1)
        self.assertGreater(n, 60000)

    def test_roundtrip_and_leap(self):
        for jy in range(1200, 1600):
            ml = jr.jalali_month_length(jy, 12)
            self.assertIn(ml, (29, 30))
            self.assertEqual(jr.is_leap_jalali_year(jy), ml == 30)
            for jm in range(1, 13):
                for jd in range(1, jr.jalali_month_length(jy, jm) + 1):
                    g = jr.jalali_to_gregorian(jy, jm, jd)
                    self.assertEqual(jr.gregorian_to_jalali(*g), (jy, jm, jd))

    def test_leap_years(self):
        for y in (1399, 1403, 1408):
            self.assertTrue(jr.is_leap_jalali_year(y), y)
        for y in (1400, 1401, 1402, 1404, 1405):
            self.assertFalse(jr.is_leap_jalali_year(y), y)


if __name__ == "__main__":
    unittest.main()
