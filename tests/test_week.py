# -*- coding: utf-8 -*-
import datetime as dt
import unittest
from gmr_core.week import WeekKey, parse_week, weeks_between, iso_weeks_in_year, from_date


class TestParse(unittest.TestCase):
    def test_gmr_style(self):
        self.assertEqual(parse_week("WK2647"), WeekKey(2026, 47))
        self.assertEqual(parse_week("wk2647"), WeekKey(2026, 47))
        self.assertEqual(parse_week(" WK2647 "), WeekKey(2026, 47))

    def test_fcst_style(self):
        self.assertEqual(parse_week("W47 2026"), WeekKey(2026, 47))
        self.assertEqual(parse_week("W1 2027"), WeekKey(2027, 1))

    def test_iso_style(self):
        self.assertEqual(parse_week("2026W47"), WeekKey(2026, 47))
        self.assertEqual(parse_week("2026W50"), WeekKey(2026, 50))

    def test_same_week_two_spellings(self):
        """业务确认：WK2710 与 W10 2027 是同一周。"""
        self.assertEqual(parse_week("WK2710"), parse_week("W10 2027"))
        self.assertEqual(parse_week("WK2710"), WeekKey(2027, 10))

    def test_dirty_header(self):
        """电源规格表真实脏值 W272027 -> W27 2027。"""
        self.assertEqual(parse_week("W272027"), WeekKey(2027, 27))

    def test_date_input(self):
        self.assertEqual(parse_week(dt.date(2026, 11, 18)), WeekKey(2026, 47))
        self.assertEqual(parse_week(dt.datetime(2026, 11, 18, 9, 0)), WeekKey(2026, 47))

    def test_invalid(self):
        for bad in (None, "", "abc", "WK9999", "W60 2026", 0):
            self.assertIsNone(parse_week(bad), msg=repr(bad))


class TestIsoWeeks(unittest.TestCase):
    def test_2026_has_53(self):
        """2026 年 ISO 有 53 周（GMR 表里确实存在 WK2653）。"""
        self.assertEqual(iso_weeks_in_year(2026), 53)
        self.assertEqual(parse_week("WK2653"), WeekKey(2026, 53))

    def test_2025_2027_have_52(self):
        self.assertEqual(iso_weeks_in_year(2025), 52)
        self.assertEqual(iso_weeks_in_year(2027), 52)

    def test_53_rejected_for_52_week_year(self):
        self.assertIsNone(parse_week("WK2753"))


class TestConvert(unittest.TestCase):
    def test_labels(self):
        w = WeekKey(2026, 47)
        self.assertEqual(w.gmr(), "WK2647")
        self.assertEqual(w.fcst(), "W47 2026")
        self.assertEqual(w.iso(), "2026W47")

    def test_roundtrip(self):
        for raw in ("WK2530", "WK2647", "WK2653", "WK2701", "WK2745"):
            w = parse_week(raw)
            self.assertEqual(parse_week(w.gmr()), w)
            self.assertEqual(parse_week(w.fcst()), w)

    def test_monday_sunday(self):
        w = WeekKey(2026, 47)
        self.assertEqual(w.monday(), dt.date(2026, 11, 16))
        self.assertEqual(w.sunday(), dt.date(2026, 11, 22))
        self.assertEqual(from_date(dt.date(2026, 11, 18)), w)

    def test_shift_across_year(self):
        self.assertEqual(WeekKey(2026, 53).shift(1), WeekKey(2027, 1))
        self.assertEqual(WeekKey(2027, 1).shift(-1), WeekKey(2026, 53))

    def test_weeks_between(self):
        ws = weeks_between(WeekKey(2026, 50), WeekKey(2027, 2))
        self.assertEqual([w.iso() for w in ws],
                         ["2026W50", "2026W51", "2026W52", "2026W53", "2027W01", "2027W02"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
