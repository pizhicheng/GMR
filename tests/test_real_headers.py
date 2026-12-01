# -*- coding: utf-8 -*-
"""用真实数据验证周编码解析（这是后续所有计算的地基）。"""
import os
import unittest

import openpyxl

from gmr_core.week import WeekKey, parse_week, weeks_between

DATA = os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(
    os.path.abspath(__file__)))), "WK2647-GMR")
GMR_FILE = os.path.join(DATA, "KingUnion GMR WK2647.xlsx")
FCST_FILE = os.path.join(DATA, "WK2647 FCST KingUnion.xlsm")
SPEC_FILE = os.path.join(DATA, "GMR电源规格整理数据整合公式表-WK2647.xlsx")


@unittest.skipUnless(os.path.isdir(DATA), "样本数据目录不存在")
class TestGmrHeaders(unittest.TestCase):
    def test_121_weeks(self):
        wb = openpyxl.load_workbook(GMR_FILE, data_only=True, read_only=True)
        ws = wb["WK47 GMR"]
        hdr = next(ws.iter_rows(min_row=1, max_row=1, max_col=200, values_only=True))
        wb.close()
        weeks = [parse_week(h) for h in hdr if parse_week(h)]
        self.assertEqual(len(weeks), 121, f"实际 {len(weeks)} 周")
        self.assertEqual(weeks[0], WeekKey(2025, 30))
        self.assertEqual(weeks[-1], WeekKey(2027, 45))
        # 连续无断档，且 2026 年 53 周在其中
        self.assertEqual(weeks, weeks_between(weeks[0], weeks[-1]))
        self.assertIn(WeekKey(2026, 53), weeks)


@unittest.skipUnless(os.path.isdir(DATA), "样本数据目录不存在")
class TestFcstHeaders(unittest.TestCase):
    def test_60_weeks(self):
        wb = openpyxl.load_workbook(FCST_FILE, data_only=True, read_only=True)
        ws = wb["Intake Plan"]
        hdr = None
        for row in ws.iter_rows(min_row=1, max_row=10, max_col=90, values_only=True):
            if row and row[0] == "Version":
                hdr = row
                break
        wb.close()
        weeks = [parse_week(h) for h in hdr if parse_week(h)]
        self.assertEqual(len(weeks), 60)
        self.assertEqual(weeks[0], WeekKey(2026, 39))
        self.assertEqual(weeks[-1], WeekKey(2027, 45))
        self.assertEqual(weeks, weeks_between(weeks[0], weeks[-1]))

    def test_alignment_with_gmr(self):
        """FCST 与 GMR 在重叠区间必须落到同一批 WeekKey 上。"""
        wb = openpyxl.load_workbook(FCST_FILE, data_only=True, read_only=True)
        ws = wb["Intake Plan"]
        hdr = next(r for r in ws.iter_rows(min_row=1, max_row=10, max_col=90, values_only=True)
                   if r and r[0] == "Version")
        wb.close()
        fcst_weeks = {parse_week(h) for h in hdr if parse_week(h)}

        wb = openpyxl.load_workbook(GMR_FILE, data_only=True, read_only=True)
        ws = wb["WK47 GMR"]
        gmr_hdr = next(ws.iter_rows(min_row=1, max_row=1, max_col=200, values_only=True))
        wb.close()
        gmr_weeks = {parse_week(h) for h in gmr_hdr if parse_week(h)}

        overlap = fcst_weeks & gmr_weeks
        # FCST 的 60 周应几乎全部落在 GMR 的 121 周里（W39 2026 起）
        self.assertGreaterEqual(len(overlap), 59, f"重叠仅 {len(overlap)} 周")


@unittest.skipUnless(os.path.isdir(DATA), "样本数据目录不存在")
class TestSpecSheetDirtyHeader(unittest.TestCase):
    def test_w272027(self):
        """电源规格表列头脏值 W272027 必须能解析。"""
        wb = openpyxl.load_workbook(SPEC_FILE, data_only=True, read_only=True)
        ws = wb["电源+控制器"]
        hdr = next(ws.iter_rows(min_row=1, max_row=1, max_col=80, values_only=True))
        wb.close()
        dirty = [h for h in hdr if h and str(h).strip() == "W272027"]
        self.assertEqual(len(dirty), 1, "样本里应存在 W272027")
        self.assertEqual(parse_week(dirty[0]), WeekKey(2027, 27))


if __name__ == "__main__":
    unittest.main(verbosity=2)
