# -*- coding: utf-8 -*-
import datetime as dt
import unittest
from gmr_core.normalize import (
    norm_12nc, split_12nc_cell, norm_pn, split_pns,
    norm_model, model_family, norm_region, norm_date, norm_order_no,
)


class Test12NC(unittest.TestCase):
    def test_mixed_types(self):
        """真实数据：数字与字符串混存。"""
        self.assertEqual(norm_12nc(929004610402), "929004610402")
        self.assertEqual(norm_12nc("929004610402"), "929004610402")
        self.assertEqual(norm_12nc(" 929004610402 "), "929004610402")
        self.assertEqual(norm_12nc(929004610402.0), "929004610402")
        self.assertEqual(norm_12nc("'929004610402'"), "929004610402")
        self.assertEqual(norm_12nc(None), "")

    def test_split_cell(self):
        """GMR 表 F 列：换行分隔的多值。"""
        self.assertEqual(
            split_12nc_cell("929004610401\n929004610801\n929004610601\n"),
            ["929004610401", "929004610801", "929004610601"])
        self.assertEqual(split_12nc_cell("929004610406\n"), ["929004610406"])
        self.assertEqual(split_12nc_cell(None), [])


class TestPN(unittest.TestCase):
    def test_single(self):
        self.assertEqual(norm_pn("OB-40962400-06"), "OB-40962400-06")
        self.assertEqual(norm_pn(" ob-40962400-06 "), "OB-40962400-06")

    def test_multi_code_is_one_material(self):
        """业务确认：A15 / A17 是同一物料的两种编码，取第一个为主编码。"""
        raw = "YYDF-000000-000A15\nYYDF-000000-000A17"
        self.assertEqual(split_pns(raw), ["YYDF-000000-000A15", "YYDF-000000-000A17"])
        self.assertEqual(norm_pn(raw), "YYDF-000000-000A15")

    def test_empty(self):
        self.assertEqual(norm_pn(None), "")
        self.assertEqual(split_pns(""), [])


class TestModel(unittest.TestCase):
    def test_same_product_case_space(self):
        """业务确认：Indoor 与 indoor 是同一产品。"""
        self.assertEqual(norm_model("Indoor "), norm_model("indoor"))
        self.assertEqual(norm_model("NEON"), norm_model("neon"))

    def test_different_categories_never_merge(self):
        """业务确认：不同品类不可统一归类。"""
        families = {
            norm_model("indoor"): "INDOOR",
            norm_model("indoor Pro"): "INDOOR_PRO",
            norm_model("NEON"): "NEON",
            norm_model("OUTDOOR"): "OUTDOOR",
        }
        self.assertEqual(len(set(families)), 4)
        self.assertNotEqual(norm_model("indoor"), norm_model("indoor Pro"))

    def test_family(self):
        self.assertEqual(model_family("Indoor "), "INDOOR")
        self.assertEqual(model_family("indoor Pro"), "INDOOR_PRO")
        self.assertEqual(model_family("NEON"), "NEON")
        self.assertIsNone(model_family("5米延长线/Hue Flux PSU ext cable 1p EU/UK/ANZ"))
        self.assertIsNone(model_family("网桥包/Hue Flux strip light 6m SK EU"))


class TestRegion(unittest.TestCase):
    def test_basic(self):
        self.assertEqual(norm_region("EU"), "EU")
        self.assertEqual(norm_region("eu"), "EU")
        self.assertEqual(norm_region(" EU "), "EU")

    def test_composite_kept(self):
        """复合地区属配件栏（客户确认），保留原样交给归类逻辑。"""
        self.assertEqual(norm_region("EU+ANZ"), "EU+ANZ")


class TestDate(unittest.TestCase):
    def test_formats(self):
        d = dt.date(2026, 11, 18)
        self.assertEqual(norm_date(dt.datetime(2026, 11, 18, 9, 0)), d)
        self.assertEqual(norm_date("2026/11/18"), d)
        self.assertEqual(norm_date("2026-11-18"), d)
        self.assertEqual(norm_date("11/18/2026"), d)
        self.assertEqual(norm_date("2026-11-18出货"), d)

    def test_excel_serial_dates(self):
        """未交货订单的到货时间常是 Excel 序列号（样本 J 列）。"""
        self.assertEqual(norm_date(46045), dt.date(2026, 1, 23))
        self.assertEqual(norm_date(46078), dt.date(2026, 2, 25))
        self.assertEqual(norm_date(46045.0), dt.date(2026, 1, 23))

    def test_unparseable(self):
        """'处理中' 必须返回 None 并进告警，不得静默当 0。"""
        self.assertIsNone(norm_date("处理中"))
        self.assertIsNone(norm_date(None))


class TestOrderNo(unittest.TestCase):
    def test_leading_space(self):
        self.assertEqual(norm_order_no(" VNCGDD26110022"), "VNCGDD26110022")


if __name__ == "__main__":
    unittest.main(verbosity=2)
