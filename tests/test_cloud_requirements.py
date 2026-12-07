# -*- coding: utf-8 -*-
"""本次云端需求新增的口径测试：A17 国内/越南拆分、控制器规格汇总。"""
import unittest

from gmr_core.engine import compute
from gmr_core.ingest import FcstBook, Material, OrderLine, KF_UNCONSTR
from gmr_core.rules import match_manual_rule
from gmr_core.week import WeekKey

W47 = WeekKey(2026, 47)
W48 = WeekKey(2026, 48)


def mat(pn, ph, spec, ncs, production="domestic", manual_stock=None):
    return Material(
        key=f"{pn}|{ph}", pn=pn, pn_aliases=[], ph_12nc=ph,
        spec=spec, mtype="", manufacturer="", mpn="",
        moq=None, mpq=None, lt_weeks=None, usage=1.0,
        id12ncs=list(ncs), production=production,
        template_key=f"{pn}|{ph}", manual_stock=manual_stock,
    )


class TestManualRule(unittest.TestCase):
    def test_same_pn_ph_distinguished_by_description(self):
        # 样本 WK2649：A17 国内版/越南版 PH-12NC 完全相同，只能靠 Description 区分。
        domestic = mat("YYDF-000000-000A17", "442296664301",
                       "ZOYO控制器（单路）", [], "domestic")
        vietnam = mat("YYDF-000000-000A17", "442296664301",
                      "ZOYO控制器（Vietnam）", [], "vietnam")
        self.assertIsNone(match_manual_rule(domestic.pn, domestic.ph_12nc, domestic.spec))
        rule = match_manual_rule(vietnam.pn, vietnam.ph_12nc, vietnam.spec)
        self.assertIsNotNone(rule)
        self.assertEqual(rule.mode, "intake_only")
        self.assertEqual(rule.intake_from_12nc, "929004610401")


class TestControllerAggregation(unittest.TestCase):
    def test_domestic_a17_sums_specs_and_vietnam_a17_uses_single_12nc(self):
        materials = [
            mat("OB-TEST-20W", "1", "IP20欧规20WCE", ["929004610401"]),
            mat("OB-TEST-60W", "2", "IP20欧规60WCE", ["929004610402"]),
            mat("YYDF-000000-000A17", "442296664301", "ZOYO控制器（单路）", []),
            mat("YYDF-000000-000A17", "442296664301",
                "ZOYO控制器（Vietnam）", [], "vietnam", manual_stock=500.0),
        ]
        fcst = FcstBook(
            data={
                "929004610401": {KF_UNCONSTR: {W47: 100.0, W48: 110.0}},
                "929004610402": {KF_UNCONSTR: {W47: 200.0, W48: 220.0}},
            },
            usage={"929004610401": 1.0, "929004610402": 1.0},
            weeks=[W47, W48],
        )
        orders = [
            OrderLine(id12nc="929004610401", model="", family=None, region="",
                      req_week=W48, qty=10.0),
            OrderLine(id12nc="929004610402", model="", family=None, region="",
                      req_week=W48, qty=20.0),
        ]
        result = compute(materials, fcst, orders, [],
                         {"YYDF-000000-000A17": 500.0},
                         [W47, W48], W47)

        by_key = {}
        for p in result.plans:
            by_key.setdefault(p.material.production, []).append(p)

        domestic = by_key["domestic"][-1]
        self.assertEqual(domestic.intake[W47], 300.0)
        self.assertEqual(domestic.order[W47], 30.0)
        self.assertIn("控制器汇总", domestic.calc["order"])
        self.assertIn("控制器汇总", domestic.calc["intake"])
        # 悬停时除了口径，还要能看到命中的源数据与数量。
        order_src = " ".join(domestic.source["order"][W47.iso()])
        intake_src = " ".join(domestic.source["intake"][W47.iso()])
        self.assertIn("929004610401", order_src)
        self.assertIn("数量 10", order_src)
        self.assertIn("929004610402", order_src)
        self.assertIn("数量 20", order_src)
        self.assertIn("Unconstr Snapshot 100", intake_src)
        self.assertIn("Unconstr Snapshot 200", intake_src)

        vietnam = by_key["vietnam"][0]
        self.assertTrue(vietnam.manual)
        self.assertEqual(vietnam.intake[W47], 100.0)
        self.assertEqual(vietnam.order.get(W47, 0.0), 0.0)
        self.assertEqual(vietnam.stock, 500.0)
        self.assertEqual(vietnam.shortage[W47], 400.0)
        self.assertIn("929004610401", vietnam.calc["intake"])
        self.assertIn("保留 GMR 表 Order 原值", vietnam.calc["order"])
        self.assertIn("手工填写", vietnam.calc["stock"])
        self.assertIn("929004610401", " ".join(vietnam.source["intake"][W47.iso()]))
        self.assertIn("500", " ".join(vietnam.source["stock"][""]))
        gap_src = " ".join(vietnam.source["shortage"][W47.iso()])
        self.assertIn("库存 500", gap_src)
        self.assertIn("累计 Intake 100", gap_src)
        self.assertIn("400", gap_src)


if __name__ == "__main__":
    unittest.main(verbosity=2)
