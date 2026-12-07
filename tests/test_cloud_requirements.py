# -*- coding: utf-8 -*-
"""本次云端需求新增的口径测试：A17 国内/越南拆分、控制器规格汇总。"""
import unittest

from gmr_core.engine import compute
from gmr_core.ingest import (FcstBook, Material, OrderLine, UndeliveredLine,
                              KF_UNCONSTR)
from gmr_core.problems import ProblemBag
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


class TestSupplyEarlyArrival(unittest.TestCase):
    """未交货订单里到货时间早于 FCST 窗口时，仍按真实周落 Supply。

    真实数据：OB-41362411-03 / OB-409624R5-04 的到货是 2026-02（WK2608/09），
    而 FCST 窗口从 WK2641 开始。旧逻辑把这两行静默丢掉，Supply 消失/残缺。
    """

    def test_early_eta_enters_window_and_lands_in_real_week(self):
        w41, w49 = WeekKey(2026, 41), WeekKey(2026, 49)
        w08, w09 = WeekKey(2026, 8), WeekKey(2026, 9)
        materials = [mat("OB-41362411-03", "1", "IP44欧规30WCE", ["929004610401"])]
        fcst = FcstBook(data={"929004610401": {KF_UNCONSTR: {w41: 100.0}}},
                        usage={"929004610401": 1.0}, weeks=[w41, w49])
        undelivered = [
            UndeliveredLine(pn="OB-41362411-03", id12nc="", qty=1500.0, eta_week=w09,
                            eta_raw="2026-02-25", so_no="S1", po="P1"),
            UndeliveredLine(pn="OB-41362411-03", id12nc="", qty=2100.0, eta_week=None,
                            eta_raw="处理中", so_no="S2", po="P2"),
        ]
        bag = ProblemBag()
        result = compute(materials, fcst, [], undelivered, {}, [w41, w49], w49,
                         problems=bag)

        self.assertEqual(result.weeks[0], w09)
        plan = result.plans[0]
        self.assertEqual(plan.supply.get(w09), 1500.0)
        self.assertEqual(plan.supply.get(w08, 0.0), 0.0)
        # 处理中仍然不落周，且保留告警。
        self.assertNotIn(w41, plan.supply)
        msgs = " ".join(x.message for x in bag.items)
        self.assertIn("没有可用到货日期", msgs)
        self.assertIn("WK2609", msgs)
        # 悬停源数据能看到早期到货明细。
        self.assertIn("数量 1500", " ".join(plan.source["supply"][w09.iso()]))

    def test_early_eta_does_not_change_order_or_intake(self):
        w41, w49 = WeekKey(2026, 41), WeekKey(2026, 49)
        w08 = WeekKey(2026, 8)
        materials = [mat("OB-10000000-01", "1", "测试", ["929004610401"])]
        fcst = FcstBook(data={"929004610401": {KF_UNCONSTR: {w41: 100.0}}},
                        usage={"929004610401": 1.0}, weeks=[w41, w49])
        undelivered = [UndeliveredLine(pn="OB-10000000-01", id12nc="", qty=2100.0,
                                        eta_week=w08, eta_raw="2026-02-20")]
        result = compute(materials, fcst, [], undelivered, {}, [w41, w49], w41)
        plan = result.plans[0]
        self.assertEqual(plan.intake[w41], 100.0)
        self.assertEqual(plan.supply[w08], 2100.0)
        # 早期到货进入累计缺口：从 WK2608 起累计 Supply。
        self.assertEqual(plan.shortage[w41], 2000.0)  # 2100 到货 - 100 Intake


if __name__ == "__main__":
    unittest.main(verbosity=2)
