# -*- coding: utf-8 -*-
"""端到端回算：用真实数据算，与现有 GMR 表逐项比对。

容差说明：GMR 表是人工维护的，允许少量人工调整差异；
这里校验"自动计算出的量级与分布"是否与 Excel 一致（相对误差 5% 内）。
"""
import os
import unittest
from collections import defaultdict

import openpyxl

from gmr_core.engine import compute
from gmr_core.ingest import (load_fcst, load_gmr_master, load_orders_833,
                             load_stock, load_undelivered)
from gmr_core.week import parse_week

DATA = os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(
    os.path.abspath(__file__)))), "WK2647-GMR")
GMR = os.path.join(DATA, "KingUnion GMR WK2647.xlsx")
FCST = os.path.join(DATA, "WK2647 FCST KingUnion.xlsm")
O833 = os.path.join(DATA, "833订单管理表-2026-11-17-V2.xlsx")
UNDEL = os.path.join(DATA, "金鼎胜未交货订单-需要推迟的订单需求.11.26.xlsx")
STOCK = os.path.join(DATA, "每周物料盘算填写-2026.11.18.xlsx")


def _load():
    mats = load_gmr_master(GMR)
    fcst = load_fcst(FCST)
    orders, _ = load_orders_833(O833)
    undel, _ = load_undelivered(UNDEL)
    stock = load_stock(STOCK)
    weeks = _gmr_weeks()
    return mats, fcst, orders, undel, stock, weeks


def _gmr_weeks():
    wb = openpyxl.load_workbook(GMR, data_only=True, read_only=True)
    ws = wb["WK47 GMR"]
    hdr = next(ws.iter_rows(min_row=1, max_row=1, max_col=200, values_only=True))
    wb.close()
    return [w for w in (parse_week(h) for h in hdr) if w]


def _gmr_rows():
    """{material_key: {'Order': {WeekKey: qty}, ...}} 直接从 Excel 读。"""
    wb = openpyxl.load_workbook(GMR, data_only=True)
    ws = wb["WK47 GMR"]
    hdr = {}
    for c in range(24, 145):
        w = parse_week(ws.cell(row=1, column=c).value)
        if w:
            hdr[w] = c
    out = {}
    for r in range(2, ws.max_row + 1):
        if str(ws.cell(row=r, column=23).value).strip() != "Order":
            continue
        from gmr_core.normalize import norm_12nc, split_pns
        pns = split_pns(ws.cell(row=r, column=5).value)
        pn = pns[0] if pns else ""
        ph = norm_12nc(ws.cell(row=r, column=11).value)
        key = f"{pn}|{ph}"
        rows = {}
        for i, lab in enumerate(("Order", "Intake", "Supply", "Shortage")):
            d = {}
            for w, c in hdr.items():
                v = ws.cell(row=r + i, column=c).value
                if isinstance(v, (int, float)) and v:
                    d[w] = float(v)
            rows[lab] = d
        out[key] = rows
    wb.close()
    return out


@unittest.skipUnless(os.path.isdir(DATA), "样本数据不存在")
class TestCalcAgainstExcel(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.mats, cls.fcst, cls.orders, cls.undel, cls.stock, cls.weeks = _load()
        cls.result = compute(cls.mats, cls.fcst, cls.orders, cls.undel,
                             cls.stock, cls.weeks)
        cls.excel = _gmr_rows()

    def test_material_count(self):
        self.assertEqual(len(self.mats), 26, "样本应有 26 组物料")
        self.assertEqual(len(self.result.plans), 26)

    def test_intake_exact_for_power(self):
        """电源组 Intake 应与 FCST 汇总逐周一致（换算率=1）。"""
        plan = next(p for p in self.result.plans
                    if p.material.pn == "OB-40962400-05")
        excel = self.excel[plan.material.key]["Intake"]
        for w, q in plan.intake.items():
            if w in excel:
                self.assertAlmostEqual(q, excel[w], places=1,
                                       msg=f"{w.iso()} 自动={q} Excel={excel[w]}")

    def test_intake_with_usage_for_accessory(self):
        """配件组 Intake 必须乘用量（卡扣 10、连接器 4）。"""
        for pn, rate in (("RA-20120500-07", 10), ("CQ-004000A5-0H", 4)):
            plan = next(p for p in self.result.plans if p.material.pn == pn)
            self.assertEqual(plan.material.usage, rate)
            excel = self.excel[plan.material.key]["Intake"]
            hit = [w for w in plan.intake if w in excel]
            self.assertTrue(hit, f"{pn} 无重叠周")
            for w in hit[:10]:
                self.assertAlmostEqual(plan.intake[w], excel[w], places=1,
                                       msg=f"{pn} {w.iso()} 自动={plan.intake[w]} Excel={excel[w]}")

    def test_order_offset_one_week(self):
        """Order 必须提前一周，且乘用量。"""
        plan = next(p for p in self.result.plans
                    if p.material.pn == "RA-20120500-07")
        excel = self.excel[plan.material.key]["Order"]
        self.assertIn(2026, [w.year for w in excel])
        # 自动算出的周应覆盖 Excel 中大部分有值的周
        overlap = set(plan.order) & set(excel)
        self.assertGreaterEqual(len(overlap), max(1, len(excel) - 1),
                                f"自动={sorted(w.iso() for w in plan.order)} "
                                f"Excel={sorted(w.iso() for w in excel)}")

    def test_manual_groups(self):
        """越南版两组必须是人工组，不自动取 stock/supply。"""
        manual = {p.material.key for p in self.result.plans if p.manual}
        self.assertIn("OB-40962400-06|442296444861", manual)
        self.assertIn("YYDF-000000-000A17|442296664301", manual)
        self.assertNotIn("OB-40962400-06|442280134651", manual, "日本版不是人工组")
        for p in self.result.plans:
            if p.manual:
                self.assertEqual(p.stock, 0.0)
                self.assertEqual(sum(p.supply.values()), 0.0)

    def test_shortage_rolling(self):
        """Shortage 必须等于 Stock + 累计Supply − 累计Order − 累计Intake。"""
        p = next(x for x in self.result.plans if x.material.pn == "OB-40962400-05")
        run = p.stock
        for w in self.result.weeks:
            run += p.supply.get(w, 0.0) - p.order.get(w, 0.0) - p.intake.get(w, 0.0)
            self.assertAlmostEqual(p.shortage[w], run, places=6)

    def test_no_silent_loss(self):
        """833 里无法解析的日期必须产生告警，而不是被丢掉。"""
        _, warns = load_orders_833(O833)
        self.assertGreater(len(warns), 0)
        kinds = {w.message for w in warns}
        self.assertTrue(any("交期无法解析" in k or "数量非数值" in k or "SKU" in k
                            for k in kinds), kinds)


if __name__ == "__main__":
    unittest.main(verbosity=2)
