# -*- coding: utf-8 -*-
"""2026-12-04 变更回归：CN Intake、全表汇总、周列矫正、Intake 零值显示。"""
import os
import tempfile
import unittest

import openpyxl

from gmr_core.engine import compute
from gmr_core.export_gmr import export_gmr
from gmr_core.ingest import FcstBook, KF_UNCONSTR, Material, OrderLine, UndeliveredLine
from gmr_core.rules import match_intake_extra
from gmr_core.week import WeekKey

W47, W48, W49, W50 = (WeekKey(2026, w) for w in (47, 48, 49, 50))


def _mat(pn="YYDF-000000-000A17", ph="442296664301", spec="ZOYO控制器（单路）",
         production="domestic", ncs=()):
    return Material(
        key=f"{pn}|{ph}|{production}", pn=pn, pn_aliases=[], ph_12nc=ph,
        spec=spec, mtype="", manufacturer="", mpn="", moq=None, mpq=None,
        lt_weeks=None, usage=1.0, id12ncs=list(ncs), production=production,
        template_key=f"{pn}|{ph}",
    )


def _fcst(weeks, data=None, extras=None):
    return FcstBook(
        data=data or {}, usage={"929004610401": 1.0, "929004610407": 1.0},
        weeks=list(weeks), extras=extras or {},
        extra_desc={"cn_intake": {"929004610407": "HUE FLUX STRIP LIGHT 3M CN"}}
        if extras else {},
    )


class TestCnIntake(unittest.TestCase):
    def test_rule_matches_real_fcst_row(self):
        rule = match_intake_extra(
            "1045 Flux RGBWWIC SL", "HUE FLUX STRIP LIGHT 3M CN",
            "Vendor Intake Plan - Unconstr - Snapshot (N)")
        self.assertIsNotNone(rule)
        self.assertEqual(rule.name, "cn_intake")
        self.assertEqual(rule.target_pn, "YYDF-000000-000A17")
        # 相近的 1046 HL SL 不能误命中
        self.assertIsNone(match_intake_extra(
            "1046 Flux RGBWWIC HL SL", "HUE FLUX STRIP LIGHT 3M CN", KF_UNCONSTR))

    def test_cn_amount_added_to_domestic_a17_only(self):
        mats = [_mat(), _mat(pn="OB-TEST-20W", ph="1", spec="IP20欧规20WCE",
                             ncs=["929004610401"])]
        fcst = _fcst(
            [W47, W48],
            data={"929004610401": {KF_UNCONSTR: {W47: 100.0}}},
            extras={"cn_intake": {"929004610407": {W48: 576.0}}},
        )
        result = compute(mats, fcst, [], [], {}, [W47, W48], W47)
        a17 = next(p for p in result.plans if p.material.pn == "YYDF-000000-000A17")
        other = next(p for p in result.plans if p.material.pn == "OB-TEST-20W")
        self.assertEqual(a17.intake[W47], 100.0)
        self.assertEqual(a17.intake[W48], 576.0)
        self.assertEqual(other.intake.get(W48, 0.0), 0.0)
        self.assertIn("cn_intake", a17.calc["intake"])
        self.assertIn("929004610407", " ".join(a17.source["intake"][W48.iso()]))


class TestFullTableSummary(unittest.TestCase):
    def test_current_week_does_not_limit_three_summaries(self):
        pn = "OB-TEST-20W"
        mats = [_mat(pn=pn, ph="1", spec="IP20欧规20WCE", ncs=["929004610401"])]
        fcst = _fcst([W47, W48], data={"929004610401": {KF_UNCONSTR: {W47: 50.0}}})
        # 交期 W48 → Order 提前一周落 W47（当前周选 W48，旧逻辑会把这笔排除）
        orders = [OrderLine(id12nc="929004610401", model="", family=None,
                            region="", req_week=W48, qty=100.0)]
        undelivered = [UndeliveredLine(pn=pn, id12nc="", qty=30.0,
                                       eta_week=W47)]
        result = compute(mats, fcst, orders, undelivered, {}, [W47, W48], W48)
        p = result.plans[0]
        self.assertEqual(p.fo_shortage, -100.0)     # 0 - 全表 Order 100
        self.assertEqual(p.open_po, 30.0)           # 全表 Supply 30
        self.assertEqual(p.total_shortage, -120.0)  # 0 + 30 - 100 - 50


class TestExportChanges(unittest.TestCase):
    def _template(self, path):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "WK47 GMR"
        ws["E1"], ws["K1"], ws["G1"], ws["H1"] = "P/N", "PH-12NC", "DESCRIPTION", "TOTAL USAGE"
        ws["S1"], ws["T1"], ws["U1"], ws["V1"] = "Stock", "FO shortage", "Open PO", "Total shortage"
        # 故意写错周列：应为 WK2647–WK2650
        for col, h in zip(["X", "Y", "Z", "AA"],
                          ["WK2641", "WK2642", "WK2643", "WK2644"]):
            ws[f"{col}1"] = h
        for r, label in zip(range(2, 6), ["Order", "Intake", "Supply", "Shortage"]):
            ws.cell(row=r, column=23, value=label)
        ws["E2"] = "YYDF-000000-000A17"
        ws["K2"] = "442296664301"
        ws["G2"] = "ZOYO控制器（单路）"
        for row in (2, 3, 4):
            for col in range(24, 28):
                ws.cell(row=row, column=col, value=999)
        for col in range(24, 28):
            ws.cell(row=5, column=col, value="=SUM(A1)")
        ws["T2"] = "=T2-SUM(X2:AA2)"
        ws["U2"] = "=SUM(X4:AA4)"
        ws["V2"] = "=T2+U2-SUM(X2:AA2)-SUM(X3:AA3)"
        wb.save(path)
        wb.close()

    def test_headers_zero_and_full_range_formulas(self):
        with tempfile.TemporaryDirectory() as td:
            tpl = os.path.join(td, "template.xlsx")
            out = os.path.join(td, "out.xlsx")
            self._template(tpl)

            weeks = [W47, W48, W49, W50]
            mats = [_mat(ncs=[])]
            result = compute(mats, _fcst(weeks), [], [], {}, weeks, W47)
            rep = export_gmr(result, tpl, out)

            self.assertEqual(rep.headers_fixed, 4)
            wb = openpyxl.load_workbook(out)
            try:
                ws = wb["WK47 GMR"]
                self.assertEqual([ws.cell(1, c).value for c in range(24, 28)],
                                 ["WK2647", "WK2648", "WK2649", "WK2650"])
                # 二次确认口径：Intake 的 0 写数字；Order/Supply 的 0 留空
                self.assertIsNone(ws.cell(2, 24).value)   # Order
                self.assertEqual(ws.cell(3, 24).value, 0)  # Intake
                self.assertIsNone(ws.cell(4, 24).value)    # Supply
                # 三项汇总公式引用首周 X → 末周 AA，而不是当前周单列
                self.assertIn("SUM(X2:AA2)", ws["T2"].value)
                self.assertIn("SUM(X4:AA4)", ws["U2"].value)
                self.assertIn("SUM(X2:AA2)", ws["V2"].value)
            finally:
                wb.close()


if __name__ == "__main__":
    unittest.main(verbosity=2)
