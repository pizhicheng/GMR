# -*- coding: utf-8 -*-
"""端到端管线测试：读取 → 计算 → 导出 → 清单，全部用仓库自带的小样本。

这些测试不依赖客户数据（WK2647-GMR 是外部样本，不在仓库里），
所以 CI 上也能跑，用来锁住这次优化涉及的所有鲁棒性行为。
"""
from __future__ import annotations

import os
import shutil
import tempfile
import unittest

import openpyxl

from gmr_core.classify import audit_coverage
from gmr_core.engine import ComputeError, compute
from gmr_core.export_gmr import export_gmr
from gmr_core.ingest import (IngestError, load_fcst, load_gmr_master,
                             load_orders_833, load_stock, load_undelivered,
                             probe_file)
from gmr_core.normalize import norm_date, to_number
from gmr_core.problems import ProblemBag
from gmr_core.store import DataStore
from gmr_core.week import WeekKey, parse_week
from tests import fixtures


class Base(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        # 临时目录放在仓库内：DSH 沙箱只允许写工作区，系统 temp 可能被拒
        root = os.path.join(os.path.dirname(os.path.abspath(__file__)), "_tmp")
        os.makedirs(root, exist_ok=True)
        cls.tmp = os.path.join(root, f"run_{os.getpid()}_{id(cls)}")
        os.makedirs(cls.tmp, exist_ok=True)
        cls.paths = fixtures.make_all(cls.tmp)

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)


class TestProbe(Base):
    def test_kinds_recognised(self):
        for kind, path in self.paths.items():
            d = probe_file(path)
            self.assertEqual(d.kind, kind, f"{os.path.basename(path)} -> {d.kind}")
            self.assertEqual(d.missing, [], f"{kind} 缺列误报：{d.missing}")
            self.assertGreater(d.data_rows, 0, f"{kind} 行数应 > 0")

    def test_wrong_sheet_is_blocked(self):
        """把一张无关的表当 GMR 导入，必须给出 block 而不是静默空结果。"""
        p = os.path.join(self.tmp, "random.xlsx")
        wb = openpyxl.Workbook()
        wb.active.append(["a", "b", "c"])
        wb.save(p)
        d = probe_file(p)
        self.assertEqual(d.kind, "")
        self.assertEqual(d.level, "block")

    def test_zero_byte_file(self):
        p = os.path.join(self.tmp, "empty.xlsx")
        open(p, "wb").close()
        d = probe_file(p)
        self.assertEqual(d.level, "block")

    def test_not_excel(self):
        p = os.path.join(self.tmp, "fake.xlsx")
        with open(p, "wb") as fh:
            fh.write(b"<html>not excel</html>")
        d = probe_file(p)
        self.assertEqual(d.level, "block")


class TestIngest(Base):
    def test_materials(self):
        mats = load_gmr_master(self.paths["gmr"])
        self.assertEqual(len(mats), 3)
        by_pn = {m.pn: m for m in mats}
        self.assertEqual(by_pn["RA-20120500-07"].usage, 10)
        self.assertEqual(by_pn["OB-10000000-01"].ph_12nc, "442296444801")
        self.assertEqual(by_pn["OB-10000000-01"].id12ncs,
                         ["929004610401", "929004610402"])
        self.assertEqual(by_pn["OB-10000000-01"].lt_weeks, 4)

    def test_fcst(self):
        bag = ProblemBag()
        book = load_fcst(self.paths["fcst"], problems=bag)
        self.assertEqual(len(book.weeks), 4)
        self.assertEqual(book.weeks[0], WeekKey(2026, 47))
        self.assertEqual(book.usage["929004610403"], 10.0)
        s = book.series("929004610401", "Vendor Intake Plan - Unconstr - Snapshot")
        self.assertEqual(s[WeekKey(2026, 47)], 100.0)
        self.assertEqual(s[WeekKey(2026, 48)], 200.0)
        self.assertTrue(any("#VALUE!" in p.message for p in bag.items),
                        [p.message for p in bag.items])

    def test_orders_numeric_coercion_and_warnings(self):
        """833 里字符串数量/坏日期/空 SKU 必须变成问题，而不是崩掉或静默丢。"""
        bag = ProblemBag()
        orders, warns = load_orders_833(self.paths["orders"], problems=bag)
        self.assertEqual(len(orders), 4)          # 300 / 4 / 500(坏日期) / 60(窗口外)
        msgs = " ".join(p.message for p in warns)
        self.assertIn("交期无法解析", msgs)
        self.assertIn("数量非数值", msgs)
        self.assertIn("SKU 为空", msgs)

    def test_orders_without_serial_column(self):
        """回归：没有『序号』列时，旧版会把整张表读成 0 行。"""
        p = os.path.join(self.tmp, "no_serial.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["SKU", "数量", "要求入库交期"])
        ws.append(["929004610401", 12, "2026/11/25"])
        wb.save(p)
        orders, _ = load_orders_833(p)
        self.assertEqual(len(orders), 1)
        self.assertEqual(orders[0].qty, 12)

    def test_three_row_order_layout_is_silent(self):
        """真实 833 每个订单占 3 行；后两行只有按天明细，不能刷成几千条告警。"""
        p = os.path.join(self.tmp, "three_rows.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["序号", "要求入库交期", "PO", "Customer PO", "目的地",
                   "SKU", "数量", "型号", "地区", "订单状态"])
        ws.append([1, "2026/11/25", "P1", "C1", "EU", "929004610401", 300,
                   "indoor", "EU", "已出货"])
        for row in (3, 4):
            for col in range(11, 20):       # 明细行：只有右侧按天数据
                ws.cell(row=row, column=col, value=7)
        wb.save(p)
        bag = ProblemBag()
        orders, warns = load_orders_833(p, problems=bag)
        self.assertEqual(len(orders), 1)
        self.assertFalse(any("SKU 为空" in w.message for w in warns),
                         [w.message for w in warns])
        self.assertTrue(any("订单明细行" in w.message for w in bag.items))

    def test_adopt_prefers_latest_week_and_skips_kept_copy(self):
        """同目录同时有 WK2647 与 WK2633/自留版时，必须选本周那份。"""
        import shutil as _sh
        from gmr_core.store import DataStore
        root = os.path.join(self.tmp, "store_week")
        os.makedirs(root, exist_ok=True)
        _sh.copyfile(self.paths["gmr"], os.path.join(root, "KingUnion GMR WK2633.xlsx"))
        _sh.copyfile(self.paths["gmr"], os.path.join(root, "KingUnion GMR WK2647.xlsx"))
        store = DataStore(root)
        store.adopt_unassigned(probe_file, ("gmr", "fcst", "orders",
                                            "undelivered", "stock"))
        self.assertEqual(os.path.basename(store.path_for("gmr")),
                         "KingUnion GMR WK2647.xlsx")

        root2 = os.path.join(self.tmp, "store_kept")
        os.makedirs(root2, exist_ok=True)
        _sh.copyfile(self.paths["gmr"], os.path.join(root2, "KingUnion GMR WK2647.xlsx"))
        _sh.copyfile(self.paths["gmr"],
                     os.path.join(root2, "KingUnion GMR WK2701 - 自留版.xlsx"))
        store2 = DataStore(root2)
        store2.adopt_unassigned(probe_file, ("gmr", "fcst", "orders",
                                             "undelivered", "stock"))
        self.assertEqual(os.path.basename(store2.path_for("gmr")),
                         "KingUnion GMR WK2647.xlsx")

    def test_undelivered(self):
        bag = ProblemBag()
        lines, warns = load_undelivered(self.paths["undelivered"], problems=bag)
        self.assertEqual(len(lines), 3)
        self.assertTrue(any("到货时间非日期" in p.message for p in warns))
        self.assertIsNone(next(l for l in lines if l.eta_raw == "处理中").eta_week)

    def test_stock_duplicates_accumulate(self):
        bag = ProblemBag()
        stock = load_stock(self.paths["stock"], problems=bag)
        self.assertEqual(stock["OB-10000000-01"], 1020.0)
        self.assertTrue(any("出现多次" in p.message for p in bag.items))

    def test_missing_required_column_raises(self):
        p = os.path.join(self.tmp, "bad_gmr.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.append(["A", "B"])
        ws.append(["x", "y"])
        wb.save(p)
        with self.assertRaises(IngestError):
            load_gmr_master(p)


class TestCompute(Base):
    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        cls.bag = ProblemBag()
        cls.mats = load_gmr_master(cls.paths["gmr"], problems=cls.bag)
        cls.fcst = load_fcst(cls.paths["fcst"], problems=cls.bag)
        cls.orders, _ = load_orders_833(cls.paths["orders"], problems=cls.bag)
        cls.undel, _ = load_undelivered(cls.paths["undelivered"], problems=cls.bag)
        cls.stock = load_stock(cls.paths["stock"], problems=cls.bag)
        cls.result = compute(cls.mats, cls.fcst, cls.orders, cls.undel,
                             cls.stock, sorted(cls.fcst.weeks), WeekKey(2026, 47),
                             problems=cls.bag)
        cls.by_pn = {p.material.pn: p for p in cls.result.plans}

    def test_manual_group_intake_only(self):
        """越南人工组只接管 Intake；Order/Supply/Stock 保留 GMR 手工值。"""
        p = self.by_pn["OB-40962400-06"]
        self.assertTrue(p.manual)
        self.assertEqual(p.material.manual_mode, "intake_only")
        self.assertEqual(p.stock, 999.0)
        self.assertEqual(p.intake.get(WeekKey(2026, 47)), 100.0)
        self.assertEqual(sum(p.order.values()), 0.0)
        self.assertEqual(sum(p.supply.values()), 0.0)
        self.assertFalse(p.risk, "人工组不应被算成风险物料")

    def test_order_shifted_one_week(self):
        p = self.by_pn["OB-10000000-01"]
        self.assertEqual(p.order[WeekKey(2026, 47)], 300.0)
        self.assertEqual(p.order.get(WeekKey(2026, 48), 0.0), 0.0)

    def test_ok_priority_excluded_from_order(self):
        """交货优先级 ok = 已出货，不得再计入 Order（样本行数量 999）。"""
        p = self.by_pn["OB-10000000-01"]
        self.assertEqual(sum(p.order.values()), 300.0)
        self.assertTrue(any("交货优先级为 ok" in p.message for p in self.bag.items))

    def test_intake_uses_fcst_and_usage(self):
        self.assertEqual(self.by_pn["OB-10000000-01"].intake[WeekKey(2026, 48)], 230.0)
        self.assertEqual(self.by_pn["RA-20120500-07"].intake[WeekKey(2026, 48)], 50.0)

    def test_shortage_rolling(self):
        p = self.by_pn["OB-10000000-01"]
        self.assertAlmostEqual(p.stock, 1020.0)
        run = p.stock
        for w in self.result.weeks:
            run += p.supply.get(w, 0) - p.order.get(w, 0) - p.intake.get(w, 0)
            self.assertAlmostEqual(p.shortage[w], run, places=6)
        self.assertAlmostEqual(p.shortage[WeekKey(2026, 47)], 620.0)
        self.assertAlmostEqual(p.shortage[WeekKey(2026, 48)], 640.0)

    def test_summary_metrics(self):
        p = self.by_pn["OB-10000000-01"]
        self.assertAlmostEqual(p.fo_shortage, 720.0)
        self.assertAlmostEqual(p.open_po, 250.0)
        self.assertAlmostEqual(p.total_shortage, 640.0)

    def test_risk_and_stats(self):
        self.assertTrue(self.by_pn["RA-20120500-07"].risk)
        self.assertAlmostEqual(self.by_pn["RA-20120500-07"].total_shortage, -68.0)
        self.assertEqual(self.result.stats["risk"], 1)
        self.assertEqual(self.result.stats["manual"], 1)

    def test_unmatched_12nc_reported(self):
        codes = {u.code for u in self.result.unmatched}
        self.assertIn("929004619999", codes)
        self.assertTrue(any("没有任何物料认领" in p.message for p in self.bag.items))

    def test_out_of_window_order_warned(self):
        self.assertTrue(any("之外，未计入 Order" in p.message for p in self.bag.items))

    def test_empty_weeks_raises(self):
        with self.assertRaises(ComputeError):
            compute(self.mats, self.fcst, [], [], {}, [], None)


class TestExport(Base):
    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        bag = ProblemBag()
        mats = load_gmr_master(cls.paths["gmr"], problems=bag)
        fcst = load_fcst(cls.paths["fcst"], problems=bag)
        orders, _ = load_orders_833(cls.paths["orders"], problems=bag)
        undel, _ = load_undelivered(cls.paths["undelivered"], problems=bag)
        stock = load_stock(cls.paths["stock"], problems=bag)
        cls.result = compute(mats, fcst, orders, undel, stock,
                             sorted(fcst.weeks), WeekKey(2026, 47), problems=bag)

    def _export(self, sheet_name="WK47 GMR"):
        template = os.path.join(self.tmp, f"tpl_{sheet_name.replace(' ', '_')}.xlsx")
        shutil.copyfile(self.paths["gmr"], template)
        wb = openpyxl.load_workbook(template)
        wb.active.title = sheet_name
        wb.save(template)
        out = os.path.join(self.tmp, f"out_{sheet_name.replace(' ', '_')}.xlsx")
        rep = export_gmr(self.result, template, out)
        return rep, out

    def test_export_same_week_sheet(self):
        rep, out = self._export("WK47 GMR")
        self.assertEqual(rep.written, 3)          # intake_only 人工组也写回
        self.assertEqual(rep.skipped_manual, 0)
        self.assertEqual(rep.sheet, "WK47 GMR")
        wb = openpyxl.load_workbook(out)
        ws = wb["WK47 GMR"]
        self.assertEqual(ws.cell(row=2, column=24).value, 300)    # Order WK2647
        self.assertEqual(ws.cell(row=3, column=24).value, 100)    # Intake WK2647
        self.assertEqual(ws.cell(row=4, column=25).value, 250)    # Supply WK2648
        self.assertAlmostEqual(ws.cell(row=5, column=24).value, 620)  # Shortage
        # 四个汇总数必须落在自己的列上，不能串到 TOTAL USAGE
        self.assertAlmostEqual(ws.cell(row=2, column=19).value, 1020)   # Stock
        self.assertAlmostEqual(ws.cell(row=2, column=20).value, 720)    # FO
        self.assertAlmostEqual(ws.cell(row=2, column=21).value, 250)    # Open PO
        self.assertAlmostEqual(ws.cell(row=2, column=22).value, 640)    # Total
        self.assertEqual(ws.cell(row=2, column=8).value, 1, "TOTAL USAGE 不应被覆盖")
        wb.close()

    def test_export_rewrites_template_formulas_to_page_basis(self):
        """导出仍写公式，但必须按页面口径重写，不能沿用上周手敲的旧算术式。"""
        template = os.path.join(self.tmp, "tpl_formula.xlsx")
        shutil.copyfile(self.paths["gmr"], template)
        wb = openpyxl.load_workbook(template)
        ws = wb.active
        ws.title = "WK47 GMR"
        formulas = {
            (2, 20): "=S2-SUM(X2:AA2)",                         # FO
            (2, 21): "=SUM(X4:AA4)",                            # Open PO
            (2, 22): "=S2+U2-SUM(X2:AA2)-SUM(X3:AA3)",          # Total
            (2, 24): "=X10+X11",                                # 控制器式 Order 汇总
            (5, 24): "=$S2+SUM($X4:X4)-SUM($X2:W2)-SUM($X3:X3)",  # Shortage 滚动
        }
        for (r, c), f in formulas.items():
            ws.cell(row=r, column=c).value = f
        wb.save(template)
        wb.close()

        out = os.path.join(self.tmp, "out_formula.xlsx")
        rep = export_gmr(self.result, template, out)
        self.assertEqual(rep.formulas_rewritten, len(formulas))

        expected = {
            (2, 20): "=$S2-SUM(X2:AA2)",                       # FO
            (2, 21): "=SUM(X4:AA4)",                            # Open PO
            (2, 22): "=(S2+$U2)-SUM(X2:AA2)-SUM(X3:AA3)",      # Total
            (2, 24): ("=SUMIFS('GMR源数据'!$F:$F,'GMR源数据'!$A:$A,"
                      "\"OB-10000000-01|442296444801\",'GMR源数据'!$B:$B,"
                      "\"WK2647\",'GMR源数据'!$C:$C,\"order\")"),  # 引用明细列
            (5, 24): "=$S2+SUM($X4:X4)-SUM($X2:X2)-SUM($X3:X3)",  # Shortage 同周起算
        }
        wb = openpyxl.load_workbook(out)
        ws = wb["WK47 GMR"]
        for (r, c), f in expected.items():
            self.assertEqual(ws.cell(row=r, column=c).value, f)
        self.assertIn("GMR源数据", wb.sheetnames)
        self.assertEqual(wb["GMR源数据"].sheet_state, "hidden")
        self.assertGreaterEqual(rep.detail_rows, 1)
        self.assertTrue(wb.calculation.fullCalcOnLoad)
        self.assertTrue(wb.calculation.forceFullCalc)
        wb.close()

    def test_export_clears_stale_values_in_calculation_window(self):
        """回归：模板里本周无计算值的周残留上周手工值时，导出必须清空。

        真实事故：OB-41362411-03 的 Supply 在 GMR 模板里 WK2652=1200、
        WK2701=1200，而本周只算出 WK2708=1500；旧导出只写有值的周，
        旧值原样留下，导致导出与页面不一致。
        """
        template = os.path.join(self.tmp, "tpl_stale.xlsx")
        shutil.copyfile(self.paths["gmr"], template)
        wb = openpyxl.load_workbook(template)
        ws = wb.active
        ws.title = "WK47 GMR"
        # 第 4 行 = Supply：本周只有 col 25(WK2648)=250；给 col 26 塞上周旧值。
        stale_cell = ws.cell(row=4, column=26)
        stale_cell.value = 9999
        # 窗口外历史周（本样本没有）不在测试范围。
        wb.save(template)
        wb.close()
        out = os.path.join(self.tmp, "out_stale.xlsx")
        export_gmr(self.result, template, out)
        wb = openpyxl.load_workbook(out)
        ws = wb["WK47 GMR"]
        self.assertEqual(ws.cell(row=4, column=25).value, 250)
        # 2026-12-04 二次确认：Order/Supply 的 0 留空（旧值仍须被覆盖）。
        self.assertIsNone(ws.cell(row=4, column=26).value,
                          "Supply 本周无值必须留空，不能残留模板旧值")
        # 渠道不同：人工组的 Order/Supply 保留模板手工值，不受清理影响。
        self.assertIsNone(ws.cell(row=12, column=24).value)
        wb.close()

    def test_export_other_week_sheet_does_not_crash(self):
        """回归：旧版写死 sheet='WK47 GMR'，换一周直接 KeyError。"""
        rep, out = self._export("WK48 GMR")
        self.assertEqual(rep.sheet, "WK48 GMR")
        self.assertEqual(rep.written, 3)

    def test_manual_rows_intake_written(self):
        rep, out = self._export("WK47 GMR")
        wb = openpyxl.load_workbook(out)
        ws = wb["WK47 GMR"]
        # 第三组（人工）从第 10 行开始：只有 Intake 与 Shortage 被程序写回，
        # Order/Supply 仍保持模板原值（样本里为空）。
        self.assertIsNone(ws.cell(row=10, column=24).value)   # Order
        self.assertEqual(ws.cell(row=11, column=24).value, 100)  # Intake
        self.assertIsNone(ws.cell(row=12, column=24).value)   # Supply
        self.assertEqual(ws.cell(row=13, column=24).value, 899)  # Shortage
        wb.close()


class TestCoverage(Base):
    def test_unmatched_lists_both_sources(self):
        bag = ProblemBag()
        mats = load_gmr_master(self.paths["gmr"], problems=bag)
        fcst = load_fcst(self.paths["fcst"], problems=bag)
        orders, _ = load_orders_833(self.paths["orders"], problems=bag)
        unmatched, problems = audit_coverage(mats, fcst, orders)
        self.assertTrue(unmatched)
        self.assertTrue(all(u.code for u in unmatched))


class TestStore(Base):
    def test_assign_and_duplicate_content(self):
        root = os.path.join(self.tmp, "store1")
        store = DataStore(root)
        store.ensure_dir()
        src = self.paths["gmr"]
        name, notes = store.assign("gmr", src, os.path.basename(src))
        self.assertTrue(os.path.exists(os.path.join(root, name)))
        self.assertEqual(store.path_for("gmr"), os.path.join(root, name))
        # 同名同内容再导一次：不重复搬运
        name2, _ = store.assign("gmr", src, os.path.basename(src))
        self.assertEqual(name, name2)
        self.assertEqual(len(store.excel_files()), 1)

    def test_replacement_archives_old_file(self):
        root = os.path.join(self.tmp, "store2")
        store = DataStore(root)
        store.ensure_dir()
        old, _ = store.assign("gmr", self.paths["gmr"], "old.xlsx")
        new, _ = store.assign("gmr", self.paths["fcst"], "new.xlsx")
        self.assertEqual(new, "new.xlsx")
        self.assertFalse(os.path.exists(os.path.join(root, old)),
                         "被替换的文件应从数据目录移走")
        archived = os.listdir(os.path.join(root, "archive"))
        self.assertTrue(any(old in a for a in archived), archived)

    def test_manifest_corruption_recovers(self):
        root = os.path.join(self.tmp, "store3")
        store = DataStore(root)
        store.ensure_dir()
        store.assign("gmr", self.paths["gmr"], "a.xlsx")
        with open(store.manifest_path, "w", encoding="utf-8") as fh:
            fh.write("{not json")
        self.assertEqual(store.load()["files"], {})     # 不抛异常
        store.assign("gmr", self.paths["gmr"], "b.xlsx")  # 还能继续用
        self.assertEqual(store.path_for("gmr") is not None, True)

    def test_safe_filename(self):
        from gmr_core.store import safe_filename
        self.assertEqual(safe_filename("../../etc/passwd"), "passwd.xlsx")
        self.assertEqual(safe_filename("a/b/c.xlsx"), "c.xlsx")
        self.assertEqual(safe_filename(""), "upload.xlsx")


class TestNormalizeExtra(unittest.TestCase):
    def test_to_number(self):
        self.assertEqual(to_number("1,200"), 1200.0)
        self.assertEqual(to_number(" 1200.5 "), 1200.5)
        self.assertEqual(to_number("1200pcs"), 1200.0)
        self.assertIsNone(to_number("#VALUE!"))
        self.assertIsNone(to_number("待定"))
        self.assertIsNone(to_number(True))

    def test_norm_date_variants(self):
        import datetime as dt
        self.assertEqual(norm_date("2026年1月28日"), dt.date(2026, 1, 28))
        self.assertEqual(norm_date("2026.1.28"), dt.date(2026, 1, 28))
        self.assertEqual(norm_date(46330), dt.date(2026, 11, 4))
        self.assertEqual(norm_date("18/11/2026"), dt.date(2026, 11, 18))
        self.assertIsNone(norm_date("处理中"))

    def test_parse_week_still_strict(self):
        self.assertIsNone(parse_week("W60 2026"))


if __name__ == "__main__":
    unittest.main(verbosity=2)
