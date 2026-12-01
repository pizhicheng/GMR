# -*- coding: utf-8 -*-
"""人工调整（override）与原始数据浏览的集成测试。

覆盖这次新增的三块：
    * 修改模式的后端：校验 → 落盘 → 重算缺口 → 留痕 → 撤销；
    * 「仅系统值 / 含人工调整」两套数能同时对得上；
    * /api/raw 分页/搜索、/api/audit 记录。
"""
from __future__ import annotations

import json
import os
import shutil
import threading
import time
import unittest
import urllib.error
import urllib.parse
import urllib.request
from http.server import ThreadingHTTPServer

from gmr_core.demo import build
from gmr_core.server import AppState, _make_handler

KINDS = ("gmr", "fcst", "orders", "undelivered", "stock")


def _wait(pred, timeout=25.0, interval=0.1):
    end = time.time() + timeout
    while time.time() < end:
        if pred():
            return True
        time.sleep(interval)
    return False


class TestOverrides(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        root = os.path.join(os.path.dirname(os.path.abspath(__file__)), "_tmp")
        os.makedirs(root, exist_ok=True)
        cls.tmp = os.path.join(root, f"ov_{os.getpid()}")
        os.makedirs(cls.tmp, exist_ok=True)
        cls.data = os.path.join(cls.tmp, "data")
        build(cls.data)

        cls.state = AppState(cls.data)
        cls.httpd = ThreadingHTTPServer(("127.0.0.1", 0), _make_handler(cls.state))
        cls.base = f"http://127.0.0.1:{cls.httpd.server_address[1]}"
        cls.thread = threading.Thread(target=cls.httpd.serve_forever,
                                      kwargs={"poll_interval": 0.05}, daemon=True)
        cls.thread.start()
        _wait(lambda: cls.get("/api/state").get("stage") != "loading")

    @classmethod
    def tearDownClass(cls):
        cls.httpd.shutdown()
        cls.httpd.server_close()
        shutil.rmtree(cls.tmp, ignore_errors=True)

    # ---------------- helpers ----------------
    @classmethod
    def get(cls, path):
        with urllib.request.urlopen(cls.base + path, timeout=30) as r:
            return json.loads(r.read().decode("utf-8"))

    @classmethod
    def post_json(cls, path, payload):
        req = urllib.request.Request(
            cls.base + path, method="POST",
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"})
        try:
            with urllib.request.urlopen(req, timeout=30) as r:
                return r.status, json.loads(r.read().decode("utf-8"))
        except urllib.error.HTTPError as exc:
            return exc.code, json.loads(exc.read().decode("utf-8"))

    @classmethod
    def post(cls, path):
        req = urllib.request.Request(cls.base + path, method="POST", data=b"")
        with urllib.request.urlopen(req, timeout=30) as r:
            return json.loads(r.read().decode("utf-8"))

    @staticmethod
    def pick_cell(state):
        """挑一个「窗口内、Order 有值」的格子。"""
        cur = state["current_week"]
        for m in state["materials"]:
            if m["manual"]:
                continue
            for i, h in enumerate(state["headers"]):
                if h["iso"] >= cur and m["order"][i] > 0:
                    return m["key"], h["iso"], i, m["order"][i]
        raise AssertionError("演示数据里找不到可改的 Order 格子")

    # ---------------- 用例 ----------------
    def setUp(self):
        """每个用例都从"无人工调整"的干净状态开始。"""
        self.post("/api/overrides/clear")

    @staticmethod
    def base_order(m, week, idx):
        return m["base"]["order"][idx] if m.get("base") else m["order"][idx]

    def test_01_apply_order_override_recomputes(self):
        d = self.get("/api/state")
        self.assertEqual(d["stage"], "ready")
        key, week, idx, old = self.pick_cell(d)
        base_total = next(x for x in d["materials"] if x["key"] == key)["total"]

        code, j = self.post_json("/api/overrides/batch", {
            "reason": "供应商承诺推迟一周，先按 800 补",
            "changes": [{"key": key, "series": "order", "week": week,
                         "value": old + 800}],
        })
        self.assertEqual(code, 200, j)
        self.assertTrue(j["ok"], j)
        st = j["state"]
        self.assertEqual(st["override_count"], 1)
        self.assertTrue(st["has_overrides"])

        m = next(x for x in st["materials"] if x["key"] == key)
        self.assertEqual(m["order"][idx], old + 800)
        self.assertIn(["order", week], [list(x) for x in m["overridden"]])
        # 系统基线不变
        self.assertEqual(m["base"]["order"][idx], old)
        self.assertAlmostEqual(m["total"], base_total - 800, delta=0.6)

    def test_02_validation_rejected(self):
        d = self.get("/api/state")
        key, week, idx, old = self.pick_cell(d)
        bad_cases = [
            ({"reason": "够长了", "changes": [{"key": key, "series": "order",
                                              "week": week, "value": -5}]}, "负数"),
            ({"reason": "够长了", "changes": [{"key": key, "series": "order",
                                              "week": "1999W01", "value": 1}]}, "周次"),
            ({"reason": "x", "changes": [{"key": key, "series": "order",
                                          "week": week, "value": 1}]}, "原因"),
            ({"reason": "够长了", "changes": [{"key": "NOPE|1", "series": "order",
                                              "week": week, "value": 1}]}, "物料"),
            ({"reason": "够长了", "changes": [{"key": key, "series": "bogus",
                                              "week": week, "value": 1}]}, "字段"),
            ({"reason": "够长了", "changes": []}, "空"),
        ]
        before = self.get("/api/state")["override_count"]
        for payload, label in bad_cases:
            code, j = self.post_json("/api/overrides/batch", payload)
            self.assertIn(code, (400,), f"{label} 应被拒绝：{j}")
            self.assertFalse(j["ok"], label)
        self.assertEqual(self.get("/api/state")["override_count"], before,
                         "被拒绝的提交不应落盘")

    def test_03_upsert_replaces_not_stacks(self):
        d = self.get("/api/state")
        key, week, idx, _ = self.pick_cell(d)
        m0 = next(x for x in d["materials"] if x["key"] == key)
        old = m0["order"][idx]          # 干净状态下就是系统值
        self.post_json("/api/overrides/batch", {
            "reason": "第一次修改",
            "changes": [{"key": key, "series": "order", "week": week,
                         "value": old + 100}]})
        code, j = self.post_json("/api/overrides/batch", {
            "reason": "改成 500",
            "changes": [{"key": key, "series": "order", "week": week,
                         "value": old + 500}]})
        self.assertEqual(code, 200, j)
        st = j["state"]
        m = next(x for x in st["materials"] if x["key"] == key)
        self.assertEqual(m["order"][idx], old + 500)

        audit = self.get("/api/audit")
        same = [o for o in audit["overrides"]
                if o["key"] == key and o["week"] == week and o["series"] == "order"]
        self.assertEqual(len(same), 1, "同一个格子只应有一条记录")
        self.assertEqual(same[0]["prev"], old, "原值必须仍是最初的系统值")
        self.assertGreaterEqual(same[0]["revised"], 2)
        self.assertEqual(same[0]["reason"], "改成 500")

    def test_04_stock_override(self):
        d = self.get("/api/state")
        m = next(x for x in d["materials"]
                 if not x["manual"] and x["stock"] > 0)
        key, old, base_total = m["key"], m["stock"], m["total"]
        code, j = self.post_json("/api/overrides/batch", {
            "reason": "盘点后库存修正",
            "changes": [{"key": key, "series": "stock", "week": "", "value": old + 300}]})
        self.assertEqual(code, 200, j)
        m2 = next(x for x in j["state"]["materials"] if x["key"] == key)
        self.assertEqual(m2["stock"], old + 300)
        self.assertEqual(m2["base"]["stock"], old)
        self.assertAlmostEqual(m2["total"], base_total + 300, delta=0.6)

    def test_05_raw_tables_and_search(self):
        for kind in KINDS:
            r = self.get(f"/api/raw?kind={kind}&limit=5")
            self.assertTrue(r["ok"], (kind, r))
            self.assertTrue(r["columns"], kind)
            self.assertLessEqual(len(r["rows"]), 5, kind)
            self.assertGreater(r["total"], 0, kind)

        r = self.get("/api/raw?kind=orders&limit=1000")
        self.assertGreater(r["matched"], 50, "演示数据应有几十条以上订单")
        needle = str(r["rows"][0][0])
        hit = self.get("/api/raw?kind=orders&q=" + urllib.parse.quote(needle) + "&limit=1000")
        self.assertLessEqual(hit["matched"], r["matched"])
        self.assertGreater(hit["matched"], 0)
        self.assertTrue(all(needle.lower() in " ".join(str(v).lower() for v in row)
                            for row in hit["rows"]))

        bad = self.get("/api/raw?kind=nope")
        self.assertFalse(bad["ok"])

    def test_06_audit_lists_imports_and_overrides(self):
        d = self.get("/api/state")
        key, week, idx, old = self.pick_cell(d)
        self.post_json("/api/overrides/batch", {
            "reason": "给审计记录用",
            "changes": [{"key": key, "series": "order", "week": week,
                         "value": old + 10}]})
        a = self.get("/api/audit")
        self.assertTrue(a["ok"])
        self.assertGreaterEqual(len(a["imports"]), 5)
        self.assertGreaterEqual(len(a["overrides"]), 1)
        o = a["overrides"][0]
        for field in ("at_text", "pn", "series_label", "week", "value", "reason"):
            self.assertIn(field, o)

    def test_07_delete_restores_base(self):
        d = self.get("/api/state")
        key, week, idx, old = self.pick_cell(d)
        code, j = self.post_json("/api/overrides/batch", {
            "reason": "准备撤销",
            "changes": [{"key": key, "series": "order", "week": week,
                         "value": old + 999}]})
        self.assertEqual(code, 200, j)
        oid = j["ids"][0]
        r = self.post("/api/overrides/delete?id=" + oid)
        self.assertTrue(r["ok"])
        st = r["state"]
        self.assertEqual(st["override_count"], 0)
        m = next(x for x in st["materials"] if x["key"] == key)
        self.assertEqual(m["order"][idx], old, "撤销后应回到系统值")
        self.assertFalse(any(o["id"] == oid for o in self.get("/api/audit")["overrides"]))

    def test_08_clear_all(self):
        r = self.post("/api/overrides/clear")
        self.assertTrue(r["ok"])
        st = r["state"]
        self.assertEqual(st["override_count"], 0)
        self.assertFalse(st["has_overrides"])
        # 清空后材料上不应再有 base（省流量）与 overridden 标记
        self.assertTrue(all("base" not in m for m in st["materials"]))
        self.assertTrue(all(not m["overridden"] for m in st["materials"]))

    def test_09_override_persisted_across_restart(self):
        d = self.get("/api/state")
        key, week, idx, old = self.pick_cell(d)
        self.post_json("/api/overrides/batch", {
            "reason": "重启后要还在",
            "changes": [{"key": key, "series": "order", "week": week, "value": old + 42}]})
        # 新建一个 AppState 模拟重启（同一数据目录）
        state2 = AppState(self.data)
        snap = state2.reload()
        self.assertEqual(snap.data["override_count"], 1)
        m = next(x for x in snap.data["materials"] if x["key"] == key)
        self.assertEqual(m["order"][idx], old + 42)


if __name__ == "__main__":
    unittest.main(verbosity=2)
