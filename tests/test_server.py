# -*- coding: utf-8 -*-
"""本地服务集成测试：真的起一个 HTTP 服务，走一遍导入 → 计算 → 导出。

不依赖客户数据，用 gmr_core.demo 现场生成一套虚构数据。
重点验证这次重写的几件事：
    * 上传是"先校验再替换"，坏文件不会毁掉已导入的好数据；
    * 相同内容不重复导入；
    * 没有文件时是 incomplete（去导入引导），而不是白屏/500；
    * 导出前检查能给出口径提示。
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
from gmr_core.store import DataStore

KINDS = ("gmr", "fcst", "orders", "undelivered", "stock")


def _wait(pred, timeout=20.0, interval=0.1):
    end = time.time() + timeout
    while time.time() < end:
        if pred():
            return True
        time.sleep(interval)
    return False


class TestHttpServer(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        root = os.path.join(os.path.dirname(os.path.abspath(__file__)), "_tmp")
        os.makedirs(root, exist_ok=True)
        cls.tmp = os.path.join(root, f"http_{os.getpid()}")
        os.makedirs(cls.tmp, exist_ok=True)
        # 演示数据单独放，上传时再拷进数据目录
        cls.src = os.path.join(cls.tmp, "src")
        build(cls.src)
        cls.data = os.path.join(cls.tmp, "data")
        os.makedirs(cls.data, exist_ok=True)

        cls.state = AppState(cls.data)
        cls.httpd = ThreadingHTTPServer(("127.0.0.1", 0), _make_handler(cls.state))
        cls.port = cls.httpd.server_address[1]
        cls.base = f"http://127.0.0.1:{cls.port}"
        cls.thread = threading.Thread(target=cls.httpd.serve_forever,
                                      kwargs={"poll_interval": 0.05}, daemon=True)
        cls.thread.start()
        _wait(lambda: cls.get("/api/state")["stage"] != "loading")

    @classmethod
    def tearDownClass(cls):
        cls.httpd.shutdown()
        cls.httpd.server_close()
        shutil.rmtree(cls.tmp, ignore_errors=True)

    # ---------------- helpers ----------------
    @classmethod
    def get(cls, path: str) -> dict:
        with urllib.request.urlopen(cls.base + path, timeout=30) as r:
            return json.loads(r.read().decode("utf-8"))

    @classmethod
    def post(cls, path: str, body: bytes = b"", ctype: str = "application/octet-stream"):
        req = urllib.request.Request(cls.base + path, data=body, method="POST",
                                     headers={"Content-Type": ctype})
        try:
            with urllib.request.urlopen(req, timeout=30) as r:
                return r.status, json.loads(r.read().decode("utf-8"))
        except urllib.error.HTTPError as exc:
            return exc.code, json.loads(exc.read().decode("utf-8"))

    @classmethod
    def upload(cls, path: str, kind: str = ""):
        name = os.path.basename(path)
        with open(path, "rb") as fh:
            blob = fh.read()
        url = f"/api/upload?name={urllib.parse.quote(name)}"
        if kind:
            url += f"&kind={kind}"
        return cls.post(url, blob)

    # ---------------- 用例（按名字顺序执行） ----------------
    def test_01_empty_state_is_incomplete(self):
        d = self.get("/api/state")
        self.assertEqual(d["stage"], "incomplete")
        self.assertEqual(len(d["missing"]), 5)
        self.assertEqual(d["materials"], [])
        self.assertTrue(d["data_dir"])
        # 回归：没导入时，服务端也会给一份诊断，但不能被当成"已导入"
        self.assertEqual(len(d["reports"]), 5)
        for r in d["reports"]:
            self.assertEqual(r["level"], "missing", r)
            self.assertFalse(r["present"], r)
            self.assertEqual(r["file"], "", r)

    def test_02_upload_all_five(self):
        for kind in KINDS:
            fname = {
                "gmr": "KingUnion GMR WK2647.xlsx",
                "fcst": "WK2647 FCST KingUnion.xlsx",
                "orders": "833订单管理表-2026-11-17-V2.xlsx",
                "undelivered": "金鼎胜未交货订单-需要推迟的订单需求.11.26.xlsx",
                "stock": "每周物料盘算填写-2026.11.18.xlsx",
            }[kind]
            code, j = self.upload(os.path.join(self.src, fname))
            self.assertEqual(code, 200, j)
            self.assertTrue(j["ok"], j)
            self.assertEqual(j["kind"], kind, j)
        d = self.get("/api/state")
        self.assertEqual(d["stage"], "ready", d.get("error"))
        self.assertEqual(len(d["materials"]), 26)
        self.assertTrue(d["weeks"])
        # 导入过程中的脏值必须出现在问题清单里
        msgs = " ".join(p["message"] for p in d["problems"])
        self.assertIn("#VALUE!", msgs)
        self.assertIn("处理中", msgs)
        self.assertGreater(d["stats"]["unmatched"], 0)

    def test_03_same_file_twice_is_skipped(self):
        path = os.path.join(self.src, "KingUnion GMR WK2647.xlsx")
        code, j = self.upload(path)
        self.assertEqual(code, 200, j)
        self.assertTrue(j.get("skipped"), j)
        self.assertIn("内容相同", j.get("message", ""))

    def test_04_bad_upload_does_not_destroy_good_data(self):
        # 一个能打开、但表头完全不对的文件
        import openpyxl
        bad = os.path.join(self.tmp, "bad.xlsx")
        wb = openpyxl.Workbook()
        wb.active.append(["完全", "不相干"])
        wb.save(bad)
        before = self.get("/api/state")
        code, j = self.upload(bad, kind="gmr")
        self.assertIn(code, (200, 400))
        self.assertFalse(j["ok"], j)
        after = self.get("/api/state")
        self.assertEqual(after["stage"], "ready", "坏文件不应把已有的好数据弄丢")
        self.assertEqual(len(after["materials"]), len(before["materials"]))

    def test_05_not_excel_rejected(self):
        path = os.path.join(self.tmp, "fake.xlsx")
        with open(path, "wb") as fh:
            fh.write(b"<html>nope</html>")
        code, j = self.upload(path)
        self.assertEqual(code, 400)
        self.assertFalse(j["ok"])
        self.assertIn("不是", j["error"] + j["hint"])

    def test_06_export_check_and_download(self):
        chk = self.get("/api/export/check")
        self.assertTrue(chk["ok"], chk)
        self.assertGreater(chk["written"], 0)
        self.assertEqual(chk["skipped_manual"], 2)
        with urllib.request.urlopen(self.base + "/api/export", timeout=60) as r:
            blob = r.read()
            self.assertEqual(r.status, 200)
            self.assertIn("spreadsheetml", r.headers.get("Content-Type", ""))
        self.assertGreater(len(blob), 5000)
        self.assertEqual(blob[:2], b"PK")

    def test_07_week_switch_recomputes(self):
        d = self.get("/api/state")
        weeks = d["weeks"]
        target = weeks[-3]
        d2 = self.get("/api/reload?week=" + target)
        self.assertEqual(d2["current_week"], target)
        self.assertTrue(d2["materials"])
        # 首列标记必须跟着当前周走
        cur = [h for h in d2["headers"] if h["current"]]
        self.assertEqual(len(cur), 1)
        self.assertEqual(cur[0]["iso"], target)

    def test_08_delete_kind_returns_to_incomplete(self):
        code, j = self.post("/api/delete?kind=stock")
        self.assertEqual(code, 200, j)
        d = j["state"]
        self.assertEqual(d["stage"], "incomplete")
        self.assertIn("每周物料盘算", d["missing"])

    def test_10_page_has_boot_payload(self):
        with urllib.request.urlopen(self.base + "/", timeout=30) as r:
            html = r.read().decode("utf-8")
        self.assertEqual(r.status, 200)
        self.assertIn("window.__DATA__", html)
        self.assertIn("GMR 供需管理", html)
        # JSON 里的 </ 必须转义，否则单元格内容会截断脚本
        self.assertNotIn("</script>\";", html)
        # 未转义的注入串不应出现
        self.assertNotIn("</script><", html)

    def test_09_manifest_persisted(self):
        store = DataStore(self.data)
        entries = store.entries()
        self.assertEqual(set(entries) & set(KINDS), set(KINDS) - {"stock"})
        self.assertTrue(os.path.exists(store.manifest_path))


if __name__ == "__main__":
    unittest.main(verbosity=2)
