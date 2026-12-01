# -*- coding: utf-8 -*-
"""前端渲染冒烟测试（需要 Node，可用 GMR_NODE 指定路径）。

没有浏览器/无头环境时，用 tools/ui_smoke.mjs 的极简 DOM stub 真跑一遍
index.html 的脚本：导入页、结果页各渲染一次，断言关键区域非空且没有
undefined / NaN 之类的拼接错误。

Node 不在 PATH 时自动跳过（其余测试仍覆盖后端）。
"""
from __future__ import annotations

import json
import os
import shutil
import subprocess
import unittest

from gmr_core.demo import build
from gmr_core.server import AppState

REPO = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
NODE = os.environ.get("GMR_NODE") or shutil.which("node")
SMOKE = os.path.join(REPO, "tools", "ui_smoke.mjs")


def _payload(data_dir: str, out_json: str) -> dict:
    state = AppState(data_dir)
    snap = state.reload()
    d = snap.as_dict()
    d["data_dir"] = state.data_dir
    with open(out_json, "w", encoding="utf-8") as fh:
        json.dump(d, fh, ensure_ascii=False, default=str)
    return d


@unittest.skipUnless(NODE and os.path.exists(SMOKE), "需要 node 才能跑前端冒烟测试")
class TestUiSmoke(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        root = os.path.join(os.path.dirname(os.path.abspath(__file__)), "_tmp")
        os.makedirs(root, exist_ok=True)
        cls.tmp = os.path.join(root, f"ui_{os.getpid()}")
        os.makedirs(cls.tmp, exist_ok=True)

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, ignore_errors=True)

    def _run(self, payload_path: str) -> subprocess.CompletedProcess:
        return subprocess.run([NODE, SMOKE, payload_path], capture_output=True,
                              text=True, encoding="utf-8", timeout=120)

    def test_results_screen(self):
        data = os.path.join(self.tmp, "data")
        build(data)
        payload = os.path.join(self.tmp, "results.json")
        d = _payload(data, payload)
        self.assertTrue(d.get("materials"), "演示数据应能算出物料")
        r = self._run(payload)
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        self.assertIn("ok   结果表头", r.stdout)

    def test_import_screen(self):
        empty = os.path.join(self.tmp, "empty")
        os.makedirs(empty, exist_ok=True)
        payload = os.path.join(self.tmp, "import.json")
        d = _payload(empty, payload)
        self.assertEqual(d["stage"], "incomplete")
        r = self._run(payload)
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)
        self.assertIn("ok   五张卡片", r.stdout)


if __name__ == "__main__":
    unittest.main(verbosity=2)
