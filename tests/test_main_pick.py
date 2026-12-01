# -*- coding: utf-8 -*-
"""启动行为测试：数据目录选择/记忆、弹窗回退、端口冲突处理、页面内换目录。

真实故障背景：
  * 有些机器的「我的文档」被安全软件锁住（受控文件夹访问），建目录 WinError 5；
  * 第一次选完目录必须记住，否则每次启动都要重选；
  * 端口应固定，被占用时问用户"关旧服务 / 换端口 / 停止"。
"""
from __future__ import annotations

import os
import shutil
import tempfile
import unittest
from unittest import mock

import main
from gmr_core import appconfig, winui


def _tmpdir(tag: str) -> str:
    root = os.path.join(os.path.dirname(os.path.abspath(__file__)), "_tmp")
    os.makedirs(root, exist_ok=True)
    d = os.path.join(root, f"{tag}_{os.getpid()}_{id(object())}")
    os.makedirs(d, exist_ok=True)
    return d


class TestWritable(unittest.TestCase):
    def setUp(self):
        self.tmp = _tmpdir("w")

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_writable_true_and_probe_cleaned(self):
        d = os.path.join(self.tmp, "ok")
        self.assertTrue(main._writable(d))
        self.assertTrue(os.path.isdir(d))
        self.assertFalse(os.path.exists(os.path.join(d, ".gmr-write-test")))

    def test_writable_false_when_path_is_a_file(self):
        f = os.path.join(self.tmp, "not-a-dir")
        with open(f, "w", encoding="utf-8") as fh:
            fh.write("x")
        self.assertFalse(main._writable(f))

    def test_writable_detail_gives_reason(self):
        f = os.path.join(self.tmp, "also-a-file")
        with open(f, "w", encoding="utf-8") as fh:
            fh.write("x")
        ok, why = appconfig.writable_detail(f)
        self.assertFalse(ok)
        self.assertTrue(why, "失败时要给出人能看懂的原因")
        ok2, why2 = appconfig.writable_detail(os.path.join(self.tmp, "fine"))
        self.assertTrue(ok2)
        self.assertEqual(why2, "")


class TestPickDataDir(unittest.TestCase):
    def setUp(self):
        self._env = mock.patch.dict(os.environ, {}, clear=False)
        self._env.start()
        os.environ.pop("GMR_DATA_DIR", None)
        self.tmp = _tmpdir("p")

    def tearDown(self):
        self._env.stop()
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _dir(self, *parts):
        d = os.path.join(self.tmp, *parts)
        os.makedirs(d, exist_ok=True)
        return d

    def test_fallback_when_documents_locked(self):
        docs = os.path.join(self.tmp, "Documents")      # 不存在，模拟建不出来
        apps = self._dir("Apps", "data")
        cands = [os.path.join(docs, "data"), docs, apps,
                 os.path.join(self.tmp, "Local", "GMR", "data")]
        with mock.patch.object(main, "_candidates", return_value=cands), \
             mock.patch.object(main, "_has_excel", return_value=False), \
             mock.patch.object(main, "_writable", side_effect=lambda p: p == apps):
            d, notes = main._pick_data_dir()
        self.assertEqual(d, apps)
        self.assertTrue(any("不可用" in n for n in notes), notes)

    def test_existing_data_dir_preferred(self):
        docs_with_data = self._dir("Docs")
        docs_data = os.path.join(docs_with_data, "data")
        apps = self._dir("Apps", "data")
        cands = [docs_data, docs_with_data, apps]
        with mock.patch.object(main, "_candidates", return_value=cands), \
             mock.patch.object(main, "_has_excel",
                               side_effect=lambda p: p == docs_with_data), \
             mock.patch.object(main, "_writable", return_value=True):
            d, _ = main._pick_data_dir()
        self.assertEqual(d, docs_with_data)

    def test_existing_but_locked_dir_is_skipped(self):
        docs = self._dir("Docs")
        docs_data = os.path.join(docs, "data")
        apps = self._dir("Apps", "data")
        cands = [docs_data, docs, apps]
        with mock.patch.object(main, "_candidates", return_value=cands), \
             mock.patch.object(main, "_has_excel", side_effect=lambda p: p == docs), \
             mock.patch.object(main, "_writable", side_effect=lambda p: p == apps):
            d, notes = main._pick_data_dir()
        self.assertEqual(d, apps)
        self.assertTrue(any("有数据但不可写" in n for n in notes), notes)

    def test_all_locked_returns_first(self):
        cands = [os.path.join(self.tmp, "a"), os.path.join(self.tmp, "b")]
        with mock.patch.object(main, "_candidates", return_value=cands), \
             mock.patch.object(main, "_has_excel", return_value=False), \
             mock.patch.object(main, "_writable", return_value=False):
            d, notes = main._pick_data_dir()
        self.assertEqual(d, cands[0])
        self.assertEqual(notes, [])


class TestArgs(unittest.TestCase):
    def test_data_forms(self):
        self.assertEqual(main._parse_args(["--data", r"D:\GMR"])["data"], r"D:\GMR")
        self.assertEqual(main._parse_args(["--data=D:\\GMR"])["data"], r"D:\GMR")
        self.assertTrue(main._parse_args(["--choose-data-dir"])["choose"])

    def test_port(self):
        self.assertEqual(main._parse_args(["--port", "9001"])["port"], 9001)
        self.assertEqual(main._parse_args(["--port=9002"])["port"], 9002)
        self.assertEqual(main._parse_args([])["port"], 0)
        self.assertEqual(main._parse_args(["--port", "abc"])["port"], 0)


class TestAskDirectory(unittest.TestCase):
    """main._ask_directory：先弹窗，弹不出来退回控制台。"""

    def test_returns_dialog_choice(self):
        with mock.patch.object(main.winui, "ask_directory", return_value=r"D:\GMR") as ask:
            self.assertEqual(main._ask_directory("C:\\"), r"D:\GMR")
        self.assertTrue(ask.called)

    def test_falls_back_to_console(self):
        with mock.patch.object(main.winui, "ask_directory",
                               side_effect=RuntimeError("no gui")), \
             mock.patch("builtins.input", return_value='  "F:\\gmr"  '):
            self.assertEqual(main._ask_directory("C:\\"), r"F:\gmr")

    def test_console_unavailable_returns_empty(self):
        with mock.patch.object(main.winui, "ask_directory",
                               side_effect=RuntimeError("no gui")), \
             mock.patch("builtins.input", side_effect=EOFError()):
            self.assertEqual(main._ask_directory("C:\\"), "")


class TestWinuiFallback(unittest.TestCase):
    """winui.ask_directory：原生 → tkinter；都失败且 console=False 时抛异常。"""

    def test_native_first(self):
        with mock.patch.object(winui, "_ask_native", return_value=r"D:\x") as native, \
             mock.patch.object(winui, "_ask_tk", side_effect=AssertionError("不该用 tk")):
            self.assertEqual(winui.ask_directory("C:\\"), r"D:\x")
        self.assertTrue(native.called)

    def test_tk_fallback(self):
        with mock.patch.object(winui, "_ask_native", side_effect=OSError("no shell")), \
             mock.patch.object(winui, "_ask_tk", return_value=r"E:\data") as tk:
            self.assertEqual(winui.ask_directory("C:\\"), r"E:\data")
        self.assertTrue(tk.called)

    def test_all_fail_raises_without_console(self):
        with mock.patch.object(winui, "_ask_native", side_effect=OSError("x")), \
             mock.patch.object(winui, "_ask_tk", side_effect=ImportError("no tk")):
            with self.assertRaises(RuntimeError):
                winui.ask_directory("C:\\", console=False)


class TestResolveDataDir(unittest.TestCase):
    """命令行 > 环境变量 > 记住的选择 > 弹窗 > 自动探测。"""

    def setUp(self):
        self._env = mock.patch.dict(os.environ, {}, clear=False)
        self._env.start()
        os.environ.pop("GMR_DATA_DIR", None)
        self.tmp = _tmpdir("r")
        self.cfg = os.path.join(self.tmp, "config.json")
        self._p = mock.patch.object(appconfig, "candidate_paths", return_value=[self.cfg])
        self._p.start()

    def tearDown(self):
        self._p.stop()
        self._env.stop()
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_cli_data_wins(self):
        d, src, notes = main._resolve_data_dir({"data": self.tmp, "choose": False})
        self.assertEqual(d, os.path.abspath(self.tmp))
        self.assertIn("--data", src)

    def test_env_wins_over_saved(self):
        main._save_config({"data_dir": self.tmp})
        os.environ["GMR_DATA_DIR"] = os.path.join(self.tmp, "env")
        d, src, _ = main._resolve_data_dir({})
        self.assertEqual(d, os.path.abspath(os.path.join(self.tmp, "env")))
        self.assertIn("GMR_DATA_DIR", src)

    def test_saved_dir_used_without_asking(self):
        """核心诉求：选过就别再问。"""
        main._save_config({"data_dir": self.tmp})
        with mock.patch.object(main, "_ask_directory",
                               side_effect=AssertionError("不该再弹窗")), \
             mock.patch.object(main, "_writable", return_value=True):
            d, src, _ = main._resolve_data_dir({})
        self.assertEqual(d, os.path.abspath(self.tmp))
        self.assertIn("记住", src)

    def test_choose_flag_forces_dialog(self):
        main._save_config({"data_dir": self.tmp})
        target = os.path.join(self.tmp, "new")
        with mock.patch.object(main, "_ask_directory", return_value=target) as ask, \
             mock.patch.object(main, "_writable", return_value=True):
            d, src, _ = main._resolve_data_dir({"choose": True})
        self.assertTrue(ask.called)
        self.assertEqual(d, os.path.abspath(target))
        self.assertEqual(main._load_config()["data_dir"], os.path.abspath(target))

    def test_cancel_falls_back_and_remembers(self):
        """取消选择 → 自动挑一个并记住，避免每次启动都问。"""
        target = os.path.join(self.tmp, "auto")
        with mock.patch.object(main, "_ask_directory", return_value=""), \
             mock.patch.object(main, "_writable", return_value=True), \
             mock.patch.object(main, "_pick_data_dir", return_value=(target, [])):
            d, src, notes = main._resolve_data_dir({})
        self.assertEqual(d, target)
        self.assertIn("自动", src)
        self.assertIn("记住", src)
        self.assertTrue(notes)
        self.assertEqual(main._load_config().get("data_dir"), target,
                         "兜底目录也要记住，否则下次又问")

    def test_chosen_unwritable_falls_back(self):
        target = os.path.join(self.tmp, "auto2")
        bad = os.path.join(self.tmp, "bad")
        with mock.patch.object(main, "_ask_directory", return_value=bad), \
             mock.patch.object(main, "_writable_detail",
                               side_effect=lambda p: (os.path.abspath(p) != os.path.abspath(bad),
                                                      "拒绝访问")), \
             mock.patch.object(main, "_pick_data_dir", return_value=(target, [])):
            d, _, notes = main._resolve_data_dir({})
        self.assertEqual(d, target)
        self.assertTrue(any("不可写" in n for n in notes), notes)
        self.assertTrue(any("拒绝访问" in n for n in notes), notes)
        self.assertEqual(main._load_config().get("data_dir"), target,
                         "兜底目录要记住，否则下次还会问")

    def test_save_failure_is_reported(self):
        target = os.path.join(self.tmp, "keep")
        with mock.patch.object(main, "_ask_directory", return_value=target), \
             mock.patch.object(main, "_writable", return_value=True), \
             mock.patch.object(main, "_save_config", return_value=False):
            d, _, notes = main._resolve_data_dir({})
        self.assertEqual(d, os.path.abspath(target))
        self.assertTrue(any("记不住" in n for n in notes), notes)


class TestConfig(unittest.TestCase):
    def setUp(self):
        self.tmp = _tmpdir("c")
        self.cfg = os.path.join(self.tmp, "config.json")
        self._p = mock.patch.object(appconfig, "candidate_paths", return_value=[self.cfg])
        self._p.start()

    def tearDown(self):
        self._p.stop()
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_roundtrip(self):
        self.assertTrue(appconfig.save({"data_dir": self.tmp}))
        self.assertEqual(appconfig.get_data_dir(), self.tmp)
        self.assertEqual(appconfig.load()["data_dir"], self.tmp)

    def test_corrupt_config_ignored(self):
        with open(self.cfg, "w", encoding="utf-8") as fh:
            fh.write("{not json")
        self.assertEqual(appconfig.load(), {})

    def test_port_roundtrip_and_validation(self):
        appconfig.save({"port": 9000})
        self.assertEqual(appconfig.get_port(), 9000)
        appconfig.save({"port": "bad"})
        self.assertEqual(appconfig.get_port(), 0)
        appconfig.save({"port": 70000})
        self.assertEqual(appconfig.get_port(), 0)


if __name__ == "__main__":
    unittest.main(verbosity=2)
