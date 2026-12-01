# -*- coding: utf-8 -*-
"""数据目录选择逻辑的测试。

真实故障：某些机器的「我的文档」被安全软件锁定（受控文件夹访问），
创建目录直接 WinError 5，程序以前会直接退出。现在必须自动退到可写目录。
"""
from __future__ import annotations

import os
import shutil
import tempfile
import unittest
from unittest import mock

import main


class TestWritable(unittest.TestCase):
    def setUp(self):
        root = os.path.join(os.path.dirname(os.path.abspath(__file__)), "_tmp")
        os.makedirs(root, exist_ok=True)
        self.tmp = os.path.join(root, f"w_{os.getpid()}_{id(self)}")
        os.makedirs(self.tmp, exist_ok=True)

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_writable_true_and_probe_cleaned(self):
        d = os.path.join(self.tmp, "ok")
        self.assertTrue(main._writable(d))
        self.assertTrue(os.path.isdir(d))
        self.assertFalse(os.path.exists(os.path.join(d, ".gmr-write-test")),
                         "探针文件应被清理")

    def test_writable_false_when_path_is_a_file(self):
        f = os.path.join(self.tmp, "not-a-dir")
        with open(f, "w", encoding="utf-8") as fh:
            fh.write("x")
        self.assertFalse(main._writable(f))


class TestPickDataDir(unittest.TestCase):
    def setUp(self):
        self._env = mock.patch.dict(os.environ, {}, clear=False)
        self._env.start()
        os.environ.pop("GMR_DATA_DIR", None)
        root = os.path.join(os.path.dirname(os.path.abspath(__file__)), "_tmp")
        os.makedirs(root, exist_ok=True)
        self.tmp = os.path.join(root, f"p_{os.getpid()}_{id(self)}")
        os.makedirs(self.tmp, exist_ok=True)

    def tearDown(self):
        self._env.stop()
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _dir(self, *parts):
        d = os.path.join(self.tmp, *parts)
        os.makedirs(d, exist_ok=True)
        return d

    def test_fallback_when_documents_locked(self):
        """Documents 不可写（WinError 5）时应自动退到程序旁边的 data。"""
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
        """已有数据的目录优先，不要因为换了包就「丢数据」。"""
        docs_with_data = self._dir("Docs")              # 有 Excel 的是这个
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
        docs = self._dir("Docs")                        # 有数据
        docs_data = os.path.join(docs, "data")
        apps = self._dir("Apps", "data")
        cands = [docs_data, docs, apps]
        with mock.patch.object(main, "_candidates", return_value=cands), \
             mock.patch.object(main, "_has_excel", side_effect=lambda p: p == docs), \
             mock.patch.object(main, "_writable", side_effect=lambda p: p == apps):
            d, notes = main._pick_data_dir()
        self.assertEqual(d, apps)
        self.assertTrue(any("有数据但不可写" in n for n in notes), notes)

    def test_all_locked_returns_first_for_failure_message(self):
        cands = [os.path.join(self.tmp, "a"), os.path.join(self.tmp, "b")]
        with mock.patch.object(main, "_candidates", return_value=cands), \
             mock.patch.object(main, "_has_excel", return_value=False), \
             mock.patch.object(main, "_writable", return_value=False):
            d, notes = main._pick_data_dir()
        self.assertEqual(d, cands[0])
        self.assertEqual(notes, [])


class TestArgs(unittest.TestCase):
    def test_data_forms(self):
        self.assertEqual(main._parse_args(["--data", r"D:\GMR"]), {"data": r"D:\GMR", "choose": False})
        self.assertEqual(main._parse_args(["--data=D:\\GMR"]), {"data": r"D:\GMR", "choose": False})
        self.assertTrue(main._parse_args(["--choose-data-dir"])["choose"])
        self.assertEqual(main._parse_args([]), {"data": "", "choose": False})


class TestResolveDataDir(unittest.TestCase):
    """启动时到底用哪个目录：命令行 > 环境变量 > 记住的选择 > 弹窗 > 自动探测。"""

    def setUp(self):
        self._env = mock.patch.dict(os.environ, {}, clear=False)
        self._env.start()
        os.environ.pop("GMR_DATA_DIR", None)
        root = os.path.join(os.path.dirname(os.path.abspath(__file__)), "_tmp")
        os.makedirs(root, exist_ok=True)
        self.tmp = os.path.join(root, f"r_{os.getpid()}_{id(self)}")
        os.makedirs(self.tmp, exist_ok=True)
        self.cfg = os.path.join(self.tmp, "config.json")
        self._p = mock.patch.object(main, "_config_path", return_value=self.cfg)
        self._p.start()

    def tearDown(self):
        self._p.stop()
        self._env.stop()
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_cli_data_wins(self):
        d, src, notes = main._resolve_data_dir({"data": self.tmp, "choose": False})
        self.assertEqual(d, os.path.abspath(self.tmp))
        self.assertIn("--data", src)
        self.assertEqual(notes, [])

    def test_env_wins_over_saved(self):
        main._save_config({"data_dir": self.tmp})
        os.environ["GMR_DATA_DIR"] = os.path.join(self.tmp, "env")
        d, src, _ = main._resolve_data_dir({})
        self.assertEqual(d, os.path.abspath(os.path.join(self.tmp, "env")))
        self.assertIn("GMR_DATA_DIR", src)

    def test_saved_dir_used_without_asking(self):
        main._save_config({"data_dir": self.tmp})
        with mock.patch.object(main, "_ask_directory",
                               side_effect=AssertionError("不应弹窗")), \
             mock.patch.object(main, "_writable", return_value=True):
            d, src, _ = main._resolve_data_dir({})
        self.assertEqual(d, self.tmp)
        self.assertIn("上次选择", src)

    def test_choose_flag_forces_dialog(self):
        main._save_config({"data_dir": self.tmp})
        target = os.path.join(self.tmp, "new")
        with mock.patch.object(main, "_ask_directory", return_value=target) as ask, \
             mock.patch.object(main, "_writable", return_value=True):
            d, src, _ = main._resolve_data_dir({"choose": True})
        self.assertTrue(ask.called)
        self.assertEqual(d, os.path.abspath(target))
        self.assertIn("刚刚选择", src)
        # 选择结果要记住，下次不再问
        self.assertEqual(main._load_config()["data_dir"], os.path.abspath(target))

    def test_cancel_falls_back_without_saving(self):
        """取消选择 → 本次自动挑一个，但不记住，下次仍然会问。"""
        target = os.path.join(self.tmp, "auto")
        with mock.patch.object(main, "_ask_directory", return_value=""), \
             mock.patch.object(main, "_writable", return_value=True), \
             mock.patch.object(main, "_pick_data_dir", return_value=(target, [])):
            d, src, notes = main._resolve_data_dir({})
        self.assertEqual(d, target)
        self.assertIn("自动", src)
        self.assertTrue(notes)
        self.assertFalse(main._load_config().get("data_dir"),
                         "取消时不应写入 config，否则以后再也不会问")

    def test_chosen_unwritable_falls_back(self):
        target = os.path.join(self.tmp, "auto2")
        bad = os.path.join(self.tmp, "bad")
        with mock.patch.object(main, "_ask_directory", return_value=bad), \
             mock.patch.object(main, "_writable",
                               side_effect=lambda p: os.path.abspath(p) != os.path.abspath(bad)), \
             mock.patch.object(main, "_pick_data_dir", return_value=(target, [])):
            d, _, notes = main._resolve_data_dir({})
        self.assertEqual(d, target)
        self.assertTrue(any("不可写" in n for n in notes), notes)

    def test_broken_saved_dir_asks_again(self):
        main._save_config({"data_dir": os.path.join(self.tmp, "gone")})
        target = os.path.join(self.tmp, "fresh")
        with mock.patch.object(main, "_ask_directory", return_value=target) as ask, \
             mock.patch.object(main, "_writable", side_effect=lambda p: False), \
             mock.patch.object(main, "_pick_data_dir", return_value=(target, [])):
            d, _, _ = main._resolve_data_dir({})
        self.assertTrue(ask.called)
        self.assertEqual(d, target)


class TestAskDirectory(unittest.TestCase):
    """弹窗顺序：Win32 原生 → tkinter → 控制台输入。"""

    def test_native_dialog_used_first(self):
        with mock.patch.object(main, "_ask_native", return_value=r"D:\GMR") as native, \
             mock.patch.object(main, "_ask_tk", side_effect=AssertionError("不该用 tk")):
            self.assertEqual(main._ask_directory("C:\\"), r"D:\GMR")
        self.assertTrue(native.called)

    def test_falls_back_to_tk_when_native_fails(self):
        with mock.patch.object(main, "_ask_native", side_effect=OSError("no shell")), \
             mock.patch.object(main, "_ask_tk", return_value=r"E:\data") as tk:
            self.assertEqual(main._ask_directory("C:\\"), r"E:\data")
        self.assertTrue(tk.called)

    def test_falls_back_to_console(self):
        with mock.patch.object(main, "_ask_native", side_effect=OSError("x")), \
             mock.patch.object(main, "_ask_tk", side_effect=ImportError("no tk")), \
             mock.patch("builtins.input", return_value='  "F:\\gmr"  '):
            self.assertEqual(main._ask_directory("C:\\"), r"F:\gmr")

    def test_all_unavailable_returns_empty(self):
        with mock.patch.object(main, "_ask_native", side_effect=OSError("x")), \
             mock.patch.object(main, "_ask_tk", side_effect=ImportError("no tk")), \
             mock.patch("builtins.input", side_effect=EOFError()):
            self.assertEqual(main._ask_directory("C:\\"), "")

    def test_cancel_returns_empty_string(self):
        with mock.patch.object(main, "_ask_native", return_value=""):
            self.assertEqual(main._ask_directory("C:\\"), "")


class TestConfig(unittest.TestCase):
    def setUp(self):
        root = os.path.join(os.path.dirname(os.path.abspath(__file__)), "_tmp")
        os.makedirs(root, exist_ok=True)
        self.tmp = os.path.join(root, f"c_{os.getpid()}_{id(self)}")
        os.makedirs(self.tmp, exist_ok=True)
        self.cfg = os.path.join(self.tmp, "config.json")
        self._p = mock.patch.object(main, "_config_path", return_value=self.cfg)
        self._p.start()

    def tearDown(self):
        self._p.stop()
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_roundtrip(self):
        main._save_config({"data_dir": self.tmp})
        self.assertEqual(main._load_config()["data_dir"], self.tmp)

    def test_corrupt_config_is_ignored(self):
        with open(self.cfg, "w", encoding="utf-8") as fh:
            fh.write("{not json")
        self.assertEqual(main._load_config(), {})


if __name__ == "__main__":
    unittest.main(verbosity=2)
