# -*- coding: utf-8 -*-
"""端口冲突处理 + 页面内切换数据目录。"""
from __future__ import annotations

import os
import shutil
import unittest
from unittest import mock

from gmr_core import appconfig, server
from gmr_core.demo import build
from gmr_core.server import AppState


def _tmpdir(tag: str) -> str:
    root = os.path.join(os.path.dirname(os.path.abspath(__file__)), "_tmp")
    os.makedirs(root, exist_ok=True)
    d = os.path.join(root, f"{tag}_{os.getpid()}_{id(object())}")
    os.makedirs(d, exist_ok=True)
    return d


class TestPortConflict(unittest.TestCase):
    """固定端口 8765：被占用时问用户「关旧服务 / 换端口 / 停止」。"""

    def _setup(self, *, mine, close, freed, next_port=8770):
        return (
            mock.patch.object(server, "is_gmr_service", return_value=mine),
            mock.patch.object(server.winui, "confirm", return_value=close),
            mock.patch.object(server, "request_quit", return_value=True),
            mock.patch.object(server, "wait_port_free", return_value=freed),
            mock.patch.object(server, "next_free_port", return_value=next_port),
        )

    def test_own_service_close_then_take_over(self):
        p1, p2, p3, p4, p5 = self._setup(mine=True, close=True, freed=True)
        with p1, p2, p3 as quit_mock, p4, p5 as next_mock:
            proceed, port = server.handle_port_conflict(8765)
        self.assertTrue(proceed)
        self.assertEqual(port, 8765)
        quit_mock.assert_called_once_with(8765)
        next_mock.assert_not_called()

    def test_own_service_user_stops(self):
        p1, p2, p3, p4, p5 = self._setup(mine=True, close=False, freed=True)
        with p1, p2, p3 as quit_mock, p4, p5:
            proceed, port = server.handle_port_conflict(8765)
        self.assertFalse(proceed)
        self.assertEqual(port, 8765)
        quit_mock.assert_not_called()

    def test_own_service_wont_exit_switches_port(self):
        p1, p2, p3, p4, p5 = self._setup(mine=True, close=True, freed=False)
        with p1, p2, p3, p4, p5 as next_mock:
            proceed, port = server.handle_port_conflict(8765)
        self.assertTrue(proceed)
        self.assertEqual(port, 8770)
        next_mock.assert_called_once()

    def test_foreign_app_user_switches_port(self):
        p1, p2, p3, p4, p5 = self._setup(mine=False, close=True, freed=True)
        with p1, p2, p3 as quit_mock, p4, p5 as next_mock:
            proceed, port = server.handle_port_conflict(8765)
        self.assertTrue(proceed)
        self.assertEqual(port, 8770)
        quit_mock.assert_not_called()
        next_mock.assert_called_once()

    def test_foreign_app_user_stops(self):
        p1, p2, p3, p4, p5 = self._setup(mine=False, close=False, freed=True)
        with p1, p2, p3, p4, p5:
            proceed, port = server.handle_port_conflict(8765)
        self.assertFalse(proceed)

    def test_no_gui_falls_back_to_next_port(self):
        with mock.patch.object(server, "is_gmr_service", return_value=False), \
             mock.patch.object(server.winui, "confirm", side_effect=RuntimeError("no gui")), \
             mock.patch.object(server, "next_free_port", return_value=8771):
            proceed, port = server.handle_port_conflict(8765)
        self.assertTrue(proceed)
        self.assertEqual(port, 8771)

    def test_server_disallows_port_reuse(self):
        """Windows 下 SO_REUSEADDR 会让两个实例都绑成功，必须禁用。"""
        self.assertFalse(server._Server.allow_reuse_address)

    def test_default_port_is_fixed(self):
        self.assertEqual(server.DEFAULT_PORT, 8765)


class TestSwitchDataDir(unittest.TestCase):
    def setUp(self):
        self.tmp = _tmpdir("dir")
        self.cfg = os.path.join(self.tmp, "config.json")
        self._p = mock.patch.object(appconfig, "candidate_paths", return_value=[self.cfg])
        self._p.start()

    def tearDown(self):
        self._p.stop()
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_switch_to_empty_dir(self):
        data = os.path.join(self.tmp, "a")
        os.makedirs(data)
        state = AppState(data)
        state.reload()
        other = os.path.join(self.tmp, "b")
        info, snap = state.switch_data_dir(other)
        self.assertEqual(info["dir"], os.path.abspath(other))
        self.assertTrue(os.path.isdir(other), "新目录应被创建")
        self.assertEqual(snap.stage, "incomplete")
        self.assertEqual(state.data_dir, os.path.abspath(other))
        self.assertEqual(appconfig.get_data_dir(), os.path.abspath(other),
                         "换目录后要记住")

    def test_switch_to_existing_data_dir_loads_it(self):
        first = os.path.join(self.tmp, "first")
        build(first)
        second = os.path.join(self.tmp, "second")
        build(second)
        state = AppState(first)
        state.reload()
        _, snap = state.switch_data_dir(second)
        self.assertEqual(snap.stage, "ready")
        self.assertEqual(len(snap.data["materials"]), 26)

    def test_switch_to_unwritable_is_rejected(self):
        data = os.path.join(self.tmp, "a")
        os.makedirs(data)
        state = AppState(data)
        state.reload()
        f = os.path.join(self.tmp, "file.txt")
        with open(f, "w", encoding="utf-8") as fh:
            fh.write("x")
        with self.assertRaises(ValueError):
            state.switch_data_dir(f)
        self.assertEqual(state.data_dir, os.path.abspath(data),
                         "失败时不应改变当前目录")

    def test_empty_path_rejected(self):
        data = os.path.join(self.tmp, "a")
        os.makedirs(data)
        state = AppState(data)
        state.reload()
        with self.assertRaises(ValueError):
            state.switch_data_dir("  ")


if __name__ == "__main__":
    unittest.main(verbosity=2)
