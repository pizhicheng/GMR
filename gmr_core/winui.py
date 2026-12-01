"""Windows 原生小工具：选文件夹、确认框、提示框（不依赖 tkinter）。

用 ctypes 直接调 Win32，中文系统上是标准的「浏览文件夹」对话框与消息框，
打包后体积也小。非 Windows 或调用失败时抛异常，由调用方决定怎么退。
"""
from __future__ import annotations

import os
import sys
from typing import Optional

__all__ = ["ask_directory", "confirm", "info", "available"]


def available() -> bool:
    return sys.platform == "win32"


# ---------------------------------------------------------------------------
# 选择文件夹：SHBrowseForFolder
# ---------------------------------------------------------------------------
def _ask_native(default: str) -> str:
    import ctypes
    from ctypes import wintypes

    BFFM_INITIALIZED = 1
    BFFM_SETSELECTIONW = 0x0400 + 102
    BIF_RETURNONLYFSDIRS = 0x0001
    BIF_EDITBOX = 0x0010
    BIF_NEWDIALOGSTYLE = 0x0040
    COINIT_APARTMENTTHREADED = 0x2
    MAX_PATH = 260

    class BROWSEINFOW(ctypes.Structure):
        _fields_ = [("hwndOwner", wintypes.HWND),
                    ("pidlRoot", ctypes.c_void_p),
                    ("pszDisplayName", wintypes.LPWSTR),
                    ("lpszTitle", wintypes.LPCWSTR),
                    ("ulFlags", wintypes.UINT),
                    ("lpfn", ctypes.c_void_p),
                    ("lParam", wintypes.LPARAM),
                    ("iImage", ctypes.c_int)]

    shell32 = ctypes.windll.shell32
    user32 = ctypes.windll.user32
    ole32 = ctypes.windll.ole32

    shell32.SHBrowseForFolderW.restype = ctypes.c_void_p
    shell32.SHBrowseForFolderW.argtypes = [ctypes.POINTER(BROWSEINFOW)]
    shell32.SHGetPathFromIDListW.restype = wintypes.BOOL
    shell32.SHGetPathFromIDListW.argtypes = [ctypes.c_void_p, wintypes.LPWSTR]
    user32.SendMessageW.restype = wintypes.LPARAM
    user32.SendMessageW.argtypes = [wintypes.HWND, wintypes.UINT,
                                    wintypes.WPARAM, wintypes.LPARAM]

    init_path = default if default and os.path.isdir(default) else ""
    init_buf = ctypes.c_wchar_p(init_path) if init_path else None

    @ctypes.WINFUNCTYPE(ctypes.c_int, wintypes.HWND, wintypes.UINT,
                        wintypes.LPARAM, wintypes.LPARAM)
    def _callback(hwnd, msg, _lp, _data):
        if msg == BFFM_INITIALIZED and init_buf is not None:
            user32.SendMessageW(hwnd, BFFM_SETSELECTIONW, 1,
                                ctypes.cast(init_buf, ctypes.c_void_p).value or 0)
        return 0

    browse = BROWSEINFOW()
    display = ctypes.create_unicode_buffer(MAX_PATH)
    browse.pszDisplayName = ctypes.cast(display, wintypes.LPWSTR)
    browse.lpszTitle = "选择 GMR 数据保存目录（Excel 与计算结果都放这里）"
    browse.ulFlags = BIF_RETURNONLYFSDIRS | BIF_EDITBOX | BIF_NEWDIALOGSTYLE
    browse.lpfn = ctypes.cast(_callback, ctypes.c_void_p)

    ole32.CoInitializeEx(None, COINIT_APARTMENTTHREADED)
    try:
        pidl = shell32.SHBrowseForFolderW(ctypes.byref(browse))
        if not pidl:
            return ""                       # 用户取消
        try:
            buf = ctypes.create_unicode_buffer(MAX_PATH)
            return buf.value if shell32.SHGetPathFromIDListW(pidl, buf) else ""
        finally:
            ole32.CoTaskMemFree(ctypes.c_void_p(pidl))
    finally:
        try:
            ole32.CoUninitialize()
        except Exception:
            pass


def _ask_tk(default: str) -> str:
    import tkinter as tk
    from tkinter import filedialog
    root = tk.Tk()
    try:
        root.withdraw()
        try:
            root.attributes("-topmost", True)
        except Exception:
            pass
        return (filedialog.askdirectory(
            title="选择 GMR 数据保存目录（Excel 与计算结果都放这里）",
            initialdir=default if os.path.isdir(default) else os.path.expanduser("~"),
            mustexist=False) or "").strip()
    finally:
        try:
            root.destroy()
        except Exception:
            pass


def ask_directory(default: str = "", *, console: bool = False) -> str:
    """弹窗选文件夹，返回路径；取消返回 ""。

    原生 → tkinter → （可选）控制台输入。
    """
    if not available():
        raise RuntimeError("当前系统不支持原生文件夹对话框")
    last = None
    for fn in (_ask_native, _ask_tk):
        try:
            return fn(default)
        except Exception as exc:          # 换下一种方式
            last = exc
    if console:
        try:
            print("")
            print("请输入数据目录（直接回车使用默认：" + (default or "无") + "）")
            return input("> ").strip().strip('"').strip("'")
        except Exception:
            return ""
    raise RuntimeError(f"无法弹出选择框：{type(last).__name__}: {last}")


# ---------------------------------------------------------------------------
# 确认 / 提示：MessageBox
# ---------------------------------------------------------------------------
def confirm(title: str, text: str) -> bool:
    """是/否 确认框。返回 True 表示用户点了「是」。"""
    import ctypes
    if not available():
        raise RuntimeError("当前系统不支持原生消息框")
    MB_YESNO = 0x00000004
    MB_ICONQUESTION = 0x00000020
    MB_SETFOREGROUND = 0x00010000
    MB_TOPMOST = 0x00040000
    IDYES = 6
    rc = ctypes.windll.user32.MessageBoxW(
        None, text, title,
        MB_YESNO | MB_ICONQUESTION | MB_SETFOREGROUND | MB_TOPMOST)
    return rc == IDYES


def info(title: str, text: str) -> None:
    import ctypes
    if not available():
        raise RuntimeError("当前系统不支持原生消息框")
    MB_OK = 0x00000000
    MB_ICONINFORMATION = 0x00000040
    MB_SETFOREGROUND = 0x00010000
    MB_TOPMOST = 0x00040000
    ctypes.windll.user32.MessageBoxW(
        None, text, title,
        MB_OK | MB_ICONINFORMATION | MB_SETFOREGROUND | MB_TOPMOST)
