"""GMR 供需管理工具。"""

from __future__ import annotations

import os
import sys
import time

__version__ = "1.3.0"


def build_time(fmt: str = "%Y-%m-%d %H:%M") -> str:
    """构建时间：打包后取 exe 的修改时间，源码运行取包的修改时间。

    用来一眼分辨"我跑的是不是新包"——之前排查问题就吃过这个亏。
    """
    try:
        if getattr(sys, "frozen", False):
            path = sys.executable
        else:
            path = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                                "__init__.py")
        return time.strftime(fmt, time.localtime(os.path.getmtime(path)))
    except Exception:
        return ""


def version_line() -> str:
    t = build_time()
    return f"v{__version__}" + (f"（构建 {t}）" if t else "")
