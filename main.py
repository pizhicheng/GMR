# -*- coding: utf-8 -*-
"""打包入口：双击即启动本地服务并打开浏览器。

启动策略：
    * 数据目录优先顺序：GMR_DATA_DIR → 打包后 我的文档/GMR/data → 源码旁 ./data；
    * 目录不存在就建；不可写就明确报错，而不是让浏览器白屏；
    * 双击运行时窗口不要一闪而过：出错时等用户按键。
"""
from __future__ import annotations

import os
import sys
import time
import traceback

LOG_NAME = "gmr-startup.log"


def _log_path() -> str:
    """启动日志：优先数据根目录，不可写则退到 LOCALAPPDATA。

    双击运行时如果窗口一闪而过，这里会留下证据（这也是排查"没反应"最有效的手段）。
    """
    candidates = []
    try:
        candidates.append(_base_dir())
    except Exception:
        pass
    local = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    candidates.append(os.path.join(local, "GMR"))
    for d in candidates:
        try:
            os.makedirs(d, exist_ok=True)
            return os.path.join(d, LOG_NAME)
        except OSError:
            continue
    return os.path.join(os.getcwd(), LOG_NAME)


def _log(msg: str) -> None:
    try:
        with open(_log_path(), "a", encoding="utf-8") as fh:
            fh.write(f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] {msg}\n")
    except Exception:
        pass


def _base_dir() -> str:
    """数据根目录：打包后放用户文档目录（.app 内不可写，且升级会丢）。"""
    if getattr(sys, "frozen", False):
        return os.path.join(os.path.expanduser("~"), "Documents", "GMR")
    return os.path.dirname(os.path.abspath(__file__))


def _pick_data_dir() -> str:
    env = os.environ.get("GMR_DATA_DIR")
    if env:
        return os.path.abspath(env)
    base = _base_dir()
    for cand in (os.path.join(base, "data"), base):
        if os.path.isdir(cand) and any(
                f.lower().endswith((".xlsx", ".xlsm", ".xls"))
                and not f.startswith("~$") for f in os.listdir(cand)):
            return cand
    return os.path.join(base, "data")


def _fail(msg: str) -> None:
    _log("FAIL " + msg.replace("\n", " | "))
    print("\n" + "=" * 60)
    print(msg)
    print("=" * 60)
    if getattr(sys, "frozen", False) or sys.stdin and sys.stdin.isatty():
        try:
            input("\n按回车键退出…")
        except Exception:
            pass
    raise SystemExit(1)


def main() -> None:
    _log(f"start frozen={getattr(sys, 'frozen', False)} exe={sys.executable} "
         f"cwd={os.getcwd()} argv={sys.argv[1:]}")

    data = _pick_data_dir()
    _log(f"data_dir={data}")
    try:
        os.makedirs(data, exist_ok=True)
    except OSError as exc:
        _fail(f"无法创建数据目录：{data}\n{exc}\n请设置环境变量 GMR_DATA_DIR 指向一个可写目录。")
    if not os.access(data, os.W_OK):
        _fail(f"数据目录不可写：{data}\n请换一个目录（设置环境变量 GMR_DATA_DIR）。")

    print(f"数据目录：{data}")
    excel = [f for f in os.listdir(data)
             if f.lower().endswith((".xlsx", ".xlsm")) and not f.startswith("~$")]
    if not excel:
        print("提示：还没有数据。浏览器里会把 5 份 Excel 拖进来，或点「用示例数据试用」。")

    try:
        port = int(os.environ.get("GMR_PORT", "0") or 0)
    except ValueError:
        port = 0

    from gmr_core.server import serve
    try:
        serve(data, port=port,
              open_browser=os.environ.get("GMR_NO_BROWSER") != "1")
    except SystemExit:
        raise
    except Exception as exc:
        _fail(f"启动失败：{type(exc).__name__}: {exc}\n\n{traceback.format_exc(limit=4)}")


if __name__ == "__main__":
    main()
