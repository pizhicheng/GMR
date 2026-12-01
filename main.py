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
import traceback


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
    data = _pick_data_dir()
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
