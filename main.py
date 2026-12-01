# -*- coding: utf-8 -*-
"""打包入口：双击即启动本地服务并打开浏览器。"""
import os
import sys


def _base_dir() -> str:
    """可执行文件所在目录（打包后）或项目目录（源码运行）。"""
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def _pick_data_dir() -> str:
    """数据目录优先级：同级 data/ → 同级即数据目录 → 上级 WK*-GMR。"""
    base = _base_dir()
    for cand in (os.path.join(base, "data"), base,
                 os.path.join(os.path.dirname(base), "WK2647-GMR")):
        if os.path.isdir(cand) and any(
                f.endswith((".xlsx", ".xlsm")) and not f.startswith("~$")
                for f in os.listdir(cand)):
            return cand
    d = os.path.join(base, "data")
    os.makedirs(d, exist_ok=True)
    return d


if __name__ == "__main__":
    from gmr_core.server import serve
    data = os.environ.get("GMR_DATA_DIR") or _pick_data_dir()
    print(f"数据目录：{data}")
    if not any(f.endswith((".xlsx", ".xlsm")) for f in os.listdir(data)):
        print("提示：请把 GMR 表 / FCST / 833 订单表 / 未交货订单 / 物料盘算"
              " 放进上面的数据目录后刷新页面。")
    serve(data, port=int(os.environ.get("GMR_PORT", "0")),
          open_browser=os.environ.get("GMR_NO_BROWSER") != "1")
