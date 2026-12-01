# -*- coding: utf-8 -*-
"""打包入口：启动本地服务并打开浏览器。

数据目录的选择（按优先级）：
    1. 命令行 --data <目录>
    2. 环境变量 GMR_DATA_DIR
    3. 上次选择并记住的目录（%LOCALAPPDATA%\\GMR\\config.json）
    4. 首次运行 / 旧目录不可用 → **弹窗让用户选**（无图形界面时退回控制台输入）
    5. 用户取消 → 自动挑一个可写目录

为什么不是死写「我的文档」：部分机器的「我的文档」被安全软件锁住
（Defender 受控文件夹访问等），创建目录直接 WinError 5，程序就起不来了。
"""
from __future__ import annotations

import json
import os
import sys
import time
import traceback

LOG_NAME = "gmr-startup.log"
CONFIG_NAME = "config.json"


# ---------------------------------------------------------------------------
# 日志
# ---------------------------------------------------------------------------
def _log_path() -> str:
    """启动日志：优先数据根目录，不可写则退到 LOCALAPPDATA。"""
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


# ---------------------------------------------------------------------------
# 路径
# ---------------------------------------------------------------------------
def _base_dir() -> str:
    """「我的文档 / GMR」——文档里写的默认位置（可能不可写）。"""
    if getattr(sys, "frozen", False):
        return os.path.join(os.path.expanduser("~"), "Documents", "GMR")
    return os.path.dirname(os.path.abspath(__file__))


def _exe_dir() -> str:
    return os.path.dirname(os.path.abspath(sys.executable))


def _config_path() -> str:
    """配置放在 %LOCALAPPDATA%\\GMR\\config.json，退而求其次放程序旁边。"""
    local = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    for d in (os.path.join(local, "GMR"), _exe_dir()):
        try:
            os.makedirs(d, exist_ok=True)
            probe = os.path.join(d, ".w")
            with open(probe, "w", encoding="utf-8") as fh:
                fh.write("1")
            os.remove(probe)
            return os.path.join(d, CONFIG_NAME)
        except OSError:
            continue
    return os.path.join(os.getcwd(), CONFIG_NAME)


def _load_config() -> dict:
    try:
        with open(_config_path(), "r", encoding="utf-8") as fh:
            data = json.load(fh)
        return data if isinstance(data, dict) else {}
    except (OSError, ValueError):
        return {}


def _save_config(patch: dict) -> None:
    try:
        data = _load_config()
        data.update(patch)
        data["version"] = 1
        path = _config_path()
        with open(path, "w", encoding="utf-8") as fh:
            json.dump(data, fh, ensure_ascii=False, indent=1)
    except Exception:
        pass


# ---------------------------------------------------------------------------
# 可写性 / 候选项
# ---------------------------------------------------------------------------
def _has_excel(path: str) -> bool:
    try:
        return any(f.lower().endswith((".xlsx", ".xlsm", ".xls"))
                   and not f.startswith("~$") for f in os.listdir(path))
    except OSError:
        return False


def _writable(path: str) -> bool:
    """能不能真的在这个目录里建文件。

    只判断 os.access 不够：Windows 上"受控文件夹访问"（Defender）会允许列目录、
    但拒绝创建文件，必须实际写一个探针文件才知道。
    """
    try:
        os.makedirs(path, exist_ok=True)
        probe = os.path.join(path, ".gmr-write-test")
        with open(probe, "w", encoding="utf-8") as fh:
            fh.write("ok")
        os.remove(probe)
        return True
    except OSError:
        return False


def _candidates() -> list:
    """自动探测时的候选目录，按优先级排列。"""
    base = _base_dir()
    local = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    return [
        os.path.join(base, "data"),
        base,
        os.path.join(_exe_dir(), "data"),     # 便携版：跟着程序走，看得见
        os.path.join(local, "GMR", "data"),   # 最后退路：一定属于当前用户
    ]


def _pick_data_dir():
    """自动探测：返回 (数据目录, 说明列表)。"""
    notes = []
    cands = _candidates()
    for cand in cands:
        if os.path.isdir(cand) and _has_excel(cand):
            if _writable(cand):
                return cand, notes
            notes.append(f"{cand} 里有数据但不可写（可能被安全软件限制）")
    for cand in cands:
        if _writable(cand):
            if cand != cands[0]:
                notes.append(f"默认目录 {cands[0]} 不可用，已改用 {cand}")
            return cand, notes
    return cands[0], notes


# ---------------------------------------------------------------------------
# 让用户选目录
# ---------------------------------------------------------------------------
def _ask_directory(default: str) -> str:
    """弹原生文件夹选择框；没有图形界面就退回控制台输入。

    返回用户选的路径；取消返回 ""。
    """
    default = default or os.path.expanduser("~")
    try:
        import tkinter as tk
        from tkinter import filedialog
        root = tk.Tk()
        root.withdraw()
        try:
            root.attributes("-topmost", True)
        except Exception:
            pass
        chosen = filedialog.askdirectory(
            title="选择 GMR 数据保存目录（Excel 与计算结果都放这里）",
            initialdir=default if os.path.isdir(default) else os.path.expanduser("~"),
            mustexist=False)
        root.destroy()
        return (chosen or "").strip()
    except Exception as exc:                      # 没有 tk / 无桌面环境
        _log(f"directory dialog unavailable: {type(exc).__name__}: {exc}")

    try:
        print("")
        print("请选择 GMR 数据保存目录；直接回车则使用：" + default)
        print("（可以把文件夹拖进这个窗口，或直接粘贴路径）")
        raw = input("> ").strip().strip('"').strip("'")
        return raw
    except Exception:
        return ""


def _parse_args(argv):
    """只认 --data / --choose-data-dir，避免依赖 argparse 的退出行为。"""
    out = {"data": "", "choose": False}
    i = 0
    while i < len(argv):
        a = argv[i]
        if a == "--data" and i + 1 < len(argv):
            out["data"] = argv[i + 1]
            i += 2
            continue
        if a.startswith("--data="):
            out["data"] = a.split("=", 1)[1]
        elif a in ("--choose-data-dir", "--choose"):
            out["choose"] = True
        i += 1
    return out


def _resolve_data_dir(args):
    """按优先级决定数据目录，返回 (目录, 来源说明, 提示列表)。"""
    if args.get("data"):
        return os.path.abspath(args["data"]), "命令行 --data", []
    env = os.environ.get("GMR_DATA_DIR")
    if env:
        return os.path.abspath(env), "环境变量 GMR_DATA_DIR", []

    cfg = _load_config()
    saved = (cfg.get("data_dir") or "").strip()
    if saved and not args.get("choose") and _writable(saved):
        return saved, "上次选择的目录", []

    # 需要用户选择
    if saved and _writable(os.path.dirname(saved) or saved):
        default = saved
    else:
        default, _notes = _pick_data_dir()
    chosen = _ask_directory(default)
    if chosen:
        path = os.path.abspath(os.path.expanduser(chosen))
        if _writable(path):
            _save_config({"data_dir": path})
            return path, "刚刚选择的目录", []
        notes = [f"选择的目录不可写：{path}，已自动换一个"]
    else:
        notes = ["未选择目录，已自动挑一个可写位置（下次启动仍会询问；"
                 "可用『选择数据目录.bat』重新指定）"]

    data, auto_notes = _pick_data_dir()
    notes.extend(auto_notes)
    if _writable(data):
        _save_config({"data_dir": data})
    return data, "自动选择", notes


# ---------------------------------------------------------------------------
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


def main(argv=None) -> None:
    args = _parse_args(list(sys.argv[1:] if argv is None else argv))
    _log(f"start frozen={getattr(sys, 'frozen', False)} exe={sys.executable} "
         f"cwd={os.getcwd()} argv={args}")

    data, source, notes = _resolve_data_dir(args)
    _log(f"data_dir={data} source={source}")
    for n in notes:
        print(f"! {n}")
        _log("WARN " + n)

    if not _writable(data):
        tried = "\n".join(f"  - {c}" for c in _candidates())
        _fail("找不到可写的数据目录。试过这些位置：\n" + tried
              + "\n\n请设置环境变量 GMR_DATA_DIR，或重新运行并在弹窗里选一个可写目录，例如：\n"
                r'  set GMR_DATA_DIR=D:\GMR\data')

    print(f"数据目录：{data}（{source}）")
    if not _has_excel(data):
        print("提示：还没有数据。浏览器里会把 5 份 Excel 拖进来，或点「用示例数据试用」。")
    print("想换目录：关掉本窗口，双击「选择数据目录.bat」。")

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
