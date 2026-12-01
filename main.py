# -*- coding: utf-8 -*-
"""打包入口：启动本地服务并打开浏览器。

数据目录的选择（按优先级）：
    1. 命令行 --data <目录>
    2. 环境变量 GMR_DATA_DIR
    3. **上次选择**（%LOCALAPPDATA%\\GMR\\config.json）
    4. 首次运行 / 旧目录不可用 → 弹窗让用户选（无图形界面退回控制台）
    5. 用户取消 → 本次自动挑一个可写目录，但不记住

端口：默认 8765（固定），可用 --port / GMR_PORT / config.json 覆盖；
被占用时由 server.serve 弹窗询问"关闭旧服务 / 换端口 / 停止启动"。
"""
from __future__ import annotations

import os
import sys
import time
import traceback

from gmr_core import appconfig, version_line, winui

LOG_NAME = "gmr-startup.log"
DEFAULT_PORT = 8765


# ---------------------------------------------------------------------------
# 日志
# ---------------------------------------------------------------------------
def _log_candidates() -> list:
    out = []
    try:
        out.append(os.path.join(_base_dir(), LOG_NAME))
    except Exception:
        pass
    local = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    out.append(os.path.join(local, "GMR", LOG_NAME))
    out.append(os.path.join(_exe_dir(), LOG_NAME))
    out.append(os.path.join(os.getcwd(), LOG_NAME))
    return out


def _log_path() -> str:
    return _log_candidates()[0]


def _log(msg: str) -> None:
    """写入日志：逐个位置尝试，任何一处能写就成（打包后环境差异很大）。"""
    line = f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] {msg}\n"
    for path in _log_candidates():
        try:
            os.makedirs(os.path.dirname(path), exist_ok=True)
            with open(path, "a", encoding="utf-8") as fh:
                fh.write(line)
            return
        except OSError:
            continue
        except Exception:
            return


# ---------------------------------------------------------------------------
# 路径 / 配置（配置实现在 gmr_core.appconfig，服务端改目录时也用它）
# ---------------------------------------------------------------------------
def _base_dir() -> str:
    if getattr(sys, "frozen", False):
        return os.path.join(os.path.expanduser("~"), "Documents", "GMR")
    return os.path.dirname(os.path.abspath(__file__))


def _exe_dir() -> str:
    return os.path.dirname(os.path.abspath(sys.executable))


def _config_path() -> str:
    return appconfig.config_path()


def _load_config() -> dict:
    return appconfig.load()


def _save_config(patch: dict) -> bool:
    return bool(appconfig.save(patch))


def _writable(path: str) -> bool:
    return appconfig.writable(path)


def _writable_detail(path: str):
    """(是否可写, 原因)；原因会直接显示给用户。"""
    return appconfig.writable_detail(path)


def _has_excel(path: str) -> bool:
    try:
        return any(f.lower().endswith((".xlsx", ".xlsm", ".xls"))
                   and not f.startswith("~$") for f in os.listdir(path))
    except OSError:
        return False


def _candidates() -> list:
    base = _base_dir()
    local = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    return [
        os.path.join(base, "data"),
        base,
        os.path.join(_exe_dir(), "data"),
        os.path.join(local, "GMR", "data"),
    ]


def _pick_data_dir():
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
    """弹原生选择框；返回路径，取消返回 ""。"""
    print("")
    print("=" * 60)
    print("请选择 GMR 数据保存目录（存放 Excel 与计算结果）")
    print("在弹出的窗口里选一个能写的文件夹；没有弹窗就在这里输入路径")
    print("=" * 60)
    try:
        return winui.ask_directory(default, console=False)
    except Exception as exc:
        _log(f"directory dialog unavailable: {type(exc).__name__}: {exc}")
        print(f"（没能弹窗：{exc}）")
    try:
        print("")
        print("请输入数据目录（直接回车则使用默认：" + str(default) + "）")
        raw = input("> ").strip().strip('"').strip("'")
        return raw
    except Exception:
        return ""


def _parse_args(argv):
    out = {"data": "", "choose": False, "port": 0}
    i = 0
    while i < len(argv):
        a = argv[i]
        if a in ("--data", "--port") and i + 1 < len(argv):
            key = a[2:]
            out[key] = argv[i + 1]
            i += 2
            continue
        if a.startswith("--data="):
            out["data"] = a.split("=", 1)[1]
        elif a.startswith("--port="):
            out["port"] = a.split("=", 1)[1]
        elif a in ("--choose-data-dir", "--choose"):
            out["choose"] = True
        i += 1
    try:
        out["port"] = int(str(out.get("port") or 0) or 0)
    except (TypeError, ValueError):
        out["port"] = 0
    return out


def _resolve_data_dir(args):
    """按优先级决定数据目录，返回 (目录, 来源说明, 提示列表)。"""
    if args.get("data"):
        return os.path.abspath(args["data"]), "命令行 --data", []
    env = os.environ.get("GMR_DATA_DIR")
    if env:
        return os.path.abspath(env), "环境变量 GMR_DATA_DIR", []

    cfg = _load_config()
    saved = os.path.abspath(os.path.expanduser(
        str(cfg.get("data_dir") or "").strip())) if cfg.get("data_dir") else ""
    if saved and not args.get("choose") and _writable(saved):
        return saved, "上次选择的目录（已记住）", []
    if saved and not args.get("choose"):
        _log(f"saved dir not writable: {saved}")
        print(f"[启动] 记住的目录不可写：{saved}")

    # 需要用户选择
    default = saved if saved else _pick_data_dir()[0]
    print(f"[启动] 需要选择目录（默认：{default}）")
    chosen = _ask_directory(default)
    if chosen:
        path = os.path.abspath(os.path.expanduser(chosen))
        ok_write, why = _writable_detail(path)
        if ok_write:
            ok = _save_config({"data_dir": path})
            if ok:
                return path, f"刚刚选择并已记住（{_config_path()}）", []
            return path, "刚刚选择的目录", [
                "⚠ 这次已生效，但记不住（配置写不进去）。下次启动可用 --data 指定。"]

        notes = [f"选择的目录不可写：{path}（{why or '未知原因'}）。"
                 "如果是安全软件拦了 GMR.exe 的写入，把它加入白名单就能用这个目录。"]
    else:
        notes = ["未选择目录，本次自动挑一个可写位置。"]

    # 选择失败 / 取消：自动挑一个，并且**记住它**。
    # 不记住的话，用户每次启动都会被问一遍——这才是真正让人烦的地方。
    data, auto_notes = _pick_data_dir()
    notes.extend(auto_notes)
    if _writable(data) and _save_config({"data_dir": data}):
        notes.append(f"已自动使用并记住：{data}"
                     "（要更换请点页面里的『更换目录』，或双击『选择数据目录.bat』）")
        return data, "自动选择（已记住）", notes
    return data, "自动选择（未记住）", notes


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


def _resolve_port(cli_port: int) -> int:
    """命令行 > 环境变量 > config.json > 默认 8765。"""
    for value in (cli_port, os.environ.get("GMR_PORT"), _load_config().get("port")):
        try:
            port = int(value or 0)
        except (TypeError, ValueError):
            continue
        if 1 <= port <= 65535:
            return port
    return DEFAULT_PORT


def main(argv=None) -> None:
    # 重定向到文件时 Python 默认块缓冲，出问题时看不到任何输出；
    # 改成行缓冲，双击/重定向都能立刻看到进展。
    try:
        sys.stdout.reconfigure(line_buffering=True)
        sys.stderr.reconfigure(line_buffering=True)
    except Exception:
        pass

    args = _parse_args(list(sys.argv[1:] if argv is None else argv))
    _log(f"start {version_line()} frozen={getattr(sys, 'frozen', False)} "
         f"exe={sys.executable} cwd={os.getcwd()} argv={args} "
         f"localappdata={os.environ.get('LOCALAPPDATA')}")
    print("=" * 60)
    print(f"GMR 供需管理工具 {version_line()}")
    print("=" * 60)

    cfg_path = _config_path()
    cfg = _load_config()
    _log(f"config={cfg_path} exists={os.path.exists(cfg_path)} data_dir={cfg.get('data_dir')!r}")
    print(f"[启动] 配置文件：{cfg_path}"
          f"（{'存在' if os.path.exists(cfg_path) else '不存在'}）")
    if cfg.get("data_dir"):
        print(f"[启动] 记住的数据目录：{cfg['data_dir']}")
    print(f"[启动] 日志文件：{_log_path()}")

    data, source, notes = _resolve_data_dir(args)
    _log(f"data_dir={data} source={source} config={cfg_path}")
    for n in notes:
        print(f"! {n}")
        _log("WARN " + n)

    ok_data, why_data = _writable_detail(data)
    print(f"数据目录：{data}（{source}）\n")
    if not ok_data:
        tried = "\n".join(f"  - {c}" for c in _candidates())
        _fail(f"数据目录不可写：{data}\n原因：{why_data or '未知'}\n"
              f"（当前用户：{os.environ.get('USERNAME')}）\n\n"
              "自动尝试过的位置：\n" + tried
              + "\n\n请设置环境变量 GMR_DATA_DIR，或在弹窗里选一个可写目录。")

    port = _resolve_port(args.get("port", 0))
    print(f"数据目录：{data}（{source}）")
    print(f"端口：{port}（浏览器会自动打开 127.0.0.1:{port}）")
    if not _has_excel(data):
        print("提示：还没有数据。浏览器里会把 5 份 Excel 拖进来，或点「用示例数据试用」。")
    print("进入页面后可在『数据与导入』里换数据目录。")

    from gmr_core.server import serve
    try:
        serve(data, port=port,
              open_browser=os.environ.get("GMR_NO_BROWSER") != "1",
              log=_log)
    except SystemExit:
        raise
    except Exception as exc:
        _fail(f"启动失败：{type(exc).__name__}: {exc}\n\n{traceback.format_exc(limit=4)}")


if __name__ == "__main__":
    main()
