"""配置持久化 —— 记住用户选的数据目录、端口等。

位置按优先级：%LOCALAPPDATA%\\GMR\\config.json → 程序旁边 → 当前目录。

**读取时会把所有候选路径都找一遍**，而不是先探测"哪里可写"再决定：
打包后的进程在某些机器上会莫名其妙写不进 %LOCALAPPDATA%（探针失败），
如果按"可写→确定路径"的逻辑，就会读不到明明存在的配置，表现成
"每次启动都让我重选目录"。写的时候则逐个位置尝试，能写成功就用那个。
"""
from __future__ import annotations

import json
import os
import sys

__all__ = ["config_path", "candidate_paths", "load", "save", "writable",
           "writable_detail", "get_data_dir", "set_data_dir", "get_port",
           "CONFIG_NAME"]

CONFIG_NAME = "config.json"


def _exe_dir() -> str:
    return os.path.dirname(os.path.abspath(sys.executable))


def _candidate_dirs() -> list:
    local = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    roaming = os.environ.get("APPDATA") or ""
    dirs = [os.path.join(local, "GMR")]
    if roaming:
        dirs.append(os.path.join(roaming, "GMR"))
    dirs.extend([_exe_dir(), os.getcwd()])
    return dirs


def candidate_paths() -> list:
    out = []
    for d in _candidate_dirs():
        p = os.path.join(d, CONFIG_NAME)
        if p not in out:
            out.append(p)
    return out


def writable_detail(path: str) -> tuple:
    """返回 (是否可写, 失败原因)。失败原因直接给用户看，别只说"不可写"。"""
    try:
        os.makedirs(path, exist_ok=True)
    except OSError as exc:
        return False, f"建目录失败：{exc.strerror or exc}"
    probe = os.path.join(path, ".gmr-write-test")
    try:
        with open(probe, "w", encoding="utf-8") as fh:
            fh.write("ok")
    except OSError as exc:
        return False, f"写文件被拒绝：{exc.strerror or exc}"
    try:
        os.remove(probe)
    except OSError:
        pass
    return True, ""


def writable(path: str) -> bool:
    """真的写一个探针文件：受控文件夹访问下 os.access 会误判。"""
    return writable_detail(path)[0]


def _read(path: str) -> dict:
    for enc in ("utf-8-sig", "utf-8", "gbk"):
        try:
            with open(path, "r", encoding=enc) as fh:
                data = json.load(fh)
            return data if isinstance(data, dict) else {}
        except UnicodeDecodeError:
            continue
        except (OSError, ValueError):
            return {}
    return {}


def config_path() -> str:
    """当前生效的配置文件：已存在的优先，其次第一个可写位置。"""
    for p in candidate_paths():
        if os.path.exists(p):
            return p
    for p in candidate_paths():
        if writable(os.path.dirname(p)):
            return p
    return candidate_paths()[0]


def load() -> dict:
    """找遍所有候选位置，返回第一个能读出来的配置。"""
    existing = [p for p in candidate_paths() if os.path.exists(p)]
    for p in existing:
        data = _read(p)
        if data:
            return data
    return {}


def save(patch: dict) -> str:
    """合并写入配置；逐个位置尝试，返回真正写成功的路径（失败返回 ""）。"""
    data = load()
    data.update(patch or {})
    data["version"] = 1
    body = json.dumps(data, ensure_ascii=False, indent=1)
    for path in candidate_paths():
        try:
            os.makedirs(os.path.dirname(path), exist_ok=True)
            tmp = path + ".tmp"
            with open(tmp, "w", encoding="utf-8") as fh:
                fh.write(body)
            os.replace(tmp, path)
            return path
        except OSError:
            continue
    return ""


def get_data_dir() -> str:
    return str(load().get("data_dir") or "")


def set_data_dir(path: str) -> bool:
    return bool(save({"data_dir": os.path.abspath(path)}))


def get_port() -> int:
    try:
        port = int(load().get("port") or 0)
    except (TypeError, ValueError):
        port = 0
    return port if 1 <= port <= 65535 else 0
