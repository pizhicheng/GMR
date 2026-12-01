"""口径常量 —— 与 config/rules.yaml 同源。

为什么还要一份 Python 常量：
    打包后的 exe / .app 里不一定带 PyYAML，而"人工维护组"直接决定哪些行不被覆盖，
    读不到配置时必须有一个安全、可审计的默认值，而不是让程序崩掉或静默不生效。

读取顺序：
    1. 环境变量 GMR_RULES 指向的 yaml；
    2. config/rules.yaml（相对包目录的上级）；
    3. 内置默认值。
能装上 PyYAML 时会真正解析 yaml；装不上就用下面的内置值（与 yaml 内容一致）。
"""
from __future__ import annotations

import os
from typing import Dict, List, Optional, Tuple

__all__ = ["MANUAL_GROUPS", "load_manual_groups", "RULES_PATH", "WINDOW_MODE"]

# (P/N, PH-12NC) —— 越南工厂两组，整组四个数人工维护，程序不覆盖
_MANUAL_DEFAULT: List[Tuple[str, str]] = [
    ("OB-40962400-06", "442296444861"),      # IP20美规20WUL+CUL 越南
    ("YYDF-000000-000A17", "442296664301"),  # ZOYO 控制器 越南
]

WINDOW_MODE = "rolling"          # 窗口按当前周滚动


def _candidate_paths() -> List[str]:
    here = os.path.dirname(os.path.abspath(__file__))
    out = []
    env = os.environ.get("GMR_RULES")
    if env:
        out.append(env)
    out.append(os.path.join(os.path.dirname(here), "config", "rules.yaml"))
    out.append(os.path.join(here, "..", "..", "config", "rules.yaml"))
    return [os.path.normpath(p) for p in out]


RULES_PATH: Optional[str] = None


def load_manual_groups(path: Optional[str] = None) -> List[Tuple[str, str]]:
    """读 yaml 里的 manual_groups；失败则回落到内置值。"""
    global RULES_PATH
    paths = [path] if path else _candidate_paths()
    for p in paths:
        if not p or not os.path.exists(p):
            continue
        try:
            import yaml   # type: ignore
        except Exception:
            return list(_MANUAL_DEFAULT)
        try:
            with open(p, "r", encoding="utf-8") as fh:
                data = yaml.safe_load(fh) or {}
            groups = []
            for g in data.get("manual_groups") or []:
                m = (g or {}).get("match") or {}
                if m.get("pn") and m.get("ph_12nc"):
                    groups.append((str(m["pn"]), str(m["ph_12nc"])))
            if groups:
                RULES_PATH = p
                return groups
        except Exception:
            continue
    return list(_MANUAL_DEFAULT)


MANUAL_GROUPS: List[Tuple[str, str]] = load_manual_groups()


def manual_keys() -> frozenset:
    return frozenset(MANUAL_GROUPS)
