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
from dataclasses import dataclass, field
from typing import List, Optional, Tuple

__all__ = [
    "MANUAL_GROUPS", "MANUAL_RULES", "ManualRule", "CONTROLLER_GROUPS",
    "ControllerGroup", "match_manual_rule", "spec_key",
    "load_manual_groups", "load_rules", "RULES_PATH", "WINDOW_MODE",
]


@dataclass(frozen=True)
class ManualRule:
    """一条人工维护规则。

    mode:
      full        —— 整组不计算（旧行为）
      intake_only —— Intake 自动，Order/Supply/Stock 手工保留，程序不覆盖
    """
    pn: str = ""
    ph_12nc: str = ""
    description_contains: str = ""
    intake_from_12nc: str = ""
    mode: str = "full"

    def matches(self, pn: str, ph_12nc: str = "", spec: str = "") -> bool:
        if self.pn and str(pn or "").upper() != self.pn.upper():
            return False
        if self.ph_12nc and str(ph_12nc or "") != self.ph_12nc:
            return False
        if self.description_contains:
            needle = self.description_contains.lower()
            hay = str(spec or "").lower()
            if needle not in hay and ("越南" in needle or "vietnam" in needle):
                if "越南" not in hay and "vietnam" not in hay:
                    return False
            elif needle not in hay:
                return False
        return True


@dataclass(frozen=True)
class ControllerGroup:
    """控制器行：把若干电源规格的 Intake/Order 汇总到同一个控制器物料。"""
    pn: str
    production: str = ""          # domestic / vietnam / 空表示不限
    specs: Tuple[str, ...] = field(default_factory=tuple)
    intake_from_12nc: str = ""


# (P/N, PH-12NC, Description 关键字, Intake 12NC, mode)
_MANUAL_DEFAULT: List[ManualRule] = [
    ManualRule("OB-40962400-06", "442296444861", "Vietnam", "929004610401", "intake_only"),
    ManualRule("YYDF-000000-000A17", "442296664301", "Vietnam", "929004610401", "intake_only"),
]

_CONTROLLER_DEFAULT: List[ControllerGroup] = [
    ControllerGroup(
        "YYDF-000000-000A17", "domestic",
        (
            "IP20JP 20WUL+CUL", "IP20欧规20WCE", "IP20英规20W UKCA",
            "IP20欧规60WCE", "IP20英规60WUKCA", "IP20澳规60W SAA",
            "IP20韩国60W",
        ),
    ),
    ControllerGroup(
        "YYDF-000000-000A18", "",
        (
            "IP44欧规30WCE", "IP44英规30WUKCA", "IP44澳规30W SAA",
            "IP44瑞士接头30W瑞士认证", "IP44美规30WUL+CUL",
        ),
    ),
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
MANUAL_RULES: List[ManualRule] = list(_MANUAL_DEFAULT)
CONTROLLER_GROUPS: List[ControllerGroup] = list(_CONTROLLER_DEFAULT)


def spec_key(value: str) -> str:
    """规格名归一：忽略大小写、空格与常见标点，便于配置/Description 精确匹配。"""
    s = str(value or "").upper()
    for ch in (" ", "\u3000", "-", "_", "/", "，", ",", "（", "）", "(", ")"):
        s = s.replace(ch, "")
    return s


def _load_yaml_dict(path: str) -> Optional[dict]:
    try:
        import yaml   # type: ignore
    except Exception:
        return None
    try:
        with open(path, "r", encoding="utf-8") as fh:
            data = yaml.safe_load(fh) or {}
        return data if isinstance(data, dict) else None
    except Exception:
        return None


def load_rules(path: Optional[str] = None) -> None:
    """读取 yaml 中的人工组与控制器规格组；失败则保留内置默认值。"""
    global RULES_PATH, MANUAL_RULES, CONTROLLER_GROUPS
    paths = [path] if path else _candidate_paths()
    for p in paths:
        if not p or not os.path.exists(p):
            continue
        data = _load_yaml_dict(p)
        if data is None:
            continue

        manual: List[ManualRule] = []
        for g in data.get("manual_groups") or []:
            g = g or {}
            m = g.get("match") or {}
            pn = str(m.get("pn") or "")
            ph = str(m.get("ph_12nc") or "")
            desc = str(m.get("desc_contains") or m.get("description_contains") or "")
            intake = str(g.get("intake_from_12nc") or "")
            mode = str(g.get("mode") or ("intake_only" if intake else "full"))
            if pn or ph or desc:
                manual.append(ManualRule(pn, ph, desc, intake, mode))
        if manual:
            MANUAL_RULES = manual
            RULES_PATH = p

        groups: List[ControllerGroup] = []
        for g in data.get("controller_groups") or []:
            g = g or {}
            pn = str(g.get("pn") or "")
            if not pn:
                continue
            groups.append(ControllerGroup(
                pn=pn,
                production=str(g.get("production") or ""),
                specs=tuple(str(x) for x in (g.get("specs") or [])),
                intake_from_12nc=str(g.get("intake_from_12nc") or ""),
            ))
        if groups:
            CONTROLLER_GROUPS = groups
            RULES_PATH = p
        if manual or groups:
            return


def load_manual_groups(path: Optional[str] = None) -> List[Tuple[str, str]]:
    """兼容旧接口：返回 (P/N, PH-12NC) 列表。"""
    load_rules(path)
    return [(r.pn, r.ph_12nc) for r in MANUAL_RULES if r.pn and r.ph_12nc]


def match_manual_rule(pn: str, ph_12nc: str = "", spec: str = "") -> Optional[ManualRule]:
    for rule in MANUAL_RULES:
        if rule.matches(pn, ph_12nc, spec):
            return rule
    return None


load_rules()
MANUAL_GROUPS: List[Tuple[str, str]] = [
    (r.pn, r.ph_12nc) for r in MANUAL_RULES if r.pn and r.ph_12nc
]


def manual_keys() -> frozenset:
    return frozenset(MANUAL_GROUPS)
