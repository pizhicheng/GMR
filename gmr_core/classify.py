"""电源规格归类覆盖检查 —— 把"算不进去的需求"单独列成清单。

产品设计说明书 §3.6 / F1 的硬性要求：
    * 12NC → 电源规格 的映射以 GMR 表 F 列（Including product 12NC）为主规则；
    * 映射不到的 12NC **一律进"归类异常清单"，不计入需求也不静默丢弃**；
    * 客户答复 Q5 进一步确认："直接进异常清单，等人处理"，不做自动兜底。

本期实现的是"覆盖检查"：
    1. 物料 ↔ 12NC 的反向索引（一个 12NC 可能挂多个物料，需提示）；
    2. FCST / 833 里出现了、但没有任何物料认领的 12NC → 异常清单；
    3. 物料认领了 12NC，但 FCST 里根本没有这个 12NC → 提示（映射可能过期）。
"""
from __future__ import annotations

from dataclasses import dataclass
from typing import Dict, Iterable, List, Set

from .ingest import FcstBook, Material, OrderLine
from .problems import Problem

__all__ = ["Unmatched", "coverage_index", "audit_coverage"]


@dataclass
class Unmatched:
    source: str          # "客户预测" / "833 订单表"
    code: str            # 12NC
    desc: str = ""
    rows: int = 0
    qty: float = 0.0
    weeks: int = 0

    def as_dict(self) -> dict:
        return {"source": self.source, "code": self.code, "desc": self.desc,
                "rows": self.rows, "qty": self.qty, "weeks": self.weeks}


def coverage_index(materials: Iterable[Material]) -> Dict[str, List[str]]:
    """{12NC: [物料主键, ...]}"""
    idx: Dict[str, List[str]] = {}
    for m in materials:
        for nc in m.id12ncs:
            idx.setdefault(nc, []).append(m.key)
    return idx


def _problems_for(materials: Iterable[Material]) -> List[Problem]:
    """同一 12NC 被多个**同类**物料认领才提示。

    跨品类共用是正常的 BOM 结构：一个成品 12NC 同时需要电源、连接器、卡扣，
    它们都会在各自物料的 F 列里出现。旧实现按"任意两个物料"告警，真实数据
    一次刷出 40 条假警报，反而把真问题淹了。
    """
    by_nc: Dict[str, List[Material]] = {}
    for m in materials:
        for nc in m.id12ncs:
            by_nc.setdefault(nc, []).append(m)
    out: List[Problem] = []
    for nc, ms in by_nc.items():
        same_type: Dict[str, List[str]] = {}
        for m in ms:
            same_type.setdefault(m.mtype or "-", []).append(m.key)
        for mtype, keys in same_type.items():
            if len(keys) > 1:
                out.append(Problem(
                    "warn", "GMR 表",
                    f"12NC {nc} 同时挂在 {len(keys)} 个{mtype}物料上：{', '.join(keys[:4])}",
                    column="覆盖的 12NC",
                    hint="同类物料共用同一 12NC 时需求会被算两次；"
                         "确认不是 F 列重复粘贴（不同品类共用是正常的 BOM 结构）"))
    return out


def audit_coverage(materials: List[Material], fcst: FcstBook,
                   orders: List[OrderLine]) -> tuple[List[Unmatched], List[Problem]]:
    """返回 (归类异常清单, 相关提示)。"""
    idx = coverage_index(materials)
    problems = _problems_for(materials)

    # --- 客户预测侧：有需求但没人认领 ---
    unknown_fcst: Dict[str, Unmatched] = {}
    for nc, kfs in fcst.data.items():
        if nc in idx:
            continue
        series = kfs.get("Vendor Intake Plan - Unconstr - Snapshot") or {}
        qty = sum(series.values())
        weeks = len([w for w, v in series.items() if v])
        if not qty:
            continue
        unknown_fcst[nc] = Unmatched("客户预测", nc,
                                     fcst.desc.get(nc, ""), 1, float(qty), weeks)
    # --- 833 侧：有订单但没人认领 ---
    unknown_orders: Dict[str, Unmatched] = {}
    for o in orders:
        if o.id12nc in idx or not o.id12nc:
            continue
        u = unknown_orders.setdefault(o.id12nc,
                                      Unmatched("833 订单表", o.id12nc, "", 0, 0.0, 0))
        u.rows += 1
        u.qty += o.qty
        if o.req_week:
            u.weeks += 1

    unmatched = sorted(list(unknown_fcst.values()) + list(unknown_orders.values()),
                       key=lambda u: (-u.qty, u.code))
    for u in unmatched[:20]:
        problems.append(Problem(
            "warn", u.source,
            f"12NC {u.code} 没有任何物料认领（{u.qty:g} 件，{u.rows} 行），未计入需求",
            hint="把该 12NC 补到 GMR 表 F 列对应物料里；客户答复：映射不到的进异常清单人工处理"))
    if len(unmatched) > 20:
        problems.append(Problem(
            "warn", "归类检查", f"另有 {len(unmatched) - 20} 个未认领 12NC 未逐条列出",
            hint="见界面『归类异常』页签"))

    # --- 反向：物料认领了 12NC，但 FCST 里没有 ---
    covered_nc: Set[str] = set(fcst.data)
    stale = [m for m in materials if m.id12ncs and not (set(m.id12ncs) & covered_nc)]
    if stale and fcst.data:
        problems.append(Problem(
            "info", "GMR 表",
            f"{len(stale)} 个物料覆盖的 12NC 在本周 FCST 里都不存在"
            f"（如 {stale[0].pn or stale[0].ph_12nc}）",
            hint="可能是 12NC 映射过期，或该物料本周确实无预测；不影响已算出的其他物料"))
    return unmatched, problems
