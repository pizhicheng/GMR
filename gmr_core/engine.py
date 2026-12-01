"""计算引擎 —— 按客户确认的口径算 Order / Intake / Supply / Shortage。

口径来源：config/rules.yaml（2026-12-01 客户书面确认），核心三条：

    1. 全部数量单位 = 件
       Order(件)[w]  = Σ 833 数量[12NC, w+1] × 换算率[12NC]      ← Order 提前一周
       Intake(件)[w] = Σ FCST 套数[12NC, w] × 换算率[12NC]        ← 不偏移
       Supply(件)[w] = Σ 未交货订单[P/N, 到货周=w]                 ← 不偏移，可人工挪周

    2. Shortage 滚动：
       Shortage[w] = Stock + ΣSupply[≤w] − ΣOrder[≤w] − ΣIntake[≤w]

    3. 窗口：Open PO / Total shortage 从当前周到 FCST 末尾周；
       FO shortage 无窗口（Stock − 当前周及以后的全部 Order）
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Dict, Iterable, List, Optional

from .ingest import (FcstBook, Material, OrderLine, UndeliveredLine,
                     Warning_)
from .ingest import KF_UNCONSTR
from .week import WeekKey

__all__ = ["MaterialPlan", "GmrResult", "compute", "MANUAL_RULE"]

# 人工维护组：整组 stock/order/intake/supply 由业务手工填（越南工厂数据）
# 依据：2026-12-01 客户确认
MANUAL_RULE = {
    ("OB-40962400-06", "442296444861"),   # IP20美规20WUL+CUL，越南生产
    ("YYDF-000000-000A17", "442296664301"),  # ZOYO 控制器（Vietnam）
}


@dataclass
class MaterialPlan:
    material: Material
    order: Dict[WeekKey, float] = field(default_factory=dict)
    intake: Dict[WeekKey, float] = field(default_factory=dict)
    supply: Dict[WeekKey, float] = field(default_factory=dict)
    shortage: Dict[WeekKey, float] = field(default_factory=dict)
    stock: float = 0.0
    fo_shortage: float = 0.0
    open_po: float = 0.0
    total_shortage: float = 0.0
    manual: bool = False
    warnings: List[Warning_] = field(default_factory=list)


@dataclass
class GmrResult:
    weeks: List[WeekKey]
    current_week: WeekKey
    plans: List[MaterialPlan] = field(default_factory=list)
    warnings: List[Warning_] = field(default_factory=list)

    def by_key(self) -> Dict[str, MaterialPlan]:
        return {p.material.key: p for p in self.plans}


def _usage_of(m: Material, fcst: FcstBook) -> Dict[str, float]:
    """每个 12NC 的换算率：优先 FCST 的 Base UOM to PCE，回落物料 Total Usage。"""
    out = {}
    for nc in m.id12ncs:
        out[nc] = float(fcst.usage.get(nc, m.usage or 1.0))
    return out


def _is_manual(m: Material) -> bool:
    if (m.pn, m.ph_12nc) in MANUAL_RULE:
        return True
    if "vietnam" in m.spec.lower():
        return True
    return False


def compute(
    materials: Iterable[Material],
    fcst: FcstBook,
    orders: Iterable[OrderLine],
    undelivered: Iterable[UndeliveredLine],
    stock: Dict[str, float],
    weeks: List[WeekKey],
    current_week: Optional[WeekKey] = None,
) -> GmrResult:
    weeks = sorted(weeks)
    current_week = current_week or (weeks[0] if weeks else None)
    if current_week is None:
        raise ValueError("weeks 为空，无法计算")

    # 窗口终点 = FCST 末尾周（客户确认：滚动到预测末尾周）
    forecast_end = fcst.last_week or weeks[-1]

    orders = list(orders)
    undelivered = list(undelivered)

    # Order / Intake 按 12NC 预聚合，避免对每个物料重复扫描
    order_by_nc: Dict[str, Dict[WeekKey, float]] = {}
    for o in orders:
        if o.req_week is None:
            continue
        w = o.req_week.shift(-1)          # 提前一周
        if w not in weeks:
            continue
        d = order_by_nc.setdefault(o.id12nc, {})
        d[w] = d.get(w, 0.0) + o.qty

    intake_by_nc: Dict[str, Dict[WeekKey, float]] = {}
    for nc, kfs in fcst.data.items():
        s = kfs.get(KF_UNCONSTR) or {}
        if s:
            intake_by_nc[nc] = {w: v for w, v in s.items() if w in weeks}

    supply_by_pn: Dict[str, Dict[WeekKey, float]] = {}
    for u in undelivered:
        if u.eta_week is None or u.eta_week not in weeks:
            continue
        d = supply_by_pn.setdefault(u.pn, {})
        d[u.eta_week] = d.get(u.eta_week, 0.0) + u.qty

    result = GmrResult(weeks=weeks, current_week=current_week,
                       warnings=list(fcst.warnings))

    for m in materials:
        plan = MaterialPlan(material=m, manual=_is_manual(m))
        conv = _usage_of(m, fcst)

        # --- Intake：FCST 套数 × 换算率 ---
        for nc in m.id12ncs:
            rate = conv[nc]
            for w, qty in intake_by_nc.get(nc, {}).items():
                plan.intake[w] = plan.intake.get(w, 0.0) + qty * rate

        # --- Order：833 数量 × 换算率，提前一周 ---
        for nc in m.id12ncs:
            rate = conv[nc]
            for w, qty in order_by_nc.get(nc, {}).items():
                plan.order[w] = plan.order.get(w, 0.0) + qty * rate

        # --- Supply：未交货订单（已是件）；人工组不自动取 ---
        if not plan.manual:
            for w, qty in supply_by_pn.get(m.pn, {}).items():
                plan.supply[w] = plan.supply.get(w, 0.0) + qty

        # --- Stock ---
        if not plan.manual:
            plan.stock = float(stock.get(m.pn, 0.0))

        # --- 滚动缺口 ---
        run = plan.stock
        for w in weeks:
            run += plan.supply.get(w, 0.0)
            run -= plan.order.get(w, 0.0)
            run -= plan.intake.get(w, 0.0)
            plan.shortage[w] = run

        # --- 三个汇总指标 ---
        window = [w for w in weeks if current_week <= w <= forecast_end]
        plan.fo_shortage = plan.stock - sum(
            q for w, q in plan.order.items() if w >= current_week)
        plan.open_po = sum(plan.supply.get(w, 0.0) for w in window)
        plan.total_shortage = (plan.stock + plan.open_po) - sum(
            plan.order.get(w, 0.0) + plan.intake.get(w, 0.0) for w in window)

        result.plans.append(plan)

    return result
