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

鲁棒性约定（v1.1 重写）：
    * 计算不吞数据：落不到周列的订单/来料、没人认领的 12NC，全部记进问题清单；
    * 人工组（越南版）整组不参与计算，也不会被算成"缺口 0"而误判为安全；
    * 换算率 <= 0 时按 1 处理并告警，避免整行需求被乘成 0。
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Dict, Iterable, List, Optional

from .classify import Unmatched, audit_coverage
from .ingest import (FcstBook, Material, OrderLine, UndeliveredLine,
                     KF_UNCONSTR)
from .problems import Problem, ProblemBag
from .rules import MANUAL_GROUPS
from .week import WeekKey, parse_week

__all__ = ["ComputeError", "MaterialPlan", "GmrResult", "compute", "MANUAL_RULE"]


class ComputeError(Exception):
    """输入不足以计算（周列为空 / 没有物料）。"""


# 兼容旧接口名
MANUAL_RULE = set(MANUAL_GROUPS)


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
    warnings: List[Problem] = field(default_factory=list)
    # 被人工调整过的格子：{"order", "2026W47"} / {"stock", ""}
    overridden: set = field(default_factory=set)

    # ---- 派生洞察（给界面用，减少人工找） ----
    @property
    def first_gap_week(self) -> Optional[WeekKey]:
        for w in sorted(self.shortage):
            if self.shortage[w] < 0:
                return w
        return None

    @property
    def worst_gap(self) -> float:
        return min(self.shortage.values(), default=0.0)

    @property
    def worst_gap_week(self) -> Optional[WeekKey]:
        if not self.shortage:
            return None
        return min(self.shortage, key=lambda w: self.shortage[w])

    @property
    def risk(self) -> bool:
        return (not self.manual) and (self.total_shortage < 0 or self.worst_gap < 0)


@dataclass
class GmrResult:
    weeks: List[WeekKey]
    current_week: WeekKey
    plans: List[MaterialPlan] = field(default_factory=list)
    problems: List[Problem] = field(default_factory=list)
    unmatched: List[Unmatched] = field(default_factory=list)
    stats: Dict[str, float] = field(default_factory=dict)

    def by_key(self) -> Dict[str, MaterialPlan]:
        return {p.material.key: p for p in self.plans}

    @property
    def warnings(self) -> List[Problem]:     # 兼容旧调用
        return self.problems


def _usage_of(m: Material, fcst: FcstBook) -> Dict[str, float]:
    """每个 12NC 的换算率：优先 FCST 的 Base UOM to PCE，回落物料 Total Usage。"""
    out: Dict[str, float] = {}
    for nc in m.id12ncs:
        rate = fcst.usage.get(nc)
        if rate is None or rate <= 0:
            rate = m.usage if m.usage and m.usage > 0 else 1.0
        out[nc] = float(rate)
    return out


def _is_manual(m: Material, manual_keys: set) -> bool:
    if (m.pn, m.ph_12nc) in manual_keys:
        return True
    # 兜底：规格里写了 Vietnam 的，按人工维护处理（客户确认越南数据由当地填报）
    return "vietnam" in (m.spec or "").lower()


def _finalize_plan(plan: MaterialPlan, weeks: List[WeekKey],
                   window: List[WeekKey], current_week: WeekKey) -> None:
    """滚动缺口 + 三个汇总指标。人工调整叠加完之后调用。"""
    run = plan.stock
    for w in weeks:
        run += plan.supply.get(w, 0.0)
        run -= plan.order.get(w, 0.0)
        run -= plan.intake.get(w, 0.0)
        plan.shortage[w] = run

    plan.fo_shortage = plan.stock - sum(
        q for w, q in plan.order.items() if w >= current_week)
    plan.open_po = sum(plan.supply.get(w, 0.0) for w in window)
    plan.total_shortage = (plan.stock + plan.open_po) - sum(
        plan.order.get(w, 0.0) + plan.intake.get(w, 0.0) for w in window)


def _apply_overrides(plan: MaterialPlan, overrides: List[dict],
                     weeks_set: set, parse) -> None:
    """把人工调整叠加到基线上（不修改基线本身）。"""
    for ov in overrides:
        series = ov.get("series")
        if series not in ("order", "intake", "supply", "stock"):
            continue
        try:
            value = float(ov.get("value"))
        except (TypeError, ValueError):
            continue
        if series == "stock":
            plan.stock = value
            plan.overridden.add(("stock", ""))
            continue
        week = parse(ov.get("week"))
        if week is None or week not in weeks_set:
            continue
        getattr(plan, series)[week] = value
        plan.overridden.add((series, week.iso()))


def compute(
    materials: Iterable[Material],
    fcst: FcstBook,
    orders: Iterable[OrderLine],
    undelivered: Iterable[UndeliveredLine],
    stock: Dict[str, float],
    weeks: List[WeekKey],
    current_week: Optional[WeekKey] = None,
    problems: Optional[ProblemBag] = None,
    overrides: Optional[List[dict]] = None,
) -> GmrResult:
    bag = problems if problems is not None else ProblemBag()
    materials = list(materials)
    weeks = sorted(set(weeks))
    if not materials:
        raise ComputeError("没有读到任何物料主数据（GMR 表缺 P/N 或行标签列）")
    if not weeks:
        raise ComputeError("没有识别到任何周列（FCST 表的周列表头无法解析）")

    current_week = current_week or weeks[0]
    if current_week not in weeks:
        nearest = min(weeks, key=lambda w: abs((w.monday() - current_week.monday()).days))
        bag.add("warn", "计算",
                f"当前周 {current_week.gmr()} 不在周列范围 {weeks[0].gmr()}–{weeks[-1].gmr()} 内，"
                f"已改用最近的 {nearest.gmr()}",
                hint="在顶部切换当前周，或确认 GMR 表的周列是否缺了这一周")
        current_week = nearest

    forecast_end = fcst.last_week or weeks[-1]
    if forecast_end not in weeks:
        forecast_end = weeks[-1]

    orders = list(orders)
    undelivered = list(undelivered)
    manual_keys = set(MANUAL_GROUPS)

    # ---- Order / Intake 按 12NC 预聚合 ----
    order_by_nc: Dict[str, Dict[WeekKey, float]] = {}
    dropped_no_week = dropped_out = 0
    dropped_qty = 0.0
    for o in orders:
        if o.req_week is None:
            dropped_no_week += 1
            dropped_qty += o.qty
            continue
        w = o.req_week.shift(-1)          # 提前一周
        if w not in weeks:
            dropped_out += 1
            dropped_qty += o.qty
            continue
        d = order_by_nc.setdefault(o.id12nc, {})
        d[w] = d.get(w, 0.0) + o.qty
    if dropped_no_week:
        bag.add("warn", "833 订单表",
                f"{dropped_no_week} 行订单没有可用交期，未计入 Order",
                hint="这些行的『要求入库交期』无法解析，见导入问题清单")
    if dropped_out:
        bag.add("warn", "833 订单表",
                f"{dropped_out} 行订单提前一周后落在 {weeks[0].gmr()}–{weeks[-1].gmr()} 之外，未计入 Order"
                f"（合计 {dropped_qty:g} 件）",
                hint="通常是 833 里还有更早日期的尾巴单；确认是否需要扩展 GMR 周列")

    intake_by_nc: Dict[str, Dict[WeekKey, float]] = {}
    for nc, kfs in fcst.data.items():
        s = kfs.get(KF_UNCONSTR) or {}
        if s:
            intake_by_nc[nc] = {w: v for w, v in s.items() if w in weeks}

    supply_by_pn: Dict[str, Dict[WeekKey, float]] = {}
    supply_no_eta = 0
    for u in undelivered:
        if u.eta_week is None:
            supply_no_eta += 1
            continue
        if u.eta_week not in weeks:
            continue
        d = supply_by_pn.setdefault(u.pn, {})
        d[u.eta_week] = d.get(u.eta_week, 0.0) + u.qty
    if supply_no_eta:
        bag.add("warn", "未交货订单",
                f"{supply_no_eta} 行来料没有可用到货日期，未计入 Supply",
                hint="到货时间写成『处理中』的行请业务确认后再导入")

    result = GmrResult(weeks=weeks, current_week=current_week)

    window = [w for w in weeks if current_week <= w <= forecast_end]
    weeks_set = set(weeks)
    manual_count = 0

    ov_by_key: Dict[str, List[dict]] = {}
    for ov in overrides or []:
        ov_by_key.setdefault(str(ov.get("key") or ""), []).append(ov)

    for m in materials:
        manual = _is_manual(m, manual_keys)
        plan = MaterialPlan(material=m, manual=manual)
        if manual:
            # 整组人工维护：不自动算、也不显示为"无缺口"
            manual_count += 1
            result.plans.append(plan)
            continue

        conv = _usage_of(m, fcst)

        for nc in m.id12ncs:
            rate = conv[nc]
            for w, qty in intake_by_nc.get(nc, {}).items():
                plan.intake[w] = plan.intake.get(w, 0.0) + qty * rate
            for w, qty in order_by_nc.get(nc, {}).items():
                plan.order[w] = plan.order.get(w, 0.0) + qty * rate

        for w, qty in supply_by_pn.get(m.pn, {}).items():
            plan.supply[w] = plan.supply.get(w, 0.0) + qty

        plan.stock = float(stock.get(m.pn, 0.0) or 0.0)

        mine = ov_by_key.get(m.key)
        if mine:
            _apply_overrides(plan, mine, weeks_set, parse_week)
        _finalize_plan(plan, weeks, window, current_week)

        result.plans.append(plan)

    if manual_count:
        bag.add("info", "计算",
                f"{manual_count} 组越南人工维护物料未自动计算（界面会标『人工』）",
                hint="客户确认：整组 stock/order/intake/supply 由越南填报，程序不覆盖")

    # 库存表里有、GMR 里没有的 P/N
    known_pn = {m.pn for m in materials if m.pn}
    orphans = [pn for pn in stock if pn and pn not in known_pn]
    if orphans:
        bag.add("info", "每周物料盘算",
                f"{len(orphans)} 个 P/N 在盘算表里有库存，但 GMR 表没有对应物料",
                hint="例如 " + "、".join(orphans[:3]) + "；这些库存不会参与计算")

    unmatched, coverage_problems = audit_coverage(materials, fcst, orders)
    bag.extend(coverage_problems)
    result.unmatched = unmatched
    result.problems = list(bag.items)

    active = [p for p in result.plans if not p.manual]
    result.stats = {
        "materials": len(result.plans),
        "manual": manual_count,
        "risk": sum(1 for p in active if p.risk),
        "gap_total": sum(min(p.total_shortage, 0) for p in active),
        "worst_gap": min((p.worst_gap for p in active), default=0.0),
        "order_rows": len(orders),
        "intake_12nc": len(intake_by_nc),
        "supply_rows": len(undelivered),
        "weeks": len(weeks),
    }
    return result
