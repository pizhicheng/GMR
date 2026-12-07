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
from typing import Dict, Iterable, List, Optional, Tuple

from .classify import Unmatched, audit_coverage
from .ingest import (FcstBook, Material, OrderLine, UndeliveredLine,
                     KF_UNCONSTR)
from .problems import Problem, ProblemBag
from .rules import (CONTROLLER_GROUPS, INTAKE_EXTRAS, MANUAL_GROUPS,
                    match_manual_rule, spec_key)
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
    # 各数值的计算口径说明，供界面悬停展示；由 compute() 按实际规则填充
    calc: Dict[str, str] = field(default_factory=dict)
    # 源数据明细：{series: {week_iso 或 "": [展示行]}}，悬停时和 calc 一起显示
    source: Dict[str, Dict[str, List[str]]] = field(default_factory=dict)
    # 导出公式构成项：{series: {week: [分项值]}}。
    # 导出时若模板原格是公式，用这些分项重写成页面同口径公式，而不是沿用旧手工公式。
    terms: Dict[str, Dict[WeekKey, List[float]]] = field(default_factory=dict)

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


def _is_manual(m: Material, manual_keys: Optional[set] = None) -> bool:
    return match_manual_rule(m.pn, m.ph_12nc, m.spec) is not None


def _rate_for(nc: str, m: Material, fcst: FcstBook) -> float:
    rate = fcst.usage.get(nc)
    if rate is None or rate <= 0:
        rate = m.usage if m.usage and m.usage > 0 else 1.0
    return float(rate)


def _num(v) -> str:
    try:
        return f"{float(v):g}"
    except (TypeError, ValueError):
        return str(v)


def _limit(lines: List[str], cap: int = 6) -> List[str]:
    lines = [x for x in lines if x]
    if len(lines) <= cap:
        return lines
    return lines[:cap] + [f"…另有 {len(lines) - cap} 条"]


def _build_sources(
    plan: MaterialPlan,
    weeks: List[WeekKey],
    window: List[WeekKey],
    *,
    pn: str,
    order_by_nc: Dict[str, Dict[WeekKey, float]],
    intake_by_nc: Dict[str, Dict[WeekKey, float]],
    supply_by_pn: Dict[str, Dict[WeekKey, float]],
    order_detail: Dict[tuple, List[tuple]],
    supply_detail: Dict[tuple, List[tuple]],
    rate_of,
    ncs: List[str],
    manual_mode: str = "",
    manual_order: Optional[Dict[WeekKey, float]] = None,
    manual_supply: Optional[Dict[WeekKey, float]] = None,
    manual_stock: Optional[float] = None,
    intake_nc: str = "",
    note: str = "",
):
    """按本周真实命中的源单/数量生成悬停用的源数据明细。"""
    src: Dict[str, Dict[str, List[str]]] = {
        k: {} for k in ("stock", "order", "intake", "supply",
                        "fo", "openpo", "total", "shortage")
    }
    prefix = f"{note}；" if note else ""

    if manual_mode == "full":
        src["stock"][""] = ["人工维护组：数值来自 GMR 表或人工调整，程序不覆盖"]
        for w in weeks:
            src["order"][w.iso()] = ["人工维护组：程序不覆盖"]
            src["intake"][w.iso()] = ["人工维护组：程序不覆盖"]
            src["supply"][w.iso()] = ["人工维护组：程序不覆盖"]
    elif manual_mode == "intake_only":
        src["stock"][""] = (
            [f"GMR 表 Stock 手工值：{_num(manual_stock)}；程序不覆盖"]
            if manual_stock is not None
            else ["GMR 表 Stock 未填写，按 0 计算；程序不覆盖"]
        )
        for w in weeks:
            iso = w.iso()
            ov = (manual_order or {}).get(w)
            sv = (manual_supply or {}).get(w)
            src["order"][iso] = (
                [f"GMR 表 Order 手工值：{_num(ov)}；程序不覆盖"]
                if ov is not None else ["GMR 表 Order 本周为空；程序不覆盖"]
            )
            src["supply"][iso] = (
                [f"GMR 表 Supply 手工值：{_num(sv)}；程序不覆盖"]
                if sv is not None else ["GMR 表 Supply 本周为空；程序不覆盖"]
            )
            if intake_nc:
                qty = intake_by_nc.get(intake_nc, {}).get(w, 0.0)
                rate = rate_of(intake_nc)
                src["intake"][iso] = [
                    f"FCST 12NC {intake_nc}：Unconstr Snapshot {_num(qty)}"
                    f" × 用量 {_num(rate)} = {_num(plan.intake.get(w, 0))}"
                ]
            else:
                src["intake"][iso] = ["越南人工组：未配置 Intake 来源 12NC"]
    else:
        src["stock"][""] = [
            f"每周物料盘算：P/N {pn} 金鼎胜库存数量 {_num(plan.stock)}"
        ]
        for w in weeks:
            iso = w.iso()
            order_lines: List[str] = []
            for nc in ncs:
                details = order_detail.get((nc, w), [])
                rate = rate_of(nc)
                if details:
                    for qty, desc in details[:3]:
                        order_lines.append(
                            f"{prefix}833 12NC {nc}：{desc} 数量 {_num(qty)}"
                            f" × 用量 {_num(rate)} = {_num(qty * rate)}"
                        )
                    if len(details) > 3:
                        order_lines.append(f"833 12NC {nc}：另有 {len(details) - 3} 行")
                else:
                    qty = order_by_nc.get(nc, {}).get(w, 0.0)
                    if qty:
                        order_lines.append(
                            f"{prefix}833 12NC {nc}：数量 {_num(qty)}"
                            f" × 用量 {_num(rate)} = {_num(qty * rate)}"
                        )
            src["order"][iso] = _limit(order_lines) or [
                "本周无计入的 833 订单（ok / 无交期 / 窗口外已排除）"
            ]

            intake_lines: List[str] = []
            for nc in ncs:
                qty = intake_by_nc.get(nc, {}).get(w, 0.0)
                if qty:
                    rate = rate_of(nc)
                    intake_lines.append(
                        f"{prefix}FCST 12NC {nc}：Unconstr Snapshot {_num(qty)}"
                        f" × 用量 {_num(rate)} = {_num(qty * rate)}"
                    )
            src["intake"][iso] = _limit(intake_lines) or ["本周 FCST 无数量"]

            supply_lines: List[str] = []
            details = supply_detail.get((pn, w), [])
            if details:
                for qty, so, po, eta_raw in details[:4]:
                    supply_lines.append(
                        f"未交货订单 {so or '-'} / PO {po or '-'}："
                        f"到货 {eta_raw or w.gmr()} 数量 {_num(qty)}"
                    )
                if len(details) > 4:
                    supply_lines.append(f"另有 {len(details) - 4} 行未交货订单")
            else:
                qty = supply_by_pn.get(pn, {}).get(w, 0.0)
                if qty:
                    supply_lines.append(
                        f"未交货订单：P/N {pn} 到货 {w.gmr()} 合计 {_num(qty)}"
                    )
            src["supply"][iso] = _limit(supply_lines) or [
                "本周无到货（『处理中』等无法解析日期的行不落周并告警）"
            ]

    order_sum = sum(plan.order.get(w, 0.0) for w in window)
    intake_sum = sum(plan.intake.get(w, 0.0) for w in window)
    supply_sum = sum(plan.supply.get(w, 0.0) for w in window)
    src["fo"][""] = [
        f"库存 {_num(plan.stock)} − 窗口 Order 合计 {_num(order_sum)}"
        f" = {_num(plan.fo_shortage)}"
    ]
    src["openpo"][""] = [
        f"窗口 Supply 合计 {_num(supply_sum)} = {_num(plan.open_po)}"
    ]
    src["total"][""] = [
        f"库存 {_num(plan.stock)} + Open PO {_num(plan.open_po)}"
        f" − Order {_num(order_sum)} − Intake {_num(intake_sum)}"
        f" = {_num(plan.total_shortage)}"
    ]
    cum_o = cum_i = cum_s = 0.0
    for w in weeks:
        cum_s += plan.supply.get(w, 0.0)
        cum_o += plan.order.get(w, 0.0)
        cum_i += plan.intake.get(w, 0.0)
        src["shortage"][w.iso()] = [
            f"库存 {_num(plan.stock)} + 累计 Supply {_num(cum_s)}"
            f" − 累计 Order {_num(cum_o)} − 累计 Intake {_num(cum_i)}"
            f" = {_num(plan.shortage.get(w, 0.0))}"
        ]
    plan.source = src


def _controller_aggregates(
    materials: List[Material], fcst: FcstBook,
    order_by_nc: Dict[str, Dict[WeekKey, float]],
    intake_by_nc: Dict[str, Dict[WeekKey, float]],
) -> Dict[tuple, Tuple[Dict[WeekKey, float], Dict[WeekKey, float], List[str],
                       Dict[WeekKey, List[float]], Dict[WeekKey, List[float]]]]:
    """按配置的电源规格组，预聚合控制器行的 Intake / Order（含导出公式分项）。"""
    spec_to_ncs: Dict[str, List[str]] = {}
    for m in materials:
        if m.production == "vietnam":     # 国内控制器不汇总越南电源需求
            continue
        k = spec_key(m.spec)
        for nc in m.id12ncs:
            if nc not in spec_to_ncs.setdefault(k, []):
                spec_to_ncs[k].append(nc)

    out: Dict[tuple, Tuple[Dict[WeekKey, float], Dict[WeekKey, float]]] = {}
    for grp in CONTROLLER_GROUPS:
        ncs: List[str] = []
        for spec in grp.specs:
            for nc in spec_to_ncs.get(spec_key(spec), []):
                if nc not in ncs:
                    ncs.append(nc)
        intake: Dict[WeekKey, float] = {}
        order: Dict[WeekKey, float] = {}
        intake_terms: Dict[WeekKey, List[float]] = {}
        order_terms: Dict[WeekKey, List[float]] = {}
        for nc in ncs:
            rate = fcst.usage.get(nc) or 1.0
            for w, q in intake_by_nc.get(nc, {}).items():
                term = q * rate
                intake[w] = intake.get(w, 0.0) + term
                intake_terms.setdefault(w, []).append(term)
            for w, q in order_by_nc.get(nc, {}).items():
                term = q * rate
                order[w] = order.get(w, 0.0) + term
                order_terms.setdefault(w, []).append(term)
        out[(grp.pn.upper(), grp.production)] = (
            intake, order, ncs, intake_terms, order_terms)
    return out


def _finalize_plan(plan: MaterialPlan, weeks: List[WeekKey],
                   window: List[WeekKey], current_week: WeekKey) -> None:
    """滚动缺口 + 三个汇总指标。人工调整叠加完之后调用。"""
    run = plan.stock
    for w in weeks:
        run += plan.supply.get(w, 0.0)
        run -= plan.order.get(w, 0.0)
        run -= plan.intake.get(w, 0.0)
        plan.shortage[w] = run

    # 2026-12-04 客户确认：三个汇总都按表格首周→末周计算，
    # 每周做表时随周列自动滚动；当前周不再影响这三个数。
    plan.fo_shortage = plan.stock - sum(plan.order.get(w, 0.0) for w in weeks)
    plan.open_po = sum(plan.supply.get(w, 0.0) for w in weeks)
    plan.total_shortage = (plan.stock + plan.open_po) - sum(
        plan.order.get(w, 0.0) + plan.intake.get(w, 0.0) for w in weeks)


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
        # 人工调整后，导出公式也应只保留调整后的值，不再叠加原分项
        if series in plan.terms:
            plan.terms[series][week] = [value]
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

    orders = list(orders)
    undelivered = list(undelivered)

    # 未交货订单里可能有早于 FCST 窗口的有效到货（例如推迟订单仍写着
    # 2026-02 的到货时间）。GMR 模板本身含这些历史周列（WK2608/WK2609），
    # 按「到货时间不偏移」口径必须按真实周落 Supply；只因 FCST 窗口从更晚的
    # 周开始就静默丢弃，会让这批物料的 Supply 消失或残缺。
    # 这里把有到货数据的早期周并入窗口 —— 833/FCST 都没有更早的数据，
    # 因此不会影响 Order / Intake；只让 Supply 落到它该落的周。
    old_start = weeks[0]
    early_rows = [u for u in undelivered
                  if u.eta_week is not None and u.eta_week < old_start]
    if early_rows:
        early_weeks = sorted({u.eta_week for u in early_rows})
        weeks = sorted(set(weeks) | set(early_weeks))
        bag.add("info", "未交货订单",
                f"{len(early_rows)} 行到货时间早于预测窗口起点 {old_start.gmr()}，"
                f"已按真实周 {','.join(w.gmr() for w in early_weeks)} 落 Supply"
                f"（合计 {sum(u.qty for u in early_rows):g} 件）",
                hint="GMR 模板含这些历史周列，按『到货时间不偏移』口径落真实周；"
                     "若实际已到货，请核对库存表以免重复计入")

    manual_keys = set(MANUAL_GROUPS)

    # ---- Order / Intake 按 12NC 预聚合 ----
    order_by_nc: Dict[str, Dict[WeekKey, float]] = {}
    order_detail: Dict[tuple, List[tuple]] = {}
    dropped_no_week = dropped_out = 0
    dropped_qty = 0.0
    shipped_ok = 0
    for o in orders:
        if str(getattr(o, "priority_raw", "")).replace(" ", "").lower() == "ok":
            shipped_ok += 1
            continue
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
        desc = (f"PO {o.po or '-'} / 客户PO {o.customer_po or '-'}"
                f" / 状态 {o.status_raw or '-'}"
                f"，要求入库 {o.req_week.gmr()}→计 {w.gmr()}")
        order_detail.setdefault((o.id12nc, w), []).append((o.qty, desc))
    if shipped_ok:
        bag.add("info", "833 订单表",
                f"{shipped_ok} 行交货优先级为 ok 的订单已出货，未计入 Order",
                hint="库存表是本周最新库存，重复计入会导致 Shortage 失真")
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

    controller_agg = _controller_aggregates(materials, fcst, order_by_nc, intake_by_nc)

    supply_by_pn: Dict[str, Dict[WeekKey, float]] = {}
    supply_detail: Dict[tuple, List[tuple]] = {}
    supply_no_eta = 0
    for u in undelivered:
        if u.eta_week is None:
            supply_no_eta += 1
            continue
        if u.eta_week not in weeks:
            continue
        d = supply_by_pn.setdefault(u.pn, {})
        d[u.eta_week] = d.get(u.eta_week, 0.0) + u.qty
        supply_detail.setdefault((u.pn, u.eta_week), []).append(
            (u.qty, u.so_no, u.po, u.eta_raw)
        )
    if supply_no_eta:
        bag.add("warn", "未交货订单",
                f"{supply_no_eta} 行来料没有可用到货日期，未计入 Supply",
                hint="到货时间写成『处理中』的行请业务确认后再导入")

    result = GmrResult(weeks=weeks, current_week=current_week)

    # 汇总指标与悬停说明都按整张表的周列区间（首周→末周）计算。
    window = weeks
    weeks_set = set(weeks)
    manual_count = 0
    partial_count = 0
    extras_used: set = set()

    ov_by_key: Dict[str, List[dict]] = {}
    for ov in overrides or []:
        ov_by_key.setdefault(str(ov.get("key") or ""), []).append(ov)

    for m in materials:
        rule = match_manual_rule(m.pn, m.ph_12nc, m.spec)
        manual = bool(rule)
        plan = MaterialPlan(material=m, manual=manual)
        plan.terms = {k: {} for k in ("order", "intake", "supply")}
        mine = ov_by_key.get(m.key)

        if manual:
            manual_count += 1
            if rule and rule.mode == "intake_only":
                partial_count += 1
                # 只接管 Intake；Order/Supply/Stock 保留 GMR 手工值 + 人工调整。
                nc = rule.intake_from_12nc
                if nc:
                    rate = _rate_for(nc, m, fcst)
                    for w, qty in intake_by_nc.get(nc, {}).items():
                        term = qty * rate
                        plan.intake[w] = term
                        plan.terms["intake"][w] = [term]
                plan.order.update(m.manual_order)
                plan.supply.update(m.manual_supply)
                for w, qty in m.manual_order.items():
                    plan.terms["order"][w] = [float(qty)]
                for w, qty in m.manual_supply.items():
                    plan.terms["supply"][w] = [float(qty)]
                manual_stock = getattr(m, "manual_stock", None)
                plan.stock = float(manual_stock) if manual_stock is not None else 0.0
                plan.calc = {
                    "stock": "越南人工组：Stock 手工填写（GMR 表 Stock 列），程序不覆盖，可人工调整",
                    "order": "越南人工组：保留 GMR 表 Order 原值与人工调整，程序不覆盖；833 交货优先级 ok 不计入",
                    "intake": (f"越南人工组：FCST 12NC {nc} 的 Unconstr Snapshot × 用量"
                               if nc else "越南人工组：人工维护，程序不计算"),
                    "supply": "越南人工组：保留 GMR 表 Supply 原值与人工调整，程序不覆盖；到货时间为『处理中』的行不落周并告警",
                }
                if mine:
                    _apply_overrides(plan, mine, weeks_set, parse_week)
                _finalize_plan(plan, weeks, window, current_week)
                _build_sources(
                    plan, weeks, window, pn=m.pn,
                    order_by_nc=order_by_nc, intake_by_nc=intake_by_nc,
                    supply_by_pn=supply_by_pn, order_detail=order_detail,
                    supply_detail=supply_detail,
                    rate_of=lambda x: _rate_for(x, m, fcst),
                    ncs=[nc] if nc else [], manual_mode="intake_only",
                    manual_order=m.manual_order, manual_supply=m.manual_supply,
                    manual_stock=manual_stock, intake_nc=nc or "",
                )
            else:
                plan.calc = {k: "人工维护组：程序不覆盖，数值来自 GMR 表或人工调整"
                             for k in ("stock", "order", "intake", "supply")}
                _build_sources(
                    plan, weeks, window, pn=m.pn,
                    order_by_nc=order_by_nc, intake_by_nc=intake_by_nc,
                    supply_by_pn=supply_by_pn, order_detail=order_detail,
                    supply_detail=supply_detail,
                    rate_of=lambda x: _rate_for(x, m, fcst),
                    ncs=[], manual_mode="full",
                )
            result.plans.append(plan)
            continue

        conv = _usage_of(m, fcst)
        src_ncs = list(m.id12ncs)
        ctrl_note = ""
        plan.calc = {
            "stock": "取每周物料盘算的本周库存（金鼎胜库存数量），可人工调整",
            "order": "833 订单按『要求入库交期』整体提前一周 × 用量；交货优先级 ok 的行不计入",
            "intake": "FCST 的 Unconstr Snapshot × 用量（Base UOM to PCE），不偏移",
            "supply": "未交货订单按『到货时间』落入对应周 × 出货数量，不偏移；『处理中』的行不落周并告警",
        }

        for nc in m.id12ncs:
            rate = conv[nc]
            for w, qty in intake_by_nc.get(nc, {}).items():
                term = qty * rate
                plan.intake[w] = plan.intake.get(w, 0.0) + term
                plan.terms["intake"].setdefault(w, []).append(term)
            for w, qty in order_by_nc.get(nc, {}).items():
                term = qty * rate
                plan.order[w] = plan.order.get(w, 0.0) + term
                plan.terms["order"].setdefault(w, []).append(term)

        # 控制器行：按配置规格组汇总 Intake / Order（覆盖按自身 12NC 算出的值）。
        for grp in CONTROLLER_GROUPS:
            if grp.pn.upper() != m.pn.upper():
                continue
            if grp.production and grp.production != m.production:
                continue
            agg = controller_agg.get((grp.pn.upper(), grp.production))
            if agg:
                plan.intake = dict(agg[0])
                plan.order = dict(agg[1])
                plan.terms["intake"] = dict(agg[3]) if len(agg) > 3 else {}
                plan.terms["order"] = dict(agg[4]) if len(agg) > 4 else {}
                ncs = agg[2] if len(agg) > 2 else []
                where = "国内 A17" if grp.production == "domestic" else "室外 A18"
                suffix = (f"（{len(grp.specs)} 类电源规格、{len(ncs)} 个 12NC）"
                          if ncs else "")
                src_ncs = list(ncs) if ncs else list(m.id12ncs)
                ctrl_note = f"{where}控制器汇总{suffix}"
                plan.calc["order"] = (
                    f"{where}控制器汇总{suffix}：各 12NC 的 833 订单提前一周 × 用量后求和；ok 不计入")
                plan.calc["intake"] = (
                    f"{where}控制器汇总{suffix}：各 12NC 的 FCST Unconstr Snapshot × 用量后求和")
                break

        # FCST 额外 Intake（如国内 A17 的 CN 灯带）：按 AG ID / Description 筛出的行，
        # 乘用量后按周叠加到控制器汇总之上；不改动 Order/Supply/Stock。
        extra_detail: Dict[WeekKey, List[str]] = {}
        for rule in INTAKE_EXTRAS:
            if not rule.applies_to(m.pn, m.production):
                continue
            key = rule.name or "extra"
            by_12nc = fcst.extras.get(key, {})
            desc_of = fcst.extra_desc.get(key, {})
            used = False
            for nc, by_week in by_12nc.items():
                rate = 1.0
                if rule.apply_usage:
                    rate = _rate_for(nc, m, fcst)
                desc = desc_of.get(nc, "")
                for w, qty in by_week.items():
                    if w not in weeks_set:
                        continue
                    term = qty * rate
                    plan.intake[w] = plan.intake.get(w, 0.0) + term
                    plan.terms["intake"].setdefault(w, []).append(term)
                    extra_detail.setdefault(w, []).append(
                        f"{key} 12NC {nc}：{desc} Snapshot {_num(qty)}"
                        f" × 用量 {_num(rate)} = {_num(term)}")
                    used = True
            if used:
                extras_used.add(key)
                plan.calc["intake"] += (
                    f"；另加 {key} 来源（AG ID {rule.ag_id_name}，"
                    f"Description 含 {rule.description_contains}）× 用量")

        for w, qty in supply_by_pn.get(m.pn, {}).items():
            plan.supply[w] = plan.supply.get(w, 0.0) + qty
            plan.terms["supply"].setdefault(w, []).append(float(qty))

        plan.stock = float(stock.get(m.pn, 0.0) or 0.0)

        if mine:
            _apply_overrides(plan, mine, weeks_set, parse_week)
        _finalize_plan(plan, weeks, window, current_week)
        _build_sources(
            plan, weeks, window, pn=m.pn,
            order_by_nc=order_by_nc, intake_by_nc=intake_by_nc,
            supply_by_pn=supply_by_pn, order_detail=order_detail,
            supply_detail=supply_detail,
            rate_of=lambda x: _rate_for(x, m, fcst),
            ncs=src_ncs, note=ctrl_note,
        )
        for w, lines in extra_detail.items():
            iso = w.iso()
            merged = plan.source["intake"].get(iso, []) + lines
            plan.source["intake"][iso] = _limit(merged)

        result.plans.append(plan)

    for rule in INTAKE_EXTRAS:
        key = rule.name or "extra"
        if fcst.extras.get(key) and key not in extras_used:
            bag.add("warn", "计算",
                    f"额外 Intake 规则「{key}」未应用到任何物料"
                    f"（目标 P/N {rule.target_pn or '未配置'}）",
                    hint="检查规则里的 target_pn / production 是否与 GMR 表一致，"
                         "或客户预测是否命中该筛选条件")

    if partial_count:
        bag.add("info", "计算",
                f"{partial_count} 组人工物料的 Intake 已由 FCST 自动计算，Order/Supply/Stock 保留手工值",
                hint="客户确认：越南组只接管 Intake；Order/Supply/Stock 程序不覆盖")
    if manual_count - partial_count:
        bag.add("info", "计算",
                f"{manual_count - partial_count} 组越南人工维护物料未自动计算（界面会标『人工』）",
                hint="整组 stock/order/intake/supply 由越南填报，程序不覆盖")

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
