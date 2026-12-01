"""生成 GMR 供需管理工具的演示数据（demo-only，可重复生成）。

用途
----
在没有客户真实数据的情况下，一次性生成 5 份业务 Excel（GMR 表 / 客户预测 /
833 订单 / 未交货订单 / 每周物料盘算）以及 2 个"脏文件"，让应用能直接启动、
导入并做界面与流程验证。

入口
----
* ``build(out_dir)``      —— 生成到指定目录，返回摘要行（给 CLI 用）；
* ``install_demo(store)`` —— 生成并直接登记进 DataStore（界面「用示例数据试用」用）；
* ``main()``              —— 命令行。

重要
----
* 所有 P/N、12NC、客户、数量、日期均为**虚构**，不含任何客户真实数据；
* 仅用于演示与联调，不能作为业务依据；
* 只依赖标准库 + openpyxl，不依赖本项目的解析器（避免自己验证自己）；
* 同一 ``--seed`` 的输出完全一致；重复执行会覆盖同名文件（幂等）。

生成的文件（名字与 ingest 的文件发现规则严格对齐）：
    KingUnion GMR WK2647.xlsx                        sheet: WK47 GMR
    WK2647 FCST KingUnion.xlsx                       sheet: Intake Plan
    833订单管理表-2026-11-17-V2.xlsx                 sheet: 订单总表-20260224
    金鼎胜未交货订单-需要推迟的订单需求.11.26.xlsx    sheet: Sheet1
    每周物料盘算填写-2026.11.18.xlsx                  sheet: 物料盘算
    ~$KingUnion GMR WK2647.xlsx                      Excel 锁文件（任意字节）
    0字节.txt                                        空文件
"""
from __future__ import annotations

import argparse
import datetime as dt
import os
import random
import sys
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Sequence, Tuple

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# ---------------------------------------------------------------------------
# 文件名 / sheet 名 —— 必须与 gmr_core.cli / server 的 glob 规则一致
# ---------------------------------------------------------------------------
GMR_FILE = "KingUnion GMR WK2647.xlsx"
FCST_FILE = "WK2647 FCST KingUnion.xlsx"
ORDERS_FILE = "833订单管理表-2026-11-17-V2.xlsx"
UNDELIVERED_FILE = "金鼎胜未交货订单-需要推迟的订单需求.11.26.xlsx"
STOCK_FILE = "每周物料盘算填写-2026.11.18.xlsx"
LOCK_FILE = "~$KingUnion GMR WK2647.xlsx"
EMPTY_FILE = "0字节.txt"

GMR_SHEET = "WK47 GMR"
FCST_SHEET = "Intake Plan"
ORDERS_SHEET = "订单总表-20260224"
UNDELIVERED_SHEET = "Sheet1"
STOCK_SHEET = "物料盘算"

# ISO 周窗口（2026 是 53 周年）
GMR_FIRST_WEEK: Tuple[int, int] = (2025, 30)
GMR_WEEK_COUNT = 121                      # WK2530 → WK2745
FCST_FIRST_WEEK: Tuple[int, int] = (2026, 39)
FCST_WEEK_COUNT = 60                      # W39 2026 → W45 2027
CURRENT_WEEK: Tuple[int, int] = (2026, 47)  # 文件名里的 WK2647
FCST_LAST_WEEK: Tuple[int, int] = (2027, 45)

# Key Figure 文本 —— 与 gmr_core.ingest 的常量逐字一致
KF_UNCONSTR = "Vendor Intake Plan - Unconstr - Snapshot"
KF_ORDER = "Production Requested (Vendor)"
KF_CONFIRMED = "Production Confirmed"
KF_SUPPLIER = "Vendor Intake Plan - Supplier Input"
KF_BALANCE = "BALANCE"
KF_ROWS: Tuple[str, ...] = (KF_UNCONSTR, KF_ORDER, KF_CONFIRMED,
                            KF_SUPPLIER, KF_BALANCE)

Week = Tuple[int, int]

# 两个"未归类"12NC：只出现在 FCST，不出现在任何 GMR 物料里
ORPHAN_12NCS: Tuple[str, ...] = ("929004610999", "929004650999")


# ---------------------------------------------------------------------------
# 周编码：只用标准库，严格按 ISO 8601
# ---------------------------------------------------------------------------
def _monday(week: Week) -> dt.date:
    return dt.date.fromisocalendar(week[0], week[1], 1)


def _week_of(day: dt.date) -> Week:
    iso = day.isocalendar()
    return (iso[0], iso[1])


def _weeks(start: Week, count: int) -> List[Week]:
    monday = _monday(start)
    return [_week_of(monday + dt.timedelta(weeks=i)) for i in range(count)]


def _gmr_label(week: Week) -> str:
    """GMR 表列头：WK2530 / WK2653 / WK2745。"""
    return f"WK{week[0] % 100:02d}{week[1]:02d}"


def _fcst_label(week: Week) -> str:
    """FCST 列头：W39 2026 / W53 2026 / W45 2027（与 WeekKey.fcst() 一致）。"""
    return f"W{week[1]:02d} {week[0]}"


# ---------------------------------------------------------------------------
# 物料主数据（26 组：15 电源 + 11 配件；25 个唯一 P/N）
# ---------------------------------------------------------------------------
@dataclass(frozen=True)
class DemoMaterial:
    mtype: str
    pn: str
    ph: str
    spec: str
    id12ncs: Tuple[str, ...]
    conv: int = 1
    usage: int = 1
    unit: str = "PCS"
    manufacturer: str = "天宝"
    mpn: str = ""
    moq: int = 1000
    mpq: int = 1
    lt: int = 10
    power: bool = True
    manual: bool = False


def _mpn_for(index: int, mtype: str, power: bool) -> str:
    """厂内料号：按物料类别给一个像真的一样的编码。"""
    if power:
        return f"S020AXU24{index + 1:05d}"
    if mtype == "ZOYO":
        return f"E030LPV24{index + 1:05d}-L00346{index:02d}C-NH0R"
    if mtype == "liteon":
        return f"PA24{index + 1:05d}"
    if mtype.startswith("THK"):
        return f"L00346{index + 1:02d}C-NH0R"
    if mtype == "螺丝":
        return f"SC-M4X8-{index + 1:02d}"
    return f"ML33{index + 1:05d}"


def build_materials() -> List[DemoMaterial]:
    """26 组物料。OB-40962400-06 被国内/日本两组共用（P/N 重复、PH-12NC 不同）。"""
    mats: List[DemoMaterial] = []

    def add(mtype: str, pn: str, ph: str, spec: str, ids: Sequence[str],
            **kwargs) -> None:
        index = len(mats)
        power = bool(kwargs.pop("power", True))
        bulk = mtype in ("室内安装14.5*6卡扣", "螺丝")
        kwargs.setdefault("moq", (1000, 3000, 5040)[index % 3] if power else 1000)
        kwargs.setdefault("lt", (10, 12, 15)[index % 3] if power else 8)
        kwargs.setdefault("mpq", 10 if bulk else 1)
        mats.append(DemoMaterial(
            mtype=mtype, pn=pn, ph=ph, spec=spec, id12ncs=tuple(ids),
            mpn=_mpn_for(index, mtype, power), power=power, **kwargs))

    # ---- 15 组电源（天宝 Tenpao）----
    add("TB电源", "OB-40962400-05", "442296444851", "IP20欧规20WCE",
        ("929004610401",))
    add("TB电源", "OB-40962400-06", "442296444861",
        "IP20美规20WUL+CUL Vietnam", ("929004610402", "929004610801"),
        manual=True)
    add("TB电源", "OB-40962400-06", "442280134651", "IP20日本20WPSE",
        ("929004610403",))
    add("TB电源", "OB-41362411-03", "442296455101", "IP44欧规30WCE",
        ("929004620301",))
    add("TB电源", "OB-41362411-04", "442296455111", "IP44欧规30WH",
        ("929004620302",))
    add("TB电源", "OB-40960000-01", "442296460201", "IP65欧规60WCE",
        ("929004630101",))
    add("TB电源", "OB-40960000-02", "442296460211", "IP65欧规60W",
        ("929004630102",))
    add("TB电源", "OB-40962400-07", "442296444871", "IP20英规20WUK",
        ("929004610404",))
    add("TB电源", "OB-40962400-08", "442296444881", "IP20澳规20WAU",
        ("929004610405",))
    add("TB电源", "OB-41362411-05", "442296455121", "IP44美规30WUL",
        ("929004620303",))
    add("TB电源", "OB-41362411-06", "442296455131", "IP44日本30WPSE",
        ("929004620304",))
    add("TB电源", "OB-42150000-01", "442296470301", "IP66欧规100WCE",
        ("929004640101",))
    add("TB电源", "OB-42150000-02", "442296470311", "IP66欧规150WCE",
        ("929004640102",))
    add("TB电源", "OB-40962400-09", "442296444891", "IP20欧规20WCE-DIM",
        ("929004610406",))
    add("TB电源", "OB-41362411-07", "442296455141", "IP44欧规40WCE",
        ("929004620305",))

    # ---- 3 组 ZOYO 控制器 ----
    add("ZOYO", "YYDF-000000-000A15", "442296664201",
        "ZOYO 控制器 2.4G 单路", ("929004650101",),
        manufacturer="ZOYO", power=False)
    add("ZOYO", "YYDF-000000-000A17", "442296664301",
        "ZOYO 控制器 2.4G 双路 Vietnam", ("929004650102", "929004650801"),
        manufacturer="ZOYO", power=False, manual=True)
    add("ZOYO", "YYDF-000000-000A18", "442296664401",
        "ZOYO 控制器 5 路", ("929004650103",),
        manufacturer="ZOYO", power=False)

    # ---- 2 组 liteon 适配器 ----
    add("liteon", "BH-000000WQ-01", "442293000101",
        "liteon 电源适配器 12V 1A", ("929004660101",),
        manufacturer="liteon", power=False)
    add("liteon", "BH-000000WQ-02", "442293000201",
        "liteon 电源适配器 24V 2A", ("929004660102",),
        manufacturer="liteon", power=False)

    # ---- 4 组 THK 连接器 / 延长线 ----
    add("THK线束连接器", "CQ-004000A5-0F", "442296700101",
        "THK 线束连接器 2P", ("929004670101",),
        conv=4, manufacturer="THK", power=False)
    add("THK电源五米延长线", "CQ-004000A5-0G", "442296700201",
        "THK 电源五米延长线", ("929004670201",),
        conv=4, manufacturer="THK", power=False)
    add("THKI型连接器", "CP-16430032-01", "442296710101",
        "THK I 型连接器", ("929004680101",),
        conv=4, manufacturer="THK", power=False)
    add("THKL型连接器", "RA-20120500-07", "442296720101",
        "THK L 型连接器", ("929004680201",),
        conv=4, manufacturer="THK", power=False)

    # ---- 卡扣 / 螺丝：单机用量 10 ----
    add("室内安装14.5*6卡扣", "ML-33102100-05", "442296730101",
        "室内安装 14.5*6 卡扣", ("929004690101",),
        conv=10, usage=10, manufacturer="THK", power=False)
    add("螺丝", "ML-33102100-06", "442296730201",
        "螺丝 M4*8 十字", ("929004690201",),
        conv=10, usage=10, manufacturer="THK", power=False)

    return mats


# ---------------------------------------------------------------------------
# 通用小工具
# ---------------------------------------------------------------------------
def _material_index(mats: Sequence[DemoMaterial]) -> Dict[str, DemoMaterial]:
    """12NC → 物料（一个 12NC 只挂一个物料）。"""
    index: Dict[str, DemoMaterial] = {}
    for mat in mats:
        for nc in mat.id12ncs:
            index[nc] = mat
    return index


def _distribute(rng: random.Random, total: int, week_list: Sequence[Week],
                cap: int) -> Dict[Week, int]:
    """把 total 随机拆到若干周，单周不超过 cap；无法消化的余量丢弃。"""
    out: Dict[Week, int] = {}
    left = int(total)
    slots = len(week_list)
    for i, week in enumerate(week_list):
        remaining_slots = slots - i
        if left <= 0:
            break
        if remaining_slots == 1:
            qty = left
        else:
            qty = rng.randint(0, min(cap, left))
            if left - qty > cap * (remaining_slots - 1):
                qty = left - cap * (remaining_slots - 1)
        qty = max(0, min(qty, cap, left))
        if qty:
            out[week] = qty
        left -= qty
    return out


# ---------------------------------------------------------------------------
# 每周物料盘算（Stock）：25 个 P/N + 1 行重复（待检仓，导入时相加）
# ---------------------------------------------------------------------------
@dataclass
class StockRow:
    pn: str
    name: str
    qty: int
    in_transit: int
    note: str = ""


def build_stock(rng: random.Random, mats: Sequence[DemoMaterial]
                ) -> Tuple[List[StockRow], Dict[str, float]]:
    first: Dict[str, DemoMaterial] = {}
    for mat in mats:
        first.setdefault(mat.pn, mat)

    rows: List[StockRow] = []
    stock: Dict[str, float] = {}
    for pn, mat in first.items():
        qty = rng.randint(1000, 19000)
        rows.append(StockRow(
            pn=pn, name=mat.spec, qty=qty,
            in_transit=rng.randint(0, 5000),
            note="越南工厂" if mat.manual else ""))
        stock[pn] = float(qty)

    # 第 26 行：同一 P/N 的待检仓，导入时库存相加（顺带验证去重/合并逻辑）
    extra_pn = "OB-40962400-05"
    rows.append(StockRow(pn=extra_pn, name=first[extra_pn].spec, qty=500,
                         in_transit=0, note="待检仓，导入时与主仓库存相加"))
    stock[extra_pn] += 500.0
    return rows, stock


# ---------------------------------------------------------------------------
# GMR 四行组（Order / Intake / Supply / Shortage）
# ---------------------------------------------------------------------------
@dataclass
class GmrSeries:
    order: Dict[Week, int]
    intake: Dict[Week, int]
    supply: Dict[Week, int]
    shortage: Dict[Week, int]
    stock: int
    fo_shortage: int
    open_po: int
    total_shortage: int


def build_gmr_series(rng: random.Random, mats: Sequence[DemoMaterial],
                     stock: Dict[str, float],
                     weeks: Sequence[Week]) -> List[GmrSeries]:
    """为每组物料造一份"看起来像真的"周序列，并算出 S–V 四个汇总列。

    汇总口径与 gmr_core.engine 一致：窗口 = 当前周 WK2647 → FCST 末尾 WK2745。
    """
    window = [w for w in weeks if CURRENT_WEEK <= w <= FCST_LAST_WEEK]
    history = [w for w in weeks if w < CURRENT_WEEK]
    out: List[GmrSeries] = []

    for mat in mats:
        base_stock = int(stock[mat.pn])

        order: Dict[Week, int] = {}
        for week in rng.sample(window, 8):
            order[week] = rng.randint(500, 12000)
        for week in rng.sample(history, 2):          # 历史尾巴单
            order[week] = rng.randint(500, 8000)

        intake = {w: rng.randint(100, 3000) for w in rng.sample(window, 9)}
        demand = sum(order.values()) + sum(intake.values())

        # 让期末缺口落在 -25000 ~ +8000，看起来有紧有松
        target_supply = max(0, demand - base_stock + rng.randint(-25000, 8000))
        supply = _distribute(rng, target_supply, rng.sample(window, 10), cap=18000)

        run = base_stock
        shortage: Dict[Week, int] = {}
        for week in weeks:
            run += supply.get(week, 0) - order.get(week, 0) - intake.get(week, 0)
            shortage[week] = run

        fo_shortage = base_stock - sum(q for w, q in order.items()
                                       if w >= CURRENT_WEEK)
        open_po = sum(q for w, q in supply.items()
                      if CURRENT_WEEK <= w <= FCST_LAST_WEEK)
        total_shortage = base_stock + open_po - sum(
            order.get(w, 0) + intake.get(w, 0) for w in window)

        out.append(GmrSeries(
            order=order, intake=intake, supply=supply, shortage=shortage,
            stock=base_stock, fo_shortage=fo_shortage, open_po=open_po,
            total_shortage=total_shortage))
    return out


# ---------------------------------------------------------------------------
# 客户预测 FCST：30 个 12NC × 5 个 Key Figure × 60 周
# ---------------------------------------------------------------------------
@dataclass
class FcstSpec:
    product_id: str
    description: str
    conv: int
    values: Dict[str, List[object]] = field(default_factory=dict)


def build_fcst(rng: random.Random, mats: Sequence[DemoMaterial]
               ) -> List[FcstSpec]:
    specs: List[FcstSpec] = []
    for mat in mats:
        for nc in mat.id12ncs:
            desc = mat.spec
            if len(mat.id12ncs) > 1:
                desc = f"{mat.spec}（{nc[-3:]}）"
            specs.append(FcstSpec(product_id=nc, description=desc,
                                  conv=mat.conv))

    # 2 个"归类异常"：FCST 有需求，但 GMR 没有任何物料认领
    specs.append(FcstSpec("929004610999", "【未归类】室内安装卡扣 2027 新款", 10))
    specs.append(FcstSpec("929004650999", "【未归类】ZOYO 控制器 海外版", 1))

    dirty_index, dirty_week = 3, 10      # 某周 #VALUE!
    empty_index, empty_week = 7, 20      # 某周空单元格

    for idx, spec in enumerate(specs):
        cap = max(20, 3000 // spec.conv)     # 换算后 Intake 不超过 ~3000
        base: List[object] = [
            (rng.randint(20, cap) if rng.random() < 0.55 else 0)
            for _ in range(FCST_WEEK_COUNT)
        ]
        if spec.product_id in ORPHAN_12NCS:
            base[0] = cap                    # 保证异常清单非空
        requested = [max(1, int(v * rng.uniform(0.8, 1.2))) if v else 0
                     for v in base]
        confirmed = [int(v * rng.uniform(0.55, 0.95)) if v else 0
                     for v in requested]
        supplier = [int(v * rng.uniform(0.65, 1.05)) if v else 0
                    for v in requested]
        balance = [max(0, r - c) for r, c in zip(requested, confirmed)]

        if idx == dirty_index:
            supplier[dirty_week] = "#VALUE!"
        if idx == empty_index:
            base[empty_week] = None

        spec.values = {
            KF_UNCONSTR: base,
            KF_ORDER: requested,
            KF_CONFIRMED: confirmed,
            KF_SUPPLIER: supplier,
            KF_BALANCE: balance,
        }
    return specs


# ---------------------------------------------------------------------------
# 833 订单表
# ---------------------------------------------------------------------------
_MODEL_BY_TYPE = {
    "ZOYO": "ZOYO控制器",
    "liteon": "liteon电源",
    "THK线束连接器": "线束连接器",
    "THK电源五米延长线": "五米延长线",
    "THKI型连接器": "I型连接器",
    "THKL型连接器": "L型连接器",
    "室内安装14.5*6卡扣": "卡扣",
    "螺丝": "螺丝",
}
_POWER_MODELS = ["Indoor ", "indoor", "indoor Pro", "NEON", "outdoor"]
_REGIONS = ["EU", "UK", "SG", "ANZ", "CH", "NAM", "TR", "CN", "EU+ANZ"]
_DESTS = ["Poland", "Australia", "United Kingdom", "Netherlands", "Singapore",
          "China", "Turkey", "United States", "Germany", "New Zealand"]


@dataclass
class OrderRow:
    seq: int
    sku: Optional[str]
    qty: object
    req_date: object
    po: str
    customer_po: str
    dest: str
    model: str
    region: str
    status: str
    po_date: dt.date
    priority: str
    transport: str
    prod_no: str
    length: object
    unit_pallets: int
    full_pallets: int
    tail_pallets: int


def build_orders(rng: random.Random, mats: Sequence[DemoMaterial]
                 ) -> List[OrderRow]:
    power_mats = [m for m in mats if m.power and not m.manual]
    req_weeks = _weeks((2026, 40), 58)       # W40 2026 → W44 2027
    rows: List[OrderRow] = []

    for i in range(80):
        if i < len(_POWER_MODELS) and power_mats:
            mat = power_mats[i % len(power_mats)]
        else:
            mat = rng.choice(mats)
        nc = rng.choice(mat.id12ncs)

        max_qty = max(20, 12000 // mat.conv)
        qty: object = rng.randint(20, max_qty)
        sku: Optional[str] = None if i == 79 else nc
        if i == 61:
            qty = "待定"

        if mat.power:
            model = (_POWER_MODELS[i] if i < len(_POWER_MODELS)
                     else rng.choice(_POWER_MODELS))
        else:
            model = _MODEL_BY_TYPE.get(mat.mtype, "配件")

        week = req_weeks[i % len(req_weeks)]
        day = _monday(week) + dt.timedelta(days=rng.randint(0, 6))
        if i in (7, 44):
            req_date: object = "处理中"
        elif i % 2 == 0:
            req_date = dt.datetime.combine(day, dt.time(0, 0))
        else:
            req_date = f"{day.year}/{day.month}/{day.day}"
        po_date = day - dt.timedelta(days=rng.randint(7, 35))

        rows.append(OrderRow(
            seq=i + 1, sku=sku, qty=qty, req_date=req_date,
            po=str(rng.randint(2500000000, 2599999999)),
            customer_po=str(rng.randint(2500000000, 2599999999)),
            dest=_DESTS[i % len(_DESTS)],
            model=model,
            region=_REGIONS[i] if i < len(_REGIONS) else rng.choice(_REGIONS),
            status=("处理中" if i in (7, 44)
                    else ["已出货", "未出货", "未出货", "部分出货", "样品"][i % 5]),
            po_date=po_date,
            priority=["OK", "ok", "1", "2", "3"][i % 5],
            transport=["海运", "海运", "空运", "铁路", "快递"][i % 5],
            prod_no=f"JDSKU182026{rng.randint(1000000, 9999999)}",
            length=rng.choice([3, 4, 5, 6, 10]) if mat.power else "",
            unit_pallets=rng.randint(1, 40),
            full_pallets=rng.randint(0, 20),
            tail_pallets=rng.randint(0, 1)))
    return rows


# ---------------------------------------------------------------------------
# 未交货订单（Supply 的唯一来源）
# ---------------------------------------------------------------------------
@dataclass
class UndeliveredRow:
    customer_pn: str
    product_12nc: str
    qty: int
    eta: object
    so_no: str
    po: str
    customer: str
    supplier: str
    unit: str


def build_undelivered(rng: random.Random, mats: Sequence[DemoMaterial]
                      ) -> List[UndeliveredRow]:
    eta_weeks = _weeks(CURRENT_WEEK, 17)     # WK2647 → WK2710
    rows: List[UndeliveredRow] = []
    for i in range(40):
        mat = mats[i % len(mats)]
        if i == 39:
            eta: object = "处理中"
        else:
            day = _monday(eta_weeks[i % len(eta_weeks)]) + \
                dt.timedelta(days=rng.randint(0, 6))
            eta = dt.datetime.combine(day, dt.time(0, 0))
        so_no = f"VNCGDD26{rng.randint(100000, 999999)}"
        if i % 7 == 0:                       # 前导空格，验证 norm_order_no
            so_no = " " + so_no
        rows.append(UndeliveredRow(
            customer_pn=mat.pn, product_12nc=mat.ph,
            qty=rng.randint(100, 8000), eta=eta, so_no=so_no,
            po=f"CGDD{rng.randint(100000, 999999)}",
            customer="金鼎胜",
            supplier="Tenpao" if mat.power else mat.manufacturer,
            unit="PCS"))
    return rows


# ---------------------------------------------------------------------------
# 样式
# ---------------------------------------------------------------------------
HEADER_FILL = PatternFill("solid", fgColor="1F4E78")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=10)
_THIN = Side(style="thin", color="D9D9D9")
BORDER = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center")
WRAP_TOP = Alignment(horizontal="left", vertical="top", wrap_text=True)
_LABEL_FONT = Font(bold=True, size=9)
_LABEL_FILL = {
    "Order": PatternFill("solid", fgColor="DDEBF7"),
    "Intake": PatternFill("solid", fgColor="E2EFDA"),
    "Supply": PatternFill("solid", fgColor="FFF2CC"),
    "Shortage": PatternFill("solid", fgColor="FCE4D6"),
}


def _style_header(ws, ncols: int, row: int = 1) -> None:
    for col in range(1, ncols + 1):
        cell = ws.cell(row=row, column=col)
        if cell.value is None:
            continue
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER


def _set_widths(ws, widths: Dict[str, float]) -> None:
    for letter, width in widths.items():
        ws.column_dimensions[letter].width = width


# ---------------------------------------------------------------------------
# 写盘
# ---------------------------------------------------------------------------
def write_gmr(path: str, mats: Sequence[DemoMaterial],
              series: Sequence[GmrSeries], weeks: Sequence[Week]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = GMR_SHEET

    master_headers = {
        1: "TYPE", 5: "P/N", 6: "Including product 12NC", 7: "DESCRIPTION",
        8: "TOTAL USAGE", 9: "UNIT", 10: "MANUFACTURER", 11: "PH-12NC",
        12: "MPN", 13: "MOQ", 14: "MPQ", 15: "L/T",
        19: "Stock", 20: "FO shortage", 21: "Open PO", 22: "Total shortage",
    }
    for col, text in master_headers.items():
        ws.cell(row=1, column=col, value=text)
    for j, week in enumerate(weeks):
        ws.cell(row=1, column=24 + j, value=_gmr_label(week))
    _style_header(ws, 23 + len(weeks))
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "E2"
    ws.sheet_view.zoomScale = 85

    for i, (mat, ser) in enumerate(zip(mats, series)):
        top = 2 + i * 4
        master = {
            1: mat.mtype, 5: mat.pn, 6: "\n".join(mat.id12ncs), 7: mat.spec,
            8: mat.usage, 9: mat.unit, 10: mat.manufacturer, 11: mat.ph,
            12: mat.mpn, 13: mat.moq, 14: mat.mpq, 15: mat.lt,
            19: ser.stock, 20: ser.fo_shortage, 21: ser.open_po,
            22: ser.total_shortage,
        }
        for col, value in master.items():
            cell = ws.cell(row=top, column=col, value=value)
            if col >= 19:
                cell.number_format = "#,##0"
        ws.cell(row=top, column=6).alignment = WRAP_TOP
        ws.cell(row=top, column=7).alignment = WRAP_TOP

        label_rows = (
            (0, "Order", ser.order),
            (1, "Intake", ser.intake),
            (2, "Supply", ser.supply),
            (3, "Shortage", ser.shortage),
        )
        for offset, label, values in label_rows:
            cell = ws.cell(row=top + offset, column=23, value=label)
            cell.font = _LABEL_FONT
            cell.fill = _LABEL_FILL[label]
            cell.alignment = CENTER
            for j, week in enumerate(weeks):
                qty = values.get(week)
                if not qty:
                    continue
                qcell = ws.cell(row=top + offset, column=24 + j, value=qty)
                qcell.number_format = "#,##0"

    widths = {
        "A": 10, "B": 3, "C": 3, "D": 3, "E": 20, "F": 26, "G": 34,
        "H": 12, "I": 7, "J": 12, "K": 15, "L": 32, "M": 7, "N": 7,
        "O": 6, "P": 3, "Q": 3, "R": 3, "S": 11, "T": 12, "U": 12,
        "V": 14, "W": 10,
    }
    _set_widths(ws, widths)
    for j in range(len(weeks)):
        ws.column_dimensions[get_column_letter(24 + j)].width = 8.5

    wb.save(path)
    wb.close()


def write_fcst(path: str, specs: Sequence[FcstSpec],
               weeks: Sequence[Week]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = FCST_SHEET

    headers = ["Version", "Product ID", "Product Description",
               "Base UOM to PCE Conversion", "Key Figure"]
    for col, text in enumerate(headers, start=1):
        ws.cell(row=1, column=col, value=text)
    for j, week in enumerate(weeks):
        ws.cell(row=1, column=6 + j, value=_fcst_label(week))
    _style_header(ws, 5 + len(weeks))
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "F2"

    row = 2
    for spec in specs:
        for kf in KF_ROWS:
            ws.cell(row=row, column=1, value="WK2647")
            pid = ws.cell(row=row, column=2, value=spec.product_id)
            pid.number_format = "@"
            ws.cell(row=row, column=3, value=spec.description)
            ws.cell(row=row, column=4, value=spec.conv)
            ws.cell(row=row, column=5, value=kf)
            for j, value in enumerate(spec.values.get(kf, [])):
                if value is None:
                    continue
                cell = ws.cell(row=row, column=6 + j, value=value)
                if isinstance(value, (int, float)):
                    cell.number_format = "#,##0"
            row += 1

    _set_widths(ws, {"A": 10, "B": 15, "C": 34, "D": 12, "E": 34})
    for j in range(len(weeks)):
        ws.column_dimensions[get_column_letter(6 + j)].width = 8.5

    wb.save(path)
    wb.close()


def write_orders(path: str, rows: Sequence[OrderRow]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = ORDERS_SHEET

    headers = ["序号", "SKU", "数量", "要求入库交期", "PO", "Customer PO",
               "目的地", "型号", "地区", "订单状态", "PO日期", "交货优先级",
               "运输方式", "生产单", "长度", "单位卡板数", "整卡板数", "卡板尾数"]
    for col, text in enumerate(headers, start=1):
        ws.cell(row=1, column=col, value=text)
    _style_header(ws, len(headers))
    ws.freeze_panes = "C2"

    for i, order in enumerate(rows, start=2):
        values = [order.seq, order.sku, order.qty, order.req_date, order.po,
                  order.customer_po, order.dest, order.model, order.region,
                  order.status, order.po_date, order.priority, order.transport,
                  order.prod_no, order.length, order.unit_pallets,
                  order.full_pallets, order.tail_pallets]
        for col, value in enumerate(values, start=1):
            if value is None:
                continue
            cell = ws.cell(row=i, column=col, value=value)
            if isinstance(value, (dt.date, dt.datetime)):
                cell.number_format = "yyyy/m/d"
            elif isinstance(value, (int, float)):
                cell.number_format = "#,##0"

    _set_widths(ws, {"A": 7, "B": 15, "C": 9, "D": 14, "E": 13, "F": 13,
                     "G": 14, "H": 12, "I": 9, "J": 10, "K": 12, "L": 10,
                     "M": 9, "N": 22, "O": 8, "P": 11, "Q": 10, "R": 9})

    wb.save(path)
    wb.close()


def write_undelivered(path: str, rows: Sequence[UndeliveredRow]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = UNDELIVERED_SHEET

    headers = ["客户物料号", "产品编号", "出货数量", "到货时间",
               "惠州销售订单号", "P.O.", "客户", "供应商名称", "计量单位"]
    for col, text in enumerate(headers, start=1):
        ws.cell(row=1, column=col, value=text)
    _style_header(ws, len(headers))
    ws.freeze_panes = "A2"

    for i, item in enumerate(rows, start=2):
        values = [item.customer_pn, item.product_12nc, item.qty, item.eta,
                  item.so_no, item.po, item.customer, item.supplier, item.unit]
        for col, value in enumerate(values, start=1):
            cell = ws.cell(row=i, column=col, value=value)
            if isinstance(value, (dt.date, dt.datetime)):
                cell.number_format = "yyyy/m/d"
            elif isinstance(value, (int, float)):
                cell.number_format = "#,##0"

    _set_widths(ws, {"A": 20, "B": 16, "C": 11, "D": 13, "E": 20,
                     "F": 13, "G": 10, "H": 12, "I": 9})

    wb.save(path)
    wb.close()


def write_stock(path: str, rows: Sequence[StockRow]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = STOCK_SHEET

    # 第 1 行是业务标题（真实盘算表通常也有一行抬头），表头在第 2 行。
    # 读取方按表头文字定位，不依赖表头恰好落在第 1 行。
    title = ws.cell(row=1, column=1,
                    value="每周物料盘算（金鼎胜库存） 更新日期：2026-11-18")
    title.font = Font(bold=True, size=12)
    title.alignment = LEFT

    headers = ["物料编码", "物料名称", "金鼎胜库存数量", "供应商未交货", "备注"]
    for col, text in enumerate(headers, start=1):
        ws.cell(row=2, column=col, value=text)
    _style_header(ws, len(headers), row=2)
    ws.freeze_panes = "A3"

    for i, row in enumerate(rows, start=3):
        ws.cell(row=i, column=1, value=row.pn)
        ws.cell(row=i, column=2, value=row.name)
        c3 = ws.cell(row=i, column=3, value=row.qty)
        c3.number_format = "#,##0"
        c4 = ws.cell(row=i, column=4, value=row.in_transit)
        c4.number_format = "#,##0"
        ws.cell(row=i, column=5, value=row.note)

    _set_widths(ws, {"A": 20, "B": 34, "C": 16, "D": 14, "E": 30})

    wb.save(path)
    wb.close()


def write_side_files(out_dir: str) -> None:
    """Excel 锁文件 + 0 字节文件：让界面/导入器必须正确忽略它们。"""
    with open(os.path.join(out_dir, LOCK_FILE), "wb") as handle:
        handle.write(b"GMR demo lock\n")
    with open(os.path.join(out_dir, EMPTY_FILE), "wb"):
        pass


# ---------------------------------------------------------------------------
# 摘要
# ---------------------------------------------------------------------------
def _fmt_size(size: int) -> str:
    if size >= 1024:
        return f"{size / 1024:.1f} KB"
    return f"{size} B"


def _configure_stdout() -> None:
    """被管道/日志捕获时强制 UTF-8，避免中文摘要变乱码。"""
    try:
        if not sys.stdout.isatty():
            sys.stdout.reconfigure(encoding="utf-8")
    except (AttributeError, OSError):
        pass


# ---------------------------------------------------------------------------
# 入口
# ---------------------------------------------------------------------------
DEMO_FILES: Dict[str, str] = {
    "gmr": GMR_FILE,
    "fcst": FCST_FILE,
    "orders": ORDERS_FILE,
    "undelivered": UNDELIVERED_FILE,
    "stock": STOCK_FILE,
}


def build(out_dir: str, seed: int = 47) -> List[str]:
    """生成整套演示数据，返回人类可读的摘要行。"""
    out_dir = os.path.abspath(os.path.expanduser(out_dir))
    os.makedirs(out_dir, exist_ok=True)

    rng = random.Random(seed)
    mats = build_materials()
    gmr_weeks = _weeks(GMR_FIRST_WEEK, GMR_WEEK_COUNT)
    fcst_weeks = _weeks(FCST_FIRST_WEEK, FCST_WEEK_COUNT)

    # 自检：周窗口必须与 GMR / FCST 的约定一致
    if len(gmr_weeks) != GMR_WEEK_COUNT or gmr_weeks[-1] != FCST_LAST_WEEK:
        raise RuntimeError("周序列自检失败：GMR 周窗口不是 WK2530 → WK2745")
    if len(fcst_weeks) != FCST_WEEK_COUNT or fcst_weeks[-1] != FCST_LAST_WEEK:
        raise RuntimeError("周序列自检失败：FCST 周窗口不是 W39 2026 → W45 2027")
    if (2026, 53) not in gmr_weeks or (2026, 53) not in fcst_weeks:
        raise RuntimeError("周序列自检失败：2026 年第 53 周缺失")

    stock_rows, stock_by_pn = build_stock(rng, mats)
    gmr_series = build_gmr_series(rng, mats, stock_by_pn, gmr_weeks)
    fcst_specs = build_fcst(rng, mats)
    order_rows = build_orders(rng, mats)
    undelivered_rows = build_undelivered(rng, mats)

    write_gmr(os.path.join(out_dir, GMR_FILE), mats, gmr_series, gmr_weeks)
    write_fcst(os.path.join(out_dir, FCST_FILE), fcst_specs, fcst_weeks)
    write_orders(os.path.join(out_dir, ORDERS_FILE), order_rows)
    write_undelivered(os.path.join(out_dir, UNDELIVERED_FILE), undelivered_rows)
    write_stock(os.path.join(out_dir, STOCK_FILE), stock_rows)
    write_side_files(out_dir)

    power = sum(1 for m in mats if m.power)
    return [
        f"{GMR_FILE}：{len(mats)} 组物料（{power} 电源 + {len(mats)-power} 配件），"
        f"{len(gmr_weeks)} 周 {_gmr_label(gmr_weeks[0])}–{_gmr_label(gmr_weeks[-1])}",
        f"{FCST_FILE}：{len(fcst_specs)} 个 12NC × {len(fcst_weeks)} 周"
        f"（含 {len(ORPHAN_12NCS)} 个未归类 12NC）",
        f"{ORDERS_FILE}：{len(order_rows)} 行（含『处理中』『待定』空 SKU 等脏值）",
        f"{UNDELIVERED_FILE}：{len(undelivered_rows)} 行",
        f"{STOCK_FILE}：{len(stock_rows)} 行（含 1 行重复 P/N）",
    ]


def install_demo(store, seed: int = 47) -> List[str]:
    """生成演示数据并登记进 DataStore（界面一键试用）。"""
    work = os.path.join(store.root, ".demo")
    notes = build(work, seed)
    for kind, name in DEMO_FILES.items():
        src = os.path.join(work, name)
        if os.path.exists(src):
            store.assign(kind, src, name)
    return notes


def main(argv: Optional[Sequence[str]] = None) -> int:
    _configure_stdout()
    parser = argparse.ArgumentParser(
        prog="make_demo_data",
        description="生成 GMR 供需管理工具的演示数据（全部为虚构数据）")
    parser.add_argument("--out", default="../demo-data",
                        help="输出目录，不存在会自动创建（默认 ../demo-data）")
    parser.add_argument("--seed", type=int, default=47,
                        help="随机种子，保证输出可复现（默认 47）")
    parser.add_argument("--quiet", action="store_true", help="只打印摘要行")
    args = parser.parse_args(argv)

    out_dir = os.path.abspath(os.path.expanduser(args.out))
    notes = build(out_dir, args.seed)
    print(f"演示数据已生成：{out_dir}（种子 {args.seed}）")
    if not args.quiet:
        for line in notes:
            print("  ·", line)
        print(f'\n启动验证：python -m gmr_core.cli serve --data "{out_dir}"')
    else:
        for line in notes:
            print(line)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
