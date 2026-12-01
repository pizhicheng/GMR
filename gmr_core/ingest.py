"""数据读取（ingest）—— 把 5 类 Excel 读成规范结构。

设计原则：
    1. 只读不写（原文件永远不改）；
    2. 任何识别不了的值都进 warnings，不静默丢弃；
    3. 所有日期/周一律转成 WeekKey 后再参与计算。
"""
from __future__ import annotations

import os
import re
from dataclasses import dataclass, field
from typing import Dict, Iterable, List, Optional, Tuple

import openpyxl

from .normalize import (norm_12nc, norm_model, norm_pn, norm_region,
                        norm_text, split_12nc_cell, split_pns)
from .week import WeekKey, parse_week

__all__ = [
    "Warning_", "Material", "OrderLine", "UndeliveredLine",
    "FcstBook", "load_gmr_master", "load_fcst", "load_orders_833",
    "load_undelivered", "load_stock",
]


# ---------------------------------------------------------------------------
@dataclass
class Warning_:
    level: str          # block / warn / info
    source: str         # 文件名
    where: str          # 行/列定位
    message: str


@dataclass
class Material:
    """GMR 表的一组物料（4 行 = 1 个 Material）。"""
    key: str                        # "{pn}|{ph_12nc}"
    pn: str
    pn_aliases: List[str]
    ph_12nc: str
    spec: str                       # 描述，如 IP20欧规20WCE
    mtype: str                      # 物料大类
    manufacturer: str
    mpn: str
    moq: Optional[float]
    mpq: Optional[float]
    lt_weeks: Optional[float]
    usage: float
    id12ncs: List[str]              # F 列覆盖的成品 12NC
    manual: bool = False            # 越南版：四个数人工维护
    row: int = 0                    # 在 GMR 表中的起始行（导出时原位写回）


@dataclass
class OrderLine:
    id12nc: str
    model: str
    family: Optional[str]
    region: str
    req_week: Optional[WeekKey]     # 要求入库交期
    qty: float
    po: str = ""
    customer_po: str = ""
    dest: str = ""
    status_raw: str = ""


@dataclass
class UndeliveredLine:
    pn: str
    id12nc: str
    qty: float
    eta_week: Optional[WeekKey]     # 到货时间；'处理中' -> None
    eta_raw: str = ""
    so_no: str = ""
    po: str = ""


@dataclass
class FcstBook:
    """客户预测：{12nc: {key_figure: {WeekKey: qty}}}"""
    data: Dict[str, Dict[str, Dict[WeekKey, float]]] = field(default_factory=dict)
    usage: Dict[str, float] = field(default_factory=dict)     # 12NC -> BaseUOM2PCE
    weeks: List[WeekKey] = field(default_factory=list)
    warnings: List[Warning_] = field(default_factory=list)

    @property
    def last_week(self) -> Optional[WeekKey]:
        return self.weeks[-1] if self.weeks else None

    def series(self, id12nc: str, key_figure: str) -> Dict[WeekKey, float]:
        return self.data.get(id12nc, {}).get(key_figure, {})


# ---------------------------------------------------------------------------
# GMR 表：既是输入（物料主数据）也是输出模板
# ---------------------------------------------------------------------------
_LABELS = ("Order", "Intake", "Supply", "Shortage")
_COL = dict(type=4, pn=5, id12nc=6, desc=7, usage=8, unit=9, mfr=10,
            ph12nc=11, mpn=12, moq=13, mpq=14, lt=15, label=23)


def load_gmr_master(path: str, sheet: str = "WK47 GMR",
                    warnings: Optional[List[Warning_]] = None) -> List[Material]:
    """读取 GMR 表的物料主数据（每组取 Order 行）。"""
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[sheet]
    out: List[Material] = []
    for r in range(2, ws.max_row + 1):
        if norm_text(ws.cell(row=r, column=_COL["label"]).value) != "Order":
            continue
        pns = split_pns(ws.cell(row=r, column=_COL["pn"]).value)
        ph = norm_12nc(ws.cell(row=r, column=_COL["ph12nc"]).value)
        pn = pns[0] if pns else ""
        m = Material(
            key=f"{pn}|{ph}",
            pn=pn,
            pn_aliases=pns[1:],
            ph_12nc=ph,
            spec=norm_text(ws.cell(row=r, column=_COL["desc"]).value),
            mtype=norm_text(ws.cell(row=r, column=_COL["type"]).value),
            manufacturer=norm_text(ws.cell(row=r, column=_COL["mfr"]).value),
            mpn=norm_text(ws.cell(row=r, column=_COL["mpn"]).value),
            moq=ws.cell(row=r, column=_COL["moq"]).value,
            mpq=ws.cell(row=r, column=_COL["mpq"]).value,
            lt_weeks=ws.cell(row=r, column=_COL["lt"]).value,
            usage=float(ws.cell(row=r, column=_COL["usage"]).value or 1),
            id12ncs=split_12nc_cell(ws.cell(row=r, column=_COL["id12nc"]).value),
            row=r,
        )
        if not pn:
            warnings and warnings.append(Warning_(
                "warn", os.path.basename(path), f"r{r}", "物料无 P/N，用 PH-12NC 作标识"))
        if m.key in {x.key for x in out}:
            warnings and warnings.append(Warning_(
                "info", os.path.basename(path), f"r{r}",
                f"主键重复 {m.key}，将按独立物料处理（国内/越南版）"))
        out.append(m)
    wb.close()
    return out


def read_gmr_weeks(path: str, sheet: str = "WK47 GMR") -> List[WeekKey]:
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = wb[sheet]
    hdr = next(ws.iter_rows(min_row=1, max_row=1, max_col=400, values_only=True))
    wb.close()
    return [w for w in (parse_week(h) for h in hdr) if w]


# ---------------------------------------------------------------------------
# 客户预测 FCST
# ---------------------------------------------------------------------------
def _canon_kf(raw: str) -> str:
    """把真实表里五花八门的 Key Figure 名归一（含 (N)/(N-1) 后缀、全角/多空格、长横线）。"""
    s = norm_text(raw).replace("\u2013", "-").replace("\u2014", "-")
    s = re.sub(r"\s*\(\s*[Nn]\s*\)\s*$", "", s)      # 去掉结尾 (N)
    s = re.sub(r"\s*-\s*", " - ", s)
    low = s.lower()
    if "unconstr" in low:
        return KF_UNCONSTR
    if "production requested" in low:
        return KF_ORDER
    if "production confirmed" in low:
        return KF_CONFIRMED
    if "supplier input" in low:
        return KF_SUPPLIER
    if "balance" in low:
        return KF_BALANCE
    return s


KF_UNCONSTR = "Vendor Intake Plan - Unconstr - Snapshot"
KF_ORDER = "Production Requested (Vendor)"
KF_CONFIRMED = "Production Confirmed"
KF_SUPPLIER = "Vendor Intake Plan - Supplier Input"
KF_BALANCE = "BALANCE"


def load_fcst(path: str, sheet: str = "Intake Plan") -> FcstBook:
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = wb[sheet]
    rows = list(ws.iter_rows(min_row=1, max_row=min(ws.max_row, 20000),
                             max_col=90, values_only=True))
    wb.close()

    hdr_idx = next(i for i, r in enumerate(rows) if r and r[0] == "Version")
    hdr = rows[hdr_idx]
    week_cols: List[Tuple[WeekKey, int]] = []
    for j, h in enumerate(hdr):
        w = parse_week(h)
        if w:
            week_cols.append((w, j))

    book = FcstBook(weeks=[w for w, _ in week_cols])
    for r in rows[hdr_idx + 1:]:
        if not r or not r[3]:
            continue
        nc = norm_12nc(r[3])
        if not nc:
            continue
        kf = _canon_kf(r[9])
        if not kf:
            continue
        conv = r[6]
        try:
            book.usage.setdefault(nc, float(conv) if conv else 1.0)
        except (TypeError, ValueError):
            book.usage.setdefault(nc, 1.0)
        series = book.data.setdefault(nc, {}).setdefault(kf, {})
        for w, j in week_cols:
            v = r[j]
            if isinstance(v, (int, float)) and v:
                series[w] = series.get(w, 0.0) + float(v)
    return book


# ---------------------------------------------------------------------------
# 833 订单表
# ---------------------------------------------------------------------------
_833_COL = dict(seq=1, order_date=2, req_date=3, priority=4, transport=5,
                status=6, prod_no=7, po=8, cust_po=9, dest=10, sku=11,
                qty=12, model=16, length=17, region=18)


def load_orders_833(path: str, sheet: str = "订单总表-20260224") -> Tuple[List[OrderLine], List[Warning_]]:
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = wb[sheet]
    out: List[OrderLine] = []
    warns: List[Warning_] = []
    for i, r in enumerate(ws.iter_rows(min_row=3, max_row=min(ws.max_row, 20000),
                                       max_col=20, values_only=True), start=3):
        if r[_833_COL["seq"] - 1] is None:
            continue
        nc = norm_12nc(r[_833_COL["sku"] - 1])
        if not nc:
            warns.append(Warning_("warn", os.path.basename(path), f"r{i}", "SKU 为空"))
            continue
        qty = r[_833_COL["qty"] - 1]
        if not isinstance(qty, (int, float)):
            warns.append(Warning_("warn", os.path.basename(path), f"r{i}",
                                  f"数量非数值：{qty!r}"))
            continue
        from .normalize import norm_date
        d = norm_date(r[_833_COL["req_date"] - 1])
        wk = parse_week(d) if d else None
        if wk is None:
            warns.append(Warning_("warn", os.path.basename(path), f"r{i}",
                                  f"要求入库交期无法解析：{r[_833_COL['req_date'] - 1]!r}"))
        model_raw = r[_833_COL["model"] - 1]
        from .normalize import model_family
        out.append(OrderLine(
            id12nc=nc,
            model=norm_text(model_raw),
            family=model_family(model_raw),
            region=norm_region(r[_833_COL["region"] - 1]),
            req_week=wk,
            qty=float(qty),
            po=norm_text(r[_833_COL["po"] - 1]),
            customer_po=norm_text(r[_833_COL["cust_po"] - 1]),
            dest=norm_text(r[_833_COL["dest"] - 1]),
            status_raw=norm_text(r[_833_COL["status"] - 1]),
        ))
    wb.close()
    return out, warns


# ---------------------------------------------------------------------------
# 未交货订单（Supply 来源）
# ---------------------------------------------------------------------------
def load_undelivered(path: str) -> Tuple[List[UndeliveredLine], List[Warning_]]:
    from .normalize import norm_date
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = wb[wb.sheetnames[0]]
    out: List[UndeliveredLine] = []
    warns: List[Warning_] = []
    for i, r in enumerate(ws.iter_rows(min_row=2, max_row=min(ws.max_row, 5000),
                                       max_col=11, values_only=True), start=2):
        if r[0] is None and r[6] is None:
            continue
        pn = norm_pn(r[6])
        qty = r[8]
        if not pn or not isinstance(qty, (int, float)):
            continue
        raw_eta = r[9]
        d = norm_date(raw_eta)
        wk = parse_week(d) if d else None
        if wk is None:
            warns.append(Warning_("warn", os.path.basename(path), f"r{i}",
                                  f"到货时间非日期：{raw_eta!r}（不计入 Supply）"))
        out.append(UndeliveredLine(
            pn=pn, id12nc=norm_12nc(r[5]), qty=float(qty),
            eta_week=wk, eta_raw=norm_text(raw_eta),
            so_no=norm_text(r[2]), po=norm_text(r[3]),
        ))
    wb.close()
    return out, warns


# ---------------------------------------------------------------------------
# 每周物料盘算（Stock 来源）
# ---------------------------------------------------------------------------
def load_stock(path: str) -> Dict[str, float]:
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = wb[wb.sheetnames[0]]
    out: Dict[str, float] = {}
    for r in ws.iter_rows(min_row=2, max_row=min(ws.max_row, 500), max_col=4, values_only=True):
        pn = norm_pn(r[0])
        qty = r[2]
        if pn and isinstance(qty, (int, float)):
            out[pn] = out.get(pn, 0.0) + float(qty)
    wb.close()
    return out
