"""数据读取（ingest）—— 表头驱动，不依赖固定列号与固定 sheet 名。

三条原则：
    1. 找 sheet：按关键字模糊匹配（"订单总表-20260224" → 含"订单总表"即命中）；
    2. 找列：按表头文字匹配（支持别名），列顺序变了也能读；
    3. 读不到的东西进 warnings / diagnostics，绝不静默丢。
"""
from __future__ import annotations

import os
import re
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple

import openpyxl

from .normalize import (model_family, norm_12nc, norm_date, norm_pn,
                        norm_region, norm_text, split_12nc_cell, split_pns)
from .week import WeekKey, parse_week

__all__ = [
    "Warning_", "Material", "OrderLine", "UndeliveredLine", "FcstBook",
    "Diag", "load_gmr_master", "load_fcst", "load_orders_833",
    "load_undelivered", "load_stock", "read_gmr_weeks", "probe_file",
    "KF_UNCONSTR",
]

# ---------------------------------------------------------------------------
@dataclass
class Warning_:
    level: str          # block / warn / info
    source: str
    where: str
    message: str


@dataclass
class Diag:
    """一份文件的解析诊断，给界面展示用。"""
    path: str
    kind: str = ""
    sheet: str = ""
    header_row: int = 0
    data_rows: int = 0
    fields: Dict[str, str] = field(default_factory=dict)   # 业务字段 -> 实际列名
    missing: List[str] = field(default_factory=list)       # 必需但没找到的字段
    notes: List[str] = field(default_factory=list)

    def as_dict(self) -> dict:
        return {"file": os.path.basename(self.path), "kind": self.kind,
                "sheet": self.sheet, "header_row": self.header_row,
                "rows": self.data_rows, "fields": self.fields,
                "missing": self.missing, "notes": self.notes}


# ---------------------------------------------------------------------------
# 通用工具：按关键字找 sheet、按表头找列
# ---------------------------------------------------------------------------
def _pick_sheet(wb, *keywords: str, fallback_index: int = 0):
    """按关键字模糊匹配 sheet 名；都不中就退回第 N 个。"""
    for name in wb.sheetnames:
        n = norm_text(name).lower()
        if any(k.lower() in n for k in keywords):
            return wb[name]
    return wb[wb.sheetnames[min(fallback_index, len(wb.sheetnames) - 1)]]


def _find_header(rows: List[Tuple], required: List[str], scan: int = 12) -> Optional[int]:
    """在前 N 行里找表头：所有 required 关键字都能在某一行的单元格里找到。"""
    for i, row in enumerate(rows[:scan]):
        cells = [norm_text(v).upper() for v in row if v is not None]
        if not cells:
            continue
        if all(any(req.upper() in c for c in cells) for req in required):
            return i
    return None


def _col(header: Tuple, *aliases: str, required: bool = True) -> Optional[int]:
    """按别名找列下标。"""
    for i, h in enumerate(header):
        hn = norm_text(h).upper().replace("\n", "")
        if not hn:
            continue
        for a in aliases:
            if a.upper() in hn:
                return i
    return None


def _find_label_col(rows: List[Tuple], hi: int) -> Optional[int]:
    """行标签列的表头是空的，按内容识别：某列连续出现 Order/Intake/Supply/Shortage。"""
    width = max((len(r) for r in rows[hi + 1:hi + 12]), default=0)
    for c in range(width):
        vals = {norm_text(r[c]) for r in rows[hi + 1:hi + 12] if c < len(r)}
        if "Order" in vals and "Shortage" in vals:
            return c
    return None


def _get(row: Tuple, idx: Optional[int], default=None):
    if idx is None or idx >= len(row):
        return default
    return row[idx]


def _read_rows(ws, max_rows: int = 20000, max_col: int = 200) -> List[Tuple]:
    return list(ws.iter_rows(min_row=1, max_row=min(ws.max_row, max_rows),
                             max_col=min(ws.max_column, max_col), values_only=True))


# ---------------------------------------------------------------------------
@dataclass
class Material:
    key: str
    pn: str
    pn_aliases: List[str]
    ph_12nc: str
    spec: str
    mtype: str
    manufacturer: str
    mpn: str
    moq: Optional[float]
    mpq: Optional[float]
    lt_weeks: Optional[float]
    usage: float
    id12ncs: List[str]
    manual: bool = False
    row: int = 0


@dataclass
class OrderLine:
    id12nc: str
    model: str
    family: Optional[str]
    region: str
    req_week: Optional[WeekKey]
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
    eta_week: Optional[WeekKey]
    eta_raw: str = ""
    so_no: str = ""
    po: str = ""


@dataclass
class FcstBook:
    data: Dict[str, Dict[str, Dict[WeekKey, float]]] = field(default_factory=dict)
    usage: Dict[str, float] = field(default_factory=dict)
    weeks: List[WeekKey] = field(default_factory=list)
    warnings: List[Warning_] = field(default_factory=list)

    @property
    def last_week(self) -> Optional[WeekKey]:
        return self.weeks[-1] if self.weeks else None

    def series(self, id12nc: str, key_figure: str) -> Dict[WeekKey, float]:
        return self.data.get(id12nc, {}).get(key_figure, {})


# ---------------------------------------------------------------------------
# GMR 表（物料主数据 + 导出模板）
# ---------------------------------------------------------------------------
_GMR_FIELDS = {
    "物料大类": (["TYPE"], ""),
    "P/N": (["P/N", "PN"], "pn"),
    "覆盖的 12NC": (["INCLUDING PRODUCT 12NC", "12NC"], "id12nc"),
    "规格描述": (["DESCRIPTION"], "spec"),
    "用量": (["TOTAL USAGE", "USAGE"], "usage"),
    "单位": (["UNIT"], ""),
    "供应商": (["MANUFACTURER"], "mfr"),
    "PH-12NC": (["PH-12NC"], "ph"),
    "厂内料号": (["MPN"], "mpn"),
    "MOQ": (["MOQ"], "moq"),
    "MPQ": (["MPQ"], "mpq"),
    "L/T": (["L/T"], "lt"),
    # 行标签列无表头，见 _find_label_col
}

_LABELS = ("Order", "Intake", "Supply", "Shortage")


def load_gmr_master(path: str, sheet: Optional[str] = None,
                    warnings: Optional[List[Warning_]] = None,
                    diag: Optional[Diag] = None) -> List[Material]:
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[sheet] if sheet and sheet in wb.sheetnames else _pick_sheet(wb, "gmr")
    rows = _read_rows(ws)
    wb.close()

    if diag is not None:
        diag.sheet = ws.title

    hi = _find_header(rows, ["P/N", "TOTAL USAGE"], scan=10) \
        or _find_header(rows, ["P/N"], scan=10)
    if hi is None:
        raise ValueError(f"{os.path.basename(path)}：找不到表头（需要含 P/N 与 Total Usage 的行）")
    header = rows[hi]
    if diag is not None:
        diag.header_row = hi + 1

    idx = {"行标签": _find_label_col(rows, hi)}
    if idx["行标签"] is not None and diag is not None:
        diag.fields["行标签"] = f"第 {idx['行标签']+1} 列（按内容识别）"
    elif diag is not None:
        diag.missing.append("行标签")
    for biz, (aliases, _key) in _GMR_FIELDS.items():
        c = _col(header, *aliases, required=False)
        idx[biz] = c
        if c is not None and diag is not None:
            diag.fields[biz] = norm_text(header[c])
        if c is None:
            if diag is not None:
                diag.missing.append(biz)
            if biz in ("P/N", "覆盖的 12NC", "行标签") and warnings is not None:
                warnings.append(Warning_("block", os.path.basename(path),
                                         f"表头第 {hi+1} 行", f"缺少必需列：{biz}"))

    out: List[Material] = []
    seen = set()
    for r in range(hi + 1, len(rows)):
        row = rows[r]
        label = norm_text(_get(row, idx["行标签"]))
        if label not in _LABELS:
            continue
        if label != "Order":
            continue
        pns = split_pns(_get(row, idx["P/N"]))
        ph = norm_12nc(_get(row, idx["PH-12NC"]))
        pn = pns[0] if pns else ""
        m = Material(
            key=f"{pn}|{ph}", pn=pn, pn_aliases=pns[1:], ph_12nc=ph,
            spec=norm_text(_get(row, idx["规格描述"])),
            mtype=norm_text(_get(row, idx["物料大类"])),
            manufacturer=norm_text(_get(row, idx["供应商"])),
            mpn=norm_text(_get(row, idx["厂内料号"])),
            moq=_get(row, idx["MOQ"]), mpq=_get(row, idx["MPQ"]),
            lt_weeks=_get(row, idx["L/T"]),
            usage=float(_get(row, idx["用量"], 1) or 1),
            id12ncs=split_12nc_cell(_get(row, idx["覆盖的 12NC"])),
            row=r + 1,
        )
        if not m.pn and warnings is not None:
            warnings.append(Warning_("warn", os.path.basename(path), f"第 {r+1} 行",
                                     "物料无 P/N，用 PH-12NC 作标识"))
        if m.key in seen and warnings is not None:
            warnings.append(Warning_("info", os.path.basename(path), f"第 {r+1} 行",
                                     f"主键重复 {m.key}（国内版/越南版各自独立）"))
        seen.add(m.key)
        out.append(m)

    if diag is not None:
        diag.data_rows = len(out)
    return out


def read_gmr_weeks(path: str, sheet: Optional[str] = None) -> List[WeekKey]:
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = wb[sheet] if sheet and sheet in wb.sheetnames else _pick_sheet(wb, "gmr")
    hdr = next(ws.iter_rows(min_row=1, max_row=1, max_col=400, values_only=True))
    wb.close()
    return [w for w in (parse_week(h) for h in hdr) if w]


# ---------------------------------------------------------------------------
# 客户预测
# ---------------------------------------------------------------------------
KF_UNCONSTR = "Vendor Intake Plan - Unconstr - Snapshot"
KF_ORDER = "Production Requested (Vendor)"
KF_CONFIRMED = "Production Confirmed"
KF_SUPPLIER = "Vendor Intake Plan - Supplier Input"
KF_BALANCE = "BALANCE"


def _canon_kf(raw: str) -> str:
    s = norm_text(raw).replace("\u2013", "-").replace("\u2014", "-")
    s = re.sub(r"\s*\(\s*[Nn]\s*\)\s*$", "", s)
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


_FCST_FIELDS = {
    "产品 12NC": ["PRODUCT ID"],
    "品名": ["PRODUCT DESCRIPTION"],
    "单位换算": ["BASE UOM TO PCE", "UOM TO PCE"],
    "指标": ["KEY FIGURE"],
}


def load_fcst(path: str, sheet: Optional[str] = None,
              diag: Optional[Diag] = None) -> FcstBook:
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = wb[sheet] if sheet and sheet in wb.sheetnames else _pick_sheet(wb, "intake plan", "intake")
    rows = _read_rows(ws, max_rows=20000, max_col=120)
    title = ws.title
    wb.close()

    if diag is not None:
        diag.sheet = title

    hi = _find_header(rows, ["PRODUCT ID", "KEY FIGURE"], scan=12)
    if hi is None:
        raise ValueError(f"{os.path.basename(path)}：找不到表头（需要含 Product ID 与 Key Figure 的行）")
    header = rows[hi]
    if diag is not None:
        diag.header_row = hi + 1

    ci = {}
    for biz, aliases in _FCST_FIELDS.items():
        c = _col(header, *aliases, required=False)
        ci[biz] = c
        if c is not None and diag is not None:
            diag.fields[biz] = norm_text(header[c])
        if c is None and diag is not None:
            diag.missing.append(biz)

    week_cols = [(w, j) for j, h in enumerate(header) if (w := parse_week(h))]
    book = FcstBook(weeks=[w for w, _ in week_cols])
    if diag is not None:
        diag.notes.append(f"识别到 {len(week_cols)} 个周列"
                          + (f"（{book.weeks[0].iso()} → {book.last_week.iso()}）" if book.weeks else ""))

    n = 0
    for r in rows[hi + 1:]:
        nc = norm_12nc(_get(r, ci["产品 12NC"]))
        if not nc:
            continue
        kf = _canon_kf(_get(r, ci["指标"]))
        if not kf:
            continue
        conv = _get(r, ci["单位换算"])
        try:
            book.usage.setdefault(nc, float(conv) if conv else 1.0)
        except (TypeError, ValueError):
            book.usage.setdefault(nc, 1.0)
        series = book.data.setdefault(nc, {}).setdefault(kf, {})
        for w, j in week_cols:
            v = r[j] if j < len(r) else None
            if isinstance(v, (int, float)) and v:
                series[w] = series.get(w, 0.0) + float(v)
        n += 1

    if diag is not None:
        diag.data_rows = n
        diag.notes.append(f"覆盖 {len(book.data)} 个 12NC")
    return book


# ---------------------------------------------------------------------------
# 833 订单表
# ---------------------------------------------------------------------------
_833_FIELDS = {
    "序号": ["序号"],
    "要求入库交期": ["要求入库交期", "要求入库"],
    "PO": ["PO"],
    "客户 PO": ["CUSTOMER PO"],
    "目的地": ["目的地"],
    "SKU": ["SKU"],
    "数量": ["数量"],
    "型号": ["型号"],
    "地区": ["地区"],
    "订单状态": ["订单状态"],
}


def load_orders_833(path: str, sheet: Optional[str] = None,
                    diag: Optional[Diag] = None) -> Tuple[List[OrderLine], List[Warning_]]:
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = wb[sheet] if sheet and sheet in wb.sheetnames else _pick_sheet(wb, "订单总表", "订单")
    rows = _read_rows(ws, max_rows=20000, max_col=30)
    title = ws.title
    wb.close()

    if diag is not None:
        diag.sheet = title

    hi = _find_header(rows, ["SKU", "数量"], scan=10)
    if hi is None:
        raise ValueError(f"{os.path.basename(path)}：找不到表头（需要含 SKU 与 数量 的行）")
    header = rows[hi]
    if diag is not None:
        diag.header_row = hi + 1

    ci = {}
    for biz, aliases in _833_FIELDS.items():
        c = _col(header, *aliases, required=False)
        # "PO" 会误命中 "Customer PO"，单独修正
        if biz == "PO" and c is not None and "CUSTOMER" in norm_text(header[c]).upper():
            c = next((i for i, h in enumerate(header)
                      if norm_text(h).upper().strip() == "PO"), c)
        ci[biz] = c
        if c is not None and diag is not None:
            diag.fields[biz] = norm_text(header[c])
        if c is None and diag is not None:
            diag.missing.append(biz)

    out: List[OrderLine] = []
    warns: List[Warning_] = []
    for i, r in enumerate(rows[hi + 1:], start=hi + 2):
        if _get(r, ci["序号"]) is None:
            continue
        nc = norm_12nc(_get(r, ci["SKU"]))
        if not nc:
            warns.append(Warning_("warn", os.path.basename(path), f"第 {i} 行", "SKU 为空"))
            continue
        qty = _get(r, ci["数量"])
        if not isinstance(qty, (int, float)):
            warns.append(Warning_("warn", os.path.basename(path), f"第 {i} 行",
                                  f"数量非数值：{qty!r}"))
            continue
        raw_date = _get(r, ci["要求入库交期"])
        d = norm_date(raw_date)
        wk = parse_week(d) if d else None
        if wk is None:
            warns.append(Warning_("warn", os.path.basename(path), f"第 {i} 行",
                                  f"要求入库交期无法解析：{raw_date!r}"))
        model_raw = _get(r, ci["型号"])
        out.append(OrderLine(
            id12nc=nc, model=norm_text(model_raw), family=model_family(model_raw),
            region=norm_region(_get(r, ci["地区"])), req_week=wk, qty=float(qty),
            po=norm_text(_get(r, ci["PO"])), customer_po=norm_text(_get(r, ci["客户 PO"])),
            dest=norm_text(_get(r, ci["目的地"])),
            status_raw=norm_text(_get(r, ci["订单状态"])),
        ))
    if diag is not None:
        diag.data_rows = len(out)
    return out, warns


# ---------------------------------------------------------------------------
# 未交货订单
# ---------------------------------------------------------------------------
_UNDEL_FIELDS = {
    "客户物料号": ["客户物料号"],
    "产品编号": ["产品编号"],
    "出货数量": ["出货数量"],
    "到货时间": ["到货时间"],
    "销售订单号": ["惠州销售订单号", "销售订单号"],
    "P.O.": ["P.O.", "PO"],
}


def load_undelivered(path: str, sheet: Optional[str] = None,
                     diag: Optional[Diag] = None) -> Tuple[List[UndeliveredLine], List[Warning_]]:
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = wb[sheet] if sheet and sheet in wb.sheetnames else wb[wb.sheetnames[0]]
    rows = _read_rows(ws, max_rows=5000, max_col=20)
    title = ws.title
    wb.close()

    if diag is not None:
        diag.sheet = title

    hi = _find_header(rows, ["客户物料号"], scan=10) or _find_header(rows, ["出货数量"], scan=10)
    if hi is None:
        raise ValueError(f"{os.path.basename(path)}：找不到表头（需要含 客户物料号 / 出货数量 的行）")
    header = rows[hi]
    if diag is not None:
        diag.header_row = hi + 1

    ci = {}
    for biz, aliases in _UNDEL_FIELDS.items():
        c = _col(header, *aliases, required=False)
        ci[biz] = c
        if c is not None and diag is not None:
            diag.fields[biz] = norm_text(header[c])
        if c is None and diag is not None:
            diag.missing.append(biz)

    out: List[UndeliveredLine] = []
    warns: List[Warning_] = []
    for i, r in enumerate(rows[hi + 1:], start=hi + 2):
        pn = norm_pn(_get(r, ci["客户物料号"]))
        qty = _get(r, ci["出货数量"])
        if not pn or not isinstance(qty, (int, float)):
            continue
        raw_eta = _get(r, ci["到货时间"])
        d = norm_date(raw_eta)
        wk = parse_week(d) if d else None
        if wk is None:
            warns.append(Warning_("warn", os.path.basename(path), f"第 {i} 行",
                                  f"到货时间非日期：{raw_eta!r}（不计入 Supply）"))
        out.append(UndeliveredLine(
            pn=pn, id12nc=norm_12nc(_get(r, ci["产品编号"])), qty=float(qty),
            eta_week=wk, eta_raw=norm_text(raw_eta),
            so_no=norm_text(_get(r, ci["销售订单号"])), po=norm_text(_get(r, ci["P.O."])),
        ))
    if diag is not None:
        diag.data_rows = len(out)
    return out, warns


# ---------------------------------------------------------------------------
# 每周物料盘算（Stock）
# ---------------------------------------------------------------------------
def load_stock(path: str, sheet: Optional[str] = None,
               diag: Optional[Diag] = None) -> Dict[str, float]:
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    ws = wb[sheet] if sheet and sheet in wb.sheetnames else wb[wb.sheetnames[0]]
    rows = _read_rows(ws, max_rows=500, max_col=10)
    title = ws.title
    wb.close()

    if diag is not None:
        diag.sheet = title

    hi = _find_header(rows, ["物料编码"], scan=10)
    if hi is None:
        raise ValueError(f"{os.path.basename(path)}：找不到表头（需要含 物料编码 的行）")
    header = rows[hi]
    if diag is not None:
        diag.header_row = hi + 1

    c_pn = _col(header, "物料编码", "物料代码", required=False)
    c_stock = _col(header, "金鼎胜库存", "库存数量", "库存", required=False)
    if diag is not None:
        if c_pn is not None:
            diag.fields["物料编码"] = norm_text(header[c_pn])
        if c_stock is not None:
            diag.fields["库存数量"] = norm_text(header[c_stock])
        for biz, c in (("物料编码", c_pn), ("库存数量", c_stock)):
            if c is None:
                diag.missing.append(biz)

    out: Dict[str, float] = {}
    for r in rows[hi + 1:]:
        pn = norm_pn(_get(r, c_pn))
        qty = _get(r, c_stock)
        if pn and isinstance(qty, (int, float)):
            out[pn] = out.get(pn, 0.0) + float(qty)
    if diag is not None:
        diag.data_rows = len(out)
    return out


# ---------------------------------------------------------------------------
# 探测：导入时先看这文件到底是什么、字段对不对得上
# ---------------------------------------------------------------------------
PROBE_REQUIRED = {
    "gmr": ["P/N"],
    "fcst": ["PRODUCT ID", "KEY FIGURE"],
    "orders": ["SKU", "数量"],
    "undelivered": ["客户物料号"],
    "stock": ["物料编码"],
}


def probe_file(path: str, kind: Optional[str] = None) -> Diag:
    """打开文件探测类型与表头，供导入预览使用（不解析数据）。"""
    d = Diag(path=path)
    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    try:
        sheets = wb.sheetnames
        best = None
        for k, req in PROBE_REQUIRED.items():
            if kind and k != kind:
                continue
            for sname in sheets:
                ws = wb[sname]
                rows = _read_rows(ws, max_rows=12, max_col=30)
                hi = _find_header(rows, req, scan=12)
                if hi is not None:
                    best = (k, sname, hi, rows[hi], ws)
                    break
            if best:
                break
        if not best:
            d.kind = kind or ""
            d.notes.append("无法从表头识别类型（可能是别的表格，或表头被改过）")
            return d
        k, sname, hi, header, ws = best
        d.kind = k
        d.sheet = sname
        d.header_row = hi + 1
        # 统计有效行数
        cnt = 0
        for r in ws.iter_rows(min_row=hi + 2, max_row=min(ws.max_row, 20000),
                              max_col=5, values_only=True):
            if any(v is not None for v in r):
                cnt += 1
        d.data_rows = cnt
        d.fields = {str(h).strip(): "第 %d 列" % (i + 1)
                    for i, h in enumerate(header) if h}
    finally:
        wb.close()
    return d
