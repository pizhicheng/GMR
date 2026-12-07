"""数据读取（ingest）—— 表头驱动，不依赖固定列号与固定 sheet 名。

三条原则：
    1. 找 sheet：按关键字模糊匹配（"订单总表-20260224" → 含"订单总表"即命中）；
    2. 找列：按表头文字匹配（支持别名，精确匹配优先，一列只归属一个字段）；
    3. 读不到的东西进 ProblemBag / Diag，绝不静默丢。

鲁棒性约定（v1.1 重写）：
    * 每个 loader 只对"结构性问题"抛 IngestError（表头找不到 / 必需列缺失 / 打不开），
      由 server 转成 block 问题并继续加载其它文件，避免一个坏文件拖死整个流程；
    * 行级脏值（日期认不出、数量非数字、SKU 为空）一律转成 warn 问题并带行号；
    * 数量、用量、MOQ 等数值字段统一走 to_number，不再让 float() 崩掉整次导入。
"""
from __future__ import annotations

import os
import re
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Tuple

import openpyxl

from .normalize import (model_family, norm_12nc, norm_date, norm_pn,
                        norm_region, norm_text, split_12nc_cell, split_pns,
                        to_number)
from .problems import Problem, ProblemBag
from .rules import INTAKE_EXTRAS, match_intake_extra, match_manual_rule
from .week import WeekKey, parse_week

__all__ = [
    "IngestError", "Material", "OrderLine", "UndeliveredLine", "FcstBook",
    "Diag", "KIND_LABEL", "KIND_ORDER", "load_gmr_master", "load_fcst",
    "load_orders_833", "load_undelivered", "load_stock", "read_gmr_weeks",
    "probe_file", "detect_kind_by_name", "KF_UNCONSTR", "KF_ORDER",
]

KIND_LABEL = {
    "gmr": "GMR 表",
    "fcst": "客户预测 FCST",
    "orders": "833 订单表",
    "undelivered": "未交货订单",
    "stock": "每周物料盘算",
}
KIND_ORDER = ("gmr", "fcst", "orders", "undelivered", "stock")

# 上限保护：再离谱的表也不会把内存吃光
MAX_ROWS = {"gmr": 4000, "fcst": 20000, "orders": 20000,
            "undelivered": 20000, "stock": 5000}
MAX_COLS = {"gmr": 400, "fcst": 200, "orders": 40,
            "undelivered": 30, "stock": 20}


class IngestError(Exception):
    """结构性问题：这份文件没法用。level 固定 block，但保留扩展。"""

    def __init__(self, message: str, hint: str = "", level: str = "block"):
        super().__init__(message)
        self.message = message
        self.hint = hint
        self.level = level


# ---------------------------------------------------------------------------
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
    problems: List[Problem] = field(default_factory=list)
    size: int = 0
    mtime: float = 0.0

    @property
    def level(self) -> str:
        # 没有文件就是 missing —— 否则界面会把空报告当成"已导入"（试过，会被用户抓到）
        if not self.path or not os.path.exists(self.path):
            return "missing"
        lv = [p.level for p in self.problems] + \
             (["block"] if self.missing else [])
        for cand in ("block", "warn", "info"):
            if cand in lv:
                return cand
        return "ok"

    def as_dict(self) -> dict:
        try:
            size = self.size or os.path.getsize(self.path)
        except OSError:
            size = self.size
        present = bool(self.path) and os.path.exists(self.path)
        return {
            "file": os.path.basename(self.path) if present else "",
            "kind": self.kind,
            "label": KIND_LABEL.get(self.kind, "未识别"),
            "sheet": self.sheet,
            "header_row": self.header_row,
            "rows": self.data_rows,
            "fields": self.fields,
            "missing": self.missing,
            "notes": self.notes,
            "level": self.level,
            "present": present,
            "size": size,
            "problems": [p.as_dict() for p in self.problems],
        }


# ---------------------------------------------------------------------------
# 通用工具：按关键字找 sheet、按表头找列
# ---------------------------------------------------------------------------
def _pick_sheet(wb, *keywords: str, fallback_index: int = 0):
    """按关键字模糊匹配 sheet 名；都不中就退回第 N 个。"""
    try:
        names = list(wb.sheetnames)
    except Exception:
        names = []
    if not names:
        raise IngestError("文件里没有任何工作表", hint="确认文件没有损坏、也不是加密文件")
    for name in names:
        n = norm_text(name).lower()
        if any(k.lower() in n for k in keywords):
            return wb[name]
    return wb[names[min(fallback_index, len(names) - 1)]]


def _find_header(rows: List[Tuple], required: List[str], scan: int = 12
                 ) -> Optional[int]:
    """在前 N 行里找表头：所有 required 关键字都能在同一行找到。"""
    for i, row in enumerate(rows[:scan]):
        cells = [norm_text(v).upper() for v in row if v is not None]
        if not cells:
            continue
        if all(any(req.upper() in c for c in cells) for req in required):
            return i
    return None


def _col(header: Tuple, *aliases: str,
         claimed: Optional[set] = None) -> Optional[int]:
    """按别名找列：精确 > 前缀 > 包含；已经归属别的字段的列不再复用。

    这样 '数量' 不会误命中 '入库数量'，'PO' 不会误命中 'Customer PO'。
    """
    norm = []
    for i, h in enumerate(header):
        hn = norm_text(h).upper().replace("\n", "").strip()
        if hn:
            norm.append((i, hn))
    if not norm:
        return None
    upper = [a.upper() for a in aliases]
    free = (lambda i: i not in claimed) if claimed is not None else (lambda i: True)

    for i, hn in norm:                       # 1) 完全相同
        if free(i) and hn in upper:
            return i
    for i, hn in norm:                       # 2) 前缀
        if free(i) and any(hn.startswith(a) for a in upper if len(a) >= 3):
            return i
    for i, hn in norm:                       # 3) 包含
        if free(i) and any(a in hn for a in upper if len(a) >= 3):
            return i
    return None


def _find_label_col(rows: List[Tuple], hi: int) -> Optional[int]:
    """行标签列的表头是空的，按内容识别：某列连续出现 Order/Intake/Supply/Shortage。"""
    window = rows[hi + 1:hi + 40]
    width = max((len(r) for r in window), default=0)
    for c in range(width):
        vals = {norm_text(r[c]) for r in window if c < len(r)}
        if "Order" in vals and "Shortage" in vals:
            return c
    return None


def _get(row: Tuple, idx: Optional[int], default=None):
    if idx is None or idx >= len(row):
        return default
    return row[idx]


def _read_rows(ws, kind: str, max_rows: Optional[int] = None,
               max_col: Optional[int] = None) -> List[Tuple]:
    rows = min(ws.max_row or 0, max_rows or MAX_ROWS[kind])
    cols = min(ws.max_column or 0, max_col or MAX_COLS[kind])
    if rows <= 0 or cols <= 0:
        return []
    return list(ws.iter_rows(min_row=1, max_row=rows, max_col=cols,
                             values_only=True))


def _open(path: str, *, read_only: bool = True):
    if not path or not os.path.exists(path):
        raise IngestError(f"找不到文件：{os.path.basename(path or '')}",
                          hint="确认文件在数据目录里，或重新导入一次")
    if os.path.getsize(path) == 0:
        raise IngestError("文件是 0 字节（空文件）",
                          hint="重新下载/另存一次再导入")
    ext = os.path.splitext(path)[1].lower()
    if ext == ".xls":
        raise IngestError("不支持旧版 .xls 格式",
                          hint="用 Excel 另存为 .xlsx 后再导入")
    if ext not in (".xlsx", ".xlsm", ".xltx", ".xltm"):
        raise IngestError(f"不支持的格式：{ext or '无扩展名'}",
                          hint="只支持 .xlsx / .xlsm")
    try:
        return openpyxl.load_workbook(path, data_only=True, read_only=read_only)
    except PermissionError:
        raise IngestError("文件被占用，无法读取",
                          hint="先关闭正在打开这份文件的 Excel，再重试")
    except Exception as exc:   # zip 损坏 / 加密 / 不是 Excel
        raise IngestError(f"打不开这个 Excel：{type(exc).__name__}",
                          hint="确认不是加密文件、不是网页改名、没有损坏")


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
    needs_review: bool = False
    production: str = ""                  # domestic / vietnam
    template_key: str = ""                # 导出模板定位用的原始 P/N|PH-12NC
    manual_mode: str = ""                 # full / intake_only
    intake_from_12nc: str = ""
    manual_order: Dict[WeekKey, float] = field(default_factory=dict)
    manual_supply: Dict[WeekKey, float] = field(default_factory=dict)
    manual_stock: Optional[float] = None    # intake_only 人工组：GMR 表手工填写的 Stock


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
    priority_raw: str = ""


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
    desc: Dict[str, str] = field(default_factory=dict)
    warnings: List[Problem] = field(default_factory=list)
    # 按规则名 → 12NC → 周 → 原始数量（未乘用量），供 engine 叠加到指定物料 Intake
    extras: Dict[str, Dict[str, Dict[WeekKey, float]]] = field(default_factory=dict)
    extra_desc: Dict[str, Dict[str, str]] = field(default_factory=dict)

    @property
    def last_week(self) -> Optional[WeekKey]:
        return self.weeks[-1] if self.weeks else None

    def series(self, id12nc: str, key_figure: str) -> Dict[WeekKey, float]:
        return self.data.get(id12nc, {}).get(key_figure, {})


# ---------------------------------------------------------------------------
# GMR 表（物料主数据 + 导出模板）
# ---------------------------------------------------------------------------
_GMR_FIELDS = {
    "物料大类": ("TYPE",),
    "P/N": ("P/N", "PN", "物料编码"),
    "PH-12NC": ("PH-12NC", "PH 12NC"),
    "覆盖的 12NC": ("INCLUDING PRODUCT 12NC", "INCLUDING PRODUCT", "12NC"),
    "规格描述": ("DESCRIPTION", "描述"),
    "用量": ("TOTAL USAGE", "USAGE", "用量"),
    "单位": ("UNIT",),
    "供应商": ("MANUFACTURER", "供应商"),
    "厂内料号": ("MPN", "厂内料号"),
    "MOQ": ("MOQ",),
    "MPQ": ("MPQ",),
    "L/T": ("L/T", "LT", "LEAD TIME"),
    "Stock": ("Stock", "库存"),
}
_GMR_REQUIRED = ("P/N",)

_LABELS = ("Order", "Intake", "Supply", "Shortage")


def load_gmr_master(path: str, sheet: Optional[str] = None,
                    problems: Optional[ProblemBag] = None,
                    diag: Optional[Diag] = None) -> List[Material]:
    bag = problems if problems is not None else ProblemBag()
    name = os.path.basename(path)
    wb = _open(path, read_only=False)
    try:
        ws = wb[sheet] if sheet and sheet in wb.sheetnames else _pick_sheet(wb, "gmr")
        rows = _read_rows(ws, "gmr")
        title = ws.title
    finally:
        wb.close()

    if diag is not None:
        diag.sheet = title

    hi = _find_header(rows, ["P/N", "TOTAL USAGE"], scan=10)
    if hi is None:
        hi = _find_header(rows, ["P/N"], scan=10)
    if hi is None:
        raise IngestError(f"{name}：找不到表头",
                          hint="需要含 P/N 与 Total Usage 的表头行（前 10 行内）")
    header = rows[hi]
    if diag is not None:
        diag.header_row = hi + 1

    idx: Dict[str, Optional[int]] = {}
    claimed: set = set()
    idx["行标签"] = _find_label_col(rows, hi)
    if idx["行标签"] is not None:
        claimed.add(idx["行标签"])
        if diag is not None:
            diag.fields["行标签"] = f"第 {idx['行标签'] + 1} 列（按内容识别）"
    else:
        raise IngestError(f"{name}：找不到行标签列",
                          hint="这一列的表头是空的，内容应为 Order / Intake / Supply / Shortage")

    for biz, aliases in _GMR_FIELDS.items():
        c = _col(header, *aliases, claimed=claimed)
        idx[biz] = c
        if c is not None:
            claimed.add(c)
            if diag is not None:
                diag.fields[biz] = norm_text(header[c])
        else:
            if diag is not None:
                diag.missing.append(biz)
            if biz in _GMR_REQUIRED:
                bag.add("block", name, f"缺少必需列：{biz}", sheet=title,
                        column="/".join(aliases), hint="把表头改回原名，或在 ingest.py 的别名字典里补一项")
    if bag.has_block():
        raise IngestError(f"{name}：缺少必需列，无法建立物料主数据",
                          hint="至少需要 P/N 列；另外需要一列 Order/Intake/Supply/Shortage 行标签")

    week_cols: List[Tuple[WeekKey, int]] = []
    for j, h in enumerate(header):
        w = parse_week(h)
        if w:
            week_cols.append((w, j))

    out: List[Material] = []
    seen: Dict[str, tuple] = {}
    base_seen: Dict[str, str] = {}
    for r in range(hi + 1, len(rows)):
        row = rows[r]
        label = norm_text(_get(row, idx["行标签"]))
        if label != "Order":       # 只从 Order 行取物料主数据，其余三行是数据
            continue
        pns = split_pns(_get(row, idx["P/N"]))
        ph = norm_12nc(_get(row, idx["PH-12NC"]))
        pn = pns[0] if pns else ""
        if not pn and not ph:
            bag.add("warn", name, "有一组物料既没有 P/N 也没有 PH-12NC，已跳过",
                    sheet=title, row=r + 1, column="P/N",
                    hint="补齐主数据后重新导入；这一组的需求不会参与计算")
            continue

        usage = to_number(_get(row, idx["用量"]))
        if usage is None or usage <= 0:
            if usage is not None and usage < 0:
                bag.add("warn", name, f"用量为负数（{usage}），按 1 处理",
                        sheet=title, row=r + 1, column="用量")
            elif _get(row, idx["用量"]) not in (None, ""):
                bag.add("warn", name,
                        f"用量不是数字：{_get(row, idx['用量'])!r}，按 1 处理",
                        sheet=title, row=r + 1, column="用量")
            usage = 1.0

        spec = norm_text(_get(row, idx["规格描述"]))
        spec_low = spec.lower()
        production = "vietnam" if ("vietnam" in spec_low or "越南" in spec) else "domestic"
        rule = match_manual_rule(pn, ph, spec)
        base_key = f"{pn}|{ph}"
        prev_prod = base_seen.get(base_key)
        # 同一 P/N+PH-12NC 的国内/越南两行不能互相覆盖；内部 key 带产地后缀，
        # 导出仍用 template_key 定位原来的 GMR 行。
        key = f"{base_key}|{production}" if prev_prod and prev_prod != production else base_key

        manual_order: Dict[WeekKey, float] = {}
        manual_supply: Dict[WeekKey, float] = {}
        manual_stock: Optional[float] = None
        if rule and rule.mode == "intake_only":
            for offset, series in ((0, manual_order), (2, manual_supply)):
                rr = r + offset
                if rr >= len(rows):
                    continue
                if norm_text(_get(rows[rr], idx["行标签"])) != _LABELS[offset]:
                    continue
                for w, j in week_cols:
                    q = to_number(_get(rows[rr], j))
                    if q is not None:
                        series[w] = float(q)
            # 越南人工组的 Stock 也手工填写：取 GMR 表同一行的 Stock 汇总列，
            # 不再用每周物料盘算覆盖。空值按 0 处理并提示。
            sc = idx.get("Stock")
            if sc is not None:
                q = to_number(_get(row, sc))
                if q is not None:
                    manual_stock = float(q)
            if manual_stock is None:
                bag.add("warn", name, f"{pn or ph} 的 Stock 未手工填写，按 0 计算",
                        sheet=title, row=r + 1, column="Stock",
                        hint="越南人工组的 Stock 由 GMR 表手工维护，程序不会用每周物料盘算覆盖")

        m = Material(
            key=key, pn=pn, pn_aliases=pns[1:], ph_12nc=ph,
            spec=spec,
            mtype=norm_text(_get(row, idx["物料大类"])),
            manufacturer=norm_text(_get(row, idx["供应商"])),
            mpn=norm_text(_get(row, idx["厂内料号"])),
            moq=to_number(_get(row, idx["MOQ"])),
            mpq=to_number(_get(row, idx["MPQ"])),
            lt_weeks=to_number(_get(row, idx["L/T"])),
            usage=float(usage),
            id12ncs=split_12nc_cell(_get(row, idx["覆盖的 12NC"])),
            row=r + 1,
            manual=bool(rule),
            production=production,
            template_key=base_key,
            manual_mode=rule.mode if rule else "",
            intake_from_12nc=rule.intake_from_12nc if rule else "",
            manual_order=manual_order,
            manual_supply=manual_supply,
            manual_stock=manual_stock,
        )
        if not m.pn:
            m.needs_review = True
            bag.add("info", name,
                    f"物料没有 P/N，用 PH-12NC {m.ph_12nc} 作为标识（客户内部编码）",
                    sheet=title, row=r + 1, column="P/N",
                    hint="客户答复 Q3『忽略该组』，但为避免需求丢失这里保留并标记，请人工确认")
        if not m.id12ncs:
            bag.add("warn", name, f"{m.pn or m.ph_12nc} 没有覆盖任何 12NC，不会产生需求",
                    sheet=title, row=r + 1, column="覆盖的 12NC",
                    hint="在 GMR 表 F 列补上该物料对应的成品 12NC（换行分隔）")
        if m.key in seen:
            bag.add("info", name,
                    f"主键重复 {m.key}（第 {seen[m.key][0]} 行与第 {r + 1} 行）",
                    sheet=title, row=r + 1,
                    hint="同一 P/N+PH-12NC+产地的物料重复，后一组不会覆盖前一组")
        seen.setdefault(m.key, (r + 1, production))
        base_seen.setdefault(base_key, production)
        out.append(m)

    if not out:
        raise IngestError(f"{name}：没有读到任何物料",
                          hint="行标签列里应有 Order 行；确认 sheet 选对了")
    if diag is not None:
        diag.data_rows = len(out)
    return out


def read_gmr_weeks(path: str, sheet: Optional[str] = None) -> List[WeekKey]:
    """读 GMR 表第 1 行的周列（用于校验模板）。"""
    wb = _open(path, read_only=True)
    try:
        ws = wb[sheet] if sheet and sheet in wb.sheetnames else _pick_sheet(wb, "gmr")
        try:
            hdr = next(ws.iter_rows(min_row=1, max_row=1, max_col=400,
                                    values_only=True))
        except StopIteration:
            return []
    finally:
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

_FCST_FIELDS = {
    "产品 12NC": ("PRODUCT ID", "MATERIAL"),
    "品名": ("PRODUCT DESCRIPTION",),
    "单位换算": ("BASE UOM TO PCE", "UOM TO PCE"),
    "指标": ("KEY FIGURE",),
    # 真实 WK2649 文件的列头是带连字符的写法；旧样本可能没有这一列。
    "AG ID 名称": ("AG ID - NAME (RS)", "AG ID NAME (RS)", "AG ID-NAME (RS)",
                   "AG ID NAME", "AG ID - NAME"),
}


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


def load_fcst(path: str, sheet: Optional[str] = None,
              problems: Optional[ProblemBag] = None,
              diag: Optional[Diag] = None) -> FcstBook:
    bag = problems if problems is not None else ProblemBag()
    start = len(bag.items)
    name = os.path.basename(path)
    wb = _open(path, read_only=True)
    try:
        ws = wb[sheet] if sheet and sheet in wb.sheetnames else \
            _pick_sheet(wb, "intake plan", "intake")
        rows = _read_rows(ws, "fcst")
        title = ws.title
    finally:
        wb.close()

    if diag is not None:
        diag.sheet = title

    hi = _find_header(rows, ["PRODUCT ID", "KEY FIGURE"], scan=12)
    if hi is None:
        raise IngestError(f"{name}：找不到表头",
                          hint="需要含 Product ID 与 Key Figure 的表头行（前 12 行内）")
    header = rows[hi]
    if diag is not None:
        diag.header_row = hi + 1

    ci: Dict[str, Optional[int]] = {}
    claimed: set = set()
    for biz, aliases in _FCST_FIELDS.items():
        c = _col(header, *aliases, claimed=claimed)
        ci[biz] = c
        if c is not None:
            claimed.add(c)
            if diag is not None:
                diag.fields[biz] = norm_text(header[c])
        elif biz in ("产品 12NC", "指标") and diag is not None:
            diag.missing.append(biz)
    for biz in ("产品 12NC", "指标"):
        if ci.get(biz) is None:
            raise IngestError(f"{name}：缺少必需列「{biz}」",
                              hint="客户预测必须有 Product ID 与 Key Figure 两列")

    ag_col = ci.get("AG ID 名称")
    extras_hit = {r.name or "extra": 0 for r in INTAKE_EXTRAS}
    if INTAKE_EXTRAS and ag_col is None:
        bag.add("warn", name,
                "客户预测缺少「AG ID - Name (RS)」列，额外 Intake（如 CN）未计入",
                sheet=title,
                hint="确认导出的 FCST 是否含该列；兼容写法：AG ID - Name (RS) / AG ID Name (RS)")

    week_cols = [(w, j) for j, h in enumerate(header) if (w := parse_week(h))]
    if not week_cols:
        raise IngestError(f"{name}：表头里没有可识别的周列",
                          hint="周列应形如 W47 2026 / 2026W47；确认 sheet 选到了 Intake Plan")
    book = FcstBook(weeks=[w for w, _ in week_cols])
    if diag is not None:
        diag.notes.append(f"识别到 {len(week_cols)} 个周列"
                          f"（{book.weeks[0].gmr()} → {book.last_week.gmr()}）")

    n = numeric_cells = 0
    dirty: List[Problem] = []
    for i, r in enumerate(rows[hi + 1:], start=hi + 2):
        nc = norm_12nc(_get(r, ci["产品 12NC"]))
        if not nc:
            continue
        kf = _canon_kf(_get(r, ci["指标"]))
        if not kf:
            continue
        desc = norm_text(_get(r, ci["品名"]))
        if desc:
            book.desc.setdefault(nc, desc)
        ag = norm_text(_get(r, ag_col)) if ag_col is not None else ""
        extra_rule = match_intake_extra(ag, desc, kf)
        extra_key = extra_rule.name or "extra" if extra_rule else ""
        if extra_rule:
            extras_hit[extra_key] = extras_hit.get(extra_key, 0) + 1
        conv = to_number(_get(r, ci["单位换算"]))
        if conv is None or conv <= 0:
            if _get(r, ci["单位换算"]) not in (None, ""):
                bag.add("warn", name,
                        f"12NC {nc} 的单位换算不是正数：{_get(r, ci['单位换算'])!r}，按 1 处理",
                        sheet=title, row=i, column="Base UOM to PCE", dedupe=True)
            conv = 1.0
        book.usage.setdefault(nc, conv)
        series = book.data.setdefault(nc, {}).setdefault(kf, {})
        for w, j in week_cols:
            v = r[j] if j < len(r) else None
            num = to_number(v)
            if num is None:
                if v not in (None, ""):
                    dirty.append(Problem("warn", name,
                                         f"{w.gmr()} 的值不是数字：{str(v)[:20]!r}",
                                         sheet=title, row=i,
                                         column=str(header[j])[:20],
                                         hint="该格按 0 处理；请确认不是 #VALUE! 公式错误"))
                continue
            if num:
                series[w] = series.get(w, 0.0) + num
                numeric_cells += 1
                if extra_rule:
                    extra = book.extras.setdefault(extra_key, {}).setdefault(nc, {})
                    extra[w] = extra.get(w, 0.0) + num
                    book.extra_desc.setdefault(extra_key, {}).setdefault(nc, desc)
        n += 1

    if ag_col is not None:
        for rule in INTAKE_EXTRAS:
            key = rule.name or "extra"
            if not extras_hit.get(key):
                bag.add("warn", name,
                        f"额外 Intake 规则「{key}」没有命中任何行"
                        f"（AG ID={rule.ag_id_name}，Description 含 {rule.description_contains}）",
                        sheet=title,
                        hint="检查 FCST 的 AG ID 列与产品描述是否变化；本周该来源按 0 处理")

    if dirty:
        # 同类脏值只报前 20 条，避免刷屏
        by_msg: Dict[str, int] = {}
        for p in dirty[:20]:
            bag.items.append(p)
            by_msg[p.message] = by_msg.get(p.message, 0) + 1
        if len(dirty) > 20:
            bag.add("warn", name, f"还有 {len(dirty) - 20} 个非数字单元格未逐条列出",
                    sheet=title, hint="按 0 处理；建议在 Excel 里筛出错误值后修正")

    if n and not numeric_cells:
        raise IngestError(
            f"{name}：读到了 {n} 行指标，但所有周数量都是空的",
            hint="这份 xlsm 可能是公式生成的，Excel 没有保存计算结果；"
                 "用 Excel 打开后按 Ctrl+S 保存一次再导入")

    if diag is not None:
        diag.data_rows = n
        diag.notes.append(f"覆盖 {len(book.data)} 个 12NC")
    book.warnings.extend(bag.items[start:])
    return book


# ---------------------------------------------------------------------------
# 833 订单表
# ---------------------------------------------------------------------------
_833_FIELDS = {
    "序号": ("序号", "NO", "NO."),
    "要求入库交期": ("要求入库交期", "要求入库", "入库交期"),
    "客户 PO": ("CUSTOMER PO", "客户PO"),
    "PO": ("PO", "P/O", "采购订单号"),
    "目的地": ("目的地",),
    "SKU": ("SKU", "产品型号"),
    "数量": ("数量", "订单数量", "ORDER QTY", "QTY"),
    "型号": ("型号", "MODEL"),
    "地区": ("地区", "REGION"),
    "订单状态": ("订单状态", "状态"),
    "交货优先级": ("交货优先级", "交货优先", "DELIVERY PRIORITY"),
}
_833_REQUIRED = ("SKU", "数量", "要求入库交期")


def load_orders_833(path: str, sheet: Optional[str] = None,
                    problems: Optional[ProblemBag] = None,
                    diag: Optional[Diag] = None
                    ) -> Tuple[List[OrderLine], List[Problem]]:
    bag = problems if problems is not None else ProblemBag()
    start = len(bag.items)
    name = os.path.basename(path)
    wb = _open(path, read_only=True)
    try:
        ws = wb[sheet] if sheet and sheet in wb.sheetnames else \
            _pick_sheet(wb, "订单总表", "订单")
        rows = _read_rows(ws, "orders")
        title = ws.title
    finally:
        wb.close()

    if diag is not None:
        diag.sheet = title

    hi = _find_header(rows, ["SKU", "数量"], scan=10)
    if hi is None:
        raise IngestError(f"{name}：找不到表头",
                          hint="需要含 SKU 与 数量 的表头行（前 10 行内）")
    header = rows[hi]
    if diag is not None:
        diag.header_row = hi + 1

    ci: Dict[str, Optional[int]] = {}
    claimed: set = set()
    for biz, aliases in _833_FIELDS.items():
        c = _col(header, *aliases, claimed=claimed)
        ci[biz] = c
        if c is not None:
            claimed.add(c)
            if diag is not None:
                diag.fields[biz] = norm_text(header[c])
        elif diag is not None:
            diag.missing.append(biz)
    for biz in _833_REQUIRED:
        if ci.get(biz) is None:
            raise IngestError(f"{name}：缺少必需列「{biz}」",
                              hint="833 订单表至少需要 SKU / 数量 / 要求入库交期 三列")

    out: List[OrderLine] = []
    bad_date = bad_qty = bad_sku = 0
    detail_rows = 0
    ok_rows = 0
    for i, r in enumerate(rows[hi + 1:], start=hi + 2):
        # 真实 833 是「一个订单 3 行」：第 1 行有 SKU/数量，后两行只有右侧按天的
        # 入库数/交货数/欠交（客户明确说不用管）。这两行必须静默跳过，
        # 否则每张表会刷出上千条"SKU 为空"，把真问题淹没。
        has_serial = _get(r, ci["序号"]) not in (None, "")
        sku_raw = _get(r, ci["SKU"])
        has_sku = bool(norm_text(sku_raw))
        if not has_serial and not has_sku:
            detail_rows += 1
            continue

        # 交货优先级 = ok 表示已完成出货；库存表已是本周最新库存，
        # 再计入 Order 会重复扣减，导致 Shortage 失真。保持原始值供核对，但不计算。
        priority = norm_text(_get(r, ci["交货优先级"]))
        if priority.replace(" ", "").lower() == "ok":
            ok_rows += 1
            continue

        nc = norm_12nc(sku_raw)
        if not nc:
            bad_sku += 1
            if bad_sku <= 20:
                raw = norm_text(sku_raw)
                msg = (f"SKU 无法识别为 12NC：{raw[:24]!r}，该行不计入 Order"
                       if raw else "SKU 为空，该行不计入 Order")
                bag.add("warn", name, msg, sheet=title, row=i, column="SKU",
                        hint="SKU 应为 12 位数字；带文字/包装名的行请人工确认归属")
            continue
        qty = to_number(_get(r, ci["数量"]))
        if qty is None:
            bad_qty += 1
            if bad_qty <= 20:
                bag.add("warn", name,
                        f"数量非数值：{_get(r, ci['数量'])!r}，该行不计入 Order",
                        sheet=title, row=i, column="数量")
            continue
        if qty <= 0:
            bag.add("info", name, f"数量为 {qty:g}，该行不计入 Order",
                    sheet=title, row=i, column="数量")
            continue
        raw_date = _get(r, ci["要求入库交期"])
        d = norm_date(raw_date)
        wk = parse_week(d) if d else None
        if wk is None:
            bad_date += 1
            if bad_date <= 20:
                bag.add("warn", name,
                        f"要求入库交期无法解析：{raw_date!r}",
                        sheet=title, row=i, column="要求入库交期",
                        hint="该行仍保留数量，但不会落到具体周（周列为空）")
        model_raw = _get(r, ci["型号"])
        out.append(OrderLine(
            id12nc=nc, model=norm_text(model_raw), family=model_family(model_raw),
            region=norm_region(_get(r, ci["地区"])), req_week=wk, qty=float(qty),
            po=norm_text(_get(r, ci["PO"])),
            customer_po=norm_text(_get(r, ci["客户 PO"])),
            dest=norm_text(_get(r, ci["目的地"])),
            status_raw=norm_text(_get(r, ci["订单状态"])),
            priority_raw=priority,
        ))

    if not out and bad_sku + bad_qty + bad_date + ok_rows == 0:
        raise IngestError(f"{name}：表头找到了，但一行订单也没有",
                          hint="确认 sheet 选对了、数据没有被筛选隐藏")
    if ok_rows:
        bag.add("info", name,
                f"跳过 {ok_rows} 行交货优先级为 ok 的订单（已完成出货，不进入 Order）",
                sheet=title, column="交货优先级",
                hint="库存表已是本周最新库存，重复计入会让 Shortage 失真")
    for label, cnt, code in (("SKU 为空", bad_sku, "SKU"),
                             ("数量非数值", bad_qty, "数量"),
                             ("交期无法解析", bad_date, "要求入库交期")):
        if cnt > 20:
            bag.add("warn", name, f"另有 {cnt - 20} 行「{label}」未逐条列出",
                    sheet=title, column=code,
                    hint=f"共 {cnt} 行此类问题，均已跳过；建议在 Excel 里筛选修正")
    if detail_rows:
        bag.add("info", name,
                f"跳过 {detail_rows} 行订单明细行（入库数/交货数/欠交），按客户口径不参与计算",
                sheet=title,
                hint="833 每个订单占 3 行，只有第 1 行有 SKU 与数量，属正常结构")
    if diag is not None:
        diag.data_rows = len(out)
        if ok_rows:
            diag.notes.append(f"跳过 {ok_rows} 行交货优先级 ok（已出货）")
        if bad_date or bad_qty or bad_sku:
            diag.notes.append(
                f"跳过 {bad_date} 行日期异常 / {bad_qty} 行数量异常 / {bad_sku} 行缺 SKU")
    return out, list(bag.items[start:])


# ---------------------------------------------------------------------------
# 未交货订单
# ---------------------------------------------------------------------------
_UNDEL_FIELDS = {
    "客户物料号": ("客户物料号", "客户料号", "物料编码"),
    "产品编号": ("产品编号", "产品 12NC"),
    "出货数量": ("出货数量", "数量", "QTY"),
    "到货时间": ("到货时间", "预计到货", "ETA"),
    "销售订单号": ("惠州销售订单号", "销售订单号", "SO"),
    "P.O.": ("P.O.", "PO"),
}


def load_undelivered(path: str, sheet: Optional[str] = None,
                     problems: Optional[ProblemBag] = None,
                     diag: Optional[Diag] = None
                     ) -> Tuple[List[UndeliveredLine], List[Problem]]:
    bag = problems if problems is not None else ProblemBag()
    start = len(bag.items)
    name = os.path.basename(path)
    wb = _open(path, read_only=True)
    try:
        ws = wb[sheet] if sheet and sheet in wb.sheetnames else wb[wb.sheetnames[0]]
        rows = _read_rows(ws, "undelivered")
        title = ws.title
    finally:
        wb.close()

    if diag is not None:
        diag.sheet = title

    hi = _find_header(rows, ["客户物料号"], scan=10)
    if hi is None:
        hi = _find_header(rows, ["出货数量"], scan=10)
    if hi is None:
        raise IngestError(f"{name}：找不到表头",
                          hint="需要含 客户物料号 / 出货数量 的表头行（前 10 行内）")
    header = rows[hi]
    if diag is not None:
        diag.header_row = hi + 1

    ci: Dict[str, Optional[int]] = {}
    claimed: set = set()
    for biz, aliases in _UNDEL_FIELDS.items():
        c = _col(header, *aliases, claimed=claimed)
        ci[biz] = c
        if c is not None:
            claimed.add(c)
            if diag is not None:
                diag.fields[biz] = norm_text(header[c])
        elif diag is not None:
            diag.missing.append(biz)
    if ci.get("客户物料号") is None or ci.get("出货数量") is None:
        raise IngestError(f"{name}：缺少必需列「客户物料号」或「出货数量」",
                          hint="未交货订单的 P/N 与出货数量是 Supply 行的唯一来源")

    out: List[UndeliveredLine] = []
    skipped = 0
    for i, r in enumerate(rows[hi + 1:], start=hi + 2):
        pn = norm_pn(_get(r, ci["客户物料号"]))
        qty = to_number(_get(r, ci["出货数量"]))
        if not pn:
            # 真实表常被整行套格式，used range 能到 100 万行；没有物料号也没有
            # 数量的行是纯格式残留，静默跳过，不要刷成告警。
            if qty in (None, 0):
                continue
            skipped += 1
            bag.add("warn", name, "客户物料号为空，该行不计入 Supply",
                    sheet=title, row=i, column="客户物料号")
            continue
        if qty is None or qty == 0:
            skipped += 1
            bag.add("warn", name,
                    f"出货数量不是有效数字：{_get(r, ci['出货数量'])!r}",
                    sheet=title, row=i, column="出货数量")
            continue
        raw_eta = _get(r, ci["到货时间"])
        d = norm_date(raw_eta)
        wk = parse_week(d) if d else None
        if wk is None:
            bag.add("warn", name,
                    f"到货时间非日期：{raw_eta!r}（该行不计入 Supply）",
                    sheet=title, row=i, column="到货时间",
                    hint="在 Excel 里改成 2026/12/2 这样的日期再导入")
        out.append(UndeliveredLine(
            pn=pn, id12nc=norm_12nc(_get(r, ci["产品编号"])), qty=float(qty),
            eta_week=wk, eta_raw=norm_text(raw_eta),
            so_no=norm_text(_get(r, ci["销售订单号"])),
            po=norm_text(_get(r, ci["P.O."])),
        ))
    if not out:
        raise IngestError(f"{name}：没有读到有效行",
                          hint="每行至少需要 客户物料号 + 出货数量")
    if diag is not None:
        diag.data_rows = len(out)
        if skipped:
            diag.notes.append(f"跳过 {skipped} 行（缺物料号或数量非法）")
    return out, list(bag.items[start:])


# ---------------------------------------------------------------------------
# 每周物料盘算（Stock）
# ---------------------------------------------------------------------------
def load_stock(path: str, sheet: Optional[str] = None,
               problems: Optional[ProblemBag] = None,
               diag: Optional[Diag] = None) -> Dict[str, float]:
    bag = problems if problems is not None else ProblemBag()
    name = os.path.basename(path)
    wb = _open(path, read_only=True)
    try:
        ws = wb[sheet] if sheet and sheet in wb.sheetnames else wb[wb.sheetnames[0]]
        rows = _read_rows(ws, "stock")
        title = ws.title
    finally:
        wb.close()

    if diag is not None:
        diag.sheet = title

    hi = _find_header(rows, ["物料编码"], scan=10)
    if hi is None:
        hi = _find_header(rows, ["物料代码"], scan=10)
    if hi is None:
        raise IngestError(f"{name}：找不到表头",
                          hint="需要含 物料编码 的表头行（前 10 行内）")
    header = rows[hi]
    if diag is not None:
        diag.header_row = hi + 1

    c_pn = _col(header, "物料编码", "物料代码")
    c_stock = _col(header, "金鼎胜库存", "库存数量", "库存",
                   claimed={c_pn} if c_pn is not None else None)
    if diag is not None:
        if c_pn is not None:
            diag.fields["物料编码"] = norm_text(header[c_pn])
        if c_stock is not None:
            diag.fields["库存数量"] = norm_text(header[c_stock])
        for biz, c in (("物料编码", c_pn), ("库存数量", c_stock)):
            if c is None:
                diag.missing.append(biz)
    if c_pn is None or c_stock is None:
        raise IngestError(f"{name}：缺少必需列「物料编码」或「金鼎胜库存数量」",
                          hint="Stock 行只取这两列")

    out: Dict[str, float] = {}
    dup: set = set()
    for i, r in enumerate(rows[hi + 1:], start=hi + 2):
        pn = norm_pn(_get(r, c_pn))
        raw = _get(r, c_stock)
        if not pn:
            continue
        qty = to_number(raw)
        if qty is None:
            if raw not in (None, ""):
                bag.add("warn", name,
                        f"{pn} 的库存不是数字：{raw!r}，按 0 处理",
                        sheet=title, row=i, column="库存数量")
            continue
        if qty < 0:
            bag.add("warn", name, f"{pn} 的库存为负数（{qty:g}）",
                    sheet=title, row=i, column="库存数量")
        if pn in out:
            dup.add(pn)
            out[pn] += float(qty)
        else:
            out[pn] = float(qty)
    for pn in sorted(dup):
        bag.add("info", name, f"{pn} 在盘算表里出现多次，库存已相加",
                sheet=title, column="物料编码")
    if diag is not None:
        diag.data_rows = len(out)
    return out


# ---------------------------------------------------------------------------
# 探测：导入时先看这文件到底是什么、字段对不对得上
# ---------------------------------------------------------------------------
_PROBE_SPEC = {
    "gmr": (["P/N"], _GMR_FIELDS, _GMR_REQUIRED, ("gmr",)),
    "fcst": (["PRODUCT ID", "KEY FIGURE"], _FCST_FIELDS, ("产品 12NC", "指标"),
             ("intake plan", "intake")),
    "orders": (["SKU", "数量"], _833_FIELDS, _833_REQUIRED, ("订单总表", "订单")),
    "undelivered": (["客户物料号"], _UNDEL_FIELDS,
                    ("客户物料号", "出货数量"), ()),
    "stock": (["物料编码"], {"物料编码": ("物料编码", "物料代码"),
                             "库存数量": ("金鼎胜库存", "库存数量", "库存")},
              ("物料编码", "库存数量"), ()),
}


def detect_kind_by_name(name: str) -> str:
    """按文件名猜类型（只作兜底；真正的判定靠表头探测）。"""
    n = os.path.basename(name).lower()
    if n.startswith("~$"):
        return ""
    if "fcst" in n:
        return "fcst"
    if "833" in n and ("订单" in n or "order" in n):
        return "orders"
    if "未交货" in n or "undeliver" in n:
        return "undelivered"
    if "物料盘算" in n or "盘算" in n:
        return "stock"
    if "gmr" in n:
        return "gmr"
    return ""


def probe_file(path: str, kind: Optional[str] = None) -> Diag:
    """打开文件探测类型与表头，供导入预览使用（不解析数据）。

    返回的 Diag 里 missing / problems 已经是"这份文件能不能用"的结论，
    界面直接照着显示即可。
    """
    d = Diag(path=path, kind=kind or detect_kind_by_name(path))
    try:
        d.size = os.path.getsize(path)
        d.mtime = os.path.getmtime(path)
    except OSError:
        pass
    try:
        wb = _open(path, read_only=True)
    except IngestError as exc:
        d.problems.append(Problem(exc.level, os.path.basename(path),
                                  exc.message, hint=exc.hint))
        return d

    try:
        sheets = list(wb.sheetnames)
        kinds = [kind] if kind else list(KIND_ORDER)
        best = None
        for k in kinds:
            spec = _PROBE_SPEC.get(k)
            if not spec:
                continue
            required, fields, must, _sheet_kw = spec
            for sname in sheets:
                try:
                    ws = wb[sname]
                    rows = list(ws.iter_rows(min_row=1, max_row=12, max_col=40,
                                             values_only=True))
                except Exception:
                    continue
                hi = _find_header(rows, required, scan=12)
                if hi is None:
                    continue
                header = rows[hi]
                claimed: set = set()
                mapping: Dict[str, str] = {}
                missing: List[str] = []
                for biz, aliases in fields.items():
                    c = _col(header, *aliases, claimed=claimed)
                    if c is not None:
                        claimed.add(c)
                        mapping[biz] = norm_text(header[c])
                    elif biz in must:
                        missing.append(biz)
                best = (k, sname, hi, mapping, missing, ws)
                break   # 该类型第一个能对上表头的 sheet 就够
            if best is not None:
                break
        if best is None:
            d.kind = kind or ""
            d.problems.append(Problem(
                "block", os.path.basename(path),
                "无法从表头识别这是哪一份数据",
                hint="把文件拖到左边对应的卡片上（或用卡片右侧按钮指定类型），"
                     "并确认表头没有被改过"))
            return d

        k, sname, hi, mapping, missing, ws = best
        d.kind = k
        d.sheet = sname
        d.header_row = hi + 1
        d.fields = mapping
        d.missing = missing
        for biz in missing:
            d.problems.append(Problem(
                "block", os.path.basename(path),
                f"缺少必需列：{biz}", sheet=sname,
                hint="把表头改成原名，或在 gmr_core/ingest.py 的别名字典里加一项"))
        # 统计有效行数：只看前 5 列，并跳过全空行
        cnt = 0
        try:
            for r in ws.iter_rows(min_row=hi + 2,
                                  max_row=min(ws.max_row or 0, 20000),
                                  max_col=5, values_only=True):
                if any(v is not None for v in r):
                    cnt += 1
        except Exception:
            pass
        d.data_rows = cnt
        if cnt == 0 and not missing:
            d.problems.append(Problem(
                "warn", os.path.basename(path), "表头对了，但下面没有数据行",
                sheet=sname, hint="确认数据没有被筛选隐藏、sheet 没选错"))
        return d
    finally:
        try:
            wb.close()
        except Exception:
            pass
