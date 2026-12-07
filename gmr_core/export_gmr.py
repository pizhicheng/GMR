"""导出 GMR 表 —— 以现有 GMR 表为模板原位写回，保证格式与客户看到的完全一致。

策略（保真优先）：
    1. 复制上一周的 GMR 表作为模板（列宽、颜色、四行结构、公式全部保留）；
    2. 模板里已经是公式的单元格绝不写数字，原样保留并由 Excel 重算；
       这覆盖 Shortage 周公式、FO/Open PO/Total 汇总公式，以及 A17/A18 的 Order 汇总公式；
    3. 只在普通数值格里写回 Order / Intake / Supply / Shortage；
    4. 更新 Stock / FO shortage / Open PO / Total shortage 四个汇总数（若非公式格）；
    5. 人工组（越南版）的非 intake_only 行不覆盖 —— 那是业务手工填的。

v1.1 修正：sheet 名、四个汇总列、周列、P/N 列、行标签列全部改成**按内容定位**。
原来写死 `WK47 GMR` 与第 19–23 列，到第 48 周就会 KeyError。
"""
from __future__ import annotations

import os
import shutil
from dataclasses import dataclass, field
from typing import Dict, List, Optional

import openpyxl

from .engine import GmrResult
from .normalize import norm_12nc, norm_text, split_pns
from .week import WeekKey, parse_week

__all__ = ["ExportReport", "export_gmr", "pick_gmr_sheet"]

_LABELS = ("Order", "Intake", "Supply", "Shortage")


def _is_formula(value) -> bool:
    """判断模板单元格是不是公式。公式格在导出时一律保留，不写数值。"""
    return isinstance(value, str) and value.lstrip().startswith("=")


_SUMMARY_FIELDS = {
    "stock": ("STOCK", "库存"),
    "fo": ("FO SHORTAGE", "FO 缺", "FO缺"),
    "openpo": ("OPEN PO", "在途"),
    # 注意：不能放裸 "TOTAL"，会误命中 TOTAL USAGE（第 8 列）
    "total": ("TOTAL SHORTAGE", "TOTAL SHORT", "合计缺口"),
}


@dataclass
class ExportReport:
    out_path: str = ""
    sheet: str = ""
    written: int = 0
    skipped_manual: int = 0
    diffs: int = 0
    missing_weeks: int = 0
    formulas_preserved: int = 0
    problems: List[str] = field(default_factory=list)

    def __iter__(self):          # 兼容旧调用：for msg in report
        return iter(self.problems)

    def as_dict(self) -> dict:
        return {"out": self.out_path, "sheet": self.sheet, "written": self.written,
                "skipped_manual": self.skipped_manual, "diffs": self.diffs,
                "missing_weeks": self.missing_weeks,
                "formulas_preserved": self.formulas_preserved,
                "problems": self.problems}


def pick_gmr_sheet(wb, preferred: Optional[str] = None) -> Optional[str]:
    """挑出 GMR 数据 sheet：优先当日周的名字，其次任意 *GMR*，最后看周列。"""
    names = list(wb.sheetnames)
    if preferred and preferred in names:
        return preferred
    for n in names:
        if "gmr" in n.lower():
            return n
    # 退而求其次：第 1 行里有可解析的周列
    for n in names:
        ws = wb[n]
        try:
            row = next(ws.iter_rows(min_row=1, max_row=1, max_col=min(ws.max_column or 0, 400),
                                    values_only=True))
        except StopIteration:
            continue
        if sum(1 for v in row if parse_week(v)) >= 4:
            return n
    return None


def _week_columns(ws) -> Dict[WeekKey, int]:
    out: Dict[WeekKey, int] = {}
    try:
        row = next(ws.iter_rows(min_row=1, max_row=1,
                                max_col=min(ws.max_column or 0, 800), values_only=True))
    except StopIteration:
        return out
    for i, h in enumerate(row):
        w = parse_week(h)
        if w and w not in out:
            out[w] = i + 1
    return out


def _find_label_col(ws) -> Optional[int]:
    width = min(ws.max_column or 0, 80)
    for r in range(1, min(ws.max_row or 0, 60) + 1):
        for c in range(1, width + 1):
            v = norm_text(ws.cell(row=r, column=c).value)
            if v in _LABELS:
                # 同一列下面还要有 Shortage
                if any(norm_text(ws.cell(row=r + k, column=c).value) == "Shortage"
                       for k in range(1, 40)):
                    return c
    return None


def _find_header_row(ws, label_col: int, pn_col: Optional[int]) -> int:
    """表头行 = P/N 列中第一个有文字的行（通常第 1 行）。"""
    if pn_col:
        for r in range(1, min(ws.max_row or 0, 30) + 1):
            if norm_text(ws.cell(row=r, column=pn_col).value):
                return r
    return 1


def _col_by_header(ws, header_row: int, aliases, limit: int = 80) -> Optional[int]:
    """按表头文字找列：精确 > 前缀 > 包含。

    精确优先很重要：'Total shortage' 不能被别名 'TOTAL' 抢到 'Total Usage'。
    """
    cells = []
    for c in range(1, min(ws.max_column or 0, limit) + 1):
        hn = norm_text(ws.cell(row=header_row, column=c).value).upper().replace("\n", "")
        if hn:
            cells.append((c, hn))
    upper = [a.upper() for a in aliases]
    for c, hn in cells:
        if hn in upper:
            return c
    for c, hn in cells:
        if any(hn.startswith(a) for a in upper if len(a) >= 3):
            return c
    for c, hn in cells:
        if any(a in hn for a in upper if len(a) >= 4):
            return c
    return None


def export_gmr(result: GmrResult, template_path: str, out_path: str,
               sheet: Optional[str] = None) -> ExportReport:
    """把计算结果写回 GMR 模板。返回 ExportReport（problems 为人类可读的中文提示）。"""
    rep = ExportReport(out_path=out_path)
    if not template_path or not os.path.exists(template_path):
        raise FileNotFoundError(f"找不到 GMR 模板：{template_path}")
    if not result or not result.plans:
        raise ValueError("没有可导出的计算结果")

    os.makedirs(os.path.dirname(os.path.abspath(out_path)) or ".", exist_ok=True)
    shutil.copyfile(template_path, out_path)

    wb = openpyxl.load_workbook(out_path)
    try:
        name = pick_gmr_sheet(wb, sheet)
        if name is None:
            raise ValueError("模板里找不到 GMR 数据表（sheet 名里没有 GMR，第 1 行也没有周列）")
        rep.sheet = name
        ws = wb[name]

        cols = _week_columns(ws)
        if not cols:
            raise ValueError(f"模板 sheet「{name}」第 1 行没有可识别的周列")
        missing_weeks = [w for w in result.weeks if w not in cols]
        rep.missing_weeks = len(missing_weeks)
        if missing_weeks:
            rep.problems.append(
                "模板缺少周列 %s%s（其余周照常写入）"
                % ("、".join(w.gmr() for w in missing_weeks[:5]),
                   " 等" if len(missing_weeks) > 5 else ""))
        extra = [w for w in cols if w not in result.weeks]
        if extra:
            rep.problems.append("模板有 %d 个周列本周没有数据（保留原值）" % len(extra))

        label_col = _find_label_col(ws)
        if label_col is None:
            raise ValueError("模板里找不到 Order/Intake/Supply/Shortage 行标签列")
        pn_col = _col_by_header(ws, 1, ("P/N", "PN"))
        if pn_col is None:
            pn_col = 5
        ph_col = _col_by_header(ws, 1, ("PH-12NC", "PH 12NC"))
        if ph_col is None:
            ph_col = 11

        # 汇总四列：按表头文字找，找不到再用旧布局兜底
        summary: Dict[str, Optional[int]] = {}
        for key, aliases in _SUMMARY_FIELDS.items():
            summary[key] = _col_by_header(ws, 1, aliases, limit=label_col or 40)
        if all(v is None for v in summary.values()):
            summary = {"stock": 19, "fo": 20, "openpo": 21, "total": 22}
            rep.problems.append("模板第 1 行没有 Stock/FO/Open PO/Total 表头，"
                                "按旧布局写到第 19–22 列")

        # 物料行索引（P/N + PH-12NC）。A17 国内/越南 PH-12NC 相同，
        # 因此同一 key 可能对应两行，再用 Description 区分。
        row_index: Dict[str, List[int]] = {}
        desc_col = _col_by_header(ws, 1, ("DESCRIPTION", "描述"))
        for r in range(1, (ws.max_row or 0) + 1):
            if norm_text(ws.cell(row=r, column=label_col).value) != "Order":
                continue
            pns = split_pns(ws.cell(row=r, column=pn_col).value)
            pn = pns[0] if pns else ""
            ph = norm_12nc(ws.cell(row=r, column=ph_col).value)
            row_index.setdefault(f"{pn}|{ph}", []).append(r)

        for plan in result.plans:
            base_key = plan.material.template_key or plan.material.key
            candidates = row_index.get(base_key) or []
            r = candidates[0] if candidates else None
            if len(candidates) > 1 and desc_col:
                want_vn = (plan.material.production == "vietnam"
                           or "vietnam" in (plan.material.spec or "").lower()
                           or "越南" in (plan.material.spec or ""))
                for cand in candidates:
                    desc = norm_text(ws.cell(row=cand, column=desc_col).value)
                    is_vn = "vietnam" in desc.lower() or "越南" in desc
                    if is_vn == want_vn:
                        r = cand
                        break
            if r is None:
                rep.problems.append(f"模板里找不到物料行：{base_key}")
                continue
            if plan.manual and getattr(plan.material, "manual_mode", "") != "intake_only":
                rep.skipped_manual += 1
                continue
            labels = [norm_text(ws.cell(row=r + k, column=label_col).value)
                      for k in range(4)]
            if labels != list(_LABELS):
                rep.problems.append(
                    f"{plan.material.key} 的第 {r} 行下面不是连续的 Order/Intake/Supply/Shortage，已跳过")
                continue

            for offset, series in enumerate((plan.order, plan.intake,
                                             plan.supply, plan.shortage)):
                rr = r + offset
                for w, qty in series.items():
                    c = cols.get(w)
                    if not c:
                        continue
                    cell = ws.cell(row=rr, column=c)
                    # 模板里是公式就保留公式（例如 Shortage 滚动公式、
                    # 国内 A17/A18 的 Order 规格汇总公式），让 Excel 按当前 GMR 口径重算。
                    if _is_formula(cell.value):
                        rep.formulas_preserved += 1
                        continue
                    old = cell.value
                    if isinstance(old, (int, float)) and abs(old - qty) > 0.5:
                        rep.diffs += 1
                    elif old in (None, "") and qty:
                        rep.diffs += 1
                    # 保留实际计算值，不四舍五入；0 写空保持 template 观感。
                    cell.value = qty if qty else None

            for key, val in (("stock", plan.stock), ("fo", plan.fo_shortage),
                             ("openpo", plan.open_po), ("total", plan.total_shortage)):
                c = summary.get(key)
                if not c:
                    continue
                cell = ws.cell(row=r, column=c)
                # FO / Open PO / Total（以及部分 Stock）在真实 GMR 里是公式，
                # 保留公式由 Excel 基于本周写回的数据重算，不再用数字覆盖。
                if _is_formula(cell.value):
                    rep.formulas_preserved += 1
                    continue
                cell.value = float(val)
            rep.written += 1

        # 让 Excel 打开导出文件时按保留下来的公式重新计算全部单元格。
        try:
            wb.calculation.fullCalcOnLoad = True
            wb.calculation.forceFullCalc = True
            wb.calculation.calcMode = "auto"
        except Exception:
            pass
        wb.save(out_path)
    finally:
        wb.close()

    rep.problems.append(
        f"已写入 {rep.written} 组物料，跳过人工组 {rep.skipped_manual} 组，"
        f"保留模板公式 {rep.formulas_preserved} 格，"
        f"与模板原值不同的格数 {rep.diffs}（自动值与人工维护值有差异属预期，需人工确认）")
    return rep
