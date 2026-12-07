"""导出 GMR 表 —— 以现有 GMR 表为模板原位写回，保证格式与客户看到的完全一致。

策略（格式保真 + 数值与看板一致）：
    1. 复制上一周的 GMR 表作为模板（列宽、颜色、四行结构、格式全部保留）；
    2. 模板里是公式的格子仍然写成公式，但按本周页面口径重写，且只引用单元格/列：
       - 控制器行（国内 A17/A18）沿用模板写法，按当前周列引用同周电源行，
         如 `=CT10+CT14+CT38+...`；
       - 其余物料行把本次命中的分项写入隐藏「GMR源数据」表，公式用 SUMIFS 引用该表；
       不再出现 `=960+1440-2400` 或 `=SUM(9280.0,7880.0)` 这种把结果数字写进公式的做法；
    3. Shortage / FO / Open PO / Total 的公式改为引用本周写入的数据和当前窗口；
    4. 普通数值格直接写回 Order / Intake / Supply / Shortage，不四舍五入；
    5. 人工组（越南版）的非 intake_only 行不覆盖 —— 那是业务手工填的。

v1.1 修正：sheet 名、四个汇总列、周列、P/N 列、行标签列全部改成**按内容定位**。
原来写死 `WK47 GMR` 与第 19–23 列，到第 48 周就会 KeyError。
"""
from __future__ import annotations

import os
import re
import shutil
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Set

import openpyxl
from openpyxl.utils import get_column_letter

from .engine import GmrResult
from .normalize import norm_12nc, norm_text, split_pns
from .rules import CONTROLLER_GROUPS
from .week import WeekKey, parse_week

__all__ = ["ExportReport", "export_gmr", "pick_gmr_sheet"]

_LABELS = ("Order", "Intake", "Supply", "Shortage")


def _is_formula(value) -> bool:
    """判断模板单元格是不是公式。"""
    return isinstance(value, str) and value.lstrip().startswith("=")


def _num(v) -> str:
    """公式里的数字：保留浮点精度，避免 480.1 被写成 480。"""
    try:
        return repr(float(v))
    except (TypeError, ValueError):
        return str(v)


_CELL_RE = re.compile(r"\$?([A-Z]{1,3})\$?(\d+)")


def _rows_from_formula(formula) -> Set[int]:
    """从模板公式里抽出被引用的行号，如 `=CI10+CI14+...` → {10, 14}。

    控制器行（A17/A18）在真实 GMR 里就是这种「把若干个电源行的同一周相加」
    的写法。导出时沿用这些行号、只换成本周列字母，公式才是业务看得懂的
    「哪些列相加」，而不是把结果数字写死在公式里。
    """
    if not isinstance(formula, str):
        return set()
    return {int(m.group(2)) for m in _CELL_RE.finditer(formula)}


def _cross_ref_formula(col: int, source_rows: Set[int]) -> str:
    """按当前周列重建控制器汇总公式：=CQ10+CQ14+...。"""
    letter = get_column_letter(col)
    return "=" + "+".join(f"{letter}{r}" for r in sorted(source_rows))


def _sumifs_formula(key: str, week: str, series: str) -> str:
    """普通物料行：引用隐藏明细表的列求和，公式里不出现结果数字。"""
    k = str(key).replace('"', '""')
    sheet = "'GMR源数据'"
    return (f"=SUMIFS({sheet}!$F:$F,{sheet}!$A:$A,\"{k}\","
            f"{sheet}!$B:$B,\"{week}\",{sheet}!$C:$C,\"{series}\")")


def _shifted_formula(row: int, stock_col: Optional[int],
                     start_col: int, end_col: int) -> str:
    """Shortage 滚动公式：与页面口径一致（Supply/Order/Intake 同周起算）。"""
    st = get_column_letter(stock_col or 19)
    s = get_column_letter(start_col)
    e = get_column_letter(end_col)
    return (f"=${st}{row}+SUM(${s}{row + 2}:{e}{row + 2})"
            f"-SUM(${s}{row}:{e}{row})-SUM(${s}{row + 1}:{e}{row + 1})")


def _summary_formula(key: str, row: int, stock_col: Optional[int],
                     openpo_col: Optional[int], start_col: int, last_col: int) -> str:
    """三个汇总公式改为表格首周→末周：每周做表时随周列自动滚动。"""
    st = get_column_letter(stock_col or 19)
    s = get_column_letter(start_col)
    e = get_column_letter(last_col)
    if key == "fo":
        return f"=${st}{row}-SUM({s}{row}:{e}{row})"
    if key == "openpo":
        return f"=SUM({s}{row + 2}:{e}{row + 2})"
    op = get_column_letter(openpo_col) if openpo_col else None
    open_ref = f"${op}{row}" if op else f"SUM({s}{row + 2}:{e}{row + 2})"
    return (f"=({st}{row}+{open_ref})"
            f"-SUM({s}{row}:{e}{row})-SUM({s}{row + 1}:{e}{row + 1})")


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
    formulas_rewritten: int = 0
    detail_rows: int = 0
    headers_fixed: int = 0
    problems: List[str] = field(default_factory=list)

    def __iter__(self):          # 兼容旧调用：for msg in report
        return iter(self.problems)

    def as_dict(self) -> dict:
        return {"out": self.out_path, "sheet": self.sheet, "written": self.written,
                "skipped_manual": self.skipped_manual, "diffs": self.diffs,
                "missing_weeks": self.missing_weeks,
                "formulas_preserved": self.formulas_preserved,
                "formulas_rewritten": self.formulas_rewritten,
                "detail_rows": self.detail_rows,
                "headers_fixed": self.headers_fixed,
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


def _week_header_cells(ws) -> List[int]:
    """第一行里的周列单元格：以已解析的周列为锚，取连续区间内的 WK 写法列。"""
    parsed: List[int] = []
    for c in range(1, min(ws.max_column or 0, 800) + 1):
        if parse_week(ws.cell(row=1, column=c).value):
            parsed.append(c)
    if not parsed:
        return []
    lo, hi = min(parsed), max(parsed)
    out: List[int] = []
    for c in range(lo, hi + 1):
        raw = ws.cell(row=1, column=c).value
        s = norm_text(raw).upper().replace(" ", "")
        if parse_week(raw) or (s.startswith("WK") and len(s) >= 4 and s[2:].isdigit()):
            out.append(c)
    return out


def _fix_week_headers(ws, expected) -> List[str]:
    """把第一行周列矫正为 WKYYXX 连续周序，返回「旧→新」说明。"""
    cells = _week_header_cells(ws)
    weeks = list(expected)
    if not cells or not weeks:
        return []
    # 模板周列一般覆盖到预测末周；若比本次周数少，按右端对齐（早期到货周不占列）。
    if len(weeks) >= len(cells):
        target = weeks[-len(cells):]
    else:
        target = weeks + [None] * (len(cells) - len(weeks))
    changes: List[str] = []
    for c, w in zip(cells, target):
        if w is None:
            continue
        old = ws.cell(row=1, column=c).value
        if norm_text(old).upper().replace(" ", "") == w.gmr():
            continue
        ws.cell(row=1, column=c).value = w.gmr()
        changes.append(f"{norm_text(old) or '空'}→{w.gmr()}")
    return changes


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

        # 第一行周列按 WKYYXX 自动矫正（2026 年第 53 周 → WK2653）。
        # 必须先矫正再建列索引，否则旧周头会让数据写到错误的列。
        header_changes = _fix_week_headers(ws, result.weeks)
        rep.headers_fixed = len(header_changes)
        if header_changes:
            rep.problems.append(
                "第一行周列已自动矫正 %d 处：%s"
                % (len(header_changes), "、".join(header_changes[:8])
                   + (" 等" if len(header_changes) > 8 else "")))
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

        # 页面窗口：起始周 / 当前周 / 预测末周。公式按这个窗口重写，
        # 保证 Excel 重算结果和看板一致，而不是沿用模板里上周写死的区间。
        start_col = cols.get(result.weeks[0]) if result.weeks else None
        cur_col = cols.get(result.current_week) or start_col
        last_col = cols.get(result.weeks[-1]) if result.weeks else None
        if cur_col is None or last_col is None:
            fallback = min(cols.values())
            cur_col = cur_col or fallback
            last_col = last_col or max(cols.values())
        if start_col is None:
            start_col = cur_col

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

        # 控制器行（国内 A17/A18）沿用模板的「同周电源行相加」写法。
        # 从模板公式里抽出被引用的行号，导出时只换成本周列字母，
        # 例如 =CI10+CI14+... → =CT10+CT14+...
        controller_pns = {g.pn.upper() for g in CONTROLLER_GROUPS}
        controller_sources: Dict[int, Set[int]] = {}
        for r in sorted({x for rows in row_index.values() for x in rows}):
            pn = norm_text(ws.cell(row=r, column=pn_col).value)
            if pn.upper() not in controller_pns:
                continue
            refs: Set[int] = set()
            for c in cols.values():
                refs |= _rows_from_formula(ws.cell(row=r, column=c).value)
            if refs:
                controller_sources[r] = refs

        # 隐藏明细表：普通物料行的公式引用这里的列求和，
        # 公式里不再出现「480+960」这类结果数字。
        detail_name = "GMR源数据"
        if detail_name in wb.sheetnames:
            del wb[detail_name]
        detail = wb.create_sheet(detail_name)
        detail.sheet_state = "hidden"
        detail.append(["物料key", "周", "指标", "来源", "分项值", "贡献值"])
        detail_rows: List[list] = []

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

            terms = getattr(plan, "terms", {}) or {}
            source_labels = {"order": "833 订单分项", "intake": "FCST 分项",
                             "supply": "未交货到货分项"}
            for series_name in ("order", "intake", "supply"):
                for w, parts in terms.get(series_name, {}).items():
                    for term in parts or []:
                        detail_rows.append([
                            plan.material.key, w.gmr(), series_name,
                            source_labels[series_name], float(term), float(term),
                        ])

            series_pairs = (
                ("order", plan.order), ("intake", plan.intake),
                ("supply", plan.supply), ("shortage", plan.shortage),
            )
            # 计算窗口内的每一周都要重写：本周没有值的周必须把模板里上周残留的
            # 手工值/旧公式清掉，否则导出会混入「页面没有、表里却有」的旧数据。
            # 窗口外的历史周保留原值；越南人工组的 Order/Supply 由业务手工维护，
            # 本周没有值也不能清空（它们的来源就是 GMR 表原值）。
            manual_series = set()
            if plan.manual and getattr(plan.material, "manual_mode", "") == "intake_only":
                manual_series = {"order", "supply"}
            calc_weeks = [w for w in result.weeks if w in cols]
            for offset, (series_name, series) in enumerate(series_pairs):
                rr = r + offset
                targets = (list(series) if series_name in manual_series
                           else calc_weeks)
                for w in targets:
                    qty = series.get(w, 0.0)
                    c = cols.get(w)
                    if not c:
                        continue
                    cell = ws.cell(row=rr, column=c)
                    old = cell.value
                    if isinstance(old, (int, float)) and abs(old - qty) > 0.5:
                        rep.diffs += 1
                    elif old in (None, "") and qty:
                        rep.diffs += 1
                    # 用户口径（2026-12-04 二次确认）：Intake 的 0 明确写 0，
                    # Order / Supply 的 0 留空，避免满屏的 0 看花眼。留空同样会
                    # 覆盖模板里的上周旧值/旧公式，不会把脏数据留在导出表里。
                    blank_zero = series_name in ("order", "supply") and qty == 0
                    if blank_zero:
                        cell.value = None
                    elif _is_formula(old):
                        # 模板公式多为上周手工敲进去的算术式，原样保留会让 Excel
                        # 重算回旧值，和页面不一致。按本次页面口径重写成公式，
                        # 且公式只引用单元格/列，不写结果数字。
                        if series_name == "shortage" and c >= start_col:
                            cell.value = _shifted_formula(
                                r, summary.get("stock"), start_col, c)
                        elif (series_name == "order" and r in controller_sources
                              and plan.material.production != "vietnam"):
                            cell.value = _cross_ref_formula(
                                c, controller_sources[r])
                        else:
                            cell.value = _sumifs_formula(
                                plan.material.key, w.gmr(), series_name)
                        rep.formulas_rewritten += 1
                    else:
                        # 保留实际计算值，不四舍五入；Intake/Shortage 的 0 写数字，
                        # Order/Supply 的 0 已在上面留空。
                        cell.value = float(qty)

            for key, val in (("stock", plan.stock), ("fo", plan.fo_shortage),
                             ("openpo", plan.open_po), ("total", plan.total_shortage)):
                c = summary.get(key)
                if not c:
                    continue
                cell = ws.cell(row=r, column=c)
                if _is_formula(cell.value):
                    if key in ("fo", "openpo", "total"):
                        cell.value = _summary_formula(
                            key, r, summary.get("stock"),
                            summary.get("openpo"), start_col, last_col)
                        rep.formulas_rewritten += 1
                    else:
                        rep.formulas_preserved += 1
                    continue
                cell.value = float(val)
            rep.written += 1

        for row in detail_rows:
            detail.append(row)
        rep.detail_rows = len(detail_rows)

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
        f"矫正周列表头 {rep.headers_fixed} 处，"
        f"按页面口径重写公式 {rep.formulas_rewritten} 格"
        f"（控制器行引用同周电源行，其余引用隐藏明细表 {rep.detail_rows} 行），"
        f"保留无关公式 {rep.formulas_preserved} 格，"
        f"与模板原值不同的格数 {rep.diffs}（自动值与人工维护值有差异属预期，需人工确认）")
    return rep
