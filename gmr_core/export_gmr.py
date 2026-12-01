"""导出 GMR 表 —— 以现有 GMR 表为模板原位写回，保证格式与客户看到的完全一致。

策略（保真优先）：
    1. 复制上一周的 GMR 表作为模板（列宽、颜色、四行结构、公式全部保留）；
    2. 把算出来的 Order / Intake / Supply / Shortage 写回对应行；
    3. 更新 Stock / FO shortage / Open PO / Total shortage 四个汇总数；
    4. 人工组（越南版）的行不覆盖 —— 那是业务手工填的。
"""
from __future__ import annotations

import os
import shutil
from typing import Dict, List, Optional

import openpyxl
from openpyxl.utils import get_column_letter

from .engine import GmrResult
from .normalize import norm_12nc, split_pns
from .week import WeekKey, parse_week

__all__ = ["export_gmr"]

_LABEL_COL = 23
_COL_STOCK, _COL_FO, _COL_OPENPO, _COL_TOTAL = 19, 20, 21, 22
_FIRST_WEEK_COL = 24


def _week_columns(ws) -> Dict[WeekKey, int]:
    out: Dict[WeekKey, int] = {}
    c = _FIRST_WEEK_COL
    while c <= ws.max_column:
        w = parse_week(ws.cell(row=1, column=c).value)
        if w:
            out[w] = c
        c += 1
    return out


def export_gmr(result: GmrResult, template_path: str, out_path: str,
               sheet: str = "WK47 GMR") -> List[str]:
    """把计算结果写回 GMR 模板。返回告警列表（如模板缺某物料行）。"""
    problems: List[str] = []
    os.makedirs(os.path.dirname(os.path.abspath(out_path)) or ".", exist_ok=True)
    shutil.copyfile(template_path, out_path)

    wb = openpyxl.load_workbook(out_path)
    ws = wb[sheet]
    cols = _week_columns(ws)

    missing_weeks = [w for w in result.weeks if w not in cols]
    if missing_weeks:
        problems.append(
            "模板缺少周列：%s（请先用本周 GMR 表做模板）"
            % ", ".join(w.iso() for w in missing_weeks[:5]))
    extra_weeks = [w for w in cols if w not in result.weeks]
    if extra_weeks:
        problems.append("模板有本周无数据的周列（保留原值）：%s"
                        % ", ".join(w.iso() for w in extra_weeks[:5]))

    # 模板里的物料行索引
    row_index: Dict[str, int] = {}
    for r in range(2, ws.max_row + 1):
        if str(ws.cell(row=r, column=_LABEL_COL).value).strip() != "Order":
            continue
        pns = split_pns(ws.cell(row=r, column=5).value)
        pn = pns[0] if pns else ""
        ph = norm_12nc(ws.cell(row=r, column=11).value)
        row_index[f"{pn}|{ph}"] = r

    written = skipped_manual = 0
    diffs = 0
    for plan in result.plans:
        key = plan.material.key
        r = row_index.get(key)
        if r is None:
            problems.append(f"模板中找不到物料行：{key}")
            continue
        if plan.manual:
            # 越南版：保留人工填写的四个数，只在缺省时补汇总
            skipped_manual += 1
            continue

        for offset, series in enumerate((plan.order, plan.intake, plan.supply, plan.shortage)):
            rr = r + offset
            for w, qty in series.items():
                c = cols.get(w)
                if c:
                    old = ws.cell(row=rr, column=c).value
                    if (isinstance(old, (int, float)) and abs(old - qty) > 0.5) or \
                       (old in (None, "") and qty):
                        diffs += 1
                    ws.cell(row=rr, column=c).value = round(qty, 2) if qty else None

        ws.cell(row=r, column=_COL_STOCK).value = plan.stock
        ws.cell(row=r, column=_COL_FO).value = round(plan.fo_shortage, 2)
        ws.cell(row=r, column=_COL_OPENPO).value = round(plan.open_po, 2)
        ws.cell(row=r, column=_COL_TOTAL).value = round(plan.total_shortage, 2)
        written += 1

    wb.save(out_path)
    wb.close()

    problems.append(f"已写入 {written} 组物料，跳过人工组 {skipped_manual} 组，"
                    f"与模板原值不同的格数 {diffs}（自动值与人工维护值有差异属预期，需人工确认）")
    return problems
