"""把自动计算结果与现有 GMR 表逐格比对（验收标准：算得对）。

用法：
    python tools/compare_with_gmr.py --data ../WK2647-GMR
    python tools/compare_with_gmr.py --data ../WK2647-GMR --material OB-40962400-05

输出四行（Order / Intake / Supply / Shortage）的匹配统计，并解释差异来源：
    * Order / Intake 完全由 833 与 FCST 推导，**应当逐格一致**；
    * Supply 由未交货订单推导，但业务每周会人工挪周（文档 3.7 已验证），
      所以差异集中在被挪过的那几周，属于预期；
    * 人工组（越南版）程序不计算，Excel 里是人工数，不参与比对。
"""
from __future__ import annotations

import argparse
import os
import re
import sys
from collections import defaultdict
from typing import Dict, List, Tuple

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from gmr_core.engine import compute                      # noqa: E402
from gmr_core.export_gmr import pick_gmr_sheet           # noqa: E402
from gmr_core.ingest import (KIND_LABEL, load_fcst, load_gmr_master,  # noqa: E402
                             load_orders_833, load_stock, load_undelivered,
                             probe_file)
from gmr_core.normalize import norm_12nc, norm_text, split_pns  # noqa: E402
from gmr_core.problems import ProblemBag                 # noqa: E402
from gmr_core.store import DataStore                     # noqa: E402
from gmr_core.week import WeekKey, parse_week            # noqa: E402

SERIES = ("Order", "Intake", "Supply", "Shortage")
TOL = 0.5          # 浮点比较容差（件）


def _paths(data: str) -> Dict[str, str]:
    store = DataStore(data)
    store.adopt_unassigned(probe_file, tuple(KIND_LABEL))
    out = {}
    for kind in KIND_LABEL:
        p = store.path_for(kind)
        if p:
            out[kind] = p
    missing = [KIND_LABEL[k] for k in KIND_LABEL if k not in out]
    if missing:
        raise SystemExit("缺少输入文件：" + "、".join(missing))
    return out


def _read_template(path: str, sheet: str = None
                   ) -> Tuple[Dict[str, Dict[str, Dict[WeekKey, float]]],
                              List[WeekKey], str]:
    """返回 ({material_key: {系列: {周: 值}}}, 模板周列表, sheet 名)。"""
    wb = openpyxl.load_workbook(path, data_only=True)
    name = pick_gmr_sheet(wb, sheet)
    if name is None:
        raise SystemExit("模板里找不到 GMR 数据表")
    ws = wb[name]
    weeks: Dict[WeekKey, int] = {}
    for c in range(1, min(ws.max_column or 0, 800) + 1):
        w = parse_week(ws.cell(row=1, column=c).value)
        if w and w not in weeks:
            weeks[w] = c

    label_col = None
    for c in range(1, min(ws.max_column or 0, 80) + 1):
        vals = {norm_text(ws.cell(row=r, column=c).value) for r in range(2, 60)}
        if "Order" in vals and "Shortage" in vals:
            label_col = c
            break
    if label_col is None:
        raise SystemExit("模板里找不到行标签列")

    # 表头列位置：P/N 与 PH-12NC
    pn_col = ph_col = None
    for c in range(1, min(label_col, 80) + 1):
        h = norm_text(ws.cell(row=1, column=c).value).upper().replace("\n", "")
        if h == "P/N" and pn_col is None:
            pn_col = c
        if h == "PH-12NC" and ph_col is None:
            ph_col = c
    pn_col = pn_col or 5
    ph_col = ph_col or 11

    out: Dict[str, Dict[str, Dict[WeekKey, float]]] = {}
    for r in range(1, (ws.max_row or 0) + 1):
        if norm_text(ws.cell(row=r, column=label_col).value) != "Order":
            continue
        pns = split_pns(ws.cell(row=r, column=pn_col).value)
        pn = pns[0] if pns else ""
        ph = norm_12nc(ws.cell(row=r, column=ph_col).value)
        key = f"{pn}|{ph}"
        block = {}
        for i, label in enumerate(SERIES):
            d = {}
            for w, c in weeks.items():
                v = ws.cell(row=r + i, column=c).value
                if isinstance(v, (int, float)) and v:
                    d[w] = float(v)
            block[label] = d
        out[key] = block
    wb.close()
    return out, sorted(weeks), name


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="自动计算结果 vs 现有 GMR 表 逐格比对")
    ap.add_argument("--data", default="../WK2647-GMR")
    ap.add_argument("--sheet", default=None, help="模板 sheet，默认自动识别")
    ap.add_argument("--material", default=None, help="只比对一个 P/N")
    ap.add_argument("--current-week", default=None)
    ap.add_argument("--max-diff", type=int, default=8, help="每个物料最多列几处差异")
    args = ap.parse_args(argv)

    paths = _paths(args.data)
    bag = ProblemBag()
    mats = load_gmr_master(paths["gmr"], problems=bag)
    fcst = load_fcst(paths["fcst"], problems=bag)
    orders, _ = load_orders_833(paths["orders"], problems=bag)
    undel, _ = load_undelivered(paths["undelivered"], problems=bag)
    stock = load_stock(paths["stock"], problems=bag)
    weeks = sorted(fcst.weeks)
    cur = parse_week(args.current_week) if args.current_week else None
    if cur is None:
        m = re.search(r"(WK\d{4})", os.path.basename(paths["gmr"]), re.I)
        cur = parse_week(m.group(1)) if m else None
    result = compute(mats, fcst, orders, undel, stock, weeks, cur, problems=bag)
    cur = result.current_week

    excel, tpl_weeks, sheet_name = _read_template(paths["gmr"], args.sheet)
    plans = {p.material.key: p for p in result.plans}

    print(f"数据目录   : {os.path.abspath(args.data)}")
    print(f"模板 sheet : {sheet_name}")
    print(f"当前周     : {cur.gmr()}（窗口到 {weeks[-1].gmr()}）；"
          f"模板周 {tpl_weeks[0].gmr()}–{tpl_weeks[-1].gmr()}")
    print(f"物料       : 计算 {len(plans)} 组 / 模板 {len(excel)} 组")
    print("说明       : 历史周（< 当前周）的 Order/Supply 会被业务手工删减或挪周，")
    print("             所以一致性只在『当前周及以后』有意义。\n")

    # (范围, 系列) -> [一致, 不一致, 仅一方有]
    totals = defaultdict(lambda: [0, 0, 0])
    rows_report: List[Tuple[str, Dict[str, list]]] = []

    for key, block in excel.items():
        plan = plans.get(key)
        if plan is None:
            rows_report.append((key, {"_": ["模板有、计算无"]}))
            continue
        if args.material and plan.material.pn != args.material:
            continue
        if plan.manual:
            rows_report.append((key, {"_": ["人工组，程序不计算，不比对"]}))
            continue
        stat: Dict[str, list] = {}
        for s in SERIES:
            mine = getattr(plan, s.lower())
            theirs = block.get(s, {})
            for w in tpl_weeks:
                if w < cur:
                    continue                     # 历史周不参与一致性判定
                a, b = mine.get(w), theirs.get(w)
                has_a, has_b = bool(a), bool(b)
                if has_a and has_b:
                    if abs(a - b) <= TOL:
                        totals[("窗口内", s)][0] += 1
                    else:
                        totals[("窗口内", s)][1] += 1
                        stat.setdefault(s, []).append(
                            f"[{s}] {w.gmr()} 自动 {a:g} / 表 {b:g}（差 {a-b:+g}）")
                elif has_a or has_b:
                    totals[("窗口内", s)][2] += 1
                    stat.setdefault(s, []).append(
                        f"[{s}] {w.gmr()} 自动 {a if has_a else 0:g} / 表 {b if has_b else 0:g}")
        rows_report.append((key, stat))

    def table(scope: str, title: str) -> None:
        print(f"【{title}】")
        print(f"{'系列':<10}{'一致':>8}{'不一致':>8}{'仅一方有':>10}{'一致率':>9}")
        for s in SERIES:
            ok, bad, one = totals[(scope, s)]
            total = ok + bad + one
            rate = (ok / total * 100) if total else 0
            print(f"{s:<10}{ok:>8}{bad:>8}{one:>10}{rate:>8.1f}%")
        print()

    table("窗口内", "窗口内（当前周 → 预测末周）")

    print("差异明细（窗口内，同一物料只列前几处）：")
    shown = 0
    for key, stat in rows_report:
        notes: List[str] = []
        for s in SERIES:
            if isinstance(stat.get(s), list):
                notes.extend(stat[s])
        notes.extend(stat.get("_", []))
        if not notes:
            continue
        print(f"  · {key}")
        for n in notes[:args.max_diff]:
            print(f"      {n}")
        if len(notes) > args.max_diff:
            print(f"      … 另有 {len(notes) - args.max_diff} 处")
        shown += 1
        if shown >= 12:
            print("  … 其余物料略（--material 可单看一个物料）")
            break
    if not shown:
        print("  （没有差异）")

    print("\n结论怎么读：")
    print("  · Intake 由 FCST 完全推导，窗口内应接近 100%；差 1 处通常是 FCST 脏值。")
    print("  · Order 由 833 推导；窗口内若有差异，先看 check 里『交期无法解析』的行。")
    print("  · Supply 差异主要来自业务人工挪周（文档 3.7 已确认是常态），不是算错。")
    print("  · 历史周被业务手工删减过，不纳入一致性统计。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
