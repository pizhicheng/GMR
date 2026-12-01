# -*- coding: utf-8 -*-
"""命令行入口：

    python -m gmr_core.cli serve  --data ../WK2647-GMR        # 打开界面
    python -m gmr_core.cli check  --data ../WK2647-GMR        # 只校验，不导出
    python -m gmr_core.cli run    --data ../WK2647-GMR --out out/
    python -m gmr_core.cli demo   --out ../demo-data          # 生成示例数据
"""
from __future__ import annotations

import argparse
import os
import sys
from typing import List, Optional

from .engine import ComputeError, compute
from .export_gmr import export_gmr
from .ingest import (KIND_LABEL, IngestError, load_fcst, load_gmr_master,
                     load_orders_833, load_stock, load_undelivered, probe_file)
from .problems import ProblemBag
from .rules import MANUAL_GROUPS, RULES_PATH
from .store import DataStore
from .week import parse_week


def _resolve(store: DataStore) -> dict:
    """按清单 + 目录探测找出 5 类文件。"""
    store.adopt_unassigned(probe_file, tuple(KIND_LABEL))
    out = {}
    for kind in KIND_LABEL:
        p = store.path_for(kind)
        if p:
            out[kind] = p
    missing = [KIND_LABEL[k] for k in KIND_LABEL if k not in out]
    if missing:
        raise SystemExit("缺少输入文件：" + "、".join(missing)
                         + "\n用 serve 打开界面导入，或把文件放进 --data 目录。")
    return out


def _load_all(paths: dict, bag: ProblemBag):
    mats = load_gmr_master(paths["gmr"], problems=bag)
    fcst = load_fcst(paths["fcst"], problems=bag)
    orders, _ = load_orders_833(paths["orders"], problems=bag)
    undel, _ = load_undelivered(paths["undelivered"], problems=bag)
    stock = load_stock(paths["stock"], problems=bag)
    return mats, fcst, orders, undel, stock


def _print_problems(bag: ProblemBag, limit: int) -> None:
    items = bag.sorted()
    for p in items[:limit]:
        print(f"  {p.as_text()}")
    if len(items) > limit:
        print(f"  … 其余 {len(items) - limit} 条省略（--max-warnings 调整）")


def cmd_check(args) -> int:
    store = DataStore(args.data)
    paths = _resolve(store)
    bag = ProblemBag()
    mats, fcst, orders, undel, stock = _load_all(paths, bag)

    print(f"数据目录       : {store.root}")
    print(f"GMR 物料组     : {len(mats)}")
    rng = (f"{fcst.weeks[0].gmr()} → {fcst.last_week.gmr()}" if fcst.weeks else "无周列")
    print(f"FCST 12NC      : {len(fcst.data)}（周 {rng}）")
    print(f"833 订单       : {len(orders)} 行")
    print(f"未交货订单     : {len(undel)} 行")
    print(f"物料盘算库存   : {len(stock)} 个物料")
    print(f"人工维护组     : {len(MANUAL_GROUPS)} 组（规则文件：{RULES_PATH or '内置默认'}）")
    print(f"问题总数       : {len(bag)}（阻断 {bag.counts()['block']}）")
    _print_problems(bag, args.max_warnings)
    return 0


def cmd_run(args) -> int:
    store = DataStore(args.data)
    paths = _resolve(store)
    bag = ProblemBag()
    mats, fcst, orders, undel, stock = _load_all(paths, bag)

    weeks = sorted(fcst.weeks)
    cur = parse_week(args.current_week) if args.current_week else None
    if cur is None:
        cur = weeks[0] if weeks else None
    try:
        result = compute(mats, fcst, orders, undel, stock, weeks, cur,
                         problems=bag)
    except ComputeError as exc:
        print(f"无法计算：{exc}")
        _print_problems(bag, args.max_warnings)
        return 2

    print(f"计算完成：{len(result.plans)} 组物料 × {len(result.weeks)} 周")
    print(f"当前周 {result.current_week.iso()}，窗口终点 {fcst.last_week.iso()}")
    if result.unmatched:
        print(f"未归属 12NC：{len(result.unmatched)} 个（未计入需求）")

    risky = sorted([p for p in result.plans if not p.manual],
                   key=lambda p: p.total_shortage)[:10]
    print("\nTop 10 风险物料（按 Total shortage 升序）：")
    for p in risky:
        print(f"  {p.material.pn:<20} {p.material.spec[:22]:<24} "
              f"stock={p.stock:>8.0f} openpo={p.open_po:>8.0f} total={p.total_shortage:>9.0f}")

    if bag.items:
        print(f"\n问题清单（{len(bag)} 条）：")
        _print_problems(bag, args.max_warnings)

    if args.out:
        out_path = os.path.join(args.out, f"GMR_{cur.gmr()}_calc.xlsx")
        try:
            rep = export_gmr(result, args.template or paths["gmr"], out_path, args.sheet)
        except Exception as exc:
            print(f"\n导出失败：{exc}")
            return 3
        print(f"\n已导出：{out_path}（sheet {rep.sheet}）")
        for msg in rep.problems:
            print("  ·", msg)
    return 0


def cmd_serve(args) -> int:
    from .server import serve
    serve(args.data, port=args.port, open_browser=not args.no_browser,
          current_week=args.current_week, template=args.template)
    return 0


def cmd_demo(args) -> int:
    from .demo import build
    out = os.path.abspath(args.out)
    notes = build(out)
    print(f"示例数据已生成：{out}")
    for n in notes:
        print("  ·", n)
    print("\n打开界面：")
    print(f"  python -m gmr_core.cli serve --data {out}")
    return 0


def main(argv: Optional[List[str]] = None) -> int:
    ap = argparse.ArgumentParser(prog="gmr", description="GMR 供需管理工具")
    sub = ap.add_subparsers(dest="cmd", required=True)

    for name in ("check", "run"):
        p = sub.add_parser(name)
        p.add_argument("--data", default="../WK2647-GMR")
        p.add_argument("--out", default="out")
        p.add_argument("--template", default=None)
        p.add_argument("--sheet", default=None, help="导出模板的 sheet 名（默认自动识别）")
        p.add_argument("--current-week", default=None)
        p.add_argument("--max-warnings", type=int, default=15)
        p.set_defaults(func=cmd_check if name == "check" else cmd_run)

    p = sub.add_parser("serve")
    p.add_argument("--data", default="../WK2647-GMR")
    p.add_argument("--port", type=int, default=0)
    p.add_argument("--current-week", default=None)
    p.add_argument("--template", default=None)
    p.add_argument("--no-browser", action="store_true")
    p.set_defaults(func=cmd_serve)

    p = sub.add_parser("demo")
    p.add_argument("--out", default="../demo-data")
    p.set_defaults(func=cmd_demo)

    args = ap.parse_args(argv)
    try:
        return args.func(args)
    except IngestError as exc:
        print(f"读取失败：{exc.message}" + (f"\n  {exc.hint}" if exc.hint else ""))
        return 2
    except KeyboardInterrupt:
        return 130


if __name__ == "__main__":
    sys.exit(main())
