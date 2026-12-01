# -*- coding: utf-8 -*-
"""命令行入口：

    python -m gmr_core.cli run --data ../WK2647-GMR --out out/
    python -m gmr_core.cli check --data ../WK2647-GMR
"""
from __future__ import annotations

import argparse
import glob
import os
import sys
from typing import List, Optional

from .engine import compute
from .export_gmr import export_gmr
from .ingest import (load_fcst, load_gmr_master, load_orders_833,
                     load_stock, load_undelivered)
from .week import parse_week


def _find(data: str, *patterns: str) -> Optional[str]:
    for p in patterns:
        hits = sorted(glob.glob(os.path.join(data, p)))
        hits = [h for h in hits if not os.path.basename(h).startswith("~$")]
        if hits:
            return hits[-1]
    return None


def _load_all(data: str):
    gmr = _find(data, "KingUnion GMR WK*.xlsx")
    fcst = _find(data, "WK* FCST *.xlsm", "WK* FCST *.xlsx")
    o833 = _find(data, "833订单管理表*.xlsx")
    undel = _find(data, "金鼎胜未交货订单*.xlsx")
    stock = _find(data, "每周物料盘算填写*.xlsx")
    missing = [n for n, v in (("GMR 表", gmr), ("客户预测", fcst), ("833 订单表", o833),
                              ("未交货订单", undel), ("物料盘算", stock)) if not v]
    if missing:
        raise SystemExit("缺少输入文件：" + "、".join(missing))
    return gmr, fcst, o833, undel, stock


def cmd_check(args) -> int:
    gmr, fcst, o833, undel, stock = _load_all(args.data)
    mats = load_gmr_master(gmr)
    fcst_book = load_fcst(fcst)
    orders, w1 = load_orders_833(o833)
    undel_lines, w2 = load_undelivered(undel)
    stock_map = load_stock(stock)

    print(f"GMR 物料组     : {len(mats)}")
    print(f"FCST 12NC      : {len(fcst_book.data)}（周 {fcst_book.weeks[0].iso()} → {fcst_book.last_week.iso()}）")
    print(f"833 订单       : {len(orders)} 行，告警 {len(w1)}")
    print(f"未交货订单     : {len(undel_lines)} 行，告警 {len(w2)}")
    print(f"物料盘算库存   : {len(stock_map)} 个物料")
    for w in (w1 + w2)[:args.max_warnings]:
        print(f"  [{w.level}] {w.source} {w.where}: {w.message}")
    if len(w1) + len(w2) > args.max_warnings:
        print(f"  ... 其余 {len(w1) + len(w2) - args.max_warnings} 条省略")
    return 0


def cmd_run(args) -> int:
    gmr, fcst, o833, undel, stock = _load_all(args.data)
    mats = load_gmr_master(gmr)
    fcst_book = load_fcst(fcst)
    orders, w1 = load_orders_833(o833)
    undel_lines, w2 = load_undelivered(undel)
    stock_map = load_stock(stock)

    weeks = sorted(fcst_book.weeks)
    cur = parse_week(args.current_week) if args.current_week else weeks[0]

    result = compute(mats, fcst_book, orders, undel_lines, stock_map, weeks, cur)
    result.warnings.extend(w1 + w2)

    print(f"计算完成：{len(result.plans)} 组物料 × {len(result.weeks)} 周")
    print(f"当前周 {cur.iso()}，窗口终点 {fcst_book.last_week.iso()}")

    risky = sorted(
        [p for p in result.plans if not p.manual],
        key=lambda p: p.total_shortage)[:10]
    print("\nTop 10 风险物料（按 Total shortage 升序）：")
    for p in risky:
        print(f"  {p.material.pn:<20} {p.material.spec[:22]:<24} "
              f"stock={p.stock:>8.0f} openpo={p.open_po:>8.0f} total={p.total_shortage:>9.0f}")

    if args.out:
        out_path = os.path.join(args.out, f"GMR_{cur.gmr()}_calc.xlsx")
        problems = export_gmr(result, args.template or gmr, out_path)
        print(f"\n已导出：{out_path}")
        for msg in problems:
            print("  ·", msg)
    return 0


def cmd_serve(args) -> int:
    from .server import serve
    serve(args.data, port=args.port, open_browser=not args.no_browser,
          current_week=args.current_week, template=args.template)
    return 0


def main(argv: Optional[List[str]] = None) -> int:
    ap = argparse.ArgumentParser(prog="gmr")
    sub = ap.add_subparsers(dest="cmd", required=True)

    for name in ("check", "run"):
        p = sub.add_parser(name)
        p.add_argument("--data", default="../WK2647-GMR")
        p.add_argument("--out", default="out")
        p.add_argument("--template", default=None)
        p.add_argument("--current-week", default=None)
        p.add_argument("--max-warnings", type=int, default=12)
        p.set_defaults(func=cmd_check if name == "check" else cmd_run)

    p = sub.add_parser("serve")
    p.add_argument("--data", default="../WK2647-GMR")
    p.add_argument("--port", type=int, default=0)
    p.add_argument("--current-week", default=None)
    p.add_argument("--template", default=None)
    p.add_argument("--no-browser", action="store_true")
    p.set_defaults(func=cmd_serve)

    args = ap.parse_args(argv)
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
