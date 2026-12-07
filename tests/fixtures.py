# -*- coding: utf-8 -*-
"""测试用最小数据集 —— 不依赖客户样本（WK2647-GMR 不在仓库里）。

刻意做成"小而刁钻"：包含真实数据里的几类脏值（处理中 / 待定 / 空 SKU /
未归属 12NC / 重复库存行 / 人工维护组），用来锁住鲁棒性行为。
"""
from __future__ import annotations

import datetime as dt
import os

import openpyxl

WEEKS = ["WK2647", "WK2648", "WK2649", "WK2650"]
FIRST_WEEK_COL = 24
LABEL_COL = 23

GMR_HEAD = {1: "TYPE", 5: "P/N", 6: "Including product 12NC", 7: "DESCRIPTION",
            8: "TOTAL USAGE", 9: "UNIT", 10: "MANUFACTURER", 11: "PH-12NC",
            12: "MPN", 13: "MOQ", 14: "MPQ", 15: "L/T",
            19: "Stock", 20: "FO shortage", 21: "Open PO", 22: "Total shortage"}

MATERIALS = [
    # (type, pn, spec, usage, ph, 12ncs)
    ("TB电源", "OB-10000000-01", "IP20欧规20WCE", 1, "442296444801",
     ["929004610401", "929004610402"]),
    ("配件", "RA-20120500-07", "室内安装卡扣", 10, "442296444802",
     ["929004610403"]),
    ("TB电源", "OB-40962400-06", "IP20美规20WUL+CUL Vietnam", 1, "442296444861",
     ["929004610404"]),
]

# 越南人工组的 Stock 由 GMR 表手工填写，程序不再用每周物料盘算覆盖。
MANUAL_STOCK = {"OB-40962400-06": 999.0}


def _gmr(out_dir: str, sheet: str = "WK47 GMR") -> str:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    for col, title in GMR_HEAD.items():
        ws.cell(row=1, column=col, value=title)
    for i, w in enumerate(WEEKS):
        ws.cell(row=1, column=FIRST_WEEK_COL + i, value=w)

    row = 2
    for mtype, pn, spec, usage, ph, ncs in MATERIALS:
        base = {
            "label_col": LABEL_COL, "mtype": mtype, "pn": pn, "spec": spec,
            "usage": usage, "ph": ph, "ncs": "\n".join(ncs),
        }
        for offset, label in enumerate(("Order", "Intake", "Supply", "Shortage")):
            r = row + offset
            ws.cell(row=r, column=LABEL_COL, value=label)
            if offset == 0:
                ws.cell(row=r, column=1, value=base["mtype"])
                ws.cell(row=r, column=5, value=base["pn"])
                ws.cell(row=r, column=6, value=base["ncs"])
                ws.cell(row=r, column=7, value=base["spec"])
                ws.cell(row=r, column=8, value=base["usage"])
                ws.cell(row=r, column=9, value="PCS")
                ws.cell(row=r, column=10, value="天宝")
                ws.cell(row=r, column=11, value=base["ph"])
                ws.cell(row=r, column=12, value="S020-test")
                ws.cell(row=r, column=13, value=100)
                ws.cell(row=r, column=14, value=1)
                ws.cell(row=r, column=15, value=4)
                if pn in MANUAL_STOCK:
                    ws.cell(row=r, column=19, value=MANUAL_STOCK[pn])
        row += 4
    path = os.path.join(out_dir, "KingUnion GMR WK2647.xlsx")
    wb.save(path)
    return path


def _fcst(out_dir: str) -> str:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Intake Plan"
    head = ["Version", "Product ID", "Product Description",
            "Base UOM to PCE Conversion", "Key Figure"]
    for i, h in enumerate(head, start=1):
        ws.cell(row=1, column=i, value=h)
    for i, w in enumerate(WEEKS):
        ws.cell(row=1, column=6 + i, value="W" + w[-2:] + " 2026")

    rows = [
        ("929004610401", "HUE STRIP 3M", 1, "Vendor Intake Plan - Unconstr - Snapshot", [100, 200, 0, 0]),
        ("929004610401", "HUE STRIP 3M", 1, "Production Requested (Vendor)", [10, 0, 0, 0]),
        ("929004610403", "卡扣", 10, "Vendor Intake Plan - Unconstr - Snapshot", [0, 5, 0, 0]),
        ("929004610404", "越南电源", 1, "Vendor Intake Plan - Unconstr - Snapshot", [7, 0, 0, 0]),
        # 没有任何物料认领的 12NC
        ("929004619999", "未知成品", 1, "Vendor Intake Plan - Unconstr - Snapshot", [0, 50, 0, 0]),
    ]
    r = 2
    for nc, desc, conv, kf, vals in rows:
        ws.cell(row=r, column=1, value="v1")
        ws.cell(row=r, column=2, value=nc)
        ws.cell(row=r, column=3, value=desc)
        ws.cell(row=r, column=4, value=conv)
        ws.cell(row=r, column=5, value=kf)
        for i, v in enumerate(vals):
            ws.cell(row=r, column=6 + i, value=v)
        r += 1
    # 一个 #VALUE! 脏值
    ws.cell(row=r, column=1, value="v1")
    ws.cell(row=r, column=2, value="929004610402")
    ws.cell(row=r, column=3, value="脏值测试")
    ws.cell(row=r, column=4, value=1)
    ws.cell(row=r, column=5, value="Vendor Intake Plan - Unconstr - Snapshot")
    ws.cell(row=r, column=6, value="#VALUE!")
    ws.cell(row=r, column=7, value=30)

    path = os.path.join(out_dir, "WK2647 FCST KingUnion.xlsx")
    wb.save(path)
    return path


def _orders(out_dir: str) -> str:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "订单总表-20260224"
    head = ["序号", "要求入库交期", "PO", "Customer PO", "目的地", "SKU",
            "数量", "型号", "地区", "订单状态", "交货优先级"]
    for i, h in enumerate(head, start=1):
        ws.cell(row=1, column=i, value=h)

    good_week = dt.date(2026, 11, 18)      # 2026W47，提前一周 -> 2026W46（窗口外）
    in_window = dt.date(2026, 11, 25)      # 2026W48 -> 提前一周 = WK2647 ✓
    rows = [
        (1, in_window, "P1", "C1", "EU", "929004610401", 300, "Indoor ", "EU", "已出货", "1"),
        (2, in_window, "P2", "C2", "EU", "929004610403", 4, "indoor", "EU", "生产中", "2"),
        (3, "处理中", "P3", "C3", "UK", "929004610402", 500, "NEON", "UK", "未出货", "1"),
        (4, good_week, "P4", "C4", "EU", "929004610401", 60, "indoor Pro", "EU", "已出货", "1"),
        (5, in_window, "P5", "C5", "EU", "", 10, "indoor", "EU", "已出货", "1"),
        (6, in_window, "P6", "C6", "EU", "929004610401", "待定", "indoor", "EU", "已出货", "1"),
        (7, in_window, "P7", "C7", "EU", "929004610401", 999, "indoor", "EU", "已出货", "OK"),
    ]
    r = 2
    for row in rows:
        for i, v in enumerate(row, start=1):
            ws.cell(row=r, column=i, value=v)
        r += 1
    path = os.path.join(out_dir, "833订单管理表-2026-11-17-V2.xlsx")
    wb.save(path)
    return path


def _undelivered(out_dir: str) -> str:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    head = ["客户物料号", "产品编号", "出货数量", "到货时间",
            "惠州销售订单号", "P.O."]
    for i, h in enumerate(head, start=1):
        ws.cell(row=1, column=i, value=h)
    rows = [
        ("OB-10000000-01", "442296444801", 250, dt.date(2026, 11, 25), "SO1", "PO1"),
        ("OB-10000000-01", "442296444801", 40, "处理中", "SO2", "PO2"),
        ("RA-20120500-07", "442296444802", 12, dt.date(2026, 11, 25), "SO3", "PO3"),
    ]
    r = 2
    for row in rows:
        for i, v in enumerate(row, start=1):
            ws.cell(row=r, column=i, value=v)
        r += 1
    path = os.path.join(out_dir, "金鼎胜未交货订单-需要推迟的订单需求.11.26.xlsx")
    wb.save(path)
    return path


def _stock(out_dir: str) -> str:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "物料盘算"
    ws.cell(row=1, column=1, value="物料编码")
    ws.cell(row=1, column=2, value="金鼎胜库存数量")
    rows = [("OB-10000000-01", 1000), ("OB-10000000-01", 20),
            ("RA-20120500-07", 10), ("OB-40962400-06", 999)]
    r = 2
    for pn, qty in rows:
        ws.cell(row=r, column=1, value=pn)
        ws.cell(row=r, column=2, value=qty)
        r += 1
    path = os.path.join(out_dir, "每周物料盘算填写-2026.11.18.xlsx")
    wb.save(path)
    return path


def make_all(out_dir: str) -> dict:
    """生成 5 份小样本，返回 {kind: 路径}。"""
    os.makedirs(out_dir, exist_ok=True)
    return {"gmr": _gmr(out_dir), "fcst": _fcst(out_dir),
            "orders": _orders(out_dir), "undelivered": _undelivered(out_dir),
            "stock": _stock(out_dir)}
