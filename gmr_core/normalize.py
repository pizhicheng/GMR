"""料号与枚举归一 —— 全项目第二根桩。

真实数据里的坑（全部来自 WK2647 样本）：
    12NC      数字与字符串混存：929004610402 / '929004610402' / ' 929004610402' / 929004610402.0
    P/N       一格多编码：'YYDF-000000-000A15\\nYYDF-000000-000A17' -> 视为同一物料
    F 列 12NC 换行分隔、带尾随 '\\n'
    型号       'Indoor '（尾空格）/ 'indoor' / 'NEON' / 'neon' —— 同一产品，需归一
              但 'indoor' 与 'indoor Pro' / 'NEON' / 'OUTDOOR' 是不同品类，绝不合并
    地区       'EU' / 'EU+ANZ'（复合，属配件）/ 大小写
    订单号     ' VNCGDD26110022'（前导空格）
"""
from __future__ import annotations

import re
from typing import List, Optional

__all__ = [
    "norm_12nc", "norm_pn", "split_pns", "norm_model", "model_family",
    "norm_region", "split_12nc_cell", "norm_text", "norm_order_no", "norm_date",
]

_SPACES = re.compile(r"[\s\u3000]+")


def norm_text(v) -> str:
    """通用文本归一：去首尾空白、压缩中间空白。"""
    if v is None:
        return ""
    return _SPACES.sub(" ", str(v)).strip()


# ---------------------------------------------------------------------------
# 12NC
# ---------------------------------------------------------------------------
def norm_12nc(v) -> str:
    """12NC 归一为纯数字字符串。

    >>> norm_12nc(929004610402)
    '929004610402'
    >>> norm_12nc(' 929004610402 ')
    '929004610402'
    >>> norm_12nc(929004610402.0)
    '929004610402'
    >>> norm_12nc('')
    ''
    """
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    if isinstance(v, int):
        return str(v)
    s = str(v).strip().replace("\u3000", "")
    if s.endswith(".0"):
        s = s[:-2]
    s = s.replace("'", "").replace('"', "").replace(" ", "")
    return s


def split_12nc_cell(v) -> List[str]:
    """GMR 表 F 列（Including product 12NC）是多行多值，拆成列表。"""
    if v is None:
        return []
    parts = re.split(r"[\s,;/|]+", str(v))
    out: List[str] = []
    for p in parts:
        n = norm_12nc(p)
        if n and n not in out:
            out.append(n)
    return out


# ---------------------------------------------------------------------------
# P/N（金鼎胜内部物料编码）
# ---------------------------------------------------------------------------
def split_pns(v) -> List[str]:
    """一格多编码拆分：'YYDF-000000-000A15\\nYYDF-000000-000A17' -> 两个编码。

    业务确认：A15 / A17 是同一物料的两种编码，入库时取第一个为主编码，
    其余记别名，不视为两个物料。
    """
    if v is None:
        return []
    parts = re.split(r"[\s,;/|]+", str(v).replace("\u3000", " "))
    out: List[str] = []
    for p in parts:
        s = p.strip().upper()
        if s and s not in out:
            out.append(s)
    return out


def norm_pn(v) -> str:
    """P/N 归一：取主编码（第一个）。"""
    pns = split_pns(v)
    return pns[0] if pns else ""


# ---------------------------------------------------------------------------
# 型号（833 订单表）
# ---------------------------------------------------------------------------
# 已知品类：仅做"识别"，绝不跨品类合并
_MODEL_CANON = {
    "indoor": "INDOOR",            # 20W
    "indoorpro": "INDOOR_PRO",     # 60W
    "neon": "NEON",                # 30W 户外霓虹
    "outdoor": "OUTDOOR",          # 30W 户外
}


def norm_model(v) -> str:
    """型号归一：只看大小写与空格，不合并品类、不改写别名。

    >>> norm_model('Indoor ')
    'indoor'
    >>> norm_model('indoor')
    'indoor'
    >>> norm_model('indoor Pro')
    'indoorpro'
    """
    s = norm_text(v).lower()
    return s.replace(" ", "")


def model_family(v) -> Optional[str]:
    """把型号映射到四大品类；配件或未知返回 None。

    'indoor' 与 'indoor Pro' 是不同品类，不会合并。
    """
    key = norm_model(v)
    if key in _MODEL_CANON:
        return _MODEL_CANON[key]
    return None


# ---------------------------------------------------------------------------
# 地区
# ---------------------------------------------------------------------------
_REGION_ALIAS = {
    "EUROPE": "EU",
    "欧盟": "EU",
    "NAM": "NAM",
    "US": "NAM",
    "USA": "NAM",
    "NORTH AMERICA": "NAM",
}


def norm_region(v) -> str:
    """地区归一为大写；复合地区（EU+ANZ）保留原样，由归类逻辑决定去处。"""
    s = norm_text(v).upper().replace(" ", "")
    return _REGION_ALIAS.get(s, s)


# ---------------------------------------------------------------------------
# 其他
# ---------------------------------------------------------------------------
def norm_order_no(v) -> str:
    """订单号/PO 号：去前导空格（真实数据里有 ' VNCGDD26110022'）。"""
    return norm_text(v)


def norm_date(v):
    """日期兼容 'YYYY/M/D'、'M/D/YYYY'、datetime、'2026-1-28出货' 等。

    返回 datetime.date 或 None。识别不出（如 '处理中'）返回 None，
    由调用方记入告警清单，不静默丢弃。
    """
    import datetime as _dt

    if v is None:
        return None
    if isinstance(v, _dt.datetime):
        return v.date()
    if isinstance(v, _dt.date):
        return v
    s = norm_text(v)
    if not s:
        return None

    # 从自由文本里抠出日期（如 '2026-03-25出货'、'2026.12.24出货'）
    m = re.search(r"(\d{4})[-./](\d{1,2})[-./](\d{1,2})", s)
    if m:
        try:
            return _dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    m = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4})", s)
    if m:
        try:
            return _dt.date(int(m.group(3)), int(m.group(1)), int(m.group(2)))
        except ValueError:
            return None
    return None
