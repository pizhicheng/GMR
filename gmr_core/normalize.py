"""料号与枚举归一 —— 全项目第二根桩。

真实数据里的坑（全部来自 WK2647 样本）：
    12NC      数字与字符串混存：929004610402 / '929004610402' / ' 929004610402' / 929004610402.0
    P/N       一格多编码：'YYDF-000000-000A15\\nYYDF-000000-000A17' -> 视为同一物料
    F 列 12NC 换行分隔、带尾随 '\\n'
    型号       'Indoor '（尾空格）/ 'indoor' / 'NEON' / 'neon' —— 同一产品，需归一
              但 'indoor' 与 'indoor Pro' / 'NEON' / 'OUTDOOR' 是不同品类，绝不合并
    地区       'EU' / 'EU+ANZ'（复合，属配件）/ 大小写
    订单号     ' VNCGDD26110022'（前导空格）

本模块只做"把一格脏值翻译成干净值"，**不做业务判断**：
认不出来的返回 None / ""，由调用方记入问题清单，绝不静默当作 0。
"""
from __future__ import annotations

import datetime as _dt
import math
import re
from typing import List, Optional

__all__ = [
    "norm_12nc", "norm_pn", "split_pns", "norm_model", "model_family",
    "norm_region", "split_12nc_cell", "norm_text", "norm_order_no", "norm_date",
    "to_number", "to_int",
]

# 空白：普通空格、全角空格、不换行空格、零宽字符
_SPACES = re.compile(r"[\s\u3000\u00a0\u200b\ufeff]+")
_FULLWIDTH_DIGITS = str.maketrans("０１２３４５６７８９", "0123456789")


def norm_text(v) -> str:
    """通用文本归一：去首尾空白、压缩中间空白、去零宽字符。"""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        # Excel 里长数字常被存成 929004610402.0
        return str(int(v))
    return _SPACES.sub(" ", str(v)).strip()


# ---------------------------------------------------------------------------
# 数字
# ---------------------------------------------------------------------------
_NUM_JUNK = {"", "-", "--", "—", "/", "n/a", "na", "null", "none", "#value!", "#n/a",
             "#ref!", "#div/0!", "待定", "处理中", "暂无"}


def to_number(v) -> Optional[float]:
    """把一格值尽力转成 float；转不了返回 None。

    能处理：1200 / '1,200' / ' 1200.5 ' / '1 200' / '1200pcs' / 全角数字 / '１２３'
    不能处理（返回 None，调用方须进问题清单）：'' / '待定' / '#VALUE!' / '处理中' / True

    >>> to_number('1,200')
    1200.0
    >>> to_number('#VALUE!') is None
    True
    """
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        if isinstance(v, float) and (math.isnan(v) or math.isinf(v)):
            return None
        return float(v)
    s = norm_text(v).translate(_FULLWIDTH_DIGITS)
    if not s or s.strip().lower() in _NUM_JUNK:
        return None
    s = s.replace(",", "").replace("，", "").replace(" ", "")
    try:
        return float(s)
    except ValueError:
        pass
    # '1200pcs' / '1200 个' 这类带单位的
    m = re.match(r"^([+-]?\d+(?:\.\d+)?)", s)
    if m:
        try:
            return float(m.group(1))
        except ValueError:
            return None
    return None


def to_int(v) -> Optional[int]:
    """整数版本，供 MOQ / L/T 使用。"""
    n = to_number(v)
    if n is None:
        return None
    try:
        return int(round(n))
    except (ValueError, OverflowError):
        return None


# ---------------------------------------------------------------------------
# 12NC
# ---------------------------------------------------------------------------
_RE_12NC = re.compile(r"^\d{8,14}$")


def norm_12nc(v) -> str:
    """12NC 归一为纯数字字符串；不是一串数字就返回 ""（由调用方进问题清单）。

    真实 833 里存在 `ANZ彩盒（929004276604）` 这种文本 SKU，旧实现会把它当成
    一个合法 12NC 塞进归类异常清单，既难读也容易误判。

    >>> norm_12nc(929004610402)
    '929004610402'
    >>> norm_12nc(' 929004610402 ')
    '929004610402'
    >>> norm_12nc(929004610402.0)
    '929004610402'
    >>> norm_12nc('ANZ彩盒（929004276604）')
    ''
    """
    if v is None or isinstance(v, bool):
        return ""
    if isinstance(v, float):
        if not v.is_integer():
            # 科学计数法（Excel 把长数字显示成 9.29005E+11）
            s = f"{v:.0f}" if abs(v) >= 1e10 else str(v)
            return s if _RE_12NC.match(s) else ""
        return str(int(v))
    if isinstance(v, int):
        return str(v)
    s = norm_text(v).translate(_FULLWIDTH_DIGITS)
    s = s.replace("'", "").replace('"', "")
    s = re.sub(r"\.0+$", "", s)
    s = s.replace(" ", "")
    if re.fullmatch(r"[0-9.]+[eE][+-]?\d+", s):
        try:
            s = f"{float(s):.0f}"
        except ValueError:
            return ""
    return s if _RE_12NC.match(s) else ""


def split_12nc_cell(v) -> List[str]:
    """GMR 表 F 列（Including product 12NC）是多行多值，拆成列表。"""
    if v is None:
        return []
    parts = re.split(r"[\s,;/|、]+", str(v))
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
    parts = re.split(r"[\s,;/|、]+", str(v).replace("\u3000", " "))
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


_EXCEL_EPOCH = _dt.date(1899, 12, 30)   # Excel 序列号的 0 点


def norm_date(v):
    """日期兼容 'YYYY/M/D'、'M/D/YYYY'、datetime、'2026-1-28出货'、'2026年1月28日' 等。

    返回 datetime.date 或 None。识别不出（如 '处理中'）返回 None，
    由调用方记入告警清单，不静默丢弃。
    """
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, _dt.datetime):
        return v.date()
    if isinstance(v, _dt.date):
        return v
    if isinstance(v, (int, float)):
        # Excel 里日期被存成序列号（数字），1990-2099 的合理区间
        if 32000 <= float(v) <= 73500:
            try:
                return _EXCEL_EPOCH + _dt.timedelta(days=int(v))
            except (ValueError, OverflowError):
                return None
        return None

    s = norm_text(v).translate(_FULLWIDTH_DIGITS)
    if not s:
        return None

    # 2026-11-18 / 2026.11.18 / 2026/11/18 / 2026年11月18日（可能带前后缀文字）
    m = re.search(r"(\d{4})\s*[-./年]\s*(\d{1,2})\s*[-./月]\s*(\d{1,2})", s)
    if m:
        try:
            return _dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None

    # 11/18/2026 或 18/11/2026：谁大于 12 谁是日，都 ≤12 时按美式 M/D/Y
    m = re.search(r"(\d{1,2})\s*[-./]\s*(\d{1,2})\s*[-./]\s*(\d{4})", s)
    if m:
        a, b, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        month, day = (b, a) if a > 12 else (a, b)
        if a > 12:            # 18/11/2026 -> 日/月/年
            month, day = b, a
        try:
            return _dt.date(y, month, day)
        except ValueError:
            return None

    # 纯日期数字 20261118
    m = re.fullmatch(r"(20\d{2})(\d{2})(\d{2})", s)
    if m:
        try:
            return _dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    return None
