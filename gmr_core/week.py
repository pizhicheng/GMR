"""周编码（WeekKey）—— 全项目第一根桩。

业务现状里同一个"周"有多种写法，且存在 53 周年份（2026 年 ISO 有 53 周）：

    WK2647        GMR 表列头、文件名
    W47 2026      客户 FCST 列头
    WK2710        2027 年第 10 周
    W10 2027      同上（电源规格表写法）
    2026W50       Balance 页
    W272027       脏值（电源规格表，实为 W27 2027）

统一内部表示：WeekKey(year, week)，严格按 ISO 8601。
"""
from __future__ import annotations

import datetime as _dt
import re
from dataclasses import dataclass
from functools import total_ordering
from typing import Iterable, List, Optional, Tuple

__all__ = ["WeekKey", "parse_week", "weeks_between", "week_range", "iso_weeks_in_year"]


@total_ordering
@dataclass(frozen=True, order=False)
class WeekKey:
    year: int
    week: int

    def __post_init__(self) -> None:
        if not (1 <= self.week <= 53):
            raise ValueError(f"week out of range: {self.week}")
        if not (2000 <= self.year <= 2100):
            raise ValueError(f"year out of range: {self.year}")
        # 53 周只在 ISO 允许的年份出现
        if self.week == 53 and iso_weeks_in_year(self.year) != 53:
            raise ValueError(f"{self.year} has only {iso_weeks_in_year(self.year)} ISO weeks")

    # ---------- 排序 / 比较 ----------
    def _key(self) -> Tuple[int, int]:
        return (self.year, self.week)

    def __lt__(self, other: "WeekKey") -> bool:
        return self._key() < other._key()

    def __eq__(self, other: object) -> bool:
        return isinstance(other, WeekKey) and self._key() == other._key()

    def __hash__(self) -> int:
        return hash(self._key())

    # ---------- 输出 ----------
    def gmr(self) -> str:
        """GMR 表列头写法：WK2647"""
        return f"WK{self.year % 100:02d}{self.week:02d}"

    def fcst(self) -> str:
        """客户 FCST 列头写法：W47 2026"""
        return f"W{self.week:02d} {self.year}"

    def spec(self) -> str:
        """电源规格表写法：W47 2027"""
        return f"W{self.week} {self.year}"

    def iso(self) -> str:
        """内部标准写法：2026W47"""
        return f"{self.year}W{self.week:02d}"

    def __str__(self) -> str:
        return self.iso()

    # ---------- 日期换算 ----------
    def monday(self) -> _dt.date:
        return _dt.date.fromisocalendar(self.year, self.week, 1)

    def sunday(self) -> _dt.date:
        return _dt.date.fromisocalendar(self.year, self.week, 7)

    def contains(self, day: _dt.date) -> bool:
        return self.monday() <= day <= self.sunday()

    def shift(self, n: int) -> "WeekKey":
        return from_date(self.monday() + _dt.timedelta(weeks=n))


def iso_weeks_in_year(year: int) -> int:
    """返回该年 ISO 周数（52 或 53）。2026 年为 53 周。"""
    for w in (53, 52):
        try:
            _dt.date.fromisocalendar(year, w, 1)
            return w
        except ValueError:
            continue
    raise ValueError(f"bad year {year}")


def from_date(day: _dt.date) -> WeekKey:
    y, w, _ = day.isocalendar()
    return WeekKey(y, w)


# ---------------------------------------------------------------------------
# 解析：容忍业务里出现过的各种写法
# ---------------------------------------------------------------------------
_RE_GMR = re.compile(r"^\s*WK\s*(\d{4})\s*$", re.I)          # WK2647
_RE_FCST = re.compile(r"^\s*W(\d{1,2})\s+(\d{4})\s*$", re.I)   # W47 2026
_RE_ISO = re.compile(r"^\s*(\d{4})\s*[Ww](\d{1,2})\s*$")       # 2026W47
_RE_BAL = re.compile(r"^\s*(\d{4})\s*[Ww](\d{1,2})\s*$")       # 2026W50
_RE_DIRTY = re.compile(r"^\s*W\s*(\d{1,2})\s*(\d{4})\s*$", re.I)  # W272027（脏）


def parse_week(raw) -> Optional[WeekKey]:
    """把任意写法解析成 WeekKey；无法识别返回 None（由调用方进告警清单）。"""
    if raw is None:
        return None
    if isinstance(raw, WeekKey):
        return raw
    if isinstance(raw, (_dt.date, _dt.datetime)):
        return from_date(raw if isinstance(raw, _dt.date) else raw.date())

    s = str(raw).strip().replace("\u3000", " ")
    if not s:
        return None

    # WK2647 —— 4 位 = 2 位年 + 2 位周
    m = _RE_GMR.match(s)
    if m:
        y = 2000 + int(m.group(1)[:2])
        w = int(m.group(1)[2:])
        try:
            return WeekKey(y, w)
        except ValueError:
            return None

    # W47 2026 / W47/2026
    m = _RE_FCST.match(s)
    if m:
        try:
            return WeekKey(int(m.group(2)), int(m.group(1)))
        except ValueError:
            return None

    # 2026W47
    m = _RE_ISO.match(s)
    if m:
        try:
            return WeekKey(int(m.group(1)), int(m.group(2)))
        except ValueError:
            return None

    # 脏值 W272027 -> W27 2027（电源规格表里真实存在）
    m = _RE_DIRTY.match(s)
    if m:
        w, y = int(m.group(1)), int(m.group(2))
        try:
            return WeekKey(y, w)
        except ValueError:
            return None

    return None


def weeks_between(start: WeekKey, end: WeekKey) -> List[WeekKey]:
    """闭区间 [start, end] 的连续周列表。"""
    if end < start:
        return []
    out: List[WeekKey] = []
    cur = start
    while cur <= end:
        out.append(cur)
        cur = cur.shift(1)
    return out


def week_range(start: WeekKey, count: int) -> List[WeekKey]:
    return [start.shift(i) for i in range(count)]


def parse_week_headers(headers: Iterable) -> List[Tuple[WeekKey, int]]:
    """从表头列表里提取 (WeekKey, 列下标)，跳过无法识别的列。"""
    out: List[Tuple[WeekKey, int]] = []
    for idx, h in enumerate(headers):
        wk = parse_week(h)
        if wk is not None:
            out.append((wk, idx))
    return out
