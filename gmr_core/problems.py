"""问题清单（Problem）—— 导入与计算过程中"所有不完美"的载体。

设计原则（对应客户确认的验收标准"不丢数"）：
    block  阻断：这份文件没法用来计算（表头找不到 / 必需列缺失 / 文件打不开）
    warn   告警：能算，但数据可疑（日期认不出 / 数量非数字 / 缺主数据）
    info   提示：数据质量建议（重复主键 / 模板里多出来的周列）

每条都带 file / sheet / row / column，界面必须能定位到"哪个文件第几行第几列"——
客户只有 9 小时窗口，报错必须精确，不能只给一句"导入失败"。
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Dict, Iterable, List, Optional

__all__ = ["Problem", "ProblemBag", "LEVELS", "LEVEL_LABEL"]

LEVELS = ("block", "warn", "info")
LEVEL_LABEL = {"block": "阻断", "warn": "告警", "info": "提示"}

# 同一条消息里最多保留的明细条数，防止一个烂文件刷出 2 万条
MAX_PER_MESSAGE = 200


@dataclass(frozen=True)
class Problem:
    level: str
    file: str
    message: str
    sheet: str = ""
    row: Optional[int] = None
    column: str = ""
    hint: str = ""

    def __post_init__(self) -> None:
        if self.level not in LEVELS:
            raise ValueError(f"bad level: {self.level}")

    def where(self) -> str:
        parts = [self.file or "—"]
        if self.sheet:
            parts.append(f"表 {self.sheet}")
        if self.row:
            parts.append(f"第 {self.row} 行")
        if self.column:
            parts.append(f"列 {self.column}")
        return " / ".join(parts)

    def as_text(self) -> str:
        s = f"[{LEVEL_LABEL[self.level]}] {self.where()} — {self.message}"
        if self.hint:
            s += f"（{self.hint}）"
        return s

    def as_dict(self) -> dict:
        return {"level": self.level, "file": self.file, "sheet": self.sheet,
                "row": self.row, "column": self.column, "message": self.message,
                "hint": self.hint, "where": self.where()}


@dataclass
class ProblemBag:
    """收集问题，并做"同类合并"，避免一个烂文件刷屏。"""

    items: List[Problem] = field(default_factory=list)
    _seen: Dict[str, int] = field(default_factory=dict, repr=False)

    def add(self, level: str, file: str, message: str, *, sheet: str = "",
            row: Optional[int] = None, column: str = "", hint: str = "",
            dedupe: bool = False) -> None:
        if dedupe:
            key = f"{level}|{file}|{sheet}|{column}|{message}"
            if self._seen.get(key, 0) >= 1:
                return
            self._seen[key] = 1
        self.items.append(Problem(level, file, message, sheet, row, column, hint))

    def extend(self, problems: Iterable[Problem]) -> None:
        self.items.extend(problems)

    def counts(self) -> Dict[str, int]:
        c = {lv: 0 for lv in LEVELS}
        for p in self.items:
            c[p.level] = c.get(p.level, 0) + 1
        return c

    def worst(self) -> Optional[str]:
        c = self.counts()
        for lv in LEVELS:
            if c[lv]:
                return lv
        return None

    def has_block(self) -> bool:
        return any(p.level == "block" for p in self.items)

    def sorted(self) -> List[Problem]:
        order = {lv: i for i, lv in enumerate(LEVELS)}
        return sorted(self.items, key=lambda p: (order[p.level], p.file, p.row or 0))

    def as_list(self, limit: int = MAX_PER_MESSAGE) -> List[dict]:
        return [p.as_dict() for p in self.sorted()[:limit]]

    def __len__(self) -> int:
        return len(self.items)
