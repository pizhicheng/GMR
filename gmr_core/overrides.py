"""人工调整（override）—— 不覆盖系统数据，只做叠加，全程留痕。

对应产品设计 F7「手工调整与留痕」的最小可用版：
    * 系统算出来的 Order / Intake / Supply / Stock 是**基线**，永不改写；
    * 人工修改存成一条独立的 override 记录（哪一行、哪一周、原值、新值、原因、时间）；
    * 计算时把 override 叠加上去，再重算 Shortage 与三个汇总指标；
    * 同一个格子再次修改时是"替换"而不是叠加，`prev` 保留最初的原值；
    * 可以按条撤销，撤销后立刻回到系统值。

存储：<数据目录>/.gmr-overrides.json（跟数据一起走，换电脑拷目录即可）。
"""
from __future__ import annotations

import json
import os
import time
import uuid
from dataclasses import dataclass, asdict
from typing import Dict, Iterable, List, Optional, Sequence, Tuple

__all__ = ["Override", "OverrideStore", "OverrideError", "SERIES",
           "SERIES_LABEL", "OVERRIDE_FILE"]

SERIES = ("order", "intake", "supply", "stock")
SERIES_LABEL = {"order": "Order 实单", "intake": "Intake 预测",
                "supply": "Supply 来料", "stock": "Stock 库存"}
OVERRIDE_FILE = ".gmr-overrides.json"
MAX_ITEMS = 5000
MIN_REASON = 2


class OverrideError(ValueError):
    def __init__(self, message: str, hint: str = ""):
        super().__init__(message)
        self.message = message
        self.hint = hint


@dataclass(frozen=True)
class Override:
    id: str
    key: str
    series: str
    week: str          # iso；stock 为空串
    value: float
    prev: Optional[float]
    reason: str
    user: str
    at: float
    revised: int = 1

    def as_dict(self, material: str = "", spec: str = "") -> dict:
        d = asdict(self)
        d["series_label"] = SERIES_LABEL.get(self.series, self.series)
        d["pn"] = material
        d["spec"] = spec
        d["at_text"] = time.strftime("%Y-%m-%d %H:%M", time.localtime(self.at))
        d["diff"] = None if self.prev is None else round(self.value - self.prev, 4)
        return d


class OverrideStore:
    def __init__(self, root: str):
        self.root = os.path.abspath(root)
        self.path = os.path.join(self.root, OVERRIDE_FILE)

    # ---------------- 读写 ----------------
    def load(self) -> List[Override]:
        try:
            with open(self.path, "r", encoding="utf-8") as fh:
                data = json.load(fh)
        except (OSError, ValueError):
            return []
        out = []
        for raw in (data.get("items") if isinstance(data, dict) else data) or []:
            try:
                out.append(Override(
                    id=str(raw["id"]), key=str(raw["key"]),
                    series=str(raw["series"]), week=str(raw.get("week", "")),
                    value=float(raw["value"]), prev=raw.get("prev"),
                    reason=str(raw.get("reason", "")), user=str(raw.get("user", "")),
                    at=float(raw.get("at", 0)), revised=int(raw.get("revised", 1)),
                ))
            except (KeyError, TypeError, ValueError):
                continue
        return out

    def save(self, items: Sequence[Override]) -> None:
        os.makedirs(self.root, exist_ok=True)
        tmp = self.path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as fh:
            json.dump({"version": 1, "items": [asdict(o) for o in items]},
                      fh, ensure_ascii=False, indent=1)
            fh.flush()
            os.fsync(fh.fileno())
        os.replace(tmp, self.path)

    def stamp(self) -> str:
        items = self.load()
        return f"{len(items)}:{int(max((o.at for o in items), default=0))}"

    # ---------------- 修改 ----------------
    def upsert(self, changes: Iterable[dict], reason: str, user: str,
               *, weeks: Iterable[str], materials: Dict[str, Tuple[str, str]],
               prev_lookup) -> List[Override]:
        """批量写入。changes: [{key, series, week, value}]。

        prev_lookup(key, series, week) -> 当前系统值（用于记录"原值"）。
        """
        reason = (reason or "").strip()
        if len(reason) < MIN_REASON:
            raise OverrideError("请填写修改原因", "至少 2 个字，方便以后追溯")
        user = (user or "本机用户").strip()[:40]
        week_set = set(weeks)
        items = self.load()
        index = {(o.key, o.series, o.week): i for i, o in enumerate(items)}
        added: List[Override] = []

        for c in changes:
            key = str(c.get("key") or "")
            series = str(c.get("series") or "")
            week = str(c.get("week") or "")
            if key not in materials:
                raise OverrideError(f"找不到物料：{key}", "刷新页面后重试")
            if series not in SERIES:
                raise OverrideError(f"不支持的字段：{series}")
            if series != "stock":
                if week not in week_set:
                    raise OverrideError(f"周次不在本次计算范围内：{week}",
                                        "重新计算后再改")
            else:
                week = ""
            try:
                value = float(c.get("value"))
            except (TypeError, ValueError):
                raise OverrideError("数量必须是数字", f"收到：{c.get('value')!r}")
            if value < 0:
                raise OverrideError("数量不能为负数", "如需表达缺料请改到对应周")
            if value > 1e9:
                raise OverrideError("数量过大（超过 10 亿）", "确认是否多输了几个 0")

            old_i = index.get((key, series, week))
            if old_i is not None:
                old = items[old_i]
                new = Override(id=old.id, key=key, series=series, week=week,
                               value=value, prev=old.prev, reason=reason,
                               user=user, at=time.time(),
                               revised=old.revised + 1)
                items[old_i] = new
            else:
                if len(items) >= MAX_ITEMS:
                    raise OverrideError(f"调整记录超过 {MAX_ITEMS} 条",
                                        "先撤销一些历史调整")
                prev = prev_lookup(key, series, week)
                new = Override(id=uuid.uuid4().hex[:12], key=key, series=series,
                               week=week, value=value,
                               prev=None if prev is None else float(prev),
                               reason=reason, user=user, at=time.time())
                items.append(new)
                index[(key, series, week)] = len(items) - 1
            added.append(new)

        self.save(items)
        return added

    def delete(self, override_id: str) -> bool:
        items = self.load()
        keep = [o for o in items if o.id != override_id]
        if len(keep) == len(items):
            return False
        self.save(keep)
        return True

    def clear(self) -> int:
        n = len(self.load())
        self.save([])
        return n

    def to_engine(self) -> List[dict]:
        """给 engine.compute 用的轻量结构。"""
        return [{"key": o.key, "series": o.series, "week": o.week,
                 "value": o.value} for o in self.load()]
