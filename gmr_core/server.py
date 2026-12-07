"""本地 Web 服务 —— 界面 + 导入 + 导出 API。

设计要点（v1.1 重写）：
    * 不可变快照：每次计算生成一个完整 payload，整体替换；读接口永远拿到自洽的数据，
      不会读到"主数据换了一半、结果还是旧的"这种撕裂状态；
    * 一次坏导入不毁数据：新文件先写临时文件、探测表头、解析通过后才登记；
    * 不信任前端：文件名清洗、大小上限、zip 头校验、类型以表头为准；
    * 失败也说人话：每个异常都落成"哪个文件 / 哪一步 / 怎么办"，界面直接展示。

零额外依赖（标准库 http.server），打包后双击即用：
    python -m gmr_core.cli serve --data <数据目录>
"""
from __future__ import annotations

import json
import os
import shutil
import socket
import sys
import tempfile
import threading
import time
import traceback
import urllib.request
import webbrowser
from dataclasses import dataclass, field
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from typing import Dict, List, Optional, Tuple
from urllib.parse import parse_qs, quote, urlparse

from . import __version__, appconfig, build_time, winui
from .engine import ComputeError, GmrResult, compute
from .export_gmr import ExportReport, export_gmr, pick_gmr_sheet
from .ingest import (KIND_LABEL, KIND_ORDER, Diag, IngestError, load_fcst,
                     load_gmr_master, load_orders_833, load_stock,
                     load_undelivered, probe_file)
from .overrides import (OVERRIDE_FILE, SERIES_LABEL, OverrideError,
                        OverrideStore)
from .problems import LEVEL_LABEL, Problem, ProblemBag
from .store import DataStore, sha256_file, unique_dir, unique_path
from .week import WeekKey, parse_week

__all__ = ["serve", "AppState", "Snapshot", "KIND_LABEL"]

if getattr(sys, "frozen", False):
    WEB_DIR = os.path.join(getattr(sys, "_MEIPASS", ""), "gmr_core", "web")
else:
    WEB_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "web")

MAX_UPLOAD = 64 * 1024 * 1024          # 单文件 64MB，够用且防内存爆
KINDS = list(KIND_ORDER)
DEFAULT_PORT = 8765


class _Server(ThreadingHTTPServer):
    """禁用 SO_REUSEADDR：Windows 下它会让两个进程绑同一个端口都"成功"。

    那样第二个实例看起来起来了，但请求随机落到其中一个，排查起来很痛苦。
    """
    allow_reuse_address = False
    daemon_threads = True


# ---------------------------------------------------------------------------
@dataclass
class Snapshot:
    """一次完整计算的结果，构造后不再修改。"""
    version: int = 0
    built_at: float = 0.0
    stage: str = "loading"          # loading / ready / incomplete / error
    data: dict = field(default_factory=dict)
    error: str = ""
    error_hint: str = ""
    problems: List[dict] = field(default_factory=list)
    reports: List[dict] = field(default_factory=list)
    missing: List[str] = field(default_factory=list)
    elapsed_ms: int = 0
    week: str = ""

    def as_dict(self) -> dict:
        d = dict(self.data) if self.data else {}
        d.update({
            "ok": self.stage in ("ready", "incomplete"),
            "stage": self.stage,
            "version": self.version,
            "built_at": self.built_at,
            "elapsed_ms": self.elapsed_ms,
            "error": self.error,
            "error_hint": self.error_hint,
            "problems": self.problems,
            "problem_counts": _count(self.problems),
            "reports": self.reports,
            "missing": self.missing,
            "labels": KIND_LABEL,
            "levels": LEVEL_LABEL,
            "week": self.week,
            "data_dir": "",
        })
        return d


def _count(problems: List[dict]) -> Dict[str, int]:
    c = {lv: 0 for lv in LEVEL_LABEL}
    for p in problems:
        c[p.get("level", "info")] = c.get(p.get("level", "info"), 0) + 1
    return c


# ---------------------------------------------------------------------------
class AppState:
    def __init__(self, data_dir: str, current_week: Optional[str] = None,
                 template: Optional[str] = None):
        self.store = DataStore(data_dir)
        self.data_dir = self.store.root
        self.overrides = OverrideStore(self.store.root)
        self.template = template
        self.current_week = parse_week(current_week) if current_week else None
        self._lock = threading.RLock()
        self._snapshot = Snapshot(stage="loading")
        self._version = 0
        self._probe_cache: Dict[Tuple[str, float, int], Diag] = {}
        self._raw: Dict[str, dict] = {}
        self._base_result = None
        self._last_result = None
        self._thread = threading.Thread(target=self._boot, daemon=True)
        self._thread.start()

    # ---------------- 临时文件 ----------------
    def tmp_dir(self) -> str:
        """临时目录优先放数据目录下。

        打包后的机器上系统临时目录未必可写（企业管控、沙箱、磁盘清理策略），
        放在数据目录里最稳，导出完即删。
        """
        try:
            d = os.path.join(self.store.root, ".tmp")
            os.makedirs(d, exist_ok=True)
            return d
        except OSError:
            return tempfile.gettempdir()

    # ---------------- 探测缓存 ----------------
    def probe(self, path: str, kind: Optional[str] = None) -> Diag:
        try:
            mtime = os.path.getmtime(path)
            size = os.path.getsize(path)
        except OSError:
            return probe_file(path, kind)
        key = (os.path.abspath(path), mtime, size)
        hit = self._probe_cache.get(key)
        if hit is not None and (not kind or hit.kind == kind):
            return hit
        diag = probe_file(path, kind)
        self._probe_cache[key] = diag
        if len(self._probe_cache) > 50:
            self._probe_cache.clear()
        return diag

    # ---------------- 生命周期 ----------------
    def _boot(self) -> None:
        try:
            self.reload()
        except Exception as exc:      # 兜底：启动失败也要能打开页面看到原因
            self._set_snapshot(Snapshot(
                stage="error", error=f"{type(exc).__name__}: {exc}",
                error_hint="后台初始化失败；点『重新计算』重试，或检查数据目录权限",
                built_at=time.time()))

    def reload(self, week: Optional[str] = None) -> Snapshot:
        with self._lock:
            if week is not None and week != "":
                parsed = parse_week(week)
                if parsed is None:
                    self.current_week = None
                else:
                    self.current_week = parsed
            snap = self._build()
            self._version += 1
            snap.version = self._version
            self._snapshot = snap
            return snap

    def snapshot(self) -> Snapshot:
        return self._snapshot

    # ---------------- 核心：构建快照 ----------------
    def _build(self) -> Snapshot:
        t0 = time.time()
        self.store.ensure_dir()
        bag = ProblemBag()
        reports: List[dict] = []
        diags: Dict[str, Diag] = {}

        # 1) 认领目录里手工放入的 Excel（老用户的用法）
        try:
            self.store.adopt_unassigned(lambda p: self.probe(p), tuple(KINDS))
        except Exception:
            pass

        # 2) 逐个类型取文件
        paths: Dict[str, str] = {}
        missing: List[str] = []
        for kind in KINDS:
            p = self.store.path_for(kind)
            if p:
                paths[kind] = p
            else:
                missing.append(KIND_LABEL[kind])

        # 3) 缺文件：直接进"导入引导"态，顺带给出每类的预览
        if missing:
            for kind in KINDS:
                d = Diag(path=paths.get(kind, ""), kind=kind)
                if kind in paths:
                    try:
                        got = self.probe(paths[kind], kind)
                        got.kind = kind
                        d = got
                    except Exception as exc:
                        d.problems.append(Problem("warn", os.path.basename(paths[kind]),
                                                  f"预览失败：{exc}"))
                reports.append(d.as_dict())
                diags[kind] = d
                for pr in d.problems:
                    bag.items.append(pr)
            return Snapshot(
                stage="incomplete", missing=missing, reports=reports,
                problems=bag.as_list(), elapsed_ms=_ms(t0),
                week=(self.current_week.iso() if self.current_week else ""),
                data={"files": self._files_hint(paths), "materials": []})

        # 4) 逐个加载，单文件失败不拖死其它文件
        loaded: Dict[str, object] = {}
        loaders = {
            "gmr": lambda p: load_gmr_master(p, problems=bag, diag=_diag(diags, reports, "gmr", p)),
            "fcst": lambda p: load_fcst(p, problems=bag, diag=_diag(diags, reports, "fcst", p)),
            "orders": lambda p: load_orders_833(p, problems=bag, diag=_diag(diags, reports, "orders", p)),
            "undelivered": lambda p: load_undelivered(p, problems=bag, diag=_diag(diags, reports, "undelivered", p)),
            "stock": lambda p: load_stock(p, problems=bag, diag=_diag(diags, reports, "stock", p)),
        }
        blocked = False
        for kind in KINDS:
            d = _diag(diags, reports, kind, paths[kind])
            try:
                loaded[kind] = loaders[kind](paths[kind])
                d.data_rows = d.data_rows or _row_count(loaded[kind])
                if d.missing:
                    blocked = True
            except IngestError as exc:
                bag.add(exc.level, os.path.basename(paths[kind]), exc.message,
                        hint=exc.hint)
                blocked = True
            except Exception as exc:
                bag.add("block", os.path.basename(paths[kind]),
                        f"解析失败：{type(exc).__name__}: {exc}",
                        hint="把这份文件发给维护者，附上下面的错误信息")
                blocked = True
            finally:
                d.problems = [p for p in bag.items
                              if p.file == os.path.basename(paths[kind])]
                d.size = _size(paths[kind])
                d.mtime = _mtime(paths[kind])

        if blocked:
            return Snapshot(
                stage="incomplete", missing=[],
                reports=[diags[k].as_dict() for k in KINDS if k in diags],
                problems=bag.as_list(), elapsed_ms=_ms(t0),
                week=(self.current_week.iso() if self.current_week else ""),
                error="有文件存在阻断问题，暂不计算",
                error_hint="按下面的问题清单修好对应文件后点『重新计算』",
                data={"files": self._files_hint(paths), "materials": []})

        mats = loaded["gmr"]
        book = loaded["fcst"]
        orders = loaded["orders"][0] if isinstance(loaded["orders"], tuple) else loaded["orders"]
        undel = loaded["undelivered"][0] if isinstance(loaded["undelivered"], tuple) else loaded["undelivered"]
        stock = loaded["stock"]

        weeks = sorted(book.weeks)
        current = self.current_week
        if current is None:
            current = self._week_from_name(os.path.basename(paths["gmr"]))
        if current is None or current not in weeks:
            if current is not None and weeks:
                bag.add("warn", "计算",
                        f"GMR 文件名里的周 {current.gmr()} 不在预测周列里，改用 {weeks[0].gmr()}",
                        hint="这份 GMR 表可能是更早的版本；确认导入的是本周文件")
            current = weeks[0] if weeks else None

        oviews = self.overrides.load()
        ov_dicts = [{"key": o.key, "series": o.series, "week": o.week,
                     "value": o.value} for o in oviews]
        try:
            base = compute(mats, book, orders, undel, stock, weeks, current,
                           problems=ProblemBag())
            if ov_dicts:
                result = compute(mats, book, orders, undel, stock, weeks, current,
                                 problems=bag, overrides=ov_dicts)
            else:
                result = compute(mats, book, orders, undel, stock, weeks, current,
                                 problems=bag)
        except ComputeError as exc:
            self._last_result = None
            return Snapshot(
                stage="error", error=str(exc),
                error_hint="通常是 GMR 表或 FCST 表的表头/周列被改动；"
                           "看下面的问题清单定位到具体文件",
                reports=[diags[k].as_dict() for k in KINDS if k in diags],
                problems=bag.as_list(), elapsed_ms=_ms(t0),
                week=(current.iso() if current else ""),
                data={"files": self._files_hint(paths), "materials": []})
        self._last_result = result
        self._base_result = base

        # 人工调整里对不上当前数据的（物料被删、周超出范围）要显式提示
        if oviews:
            plan_by_key = {p.material.key: p for p in result.plans}
            week_iso = {w.iso() for w in weeks}
            orphan = [o for o in oviews
                      if o.key not in plan_by_key
                      or (o.series != "stock" and o.week not in week_iso)]
            if orphan:
                bag.add("warn", OVERRIDE_FILE,
                        f"{len(orphan)} 条人工调整对不上当前数据（物料或周已变化），未生效",
                        hint="可在『原始数据 → 调整记录』里撤销它们")
            manual_hit = [o for o in oviews
                          if o.key in plan_by_key and plan_by_key[o.key].manual]
            if manual_hit:
                bag.add("info", OVERRIDE_FILE,
                        f"{len(manual_hit)} 条调整落在人工维护组上，引擎不参与计算",
                        hint="越南人工组整组由业务维护，程序只保存记录")

        self._raw = self._build_raw(mats, book, orders, undel, stock, paths)
        payload = self._serialize(result, paths, bag,
                                  base if ov_dicts else None,
                                  ov_count=len(ov_dicts))
        stage = "ready" if not bag.has_block() else "incomplete"
        return Snapshot(
            stage=stage, data=payload, problems=bag.as_list(),
            reports=[_diag(diags, reports, k, paths[k]).as_dict() for k in KINDS],
            missing=[], elapsed_ms=_ms(t0),
            week=result.current_week.iso(),
            error="" if stage == "ready" else "有阻断级问题，结果仅供查看")

    def _week_from_name(self, name: str) -> Optional[WeekKey]:
        import re
        m = re.search(r"(WK\d{4}|\d{4}W\d{1,2})", name, re.I)
        return parse_week(m.group(1)) if m else None

    def _files_hint(self, paths: Dict[str, str]) -> Dict[str, dict]:
        out = {}
        for kind in KINDS:
            p = paths.get(kind)
            if not p:
                out[kind] = {"name": "", "label": KIND_LABEL[kind], "level": "missing"}
                continue
            d = self.probe(p, kind)
            out[kind] = {"name": os.path.basename(p), "label": KIND_LABEL[kind],
                         "level": d.level, "rows": d.data_rows,
                         "size": d.size or _size(p)}
        return out

    # ---------------- 序列化 ----------------
    def _serialize(self, r: GmrResult, paths: Dict[str, str],
                   bag: ProblemBag, base: Optional[GmrResult] = None,
                   ov_count: int = 0) -> dict:
        weeks = r.weeks
        cur = r.current_week
        headers = []
        for i, w in enumerate(weeks):
            headers.append({
                "iso": w.iso(), "gmr": w.gmr(), "week": w.week, "year": w.year,
                "label": w.gmr(), "past": w < cur, "current": w == cur, "index": i,
            })

        base_plans = {p.material.key: p for p in base.plans} if base else {}
        mats = []
        scale = 0.0
        for p in r.plans:
            m = p.material
            row = {
                "key": m.key,
                "pn": m.pn or f"(无P/N) {m.ph_12nc}",
                "ph": m.ph_12nc,
                "aliases": m.pn_aliases,
                "spec": m.spec,
                "type": m.mtype,
                "mfr": m.manufacturer,
                "mpn": m.mpn,
                "moq": m.moq, "mpq": m.mpq, "lt": m.lt_weeks,
                "usage": m.usage,
                "row": m.row,
                "needs_review": m.needs_review,
                "manual": p.manual,
                "stock": p.stock,
                "fo": p.fo_shortage,
                "openpo": p.open_po,
                "total": p.total_shortage,
                "risk": p.risk,
                "gap_week": p.first_gap_week.gmr() if p.first_gap_week else "",
                "worst_gap": p.worst_gap,
                "worst_week": p.worst_gap_week.gmr() if p.worst_gap_week else "",
                "shortage": [p.shortage.get(w, 0) for w in weeks],
                "order": [p.order.get(w, 0) for w in weeks],
                "intake": [p.intake.get(w, 0) for w in weeks],
                "supply": [p.supply.get(w, 0) for w in weeks],
                "overridden": sorted([list(x) for x in p.overridden]),
                "calc": p.calc,
                "source": p.source,
            }
            # 有调整时附带基线，供前端「仅系统值 / 含人工调整」切换
            bp = base_plans.get(m.key)
            if bp is not None:
                row["base"] = {
                    "stock": bp.stock,
                    "fo": bp.fo_shortage,
                    "openpo": bp.open_po,
                    "total": bp.total_shortage,
                    "shortage": [bp.shortage.get(w, 0) for w in weeks],
                    "order": [bp.order.get(w, 0) for w in weeks],
                    "intake": [bp.intake.get(w, 0) for w in weeks],
                    "supply": [bp.supply.get(w, 0) for w in weeks],
                }
            mats.append(row)
            if not p.manual:
                for v in p.shortage.values():
                    scale = max(scale, abs(v))
        # 热力图色阶：按实际量级自适应，避免固定 8000 一刀切
        for m in mats:
            m["has_order"] = any(m["order"])
            m["has_data"] = any(m["intake"]) or any(m["order"]) or any(m["supply"])

        # 默认按 GMR 表的行顺序（用户习惯的物料编码顺序）；前端仍可切换其他排序。
        mats.sort(key=lambda x: (x["row"] or 10**9, x["pn"]))
        auto = [m for m in mats if not m["manual"]]
        scale = _p95([abs(v) for m in auto for v in m["shortage"] if v]) or scale or 1.0

        stats = dict(r.stats)
        stats.update({
            "risk": sum(1 for m in auto if m["risk"]),
            "gap_total": sum(min(m["total"], 0) for m in auto),
            "worst_gap": min((m["worst_gap"] for m in auto), default=0.0),
            "with_data": sum(1 for m in auto if m["has_data"]),
            "scale": scale,
            "unmatched": len(r.unmatched),
        })
        return {
            "current_week": cur.iso(),
            "current_label": cur.gmr(),
            "forecast_end": weeks[-1].gmr() if weeks else "",
            "forecast_end_iso": weeks[-1].iso() if weeks else "",
            "weeks": [w.iso() for w in weeks],
            "headers": headers,
            "materials": mats,
            "stats": stats,
            "unmatched": [u.as_dict() for u in r.unmatched[:100]],
            "files": {k: {"name": os.path.basename(v), "label": KIND_LABEL[k]}
                      for k, v in paths.items()},
            "template": os.path.basename(self.template or paths.get("gmr", "")),
            "generated_at": time.time(),
            "override_count": ov_count,
            "has_overrides": bool(ov_count),
            "series_labels": SERIES_LABEL,
            "app_version": __version__,
            "build_time": build_time(),
        }

    # ---------------- 原始数据（导入的 5 类表） ----------------
    def _build_raw(self, mats, book, orders, undel, stock,
                   paths: Dict[str, str]) -> Dict[str, dict]:
        """把解析后的记录整理成可浏览的表格（供 /api/raw 分页取）。"""
        out: Dict[str, dict] = {}

        def table(kind, columns, rows):
            out[kind] = {"columns": columns, "rows": rows,
                         "file": os.path.basename(paths.get(kind, "")),
                         "total": len(rows)}

        table("gmr",
              ["P/N", "PH-12NC", "物料大类", "规格描述", "供应商", "用量",
               "MOQ", "MPQ", "L/T", "覆盖 12NC", "GMR 行号"],
              [[m.pn or "(空)", m.ph_12nc, m.mtype, m.spec, m.manufacturer,
                m.usage, m.moq, m.mpq, m.lt_weeks, "、".join(m.id12ncs), m.row]
               for m in mats])

        fcst_rows = []
        for nc, kfs in sorted(book.data.items()):
            for kf, series in sorted(kfs.items()):
                vals = {w: v for w, v in series.items() if v}
                if not vals:
                    continue
                ws = sorted(vals)
                fcst_rows.append([nc, book.desc.get(nc, ""), kf,
                                  round(sum(vals.values()), 1), len(ws),
                                  ws[0].gmr(), ws[-1].gmr(),
                                  round(book.usage.get(nc, 1), 2)])
        table("fcst",
              ["12NC", "产品描述", "指标(Key Figure)", "合计数量", "有值周数",
               "首周", "末周", "换算率"],
              fcst_rows)

        table("orders",
              ["12NC", "型号", "地区", "要求入库周", "数量", "PO", "客户 PO",
               "目的地", "订单状态", "交货优先级"],
              [[o.id12nc, o.model, o.region,
                o.req_week.gmr() if o.req_week else "（无法解析）",
                o.qty, o.po, o.customer_po, o.dest, o.status_raw,
                o.priority_raw]
               for o in orders])

        table("undelivered",
              ["P/N", "产品编号", "出货数量", "到货周", "到货时间原文",
               "销售订单号", "P.O."],
              [[u.pn, u.id12nc, u.qty,
                u.eta_week.gmr() if u.eta_week else "（无法解析）",
                u.eta_raw, u.so_no, u.po]
               for u in undel])

        table("stock", ["P/N", "金鼎胜库存数量"],
              [[pn, round(q, 1)] for pn, q in sorted(stock.items())])
        return out

    def raw_page(self, kind: str, q: str = "", offset: int = 0,
                 limit: int = 100) -> dict:
        t = self._raw.get(kind)
        if t is None:
            return {"ok": False, "error": "还没有可浏览的数据，请先导入并计算"}
        rows = t["rows"]
        if q:
            needle = q.lower()
            rows = [r for r in rows
                    if any(needle in str(v).lower() for v in r)]
        limit = max(1, min(int(limit or 100), 500))
        offset = max(0, int(offset or 0))
        return {"ok": True, "kind": kind, "columns": t["columns"],
                "file": t["file"], "total": t["total"],
                "matched": len(rows), "offset": offset,
                "rows": rows[offset:offset + limit]}

    # ---------------- 调整记录 ----------------
    def audit(self) -> dict:
        plan_by_key = {}
        if self._last_result:
            plan_by_key = {p.material.key: p.material
                           for p in self._last_result.plans}
        items = []
        for o in self.overrides.load():
            m = plan_by_key.get(o.key)
            items.append(o.as_dict(
                material=(m.pn or m.ph_12nc) if m else o.key,
                spec=(m.spec if m else "（当前数据里已找不到这个物料）")))
        items.sort(key=lambda x: x["at"], reverse=True)
        imports = self.store.history(60)
        for h in imports:
            h["at_text"] = time.strftime("%Y-%m-%d %H:%M",
                                         time.localtime(h.get("at", 0)))
        return {"ok": True, "overrides": items, "imports": imports,
                "series_labels": SERIES_LABEL,
                "labels": KIND_LABEL}


    # ---------------- 人工调整 ----------------
    def _weeks_iso(self) -> List[str]:
        r = self._last_result
        return [w.iso() for w in r.weeks] if r else []

    def _prev_value(self, key: str, series: str, week: str):
        """记录"原值"时以**系统基线**为准，不是上一次调整后的值。"""
        base = self._base_result or self._last_result
        if not base:
            return None
        plan = next((p for p in base.plans if p.material.key == key), None)
        if plan is None:
            return None
        if series == "stock":
            return plan.stock
        w = parse_week(week)
        return getattr(plan, series).get(w) if w else None

    def apply_overrides(self, changes, reason: str, user: str):
        if not self._last_result:
            raise OverrideError("还没有计算结果", "先导入 5 份 Excel 再改数")
        materials = {p.material.key: (p.material.pn or p.material.ph_12nc,
                                      p.material.spec)
                     for p in self._last_result.plans}
        added = self.overrides.upsert(
            changes, reason, user, weeks=self._weeks_iso(),
            materials=materials, prev_lookup=self._prev_value)
        snap = self.reload()
        return added, snap

    def delete_override(self, override_id: str):
        if not self.overrides.delete(override_id):
            return False, self.snapshot()
        return True, self.reload()

    def clear_overrides(self):
        n = self.overrides.clear()
        return n, self.reload()

    # ---------------- 换数据目录（页面内操作，不用重启） ----------------
    def switch_data_dir(self, path: str) -> Tuple[dict, Snapshot]:
        raw = str(path or "").strip().strip('"').strip("'")
        if not raw:
            # 注意：os.path.abspath("") 会返回当前工作目录，必须先拦空串
            raise ValueError("没有指定目录")
        path = os.path.abspath(os.path.expanduser(raw))
        if not appconfig.writable(path):
            raise ValueError(f"目录不可写：{path}")
        with self._lock:
            self.store = DataStore(path)
            self.data_dir = self.store.root
            self.overrides = OverrideStore(self.store.root)
            self._probe_cache.clear()
            self._raw = {}
            self._last_result = None
            self._base_result = None
            snap = self.reload()
        saved = appconfig.set_data_dir(self.data_dir)
        return {"dir": self.data_dir, "saved": saved,
                "config": appconfig.config_path()}, snap

    # ---------------- 导入 ----------------
    def save_upload(self, filename: str, temp_path: str, size: int,
                    kind_hint: str = "") -> dict:
        """校验并登记一个上传文件；返回给前端的结果说明。"""
        name = os.path.basename(filename or "upload.xlsx")
        if size <= 0:
            return {"ok": False, "error": "空文件（0 字节）",
                    "hint": "重新选择文件；有些系统下载失败会留下 0 字节文件"}
        if size > MAX_UPLOAD:
            return {"ok": False, "error": f"文件超过 {MAX_UPLOAD // 1024 // 1024}MB 上限",
                    "hint": "确认选对了文件；GMR 相关表格正常只有几 MB"}
        with open(temp_path, "rb") as fh:
            magic = fh.read(2)
        if magic != b"PK":
            return {"ok": False, "error": "这不是一个 Excel 文件",
                    "hint": "可能是网页/邮件附件没下载完整，或把 .xls 改成了 .xlsx"}

        hint = kind_hint if kind_hint in KIND_LABEL else ""
        diag = probe_file(temp_path, hint or None)
        if hint:
            diag.kind = hint
        kind = hint or diag.kind
        if not kind:
            return {"ok": False, "error": "无法识别这份文件属于哪一类",
                    "hint": "用对应卡片右侧的『选择文件』指定类型，或把文件拖到对应卡片上",
                    "diag": diag.as_dict()}
        if diag.level == "block":
            first = next((p for p in diag.problems if p.level == "block"), None)
            return {"ok": False, "kind": kind,
                    "error": first.message if first else "这份文件不能用于计算",
                    "hint": first.hint if first else "确认选对了文件、表头没有被改过",
                    "diag": diag.as_dict()}
        if diag.missing:
            return {"ok": False, "kind": kind,
                    "error": f"缺少必需列：{'、'.join(diag.missing)}",
                    "hint": "表头被改过？把表头改回原名，或在别名字典里补一项",
                    "diag": diag.as_dict()}

        sha = sha256_file(temp_path)
        # 内容完全相同的文件不重复导入
        for k, e in self.store.entries().items():
            if e.get("sha256") and e["sha256"] == sha:
                return {"ok": True, "kind": k, "skipped": True,
                        "label": KIND_LABEL[k],
                        "message": f"和已导入的「{e.get('name')}」内容相同，无需重复导入",
                        "diag": diag.as_dict()}

        try:
            final, notes = self.store.assign(
                kind, temp_path, name, sha=sha, rows=diag.data_rows,
                sheet=diag.sheet)
        except Exception as exc:
            return {"ok": False, "error": f"保存失败：{exc}",
                    "hint": "检查数据目录是否可写（例如是否被网盘同步锁住）"}

        return {"ok": True, "kind": kind, "label": KIND_LABEL[kind],
                "name": final, "notes": notes,
                "message": f"已导入 {KIND_LABEL[kind]}：{final}",
                "diag": diag.as_dict()}

    # ---------------- 导出 ----------------
    def export(self) -> Tuple[bytes, ExportReport]:
        snap = self._snapshot
        if snap.stage not in ("ready", "incomplete") or not getattr(self, "_last_result", None):
            raise RuntimeError("还没有计算结果，请先导入 5 份 Excel")
        result = self._last_result
        template = self.template or self.store.path_for("gmr")
        tmpdir = unique_dir(self.tmp_dir(), "export-")
        try:
            name = f"GMR_{result.current_week.gmr()}.xlsx"
            out = os.path.join(tmpdir, name)
            rep = export_gmr(result, template, out)
            with open(out, "rb") as fh:
                return fh.read(), rep
        finally:
            shutil.rmtree(tmpdir, ignore_errors=True)

    def export_check(self) -> dict:
        try:
            blob, rep = self.export()
            return {"ok": True, "problems": rep.problems, "written": rep.written,
                    "skipped_manual": rep.skipped_manual, "diffs": rep.diffs,
                    "sheet": rep.sheet, "bytes": len(blob)}
        except Exception as exc:
            return {"ok": False, "error": str(exc),
                    "hint": "导出需要一份可用的 GMR 表作为模板"}

    def current_files(self) -> List[dict]:
        out = []
        for n in self.store.excel_files():
            kind = ""
            for k, e in self.store.entries().items():
                if e.get("name") == n:
                    kind = k
                    break
            out.append({"name": n, "kind": kind,
                        "label": KIND_LABEL.get(kind, "未识别")})
        return out


# ---------------------------------------------------------------------------
def _diag(diags: Dict[str, Diag], reports: List[dict], kind: str, path: str) -> Diag:
    d = diags.get(kind)
    if d is None:
        d = Diag(path=path, kind=kind)
        diags[kind] = d
        reports.append(d.as_dict())     # 占位，最后会用 d.as_dict() 重新生成
    return d


def _row_count(obj) -> int:
    if isinstance(obj, tuple):
        obj = obj[0]
    if isinstance(obj, dict):
        return len(obj)
    try:
        return len(obj)
    except TypeError:
        return 0


def _size(path: str) -> int:
    try:
        return os.path.getsize(path)
    except OSError:
        return 0


def _mtime(path: str) -> float:
    try:
        return os.path.getmtime(path)
    except OSError:
        return 0.0


def _ms(t0: float) -> int:
    return int((time.time() - t0) * 1000)


def _p95(values: List[float]) -> float:
    if not values:
        return 0.0
    s = sorted(values)
    return s[min(len(s) - 1, int(len(s) * 0.95))]


# ---------------------------------------------------------------------------
def _make_handler(state: AppState):
    class Handler(BaseHTTPRequestHandler):
        server_version = "GMR/1.1"
        protocol_version = "HTTP/1.1"

        def log_message(self, *args):
            pass

        # ---- 输出 ----
        def _send(self, code: int, body: bytes,
                  ctype: str = "application/json; charset=utf-8",
                  extra: Optional[dict] = None):
            self.send_response(code)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            self.send_header("X-Content-Type-Options", "nosniff")
            for k, v in (extra or {}).items():
                self.send_header(k, v)
            self.end_headers()
            try:
                self.wfile.write(body)
            except (BrokenPipeError, ConnectionResetError):
                pass

        def _json(self, obj, code: int = 200):
            if code >= 400:
                # 错误响应不再复用连接，避免请求体没读完导致协议错位
                self.close_connection = True
            try:
                body = json.dumps(obj, ensure_ascii=False, default=str).encode("utf-8")
            except Exception as exc:
                body = json.dumps({"ok": False, "error": f"序列化失败：{exc}"},
                                  ensure_ascii=False).encode("utf-8")
                code = 500
            self._send(code, body)

        def _guard(self, fn):
            try:
                fn()
            except (BrokenPipeError, ConnectionResetError):
                pass
            except Exception as exc:
                tb = traceback.format_exc(limit=3)
                self._json({"ok": False, "error": f"{type(exc).__name__}: {exc}",
                            "hint": "点『重新计算』重试；如果反复出现，把这条错误发给维护者",
                            "traceback": tb}, 500)

        def _snap(self) -> dict:
            d = state.snapshot().as_dict()
            d["data_dir"] = state.data_dir
            return d

        def _snap_after(self, snap) -> dict:
            """reload 之后取快照（读自己的返回值，避免读到并发替换的新快照）。"""
            d = snap.as_dict()
            d["data_dir"] = state.data_dir
            return d

        # ---- 路由 ----
        def do_GET(self):
            self._guard(self._route_get)

        def do_POST(self):
            self._guard(self._route_post)

        def _route_get(self):
            u = urlparse(self.path)
            path = u.path
            qs = parse_qs(u.query)

            if path in ("/", "/index.html"):
                return self._page()
            if path == "/favicon.ico":
                return self._send(200, b"", "image/x-icon")
            if path in ("/api/state", "/api/data"):
                return self._json(self._snap())
            if path == "/api/reload":
                snap = state.reload(qs.get("week", [None])[0])
                return self._json(self._snap_after(snap))
            if path == "/api/export/check":
                return self._json(state.export_check())
            if path == "/api/export":
                try:
                    blob, rep = state.export()
                except Exception as exc:
                    return self._json({"ok": False, "error": str(exc)}, 500)
                # 下载名保持与上传的 GMR 表一致，不再自行拼本周周次。
                template = state.template or state.store.path_for("gmr") or ""
                name = os.path.basename(template) or f"GMR_{state.snapshot().week or 'export'}.xlsx"
                if not name.lower().endswith((".xlsx", ".xlsm", ".xltx", ".xltm")):
                    name += ".xlsx"
                encoded = quote(name, safe="")
                fallback = name if name.isascii() else "GMR.xlsx"
                return self._send(
                    200, blob,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    {"Content-Disposition":
                     f'attachment; filename="{fallback}"; filename*=UTF-8\'\'{encoded}',
                     "X-Export-Name": encoded})
            if path == "/api/files":
                return self._json({"ok": True, "files": state.current_files()})
            if path == "/api/raw":
                qs = parse_qs(u.query)
                return self._json(state.raw_page(
                    qs.get("kind", [""])[0],
                    qs.get("q", [""])[0],
                    int(qs.get("offset", ["0"])[0] or 0),
                    int(qs.get("limit", ["100"])[0] or 100)))
            if path == "/api/audit":
                return self._json(state.audit())
            if path == "/api/data-dir":
                return self._json({"ok": True, "dir": state.data_dir,
                                   "config": appconfig.config_path(),
                                   "saved": appconfig.get_data_dir() == state.data_dir})
            return self._send(404, b"not found", "text/plain")

        def _route_post(self):
            u = urlparse(self.path)
            qs = parse_qs(u.query)
            if u.path == "/api/upload":
                return self._upload(qs)
            if u.path == "/api/delete":
                kind = qs.get("kind", [""])[0]
                name = state.store.remove(kind) if kind in KIND_LABEL else None
                snap = state.reload()
                return self._json({"ok": True, "removed": name,
                                   "state": self._snap_after(snap)})
            if u.path == "/api/quit":
                self._json({"ok": True, "message": "程序已退出，可以关闭这个页面"})
                threading.Timer(0.3, _shutdown).start()
                return
            if u.path == "/api/week":
                snap = state.reload(qs.get("value", [None])[0])
                return self._json(self._snap_after(snap))
            if u.path == "/api/demo":
                return self._demo(qs)
            if u.path == "/api/overrides/batch":
                return self._overrides_batch()
            if u.path == "/api/overrides/delete":
                oid = qs.get("id", [""])[0]
                try:
                    ok, snap = state.delete_override(oid)
                except Exception as exc:
                    return self._json({"ok": False, "error": str(exc)}, 500)
                return self._json({"ok": ok, "state": self._snap_after(snap)})
            if u.path == "/api/overrides/clear":
                n, snap = state.clear_overrides()
                return self._json({"ok": True, "removed": n,
                                   "state": self._snap_after(snap)})
            if u.path == "/api/data-dir":
                return self._switch_dir()
            if u.path == "/api/data-dir/pick":
                return self._pick_dir()
            return self._send(404, b"not found", "text/plain")

        # ---- 换数据目录 ----
        def _switch_dir(self):
            try:
                payload = self._json_body()
            except ValueError as exc:
                return self._json({"ok": False, "error": f"请求格式不对：{exc}"}, 400)
            try:
                info, snap = state.switch_data_dir(payload.get("path", ""))
            except ValueError as exc:
                return self._json({"ok": False, "error": str(exc),
                                   "hint": "换一个有写权限的目录，或先手动建好"}, 400)
            except Exception as exc:
                return self._json({"ok": False, "error": f"切换失败：{exc}"}, 500)
            msg = f"数据目录已切换到 {info['dir']}"
            if not info["saved"]:
                msg += "（但配置没写进去，下次启动可能还要选）"
            return self._json({"ok": True, "message": msg, "dir": info["dir"],
                               "saved": info["saved"], "config": info["config"],
                               "state": self._snap_after(snap)})

        def _pick_dir(self):
            """在服务端弹原生选择框（浏览器没法给绝对路径）。"""
            try:
                chosen = winui.ask_directory(state.data_dir, console=False)
            except Exception as exc:
                return self._json({
                    "ok": False,
                    "error": f"无法弹出选择框：{exc}",
                    "hint": "可以直接在页面上输入路径"}, 200)
            if not chosen:
                return self._json({"ok": False, "cancelled": True,
                                   "error": "已取消"})
            try:
                info, snap = state.switch_data_dir(chosen)
            except Exception as exc:
                return self._json({"ok": False, "error": str(exc)}, 400)
            return self._json({"ok": True, "dir": info["dir"],
                               "saved": info["saved"],
                               "message": f"数据目录已切换到 {info['dir']}",
                               "state": self._snap_after(snap)})

        # ---- 人工调整：一次提交多条，全部校验通过才落盘 ----
        def _overrides_batch(self):
            try:
                payload = self._json_body()
            except ValueError as exc:
                return self._json({"ok": False, "error": f"请求格式不对：{exc}"}, 400)
            changes = payload.get("changes") or []
            if not isinstance(changes, list) or not changes:
                return self._json({"ok": False, "error": "没有要提交的修改"}, 400)
            if len(changes) > 500:
                return self._json({"ok": False,
                                   "error": "一次最多提交 500 处修改"}, 400)
            try:
                added, snap = state.apply_overrides(
                    changes, payload.get("reason", ""),
                    payload.get("user", "") or "本机用户")
            except OverrideError as exc:
                return self._json({"ok": False, "error": exc.message,
                                   "hint": exc.hint}, 400)
            except Exception as exc:
                return self._json({"ok": False,
                                   "error": f"保存调整失败：{exc}",
                                   "hint": "确认数据目录可写"}, 500)
            return self._json({
                "ok": True, "applied": len(added),
                "ids": [o.id for o in added],
                "message": f"已保存 {len(added)} 处人工调整，缺口已重算",
                "state": self._snap_after(snap)})

        def _json_body(self, limit: int = 4 * 1024 * 1024) -> dict:
            try:
                n = int(self.headers.get("Content-Length") or 0)
            except ValueError:
                n = 0
            if n <= 0:
                return {}
            if n > limit:
                raise ValueError("请求体过大")
            raw = self.rfile.read(n)
            if not raw:
                return {}
            data = json.loads(raw.decode("utf-8"))
            if not isinstance(data, dict):
                raise ValueError("应为 JSON 对象")
            return data

        # ---- 上传 ----
        def _upload(self, qs):
            name = qs.get("name", [""])[0]
            kind_hint = qs.get("kind", [""])[0]
            try:
                length = int(self.headers.get("Content-Length") or 0)
            except ValueError:
                length = 0
            if length <= 0:
                return self._json({"ok": False, "error": "没有收到文件内容",
                                   "hint": "重新拖一次文件"}, 400)
            if length > MAX_UPLOAD:
                return self._json({"ok": False,
                                   "error": f"文件超过 {MAX_UPLOAD // 1024 // 1024}MB",
                                   "hint": "确认选对了文件"}, 413)
            tmp = unique_path(state.tmp_dir(), "upload-", ".xlsx")
            written = 0
            try:
                with open(tmp, "wb") as fh:
                    remaining = length
                    while remaining > 0:
                        chunk = self.rfile.read(min(remaining, 1 << 20))
                        if not chunk:
                            break
                        fh.write(chunk)
                        written += len(chunk)
                        remaining -= len(chunk)
                res = state.save_upload(name, tmp, written, kind_hint)
            except Exception as exc:
                return self._json({"ok": False, "error": f"接收文件失败：{exc}",
                                   "hint": "重试一次；确认磁盘没满"}, 500)
            finally:
                try:
                    os.remove(tmp)
                except OSError:
                    pass
            res["state"] = self._snap_after(state.reload())
            res["files"] = state.current_files()
            return self._json(res, 200 if res.get("ok") else 400)

        def _demo(self, qs):
            try:
                from .demo import install_demo
            except Exception as exc:
                return self._json({"ok": False, "error": f"示例数据模块不可用：{exc}"})
            try:
                notes = install_demo(state.store)
            except Exception as exc:
                return self._json({"ok": False, "error": f"生成示例数据失败：{exc}",
                                   "hint": "确认数据目录可写"}, 500)
            state.reload()
            return self._json({"ok": True, "notes": notes,
                               "state": self._snap_after(state.snapshot())})

        # ---- 页面 ----
        def _page(self):
            html = os.path.join(WEB_DIR, "index.html")
            if not os.path.exists(html):
                return self._send(500, "index.html 缺失，安装包不完整".encode("utf-8"),
                                  "text/plain; charset=utf-8")
            with open(html, "r", encoding="utf-8") as fh:
                page = fh.read()
            payload = state.snapshot().as_dict()
            payload["data_dir"] = state.data_dir
            # 必须转义 </，否则单元格里的 </script> 会截断整段脚本
            boot = json.dumps(payload, ensure_ascii=False,
                              default=str).replace("</", "<\\/")
            page = page.replace("/*__DATA__*/", f"window.__DATA__ = {boot};")
            return self._send(200, page.encode("utf-8"), "text/html; charset=utf-8")

    return Handler


_HTTPD: Optional[ThreadingHTTPServer] = None


def _shutdown() -> None:
    global _HTTPD
    if _HTTPD is not None:
        try:
            _HTTPD.shutdown()
        except Exception:
            pass


# ---------------------------------------------------------------------------
# 端口：默认固定 8765；被占用时按用户选择处理
# ---------------------------------------------------------------------------
def port_busy(port: int) -> bool:
    s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    s.settimeout(0.4)
    try:
        return s.connect_ex(("127.0.0.1", port)) == 0
    finally:
        s.close()


def is_gmr_service(port: int, timeout: float = 2.0) -> bool:
    """判断占用端口的到底是不是另一个 GMR（而不是别的程序）。"""
    try:
        with urllib.request.urlopen(f"http://127.0.0.1:{port}/api/state",
                                    timeout=timeout) as r:
            data = json.loads(r.read().decode("utf-8"))
        return isinstance(data, dict) and "stage" in data and "labels" in data
    except Exception:
        return False


def request_quit(port: int, timeout: float = 5.0) -> bool:
    try:
        req = urllib.request.Request(f"http://127.0.0.1:{port}/api/quit",
                                     data=b"", method="POST")
        with urllib.request.urlopen(req, timeout=timeout) as r:
            return r.status == 200
    except Exception:
        return False


def wait_port_free(port: int, timeout: float = 12.0) -> bool:
    end = time.time() + timeout
    while time.time() < end:
        if not port_busy(port):
            return True
        time.sleep(0.25)
    return not port_busy(port)


def next_free_port(start: int, span: int = 30) -> int:
    for p in range(start, min(start + span, 65535)):
        if not port_busy(p):
            return p
    return start


def handle_port_conflict(preferred: int, log=None):
    """端口被占用时问用户。返回 (是否继续, 用哪个端口)。"""
    log = log or (lambda m: None)
    mine = is_gmr_service(preferred)
    try:
        if mine:
            close = winui.confirm(
                "GMR 已经在运行",
                f"端口 {preferred} 上已经有一个 GMR 在运行。\n\n"
                "点「是」：关掉旧的那个，启动本次\n"
                "点「否」：停止启动，继续用旧的")
            if not close:
                return False, preferred
            log(f"closing previous instance on {preferred}")
            request_quit(preferred)
            if wait_port_free(preferred):
                return True, preferred
            log("previous instance still holds port; switching")
            return True, next_free_port(preferred + 1)
        change = winui.confirm(
            "端口被占用",
            f"端口 {preferred} 被其他程序占用（不是 GMR）。\n\n"
            "点「是」：自动换一个端口启动\n"
            "点「否」：停止启动")
        if not change:
            return False, preferred
        return True, next_free_port(preferred + 1)
    except Exception as exc:                 # 没有图形界面
        log(f"port conflict dialog unavailable: {exc}")
        print(f"端口 {preferred} 被占用，自动换端口启动。")
        return True, next_free_port(preferred + 1)


# ---------------------------------------------------------------------------
def serve(data_dir: str, port: int = 0, open_browser: bool = True,
          current_week: Optional[str] = None,
          template: Optional[str] = None, log=None) -> None:
    global _HTTPD
    log = log or (lambda m: None)
    preferred = int(port or DEFAULT_PORT)
    state = AppState(data_dir, current_week, template)
    handler = _make_handler(state)

    httpd = None
    chosen = preferred
    try:
        httpd = _Server(("127.0.0.1", chosen), handler)
    except OSError as exc:
        log(f"bind {chosen} failed: {exc}")
        # 没有别的程序在听，却绑不上：多半是上一次退出后端口还在 TIME_WAIT。
        # 先安静地重试一会儿，别拿"端口冲突"去吓用户。
        if not port_busy(preferred):
            for _ in range(12):
                time.sleep(0.25)
                try:
                    httpd = _Server(("127.0.0.1", preferred), handler)
                    chosen = preferred
                    break
                except OSError:
                    continue
        if httpd is None:
            proceed, chosen = handle_port_conflict(preferred, log)
            if not proceed:
                print(f"已停止启动（端口 {preferred} 仍被占用）。")
                log("stopped by user at port conflict")
                return
            try:
                httpd = _Server(("127.0.0.1", chosen), handler)
            except OSError as exc2:
                print(f"端口 {chosen} 仍然不可用：{exc2}")
                log(f"bind {chosen} failed: {exc2}")
                raise SystemExit(2)

    _HTTPD = httpd
    actual = httpd.server_address[1]
    url = f"http://127.0.0.1:{actual}/"
    print(f"GMR 服务已启动：{url}")
    print(f"数据目录：{state.data_dir}")
    if actual != preferred:
        print(f"（默认端口 {preferred} 不可用，本次改用 {actual}）")
    print("关闭此窗口即退出（Ctrl+C）")
    log(f"serving on {actual}")
    if open_browser:
        threading.Timer(0.6, lambda: _open_url(url)).start()
    try:
        httpd.serve_forever(poll_interval=0.4)
    except KeyboardInterrupt:
        print("\n已退出")
    finally:
        try:
            httpd.server_close()
        except Exception:
            pass


def _open_url(url: str) -> None:
    try:
        webbrowser.open(url)
    except Exception:
        print(f"没能自动打开浏览器，请手动访问：{url}")
