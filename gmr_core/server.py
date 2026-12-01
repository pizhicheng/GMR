"""本地 Web 服务 —— 界面 + 导出 API。

零额外依赖（标准库 http.server），打包后双击即用：
    python -m gmr_core.cli serve --data <数据目录>
"""
from __future__ import annotations

import glob
import io
import json
import os
import re
import socket
import sys
import tempfile
import threading
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, urlparse

from .engine import GmrResult, compute
from .export_gmr import export_gmr
from .ingest import (Diag, load_fcst, load_gmr_master, load_orders_833,
                     load_stock, load_undelivered, probe_file)
from .week import WeekKey, parse_week

__all__ = ["serve", "AppState"]

# PyInstaller 打包后资源在 sys._MEIPASS 下
if getattr(sys, "frozen", False):
    WEB_DIR = os.path.join(getattr(sys, "_MEIPASS", ""), "gmr_core", "web")
else:
    WEB_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "web")


KIND_LABEL = {
    "gmr": "GMR 表", "fcst": "客户预测", "orders": "833 订单表",
    "undelivered": "未交货订单", "stock": "物料盘算",
}


def detect_kind(name: str):
    """按文件名识别类型；识别不出返回 None（由前端提示）。"""
    n = os.path.basename(name).lower()
    if n.startswith("~$"):
        return None
    if "fcst" in n:
        return "fcst"
    if "833" in n and ("订单" in n or "order" in n):
        return "orders"
    if "未交货" in n or "undeliver" in n:
        return "undelivered"
    if "物料盘算" in n or "盘算" in n:
        return "stock"
    if "gmr" in n:
        return "gmr"
    return None


def _find(data: str, *patterns: str):
    for p in patterns:
        hits = sorted(glob.glob(os.path.join(data, p)))
        hits = [h for h in hits if not os.path.basename(h).startswith("~$")]
        if hits:
            return hits[-1]
    return None


class AppState:
    """一次计算的全部结果，供前端一次取走。"""

    def __init__(self, data_dir: str, current_week: str | None = None,
                 template: str | None = None):
        self.data_dir = data_dir
        self.template = template
        self.error = None
        self.result: GmrResult | None = None
        self.files = {}
        self.loading = True
        self.missing = []
        self.diags = {}
        self._lock = threading.Lock()
        threading.Thread(target=self._initial_load, args=(current_week,),
                         daemon=True).start()

    def _initial_load(self, current_week):
        try:
            self.reload(current_week)
        finally:
            self.loading = False

    def reload(self, current_week: str | None = None):
        with self._lock:
            self._reload(current_week)

    def _reload(self, current_week: str | None = None):
        try:
            gmr = _find(self.data_dir, "KingUnion GMR WK*.xlsx")
            fcst = _find(self.data_dir, "WK* FCST *.xlsm", "WK* FCST *.xlsx")
            o833 = _find(self.data_dir, "833订单管理表*.xlsx")
            undel = _find(self.data_dir, "金鼎胜未交货订单*.xlsx")
            stock = _find(self.data_dir, "每周物料盘算填写*.xlsx")
            missing = [n for n, v in (("GMR 表", gmr), ("客户预测", fcst),
                                      ("833 订单表", o833), ("未交货订单", undel),
                                      ("物料盘算", stock)) if not v]
            if missing:
                self.missing = missing
                self.error = None
                self.result = None
                return
            self.missing = []
            self.files = {"gmr": gmr, "fcst": fcst, "orders": o833,
                          "undelivered": undel, "stock": stock}
            self.template = self.template or gmr

            self.diags = {}
            def _diag(kind, path):
                d = Diag(path=path, kind=kind)
                self.diags[kind] = d
                return d

            mats = load_gmr_master(gmr, diag=_diag("gmr", gmr))
            book = load_fcst(fcst, diag=_diag("fcst", fcst))
            orders, w1 = load_orders_833(o833, diag=_diag("orders", o833))
            undel_lines, w2 = load_undelivered(undel, diag=_diag("undelivered", undel))
            stock_map = load_stock(stock, diag=_diag("stock", stock))

            weeks = sorted(book.weeks)
            # 默认当前周：优先参数 → GMR 文件名里的周（KingUnion GMR WK2647）→ FCST 首周
            cur = parse_week(current_week) if current_week else None
            if cur is None:
                m = re.search(r"(WK\d{4})", os.path.basename(gmr), re.I)
                cur = parse_week(m.group(1)) if m else None
            if cur is None or cur not in weeks:
                cur = weeks[0]
            res = compute(mats, book, orders, undel_lines, stock_map, weeks, cur)
            res.warnings.extend(w1 + w2)
            self.result = res
            self.error = None
        except Exception as exc:  # 前端要把错误显示出来，不能白屏
            self.error = f"{type(exc).__name__}: {exc}"

    # ---------------- 序列化 ----------------
    def payload(self) -> dict:
        if self.loading:
            return {"ok": False, "loading": True, "error": None}
        if getattr(self, "missing", None) and not self.result:
            srcs = []
            for f in self.current_files():
                if not f["kind"]:
                    continue
                try:
                    d = probe_file(os.path.join(self.data_dir, f["name"]), f["kind"])
                    d.kind = f["kind"]
                    srcs.append(d.as_dict())
                except Exception:
                    pass
            return {"ok": True, "empty": True, "missing": self.missing,
                    "files": self.current_files(), "labels": KIND_LABEL,
                    "sources": srcs}
        if self.error or not self.result:
            return {"ok": False, "error": self.error or "未知错误"}
        r = self.result
        weeks = [w.iso() for w in r.weeks]
        headers = [{"iso": w.iso(), "gmr": w.gmr(), "year": w.year,
                    "week": w.week} for w in r.weeks]

        mats = []
        for p in r.plans:
            m = p.material
            mats.append({
                "key": m.key,
                "pn": m.pn or m.ph_12nc,
                "spec": m.spec,
                "type": m.mtype,
                "mfr": m.manufacturer,
                "moq": m.moq,
                "lt": m.lt_weeks,
                "usage": m.usage,
                "manual": p.manual,
                "stock": p.stock,
                "fo": round(p.fo_shortage, 1),
                "openpo": round(p.open_po, 1),
                "total": round(p.total_shortage, 1),
                "shortage": [round(p.shortage.get(w, 0), 1) for w in r.weeks],
                "order": [round(p.order.get(w, 0), 1) for w in r.weeks],
                "intake": [round(p.intake.get(w, 0), 1) for w in r.weeks],
                "supply": [round(p.supply.get(w, 0), 1) for w in r.weeks],
            })
        mats.sort(key=lambda x: (x["total"], x["pn"]))

        alerts = {}
        for w in r.warnings:
            alerts.setdefault(w.level, []).append(f"{w.source} {w.where} — {w.message}")

        return {
            "ok": True,
            "current_week": r.current_week.iso(),
            "forecast_end": (r.weeks[-1].iso() if r.weeks else ""),
            "weeks": weeks,
            "headers": headers,
            "materials": mats,
            "alerts": {k: v[:200] for k, v in alerts.items()},
            "files": {k: os.path.basename(v) for k, v in self.files.items()},
            "sources": [d.as_dict() for d in self.diags.values()],
        }

    def current_files(self):
        out = []
        if os.path.isdir(self.data_dir):
            for f in sorted(os.listdir(self.data_dir)):
                if f.startswith("~$") or not f.lower().endswith((".xlsx", ".xlsm")):
                    continue
                out.append({"name": f, "kind": detect_kind(f),
                            "label": KIND_LABEL.get(detect_kind(f), "未识别")})
        return out

    def save_upload(self, name: str, blob: bytes, kind_hint: str = "") -> dict:
        """保存上传文件；先探测类型与表头，再决定归到哪一类。"""
        import tempfile
        ext = os.path.splitext(name)[1] or ".xlsx"
        fd, tmp = tempfile.mkstemp(suffix=ext)
        try:
            with os.fdopen(fd, "wb") as fh:
                fh.write(blob)
            diag = probe_file(tmp, kind_hint or None)
        except Exception as exc:
            probe_err = str(exc)
            diag = Diag(path=name)
            diag.notes.append(f"无法打开文件：{probe_err}")
        finally:
            try:
                os.remove(tmp)
            except OSError:
                pass

        kind = kind_hint or diag.kind or detect_kind(name)
        os.makedirs(self.data_dir, exist_ok=True)
        if kind:
            for f in self.current_files():
                if f["kind"] == kind and "自留版" not in f["name"]:
                    try:
                        os.remove(os.path.join(self.data_dir, f["name"]))
                    except OSError:
                        pass
        safe = os.path.basename(name)
        with open(os.path.join(self.data_dir, safe), "wb") as fh:
            fh.write(blob)

        # 用真实文件的路径重新 probe 一次，给界面准确的预览
        try:
            real = probe_file(os.path.join(self.data_dir, safe), kind_hint or None)
            if not real.kind and kind:
                real.kind = kind
            diag = real
        except Exception:
            pass
        return {"kind": kind or "", "diag": diag.as_dict()}

    def add_manual_placeholders(self):
        pass

    def export(self) -> bytes:
        if not self.result:
            raise RuntimeError("还没有数据，请先在页面上导入 Excel")
        tmpdir = tempfile.mkdtemp(prefix="gmr_export_")
        name = f"GMR_{self.result.current_week.gmr()}.xlsx"
        out = os.path.join(tmpdir, name)
        export_gmr(self.result, self.template, out)
        with open(out, "rb") as f:
            return f.read()


# ---------------------------------------------------------------------------
def _make_handler(state: AppState):
    class Handler(BaseHTTPRequestHandler):
        server_version = "GMR/1.0"

        def log_message(self, *args):   # 静默
            pass

        def _send(self, code: int, body: bytes, ctype: str = "application/json; charset=utf-8",
                  extra: dict | None = None):
            self.send_response(code)
            self.send_header("Content-Type", ctype)
            self.send_header("Content-Length", str(len(body)))
            self.send_header("Cache-Control", "no-store")
            for k, v in (extra or {}).items():
                self.send_header(k, v)
            self.end_headers()
            self.wfile.write(body)

        def _json(self, obj, code=200):
            self._send(code, json.dumps(obj, ensure_ascii=False).encode("utf-8"))

        def do_POST(self):
            u = urlparse(self.path)
            if u.path == "/api/upload":
                try:
                    qs = parse_qs(u.query)
                    name = qs.get("name", [""])[0]
                    kind_hint = qs.get("kind", [""])[0]
                    length = int(self.headers.get("Content-Length") or 0)
                    blob = self.rfile.read(length) if length else b""
                    if not name or not blob:
                        return self._json({"ok": False, "error": "空文件"}, 400)
                    res = state.save_upload(name, blob, kind_hint)
                    kind = res["kind"]
                    return self._json({"ok": True, "kind": kind,
                                       "label": KIND_LABEL.get(kind, "未识别"),
                                       "diag": res["diag"],
                                       "files": state.current_files()})
                except Exception as exc:
                    return self._json({"ok": False, "error": str(exc)}, 500)
            if u.path == "/api/quit":
                self._json({"ok": True})
                threading.Timer(0.4, lambda: os._exit(0)).start()
                return
            return self._send(404, b"not found", "text/plain")

        def do_GET(self):
            path = urlparse(self.path).path
            if path in ("/", "/index.html"):
                html = os.path.join(WEB_DIR, "index.html")
                if not os.path.exists(html):
                    return self._send(500, b"index.html missing", "text/plain")
                with open(html, "r", encoding="utf-8") as f:
                    page = f.read()
                try:
                    payload = json.dumps(state.payload(), ensure_ascii=False)
                    page = page.replace("/*__DATA__*/", f"window.__DATA__ = {payload};")
                except Exception as exc:
                    page = page.replace("/*__DATA__*/",
                                        f"window.__DATA_ERROR__ = {json.dumps(str(exc))};")
                return self._send(200, page.encode("utf-8"), "text/html; charset=utf-8")
            if path == "/api/data":
                return self._json(state.payload())
            if path == "/api/reload":
                qs = parse_qs(urlparse(self.path).query)
                state.reload(qs.get("week", [None])[0])
                return self._json(state.payload())
            if path == "/api/export":
                try:
                    blob = state.export()
                except Exception as exc:
                    return self._json({"ok": False, "error": str(exc)}, 500)
                name = f"GMR_{state.result.current_week.gmr()}.xlsx"
                return self._send(200, blob,
                                  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                  {"Content-Disposition": f'attachment; filename="{name}"'})
            return self._send(404, b"not found", "text/plain")

    return Handler


def serve(data_dir: str, port: int = 0, open_browser: bool = True,
          current_week: str | None = None, template: str | None = None) -> None:
    state = AppState(data_dir, current_week, template)
    httpd = ThreadingHTTPServer(("127.0.0.1", port), _make_handler(state))
    actual = httpd.server_address[1]
    url = f"http://127.0.0.1:{actual}/"
    print(f"GMR 服务已启动：{url}")
    print("关闭此窗口即退出（Ctrl+C）")
    if open_browser:
        threading.Timer(0.6, lambda: webbrowser.open(url)).start()
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        print("\n已退出")
    finally:
        httpd.server_close()
