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
from .ingest import (load_fcst, load_gmr_master, load_orders_833,
                     load_stock, load_undelivered)
from .week import WeekKey, parse_week

__all__ = ["serve", "AppState"]

# PyInstaller 打包后资源在 sys._MEIPASS 下
if getattr(sys, "frozen", False):
    WEB_DIR = os.path.join(getattr(sys, "_MEIPASS", ""), "gmr_core", "web")
else:
    WEB_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "web")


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
                self.error = "缺少输入文件：" + "、".join(missing)
                return
            self.files = {"gmr": gmr, "fcst": fcst, "orders": o833,
                          "undelivered": undel, "stock": stock}
            self.template = self.template or gmr

            mats = load_gmr_master(gmr)
            book = load_fcst(fcst)
            orders, w1 = load_orders_833(o833)
            undel_lines, w2 = load_undelivered(undel)
            stock_map = load_stock(stock)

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
        }

    def export(self) -> bytes:
        if not self.result:
            raise RuntimeError(self.error or "尚未计算")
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
