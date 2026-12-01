"""数据目录与导入清单（DataStore）—— 记住"哪个文件是哪一类数据"。

为什么需要它（v1.1 修的一个真 bug）：
    旧版上传时用表头探测判断类型，但计算时又用文件名 glob（"KingUnion GMR WK*.xlsx"）
    重新找文件。两个判断不一致时，界面显示"已导入"，计算却报"缺少 GMR 表"。
    现在类型判断只做一次，结果写进 data/.gmr-manifest.json，计算直接按清单取文件。

顺带解决的鲁棒性问题：
    * 原子替换：新文件解析通过后才替换旧文件，坏的导入不会毁掉上一份好数据；
    * 内容去重：sha256 相同即视为同一份文件，避免"两个副本导两次"；
    * 目录里手工放进来的 Excel 也能被认领（探测一次后写进清单）；
    * 清单损坏 / 文件被删 / 换电脑拷贝，都能自动恢复而不是白屏。
"""
from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import time
from typing import Callable, Dict, List, Optional, Tuple

__all__ = ["DataStore", "sha256_file", "safe_filename", "EXCEL_EXT",
           "unique_path", "unique_dir"]

EXCEL_EXT = (".xlsx", ".xlsm", ".xltx", ".xltm")
MANIFEST_NAME = ".gmr-manifest.json"
MAX_HISTORY = 60

# 明确不应参与计算的旧档/副本（客户答复 Q8：自留版"请忽略"）
_IGNORE_TAGS = ("自留版", "副本", "备份", "~$")

_RE_WEEK_IN_NAME = re.compile(r"(?:WK(\d{2})(\d{2})|(\d{4})W(\d{1,2}))", re.I)


def _week_in_name(name: str) -> int:
    """从文件名里抠出周次，用于在同一类型的多个候选之间取最新的一份。"""
    m = _RE_WEEK_IN_NAME.search(name or "")
    if not m:
        return 0
    if m.group(1):
        return (2000 + int(m.group(1))) * 100 + int(m.group(2))
    return int(m.group(3)) * 100 + int(m.group(4))


def _file_score(name: str, path: str) -> tuple:
    return (_week_in_name(name), _safe_mtime(path))


def _safe_size(path: str) -> int:
    try:
        return os.path.getsize(path)
    except OSError:
        return 0


def _safe_mtime(path: str) -> float:
    try:
        return os.path.getmtime(path)
    except OSError:
        return 0.0


def unique_path(root: str, prefix: str, suffix: str = "") -> str:
    """在 root 下取一个不存在的文件名。

    不用 tempfile.mkstemp：它创建的目录/文件带 0700 DACL，
    在受限令牌（企业管控、沙箱）下后续读写会被拒。这里让文件继承目录权限。
    """
    os.makedirs(root, exist_ok=True)
    stamp = f"{os.getpid()}-{int(time.time() * 1000)}"
    for i in range(1000):
        p = os.path.join(root, f"{prefix}{stamp}-{i}{suffix}")
        if not os.path.exists(p):
            return p
    raise OSError(f"无法在 {root} 下创建临时文件")


def unique_dir(root: str, prefix: str) -> str:
    path = unique_path(root, prefix)
    os.makedirs(path, exist_ok=True)
    return path


def sha256_file(path: str, chunk: int = 1 << 20) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as fh:
        for block in iter(lambda: fh.read(chunk), b""):
            h.update(block)
    return h.hexdigest()


def safe_filename(name: str) -> str:
    """只保留文件名本身，去掉路径与控制字符（防目录穿越 / 脏文件名）。"""
    base = os.path.basename(str(name).replace("\\", "/"))
    base = "".join(ch for ch in base if ch.isprintable() and ch not in '<>:"|?*')
    base = base.strip().strip(".")
    if not base:
        base = "upload.xlsx"
    root, ext = os.path.splitext(base)
    ext = ext.lower()
    if ext not in EXCEL_EXT:
        ext = ".xlsx"
    if len(root) > 120:
        root = root[:120]
    return root + ext


class DataStore:
    def __init__(self, root: str):
        self.root = os.path.abspath(root)
        self.manifest_path = os.path.join(self.root, MANIFEST_NAME)

    # ---------------- 清单读写 ----------------
    def ensure_dir(self) -> None:
        os.makedirs(self.root, exist_ok=True)

    def _empty(self) -> dict:
        return {"version": 1, "files": {}, "history": [], "updated_at": 0}

    def load(self) -> dict:
        try:
            with open(self.manifest_path, "r", encoding="utf-8") as fh:
                data = json.load(fh)
            if not isinstance(data, dict):
                raise ValueError("manifest 不是对象")
        except (OSError, ValueError):
            return self._empty()
        data.setdefault("files", {})
        data.setdefault("history", [])
        # 丢掉指向已不存在文件的条目
        for kind in list(data["files"]):
            entry = data["files"][kind]
            name = (entry or {}).get("name") or ""
            if not name or not os.path.exists(self.path_of(name)):
                data["files"].pop(kind, None)
        return data

    def save(self, data: dict) -> None:
        self.ensure_dir()
        data["updated_at"] = time.time()
        tmp = unique_path(self.root, ".gmr-manifest-", ".tmp")
        try:
            with open(tmp, "w", encoding="utf-8") as fh:
                json.dump(data, fh, ensure_ascii=False, indent=1)
                fh.flush()
                os.fsync(fh.fileno())
            os.replace(tmp, self.manifest_path)
        except Exception:
            try:
                os.remove(tmp)
            except OSError:
                pass
            raise

    # ---------------- 路径 ----------------
    def path_of(self, name: str) -> str:
        return os.path.join(self.root, name)

    def excel_files(self) -> List[str]:
        """数据目录里的 Excel 文件名（跳过 Excel 的 ~$ 锁文件）。"""
        try:
            names = sorted(os.listdir(self.root))
        except OSError:
            return []
        out = []
        for n in names:
            if n.startswith("~$") or n.startswith("."):
                continue
            if n.lower().endswith(EXCEL_EXT):
                p = self.path_of(n)
                try:
                    if os.path.getsize(p) == 0:
                        continue      # 0 字节文件不参与
                except OSError:
                    continue
                out.append(n)
        return out

    def entries(self) -> Dict[str, dict]:
        return self.load().get("files", {})

    def path_for(self, kind: str) -> Optional[str]:
        entry = self.entries().get(kind)
        if not entry:
            return None
        p = self.path_of(entry.get("name", ""))
        return p if entry.get("name") and os.path.exists(p) else None

    # ---------------- 写入 ----------------
    def assign(self, kind: str, temp_path: str, display_name: str, *,
               sha: str = "", rows: int = 0, sheet: str = "",
               dedupe_note: str = "") -> Tuple[str, List[str]]:
        """把已经验证通过的临时文件放进数据目录，并登记类型。

        返回 (最终文件名, 提示列表)。旧文件在替换成功后才删除。
        """
        self.ensure_dir()
        name = safe_filename(display_name)
        dest = self.path_of(name)
        notes: List[str] = []
        sha = sha or sha256_file(temp_path)

        data = self.load()
        old = data["files"].get(kind) or {}

        # 同名且内容相同 → 不重复搬运
        same_content = os.path.exists(dest) and sha256_file(dest) == sha
        if not same_content:
            if os.path.exists(dest):
                # 同名不同内容：保留旧版本，避免覆盖掉别人手工放进去的表
                stem, ext = os.path.splitext(name)
                name = f"{stem}-{time.strftime('%Y%m%d-%H%M%S')}{ext}"
                dest = self.path_of(name)
                notes.append(f"同名文件已存在，新文件另存为 {name}")
            shutil.copyfile(temp_path, dest)
            try:
                os.chmod(dest, 0o644)
            except OSError:
                pass

        old_name = old.get("name")
        data["files"][kind] = {
            "name": name, "sha256": sha,
            "size": os.path.getsize(dest), "rows": rows, "sheet": sheet,
            "imported_at": time.time(),
        }
        data["history"].insert(0, {
            "kind": kind, "name": name, "rows": rows,
            "at": time.time(), "bytes": os.path.getsize(dest),
        })
        data["history"] = data["history"][:MAX_HISTORY]
        self.save(data)

        if old_name and old_name != name:
            self._archive(old_name)
        return name, notes

    def _archive(self, name: str) -> Optional[str]:
        """把被替换/删除的文件挪进 archive/，不直接删。

        客户每周要留 4 个版本做对比，导错了也能从这里捞回来。
        """
        if not name:
            return None
        src = self.path_of(name)
        if not os.path.exists(src):
            return None
        adir = os.path.join(self.root, "archive")
        try:
            os.makedirs(adir, exist_ok=True)
            stamp = time.strftime("%Y%m%d-%H%M%S")
            dst = os.path.join(adir, f"{stamp}-{name}")
            shutil.move(src, dst)
            return dst
        except OSError:
            return None

    def remove(self, kind: str) -> Optional[str]:
        data = self.load()
        entry = data["files"].pop(kind, None)
        self.save(data)
        if not entry:
            return None
        name = entry.get("name")
        # 已被别的类型引用时不要动
        if name and any(e.get("name") == name for e in data["files"].values()):
            return None
        self._archive(name)
        return name

    def clear(self) -> None:
        data = self.load()
        names = {e.get("name") for e in data["files"].values()}
        self.save(self._empty())
        for n in names:
            if n:
                self._archive(n)

    # ---------------- 认领目录里手工放入的文件 ----------------
    def adopt_unassigned(
        self, probe: Callable[[str], object], kinds: Tuple[str, ...]
    ) -> List[dict]:
        """把数据目录里还没有归属的 Excel 探测一遍，能认出来的写进清单。

        同一类型有多个候选时**不能随便挑第一个**：真实目录里同时存在
        `KingUnion GMR WK2647.xlsx` 和 `KingUnion GMR WK2633 - 自留版.xlsx`，
        按字母序会先拿到 2633（旧版、自留档），算出来的就是上周的数。
        这里按「文件名里的周次 → 修改时间」取最新的一份，并跳过自留版。
        """
        data = self.load()
        claimed = {e.get("name") for e in data["files"].values()}
        picked = {k: dict(v) for k, v in data["files"].items()}
        adopted: List[dict] = []
        skipped: List[str] = []
        candidates: Dict[str, List[tuple]] = {}

        for name in self.excel_files():
            if name in claimed:
                continue
            if any(tag in name for tag in _IGNORE_TAGS):
                skipped.append(name)
                continue
            path = self.path_of(name)
            try:
                diag = probe(path)
            except Exception:
                continue
            kind = getattr(diag, "kind", "") or ""
            if kind not in kinds or kind in picked:
                continue
            candidates.setdefault(kind, []).append(
                (_file_score(name, path), name, diag))

        for kind, cands in candidates.items():
            cands.sort(key=lambda x: x[0], reverse=True)
            score, name, diag = cands[0]
            picked[kind] = {
                "name": name, "sha256": "", "size": _safe_size(self.path_of(name)),
                "rows": getattr(diag, "data_rows", 0),
                "sheet": getattr(diag, "sheet", ""),
                "imported_at": _safe_mtime(self.path_of(name)),
                "adopted": True,
            }
            adopted.append({"kind": kind, "name": name,
                            "ignored": [c[1] for c in cands[1:]]})

        if adopted:
            out = self._empty()
            out["files"] = picked
            out["history"] = list(data.get("history", []))
            stamp = time.time()
            for item in adopted:
                if not item.get("kind"):
                    continue
                out["history"].insert(0, {
                    "kind": item["kind"], "name": item["name"],
                    "at": stamp, "bytes": _safe_size(self.path_of(item["name"])),
                    "rows": 0, "note": "数据目录中自动识别"
                    + ("（同类候选：" + "、".join(item["ignored"]) + "）"
                       if item.get("ignored") else ""),
                })
            out["history"] = out["history"][:MAX_HISTORY]
            self.save(out)
        if skipped:
            adopted.append({"kind": "", "name": "", "ignored": skipped})
        return adopted

    def history(self, limit: int = 20) -> List[dict]:
        """导入记录。老清单没有 history（早期版本写盘时不记），用当前文件补齐。"""
        data = self.load()
        items = data.get("history") or []
        if not items:
            items = []
            for kind, e in (data.get("files") or {}).items():
                items.append({
                    "kind": kind, "name": e.get("name", ""),
                    "at": e.get("imported_at", 0), "bytes": e.get("size", 0),
                    "rows": e.get("rows", 0),
                    "note": "（早期导入，记录由当前清单补齐）",
                })
            items.sort(key=lambda x: x.get("at", 0), reverse=True)
        return items[:limit]
