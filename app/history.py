"""查询历史记录：SQL 执行与自然语言问数统一留痕，支持查看/再执行/收藏/删除/清空。

持久化到 data/history.json，仅存元信息与结果摘要（列名/行数/耗时），不存全量结果数据。
"""
from __future__ import annotations

import datetime as _dt
import json
import threading
import uuid
from typing import Any

from . import config

FILE = config.DATA_DIR / "history.json"
MAX_ENTRIES = 300
_lock = threading.Lock()


def _load() -> list[dict]:
    if FILE.exists():
        try:
            data = json.loads(FILE.read_text(encoding="utf-8"))
            if isinstance(data, list):
                return data
        except Exception:
            return []
    return []


def _save(rows: list[dict]) -> None:
    FILE.write_text(json.dumps(rows, ensure_ascii=False, indent=1), encoding="utf-8")


def add(kind: str, sql: str, question: str | None = None, explain: str | None = None,
        result: dict | None = None, error: str | None = None,
        dataset: str | None = None) -> dict:
    entry = {
        "id": uuid.uuid4().hex[:12],
        "ts": _dt.datetime.now().isoformat(timespec="seconds"),
        "kind": kind,                      # sql | nl
        "sql": sql,
        "question": question,
        "explain": explain,
        "dataset": dataset,
        "status": "error" if error else "ok",
        "error": error,
        "row_count": (result or {}).get("row_count"),
        "elapsed_ms": (result or {}).get("elapsed_ms"),
        "columns": (result or {}).get("columns") or [],
        "starred": False,
    }
    with _lock:
        rows = _load()
        rows.insert(0, entry)
        del rows[MAX_ENTRIES:]
        _save(rows)
    return entry


def list_entries(kind: str | None = None, q: str | None = None,
                 starred: bool | None = None, limit: int = 100) -> list[dict]:
    with _lock:
        rows = _load()
    out = []
    ql = (q or "").lower()
    for r in rows:
        if kind and r.get("kind") != kind:
            continue
        if starred is not None and bool(r.get("starred")) != starred:
            continue
        if ql:
            hay = " ".join(str(r.get(k) or "") for k in ("sql", "question", "explain", "dataset")).lower()
            if ql not in hay:
                continue
        out.append(r)
        if len(out) >= limit:
            break
    return out


def delete(hid: str) -> bool:
    with _lock:
        rows = _load()
        n = len(rows)
        rows = [r for r in rows if r.get("id") != hid]
        if len(rows) == n:
            return False
        _save(rows)
    return True


def clear() -> int:
    with _lock:
        rows = _load()
        n = len(rows)
        _save([])
    return n


def set_star(hid: str, starred: bool) -> bool:
    with _lock:
        rows = _load()
        for r in rows:
            if r.get("id") == hid:
                r["starred"] = bool(starred)
                _save(rows)
                return True
    return False
