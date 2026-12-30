"""Web 接口层（FastAPI）。本地运行，不对外暴露。"""
from __future__ import annotations

import datetime as _dt
import json
import re
import shutil
import time
import traceback
import uuid
from pathlib import Path
from typing import Any

import psutil
from fastapi import FastAPI, File, Form, HTTPException, UploadFile
from fastapi.responses import FileResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel

from . import aliases, config, exporter, history, semantic, workbook
from .engine import Engine, SqlRejected, validate_sql

app = FastAPI(title="ExcelSQL", docs_url=None, redoc_url=None)
app.mount("/static", StaticFiles(directory=str(config.WEB_DIR)), name="static")

ENGINE = Engine()
PROCESS_START = time.time()


class Dataset:
    def __init__(self, path: Path, scan: workbook.WorkbookScan) -> None:
        self.path = path
        self.scan = scan
        self.alias = ""
        self.table_names: dict[str, str] = {}
        self.table_alias: dict[str, str] = {}
        self.overrides: dict[str, dict] = {}


class State:
    def __init__(self) -> None:
        self.datasets: list[Dataset] = []

    @property
    def last(self) -> Dataset | None:
        return self.datasets[-1] if self.datasets else None

    @property
    def path(self) -> Path | None:
        return self.last.path if self.last else None

    @property
    def scan(self):
        return self.last.scan if self.last else None


STATE = State()


# ---------------------------------------------------------------- 工具


def _safe_table_name(name: str, used: set[str]) -> str:
    base = re.sub(r'["\n\r\t]', "", name).strip() or "sheet"
    base = base[:60]
    out = base
    i = 2
    while out in used:
        out = f"{base}_{i}"
        i += 1
    used.add(out)
    return out


def _register_dataset(ds: Dataset) -> None:
    used: set[str] = set(ENGINE.registry)
    used_alias: set[str] = {m.get("alias") for m in ENGINE.registry.values() if m.get("alias")}
    ds.table_names.clear()
    ds.table_alias.clear()
    for idx, st in enumerate(ds.scan.sheets):
        if st.role != "table" or not st.columns:
            continue
        name = _safe_table_name(st.sheet, used)
        talias = f"{ds.alias}_{aliases.sheet_slug(st.sheet, idx)}"
        base_t = talias
        k = 2
        while talias in used or talias in used_alias:
            talias = f"{base_t}_{k}"
            k += 1
        used_alias.add(talias)
        col_used: set[str] = set()
        colmap = {c.name: aliases.pinyin_column_alias(c.name, col_used, i + 1)
                  for i, c in enumerate(st.columns)}
        ENGINE.register_table(
            name,
            [{"name": c.name, "dtype": c.dtype, "unit": c.unit,
              "top_values": c.top_values, "samples": c.samples,
              "warning": c.warning} for c in st.columns],
            st.rows,
            alias=talias, col_aliases=colmap,
        )
        ds.table_names[st.sheet] = name
        ds.table_alias[st.sheet] = talias
        st.rows = []  # 注册进引擎后释放 Python 侧行数据，降常驻内存


def _rebuild_all() -> None:
    ENGINE.reset()
    for ds in STATE.datasets:
        ds.scan = workbook.scan_workbook(ds.path, overrides=ds.overrides or None)
        _register_dataset(ds)


def _dataset_payload() -> dict:
    datasets = []
    for ds in STATE.datasets:
        pub = ds.scan.to_public()
        for s in pub["sheets"]:
            tn = ds.table_names.get(s["sheet"])
            s["table"] = tn
            s["alias"] = (ENGINE.registry.get(tn) or {}).get("alias")
            s["dataset"] = str(ds.path)
            s["file_name"] = ds.path.name
            cmap = (ENGINE.registry.get(tn) or {}).get("col_alias") or {}
            for col in s.get("columns", []):
                col["alias"] = cmap.get(col["name"])
        datasets.append({"path": str(ds.path), "file_name": ds.path.name, "alias": ds.alias,
                         "sheets": pub["sheets"], "errors": ds.scan.errors})
    last = STATE.last
    return {
        "loaded": bool(STATE.datasets),
        "datasets": datasets,
        "tables": ENGINE.list_tables(),
        "path": str(last.path) if last else None,
        "file_name": last.path.name if last else None,
        "sheets": [s for d in datasets for s in d["sheets"]],
        "errors": [e for d in datasets for e in d["errors"]],
    }


# ---------------------------------------------------------------- 页面


@app.get("/")
def index() -> FileResponse:
    return FileResponse(str(config.WEB_DIR / "index.html"),
                        headers={"Cache-Control": "no-store, max-age=0"})


@app.get("/docs")
def docs_page() -> FileResponse:
    return FileResponse(str(config.WEB_DIR / "docs.html"),
                        headers={"Cache-Control": "no-store, max-age=0"})


@app.get("/api/health")
def health() -> dict:
    return {
        "ok": True,
        "llm_configured": config.llm_enabled(),
        "model": config.LLM.get("model") if config.llm_enabled() else "",
        "tables": ENGINE.list_tables(),
        "dataset": str(STATE.path) if STATE.path else None,
    }


def _dir_size_mb(p: Path) -> float:
    try:
        return round(sum(f.stat().st_size for f in p.rglob("*") if f.is_file()) / 1048576, 1)
    except Exception:  # noqa: BLE001
        return 0.0


@app.get("/api/metrics")
def metrics() -> dict:
    """资源占用指标：服务进程 / 系统 / DuckDB / 每个已加载文件 / 磁盘目录。"""
    proc = psutil.Process()
    mem = proc.memory_info()
    sys_mem = psutil.virtual_memory()
    duck: dict[str, Any] = {"limit": config.MEMORY_LIMIT, "used_mb": ENGINE.memory_usage()}
    datasets = []
    for ds in STATE.datasets:
        try:
            file_mb = round(ds.path.stat().st_size / 1048576, 1)
        except Exception:  # noqa: BLE001
            file_mb = None
        tables = []
        for st in ds.scan.sheets:
            if st.role == "table":
                tables.append({"alias": ds.table_alias.get(st.sheet, ""),
                               "sheet": st.sheet, "rows": st.n_rows,
                               "cols": len(st.columns)})
        datasets.append({"alias": ds.alias, "file_name": ds.path.name,
                         "file_mb": file_mb, "tables": tables})
    return {
        "process": {
            "pid": proc.pid,
            "memory_mb": round(mem.rss / 1048576, 1),
            "cpu_pct": proc.cpu_percent(interval=None),
            "threads": proc.num_threads(),
            "uptime_sec": int(time.time() - PROCESS_START),
        },
        "system": {
            "cpu_pct": psutil.cpu_percent(interval=None),
            "memory_used_gb": round((sys_mem.total - sys_mem.available) / 1073741824, 2),
            "memory_total_gb": round(sys_mem.total / 1073741824, 2),
            "memory_pct": sys_mem.percent,
        },
        "duckdb": duck,
        "datasets": datasets,
        "disk": {"uploads_mb": _dir_size_mb(config.UPLOAD_DIR),
                 "exports_mb": _dir_size_mb(config.get_export_dir())},
        "ts": _dt.datetime.now().isoformat(timespec="seconds"),
    }


# ---------------------------------------------------------------- 数据集


async def _save_upload(file: UploadFile) -> Path:
    suffix = Path(file.filename or "").suffix.lower()
    if suffix not in (".xlsx", ".xlsm", ".csv", ".tsv", ".txt"):
        raise HTTPException(400, f"{file.filename}：支持 .xlsx / .xlsm / .csv / .tsv；旧版 .xls 请先另存为 .xlsx。")
    raw = await file.read()
    if len(raw) > config.MAX_UPLOAD_MB * 1024 * 1024:
        raise HTTPException(413, f"{file.filename}：超过 {config.MAX_UPLOAD_MB}MB 限制。")
    stem = Path(file.filename or "book").stem[:40]
    target = config.UPLOAD_DIR / f"{uuid.uuid4().hex[:8]}_{stem}{suffix}"
    target.write_bytes(raw)
    return target


@app.post("/api/csv_sniff")
async def csv_sniff(file: UploadFile = File(...)) -> dict:
    """上传前嗅探 CSV：返回候选分隔符打分、推荐值与预览，不落盘不注册。"""
    raw = await file.read(1024 * 1024)
    return workbook.sniff_csv(raw)


@app.post("/api/upload")
async def upload(file: UploadFile = File(...), csv_sep: str = Form("")) -> dict:
    target = await _save_upload(file)
    ds = Dataset(target, workbook.scan_workbook(target, csv_sep=csv_sep or None))
    ds.alias = f"t{len(STATE.datasets) + 1}"
    STATE.datasets.append(ds)
    _register_dataset(ds)
    return _dataset_payload()


@app.post("/api/upload_batch")
async def upload_batch(files: list[UploadFile] = File(...), csv_seps: str = Form("")) -> dict:
    seps: dict[str, str] = {}
    if csv_seps:
        try:
            seps = json.loads(csv_seps)
        except Exception:  # noqa: BLE001
            seps = {}
    added, errors = [], []
    for f in files:
        try:
            target = await _save_upload(f)
        except HTTPException as exc:
            errors.append(str(exc.detail))
            continue
        ds = Dataset(target, workbook.scan_workbook(target, csv_sep=seps.get(f.filename) or None))
        ds.alias = f"t{len(STATE.datasets) + 1}"
        STATE.datasets.append(ds)
        _register_dataset(ds)
        added.append(f.filename)
        errors.extend(ds.scan.errors)
    payload = _dataset_payload()
    payload["added"] = added
    payload["errors"] = errors
    return payload


@app.delete("/api/datasets")
def clear_datasets() -> dict:
    ENGINE.reset()
    STATE.datasets = []
    return {"ok": True}


class RescanIn(BaseModel):
    pass


@app.post("/api/rescan")
def rescan() -> dict:
    if not STATE.datasets:
        raise HTTPException(400, "尚未加载文件。")
    _rebuild_all()
    return _dataset_payload()


class SheetFix(BaseModel):
    sheet: str
    dataset: str | None = None
    enabled: bool = True
    header_rows: list[int] | None = None   # 1-based，从界面来的行号
    data_start: int | None = None          # 1-based
    data_end: int | None = None            # 1-based
    rename: dict[str, str] = {}
    dtypes: dict[str, str] = {}            # 列名 -> 目标类型


class ApplyIn(BaseModel):
    sheets: list[SheetFix] = []


@app.post("/api/apply")
def apply_fix(body: ApplyIn) -> dict:
    if not STATE.datasets:
        raise HTTPException(400, "尚未加载文件。")

    for s in body.sheets:
        ds = None
        if s.dataset:
            ds = next((d for d in STATE.datasets if str(d.path) == s.dataset), None)
        if ds is None:
            ds = STATE.last
        if ds is None:
            continue
        ov: dict[str, Any] = {}
        if s.header_rows:
            ov["header_rows"] = [r - 1 for r in s.header_rows]
        if s.data_start:
            ov["data_start"] = s.data_start - 1
        if s.data_end:
            ov["data_end"] = s.data_end - 1
        ov["enabled"] = s.enabled
        ov["rename"] = s.rename
        ov["dtypes"] = s.dtypes
        ds.overrides[s.sheet] = ov

    _rebuild_all()
    return _dataset_payload()


@app.get("/api/dataset")
def dataset() -> dict:
    if not STATE.datasets:
        return {"loaded": False}
    d = _dataset_payload()
    d["loaded"] = True
    return d


# ---------------------------------------------------------------- 查询


class QueryIn(BaseModel):
    sql: str


@app.post("/api/query")
def query(body: QueryIn) -> dict:
    ds = STATE.path.name if STATE.path else None
    try:
        res = ENGINE.run(body.sql, limit=config.MAX_PREVIEW_ROWS)
    except SqlRejected as exc:
        history.add("sql", body.sql, error=str(exc), dataset=ds)
        raise HTTPException(400, str(exc)) from exc
    except TimeoutError as exc:
        history.add("sql", body.sql, error=str(exc), dataset=ds)
        raise HTTPException(504, str(exc)) from exc
    except Exception as exc:  # noqa: BLE001
        history.add("sql", body.sql, error=str(exc), dataset=ds)
        raise HTTPException(400, str(exc)) from exc
    history.add("sql", body.sql, result=res, dataset=ds)
    return res


class AskIn(BaseModel):
    question: str
    history: list[dict] = []


@app.post("/api/ask")
def ask(body: AskIn) -> dict:
    if not ENGINE.registry:
        raise HTTPException(400, "请先导入 Excel 文件。")
    if not config.llm_enabled():
        raise HTTPException(400, "尚未配置模型接口。可在「设置」中填写，或直接手写 SQL 查询。")

    profile = ENGINE.profile_for_llm()
    try:
        plan = semantic.plan(body.question, profile, body.history)
    except semantic.LlmError as exc:
        raise HTTPException(502, str(exc)) from exc

    if plan.get("action") == "clarify":
        return {
            "action": "clarify",
            "questions": plan.get("questions", [])[:2],
            "explain": plan.get("explain", ""),
        }

    sql = (plan.get("sql") or "").strip()
    explain = plan.get("explain", "")
    used_columns = plan.get("columns", [])

    try:
        result = ENGINE.run(sql, limit=config.MAX_PREVIEW_ROWS)
        history.add("nl", sql, question=body.question, explain=explain, result=result,
                    dataset=STATE.path.name if STATE.path else None)
        return {"action": "sql", "sql": sql, "explain": explain,
                "columns_used": used_columns, "result": result, "repaired": False}
    except Exception as first_err:  # noqa: BLE001
        err_text = str(first_err)
        try:
            fixed = semantic.repair(body.question, profile, sql, err_text)
        except semantic.LlmError as exc:
            raise HTTPException(502, f"{err_text}｜自动修正失败：{exc}") from exc
        if fixed.get("action") == "clarify":
            return {"action": "clarify", "questions": fixed.get("questions", [])[:2],
                    "explain": fixed.get("explain", "")}
        sql2 = (fixed.get("sql") or "").strip()
        try:
            result = ENGINE.run(sql2, limit=config.MAX_PREVIEW_ROWS)
        except Exception as exc:  # noqa: BLE001
            history.add("nl", sql2, question=body.question, error=str(exc),
                        dataset=STATE.path.name if STATE.path else None)
            raise HTTPException(400, f"查询失败：{exc}（首次错误：{err_text}）") from exc
        history.add("nl", sql2, question=body.question, explain=fixed.get("explain", explain),
                    result=result, dataset=STATE.path.name if STATE.path else None)
        return {"action": "sql", "sql": sql2, "explain": fixed.get("explain", explain),
                "columns_used": fixed.get("columns", []), "result": result, "repaired": True}


# ---------------------------------------------------------------- 导出


class ExportIn(BaseModel):
    sql: str
    mode: str = "new"          # new | append
    sheet_name: str = "查询结果"
    note: str = ""
    dir: str | None = None     # 自选导出目录，缺省用配置目录
    format: str = "xlsx"       # xlsx | csv


@app.post("/api/export")
def export(body: ExportIn) -> dict:
    try:
        validate_sql(body.sql)
        res = ENGINE.run(body.sql, limit=config.MAX_EXPORT_ROWS)
    except (SqlRejected, TimeoutError) as exc:
        raise HTTPException(400, str(exc)) from exc

    cols = [str(c) for c in res["columns"]]
    rows = res["rows"]
    source = str(STATE.path) if STATE.path else None
    fname = exporter.suggest_name(source)
    out_dir = Path(body.dir).expanduser() if body.dir else config.get_export_dir()
    out_dir.mkdir(parents=True, exist_ok=True)
    dst = out_dir / fname

    try:
        if body.format == "csv":
            dst = dst.with_suffix(".csv")
            out = exporter.export_csv(dst, cols, rows)
        elif body.mode == "append":
            if not STATE.path:
                raise HTTPException(400, "追加模式需要已加载的原文件。")
            out = exporter.export_append(STATE.path, dst, cols, rows, body.sheet_name,
                                         sql=body.sql, note=body.note, source=source)
        else:
            out = exporter.export_new(dst, cols, rows, body.sheet_name,
                                      sql=body.sql, note=body.note, source=source)
    except HTTPException:
        raise
    except Exception as exc:  # noqa: BLE001
        raise HTTPException(500, f"写文件失败：{exc}") from exc

    return {"path": str(out), "rows": len(rows), "mode": body.mode,
            "format": body.format, "truncated": res.get("truncated", False)}


# ---------------------------------------------------------------- 历史记录


@app.get("/api/history")
def get_history(kind: str | None = None, q: str | None = None,
                starred: bool | None = None, limit: int = 100) -> dict:
    return {"items": history.list_entries(kind=kind, q=q, starred=starred, limit=limit)}


@app.delete("/api/history/{hid}")
def del_history(hid: str) -> dict:
    if not history.delete(hid):
        raise HTTPException(404, "记录不存在。")
    return {"ok": True}


@app.delete("/api/history")
def clear_history() -> dict:
    return {"ok": True, "removed": history.clear()}


class StarIn(BaseModel):
    starred: bool = True


@app.post("/api/history/{hid}/star")
def star_history(hid: str, body: StarIn) -> dict:
    if not history.set_star(hid, body.starred):
        raise HTTPException(404, "记录不存在。")
    return {"ok": True, "starred": body.starred}


# ---------------------------------------------------------------- SQL 格式化


class FormatIn(BaseModel):
    sql: str


@app.post("/api/format")
def format_sql(body: FormatIn) -> dict:
    import sqlglot
    try:
        pretty = sqlglot.transpile(body.sql, read="duckdb", write="duckdb", pretty=True)
    except Exception as exc:  # noqa: BLE001
        raise HTTPException(400, f"无法格式化：{exc}") from exc
    return {"sql": "\n".join(pretty)}


@app.post("/api/reveal")
def reveal(body: dict) -> dict:
    """在资源管理器中定位导出文件。仅限 exports 目录内。"""
    p = Path(str(body.get("path", ""))).resolve()
    try:
        p.relative_to(config.get_export_dir().resolve())
    except ValueError as exc:
        raise HTTPException(403, "只允许打开导出目录中的文件。") from exc
    if not p.exists():
        raise HTTPException(404, "文件不存在。")
    try:
        import subprocess
        subprocess.Popen(["explorer", "/select,", str(p)])
    except Exception:  # noqa: BLE001
        subprocess.Popen(["explorer", str(p.parent)])
    return {"ok": True}


# ---------------------------------------------------------------- 导出目录


@app.get("/api/export_dir")
def get_export_dir() -> dict:
    return {"path": str(config.get_export_dir())}


class ExportDirIn(BaseModel):
    path: str


@app.post("/api/export_dir")
def set_export_dir(body: ExportDirIn) -> dict:
    p = (body.path or "").strip()
    if not p:
        raise HTTPException(400, "目录不能为空。")
    try:
        pp = config.set_export_dir(p)
    except Exception as exc:  # noqa: BLE001
        raise HTTPException(400, f"无法使用该目录：{exc}") from exc
    return {"path": str(pp)}


@app.get("/api/listdir")
def listdir(path: str = "") -> dict:
    """只列目录名，不读文件内容。path 为空时返回可用盘符。"""
    if not path:
        import string
        drives = [f"{c}:\\" for c in string.ascii_uppercase if Path(f"{c}:\\").exists()]
        return {"path": "", "parent": None, "dirs": [], "drives": drives}
    p = Path(path)
    if not p.is_dir():
        raise HTTPException(400, "目录不存在。")
    try:
        dirs = sorted([d.name for d in p.iterdir() if d.is_dir() and not d.name.startswith(".")],
                      key=str.lower)
    except PermissionError as exc:
        raise HTTPException(403, "无权限读取该目录。") from exc
    parent = str(p.parent) if p.parent != p else None
    return {"path": str(p), "parent": parent, "dirs": dirs, "drives": []}


# ---------------------------------------------------------------- 设置


class LlmIn(BaseModel):
    base_url: str
    api_key: str
    model: str


@app.get("/api/settings")
def get_settings() -> dict:
    src = config.llm_key_source()
    return {
        "base_url": config.LLM.get("base_url", ""),
        "model": config.LLM.get("model", ""),
        "api_key_masked": config.mask_key(config.LLM.get("api_key", "")),
        "configured": config.llm_enabled(),
        "key_source": src,
        "key_source_label": {"env": ".env / 环境变量（优先生效）",
                             "file": "界面保存（data/config.json）"}.get(src, ""),
    }


@app.post("/api/settings")
def set_settings(body: LlmIn) -> dict:
    base = body.base_url.strip().rstrip("/")
    if not base.startswith("http"):
        raise HTTPException(400, "Base URL 需以 http(s):// 开头，例如 https://api.openai.com/v1")
    key = body.api_key.strip() or config.LLM.get("api_key", "")
    model = body.model.strip()
    if not model:
        raise HTTPException(400, "请填写模型名。")
    env_first = config.llm_key_source() == "env"
    config.save_llm_config(base, key, model)
    return {"ok": True, "configured": config.llm_enabled(),
            "notice": ("检测到 .env 已配置 EXCELSQL_LLM_KEY，将以 .env 为准，界面保存的 Key 不生效；"
                       "如需改用界面配置，请从 .env 中删除该行后重启服务。" if env_first else "")}


@app.post("/api/settings/test")
def test_settings() -> dict:
    try:
        raw = semantic.chat([{"role": "user", "content": '只回复这个 JSON：{"ok":true}'}], timeout=30)
    except semantic.LlmError as exc:
        raise HTTPException(502, str(exc)) from exc
    return {"ok": True, "reply": raw[:200]}


# ---------------------------------------------------------------- 报错兜底


@app.exception_handler(Exception)
async def on_error(request, exc):  # noqa: ANN001
    return JSONResponse(status_code=500, content={"detail": f"内部错误：{exc}"})
