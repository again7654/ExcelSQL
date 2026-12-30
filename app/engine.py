"""执行层：DuckDB 内核 + AST 白名单 + 资源护栏。

原则：任何 SQL 必须先通过静态校验才允许执行；LLM 的输出同样没有豁免权。
"""
from __future__ import annotations

import datetime as _dt
import decimal
import threading
import time
from typing import Any

import duckdb
import sqlglot
from sqlglot import exp
from sqlglot.errors import ParseError

from . import aliases, config

_ALLOWED_NAMES = (
    "Select", "Union", "Intersect", "Except", "Subquery", "Values",
    "Describe", "Explain", "Pivot", "Unpivot", "Table", "With",
)
ALLOWED_STATEMENTS = tuple(
    getattr(exp, name) for name in _ALLOWED_NAMES if hasattr(exp, name)
)

BLOCKED_FUNCS = {
    "read_csv", "read_csv_auto", "read_parquet", "read_json", "read_json_auto",
    "read_text", "read_blob", "read_xlsx", "sniff_csv", "parquet_scan", "csv_scan",
    "delta_scan", "iceberg_scan", "postgres_scan", "mysql_scan", "sqlite_scan",
    "install", "load", "attach", "detach", "copy", "export", "import",
    "pragma", "set", "reset", "create", "insert", "update", "delete", "drop",
}

SPECIAL_PREFIXES = ("summarize ", "describe ", "explain ", "pivot ")


class SqlRejected(Exception):
    pass


def _norm_ident(name: str) -> str:
    return name.replace('"', '""')


def validate_sql(sql: str) -> None:
    """静态校验。不通过则抛 SqlRejected。"""
    text = sql.strip()
    if not text:
        raise SqlRejected("SQL 为空。")
    if text.endswith(";"):
        text = text[:-1].strip()

    lowered = text.lower()
    if lowered.startswith(SPECIAL_PREFIXES):
        _reject_multi(text)
        return

    try:
        parsed = sqlglot.parse(text, read="duckdb")
    except ParseError as exc:
        raise SqlRejected(f"SQL 语法错误：{exc}") from exc

    if not parsed:
        raise SqlRejected("SQL 为空。")
    if len(parsed) > 1:
        raise SqlRejected("一次只允许执行一条语句。")

    for stmt in parsed:
        if not isinstance(stmt, ALLOWED_STATEMENTS):
            raise SqlRejected(f"只允许只读查询，禁止执行 {type(stmt).__name__} 类语句。")
        for node in stmt.walk():
            if isinstance(node, exp.Command):
                raise SqlRejected("不支持的原生命令语句。")
            fname = None
            if isinstance(node, exp.Anonymous):
                fname = node.name
            elif isinstance(node, exp.Func):
                try:
                    fname = node.sql_name()
                except Exception:
                    fname = None
            if fname and fname.lower() in BLOCKED_FUNCS:
                raise SqlRejected(f"禁止调用函数 {fname}。")


def _reject_multi(text: str) -> None:
    if ";" in text.rstrip(";"):
        raise SqlRejected("一次只允许执行一条语句。")


def _to_json_value(v: Any) -> Any:
    if v is None or isinstance(v, (str, int, float, bool)):
        return v
    if isinstance(v, (_dt.datetime, _dt.date, _dt.time)):
        return v.isoformat()
    if isinstance(v, decimal.Decimal):
        return float(v)
    if isinstance(v, (bytes, bytearray)):
        return f"<binary {len(v)}B>"
    if isinstance(v, (list, tuple)):
        return [_to_json_value(x) for x in v]
    if isinstance(v, dict):
        return {str(k): _to_json_value(x) for k, x in v.items()}
    return str(v)


class Engine:
    def __init__(self) -> None:
        self.conn: duckdb.DuckDBPyConnection | None = None
        self.registry: dict[str, dict] = {}
        # DuckDB 连接非线程安全：FastAPI 同步端点跑在线程池，跨线程并发使用同一连接
        # 会触发 C++ 层堆损坏（实测 APPCRASH 0xc0000374）。所有 conn 使用点统一串行化；
        # 用 RLock 是因为 register_table 持锁时会调 create_view。
        self._lock = threading.RLock()
        self._connect()

    # ------------------------------------------------------------ 连接
    def _connect(self) -> None:
        self.conn = duckdb.connect(":memory:")
        self.conn.execute(f"SET memory_limit='{config.MEMORY_LIMIT}'")
        self.conn.execute(f"SET threads={config.THREADS}")
        self.conn.execute(f"SET temp_directory='{config.DUCKDB_TMP.as_posix()}'")
        self.conn.execute("SET preserve_insertion_order=false")

    def _ensure_conn(self) -> duckdb.DuckDBPyConnection:
        if self.conn is None:
            self._connect()
        return self.conn  # type: ignore[return-value]

    def reset(self) -> None:
        with self._lock:
            try:
                if self.conn:
                    self.conn.close()
            except Exception:
                pass
            self.conn = None
            self.registry.clear()
            self._connect()

    # ------------------------------------------------------------ 注册表
    def register_table(self, table: str, columns: list[dict], rows: list[list[Any]],
                       alias: str | None = None, col_aliases: dict[str, str] | None = None) -> str:
        """把二维数据注册成 DuckDB 表，列类型按 columns 中的 dtype 强制转换。

        alias/col_aliases 可由调用方指定（三级别名体系）；缺省回退旧的 tN + 英文词典别名。
        """
        import pandas as pd

        table = table.strip() or "sheet"
        with self._lock:
            conn = self._ensure_conn()
            names = [c["name"] for c in columns]
            dtypes = [c["dtype"] for c in columns]

            if not rows:
                df = pd.DataFrame(columns=names)
            else:
                df = pd.DataFrame(rows, columns=names)

            tmp = f"_stage_{abs(hash(table)) % 10**8}"
            conn.register(tmp, df)
            try:
                select_sql = ", ".join(
                    f'TRY_CAST("{_norm_ident(n)}" AS {_safe_type(t)}) AS "{_norm_ident(n)}"'
                    for n, t in zip(names, dtypes)
                )
                conn.execute(f'CREATE OR REPLACE TABLE "{_norm_ident(table)}" AS SELECT {select_sql} FROM "{tmp}"')
            finally:
                conn.unregister(tmp)

            self.registry[table] = {"columns": columns, "n_rows": len(rows)}

            if alias is None:
                alias = aliases.table_alias(self.registry)
                used_cols: set[str] = set()
                col_alias = {c["name"]: aliases.column_alias(c["name"], used_cols) for c in columns}
            else:
                col_alias = dict(col_aliases or {})
            try:
                self.create_view(table, alias, col_alias)
                self.registry[table]["alias"] = alias
                self.registry[table]["col_alias"] = col_alias
            except Exception:
                self.registry[table]["alias"] = None
                self.registry[table]["col_alias"] = {}
            return table

    def create_view(self, table: str, alias: str, col_alias: dict[str, str]) -> None:
        with self._lock:
            conn = self._ensure_conn()
            parts = [f'"{_norm_ident(n)}" AS "{_norm_ident(a)}"' for n, a in col_alias.items()]
            conn.execute(
                f'CREATE OR REPLACE VIEW "{_norm_ident(alias)}" AS SELECT {", ".join(parts)} FROM "{_norm_ident(table)}"'
            )

    def list_tables(self) -> list[dict]:
        out = []
        with self._lock:
            conn = self._ensure_conn()
            try:
                rows = conn.execute(
                    "SELECT table_name, estimated_size FROM duckdb_tables() ORDER BY table_name"
                ).fetchall()
                names = {r[0] for r in rows}
            except Exception:
                names = set()
            for t, meta in self.registry.items():
                if names and t not in names:
                    continue
                col_alias = meta.get("col_alias") or {}
                cols = []
                try:
                    info = conn.execute(f'DESCRIBE "{_norm_ident(t)}"').fetchall()
                    cols = [{"name": r[0], "type": r[1], "alias": col_alias.get(r[0])} for r in info]
                except Exception:
                    cols = [{"name": c["name"], "type": c["dtype"], "alias": col_alias.get(c["name"])}
                            for c in meta["columns"]]
                out.append({"table": t, "alias": meta.get("alias"),
                            "n_rows": meta["n_rows"], "columns": cols})
        return out

    def memory_usage(self) -> float | None:
        """当前 DuckDB 内存占用（MB）；连接未初始化时返回 None。带锁，可安全并发调用。"""
        with self._lock:
            if self.conn is None:
                return None
            try:
                used = self.conn.execute(
                    "select coalesce(sum(memory_usage_bytes),0)/1024/1024 from duckdb_memory()"
                ).fetchone()[0]
                return round(used, 1)
            except Exception:  # noqa: BLE001
                return None

    def profile_for_llm(self) -> str:
        """生成给模型看的结构画像（不含全量数据）。"""
        lines = []
        for t, meta in self.registry.items():
            alias = meta.get("alias")
            head = f'表 "{t}"（{meta["n_rows"]} 行）'
            if alias:
                head += f'，别名 {alias}'
            lines.append(head + "：")
            col_alias = meta.get("col_alias") or {}
            for c in meta["columns"]:
                parts = [f'- 列「{c["name"]}」 类型 {c["dtype"]}']
                if col_alias.get(c["name"]):
                    parts.append(f'别名 {col_alias[c["name"]]}')
                if c.get("unit"):
                    parts.append(f'单位 {c["unit"]}')
                tv = c.get("top_values") or []
                if tv:
                    shown = "、".join(str(x) for x in tv[:12])
                    parts.append(f"常见取值：{shown}")
                smp = c.get("samples") or []
                if smp and not tv:
                    shown = "、".join(str(x) for x in smp[:3])
                    parts.append(f"样例：{shown}")
                if c.get("warning"):
                    parts.append(f'注意：{c["warning"]}')
                lines.append("，".join(parts))
        lines.append("写 SQL 时优先使用表别名与列别名（ASCII，无需引号）；原中文表名列名也可用，但必须加双引号。")
        return "\n".join(lines)

    # ------------------------------------------------------------ 执行
    def run(self, sql: str, limit: int | None = None, timeout: float | None = None) -> dict:
        limit = limit or config.MAX_PREVIEW_ROWS
        timeout = timeout or config.QUERY_TIMEOUT_SEC
        validate_sql(sql)

        body = sql.strip().rstrip(";")
        lowered = body.lower()
        wrap = not lowered.startswith(("explain ", "describe ", "summarize "))
        wrapped = f"SELECT * FROM ({body}) AS _q LIMIT {int(limit) + 1}" if wrap else body

        box: dict[str, Any] = {}
        with self._lock:
            conn = self._ensure_conn()
            started = time.time()

            def worker() -> None:
                try:
                    cur = conn.execute(wrapped)
                    box["cols"] = [d[0] for d in (cur.description or [])]
                    box["rows"] = cur.fetchall()
                except Exception as exc:  # noqa: BLE001
                    box["err"] = exc

            th = threading.Thread(target=worker, daemon=True)
            th.start()
            th.join(timeout)
            if th.is_alive():
                try:
                    conn.interrupt()
                except Exception:
                    pass
                self.conn = None
                self._connect()
                raise TimeoutError(f"查询超时（{timeout:.0f} 秒），已中断。")

        elapsed = int((time.time() - started) * 1000)
        if "err" in box:
            err = box["err"]
            msg = str(err)
            if "Interrupted" in msg or "interrupt" in msg:
                raise TimeoutError("查询被中断。")
            raise SqlRejected(_humanize_error(msg))

        cols = box.get("cols", [])
        rows = box.get("rows", [])
        truncated = len(rows) > limit
        if truncated:
            rows = rows[:limit]
        return {
            "columns": cols,
            "rows": [[_to_json_value(v) for v in r] for r in rows],
            "row_count": len(rows),
            "truncated": truncated,
            "elapsed_ms": elapsed,
            "sql": sql,
        }

    def fetch_rows(self, sql: str, max_rows: int | None = None) -> list[list[Any]]:
        """取全量结果用于导出（受上限保护）。"""
        max_rows = max_rows or config.MAX_EXPORT_ROWS
        res = self.run(sql, limit=max_rows + 1)
        return res["rows"]


def _safe_type(t: str) -> str:
    t = (t or "VARCHAR").upper()
    if "(" in t or t in {
        "VARCHAR", "BIGINT", "DOUBLE", "DATE", "TIMESTAMP", "BOOLEAN",
        "INTEGER", "SMALLINT", "TINYINT", "UBIGINT", "HUGEINT", "FLOAT", "REAL",
    }:
        return t
    return "VARCHAR"


def _humanize_error(msg: str) -> str:
    low = msg.lower()
    if "does not exist" in low and "column" in low:
        return f"列名不存在：{msg}"
    if "does not exist" in low and "table" in low:
        return f"表名不存在：{msg}"
    if "binder error" in low:
        return f"字段或类型不匹配：{msg}"
    if "conversion error" in low:
        return f"类型转换失败：{msg}"
    return msg
