"""Excel 解析层：扫描结构、识别表头带、剔污染行、推断类型、规整脏值。

设计要点
--------
1. 只信结构信息，不信数据猜测：合并单元格、number_format、hidden 标记是可靠信号。
2. 表头识别用打分法，输出置信度与理由，低置信度交由上层澄清。
3. 类型推断采样双段（头部 + 尾部），并对脏值做"降级 + 告警"而非静默丢弃。
"""
from __future__ import annotations

import datetime as _dt
import re
from collections import Counter
from dataclasses import dataclass, field, asdict
from pathlib import Path
from typing import Any

import openpyxl

from . import config

# ---------------------------------------------------------------- 常量与正则

NULL_TOKENS = {
    "", "-", "--", "—", "——", "/", "\\", "n/a", "na", "null", "none", "nil",
    "无", "空", "暂无", "不适用", "#n/a", "#value!", "#div/0!", "#ref!",
}
FOOTER_RE = re.compile(r"^\s*(合计|小计|总计|汇总|累计|总[计额]?|共\s*计|total|subtotal|sum)\s*[:：]?\s*$", re.I)
TITLE_HINT = ("表", "报表", "明细", "清单", "统计", "汇总", "说明", "参数", "目录")

CURRENCY_CHARS = "￥$€£¥₩"
FULLWIDTH_MAP = {ord(c): ord(c) - 0xFEE0 for c in
                 "０１２３４５６７８９ＡＢＣＤＥＦＧＨＩＪＫＬＭＮＯＰＱＲＳＴＵＶＷＸＹＺａｂｃｄｅｆｇｈｉｊｋｌｍｎｏｐｑｒｓｔｕｖｗｘｙｚ％．，＋－（）　"}
FULLWIDTH_MAP[ord("％")] = ord("%")
FULLWIDTH_MAP[ord("．")] = ord(".")

INT_RE = re.compile(r"^[+-]?\d+$")
FLOAT_RE = re.compile(r"^[+-]?(\d{1,3}(,\d{3})+|\d+)(\.\d+)?$")
DATE_PATTERNS = [
    (re.compile(r"^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?$"), "ymd"),
    (re.compile(r"^(\d{4})[-/.年](\d{1,2})月?$"), "ym"),
    (re.compile(r"^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$"), "dmy"),
]
DATETIME_RE = re.compile(r"^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})日?[ T](\d{1,2}):(\d{2})(:(\d{2}))?$")

MONEY_HINTS = ("金额", "额", "价", "收入", "营收", "成本", "利润", "费用", "费", "工资", "薪资", "税", "款", "余额", "amt", "amount", "price", "cost", "revenue")
RATIO_HINTS = ("率", "占比", "比例", "同比", "环比", "rate", "ratio", "percent", "pct")

DATE_FMT_RE = re.compile(r"[ymdhsYMDHS]")
GENERAL_FMTS = {"", "general", "General", "@"}


# ---------------------------------------------------------------- 基础清洗


def is_blank(v: Any) -> bool:
    return v is None or (isinstance(v, str) and v.strip() == "")


def clean_text(s: str) -> str:
    s = s.translate(FULLWIDTH_MAP)
    s = s.replace("\u00a0", " ").replace("\u3000", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return s


def _strip_money(s: str) -> str:
    for ch in CURRENCY_CHARS:
        s = s.replace(ch, "")
    return s.strip()


def _has_date_format(fmt: str | None) -> bool:
    if not fmt or fmt in GENERAL_FMTS:
        return False
    return bool(DATE_FMT_RE.search(fmt))


def _parse_text_date(s: str) -> _dt.date | _dt.datetime | None:
    m = DATETIME_RE.match(s)
    if m:
        try:
            return _dt.datetime(int(m.group(1)), int(m.group(2)), int(m.group(3)),
                                int(m.group(4)), int(m.group(5)), int(m.group(7) or 0))
        except ValueError:
            return None
    for pat, kind in DATE_PATTERNS:
        m = pat.match(s)
        if not m:
            continue
        try:
            if kind == "ymd":
                return _dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
            if kind == "ym":
                return _dt.date(int(m.group(1)), int(m.group(2)), 1)
            if kind == "dmy":
                return _dt.date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        except ValueError:
            return None
    return None


def classify(value: Any, number_format: str | None = None) -> tuple[str, Any]:
    """返回 (kind, cleaned)。kind ∈ null/int/float/date/bool/text。"""
    if value is None:
        return "null", None
    if isinstance(value, bool):
        return "bool", value
    if isinstance(value, _dt.datetime):
        return "date", value
    if isinstance(value, _dt.date):
        return "date", value
    if isinstance(value, _dt.time):
        return "text", value.strftime("%H:%M:%S")
    if isinstance(value, (int, float)):
        # number_format 为日期时，数字应视为日期序列号（openpyxl 一般已转换，此处兜底）
        if _has_date_format(number_format):
            try:
                base = _dt.datetime(1899, 12, 30)
                return "date", (base + _dt.timedelta(days=float(value)))
            except Exception:
                pass
        if isinstance(value, int):
            return "int", value
        return "float", float(value)

    s = clean_text(str(value))
    low = s.lower()
    if low in NULL_TOKENS:
        return "null", None

    pct = False
    if s.endswith("%") or s.endswith("％"):
        pct = True
        s = s[:-1].strip()

    s = _strip_money(s)
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg = True
        s = s[1:-1].strip()

    if INT_RE.match(s):
        if len(s.lstrip("+-")) > 1 and s.lstrip("+-").startswith("0"):
            return "text", str(value).strip()  # 00123 类编号，保留原文
        v = int(s)
        v = -v if neg else v
        return ("float", v / 100.0) if pct else ("int", v)

    if FLOAT_RE.match(s):
        try:
            v = float(s.replace(",", ""))
        except ValueError:
            return "text", str(value).strip()
        v = -v if neg else v
        return "float", (v / 100.0 if pct else v)

    d = _parse_text_date(s)
    if d is not None:
        return "date", d

    return "text", str(value).strip()


# ---------------------------------------------------------------- 数据结构


@dataclass
class Column:
    index: int
    ref: str
    name: str
    dtype: str
    raw_parts: list[str] = field(default_factory=list)
    unit: str | None = None
    non_null: int = 0
    distinct_count: int = 0
    top_values: list[Any] = field(default_factory=list)
    samples: list[Any] = field(default_factory=list)
    warning: str | None = None
    suggested_dtype: str | None = None
    fmt: str | None = None


@dataclass
class SheetTable:
    sheet: str
    role: str = "table"
    header_rows: list[int] = field(default_factory=list)   # 0-based, 表头带
    data_start: int = 0                                     # 0-based, 含
    data_end: int = 0                                       # 0-based, 含
    confidence: float = 0.0
    reasons: list[str] = field(default_factory=list)
    columns: list[Column] = field(default_factory=list)
    rows: list[list[Any]] = field(default_factory=list)
    footer_rows: list[int] = field(default_factory=list)
    excluded_rows: list[int] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    n_rows: int = 0
    n_cols: int = 0

    def to_public(self) -> dict:
        d = asdict(self)
        d.pop("rows", None)
        return d


@dataclass
class WorkbookScan:
    path: str
    file_name: str
    sheets: list[SheetTable] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)

    def to_public(self) -> dict:
        return {
            "path": self.path,
            "file_name": self.file_name,
            "sheets": [s.to_public() for s in self.sheets],
            "errors": self.errors,
        }


# ---------------------------------------------------------------- 表头识别


def _row_profile(row: list[Any]) -> dict:
    cells = [v for v in row if not is_blank(v)]
    n = len(cells)
    if n == 0:
        return {"fill": 0.0, "text": 0.0, "num": 0.0, "date": 0.0, "uniq": 0.0, "n": 0}
    text = num = date = 0
    for v in cells:
        if isinstance(v, bool):
            num += 1
        elif isinstance(v, (int, float)):
            num += 1
        elif isinstance(v, (_dt.date, _dt.datetime)):
            date += 1
        elif isinstance(v, str):
            s = clean_text(v)
            if INT_RE.match(s) or FLOAT_RE.match(_strip_money(s)):
                num += 1
            else:
                text += 1
    return {
        "fill": n / max(1, len(row)),
        "text": text / n,
        "num": num / n,
        "date": date / n,
        "uniq": len({str(v) for v in cells}) / n,
        "n": n,
    }


def _merged_lookup(merged_ranges, max_row: int, max_col: int) -> dict[tuple[int, int], tuple[int, int, int, int]]:
    """(r,c) -> (min_r, max_r, min_c, max_c)，均为 0-based。merged_ranges 为 1-based (r0,r1,c0,c1) 元组。"""
    out: dict[tuple[int, int], tuple[int, int, int, int]] = {}
    for rng in merged_ranges:
        r0, r1, c0, c1 = rng[0] - 1, rng[1] - 1, rng[2] - 1, rng[3] - 1
        if r0 >= max_row or c0 >= max_col:
            continue
        r1 = min(r1, max_row - 1)
        c1 = min(c1, max_col - 1)
        for r in range(r0, r1 + 1):
            for c in range(c0, c1 + 1):
                out[(r, c)] = (r0, r1, c0, c1)
    return out


def _column_type_stability(grid: list[list[Any]], col: int, start: int, look: int = 15) -> float:
    kinds = Counter()
    seen = 0
    for r in range(start, min(len(grid), start + look)):
        v = grid[r][col] if col < len(grid[r]) else None
        if is_blank(v):
            continue
        k, _ = classify(v)
        if k == "null":
            continue
        kinds[k] += 1
        seen += 1
    if seen == 0:
        return 0.0
    return max(kinds.values()) / seen


def detect_header_band(grid: list[list[Any]], merged_map) -> tuple[list[int], float, list[str]]:
    """返回 (表头行索引列表, 置信度, 理由)。"""
    n = len(grid)
    limit = min(n - 1, config.HEADER_SCAN_ROWS)
    if n == 0:
        return [], 0.0, ["空表"]

    profiles = [_row_profile(grid[r]) for r in range(n)]
    ncol = max((len(r) for r in grid[:limit]), default=0)
    if ncol == 0:
        return [], 0.0, ["无有效列"]

    scores: dict[int, float] = {}
    for r in range(limit):
        p = profiles[r]
        if p["n"] < 2:
            continue
        nxt = profiles[r + 1] if r + 1 < n else {"text": 0, "num": 0, "fill": 0}
        contrast = abs(p["text"] - nxt["text"]) * 0.6 + abs(p["num"] - nxt["num"]) * 0.4
        stab = 0.0
        used = 0
        for c in range(ncol):
            if is_blank(grid[r][c] if c < len(grid[r]) else None):
                continue
            used += 1
            stab += _column_type_stability(grid, c, r + 1)
        stab = stab / used if used else 0.0
        score = (2.6 * p["text"] + 2.0 * p["fill"] + 1.6 * contrast
                 + 0.7 * p["uniq"] + 2.2 * stab - 2.6 * p["num"] - 0.4 * (1 - p["uniq"]))
        scores[r] = score

    if not scores:
        return [], 0.0, ["无法识别表头"]

    best = max(scores, key=lambda k: scores[k])
    best_score = scores[best]

    # 整行单值的标题行（如"销售明细表（2024年度）"）不是表头
    band = [best]
    for up in (best - 1, best - 2):
        if up < 0 or up in band:
            continue
        p = profiles[up]
        if p["n"] == 0:
            break
        span = merged_map.get((up, 0))
        is_title = p["n"] == 1 and span is not None and (span[3] - span[2]) >= 2
        if is_title:
            break
        same_merge = False
        for c in range(ncol):
            m = merged_map.get((up, c))
            if m and m[0] <= up < m[1] and m[1] >= best:
                same_merge = True
                break
        if same_merge or (p["text"] >= 0.5 and p["num"] <= 0.35 and p["fill"] >= 0.3):
            band.insert(0, up)
        else:
            break

    # 向下延伸：二级表头的子行。父行(best)存在止于该行的横向合并，
    # 且下一行在合并所辖列上有文字子标签时，把子行纳入表头带。
    down = best + 1
    while down < n and down - best <= 2:
        p = profiles[down]
        if p["n"] == 0 or p["text"] < 0.5 or p["num"] > 0.35:
            break
        has_hmerge = False
        for c in range(ncol):
            m = merged_map.get((best, c))
            below_val = grid[down][c] if c < len(grid[down]) else None
            if m and m[2] < m[3] and m[1] == best and not is_blank(below_val):
                has_hmerge = True
                break
        if not has_hmerge:
            break
        band.append(down)
        down += 1

    reasons = [
        f"选定第 {best + 1} 行作为表头末行（得分 {best_score:.2f}）",
        f"表头带共 {len(band)} 行：第 {band[0] + 1}–{band[-1] + 1} 行",
    ]
    if best_score < 0.9:
        reasons.append("得分偏低，建议人工核对")

    conf = max(0.0, min(1.0, (best_score + 0.6) / 2.8))
    return band, round(conf, 2), reasons


def _filled_header(grid: list[list[Any]], band: list[int], merged_map, ncol: int) -> list[list[Any]]:
    """把表头带按合并区填充，返回 (len(band) x ncol) 矩阵。"""
    out = [[None] * ncol for _ in band]
    for i, r in enumerate(band):
        for c in range(ncol):
            v = grid[r][c] if c < len(grid[r]) else None
            if is_blank(v):
                m = merged_map.get((r, c))
                if m:
                    r0, _, c0, _ = m
                    v = grid[r0][c0] if (r0 < len(grid) and c0 < len(grid[r0])) else None
            out[i][c] = v
    return out


def _build_names(header_grid: list[list[Any]], ncol: int) -> list[tuple[str, list[str]]]:
    result = []
    for c in range(ncol):
        parts: list[str] = []
        for row in header_grid:
            v = row[c]
            if is_blank(v):
                continue
            s = clean_text(str(v))
            if not s:
                continue
            if parts and parts[-1] == s:
                continue
            parts.append(s)
        name = "_".join(parts) if parts else f"col_{c + 1}"
        result.append((name, parts))
    # 去重
    seen: dict[str, int] = {}
    final = []
    for name, parts in result:
        if name in seen:
            seen[name] += 1
            final.append((f"{name}_{seen[name]}", parts))
        else:
            seen[name] = 0
            final.append((name, parts))
    return final


# ---------------------------------------------------------------- 主流程


def scan_workbook(path: str | Path, max_rows: int | None = None,
                  overrides: dict[str, dict] | None = None,
                  csv_sep: str | None = None) -> WorkbookScan:
    path = Path(path)
    scan = WorkbookScan(path=str(path), file_name=path.name)
    suf = path.suffix.lower()
    if suf == ".xls":
        scan.errors.append("不支持旧版 .xls，请先另存为 .xlsx 后再导入。")
        return scan
    if suf in (".csv", ".tsv", ".txt"):
        return _scan_csv(path, max_rows, sep=csv_sep,
                         override=(overrides or {}).get("csv"))
    try:
        # read_only 流式读值，避免全量 Cell 对象占用内存；结构信息另从 XML 轻量读取
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    except Exception as exc:  # noqa: BLE001
        msg = str(exc)
        if "encrypt" in msg.lower() or "password" in msg.lower():
            scan.errors.append("文件已加密，请先解除密码保护。")
        else:
            scan.errors.append(f"打开失败：{msg}")
        return scan

    limit = max_rows or config.MAX_SCAN_ROWS
    overrides = overrides or {}
    struct = _read_struct(path)
    for ws in wb.worksheets:
        try:
            grid = [list(row) for row in ws.iter_rows(min_row=1, max_row=limit,
                                                      max_col=min(ws.max_column or 120, 120), values_only=True)]
            table = _scan_sheet(ws.title, grid, struct.get(ws.title), overrides.get(ws.title))
        except Exception as exc:  # noqa: BLE001
            scan.errors.append(f"工作表「{ws.title}」解析失败：{exc}")
            continue
        if table is not None:
            scan.sheets.append(table)
    wb.close()
    return scan


def _read_struct(path: Path) -> dict:
    """轻量读取合并单元格/隐藏行列（不加载 Cell 对象）。"""
    import zipfile
    import xml.etree.ElementTree as ET
    from openpyxl.utils import range_boundaries
    NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    RNS = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
    out: dict = {}
    try:
        z = zipfile.ZipFile(path)
        wbroot = ET.fromstring(z.read("xl/workbook.xml"))
        relroot = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rels = {r.get("Id"): r.get("Target") for r in relroot}
        sheets_el = wbroot.find(NS + "sheets")
        if sheets_el is None:
            z.close()
            return {}
        for sh in sheets_el:
            name = sh.get("name")
            target = rels.get(sh.get(RNS + "id"), "")
            if not target:
                continue
            if target.startswith("/"):
                target = target.lstrip("/")
            elif not target.startswith("xl/"):
                target = "xl/" + target
            try:
                sroot = ET.fromstring(z.read(target))
            except KeyError:
                continue
            merged = []
            mc = sroot.find(NS + "mergeCells")
            if mc is not None:
                for m in mc:
                    ref = m.get("ref")
                    if ref:
                        c0, r0, c1, r1 = range_boundaries(ref)
                        merged.append((r0, r1, c0, c1))
            hidden_rows, hidden_cols = set(), set()
            for row in sroot.iter(NS + "row"):
                if row.get("hidden") == "1":
                    try:
                        hidden_rows.add(int(row.get("r")))
                    except (TypeError, ValueError):
                        pass
            cols = sroot.find(NS + "cols")
            if cols is not None:
                for col in cols:
                    if col.get("hidden") == "1":
                        try:
                            hidden_cols.update(range(int(col.get("min")), int(col.get("max")) + 1))
                        except (TypeError, ValueError):
                            pass
            out[name] = {"merged": merged, "hidden_rows": hidden_rows, "hidden_cols": hidden_cols}
        z.close()
    except Exception:  # noqa: BLE001
        return {}
    return out


# ---------------------------------------------------------------- CSV

_CANDIDATE_SEPS = ((",", "逗号 ,"), ("\t", "制表符 Tab"), (";", "分号 ;"), ("|", "竖线 |"))


def _score_delims(text: str, max_rows: int = 60) -> list[dict]:
    """按“解析后列数一致性”给候选分隔符打分（列数稳定且 >1 者胜出）。

    比仅看前 8KB 的 csv.Sniffer 更适合大字段文件：采样更大、规则可解释，
    结果直接用于界面上“自动推荐”的依据。
    """
    import csv as _csv
    import io
    from collections import Counter
    out: list[dict] = []
    for d, name in _CANDIDATE_SEPS:
        ncols: list[int] = []
        try:
            for i, row in enumerate(_csv.reader(io.StringIO(text, newline=""), delimiter=d)):
                ncols.append(len(row))
                if i + 1 >= max_rows:
                    break
        except Exception:  # noqa: BLE001
            pass
        if not ncols:
            out.append({"sep": d, "name": name, "ncols": 0, "consistency": 0.0})
            continue
        (mode, freq), = Counter(ncols).most_common(1)
        out.append({"sep": d, "name": name, "ncols": mode,
                    "consistency": round(freq / len(ncols), 3)})
    out.sort(key=lambda x: (x["consistency"] >= 0.6, x["ncols"] >= 2, x["ncols"],
                            x["consistency"]), reverse=True)
    return out


def _recommend_delim(cands: list[dict]) -> str:
    """取打分第一名；无有效候选（全 0 列）时退回逗号。"""
    if cands and cands[0]["ncols"] >= 2:
        return cands[0]["sep"]
    return ","


def _detect_encoding(data: bytes) -> str:
    """采样解码探测。

    采样可能在多字节字符中间被截断，导致整段 utf-8/gbk 解码误判——
    探测时对尾部回退 0~4 字节重试，utf-8 优先；latin-1 只作最终兜底
    （永不失败，不能参与逐轮尝试，否则会短路截断修复）。
    """
    for trim in range(5):
        chunk = data[: len(data) - trim] if trim else data
        for e in ("utf-8-sig", "utf-8", "gbk"):
            try:
                chunk.decode(e)
                return e
            except UnicodeDecodeError:
                continue
    return "latin-1"


def sniff_csv(data: bytes) -> dict:
    """CSV 分隔符嗅探（供上传前确认）：编码 + 候选打分 + 推荐 + 预览。

    只采样前 256KB，不落盘、不进内存库。
    """
    import csv as _csv
    import io
    sample = data[:262144]
    enc = _detect_encoding(sample)
    text = sample.decode(enc, errors="replace")
    cands = _score_delims(text)
    rec = _recommend_delim(cands)
    header: list[str] = []
    preview: list[list[str]] = []
    try:
        for i, row in enumerate(_csv.reader(io.StringIO(text, newline=""), delimiter=rec)):
            cells = [(c or "").strip()[:60] for c in row]
            if i == 0:
                header = cells
            elif any(cells):
                preview.append(cells[:8])
            if len(preview) >= 3:
                break
    except Exception:  # noqa: BLE001
        pass
    return {"encoding": enc, "recommended": rec, "candidates": cands,
            "header": header, "preview": preview}


def _scan_csv(path: Path, max_rows: int | None = None, sep: str | None = None,
              override: dict | None = None) -> WorkbookScan:
    import csv as _csv
    scan = WorkbookScan(path=str(path), file_name=path.name)
    override = override or {}
    if override.get("enabled") is False:
        return scan  # 用户在界面上停用了该表
    limit = max_rows or config.MAX_SCAN_ROWS
    _csv.field_size_limit(min(2**31 - 1, 10**9))  # 长问答/日志大字段
    # 采样扩大到 256KB：大字段文件前几行极长，小采样容易误判
    with open(path, "rb") as fb:
        sample = fb.read(262144)
    enc = _detect_encoding(sample)
    if sep:
        delim = sep
    else:
        cands = _score_delims(sample.decode(enc, errors="replace"))
        delim = _recommend_delim(cands)

    header: list[str] | None = None
    body: list[list[str]] = []
    total_chars = 0
    CHAR_CAP = config.CSV_CHAR_CAP
    with open(path, "r", encoding=enc, errors="replace", newline="") as f:
        reader = _csv.reader(f, delimiter=delim)
        for i, row in enumerate(reader):
            if i == 0:
                header = row
                continue
            if not any((c or "").strip() for c in row):
                continue
            body.append(row)
            total_chars += sum(len(c or "") for c in row)
            if len(body) >= limit:
                scan.errors.append(f"已达行数上限 {limit}，仅载入前 {len(body)} 行。")
                break
            if total_chars > CHAR_CAP:
                scan.errors.append(
                    f"已达内存保护上限（{CHAR_CAP // 1000000}M 字符，config.CSV_CHAR_CAP 可调），"
                    f"仅载入前 {len(body)} 行；如需完整载入请调大上限或拆分文件。")
                break
    if not header or not body:
        scan.errors.append("CSV 行数不足（需表头+数据）。")
        return scan
    header = [(h or "").strip() or f"col_{i+1}" for i, h in enumerate(header)]
    ncol = len(header)
    rename = override.get("rename") or {}
    dt_ov = override.get("dtypes") or {}
    cols = []
    for i, name in enumerate(header):
        name = (rename.get(name) or name).strip() or name
        vals = [(r[i] if i < len(r) else "") for r in body]
        non_null = sum(1 for v in vals if (v or "").strip())
        col = Column(index=i, ref=openpyxl.utils.get_column_letter(i + 1), name=name,
                     dtype="VARCHAR", non_null=non_null,
                     samples=[v[:50] for v in vals[:5] if v], distinct_count=len(set(vals)))
        if name in dt_ov:
            col.dtype = dt_ov[name]  # 用户指定的类型，与 xlsx 路径行为一致
        cols.append(col)
    st = SheetTable(sheet="csv", role="table", header_rows=[0],
                    data_start=1, data_end=len(body), confidence=0.99,
                    reasons=["CSV 首行作为表头"], columns=cols,
                    rows=[[_convert(r[i] if i < len(r) else None, cols[i].dtype, cols[i])
                           for i in range(ncol)] for r in body],
                    n_rows=len(body), n_cols=ncol)
    body.clear()  # rows 已构建，释放原行数据，消掉双份内存峰值
    scan.sheets.append(st)
    return scan


def _scan_sheet(title: str, grid: list[list[Any]], struct: dict | None,
                override: dict | None = None) -> SheetTable | None:
    if override and override.get("enabled") is False:
        return None
    struct = struct or {}
    max_col = min(120, max((len(r) for r in grid), default=0))
    max_row = len(grid)
    if max_col < 1 or max_row < 2:
        return None

    while grid and all(is_blank(v) for v in grid[-1]):
        grid.pop()
    if len(grid) < 2:
        return None
    while grid and all(is_blank(v) for v in grid[0]):
        grid.pop(0)
    if len(grid) < 2:
        return None

    merged_map = _merged_lookup(struct.get("merged", []), len(grid), max_col)
    hr = struct.get("hidden_rows", set())
    hidden_rows = {r - 1 for r in hr}
    hidden_cols = {c - 1 for c in struct.get("hidden_cols", set())}

    band, conf, reasons = detect_header_band(grid, merged_map)
    if override and override.get("header_rows"):
        band = [r for r in override["header_rows"] if 0 <= r < len(grid)]
        if band:
            conf = 0.99
            reasons = [f"用户指定表头行：第 {band[0] + 1}–{band[-1] + 1} 行"]
    table = SheetTable(sheet=title, header_rows=band, confidence=conf, reasons=reasons)
    if not band:
        table.role = "unknown"
        table.warnings.append("未能识别表头，未注册为数据表。")
        return table

    ncol = max_col
    header_grid = _filled_header(grid, band, merged_map, ncol)
    names = _build_names(header_grid, ncol)

    # 只保留有名字且有数据的列
    keep_cols = [c for c in range(ncol) if any(not is_blank(header_grid[i][c]) for i in range(len(band)))]
    if not keep_cols:
        table.role = "unknown"
        table.warnings.append("表头为空。")
        return table

    data_start = band[-1] + 1
    data_end = len(grid) - 1
    if override:
        if override.get("data_start") is not None:
            data_start = max(band[-1] + 1, int(override["data_start"]))

    # 尾部合计行与说明行
    footer_rows: list[int] = []
    for r in range(data_start, len(grid)):
        row = grid[r]
        if all(is_blank(v) for v in row):
            continue
        first = next((clean_text(str(v)) for v in row if not is_blank(v)), "")
        num_cells = sum(1 for v in row if isinstance(v, (int, float)) and not isinstance(v, bool))
        if FOOTER_RE.match(first) and num_cells >= 1:
            footer_rows.append(r)
    excluded = set(footer_rows) | hidden_rows

    # 数据区实际范围（去掉尾部空行与页面脚注）
    real_end = data_end
    while real_end > data_start:
        row = grid[real_end]
        nn = [v for v in row if not is_blank(v)]
        if len(nn) <= 1 and real_end not in footer_rows:
            real_end -= 1
        else:
            break
    while real_end > data_start and all(is_blank(v) for v in grid[real_end]):
        real_end -= 1

    if override and override.get("data_end") is not None:
        real_end = min(len(grid) - 1, max(data_start, int(override["data_end"])))

    table.data_start = data_start
    table.data_end = real_end
    table.footer_rows = footer_rows
    table.excluded_rows = sorted(excluded)

    # 列画像（read_only 流式下不再逐格取 number_format；日期由值类型判定）
    fmt_by_col: dict[int, str] = {}

    body_rows: list[list[Any]] = []
    for r in range(data_start, real_end + 1):
        if r in excluded:
            continue
        body_rows.append(grid[r])

    # 空行整行丢弃
    body_rows = [r for r in body_rows if any(not is_blank(v) for v in r)]
    table.n_rows = len(body_rows)
    table.n_cols = len(keep_cols)

    rename = (override or {}).get("rename") or {}
    dt_ov = (override or {}).get("dtypes") or {}
    columns: list[Column] = []
    for c in keep_cols:
        name, parts = names[c]
        name = (rename.get(name) or name).strip() or name
        raw_vals = [row[c] if c < len(row) else None for row in body_rows]
        col = _profile_column(c, name, parts, raw_vals, fmt_by_col.get(c))
        if name in dt_ov:
            col.dtype = dt_ov[name]
        columns.append(col)

    # 统一转换每行
    conv_rows: list[list[Any]] = []
    for row in body_rows:
        conv_rows.append([_convert(row[c] if c < len(row) else None, columns[i].dtype,
                                   columns[i], columns[i].fmt)
                          for i, c in enumerate(keep_cols)])

    table.columns = columns
    table.rows = conv_rows

    if conf < 0.45:
        table.warnings.append("表头识别置信度低，请核对列名是否正确。")
    hidden_used = hidden_cols & set(keep_cols)
    if hidden_used:
        table.warnings.append(f"有 {len(hidden_used)} 个隐藏列参与了解析。")
    dup_blocks = _detect_stacked(grid, data_start, real_end)
    if dup_blocks:
        table.warnings.append("检测到表内有空行分隔的多段数据，可能堆叠了多张表，建议拆分。")
    return table


def _detect_stacked(grid: list[list[Any]], start: int, end: int) -> bool:
    gap = 0
    for r in range(start, end + 1):
        if all(is_blank(v) for v in grid[r]):
            gap += 1
        else:
            if gap >= 2 and r - start > 4:
                return True
            gap = 0
    return False


def _profile_column(index: int, name: str, parts: list[str], raw_vals: list[Any], fmt: str | None) -> Column:
    n = len(raw_vals)
    step = max(1, n // config.TYPE_SAMPLE_ROWS) if n else 1
    sample_idx = list(range(0, n, step))[: config.TYPE_SAMPLE_ROWS]
    tail_start = max(0, n - config.TYPE_SAMPLE_ROWS // 2)
    sample_idx += [i for i in range(tail_start, n) if i not in sample_idx]
    samples_raw = [raw_vals[i] for i in sample_idx] if sample_idx else []

    kinds = Counter()
    converted: list[Any] = []
    for v in samples_raw:
        k, cv = classify(v, fmt)
        kinds[k] += 1
        if k != "null":
            converted.append(cv)

    total = max(1, len(samples_raw))
    null_ratio = kinds["null"] / total
    text_ratio = kinds["text"] / total
    num_ratio = (kinds["int"] + kinds["float"]) / total
    date_ratio = kinds["date"] / total

    dtype = "VARCHAR"
    warning = None
    low = name.lower()

    if null_ratio >= 0.999:
        dtype = "VARCHAR"
    elif date_ratio >= 0.75:
        has_time = any(isinstance(v, _dt.datetime) for v in converted)
        dtype = "TIMESTAMP" if has_time else "DATE"
    elif text_ratio >= 0.25 and num_ratio > 0.1:
        dtype = "VARCHAR"
        warning = f"混合类型（文本 {text_ratio:.0%}／数值 {num_ratio:.0%}），建议按文本读取"
    elif num_ratio >= 0.6:
        ints = kinds["int"]
        floats = kinds["float"]
        if floats == 0 and ints > 0:
            dtype = "BIGINT"
        elif any(h in low for h in MONEY_HINTS) or any(h in low for h in RATIO_HINTS):
            dtype = "DECIMAL(18,4)"
        else:
            dtype = "DOUBLE"
        if text_ratio > 0:
            warning = f"有 {text_ratio:.0%} 的非数值单元格，转数值时会置为空值"
    else:
        dtype = "VARCHAR"
    suggested = dtype

    unit = None
    if suggested.startswith("DECIMAL") or suggested == "DOUBLE":
        if any(h in low for h in RATIO_HINTS):
            unit = "%"
        elif any(h in low for h in MONEY_HINTS):
            unit = "元"

    # 值统计：按原文统计（保留"暂无"等占位文本，便于画像与纠错）
    non_null = 0
    counter: Counter = Counter()
    sample_out: list[Any] = []
    for v in raw_vals:
        tv = _raw_text(v)
        if tv is None:
            continue
        non_null += 1
        counter[tv] += 1
        if len(sample_out) < 5:
            sample_out.append(tv)

    top = [k for k, _ in counter.most_common(20)] if 0 < len(counter) <= 200 else []

    return Column(
        index=index, ref=openpyxl.utils.get_column_letter(index + 1), name=name,
        dtype="VARCHAR", suggested_dtype=suggested, fmt=fmt,
        raw_parts=parts, unit=unit, non_null=non_null,
        distinct_count=len(counter), top_values=top, samples=sample_out, warning=warning,
    )


def _raw_text(value: Any) -> str | None:
    """保留原文的字符串表示：不做空值占位符映射，"暂无"/"-"/编码都原样保留。"""
    if value is None:
        return None
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, _dt.datetime):
        return value.isoformat(sep=" ")
    if isinstance(value, _dt.date):
        return value.isoformat()
    if isinstance(value, _dt.time):
        return value.strftime("%H:%M:%S")
    if isinstance(value, float):
        return str(int(value)) if value.is_integer() else repr(value)
    if isinstance(value, int):
        return str(value)
    s = str(value).strip()
    return s or None


def _convert(value: Any, dtype: str, col: Column, fmt: str | None = None) -> Any:
    if value is None:
        return None
    if dtype == "VARCHAR":
        return _raw_text(value)
    k, cv = classify(value, fmt)
    if k == "null":
        return None
    try:
        if dtype == "BIGINT":
            return int(cv) if not isinstance(cv, str) else int(float(cv))
        if dtype == "DOUBLE":
            return float(cv)
        if dtype.startswith("DECIMAL"):
            return float(cv)
        if dtype == "DATE":
            if isinstance(cv, _dt.datetime):
                return cv.date()
            if isinstance(cv, _dt.date):
                return cv
            return None
        if dtype == "TIMESTAMP":
            if isinstance(cv, _dt.datetime):
                return cv
            if isinstance(cv, _dt.date):
                return _dt.datetime(cv.year, cv.month, cv.day)
            return None
        return str(cv) if not isinstance(cv, (_dt.date, _dt.datetime)) else cv.isoformat()
    except (TypeError, ValueError):
        return None
