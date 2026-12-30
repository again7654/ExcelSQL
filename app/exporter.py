"""输出层：结果写回 Excel。

三种落盘方式，安全等级递增：
  A 新建工作簿（默认）
  B 复制原工作簿 → 追加新 sheet（原文件不动，副本保留全部原有内容）
  C 覆盖指定 sheet（仅保留接口，界面默认不提供）
"""
from __future__ import annotations

import datetime as _dt
import shutil
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HEADER_FILL = PatternFill("solid", fgColor="E8F1F7")
HEADER_FONT = Font(bold=True, color="0F3D59")
THIN = Side(style="thin", color="D6DCE3")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def _width_of(v: Any) -> int:
    s = "" if v is None else str(v)
    return sum(2 if ord(ch) > 127 else 1 for ch in s)


def _write_sheet(ws, columns: list[str], rows: list[list[Any]], freeze: bool = True) -> None:
    ws.append(list(columns))
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=False)
        cell.border = BORDER

    for row in rows:
        ws.append([_clean_cell(v) for v in row])

    ncol = len(columns)
    for c in range(1, ncol + 1):
        sample = [columns[c - 1]] + [r[c - 1] for r in rows[:200] if c - 1 < len(r)]
        width = min(48, max(9, max((_width_of(x) for x in sample), default=9) + 2))
        ws.column_dimensions[get_column_letter(c)].width = width

    # 数字格式
    for c in range(1, ncol + 1):
        col_vals = [r[c - 1] for r in rows[:50] if c - 1 < len(r) and isinstance(r[c - 1], (int, float))]
        if not col_vals:
            continue
        is_int = all(isinstance(v, int) for v in col_vals)
        fmt = "#,##0" if is_int else "#,##0.00##"
        for r in range(2, min(len(rows), 5000) + 2):
            ws.cell(row=r, column=c).number_format = fmt

    for r in range(2, min(len(rows), 5000) + 2):
        for c in range(1, ncol + 1):
            cell = ws.cell(row=r, column=c)
            if isinstance(cell.value, _dt.datetime):
                cell.number_format = "yyyy-mm-dd hh:mm:ss"
            elif isinstance(cell.value, _dt.date):
                cell.number_format = "yyyy-mm-dd"

    if freeze:
        ws.freeze_panes = "A2"
    if rows:
        ws.auto_filter.ref = f"A1:{get_column_letter(max(1, ncol))}{len(rows) + 1}"


def _clean_cell(v: Any) -> Any:
    if isinstance(v, str) and len(v) > 32000:
        return v[:32000]
    return v


def _meta_sheet_name(wb) -> str:
    base = "查询说明"
    name = base
    i = 2
    while name in wb.sheetnames:
        name = f"{base}{i}"
        i += 1
    return name


def _write_meta(ws, sql: str, note: str, n_rows: int, source: str | None) -> None:
    ws["A1"] = "查询说明"
    ws["A1"].font = Font(bold=True, size=12)
    ws["A3"] = "生成时间"
    ws["B3"] = _dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ws["A4"] = "结果行数"
    ws["B4"] = n_rows
    if source:
        ws["A5"] = "数据来源"
        ws["B5"] = source
    ws["A7"] = "口径说明"
    ws["B7"] = note or ""
    ws["A9"] = "SQL"
    ws["A10"] = sql
    ws["A10"].alignment = Alignment(wrap_text=True, vertical="top")
    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 90
    ws.merge_cells("B10:H20")
    for r in range(7, 21):
        ws.row_dimensions[r].height = 16


def export_new(path: str | Path, columns: list[str], rows: list[list[Any]],
               sheet_name: str = "查询结果", sql: str = "", note: str = "",
               source: str | None = None) -> Path:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet_name[:31] or "查询结果"
    _write_sheet(ws, columns, rows)
    if sql:
        _write_meta(wb.create_sheet(_meta_sheet_name(wb)), sql, note, len(rows), source)
    wb.save(path)
    return path


def export_append(src_path: str | Path, dst_path: str | Path, columns: list[str],
                  rows: list[list[Any]], sheet_name: str = "查询结果",
                  sql: str = "", note: str = "", source: str | None = None) -> Path:
    """复制原工作簿到新路径，再追加新 sheet。原文件保持只读。"""
    src = Path(src_path)
    dst = Path(dst_path)
    if dst.resolve() == src.resolve():
        raise ValueError("为避免覆盖原文件，导出路径必须与原文件不同。")
    dst.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(src, dst)

    wb = openpyxl.load_workbook(dst)
    name = sheet_name[:31] or "查询结果"
    base = name
    i = 2
    while name in wb.sheetnames:
        suffix = f"_{i}"
        name = base[: 31 - len(suffix)] + suffix
        i += 1
    ws = wb.create_sheet(name)
    _write_sheet(ws, columns, rows)
    if sql:
        _write_meta(wb.create_sheet(_meta_sheet_name(wb)), sql, note, len(rows), source)
    wb.save(dst)
    return dst


def export_csv(path: str | Path, columns: list[str], rows: list[list[Any]]) -> Path:
    """CSV 导出，UTF-8 BOM 以便 Excel 直接打开中文不乱码。"""
    import csv
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(columns)
        for r in rows:
            w.writerow(["" if v is None else v for v in r])
    return path


def suggest_name(source: str | None, ext: str = ".xlsx") -> str:
    stamp = _dt.datetime.now().strftime("%Y%m%d_%H%M%S_%f")[:-3]
    stem = Path(source).stem if source else "查询结果"
    stem = stem.split("_", 1)[-1][:30] if stem.startswith(tuple("0123456789abcdef")) and "_" in stem else stem[:30]
    return f"{stem}_查询结果_{stamp}{ext}"
