"""生成一个"脏"样本工作簿，用来验证解析层。

刻意埋的坑：
1. 第 1 行是整行合并的大标题（不该被当成表头）
2. 第 3–4 行是二级合并表头（"上半年"跨两列）
3. 金额混杂：部分为数字 + 千分位格式，部分为带 ￥ 的文本
4. 数量列用 "-" 表示空
5. 毛利率写成 "12.5%" 文本
6. 末行是"合计"行（必须剔除，否则聚合翻倍）
7. 第二个 sheet 是规整小表（用于 JOIN 验证）
8. 第三个 sheet 是说明文字（不该被注册为数据表）
"""
from __future__ import annotations

import datetime as dt
import random
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

random.seed(20241222)

HERE = Path(__file__).resolve().parent
OUT = HERE / "销售数据示例.xlsx"

REGIONS = ["华东", "华南", "华北", "西南", "西北"]
PRODUCTS = ["A型机", "B型机", "C型机", "D型机"]

HEAD_FILL = PatternFill("solid", fgColor="DCE6F1")
THIN = Side(style="thin", color="B7C4D1")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def build() -> Path:
    wb = Workbook()

    # ---------------- sheet 1：脏表 ----------------
    ws = wb.active
    ws.title = "销售明细"

    ws["A1"] = "某公司 2024 年度销售明细表"
    ws.merge_cells("A1:H1")
    ws["A1"].font = Font(bold=True, size=14)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    # 二级表头
    ws["A3"] = "区域"
    ws["B3"] = "产品"
    ws["C3"] = "上半年"
    ws["E3"] = "下半年"
    ws["G3"] = "签约日期"
    ws["H3"] = "毛利率"
    ws.merge_cells("A3:A4")
    ws.merge_cells("B3:B4")
    ws.merge_cells("C3:D3")
    ws.merge_cells("E3:F3")
    ws.merge_cells("G3:G4")
    ws.merge_cells("H3:H4")
    ws["C4"] = "数量"
    ws["D4"] = "金额"
    ws["E4"] = "数量"
    ws["F4"] = "金额"

    for row in ws.iter_rows(min_row=3, max_row=4, max_col=8):
        for cell in row:
            cell.fill = HEAD_FILL
            cell.font = Font(bold=True)
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = BORDER

    r = 5
    total_q1 = total_a1 = total_q2 = total_a2 = 0
    for region in REGIONS:
        for product in PRODUCTS:
            q1 = random.randint(80, 900)
            q2 = random.randint(80, 900)
            a1 = round(q1 * random.uniform(85, 130), 2)
            a2 = round(q2 * random.uniform(85, 130), 2)
            total_q1 += q1
            total_q2 += q2
            total_a1 += a1
            total_a2 += a2

            ws.cell(r, 1, region).border = BORDER
            ws.cell(r, 2, product).border = BORDER
            # 数量：一半写数字，一半用 "-" 表示空
            if random.random() < 0.15:
                ws.cell(r, 3, "-")
            else:
                ws.cell(r, 3, q1)
            # 金额：一半写数字（千分位格式），一半写带符号的文本
            if r % 2 == 0:
                c = ws.cell(r, 4, a1)
                c.number_format = '#,##0.00'
            else:
                ws.cell(r, 4, f"￥{a1:,.2f}")
            if random.random() < 0.15:
                ws.cell(r, 5, "-")
            else:
                ws.cell(r, 5, q2)
            if r % 2 == 0:
                c = ws.cell(r, 6, a2)
                c.number_format = '#,##0.00'
            else:
                ws.cell(r, 6, f"￥{a2:,.2f}")
            # 签约日期：一半真日期，一半中文文本日期（验证文本日期识别）
            d = dt.date(2024, random.randint(1, 12), random.randint(1, 28))
            if r % 3 == 0:
                ws.cell(r, 7, f"{d.year}年{d.month}月{d.day}日")
            else:
                ws.cell(r, 7, d)
            ws.cell(r, 8, f"{random.uniform(8, 28):.1f}%")
            r += 1

    # 合计行
    ws.cell(r, 1, "合计").font = Font(bold=True)
    ws.cell(r, 3, total_q1)
    ws.cell(r, 4, round(total_a1, 2)).number_format = '#,##0.00'
    ws.cell(r, 5, total_q2)
    ws.cell(r, 6, round(total_a2, 2)).number_format = '#,##0.00'
    for c in range(1, 9):
        ws.cell(r, c).border = BORDER
        ws.cell(r, c).fill = PatternFill("solid", fgColor="F2F2F2")

    widths = [10, 12, 10, 16, 10, 16, 13, 10]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = "A5"

    # ---------------- sheet 2：规整小表 ----------------
    ws2 = wb.create_sheet("区域目标")
    ws2.append(["区域", "年度目标", "负责人"])
    targets = {
        "华东": (2_400_000, "张明"),
        "华南": (1_800_000, "李涛"),
        "华北": (1_500_000, "王芳"),
        "西南": (900_000, "陈立"),
        "西北": (600_000, "赵岩"),
    }
    for region, (amt, owner) in targets.items():
        ws2.append([region, amt, owner])
    ws2["B1"].font = Font(bold=True)
    ws2.column_dimensions["A"].width = 12
    ws2.column_dimensions["B"].width = 14
    ws2.column_dimensions["C"].width = 10

    # ---------------- sheet 3：说明页 ----------------
    ws3 = wb.create_sheet("使用说明")
    notes = [
        ["数据口径说明"],
        ["1. 金额单位为人民币元，含税。"],
        ["2. 数量为整机台数，不含配件。"],
        ["3. 毛利率按加权平均计算。"],
        ["4. 本表用于内部经营分析，请勿外发。"],
    ]
    for line in notes:
        ws3.append(line)
    ws3["A1"].font = Font(bold=True, size=12)
    ws3.column_dimensions["A"].width = 46

    wb.save(OUT)
    return OUT


if __name__ == "__main__":
    p = build()
    print(f"已生成：{p}")
