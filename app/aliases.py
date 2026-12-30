"""表/列的 ASCII 别名生成。

中文表名、列名在 SQL 里必须加双引号且输入繁琐。这里自动生成短别名：
  表：t1、t2 …（短，UI 有对照）
  列：业务词典映射成 snake_case（region、h1_amount …），未命中兜底 c1、c2
别名以 DuckDB VIEW 形式注册，与原表同时可用。
"""
from __future__ import annotations

import re
import sys
from pathlib import Path

_VENDOR = Path(__file__).resolve().parent.parent / "vendor"
if _VENDOR.is_dir() and str(_VENDOR) not in sys.path:
    sys.path.insert(0, str(_VENDOR))
try:
    from pypinyin import lazy_pinyin, Style
    _HAS_PINYIN = True
except Exception:  # noqa: BLE001
    _HAS_PINYIN = False


def sheet_slug(sheet_name: str, idx: int) -> str:
    s = re.sub(r"[^A-Za-z0-9]+", "_", sheet_name).strip("_").lower()
    return s or f"sheet{idx + 1}"


def pinyin_column_alias(name: str, used: set[str], fallback_idx: int) -> str:
    """列别名：拼音首字母前缀（分段用 _ 连接）；无拼音库时回退 lN；同表冲突追加数字。"""
    if not _HAS_PINYIN:
        base = f"l{fallback_idx}"
    else:
        parts: list[str] = []
        for seg in re.split(r"[_\-\s/（）()]+", name.strip()):
            if not seg:
                continue
            if re.fullmatch(r"[A-Za-z0-9]+", seg):
                parts.append(seg.lower())
                continue
            ini = "".join(lazy_pinyin(seg, style=Style.FIRST_LETTER))
            ini = re.sub(r"[^a-z0-9]", "", ini.lower())
            if ini:
                parts.append(ini)
        base = "_".join(parts) or f"l{fallback_idx}"
    out = base
    i = 2
    while out in used:
        out = f"{base}{i}"
        i += 1
    used.add(out)
    return out

# 常见业务词 → 英文。长键优先匹配。
DICT: dict[str, str] = {
    # 维度
    "区域": "region", "地区": "region", "大区": "region", "省份": "province", "城市": "city",
    "门店": "store", "部门": "dept", "科室": "dept", "产品": "product", "商品": "goods",
    "型号": "model", "类别": "category", "分类": "category", "品类": "category",
    "名称": "name", "姓名": "name", "客户": "customer", "供应商": "supplier",
    "员工": "employee", "负责人": "owner", "经理": "manager", "渠道": "channel",
    "品牌": "brand", "项目": "project", "门店名称": "store_name",
    # 时间
    "日期": "date", "时间": "time", "年份": "year", "年度": "annual", "月份": "month",
    "季度": "quarter", "周": "week", "上半年": "h1", "下半年": "h2",
    "签约": "sign", "下单": "order", "发货": "ship", "回款": "payment", "开票": "invoice",
    "入职": "hire", "离职": "leave", "创建": "create", "更新": "update",
    # 指标
    "金额": "amount", "数量": "qty", "台数": "qty", "单价": "price", "总价": "total_price",
    "销售额": "sales", "营收": "revenue", "收入": "income", "成本": "cost",
    "利润": "profit", "毛利": "gross_profit", "毛利率": "margin_rate", "净利率": "net_rate",
    "目标": "target", "达成率": "achieve_rate", "完成率": "complete_rate",
    "增长率": "growth", "同比": "yoy", "环比": "mom", "占比": "ratio", "比例": "ratio",
    "折扣": "discount", "税率": "tax_rate", "税额": "tax", "余额": "balance",
    "库存": "stock", "工资": "salary", "薪资": "salary", "费用": "expense",
    # 其他
    "编号": "id", "序号": "no", "备注": "remark", "说明": "note", "状态": "status",
    "类型": "type", "规格": "spec", "单位": "unit", "合计": "total", "小计": "subtotal",
    "地址": "address", "电话": "phone", "邮箱": "email", "性别": "gender", "年龄": "age",
}

_SORTED_KEYS = sorted(DICT.keys(), key=len, reverse=True)
_CAMEL_RE = re.compile(r"(?<=[a-z0-9])(?=[A-Z])")


def _ascii_name(name: str) -> str:
    s = _CAMEL_RE.sub("_", name.strip())
    s = re.sub(r"[^A-Za-z0-9]+", "_", s)
    s = re.sub(r"_+", "_", s).strip("_").lower()
    return s


def _translate_segment(seg: str) -> str:
    if seg in DICT:
        return DICT[seg]
    # 段内扫描：长键优先，替换为英文，剩余中文丢弃
    work = seg
    hits: list[str] = []
    for key in _SORTED_KEYS:
        if key in work:
            hits.append(DICT[key])
            work = work.replace(key, " ")
    if hits:
        # 保持原词序：按在原串中出现位置排序
        ordered = sorted(
            ((seg.find(k), DICT[k]) for k in DICT if k in seg and DICT[k] in hits),
            key=lambda x: x[0],
        )
        seen = set()
        parts = []
        for _, en in ordered:
            if en not in seen:
                seen.add(en)
                parts.append(en)
        return "_".join(parts)
    return ""


def column_alias(name: str, used: set[str]) -> str:
    raw = name.strip()
    if re.fullmatch(r"[A-Za-z0-9_ ]+", raw):
        base = _ascii_name(raw) or "col"
    else:
        segs = re.split(r"[_\-\s/（）()]+", raw)
        parts: list[str] = []
        for seg in segs:
            if not seg:
                continue
            if re.fullmatch(r"[A-Za-z0-9]+", seg):
                parts.append(seg.lower())
                continue
            t = _translate_segment(seg)
            if t:
                parts.append(t)
        base = "_".join(parts)
    if not base:
        base = "col"
    out = base
    i = 2
    while out in used:
        out = f"{base}_{i}"
        i += 1
    used.add(out)
    return out


def table_alias(registry: dict) -> str:
    used = set(registry.keys())
    for meta in registry.values():
        if meta.get("alias"):
            used.add(meta["alias"])
    i = 1
    while f"t{i}" in used:
        i += 1
    return f"t{i}"
