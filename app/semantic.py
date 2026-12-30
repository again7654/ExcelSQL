"""语义层：自然语言 → 查询计划 → SQL，含澄清、纠错与值模糊匹配。

约束
----
- 只发送结构画像（列名、类型、枚举值、样例），不发送整表数据。
- 模型输出必须是 JSON，且 SQL 还要再过一遍 engine.validate_sql。
- 模型不可用时整体降级为"手写 SQL 模式"，不影响核心功能。
"""
from __future__ import annotations

import datetime as _dt
import json
import re
from typing import Any

import httpx
from rapidfuzz import fuzz, process

from . import config

SYSTEM_PROMPT = """你是 Excel 数据查询助手，把中文业务问题翻译成一条 DuckDB SQL。

严格规则：
1. 只输出一个 JSON 对象，不要加解释文字、不要用 markdown 代码块。
2. JSON 结构：
   生成成功时：{"action":"sql","sql":"...","explain":"一句话口径说明","columns":["用到的列名"]}
   信息不足时：{"action":"clarify","questions":[{"q":"问题","options":["选项1","选项2"]}],"explain":"说明"}
3. SQL 必须是单条只读查询（SELECT / WITH 开头），禁止任何写操作、DDL、COPY、ATTACH。
4. 表名与列名一律用双引号包裹，例如 SELECT * FROM "销售明细" WHERE "区域" = '华东'。
5. 只使用画像中真实存在的表和列，不要编造。没有合适列时选择最接近的并在 explain 中说明。
6. 聚合时给出清晰的别名（中文别名用双引号），例如 SUM("金额") AS "销售额"。
7. 涉及时间过滤用 DuckDB 写法，例如 {"CURRENT_DATE"} - INTERVAL 1 MONTH。
8. 遇到以下情况必须 clarify，不要猜：
   - 同一个词在两张表都能对应，且结果会不同；
   - 用户说的筛选值在枚举值里找不到，也没有明显近似项；
   - 时间口径歧义（如"上个月"指自然月还是近 30 天）。
9. questions 最多 2 个，每个给出 2-4 个具体选项，选项要短。
10. 不要返回 LIMIT 之外的全表扫描，除非用户明确要求全部数据。"""


class LlmError(Exception):
    pass


def _endpoint() -> str:
    base = (config.LLM.get("base_url") or "").rstrip("/")
    if base.endswith("/chat/completions"):
        return base
    return base + "/chat/completions"


def chat(messages: list[dict], json_mode: bool = True, timeout: float | None = None) -> str:
    if not config.llm_enabled():
        raise LlmError("尚未配置模型接口，请在设置中填写 Base URL、API Key 与模型名。")
    payload: dict[str, Any] = {
        "model": config.LLM.get("model"),
        "messages": messages,
        "temperature": config.LLM.get("temperature", 0.0),
    }
    if json_mode:
        payload["response_format"] = {"type": "json_object"}
    headers = {
        "Authorization": f"Bearer {config.LLM.get('api_key')}",
        "Content-Type": "application/json",
    }
    try:
        with httpx.Client(timeout=timeout or config.LLM.get("timeout", 90)) as client:
            resp = client.post(_endpoint(), json=payload, headers=headers)
    except httpx.HTTPError as exc:
        raise LlmError(f"模型接口连接失败：{type(exc).__name__}") from exc

    if resp.status_code >= 400:
        detail = ""
        try:
            detail = resp.json().get("error", {}).get("message", "")
        except Exception:
            detail = resp.text[:200]
        if resp.status_code == 401:
            raise LlmError("模型接口鉴权失败，请检查 API Key。")
        raise LlmError(f"模型接口返回 {resp.status_code}：{detail}")

    data = resp.json()
    try:
        return data["choices"][0]["message"]["content"] or ""
    except (KeyError, IndexError) as exc:
        raise LlmError("模型返回结构异常。") from exc


def _extract_json(text: str) -> dict:
    t = text.strip()
    if t.startswith("```"):
        t = re.sub(r"^```[a-zA-Z]*\s*", "", t)
        t = re.sub(r"```\s*$", "", t).strip()
    try:
        return json.loads(t)
    except json.JSONDecodeError:
        pass
    start = t.find("{")
    end = t.rfind("}")
    if start >= 0 and end > start:
        try:
            return json.loads(t[start:end + 1])
        except json.JSONDecodeError:
            pass
    raise LlmError("模型返回的内容不是合法 JSON。")


def _context(profile: str, today: str) -> str:
    return (
        f"今天是 {today}。\n"
        f"可用数据结构如下（表名后的括号是行数）：\n{profile}"
    )


def plan(question: str, profile: str, history: list[dict] | None = None) -> dict:
    """返回 {"action":"sql"|"clarify", ...}。"""
    today = _dt.date.today().isoformat()
    messages = [{"role": "system", "content": SYSTEM_PROMPT}]
    for h in (history or [])[-4:]:
        role = h.get("role")
        if role in ("user", "assistant") and h.get("content"):
            messages.append({"role": role, "content": str(h["content"])[:2000]})
    messages.append({
        "role": "user",
        "content": f"{_context(profile, today)}\n\n用户问题：{question}",
    })
    raw = chat(messages)
    data = _extract_json(raw)
    action = data.get("action")
    if action not in ("sql", "clarify"):
        # 容错：只要有 sql 字段就按 sql 处理
        if data.get("sql"):
            data["action"] = "sql"
        else:
            raise LlmError("模型未给出可执行的查询或澄清。")
    return data


def repair(question: str, profile: str, sql: str, error: str) -> dict:
    today = _dt.date.today().isoformat()
    messages = [
        {"role": "system", "content": SYSTEM_PROMPT},
        {
            "role": "user",
            "content": (
                f"{_context(profile, today)}\n\n用户问题：{question}\n\n"
                f"之前生成的 SQL 执行失败：\n{sql}\n\n报错：{error}\n\n"
                "请修正后重新输出 JSON。若无法修正，返回 clarify。"
            ),
        },
    ]
    return _extract_json(chat(messages))


# ---------------------------------------------------------------- 值纠错


def fuzzy_suggest(engine, table: str, column: str, word: str, limit: int = 3) -> list[dict]:
    """在某列的去重值里找最接近的几个，用于"华东区"→"华东大区"这类纠错。"""
    try:
        res = engine.run(
            f'SELECT DISTINCT "{column}" AS v FROM "{table}" WHERE "{column}" IS NOT NULL LIMIT 5000',
            limit=5000, timeout=20,
        )
    except Exception:
        return []
    values = [str(r[0]) for r in res["rows"] if r and r[0] is not None]
    if not values:
        return []
    hits = process.extract(word, values, scorer=fuzz.WRatio, limit=limit)
    out = []
    for val, score, _ in hits:
        if score < 55:
            continue
        out.append({"value": val, "score": round(float(score), 1)})
    return out


def guess_column(engine, word: str, tables: list[dict], limit: int = 3) -> list[dict]:
    """在全部列名与枚举值里做一次粗定位，供澄清时展示候选。"""
    candidates: list[tuple[str, str, str, float]] = []  # (table, column, value, score)
    for t in tables:
        tname = t["table"]
        for c in t["columns"]:
            cname = c["name"]
            s = fuzz.WRatio(word, cname)
            if s >= 60:
                candidates.append((tname, cname, "", float(s)))
            for v in fuzzy_suggest(engine, tname, cname, word, limit=2):
                candidates.append((tname, cname, v["value"], v["score"]))
    candidates.sort(key=lambda x: -x[3])
    seen = set()
    out = []
    for tname, cname, val, score in candidates:
        key = (tname, cname, val)
        if key in seen:
            continue
        seen.add(key)
        out.append({"table": tname, "column": cname, "value": val, "score": round(score, 1)})
        if len(out) >= limit:
            break
    return out
