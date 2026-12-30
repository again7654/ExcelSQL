"""全局配置。所有可调项集中在此，支持环境变量与 data/config.json 覆盖。

敏感配置（模型 API Key 等）优先从项目根 .env 读取（.env 不提交 git，模板见 .env.example）；
优先级：环境变量 / .env  > 界面保存（data/config.json）> 内置默认。
"""
from __future__ import annotations

import json
import os
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent.parent
DATA_DIR = BASE_DIR / "data"
UPLOAD_DIR = DATA_DIR / "uploads"
PROFILE_DIR = DATA_DIR / "profiles"
CACHE_DIR = DATA_DIR / "cache"
WEB_DIR = BASE_DIR / "web"

for _d in (UPLOAD_DIR, PROFILE_DIR, CACHE_DIR):
    _d.mkdir(parents=True, exist_ok=True)

CONFIG_FILE = DATA_DIR / "config.json"

# ---- 限额 ----
MAX_UPLOAD_MB = 300
MAX_SCAN_ROWS = 200_000
MAX_PREVIEW_ROWS = 1_000
MAX_EXPORT_ROWS = 500_000
HEADER_SCAN_ROWS = 30
TYPE_SAMPLE_ROWS = 400
QUERY_TIMEOUT_SEC = 90
MEMORY_LIMIT = "2GB"
THREADS = 4
CSV_CHAR_CAP = 250_000_000  # CSV 载入字符上限（内存保护）；超出截断并在界面显著提示
DUCKDB_TMP = CACHE_DIR / "duckdb_tmp"
DUCKDB_TMP.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------- .env


def _load_dotenv(path: Path) -> None:
    """轻量 .env 加载（不引入额外依赖）：KEY=VALUE 逐行解析，# 开头为注释。

    真实环境变量优先，.env 不覆盖已有 os.environ；值两侧的成对引号会被剥掉。
    """
    if not path.exists():
        return
    try:
        for line in path.read_text(encoding="utf-8").splitlines():
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            k, _, v = line.partition("=")
            k = k.strip()
            v = v.strip()
            if len(v) >= 2 and v[0] == v[-1] and v[0] in ("\"", "'"):
                v = v[1:-1]
            if k and k not in os.environ:
                os.environ[k] = v
    except Exception:  # noqa: BLE001
        pass


_load_dotenv(BASE_DIR / ".env")

# ---- LLM（OpenAI 兼容）----
_llm_default = {
    "base_url": os.getenv("EXCELSQL_LLM_BASE", "https://api.openai.com/v1"),
    "api_key": os.getenv("EXCELSQL_LLM_KEY", ""),
    "model": os.getenv("EXCELSQL_LLM_MODEL", "gpt-4o-mini"),
    "timeout": 90,
    "temperature": 0.0,
}


def _load_file_config() -> dict:
    if CONFIG_FILE.exists():
        try:
            return json.loads(CONFIG_FILE.read_text(encoding="utf-8"))
        except Exception:
            return {}
    return {}


_file_cfg = _load_file_config()
LLM: dict = {**_llm_default, **_file_cfg.get("llm", {})}
# .env / 环境变量优先于界面保存的 data/config.json
for _env_k, _cfg_k in (("EXCELSQL_LLM_BASE", "base_url"),
                       ("EXCELSQL_LLM_KEY", "api_key"),
                       ("EXCELSQL_LLM_MODEL", "model")):
    if os.environ.get(_env_k):
        LLM[_cfg_k] = os.environ[_env_k]


def llm_enabled() -> bool:
    return bool(LLM.get("api_key"))


def llm_key_source() -> str:
    """当前生效 API Key 的来源：env（.env/环境变量） / file（界面保存） / 空串（未配置）。"""
    if os.environ.get("EXCELSQL_LLM_KEY"):
        return "env"
    if (_file_cfg.get("llm") or {}).get("api_key"):
        return "file"
    return ""


def save_llm_config(base_url: str, api_key: str, model: str) -> None:
    """界面保存：原值落 data/config.json；内存生效项以 .env/环境变量优先。

    已被环境变量接管的项保持 env 值不更新（界面值仅在 .env 删除后重启才生效）。
    """
    cfg = _load_file_config()
    cfg["llm"] = {"base_url": base_url, "api_key": api_key, "model": model}
    CONFIG_FILE.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
    ui = {"base_url": base_url, "api_key": api_key, "model": model}
    for env_k, cfg_k in (("EXCELSQL_LLM_BASE", "base_url"),
                         ("EXCELSQL_LLM_KEY", "api_key"),
                         ("EXCELSQL_LLM_MODEL", "model")):
        if not os.environ.get(env_k):
            LLM[cfg_k] = ui[cfg_k]


def mask_key(k: str) -> str:
    if not k:
        return ""
    if len(k) <= 8:
        return "*" * len(k)
    return k[:4] + "*" * (len(k) - 8) + k[-4:]


# ---- 导出目录（用户可自选，持久化到 config.json）----
EXPORT_DIR_DEFAULT = DATA_DIR / "exports"
EXPORT_DIR_DEFAULT.mkdir(parents=True, exist_ok=True)


def get_export_dir() -> Path:
    cfg = _load_file_config()
    p = cfg.get("export_dir")
    if p:
        pp = Path(p)
        if pp.is_dir():
            return pp
    return EXPORT_DIR_DEFAULT


def set_export_dir(p: str) -> Path:
    pp = Path(p).expanduser()
    pp.mkdir(parents=True, exist_ok=True)
    cfg = _load_file_config()
    cfg["export_dir"] = str(pp)
    CONFIG_FILE.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
    return pp
