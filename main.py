"""启动入口：python main.py

本地起服务并自动打开浏览器。默认只监听 127.0.0.1，不对局域网暴露。
"""
from __future__ import annotations

import sys
import threading
import webbrowser
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

import uvicorn

from app.api import app

HOST = "127.0.0.1"
PORT = 8765


def _open_browser() -> None:
    try:
        webbrowser.open(f"http://{HOST}:{PORT}/")
    except Exception:
        pass


if __name__ == "__main__":
    print("=" * 58)
    print("  ExcelSQL · 用 SQL 查 Excel")
    print(f"  地址：http://{HOST}:{PORT}/")
    print("  数据全部在本机处理；按 Ctrl+C 停止")
    print("=" * 58)
    threading.Timer(1.2, _open_browser).start()
    uvicorn.run(app, host=HOST, port=PORT, log_level="warning")
