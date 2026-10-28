"""アプリのフォルダ・版数(`config/app.json`)。

データフォルダ(ローカルDB・設定・ログ)は既定でアプリフォルダの `data/`。
環境変数 `INSPECTION_TOOL_DATA_DIR` で変えられる(テストもこれを使う)。
"""
from __future__ import annotations

import json
import os

BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
APP_JSON = os.path.join(BASE_DIR, "config", "app.json")


def app_info() -> dict:
    try:
        with open(APP_JSON, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {"app_id": "nlm.aim-inspection", "display_name": "AIM検査データツール", "version": "0.0.0", "port": 8733}


def version() -> str:
    return str(app_info().get("version", "0.0.0"))


def data_dir() -> str:
    d = os.environ.get("INSPECTION_TOOL_DATA_DIR") or os.path.join(BASE_DIR, "data")
    os.makedirs(d, exist_ok=True)
    return d


def db_path() -> str:
    return os.path.join(data_dir(), "inspection.db")


def log_dir() -> str:
    d = os.path.join(data_dir(), "logs")
    os.makedirs(d, exist_ok=True)
    return d
