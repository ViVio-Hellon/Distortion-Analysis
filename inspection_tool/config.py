"""アプリのフォルダ・版数(`config/app.json`)。

データフォルダ(ローカルDB・設定・ログ・ロック)は **ツールのフォルダの外** に置く(利用者の指示。
python-web-tools と同じ): Windows では `%LOCALAPPDATA%\\AIM検査データツール`。
版の入れ替えでツールのフォルダごと消しても、GOT補正値・変更履歴・校正記録・設定は消えない。
環境変数 `INSPECTION_TOOL_DATA_DIR` で変えられる(テストもこれを使う)。

前の版はツールのフォルダの `data/` に置いていた。初めて起動したとき `migrate_legacy()` が写す。
"""
from __future__ import annotations

import json
import os
import shutil
import time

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


APP_DIR_NAME = "AIM検査データツール"
LEGACY_DATA_DIR = os.path.join(BASE_DIR, "data")      # 前の版の置き場所(ツールのフォルダの中)
MIGRATE_SKIP = ("runtime", "cache")                   # 写さないもの(ロック・一時的な写し)
MIGRATED_MARK = "前の版から写しました.txt"


def default_data_dir() -> str:
    base = os.environ.get("LOCALAPPDATA")
    return os.path.join(base, APP_DIR_NAME) if base else LEGACY_DATA_DIR


def data_dir() -> str:
    d = os.environ.get("INSPECTION_TOOL_DATA_DIR") or default_data_dir()
    os.makedirs(d, exist_ok=True)
    return d


def migrate_legacy(src: str = LEGACY_DATA_DIR) -> str | None:
    """前の版の `data/` を新しいデータフォルダへ写す(1度だけ)。写したら元のフォルダを返す。

    写すのは、新しいほうに DB も設定もまだ無いときだけ(上書きしない)。元は消さない
    (ツールのフォルダと一緒に消える)。前の版のプロセスは先に止めておくこと(start_app)。
    """
    if os.environ.get("INSPECTION_TOOL_DATA_DIR") and src == LEGACY_DATA_DIR:
        return None
    dst = data_dir()
    same = os.path.normcase(os.path.abspath(dst)) == os.path.normcase(os.path.abspath(src))
    if same or not os.path.isdir(src):
        return None
    if any(os.path.exists(os.path.join(dst, n)) for n in ("inspection.db", "settings.json")):
        return None
    if not any(os.path.exists(os.path.join(src, n)) for n in ("inspection.db", "settings.json")):
        return None
    for name in os.listdir(src):
        if name in MIGRATE_SKIP:
            continue
        a, b = os.path.join(src, name), os.path.join(dst, name)
        if os.path.isdir(a):
            shutil.copytree(a, b, dirs_exist_ok=True)
        else:
            shutil.copy2(a, b)
    with open(os.path.join(dst, MIGRATED_MARK), "w", encoding="utf-8") as f:
        f.write(f"{time.strftime('%Y/%m/%d %H:%M:%S')} に {src} から写しました。\n")
    return src


def db_path() -> str:
    return os.path.join(data_dir(), "inspection.db")


def log_dir() -> str:
    """ログを書く場所(出力パスの設定・届かないときの戻り先を含めた決め方は logging_utils.log_dir)。"""
    from . import logging_utils
    return logging_utils.log_dir()
