"""PCごとの設定(参照先フォルダ・出力先・引当DB・作業者名など)。

VBA ではコードに直書きされていた値を、ここで既定値として持ち、
設定画面から変えられるようにする。ファイルは `<データフォルダ>/settings.json`。
読むたびにファイルから読み直す(画面を開きっぱなしでも、別タブで変えた値が効く)。

既定値は VBA に書かれていた値そのもの。
"""
from __future__ import annotations

import copy
import json
import os
import threading
from typing import Any

from . import config

_LOCK = threading.Lock()

HIZUMI_HOSEI_FILES = [
    "DebugHizumiHosei1B.csv", "DebugHizumiHosei1A.csv", "DebugHizumiHosei1S.csv",
    "DebugHizumiHosei2B1.csv", "DebugHizumiHosei2A1.csv", "DebugHizumiHosei2S1.csv",
    "DebugHizumiHosei2B4.csv", "DebugHizumiHosei2A4.csv", "DebugHizumiHosei2S4.csv",
    "DebugHizumiHosei2B5.csv", "DebugHizumiHosei2A5.csv", "DebugHizumiHosei2S5.csv",
]

# 項目定義: key, 既定値, 見出し, 説明, 種類
FIELDS: list[dict[str, Any]] = [
    # --- 参照先 ---
    {"key": "nas_data_dir", "default": r"\\NLM-LANDISK\disk1\Data", "group": "参照先",
     "label": "検査データのフォルダ", "help": "DIRINFO2.csv と 000〜199 のロットフォルダがある場所", "kind": "dir"},
    {"key": "kousei_dir", "default": r"\\NLM-LANDISK\disk1\Data\KOUSEI", "group": "参照先",
     "label": "校正データのフォルダ(KOUSEI)", "help": "操作盤が当日の校正結果を出すフォルダ", "kind": "dir"},
    {"key": "hizumi_hosei_dir", "default": r"\\NLM-LANDISK\disk1\Data\Hizumi", "group": "参照先",
     "label": "定盤ゼロ点のフォルダ(Hizumi)", "help": "DebugHizumiHosei*.csv がある場所", "kind": "dir"},
    {"key": "kensa_check_xlsx", "default": r"C:\Users\NLM\Documents\【1】業務\品質関係\高精度\高精度公差.xlsx",
     "group": "参照先", "label": "目視チェックシートのブック", "help": "「目視チェックシート」シートを含むブック", "kind": "file"},
    # --- 引当・オーダー ---
    {"key": "hiki_db_path", "default": "", "group": "引当・オーダー",
     "label": "引当DBのファイル", "help": ".sqlite3 / .db / .accdb / .mdb、または固定長テキスト(sikahik*.txt)のフォルダ", "kind": "file_or_dir"},
    {"key": "hiki_db_table", "default": "", "group": "引当・オーダー",
     "label": "引当DBの表の名前", "help": "DB の場合のみ。空なら候補を一覧から選べます", "kind": "text"},
    {"key": "order_db_path", "default": "", "group": "引当・オーダー",
     "label": "オーダーDBのファイル", "help": "空なら引当DBと同じファイル", "kind": "file_or_dir"},
    {"key": "order_db_table", "default": "", "group": "引当・オーダー",
     "label": "オーダーDBの表の名前", "help": "DB の場合のみ", "kind": "text"},
    # --- 出力先 ---
    {"key": "calib_output_dirs", "default": [r"C:\校正履歴", r"\\NLM-LANDISK\disk1\PC3\校正履歴"], "group": "出力先",
     "label": "校正記録の保存先", "help": "月ごとに <フォルダ>\\yyyy.mm\\yyyymm校正記録.xlsx を保存(1行に1か所)", "kind": "dirs"},
    {"key": "excel_output_dir", "default": r"C:\AIM出力", "group": "出力先",
     "label": "帳票・日報などのExcel保存先", "help": "「Excelで保存」を押したときの保存先。<フォルダ>\\<種類>\\ に保存", "kind": "dir"},
    # --- 判定・業務の決まり ---
    {"key": "high_precision_codes", "default": ["H162", "H191", "H241", "H242"], "group": "判定・業務の決まり",
     "label": "高精度とみなす用途コード", "help": "帳票の判定語を 高精度/中精度/廃棄 にする用途コード", "kind": "list"},
    {"key": "operators", "default": ["吉井", "加賀谷", "鬼龍院", "森川", "ﾁﾝﾊﾟﾝ山地"], "group": "判定・業務の決まり",
     "label": "検査員(引継ぎ用の表記)", "help": "1人目が日勤者(直区分の表が違う)", "kind": "list"},
    {"key": "operators_daily", "default": ["吉井", "加賀谷", "梶田", "森川", "山田(有)"], "group": "判定・業務の決まり",
     "label": "検査員(日報の表記)", "help": "VBA では日報と引継ぎ用で表記が違う(同じ順番)", "kind": "list"},
    {"key": "anomaly_high", "default": 100000, "group": "判定・業務の決まり",
     "label": "歪の異常値(以上)", "help": "異常値除去で置き換える値の下限", "kind": "number"},
    {"key": "anomaly_low", "default": 3500, "group": "判定・業務の決まり",
     "label": "歪の異常値(以下)", "help": "異常値除去で置き換える値の上限", "kind": "number"},
    {"key": "hizumi_hosei_files", "default": HIZUMI_HOSEI_FILES, "group": "判定・業務の決まり",
     "label": "定盤ゼロ点のファイル名", "help": "定盤ゼロ点の画面で選べるファイル", "kind": "list"},
    {"key": "zero_point_threshold", "default": 0, "group": "判定・業務の決まり",
     "label": "定盤ゼロ点の閾値(既定)", "help": "この値以下のセルを抽出(画面で変更可)", "kind": "number"},
]

DEFAULTS = {f["key"]: f["default"] for f in FIELDS}


def settings_path() -> str:
    return os.path.join(config.data_dir(), "settings.json")


def load() -> dict[str, Any]:
    """設定を読む(無い項目は既定値)。毎回ファイルから読む。"""
    data: dict[str, Any] = {}
    path = settings_path()
    with _LOCK:
        if os.path.isfile(path):
            try:
                with open(path, encoding="utf-8") as f:
                    data = json.load(f)
            except (OSError, ValueError):
                data = {}
    out = copy.deepcopy(DEFAULTS)
    for k, v in data.items():
        if k in out:
            out[k] = v
    return out


def get(key: str) -> Any:
    return load()[key]


class SettingsError(ValueError):
    pass


def _coerce(field: dict, value: Any) -> Any:
    kind = field["kind"]
    if kind in ("dirs", "list"):
        if isinstance(value, str):
            items = [s.strip() for s in value.replace("\r", "").split("\n")]
        else:
            items = [str(s).strip() for s in (value or [])]
        return [s for s in items if s]
    if kind == "number":
        try:
            return float(value) if "." in str(value) else int(value)
        except (TypeError, ValueError):
            raise SettingsError(f"「{field['label']}」は数値で入力してください")
    return "" if value is None else str(value).strip()


def save(values: dict[str, Any]) -> dict[str, Any]:
    """画面から受け取った値を保存する(知らない項目は無視)。"""
    current = load()
    by_key = {f["key"]: f for f in FIELDS}
    for k, v in values.items():
        if k in by_key:
            current[k] = _coerce(by_key[k], v)
    path = settings_path()
    os.makedirs(os.path.dirname(path), exist_ok=True)
    tmp = path + ".tmp"
    with _LOCK:
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(current, f, ensure_ascii=False, indent=2)
        os.replace(tmp, path)
    return current


def describe() -> list[dict[str, Any]]:
    """設定画面に出す項目一覧(現在値つき)。"""
    cur = load()
    out = []
    for f in FIELDS:
        item = dict(f)
        item["value"] = cur[f["key"]]
        item["is_default"] = cur[f["key"]] == f["default"]
        out.append(item)
    return out
