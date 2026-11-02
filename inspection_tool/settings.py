"""PCごとの設定(参照先フォルダ・出力先・仕掛データの読み方など)。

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
    # --- 仕掛データ(引当・オーダー) ---
    {"key": "shikake_source", "default": "auto", "group": "仕掛データ(引当・オーダー)",
     "label": "仕掛データの読み方", "kind": "choice",
     "choices": [["auto", "自動(オンライン時は仕掛台帳 sqlite、オフライン時はテキスト)"], ["online", "いつもオンライン(仕掛台帳)"],
                 ["offline", "いつもオフライン(テキスト sikahik・sikaodr)"]],
     "help": "引当表作成・オーダー更新で何を読むか。自動は仕掛台帳のフォルダに届けば仕掛台帳、届かなければその日のテキスト。読んだ一覧はこの PC に残ります"},
    {"key": "shikake_db_dir", "default": r"\\nlmsrvngy03\Read\【New】仕掛\台帳", "group": "仕掛データ(引当・オーダー)",
     "label": "オンライン: 仕掛台帳のフォルダ", "help": "SIKAHIKI・SIKAODR・SIKALOT(.sqlite3)がある場所(python-web-tools と同じ既定値)", "kind": "dir"},
    {"key": "shikake_db_dir2", "default": "", "group": "仕掛データ(引当・オーダー)",
     "label": "オンライン: 2つ目のフォルダ", "help": "1つ目にファイルが無いときに探す場所(空なら使わない)", "kind": "dir"},
    {"key": "shikake_db_hiki", "default": "SIKAHIKI.sqlite3", "group": "仕掛データ(引当・オーダー)",
     "label": "オンライン: 引当のファイル名", "help": "", "kind": "text"},
    {"key": "shikake_db_order", "default": "SIKAODR.sqlite3", "group": "仕掛データ(引当・オーダー)",
     "label": "オンライン: 受注(オーダー)のファイル名", "help": "", "kind": "text"},
    {"key": "shikake_db_lot", "default": "SIKALOT.sqlite3", "group": "仕掛データ(引当・オーダー)",
     "label": "オンライン: ロットのファイル名", "help": "製造寸法・用途を引当につなぐのに使う", "kind": "text"},
    {"key": "shikake_db_table", "default": "仕掛", "group": "仕掛データ(引当・オーダー)",
     "label": "オンライン: 表の名前", "help": "3つのファイルとも同じ名前の表", "kind": "text"},
    {"key": "shikake_text_dir", "default": r"C:\Users\NLM\Desktop", "group": "仕掛データ(引当・オーダー)",
     "label": "オフライン: テキストのフォルダ", "help": "VBA の既定値。ホストの出力先(\\\\Nlmfanago02d\\仕掛ﾃﾞｰﾀ など)にもできます", "kind": "dir"},
    {"key": "shikake_text_hiki", "default": "sikahik{yyyymmdd}.txt", "group": "仕掛データ(引当・オーダー)",
     "label": "オフライン: 引当ファイル名", "help": "{yyyymmdd} は今日の日付になります。当日分が無ければフォルダ内でいちばん新しい日付のファイルを読みます", "kind": "text"},
    {"key": "shikake_text_order", "default": "sikaodr{yyyymmdd}.txt", "group": "仕掛データ(引当・オーダー)",
     "label": "オフライン: オーダーファイル名", "help": "{yyyymmdd} は今日の日付になります。当日分が無ければフォルダ内でいちばん新しい日付のファイルを読みます", "kind": "text"},
    {"key": "shikake_db_columns", "default": None, "group": "仕掛データ(引当・オーダー)",
     "label": "オンライン: 列の対応", "kind": "json",
     "help": "仕掛台帳の列 → 引当一覧・オーダー一覧の列。「表.列」で書きます(表は 引当/受注/ロット)。空にすると既定に戻ります"},
    # --- 出力先 ---
    {"key": "calib_output_dirs", "default": [r"C:\校正履歴", r"\\NLM-LANDISK\disk1\PC3\校正履歴"], "group": "出力先",
     "label": "校正記録の保存先", "help": "月ごとに <フォルダ>\\yyyy.mm\\yyyymm校正記録.xlsx を保存(1行に1か所)", "kind": "dirs"},
    {"key": "excel_output_dir", "default": r"C:\AIM出力", "group": "出力先",
     "label": "帳票・日報などのExcel保存先", "help": "「Excelで保存」を押したときの保存先。<フォルダ>\\<種類>\\ に保存", "kind": "dir"},
    {"key": "log_output_dir", "default": "", "group": "ログ",
     "label": "ログの出力パス", "help": "ここで決めたフォルダの中に aimtool フォルダを作り、この端末のログ"
     "(aimtool_<PC>_<日付>.log・aimtool_記録_<PC>_<日付>.jsonl)を書きます(出力パスの直下には置きません)。"
     "空のとき・届かないときは、この端末の <データフォルダ>\\logs\\aimtool\\ に書きます", "kind": "dir"},
    # --- 判定・業務の決まり ---
    {"key": "high_precision_codes", "default": ["H162", "H191", "H241", "H242"], "group": "判定・業務の決まり",
     "label": "高精度とみなす用途コード", "help": "帳票の判定語を 高精度/中精度/廃棄 にする用途コード", "kind": "list"},
    {"key": "anomaly_high", "default": 100000, "group": "判定・業務の決まり",
     "label": "歪の異常値(以上)", "help": "異常値除去で置き換える値の下限", "kind": "number"},
    {"key": "anomaly_low", "default": 3500, "group": "判定・業務の決まり",
     "label": "歪の異常値(以下)", "help": "異常値除去で置き換える値の上限", "kind": "number"},
    {"key": "hizumi_hosei_files", "default": HIZUMI_HOSEI_FILES, "group": "判定・業務の決まり",
     "label": "定盤ゼロ点のファイル名", "help": "定盤ゼロ点の画面で選べるファイル", "kind": "list"},
    {"key": "zero_point_threshold", "default": 0, "group": "判定・業務の決まり",
     "label": "定盤ゼロ点の閾値(既定)", "help": "この値以下のセルを抽出(画面で変更可)", "kind": "number"},
]

def _default_columns() -> dict:
    from .shikake import DEFAULT_DB_COLUMNS
    return copy.deepcopy(DEFAULT_DB_COLUMNS)


for _f in FIELDS:
    if _f["key"] == "shikake_db_columns":
        _f["default"] = _default_columns()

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
    if kind == "choice":
        allowed = [c[0] for c in field["choices"]]
        if value not in allowed:
            raise SettingsError(f"「{field['label']}」の値が正しくありません")
        return value
    if kind == "json":
        if isinstance(value, str):
            if value.strip() == "":
                return copy.deepcopy(field["default"])
            try:
                value = json.loads(value)
            except ValueError:
                raise SettingsError(f"「{field['label']}」は JSON で書いてください")
        if not isinstance(value, dict):
            raise SettingsError(f"「{field['label']}」は {{…}} の形で書いてください")
        return value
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
    # 既定値のままの項目は書かない(版が上がって既定値が変わったとき、新しい既定値が効くように)
    changed = {k: v for k, v in current.items() if v != DEFAULTS.get(k)}
    with _LOCK:
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(changed, f, ensure_ascii=False, indent=2)
        os.replace(tmp, path)
    from . import logging_utils
    logging_utils.forget_dir()                 # ログの出力パスが変わっていれば次の1行から
    logging_utils.data_saved(path, f"{len(changed)}項目", 0.0, "設定")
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
