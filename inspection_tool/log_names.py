"""ログの置き場所と名前の決まり(all-tools・日報複合ツールに合わせる)。

1. 置き場所: ``<ログの出力パス>\\<ツールID>\\`` フォルダを作り、その中に書く。出力パスの直下に
   ファイルを直接置かない。ツールIDは半角英小文字(このツールは ``aimtool``)
2. ファイル名: 必ず ``<ツールID>_`` で始める。続けて 種類(必要なら)・PC名・日付。
   **PC名は必ず入れる**(共有フォルダで何台もが同じファイルに書かないため)
       aimtool\\aimtool_<PC>_20261102.log           動作ログ(処理の開始・終了・読込・保存・警告・エラー)
       aimtool\\aimtool_記録_<PC>_20261102.jsonl    記録(1件1行: 起動・終了・操作履歴・エラーの詳細)
3. 出力パスを決めていない・届かないときは、この端末のローカルの logs の下に同じ形で書く
   (``<データフォルダ>\\logs\\aimtool\\aimtool_…``)。ログが書けないことで止めない
4. 前の場所・前の名前のログ(``<データフォルダ>\\logs\\aimtool_<PC>_<日付>.log``)は、移さない・
   消さない・もう書かない。読む・探す処理は前の場所の自分のログも読む(`own_log_files`)
5. ほかのツールのファイル・フォルダ(nippou\\ kanban\\ inspection\\ など)は読まない・消さない

ここは名前だけを持つ(ほかのモジュールを読み込まない。config・logging_utils がここを使う)。
"""
from __future__ import annotations

import os
import platform
import re
from datetime import date
from typing import Optional

#: ツールID(半角英小文字)。フォルダ名とファイル名の頭
TOOL_ID = "aimtool"
#: ツール名(ログに書く)
TOOL_NAME = "AIM検査データツール"

KIND_RECORD = "記録"

# いまの名前
DAY_RE = re.compile(rf"^{TOOL_ID}_(?!{KIND_RECORD}_)(?P<pc>.+)_(?P<d>\d{{8}})\.log$")
RECORD_RE = re.compile(rf"^{TOOL_ID}_{KIND_RECORD}_(?P<pc>.+)_(?P<d>\d{{8}})\.jsonl$")
# 前の名前(1.2.0 まで。<データフォルダ>\logs の直下に aimtool_<PC>_<日付>.log)
OLD_DAY_RE = re.compile(rf"^{TOOL_ID}_(?P<pc>.+)_(?P<d>\d{{8}})\.log$")

_pc_cache: Optional[str] = None


def safe(name: str) -> str:
    """ファイル名・フォルダ名に使えない字を置き換える。"""
    return re.sub(r'[\\/:*?"<>|\s]', "_", name or "").strip("_") or "この端末"


def pc_name() -> str:
    """この端末の名前(ファイル名に入れる形)。1度引いたら覚えておく。"""
    global _pc_cache
    if not _pc_cache:
        _pc_cache = safe(os.environ.get("COMPUTERNAME") or platform.node() or "")
    return _pc_cache


def day_log(day: date, pc: Optional[str] = None) -> str:
    return f"{TOOL_ID}_{pc or pc_name()}_{day:%Y%m%d}.log"


def record_log(day: date, pc: Optional[str] = None) -> str:
    return f"{TOOL_ID}_{KIND_RECORD}_{pc or pc_name()}_{day:%Y%m%d}.jsonl"
