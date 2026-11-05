"""画面からの要求1件ごとのログ(処理の開始と終了を対で書く・操作履歴を記録に残す)。

画面の部品が出す小さな読み出し(状態・一覧・画像など)は、開始・終了を動作ログに書くだけにし、
記録(操作履歴)には残さない。業務の操作(ボタン)は操作履歴にも残す。
"""
from __future__ import annotations

from typing import Any

# 業務の操作(操作履歴に残すもの)。キーは「方法 パス」
OPERATIONS = {
    "POST /api/analysis/main": "対象板データ抽出",
    "POST /api/analysis/auto": "歪・板厚の自動展開",
    "POST /api/analysis/hizumi": "寸法歪データ強制読込",
    "POST /api/analysis/itaatsu": "板厚データ強制読込",
    "POST /api/calib/load": "校正値Load",
    "POST /api/calib/save": "校正値Save",
    "POST /api/calib/judge": "判定Only",
    "POST /api/calib/clear": "校正記録の全クリア",
    "POST /api/calib/edit": "校正記録の書き換え",
    "POST /api/calib/blank": "校正記録を記録なし(-)に・日の記録を消す",
    "POST /api/calib/settings": "判定の基準値の保存",
    "POST /api/calib/baselines": "校正板の寸法の保存",
    "POST /api/excel/calibration": "校正記録のExcel保存",
    "POST /api/excel/hizumi": "HIZUMIのExcel保存",
    "POST /api/excel/report": "帳票のExcel保存",
    "POST /api/got/apply": "GOT補正値の反映",
    "POST /api/got/calc": "GOT補正値の計算",
    "POST /api/hyoudai/op": "表題・積合せ票",
    "POST /api/import/workbook": "旧ブックの取り込み",
    "POST /api/itaatsu/match": "板厚合わせ",
    "POST /api/report/build": "帳票出力",
    "POST /api/report/op": "帳票の操作",
    "POST /api/settings": "設定の保存",
    "POST /api/shikake/import": "仕掛データの取り込み",
    "POST /api/shutdown": "終了",
}

# 画面の部品の読み出し(動作ログだけ)
READS = {
    "GET /api/calib": "校正記録を開く",
    "GET /api/fs/list": "フォルダを見る",
    "GET /api/got": "GOT補正値を開く",
    "GET /api/got/history": "変更履歴を開く",
    "GET /api/got/values": "GOT補正値を読む",
    "GET /api/hyoudai": "表題・積合せ票を開く",
    "GET /api/jyouban/raw": "JYOUBAN を読む(板歪可視化)",
    "GET /api/lot": "ロットを開く",
    "GET /api/lots": "ロット一覧",
    "GET /api/plate": "板を開く",
    "GET /api/plate/images": "表面写真の一覧",
    "GET /api/progress": "工程の済・未",
    "GET /api/report": "帳票を開く",
    "GET /api/settings": "設定を開く",
    "GET /api/shikake/list": "仕掛データの一覧",
    "GET /api/shikake/lot": "ロットの引当",
    "GET /api/shikake/probe": "仕掛データの参照先を確かめる",
    "GET /api/shikake/status": "仕掛データの状態",
    "GET /api/zeropoint": "定盤ゼロ点",
    "GET /report/aim": "帳票の印刷ページ",
    "GET /report/calibration": "校正記録の印刷ページ",
    "GET /report/checksheet": "目視チェックシートの印刷ページ",
    "GET /report/hizumi": "HIZUMIの印刷ページ",
    "GET /report/hyoudai": "表題・積合せ票の印刷ページ",
}

# ログに書かない(心拍・死活確認・画像1枚ずつ)
QUIET = {"/api/alive", "/api/health", "/api/plate/image"}

_SECRET = ("pass", "token", "secret")
_LONG = 80


def op_name(method: str, path: str) -> tuple[str, bool]:
    """(処理名, 操作履歴に残すか)。"""
    key = f"{method} {path}"
    if key in OPERATIONS:
        return OPERATIONS[key], True
    if key in READS:
        return READS[key], False
    return key, method == "POST"


def brief(value: Any, depth: int = 0) -> Any:
    """要求の中身をログ向けに短くする(長い文字・大きな表は省く。トークンなどは伏せる)。"""
    if isinstance(value, dict):
        if depth >= 2:
            return f"{{{len(value)}項目}}"
        out = {}
        for k, v in list(value.items())[:20]:
            out[k] = "***" if any(s in str(k).lower() for s in _SECRET) else brief(v, depth + 1)
        return out
    if isinstance(value, list):
        return f"[{len(value)}件]" if len(value) > 5 or depth >= 2 else [brief(v, depth + 1) for v in value]
    if isinstance(value, str) and len(value) > _LONG:
        return value[:_LONG] + "…"
    return value
