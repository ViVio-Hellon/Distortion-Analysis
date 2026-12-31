"""画面から呼ぶ API(返すのは画面に必要な値の全体)。

ここにはロット・板・工程バー・設定の API を置き、機能ごとの API は別のファイルに分けてある。
どれも同じ Blueprint(bp)に登録するので、経路も名前(api.xxx)も分ける前と同じ:
- api_analysis.py … 歪・板厚・GOT 補正値・定盤ゼロ点
- api_calib.py    … 校正記録
- api_report.py   … 帳票・仕掛データ・表題/積合せ票
"""
from __future__ import annotations

import datetime as dt
import os

from flask import Blueprint, Response, jsonify

from inspection_tool import settings, workspace

from .. import ApiError
from .common import arg, body, flag, lot_args, refusals

bp = Blueprint("api", __name__)


def _today() -> dt.date:
    return dt.date.today()


# ---------------------------------------------------------------------------
# ロット・板
# ---------------------------------------------------------------------------


@bp.get("/api/lots")
@refusals
def lots():
    return jsonify({"lots": workspace.lots(flag("test"))})


@bp.get("/api/lot")
@refusals
def lot():
    folder, lot_, _plate, test = lot_args()
    return jsonify(workspace.lot_detail(folder, lot_, test))


@bp.get("/api/plate")
@refusals
def plate():
    folder, lot_, plate_, test = lot_args()
    return jsonify(workspace.plate_detail(folder, lot_, plate_, test))


@bp.get("/api/plate/images")
@refusals
def plate_images():
    """画像検査の一覧(表面・裏面 × A〜C × 1〜10)。"""
    folder, lot_, plate_, test = lot_args()
    return jsonify(workspace.plate_images(folder, lot_, plate_, test))


@bp.get("/api/plate/image")
@refusals
def plate_image():
    """画像検査の画像1枚(そのまま返す。名前に更新時刻を付けて呼ぶので長めにキャッシュしてよい)。"""
    from flask import send_file
    folder, lot_, plate_, test = lot_args()
    path, mime = workspace.plate_image_file(folder, lot_, plate_, test, arg("name"))
    resp = send_file(path, mimetype=mime, conditional=True, max_age=3600)
    resp.headers["Cache-Control"] = "private, max-age=3600"
    return resp


@bp.get("/api/progress")
@refusals
def progress():
    """工程バーの済・未(画面の表示用。業務データは変えない)。"""
    folder, lot_, plate_, test = lot_args()
    return jsonify(workspace.progress(folder, lot_, plate_, test))


@bp.get("/api/jyouban/raw")
@refusals
def jyouban_raw():
    """板歪可視化ビューアへ渡す JYOUBAN.csv の中身(ダウンロードではなく画面内で使う)。"""
    folder, lot_, plate_, test = lot_args()
    text = workspace.jyouban_text(folder, lot_, plate_, test)
    return Response(text, mimetype="text/plain; charset=utf-8")


# ---------------------------------------------------------------------------
# 設定・取り込み・フォルダ参照
# ---------------------------------------------------------------------------


def _log_state() -> dict:
    """ログをいまどこに書いているか(出力パスに届かなければ、その理由)。"""
    from inspection_tool import logging_utils, log_names
    return {"dir": logging_utils.log_dir(), "local": logging_utils.local_dir(), "why": logging_utils.fallback_why,
            "files": [log_names.day_log(dt.date.today()), log_names.record_log(dt.date.today())]}


@bp.get("/api/settings")
def settings_get():
    return jsonify({"fields": settings.describe(), "data_dir": settings.config.data_dir(), "log": _log_state()})


@bp.post("/api/settings")
def settings_save():
    try:
        settings.save(body().get("values") or {})
    except settings.SettingsError as e:
        raise ApiError(str(e), 400, "bad_value")
    log = _log_state()
    msg = "設定を保存しました"
    if log["why"]:
        msg += "。ログの出力パスに書けないので、この端末に書きます"
    return jsonify({"fields": settings.describe(), "message": msg, "log": log})


UI_STATE = "ui_state"


@bp.get("/api/ui-state")
def ui_state_get():
    """画面の覚え(localStorage の "aim." の値)。ブラウザ版はポートが毎回変わり localStorage が消えるため、DB にも置く。"""
    from inspection_tool import db
    import json as _json
    with db.reading() as conn:
        raw = db.get_meta(conn, UI_STATE)
    try:
        values = _json.loads(raw) if raw else {}
    except ValueError:
        values = {}
    return jsonify({"values": values if isinstance(values, dict) else {}})


@bp.post("/api/ui-state")
def ui_state_set():
    from inspection_tool import db
    import json as _json
    b = body()
    key, value = str(b.get("key") or ""), b.get("value")
    if not key.startswith("aim.") or len(key) > 64 or (value is not None and (not isinstance(value, str) or len(value) > 20000)):
        raise ApiError("覚えておく値が正しくありません", 400, "bad_value")

    def _do(conn):
        raw = db.get_meta(conn, UI_STATE)
        try:
            values = _json.loads(raw) if raw else {}
        except ValueError:
            values = {}
        if not isinstance(values, dict):
            values = {}
        if value is None:
            values.pop(key, None)
        else:
            values[key] = value
        db.set_meta(conn, UI_STATE, _json.dumps(values, ensure_ascii=False))
    db.write(_do)
    return jsonify({"ok": True})


@bp.post("/api/import/workbook")
@refusals
def import_workbook():
    path = str(body().get("path") or "").strip()
    if not path:
        raise ApiError("取り込むブックのパスを入力してください", 400, "bad_value")
    return jsonify(workspace.import_workbook(path) | {"message": "取り込みました"})


@bp.get("/api/fs/list")
def fs_list():
    """フォルダの参照(設定画面用)。フォルダ名と、指定した拡張子のファイル名だけを返す。"""
    path = arg("path")
    exts = tuple(e.lower() for e in arg("ext", "").split(",") if e)
    from inspection_tool import reach
    if not path:
        if os.name == "nt":
            import string
            # 切れたネットワークドライブで待ち続けないよう、時間を区切って確かめる
            roots = [f"{d}:\\" for d in string.ascii_uppercase if reach.reachable(f"{d}:\\", timeout=1.0)]
        else:
            roots = ["/"]
        return jsonify({"path": "", "parent": "", "dirs": roots, "files": []})
    if not reach.reachable(path):
        raise ApiError(f"フォルダに届きません: {path}(ネットワークを確かめてください)", 503, "unreachable")
    if not os.path.isdir(path):
        raise ApiError(f"フォルダが見つかりません: {path}", 404, "not_found")
    dirs, files = [], []
    try:
        for name in sorted(os.listdir(path))[:500]:
            p = os.path.join(path, name)
            if os.path.isdir(p):
                dirs.append(name)
            elif exts and name.lower().endswith(exts):
                files.append(name)
    except OSError as e:
        raise ApiError(f"フォルダを開けません: {e}", 422, "os_error")
    parent = os.path.dirname(path.rstrip("\\/")) if path.rstrip("\\/") != path[:3] else ""
    return jsonify({"path": path, "parent": parent, "dirs": dirs, "files": files})


# 機能ごとの API を同じ bp に登録する(bp を作ったあとで読み込む)
from . import api_analysis, api_calib, api_report  # noqa: E402,F401
