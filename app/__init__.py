"""Flask アプリ(画面と API)。業務の判断はすべて `inspection_tool` 側で行う。

決まり(python-web-tools と同じ):
- 127.0.0.1 / localhost からの要求だけを受ける
- `/api/` と `/report/` は起動ごとのトークン(X-Tool-Token か ?t=)が必要
- エラーは {"error": {"code", "message"}}。400=入力の誤り、409=他で変更済み、422=業務上できない
- 画面が開いている間はハートビート(/api/alive。トークン不要)。閉じた・止まったら自動終了
  (inspection_tool/idle_exit.py)。どの要求も「画面が居る」合図にする
"""
from __future__ import annotations

import logging
import secrets
import threading
import time
from typing import Any

from flask import Flask, abort, g, jsonify, request

from inspection_tool import config, db, idle_exit
from inspection_tool import logging_utils as lu
from inspection_tool.logging_utils import get_logger, new_op_id

from . import oplog

log = get_logger("app")

TOKEN_PREFIXES = ("/api/", "/report/")
OPEN_PATHS = ("/api/health", "/api/alive")
BRIDGE_HOSTS = ("app.localhost",)
SCREEN_HEADER = "X-Screen-Id"   # どの画面(タブ)からの要求か


class ApiError(Exception):
    def __init__(self, message: str, status: int = 422, code: str = "refused") -> None:
        super().__init__(message)
        self.message = message
        self.status = status
        self.code = code


class Presence:
    """処理中の要求の数(自動終了・終了ボタン・古い版の入れ替えで「処理中は止めない」に使う)。"""

    def __init__(self) -> None:
        self.busy = 0
        self.lock = threading.Lock()


# 画面の部品のファイルの種類。**PC の設定(Windows のレジストリ)に任せない。**
# レジストリで .js が「text/plain」になっている PC があり、Python はそれに従って返すため、
# ブラウザが「JavaScript ではない」として画面の部品を読まず、何もできない空の画面になった(NLM-PC3)。
STATIC_TYPES = {".js": "text/javascript", ".mjs": "text/javascript", ".css": "text/css", ".json": "application/json",
                ".svg": "image/svg+xml", ".html": "text/html", ".png": "image/png", ".jpg": "image/jpeg",
                ".jpeg": "image/jpeg", ".bmp": "image/bmp", ".ico": "image/x-icon", ".woff2": "font/woff2",
                ".wasm": "application/wasm"}


def fix_mimetypes() -> None:
    import mimetypes
    mimetypes.init()
    for ext, typ in STATIC_TYPES.items():
        mimetypes.add_type(typ, ext)


def create_app(token: str | None = None) -> Flask:
    fix_mimetypes()
    app = Flask(__name__, template_folder="templates", static_folder="static")
    app.config["TOKEN"] = token or secrets.token_urlsafe(32)
    app.config["VERSION"] = config.version()
    app.config["APP_NAME"] = config.app_info().get("display_name", "AIM検査データツール")
    app.config["PRESENCE"] = Presence()
    app.json.ensure_ascii = False  # type: ignore[attr-defined]

    db.prepare()

    @app.before_request
    def _security() -> Any:
        g.op = new_op_id()
        g.t0 = time.monotonic()
        host = (request.host or "").split(":")[0]
        # デスクトップ版(bridge.py)の画面は外枠の宛先 app.localhost(Windows)/ localhost から来る
        allowed = ("127.0.0.1", "localhost") + (BRIDGE_HOSTS if app.config.get("BRIDGE") else ())
        if host not in allowed:
            abort(403)
        path = request.path
        if path.startswith(TOKEN_PREFIXES) and path not in OPEN_PATHS:
            tok = request.headers.get("X-Tool-Token") or request.args.get("t")
            if tok != app.config["TOKEN"]:
                return jsonify({"error": {"code": "token", "message": "この画面は無効になりました。画面を読み込み直してください。"}}), 401
        if path not in OPEN_PATHS:
            # 要求そのものを在席の合図にする(画面を移った直後の「閉じました」を取り消す)。
            # /api/alive は「閉じました」も同じ口で受けるので除く。/api/health は起動時の確認なので除く
            watch = idle_exit.get()
            if watch is not None:
                watch.beat(request.headers.get(SCREEN_HEADER, ""))
        pres: Presence = app.config["PRESENCE"]
        with pres.lock:
            pres.busy += 1
        if path.startswith(TOKEN_PREFIXES) and path not in oplog.QUIET:
            # 処理の開始(終了は _done で必ず対にして書く)
            name, is_op = oplog.op_name(request.method, path)
            body = request.get_json(silent=True) if request.method == "POST" else None
            detail = {"method": request.method, "path": path, "args": oplog.brief(request.args.to_dict()),
                      "body": oplog.brief(body) if body else None}
            g.op_name, g.op_is_op = name, is_op
            g.op_token = lu.begin_op(name, op_id=g.op, **{k: v for k, v in detail.items() if v})
            log.info("開始: %s (%s %s)%s", name, request.method, path,
                     f" {detail['args']}" if detail["args"] else "")
        return None

    @app.teardown_request
    def _done(exc: BaseException | None) -> None:
        pres: Presence = app.config["PRESENCE"]
        with pres.lock:
            pres.busy = max(0, pres.busy - 1)
        token = g.pop("op_token", None)
        if token is None:
            return
        try:
            sec = time.monotonic() - g.get("t0", time.monotonic())
            status = g.get("status", 500 if exc else 200)
            name = g.get("op_name", "")
            level, slow = lu.slow_label(sec)
            if status >= 500:
                level = logging.ERROR
            result = "成功" if status < 400 else ("断り" if status < 500 else "エラー")
            log.log(level, "終了: %s → %s %s (%.2f秒)%s", name, status, result, sec, slow)
            if g.get("op_is_op"):
                op = lu.current_op() or {}
                lu.write_record("操作", op_id=g.get("op", ""), name=name, method=request.method, path=request.path,
                                status=status, result=result, seconds=round(sec, 3),
                                message=g.get("op_message", ""), detail=op.get("detail", {}))
        finally:
            lu.end_op(token)

    @app.after_request
    def _after(resp: Any) -> Any:
        if request.path.startswith("/static/"):
            # 念のため、拡張子で種類を決め直す(PC の設定が後から変わっても部品が読める)
            import os.path
            typ = STATIC_TYPES.get(os.path.splitext(request.path)[1].lower())
            if typ and resp.status_code == 200:
                resp.headers["Content-Type"] = typ + ("; charset=utf-8" if typ.startswith("text/") else "")
        if request.path == "/api/plate/image" and resp.status_code in (200, 304):
            pass    # 画像検査の画像はブラウザに置いてよい(URL に更新時刻が入る)
        elif request.path.startswith(("/api/", "/report/")):
            resp.headers["Cache-Control"] = "no-store"
        else:
            resp.headers["Cache-Control"] = resp.headers.get("Cache-Control", "no-cache")
        g.status = resp.status_code
        return resp

    from inspection_tool.workspace import Refused

    @app.errorhandler(Refused)
    def _refused(e: Refused) -> Any:
        # どの画面の要求でも、業務上の断り(届かない共有フォルダなど)はすぐ返す
        return _api_error(ApiError(e.message, e.status, e.code))

    @app.errorhandler(ApiError)
    def _api_error(e: ApiError) -> Any:
        # 警告: 業務上できない・入力の誤り(処理はここで中断)
        log.warning("断り(処理を中断しました) %s %s「%s」", request.path, e.code, e.message)
        g.op_message = e.message
        return jsonify({"error": {"code": e.code, "message": e.message}}), e.status

    @app.errorhandler(Exception)
    def _unexpected(e: Exception) -> Any:
        from werkzeug.exceptions import HTTPException
        if isinstance(e, HTTPException):
            return e
        ref = g.get("op", "")
        # エラー: 動作ログにトレースバック、記録に詳しく(処理・使っていたファイル・直前の処理)
        log.error("想定外のエラー %s %s: %s", request.path, type(e).__name__, e, exc_info=e)
        g.op_message = f"{type(e).__name__}: {e}"
        msg = f"処理中にエラーが起きました(エラー番号 {ref})。{e}"
        if request.path.startswith("/api/"):
            return jsonify({"error": {"code": "unexpected", "message": msg}}), 500
        return f"<p>{msg}</p>", 500

    from .routes import register
    register(app)
    return app
