"""Flask アプリ(画面と API)。業務の判断はすべて `inspection_tool` 側で行う。

決まり(python-web-tools と同じ):
- 127.0.0.1 / localhost からの要求だけを受ける
- `/api/` と `/report/` は起動ごとのトークン(X-Tool-Token か ?t=)が必要
- エラーは {"error": {"code", "message"}}。400=入力の誤り、409=他で変更済み、422=業務上できない
- 画面が開いている間はハートビート(/api/alive)。止まって一定時間で自動終了
"""
from __future__ import annotations

import logging
import secrets
import threading
import time
import traceback
from typing import Any

from flask import Flask, abort, g, jsonify, request

from inspection_tool import config, db
from inspection_tool.logging_utils import get_logger, new_op_id

log = get_logger("app")

TOKEN_PREFIXES = ("/api/", "/report/")
OPEN_PATHS = ("/api/health",)


class ApiError(Exception):
    def __init__(self, message: str, status: int = 422, code: str = "refused") -> None:
        super().__init__(message)
        self.message = message
        self.status = status
        self.code = code


class Presence:
    """画面のハートビートと処理中の数(自動終了の判断に使う)。"""

    def __init__(self) -> None:
        self.last_seen = time.monotonic()
        self.ever_seen = False
        self.busy = 0
        self.lock = threading.Lock()

    def touch(self) -> None:
        with self.lock:
            self.last_seen = time.monotonic()
            self.ever_seen = True


def create_app(token: str | None = None) -> Flask:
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
        if host not in ("127.0.0.1", "localhost"):
            abort(403)
        path = request.path
        if path.startswith(TOKEN_PREFIXES) and path not in OPEN_PATHS:
            tok = request.headers.get("X-Tool-Token") or request.args.get("t")
            if tok != app.config["TOKEN"]:
                return jsonify({"error": {"code": "token", "message": "この画面は無効になりました。画面を読み込み直してください。"}}), 401
        pres: Presence = app.config["PRESENCE"]
        if path.startswith("/api/") and path not in OPEN_PATHS:
            pres.touch()
        with pres.lock:
            pres.busy += 1
        return None

    @app.teardown_request
    def _done(exc: BaseException | None) -> None:
        pres: Presence = app.config["PRESENCE"]
        with pres.lock:
            pres.busy = max(0, pres.busy - 1)

    @app.after_request
    def _after(resp: Any) -> Any:
        if request.path == "/api/plate/image" and resp.status_code in (200, 304):
            pass    # 画像検査の画像はブラウザに置いてよい(URL に更新時刻が入る)
        elif request.path.startswith(("/api/", "/report/")):
            resp.headers["Cache-Control"] = "no-store"
        else:
            resp.headers["Cache-Control"] = resp.headers.get("Cache-Control", "no-cache")
        ms = int((time.monotonic() - getattr(g, "t0", time.monotonic())) * 1000)
        if request.path.startswith(("/api/", "/report/")) and request.path not in ("/api/alive", "/api/health"):
            log.info("%s %s → %s (%dms)", request.method, request.path, resp.status_code, ms, extra={"op": g.get("op", "")})
        return resp

    @app.errorhandler(ApiError)
    def _api_error(e: ApiError) -> Any:
        log.info("断り %s %s「%s」", request.path, e.code, e.message, extra={"op": g.get("op", "")})
        return jsonify({"error": {"code": e.code, "message": e.message}}), e.status

    @app.errorhandler(Exception)
    def _unexpected(e: Exception) -> Any:
        from werkzeug.exceptions import HTTPException
        if isinstance(e, HTTPException):
            return e
        ref = g.get("op", "")
        log.error("想定外のエラー %s\n%s", request.path, traceback.format_exc(), extra={"op": ref})
        msg = f"処理中にエラーが起きました(エラー番号 {ref})。{e}"
        if request.path.startswith("/api/"):
            return jsonify({"error": {"code": "unexpected", "message": msg}}), 500
        return f"<p>{msg}</p>", 500

    from .routes import register
    register(app)
    return app
