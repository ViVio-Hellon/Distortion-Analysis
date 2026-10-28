"""死活確認・ハートビート・終了。"""
from __future__ import annotations

import os
import threading
import time

from flask import Blueprint, current_app, jsonify

from inspection_tool import config

bp = Blueprint("system", __name__)
STARTED = time.time()


@bp.get("/api/health")
def health():
    return jsonify({"app_id": config.app_info().get("app_id"), "version": config.version(),
                    "pid": os.getpid(), "uptime_sec": int(time.time() - STARTED), "ready": True})


@bp.post("/api/alive")
def alive():
    current_app.config["PRESENCE"].touch()
    return jsonify({"ok": True})


@bp.post("/api/shutdown")
def shutdown():
    """「終了」ボタン。応答を返してから止める。"""
    def _stop() -> None:
        time.sleep(0.5)
        os._exit(0)
    if current_app.config.get("ALLOW_SHUTDOWN", True):
        threading.Thread(target=_stop, daemon=True).start()
    return jsonify({"ok": True})
