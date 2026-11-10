"""死活確認・ハートビート・終了。"""
from __future__ import annotations

import os
import threading
import time

from flask import Blueprint, current_app, jsonify, request

from inspection_tool import config, idle_exit
from inspection_tool.logging_utils import get_logger

bp = Blueprint("system", __name__)
log = get_logger("system")
STARTED = time.time()
SHUTDOWN_DELAY_SEC = 0.5     # 応答を返してから止める


@bp.get("/api/health")
def health():
    """多重起動の判定(launch_guard)が、同じツール(app_id)か・同じ版かを見る。"""
    return jsonify({"app_id": config.app_info().get("app_id"), "version": config.version(),
                    "pid": os.getpid(), "uptime_sec": int(time.time() - STARTED), "ready": True})


def _number(v) -> float:
    try:
        return max(0.0, float(v))
    except (TypeError, ValueError):
        return 0.0


@bp.post("/api/alive")
def alive():
    """画面の心拍。**トークンは要らない**(sendBeacon はヘッダを付けられない。業務データも返さない)。

    本文: screen_id(タブの番号)と、次のどれか
        leaving=true   … タブを閉じた(猶予のあとで終わる。そのあいだに心拍が戻れば取り消し)
        resumed=true   … 表に戻った・スリープから戻った(gap_ms は止まっていた長さ)
        visible=false  … 裏に回った(心拍が途切れても落とさない)
        それ以外       … ふつうの心拍
    返す token_ok は、ヘッダのトークンがいまのプロセスのものか(ツールが起動し直されていれば false)。
    version は動いている版、file_version はツールのフォルダの版(違えば、画面が「起動し直してください」と出す)。
    """
    body = request.get_json(silent=True, force=True) or {}
    tok = request.headers.get("X-Tool-Token")
    # 動いている版と、いまツールのフォルダにある版(上書きしたのに古いほうが動いている、を画面で知らせる)
    out = {"ok": True, "watching": False, "version": current_app.config.get("VERSION", ""),
           "file_version": config.version()}
    if tok is not None:
        out["token_ok"] = tok == current_app.config["TOKEN"]
    watch = idle_exit.get()
    if watch is None:
        return jsonify(out)
    out["watching"] = True
    screen = str(body.get("screen_id") or "")
    if body.get("leaving"):
        watch.leaving(screen)
    elif body.get("resumed"):
        watch.resumed(screen, gap_sec=_number(body.get("gap_ms")) / 1000,
                      visible=body.get("visible") is not False)
    elif body.get("visible") is False:
        watch.hidden(screen)
    else:
        watch.beat(screen, visible=True if body.get("visible") else None)
    return jsonify(out)


def _call_stop(stop, reason: str) -> None:
    try:
        stop(reason)
    except TypeError:                   # 理由を受け取らない止め方(テストなど)
        stop()


@bp.post("/api/shutdown")
def shutdown():
    """「終了」ボタン・古い版の入れ替え。応答を返してから止める。

    ほかに処理中の要求があれば止めずに 409(force=true で呼び直すと止める)。
    書き込みの途中で終わると、帳票が中途半端に残るため。
    """
    force = bool((request.get_json(silent=True) or {}).get("force"))
    pres = current_app.config["PRESENCE"]
    with pres.lock:
        others = pres.busy - 1          # この要求のぶんを除く
    if others > 0 and not force:
        return jsonify({"error": {"code": "busy", "message": "処理中の操作があります。終わるのを待ってから終了してください。"}}), 409
    if not current_app.config.get("ALLOW_SHUTDOWN", True):
        return jsonify({"ok": True, "stopped": False})
    stop = current_app.config.get("STOP")
    log.info("終了の要求を受け付けました(force=%s)", force)
    if stop is None:                    # start_app を通さずに立てたとき
        def stop() -> None:
            os._exit(0)
    reason = "古い版の入れ替え・stop.bat" if request.headers.get("X-Screen-Id") is None else "画面の「終了」"
    threading.Timer(SHUTDOWN_DELAY_SEC, lambda: _call_stop(stop, reason)).start()
    return jsonify({"ok": True, "stopped": True})
