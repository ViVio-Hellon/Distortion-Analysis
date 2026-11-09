"""このツールの停止(stop.bat から)。python-web-tools の process_manager と同じ作り。

**このツールだけを止める。** 同じ PC で動く別の Python アプリは巻き添えにしない。

    1. まずツール自身へ終了を頼む(POST /api/shutdown。トークンはロックファイルから読む)
    2. 待ち受けが閉じただけでなく、**プロセスが消えるまで**確かめる
       (残った Python はフォルダを掴んだままで、版の入れ替えでフォルダを消せない)
    3. 応答しないときだけ、記録した PID で止める。その前に、その PID が本当にこのツールかを
       コマンドラインで確かめる(python.exe をプロセス名で一括終了することはしない)

ほかの操作が処理中なら止めずに知らせる(--force で中断して止める)。

    python process_manager.py            止める
    python process_manager.py --force    処理中でも止める
    python process_manager.py --status   動いているか見るだけ

戻り値(stop.bat もそのまま返す): 0 = 止めた・動いていない / 1 = 止められなかった / 2 = 処理中なので止めなかった
"""
from __future__ import annotations

import argparse
import json
import os
import signal
import sys
import time
import urllib.error

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

from inspection_tool import config  # noqa: E402
from inspection_tool import launch_guard as lg  # noqa: E402
from inspection_tool.logging_utils import get_logger  # noqa: E402

log = get_logger("process_manager")

GRACEFUL_WAIT_SEC = 10.0     # 終了を頼んでから、プロセスが消えるのを待つ上限(ツール側は最大 6 秒で必ず落ちる)
FORCE_WAIT_SEC = 5.0         # PID で止めたあと、消えるのを待つ上限


class StopResult:
    def __init__(self) -> None:
        self.stopped = False
        self.method = ""
        self.message = ""
        self.busy = False

    def __str__(self) -> str:
        return f"[{'済' if self.stopped else '--'}] {self.message}"


def status() -> dict | None:
    info = lg.read_lock()
    if info is None:
        return None
    health = lg.probe_health(info.port)
    if not lg.is_our_app(health):
        return None
    health["_lock"] = {"pid": info.pid, "port": info.port, "app_root": info.app_root,
                       "started": time.strftime("%Y/%m/%d %H:%M:%S", time.localtime(info.started_at))}
    return health


DESKTOP_WAIT_SEC = 15.0      # デスクトップ版に止まってと頼んでから、錠が外れるのを待つ上限


def stop_desktop() -> StopResult | None:
    """デスクトップ版が動いていれば止める(ポートが無いので印のファイルで頼む)。動いていなければ None。"""
    from inspection_tool import instance_lock as il
    other = il.holder()
    if not other or other.get("kind") != il.DESKTOP:
        return None
    res = StopResult()
    path = os.path.join(il.runtime_dir(), "desktop_stop.request")
    with open(path, "w", encoding="utf-8") as f:
        f.write(time.strftime("%Y/%m/%d %H:%M:%S"))
    log.info("デスクトップ版に終了を頼みました")
    deadline = time.monotonic() + DESKTOP_WAIT_SEC
    while time.monotonic() < deadline:
        if not il.held_by_other():
            res.stopped, res.method, res.message = True, "desktop", "デスクトップ版を終了しました"
            return res
        time.sleep(0.3)
    try:
        os.remove(path)
    except OSError:
        pass
    res.message = ("デスクトップ版が終了しません。窓を閉じてください"
                   "(閉じられなければタスクマネージャーで「AIM検査データツール」を終了)")
    return res


def stop(*, force: bool = False) -> StopResult:
    desk = stop_desktop()
    if desk is not None:
        return desk
    res = StopResult()
    info = lg.read_lock()
    if info is None:
        res.stopped, res.method, res.message = True, "none", "起動していません"
        return res
    health = lg.probe_health(info.port)
    if not lg.is_our_app(health):
        if lg.is_process_alive(info.pid):
            return _stop_by_pid(info, res, force=force)
        lg.remove_lock(expect=info)
        res.stopped, res.method, res.message = True, "stale-lock", "動いていませんでした(残っていたロックを片付けました)"
        return res

    asked = _request_shutdown(info.port, info.token, force=force)
    if asked.get("busy"):
        res.busy = True
        res.message = f"止めませんでした: {asked.get('message') or '処理中の操作があります'}\n    中断して止めるには --force を付けてください"
        return res
    if asked.get("ok") and _wait_gone(info.port, GRACEFUL_WAIT_SEC) and _wait_pid_gone(info.pid, GRACEFUL_WAIT_SEC):
        lg.remove_lock(expect=info)
        res.stopped, res.method, res.message = True, "graceful", "正常に終了しました"
        return res
    return _stop_by_pid(info, res, force=force)


def _request_shutdown(port: int, token: str, *, force: bool) -> dict:
    headers = {"Content-Type": "application/json"}
    if token:
        headers["X-Tool-Token"] = token
    try:
        with lg.local_request(f"http://127.0.0.1:{port}/api/shutdown", timeout=5,
                              data=json.dumps({"force": force}).encode("utf-8"), headers=headers) as r:
            payload = json.loads(r.read().decode("utf-8"))
            return {"ok": bool(payload.get("stopped"))}
    except urllib.error.HTTPError as e:
        if e.code == 409:
            try:
                payload = json.loads(e.read().decode("utf-8"))
            except Exception:  # noqa: BLE001
                payload = {}
            return {"ok": False, "busy": True, "message": (payload.get("error") or {}).get("message", "")}
        log.info("停止要求は %s で断られました。PID で止めます", e.code)
        return {"ok": False}
    except (urllib.error.URLError, OSError, ValueError) as e:
        log.info("停止要求を送れませんでした(%s)。PID で止めます", e)
        return {"ok": False}


def _looks_like_ours(info: lg.LockInfo) -> bool:
    """コマンドラインにこのツールの置き場所(または start_app.py)が入っているか。取れなければ止めない。"""
    cmd = lg.process_command_line(info.pid)
    if not cmd:
        log.warning("pid=%s のコマンドラインを取得できませんでした", info.pid)
        return False
    norm = cmd.replace("\\", "/").lower()
    root = (info.app_root or config.BASE_DIR).replace("\\", "/").lower()
    if root:                                    # ほかのツールの start_app.py を止めないよう、置き場所で見る
        return root in norm
    return "start_app.py" in norm


def _stop_by_pid(info: lg.LockInfo, res: StopResult, *, force: bool) -> StopResult:
    if not lg.is_process_alive(info.pid):
        lg.remove_lock(expect=info)
        res.stopped, res.method, res.message = True, "already-gone", "すでに終了していました"
        return res
    if not _looks_like_ours(info):
        # PC の再起動などで pid が別のプログラムに使い回された。そのプログラムは止めず、残ったロックだけ片付ける
        log.info("pid=%s はこのツールではありません(番号の使い回し)。残ったロックを片付けます", info.pid)
        lg.remove_lock(expect=info)
        res.stopped, res.method = True, "stale-lock"
        res.message = "動いていませんでした(残っていたロックを片付けました。Start.vbs で起動できます)"
        return res
    log.info("pid=%s を止めます", info.pid)
    try:
        os.kill(info.pid, signal.SIGTERM)       # Windows では TerminateProcess
    except OSError as e:
        res.message = f"止められませんでした: {e}"
        return res
    if _wait_pid_gone(info.pid, FORCE_WAIT_SEC):
        lg.remove_lock(expect=info)
        res.stopped, res.method, res.message = True, "sigterm", "終了しました"
        return res
    if not force:
        res.message = "終了の要求に応じません。強制的に止めるには --force を付けてください"
        return res
    try:
        os.kill(info.pid, getattr(signal, "SIGKILL", signal.SIGTERM))
    except OSError as e:
        res.message = f"強制終了できませんでした: {e}"
        return res
    if not _wait_pid_gone(info.pid, FORCE_WAIT_SEC):
        res.message = f"強制終了を頼みましたが pid {info.pid} がまだ残っています。タスクマネージャーで python / pythonw を確かめてください"
        return res
    lg.remove_lock(expect=info)
    res.stopped, res.method, res.message = True, "sigkill", "強制終了しました"
    return res


def _wait_gone(port: int, timeout: float) -> bool:
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        if lg.probe_health(port, timeout=0.3) is None:
            return True
        time.sleep(0.2)
    return False


def _wait_pid_gone(pid: int, timeout: float) -> bool:
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        if not lg.is_process_alive(pid):
            return True
        time.sleep(0.2)
    return False


def main(argv: list[str] | None = None) -> int:
    ap = argparse.ArgumentParser(description="AIM検査データツールを止める")
    ap.add_argument("--force", action="store_true", help="処理中の操作があっても止める")
    ap.add_argument("--status", action="store_true", help="動いているか見るだけ")
    args = ap.parse_args(argv)
    if args.status:
        from inspection_tool import instance_lock as il
        other = il.holder()
        if other and other.get("kind") == il.DESKTOP:
            print(f"[稼働] デスクトップ版 pid={other.get('pid')} 起動={other.get('at')}")
            return 0
        h = status()
        if h is None:
            print("[--] 起動していません")
        else:
            lk = h["_lock"]
            print(f"[稼働] pid={lk['pid']} port={lk['port']} 版={h.get('version')} 起動={lk['started']}")
        return 0
    res = stop(force=args.force)
    print(res)
    if res.stopped:
        return 0
    return 2 if res.busy else 1


if __name__ == "__main__":
    raise SystemExit(main())
