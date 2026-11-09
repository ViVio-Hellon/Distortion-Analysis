"""デスクトップ版(Tauri)からの入口 ── **ポートを使わない**(python-web-tools の bridge.py と同じ作り)

ブラウザ版(Start.vbs → start_app.py)は 127.0.0.1 のポートで待ち受け、ブラウザに繋いでもらう。
デスクトップ版では、窓を持つ外枠(Rust/Tauri、src-tauri/)がこのプロセスを子として起動し、
**標準入出力**で要求を渡す。ソケットは1つも開かない。

    外枠(Rust) ──標準入力──▶ bridge.py ──▶ Flask アプリ(WSGI として呼ぶだけ)
               ◀──標準出力──

【やりとりの形】1件 = 見出し1行(JSON)+ 本文(見出しの `len` バイト)

    要求  {"id": 7, "method": "POST", "path": "/api/x", "query": "a=1", "headers": [[k, v], ...], "len": 12}\\n<本文>
    応答  {"id": 7, "status": 200, "headers": [[k, v], ...], "len": 345}\\n<本文>
    知らせ {"event": "started" | "quit" | "fatal", ...}\\n        (本文なし)

本文を JSON に埋めない(base64 にしない)のは、写真や Excel を余計な変換なしで返すため。

【標準出力を守る】やりとりに使う標準出力へ、ほかの誰かが1文字でも書くと以降すべてずれる。
最初に本物の標準出力を別に取っておき、記述子 1 は標準エラーへ付け替える。

【同時起動】ブラウザ版との取り合いは外枠が OS のロック(runtime/instance.lock)で防ぐ。
ここでは、ロックを使わない前の版(1.4.8 以前)のブラウザ版が動いていないかも確かめる。
"""
from __future__ import annotations

import io
import json
import os
import sys
import threading
import time
from concurrent.futures import ThreadPoolExecutor
from typing import Any, BinaryIO, Callable, Optional

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

WORKERS = 8                                   # 同時に捌く要求(操作・写真・3D の部品が同時に来る)
MAX_BODY = 512 * 1024 * 1024                  # 外枠(src-tauri/src/bridge.rs の MAX_BODY)と同じ
DEFAULT_HOST = "app.localhost"                # Windows(WebView2)の宛先。Linux は app://localhost
STOP_REQUEST = "desktop_stop.request"         # stop.bat が置く「止まって」の印(runtime/ の中)
STOP_POLL_SEC = 1.0


# ==================================================================
# やりとりの形
# ==================================================================
def read_frame(stream: BinaryIO) -> Optional[tuple[dict, bytes]]:
    """1件読む。相手が閉じたら None。壊れた見出し・途中で終わった本文は ValueError / EOFError。"""
    line = stream.readline()
    if not line:
        return None
    head = json.loads(line.decode("utf-8"))
    size = int(head.get("len", 0) or 0)
    if size < 0 or size > MAX_BODY:
        raise ValueError(f"本文の長さが不正です: {size}")
    body = b""
    while len(body) < size:
        chunk = stream.read(size - len(body))
        if not chunk:
            raise EOFError("本文の途中で終わりました")
        body += chunk
    return head, body


class FrameWriter:
    """応答と知らせを書く。**1件ずつ丸ごと**書く(複数のスレッドから来る)。"""

    def __init__(self, stream: BinaryIO) -> None:
        self._stream = stream
        self._lock = threading.Lock()

    def write(self, head: dict, body: bytes = b"") -> None:
        head = dict(head)
        if body or "id" in head:
            head["len"] = len(body)
        data = json.dumps(head, ensure_ascii=False).encode("utf-8") + b"\n" + body
        with self._lock:
            self._stream.write(data)
            self._stream.flush()

    def event(self, name: str, **fields: Any) -> None:
        self.write({"event": name, **fields})


def call_wsgi(app: Callable, head: dict, body: bytes) -> tuple[int, list, bytes]:
    """要求1件を WSGI アプリに渡して、応答を丸ごと返す。"""
    from werkzeug.datastructures import Headers
    from werkzeug.test import EnvironBuilder

    headers = Headers([(str(k), str(v)) for k, v in head.get("headers", [])])
    host = headers.get("Host") or DEFAULT_HOST
    builder = EnvironBuilder(path=head.get("path") or "/", method=(head.get("method") or "GET").upper(),
                             query_string=head.get("query") or "", headers=headers, base_url=f"http://{host}",
                             input_stream=io.BytesIO(body), content_length=len(body))
    try:
        environ = builder.get_environ()
    finally:
        builder.close()
    environ["REMOTE_ADDR"] = "127.0.0.1"
    captured: dict[str, Any] = {}

    def start_response(status: str, response_headers: list, exc_info=None):
        captured["status"] = int(status.split(" ", 1)[0])
        captured["headers"] = [[k, v] for k, v in response_headers]
        return lambda data: captured.setdefault("written", []).append(data)

    result = app(environ, start_response)
    try:
        chunks = list(captured.pop("written", [])) + [c for c in result]
    finally:
        close = getattr(result, "close", None)
        if close is not None:
            close()
    return captured.get("status", 500), captured.get("headers", []), b"".join(chunks)


def _protect_stdout() -> BinaryIO:
    """本物の標準出力を取っておき、記述子 1 は標準エラーへ向ける。"""
    proto = os.fdopen(os.dup(sys.stdout.fileno()), "wb", buffering=0)
    sys.stdout.flush()
    os.dup2(sys.stderr.fileno(), sys.stdout.fileno())
    sys.stdout = sys.stderr
    return proto


# ==================================================================
# 受け付け(待ち受けの代わり)
# ==================================================================
class BridgeServer:
    def __init__(self, app, writer: FrameWriter, reader: BinaryIO) -> None:
        self.app = app
        self.writer = writer
        self.reader = reader
        self.stop_reason = ""
        self._stopped = threading.Event()
        self._lock = threading.Lock()

    def stop(self, reason: str = "") -> None:
        """終わってよいことを外枠へ知らせる。外枠が窓を閉じ、標準入力を閉じて終わる。"""
        with self._lock:
            if self._stopped.is_set():
                return
            self._stopped.set()
            self.stop_reason = reason or "停止の要求"
        try:
            self.writer.event("quit", reason=self.stop_reason)
        except (BrokenPipeError, OSError):
            pass

    def watch_stop_request(self, path: str) -> None:
        """stop.bat が置いた印を見て止まる(デスクトップ版はポートが無いので、ファイルで頼む)。"""
        def loop() -> None:
            while not self._stopped.wait(STOP_POLL_SEC):
                if os.path.exists(path):
                    try:
                        os.remove(path)
                    except OSError:
                        pass
                    self.stop("stop.bat")
        threading.Thread(target=loop, name="stop-request", daemon=True).start()

    def serve(self, log) -> None:
        pool = ThreadPoolExecutor(max_workers=WORKERS, thread_name_prefix="bridge")

        def answer(head: dict, body: bytes) -> None:
            try:
                status, headers, data = call_wsgi(self.app.wsgi_app, head, body)
            except Exception as exc:  # noqa: BLE001 - 1件の失敗で止めない
                log.exception("要求を処理できませんでした: %s", head.get("path"))
                status, headers = 500, [["Content-Type", "text/plain; charset=utf-8"]]
                data = f"内部エラー: {exc}".encode("utf-8")
            try:
                self.writer.write({"id": head.get("id"), "status": status, "headers": headers}, data)
            except (BrokenPipeError, OSError):
                pass

        log.info("外枠からの要求を受け付けます(ポートは使いません)")
        self.writer.event("started")
        try:
            while True:
                try:
                    frame = read_frame(self.reader)
                except (ValueError, EOFError) as exc:
                    log.error("要求を読めませんでした: %s", exc)
                    break
                if frame is None:
                    log.info("外枠が閉じました")
                    break
                pool.submit(answer, *frame)
        finally:
            pool.shutdown(wait=True)
            self._stopped.set()


def browser_running() -> Optional[str]:
    """ブラウザ版が動いていれば、その画面の URL(ロックを使わない前の版も見つける)。"""
    from inspection_tool import launch_guard
    info = launch_guard.read_lock()
    if info is None or not info.port:
        return None
    if not launch_guard.is_process_alive(info.pid):
        return None
    return info.url if launch_guard.is_our_app(launch_guard.probe_health(info.port, timeout=1.0)) else None


def main() -> int:
    proto = _protect_stdout()
    writer = FrameWriter(proto)
    started = time.monotonic()
    try:
        from inspection_tool import config, instance_lock, log_names, logging_utils
        from inspection_tool.logging_utils import get_logger
        log = get_logger("bridge")
        if browser_running():
            msg = instance_lock.busy_message(instance_lock.BROWSER, instance_lock.DESKTOP)
            log.warning("起動しません: %s", msg.replace("\n", " "))
            writer.event("fatal", message=msg.split("\n")[0], hint=msg.split("\n", 1)[-1],
                         log_dir=logging_utils.log_dir())
            return 1
        instance_lock.write_info(instance_lock.DESKTOP)
        from app import create_app
        app = create_app(os.environ.get("AIM_TOOL_TOKEN") or None)
        app.config["BRIDGE"] = True
        srv = BridgeServer(app, writer, sys.stdin.buffer)
        app.config["STOP"] = srv.stop
        stop_file = os.path.join(instance_lock.runtime_dir(), STOP_REQUEST)
        try:
            os.remove(stop_file)                          # 前の回の残り
        except OSError:
            pass
        srv.watch_stop_request(stop_file)
        log.info("起動: %s 版 %s PC=%s デスクトップ版 pid=%s exe=%s data_dir=%s", log_names.TOOL_NAME,
                 config.version(), log_names.pc_name(), os.getpid(), os.environ.get("AIM_TOOL_EXE_PID", "-"),
                 config.data_dir())
        logging_utils.write_record("起動", edition="desktop", pid=os.getpid(), data_dir=config.data_dir(),
                                   log_dir=logging_utils.log_dir())
    except Exception as exc:  # noqa: BLE001 - 理由を外枠へ渡す
        writer.event("fatal", message=f"起動できません: {exc}", hint="ログを確認してください。", log_dir="")
        return 1
    try:
        srv.serve(log)
    finally:
        up = time.monotonic() - started
        log.info("終了: デスクトップ版 (理由: %s / 稼働 %.0f分)", srv.stop_reason or "外枠が閉じた", up / 60)
        logging_utils.write_record("終了", edition="desktop", reason=srv.stop_reason or "外枠が閉じた",
                                   uptime_sec=round(up))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
