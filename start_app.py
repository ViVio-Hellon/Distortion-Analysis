"""起動: 127.0.0.1 で画面を出し、ブラウザを開く。

    python start_app.py              … ふだんの起動(Start.vbs から)
    python start_app.py --check      … 必要なものがそろっているか確認だけ
    python start_app.py --no-browser … ブラウザを開かない

多重起動: data/runtime/app.lock を O_EXCL で取る。取れなければ動いているほうの画面を開く
          (版が違えば古いほうを止めて起動し直す)。くわしくは inspection_tool/launch_guard.py
自動終了: タブを閉じたら 8 秒、合図なしに画面が消えたら idle_exit_seconds(既定 600 秒)で終わる。
          裏に回った画面・処理中の要求があるうちは落とさない。PC のスリープ明けは待ち直す
          (inspection_tool/idle_exit.py)。
"""
from __future__ import annotations

import argparse
import os
import signal
import sys
import threading
import time
import webbrowser
from typing import Optional

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)


def check() -> list[str]:
    problems = []
    if sys.version_info < (3, 9):
        problems.append(f"Python 3.9 以上が必要です(いま {sys.version.split()[0]})")
    for mod, name in (("flask", "Flask"), ("waitress", "waitress")):
        try:
            __import__(mod)
        except ImportError:
            problems.append(f"{name} が入っていません")
    try:
        from inspection_tool import config
        d = config.data_dir()
        test = os.path.join(d, ".write_test")
        with open(test, "w") as f:
            f.write("ok")
        os.remove(test)
    except OSError as e:
        problems.append(f"データフォルダに書き込めません: {e}")
    if not problems:
        problems += static_problems()
    return problems


def static_problems(app=None) -> list[str]:
    """画面の部品(JavaScript)を、ブラウザが読める種類で返せるか(PC のレジストリに左右されないか)。"""
    try:
        if app is None:
            from app import create_app
            app = create_app()
        with app.test_client() as c:
            r = c.get("/static/js/app.js", headers={"Host": "127.0.0.1"})
            typ, code = r.headers.get("Content-Type", ""), r.status_code
            r.close()
        if code != 200 or "javascript" not in typ:
            return [f"画面の部品を正しい種類で返せません(/static/js/app.js → {code} {typ})"]
    except Exception as e:  # noqa: BLE001 - 確かめられないことは知らせる
        return [f"画面の部品を確かめられません: {e}"]
    return []


EXIT_WAIT_SEC = 6.0          # 停止を頼んでから待ち受けが終わるのを待つ上限。過ぎたら確実に落とす
STOP_DRAIN_SEC = 3.0         # 処理中の要求が返し終わるのを待つ長さ


class AppServer:
    """waitress の待ち受け。止めるときは残った接続まで閉じる(python-web-tools の AppServer と同じ)。

    waitress の受付の輪は、つながったままの接続(ブラウザの keep-alive)が 1 本でもあると回り続ける。
    待ち受けのソケットだけ閉じても Python が残り、次の起動が「もう動いています」と古いほうに合流してしまう。
    """

    def __init__(self, app, host: str, port: int) -> None:
        from waitress import create_server
        self.app = app
        self.host, self.port = host, port
        self.url = f"http://{host}:{port}/"
        self._server = create_server(app, host=host, port=port, threads=16, ident="aim-inspection")
        self._lock = threading.Lock()
        self._stop_requested = False
        self.stop_reason = ""

    def run_in_background(self) -> threading.Thread:
        t = threading.Thread(target=self._run, name="waitress", daemon=True)
        t.start()
        return t

    def _run(self) -> None:
        try:
            self._server.run()
        except Exception as e:  # noqa: BLE001 - 止めたあとの後始末で出ることがある
            if not self._stop_requested:
                raise
            log().debug("待ち受けの終わりで: %s", e)

    @property
    def stop_requested(self) -> bool:
        return self._stop_requested

    def stop(self, reason: str = "") -> None:
        """止める。2 回呼ばれても安全(画面の「終了」と自動終了が続けて来ることがある)。"""
        with self._lock:
            if self._stop_requested:
                return
            self._stop_requested = True
            self.stop_reason = reason or "停止の要求"
        log().info("停止します(%s)", self.stop_reason)
        server = self._server
        try:
            # 先に処理スレッドを畳み、返しかけの応答を出し切らせてからソケットを閉じる
            dispatcher = getattr(server, "task_dispatcher", None)
            if dispatcher is not None:
                dispatcher.shutdown(timeout=STOP_DRAIN_SEC)
            server.close()
            from waitress import wasyncore
            table = getattr(server, "_map", None)
            if table is None:
                table = getattr(server, "map", None)
            if table:
                left = len(table)
                wasyncore.close_all(table, ignore_all=True)
                log().info("残っていた接続を閉じました: %s本", left)
        except Exception as e:  # noqa: BLE001 - 停止は best effort
            log().warning("サーバの停止でエラー: %s", e)


def log():
    from inspection_tool.logging_utils import get_logger
    return get_logger("start")


def _hard_exit() -> None:
    """後始末をしてから確実に落とす(os._exit は finally を通らないので、ロックは先に消す)。"""
    import logging
    from inspection_tool import launch_guard, logging_utils
    log().warning("待ち受けが止まらないので、プロセスを終わらせます")
    logging_utils.write_record("終了", reason="止まらないので強制終了")
    launch_guard.remove_lock(owner_pid=os.getpid())
    logging.shutdown()
    os._exit(0)


def _hold_until_stopped(srv, thread) -> None:
    """待ち受けが終わるまで止まる。停止を頼んだあとは上限つきで待ち、終わらなければ落とす。"""
    while thread.is_alive():
        thread.join(timeout=0.5)
        if not srv.stop_requested:
            continue
        thread.join(timeout=EXIT_WAIT_SEC)
        if thread.is_alive():
            log().warning("待ち受けが %.0f秒 で終わらないので、プロセスを終了します", EXIT_WAIT_SEC)
            _hard_exit()
        return


def _log_start(srv, info: dict) -> None:
    """起動: 時刻・ツール名・版・PC・場所(動作ログと記録の両方)。"""
    import platform
    from inspection_tool import config, log_names, logging_utils
    detail = {"url": srv.url, "pid": os.getpid(), "python": platform.python_version(),
              "app_root": config.BASE_DIR, "data_dir": config.data_dir(), "log_dir": logging_utils.log_dir()}
    log().info("起動: %s 版 %s PC=%s %s", log_names.TOOL_NAME, config.version(), log_names.pc_name(),
               " ".join(f"{k}={v}" for k, v in detail.items()))
    if logging_utils.fallback_why:
        log().warning(logging_utils.fallback_why)
    try:                                   # 画面の部品の種類(PC のレジストリで .js が text/plain の PC があった)
        from app.routes.diag import registry_js_type
        bad = static_problems(srv.app)
        reg = registry_js_type()
        if bad:
            log().error("%s(レジストリの .js: %s)", bad[0], reg or "-")
        else:
            log().info("画面の部品の種類: text/javascript で返します(レジストリの .js: %s)", reg or "-")
        detail["registry_js"] = reg
    except Exception as e:  # noqa: BLE001
        log().warning("画面の部品の種類を確かめられませんでした: %s", e)
    logging_utils.write_record("起動", **detail)


def _log_end(srv, started: float) -> None:
    """終了: 時刻・理由・稼働時間。"""
    from inspection_tool import config, log_names, logging_utils
    up = time.monotonic() - started
    reason = getattr(srv, "stop_reason", "") or "待ち受けが終わった"
    log().info("終了: %s 版 %s (理由: %s / 稼働 %.0f分)", log_names.TOOL_NAME, config.version(), reason, up / 60)
    logging_utils.write_record("終了", reason=reason, uptime_sec=round(up))


def _open(url: str, open_browser: bool) -> None:
    if open_browser:
        webbrowser.open(url)


def _release() -> None:
    """起動をやめる・終わるときの片付け(待ち受けのロックと、同時起動の錠)。何度呼んでも安全。"""
    from inspection_tool import instance_lock, launch_guard
    launch_guard.remove_lock(owner_pid=os.getpid())
    instance_lock.release()


def _join(url: str, message: str, open_browser: bool, note: str = "") -> int:
    """自分は起動せず、動いているほうの画面を開く。"""
    _release()
    print(message, url, *([note] if note else []))
    _open(url, open_browser)
    return 0


def _claim(open_browser: bool) -> Optional[int]:
    """起動してよいか決めて、ロックを取る。起動しないなら戻り値(0/1)、起動するなら None。

    判定の順番(変えないこと。tests/test_launch.py・test_desktop.py・desktop_smoke.py が守る):
      1. 待ち受けのロック(app.lock)… 取れなければ、動いているほうに合流・古い版の入れ替え
      2. 同時起動の錠(instance.lock)… デスクトップ版が動いていれば止まる
      3. 前の置き場所(ツールのフォルダの data/)で動いている前の版を止め、データを写す
      4. ロックを書かない前の版が既定のポートで動いていれば合流する
    """
    from inspection_tool import config, instance_lock, launch_guard

    # 1. 多重起動の判定: まずロックを取る(取れなかった 2 つ目は合流する)
    while not launch_guard.try_acquire():
        guard = launch_guard.check_existing()
        if not guard.should_start:
            log().info("既存のツールに合流します: %s(%s)", guard.url, guard.reason)
            print("すでに起動しています。画面を開きます:", guard.url)
            _open(guard.url, open_browser)
            return 0                                   # ロックは取っていないので片付けない
        log().info("多重起動の判定: %s", guard.reason)

    # 2. デスクトップ版と同時に動かさない(OS のファイルロック。後から開いたほうが止まる)
    if not instance_lock.acquire(instance_lock.BROWSER):
        other = instance_lock.holder() or {}
        # ブラウザ版どうし(版の入れ替えで古いほうが終わる途中)なら少し待つ
        if other.get("kind") == instance_lock.DESKTOP or not instance_lock.acquire_wait(instance_lock.BROWSER, 8.0):
            _release()
            msg = instance_lock.busy_message(other.get("kind", ""), instance_lock.BROWSER)
            log().warning("起動しません: %s", msg.replace("\n", " "))
            instance_lock.show_message(msg)
            return 0

    # 3. データをツールのフォルダの外へ移した。前の置き場所で動いているものを止めてから写す
    legacy = launch_guard.stop_legacy()
    if not legacy.should_start:
        return _join(legacy.url, "前の版が動いています。画面を開きます:", open_browser, f"({legacy.reason})")
    moved = config.migrate_legacy()
    if moved:
        log().info("前の版のデータ(%s)を %s へ写しました", moved, config.data_dir())

    # 4. ロックを書かない前の版が動いていれば、同じ版ならそこへ合流する
    old = launch_guard.find_unlocked()
    if old:
        return _join(old, "すでに起動しています。画面を開きます:", open_browser)
    return None


def _serve():
    """待ち受けを立てる。立てられなければ戻り値 1(ロックは片付ける)。"""
    from inspection_tool import launch_guard
    port = launch_guard.pick_port()
    if port is None:
        print("NG: 使えるポートがありません(試した番号:", launch_guard.port_candidates(), ")")
        _release()
        return None
    from app import create_app
    app = create_app()
    srv = AppServer(app, launch_guard.host(), port)
    app.config["STOP"] = srv.stop
    return app, srv, port, srv.run_in_background()


def _run(app, srv, port: int, thread, info: dict, open_browser: bool) -> None:
    """待ち受けが始まってから: ロックにポートとトークンを書き、見張りを付けて、止まるまで待つ。"""
    from inspection_tool import idle_exit, launch_guard, logging_utils
    # 待ち受けが始まってからポートとトークンを書く(先に書くと、失敗したロックが残る)
    launch_guard.write_lock(port, app.config["TOKEN"])
    pres = app.config["PRESENCE"]
    idle_exit.install(lambda: srv.stop("自動終了(画面が閉じられた・放置)"), lambda: pres.busy > 0,
                      idle_sec=float(info.get("idle_exit_seconds", idle_exit.IDLE_SEC)))
    stop_watch = threading.Event()
    logging_utils.watch_running(stop_watch)          # 走ったままの処理(30秒・3分・10分)を知らせる
    try:   # 外から止められた(タスクの終了など)ときも、ロックを消してから終わる
        signal.signal(signal.SIGTERM, lambda *_a: srv.stop("外から停止(SIGTERM)"))
    except (ValueError, OSError):
        pass
    print("起動しました:", srv.url)
    _log_start(srv, info)
    _open(srv.url, open_browser)
    try:
        _hold_until_stopped(srv, thread)
    except KeyboardInterrupt:          # start.bat で Ctrl+C
        srv.stop("Ctrl+C")
        _hold_until_stopped(srv, thread)


def start(open_browser: bool = True) -> int:
    """ブラウザ版の起動: 起動してよいか決める → 待ち受けを立てる → 止まるまで動かす。

    ロックを取ったあとは、どこで終わっても _release() で片付ける(待ち受けのロックと同時起動の錠)。
    """
    from inspection_tool import config
    info = config.app_info()
    decided = _claim(open_browser)
    if decided is not None:
        return decided
    try:
        served = _serve()
    except BaseException:
        _release()
        raise
    if served is None:
        return 1
    app, srv, port, thread = served
    started = time.monotonic()
    try:
        _run(app, srv, port, thread, info, open_browser)
        return 0
    finally:
        _release()
        _log_end(srv, started)


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--check", action="store_true")
    ap.add_argument("--no-browser", action="store_true")
    args = ap.parse_args()
    problems = check()
    if args.check or problems:
        for p in problems:
            print("NG:", p)
        if not problems:
            print("OK: 起動できます")
        return 1 if problems else 0
    return start(open_browser=not args.no_browser)


if __name__ == "__main__":
    raise SystemExit(main())
