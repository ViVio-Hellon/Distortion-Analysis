"""起動: 127.0.0.1 で画面を出し、ブラウザを開く。

    python start_app.py              … ふだんの起動(Start.vbs から)
    python start_app.py --check      … 必要なものがそろっているか確認だけ
    python start_app.py --no-browser … ブラウザを開かない

自動終了: 画面からのハートビート(20秒ごと)が止まってから一定時間(config/app.json の
idle_exit_seconds、既定 600 秒)たち、処理中の要求がなければ終わる。PC のスリープ明けは数え直す。
同じ PC で二重に起動したときは、空いているポートを探さず「もう動いています」と画面を開く。
"""
from __future__ import annotations

import argparse
import os
import socket
import sys
import threading
import time
import webbrowser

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
    return problems


def port_in_use(host: str, port: int) -> bool:
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.settimeout(0.5)
        return s.connect_ex((host, port)) == 0


def watch_idle(app, idle_sec: int) -> None:
    pres = app.config["PRESENCE"]
    last_wall, last_mono = time.time(), time.monotonic()
    while True:
        time.sleep(5)
        wall, mono = time.time(), time.monotonic()
        if abs((wall - last_wall) - (mono - last_mono)) > 30:   # スリープ明け
            pres.touch()
        last_wall, last_mono = wall, mono
        with pres.lock:
            idle = time.monotonic() - pres.last_seen
            busy = pres.busy
        if pres.ever_seen and busy == 0 and idle > idle_sec:
            from inspection_tool.logging_utils import get_logger
            get_logger("start").info("画面が閉じられて %d 秒たったので終了します", int(idle))
            os._exit(0)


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

    from waitress import create_server
    from app import create_app
    from inspection_tool import config
    info = config.app_info()
    host, port = info.get("host", "127.0.0.1"), int(info.get("port", 8733))
    url = f"http://{host}:{port}/"
    if port_in_use(host, port):
        if not args.no_browser:
            webbrowser.open(url)
        print("もう動いています:", url)
        return 0
    app = create_app()
    srv = create_server(app, host=host, port=port, threads=8, ident="aim-inspection")
    threading.Thread(target=watch_idle, args=(app, int(info.get("idle_exit_seconds", 600))), daemon=True).start()
    if not args.no_browser:
        threading.Timer(1.0, lambda: webbrowser.open(url)).start()
    print("起動しました:", url)
    srv.run()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
