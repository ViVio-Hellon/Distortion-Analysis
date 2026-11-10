"""多重起動対策(python-web-tools の launch_guard と同じ作り)。

【決まり】
- 起動したら最初にロック `data/runtime/app.lock` を **O_CREAT | O_EXCL で作る**。
  「あるか見てから作る」のではなく「作れたか」で決めるので、続けて 2 回押しても 2 つ目は必ず外れる。
- 外れた 2 つ目は、ロックの中身(pid・ポート・版)を見て決める:
    ・ロックの pid が居ない          … 死んだロック。掃除して起動する
    ・1 つ目がまだ立ち上がり中(port=0) … ポートが決まるまで最大 20 秒待って、その画面を開く
    ・/api/health が自分(app_id)でない … pid の使い回し。掃除して起動する
    ・同じ版                         … その画面を開くだけ(合流)
    ・違う版                         … 古いほうに終了を頼み(処理中なら断られる)、終わったら起動し直す
- ロックを消すのは **自分のロック**(または読んだときと同じロック)のときだけ。
- 127.0.0.1 への問い合わせはプロキシを通さない(社内プロキシ設定があると繋がらないため)。

ロックには起動トークンも入る(違う版を止めるときに使う)。データフォルダは PC のローカルにあり、
読めるのはその PC の利用者だけ。悪意あるページはローカルのファイルを読めないので、トークンの守りは変わらない。
"""
from __future__ import annotations

import json
import os
import socket
import subprocess
import sys
import time
import urllib.error
import urllib.request
from dataclasses import asdict, dataclass
from typing import Optional

from . import config
from .logging_utils import get_logger

log = get_logger("launch_guard")

HEALTH_TIMEOUT_SEC = 1.5
STARTING_PORT = 0            # 起動中(まだポートが決まっていない)ロックの port
STARTING_WAIT_SEC = 20.0     # 起動中の 1 つ目を待つ上限
REPLACE_WAIT_SEC = 10.0      # 違う版が終わるのを待つ上限
PORT_TRIES = 10              # 既定のポートが他のアプリに使われていたら、続きの番号を試す数
CORRUPT_WAIT_SEC = 5.0      # 読めないロックを「書いている途中」とみなす長さ

_LOCAL_OPENER = urllib.request.build_opener(urllib.request.ProxyHandler({}))


@dataclass
class LockInfo:
    app_id: str
    pid: int
    port: int
    url: str
    started_at: float
    version: str = ""
    python: str = ""
    app_root: str = ""
    token: str = ""


@dataclass
class GuardResult:
    should_start: bool
    url: str = ""
    reason: str = ""


def app_id() -> str:
    return str(config.app_info().get("app_id", "nlm.aim-inspection"))


def host() -> str:
    return str(config.app_info().get("host", "127.0.0.1"))


def base_port() -> int:
    return int(config.app_info().get("port", 8733))


def lock_path() -> str:
    return os.path.join(config.data_dir(), "runtime", "app.lock")


# ---- ロックファイル ----
def _new_info(port: int, token: str = "") -> LockInfo:
    return LockInfo(app_id=app_id(), pid=os.getpid(), port=port,
                    url=f"http://{host()}:{port}/" if port else "", started_at=time.time(),
                    version=config.version(), python=sys.executable, app_root=config.BASE_DIR, token=token)


def try_acquire() -> bool:
    """割り込まれない形でロックを取る。取れたら True(まだポートは 0)。"""
    path = lock_path()
    os.makedirs(os.path.dirname(path), exist_ok=True)
    try:
        fd = os.open(path, os.O_CREAT | os.O_EXCL | os.O_WRONLY, 0o600)
    except FileExistsError:
        return False
    except OSError as e:
        log.warning("ロックを作れませんでした(%s): %s。守りなしで起動します", path, e)
        return True
    with os.fdopen(fd, "w", encoding="utf-8") as f:
        json.dump(asdict(_new_info(STARTING_PORT)), f, ensure_ascii=False, indent=2)
    log.info("ロックを取りました(pid=%s 起動中)", os.getpid())
    return True


def write_lock(port: int, token: str) -> LockInfo:
    """待ち受けが始まってから、ポートとトークンを書く(同じファイルを上書き)。"""
    info = _new_info(port, token)
    path = lock_path()
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(asdict(info), f, ensure_ascii=False, indent=2)
    try:
        os.chmod(path, 0o600)
    except OSError:
        pass
    log.info("ロックを書きました(pid=%s port=%s 版=%s)", info.pid, port, info.version)
    return info


def read_lock(path: Optional[str] = None) -> Optional[LockInfo]:
    """壊れていれば None(読めないことを理由に起動を止めない)。"""
    try:
        with open(path or lock_path(), encoding="utf-8") as f:
            raw = json.load(f)
        return LockInfo(**{k: raw[k] for k in LockInfo.__dataclass_fields__ if k in raw})
    except FileNotFoundError:
        return None
    except Exception as e:  # noqa: BLE001 - 壊れたロックは無視する
        log.warning("ロックを読めませんでした: %s", e)
        return None


def remove_lock(*, owner_pid: Optional[int] = None, expect: Optional[LockInfo] = None) -> bool:
    """ロックを消す。自分の(owner_pid)/読んだときと同じ(expect)ロックのときだけ。"""
    if owner_pid is not None or expect is not None:
        now = read_lock()
        if now is None:
            return False
        if owner_pid is not None and int(now.pid) != int(owner_pid):
            log.info("ロックは別のプロセス(pid=%s)のものなので消しません", now.pid)
            return False
        if expect is not None and (int(now.pid) != int(expect.pid)
                                   or float(now.started_at) != float(expect.started_at)):
            log.info("ロックが読んだあとに替わったので消しません")
            return False
    try:
        os.remove(lock_path())
        log.info("ロックを消しました")
        return True
    except FileNotFoundError:
        return False
    except OSError as e:
        log.warning("ロックを消せませんでした: %s", e)
        return False


# ---- プロセス・ポート ----
def is_process_alive(pid: int) -> bool:
    if pid <= 0:
        return False
    if os.name == "nt":
        try:
            out = subprocess.run(["tasklist", "/FI", f"PID eq {pid}", "/NH", "/FO", "CSV"],
                                 capture_output=True, text=True, timeout=5,
                                 creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        except (OSError, subprocess.SubprocessError) as e:
            log.warning("tasklist を実行できませんでした: %s", e)
            return True              # 分からないときは「生きている」に倒す
        return f'"{pid}"' in out.stdout
    try:
        os.kill(pid, 0)
    except ProcessLookupError:
        return False
    except PermissionError:
        return True
    return True


def process_command_line(pid: int) -> str:
    """そのPIDが何を実行しているか(停止前の確認。取れなければ空 → 呼び出し側は落とさない)。

    Python をプロセス名だけで一括終了しない(同じ PC の別の Python アプリを巻き添えにしない)。
    wmic は新しい Windows(11 24H2〜)には無いので、無ければ PowerShell で引く。
    """
    if pid <= 0:
        return ""
    if os.name == "nt":
        return _command_line_wmic(pid) or _command_line_powershell(pid)
    try:
        with open(f"/proc/{pid}/cmdline", "rb") as f:
            return f.read().replace(b"\0", b" ").decode("utf-8", "replace").strip()
    except OSError:
        return ""


def _command_line_wmic(pid: int) -> str:
    try:
        out = subprocess.run(["wmic", "process", "where", f"ProcessId={pid}", "get", "CommandLine", "/format:list"],
                             capture_output=True, text=True, timeout=5,
                             creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except (OSError, subprocess.SubprocessError) as e:
        log.info("wmic を実行できませんでした(PowerShell で引きます): %s", e)
        return ""
    for line in (out.stdout or "").splitlines():
        if line.startswith("CommandLine="):
            return line.split("=", 1)[1].strip()
    return ""


def _command_line_powershell(pid: int) -> str:
    script = f"(Get-CimInstance Win32_Process -Filter 'ProcessId={int(pid)}').CommandLine"
    try:
        out = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", script],
                             capture_output=True, text=True, timeout=15,
                             creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except (OSError, subprocess.SubprocessError) as e:
        log.warning("PowerShell でもコマンドラインを引けませんでした: %s", e)
        return ""
    return (out.stdout or "").strip()


def local_request(url: str, *, timeout: float, data: Optional[bytes] = None, headers: Optional[dict] = None):
    req = urllib.request.Request(url, data=data, headers=headers or {}, method="POST" if data is not None else "GET")
    return _LOCAL_OPENER.open(req, timeout=timeout)


def probe_health(port: int, *, timeout: float = HEALTH_TIMEOUT_SEC) -> Optional[dict]:
    """GET /api/health。応答しなければ None。"""
    try:
        with local_request(f"http://127.0.0.1:{port}/api/health", timeout=timeout) as res:
            return json.loads(res.read().decode("utf-8"))
    except (urllib.error.URLError, OSError, ValueError):
        return None


def is_our_app(health: Optional[dict]) -> bool:
    """同じアプリか。app_id を見ないと、たまたま同じポートの別アプリを自分と取り違える。"""
    return bool(health) and health.get("app_id") == app_id()


def is_port_free(port: int) -> bool:
    """待ち受けを始められるか。waitress と同じ条件で試す(Windows では SO_REUSEADDR を付けない。
    付けると使用中のポートまで奪えてしまう。Linux では waitress が付けるので、閉じた直後の TIME_WAIT を空きと見る)。"""
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        if os.name != "nt":
            s.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        try:
            s.bind((host(), port))
        except OSError:
            return False
    return True


def port_candidates() -> list[int]:
    p = base_port()
    return [p + i for i in range(PORT_TRIES)]


def pick_port() -> Optional[int]:
    for port in port_candidates():
        if is_port_free(port):
            return port
        log.info("ポート %s は使用中です", port)
    return None


def running(info: Optional[LockInfo], *, timeout: float = HEALTH_TIMEOUT_SEC) -> Optional[dict]:
    """ロックの持ち主が「このツールとして」動いていれば /api/health の中身。動いていなければ None。

    PID が居るだけでは信じない(PC の再起動で番号が別のプログラムに使い回される)。
    そのポートに問い合わせて、このツール(app_id)が答えたときだけ「動いている」とする。
    """
    if info is None or not info.port or not is_process_alive(info.pid):
        return None
    h = probe_health(info.port, timeout=timeout)
    return h if is_our_app(h) else None


def wait_port_closed(port: int, timeout: float) -> bool:
    """そのポートでこのツールが答えなくなるまで待つ。上限までに閉じれば True。"""
    deadline = time.monotonic() + timeout
    while time.monotonic() < deadline:
        if probe_health(port, timeout=0.3) is None:
            return True
        time.sleep(0.2)
    return False


def find_unlocked() -> Optional[str]:
    """ロックを書かない前の版が既定のポートで動いていないか。同じ版ならその URL。"""
    port = base_port()
    if is_port_free(port):
        return None
    h = probe_health(port)
    if is_our_app(h) and str(h.get("version", "")) == config.version():
        return f"http://{host()}:{port}/"
    return None


# ---- 既存インスタンスの判定 ----
def check_existing() -> GuardResult:
    info = read_lock()
    if info is None:
        try:
            age = time.time() - os.path.getmtime(lock_path())
        except OSError:
            return GuardResult(True, reason="ロックなし")
        if age < CORRUPT_WAIT_SEC:
            time.sleep(0.3)                     # 1 つ目がちょうど書いている途中
            return GuardResult(True, reason="ロックを書いている途中")
        log.warning("壊れたロックを掃除します")
        try:
            os.remove(lock_path())
        except OSError:
            pass
        return GuardResult(True, reason="壊れたロック")
    if not is_process_alive(info.pid):
        log.info("死んだロックを掃除します(pid=%s は居ません)", info.pid)
        remove_lock(expect=info)
        return GuardResult(True, reason=f"pid {info.pid} は居ない")
    if info.port == STARTING_PORT:
        return _wait_for_starting(info)
    health = probe_health(info.port)
    if not is_our_app(health):
        log.info("pid=%s は居るが port %s はこのツールではありません", info.pid, info.port)
        remove_lock(expect=info)
        return GuardResult(True, reason="ロックのプロセスは別物")
    running_ver, mine = str(health.get("version", "")), config.version()
    if running_ver and running_ver != mine:
        return _replace_stale(info, running_ver, mine)
    log.info("すでに起動しています(pid=%s port=%s 版=%s)。合流します", info.pid, info.port, running_ver)
    return GuardResult(False, url=info.url, reason="同じツールが起動中")


def _wait_for_starting(info: LockInfo) -> GuardResult:
    """1 つ目が立ち上がり中。待ってから合流する(「反応が無い」ともう一度押したとき)。"""
    log.info("1つ目が起動中です(pid=%s)。ポートが決まるのを待ちます", info.pid)
    deadline = time.monotonic() + STARTING_WAIT_SEC
    last = info
    while time.monotonic() < deadline:
        time.sleep(0.3)
        now = read_lock()
        if now is None:
            return GuardResult(True, reason="起動中だったロックが消えた")
        if now.port != STARTING_PORT:
            return GuardResult(False, url=now.url, reason="起動中だった1つ目に合流")
        last = now
        if not is_process_alive(now.pid):
            remove_lock(expect=now)
            return GuardResult(True, reason="起動中のプロセスが居なくなった")
    log.warning("1つ目が %.0f秒 で立ち上がりませんでした。引き継ぎます", STARTING_WAIT_SEC)
    remove_lock(expect=last)
    return GuardResult(True, reason="起動中のまま応答がない")


def _replace_stale(info: LockInfo, running_ver: str, mine: str) -> GuardResult:
    """違う版が動いている。終わらせてから立て直す(処理中なら止めずに合流)。"""
    log.warning("動いているのは別の版です(動作中=%s / ファイル=%s)。古いほうを終わらせます", running_ver, mine)
    if not request_shutdown(info.port, info.token):
        return GuardResult(False, url=info.url, reason=f"別の版({running_ver})が処理中なので止めません")
    if wait_port_closed(info.port, REPLACE_WAIT_SEC):
        remove_lock(expect=info)
        log.info("古い版(%s)を終わらせました", running_ver)
        return GuardResult(True, reason=f"別の版({running_ver})を終わらせた")
    log.warning("古い版が %.0f秒 で終わりませんでした。合流します", REPLACE_WAIT_SEC)
    return GuardResult(False, url=info.url, reason=f"別の版({running_ver})が終わらない")


def legacy_lock_path() -> str:
    """前の版(データをツールのフォルダの data/ に置いていた)のロック。"""
    return os.path.join(config.LEGACY_DATA_DIR, "runtime", "app.lock")


def stop_legacy() -> GuardResult:
    """前の置き場所のロックで動いているツールがいれば、終了を頼んでから起動する。

    データを写す前に止める(動いたまま写すと DB が書きかけになる)。処理中で止められなければ合流する。
    """
    path = legacy_lock_path()
    if os.path.normcase(path) == os.path.normcase(lock_path()):
        return GuardResult(True, reason="同じ置き場所")
    info = read_lock(path)
    if running(info) is None:
        return GuardResult(True, reason="前の置き場所で動いているものはない")
    log.warning("前の置き場所(%s)のロックで動いているツールがあります。終了を頼みます", path)
    if not request_shutdown(info.port, info.token):
        return GuardResult(False, url=info.url, reason="前の版が処理中なので止めません")
    if wait_port_closed(info.port, REPLACE_WAIT_SEC):
        return GuardResult(True, reason="前の版を終わらせた")
    return GuardResult(False, url=info.url, reason="前の版が終わらない")


def request_shutdown(port: int, token: str) -> bool:
    """POST /api/shutdown(force なし)。処理中なら 409 で断られる。受け付けられたら True。"""
    headers = {"Content-Type": "application/json", "Host": f"127.0.0.1:{port}"}
    if token:
        headers["X-Tool-Token"] = token
    try:
        with local_request(f"http://127.0.0.1:{port}/api/shutdown", timeout=3,
                           data=json.dumps({"force": False}).encode(), headers=headers) as res:
            return 200 <= res.status < 300
    except urllib.error.HTTPError as e:
        log.info("古い版の停止要求が %s で断られました", e.code)
        return False
    except (urllib.error.URLError, OSError, ValueError) as e:
        log.info("古い版へ停止要求を送れませんでした: %s", e)
        return False
