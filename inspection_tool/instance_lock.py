"""ブラウザ版とデスクトップ版を同時に動かさない錠(OS のファイルロック)。

データフォルダの `runtime/instance.lock` を、動いているほうが **OS のロック**で握る。
- ブラウザ版(start_app.py)は Python がここで握る(Windows は msvcrt、ほかは fcntl。標準ライブラリだけ)
- デスクトップ版は外枠(exe, Rust の `File::try_lock`)が握る(src-tauri/src/main.rs)
後から開いたほうは握れないので、「もう一方が動いています」と出して止まる。

OS のロックは、プロセスが落ちても PC を再起動しても外れる。PID を見ないので、
番号の使い回しで「動いている」と思い込んだまま止まることがない。

どちらが握っているかは、隣の `instance.json`(kind=browser|desktop・pid・時刻)に書く。
ロックしたファイルそのものは Windows では他から読めないため、分けている。
"""
from __future__ import annotations

import json
import os
import time
from typing import IO, Optional

from . import config

BROWSER = "browser"
DESKTOP = "desktop"
NAMES = {BROWSER: "ブラウザ版", DESKTOP: "デスクトップ版"}

_held: Optional[IO[bytes]] = None


def runtime_dir() -> str:
    d = os.path.join(config.data_dir(), "runtime")
    os.makedirs(d, exist_ok=True)
    return d


def lock_path() -> str:
    return os.path.join(runtime_dir(), "instance.lock")


def info_path() -> str:
    return os.path.join(runtime_dir(), "instance.json")


def _try_lock(f: IO[bytes]) -> bool:
    try:
        if os.name == "nt":
            import msvcrt
            f.seek(0)
            msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl
            fcntl.flock(f.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
        return True
    except OSError:
        return False


def acquire(kind: str) -> bool:
    """握れたら True(このプロセスが終わるまで握ったまま)。もう握っていれば True。"""
    global _held
    if _held is not None:
        return True
    f = open(lock_path(), "a+b")
    if not _try_lock(f):
        f.close()
        return False
    _held = f
    write_info(kind)
    return True


def acquire_wait(kind: str, seconds: float) -> bool:
    """古いほうが終わるのを待ちながら握る(版の入れ替えの直後など)。"""
    deadline = time.monotonic() + seconds
    while True:
        if acquire(kind):
            return True
        if time.monotonic() >= deadline:
            return False
        time.sleep(0.2)


def release() -> None:
    global _held
    if _held is None:
        return
    try:
        _held.close()               # 閉じれば OS がロックを外す
    finally:
        _held = None


def write_info(kind: str) -> None:
    try:
        with open(info_path(), "w", encoding="utf-8") as f:
            json.dump({"kind": kind, "pid": os.getpid(), "at": time.strftime("%Y/%m/%d %H:%M:%S")}, f,
                      ensure_ascii=False)
    except OSError:
        pass


def held_by_other() -> bool:
    """ほかのプロセスが握っているか(握っていなければ一瞬握って放す)。"""
    if _held is not None:
        return False
    f = open(lock_path(), "a+b")
    try:
        if _try_lock(f):
            return False
        return True
    finally:
        f.close()


def holder() -> Optional[dict]:
    """ほかが握っていれば、その中身(kind など)。握られていなければ None。"""
    if not held_by_other():
        return None
    try:
        with open(info_path(), encoding="utf-8") as f:
            d = json.load(f)
        return d if isinstance(d, dict) else {"kind": ""}
    except (OSError, ValueError):
        return {"kind": ""}


def busy_message(other_kind: str, me: str) -> str:
    other = NAMES.get(other_kind, "もう一方の版")
    how = ("ブラウザ版の画面の「終了」か stop.bat で止めてから" if other_kind == BROWSER
           else "デスクトップ版の窓を閉じるか stop.bat で止めてから")
    return f"{other}が動いています。{NAMES.get(me, '')}は同時に動かせません。\n{how}開いてください。"


def show_message(text: str, title: str = "AIM検査データツール") -> None:
    """コンソールのない起動(Start.vbs)でも見える知らせ。Windows は MessageBox(ctypes。標準ライブラリ)。"""
    print(text, flush=True)
    if os.name == "nt" and not os.environ.get("AIM_TOOL_NO_DIALOG"):     # 試験(CI)では窓を出さない
        try:
            import ctypes
            ctypes.windll.user32.MessageBoxW(None, text, title, 0x40 | 0x40000)   # 情報 + 前面
        except Exception:  # noqa: BLE001 - 知らせられなくても止める
            pass
