"""共有フォルダ(NAS など)に届くかを、時間を区切って確かめる。

オフラインのとき、Windows は届かない共有フォルダ(\\\\NLM-LANDISK\\… など)へのアクセスで1回に
数十秒〜数分待つ。画面を開くたびに NAS を読む要求が重なると、サーバの受付(スレッド)が全部ふさがり、
設定画面すら出せなくなる(利用者の環境で起きた)。読む前にここで確かめ、届かなければすぐ断る。

- 確かめるのは共有の根元(\\\\サーバ\\共有 や Z:\\)。結果は覚えておく(届く: 60秒 / 届かない: 15秒)
- 確かめは別のスレッドで行い、`timeout` 秒で見切る。見切ったスレッドが残っている間は、同じ所を
  重ねて確かめない(届かないとして、すぐ返す)
"""
from __future__ import annotations

import os
import threading
import time
from typing import Optional

TIMEOUT_SEC = 3.0
OK_TTL = 60.0
NG_TTL = 15.0

_lock = threading.Lock()
_cache: dict[str, tuple[bool, float]] = {}
_pending: dict[str, threading.Event] = {}


def root_of(path: str) -> str:
    """確かめる所: UNC は \\\\サーバ\\共有、ドライブは X:\\。まだ無い保存先でも根元に届けばよい。"""
    p = (path or "").strip()
    if p.startswith(("\\\\", "//")):
        parts = [x for x in p.replace("/", "\\").split("\\") if x]
        return "\\\\" + "\\".join(parts[:2]) if len(parts) >= 2 else p
    drive, _rest = os.path.splitdrive(p)
    if drive:
        return drive + os.sep
    if p.startswith("/"):
        return "/"                      # この端末のフォルダ(まだ無くても、保存するときに作る)
    return p


def is_network(path: str) -> bool:
    p = (path or "").strip()
    return p.startswith(("\\\\", "//"))


def reachable(path: str, timeout: float = TIMEOUT_SEC) -> bool:
    """そのパスの根元に届くか(届かなければ False をすぐ返す。止まらない)。"""
    if not path:
        return False
    root = root_of(path)
    now = time.monotonic()
    with _lock:
        hit = _cache.get(root)
        if hit and now - hit[1] < (OK_TTL if hit[0] else NG_TTL):
            return hit[0]
        ev = _pending.get(root)
        if ev is None:
            ev = threading.Event()
            _pending[root] = ev
            result: dict[str, bool] = {}

            def probe() -> None:
                try:
                    result["ok"] = os.path.isdir(root) or os.path.exists(path)
                except OSError:
                    result["ok"] = False
                with _lock:
                    _cache[root] = (result.get("ok", False), time.monotonic())
                    _pending.pop(root, None)
                ev.set()
            threading.Thread(target=probe, name=f"reach {root}", daemon=True).start()
    if ev.wait(timeout):
        with _lock:
            return _cache.get(root, (False, 0))[0]
    with _lock:
        _cache[root] = (False, time.monotonic())        # 見切った。確かめが終わればそちらで書き直す
    return False


def forget(path: Optional[str] = None) -> None:
    """覚えた結果を捨てる(設定を変えたとき・試験用)。"""
    with _lock:
        if path is None:
            _cache.clear()
        else:
            _cache.pop(root_of(path), None)
