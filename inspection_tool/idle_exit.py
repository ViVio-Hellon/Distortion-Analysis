"""画面が居なくなったら終わる(放置対策・スリープ明け)。python-web-tools の idle_exit と同じ作り。

【なぜ要るのか】
このツールに窓はありません。見えているのはブラウザのタブだけなので、タブを閉じたら
終わったつもりになります。Python が残ったままだと、次の起動が「もう動いています」と
答えて古いプロセスに合流し、入れ替えた新しい版がいつまでも動きません。

【どう決めるか】
画面は 20 秒ごとに心拍(POST /api/alive)を送ります。タブを閉じたことは sendBeacon で
すぐ届くので、猶予(8 秒)のあとで終わります。合図なしに心拍だけ途切れた(ブラウザが
落ちた)ときは 10 分待ってから終わります。

【間違って落とさないための決まり】
1. 閉じた合図のあとも猶予を置く。再読込・画面の移動でも合図は飛ぶが、戻ってくれば取り消す
2. 処理中の要求があるうちは落とさない(帳票の書き込みの途中で終わらせない)
3. 1 度も画面が繋がっていなければ落とさない(--no-browser で立てておく使い方)
4. 裏に回った画面(別のタブ・最小化)は、心拍が止まっても落とさない
   (ブラウザは裏のタブのタイマーを間引く・止める)
5. PC のスリープから戻ったら、そこから待ち直す
   (Windows の monotonic はスリープ中も進むので、戻った瞬間に「心拍が無い」になる)
"""
from __future__ import annotations

import threading
import time
from dataclasses import dataclass
from typing import Callable, Optional

from .logging_utils import get_logger

log = get_logger("idle_exit")

# 表のまま黙った画面を待つ長さ(秒)。config/app.json の idle_exit_seconds で変えられる
IDLE_SEC = 600.0
# 「閉じました」を受けてから終わるまで(秒)。再読込なら戻ってくるぶんを待つ
GRACE_SEC = 8.0
# 画面が心拍を送る間隔(ミリ秒)。画面へ渡す値の出どころはここ 1 つ
HEARTBEAT_MS = 20_000
# 見張る間隔(秒)
TICK_SEC = 2.0
# 見張りの間隔がこれ以上空いたら、PC がスリープしていたとみなす(秒)
SLEEP_GAP_SEC = 30.0
# 本人が閉じた(閉じた合図が来た)ときの理由
CLOSED = "画面が閉じられました"


@dataclass
class _Screen:
    """開いている画面(タブ)1 つ。"""
    seen: float                              # 最後に何か届いた時刻(monotonic)
    hidden: bool = False                     # 裏に回っている
    leaving_at: Optional[float] = None       # 閉じた合図を受けた時刻


class IdleWatch:
    """画面の生き死にを見て、居なくなったら止める。"""

    def __init__(self, stop: Callable[[], None], busy: Callable[[], bool], *,
                 idle_sec: float = IDLE_SEC, grace_sec: float = GRACE_SEC,
                 tick_sec: float = TICK_SEC, sleep_gap_sec: float = SLEEP_GAP_SEC) -> None:
        self._stop = stop
        self._busy = busy
        self.idle_sec = idle_sec
        self.grace_sec = grace_sec
        self.tick_sec = tick_sec
        self.sleep_gap_sec = sleep_gap_sec
        self._lock = threading.Lock()
        self._screens: dict[str, _Screen] = {}
        self._ever = False
        self._resumed_at: Optional[float] = None
        self._done = threading.Event()
        self._thread: Optional[threading.Thread] = None

    # -- 画面から ------------------------------------------------------
    def beat(self, screen: str = "", *, visible: Optional[bool] = None, keep_leaving: bool = False) -> None:
        """画面が生きている。閉じた合図も取り消す(再読込のとき)。
        visible は画面が言ってきた表/裏。言っていなければ(業務の要求)前のまま。"""
        now = time.monotonic()
        with self._lock:
            self._ever = True
            s = self._screens.get(screen)
            if s is None:
                s = self._screens[screen] = _Screen(seen=now)
            s.seen = now
            if not keep_leaving:
                s.leaving_at = None
            if visible is not None and s.hidden == visible:
                s.hidden = not visible
                log.info("画面が%sになりました(%s)", "表" if visible else "裏", screen or "-")

    def hidden(self, screen: str = "") -> None:
        """裏に回った。閉じた合図は取り消さない(sendBeacon は届く順番を約束しない)。"""
        self.beat(screen, visible=False, keep_leaving=True)

    def resumed(self, screen: str = "", *, gap_sec: float = 0.0, visible: bool = True) -> None:
        """表に出た・スリープから戻った。裏のタブが気づいたなら裏のまま。"""
        if gap_sec:
            log.info("画面がスリープなどから戻りました(%.0f秒 止まっていた / %s)", gap_sec, screen or "-")
        self.beat(screen, visible=visible)

    def leaving(self, screen: str = "") -> None:
        """画面が閉じた(sendBeacon)。猶予のあとで、その画面を数えなくなる。"""
        with self._lock:
            if not self._ever:
                return
            s = self._screens.get(screen)
            if s is None:
                s = self._screens[screen] = _Screen(seen=time.monotonic())
            s.leaving_at = time.monotonic()
            others = sum(1 for k, v in self._screens.items() if k and k != screen and v.leaving_at is None)
        if others:
            log.info("画面が1つ閉じました(ほかに %d つ開いています)", others)
        else:
            log.info("画面が閉じました。%.0f秒 待って終了します", self.grace_sec)

    # -- 見張り --------------------------------------------------------
    def start(self) -> None:
        if self._thread is not None:
            return
        self._thread = threading.Thread(target=self._loop, name="idle-watch", daemon=True)
        self._thread.start()
        log.info("自動終了の見張りを始めました(無通信 %.0f秒 / 閉じたら %.0f秒 / 裏に回った画面は落とさない)",
                 self.idle_sec, self.grace_sec)

    def cancel(self) -> None:
        self._done.set()

    def _loop(self) -> None:
        last_wall, last_mono = time.time(), time.monotonic()
        while not self._done.wait(self.tick_sec):
            now_wall, now_mono = time.time(), time.monotonic()
            self.check_sleep(now_wall - last_wall, now_mono - last_mono)
            last_wall, last_mono = now_wall, now_mono
            why = self.overdue()
            if why is None:
                continue
            if self._busy():
                log.info("誰も見ていませんが、処理中なので待ちます")
                continue
            log.info("誰も見ていないので終了します(%s)", why)
            self._done.set()
            self._stop()
            return

    def check_sleep(self, elapsed_wall: float, elapsed_mono: Optional[float] = None) -> bool:
        """見張りの間隔が大きく空いた = スリープから戻った。待ち直す。
        壁時計だけで決めない(戻った直後は追いついていない・時刻合わせで戻されることがある)。"""
        gaps = [elapsed_wall]
        if elapsed_mono is not None:
            gaps += [elapsed_mono, abs(elapsed_wall - elapsed_mono)]
        gap = max(gaps)
        if gap < self.tick_sec + self.sleep_gap_sec:
            return False
        with self._lock:
            self._resumed_at = time.monotonic()
        log.info("スリープから戻ったようです(%.0f秒 止まっていた)。画面が戻るのを %.0f秒 待ちます", gap, self.idle_sec)
        return True

    def overdue(self) -> Optional[str]:
        """終わってよいか。よければ理由、まだなら None。"""
        now = time.monotonic()
        with self._lock:
            if not self._ever:
                return None                     # 1 度も繋がっていない
            if self._resumed_at is not None and now - self._resumed_at < self.idle_sec:
                return None                     # スリープから戻ったばかり
            closed = False
            keyed = any(self._screens)          # 番号の付いた画面が居るか
            for key, s in list(self._screens.items()):
                if s.leaving_at is not None:
                    if now - s.leaving_at < self.grace_sec:
                        return None             # 閉じた直後。再読込なら戻ってくる
                    closed = True
                    del self._screens[key]
                    continue
                if s.hidden:
                    return None                 # 裏に回っている
                # 番号の無い要求(画面そのもの・静的ファイル・帳票)は、番号の付いた画面が居るなら
                # 読み込みの橋渡しだけ。閉じたあとの猶予と同じ長さで切れる
                limit = self.idle_sec if key or not keyed else min(self.idle_sec, self.grace_sec)
                if now - s.seen < limit:
                    return None
        if closed:
            return CLOSED
        return f"{self.idle_sec:.0f}秒 心拍がありません"


# ---- プロセスに 1 つ ----
_watch: Optional[IdleWatch] = None
_glock = threading.Lock()


def install(stop: Callable[[], None], busy: Callable[[], bool], **kwargs) -> IdleWatch:
    """見張りを 1 つ立てる。2 度呼んでも 1 つ。"""
    global _watch
    with _glock:
        if _watch is None:
            _watch = IdleWatch(stop, busy, **kwargs)
            _watch.start()
        return _watch


def get() -> Optional[IdleWatch]:
    return _watch


def reset() -> None:
    """テスト用。"""
    global _watch
    with _glock:
        if _watch is not None:
            _watch.cancel()
        _watch = None
