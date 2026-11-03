"""ログ(置き場所と名前は `log_names`。all-tools・日報複合ツールと同じ決まり)。

    <ログの出力パス>\\aimtool\\aimtool_<PC>_<日付>.log          動作ログ
    <ログの出力パス>\\aimtool\\aimtool_記録_<PC>_<日付>.jsonl   記録(起動・終了・操作履歴・エラーの詳細)

ログの出力パスは設定画面の「ログの出力パス」。決めていない・届かないときは、この端末の
`<データフォルダ>\\logs` の下に同じ形で書く。ログが書けなくても業務は止めない。

常に残すもの:
    起動・終了(時刻・ツール名・版・PC)       start_app
    処理の開始・終了(処理名・時間)            `timed` と画面からの要求1件ごと(app)。**開始と終了を必ず対で書く**
    データ読み込み(読込先・件数・時間)        `data_read`
    データ保存(保存先・件数・時間)            `data_saved`
    エラー(内容・場所・詳細)                 ERROR。記録にも詳しく(下)
    警告(想定外の状態・続けたか止めたか)       WARNING
    操作履歴(行った主な操作)                  記録の "操作"

処理時間: 3秒未満 INFO / 3秒以上・10秒以上・30秒以上 WARNING(どの段かを書く)/ エラー ERROR。
走ったままの処理も見張る(30秒・3分・10分を超えたら WARNING。`watch_running`)。

エラーのときに記録へ必ず残すもの: 日時・ツール名・版・PC名・行っていた処理・エラーの種類・
メッセージ・発生箇所(トレースバック)・使っていたファイルや DB・直前の処理(直近のログ)。
"""
from __future__ import annotations

import collections
import contextlib
import contextvars
import datetime as dt
import itertools
import json
import logging
import os
import threading
import time
import traceback
from typing import Any, Iterator, Optional

from . import config, log_names

LINE_FORMAT = "%(asctime)s | %(levelname)s | %(name)s | %(op)s%(message)s"
RECENT_LINES = 40
# 処理時間の段(秒)。これ以上かかったら WARNING にして、どの段かを書く
SLOW_STEPS = (30.0, 10.0, 3.0)
# 走ったままの処理を知らせる段(秒)
RUNNING_STEPS = (30.0, 180.0, 600.0)
_DIR_CHECK_SEC = 30.0

_counter = itertools.count(1)
_lock = threading.Lock()
_configured = False


# ---------------------------------------------------------------------------
# 置き場所
# ---------------------------------------------------------------------------
_dir_cache: tuple[float, str, str] = (0.0, "", "")     # (調べた時刻, 出力先, 決めた出力パス)
fallback_why = ""                                      # 出力パスに書けず、この端末に書いているときの理由


def local_dir() -> str:
    """この端末のローカルの置き場所 `<データフォルダ>\\logs\\aimtool`。"""
    return os.path.join(config.data_dir(), "logs", log_names.TOOL_ID)


def _configured_base() -> str:
    try:
        from . import settings          # settings は config を読む。ここで読めば循環しない
        return str(settings.get("log_output_dir") or "").strip()
    except Exception:                   # noqa: BLE001 - 設定が読めなくてもログは書く
        return ""


def log_dir() -> str:
    """いま書く場所。出力パスが決まっていて書ければ `<出力パス>\\aimtool`、だめならこの端末。"""
    global _dir_cache, fallback_why
    now = time.monotonic()
    checked, folder, base = _dir_cache
    if folder and now - checked < _DIR_CHECK_SEC:
        return folder
    base = _configured_base()
    folder = local_dir()
    why = ""
    if base and not _reachable(base):
        why = f"ログの出力パス {base} に届かないので、この端末({folder})に書いています"
        base_ok = False
    else:
        base_ok = bool(base)
    if base_ok:
        target = os.path.join(base, log_names.TOOL_ID)
        try:
            os.makedirs(target, exist_ok=True)
            probe = os.path.join(target, f".{log_names.TOOL_ID}_{log_names.pc_name()}.probe")
            with open(probe, "w", encoding="utf-8") as f:
                f.write("ok")
            os.remove(probe)
            folder = target
        except OSError as e:
            why = f"ログの出力パス {base} に書けないので、この端末({folder})に書いています: {e}"
    try:
        os.makedirs(folder, exist_ok=True)
    except OSError:
        pass
    if why and why != fallback_why:
        fallback_why = why
        logging.getLogger("aimtool.log").warning(why)
    elif not why:
        fallback_why = ""
    _dir_cache = (now, folder, base)
    return folder


def _reachable(path: str) -> bool:
    try:
        from . import reach
        return reach.reachable(path)
    except Exception:                   # noqa: BLE001
        return True


def forget_dir() -> None:
    """設定を変えたとき・試験用。次の1行で置き場所を決め直す。"""
    global _dir_cache
    _dir_cache = (0.0, "", "")


def day_log_path(day: Optional[dt.date] = None) -> str:
    return os.path.join(log_dir(), log_names.day_log(day or dt.date.today()))


def record_path(day: Optional[dt.date] = None) -> str:
    return os.path.join(log_dir(), log_names.record_log(day or dt.date.today()))


def own_log_files() -> list[str]:
    """自分の(この端末の)ログ: いまの場所・この端末のローカル・前の場所(読むだけ。消さない)。"""
    pc = log_names.pc_name()
    out: list[str] = []
    seen: set[str] = set()
    for folder in (log_dir(), local_dir()):
        try:
            names = sorted(os.listdir(folder))
        except OSError:
            continue
        for n in names:
            m = log_names.DAY_RE.match(n) or log_names.RECORD_RE.match(n)
            p = os.path.join(folder, n)
            if m and m.group("pc") == pc and p not in seen:
                seen.add(p)
                out.append(p)
    for folder in (os.path.join(config.data_dir(), "logs"), os.path.join(config.LEGACY_DATA_DIR, "logs")):
        try:
            names = sorted(os.listdir(folder))
        except OSError:
            continue
        for n in names:
            m = log_names.OLD_DAY_RE.match(n)
            p = os.path.join(folder, n)
            if m and m.group("pc") == pc and p not in seen:
                seen.add(p)
                out.append(p)
    return out


# ---------------------------------------------------------------------------
# 処理(操作)の中身: 番号・名前・使ったファイル
# ---------------------------------------------------------------------------
_op: contextvars.ContextVar[Optional[dict]] = contextvars.ContextVar("aimtool_op", default=None)
_running: dict[str, dict] = {}
_running_lock = threading.Lock()


def new_op_id() -> str:
    return f"{dt.datetime.now():%H%M%S}-{next(_counter):04d}"


def current_op() -> Optional[dict]:
    return _op.get()


def begin_op(name: str, **detail: Any) -> contextvars.Token:
    """ここから先の行に、この処理の番号を付ける(end_op と対)。"""
    op = {"id": detail.pop("op_id", None) or new_op_id(), "name": name, "detail": detail,
          "started": time.monotonic(), "at": dt.datetime.now().isoformat(timespec="seconds"),
          "resources": [], "warned": 0}
    with _running_lock:
        _running[op["id"]] = op
    return _op.set(op)


def end_op(token: contextvars.Token) -> None:
    op = _op.get()
    if op:
        with _running_lock:
            _running.pop(op["id"], None)
    _op.reset(token)


def note_resource(kind: str, path: str) -> None:
    """いまの処理で使ったファイル・DB(エラーの記録に添える)。"""
    op = _op.get()
    if op is not None:
        item = f"{kind}: {path}"
        if item not in op["resources"]:
            op["resources"].append(item)
            del op["resources"][:-30]


def slow_label(sec: float) -> tuple[int, str]:
    """処理時間 → (ログの段, 書き添える言葉)。3秒未満は INFO。"""
    for step in SLOW_STEPS:
        if sec >= step:
            return logging.WARNING, f"(時間がかかりました: {step:.0f}秒以上)"
    return logging.INFO, ""


@contextlib.contextmanager
def timed(name: str, logger: Optional[logging.Logger] = None, **detail: Any) -> Iterator[dict]:
    """処理の開始と終了を対で書く。終了には時間(3秒以上は WARNING)。例外は ERROR で書いて投げ直す。"""
    log = logger or get_logger("処理")
    info = " ".join(f"{k}={v}" for k, v in detail.items() if v not in (None, ""))
    log.info("開始: %s%s", name, f" ({info})" if info else "")
    t0 = time.monotonic()
    out: dict[str, Any] = {}
    try:
        yield out
    except Exception as e:
        sec = time.monotonic() - t0
        log.error("異常終了: %s (%.2f秒) %s: %s", name, sec, type(e).__name__, e, exc_info=True)
        raise
    sec = time.monotonic() - t0
    level, slow = slow_label(sec)
    extra = " ".join(f"{k}={v}" for k, v in out.items() if v not in (None, ""))
    log.log(level, "終了: %s (%.2f秒)%s%s", name, sec, f" {extra}" if extra else "", slow)


def data_read(source: str, count: Any, sec: float, what: str = "") -> None:
    """データ読み込み: 読込先・件数・時間。"""
    note_resource("読込", source)
    level, slow = slow_label(sec)
    get_logger("読込").log(level, "読込: %s%s (%s件, %.2f秒)%s", f"{what} " if what else "", source, count, sec, slow)


def data_saved(target: str, count: Any, sec: float, what: str = "") -> None:
    """データ保存: 保存先・件数・時間。"""
    note_resource("保存", target)
    level, slow = slow_label(sec)
    get_logger("保存").log(level, "保存: %s%s (%s件, %.2f秒)%s", f"{what} " if what else "", target, count, sec, slow)


def save_failed(target: str, err: BaseException, what: str = "") -> None:
    note_resource("保存", target)
    get_logger("保存").error("保存できません: %s%s: %s: %s", f"{what} " if what else "", target, type(err).__name__, err)


# ---------------------------------------------------------------------------
# 行の頭・直前の動き・記録(jsonl)
# ---------------------------------------------------------------------------
class _OpFilter(logging.Filter):
    def filter(self, record: logging.LogRecord) -> bool:
        if not hasattr(record, "op"):
            op = _op.get()
            given = getattr(record, "op_id", "")
            oid = given or (op or {}).get("id", "")
            record.op = f"[{oid}] " if oid else ""
        elif record.op and not str(record.op).startswith("["):
            record.op = f"[{record.op}] "
        return True


_recent: collections.deque = collections.deque(maxlen=RECENT_LINES)
_recent_lock = threading.Lock()


class _RecentHandler(logging.Handler):
    """INFO 以上の行を直近の分だけ覚える(エラーの記録に「直前の処理」として添える)。"""

    def emit(self, record: logging.LogRecord) -> None:
        try:
            line = self.format(record).split("\n", 1)[0]
        except Exception:               # noqa: BLE001
            return
        with _recent_lock:
            _recent.append(line)


def recent_lines() -> list[str]:
    with _recent_lock:
        return list(_recent)


_write_lock = threading.Lock()


def write_record(kind: str, **fields: Any) -> None:
    """記録(1件1行の JSON)に書く。書けなくても止めない。"""
    entry = {"at": dt.datetime.now().isoformat(timespec="seconds"), "kind": kind,
             "tool": log_names.TOOL_NAME, "tool_id": log_names.TOOL_ID, "version": config.version(),
             "pc": log_names.pc_name(), **fields}
    try:
        line = json.dumps(entry, ensure_ascii=False, default=str)
        path = record_path()
        with _write_lock:
            with open(path, "a", encoding="utf-8") as f:
                f.write(line + "\n")
    except Exception:                   # noqa: BLE001 - ログで業務を止めない
        pass


class _ErrorRecordHandler(logging.Handler):
    """ERROR 以上を記録へ詳しく書く(発生日時・ツール・版・PC・処理・種類・メッセージ・場所・使っていたもの・直前)。"""

    def emit(self, record: logging.LogRecord) -> None:
        try:
            op = _op.get() or {}
            tb = ""
            etype = ""
            where = f"{record.pathname}:{record.lineno} ({record.funcName})"
            if record.exc_info and record.exc_info[0] is not None:
                etype = record.exc_info[0].__name__
                tb = "".join(traceback.format_exception(*record.exc_info))
                frames = traceback.extract_tb(record.exc_info[2])
                if frames:                      # 発生箇所 = 例外が起きた所(ログを書いた所ではなく)
                    last = frames[-1]
                    where = f"{last.filename}:{last.lineno} ({last.name})"
            db_path = ""
            try:
                db_path = config.db_path()
            except Exception:           # noqa: BLE001
                pass
            write_record("エラー", level=record.levelname, logger=record.name, op_id=op.get("id", ""),
                         operation={"name": op.get("name", ""), "detail": op.get("detail", {}),
                                    "started_at": op.get("at", "")},
                         error_type=etype or "ログのエラー", message=record.getMessage(), where=where,
                         traceback=tb, resources=list(op.get("resources", [])) + ([f"DB: {db_path}"] if db_path else []),
                         recent=[ln for ln in recent_lines()][-RECENT_LINES:])
        except Exception:               # noqa: BLE001
            pass


class DailyFileHandler(logging.Handler):
    """その日・その置き場所のファイルに書く(日付が変わる・設定で置き場所が変わると次の1行から切り替わる)。"""

    def __init__(self) -> None:
        super().__init__()
        self._path = ""
        self._fh: Optional[logging.FileHandler] = None

    def emit(self, record: logging.LogRecord) -> None:
        try:
            path = day_log_path()
            with _lock:
                if path != self._path or self._fh is None:
                    if self._fh:
                        self._fh.close()
                    self._fh = logging.FileHandler(path, encoding="utf-8")
                    self._fh.setFormatter(self.formatter)
                    self._path = path
                self._fh.emit(record)
        except Exception:               # noqa: BLE001 - 書けなければこの端末へ戻して1度だけ書き直す
            try:
                forget_dir()
                path = os.path.join(local_dir(), log_names.day_log(dt.date.today()))
                os.makedirs(os.path.dirname(path), exist_ok=True)
                with open(path, "a", encoding="utf-8") as f:
                    f.write(self.format(record) + "\n")
            except Exception:           # noqa: BLE001
                pass

    def close(self) -> None:
        if self._fh:
            self._fh.close()
        super().close()


def configure() -> None:
    global _configured
    if _configured:
        return
    with _lock:
        if _configured:
            return
        _configured = True
        root = logging.getLogger("aimtool")
        fmt = logging.Formatter(LINE_FORMAT)
        flt = _OpFilter()
        err = _ErrorRecordHandler(level=logging.ERROR)    # 「直前の処理」にエラーの行がまだ入らないうちに
        err.addFilter(flt)
        root.addHandler(err)
        fh = DailyFileHandler()
        fh.setFormatter(fmt)
        fh.addFilter(flt)
        root.addHandler(fh)
        rh = _RecentHandler(level=logging.INFO)
        rh.setFormatter(fmt)
        rh.addFilter(flt)
        root.addHandler(rh)
        root.setLevel(logging.INFO)
        root.propagate = False


def get_logger(name: str) -> logging.Logger:
    configure()
    return logging.getLogger("aimtool").getChild(name)


# ---------------------------------------------------------------------------
# 走ったままの処理の見張り(10分以上かかるような不具合を見つける)
# ---------------------------------------------------------------------------
def check_running(now: Optional[float] = None) -> list[str]:
    """走ったままの処理が段(30秒・3分・10分)を超えたら WARNING を1度ずつ書く。書いたものを返す。"""
    now = time.monotonic() if now is None else now
    out = []
    with _running_lock:
        ops = list(_running.values())
    for op in ops:
        sec = now - op["started"]
        reached = sum(1 for step in RUNNING_STEPS if sec >= step)     # 越えた段の数
        if reached > op["warned"]:
            op["warned"] = reached
            step = RUNNING_STEPS[reached - 1]
            msg = f"処理中のまま {step / 60:.0f}分を超えました" if step >= 60 else f"処理中のまま {step:.0f}秒を超えました"
            get_logger("見張り").warning("%s: %s (%.0f秒) %s", msg, op["name"], sec, op.get("detail", {}),
                                          extra={"op_id": op["id"]})
            out.append(op["id"])
    return out


def watch_running(stop: threading.Event, every: float = 5.0) -> threading.Thread:
    def loop() -> None:
        while not stop.wait(every):
            try:
                check_running()
            except Exception:           # noqa: BLE001
                pass
    t = threading.Thread(target=loop, name="slow-watch", daemon=True)
    t.start()
    return t
