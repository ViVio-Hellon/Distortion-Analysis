"""PCごとのローカル SQLite(VBA でブックのシートに持っていたデータの置き場)。

決まり(python-web-tools の db.py と同じ考え方):
- 接続は使うたびに開いて閉じる(長時間開いたままにしない)
- WAL・busy_timeout 10 秒・外部キー有効
- 書き込みは `write()` の中だけで行う。プロセス内では1件ずつ(RLock)、
  DB には `BEGIN IMMEDIATE` で先に書き込み権を取る
- 「database is locked」はリトライ(1, 2, 3 秒待って最大3回)
- 共有フォルダ上の DB を複数 PC から書く使い方はしない(SMB のロックは信頼できない)
"""
from __future__ import annotations

import contextlib
import datetime as dt
import os
import socket
import sqlite3
import threading
import time
from typing import Any, Callable, Iterator, Optional, TypeVar

from . import config

T = TypeVar("T")

_WRITE_LOCK = threading.RLock()
RETRY_WAITS = (1.0, 2.0, 3.0)

SCHEMA = """
CREATE TABLE IF NOT EXISTS app_meta (
    key   TEXT PRIMARY KEY,
    value TEXT
);

-- GOT 設定値(板厚補正値シート C3:C9)
CREATE TABLE IF NOT EXISTS got_values (
    key        TEXT PRIMARY KEY,   -- n5x10 n4x8 n1x2 center s1x2 s4x8 s5x10
    value      REAL,
    updated_at TEXT NOT NULL,
    updated_by TEXT NOT NULL DEFAULT ''
);

-- GOT 設定値の変更履歴(変更履歴シート)。行は消さない(重複整理は表示のときに行う)
CREATE TABLE IF NOT EXISTS got_history (
    id         INTEGER PRIMARY KEY AUTOINCREMENT,
    date       TEXT,               -- yyyy-mm-dd
    n5x10      REAL, n4x8 REAL, n1x2 REAL, center REAL, s1x2 REAL, s4x8 REAL, s5x10 REAL,
    material   TEXT, temper TEXT,
    thickness  REAL, width REAL, length REAL,
    lot_text   TEXT,               -- ロット選択の表示文字列(重複整理のキー)
    plate      TEXT,
    source     TEXT NOT NULL DEFAULT 'app',   -- app / import
    created_at TEXT NOT NULL,
    pc         TEXT NOT NULL DEFAULT ''
);

-- 校正記録(月ごとの1枚。日別31行と基準値を JSON で持つ)
CREATE TABLE IF NOT EXISTS calib_month (
    month      TEXT PRIMARY KEY,   -- yyyy-mm
    doc        TEXT NOT NULL,      -- JSON
    version    INTEGER NOT NULL DEFAULT 1,
    updated_at TEXT NOT NULL
);

-- 帳票(AIM実績)などロット単位の作業状態(JSON)。手修正・判定の書換・梱包割当を保持
CREATE TABLE IF NOT EXISTS lot_documents (
    kind       TEXT NOT NULL,      -- report / daily / handover ...
    lot_key    TEXT NOT NULL,      -- フォルダ|ロット文字列
    doc        TEXT NOT NULL,
    version    INTEGER NOT NULL DEFAULT 1,
    updated_at TEXT NOT NULL,
    PRIMARY KEY (kind, lot_key)
);
"""


def now_text() -> str:
    return dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")


def pc_name() -> str:
    return os.environ.get("COMPUTERNAME") or socket.gethostname()


def connect(path: Optional[str] = None) -> sqlite3.Connection:
    conn = sqlite3.connect(path or config.db_path(), timeout=10, isolation_level=None)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    conn.execute("PRAGMA busy_timeout = 10000")
    try:
        conn.execute("PRAGMA journal_mode = WAL")
    except sqlite3.DatabaseError:
        pass  # 共有フォルダ等で WAL が使えないときは既定のまま
    return conn


def is_lock_error(e: BaseException) -> bool:
    return isinstance(e, sqlite3.OperationalError) and (
        "locked" in str(e).lower() or "busy" in str(e).lower())


@contextlib.contextmanager
def reading() -> Iterator[sqlite3.Connection]:
    conn = connect()
    try:
        yield conn
    finally:
        conn.close()


def write(fn: Callable[[sqlite3.Connection], T]) -> T:
    """書き込みを1つのトランザクションで行う(ロック時はリトライ)。"""
    last: Optional[BaseException] = None
    for wait in (0.0,) + RETRY_WAITS:
        if wait:
            time.sleep(wait)
        with _WRITE_LOCK:
            conn = connect()
            try:
                conn.execute("BEGIN IMMEDIATE")
                try:
                    result = fn(conn)
                except BaseException:
                    conn.execute("ROLLBACK")
                    raise
                conn.execute("COMMIT")
                return result
            except sqlite3.OperationalError as e:
                if not is_lock_error(e):
                    raise
                last = e
            finally:
                conn.close()
    raise RuntimeError("データベースが他の処理で使用中のため保存できませんでした。少し待ってからやり直してください。") from last


def prepare() -> None:
    """起動時: 表を作り、初期値を入れる。"""
    def _do(conn: sqlite3.Connection) -> None:
        for stmt in [s for s in SCHEMA.split(";") if s.strip()]:
            conn.execute(stmt)
        from . import got_correction
        got_correction.seed_defaults(conn)
    write(_do)


def fetch_all(conn: sqlite3.Connection, sql: str, params: tuple = ()) -> list[sqlite3.Row]:
    return conn.execute(sql, params).fetchall()


def fetch_one(conn: sqlite3.Connection, sql: str, params: tuple = ()) -> Optional[sqlite3.Row]:
    return conn.execute(sql, params).fetchone()


def get_meta(conn: sqlite3.Connection, key: str, default: Any = None) -> Any:
    row = fetch_one(conn, "SELECT value FROM app_meta WHERE key=?", (key,))
    return row["value"] if row else default


def set_meta(conn: sqlite3.Connection, key: str, value: Any) -> None:
    conn.execute("INSERT INTO app_meta(key, value) VALUES(?, ?) "
                 "ON CONFLICT(key) DO UPDATE SET value=excluded.value", (key, str(value)))
