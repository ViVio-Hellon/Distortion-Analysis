//! この PC のローカル DB(SQLite)。表の形は Python 版 db.py と同じ(変えない)。

use crate::clock;
use once_cell::sync::Lazy;
use rusqlite::{params, Connection, OptionalExtension};
use std::sync::Mutex;
use std::time::Duration;

static WRITE_LOCK: Lazy<Mutex<()>> = Lazy::new(|| Mutex::new(()));
const RETRY_WAITS: [f64; 3] = [1.0, 2.0, 3.0];

pub const SCHEMA: &str = r#"
CREATE TABLE IF NOT EXISTS app_meta (
    key   TEXT PRIMARY KEY,
    value TEXT
);
CREATE TABLE IF NOT EXISTS got_values (
    key        TEXT PRIMARY KEY,
    value      REAL,
    updated_at TEXT NOT NULL,
    updated_by TEXT NOT NULL DEFAULT ''
);
CREATE TABLE IF NOT EXISTS got_history (
    id         INTEGER PRIMARY KEY AUTOINCREMENT,
    date       TEXT,
    n5x10      REAL, n4x8 REAL, n1x2 REAL, center REAL, s1x2 REAL, s4x8 REAL, s5x10 REAL,
    material   TEXT, temper TEXT,
    thickness  REAL, width REAL, length REAL,
    lot_text   TEXT,
    plate      TEXT,
    source     TEXT NOT NULL DEFAULT 'app',
    created_at TEXT NOT NULL,
    pc         TEXT NOT NULL DEFAULT ''
);
CREATE TABLE IF NOT EXISTS calib_month (
    month      TEXT PRIMARY KEY,
    doc        TEXT NOT NULL,
    version    INTEGER NOT NULL DEFAULT 1,
    updated_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS lot_documents (
    kind       TEXT NOT NULL,
    lot_key    TEXT NOT NULL,
    doc        TEXT NOT NULL,
    version    INTEGER NOT NULL DEFAULT 1,
    updated_at TEXT NOT NULL,
    PRIMARY KEY (kind, lot_key)
);
"#;

pub fn now_text() -> String {
    clock::now_text()
}

pub fn pc_name() -> String {
    std::env::var("COMPUTERNAME").ok().filter(|s| !s.is_empty()).unwrap_or_else(|| gethostname::gethostname().to_string_lossy().to_string())
}

pub fn connect() -> rusqlite::Result<Connection> {
    let conn = Connection::open(crate::config::db_path())?;
    conn.busy_timeout(Duration::from_secs(10))?;
    conn.execute_batch("PRAGMA foreign_keys = ON;")?;
    let _ = conn.query_row("PRAGMA journal_mode = WAL", [], |_r| Ok(()));
    Ok(conn)
}

fn is_lock_error(e: &rusqlite::Error) -> bool {
    let s = e.to_string().to_lowercase();
    s.contains("locked") || s.contains("busy")
}

/// 業務の処理の失敗(画面に返す断り)と DB の失敗を分ける
#[derive(Debug)]
pub enum DbErr<E> {
    App(E),
    Db(String),
}

/// 書き込みを1つのトランザクションで行う(ロック時はリトライ)
pub fn write<T, E>(f: impl Fn(&Connection) -> Result<T, E>) -> Result<T, DbErr<E>> {
    let mut last = String::new();
    for (i, wait) in std::iter::once(0.0).chain(RETRY_WAITS).enumerate() {
        if i > 0 {
            std::thread::sleep(Duration::from_secs_f64(wait));
        }
        let _g = WRITE_LOCK.lock().unwrap_or_else(|p| p.into_inner());
        let conn = match connect() {
            Ok(c) => c,
            Err(e) => {
                last = e.to_string();
                continue;
            }
        };
        if let Err(e) = conn.execute_batch("BEGIN IMMEDIATE") {
            if is_lock_error(&e) {
                last = e.to_string();
                continue;
            }
            return Err(DbErr::Db(e.to_string()));
        }
        match f(&conn) {
            Ok(v) => match conn.execute_batch("COMMIT") {
                Ok(()) => return Ok(v),
                Err(e) if is_lock_error(&e) => {
                    let _ = conn.execute_batch("ROLLBACK");
                    last = e.to_string();
                }
                Err(e) => return Err(DbErr::Db(e.to_string())),
            },
            Err(e) => {
                let _ = conn.execute_batch("ROLLBACK");
                return Err(DbErr::App(e));
            }
        }
    }
    Err(DbErr::Db(format!("データベースが他の処理で使用中のため保存できませんでした。少し待ってからやり直してください。({last})")))
}

/// 読むだけ
pub fn reading<T>(f: impl FnOnce(&Connection) -> rusqlite::Result<T>) -> rusqlite::Result<T> {
    let conn = connect()?;
    f(&conn)
}

pub const GOT_KEYS: [&str; 7] = ["n5x10", "n4x8", "n1x2", "center", "s1x2", "s4x8", "s5x10"];
pub const GOT_INITIAL: [f64; 7] = [9.945, 9.975, 9.937, 9.969, 9.956, 9.962, 10.001];

/// 起動時: 表を作り、初期値を入れる
pub fn prepare() -> Result<(), String> {
    write(|conn| -> Result<(), rusqlite::Error> {
        conn.execute_batch(SCHEMA)?;
        let n: i64 = conn.query_row("SELECT count(*) FROM got_values", [], |r| r.get(0))?;
        if n == 0 {
            for (k, v) in GOT_KEYS.iter().zip(GOT_INITIAL) {
                conn.execute(
                    "INSERT INTO got_values(key, value, updated_at, updated_by) VALUES(?,?,?,?)",
                    params![k, v, now_text(), "初期値(旧ブック)"],
                )?;
            }
        }
        Ok(())
    })
    .map_err(|e| match e {
        DbErr::App(e) => e.to_string(),
        DbErr::Db(s) => s,
    })
}

pub fn get_meta(conn: &Connection, key: &str) -> rusqlite::Result<Option<String>> {
    conn.query_row("SELECT value FROM app_meta WHERE key=?", [key], |r| r.get::<_, Option<String>>(0)).optional().map(|o| o.flatten())
}

pub fn set_meta(conn: &Connection, key: &str, value: &str) -> rusqlite::Result<()> {
    conn.execute(
        "INSERT INTO app_meta(key, value) VALUES(?, ?) ON CONFLICT(key) DO UPDATE SET value=excluded.value",
        params![key, value],
    )?;
    Ok(())
}
