//! ロット単位の作業状態(lot_documents 表)と app_meta の JSON(Python 版 report_service.load/store などと同じ)。

use crate::router::ApiError;
use rusqlite::{params, Connection, OptionalExtension};
use serde_json::{Map, Value};

/// (doc, version)。無ければ (None, 0)
pub fn load(conn: &Connection, kind: &str, key: &str) -> rusqlite::Result<(Option<Value>, i64)> {
    let row: Option<(String, i64)> =
        conn.query_row("SELECT doc, version FROM lot_documents WHERE kind=? AND lot_key=?", params![kind, key], |r| Ok((r.get(0)?, r.get(1)?))).optional()?;
    Ok(match row {
        None => (None, 0),
        Some((d, v)) => (serde_json::from_str(&d).ok(), v),
    })
}

/// 版を確かめて書く。違えば conflict_msg で 409
pub fn store(conn: &Connection, kind: &str, key: &str, doc: &Value, version: i64, conflict_msg: &str) -> Result<i64, ApiError> {
    let row: Option<i64> = conn
        .query_row("SELECT version FROM lot_documents WHERE kind=? AND lot_key=?", params![kind, key], |r| r.get(0))
        .optional()
        .map_err(|e| ApiError::refused(e.to_string()))?;
    let cur = row.unwrap_or(0);
    if cur != version {
        return Err(ApiError::new(conflict_msg, 409, "conflict"));
    }
    let text = crate::pyjson::dumps(doc);
    let now = crate::db::now_text();
    let r = if row.is_some() {
        conn.execute("UPDATE lot_documents SET doc=?, version=?, updated_at=? WHERE kind=? AND lot_key=?", params![text, cur + 1, now, kind, key])
    } else {
        conn.execute("INSERT INTO lot_documents(kind, lot_key, doc, version, updated_at) VALUES(?,?,?,?,?)", params![kind, key, text, 1, now])
    };
    r.map_err(|e| ApiError::refused(e.to_string()))?;
    Ok(cur + 1)
}

pub fn get_meta_json(conn: &Connection, key: &str) -> rusqlite::Result<Option<Value>> {
    Ok(crate::db::get_meta(conn, key)?.filter(|s| !s.is_empty()).and_then(|s| serde_json::from_str(&s).ok()))
}

pub fn set_meta_json(conn: &Connection, key: &str, v: &Value) -> rusqlite::Result<()> {
    crate::db::set_meta(conn, key, &crate::pyjson::dumps(v))
}

/// DB の失敗・業務の断りを画面への断りにまとめる
pub fn db_err<E: Into<ApiError>>(e: crate::db::DbErr<E>) -> ApiError {
    match e {
        crate::db::DbErr::App(a) => a.into(),
        crate::db::DbErr::Db(s) => ApiError::refused(s),
    }
}

impl From<rusqlite::Error> for ApiError {
    fn from(e: rusqlite::Error) -> ApiError {
        ApiError::new(e.to_string(), 500, "unexpected")
    }
}

/// Python の sqlite3 が値を入れるときと同じ形に(datetime は "YYYY-MM-DD HH:MM:SS")
pub fn v_sql(v: &crate::value::V) -> rusqlite::types::Value {
    use crate::value::V;
    use rusqlite::types::Value as S;
    match v {
        V::Empty => S::Null,
        V::Bool(b) => S::Integer(*b as i64),
        V::Int(i) => S::Integer(*i),
        V::Num(f) => S::Real(*f),
        V::Str(s) => S::Text(s.clone()),
        V::Dt(d) => S::Text(crate::value::iso_datetime(d).replacen('T', " ", 1)),
        V::Time(t) => S::Text(crate::value::iso_time(t)),
    }
}

pub fn opt_f(v: Option<f64>) -> rusqlite::types::Value {
    v.map(rusqlite::types::Value::Real).unwrap_or(rusqlite::types::Value::Null)
}

/// 1行を dict(row) と同じ JSON に
pub fn row_json(r: &rusqlite::Row) -> rusqlite::Result<Map<String, Value>> {
    use rusqlite::types::ValueRef;
    let mut m = Map::new();
    let names: Vec<String> = r.as_ref().column_names().iter().map(|s| s.to_string()).collect();
    for (i, n) in names.iter().enumerate() {
        let v = match r.get_ref(i)? {
            ValueRef::Null => Value::Null,
            ValueRef::Integer(x) => Value::from(x),
            ValueRef::Real(x) => crate::value::num_json(x),
            ValueRef::Text(t) => Value::String(String::from_utf8_lossy(t).to_string()),
            ValueRef::Blob(b) => Value::String(String::from_utf8_lossy(b).to_string()),
        };
        m.insert(n.clone(), v);
    }
    Ok(m)
}
