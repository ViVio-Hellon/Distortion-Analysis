//! PC ごとの設定(Python 版 settings.py と同じ)。ファイルは `<データフォルダ>/settings.json`。
//! 読むたびにファイルから読み直す。既定値のままの項目は書かない。

use crate::pyjson;
use once_cell::sync::Lazy;
use serde_json::{Map, Value};
use std::sync::Mutex;

static LOCK: Lazy<Mutex<()>> = Lazy::new(|| Mutex::new(()));
pub static FIELDS: Lazy<Vec<Map<String, Value>>> = Lazy::new(|| {
    let v: Value = serde_json::from_str(include_str!("../data/settings_fields.json")).expect("settings_fields.json");
    v.as_array().unwrap().iter().map(|x| x.as_object().unwrap().clone()).collect()
});

pub fn defaults() -> Map<String, Value> {
    FIELDS.iter().map(|f| (f["key"].as_str().unwrap().to_string(), f["default"].clone())).collect()
}

pub fn settings_path() -> std::path::PathBuf {
    crate::config::data_dir().join("settings.json")
}

/// 設定を読む(無い項目は既定値)
pub fn load() -> Map<String, Value> {
    let path = settings_path();
    let data: Map<String, Value> = {
        let _g = LOCK.lock().unwrap();
        std::fs::read_to_string(&path)
            .ok()
            .and_then(|t| serde_json::from_str::<Value>(&t).ok())
            .and_then(|v| v.as_object().cloned())
            .unwrap_or_default()
    };
    let mut out = defaults();
    for (k, v) in data {
        if out.contains_key(&k) {
            out.insert(k, v);
        }
    }
    out
}

pub fn get(key: &str) -> Value {
    load().get(key).cloned().unwrap_or(Value::Null)
}

pub fn get_str(key: &str) -> String {
    match get(key) {
        Value::String(s) => s,
        Value::Null => String::new(),
        other => crate::pyval::py_str(&other),
    }
}

pub fn get_list(key: &str) -> Vec<String> {
    match get(key) {
        Value::Array(a) => a.iter().map(crate::pyval::py_str).collect(),
        _ => Vec::new(),
    }
}

fn field(key: &str) -> Option<&'static Map<String, Value>> {
    FIELDS.iter().find(|f| f["key"] == key)
}

fn label(f: &Map<String, Value>) -> String {
    f["label"].as_str().unwrap_or("").to_string()
}

fn coerce(f: &Map<String, Value>, value: &Value) -> Result<Value, String> {
    let kind = f["kind"].as_str().unwrap_or("");
    match kind {
        "dirs" | "list" => {
            let items: Vec<String> = match value {
                Value::String(s) => s.replace('\r', "").split('\n').map(|x| x.trim().to_string()).collect(),
                Value::Array(a) => a.iter().map(|x| crate::pyval::py_str(x).trim().to_string()).collect(),
                Value::Null => Vec::new(),
                other => vec![crate::pyval::py_str(other).trim().to_string()],
            };
            Ok(Value::Array(items.into_iter().filter(|s| !s.is_empty()).map(Value::String).collect()))
        }
        "choice" => {
            let ok = f["choices"].as_array().map(|c| c.iter().any(|x| &x[0] == value)).unwrap_or(false);
            if ok {
                Ok(value.clone())
            } else {
                Err(format!("「{}」の値が正しくありません", label(f)))
            }
        }
        "json" => {
            let v = match value {
                Value::String(s) => {
                    if s.trim().is_empty() {
                        return Ok(f["default"].clone());
                    }
                    serde_json::from_str::<Value>(s).map_err(|_| format!("「{}」は JSON で書いてください", label(f)))?
                }
                other => other.clone(),
            };
            if !v.is_object() {
                return Err(format!("「{}」は {{…}} の形で書いてください", label(f)));
            }
            Ok(v)
        }
        "number" => {
            let s = crate::pyval::py_str(value);
            let bad = || format!("「{}」は数値で入力してください", label(f));
            if matches!(value, Value::Null) {
                return Err(bad());
            }
            if s.contains('.') {
                let x = crate::vba::py_float(&s).ok_or_else(bad)?;
                Ok(crate::value::num_json(x))
            } else {
                match value {
                    Value::Bool(b) => Ok(Value::from(*b as i64)),
                    _ => crate::vba::py_int(&s).map(Value::from).ok_or_else(bad),
                }
            }
        }
        _ => Ok(match value {
            Value::Null => Value::String(String::new()),
            other => Value::String(crate::pyval::py_str(other).trim().to_string()),
        }),
    }
}

/// 画面から受け取った値を保存する(知らない項目は無視)
pub fn save(values: &Map<String, Value>) -> Result<Map<String, Value>, String> {
    let mut current = load();
    for (k, v) in values {
        if let Some(f) = field(k) {
            current.insert(k.clone(), coerce(f, v)?);
        }
    }
    let path = settings_path();
    if let Some(p) = path.parent() {
        let _ = std::fs::create_dir_all(p);
    }
    let defs = defaults();
    let changed: Map<String, Value> =
        current.iter().filter(|(k, v)| !py_eq(v, defs.get(*k).unwrap_or(&Value::Null))).map(|(k, v)| (k.clone(), v.clone())).collect();
    let text = pyjson::dumps_indent(&Value::Object(changed.clone()), 2);
    {
        let _g = LOCK.lock().unwrap();
        let tmp = path.with_extension("json.tmp");
        std::fs::write(&tmp, text).map_err(|e| e.to_string())?;
        std::fs::rename(&tmp, &path).map_err(|e| e.to_string())?;
    }
    crate::logs::forget_dir();
    crate::logs::data_saved(&path.to_string_lossy(), &format!("{}項目", changed.len()), 0.0, "設定");
    Ok(current)
}

/// Python の == (1 == 1.0 は等しい)
pub fn py_eq(a: &Value, b: &Value) -> bool {
    match (a, b) {
        (Value::Number(x), Value::Number(y)) => x.as_f64() == y.as_f64(),
        (Value::Bool(x), Value::Number(y)) | (Value::Number(y), Value::Bool(x)) => Some(*x as i64 as f64) == y.as_f64(),
        (Value::Array(x), Value::Array(y)) => x.len() == y.len() && x.iter().zip(y).all(|(p, q)| py_eq(p, q)),
        (Value::Object(x), Value::Object(y)) => x.len() == y.len() && x.iter().all(|(k, v)| y.get(k).map(|w| py_eq(v, w)).unwrap_or(false)),
        _ => a == b,
    }
}

/// 設定画面に出す項目一覧(現在値つき)
pub fn describe() -> Vec<Value> {
    let cur = load();
    FIELDS
        .iter()
        .map(|f| {
            let mut item = f.clone();
            let k = f["key"].as_str().unwrap();
            let v = cur.get(k).cloned().unwrap_or(Value::Null);
            item.insert("is_default".into(), Value::Bool(py_eq(&v, &f["default"])));
            item.insert("value".into(), v);
            // Python は value を先に入れてから is_default(辞書の順番)
            let isd = item.remove("is_default").unwrap();
            item.insert("is_default".into(), isd);
            Value::Object(item)
        })
        .collect()
}
