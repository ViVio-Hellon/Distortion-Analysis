//! アプリの決まり(config/app.json)とデータフォルダ(Python 版 config.py と同じ決め方)。
//!
//! データフォルダ: `INSPECTION_TOOL_DATA_DIR` → `%LOCALAPPDATA%\AIM検査データツール` → ツールのフォルダの `data`

use once_cell::sync::Lazy;
use serde_json::Value;
use std::path::PathBuf;

pub const APP_DIR_NAME: &str = "AIM検査データツール";
pub const APP_JSON: &str = include_str!("../../config/app.json");

pub static APP_INFO: Lazy<Value> = Lazy::new(|| serde_json::from_str(APP_JSON).unwrap_or(Value::Null));

pub fn app_id() -> String {
    APP_INFO.get("app_id").and_then(|v| v.as_str()).unwrap_or("nlm.aim-inspection").to_string()
}
pub fn display_name() -> String {
    APP_INFO.get("display_name").and_then(|v| v.as_str()).unwrap_or("AIM検査データツール").to_string()
}
pub fn version() -> String {
    APP_INFO.get("version").and_then(|v| v.as_str()).unwrap_or("0.0.0").to_string()
}

/// ツールのフォルダ(exe のある場所。開発中は上へたどって config/app.json のある所)
pub fn base_dir() -> PathBuf {
    if let Ok(r) = std::env::var("AIM_TOOL_ROOT") {
        if !r.trim().is_empty() {
            return PathBuf::from(r);
        }
    }
    let exe = std::env::current_exe().unwrap_or_default();
    let mut dir = exe.parent().map(|p| p.to_path_buf()).unwrap_or_default();
    let start = dir.clone();
    for _ in 0..6 {
        if dir.join("config").join("app.json").is_file() {
            return dir;
        }
        match dir.parent() {
            Some(p) => dir = p.to_path_buf(),
            None => break,
        }
    }
    start
}

pub fn legacy_data_dir() -> PathBuf {
    base_dir().join("data")
}

pub fn default_data_dir() -> PathBuf {
    match std::env::var("LOCALAPPDATA") {
        Ok(b) if !b.trim().is_empty() => PathBuf::from(b).join(APP_DIR_NAME),
        _ => legacy_data_dir(),
    }
}

pub fn data_dir() -> PathBuf {
    let d = match std::env::var("INSPECTION_TOOL_DATA_DIR") {
        Ok(v) if !v.is_empty() => PathBuf::from(v),
        _ => default_data_dir(),
    };
    let _ = std::fs::create_dir_all(&d);
    d
}

pub fn db_path() -> PathBuf {
    data_dir().join("inspection.db")
}

pub fn runtime_dir() -> PathBuf {
    let d = data_dir().join("runtime");
    let _ = std::fs::create_dir_all(&d);
    d
}
