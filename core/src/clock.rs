//! いまの時刻。試験(見本との比べ)では `AIM_TOOL_FAKE_NOW="2026-11-23 10:00:00"` で止める。

use chrono::{Local, NaiveDate, NaiveDateTime};

pub fn now() -> NaiveDateTime {
    if let Ok(s) = std::env::var("AIM_TOOL_FAKE_NOW") {
        if let Ok(d) = NaiveDateTime::parse_from_str(s.trim(), "%Y-%m-%d %H:%M:%S") {
            return d;
        }
    }
    Local::now().naive_local()
}

pub fn today() -> NaiveDate {
    now().date()
}

/// Python 版 db.now_text(): "YYYY-MM-DD HH:MM:SS"
pub fn now_text() -> String {
    now().format("%Y-%m-%d %H:%M:%S").to_string()
}
