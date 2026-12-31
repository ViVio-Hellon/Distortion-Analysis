//! Python 版のセル・値(None / bool / int / float / str / datetime / time)を表す型。
//!
//! Python 版は値の型で動きが変わる(`general_text` は int と float で書き方が違う、など)ので、
//! Rust でも同じ区別を持つ。JSON に書くときの形も Python 版と同じにする(`to_json` / `from_json`)。

use chrono::{NaiveDate, NaiveDateTime, NaiveTime, Timelike};
use serde_json::{json, Value as J};

#[derive(Clone, Debug, PartialEq)]
pub enum V {
    Empty,
    Bool(bool),
    Int(i64),
    Num(f64),
    Str(String),
    Dt(NaiveDateTime),
    Time(NaiveTime),
}

impl Default for V {
    fn default() -> Self {
        V::Empty
    }
}

impl V {
    pub fn s(text: impl Into<String>) -> V {
        V::Str(text.into())
    }
    pub fn is_empty(&self) -> bool {
        matches!(self, V::Empty)
    }
    /// Python の `v in (None, "")`
    pub fn is_blank(&self) -> bool {
        match self {
            V::Empty => true,
            V::Str(s) => s.is_empty(),
            _ => false,
        }
    }
    /// 数値(bool は除く)
    pub fn is_number(&self) -> bool {
        matches!(self, V::Int(_) | V::Num(_))
    }
    pub fn as_f64(&self) -> Option<f64> {
        match self {
            V::Int(i) => Some(*i as f64),
            V::Num(f) => Some(*f),
            _ => None,
        }
    }
    pub fn as_str(&self) -> Option<&str> {
        match self {
            V::Str(s) => Some(s),
            _ => None,
        }
    }
    /// Python の真偽
    pub fn truthy(&self) -> bool {
        match self {
            V::Empty => false,
            V::Bool(b) => *b,
            V::Int(i) => *i != 0,
            V::Num(f) => *f != 0.0,
            V::Str(s) => !s.is_empty(),
            V::Dt(_) | V::Time(_) => true,
        }
    }

    /// Python 版の Sheet.to_doc と同じ JSON(日時は {"d": iso}、時刻は {"t": iso})
    pub fn to_json(&self) -> J {
        match self {
            V::Empty => J::Null,
            V::Bool(b) => J::Bool(*b),
            V::Int(i) => json!(i),
            V::Num(f) => num_json(*f),
            V::Str(s) => J::String(s.clone()),
            V::Dt(d) => json!({ "d": iso_datetime(d) }),
            V::Time(t) => json!({ "t": iso_time(t) }),
        }
    }

    pub fn from_json(v: &J) -> V {
        match v {
            J::Null => V::Empty,
            J::Bool(b) => V::Bool(*b),
            J::Number(n) => {
                if n.is_f64() {
                    V::Num(n.as_f64().unwrap_or(0.0))
                } else if let Some(i) = n.as_i64() {
                    V::Int(i)
                } else {
                    V::Num(n.as_f64().unwrap_or(0.0))
                }
            }
            J::String(s) => V::Str(s.clone()),
            J::Object(m) => {
                if let Some(J::String(s)) = m.get("d") {
                    if let Some(d) = parse_iso_datetime(s) {
                        return V::Dt(d);
                    }
                }
                if let Some(J::String(s)) = m.get("t") {
                    if let Some(t) = parse_iso_time(s) {
                        return V::Time(t);
                    }
                }
                V::Str(v.to_string())
            }
            J::Array(_) => V::Str(v.to_string()),
        }
    }
}

/// 小数の JSON(整数に見えても小数として持つ。Python の float と同じ)
pub fn num_json(f: f64) -> J {
    if f.is_finite() {
        J::Number(serde_json::Number::from_f64(f).unwrap_or_else(|| 0.into()))
    } else {
        J::Null
    }
}

/// Python の `datetime.isoformat()`(秒まで。マイクロ秒があれば付ける)
pub fn iso_datetime(d: &NaiveDateTime) -> String {
    let us = d.and_utc().timestamp_subsec_micros();
    if us == 0 {
        d.format("%Y-%m-%dT%H:%M:%S").to_string()
    } else {
        format!("{}.{:06}", d.format("%Y-%m-%dT%H:%M:%S"), us)
    }
}

pub fn iso_time(t: &NaiveTime) -> String {
    let us = t.nanosecond() / 1000;
    if us == 0 {
        t.format("%H:%M:%S").to_string()
    } else {
        format!("{}.{:06}", t.format("%H:%M:%S"), us)
    }
}

pub fn parse_iso_datetime(s: &str) -> Option<NaiveDateTime> {
    for f in ["%Y-%m-%dT%H:%M:%S%.f", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d %H:%M:%S%.f", "%Y-%m-%d %H:%M:%S"] {
        if let Ok(d) = NaiveDateTime::parse_from_str(s, f) {
            return Some(d);
        }
    }
    NaiveDate::parse_from_str(s, "%Y-%m-%d").ok().and_then(|d| d.and_hms_opt(0, 0, 0))
}

pub fn parse_iso_time(s: &str) -> Option<NaiveTime> {
    NaiveTime::parse_from_str(s, "%H:%M:%S%.f").or_else(|_| NaiveTime::parse_from_str(s, "%H:%M:%S")).ok()
}

impl From<f64> for V {
    fn from(f: f64) -> V {
        V::Num(f)
    }
}
impl From<&str> for V {
    fn from(s: &str) -> V {
        V::Str(s.to_string())
    }
}
impl From<String> for V {
    fn from(s: String) -> V {
        V::Str(s)
    }
}
impl From<i64> for V {
    fn from(i: i64) -> V {
        V::Int(i)
    }
}
impl From<bool> for V {
    fn from(b: bool) -> V {
        V::Bool(b)
    }
}
