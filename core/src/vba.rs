//! VBA / Excel と同じ結果を出すための小さな部品(Python 版 `vba_compat.py` と同じ動き)。
//!
//! - `Dim x As Single` は 32bit 浮動小数で丸まる(`f32r`)
//! - `Format$(x, "0.000")` は四捨五入(0.5 は 0 から遠い方へ)。2進の誤差は有効15桁に直してから扱う
//! - `Application.Round / RoundUp / RoundDown` は Excel 関数で、15桁に丸めてから処理する
//! - 文字列をセルへ入れると Excel が数値・日付に変換する(`cell_value`)
//!
//! 業務の処理はこの部品だけを使い、丸め方を各所で独自に書かない。

use crate::value::V;
use chrono::{Datelike, Duration, NaiveDate, NaiveDateTime, NaiveTime, Timelike};
use once_cell::sync::Lazy;
use regex::Regex;

pub fn excel_epoch() -> NaiveDateTime {
    NaiveDate::from_ymd_opt(1899, 12, 30).unwrap().and_hms_opt(0, 0, 0).unwrap()
}

// ---------------------------------------------------------------------------
// Python の数値の書き方
// ---------------------------------------------------------------------------

/// Python の `repr(float)` / `str(float)`
pub fn float_repr(f: f64) -> String {
    crate::pyjson::float_repr(f)
}

/// 全角などの数字(Unicode の 10 進数字)を半角にする(Python の float()/int() は受け付ける)
pub fn ascii_digits(s: &str) -> String {
    s.chars()
        .map(|c| match c.to_digit(10) {
            Some(d) if !c.is_ascii_digit() => char::from(b'0' + d as u8),
            _ => match c as u32 {
                0xFF10..=0xFF19 => char::from(b'0' + (c as u32 - 0xFF10) as u8),
                _ => c,
            },
        })
        .collect()
}

/// Python の `float(s)`(前後の空白は許す。全角数字も許す)
pub fn py_float(s: &str) -> Option<f64> {
    let t = ascii_digits(s.trim());
    let low = t.to_ascii_lowercase();
    match low.as_str() {
        "inf" | "+inf" | "infinity" | "+infinity" => return Some(f64::INFINITY),
        "-inf" | "-infinity" => return Some(f64::NEG_INFINITY),
        "nan" | "+nan" | "-nan" => return Some(f64::NAN),
        _ => {}
    }
    if t.is_empty() || t.contains(|c: char| c == ',' || c.is_whitespace()) {
        return None;
    }
    let t = t.replace('_', "");
    t.parse::<f64>().ok()
}

/// Python の `int(s)`(10進)
pub fn py_int(s: &str) -> Option<i64> {
    let t = ascii_digits(s.trim()).replace('_', "");
    t.parse::<i64>().ok()
}

/// 有効 p 桁の 10 進(仮数の数字と指数)。`format(x, ".{p-1}e")` と同じ丸め
fn sig_digits(x: f64, p: usize) -> (bool, String, i32) {
    let s = format!("{:.*e}", p.saturating_sub(1), x.abs());
    let (m, e) = s.split_once('e').unwrap();
    let digits: String = m.chars().filter(|c| c.is_ascii_digit()).collect();
    (x.is_sign_negative(), digits, e.parse().unwrap())
}

fn strip_zeros(s: &str) -> String {
    if s.contains('.') {
        let t = s.trim_end_matches('0');
        t.trim_end_matches('.').to_string()
    } else {
        s.to_string()
    }
}

/// Python の `format(x, ".{p}g")`
pub fn format_g(x: f64, p: usize) -> String {
    if x.is_nan() {
        return "nan".into();
    }
    if x.is_infinite() {
        return if x > 0.0 { "inf".into() } else { "-inf".into() };
    }
    let p = p.max(1);
    if x == 0.0 {
        return if x.is_sign_negative() { "-0".into() } else { "0".into() };
    }
    let (neg, digits, exp) = sig_digits(x, p);
    let sign = if neg { "-" } else { "" };
    if exp >= -4 && (exp as i64) < p as i64 {
        let decimals = (p as i32 - 1 - exp).max(0) as usize;
        let body = format!("{:.*}", decimals, x.abs());
        format!("{sign}{}", strip_zeros(&body))
    } else {
        let mant = if digits.len() > 1 { format!("{}.{}", &digits[..1], &digits[1..]) } else { digits.clone() };
        let mant = strip_zeros(&mant);
        format!("{sign}{mant}e{}{:02}", if exp < 0 { '-' } else { '+' }, exp.abs())
    }
}

// ---------------------------------------------------------------------------
// 型
// ---------------------------------------------------------------------------

/// VBA `Single` に代入したときの値
pub fn f32r(x: f64) -> f64 {
    x as f32 as f64
}

/// VBA `CInt` / `CLng`(0.5 は偶数へ。Python の round)
pub fn cint(x: f64) -> i64 {
    py_round(x) as i64
}

/// Python の `round(x)`(偶数丸め)
pub fn py_round(x: f64) -> f64 {
    let r = x.round();
    if (x - x.trunc()).abs() == 0.5 {
        2.0 * (x / 2.0).round()
    } else {
        r
    }
}

// ---------------------------------------------------------------------------
// 15 桁の 10 進(Decimal(format(f, ".15g")))と丸め
// ---------------------------------------------------------------------------

#[derive(Clone, Copy, PartialEq)]
pub enum Rounding {
    HalfUp,
    Up,
    Down,
}

/// 15 桁の 10 進に直してから、小数 `decimals` 桁に丸めた文字(Decimal.quantize → format "f")
pub fn quantize15(x: f64, decimals: i32, mode: Rounding) -> Result<String, String> {
    if !x.is_finite() {
        return Err(format!("数値ではありません: {}", float_repr(x)));
    }
    let neg = x.is_sign_negative();
    let (digits, exp) = if x == 0.0 {
        ("0".to_string(), 0)
    } else {
        let (_n, d, e) = sig_digits(x, 15);
        (d, e)
    };
    // 値 = digits × 10^(exp - (len-1))。小数 decimals 桁の整数 N = 値 × 10^decimals
    let len = digits.len() as i32;
    let shift = exp - (len - 1) + decimals;
    let mut n: Vec<u8> = digits.bytes().map(|b| b - b'0').collect();
    if shift >= 0 {
        n.extend(std::iter::repeat(0).take(shift as usize));
    } else {
        let cut = (-shift) as usize;
        let (keep, rest): (Vec<u8>, Vec<u8>) = if cut >= n.len() {
            let mut rest = vec![0u8; cut - n.len()];
            rest.extend(n.iter());
            (vec![0], rest)
        } else {
            (n[..n.len() - cut].to_vec(), n[n.len() - cut..].to_vec())
        };
        let up = match mode {
            Rounding::HalfUp => rest.first().map(|d| *d >= 5).unwrap_or(false),
            Rounding::Up => rest.iter().any(|d| *d != 0),
            Rounding::Down => false,
        };
        n = keep;
        if up {
            let mut i = n.len();
            loop {
                if i == 0 {
                    n.insert(0, 1);
                    break;
                }
                i -= 1;
                if n[i] == 9 {
                    n[i] = 0;
                } else {
                    n[i] += 1;
                    break;
                }
            }
        }
    }
    // 先頭の 0 を落とす(少なくとも1桁)
    while n.len() > 1 && n[0] == 0 {
        n.remove(0);
    }
    let mut s: String = n.iter().map(|d| char::from(b'0' + d)).collect();
    if decimals > 0 {
        let d = decimals as usize;
        if s.len() <= d {
            s = format!("{}{}", "0".repeat(d + 1 - s.len()), s);
        }
        let (a, b) = s.split_at(s.len() - d);
        s = format!("{a}.{b}");
    } else if decimals < 0 {
        // Decimal の指数が正(例: 1E+1)のときの "f" は桁を補った整数
        s = format!("{s}{}", "0".repeat((-decimals) as usize));
    }
    Ok(if neg { format!("-{s}") } else { s })
}

// ---------------------------------------------------------------------------
// 文字列 → 数値
// ---------------------------------------------------------------------------

static VAL_RE: Lazy<Regex> = Lazy::new(|| Regex::new(r"^[ \t\r\n]*([+-]?)[ \t]*(\d*)(?:\.(\d*))?(?:[eEdD]([+-]?\d+))?").unwrap());
pub static NUMERIC_RE: Lazy<Regex> =
    Lazy::new(|| Regex::new(r"^\s*[+-]?(?:\d+(?:,\d{3})*(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?\s*$").unwrap());

/// VBA `Val()`
pub fn vba_val(v: &V) -> f64 {
    match v {
        V::Empty => 0.0,
        V::Bool(b) => {
            if *b {
                -1.0
            } else {
                0.0
            }
        }
        V::Int(i) => *i as f64,
        V::Num(f) => *f,
        other => vba_val_str(&py_str(other)),
    }
}

pub fn vba_val_str(s: &str) -> f64 {
    let text = s.replace([' ', '\t'], "");
    let Some(m) = VAL_RE.captures(&text) else { return 0.0 };
    let sign = m.get(1).map(|x| x.as_str()).unwrap_or("");
    let ip = m.get(2).map(|x| x.as_str()).unwrap_or("");
    let fp = m.get(3).map(|x| x.as_str());
    let ex = m.get(4).map(|x| x.as_str());
    if ip.is_empty() && fp.map(|f| f.is_empty()).unwrap_or(true) {
        return 0.0;
    }
    let mut num = format!("{sign}{}.{}", if ip.is_empty() { "0" } else { ip }, fp.filter(|f| !f.is_empty()).unwrap_or("0"));
    if let Some(e) = ex {
        num.push('e');
        num.push_str(e);
    }
    py_float(&num).unwrap_or(0.0)
}

/// VBA `IsNumeric()`
pub fn is_numeric(v: &V) -> bool {
    match v {
        V::Empty | V::Bool(_) | V::Int(_) | V::Num(_) => true,
        V::Dt(_) | V::Time(_) => false,
        V::Str(s) => NUMERIC_RE.is_match(s),
    }
}

pub fn is_numeric_str(s: &str) -> bool {
    NUMERIC_RE.is_match(s)
}

/// VBA の暗黙の数値化(`CDbl`)。空の文字列・数値にならない文字列はエラー(実行時エラー13)
pub fn to_double(v: &V) -> Result<f64, String> {
    match v {
        V::Empty => Ok(0.0),
        V::Str(s) if s.is_empty() => Err("型が一致しません: 空の文字列".into()),
        V::Bool(b) => Ok(if *b { -1.0 } else { 0.0 }),
        V::Int(i) => Ok(*i as f64),
        V::Num(f) => Ok(*f),
        V::Dt(_) | V::Time(_) => Ok(to_serial(v).unwrap_or(0.0)),
        V::Str(s) => {
            let t = s.trim();
            if NUMERIC_RE.is_match(t) {
                py_float(&t.replace(',', "")).ok_or_else(|| format!("型が一致しません: {}", py_repr_str(s)))
            } else {
                Err(format!("型が一致しません: {}", py_repr_str(s)))
            }
        }
    }
}

/// 文字列の Python の repr('…')
pub fn py_repr_str(s: &str) -> String {
    if s.contains('\'') && !s.contains('"') {
        format!("\"{s}\"")
    } else {
        format!("'{}'", s.replace('\\', "\\\\").replace('\'', "\\'"))
    }
}

// ---------------------------------------------------------------------------
// 丸め・書式
// ---------------------------------------------------------------------------

/// VBA `Format$(x, "0")` / `"0.0"` / `"0.00"` / `"0.000"`
pub fn format_fixed(v: &V, decimals: i32) -> String {
    let x = match v {
        V::Empty => return String::new(),
        V::Str(s) if s.is_empty() => return String::new(),
        V::Str(s) => {
            if !is_numeric_str(s) {
                return s.clone();
            }
            match py_float(&s.trim().replace(',', "")) {
                Some(f) => f,
                None => return s.clone(),
            }
        }
        V::Bool(b) => {
            if *b {
                -1.0
            } else {
                0.0
            }
        }
        V::Int(i) => *i as f64,
        V::Num(f) => *f,
        V::Dt(_) | V::Time(_) => to_serial(v).unwrap_or(0.0),
    };
    quantize15(x, decimals, Rounding::HalfUp).unwrap_or_default()
}

pub fn format_fixed_f(x: f64, decimals: i32) -> String {
    format_fixed(&V::Num(x), decimals)
}

/// VBA `Format(x, "#")`(整数へ四捨五入、0 は空文字)
pub fn format_hash(v: &V) -> String {
    if v.is_blank() {
        return String::new();
    }
    let s = format_fixed(v, 0);
    if s == "0" || s == "-0" {
        String::new()
    } else {
        s
    }
}

fn q(x: f64, digits: i32, mode: Rounding) -> f64 {
    quantize15(x, digits, mode).ok().and_then(|s| s.parse::<f64>().ok()).unwrap_or(x)
}

/// Excel `ROUND`
pub fn excel_round(x: f64, digits: i32) -> f64 {
    q(x, digits, Rounding::HalfUp)
}
/// Excel `ROUNDUP`
pub fn excel_roundup(x: f64, digits: i32) -> f64 {
    q(x, digits, Rounding::Up)
}
/// Excel `ROUNDDOWN`
pub fn excel_rounddown(x: f64, digits: i32) -> f64 {
    q(x, digits, Rounding::Down)
}

/// セルの表示形式 "0" / "0.000" で見える文字
pub fn excel_number_format(v: &V, decimals: i32) -> String {
    match v {
        V::Empty => String::new(),
        V::Str(s) => s.clone(),
        other => format_fixed(other, decimals),
    }
}

/// Excel の「標準」表示に近い文字
pub fn general_text(v: &V) -> String {
    match v {
        V::Empty => String::new(),
        V::Bool(b) => if *b { "TRUE" } else { "FALSE" }.into(),
        V::Int(i) => i.to_string(),
        V::Num(f) => {
            if f.is_nan() {
                return String::new();
            }
            if f.is_finite() && *f == f.trunc() && f.abs() < 1e11 {
                return format!("{}", *f as i64);
            }
            format_g(*f, 10)
        }
        V::Dt(d) => {
            if d.hour() == 0 && d.minute() == 0 && d.second() == 0 {
                format!("{}/{}/{}", d.year(), d.month(), d.day())
            } else {
                format!("{}/{}/{} {}:{:02}", d.year(), d.month(), d.day(), d.hour(), d.minute())
            }
        }
        V::Time(t) => format!("{}:{:02}", t.hour(), t.minute()),
        V::Str(s) => s.clone(),
    }
}

/// Python の `str(v)`
pub fn py_str(v: &V) -> String {
    match v {
        V::Empty => "None".into(),
        V::Bool(b) => if *b { "True" } else { "False" }.into(),
        V::Int(i) => i.to_string(),
        V::Num(f) => float_repr(*f),
        V::Str(s) => s.clone(),
        V::Dt(d) => {
            let us = d.and_utc().timestamp_subsec_micros();
            if us == 0 {
                d.format("%Y-%m-%d %H:%M:%S").to_string()
            } else {
                format!("{}.{:06}", d.format("%Y-%m-%d %H:%M:%S"), us)
            }
        }
        V::Time(t) => crate::value::iso_time(t),
    }
}

// ---------------------------------------------------------------------------
// 日付シリアル
// ---------------------------------------------------------------------------

pub fn to_serial(v: &V) -> Option<f64> {
    match v {
        V::Dt(d) => {
            let delta = *d - excel_epoch();
            let days = delta.num_days();
            let rest = delta - Duration::days(days);
            let secs = rest.num_seconds();
            let us = (rest - Duration::seconds(secs)).num_microseconds().unwrap_or(0);
            Some(days as f64 + secs as f64 / 86400.0 + us as f64 / 86400e6)
        }
        V::Time(t) => Some((t.hour() * 3600 + t.minute() * 60 + t.second()) as f64 / 86400.0),
        _ => None,
    }
}

pub fn from_serial(x: f64) -> NaiveDateTime {
    let days = x.floor();
    let secs = py_round((x - days) * 86400.0);
    excel_epoch() + Duration::days(days as i64) + Duration::seconds(secs as i64)
}

// ---------------------------------------------------------------------------
// セルへの代入(Excel の自動変換)
// ---------------------------------------------------------------------------

static DATE_RE: Lazy<Regex> =
    Lazy::new(|| Regex::new(r"^\s*(\d{4})/(\d{1,2})/(\d{1,2})(?:\s+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?\s*$").unwrap());
static TIME_RE: Lazy<Regex> = Lazy::new(|| Regex::new(r"^\s*(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?\s*$").unwrap());
static JDATE_RE: Lazy<Regex> = Lazy::new(|| Regex::new(r"^\s*(\d{4})年(\d{1,2})月(\d{1,2})日\s*$").unwrap());

fn gi(c: &regex::Captures, i: usize) -> i64 {
    c.get(i).and_then(|m| py_int(m.as_str())).unwrap_or(0)
}

fn mk_dt(y: i64, mo: i64, d: i64, h: i64, mi: i64, s: i64) -> Option<NaiveDateTime> {
    NaiveDate::from_ymd_opt(y as i32, mo as u32, d as u32)?.and_hms_opt(h as u32, mi as u32, s as u32)
}

/// VBA で `Cells(r, c) = v` としたあとセルに残る値
pub fn cell_value(v: &V) -> V {
    match v {
        V::Empty => V::Empty,
        V::Bool(b) => V::Bool(*b),
        V::Int(i) => V::Num(*i as f64),
        V::Num(f) => V::Num(*f),
        V::Dt(_) | V::Time(_) => v.clone(),
        V::Str(s) => cell_value_str(s),
    }
}

pub fn cell_value_str(s: &str) -> V {
    if s.is_empty() {
        return V::Empty;
    }
    if NUMERIC_RE.is_match(s) {
        return match py_float(&s.trim().replace(',', "")) {
            Some(f) => V::Num(f),
            None => V::Str(s.to_string()),
        };
    }
    if let Some(c) = DATE_RE.captures(s) {
        return match mk_dt(gi(&c, 1), gi(&c, 2), gi(&c, 3), gi(&c, 4), gi(&c, 5), gi(&c, 6)) {
            Some(d) => V::Dt(d),
            None => V::Str(s.to_string()),
        };
    }
    if let Some(c) = JDATE_RE.captures(s) {
        return match mk_dt(gi(&c, 1), gi(&c, 2), gi(&c, 3), 0, 0, 0) {
            Some(d) => V::Dt(d),
            None => V::Str(s.to_string()),
        };
    }
    if let Some(c) = TIME_RE.captures(s) {
        let (h, mi, se) = (gi(&c, 1), gi(&c, 2), gi(&c, 3));
        if h < 24 && mi < 60 && se < 60 {
            return V::Time(NaiveTime::from_hms_opt(h as u32, mi as u32, se as u32).unwrap());
        }
        return V::Str(s.to_string());
    }
    V::Str(s.to_string())
}

/// CSV を開いたときのセルの値
pub fn csv_cell(text: &str) -> V {
    cell_value_str(text)
}

/// VBA で日付として扱われる値を日時にする
pub fn parse_vba_datetime(v: &V) -> Option<NaiveDateTime> {
    match v {
        V::Empty => None,
        V::Str(s) if s.is_empty() => None,
        V::Dt(d) => Some(*d),
        V::Time(t) => Some(excel_epoch().date().and_time(*t)),
        V::Int(i) => Some(from_serial(*i as f64)),
        V::Num(f) => Some(from_serial(*f)),
        V::Bool(_) => None,
        V::Str(s) => match cell_value_str(s) {
            V::Dt(d) => Some(d),
            V::Time(t) => Some(excel_epoch().date().and_time(t)),
            _ => None,
        },
    }
}

/// VBA `Format$(日時, fmt)` のうち、この業務で使う書式だけ
pub fn format_datetime_vba(v: &V, fmt: &str) -> Result<String, String> {
    let Some(d) = parse_vba_datetime(v) else {
        return Ok(if v.is_blank() { String::new() } else { py_str(v) });
    };
    let (y, mo, da, h, mi) = (d.year(), d.month(), d.day(), d.hour(), d.minute());
    Ok(match fmt {
        "YYYY/mm/dd hh:mm" => format!("{y:04}/{mo:02}/{da:02} {h:02}:{mi:02}"),
        "YYYY/MM/DD" | "yyyy/mm/dd" => format!("{y:04}/{mo:02}/{da:02}"),
        "YYYY/mm/dd " => format!("{y:04}/{mo:02}/{da:02} "),
        "yyyy/m/d" => format!("{y}/{mo}/{da}"),
        "yyyy.mm" => format!("{y:04}.{mo:02}"),
        "yyyymm" => format!("{y:04}{mo:02}"),
        "yyyymmdd" => format!("{y:04}{mo:02}{da:02}"),
        "h:mm" => format!("{h}:{mi:02}"),
        "hh:mm" => format!("{h:02}:{mi:02}"),
        " hh:mm" => format!(" {h:02}:{mi:02}"),
        _ => return Err(format!("未対応の日付書式です: {fmt}")),
    })
}

/// 日本語環境の VBA `CStr(日付)`
pub fn vba_cstr_datetime(d: &NaiveDateTime) -> String {
    if d.hour() == 0 && d.minute() == 0 && d.second() == 0 {
        format!("{:04}/{:02}/{:02}", d.year(), d.month(), d.day())
    } else {
        format!("{:04}/{:02}/{:02} {}:{:02}:{:02}", d.year(), d.month(), d.day(), d.hour(), d.minute(), d.second())
    }
}

/// 数値を文字列連結したときの文字(`"～" & x`)
pub fn vba_str_num(v: &V) -> String {
    match v {
        V::Empty => String::new(),
        V::Num(f) => {
            if f.is_finite() && *f == f.trunc() && f.abs() < 1e15 {
                format!("{}", *f as i64)
            } else {
                format_g(*f, 15)
            }
        }
        other => py_str(other),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn 書き方はpythonと同じ() {
        assert_eq!(format_g(1528.8555555555554, 10), "1528.855556");
        assert_eq!(format_g(0.00001234, 10), "1.234e-05");
        assert_eq!(format_g(123456789012.0, 10), "1.23456789e+11");
        assert_eq!(format_fixed_f(2.675, 2), "2.68");
        assert_eq!(format_fixed_f(-0.0001, 3), "-0.000");
        assert_eq!(format_fixed_f(10.0, 3), "10.000");
        assert_eq!(format_fixed(&V::s("abc"), 3), "abc");
        assert_eq!(excel_roundup(10.0 + 10.0 * 0.005, 2), 10.05);
        assert_eq!(excel_round(0.125, 2), 0.13);
        assert_eq!(excel_rounddown(-1.239, 2), -1.23);
        assert_eq!(cint(2.5), 2);
        assert_eq!(cint(3.5), 4);
        assert_eq!(vba_val_str("12.00mm"), 12.0);
        assert_eq!(vba_val_str(" 1 2"), 12.0);
        assert_eq!(vba_val_str(""), 0.0);
        assert!(is_numeric(&V::s("1,234.5")));
        assert!(!is_numeric(&V::s("abc")));
        assert_eq!(cell_value(&V::s("04103685")), V::Num(4103685.0));
        assert_eq!(general_text(&V::Num(12.0)), "12");
        assert_eq!(general_text(&V::Num(0.1 + 0.2)), "0.3");
        assert_eq!(vba_str_num(&V::Num(0.1 + 0.2)), "0.3");
        assert_eq!(f32r(0.1), 0.10000000149011612);
    }
}
