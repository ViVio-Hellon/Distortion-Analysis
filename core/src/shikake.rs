//! 仕掛データ(引当一覧・オーダー一覧)の読み込み(Python 版 shikake.py と同じ)。

pub use crate::shikake_tables::*;
use crate::sheet::{compare_literal, cstr, VbaRuntimeError};
use crate::value::V;
use crate::vba;
use chrono::{NaiveDate, NaiveDateTime};
use once_cell::sync::Lazy;
use regex::Regex;
use serde_json::{json, Map, Value};
use std::collections::BTreeMap;

pub const DATE_FMT: &str = "yyyy/mm/dd";
const BLANK_HIKI_COL: usize = 95;
type E = VbaRuntimeError;

pub fn mid(s: &str, start: usize, len: usize) -> String {
    s.chars().skip(start - 1).take(len).collect()
}

pub fn trim(s: &str) -> String {
    s.trim_matches(' ').to_string()
}

pub fn vba_lines(text: &str) -> Vec<String> {
    let t = match text.find('\x1a') {
        Some(i) => &text[..i],
        None => text,
    };
    if t.is_empty() {
        return Vec::new();
    }
    let mut parts: Vec<String> = t.replace("\r\n", "\r").split('\r').map(|s| s.to_string()).collect();
    if parts.last().map(|s| s.is_empty()).unwrap_or(false) {
        parts.pop();
    }
    parts
}

fn num(v: &V) -> Result<f64, E> {
    match v {
        V::Empty => Ok(0.0),
        V::Int(i) => Ok(*i as f64),
        V::Num(f) => Ok(*f),
        o => {
            let s = vba::py_str(o);
            if !s.trim().is_empty() && vba::is_numeric_str(&s) {
                Ok(vba::py_float(&s.trim().replace(',', "")).unwrap_or(0.0))
            } else {
                Err(E::new(13, format!("型が一致しません(「{s}」を数値にできません)")))
            }
        }
    }
}

fn round0(x: f64) -> f64 {
    vba::excel_round(x, 0)
}

fn clng(v: &V) -> Result<i64, E> {
    Ok(vba::cint(num(v)?))
}

fn format_date(s: &str, pos: usize) -> String {
    format!("{}/{}/{}", mid(s, pos, 2), mid(s, pos + 2, 2), mid(s, pos + 4, 2))
}

fn must_text(s: &str) -> Result<V, E> {
    if s.trim_matches(' ').is_empty() {
        return Err(E::new(13, "型が一致しません(工程の重量が空です)"));
    }
    Ok(V::s(s))
}

type Row = BTreeMap<usize, V>;

fn g(r: &Row, c: usize) -> V {
    r.get(&c).cloned().unwrap_or(V::Empty)
}

fn hikkb(c: &str) -> &'static str {
    match c {
        "F" => "S指定",
        "W" => "W指定",
        "T" => "調整",
        "A" => "全量",
        _ => "",
    }
}

pub fn parse_hiki_line(buf: &str) -> Result<Row, E> {
    let mut d = Row::new();
    for (col, start, len, t) in HIKI_FIELDS {
        let v = mid(buf, start, len);
        d.insert(col, V::s(if t { trim(&v) } else { v }));
    }
    d.insert(BLANK_HIKI_COL, V::s(""));
    if compare_literal(&g(&d, 38), &V::Int(0))? > 0 {
        let x = round0(num(&g(&d, 87))? / num(&g(&d, 38))?);
        d.insert(86, V::Num(x));
    }
    if compare_literal(&g(&d, 38), &V::Int(0))? > 0 {
        let x = round0(num(&g(&d, 89))? / num(&g(&d, 38))?);
        d.insert(88, V::Num(x));
    }
    let alsbno = vba::cint(num(&g(&d, 80))?);
    let mut scrs = String::new();
    for t in (1..=alsbno).rev() {
        let t = t as usize;
        scrs = format!("{} {}", trim(&mid(buf, 1153 + 79 * (t - 1), 4)), scrs).trim_start_matches(' ').to_string();
    }
    d.insert(79, V::s(scrs));
    let (mut stbn, mut sjsbw, mut stbjw, mut sjsbj) = (String::new(), 0.0f64, 0.0f64, String::new());
    let mut sj_int = true;
    for t in (1..=alsbno).rev() {
        let t = t as usize;
        stbjw = num(&must_text(&mid(buf, 1201 + 79 * (t - 1), 8))?)?;
        if stbjw > 0.0 {
            stbn = mid(buf, 1153 + 79 * (t - 1), 4);
            sjsbw = num(&must_text(&mid(buf, 1185 + 79 * (t - 1), 8))?)?;
            sjsbj = format_date(buf, 1217 + 79 * (t - 1));
            sj_int = false;
            break;
        }
        sj_int = false;
    }
    // Python は初期値が int 0(sjsbw)・float 0.0(stbjw)
    d.insert(81, V::s(stbn));
    d.insert(82, if sj_int && sjsbw == 0.0 { V::Num(0.0) } else { V::Num(sjsbw) });
    d.insert(83, V::Num(stbjw));
    d.insert(84, V::s(sjsbj));
    if sjsbw > 0.0 {
        d.insert(32, V::Num(round0(num(&g(&d, 88))? * stbjw / sjsbw)));
        d.insert(33, V::Num(round0(num(&g(&d, 89))? * stbjw / sjsbw)));
        d.insert(40, V::Num(extended(stbjw, sjsbw, 100.0)));
    }
    d.insert(15, V::s(if mid(buf, 380, 1) == "0" { String::new() } else { format_date(buf, 380) }));
    d.insert(19, V::s(hikkb(&mid(buf, 3692, 1))));
    d.insert(20, V::s(vba::format_fixed(&V::s(trim(&mid(buf, 3696, 8))), 0)));
    for col in [28, 29, 30, 31, 36, 37, 34, 35, 41, 42] {
        d.insert(col, V::s(""));
    }
    for (col, pos) in MANAGEMENT_DATES {
        d.insert(col, V::s(if mid(buf, pos, 1) == "0" { String::new() } else { format_date(buf, pos) }));
    }
    let o = if g(&d, 44).as_str() == Some("") { "H_ord" } else { "Z_ord" };
    d.insert(99, V::s(o));
    Ok(d)
}

fn div(a: &V, b: &V) -> Result<f64, E> {
    let (x, y) = (num(a)?, num(b)?);
    if y == 0.0 {
        return Err(if x == 0.0 { E::new(6, "オーバーフローしました") } else { E::new(11, "0 で除算しました") });
    }
    Ok(x / y)
}

fn veq(a: &V, b: &V) -> bool {
    a == b
}

pub fn check_hikmw(rows: &mut [Row]) -> Result<(), E> {
    for r in 1..=rows.len() {
        let (mut hjm, mut hjw, hjtm, hjtw, acm, acw, mut nm, mut nw): (i64, i64, i64, i64, i64, i64, i64, i64);
        let mut dead = String::new();
        let kb = cstr(&g(&rows[r - 1], 19));
        let same = r >= 2 && veq(&g(&rows[r - 1], 3), &g(&rows[r - 2], 3));
        let row = rows[r - 1].clone();
        let prev = |c: usize| if r >= 2 { g(&rows[r - 2], c) } else { V::Empty };
        let mut set100: Option<&str> = None;
        hjm = 0;
        hjw = 0;
        if same {
            match kb.as_str() {
                "S指定" => {
                    hjm = clng(&g(&row, 20))?;
                    hjw = vba::cint(num(&g(&row, 20))? * num(&g(&row, 38))?);
                }
                "W指定" => {
                    hjm = vba::cint(round0(div(&g(&row, 20), &g(&row, 38))?));
                    hjw = vba::cint(hjm as f64 * num(&g(&row, 38))?);
                }
                "全量" => {
                    if num(&g(&row, 89))? - num(&prev(31))? < 0.0 {
                        hjm = 0;
                        hjw = 0;
                    } else {
                        hjm = vba::cint(num(&g(&row, 88))? - num(&prev(30))?);
                        hjw = vba::cint(num(&g(&row, 89))? - num(&prev(31))?);
                    }
                }
                "調整" => {
                    hjm = 0;
                    hjw = 0;
                }
                _ => {}
            }
            let mut k = 1;
            while r - k >= 1 && veq(&g(&rows[r - (k - 1) - 1], 3), &g(&rows[r - k - 1], 3)) {
                if cstr(&g(&rows[r - k - 1], 19)) == "調整" {
                    hjm = 0;
                    hjw = 0;
                    set100 = Some("調整②");
                    break;
                }
                k += 1;
            }
            hjtm = vba::cint(hjm as f64 + num(&prev(30))?);
            hjtw = vba::cint(hjw as f64 + num(&prev(31))?);
            if num(&g(&row, 33))? >= hjtw as f64 {
                nm = hjm;
                nw = hjw;
            } else {
                if num(&g(&row, 33))? - num(&prev(37))? < 0.0 {
                    nm = 0;
                    nw = 0;
                } else {
                    nm = vba::cint(num(&g(&row, 32))? - num(&prev(36))?);
                    nw = vba::cint(num(&g(&row, 33))? - num(&prev(37))?);
                }
                dead = "Dec".into();
            }
            acm = vba::cint(nm as f64 + num(&prev(36))?);
            acw = vba::cint(nw as f64 + num(&prev(37))?);
        } else {
            match kb.as_str() {
                "S指定" => {
                    hjm = clng(&g(&row, 20))?;
                    hjw = vba::cint(num(&g(&row, 20))? * num(&g(&row, 38))?);
                }
                "W指定" => {
                    hjm = vba::cint(round0(div(&g(&row, 20), &g(&row, 38))?));
                    hjw = vba::cint(hjm as f64 * num(&g(&row, 38))?);
                }
                "全量" => {
                    hjm = clng(&g(&row, 88))?;
                    hjw = clng(&g(&row, 89))?;
                }
                "調整" => {
                    hjm = 0;
                    hjw = 0;
                    set100 = Some("調整①");
                }
                _ => {}
            }
            hjtm = hjm;
            hjtw = hjw;
            if num(&g(&row, 33))? >= hjw as f64 {
                nm = hjm;
                nw = hjw;
            } else {
                nm = clng(&g(&row, 32))?;
                nw = clng(&g(&row, 33))?;
                dead = "Dec".into();
            }
            acm = nm;
            acw = nw;
        }
        let w = &mut rows[r - 1];
        if let Some(s) = set100 {
            w.insert(100, V::s(s));
        }
        for (c, v) in [(28, hjm), (29, hjw), (30, hjtm), (31, hjtw), (36, acm), (37, acw), (34, nm), (35, nw)] {
            w.insert(c, V::Int(v));
        }
        w.insert(39, V::s(dead));
    }
    Ok(())
}

// --- x87 の拡張精度(仮数 64 ビット)で1演算ずつ丸める a / b * k ---

/// f64 を (仮数, 指数) に(値 = m * 2^e)
fn decompose(x: f64) -> (u128, i32) {
    let bits = x.to_bits();
    let exp = ((bits >> 52) & 0x7ff) as i32;
    let frac = bits & ((1u64 << 52) - 1);
    if exp == 0 {
        (frac as u128, -1074)
    } else {
        ((frac | (1u64 << 52)) as u128, exp - 1075)
    }
}

/// 有理数 n / d * 2^e(n, d > 0)を 2進 bits 桁に偶数丸め → (仮数, 指数)
fn round_ratio(n: u128, d: u128, e: i32, bits: u32) -> (u128, i32) {
    // n/d を [2^(bits-1), 2^bits) に入るよう桁をずらして割る
    let (mut n, mut d, mut e) = (n, d, e);
    while n >= d << bits {
        d <<= 1;
        e += 1;
    }
    while n < d << (bits - 1) {
        n <<= 1;
        e -= 1;
    }
    let mut q = n / d;
    let r = n % d;
    if 2 * r > d || (2 * r == d && q % 2 == 1) {
        q += 1;
        if q == 1u128 << bits {
            q >>= 1;
            e += 1;
        }
    }
    (q, e)
}

fn to_f64(m: u128, e: i32) -> f64 {
    (m as f64) * 2f64.powi(e)
}

pub fn extended(a: f64, b: f64, k: f64) -> f64 {
    if a == 0.0 {
        return 0.0;
    }
    let neg = (a < 0.0) != (b < 0.0);
    let (ma, ea) = decompose(a.abs());
    let (mb, eb) = decompose(b.abs());
    let (q, eq) = round_ratio(ma, mb, ea - eb, 64);
    let (mk, ek) = decompose(k.abs());
    // q * k(仮数 64 + 53 ビット)を 64 ビットへ、さらに Double(53 ビット)へ
    let prod = q * mk;
    let (p, ep) = round_ratio(prod, 1, eq + ek, 64);
    let (p2, ep2) = round_ratio(p, 1, ep, 53);
    let v = to_f64(p2, ep2);
    if neg != (k < 0.0) {
        -v
    } else {
        v
    }
}

// ---------------------------------------------------------------------------
// セルへの書き込み
// ---------------------------------------------------------------------------

static US_DATE: Lazy<Regex> = Lazy::new(|| Regex::new(r"^\s*(\d{1,2})[/-](\d{1,2})(?:[/-](\d{2}|\d{4}))?\s*$").unwrap());
static ISO_DATE: Lazy<Regex> = Lazy::new(|| Regex::new(r"^\s*(\d{4})[/-](\d{1,2})[/-](\d{1,2})\s*$").unwrap());
static YYMMDD: Lazy<Regex> = Lazy::new(|| Regex::new(r"^\s*(\d{2})/(\d{2})/(\d{2})\s*$").unwrap());
static ISO_DT: Lazy<Regex> = Lazy::new(|| Regex::new(r"^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2})(?::(\d{2}))?)?$").unwrap());

fn pint(s: &str) -> i64 {
    vba::ascii_digits(s).parse().unwrap_or(0)
}

fn mkdt(y: i64, m: i64, d: i64, hh: i64, mi: i64, ss: i64) -> Option<NaiveDateTime> {
    NaiveDate::from_ymd_opt(y as i32, m as u32, d as u32).and_then(|x| x.and_hms_opt(hh as u32, mi as u32, ss as u32))
}

pub fn us_cell_value(s: &str, today: NaiveDate) -> V {
    if s.is_empty() {
        return V::Empty;
    }
    let t = s.trim();
    if !t.is_empty() && vba::is_numeric_str(t) {
        return V::Num(vba::py_float(&t.replace(',', "")).unwrap_or(0.0));
    }
    if let Some(m) = ISO_DATE.captures(t) {
        return mkdt(pint(&m[1]), pint(&m[2]), pint(&m[3]), 0, 0, 0).map(V::Dt).unwrap_or_else(|| V::s(s));
    }
    if let Some(m) = US_DATE.captures(t) {
        use chrono::Datelike;
        let (mo, d) = (pint(&m[1]), pint(&m[2]));
        let year = match m.get(3) {
            None => today.year() as i64,
            Some(y) if y.as_str().chars().count() == 2 => {
                let y = pint(y.as_str());
                if y < 30 {
                    2000 + y
                } else {
                    1900 + y
                }
            }
            Some(y) => pint(y.as_str()),
        };
        return mkdt(year, mo, d, 0, 0, 0).map(V::Dt).unwrap_or_else(|| V::s(s));
    }
    V::s(s)
}

pub fn to_cell(v: &V, fmt: &str, today: NaiveDate) -> V {
    match v {
        V::Empty => V::Empty,
        V::Str(s) => {
            if fmt.is_empty() || fmt == "@" {
                return V::s(s.strip_prefix('\'').unwrap_or(s));
            }
            if fmt == DATE_FMT {
                if let Some(m) = YYMMDD.captures(s) {
                    let (yy, mo, d) = (pint(&m[1]), pint(&m[2]), pint(&m[3]));
                    return mkdt(if yy < 30 { 2000 + yy } else { 1900 + yy }, mo, d, 0, 0, 0).map(V::Dt).unwrap_or_else(|| V::s(s.clone()));
                }
            }
            us_cell_value(s, today)
        }
        V::Bool(b) => V::Bool(*b),
        o => V::Num(o.as_f64().unwrap_or(0.0)),
    }
}

pub fn order_format(n: u32) -> &'static str {
    match n % 10 {
        1 => "@",
        2 => "0",
        3 => "0.0",
        4 => "0.00",
        5 => "0.000",
        6 => DATE_FMT,
        7 => "0.00000",
        _ => "@",
    }
}

pub fn parse_order_text(text: &str, today: NaiveDate) -> Vec<Vec<V>> {
    let lines = vba_lines(text);
    lines
        .iter()
        .skip(1)
        .map(|buf| {
            ORDER_COLS
                .iter()
                .enumerate()
                .map(|(j, (start, len, f, _))| {
                    let v = mid(buf, *start, *len);
                    let v = if j == 0 { trim(&format!("'{v}")) } else { trim(&v) };
                    to_cell(&V::s(v), order_format(*f), today)
                })
                .collect()
        })
        .collect()
}

pub fn order_headers() -> Vec<String> {
    ORDER_COLS.iter().map(|c| c.3.to_string()).collect()
}

pub fn hiki_headers() -> Vec<String> {
    HIKI_COLS.iter().map(|c| c.0.to_string()).collect()
}

pub fn parse_hiki_text(text: &str, today: NaiveDate) -> Result<Vec<Vec<V>>, E> {
    let mut rows = Vec::new();
    for buf in vba_lines(text) {
        rows.push(parse_hiki_line(&buf)?);
    }
    if rows.len() > 20000 {
        return Err(E::new(9, "インデックスが有効範囲にありません(20000 行を超えています)"));
    }
    check_hikmw(&mut rows)?;
    Ok(rows.iter().map(|r| (1..=136).map(|c| to_cell(&g(r, c), HIKI_COLS[c - 1].1, today)).collect()).collect())
}

// ---------------------------------------------------------------------------
// 読み込み元
// ---------------------------------------------------------------------------

pub struct Loaded {
    pub source: String,
    pub path: String,
    pub file_time: String,
    pub headers: Vec<String>,
    pub rows: Vec<Vec<V>>,
    pub notes: Vec<String>,
}

pub enum LoadErr {
    NotFound(String),
    Os(String),
    Vba(E),
}

pub fn text_path(folder: &str, pattern: &str, today: NaiveDate) -> String {
    crate::pypath::join(folder, &pattern.replace("{yyyymmdd}", &today.format("%Y%m%d").to_string()))
}

pub fn find_text_file(folder: &str, pattern: &str, today: NaiveDate) -> (String, Option<NaiveDate>) {
    let path = text_path(folder, pattern, today);
    if !pattern.contains("{yyyymmdd}") {
        return (path, None);
    }
    if std::path::Path::new(&path).is_file() {
        return (path, Some(today));
    }
    let (pre, post) = pattern.split_once("{yyyymmdd}").unwrap();
    let rx = Regex::new(&format!("(?i)^{}(\\d{{8}}){}$", regex::escape(pre), regex::escape(post))).unwrap();
    let Ok(rd) = std::fs::read_dir(folder) else { return (path, Some(today)) };
    let mut best: Option<(NaiveDate, String)> = None;
    for e in rd.flatten() {
        let name = e.file_name().to_string_lossy().to_string();
        let Some(m) = rx.captures(&name) else { continue };
        let Ok(d) = NaiveDate::parse_from_str(&vba::ascii_digits(&m[1]), "%Y%m%d") else { continue };
        let full = crate::pypath::join(folder, &name);
        if std::path::Path::new(&full).is_file() && best.as_ref().map(|b| d > b.0).unwrap_or(true) {
            best = Some((d, full));
        }
    }
    match best {
        Some((d, p)) => (p, Some(d)),
        None => (path, Some(today)),
    }
}

pub fn file_time(path: &str) -> String {
    let t = std::fs::metadata(path).and_then(|m| m.modified()).ok();
    let Some(t) = t else { return String::new() };
    let dt: chrono::DateTime<chrono::Local> = t.into();
    dt.format("%Y/%m/%d %-H:%M:%S").to_string()
}

pub fn read_text_file(path: &str) -> std::io::Result<String> {
    let data = std::fs::read(path)?;
    Ok(if data.starts_with(b"\xef\xbb\xbf") { String::from_utf8_lossy(&data[3..]).to_string() } else { crate::nas::decode_cp932_lossy(&data) })
}

pub fn load_text(kind: &str, path: &str, today: NaiveDate) -> Result<Loaded, LoadErr> {
    if !std::path::Path::new(path).is_file() {
        return Err(LoadErr::NotFound(path.into()));
    }
    let t0 = std::time::Instant::now();
    let text = read_text_file(path).map_err(|e| LoadErr::Os(e.to_string()))?;
    let (rows, headers, what) = if kind == "hiki" {
        (parse_hiki_text(&text, today).map_err(LoadErr::Vba)?, hiki_headers(), "仕掛データ(引当・テキスト)")
    } else {
        (parse_order_text(&text, today), order_headers(), "仕掛データ(オーダー・テキスト)")
    };
    crate::logs::data_read(path, &rows.len().to_string(), t0.elapsed().as_secs_f64(), what);
    Ok(Loaded { source: "text".into(), path: path.into(), file_time: file_time(path), headers, rows, notes: Vec::new() })
}

// --- 仕掛台帳(sqlite3) ---

pub const DB_KEYS: [&str; 3] = ["引当", "受注", "ロット"];

pub struct DbConfig {
    pub dirs: Vec<String>,
    pub files: BTreeMap<String, String>,
    pub table: String,
    pub columns: Value,
    pub cache_dir: String,
}

fn isfile_t(path: &str) -> bool {
    let (tx, rx) = std::sync::mpsc::channel();
    let p = path.to_string();
    std::thread::spawn(move || {
        let _ = tx.send(std::path::Path::new(&p).is_file());
    });
    rx.recv_timeout(std::time::Duration::from_secs(5)).unwrap_or(false)
}

pub fn find_db(cfg: &DbConfig, key: &str) -> Option<String> {
    let name = cfg.files.get(key).cloned().unwrap_or_default();
    if name.is_empty() {
        return None;
    }
    for d in &cfg.dirs {
        if !d.is_empty() && crate::reach::reachable(d) {
            let p = crate::pypath::join(d, &name);
            if isfile_t(&p) {
                return Some(p);
            }
        }
    }
    None
}

fn decode(raw: &[u8]) -> String {
    match std::str::from_utf8(raw) {
        Ok(s) => s.to_string(),
        Err(_) => crate::nas::decode_cp932_lossy(raw),
    }
}

fn copy_local(path: &str, cache_dir: &str) -> std::io::Result<String> {
    std::fs::create_dir_all(cache_dir)?;
    let md = std::fs::metadata(path)?;
    let mtime = md.modified()?.duration_since(std::time::UNIX_EPOCH).map(|d| d.as_secs_f64()).unwrap_or(0.0).trunc() as i64;
    let base = crate::pypath::basename(path);
    let dst = crate::pypath::join(cache_dir, &format!("{base}.{mtime}.{}.sqlite3", md.len()));
    if !std::path::Path::new(&dst).is_file() {
        let tmp = format!("{dst}.tmp");
        std::fs::copy(path, &tmp)?;
        let wal = format!("{path}-wal");
        if std::path::Path::new(&wal).is_file() {
            std::fs::copy(&wal, format!("{tmp}-wal"))?;
        }
        std::fs::rename(&tmp, &dst)?;
        if std::path::Path::new(&format!("{tmp}-wal")).is_file() {
            std::fs::rename(format!("{tmp}-wal"), format!("{dst}-wal"))?;
        }
        let dname = crate::pypath::basename(&dst);
        for e in std::fs::read_dir(cache_dir)?.flatten() {
            let old = e.file_name().to_string_lossy().to_string();
            if old.starts_with(&format!("{base}.")) && !old.starts_with(&dname) {
                let _ = std::fs::remove_file(crate::pypath::join(cache_dir, &old));
            }
        }
    }
    Ok(dst)
}

/// 台帳の値(Python の sqlite3 が返す形)
#[derive(Clone, Debug)]
pub enum DbV {
    Null,
    Int(i64),
    Real(f64),
    Text(String),
}

pub type DbRow = BTreeMap<String, DbV>;

pub fn read_db(path: &str, table: &str, cache_dir: &str) -> Result<(Vec<String>, Vec<DbRow>, String), String> {
    let t0 = std::time::Instant::now();
    let local = copy_local(path, cache_dir).map_err(|e| e.to_string())?;
    let conn = rusqlite::Connection::open_with_flags(&local, rusqlite::OpenFlags::SQLITE_OPEN_READ_ONLY).map_err(|e| e.to_string())?;
    conn.query_row("SELECT count(*) FROM sqlite_master", [], |_| Ok(())).map_err(|e| e.to_string())?;
    let mut st = conn.prepare(&format!("SELECT * FROM \"{}\"", table.replace('"', "\"\""))).map_err(|e| e.to_string())?;
    let cols: Vec<String> = st.column_names().iter().map(|s| s.to_string()).collect();
    let n = cols.len();
    let rows: Vec<DbRow> = st
        .query_map([], |r| {
            let mut m = DbRow::new();
            for i in 0..n {
                use rusqlite::types::ValueRef;
                let v = match r.get_ref(i)? {
                    ValueRef::Null => DbV::Null,
                    ValueRef::Integer(x) => DbV::Int(x),
                    ValueRef::Real(x) => DbV::Real(x),
                    ValueRef::Text(t) => DbV::Text(decode(t)),
                    ValueRef::Blob(b) => DbV::Text(decode(b)),
                };
                m.insert(cols[i].clone(), v);
            }
            Ok(m)
        })
        .map_err(|e| e.to_string())?
        .collect::<Result<_, _>>()
        .map_err(|e| e.to_string())?;
    let made = conn
        .query_row("SELECT \"値\" FROM \"_更新情報\" WHERE \"項目\"=?", ["作成日時"], |r| {
            Ok(match r.get_ref(0)? {
                rusqlite::types::ValueRef::Text(t) => decode(t),
                rusqlite::types::ValueRef::Integer(i) => i.to_string(),
                rusqlite::types::ValueRef::Real(f) => crate::pyjson::float_repr(f),
                _ => "None".into(),
            })
        })
        .map(|s| s.replace('T', " "))
        .unwrap_or_default();
    crate::logs::data_read(&format!("{path}「{table}」"), &rows.len().to_string(), t0.elapsed().as_secs_f64(), "仕掛台帳");
    Ok((cols, rows, made))
}

fn key(v: Option<&DbV>) -> String {
    match v {
        None | Some(DbV::Null) => String::new(),
        Some(DbV::Int(i)) => i.to_string(),
        Some(DbV::Real(f)) if *f == f.trunc() => (f.trunc() as i64).to_string(),
        Some(DbV::Real(f)) => crate::pyjson::float_repr(*f),
        Some(DbV::Text(s)) => s.trim().to_string(),
    }
}

fn db_value(v: Option<&DbV>, fmt: &str, cell_fmt: &str, today: NaiveDate) -> V {
    let s = match v {
        None | Some(DbV::Null) => return V::Empty,
        Some(DbV::Int(i)) => vba::vba_str_num(&V::Num(*i as f64)),
        Some(DbV::Real(f)) => vba::vba_str_num(&V::Num(*f)),
        Some(DbV::Text(t)) => t.clone(),
    };
    let mut s = s.trim_matches(' ').to_string();
    if fmt == "000" {
        if !s.is_empty() && s.chars().all(|c| crate::pystr::isdigit(c)) && s.chars().count() < 3 {
            s = format!("{}{s}", "0".repeat(3 - s.chars().count()));
        }
    } else if fmt == "0" {
        s = vba::format_fixed(&V::s(s), 0);
    }
    if let Some(m) = ISO_DT.captures(&s) {
        if cell_fmt == DATE_FMT {
            let gi = |i: usize| m.get(i).map(|x| pint(x.as_str())).unwrap_or(0);
            if let Some(d) = mkdt(gi(1), gi(2), gi(3), gi(4), gi(5), gi(6)) {
                return V::Dt(d);
            }
        }
    }
    to_cell(&V::s(s), cell_fmt, today)
}

fn split(spec: &str) -> (String, String, String) {
    let (t, rest) = spec.split_once('.').unwrap_or((spec, ""));
    let (c, f) = rest.split_once('|').unwrap_or((rest, ""));
    (t.trim().into(), c.trim().into(), f.trim().into())
}

pub fn load_db(cfg: &DbConfig, kind: &str, today: NaiveDate) -> Result<Loaded, LoadErr> {
    let paths: BTreeMap<&str, Option<String>> = DB_KEYS.iter().map(|k| (*k, find_db(cfg, k))).collect();
    let need: Vec<&str> = if kind == "hiki" { vec!["引当", "受注", "ロット"] } else { vec!["受注"] };
    if paths[need[0]].is_none() {
        return Err(LoadErr::NotFound(cfg.files.get(need[0]).cloned().unwrap_or_else(|| need[0].to_string())));
    }
    let mut tables: BTreeMap<&str, (Vec<String>, Vec<DbRow>)> = BTreeMap::new();
    let mut notes = Vec::new();
    let mut made = String::new();
    for k in &need {
        if let Some(p) = &paths[k] {
            let (cols, data, when) = read_db(p, &cfg.table, &cfg.cache_dir).map_err(LoadErr::Os)?;
            tables.insert(k, (cols, data));
            if *k == need[0] {
                made = when;
            }
        } else {
            notes.push(format!("{} が見つからないため、その列は空です", cfg.files.get(*k).cloned().unwrap_or_else(|| "None".into())));
        }
    }
    let mapping: Map<String, Value> = cfg.columns.get(if kind == "hiki" { "引当一覧" } else { "オーダー一覧" }).and_then(|v| v.as_object()).cloned().unwrap_or_default();
    let headers = if kind == "hiki" { hiki_headers() } else { order_headers() };
    for (head, spec) in &mapping {
        let (t, col, _) = split(spec.as_str().unwrap_or(""));
        if let Some((cols, _)) = tables.get(t.as_str()) {
            if !cols.contains(&col) {
                notes.push(format!("{t}の列「{col}」がありません(「{}」は空)", head.replace("\r\n", "")));
            }
        }
    }
    let juchu: BTreeMap<String, DbRow> = tables.get("受注").map(|t| t.1.iter().rev().map(|r| (key(r.get("受注番号")), r.clone())).collect()).unwrap_or_default();
    let mut lots: BTreeMap<String, DbRow> = BTreeMap::new();
    let mut by_insp: BTreeMap<String, DbRow> = BTreeMap::new();
    if let Some((_, data)) = tables.get("ロット") {
        for r in data {
            lots.entry(key(r.get("ﾛｯﾄ番号"))).or_insert_with(|| r.clone());
            let i = key(r.get("検査番号"));
            if !i.trim_matches('0').is_empty() {
                by_insp.entry(i).or_insert_with(|| r.clone());
            }
        }
    }
    // Python の dict 内包表記は後の行が勝つ
    let juchu: BTreeMap<String, DbRow> = {
        let mut m = BTreeMap::new();
        if let Some((_, data)) = tables.get("受注") {
            for r in data {
                m.insert(key(r.get("受注番号")), r.clone());
            }
        }
        let _ = juchu;
        m
    };
    let base = &tables[if kind == "hiki" { "引当" } else { "受注" }].1;
    let empty = DbRow::new();
    let mut rows = Vec::new();
    for src in base {
        let mut related: BTreeMap<&str, &DbRow> = BTreeMap::new();
        if kind == "hiki" {
            related.insert("引当", src);
            related.insert("受注", juchu.get(&key(src.get("受注番号"))).unwrap_or(&empty));
            let lot = key(src.get("ﾛｯﾄ番号"));
            let insp = key(src.get("検査番号"));
            let found = if let Some(r) = lots.get(&lot) {
                r
            } else if !insp.trim_matches('0').is_empty() && by_insp.contains_key(&insp) {
                &by_insp[&insp]
            } else {
                let n = lot.chars().count();
                let alt = format!("{}0", lot.chars().take(n.saturating_sub(1)).collect::<String>());
                if n > 1 && !lot.ends_with('0') && lots.contains_key(&alt) {
                    &lots[&alt]
                } else {
                    &empty
                }
            };
            related.insert("ロット", found);
        } else {
            related.insert("受注", src);
        }
        let mut row = vec![V::Empty; headers.len()];
        for (head, spec) in &mapping {
            if head == "表面" {
                continue;
            }
            let Some(j) = headers.iter().position(|h| h == head) else { continue };
            let (t, col, fmt) = split(spec.as_str().unwrap_or(""));
            let cell_fmt = if kind == "hiki" { HIKI_COLS[j].1 } else { order_format(ORDER_COLS[j].2) };
            row[j] = db_value(related.get(t.as_str()).and_then(|r| r.get(&col)), &fmt, cell_fmt, today);
        }
        rows.push(row);
    }
    let p = paths[if kind == "hiki" { "引当" } else { "受注" }].clone().unwrap_or_default();
    if kind == "hiki" {
        notes.push("仕掛台帳には引当区分・単重などが無いため、実質引当の計算の列は空です(表題・積合せ票には使いません)。".into());
    }
    let when = if !made.is_empty() { format!("台帳の作成 {made}") } else if !p.is_empty() { file_time(&p) } else { String::new() };
    Ok(Loaded { source: "db".into(), path: p, file_time: when, headers, rows, notes: notes.into_iter().filter(|n| !n.is_empty()).collect() })
}

pub fn probe_db(cfg: &DbConfig) -> Vec<Value> {
    DB_KEYS
        .iter()
        .map(|k| {
            let p = find_db(cfg, k);
            let mut item = json!({"key": k, "file": cfg.files.get(*k).cloned().unwrap_or_default(), "path": p.clone().unwrap_or_default(), "ok": false});
            match p {
                Some(p) => match read_db(&p, &cfg.table, &cfg.cache_dir) {
                    Ok((cols, rows, made)) => {
                        item["ok"] = json!(true);
                        item["rows"] = json!(rows.len());
                        item["columns"] = json!(cols);
                        item["time"] = json!(if made.is_empty() { file_time(&p) } else { made });
                    }
                    Err(e) => item["error"] = json!(e),
                },
                None => item["error"] = json!("見つかりません"),
            }
            item
        })
        .collect()
}
