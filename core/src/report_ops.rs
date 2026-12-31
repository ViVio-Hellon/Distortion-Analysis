//! 帳票(AIM実績)シートの手続き(Python 版 report_ops.py と同じ番地・同じ順番)。

use crate::sheet::{cstr, compare_literal, compare_variants, eq, rgb, to_double_cell, vba_replace, Asker, Sheet, Stop, VbaRuntimeError, BLACK};
use crate::value::V;
use crate::vba;
use chrono::{Duration, NaiveDateTime, Timelike};
use once_cell::sync::Lazy;
use serde_json::{json, Map, Value};

pub type R<T> = Result<T, Stop>;

pub static BLUE_FILL: Lazy<String> = Lazy::new(|| rgb(60, 130, 255));
pub static BROWN: Lazy<String> = Lazy::new(|| rgb(150, 100, 0));
pub static RED: Lazy<String> = Lazy::new(|| rgb(200, 0, 0));
pub static RED_E: Lazy<String> = Lazy::new(|| rgb(250, 0, 0));
pub static DARK_RED: Lazy<String> = Lazy::new(|| rgb(150, 0, 0));
pub static MID_FILL: Lazy<String> = Lazy::new(|| rgb(250, 200, 0));

pub const HIDDEN_COLS: [i64; 8] = [2, 3, 7, 8, 9, 10, 11, 15];
pub const DEFAULT_HIGH_PRECISION: [&str; 4] = ["H162", "H191", "H241", "H242"];

const HEADERS: [(i64, &str); 47] = [
    (1, "枚数"), (2, "開始"), (3, "終了"), (4, "ﾛｯﾄ№"), (5, "材質"), (6, "調質"), (7, "用途ｺｰﾄﾞ"), (8, "用途名"),
    (9, "製造\n板厚"), (10, "製造\n板幅"), (11, "製造\n板丈"), (12, "板厚\nmin"), (13, "板厚\nmax"), (14, "板厚\n偏差"),
    (15, "板厚\n平均"), (16, "板幅\nmin"), (17, "板幅\nmax"), (18, "板丈\nmin"), (19, "板丈\nmax"), (20, "対角\n線差"),
    (21, "ﾗﾃﾗﾙﾎﾞｰ"), (22, "幅反り"), (23, "丈反り"), (24, "ゲージ"), (25, "フリー反り\n欠陥名"), (26, "表面\n欠陥数"),
    (27, "裏面\n欠陥数"), (28, "判定"), (30, "板厚\nmin"), (31, "板厚\nmax"), (32, "板厚\n偏差"), (33, "板幅\nmin"),
    (34, "板幅\nmax"), (35, "板丈\nmin"), (36, "板丈\nmax"), (37, "対角線差"), (38, "ﾗﾃﾗﾙﾎﾞｰ"), (39, "幅反り"),
    (40, "丈反り"), (41, "ゲージ"), (42, "フリー反り\n欠陥名"), (43, "表面\n欠陥"), (58, "開始日付"), (59, "終了日付"),
    (60, "開始時間"), (61, "終了時間"), (0, ""),
];

const DATA_COLS: [(i64, usize, i32); 28] = [
    (14, 14, 2), (15, 16, 2), (16, 17, 1), (17, 19, 1), (18, 21, 1), (19, 23, 1), (20, 25, 1), (21, 27, 1),
    (22, 29, 2), (23, 31, 2), (24, 33, 2), (25, 35, 2), (26, 37, 3), (27, 38, 3),
    (30, 11, 3), (31, 13, 3), (32, 15, 2), (33, 18, 1), (34, 20, 1), (35, 22, 1), (36, 24, 1), (37, 26, 1),
    (38, 28, 1), (39, 30, 2), (40, 32, 2), (41, 34, 2), (42, 36, 2), (43, 39, 3),
];

/// (判定の文字, 文字色, 塗り)
fn judge_text(high: bool, code: &str) -> (&'static str, Option<String>, Option<String>) {
    match (high, code) {
        (true, "H") => ("高精度", None, Some(BLUE_FILL.clone())),
        (true, "M") => ("中精度", Some(BROWN.clone()), None),
        (true, "N") => ("廃棄", Some(RED.clone()), None),
        (false, "H") => ("製品", None, None),
        (false, "M") => ("判定待ち", Some(BROWN.clone()), None),
        (false, "N") => ("不良", Some(RED.clone()), None),
        (_, "S") => ("廃棄(ｽﾎﾟｯﾄ)", Some(RED.clone()), None),
        (_, "K") => ("ｽﾄｱ(製品)", None, None),
        (_, "E") => ("異常", Some(RED_E.clone()), None),
        (_, "G") => ("廃棄(ｽﾄｱ)", Some(RED.clone()), None),
        _ => ("-", None, None),
    }
}

#[derive(Clone, Debug)]
pub struct Options {
    pub force_high: bool,
    pub lot_convert: bool,
    pub sort: bool,
    pub packing: bool,
    pub rounding: String,
    pub high_codes: Vec<String>,
}

impl Options {
    pub fn from_dict(d: &Value, high_codes: Vec<String>) -> Result<Options, String> {
        let b = |k: &str, def: bool| d.get(k).map(crate::pyval::truthy).unwrap_or(def);
        let mut o = Options {
            force_high: b("force_high", false),
            lot_convert: b("lot_convert", true),
            sort: b("sort", true),
            packing: b("packing", false),
            rounding: d.get("rounding").map(crate::pyval::py_str).unwrap_or_else(|| "as_is".into()),
            high_codes: if high_codes.is_empty() { DEFAULT_HIGH_PRECISION.iter().map(|s| s.to_string()).collect() } else { high_codes },
        };
        if o.packing {
            o.sort = true;
        }
        if !["as_is", "round", "outward"].contains(&o.rounding.as_str()) {
            return Err("板厚の丸め方が正しくありません".into());
        }
        Ok(o)
    }
    pub fn to_dict(&self) -> Value {
        json!({"force_high": self.force_high, "lot_convert": self.lot_convert, "sort": self.sort, "packing": self.packing, "rounding": self.rounding})
    }
}

pub fn new_form() -> Value {
    json!({"H": ["0", "0", "0", "0", "0", "0"], "M": ["0", "0", "0", "0", "0", "0"], "N0": "0", "cb1": true, "cb2": true, "cb3": false,
           "rgb": ["255", "200", "200"], "lot_tmp": "", "temp_atu": "", "giji": false})
}

fn ty13(e: String) -> Stop {
    Stop::Vba(VbaRuntimeError::new(13, format!("型が一致しません({e})")))
}

fn td(v: &V) -> R<f64> {
    vba::to_double(v).map_err(ty13)
}

pub fn fill_color(form: &Value) -> R<String> {
    let mut c = Vec::new();
    for x in form["rgb"].as_array().cloned().unwrap_or_default().iter().take(3) {
        c.push(td(&V::from_json(x))?.trunc() as i64);
    }
    Ok(rgb(c[0], c[1], c[2]))
}

pub fn end_row(ws: &Sheet) -> i64 {
    ws.end_up(1)
}

fn eqs(v: &V, t: &str) -> bool {
    eq(v, &V::s(t)).unwrap_or(false)
}

pub fn is_high(ws: &Sheet, opts: &Options) -> bool {
    opts.high_codes.iter().any(|c| eqs(&ws.get(2, 7), c)) || opts.force_high
}

fn st(ws: &mut Sheet, r: i64, c: i64, k: &str, v: Value) {
    ws.style1(r, c, k, Some(v));
}

// ---------------------------------------------------------------------------
// 帳票出力
// ---------------------------------------------------------------------------

pub struct LotInput {
    pub itainfo: Vec<Vec<V>>,
    pub lotinfo: Vec<V>,
    pub label: String,
}

impl LotInput {
    pub fn ita(&self, i: usize, b: usize) -> String {
        self.itainfo[i - 1].get(b - 1).map(cstr).unwrap_or_default()
    }
    pub fn lot(&self, b: usize) -> String {
        if b > 0 && b <= self.lotinfo.len() {
            cstr(&self.lotinfo[b - 1])
        } else {
            String::new()
        }
    }
}

fn ff(s: &str, d: i32) -> V {
    V::s(vba::format_fixed(&V::s(s), d))
}

fn fdt(v: &V, f: &str) -> String {
    vba::format_datetime_vba(v, f).unwrap_or_default()
}

pub fn labels(ws: &mut Sheet) {
    for (c, t) in HEADERS {
        if c > 0 {
            ws.set(1, c, V::s(t));
        }
    }
}

pub fn write_data(ws: &mut Sheet, li: &LotInput, opts: &Options) -> R<()> {
    let mut n = ws.end_up(1) + 1;
    let high = opts.high_codes.contains(&li.lot(20)) || opts.force_high;
    for i in 1..=li.itainfo.len() {
        ws.set(n, 1, ff(&li.ita(i, 1), 0));
        ws.set(n, 2, V::s(fdt(&V::s(li.ita(i, 8)), "YYYY/mm/dd hh:mm")));
        ws.set(n, 3, V::s(fdt(&V::s(li.ita(i, 9)), "YYYY/mm/dd hh:mm")));
        ws.set(n, 4, V::s(li.lot(2)));
        ws.set(n, 5, V::s(li.lot(9)));
        ws.set(n, 6, V::s(li.lot(10)));
        ws.set(n, 7, V::s(li.lot(20)));
        ws.set(n, 8, V::s(li.lot(21)));
        ws.set(n, 9, ff(&li.lot(11), 2));
        ws.set(n, 10, ff(&li.lot(12), 1));
        ws.set(n, 11, ff(&li.lot(13), 1));
        let (mn, mx) = (li.ita(i, 10), li.ita(i, 12));
        if mn.is_empty() || mx.is_empty() || opts.rounding == "as_is" {
            ws.set(n, 12, ff(&mn, 3));
            ws.set(n, 13, ff(&mx, 3));
        } else if opts.rounding == "round" {
            ws.set(n, 12, V::s(vba::format_fixed_f(vba::excel_round(td(&V::s(mn.clone()))?, 2), 2)));
            ws.set(n, 13, V::s(vba::format_fixed_f(vba::excel_round(td(&V::s(mx.clone()))?, 2), 2)));
        } else {
            ws.set(n, 12, V::s(vba::format_fixed_f(vba::excel_rounddown(td(&V::s(mn.clone()))?, 2), 3)));
            ws.set(n, 13, V::s(vba::format_fixed_f(vba::excel_roundup(td(&V::s(mx.clone()))?, 2), 3)));
        }
        for (col, src, dec) in DATA_COLS {
            ws.set(n, col, ff(&li.ita(i, src), dec));
        }
        let (text, color, fill) = judge_text(high, &li.ita(i, 6));
        ws.set(n, 28, V::s(text));
        if let Some(f) = fill {
            ws.fill(n, 28, Some(&f));
        }
        if let Some(c) = color {
            ws.font_color(n, 28, &c);
        }
        st(ws, n, 28, "al", json!("c"));
        n += 1;
    }
    Ok(())
}

fn working_minutes(ws: &Sheet, last: i64) -> f64 {
    let mut nums = Vec::new();
    for r in 2..=last {
        for c in [2, 3] {
            let v = ws.get(r, c);
            match v {
                V::Empty | V::Str(_) | V::Bool(_) => {}
                V::Int(i) => nums.push(i as f64),
                V::Num(f) => nums.push(f),
                o => nums.push(vba::to_serial(&o).unwrap_or(0.0)),
            }
        }
    }
    let mx = nums.iter().cloned().fold(f64::NAN, f64::max);
    let mn = nums.iter().cloned().fold(f64::NAN, f64::min);
    if nums.is_empty() {
        return 0.0;
    }
    (mx - mn) * 24.0 * 60.0
}

#[derive(Default, Debug)]
pub struct Counts {
    pub a: i64,
    pub b: i64,
    pub c: i64,
    pub d: i64,
    pub e: i64,
    pub f: i64,
    pub o: i64,
    pub p: i64,
    pub q: i64,
    pub rr: i64,
    pub ss: i64,
    pub tt: i64,
    pub g: i64,
    pub h: i64,
}

fn any_eq(ws: &Sheet, i: i64, cols: &[i64], t: &str) -> bool {
    cols.iter().any(|c| eqs(&ws.get(i, *c), t))
}

pub fn count_rows(ws: &Sheet, last: i64) -> Counts {
    let mut k = Counts::default();
    for i in 2..=last {
        let v = cstr(&ws.get(i, 28));
        match v.as_str() {
            "高精度" | "製品" => k.a += 1,
            "中精度" | "判定待ち" => {
                k.b += 1;
                let fa = any_eq(ws, i, &[30, 31], "M");
                let fh = any_eq(ws, i, &[39, 40, 41], "M");
                if fa && fh {
                    k.f += 1;
                } else if fa {
                    k.d += 1;
                } else if fh {
                    k.e += 1;
                }
            }
            "廃棄" | "不良" => {
                k.c += 1;
                let na = any_eq(ws, i, &[30, 31], "N");
                let nh = any_eq(ws, i, &[39, 40, 41], "N");
                let nw = any_eq(ws, i, &[33, 34], "N");
                let nl = any_eq(ws, i, &[35, 36], "N");
                if na && nh {
                    k.q += 1;
                } else if na {
                    k.o += 1;
                } else if nh {
                    k.p += 1;
                } else if nw && nl {
                    k.g += 1;
                } else if nw {
                    k.ss += 1;
                } else if nl {
                    k.tt += 1;
                }
            }
            "NG(ｽﾎﾟｯﾄ)" | "スポット" | "廃棄(ｽﾎﾟｯﾄ)" => {
                k.h += 1;
                k.c += 1;
            }
            _ => {}
        }
    }
    k.rr = k.c - k.o - k.p - k.q - k.ss - k.tt - k.g - k.h;
    k
}

fn summary_rows(ws: &mut Sheet, last: i64, k: &Counts, high: bool) {
    ws.set(last + 3, 4, V::s(if high { "高精度" } else { "製品" }));
    ws.set(last + 4, 4, V::s(if high { "中精度" } else { "判定待ち" }));
    ws.set(last + 3, 5, V::Int(k.a));
    ws.set(last + 3, 6, V::s("枚"));
    ws.set(last + 4, 5, V::Int(k.b));
    ws.set(last + 4, 6, V::s("枚"));
    ws.set(last + 5, 4, V::s("廃棄"));
    ws.set(last + 5, 5, V::Int(k.c));
    ws.set(last + 5, 6, V::s("枚"));
}

fn page_update(ws: &mut Sheet, kv: Value) {
    for (k, v) in kv.as_object().unwrap() {
        ws.page.insert(k.clone(), v.clone());
    }
}

pub fn print_setup(ws: &mut Sheet, li: &LotInput, opts: &Options, ask: &mut Asker) {
    let last = end_row(ws);
    let time1 = working_minutes(ws, last);
    let k = count_rows(ws, last);
    let high = is_high(ws, opts);
    summary_rows(ws, last, &k, high);
    ws.set(last + 9, 4, V::s("作業時間"));
    ws.set(last + 9, 5, V::s(vba::format_fixed_f(time1, 0)));
    ws.set(last + 9, 6, V::s("分"));
    for (off, text, val) in [(6, "板厚(minmax）", k.d), (7, "歪（巾丈ゲージ）", k.e), (8, "厚＆歪", k.f), (10, "厚公差外", k.o), (11, "歪公差外", k.p), (12, "厚＆歪公差外", k.q), (13, "外観異常", k.rr)] {
        ws.set(last + off, 4, V::s(text));
        ws.set(last + off, 5, V::Int(val));
        ws.set(last + off, 6, V::s("枚"));
    }
    if k.rr > 0 {
        ask.info("外観異常\n異常名称を記入してください");
    }
    for (off, text, val) in [(14, "巾寸法外れ", k.ss), (15, "丈寸法外れ", k.tt), (16, "巾丈寸法外れ", k.g)] {
        ws.set(last + off, 4, V::s(text));
        ws.set(last + off, 5, V::Int(val));
        ws.set(last + off, 6, V::s("枚"));
    }
    ws.set(last + 17, 4, V::s(format!("{} {}", li.lot(15), li.lot(16))));
    ws.set(last + 18, 4, V::s(li.lot(2)));
    ws.set(1, 44, V::s(li.lot(1)));
    ws.set(last + 20, 4, V::s("廃棄(ｽﾎﾟｯﾄ)"));
    ws.set(last + 20, 5, V::Int(k.h));
    ws.set(last + 20, 6, V::s("枚"));
    let mut right = 1;
    while !ws.get(1, right + 1).is_empty() {
        right += 1;
    }
    let down = ws.end_down(1, 1);
    if (1..=1048576).contains(&down) {
        ws.borders(1, 1, down.min(last + 21), right, "t", "t");
    }
    page_update(
        ws,
        json!({"print_area": [1, 1, last + 5, 29], "landscape": true, "fit": true, "header_left": "AIM実績", "header_right": "&D  印刷　",
               "margins": {"left": 0.7, "right": 0.7, "top": 0.5, "bottom": 0.3, "header": 0.3, "footer": 0.3}, "row_height": 20, "row1_height": 30}),
    );
    for c in 1..62 {
        st(ws, 1, c, "al", json!("c"));
    }
}

fn sl(s: &str, a: usize, b: usize) -> String {
    s.chars().skip(a).take(b.saturating_sub(a)).collect()
}

fn isn(s: &str) -> bool {
    vba::is_numeric_str(s)
}

pub fn lot_number_change(ws: &mut Sheet, ask: &mut Asker) -> R<()> {
    let last = end_row(ws);
    let (mut h, mut m, mut n) = (0, 0, 0);
    for i in 2..=last {
        if eqs(&ws.get(i, 28), "高精度") {
            h += 1;
        } else if eqs(&ws.get(i, 28), "中精度") {
            m += 1;
        } else if eqs(&ws.get(i, 28), "廃棄") {
            n += 1;
        }
    }
    let flag = if m > 0 && n > 0 && h > 0 {
        0
    } else if m == 0 && n == 0 && h > 0 {
        1
    } else if h == 0 && n == 0 && m > 0 {
        2
    } else if h == 0 && m == 0 && n > 0 {
        3
    } else if n == 0 && h > 0 && m > 0 {
        4
    } else if m == 0 && h > 0 && n > 0 {
        5
    } else if h == 0 && m > 0 && n > 0 {
        6
    } else {
        0
    };
    let d = |ws: &Sheet, i: i64| cstr(&ws.get(i, 4));
    for i in 2..=last {
        if !isn(&sl(&d(ws, i), 7, 8)) {
            let v = sl(&d(ws, i), 0, 7);
            ws.set(i, 4, V::s(v));
            if isn(&sl(&d(ws, i), 0, 7)) || !isn(&sl(&d(ws, i), 2, 3)) {
                continue;
            }
            let judge = ws.get(i, 28);
            let set6 = |ws: &mut Sheet, suffix: String| {
                let v = format!("{}{}", sl(&cstr(&ws.get(i, 4)), 0, 6), suffix);
                ws.set(i, 4, V::s(v));
            };
            if isn(&sl(&d(ws, i), 5, 7)) {
                if eqs(&judge, "高精度") {
                    if [0, 1, 4, 5].contains(&flag) {
                        set6(ws, "1".into());
                    }
                } else if eqs(&judge, "中精度") {
                    if [0, 2, 4, 6].contains(&flag) {
                        set6(ws, "2".into());
                    }
                } else if eqs(&judge, "廃棄") {
                    if flag == 5 {
                        set6(ws, "1".into());
                    } else if flag == 3 {
                        let v = sl(&d(ws, i), 0, 7);
                        ws.set(i, 4, V::s(v));
                    } else if flag == 6 || flag == 0 {
                        set6(ws, "2".into());
                    }
                }
            }
            let t = sl(&d(ws, i), 6, 7);
            if t.is_empty() || !isn(&t) {
                return Err(Stop::Vba(VbaRuntimeError::new(13, format!("型が一致しません(ロットNo の7桁目「{t}」を数値にできません)"))));
            }
            let x = vba::cint(td(&V::s(t))?);
            if !isn(&sl(&d(ws, i), 5, 7)) {
                if eqs(&judge, "高精度") {
                    set6(ws, x.to_string());
                } else if eqs(&judge, "中精度") {
                    if flag == 0 || flag == 4 {
                        set6(ws, (x + 1).to_string());
                    } else if flag == 2 || flag == 6 {
                        set6(ws, x.to_string());
                    }
                } else if eqs(&judge, "廃棄") {
                    if [3, 5, 6].contains(&flag) {
                        set6(ws, x.to_string());
                    } else if flag == 0 {
                        set6(ws, (x + 1).to_string());
                    }
                }
            }
        } else {
            ask.info("8桁目に数字があります");
            let v = sl(&d(ws, i), 0, 7);
            ws.set(i, 4, V::s(v));
        }
    }
    Ok(())
}

fn fmt_date_text(text: &str, f: &str) -> String {
    if text.is_empty() {
        return String::new();
    }
    match vba::parse_vba_datetime(&V::s(text)) {
        Some(d) => fdt(&V::Dt(d), f),
        None => text.into(),
    }
}

fn minus_day(v: &V) -> R<NaiveDateTime> {
    let d = vba::parse_vba_datetime(v).ok_or_else(|| Stop::Vba(VbaRuntimeError::new(13, "型が一致しません(日付ではありません)")))?;
    Ok(d - Duration::days(1))
}

pub fn time_ranges(ws: &mut Sheet, now: NaiveDateTime) -> R<()> {
    let today = now.date();
    let base = if now.hour() <= 7 { today - Duration::days(1) } else { today };
    let bt = base.format("%Y/%m/%d").to_string();
    for (i, t) in ["7:00", "18:59", "19:00", "22:50", "0:00", "7:00", "23:59", "14:59"].iter().enumerate() {
        ws.set(1, 45 + i as i64, V::s(format!("{bt} {t}")));
    }
    for (i, t) in ["12:00", "12:49", "18:00", "18:49", "2:00", "2:49"].iter().enumerate() {
        ws.set(5, 45 + i as i64, V::s(format!("{bt} {t}")));
    }
    for c in 45..53 {
        let a = ws.get(1, c);
        ws.set(2, c, V::s(fdt(&a, "h:mm")));
        ws.set(3, c, V::s(fdt(&a, "yyyy/m/d")));
    }
    for c in 45..51 {
        let a = ws.get(5, c);
        ws.set(6, c, V::s(fdt(&a, "h:mm")));
    }
    let last = end_row(ws);
    for i in 2..=last {
        let start = cstr(&ws.get(i, 2)).trim().to_string();
        let end = cstr(&ws.get(i, 3)).trim().to_string();
        ws.set(i, 58, V::s(fmt_date_text(&start, "yyyy/m/d")));
        ws.set(i, 59, V::s(fmt_date_text(&end, "yyyy/m/d")));
        ws.set(i, 60, V::s(fmt_date_text(&start, "h:mm")));
        ws.set(i, 61, V::s(fmt_date_text(&end, "h:mm")));
        if start.is_empty() || end.is_empty() || cstr(&ws.get(i, 58)).is_empty() || cstr(&ws.get(i, 59)).is_empty() {
            continue;
        }
        let (lo, hi) = (ws.get(2, 49), ws.get(2, 45));
        for (tc, dc) in [(60, 58), (61, 59)] {
            if compare_variants(&ws.get(i, tc), &lo) >= 0 && compare_variants(&ws.get(i, tc), &hi) <= 0 {
                let d = minus_day(&ws.get(i, dc))?;
                ws.set(i, dc, V::s(fdt(&V::Dt(d), "yyyy/m/d")));
                ws.set(i, 57, V::s("夜勤日付処理"));
                ws.font_color(i, dc, &RED);
            }
        }
    }
    ws.column_style(45, 61, &[("sz", Some(json!(10)))]);
    Ok(())
}

pub fn sort_by_judgement(ws: &mut Sheet) {
    ws.sort_rows(1, 1, 79, 43, 28, false, &[(57, 61)]);
}

pub fn sort_by_number_desc(ws: &mut Sheet) {
    ws.sort_rows(1, 1, 60, 43, 1, true, &[(57, 61)]);
}

pub fn sampling(ws: &mut Sheet, last: i64) {
    let mut a = 0;
    for i in 2..=last {
        let j = ws.get(i, 28);
        if !["廃棄", "不良", "ｽﾎﾟｯﾄ", "廃棄(ｽﾎﾟｯﾄ)", "スポット"].iter().any(|t| eqs(&j, t)) && eqs(&ws.get(i, 22), "") {
            a += 1;
        }
    }
    ws.set(last + 19, 4, V::s("抜取り検査"));
    ws.set(last + 19, 5, V::Int(a));
    ws.set(last + 19, 6, V::s("枚"));
    st(ws, last + 19, 4, "sz", json!(10));
    st(ws, last + 19, 6, "sz", json!(10));
}

pub fn secured(ws: &mut Sheet, last: i64) {
    let mut a = 0;
    for i in 2..=last {
        let g = |ws: &Sheet, c: i64, t: &str| eqs(&ws.get(i, c), t);
        let first = g(ws, 28, "中精度") && g(ws, 30, "H") && g(ws, 31, "H") && g(ws, 39, "H") && g(ws, 40, "H") && g(ws, 41, "H");
        if first || (g(ws, 28, "中精度") && g(ws, 30, "H") && g(ws, 31, "H") && g(ws, 39, "") && g(ws, 40, "") && g(ws, 41, "")) {
            a += 1;
        }
        ws.set(last + 21, 4, V::s("確保後検査"));
        ws.set(last + 21, 5, V::Int(a));
        ws.set(last + 21, 6, V::s("枚"));
        st(ws, last + 21, 4, "sz", json!(10));
        st(ws, last + 21, 6, "sz", json!(10));
    }
}

pub fn warp_fix(ws: &mut Sheet, last: i64, ask: &mut Asker) -> R<()> {
    for (col, name, judge_col) in [(22, "巾", 39), (23, "丈", 40)] {
        for i in 2..=last {
            if compare_literal(&ws.get(i, col), &V::Int(5))? >= 0 {
                let q = format!("{}枚目の{name}歪値が{}あります\n歪の測定結果はピッキングのずれによるものですか？", cstr(&ws.get(i, 1)), cstr(&ws.get(i, col)));
                if ask.yes_no(&q)? && !eqs(&ws.get(i, col), "") {
                    let score = ask.input(&format!("{}枚目　正値入力", cstr(&ws.get(i, 1))))?;
                    if score.is_empty() || score == " " {
                        continue;
                    }
                    ws.set(i, col, V::s(score));
                    if eqs(&ws.get(i, 28), "中精度") {
                        ws.set(i, judge_col, V::s("M"));
                    } else if eqs(&ws.get(i, 28), "高精度") {
                        ws.set(i, judge_col, V::s("H"));
                    }
                }
            }
        }
    }
    Ok(())
}

fn blank_y(y: &V) -> bool {
    if eqs(y, "") || eqs(y, " ") {
        return true;
    }
    eq(y, &V::Bool(false)).unwrap_or(false)
}

pub fn appearance(ws: &mut Sheet, last: i64, ask: &mut Asker) -> R<()> {
    for i in 2..=last {
        if eqs(&ws.get(i, 28), "廃棄") || eqs(&ws.get(i, 28), "不良") {
            let y = ws.get(i, 25);
            if blank_y(&y) && [30, 31, 33, 34, 35, 36, 39, 40, 41].iter().all(|c| !eqs(&ws.get(i, *c), "N")) {
                let score = ask.input(&format!("{}枚目　外観異常名入力", cstr(&ws.get(i, 1))))?;
                ws.set(i, 25, V::s(score));
            }
        }
    }
    Ok(())
}

fn ng_word(w: &str) -> Option<&'static str> {
    match w {
        "高精度" | "中精度" => Some("廃棄"),
        "製品" | "判定待ち" => Some("不良"),
        _ => None,
    }
}

fn y_column(ws: &mut Sheet) {
    ws.column_style(25, 25, &[("sz", Some(json!(9))), ("al", Some(json!("c")))]);
}

fn diag(ws: &mut Sheet, r: i64, c: i64) {
    ws.diagonal(r, c, true);
    for side in ['l', 't', 'r', 'b'] {
        ws.edge(r, c, side, "t");
    }
}

fn cb(form: &Value, k: &str) -> bool {
    form.get(k).map(crate::pyval::truthy).unwrap_or(false)
}

pub fn tolerance_fill(ws: &mut Sheet, form: &Value) -> R<()> {
    let last = end_row(ws);
    let use_fill = cb(form, "cb2");
    let color = if use_fill { Some(fill_color(form)?) } else { None };
    y_column(ws);
    let paint = |ws: &mut Sheet, r: i64, c: i64| {
        ws.font_color(r, c, &RED);
        if use_fill {
            ws.fill(r, c, color.as_deref());
        }
    };
    let write = |ws: &mut Sheet, r: i64, c: i64, t: &str| {
        ws.set(r, c, V::s(t));
        paint(ws, r, c);
    };
    for i in 2..=last {
        if eqs(&ws.get(i, 28), "廃棄") || eqs(&ws.get(i, 28), "不良") {
            let fa = any_eq(ws, i, &[30, 31], "N");
            let fh = any_eq(ws, i, &[39, 40], "N");
            for (src, dst) in [(33, 16), (34, 17), (35, 18), (36, 19)] {
                if eqs(&ws.get(i, src), "N") {
                    paint(ws, i, dst);
                    diag(ws, i, dst);
                    write(ws, i, 25, "寸法公差外");
                    break;
                }
            }
            if eqs(&ws.get(i, 30), "N") {
                paint(ws, i, 12);
                diag(ws, i, 12);
                write(ws, i, 25, "板厚公差外");
            } else if eqs(&ws.get(i, 31), "N") {
                paint(ws, i, 13);
                diag(ws, i, 13);
                write(ws, i, 25, "板厚公差外");
            }
            for (src, dst) in [(39, 22), (40, 23), (41, 24)] {
                if eqs(&ws.get(i, src), "N") {
                    paint(ws, i, dst);
                    diag(ws, i, dst);
                    write(ws, i, 25, "歪公差外");
                    break;
                }
            }
            if fa && fh {
                write(ws, i, 25, "厚・歪公差外");
            }
        }
    }
    Ok(())
}

pub fn ng_check(ws: &mut Sheet, form: &Value, ask: &mut Asker) -> R<bool> {
    let last = end_row(ws);
    y_column(ws);
    if !ask.yes_no("判定を書き換えますか？\n測定値がNGの時\n判定を廃棄に書き換えます")? {
        return Ok(false);
    }
    let use_fill = cb(form, "cb2");
    let color = if use_fill { Some(fill_color(form)?) } else { None };
    let fmt = |ws: &mut Sheet, i: i64, c: i64| {
        ws.font_color(i, c, &RED);
        if use_fill {
            ws.fill(i, c, color.as_deref());
        }
        diag(ws, i, c);
    };
    let judgment = |ws: &mut Sheet, i: i64, t: &str| {
        ws.set(i, 25, V::s(t));
        ws.font_color(i, 25, &RED);
        if use_fill {
            ws.fill(i, 25, color.as_deref());
        }
    };
    for i in 2..=last {
        let wa = any_eq(ws, i, &[30, 31], "N");
        let hz = any_eq(ws, i, &[39, 40], "N");
        let mut ng = false;
        if any_eq(ws, i, &[33, 34, 35, 36], "N") {
            let col = [(33, 16), (34, 17), (35, 18), (36, 19)].iter().find(|(s, _)| eqs(&ws.get(i, *s), "N")).map(|x| x.1).unwrap_or(0);
            fmt(ws, i, col);
            judgment(ws, i, "寸法公差外");
            ng = true;
        }
        for (src, dst, t) in [(30, 12, "板厚公差外"), (31, 13, "板厚公差外"), (39, 22, "歪公差外"), (40, 23, "歪公差外"), (41, 24, "歪公差外")] {
            if eqs(&ws.get(i, src), "N") {
                fmt(ws, i, dst);
                judgment(ws, i, t);
                ng = true;
            }
        }
        if wa && hz {
            judgment(ws, i, "厚・歪公差外");
        }
        if ng {
            let cur = ws.get(i, 28);
            let nv = ng_word(&cstr(&cur)).map(V::s).unwrap_or(cur);
            ws.set(i, 28, nv);
            ws.font_color(i, 28, &RED);
        }
    }
    Ok(true)
}

pub fn mid_precision(ws: &mut Sheet, form: &Value, ask: &mut Asker) -> R<bool> {
    let last = end_row(ws);
    y_column(ws);
    if !ask.yes_no("判定を書き換えますか？\n測定値が中精度公差内の時\n判定を中精度に書き換えます")? {
        return Ok(false);
    }
    let replace = |ws: &mut Sheet, i: i64| {
        if ["高精度", "廃棄", "製品", "判定待ち"].contains(&cstr(&ws.get(i, 28)).as_str()) {
            ws.set(i, 28, V::s("中精度"));
        }
        ws.font_color(i, 28, &BROWN);
    };
    for i in 2..=last {
        let fa = any_eq(ws, i, &[30, 31], "M");
        let fh = any_eq(ws, i, &[39, 40, 41], "M");
        for (src, dst, t) in [(30, 12, "厚公差外"), (31, 13, "厚公差外"), (39, 22, "歪公差外"), (40, 23, "歪公差外"), (41, 24, "歪公差外")] {
            if eqs(&ws.get(i, src), "M") {
                if cb(form, "cb2") {
                    ws.fill(i, dst, Some(&MID_FILL));
                }
                ws.set(i, 25, V::s(t));
                replace(ws, i);
            }
        }
        if fa && fh {
            ws.set(i, 25, V::s("厚・歪公差外"));
            replace(ws, i);
        }
    }
    Ok(true)
}

fn high_tol(t: f64) -> Option<f64> {
    [(15.0, 0.08), (16.0, 0.08), (18.0, 0.09), (20.0, 0.10), (22.0, 0.10), (25.0, 0.12), (30.0, 0.15)].iter().find(|x| x.0 == t).map(|x| x.1)
}

pub fn high_tolerance_check(ws: &mut Sheet) -> R<()> {
    let last = end_row(ws);
    let (haba_k, take_k) = (0.3, 0.4);
    let t = vba::vba_val(&ws.get(2, 9));
    let (haba_t, take_t) = if t == 40.0 { (1.8, 2.0) } else { (0.6, 0.7) };
    let mut k_min = vba::excel_rounddown(t - t * 0.005, 2);
    let mut k_max = vba::excel_roundup(t + t * 0.005, 2);
    let mut t_min = vba::excel_rounddown(t - t * 0.01, 2);
    let mut t_max = vba::excel_roundup(t + t * 0.01, 2);
    let mut k_tol = high_tol(t);
    if k_tol.is_none() && (8.0..=12.0).contains(&t) {
        k_tol = Some(0.05);
    }
    if let Some(k) = k_tol {
        k_min = t - k;
        k_max = t + k;
    }
    if [8.0, 9.0, 10.0, 12.0].contains(&t) {
        t_min = t - 0.1;
        t_max = t + 0.1;
    } else if t == 13.0 {
        t_min = t - 0.13;
        t_max = t + 0.13;
    } else if [15.0, 16.0, 18.0, 20.0, 22.0].contains(&t) {
        t_min = t - 0.15;
        t_max = t + 0.15;
    } else if [25.0, 28.0, 30.0].contains(&t) {
        t_min = t - 0.2;
        t_max = t + 0.2;
    }
    for i in 2..=last {
        let w = to_double_cell(&ws.get(i, 22))?;
        let ln = to_double_cell(&ws.get(i, 23))?;
        let mn = to_double_cell(&ws.get(i, 12))?;
        let mx = to_double_cell(&ws.get(i, 13))?;
        let red = RED.clone();
        ws.set(i, 39, V::s(if w <= haba_k { "H" } else if w <= haba_t { "M" } else { "N" }));
        ws.font_color(i, 39, &red);
        ws.set(i, 40, V::s(if ln < take_k { "H" } else if ln <= take_t { "M" } else { "N" }));
        ws.font_color(i, 40, &red);
        ws.set(i, 30, V::s(if mn >= k_min { "H" } else if mn >= t_min { "M" } else { "N" }));
        ws.font_color(i, 30, &red);
        ws.set(i, 31, V::s(if mx <= k_max { "H" } else if mx <= t_max { "M" } else { "N" }));
        ws.font_color(i, 31, &red);
        let codes: Vec<String> = [30, 31, 39, 40].iter().map(|c| cstr(&ws.get(i, *c))).collect();
        if codes.iter().any(|c| c == "N") {
            ws.set(i, 28, V::s("廃棄"));
            ws.font_color(i, 28, &red);
        } else if codes.iter().all(|c| c == "H") {
            ws.set(i, 28, V::s("高精度"));
            ws.fill(i, 28, Some(&BLUE_FILL));
        } else {
            ws.set(i, 28, V::s("中精度"));
            ws.font_color(i, 28, &BROWN);
        }
    }
    ws.set(last + 3, 12, V::Num(k_min));
    ws.set(last + 3, 13, V::s(format!("～{}", vba::vba_str_num(&V::Num(k_max)))));
    ws.set(last + 4, 12, V::Num(t_min));
    ws.set(last + 4, 13, V::s(format!("～{}", vba::vba_str_num(&V::Num(t_max)))));
    ws.set(2, 7, V::s("H191"));
    ws.set(last + 3, 4, V::s("高精度"));
    ws.set(last + 4, 4, V::s("中精度"));
    ws.font_color(last + 4, 4, &BROWN);
    ws.set(last + 4, 6, V::s("枚"));
    Ok(())
}

pub fn stack_up(ws: &mut Sheet) {
    let last = end_row(ws);
    for i in 2..=last {
        if eqs(&ws.get(i, 28), "判定待ち") {
            let v = vba_replace(&ws.get(i, 28), "判定待ち", "製品");
            ws.set(i, 28, V::s(v));
            ws.font_color(i, 28, BLACK);
        }
        if eqs(&ws.get(i, 28), "中精度") {
            let v = vba_replace(&ws.get(i, 28), "中精度", "高精度");
            ws.set(i, 28, V::s(v));
            ws.font_color(i, 28, BLACK);
        }
    }
}

pub fn recount(ws: &mut Sheet, opts: &Options, now: NaiveDateTime, ask: &mut Asker) -> R<()> {
    let last = end_row(ws);
    let time1 = working_minutes(ws, last);
    let k = count_rows(ws, last);
    ws.column_style(4, 27, &[("fc", None)]);
    let high = is_high(ws, opts);
    ws.set(last + 3, 4, V::s(if high { "高精度" } else { "製品" }));
    ws.set(last + 4, 4, V::s(if high { "中精度" } else { "判定待ち" }));
    ws.font_color(last + 4, 4, &BROWN);
    ws.set(last + 4, 6, V::s("枚"));
    ws.set(last + 3, 5, V::Int(k.a));
    ws.set(last + 3, 6, V::s("枚"));
    ws.set(last + 5, 4, V::s("廃棄"));
    ws.font_color(last + 5, 4, &RED);
    ws.set(last + 5, 5, V::Int(k.c));
    ws.set(last + 5, 6, V::s("枚"));
    let names = ["板厚(minmax）", "歪（巾丈ゲージ）", "厚＆歪", "厚公差外", "歪公差外", "厚＆歪公差外", "外観異常", "巾寸法外れ", "丈寸法外れ", "巾丈寸法外れ"];
    let vals = [k.d, k.e, k.f, k.o, k.p, k.q, k.rr, k.ss, k.tt, k.g];
    for i in 0..3 {
        ws.set(last + 6 + i as i64, 4, V::s(names[i]));
        ws.set(last + 6 + i as i64, 5, V::Int(vals[i]));
        ws.set(last + 6 + i as i64, 6, V::s("枚"));
    }
    for i in 3..10 {
        ws.set(last + 7 + i as i64, 4, V::s(names[i]));
        ws.set(last + 7 + i as i64, 5, V::Int(vals[i]));
        ws.set(last + 7 + i as i64, 6, V::s("枚"));
    }
    for i in 0..4 {
        ws.font_color(last + 6 + i, 4, &BROWN);
    }
    for i in 0..7 {
        ws.font_color(last + 10 + i, 4, &DARK_RED);
    }
    ws.set(last + 9, 4, V::s("作業時間"));
    ws.set(last + 9, 5, V::s(vba::format_fixed_f(time1, 0)));
    ws.set(last + 9, 6, V::s("分"));
    ws.font_color(last + 9, 4, BLACK);
    ws.set(last + 20, 4, V::s("廃棄(ｽﾎﾟｯﾄ)"));
    ws.set(last + 20, 5, V::Int(k.h));
    ws.set(last + 20, 6, V::s("枚"));
    for r in 3..21 {
        st(ws, last + r, 4, "sz", json!(10));
        st(ws, last + r, 6, "sz", json!(10));
    }
    let pa = ws.end_up(1) + 5;
    page_update(
        ws,
        json!({"print_area": [1, 1, pa, 29], "header_left": "AIM実績", "header_right": "&D  印刷",
               "margins": {"left": 0.0, "right": 0.0, "top": 0.5, "bottom": 0.3, "header": 0.3, "footer": 0.3},
               "landscape": true, "fit": true, "row1_height": 30}),
    );
    for c in 1..62 {
        st(ws, 1, c, "al", json!("c"));
    }
    appearance(ws, last, ask)?;
    warp_fix(ws, last, ask)?;
    sampling(ws, last);
    time_ranges(ws, now)?;
    secured(ws, last);
    Ok(())
}

// --- 梱包 ---

pub fn form_initialize(ws: &Sheet, form: Option<Value>) -> Value {
    let mut f = form.unwrap_or_else(new_form);
    let last = ws.end_down(1, 1);
    f["H"][0] = json!(cstr(&ws.get(last + 3, 5)));
    f["M"][0] = json!(cstr(&ws.get(last + 4, 5)));
    f["N0"] = json!(cstr(&ws.get(last + 5, 5)));
    f["lot_tmp"] = json!(format!("{}0", sl(&cstr(&ws.get(2, 4)), 0, 6)));
    f["temp_atu"] = json!(format!("現帳票:{}mm", cstr(&ws.get(2, 9))));
    f
}

pub fn form_counts(ws: &Sheet, form: &mut Value, last_block: i64) {
    form["H"][0] = json!(cstr(&ws.get(last_block + 3, 5)));
    form["M"][0] = json!(cstr(&ws.get(last_block + 4, 5)));
    form["N0"] = json!(cstr(&ws.get(last_block + 5, 5)));
}

fn cap(v: &Value) -> R<f64> {
    let s = match v {
        Value::String(s) => s.clone(),
        o => crate::pyval::py_str(o),
    };
    if s.is_empty() || !isn(&s) {
        return Err(Stop::Vba(VbaRuntimeError::new(13, format!("型が一致しません(枚数「{s}」)"))));
    }
    td(&V::s(s))
}

pub fn spin(form: &mut Value, group: &str, k: usize, up: bool) -> R<()> {
    let caps = form[group].as_array().cloned().unwrap_or_default();
    let ge1 = |j: usize| -> R<bool> { Ok(cap(&caps[j])? >= 1.0) };
    let mut caps2 = caps.clone();
    let sn = |x: f64| json!(vba::vba_str_num(&V::Num(x)));
    if up {
        let ok = if k == 1 { ge1(0)? } else { ge1(0)? && ge1(k - 1)? };
        if ok {
            caps2[0] = sn(cap(&caps[0])? - 1.0);
            caps2[k] = sn(cap(&caps[k])? + 1.0);
        }
    } else {
        if k < 5 {
            let a = cap(&caps[k])? == 1.0;
            let b = ge1(k + 1)?;
            if a && b {
                return Ok(());
            }
        }
        if ge1(k)? {
            caps2[0] = sn(cap(&caps[0])? + 1.0);
            caps2[k] = sn(cap(&caps[k])? - 1.0);
        }
    }
    form[group] = Value::Array(caps2);
    Ok(())
}

pub fn thick_border(ws: &mut Sheet, r1: i64, r2: i64) {
    for r in r1..=r2 {
        for c in 1..29 {
            ws.diagonal(r, c, false);
        }
    }
    ws.borders(r1, 1, r2, 28, "m", "t");
}

pub fn emphasize(ws: &mut Sheet, x: i64, a: i64, form: &Value) -> R<()> {
    let cols = [12, 13, 16, 17, 18, 19];
    let mut mm: Vec<V> = cols.iter().map(|c| ws.get(x, *c)).collect();
    let mut rows = [x; 6];
    for b in 0..6 {
        for y in 1..=a {
            let v = ws.get(x + y - 1, cols[b]);
            if b % 2 == 0 {
                if compare_variants(&mm[b], &v) >= 0 && !eqs(&v, "") {
                    mm[b] = v;
                    rows[b] = x + y - 1;
                } else if eqs(&v, "") && eqs(&mm[b], "") {
                    mm[b] = V::Int(1000000);
                }
            } else if compare_variants(&mm[b], &v) <= 0 {
                mm[b] = v;
                rows[b] = x + y - 1;
            }
        }
    }
    let last = end_row(ws);
    for b in 0..6 {
        for z in 3..8 {
            if cb(form, "cb1") {
                st(ws, rows[b], cols[b], "u", json!(true));
            }
            if cb(form, "cb2") {
                let c = fill_color(form)?;
                ws.fill(rows[b], cols[b], Some(&c));
            }
            if cb(form, "cb3") {
                ws.set(last + z, cols[b], mm[b].clone());
            }
        }
    }
    Ok(())
}

pub fn pack_confirm(ws: &mut Sheet, form: &Value, ask: &mut Asker) -> R<()> {
    let mut x = 2;
    for group in ["H", "M"] {
        let caps = form[group].as_array().cloned().unwrap_or_default();
        if caps[0].as_str() == Some("0") {
            for i in (1..=5).rev() {
                let a = vba::cint(cap(&caps[i])?);
                if a != 0 {
                    thick_border(ws, x, x + a - 1);
                    emphasize(ws, x, a, form)?;
                    let r = x + a - 1;
                    if group == "H" {
                        ws.edge(r, 29, 'b', "m");
                        ws.set(r, 29, V::s(format!("[No.{i}]")));
                        ws.style(r, 29, &[("b", Some(json!(true))), ("sz", Some(json!(9)))]);
                    } else {
                        ws.edge(r, 29, 'b', "t");
                        ws.set(r, 29, V::s(format!("[No.{i}]")));
                        ws.font_color(r, 29, &BROWN);
                        st(ws, r, 29, "sz", json!(10));
                    }
                    x += a;
                }
                if group == "M" {
                    ws.column_style(29, 29, &[("al", Some(json!("c")))]);
                }
            }
        } else {
            ask.info(if group == "H" { "高精度が余っています。" } else { "中精度が余っています。" });
            if group == "H" {
                for c in caps.iter().take(6) {
                    x += vba::cint(cap(c)?);
                }
            }
        }
    }
    Ok(())
}

pub fn border_reset(ws: &mut Sheet) {
    let last = end_row(ws);
    for r in 2..=last {
        for c in 1..29 {
            ws.fill(r, c, None);
            ws.style1(r, c, "u", None);
            ws.diagonal(r, c, false);
        }
    }
    ws.borders(2, 1, last, 28, "t", "t");
    ws.clear_column(29);
    for i in 2..=ws.end_up(25) {
        let y = ws.get(i, 25);
        for t in ["板厚公差外", "厚公差外", "歪公差外", "寸法公差外", "厚・歪公差外"] {
            if eqs(&y, t) {
                ws.set(i, 25, V::s(vba_replace(&y, t, "")));
                break;
            }
        }
    }
    ws.column_style(1, 27, &[("fc", None)]);
}

pub fn packing_sort(ws: &mut Sheet, ask: &mut Asker) -> R<bool> {
    if ask.yes_no("選別じゃなくて梱包なの？")? {
        sort_by_number_desc(ws);
        sort_by_judgement(ws);
        return Ok(true);
    }
    ask.info("何押してんだよ");
    Ok(false)
}

pub struct BuildResult {
    pub sheet: Sheet,
    pub form: Value,
    pub show_packing: bool,
}

pub fn build_report(li: &LotInput, opts: &Options, now: NaiveDateTime, ask: &mut Asker) -> R<BuildResult> {
    let mut ws = Sheet::new("帳票");
    labels(&mut ws);
    write_data(&mut ws, li, opts)?;
    print_setup(&mut ws, li, opts, ask);
    let last = end_row(&ws);
    let mut base = Map::new();
    base.insert("sz".into(), json!(12));
    base.insert("font".into(), json!("HGPｺﾞｼｯｸM"));
    ws.base = base;
    for f in ws.fmt.values_mut() {
        f.shift_remove("sz");
    }
    ws.hidden_cols = HIDDEN_COLS.iter().cloned().collect();
    if opts.lot_convert {
        lot_number_change(&mut ws, ask)?;
    }
    time_ranges(&mut ws, now)?;
    if opts.sort {
        sort_by_judgement(&mut ws);
    }
    sampling(&mut ws, last);
    let form = form_initialize(&ws, None);
    tolerance_fill(&mut ws, &form)?;
    secured(&mut ws, last);
    warp_fix(&mut ws, last, ask)?;
    Ok(BuildResult { sheet: ws, form, show_packing: opts.packing })
}

pub fn clear_below(ws: &mut Sheet, start: i64) {
    ws.clear_contents(start, 1, start + 1, 28);
}
