//! 校正記録(Python 版 calibration.py と同じ。セル番地をキーにした1枚のシート)。

use crate::sheet::Sheet;
use crate::value::V;
use crate::vba;
use crate::xlsx::{col_letter, split_ref};
use rusqlite::{params, Connection, OptionalExtension};
use serde_json::{json, Map, Value};

pub const BLUE: &str = "0000FF";
pub const RED: &str = "FF0000";
pub const BLACK: &str = "000000";
pub const FIRST_ROW: i64 = 9;
pub const LAST_ROW: i64 = 39;

pub fn rf(r: i64, c: i64) -> String {
    format!("{}{}", col_letter(c), r)
}

#[derive(Clone, Debug, Default)]
pub struct CalibSheet {
    pub values: Map<String, Value>,
    pub styles: Map<String, Value>,
    pub baselines: Vec<Value>,
}

fn jv(v: &V) -> Value {
    v.to_json()
}

impl CalibSheet {
    pub fn from_doc(doc: &Value) -> CalibSheet {
        CalibSheet {
            values: doc.get("values").and_then(|v| v.as_object()).cloned().unwrap_or_default(),
            styles: doc.get("styles").and_then(|v| v.as_object()).cloned().unwrap_or_default(),
            baselines: doc.get("baselines").and_then(|v| v.as_array()).cloned().unwrap_or_default(),
        }
    }
    pub fn to_doc(&self) -> Value {
        let mut m = Map::new();
        m.insert("values".into(), Value::Object(self.values.clone()));
        m.insert("styles".into(), Value::Object(self.styles.clone()));
        if !self.baselines.is_empty() {
            m.insert("baselines".into(), Value::Array(self.baselines.clone()));
        }
        Value::Object(m)
    }
    pub fn getv(&self, r: &str) -> V {
        self.values.get(r).map(V::from_json).unwrap_or(V::Empty)
    }
    pub fn get(&self, r: i64, c: i64) -> V {
        self.getv(&rf(r, c))
    }
    pub fn set(&mut self, r: i64, c: i64, v: V) {
        let mut v = vba::cell_value(&v);
        if matches!(v, V::Dt(_) | V::Time(_)) {
            v = V::Num(vba::to_serial(&v).unwrap_or(0.0));
        }
        let k = rf(r, c);
        if v.is_empty() {
            self.values.shift_remove(&k);
        } else {
            self.values.insert(k, jv(&v));
        }
    }
    pub fn style(&mut self, r: i64, c: i64, k: &str, v: Value) {
        let e = self.styles.entry(rf(r, c)).or_insert_with(|| json!({}));
        e.as_object_mut().unwrap().insert(k.into(), v);
    }
    pub fn last_row(&self, c: i64) -> i64 {
        self.values
            .iter()
            .filter(|(_, v)| !V::from_json(v).is_blank())
            .filter_map(|(k, _)| split_ref(k))
            .filter(|(_, cc)| *cc == c)
            .map(|(r, _)| r)
            .max()
            .unwrap_or(1)
    }
}

// ---------------------------------------------------------------------------
// 判定の基準値
// ---------------------------------------------------------------------------

pub const TOUCH_ITEMS: [(&str, &str); 6] = [("C", "C(巾)"), ("D", "D(巾)"), ("E", "E(巾)"), ("A", "A(丈)"), ("B", "B(丈)"), ("G", "G(対角)")];
pub const NAMES: [&str; 6] = ["C", "D", "E", "A", "B", "G"];

pub fn human_ref(n: &str) -> String {
    format!("Z{}", 10 + NAMES.iter().position(|x| *x == n).unwrap())
}
pub fn true12_ref(n: &str) -> String {
    format!("Z{}", 18 + NAMES.iter().position(|x| *x == n).unwrap())
}
pub const LASER_REFS: [(&str, &str); 4] = [("北10", "AB2"), ("北15", "AC2"), ("南10", "AB3"), ("南15", "AC3")];
pub const LASER_TOL_REFS: [(&str, &str); 2] = [("北", "AD2"), ("南", "AD3")];
pub const MEMO_LASER: &str = "AB1";
pub const MEMO_TOUCH: &str = "Z8";

pub fn setting_refs() -> Vec<String> {
    let mut v: Vec<String> = NAMES.iter().map(|n| human_ref(n)).collect();
    v.extend(NAMES.iter().map(|n| true12_ref(n)));
    v.extend(LASER_REFS.iter().map(|x| x.1.to_string()));
    v.extend(LASER_TOL_REFS.iter().map(|x| x.1.to_string()));
    v
}

pub fn default_settings() -> Vec<(&'static str, Value)> {
    vec![
        ("Z10", json!(1528.8555555555554)),
        ("Z11", json!(1528.7333333333336)),
        ("Z12", json!(1529.177777777778)),
        ("Z13", json!(3053.2777777777783)),
        ("Z14", json!(3053.244444444445)),
        ("Z15", json!(3414.4666666666667)),
        ("Z18", json!(1000.4777777777776)),
        ("Z19", json!(1000.688888888889)),
        ("Z20", json!(1000.5444444444446)),
        ("Z21", json!(2000.4777777777776)),
        ("Z22", json!(2000.4777777777776)),
        ("Z23", json!(2236.2444444444445)),
        ("AB2", json!(9.99)),
        ("AC2", json!(14.96)),
        ("AB3", json!(9.96)),
        ("AC3", json!(15.01)),
        ("AD2", json!(0.15)),
        ("AD3", json!(0.15)),
        ("AB1", json!("2025.1.24")),
        ("Z8", json!("2023.10.9")),
    ]
}

fn num_or_none(v: &V) -> Value {
    if !v.is_blank() && vba::is_numeric(v) {
        vba::to_double(v).map(crate::value::num_json).unwrap_or(Value::Null)
    } else {
        Value::Null
    }
}

fn from_of(b: &Value) -> i64 {
    b.get("from").and_then(|v| v.as_i64().or_else(|| v.as_f64().map(|x| x as i64))).unwrap_or(0)
}

pub fn baselines(s: &CalibSheet) -> Vec<Value> {
    if !s.baselines.is_empty() {
        let mut b = s.baselines.clone();
        b.sort_by_key(from_of);
        return b;
    }
    let mut h = Map::new();
    let mut t = Map::new();
    for n in NAMES {
        h.insert(n.into(), num_or_none(&s.getv(&human_ref(n))));
        t.insert(n.into(), num_or_none(&s.getv(&true12_ref(n))));
    }
    let memo = s.values.get(MEMO_TOUCH).filter(|v| crate::pyval::truthy(v)).map(crate::pyval::py_str).unwrap_or_default();
    vec![json!({"from": 1, "human": h, "true12": t, "memo": memo})]
}

pub fn set_baselines(s: &mut CalibSheet, items: &[Value]) -> Result<(), String> {
    let mut items = items.to_vec();
    items.sort_by_key(from_of);
    if items.is_empty() || from_of(&items[0]) != 1 {
        return Err("1日から使う校正板の寸法が要ります".into());
    }
    let days: Vec<i64> = items.iter().map(from_of).collect();
    let mut uniq = days.clone();
    uniq.sort();
    uniq.dedup();
    if uniq.len() != days.len() || !days.iter().all(|d| (1..=31).contains(d)) {
        return Err("使い始める日は 1〜31 で、組ごとに違う日にしてください".into());
    }
    s.baselines = items
        .iter()
        .map(|b| {
            let part = |key: &str| -> Map<String, Value> {
                NAMES.iter().map(|n| (n.to_string(), num_or_none(&b.get(key).and_then(|x| x.get(*n)).map(V::from_json).unwrap_or(V::Empty)))).collect()
            };
            let memo = b.get("memo").filter(|v| crate::pyval::truthy(v)).map(crate::pyval::py_str).unwrap_or_default();
            json!({"from": from_of(b), "human": part("human"), "true12": part("true12"), "memo": memo})
        })
        .collect();
    let latest = s.baselines.last().unwrap().clone();
    for n in NAMES {
        for (r, key) in [(human_ref(n), "human"), (true12_ref(n), "true12")] {
            let v = &latest[key][n];
            if v.is_null() {
                s.values.shift_remove(&r);
            } else {
                s.values.insert(r, v.clone());
            }
        }
    }
    let memo = latest["memo"].as_str().unwrap_or("").to_string();
    if !memo.is_empty() {
        s.values.insert(MEMO_TOUCH.into(), json!(memo));
    } else {
        s.values.shift_remove(MEMO_TOUCH);
    }
    Ok(())
}

pub fn baseline_index(sets: &[Value], row: i64) -> usize {
    let day = row - 8;
    let mut idx = 0;
    for (i, b) in sets.iter().enumerate() {
        if from_of(b) <= day {
            idx = i;
        }
    }
    idx
}

pub fn row_baselines(s: &CalibSheet) -> Vec<(i64, usize)> {
    let sets = baselines(s);
    (FIRST_ROW..=LAST_ROW).map(|r| (r, baseline_index(&sets, r))).collect()
}

pub fn missing_settings(s: &CalibSheet) -> Vec<String> {
    let empty = |r: &str| {
        let v = s.getv(r);
        v.is_blank() || !vba::is_numeric(&v)
    };
    let sets = baselines(s);
    let many = sets.len() > 1;
    let tag = |b: &Value| if many { format!("({}日〜)", from_of(b)) } else { String::new() };
    let mut out = Vec::new();
    for b in &sets {
        for (name, lbl) in TOUCH_ITEMS {
            if b["human"].get(name).map(|v| v.is_null()).unwrap_or(true) {
                out.push(format!("人測定平均値 {lbl}{}", tag(b)));
            }
        }
    }
    for (k, r) in LASER_REFS {
        if empty(r) {
            out.push(format!("ブロックゲージ {k}mm"));
        }
    }
    for (k, r) in LASER_TOL_REFS {
        if empty(r) {
            out.push(format!("許容値 {k}"));
        }
    }
    let mut flagged: Vec<usize> = (FIRST_ROW..=LAST_ROW).filter(|r| !s.get(*r, 24).is_blank()).map(|r| baseline_index(&sets, r)).collect();
    flagged.sort();
    flagged.dedup();
    for i in flagged {
        let b = &sets[i];
        for (name, lbl) in TOUCH_ITEMS {
            if b["true12"].get(name).map(|v| v.is_null()).unwrap_or(true) {
                out.push(format!("1*2真値 {lbl}{}", tag(b)));
            }
        }
    }
    out
}

pub fn check_settings(s: &CalibSheet) -> Result<(), String> {
    let miss = missing_settings(s);
    if !miss.is_empty() {
        return Err(format!("判定の基準値が入っていません: {}。画面の「判定の基準値」で入れてください。", miss.join("・")));
    }
    Ok(())
}

pub fn blank_sheet(title: &str) -> CalibSheet {
    let mut s = CalibSheet::default();
    let fixed: [(&str, &str); 35] = [
        ("X1", "↓1*2フラグ"),
        ("AD1", "許容値"),
        ("C2", "AIM測定実績"),
        ("Y2", "定盤ﾌﾞﾛｯｸｹﾞｰｼﾞ　"),
        ("AA2", "北"),
        ("Y3", "ﾃﾞﾌﾟｽｹﾞｰｼﾞ測定値"),
        ("AA3", "南"),
        ("C7", "ﾀｯﾁｾﾝｻｰ"),
        ("O7", "定盤ﾚｰｻﾞｰ"),
        ("A8", "温度"),
        ("C8", "C"),
        ("E8", "D"),
        ("G8", "E"),
        ("I8", "A"),
        ("K8", "B"),
        ("M8", "G"),
        ("O8", "北10mm"),
        ("Q8", "北15mm"),
        ("S8", "南10mm"),
        ("U8", "南15mm"),
        ("W8", "0点ｾｯﾄ"),
        ("Z9", "人測定平均値"),
        ("AA9", "許容差±"),
        ("Y10", "C（巾）"),
        ("Y11", "D（巾）"),
        ("Y12", "E（巾）"),
        ("Y13", "A（丈）"),
        ("Y14", "B（丈）"),
        ("Y15", "G（対角）"),
        ("Z17", "1*2真値"),
        ("Y18", "C（巾）"),
        ("Y19", "D（巾）"),
        ("Y20", "E（巾）"),
        ("Y21", "A（丈）"),
        ("Y22", "B（丈）"),
    ];
    for (k, v) in fixed {
        s.values.insert(k.into(), json!(v));
    }
    for (k, v) in default_settings() {
        s.values.insert(k.into(), v);
    }
    if !title.is_empty() {
        s.values.insert("C3".into(), json!(title));
    }
    for i in 1..=31 {
        s.values.insert(format!("B{}", 8 + i), json!(format!("{i}日")));
    }
    s
}

pub fn clear(s: &mut CalibSheet) {
    for r in 9..40 {
        for c in 3..24 {
            s.set(r, c, V::Empty);
        }
        s.values.insert(format!("B{r}"), json!(format!("{}日", r - 8)));
    }
    if !s.baselines.is_empty() {
        let mut latest = baselines(s).last().unwrap().clone();
        latest["from"] = json!(1);
        let _ = set_baselines(s, &[latest]);
    }
}

fn blank_parts(p: &str) -> Option<&'static [i64]> {
    match p {
        "touch" => Some(&[3, 5, 7, 9, 11, 13]),
        "laser" => Some(&[15, 17, 19, 21]),
        _ => None,
    }
}

pub fn clear_day(s: &mut CalibSheet, day: i64) -> Result<(), String> {
    if !(1..=31).contains(&day) {
        return Err("日は 1〜31 で選んでください".into());
    }
    let row = 8 + day;
    for c in std::iter::once(1).chain(3..25) {
        s.set(row, c, V::Empty);
        s.styles.shift_remove(&rf(row, c));
    }
    Ok(())
}

pub fn mark_blank(s: &mut CalibSheet, day: i64, part: &str) -> Result<(), String> {
    if !(1..=31).contains(&day) {
        return Err("日は 1〜31 で選んでください".into());
    }
    if part == "clear" {
        return clear_day(s, day);
    }
    let parts: Vec<&str> = if part == "both" { vec!["touch", "laser"] } else { vec![part] };
    if parts.iter().any(|p| blank_parts(p).is_none()) {
        return Err("タッチセンサー・定盤レーザーのどちらかを選んでください".into());
    }
    let row = 8 + day;
    for p in parts {
        for c in blank_parts(p).unwrap() {
            s.set(row, *c, V::s("-"));
            s.set(row, c + 1, V::Empty);
            s.styles.shift_remove(&rf(row, c + 1));
        }
    }
    Ok(())
}

// ---------------------------------------------------------------------------
// 校正値Load の転記・判定
// ---------------------------------------------------------------------------

pub const KOUSEI_REFS: [&str; 4] = ["B3", "C3", "B4", "C4"];

pub fn transfer(s: &mut CalibSheet, d: &Value, k: &Value) -> Option<i64> {
    let g = |m: &Value, r: &str| m.get(r).map(V::from_json).unwrap_or(V::Empty);
    if d.get("A1").and_then(|v| v.as_str()) != Some("HABA") {
        return None;
    }
    let er = s.last_row(3) + 1;
    for (c, src, r) in [(3, d, "B9"), (5, d, "B10"), (7, d, "B11"), (9, d, "B18"), (11, d, "B19"), (13, d, "A23"), (15, k, "B4"), (17, k, "C4"), (19, k, "B3"), (21, k, "C3")] {
        s.set(er, c, g(src, r));
    }
    Some(er)
}

fn is_num(v: &V) -> bool {
    !v.is_blank() && vba::is_numeric(v)
}

fn sgn_f(x: f64) -> i32 {
    (x > 0.0) as i32 - (x < 0.0) as i32
}

fn fmt_dbl(v: &V, n: i32) -> f64 {
    vba::to_double(&V::s(vba::format_fixed_f(vba::vba_val(v), n))).unwrap_or(0.0)
}

fn fmt_dbl_f(x: f64, n: i32) -> f64 {
    vba::to_double(&V::s(vba::format_fixed_f(x, n))).unwrap_or(0.0)
}

fn laser_judge(s: &mut CalibSheet, er: i64) {
    let ln10 = fmt_dbl(&s.get(2, 28), 2);
    let ln15 = fmt_dbl(&s.get(2, 29), 2);
    let ls10 = fmt_dbl(&s.get(3, 28), 2);
    let ls15 = fmt_dbl(&s.get(3, 29), 2);
    let tol_n = fmt_dbl(&s.get(2, 30), 2);
    let tol_s = fmt_dbl(&s.get(3, 30), 2);
    let pairs = [(15, ln10, tol_n), (17, ln15, tol_n), (19, ls10, tol_s), (21, ls15, tol_s)];
    for i in 9..=er {
        for (col, rf_, tol) in pairs {
            let v = s.get(i, col);
            if v.is_blank() {
                // 測っていない: 「-」は数値の欄に入れ、判定の欄は空(VBA は判定の欄に「-」を入れていた。利用者の指示で修正)
                s.set(i, col, V::s("-"));
            } else if is_num(&v) {
                let diff = (rf_ - vba::vba_val(&v)).abs();
                if diff > tol {
                    s.set(i, col + 1, V::Num(diff));
                } else {
                    s.set(i, col + 1, V::s("○"));
                    s.style(i, col + 1, "size", json!(18));
                }
            }
        }
    }
    for i in 9..=er {
        for (col, rf_, _) in pairs {
            let res = s.get(i, col + 1);
            if res.is_number() {
                let v = s.get(i, col);
                if !is_num(&v) {
                    continue;
                }
                let vv = vba::to_double(&v).unwrap_or(0.0);
                if vv > rf_ {
                    s.style(i, col + 1, "color", json!(BLUE));
                }
                if vv < rf_ {
                    s.set(i, col + 1, V::Num(-res.as_f64().unwrap()));
                    s.style(i, col + 1, "color", json!(RED));
                }
            }
        }
    }
}

const TOUCH: [(&str, i64, i64, i64); 6] = [("C", 3, 4, 3), ("D", 5, 6, 5), ("E", 7, 8, 7), ("A", 9, 10, 9), ("B", 11, 12, 11), ("G", 13, 14, 13)];

pub fn tol(n: &str) -> f64 {
    if n == "G" {
        1.0
    } else {
        0.5
    }
}

fn bounds(centers: &Value) -> Vec<(&'static str, f64, f64)> {
    TOUCH
        .iter()
        .map(|(name, ..)| {
            let center = fmt_dbl(&centers.get(*name).map(V::from_json).unwrap_or(V::Empty), 1);
            let t = tol(name);
            (*name, fmt_dbl_f(center - t, 1), fmt_dbl_f(center + t, 1))
        })
        .collect()
}

fn write_bounds(s: &mut CalibSheet, base_row: i64, centers: &Value) {
    for (n, (name, lo, hi)) in bounds(centers).into_iter().enumerate() {
        let r = base_row + n as i64;
        s.set(r, 29, V::Num(tol(name)));
        s.set(r, 27, V::Num(lo));
        s.set(r, 28, V::Num(hi));
    }
}

fn touch_judge_row(s: &mut CalibSheet, row: i64, centers: &Value) {
    let b = bounds(centers);
    for (i, (_name, vcol, rcol, xcol)) in TOUCH.iter().enumerate() {
        let (_, lo, hi) = b[i];
        let v = s.get(row, *vcol);
        if is_num(&v) {
            let x = vba::to_double(&v).unwrap_or(0.0);
            if x < lo || x > hi {
                if sgn_f(x - lo) == -1 {
                    s.set(row, *rcol, V::Num(x - lo));
                }
                let xv = s.get(row, *xcol);
                let xx = if is_num(&xv) { vba::to_double(&xv).unwrap_or(0.0) } else { 0.0 };
                if sgn_f(hi - xx) == -1 {
                    s.set(row, *rcol, V::Num((hi - x).abs()));
                }
                let res = s.get(row, *rcol);
                let sg = if res.is_number() { sgn_f(res.as_f64().unwrap()) } else { 0 };
                if sg == 1 {
                    s.style(row, *rcol, "color", json!(BLUE));
                }
                if sg == -1 {
                    s.style(row, *rcol, "color", json!(RED));
                }
            } else {
                s.set(row, *rcol, V::s("○"));
                s.style(row, *rcol, "size", json!(18));
            }
        }
    }
}

pub fn judge(s: &mut CalibSheet) -> Result<(), String> {
    check_settings(s)?;
    let er = s.last_row(3);
    for i in 9..=er {
        for a in (4..23).step_by(2) {
            s.set(i, a, V::Empty);
            s.style(i, a, "color", json!(BLACK));
        }
        s.style(i, 16, "size", json!(11));
    }
    for i in 10..15 {
        for a in [27, 28, 29] {
            s.set(i, a, V::Empty);
        }
    }
    laser_judge(s, er);
    let sets = baselines(s);
    write_bounds(s, 10, &sets.last().unwrap()["human"]);
    for row in FIRST_ROW..=LAST_ROW {
        let c = s.get(row, 3);
        if !is_num(&c) || !s.get(row, 24).is_blank() {
            continue;
        }
        touch_judge_row(s, row, &sets[baseline_index(&sets, row)]["human"]);
    }
    Ok(())
}

pub fn judge_1x2(s: &mut CalibSheet) {
    for i in 18..24 {
        for a in [27, 28, 29] {
            s.set(i, a, V::Empty);
        }
    }
    let sets = baselines(s);
    let flagged: Vec<i64> = (FIRST_ROW..=LAST_ROW).filter(|r| !s.get(*r, 24).is_blank()).collect();
    if !flagged.is_empty() {
        write_bounds(s, 18, &sets.last().unwrap()["true12"]);
    }
    for row in flagged {
        touch_judge_row(s, row, &sets[baseline_index(&sets, row)]["true12"]);
    }
}

// ---------------------------------------------------------------------------
// 保存
// ---------------------------------------------------------------------------

pub const SHEET_KEY: &str = "current";

pub fn load_sheet(conn: &Connection) -> rusqlite::Result<(CalibSheet, i64)> {
    let row: Option<(String, i64)> = conn.query_row("SELECT doc, version FROM calib_month WHERE month=?", [SHEET_KEY], |r| Ok((r.get(0)?, r.get(1)?))).optional()?;
    let Some((doc, ver)) = row else { return Ok((blank_sheet(""), 0)) };
    let mut s = CalibSheet::from_doc(&serde_json::from_str(&doc).unwrap_or(json!({})));
    if !setting_refs().iter().any(|r| s.values.contains_key(r)) {
        for (k, v) in default_settings() {
            if !s.values.contains_key(k) {
                s.values.insert(k.into(), v);
            }
        }
    }
    Ok((s, ver))
}

pub fn store_sheet(conn: &Connection, s: &CalibSheet, version: i64) -> Result<i64, crate::router::ApiError> {
    let row: Option<i64> = conn.query_row("SELECT version FROM calib_month WHERE month=?", [SHEET_KEY], |r| r.get(0)).optional()?;
    let cur = row.unwrap_or(0);
    if cur != version {
        return Err(crate::router::ApiError::new("ほかの画面で校正記録が変わりました。読み直してからやり直してください。", 500, "unexpected"));
    }
    let doc = crate::pyjson::dumps(&s.to_doc());
    let now = crate::db::now_text();
    if row.is_some() {
        conn.execute("UPDATE calib_month SET doc=?, version=?, updated_at=? WHERE month=?", params![doc, cur + 1, now, SHEET_KEY])?;
    } else {
        conn.execute("INSERT INTO calib_month(month, doc, version, updated_at) VALUES(?,?,?,?)", params![SHEET_KEY, doc, 1, now])?;
    }
    Ok(cur + 1)
}

pub fn archive(conn: &Connection, s: &CalibSheet, today: chrono::NaiveDate) -> rusqlite::Result<()> {
    let key = today.format("%Y%m").to_string();
    conn.execute(
        "INSERT INTO calib_month(month, doc, version, updated_at) VALUES(?,?,1,?) ON CONFLICT(month) DO UPDATE SET doc=excluded.doc, version=calib_month.version+1, updated_at=excluded.updated_at",
        params![key, crate::pyjson::dumps(&s.to_doc()), crate::db::now_text()],
    )?;
    Ok(())
}

pub fn to_workbook(s: &CalibSheet) -> crate::xlsx::Workbook {
    let ws = print_sheet(s);
    let mut wb = crate::xlsx::Workbook::default();
    let sh = wb.add_sheet("校正記録");
    let rows: Vec<i64> = (1..41).collect();
    crate::xlsx_sheet::write(sh, &ws, Some(&rows), 36, "游ゴシック");
    crate::xlsx_sheet::apply_page(sh, &ws.page, None);
    wb
}

pub fn save_files(s: &CalibSheet, dirs: &[String], today: chrono::NaiveDate) -> Vec<Value> {
    let wb = to_workbook(s);
    let mut out = Vec::new();
    for d in dirs {
        let month_dir = crate::pypath::join(d, &today.format("%Y.%m").to_string());
        let path = crate::pypath::join(&month_dir, &format!("{}校正記録.xlsx", today.format("%Y%m")));
        if !crate::reach::reachable(d) {
            out.push(json!({"path": path, "ok": false, "error": "保存先に届きません(ネットワークを確かめてください)"}));
            continue;
        }
        match std::fs::create_dir_all(&month_dir).and_then(|_| wb.save(&path)) {
            Ok(()) => out.push(json!({"path": path, "ok": true})),
            Err(e) => out.push(json!({"path": path, "ok": false, "error": crate::pyerr::os_error(&e, &path)})),
        }
    }
    out
}

/// 旧ブックの校正記録シートを取り込む(値のみ)
pub fn import_sheet(values: &std::collections::BTreeMap<(i64, i64), V>) -> CalibSheet {
    let mut s = CalibSheet::default();
    for ((r, c), v) in values {
        let v = if matches!(v, V::Dt(_) | V::Time(_)) { V::Num(vba::to_serial(v).unwrap_or(0.0)) } else { v.clone() };
        if v.is_blank() {
            continue;
        }
        s.values.insert(rf(*r, *c), v.to_json());
        if v.as_str() == Some("○") {
            s.style(*r, *c, "size", json!(18));
        }
    }
    s
}

const CIRCLED: &str = "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳";

pub fn mark(i: usize) -> String {
    CIRCLED.chars().nth(i).map(|c| c.to_string()).unwrap_or_else(|| format!("({})", i + 1))
}

pub const HISTORY_TOP: i64 = 25;

pub fn history_cells(s: &CalibSheet) -> Vec<((i64, i64), V)> {
    let sets = baselines(s);
    if sets.len() < 2 {
        return Vec::new();
    }
    let mut out = vec![((HISTORY_TOP, 25), V::s("校正板の寸法の入れ直し(人測定平均値)"))];
    let mut head = vec!["使い始め".to_string()];
    head.extend(TOUCH_ITEMS.iter().map(|x| x.1.to_string()));
    head.push("メモ(測った日・気温)".into());
    for (j, h) in head.iter().enumerate() {
        out.push(((HISTORY_TOP + 1, 25 + j as i64), V::s(h.clone())));
    }
    for (i, b) in sets.iter().take(12).enumerate() {
        let r = HISTORY_TOP + 2 + i as i64;
        out.push(((r, 25), V::s(format!("{} {}日〜", mark(i), from_of(b)))));
        for (j, n) in NAMES.iter().enumerate() {
            let v = &b["human"][*n];
            out.push(((r, 26 + j as i64), if v.is_null() { V::s("") } else { V::Num(fmt_dbl_f(v.as_f64().unwrap_or(0.0), 1)) }));
        }
        let memo = b.get("memo").filter(|v| crate::pyval::truthy(v)).map(crate::pyval::py_str).unwrap_or_default();
        out.push(((r, 32), V::s(memo)));
    }
    out
}

pub fn stamp_shapes(ws: &Sheet) -> Vec<Value> {
    use crate::sheet_view::{col_pt, row_pt};
    let left = crate::pystr::py_sum((1..20).map(|c| col_pt(ws, c)));
    let width = crate::pystr::py_sum((20..24).map(|c| col_pt(ws, c)));
    let top = 4.0;
    let height = crate::pystr::py_sum((1..6).map(|r| row_pt(ws, r))) - 8.0;
    let head = 30.0;
    let w = width / 2.0;
    let mut out = Vec::new();
    for (i, name) in ["課長", "組長"].iter().enumerate() {
        let x = left + i as f64 * w;
        let common = |top_: f64, h: f64, text: &str, size: i64, nm: String| {
            json!({"type": "rect", "left": x, "width": w, "line": 1.5, "line_color": "000000", "fill": "FFFFFF",
                   "font": "Meiryo UI", "color": "000000", "align": "c", "anchor": "m", "rotation": 0,
                   "top": top_, "height": h, "text": text, "size": size, "name": nm})
        };
        out.push(common(top, head, name, 18, format!("{name}の見出し")));
        out.push(common(top + head, height - head, "", 11, format!("{name}の印")));
    }
    out
}

pub fn print_sheet(s: &CalibSheet) -> Sheet {
    let mut ws = crate::templates::template("校正記録", true);
    let stamps = stamp_shapes(&ws);
    ws.shapes.extend(stamps);
    for (k, v) in &s.values {
        if let Some((r, c)) = split_ref(k) {
            ws.put(r, c, V::from_json(v));
        }
    }
    for (k, st) in &s.styles {
        if let Some((r, c)) = split_ref(k) {
            let f = ws.f(r, c);
            if let Some(col) = st.get("color").filter(|v| crate::pyval::truthy(v)) {
                f.insert("fc".into(), col.clone());
            }
            if let Some(sz) = st.get("size").filter(|v| crate::pyval::truthy(v)) {
                f.insert("sz".into(), crate::value::num_json(sz.as_f64().unwrap_or(0.0)));
            }
        }
    }
    let sets = baselines(s);
    if sets.len() > 1 {
        for (i, b) in sets.iter().enumerate() {
            let row = 8 + from_of(b);
            if i > 0 && (FIRST_ROW..=LAST_ROW).contains(&row) {
                ws.put(row, 2, V::s(format!("{}日{}", from_of(b), mark(i))));
                for c in 2..24 {
                    let f = ws.f(row, c);
                    let mut bd: Vec<Value> = f.get("bd").and_then(|v| v.as_array()).filter(|a| !a.is_empty()).cloned().unwrap_or_else(|| vec![json!(""); 4]);
                    bd[1] = json!("m");
                    f.insert("bd".into(), Value::Array(bd));
                }
            }
        }
        for ((r, c), v) in history_cells(s) {
            let is_float = matches!(v, V::Num(_));
            ws.put(r, c, v);
            let f = ws.f(r, c);
            f.insert("fn".into(), json!("メイリオ"));
            f.insert("sz".into(), json!(if r == HISTORY_TOP { 16.0 } else { 12.0 }));
            f.insert("va".into(), json!("c"));
            f.insert("al".into(), json!(if r == HISTORY_TOP || c == 25 || c == 32 { "l" } else { "c" }));
            if r > HISTORY_TOP {
                f.insert("bd".into(), json!(["t", "t", "t", "t"]));
            }
            if is_float {
                f.insert("nf".into(), json!("0.0"));
            }
        }
    }
    ws
}

#[cfg(test)]
mod tests {
    use super::*;

    fn touch_only(s: &mut CalibSheet, r: i64) {
        for (c, v) in [(3, 1528.5), (5, 1528.6), (7, 1529.1), (9, 3053.2), (11, 3053.1), (13, 3414.3)] {
            s.set(r, c, V::Num(v));
        }
    }

    #[test]
    fn 測っていないレーザーの横棒は数値の欄に入り_判定の欄は空() {
        let mut s = blank_sheet("");
        touch_only(&mut s, 9);
        touch_only(&mut s, 11); // 2日は何も入れない
        s.set(11, 15, V::Num(9.99));
        s.set(11, 17, V::Num(14.0)); // 下限割れ
        s.set(9, 16, V::s("-")); // 前の版が判定の欄に入れた「-」も、判定し直すと直る
        for _ in 0..2 {
            judge(&mut s).unwrap();
            for r in [9, 10] {
                for c in [15, 17, 19, 21] {
                    assert_eq!(s.get(r, c), V::s("-"), "{r}行{c}列");
                    assert!(s.get(r, c + 1).is_empty(), "{r}行{}列", c + 1);
                }
            }
            assert_eq!(s.get(11, 16), V::s("○"));
            assert!(s.get(11, 18).as_f64().unwrap() < 0.0, "測った値の判定は変わらない");
            assert!(s.get(12, 15).is_empty(), "最後の記録より下の日には入れない");
        }
    }
}
