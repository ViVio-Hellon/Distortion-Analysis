//! Excel シートの代わり(値・書式・罫線)と VBA の Variant 比較(Python 版 sheet_model.py と同じ)。
//! 書式はセルごとの JSON(キーの並びも Python と同じになるよう、足した順を守る)。

use crate::router::ApiError;
use crate::value::V;
use crate::vba;
use serde_json::{json, Map, Value};
use std::collections::{BTreeMap, BTreeSet};
use std::cmp::Ordering;

pub type Cell = (i64, i64);
pub type Fmt = Map<String, Value>;

/// VBA の実行時エラー(ここで処理が止まる)
#[derive(Debug, Clone)]
pub struct VbaRuntimeError {
    pub number: i64,
    pub detail: String,
}

impl VbaRuntimeError {
    pub fn new(number: i64, detail: impl Into<String>) -> Self {
        VbaRuntimeError { number, detail: detail.into() }
    }
    pub fn message(&self) -> String {
        format!("実行時エラー{}: {}", self.number, self.detail)
    }
}

pub fn rgb(r: i64, g: i64, b: i64) -> String {
    format!("{r:02X}{g:02X}{b:02X}")
}

pub const BLACK: &str = "000000";

// ---------------------------------------------------------------------------
// VBA の文字列化・比較
// ---------------------------------------------------------------------------

pub fn cstr(v: &V) -> String {
    match v {
        V::Empty => String::new(),
        V::Bool(b) => if *b { "True" } else { "False" }.into(),
        V::Int(_) | V::Num(_) => vba::vba_str_num(&V::Num(v.as_f64().unwrap())),
        V::Dt(d) => vba::vba_cstr_datetime(d),
        V::Time(t) => {
            use chrono::Timelike;
            format!("{}:{:02}:{:02}", t.hour(), t.minute(), t.second())
        }
        V::Str(s) => s.clone(),
    }
}

pub fn num(v: &V) -> Option<f64> {
    match v {
        V::Bool(b) => Some(if *b { -1.0 } else { 0.0 }),
        V::Int(i) => Some(*i as f64),
        V::Num(f) => Some(*f),
        V::Dt(_) | V::Time(_) => vba::to_serial(v),
        _ => None,
    }
}

fn cmpf(a: f64, b: f64) -> i32 {
    if a > b {
        1
    } else if a < b {
        -1
    } else {
        0
    }
}

fn cmps(a: &str, b: &str) -> i32 {
    match a.cmp(b) {
        Ordering::Less => -1,
        Ordering::Equal => 0,
        Ordering::Greater => 1,
    }
}

fn str_num(s: &str) -> Option<f64> {
    if vba::is_numeric_str(s) {
        vba::py_float(&s.trim().replace(',', ""))
    } else {
        None
    }
}

/// `セル(Variant) 演算子 定数`(lit は文字列か数値)
pub fn compare_literal(cell: &V, lit: &V) -> Result<i32, VbaRuntimeError> {
    if let V::Str(l) = lit {
        return Ok(cmps(&cstr(cell), l));
    }
    let ln = num(lit).unwrap_or(0.0);
    if cell.is_empty() {
        return Ok(cmpf(0.0, ln));
    }
    let cn = match num(cell) {
        Some(n) => n,
        None => {
            let s = vba::py_str(cell);
            str_num(&s).ok_or_else(|| VbaRuntimeError::new(13, format!("型が一致しません(「{s}」を数値と比べています)")))?
        }
    };
    Ok(cmpf(cn, ln))
}

pub fn eq(cell: &V, lit: &V) -> Result<bool, VbaRuntimeError> {
    Ok(compare_literal(cell, lit)? == 0)
}

/// Variant 同士の比較
pub fn compare_variants(a: &V, b: &V) -> i32 {
    if a.is_empty() && b.is_empty() {
        return 0;
    }
    let (an, bn) = (num(a), num(b));
    if a.is_empty() {
        return match bn {
            Some(x) => cmpf(0.0, x),
            None => cmps("", &vba::py_str(b)),
        };
    }
    if b.is_empty() {
        return match an {
            Some(x) => cmpf(x, 0.0),
            None => cmps(&vba::py_str(a), ""),
        };
    }
    match (an, bn) {
        (Some(x), Some(y)) => cmpf(x, y),
        (Some(_), None) => -1,
        (None, Some(_)) => 1,
        _ => cmps(&vba::py_str(a), &vba::py_str(b)),
    }
}

/// `Dim x As Double: x = セル`
pub fn to_double_cell(v: &V) -> Result<f64, VbaRuntimeError> {
    if v.is_empty() {
        return Ok(0.0);
    }
    if let Some(n) = num(v) {
        return Ok(n);
    }
    let s = vba::py_str(v);
    str_num(&s).ok_or_else(|| VbaRuntimeError::new(13, format!("型が一致しません(「{s}」を数値にできません)")))
}

pub fn vba_replace(v: &V, find: &str, repl: &str) -> String {
    cstr(v).replace(find, repl)
}

// ---------------------------------------------------------------------------
// 並び替え(日本語は ふりがな順=読み/JIS 順)
// ---------------------------------------------------------------------------

fn ja_char_key(ch: char) -> (i64, i64, i64) {
    use unicode_normalization::UnicodeNormalization;
    let n: String = ch.to_string().nfkc().collect();
    let d: Vec<char> = n.nfd().collect();
    let base = d.first().cloned().unwrap_or(ch);
    let voiced = if d.contains(&'\u{3099}') { 1 } else if d.contains(&'\u{309A}') { 2 } else { 0 };
    let o = base as i64;
    if crate::pystr::isdigit(base) {
        return (1, o, 0);
    }
    let low: String = base.to_lowercase().collect();
    if low.as_str() >= "a" && low.as_str() <= "z" {
        return (2, low.chars().next().unwrap() as i64, 0);
    }
    if (0x3041..=0x3096).contains(&o) {
        return (3, o, voiced);
    }
    if (0x30A1..=0x30F6).contains(&o) {
        return (3, o - 0x60, voiced);
    }
    if o == 0x30FC {
        return (3, 0x3040, 0);
    }
    let bs = base.to_string();
    let (bytes, _, bad) = encoding_rs::SHIFT_JIS.encode(&bs);
    let code = if bad { 0xFFFF + o } else { bytes.iter().fold(0i64, |a, b| a * 256 + *b as i64) };
    if (0x889F..=0xEAA4).contains(&code) || (0xED40..=0xFC4B).contains(&code) {
        return (4, code, 0);
    }
    (0, code, 0)
}

#[derive(PartialEq, PartialOrd, Clone, Debug)]
pub enum SortKey {
    Num(f64),
    Text(Vec<(i64, i64)>, Vec<i64>),
    Bool(i64),
}

impl SortKey {
    fn rank(&self) -> i32 {
        match self {
            SortKey::Num(_) => 0,
            SortKey::Text(..) => 1,
            SortKey::Bool(_) => 2,
        }
    }
    pub fn cmp(&self, o: &SortKey) -> Ordering {
        match (self, o) {
            (SortKey::Num(a), SortKey::Num(b)) => a.partial_cmp(b).unwrap_or(Ordering::Equal),
            (SortKey::Text(a, b), SortKey::Text(c, d)) => (a, b).cmp(&(c, d)),
            (SortKey::Bool(a), SortKey::Bool(b)) => a.cmp(b),
            _ => self.rank().cmp(&o.rank()),
        }
    }
}

pub fn excel_sort_key(v: &V) -> SortKey {
    if let V::Bool(b) = v {
        return SortKey::Bool(*b as i64);
    }
    if let Some(n) = num(v) {
        return SortKey::Num(n);
    }
    let keys: Vec<(i64, i64, i64)> = vba::py_str(v).chars().map(ja_char_key).collect();
    SortKey::Text(keys.iter().map(|k| (k.0, k.1)).collect(), keys.iter().map(|k| k.2).collect())
}

// ---------------------------------------------------------------------------
// シート
// ---------------------------------------------------------------------------

#[derive(Clone, Debug)]
pub struct Sheet {
    pub name: String,
    pub values: BTreeMap<Cell, V>,
    pub fmt: BTreeMap<Cell, Fmt>,
    pub col_fmt: Vec<(i64, Fmt)>,
    pub base: Fmt,
    pub hidden_cols: BTreeSet<i64>,
    pub page: Fmt,
    pub col_widths: Vec<(i64, f64)>,
    pub row_heights: Vec<(i64, f64)>,
    pub default_col_width: f64,
    pub default_row_height: f64,
    pub merges: Vec<Vec<i64>>,
    pub shapes: Vec<Value>,
    pub tab: String,
}

fn rm(m: &mut Fmt, k: &str) {
    m.shift_remove(k);
}

impl Default for Sheet {
    fn default() -> Self {
        Sheet::new("Sheet1")
    }
}

impl Sheet {
    pub fn new(name: &str) -> Sheet {
        Sheet {
            name: name.into(),
            values: BTreeMap::new(),
            fmt: BTreeMap::new(),
            col_fmt: Vec::new(),
            base: Fmt::new(),
            hidden_cols: BTreeSet::new(),
            page: Fmt::new(),
            col_widths: Vec::new(),
            row_heights: Vec::new(),
            default_col_width: 9.0,
            default_row_height: 18.75,
            merges: Vec::new(),
            shapes: Vec::new(),
            tab: String::new(),
        }
    }

    // -- 値 --
    pub fn get(&self, r: i64, c: i64) -> V {
        self.values.get(&(r, c)).cloned().unwrap_or(V::Empty)
    }
    /// `Cells(r, c) = v`(Excel が文字列を数値・日付へ変換する)
    pub fn set(&mut self, r: i64, c: i64, v: V) {
        let val = vba::cell_value(&v);
        if val.is_empty() {
            self.values.remove(&(r, c));
        } else {
            self.values.insert((r, c), val);
        }
    }
    /// `Cells(r, c) = 別のセル`(型のまま)
    pub fn put(&mut self, r: i64, c: i64, v: V) {
        if v.is_empty() {
            self.values.remove(&(r, c));
        } else {
            self.values.insert((r, c), v);
        }
    }
    pub fn clear(&mut self, r1: i64, c1: i64, r2: i64, c2: i64) {
        let inr = |k: &Cell| r1 <= k.0 && k.0 <= r2 && c1 <= k.1 && k.1 <= c2;
        self.values.retain(|k, _| !inr(k));
        self.fmt.retain(|k, _| !inr(k));
    }
    pub fn clear_contents(&mut self, r1: i64, c1: i64, r2: i64, c2: i64) {
        self.values.retain(|k, _| !(r1 <= k.0 && k.0 <= r2 && c1 <= k.1 && k.1 <= c2));
    }
    pub fn end_up(&self, c: i64) -> i64 {
        self.values.keys().filter(|k| k.1 == c).map(|k| k.0).max().unwrap_or(1)
    }
    pub fn end_down(&self, r: i64, c: i64) -> i64 {
        if self.get(r, c).is_empty() || self.get(r + 1, c).is_empty() {
            return self.values.keys().filter(|k| k.1 == c && k.0 > r).map(|k| k.0).min().unwrap_or(1048576);
        }
        let mut rr = r;
        while !self.get(rr + 1, c).is_empty() {
            rr += 1;
        }
        rr
    }

    // -- 書式 --
    pub fn f(&mut self, r: i64, c: i64) -> &mut Fmt {
        self.fmt.entry((r, c)).or_default()
    }
    /// style(r, c, [("fc", Some(..)), ("b", None)])。None は外す
    pub fn style(&mut self, r: i64, c: i64, kw: &[(&str, Option<Value>)]) {
        let f = self.f(r, c);
        for (k, v) in kw {
            match v {
                None => rm(f, k),
                Some(v) => {
                    f.insert(k.to_string(), v.clone());
                }
            }
        }
    }
    pub fn style1(&mut self, r: i64, c: i64, k: &str, v: Option<Value>) {
        self.style(r, c, &[(k, v)]);
    }
    pub fn font_color(&mut self, r: i64, c: i64, color: &str) {
        self.style1(r, c, "fc", if color == BLACK { None } else { Some(json!(color)) });
    }
    pub fn fill(&mut self, r: i64, c: i64, color: Option<&str>) {
        self.style1(r, c, "bg", color.map(|x| json!(x)));
    }
    pub fn col_fmt_of(&self, c: i64) -> Option<&Fmt> {
        self.col_fmt.iter().find(|x| x.0 == c).map(|x| &x.1)
    }
    pub fn effective(&self, r: i64, c: i64) -> Fmt {
        let mut out = self.base.clone();
        if let Some(cf) = self.col_fmt_of(c) {
            for (k, v) in cf {
                out.insert(k.clone(), v.clone());
            }
        }
        if let Some(f) = self.fmt.get(&(r, c)) {
            for (k, v) in f {
                out.insert(k.clone(), v.clone());
            }
        }
        out
    }
    pub fn column_style(&mut self, c1: i64, c2: i64, kw: &[(&str, Option<Value>)]) {
        for c in c1..=c2 {
            if !self.col_fmt.iter().any(|x| x.0 == c) {
                self.col_fmt.push((c, Fmt::new()));
            }
            let cf = &mut self.col_fmt.iter_mut().find(|x| x.0 == c).unwrap().1;
            for (k, v) in kw {
                match v {
                    None => rm(cf, k),
                    Some(v) => {
                        cf.insert(k.to_string(), v.clone());
                    }
                }
            }
            for ((_, cc), f) in self.fmt.iter_mut() {
                if *cc == c {
                    for (k, _) in kw {
                        rm(f, k);
                    }
                }
            }
        }
    }
    pub fn clear_column(&mut self, c: i64) {
        self.values.retain(|k, _| k.1 != c);
        self.fmt.retain(|k, _| k.1 != c);
        self.col_fmt.retain(|x| x.0 != c);
        for ((_, cc), f) in self.fmt.iter_mut() {
            if let Some(Value::Array(bd)) = f.get_mut("bd") {
                if *cc == c - 1 {
                    bd[2] = json!("");
                }
                if *cc == c + 1 {
                    bd[0] = json!("");
                }
            }
        }
    }

    // -- 罫線 --
    fn set_bd(&mut self, r: i64, c: i64, side: usize, w: &str) {
        let f = self.f(r, c);
        if !f.contains_key("bd") {
            f.insert("bd".into(), json!(["", "", "", ""]));
        }
        if let Some(Value::Array(bd)) = f.get_mut("bd") {
            bd[side] = json!(w);
        }
    }
    pub fn edge_i(&mut self, r: i64, c: i64, side: usize, w: &str) {
        self.set_bd(r, c, side, w);
        let (nr, nc, ns) = match side {
            0 => (r, c - 1, 2),
            1 => (r - 1, c, 3),
            2 => (r, c + 1, 0),
            _ => (r + 1, c, 1),
        };
        if nr >= 1 && nc >= 1 {
            self.set_bd(nr, nc, ns, w);
        }
    }
    pub fn borders(&mut self, r1: i64, c1: i64, r2: i64, c2: i64, outer: &str, inner: &str) {
        for r in r1..=r2 {
            for c in c1..=c2 {
                self.edge_i(r, c, 0, if c == c1 { outer } else { inner });
                self.edge_i(r, c, 2, if c == c2 { outer } else { inner });
                self.edge_i(r, c, 1, if r == r1 { outer } else { inner });
                self.edge_i(r, c, 3, if r == r2 { outer } else { inner });
            }
        }
    }
    pub fn edge(&mut self, r: i64, c: i64, side: char, w: &str) {
        self.edge_i(r, c, "ltrb".find(side).unwrap(), w);
    }
    pub fn diagonal(&mut self, r: i64, c: i64, on: bool) {
        self.style1(r, c, "dg", if on { Some(json!(true)) } else { None });
    }

    /// `Range.Sort`(r1 は見出し行)
    pub fn sort_rows(&mut self, r1: i64, c1: i64, r2: i64, c2: i64, key_col: i64, descending: bool, also: &[(i64, i64)]) {
        let rows: Vec<i64> = (r1 + 1..=r2).collect();
        let blanks: Vec<i64> = rows.iter().cloned().filter(|r| self.get(*r, key_col).is_empty()).collect();
        let mut filled: Vec<i64> = rows.iter().cloned().filter(|r| !self.get(*r, key_col).is_empty()).collect();
        let keys: BTreeMap<i64, SortKey> = filled.iter().map(|r| (*r, excel_sort_key(&self.get(*r, key_col)))).collect();
        // Python の sorted(reverse=True) は安定(同じキーは元の並び)
        filled.sort_by(|a, b| {
            let o = keys[a].cmp(&keys[b]);
            if descending {
                o.reverse()
            } else {
                o
            }
        });
        let order: Vec<i64> = filled.into_iter().chain(blanks).collect();
        let mut cols: Vec<i64> = (c1..=c2).collect();
        for (a, b) in also {
            cols.extend(*a..=*b);
        }
        let snap_v: BTreeMap<Cell, Option<V>> = rows.iter().flat_map(|r| cols.iter().map(move |c| (*r, *c))).map(|k| (k, self.values.get(&k).cloned())).collect();
        let snap_f: BTreeMap<Cell, Option<Fmt>> = rows.iter().flat_map(|r| cols.iter().map(move |c| (*r, *c))).map(|k| (k, self.fmt.get(&k).cloned())).collect();
        for (dst, src) in rows.iter().zip(order.iter()) {
            for c in &cols {
                match &snap_v[&(*src, *c)] {
                    None => {
                        self.values.remove(&(*dst, *c));
                    }
                    Some(v) => {
                        self.values.insert((*dst, *c), v.clone());
                    }
                }
                match &snap_f[&(*src, *c)] {
                    None => {
                        self.fmt.remove(&(*dst, *c));
                    }
                    Some(f) => {
                        self.fmt.insert((*dst, *c), f.clone());
                    }
                }
            }
        }
    }

    // -- 保存 --
    pub fn to_doc(&self) -> Value {
        let mut m = Map::new();
        m.insert("name".into(), json!(self.name));
        m.insert("values".into(), Value::Array(self.values.iter().map(|((r, c), v)| json!([r, c, v.to_json()])).collect()));
        m.insert("fmt".into(), Value::Array(self.fmt.iter().filter(|(_, f)| !f.is_empty()).map(|((r, c), f)| json!([r, c, f])).collect()));
        m.insert("col_fmt".into(), Value::Object(self.col_fmt.iter().filter(|(_, f)| !f.is_empty()).map(|(c, f)| (c.to_string(), Value::Object(f.clone()))).collect()));
        m.insert("base".into(), Value::Object(self.base.clone()));
        m.insert("hidden_cols".into(), json!(self.hidden_cols.iter().collect::<Vec<_>>()));
        m.insert("page".into(), Value::Object(self.page.clone()));
        m.insert("col_widths".into(), Value::Object(self.col_widths.iter().map(|(c, w)| (c.to_string(), crate::value::num_json(*w))).collect()));
        m.insert("row_heights".into(), Value::Object(self.row_heights.iter().map(|(c, w)| (c.to_string(), crate::value::num_json(*w))).collect()));
        m.insert("default_col_width".into(), crate::value::num_json(self.default_col_width));
        m.insert("default_row_height".into(), crate::value::num_json(self.default_row_height));
        m.insert("merges".into(), json!(self.merges));
        m.insert("shapes".into(), Value::Array(self.shapes.clone()));
        m.insert("tab".into(), json!(self.tab));
        Value::Object(m)
    }

    pub fn from_doc(d: &Value) -> Sheet {
        let mut s = Sheet::new(d.get("name").and_then(|v| v.as_str()).unwrap_or("Sheet1"));
        let arr = |k: &str| d.get(k).and_then(|v| v.as_array()).cloned().unwrap_or_default();
        let obj = |k: &str| d.get(k).and_then(|v| v.as_object()).cloned().unwrap_or_default();
        let ii = |v: &Value| v.as_i64().unwrap_or_else(|| v.as_f64().unwrap_or(0.0) as i64);
        for x in arr("values") {
            let a = x.as_array().unwrap();
            s.values.insert((ii(&a[0]), ii(&a[1])), V::from_json(&a[2]));
        }
        for x in arr("fmt") {
            let a = x.as_array().unwrap();
            s.fmt.insert((ii(&a[0]), ii(&a[1])), a[2].as_object().cloned().unwrap_or_default());
        }
        s.col_fmt = obj("col_fmt").into_iter().map(|(c, f)| (c.parse().unwrap_or(0), f.as_object().cloned().unwrap_or_default())).collect();
        s.base = obj("base");
        s.hidden_cols = arr("hidden_cols").iter().map(ii).collect();
        s.page = obj("page");
        s.col_widths = obj("col_widths").into_iter().map(|(c, w)| (c.parse().unwrap_or(0), w.as_f64().unwrap_or(0.0))).collect();
        s.row_heights = obj("row_heights").into_iter().map(|(c, w)| (c.parse().unwrap_or(0), w.as_f64().unwrap_or(0.0))).collect();
        s.default_col_width = d.get("default_col_width").and_then(|v| v.as_f64()).unwrap_or(9.0);
        s.default_row_height = d.get("default_row_height").and_then(|v| v.as_f64()).unwrap_or(18.75);
        s.merges = arr("merges").iter().map(|m| m.as_array().map(|a| a.iter().map(ii).collect()).unwrap_or_default()).collect();
        s.shapes = arr("shapes");
        s.tab = d.get("tab").and_then(|v| v.as_str()).unwrap_or("").to_string();
        s
    }

    pub fn used_rows(&self) -> i64 {
        self.values.keys().map(|k| k.0).chain(self.fmt.iter().filter(|(_, f)| !f.is_empty()).map(|(k, _)| k.0)).max().unwrap_or(1)
    }

    pub fn set_col_width(&mut self, c: i64, w: f64) {
        match self.col_widths.iter_mut().find(|x| x.0 == c) {
            Some(x) => x.1 = w,
            None => self.col_widths.push((c, w)),
        }
    }
    pub fn set_row_height(&mut self, r: i64, h: f64) {
        match self.row_heights.iter_mut().find(|x| x.0 == r) {
            Some(x) => x.1 = h,
            None => self.row_heights.push((r, h)),
        }
    }
    pub fn col_width(&self, c: i64) -> Option<f64> {
        self.col_widths.iter().find(|x| x.0 == c).map(|x| x.1)
    }
    pub fn row_height(&self, r: i64) -> Option<f64> {
        self.row_heights.iter().find(|x| x.0 == r).map(|x| x.1)
    }
}

// ---------------------------------------------------------------------------
// 確認(MsgBox / InputBox)
// ---------------------------------------------------------------------------

/// 続けるには利用者の答えが要る
#[derive(Debug, Clone)]
pub struct NeedAnswer {
    pub index: usize,
    pub kind: String,
    pub text: String,
    pub default: String,
}

impl NeedAnswer {
    pub fn to_dict(&self) -> Value {
        json!({"index": self.index, "kind": self.kind, "text": self.text, "default": self.default})
    }
}

/// 手続きの止まり方
#[derive(Debug, Clone)]
pub enum Stop {
    Need(NeedAnswer),
    Vba(VbaRuntimeError),
    Api(ApiError),
}

impl From<VbaRuntimeError> for Stop {
    fn from(e: VbaRuntimeError) -> Stop {
        Stop::Vba(e)
    }
}
impl From<ApiError> for Stop {
    fn from(e: ApiError) -> Stop {
        Stop::Api(e)
    }
}
impl From<NeedAnswer> for Stop {
    fn from(e: NeedAnswer) -> Stop {
        Stop::Need(e)
    }
}

pub struct Asker {
    pub answers: Vec<Value>,
    pub pos: usize,
    pub notices: Vec<String>,
}

impl Asker {
    pub fn new(answers: Vec<Value>) -> Asker {
        Asker { answers, pos: 0, notices: Vec::new() }
    }
    fn next(&mut self, kind: &str, text: &str) -> Result<Value, NeedAnswer> {
        if self.pos < self.answers.len() {
            let a = self.answers[self.pos].clone();
            self.pos += 1;
            return Ok(a);
        }
        Err(NeedAnswer { index: self.pos, kind: kind.into(), text: text.into(), default: String::new() })
    }
    pub fn yes_no(&mut self, text: &str) -> Result<bool, NeedAnswer> {
        let a = self.next("yesno", text)?;
        Ok(a == Value::Bool(true) || a.as_str() == Some("yes") || a.as_str() == Some("はい"))
    }
    pub fn input(&mut self, text: &str) -> Result<String, NeedAnswer> {
        let a = self.next("input", text)?;
        Ok(if a.is_null() { String::new() } else { crate::pyval::py_str(&a) })
    }
    pub fn info(&mut self, text: &str) {
        self.notices.push(text.into());
    }
}
