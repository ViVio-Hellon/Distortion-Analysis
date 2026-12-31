//! 表題・積合せ票(Python 版 hyoudai.py と同じ番地・同じ順番)。

use crate::sheet::{compare_literal, compare_variants, cstr, Sheet, VbaRuntimeError};
use crate::templates::template;
use crate::value::V;
use crate::vba;
use serde_json::{json, Value};

pub const TITLE: &str = "表題";
pub const SLIP: &str = "積合せ票";
pub const TITLE2: &str = "表題_2";
const YELLOW: &str = "FFFF00";
const BLUE: &str = "0070C0";
pub const PRE_AIM: &str = "引当前  AIM済";
const EXPORT_SLIP: [&str; 4] = ["ﾀｲﾜﾝ", "KIZAN CHUANFU", "KOREA", "ﾁﾕｳｺﾞｸ"];
const TWO_WAY_TITLE: [&str; 2] = ["ﾆﾂﾃﾂｽﾐｷﾝﾌﾞﾂｻﾝ(ｶ)ｷﾉｳﾏﾃﾘｱﾙﾌﾞ", "ﾆﾂﾃﾂﾌﾞﾂｻﾝ(ｶ)ｷﾉｳﾏﾃﾘｱﾙﾌﾞ"];
const TWO_WAY_SLIP: &str = "ﾆﾂﾃﾂｽﾐｷﾝﾌﾞﾂｻﾝ(ｶ)ｷﾉｳﾏﾃﾘｱﾙﾌﾞ";
const SHAPE_LINE: &str = "2F528F";

type R<T> = Result<T, VbaRuntimeError>;

pub struct ListSheet {
    pub headers: Vec<V>,
    pub rows: Vec<Vec<V>>,
}

impl ListSheet {
    pub fn get(&self, r: i64, c: i64) -> V {
        if c < 1 {
            return V::Empty;
        }
        if r == 1 {
            return self.headers.get(c as usize - 1).cloned().unwrap_or(V::Empty);
        }
        let i = r - 2;
        if i >= 0 && (i as usize) < self.rows.len() {
            return self.rows[i as usize].get(c as usize - 1).cloned().unwrap_or(V::Empty);
        }
        V::Empty
    }
    pub fn end_up(&self, c: i64) -> i64 {
        for i in (0..self.rows.len()).rev() {
            if self.rows[i].get(c as usize - 1).map(|v| !v.is_empty()).unwrap_or(false) {
                return i as i64 + 2;
            }
        }
        1
    }
}

fn veq(a: &V, b: &V) -> bool {
    compare_variants(a, b) == 0
}

fn ne_blank(v: &V) -> bool {
    compare_literal(v, &V::s("")).map(|x| x != 0).unwrap_or(true)
}

fn is_blank(v: &V) -> bool {
    !ne_blank(v)
}

pub fn lot_search(cho: &Sheet, hiki: Option<&ListSheet>, kg: &mut Sheet) -> R<()> {
    let hiki = hiki.ok_or_else(|| VbaRuntimeError::new(9, "インデックスが有効範囲にありません(シート「引当一覧」がありません。引当表作成をしてください)"))?;
    let k = hiki.end_up(3);
    let last = cho.end_up(28);
    kg.clear(1, 100, 100, 111);
    kg.clear(1, 116, 100, 120);
    kg.clear(1, 125, 100, 129);
    let mut lflag = false;
    for i in 2..=last {
        let v = cstr(&cho.get(i, 28));
        if ["高精度", "製品", "判定待ち"].contains(&v.as_str()) {
            kg.put(1, 100, cho.get(i, 4));
            lflag = false;
        } else if v == "中精度" {
            kg.put(1, 101, cho.get(i, 4));
            lflag = true;
        }
    }
    let tlot: String = cstr(&kg.get(1, 101)).chars().take(6).collect();
    if lflag {
        kg.set(1, 100, V::s(format!("{tlot}1")));
    }
    let (mut c, mut d) = (0, 0);
    for i in 2..=k {
        let lot = hiki.get(i, 3);
        if veq(&kg.get(1, 100), &lot) {
            c += 1;
            kg.put(3, 106 + c, hiki.get(i, 2));
            kg.put(1, 106 + c, hiki.get(i, 21));
            if compare_literal(&kg.get(1, 106 + c), &V::s("000"))? == 0 {
                kg.set(1, 106 + c, V::s(""));
            }
        } else if veq(&kg.get(1, 101), &lot) {
            d += 1;
            kg.put(2, 106 + d, hiki.get(i, 21));
            if compare_literal(&kg.get(2, 106 + d), &V::s("000"))? == 0 {
                kg.set(2, 106 + d, V::s(""));
            }
        }
    }
    let (mut e, mut f) = (0, 0);
    for i in 2..=k {
        let lot = hiki.get(i, 3);
        if veq(&kg.get(1, 100), &lot) {
            e += 1;
            kg.put(1, 115 + e, hiki.get(i, 105));
            kg.put(1, 124 + e, hiki.get(i, 106));
        } else if veq(&kg.get(1, 101), &lot) {
            f += 1;
            kg.put(2, 115 + f, hiki.get(i, 105));
            kg.put(2, 124 + f, hiki.get(i, 106));
        }
    }
    for (row, key_col) in [(1, 100), (2, 101)] {
        for a in 2..=k {
            if veq(&kg.get(1, key_col), &hiki.get(a, 3)) {
                kg.put(row, 102, hiki.get(a, 3));
                kg.put(row, 103, hiki.get(a, 4));
                kg.put(row, 104, hiki.get(a, 107));
                kg.put(row, 105, hiki.get(a, 109));
                let mut size = size_text(&hiki.get(a, 75), &hiki.get(a, 76), &hiki.get(a, 77));
                if size.is_empty() {
                    size = size_text(&cho.get(2, 9), &cho.get(2, 10), &cho.get(2, 11));
                }
                kg.set(row, 106, V::s(size));
            }
        }
    }
    Ok(())
}

pub fn size_text(t: &V, w: &V, l: &V) -> String {
    if t.is_blank() && w.is_blank() && l.is_blank() {
        return String::new();
    }
    format!("{}×{}×{}", vba::format_fixed(t, 1), vba::format_fixed(w, 0), vba::format_fixed(l, 0))
}

pub fn order_vc(hiki: Option<&ListSheet>, order: Option<&ListSheet>, kg: &mut Sheet) -> R<()> {
    let hiki = hiki.ok_or_else(|| VbaRuntimeError::new(9, "インデックスが有効範囲にありません(シート「引当一覧」がありません)"))?;
    let order = order.ok_or_else(|| VbaRuntimeError::new(9, "インデックスが有効範囲にありません(シート「オーダー一覧」がありません。オーダー更新をしてください)"))?;
    let k = hiki.end_up(3);
    let z = order.end_up(1);
    kg.clear(1, 112, 100, 114);
    for (row, key_col) in [(1, 100), (2, 101)] {
        for e in 2..=k {
            if veq(&kg.get(1, key_col), &hiki.get(e, 3)) {
                kg.put(row, 112, hiki.get(e, 2));
            }
        }
    }
    for row in [1, 2] {
        for i in 2..=z {
            if veq(&kg.get(row, 112), &order.get(i, 1)) {
                kg.put(row, 113, order.get(i, 9));
                kg.put(row, 114, order.get(i, 10));
            }
        }
    }
    Ok(())
}

pub fn sheet_copy() -> Sheet {
    let mut ws = template("貼り付け用", false);
    ws.name = TITLE.into();
    ws.tab = YELLOW.into();
    ws
}

fn oval(left: f64, top: f64, text: &str) -> Value {
    json!({"type": "oval", "left": left, "top": top, "width": 228.75, "height": 223.75, "text": text, "size": 150, "font": "游ゴシック",
           "color": "000000", "fill": "", "line": 2.5, "line_color": SHAPE_LINE, "align": "c", "anchor": "m", "rotation": 0})
}

/// 表題が読むフォームの値(中精度の梱包 M と疑似引当)
pub struct Form {
    pub m: Vec<String>,
    pub giji: bool,
}

fn unit_count(form: &Form, data_row: i64) -> String {
    let prefix = if data_row == 1 { "台" } else { "組" };
    let mut caption = String::new();
    for i in (1..=5).rev() {
        if data_row == 1 {
            caption = form.m.get(i).cloned().unwrap_or_default();
        }
        if caption != "0" && !caption.is_empty() {
            return format!("{i}{prefix}");
        }
    }
    String::new()
}

fn adjust_numbers(kg: &Sheet, row: i64) -> String {
    let mut out = String::new();
    for i in 107..112 {
        let v = kg.get(row, i);
        if ne_blank(&v) {
            if !out.is_empty() {
                out.push(' ');
            }
            out.push_str(&cstr(&v));
        }
    }
    out
}

fn flag(kg: &Sheet, row: i64, c1: i64, c2: i64, names: &[&str]) -> bool {
    (c1..=c2).any(|i| names.iter().any(|nm| veq(&kg.get(row, i), &V::s(*nm))))
}

fn export(kg: &Sheet, row: i64) -> bool {
    (1..6).any(|k| {
        let t = format!("{}\n{}", cstr(&kg.get(row, 124 + k)), cstr(&kg.get(row, 115 + k)));
        EXPORT_SLIP.iter().any(|x| t.contains(x))
    })
}

fn sz(ws: &mut Sheet, r: i64, c: i64, v: f64) {
    ws.style1(r, c, "sz", Some(json!(v)));
}

#[allow(clippy::too_many_arguments)]
fn set_adjustment(kg: &Sheet, ws: &mut Sheet, form: &Form, data_row: i64, target_row: i64, ex: bool, two_way: bool, reinforced: bool, high: bool) {
    let prefix = if reinforced && !ex { "強化ﾊﾟﾚｯﾄ " } else { "" };
    let unit = unit_count(form, data_row);
    let adj = adjust_numbers(kg, if high { 1 } else { 2 });
    let mut text;
    if !adj.is_empty() {
        text = format!("{prefix}調整 {adj}");
        if !unit.is_empty() {
            text.push_str(&format!("\n{unit}"));
        }
        if ex {
            text.push_str(if two_way { "\n[EX2方向]" } else { "\n[EX]" });
        }
        sz(ws, target_row, 2, 36.0);
    } else {
        text = format!("{prefix}{unit}");
        if ex {
            text.push_str(if two_way { "[EX2方向]" } else { "[EX]" });
        }
    }
    let col = if high { 1 } else { 2 };
    if !text.is_empty() {
        ws.set(target_row, col, V::s(text));
    }
    sz(ws, target_row, col, 36.0);
}

fn set_vc(kg: &Sheet, ws: &mut Sheet, form: &Form, data_row: i64, col: i64) {
    let (a, b) = (cstr(&kg.get(data_row, 113)), cstr(&kg.get(data_row, 114)));
    if a == b && !a.is_empty() {
        ws.set(2, col, V::s(a));
        ws.set(3, col, V::s("WVC"));
    } else if !a.is_empty() && b.is_empty() {
        ws.set(2, col, V::s(format!("A面{a}")));
    } else if a.is_empty() && !b.is_empty() {
        ws.set(2, col, V::s(format!("B面{b}")));
    } else if !a.is_empty() && !b.is_empty() {
        ws.set(2, col, V::s(format!("A面{a}\nB面{b}")));
        sz(ws, 2, col, 43.0);
    } else if cstr(&ws.get(1, 2)) != PRE_AIM && !form.giji {
        let c = (col - 1) as f64;
        ws.shapes.push(oval(110.0 + c * 422.5, 11.25 + c * 41.25, "K"));
    }
}

fn reinforced(cho: &Sheet) -> bool {
    vba::f32r(vba::vba_val_str(&cstr(&cho.get(2, 9)))) <= 13.0
}

pub fn write_title(kg: &Sheet, ws: &mut Sheet, cho: &Sheet, form: &Form) {
    let reinf = reinforced(cho);
    ws.put(4, 1, kg.get(1, 106));
    sz(ws, 4, 1, 42.0);
    ws.put(6, 1, kg.get(1, 102));
    set_adjustment(kg, ws, form, 2, 5, export(kg, 1), flag(kg, 1, 116, 120, &TWO_WAY_TITLE), false, true);
    set_vc(kg, ws, form, 1, 1);
    ws.put(4, 2, kg.get(2, 106));
    sz(ws, 4, 2, 42.0);
    ws.put(6, 2, kg.get(2, 102));
    set_adjustment(kg, ws, form, 1, 5, export(kg, 2), flag(kg, 2, 116, 120, &TWO_WAY_TITLE), reinf, false);
    set_vc(kg, ws, form, 2, 2);
    let first6 = |ws: &Sheet| format!("{}2", cstr(&ws.get(6, 1)).chars().take(6).collect::<String>());
    if is_blank(&ws.get(6, 2)) && !form.giji {
        let v = first6(ws);
        ws.set(6, 2, V::s(v));
        let a = ws.get(4, 1);
        ws.put(4, 2, a);
        ws.set(1, 2, V::s(PRE_AIM));
        ws.style(1, 2, &[("va", Some(json!("c"))), ("al", Some(json!("l"))), ("sz", Some(json!(38.0)))]);
        ws.set(3, 2, V::s(""));
        ws.set(5, 2, V::s(""));
    }
    if cstr(&ws.get(1, 2)) == PRE_AIM {
        ws.shapes.clear();
    }
    if form.giji {
        let v = first6(ws);
        ws.set(6, 2, V::s(v));
        let a = ws.get(4, 1);
        ws.put(4, 2, a);
        let b = ws.get(3, 1);
        ws.put(3, 2, b);
        let unit = unit_count(form, 1);
        let mut text = if reinforced(cho) { "強化ﾊﾟﾚｯﾄ ".to_string() } else { String::new() };
        if !unit.is_empty() {
            text.push_str(&format!("\n{unit}"));
        }
        ws.set(5, 2, V::s(text));
    }
    ws.page = json!({"print_area": [1, 1, 6, 2], "landscape": true, "fit": true, "center_h": false, "center_v": false, "margins_in": [0.0, 0.0, 0.0, 0.0, 0.0, 0.0]}).as_object().cloned().unwrap();
}

fn slip_row(ws: &mut Sheet, kg: &Sheet, k: i64, check_ex: bool) {
    let r = 5 + k;
    sz(ws, r, 5, 15.0);
    sz(ws, r, 3, 15.0);
    ws.put(r, 5, kg.get(1, 106 + k));
    ws.put(r, 3, kg.get(3, 106 + k));
    ws.set(r, 2, V::s(format!("{}\n{}", cstr(&kg.get(1, 124 + k)), cstr(&kg.get(1, 115 + k)))));
    sz(ws, r, 2, 11.0);
    if check_ex {
        let b = cstr(&ws.get(r, 2));
        if EXPORT_SLIP.iter().any(|x| b.contains(x)) {
            ws.set(r, 8, V::s("EX"));
            sz(ws, r, 8, 18.0);
            if b.contains(TWO_WAY_SLIP) {
                ws.set(r, 8, V::s("EX2方向"));
                sz(ws, r, 8, 18.0);
            }
        }
    }
}

pub fn stack_slip(kg: &Sheet, cho: &Sheet) -> Sheet {
    let end_row = cho.end_up(1);
    let mut ws = template("積合せ票原紙", true);
    ws.name = SLIP.into();
    ws.tab = BLUE.into();
    ws.put(3, 7, kg.get(1, 106));
    sz(&mut ws, 3, 7, 15.0);
    ws.put(3, 3, kg.get(1, 102));
    sz(&mut ws, 3, 3, 15.0);
    ws.put(3, 14, cho.get(end_row + 3, 5));
    sz(&mut ws, 3, 14, 15.0);
    let fl = flag(kg, 1, 125, 129, &EXPORT_SLIP);
    if ne_blank(&kg.get(1, 107)) {
        for k in (1..=5).rev() {
            if ne_blank(&kg.get(1, 106 + k)) {
                slip_row(&mut ws, kg, k, fl);
            }
        }
    } else {
        for k in (1..=5).rev() {
            if ne_blank(&kg.get(3, 106 + k)) {
                slip_row(&mut ws, kg, k, true);
            }
        }
    }
    for (k, v) in json!({"print_area": [1, 1, 21, 17], "margins_in": [0.0, 0.0, 0.45, 0.0, 0.0, 0.0], "landscape": true, "fit": true, "fill": true}).as_object().unwrap() {
        ws.page.insert(k.clone(), v.clone());
    }
    ws
}

pub fn selected_items(items: &[Value], selected: &[i64]) -> String {
    let mut out = String::new();
    for (i, row) in items.iter().enumerate() {
        if !selected.contains(&(i as i64)) {
            continue;
        }
        let v = cstr(&row.as_array().and_then(|a| a.first()).map(V::from_json).unwrap_or(V::Empty));
        if out.is_empty() {
            if v != out {
                out = v;
            }
        } else if v != out {
            out = format!("{out} {v}");
        }
    }
    if out.is_empty() {
        return String::new();
    }
    if out.ends_with('_') {
        out.pop();
    }
    out
}

pub fn replace_end50_with51(s: &str) -> String {
    s.split(' ')
        .map(|p| {
            let n = p.chars().count();
            if n >= 2 && p.ends_with("50") {
                format!("{}51", p.chars().take(n - 2).collect::<String>())
            } else {
                p.to_string()
            }
        })
        .collect::<Vec<_>>()
        .join(" ")
}

pub fn title_one(kg: &Sheet, slip: Option<&mut Sheet>, items: &[Value], selected: &[i64]) -> R<Sheet> {
    let mut ws = template("貼り付け用_2", true);
    ws.name = TITLE2.into();
    ws.tab = YELLOW.into();
    let (a, b) = (kg.get(1, 113), kg.get(1, 114));
    if veq(&a, &b) {
        ws.set(2, 1, V::s(format!("{}_WVC", cstr(&a))));
    } else if is_blank(&b) && ne_blank(&a) {
        ws.set(2, 1, V::s(format!("A面{}", cstr(&a))));
    } else if is_blank(&a) && ne_blank(&b) {
        ws.set(2, 1, V::s(format!("B面{}", cstr(&b))));
    } else if ne_blank(&a) && ne_blank(&b) {
        ws.set(2, 1, V::s(format!("A面{}\nB面{}", cstr(&a), cstr(&b))));
        sz(&mut ws, 2, 1, 43.0);
    }
    let temp = selected_items(items, selected);
    let parts: Vec<String> = if temp.is_empty() { Vec::new() } else { temp.split(' ').map(|s| s.to_string()).collect() };
    let upto = (parts.len() as i64 - 1).min(6);
    for i in 0..=upto {
        if i < 0 {
            break;
        }
        ws.set(i + 5, 1, V::s(format!("{}1", parts[i as usize].chars().take(6).collect::<String>())));
    }
    ws.put(3, 1, kg.get(1, 106));
    sz(&mut ws, 3, 1, 42.0);
    let slip = slip.ok_or_else(|| VbaRuntimeError::new(9, "インデックスが有効範囲にありません(シート「積合せ票」がありません)"))?;
    slip.set(3, 3, V::s(format!("{}Lot", parts.len())));
    slip.set(3, 14, V::s(""));
    let text = replace_end50_with51(&temp).replace(' ', "\r\n");
    slip.shapes.retain(|s| s.get("type").and_then(|v| v.as_str()) != Some("textbox"));
    slip.shapes.push(json!({"type": "textbox", "left": 45.0, "top": 200.0, "width": 400.0, "height": 300.0, "text": text, "size": 25, "font": "Meiryo UI",
                            "color": "000000", "fill": "FFFFFF", "line": 0.75, "line_color": "000000", "align": "l", "anchor": "t", "rotation": 0}));
    Ok(ws)
}

fn single_cstr(x: f64) -> String {
    let s = vba::format_g(x, 7);
    if s.contains('e') {
        return s;
    }
    if s.contains('.') {
        return s.trim_end_matches('0').trim_end_matches('.').to_string();
    }
    s
}

fn mtime_text(path: &str) -> String {
    let t = std::fs::metadata(path).and_then(|m| m.modified()).ok().map(|t| chrono::DateTime::<chrono::Local>::from(t).naive_local());
    t.map(|d| vba::vba_cstr_datetime(&d.with_nanosecond(0).unwrap())).unwrap_or_default()
}

use chrono::Timelike;

pub fn same_thickness(data_dir: &str, folder: &str, atu: f64) -> R<String> {
    let lp = crate::pypath::join_all(&[data_dir, folder, "LOTINFO.csv"]);
    let ip = crate::pypath::join_all(&[data_dir, folder, "ITAINFO.csv"]);
    if !std::path::Path::new(&lp).is_file() || !std::path::Path::new(&ip).is_file() {
        return Ok(String::new());
    }
    let modified = mtime_text(&ip);
    let text = crate::nas::read_text(&lp).unwrap_or_default();
    if text.is_empty() {
        return Err(VbaRuntimeError::new(9, format!("インデックスが有効範囲にありません({lp} が空です)")));
    }
    let t = text.replace("\r\n", "\n").replace('\r', "\n");
    let first = t.split('\n').next().unwrap_or("");
    let fields: Vec<&str> = first.split(',').collect();
    if fields.len() >= 11 && vba::vba_val_str(&single_cstr(atu)) == vba::vba_val_str(fields[10]) {
        return Ok(format!("{}_{modified}", fields[1]));
    }
    Ok(String::new())
}

fn cdate_or(v: &str) -> V {
    if !v.is_empty() {
        if let Some(d) = vba::parse_vba_datetime(&V::s(v)) {
            return V::Dt(d);
        }
    }
    V::s(v)
}

fn lt(a: &V, b: &V) -> bool {
    if let (V::Dt(x), V::Dt(y)) = (a, b) {
        return x < y;
    }
    compare_variants(a, b) < 0
}

pub fn recent_lots(data_dir: &str, cho: &Sheet) -> R<Option<Vec<Vec<String>>>> {
    let atu = vba::f32r(vba::vba_val_str(&cstr(&cho.get(2, 9))));
    let path = crate::pypath::join(data_dir, "DIRINFO2.csv");
    if !std::path::Path::new(&path).is_file() {
        return Err(VbaRuntimeError::new(13, format!("型が一致しません(ファイルが見つかりません: {path})")));
    }
    let mut rows = crate::nas::vba_read_csv(&path).map_err(|e| VbaRuntimeError::new(13, format!("型が一致しません({e})")))?;
    crate::nas::sort_desc_by_date(&mut rows);
    let mut found: Vec<Vec<String>> = Vec::new();
    for i in 0..26 {
        if i >= rows.len() {
            return Err(VbaRuntimeError::new(9, format!("インデックスが有効範囲にありません(DIRINFO2.csv が {} 行しかありません)", rows.len())));
        }
        let row = &rows[i];
        let date = row.get(2).cloned().flatten();
        if date.as_deref().unwrap_or("").is_empty() {
            continue;
        }
        let lot = row.get(1).cloned().flatten().unwrap_or_default();
        let f1: String = lot.chars().take(1).collect();
        if !f1.is_empty() && vba::is_numeric_str(&f1) {
            continue;
        }
        let folder = row.first().cloned().flatten().unwrap_or_default();
        if !std::path::Path::new(&crate::pypath::join_all(&[data_dir, &folder, "P001"])).is_dir() {
            continue;
        }
        let hit = same_thickness(data_dir, &folder, atu)?;
        if !hit.is_empty() {
            if found.len() >= 25 {
                return Err(VbaRuntimeError::new(9, "インデックスが有効範囲にありません(候補が25件を超えました)"));
            }
            let parts: Vec<&str> = hit.split('_').collect();
            found.push(vec![parts[0].to_string(), parts.get(1).map(|s| s.to_string()).unwrap_or_default(), format!("{}mm", vba::format_fixed_f(atu, 1))]);
        }
    }
    if found.is_empty() {
        return Ok(None);
    }
    let flat: Vec<String> = found.into_iter().flatten().filter(|v| !v.is_empty()).collect();
    let mut packed: Vec<Vec<String>> = flat
        .chunks(3)
        .map(|c| {
            let mut v = c.to_vec();
            v.resize(3, String::new());
            v
        })
        .collect();
    let n = packed.len();
    for i in 0..n.saturating_sub(1) {
        for j in i + 1..n {
            if lt(&cdate_or(&packed[i][1]), &cdate_or(&packed[j][1])) {
                packed.swap(i, j);
            }
        }
    }
    Ok(Some(packed))
}
