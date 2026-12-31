//! 紙面(sheet::Sheet)を旧ブックと同じ書式の xlsx に書く(Python 版 xlsx_sheet.py と同じ)。

use crate::sheet::{Fmt, Sheet};
use crate::value::V;
use crate::xlsx::{col_letter, Style, XSheet};
use serde_json::Value;

fn xl_border(w: &str) -> &'static str {
    match w {
        "t" => "thin",
        "m" => "medium",
        "d" => "dashed",
        "o" => "dotted",
        "h" => "hair",
        "w" => "double",
        "k" => "thick",
        _ => "",
    }
}

fn s(st: &Fmt, k: &str) -> String {
    match st.get(k) {
        None | Some(Value::Null) => String::new(),
        Some(Value::String(x)) => x.clone(),
        Some(o) => crate::pyval::py_str(o),
    }
}

fn b(st: &Fmt, k: &str) -> bool {
    st.get(k).map(crate::pyval::truthy).unwrap_or(false)
}

/// 紙面の書式 → xlsx の書式
pub fn xl_style(st: &Fmt, v: &V, default_font: &str) -> Style {
    let bd: Vec<String> = match st.get("bd") {
        Some(Value::Array(a)) if !a.is_empty() => a.iter().map(|x| x.as_str().unwrap_or("").to_string()).collect(),
        _ => vec![String::new(); 4],
    };
    let mut nf = if b(st, "nf") { s(st, "nf") } else { String::new() };
    let is_num = matches!(v, V::Int(_) | V::Num(_));
    if !nf.is_empty() && !is_num && !matches!(v, V::Dt(_) | V::Time(_)) {
        nf = String::new();
    }
    let size = match st.get("sz") {
        Some(x) => V::Num(x.as_f64().unwrap_or(11.0)),
        None => V::Num(11.0),
    };
    let fnn = s(st, "fn");
    Style {
        bold: b(st, "b"),
        size,
        color: s(st, "fc"),
        fill: s(st, "bg"),
        border: false,
        num_fmt: nf,
        align: match s(st, "al").as_str() {
            "l" => "left",
            "c" => "center",
            "r" => "right",
            _ => "",
        }
        .into(),
        wrap: b(st, "w"),
        font: if fnn.is_empty() { default_font.into() } else { fnn },
        underline: b(st, "u"),
        edges: [0, 2, 1, 3].iter().map(|i| xl_border(bd.get(*i).map(|x| x.as_str()).unwrap_or("")).to_string()).collect(),
        diag_up: b(st, "dg"),
        valign: match s(st, "va").as_str() {
            "t" => "top",
            "c" => "center",
            _ => "",
        }
        .into(),
    }
}

/// 雛形(書式)に紙面の値と書き換えた書式を重ねる
pub fn overlay(tpl: &Sheet, data: &Sheet) -> Sheet {
    let mut out = Sheet::new(&data.name);
    out.base = tpl.base.clone();
    out.col_widths = tpl.col_widths.clone();
    out.row_heights = tpl.row_heights.clone();
    out.default_col_width = tpl.default_col_width;
    out.default_row_height = tpl.default_row_height;
    out.merges = if data.merges.is_empty() { tpl.merges.clone() } else { data.merges.clone() };
    out.page = tpl.page.clone();
    out.hidden_cols = data.hidden_cols.clone();
    for (k, f) in &tpl.fmt {
        out.fmt.insert(*k, f.clone());
    }
    for (c, f) in &data.col_fmt {
        let keys: std::collections::BTreeSet<(i64, i64)> = out.fmt.keys().cloned().chain(data.values.keys().cloned()).collect();
        for (r, cc) in keys {
            if cc == *c {
                let e = out.fmt.entry((r, cc)).or_default();
                for (k, v) in f {
                    e.insert(k.clone(), v.clone());
                }
            }
        }
        match out.col_fmt.iter_mut().find(|x| x.0 == *c) {
            Some(x) => x.1 = f.clone(),
            None => out.col_fmt.push((*c, f.clone())),
        }
    }
    for (k, f) in &data.fmt {
        if !f.is_empty() {
            let e = out.fmt.entry(*k).or_default();
            for (kk, v) in f {
                e.insert(kk.clone(), v.clone());
            }
        }
    }
    for (k, v) in &data.values {
        out.values.insert(*k, v.clone());
    }
    out
}

/// 紙面のセル(値か書式のあるもの)を書く
pub fn write(sh: &mut XSheet, ws: &Sheet, rows: Option<&[i64]>, max_col: i64, default_font: &str) {
    let mut keys: std::collections::BTreeSet<(i64, i64)> = ws.values.keys().cloned().collect();
    keys.extend(ws.fmt.iter().filter(|(_, f)| !f.is_empty()).map(|(k, _)| *k));
    for (r, c) in keys {
        if c > max_col || rows.map(|a| !a.contains(&r)).unwrap_or(false) {
            continue;
        }
        let v = ws.get(r, c);
        let st = xl_style(&ws.effective(r, c), &v, default_font);
        sh.set(r, c, v, Some(st));
    }
    for c in 1..=max_col {
        sh.col_width(c, V::Num(ws.col_width(c).unwrap_or(ws.default_col_width)));
    }
    sh.row_heights = ws.row_heights.iter().filter(|(r, _)| rows.map(|a| a.contains(r)).unwrap_or(true)).map(|(r, h)| (*r, V::Num(*h))).collect();
    sh.merges = ws.merges.iter().map(|m| format!("{}{}:{}{}", col_letter(m[1]), m[0], col_letter(m[3]), m[2])).collect();
    sh.hidden_cols = ws.hidden_cols.iter().cloned().collect();
    sh.shapes = ws.shapes.iter().filter(|s| s.get("type").and_then(|v| v.as_str()) == Some("rect")).cloned().collect();
}

/// 印刷範囲・向き・倍率・横中央・余白
pub fn apply_page(sh: &mut XSheet, page: &Fmt, area: Option<&[i64]>) {
    let pa: Option<Vec<i64>> = area.map(|a| a.to_vec()).or_else(|| page.get("print_area").and_then(|v| v.as_array()).map(|a| a.iter().map(|x| x.as_i64().unwrap_or(0)).collect()));
    if let Some(a) = pa.filter(|a| a.len() == 4) {
        sh.print_area = format!("${}${}:${}${}", col_letter(a[1]), a[0], col_letter(a[3]), a[2]);
    }
    let bb = |k: &str| page.get(k).map(crate::pyval::truthy).unwrap_or(false);
    sh.landscape = bb("landscape");
    sh.fit_one_page = bb("fit");
    sh.scale = page.get("zoom").filter(|v| crate::pyval::truthy(v)).and_then(|v| v.as_f64()).map(|x| x.trunc() as i64).unwrap_or(100);
    sh.center_h = bb("center_h");
    let m: Vec<Value> = page.get("margins_in").and_then(|v| v.as_array()).cloned().unwrap_or_default();
    if m.len() >= 6 {
        sh.margins = ["left", "right", "top", "bottom", "header", "footer"].iter().zip(m.iter()).map(|(k, v)| (k.to_string(), V::from_json(v))).collect();
    }
}

/// 直接書いた xlsx のシートに雛形の書式を足す。
/// Python 版はここで揃え(align)と折り返し(wrap)を渡す行がコメントの中に入っていて、渡していない。同じにする(台帳 8)。
pub fn apply_template_to(sh: &mut XSheet, tpl: &Sheet) {
    let pa: Vec<i64> = tpl.page.get("print_area").and_then(|v| v.as_array()).map(|a| a.iter().map(|x| x.as_i64().unwrap_or(0)).collect()).unwrap_or_else(|| vec![1, 1, 60, 40]);
    let (r2, c2) = (pa[2], pa[3]);
    let mut keys: std::collections::BTreeSet<(i64, i64)> = sh.cells.keys().cloned().collect();
    keys.extend(tpl.fmt.iter().filter(|(k, f)| !f.is_empty() && k.0 <= r2 && k.1 <= c2).map(|(k, _)| *k));
    for (r, c) in keys {
        let cur = sh.cells.get(&(r, c)).cloned();
        let v = cur.as_ref().map(|x| x.0.clone()).unwrap_or(V::Empty);
        let t = xl_style(&tpl.effective(r, c), &v, "游ゴシック");
        let Some((_, st)) = cur else {
            sh.cells.insert((r, c), (v, t));
            continue;
        };
        let or = |a: &String, b: &String| if a.is_empty() { b.clone() } else { a.clone() };
        let st2 = Style {
            bold: st.bold || t.bold,
            size: t.size.clone(),
            color: or(&st.color, &t.color),
            fill: or(&st.fill, &t.fill),
            border: st.border,
            num_fmt: or(&t.num_fmt, &st.num_fmt),
            align: String::new(),
            wrap: false,
            font: t.font.clone(),
            underline: st.underline || t.underline,
            edges: if st.edges.is_empty() { t.edges.clone() } else { st.edges.clone() },
            diag_up: st.diag_up,
            valign: or(&st.valign, &t.valign),
        };
        sh.cells.insert((r, c), (v, st2));
    }
    for c in 1..=c2 + 1 {
        sh.col_width(c, V::Num(tpl.col_width(c).unwrap_or(tpl.default_col_width)));
    }
    sh.row_heights = tpl.row_heights.iter().filter(|(r, _)| *r <= r2).map(|(r, h)| (*r, V::Num(*h))).collect();
    if sh.merges.is_empty() {
        sh.merges = tpl.merges.iter().map(|m| format!("{}{}:{}{}", col_letter(m[1]), m[0], col_letter(m[3]), m[2])).collect();
    }
    apply_page(sh, &tpl.page, None);
}
