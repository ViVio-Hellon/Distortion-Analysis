//! 紙面(sheet::Sheet)の印刷用ページ(Python 版 sheet_view.py と同じ HTML)。
//! 表題・積合せ票・目視チェックシート・校正記録が同じ描画を通る。

use crate::printing::{border_css, esc, print_bar, BASE_CSS, CLOSE_JS, SAFE_MARGIN_MM};
use crate::pyjson::float_repr as fr;
use crate::pystr::PN;
use crate::sheet::{Fmt, Sheet};
use crate::value::V;
use crate::vba;
use serde_json::{json, Value};
use std::collections::{BTreeMap, BTreeSet};

const PT_PER_MM: f64 = 72.0 / 25.4;

pub fn col_pt(ws: &Sheet, c: i64) -> f64 {
    let w = ws.col_width(c).unwrap_or(ws.default_col_width);
    (w * 8.0 + 0.5).floor() * 0.75
}

pub fn row_pt(ws: &Sheet, r: i64) -> f64 {
    ws.row_height(r).unwrap_or(ws.default_row_height)
}

fn font(name: &str) -> String {
    let safe = name.replace(['\'', '"'], "");
    let f = match safe.as_str() {
        "ＭＳ Ｐゴシック" => "'ＭＳ Ｐゴシック','MS PGothic','メイリオ','Meiryo'".to_string(),
        "メイリオ" => "'メイリオ','Meiryo'".into(),
        "Meiryo UI" => "'Meiryo UI','メイリオ','Meiryo'".into(),
        "游ゴシック" | "" => "'游ゴシック','Yu Gothic','YuGothic'".into(),
        "HG丸ｺﾞｼｯｸM-PRO" => "'HG丸ｺﾞｼｯｸM-PRO','HGMaruGothicMPRO','メイリオ','Meiryo'".into(),
        o => format!("'{o}'"),
    };
    format!("{f},sans-serif")
}

fn gs(st: &Fmt, k: &str) -> String {
    match st.get(k) {
        None | Some(Value::Null) => String::new(),
        Some(Value::String(s)) => s.clone(),
        Some(o) => crate::pyval::py_str(o),
    }
}

fn gb(st: &Fmt, k: &str) -> bool {
    st.get(k).map(crate::pyval::truthy).unwrap_or(false)
}

fn cell_css(st: &Fmt) -> String {
    let sz = st.get("sz").and_then(|v| v.as_f64()).unwrap_or(11.0);
    let mut out = vec![format!("font-family:{}", font(&gs(st, "fn"))), format!("font-size:{}pt", fr(sz))];
    match gs(st, "al").as_str() {
        "l" => out.push("text-align:left".into()),
        "c" => out.push("text-align:center".into()),
        "r" => out.push("text-align:right".into()),
        _ => {}
    }
    out.push(format!("vertical-align:{}", match gs(st, "va").as_str() {
        "t" => "top",
        "c" => "middle",
        _ => "bottom",
    }));
    out.push(if gb(st, "w") { "white-space:pre-wrap" } else { "white-space:pre" }.into());
    if gb(st, "b") {
        out.push("font-weight:bold".into());
    }
    if gb(st, "fc") {
        out.push(format!("color:#{}", gs(st, "fc")));
    }
    if gb(st, "bg") {
        out.push(format!("background:#{}", gs(st, "bg")));
    }
    out.extend(border_css(st.get("bd")));
    out.join(";")
}

fn text(v: &V, wrap: bool) -> String {
    if v.is_empty() {
        return String::new();
    }
    let s = match v {
        V::Str(s) => s.clone(),
        o => vba::general_text(o),
    };
    let mut s = s.replace("\r\n", "\n").replace('\r', "\n");
    if !wrap {
        s = s.replace('\n', "");
    }
    esc(&s)
}

/// 数値の表示形式(よく使う形だけ)。(文字, 赤か)
pub fn num_text(v: &V, nf: &str) -> (String, bool) {
    let secs: Vec<&str> = nf.split(';').collect();
    let pos = secs[0];
    let low = pos.to_lowercase();
    if "ymdh@".chars().any(|ch| low.contains(ch)) || !pos.contains('0') {
        return (vba::general_text(v), false);
    }
    let dec = regex::Regex::new(r"0\.(0+)").unwrap().captures(pos).map(|m| m[1].len() as i32).unwrap_or(0);
    let x = v.as_f64().unwrap_or(0.0);
    if x < 0.0 && secs.len() > 1 {
        let t = vba::format_fixed_f(x.abs(), dec);
        let t = if secs[1].contains('(') { format!("({t})") } else { t };
        return (t, secs[1].to_lowercase().contains("[red]"));
    }
    (vba::format_fixed(v, dec), false)
}

fn bd_any(st: &Fmt) -> bool {
    st.get("bd").and_then(|v| v.as_array()).map(|a| a.iter().any(crate::pyval::truthy)).unwrap_or(false)
}

fn blank_cell(ws: &Sheet, r: i64, c: i64) -> bool {
    if !ws.get(r, c).is_blank() {
        return false;
    }
    let st = ws.effective(r, c);
    !bd_any(&st) && !gb(&st, "bg")
}

type Cover = BTreeSet<(i64, i64)>;
type Span = BTreeMap<(i64, i64), (i64, i64)>;

fn spill_cols(ws: &Sheet, r: i64, c: i64, c2: i64, cover: &Cover, span: &Span) -> Vec<i64> {
    let v = ws.get(r, c);
    let st = ws.effective(r, c);
    let is_str = matches!(&v, V::Str(s) if !s.is_empty());
    let al = gs(&st, "al");
    if !is_str || gb(&st, "w") || al == "c" || al == "r" || bd_any(&st) {
        return Vec::new();
    }
    let mut out = Vec::new();
    for cc in c + 1..=c2 {
        if cover.contains(&(r, cc)) || span.contains_key(&(r, cc)) || !blank_cell(ws, r, cc) {
            break;
        }
        out.push(cc);
    }
    out
}

fn bd4(st: &Fmt) -> Vec<Value> {
    match st.get("bd").and_then(|v| v.as_array()) {
        Some(a) if !a.is_empty() => a.clone(),
        _ => vec![json!(""); 4],
    }
}

fn cells_html(ws: &Sheet, r1: i64, r2: i64, c1: i64, c2: i64) -> String {
    let mut cover = Cover::new();
    let mut span = Span::new();
    for m in &ws.merges {
        let (mr1, mc1, mr2, mc2) = (m[0], m[1], m[2], m[3]);
        span.insert((mr1, mc1), (mr2 - mr1 + 1, mc2 - mc1 + 1));
        for r in mr1..=mr2 {
            for c in mc1..=mc2 {
                if (r, c) != (mr1, mc1) {
                    cover.insert((r, c));
                }
            }
        }
    }
    let cols: String = (c1..=c2).map(|c| format!("<col style=\"width:{}pt\">", fr(col_pt(ws, c)))).collect();
    let mut rows = String::new();
    for r in r1..=r2 {
        let mut tds = String::new();
        let mut spill: BTreeSet<i64> = BTreeSet::new();
        for c in c1..=c2 {
            if cover.contains(&(r, c)) || spill.contains(&c) {
                continue;
            }
            let mut st = ws.effective(r, c);
            let (rs, mut cs) = span.get(&(r, c)).cloned().unwrap_or((1, 1));
            if span.contains_key(&(r, c)) {
                let (mr2, mc2) = (r + rs - 1, c + cs - 1);
                let mut bd = bd4(&st);
                if !crate::pyval::truthy(&bd[2]) {
                    bd[2] = bd4(&ws.effective(r, mc2))[2].clone();
                }
                if !crate::pyval::truthy(&bd[3]) {
                    bd[3] = bd4(&ws.effective(mr2, c))[3].clone();
                }
                st.insert("bd".into(), Value::Array(bd));
            } else {
                cs = 1 + spill_cols(ws, r, c, c2, &cover, &span).len() as i64;
                spill.extend(c + 1..c + cs);
            }
            let attrs = format!("{}{}", if rs > 1 { format!(" rowspan=\"{rs}\"") } else { String::new() }, if cs > 1 { format!(" colspan=\"{cs}\"") } else { String::new() });
            let v = ws.get(r, c);
            let is_num = matches!(v, V::Int(_) | V::Num(_));
            if !st.contains_key("al") && is_num {
                st.insert("al".into(), json!("r"));
            }
            let body = if is_num && gb(&st, "nf") {
                let (t, red) = num_text(&v, &gs(&st, "nf"));
                if red {
                    st.insert("fc".into(), json!("FF0000"));
                }
                esc(&t)
            } else {
                text(&v, gb(&st, "w"))
            };
            tds.push_str(&format!("<td{attrs} style=\"{}\">{body}</td>", cell_css(&st)));
        }
        rows.push_str(&format!("<tr style=\"height:{}pt\">{tds}</tr>", fr(row_pt(ws, r))));
    }
    format!("<table class=\"xs\"><colgroup>{cols}</colgroup>{rows}</table>")
}

fn sp(s: &Value, k: &str) -> PN {
    PN::from_json(s.get(k).unwrap_or(&json!(0)))
}

fn shape_html(s: &Value, dx: PN, dy: PN) -> String {
    let g = |k: &str| s.get(k).cloned().unwrap_or(Value::Null);
    let gstr = |k: &str| match g(k) {
        Value::Null => String::new(),
        Value::String(x) => x,
        o => crate::pyval::py_str(&o),
    };
    let size = s.get("size").map(PN::from_json).unwrap_or(PN::I(11));
    let mut css = vec![
        format!("left:{}pt", sp(s, "left").sub(dx)),
        format!("top:{}pt", sp(s, "top").sub(dy)),
        format!("width:{}pt", sp(s, "width")),
        format!("height:{}pt", sp(s, "height")),
        format!("font-family:{}", font(&gstr("font"))),
        format!("font-size:{size}pt"),
        format!("color:#{}", if crate::pyval::truthy(&g("color")) { gstr("color") } else { "000000".into() }),
    ];
    if crate::pyval::truthy(&g("line")) {
        css.push(format!("border:{}pt solid #{}", PN::from_json(&g("line")), if crate::pyval::truthy(&g("line_color")) { gstr("line_color") } else { "000000".into() }));
    }
    if crate::pyval::truthy(&g("fill")) {
        css.push(format!("background:#{}", gstr("fill")));
    }
    if crate::pyval::truthy(&g("rotation")) {
        css.push(format!("transform:rotate({}deg)", PN::from_json(&g("rotation"))));
    }
    let typ = gstr("type");
    if typ == "svg" {
        let svg = gstr("svg").replacen("<svg ", "<svg width=\"100%\" height=\"100%\" ", 1);
        return format!("<div class=\"shp pic\" style=\"{}\">{svg}</div>", css.join(";"));
    }
    if crate::pyval::truthy(&g("bold")) {
        css.push("font-weight:bold".into());
    }
    if typ == "rect" {
        let align = if s.get("align").is_some() { gstr("align") } else { "l".into() };
        css.push(format!("justify-content:{}", match align.as_str() {
            "c" => "center",
            "r" => "flex-end",
            _ => "flex-start",
        }));
        css.push(format!("align-items:{}", if gstr("anchor") == "m" { "center" } else { "flex-start" }));
        css.push(format!("text-align:{}", match align.as_str() {
            "c" => "center",
            "r" => "right",
            _ => "left",
        }));
    }
    let cls = match typ.as_str() {
        "oval" => "shp oval",
        "rect" => "shp rc",
        _ => "shp tb",
    };
    let t = esc(&gstr("text").replace("\r\n", "\n").replace('\r', "\n"));
    format!("<div class=\"{cls}\" style=\"{}\"><span>{t}</span></div>", css.join(";"))
}

fn page_area(ws: &Sheet) -> Option<Vec<i64>> {
    ws.page.get("print_area").and_then(|v| v.as_array()).filter(|a| !a.is_empty()).map(|a| a.iter().map(|x| x.as_i64().unwrap_or(0)).collect())
}

fn area(ws: &Sheet) -> (i64, i64, i64, i64) {
    if let Some(a) = page_area(ws) {
        return (a[0], a[1], a[2], a[3]);
    }
    let keys: Vec<(i64, i64)> = ws.values.keys().cloned().chain(ws.fmt.iter().filter(|(_, f)| !f.is_empty()).map(|(k, _)| *k)).collect();
    (1, 1, keys.iter().map(|k| k.0).max().unwrap_or(1), keys.iter().map(|k| k.1).max().unwrap_or(1))
}

fn used(ws: &Sheet, r1: i64, c1: i64, r2: i64, c2: i64) -> (i64, i64, i64, i64) {
    let mut u: Vec<(i64, i64)> = Vec::new();
    for r in r1..=r2 {
        for c in c1..=c2 {
            let has_v = ws.values.get(&(r, c)).map(|v| !v.is_blank()).unwrap_or(false);
            let has_f = ws.fmt.get(&(r, c)).map(|f| ["bd", "bg"].iter().any(|k| f.get(*k).map(crate::pyval::truthy).unwrap_or(false))).unwrap_or(false);
            if has_v || has_f {
                u.push((r, c));
            }
        }
    }
    for m in &ws.merges {
        let (mr1, mc1, mr2, mc2) = (m[0], m[1], m[2], m[3]);
        if u.iter().any(|(r, c)| mr1 <= *r && *r <= mr2 && mc1 <= *c && *c <= mc2) {
            u.push((mr2, mc2));
        }
    }
    if u.is_empty() {
        return (r1, c1, r2, c2);
    }
    (u.iter().map(|x| x.0).min().unwrap(), u.iter().map(|x| x.1).min().unwrap(), u.iter().map(|x| x.0).max().unwrap(), u.iter().map(|x| x.1).max().unwrap())
}

pub struct Setup {
    pub landscape: bool,
    pub margins_mm: Vec<f64>,
    pub paper: (f64, f64),
}

fn pb(ws: &Sheet, k: &str) -> bool {
    ws.page.get(k).map(crate::pyval::truthy).unwrap_or(false)
}

pub fn pages(ws: &Sheet) -> (Vec<String>, Setup) {
    let (mut r1, mut c1, mut r2, mut c2) = area(ws);
    let landscape = pb(ws, "landscape");
    let (paper_w, paper_h) = if landscape { (297.0, 210.0) } else { (210.0, 297.0) };
    let fill = pb(ws, "fill");
    if fill {
        (r1, c1, r2, c2) = used(ws, r1, c1, r2, c2);
    }
    let m: Vec<f64> = if fill {
        vec![SAFE_MARGIN_MM; 4]
    } else {
        let mi: Vec<f64> = ws.page.get("margins_in").and_then(|v| v.as_array()).filter(|a| !a.is_empty()).map(|a| a.iter().map(|x| x.as_f64().unwrap_or(0.0)).collect()).unwrap_or_else(|| vec![0.0; 6]);
        mi.iter().take(4).map(|x| (x * 25.4).max(SAFE_MARGIN_MM)).collect()
    };
    let avail_w = (paper_w - m[0] - m[1]) * PT_PER_MM;
    let avail_h = (paper_h - m[2] - m[3]) * PT_PER_MM;
    let x0 = PN::sum((1..c1).map(|c| col_pt(ws, c)).collect());
    let y0 = PN::sum((1..r1).map(|r| row_pt(ws, r)).collect());
    let mut width = PN::sum((c1..=c2).map(|c| col_pt(ws, c)).collect());
    let heights: Vec<f64> = (r1..=r2).map(|r| row_pt(ws, r)).collect();
    let hsum = PN::sum(heights.clone()).f();
    if page_area(ws).is_none() {
        for s in &ws.shapes {
            let cand = sp(s, "left").add(sp(s, "width")).sub(x0);
            if cand.f() > width.f() {
                width = cand;
            }
        }
    }
    let wf = width.f();
    let (k, groups): (f64, Vec<(i64, i64)>) = if fill {
        (if wf != 0.0 && hsum != 0.0 { (avail_w / wf).min(avail_h / hsum) } else { 1.0 }, vec![(r1, r2)])
    } else if pb(ws, "fit") {
        (if wf != 0.0 && hsum != 0.0 { 1.0f64.min(avail_w / wf).min(avail_h / hsum) } else { 1.0 }, vec![(r1, r2)])
    } else {
        let k = ws.page.get("zoom").and_then(|v| v.as_f64()).unwrap_or(100.0) / 100.0;
        let mut groups = Vec::new();
        let (mut start, mut acc) = (r1, 0.0);
        for (i, h) in heights.iter().enumerate() {
            let r = r1 + i as i64;
            if acc + h * k > avail_h + 0.01 && r > start {
                groups.push((start, r - 1));
                start = r;
                acc = 0.0;
            }
            acc += h * k;
        }
        groups.push((start, r2));
        (k, groups)
    };
    let mut col_groups = vec![(c1, c2)];
    if !fill && !pb(ws, "fit") && wf * k > avail_w + 0.01 {
        col_groups = Vec::new();
        let (mut start, mut acc) = (c1, 0.0);
        for c in c1..=c2 {
            let w = col_pt(ws, c);
            if acc + w * k > avail_w + 0.01 && c > start {
                col_groups.push((start, c - 1));
                start = c;
                acc = 0.0;
            }
            acc += w * k;
        }
        col_groups.push((start, c2));
    }
    let mut out = Vec::new();
    let multi = col_groups.len() > 1;
    for (h1, h2) in &col_groups {
        let gx = PN::sum((1..*h1).map(|c| col_pt(ws, c)).collect());
        let gw = if multi { PN::sum((*h1..=*h2).map(|c| col_pt(ws, c)).collect()) } else { width };
        for (g1, g2) in &groups {
            let gy = y0.add(PN::sum((r1..*g1).map(|r| row_pt(ws, r)).collect()));
            let gh = PN::sum((*g1..=*g2).map(|r| row_pt(ws, r)).collect());
            let body = cells_html(ws, *g1, *g2, *h1, *h2);
            let shapes: String = ws
                .shapes
                .iter()
                .filter(|s| {
                    let (t, h, l, w) = (sp(s, "top").f(), sp(s, "height").f(), sp(s, "left").f(), sp(s, "width").f());
                    t < gy.f() + gh.f() && t + h > gy.f() && l < gx.f() + gw.f() && l + w > gx.f()
                })
                .map(|s| shape_html(s, gx, gy))
                .collect();
            let ox = if pb(ws, "center_h") || fill { (avail_w - gw.f() * k) / 2.0 } else { 0.0 };
            let oy = if pb(ws, "center_v") || fill { (avail_h - gh.f() * k) / 2.0 } else { 0.0 };
            out.push(format!(
                "<div class=\"xp\" style=\"left:{:.2}pt;top:{:.2}pt;width:{gw}pt;height:{gh}pt;transform:scale({k:.4})\">{body}{shapes}</div>",
                ox.max(0.0),
                oy.max(0.0)
            ));
        }
    }
    (out, Setup { landscape, margins_mm: m, paper: (paper_w, paper_h) })
}

const CSS: &str = "
.xp{position:absolute;transform-origin:top left;overflow:visible}
table.xs{border-collapse:collapse;table-layout:fixed;color:#000}
table.xs td{padding:0 2px;overflow:hidden;line-height:1.15}
.shp{position:absolute;display:flex;box-sizing:border-box;line-height:1.2;white-space:pre-wrap}
.shp.oval{border-radius:50%;align-items:center;justify-content:center;text-align:center}
.shp.tb{align-items:flex-start;justify-content:flex-start;padding:3.6pt 7.2pt}
.shp.rc{padding:3.6pt 7.2pt}
.shp.pic svg{display:block}
.pg{position:relative;overflow:hidden;background:#fff;page-break-after:always}
.pg:last-child{page-break-after:auto}
body.embed{padding:0;background:#fff}
body.embed .printbar{display:none}
body.embed .pg{box-shadow:none;margin:0 0 6px;outline:1px solid #cbd2d9}
";

const FIT_JS: &str = "function fit(){var tds=document.querySelectorAll('table.xs td');for(var i=0;i<tds.length;i++){var td=tds[i];if(!td.textContent)continue;var tr=td.parentNode;var hpt=parseFloat(tr.style.height)||0;var hpx=hpt*96/72;var span=td.rowSpan>1;var fs=parseFloat(getComputedStyle(td).fontSize);var n=0;while(n<60&&fs>4&&(td.scrollWidth>td.clientWidth+1||(!span&&hpx&&td.offsetHeight>hpx+1))){fs-=0.5;td.style.fontSize=fs+'px';td.style.lineHeight='1.1';n++;}}}fit();if(document.fonts&&document.fonts.ready)document.fonts.ready.then(fit);";

pub fn render_page(ws: &Sheet, title: &str, embed: bool, zoom: f64, note: &str) -> String {
    let (bodies, setup) = pages(ws);
    let (pw, ph) = setup.paper;
    let (ml, mr, mt, mb) = (setup.margins_mm[0], setup.margins_mm[1], setup.margins_mm[2], setup.margins_mm[3]);
    let orient = if setup.landscape { "landscape" } else { "portrait" };
    let mut page_css = format!(
        "@page{{size:A4 {orient};margin:{} {} {} {}}}@media screen{{.pg{{width:{}mm;height:{}mm;margin:0 auto 12px;box-shadow:0 1px 4px rgba(0,0,0,.3)}}.pg>.in{{position:absolute;left:{}mm;top:{}mm;right:{}mm;bottom:{}mm}}}}@media print{{.pg{{width:{}mm;height:{}mm}}.pg>.in{{position:absolute;inset:0}}}}",
        format!("{}mm", fr(mt)),
        format!("{}mm", fr(mr)),
        format!("{}mm", fr(mb)),
        format!("{}mm", fr(ml)),
        fr(pw),
        fr(ph),
        fr(ml),
        fr(mt),
        fr(mr),
        fr(mb),
        fr(pw - ml - mr),
        fr(ph - mt - mb - 0.5)
    );
    if embed {
        page_css.push_str(&format!("body.embed .pg{{zoom:{}}}", fr(zoom)));
    }
    let html_pages: String = bodies.iter().map(|b| format!("<div class=\"pg\"><div class=\"in\">{b}</div></div>")).collect();
    let bar = print_bar(&format!("{}印刷ダイアログで用紙(A4・{})と倍率「100%(既定)」を確認してください。", if note.is_empty() { String::new() } else { esc(note) }, if setup.landscape { "横" } else { "縦" }));
    let script = format!("<script>(function(){{var p=document.getElementById('doPrint');if(p)p.addEventListener('click',function(){{window.print();}});var c=document.getElementById('doClose');if(c)c.addEventListener('click',function(){{{CLOSE_JS};}});{FIT_JS}}})();</script>");
    let cls = if embed { " class=\"embed\"" } else { "" };
    format!("<!doctype html><html lang=\"ja\"><head><meta charset=\"utf-8\"><title>{}</title><style>{BASE_CSS}{CSS}{page_css}</style></head><body{cls}>{bar}{html_pages}{script}</body></html>", esc(title))
}
