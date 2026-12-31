//! 帳票(AIM実績)の保存・手続きの呼び分け・画面用データ・印刷・Excel(Python 版 report_service.py・report_view.py と同じ)。

use crate::report_ops::{self as ro, Options};
use crate::router::{ApiError, ApiResult, Ctx, Resp};
use crate::sheet::{cstr, Asker, Fmt, Sheet, Stop};
use crate::value::V;
use crate::vba;
use chrono::NaiveDateTime;
use serde_json::{json, Map, Value};

pub const KIND: &str = "report";
pub const KEY: &str = "current";
const MAX_COL: i64 = 61;

pub fn current() -> Result<(Option<Value>, i64), ApiError> {
    Ok(crate::db::reading(|c| crate::docs::load(c, KIND, KEY))?)
}

fn options(d: &Value) -> Result<Options, ApiError> {
    Options::from_dict(d, crate::settings::get_list("high_precision_codes")).map_err(ApiError::refused)
}

fn parse_started(s: &Value) -> Result<NaiveDateTime, ApiError> {
    if !crate::pyval::truthy(s) {
        return Ok(crate::clock::now());
    }
    let t = crate::pyval::py_str(s);
    crate::value::parse_iso_datetime(&t).ok_or_else(|| ApiError::refused("開始時刻が正しくありません"))
}

fn iso(d: &NaiveDateTime) -> String {
    crate::value::iso_datetime(d)
}

pub fn lot_input(e: &crate::nas::LotEntry, data_dir: &str) -> Result<(ro::LotInput, Vec<String>), ApiError> {
    let folder = crate::pypath::join(data_dir, &e.folder);
    let ita = crate::pypath::join(&folder, "ITAINFO.csv");
    if !std::path::Path::new(&ita).is_file() {
        return Err(ApiError::refused("ITAINFO.csv がないため帳票出力できません(VBA でも何もしません)。"));
    }
    let mut notes = Vec::new();
    let lp = crate::pypath::join(&folder, "LOTINFO.csv");
    let cells: Vec<V> = if std::path::Path::new(&lp).is_file() {
        let li = crate::nas::read_lotinfo(&lp).map_err(|x| ApiError::refused(x.to_string()))?;
        (1..26).map(|a| li.cell(a)).collect()
    } else {
        notes.push("LOTINFO.csv がないため、材質・用途などは空欄です。".to_string());
        vec![V::Empty; 25]
    };
    let it = crate::nas::read_itainfo_cells(&ita).map_err(|x| ApiError::refused(x.to_string()))?;
    Ok((ro::LotInput { itainfo: it, lotinfo: cells, label: e.label.clone() }, notes))
}

fn form_of(doc: &mut Value) -> &mut Value {
    if doc.get("form").is_none() {
        doc["form"] = ro::new_form();
    }
    &mut doc["form"]
}

fn store(doc: &Value, version: i64) -> Result<i64, ApiError> {
    crate::db::write(|conn| crate::docs::store(conn, KIND, KEY, doc, version, "ほかの画面で帳票が変わりました。読み直してからやり直してください。"))
        .map_err(crate::docs::db_err::<ApiError>)
}

fn finish(doc: &mut Value, ws: &Sheet, version: i64, ask: &Asker, label: &str, runtime: Option<crate::sheet::VbaRuntimeError>) -> Result<Value, ApiError> {
    doc["sheet"] = ws.to_doc();
    doc["updated_at"] = json!(crate::db::now_text());
    let nv = store(doc, version)?;
    let mut out = json!({"version": nv, "notices": ask.notices, "done": label});
    if let Some(e) = runtime {
        out["runtime_error"] = json!(format!("{}。VBA と同じく、ここで処理が止まりました(ここまでの書き換えは残っています)。", e.message()));
    }
    Ok(out)
}

pub fn build(e: &crate::nas::LotEntry, data_dir: &str, version: i64, answers: Vec<Value>, started: &Value, opts: &Value) -> Result<Value, ApiError> {
    let now = parse_started(started)?;
    let opts = options(opts)?;
    let (li, notes) = lot_input(e, data_dir)?;
    let mut ask = Asker::new(answers);
    let res = match ro::build_report(&li, &opts, now, &mut ask) {
        Ok(r) => r,
        Err(Stop::Need(q)) => return Ok(json!({"prompt": q.to_dict(), "started": iso(&now)})),
        Err(Stop::Vba(v)) => return Err(ApiError::refused(format!("{}。帳票は作られませんでした。", v.message()))),
        Err(Stop::Api(a)) => return Err(a),
    };
    let mut doc = json!({
        "lot": {"folder": e.folder, "folder_raw": e.folder_raw, "lot": e.lot, "label": e.label},
        "options": opts.to_dict(), "created_at": iso(&now), "form": res.form, "show_packing": res.show_packing,
    });
    let mut n = notes;
    n.extend(ask.notices.drain(..));
    ask.notices = n;
    finish(&mut doc, &res.sheet, version, &ask, "帳票出力", None)
}

fn op_label(op: &str) -> Option<&'static str> {
    Some(match op {
        "recount" => "再カウント",
        "form_dblclick" => "再カウント(梱包フォーム)",
        "uf_update" => "更新",
        "pack" => "梱包確定",
        "border_reset" => "枠線リセット",
        "tolerance" => "公差外塗りつぶし",
        "packing_sort" => "梱包並び替え",
        "mid" => "高精度外れ",
        "stack" => "全数を上位判定へ積み上げ",
        "ng" => "NG公差外チェック",
        "high" => "高精度公差チェック",
        "spin" => "梱包枚数",
        "form" => "色設定",
        "edit" => "セルの書き換え",
        _ => return None,
    })
}

fn do_op(op: &str, ws: &mut Sheet, doc: &mut Value, opts: &Options, now: NaiveDateTime, ask: &mut Asker, p: &Value) -> Result<(), Stop> {
    match op {
        "recount" => {
            let last = ws.end_down(1, 1);
            ro::clear_below(ws, last + 1);
            ro::recount(ws, opts, now, ask)?;
            ro::form_counts(ws, form_of(doc), last);
        }
        "form_dblclick" => {
            let last = ws.end_down(1, 1);
            let s = ws.end_up(1) + 1;
            ro::clear_below(ws, s);
            ro::recount(ws, opts, now, ask)?;
            ro::form_counts(ws, form_of(doc), last);
        }
        "uf_update" => {
            let s = ws.end_up(1) + 1;
            ro::clear_below(ws, s);
            let r = ro::recount(ws, opts, now, ask);
            doc["form"] = ro::form_initialize(ws, None);
            r?;
        }
        "pack" => {
            let f = form_of(doc).clone();
            ro::pack_confirm(ws, &f, ask)?;
        }
        "border_reset" => ro::border_reset(ws),
        "tolerance" => {
            let f = form_of(doc).clone();
            ro::tolerance_fill(ws, &f)?;
        }
        "packing_sort" => {
            ro::packing_sort(ws, ask)?;
        }
        "mid" => {
            let f = form_of(doc).clone();
            ro::mid_precision(ws, &f, ask)?;
        }
        "stack" => ro::stack_up(ws),
        "ng" => {
            let f = form_of(doc).clone();
            ro::ng_check(ws, &f, ask)?;
        }
        "high" => ro::high_tolerance_check(ws)?,
        "spin" => {
            let group = p.get("group").map(|v| if v.is_string() { v.as_str().unwrap().to_string() } else { crate::pyval::py_str(v) }).unwrap_or_default();
            let k = match p.get("k") {
                None => 0,
                Some(v) => crate::pyval::py_int(v).ok_or_else(|| Stop::Vba(crate::sheet::VbaRuntimeError::new(13, format!("型が一致しません(invalid literal for int() with base 10: {})", crate::pyval::py_repr(v)))))?,
            };
            if !(group == "H" || group == "M") || !(1..=5).contains(&k) {
                return Err(Stop::Api(ApiError::refused("梱包の指定が正しくありません")));
            }
            let up = p.get("up").map(crate::pyval::truthy).unwrap_or(false);
            ro::spin(form_of(doc), &group, k as usize, up)?;
        }
        "form" => {
            let f = form_of(doc);
            for k in ["cb1", "cb2", "cb3", "giji"] {
                if let Some(v) = p.get(k) {
                    f[k] = json!(crate::pyval::truthy(v));
                }
            }
            if let Some(rgbv) = p.get("rgb") {
                let mut vals = Vec::new();
                for v in rgbv.as_array().cloned().unwrap_or_default().iter().take(3) {
                    let s = crate::pyval::py_str(v).trim().to_string();
                    let ok = !s.is_empty() && vba::is_numeric_str(&s) && vba::to_double(&V::s(s.clone())).map(|x| (0.0..=255.0).contains(&x)).unwrap_or(false);
                    vals.push(if ok { s } else { "0".into() });
                }
                f["rgb"] = json!(vals);
            }
        }
        "edit" => {
            let cells = p.get("cells").cloned().unwrap_or(Value::Null);
            let cells = match cells {
                Value::Object(m) if m.len() <= 200 => m,
                v if !crate::pyval::truthy(&v) => Map::new(),
                _ => return Err(Stop::Api(ApiError::refused("書き換えの指定が正しくありません"))),
            };
            for (r, value) in cells {
                let (rr, cc) = crate::xlsx::split_ref(&r).ok_or_else(|| Stop::Api(ApiError::refused(format!("番地が正しくありません: {r}"))))?;
                if !((1..=500).contains(&rr) && (1..=61).contains(&cc)) {
                    return Err(Stop::Api(ApiError::refused(format!("書き換えられない番地です: {r}"))));
                }
                ws.set(rr, cc, V::s(if value.is_null() { String::new() } else { crate::pyval::py_str(&value) }));
            }
        }
        _ => {}
    }
    Ok(())
}

pub fn run(op: &str, version: i64, answers: Vec<Value>, started: &Value, opts: &Value, params: &Value) -> Result<Value, ApiError> {
    let label = op_label(op).ok_or_else(|| ApiError::refused("できない操作です"))?;
    let (doc, cur) = current()?;
    let Some(mut doc) = doc else { return Err(ApiError::refused("帳票を出力して下さい")) };
    if cur != version {
        return Err(ApiError::new("ほかの画面で帳票が変わりました。読み直してからやり直してください。", 409, "conflict"));
    }
    let now = parse_started(started)?;
    let opts = options(opts)?;
    let mut ws = Sheet::from_doc(&doc["sheet"]);
    let mut ask = Asker::new(answers);
    let mut runtime = None;
    match do_op(op, &mut ws, &mut doc, &opts, now, &mut ask, params) {
        Ok(()) => {}
        Err(Stop::Need(q)) => return Ok(json!({"prompt": q.to_dict(), "started": iso(&now)})),
        Err(Stop::Vba(v)) => runtime = Some(v),
        Err(Stop::Api(a)) => return Err(a),
    }
    finish(&mut doc, &ws, version, &ask, label, runtime)
}

// ---------------------------------------------------------------------------
// 画面用
// ---------------------------------------------------------------------------

fn edit_text(v: &V) -> String {
    use chrono::Timelike;
    use chrono::Datelike;
    match v {
        V::Dt(d) => {
            if d.hour() == 0 && d.minute() == 0 && d.second() == 0 {
                format!("{}/{}/{}", d.year(), d.month(), d.day())
            } else {
                format!("{}/{}/{} {}:{:02}:{:02}", d.year(), d.month(), d.day(), d.hour(), d.minute(), d.second())
            }
        }
        V::Time(t) => format!("{}:{:02}:{:02}", t.hour(), t.minute(), t.second()),
        o => vba::general_text(o),
    }
}

fn compact(st: &Fmt) -> Fmt {
    let mut out = Fmt::new();
    for (k, v) in st {
        if ["fc", "bg", "u", "b", "sz", "al", "dg"].contains(&k.as_str()) && crate::pyval::truthy(v) {
            out.insert(k.clone(), v.clone());
        }
    }
    if let Some(Value::Array(bd)) = st.get("bd") {
        if bd.iter().any(crate::pyval::truthy) {
            out.insert("bd".into(), Value::Array(bd.clone()));
        }
    }
    out
}

pub fn to_view(doc: &Value, version: i64) -> Value {
    let ws = Sheet::from_doc(&doc["sheet"]);
    let last = ws.end_up(1);
    let max_row = ws.used_rows().max(last + 21);
    let mut keys: std::collections::BTreeSet<(i64, i64)> = ws.values.keys().cloned().collect();
    keys.extend(ws.fmt.iter().filter(|(_, f)| !f.is_empty()).map(|(k, _)| *k));
    let mut cells = Vec::new();
    for (r, c) in keys {
        if c > MAX_COL {
            continue;
        }
        let st = compact(&ws.effective(r, c));
        let mut item = json!({"r": r, "c": c});
        if let Some(v) = ws.values.get(&(r, c)) {
            item["t"] = json!(vba::general_text(v));
            item["e"] = json!(edit_text(v));
            if v.is_number() {
                item["n"] = json!(1);
            }
        }
        if !st.is_empty() {
            item["s"] = Value::Object(st);
        }
        cells.push(item);
    }
    let col_styles: Map<String, Value> = ws.col_fmt.iter().filter(|(_, f)| !compact(f).is_empty()).map(|(c, f)| (c.to_string(), Value::Object(compact(f)))).collect();
    let g = |k: &str| doc.get(k).cloned().unwrap_or(Value::Null);
    json!({
        "version": version, "lot": g("lot"), "options": g("options"), "created_at": g("created_at"), "updated_at": g("updated_at"),
        "form": g("form"), "show_packing": doc.get("show_packing").cloned().unwrap_or(json!(false)),
        "sheet": {"last": last, "max_row": max_row, "max_col": MAX_COL, "cells": cells, "col_styles": col_styles,
                  "base": ws.base, "hidden_cols": ws.hidden_cols.iter().collect::<Vec<_>>(), "page": ws.page},
    })
}

// ---------------------------------------------------------------------------
// 印刷・Excel
// ---------------------------------------------------------------------------

fn cell_css(st: &Fmt) -> String {
    let t = |k: &str| st.get(k).map(crate::pyval::truthy).unwrap_or(false);
    let s = |k: &str| st.get(k).map(crate::pyval::py_str).unwrap_or_default();
    let mut parts = Vec::new();
    if t("fc") {
        parts.push(format!("color:#{}", s("fc")));
    }
    if t("bg") {
        parts.push(format!("background:#{}", s("bg")));
    }
    if t("u") {
        parts.push("text-decoration:underline;text-decoration-thickness:1.5px;text-underline-offset:2px;text-decoration-skip-ink:none".into());
    }
    if t("b") {
        parts.push("font-weight:bold".into());
    }
    if t("sz") {
        parts.push(format!("font-size:{}pt", s("sz")));
    }
    if st.get("al").and_then(|v| v.as_str()) == Some("c") {
        parts.push("text-align:center".into());
    }
    parts.extend(crate::printing::border_css(st.get("bd")));
    if t("dg") {
        parts.push("background-image:linear-gradient(to top right,transparent calc(50% - .6px),#000 50%,transparent calc(50% + .6px))".into());
    }
    parts.join(";")
}

fn sheet_table(ws: &Sheet, r1: i64, r2: i64, c1: i64, c2: i64) -> String {
    let cols: Vec<i64> = (c1..=c2).filter(|c| !ws.hidden_cols.contains(c)).collect();
    let mut rows = String::new();
    for r in r1..=r2 {
        let mut tds = String::new();
        for c in &cols {
            let v = ws.get(r, *c);
            let st = ws.effective(r, *c);
            let cls = if v.is_number() { "n" } else { "" };
            let text = crate::printing::esc(&vba::general_text(&v)).replace('\n', "<br>");
            tds.push_str(&format!("<td class=\"{cls}\" style=\"{}\">{text}</td>", cell_css(&st)));
        }
        rows.push_str(&format!("<tr class=\"{}\">{tds}</tr>", if r == 1 { "h" } else { "" }));
    }
    format!("<table class=\"rp\">{rows}</table>")
}

const CSS: &str = "
*{-webkit-print-color-adjust:exact;print-color-adjust:exact}
table.rp{border-collapse:collapse;font-family:\"Meiryo UI\",\"Meiryo\",sans-serif;font-size:12pt}
table.rp td{padding:0 4px 4px;height:26px;line-height:1.15;white-space:nowrap;vertical-align:middle}
table.rp td.n{text-align:right}
table.rp tr.h td{height:30px;text-align:center;white-space:pre-line;font-size:11pt}
";

fn area_of(ws: &Sheet, default: Vec<i64>) -> Vec<i64> {
    ws.page.get("print_area").and_then(|v| v.as_array()).filter(|a| !a.is_empty()).map(|a| a.iter().map(|x| x.as_i64().unwrap_or(0)).collect()).unwrap_or(default)
}

pub fn print_page(doc: &Value) -> String {
    let ws = Sheet::from_doc(&doc["sheet"]);
    let a = area_of(&ws, vec![1, 1, ws.end_up(1) + 5, 29]);
    let lot = doc.get("lot").and_then(|l| l.get("label")).map(crate::pyval::py_str).unwrap_or_default();
    let hs = |k: &str, d: &str| ws.page.get(k).map(crate::pyval::py_str).unwrap_or_else(|| d.to_string());
    let setup = crate::printing::PageSetup { header_left: hs("header_left", "AIM実績"), header_right: hs("header_right", "&D  印刷"), ..Default::default() };
    let mut rep = crate::printing::Report::new(&format!("帳票 AIM実績 {lot}"), setup, CSS);
    rep.add_sheet(sheet_table(&ws, a[0], a[2], a[1], a[3]));
    crate::printing::render(&rep, "")
}

pub fn to_workbook(doc: &Value) -> crate::xlsx::Workbook {
    let ws = Sheet::from_doc(&doc["sheet"]);
    let tpl = crate::templates::template("帳票(書式)", true);
    let mut paper = crate::xlsx_sheet::overlay(&tpl, &ws);
    let last = ws.values.keys().map(|k| k.0).max().unwrap_or(2);
    let body_h = tpl.row_height(2).unwrap_or(tpl.default_row_height);
    for r in 2..=last {
        if paper.row_height(r).is_none() {
            paper.row_heights.push((r, body_h));
        }
    }
    let mut wb = crate::xlsx::Workbook::default();
    let sh = wb.add_sheet("帳票");
    crate::xlsx_sheet::write(sh, &paper, None, MAX_COL, "HGPｺﾞｼｯｸM");
    let tpa = area_of(&tpl, vec![1, 1, 1, 1]);
    let a = area_of(&ws, vec![1, 1, last, tpa[3]]);
    crate::xlsx_sheet::apply_page(sh, &tpl.page, Some(&a));
    sh.header_left = ws.page.get("header_left").map(crate::pyval::py_str).unwrap_or_default();
    sh.header_right = ws.page.get("header_right").map(crate::pyval::py_str).unwrap_or_default();
    wb
}

// ---------------------------------------------------------------------------
// API
// ---------------------------------------------------------------------------

fn ver(ctx: &Ctx) -> i64 {
    let v = ctx.body_get("version");
    if crate::pyval::truthy(&v) {
        crate::pyval::py_int(&v).unwrap_or(0)
    } else {
        0
    }
}

fn list(v: Value) -> Vec<Value> {
    v.as_array().cloned().unwrap_or_default()
}

fn reply(mut out: Value) -> Result<Value, ApiError> {
    if out.get("prompt").is_none() {
        let (doc, v) = current()?;
        out["state"] = doc.map(|d| to_view(&d, v)).unwrap_or(Value::Null);
    }
    Ok(out)
}

fn report_doc() -> Result<Value, ApiError> {
    current()?.0.ok_or_else(|| ApiError::new("帳票を出力して下さい", 422, "no_report"))
}

pub fn report_lots() -> Result<Vec<String>, ApiError> {
    let (doc, _) = current()?;
    let Some(doc) = doc else { return Ok(Vec::new()) };
    let ws = Sheet::from_doc(&doc["sheet"]);
    let mut lots: Vec<String> = Vec::new();
    for r in 2..=ws.end_up(1) {
        let v = cstr(&ws.get(r, 4));
        if !v.is_empty() && !lots.contains(&v) {
            lots.push(v);
        }
    }
    Ok(lots)
}

pub fn dispatch(ctx: &Ctx) -> Option<ApiResult> {
    let r = match (ctx.req.method.as_str(), ctx.req.path.as_str()) {
        ("GET", "/api/report") => (|| {
            let (doc, v) = current()?;
            Ok(Resp::json(200, &json!({"state": doc.map(|d| to_view(&d, v)).unwrap_or(Value::Null), "version": v})))
        })(),
        ("POST", "/api/report/build") => (|| {
            let (f, l, _p, t) = ctx.lot_args();
            let e = crate::lot::resolve(&f, &l, t)?;
            let out = build(&e, &crate::lot::data_dir()?, ver(ctx), list(ctx.body_get("answers")), &ctx.body_get("started"), &ctx.body_get("options"))?;
            Ok(Resp::json(200, &reply(out)?))
        })(),
        ("POST", "/api/report/op") => (|| {
            let op = ctx.body_get("op");
            let op = if op.is_null() { String::new() } else { crate::pyval::py_str(&op) };
            let params = ctx.body_get("params");
            let params = if crate::pyval::truthy(&params) { params } else { json!({}) };
            let out = run(&op, ver(ctx), list(ctx.body_get("answers")), &ctx.body_get("started"), &ctx.body_get("options"), &params)?;
            Ok(Resp::json(200, &reply(out)?))
        })(),
        ("GET", "/report/aim") => report_doc().map(|d| crate::api_reports::html(print_page(&d))),
        ("POST", "/api/excel/report") => (|| {
            let doc = report_doc()?;
            let lot: String = doc.get("lot").and_then(|l| l.get("lot")).and_then(|v| v.as_str()).unwrap_or("").chars().take(8).collect::<String>().trim().to_string();
            let path = crate::api_reports::excel_path("帳票", &format!("{}_{lot}", crate::clock::now().format("%Y%m%d_%H%M")))?;
            crate::api_reports::save_wb(&to_workbook(&doc), &path)
        })(),
        _ => return None,
    };
    Some(r)
}
