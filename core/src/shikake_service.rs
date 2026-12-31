//! 仕掛データの取り込み・保存・検索(Python 版 shikake_service.py と同じ)。

use crate::router::{ApiError, ApiResult, Ctx, Resp};
use crate::shikake::{self as sk, DbConfig, LoadErr, Loaded};
use crate::value::V;
use crate::vba;
use chrono::NaiveDate;
use serde_json::{json, Value};
use std::collections::BTreeMap;

fn kind_key(k: &str) -> &'static str {
    if k == "hiki" {
        "hiki_list"
    } else {
        "order_list"
    }
}

fn name(k: &str) -> &'static str {
    if k == "hiki" {
        "引当一覧"
    } else {
        "オーダー一覧"
    }
}

fn source_name(s: &str) -> String {
    match s {
        "text" => "オフライン(テキスト)".into(),
        "db" => "オンライン(仕掛台帳)".into(),
        "local_db" => "オフライン(テキストのフォルダの仕掛台帳 sqlite3)".into(),
        o => o.into(),
    }
}

fn sset(k: &str) -> String {
    crate::settings::get_str(k)
}

pub fn db_config() -> DbConfig {
    let mut files = BTreeMap::new();
    files.insert("引当".to_string(), sset("shikake_db_hiki"));
    files.insert("受注".to_string(), sset("shikake_db_order"));
    files.insert("ロット".to_string(), sset("shikake_db_lot"));
    let cols = crate::settings::get("shikake_db_columns");
    let table = sset("shikake_db_table");
    DbConfig {
        dirs: vec![sset("shikake_db_dir"), sset("shikake_db_dir2")],
        files,
        table: if table.is_empty() { "仕掛".into() } else { table },
        columns: if crate::pyval::truthy(&cols) { cols } else { serde_json::from_str(sk::DEFAULT_DB_COLUMNS).unwrap() },
        cache_dir: crate::pypath::join_all(&[&crate::config::data_dir().to_string_lossy(), "cache", "shikake"]),
    }
}

fn find_text(kind: &str, today: NaiveDate) -> (String, Option<NaiveDate>) {
    let pat = sset(if kind == "hiki" { "shikake_text_hiki" } else { "shikake_text_order" });
    sk::find_text_file(&sset("shikake_text_dir"), &pat, today)
}

fn text_file(kind: &str, today: NaiveDate) -> String {
    find_text(kind, today).0
}

fn from_text(kind: &str, today: NaiveDate) -> Result<Loaded, LoadErr> {
    let (path, day) = find_text(kind, today);
    if !std::path::Path::new(&path).is_file() {
        return Err(LoadErr::NotFound(path));
    }
    let mut l = sk::load_text(kind, &path, today)?;
    if let Some(d) = day {
        if d != today {
            l.notes.insert(0, format!("{}付のファイル({})を読みました(当日 {} のファイルはありません)。", d.format("%Y/%m/%d"), crate::pypath::basename(&path), today.format("%Y/%m/%d")));
        }
    }
    Ok(l)
}

fn local_db_config() -> DbConfig {
    let mut c = db_config();
    c.dirs = vec![sset("shikake_text_dir")];
    c
}

fn err_text(e: &LoadErr) -> String {
    match e {
        LoadErr::NotFound(p) | LoadErr::Os(p) => p.clone(),
        LoadErr::Vba(v) => v.message(),
    }
}

pub enum ReadErr {
    Shikake(String),
    Vba(crate::sheet::VbaRuntimeError),
}

pub fn read(kind: &str, today: NaiveDate) -> Result<Loaded, ReadErr> {
    let mode = sset("shikake_source");
    let mut errors: Vec<String> = Vec::new();
    if mode == "auto" || mode == "online" {
        match sk::load_db(&db_config(), kind, crate::clock::today()) {
            Ok(l) => return Ok(l),
            Err(LoadErr::Vba(v)) => return Err(ReadErr::Vba(v)),
            Err(e) => {
                errors.push(format!("オンライン(仕掛台帳)を読めません: {}", err_text(&e)));
                if mode == "online" {
                    return Err(ReadErr::Shikake(errors.last().unwrap().clone()));
                }
            }
        }
    }
    let cfg = local_db_config();
    let local = if sk::find_db(&cfg, if kind == "hiki" { "引当" } else { "受注" }).is_some() {
        match sk::load_db(&cfg, kind, today) {
            Ok(mut l) => {
                l.source = "local_db".into();
                Some(l)
            }
            Err(LoadErr::Vba(v)) => return Err(ReadErr::Vba(v)),
            Err(e) => {
                errors.push(format!("テキストのフォルダの仕掛台帳(sqlite3)を読めません: {}", err_text(&e)));
                None
            }
        }
    } else {
        None
    };
    if let Some(mut l) = local {
        if !errors.is_empty() {
            l.notes.insert(0, format!("{} → テキストのフォルダの仕掛台帳(sqlite3)を読みました", errors[0]));
        }
        return Ok(l);
    }
    match from_text(kind, today) {
        Ok(mut l) => {
            if !errors.is_empty() {
                l.notes.insert(0, format!("{} → テキストを読みました", errors[0]));
            }
            Ok(l)
        }
        Err(LoadErr::Vba(v)) => Err(ReadErr::Vba(v)),
        Err(e) => {
            errors.push(format!("オフラインのファイルがありません: {}", err_text(&e)));
            Err(ReadErr::Shikake(errors.join("\n")))
        }
    }
}

fn store(kind: &str, doc: &Value) -> Result<(), ApiError> {
    let text = crate::pyjson::dumps(doc);
    crate::db::write(|conn| {
        conn.execute(
            "INSERT INTO lot_documents(kind, lot_key, doc, version, updated_at) VALUES(?, 'current', ?, 1, ?) ON CONFLICT(kind, lot_key) DO UPDATE SET doc=excluded.doc, version=lot_documents.version+1, updated_at=excluded.updated_at",
            rusqlite::params![kind_key(kind), text, crate::db::now_text()],
        )
        .map(|_| ())
    })
    .map_err(crate::docs::db_err::<rusqlite::Error>)
}

fn rows_json(rows: &[Vec<V>]) -> Value {
    Value::Array(rows.iter().map(|r| Value::Array(r.iter().map(|v| v.to_json()).collect())).collect())
}

pub fn import_list(kind: &str) -> Result<Value, ApiError> {
    if kind != "hiki" && kind != "order" {
        return Err(ApiError::refused("できない操作です"));
    }
    let now = crate::clock::now();
    let iso = crate::value::iso_datetime(&now);
    match read(kind, now.date()) {
        Err(ReadErr::Vba(e)) => {
            let headers = if kind == "hiki" { sk::hiki_headers() } else { sk::order_headers() };
            let err = format!("{}(VBA と同じく、一覧は見出しだけになりました)", e.message());
            let doc = json!({"source": "text", "path": text_file(kind, now.date()), "file_time": "", "imported_at": iso,
                             "headers": headers, "rows": [], "notes": [], "error": err});
            store(kind, &doc)?;
            Err(ApiError::refused(format!("{}を作れませんでした: {err}", name(kind))))
        }
        Err(ReadErr::Shikake(m)) => Err(ApiError::refused(m)),
        Ok(l) => {
            let doc = json!({"source": l.source, "path": l.path, "file_time": l.file_time, "imported_at": iso,
                             "headers": l.headers, "rows": rows_json(&l.rows), "notes": l.notes, "error": ""});
            let t0 = std::time::Instant::now();
            store(kind, &doc)?;
            crate::logs::data_saved(&format!("DB {}({})", crate::config::db_path().display(), name(kind)), &l.rows.len().to_string(), t0.elapsed().as_secs_f64(), "仕掛データ");
            for n in &l.notes {
                if n.contains("読めません") {
                    crate::logs::warn("仕掛データ", &format!("取り込みの注意(続けました): {n}"));
                }
            }
            Ok(summary(kind, Some(&doc)))
        }
    }
}

pub fn load_list(kind: &str) -> Result<Option<Value>, ApiError> {
    Ok(crate::db::reading(|c| crate::docs::load(c, kind_key(kind), "current"))?.0)
}

fn rows_of(doc: &Value) -> Vec<Vec<V>> {
    doc["rows"].as_array().map(|a| a.iter().map(|r| r.as_array().map(|x| x.iter().map(V::from_json).collect()).unwrap_or_default()).collect()).unwrap_or_default()
}

pub fn summary(kind: &str, doc: Option<&Value>) -> Value {
    let Some(d) = doc else { return json!({"kind": kind, "name": name(kind), "loaded": false}) };
    let src = d["source"].as_str().unwrap_or("").to_string();
    json!({"kind": kind, "name": name(kind), "loaded": true, "source": src, "source_name": source_name(&src), "path": d["path"],
           "file_time": d["file_time"], "imported_at": d["imported_at"], "rows": d["rows"].as_array().map(|a| a.len()).unwrap_or(0),
           "notes": d.get("notes").cloned().unwrap_or(json!([])), "error": d.get("error").cloned().unwrap_or(json!(""))})
}

pub fn status() -> Result<Value, ApiError> {
    let today = crate::clock::today();
    let mut lists = Vec::new();
    for k in ["hiki", "order"] {
        lists.push(summary(k, load_list(k)?.as_ref()));
    }
    let dirs: Vec<String> = [sset("shikake_db_dir"), sset("shikake_db_dir2")].into_iter().filter(|d| !d.is_empty()).collect();
    Ok(json!({"mode": sset("shikake_source"), "lists": lists, "online": {"dirs": dirs},
              "offline": {"hiki": text_file("hiki", today), "order": text_file("order", today)}}))
}

fn ct(v: &V) -> String {
    vba::general_text(v)
}

fn size(t: &V, w: &V, l: &V) -> String {
    use crate::sheet::cstr;
    if t.is_blank() && w.is_blank() && l.is_blank() {
        return String::new();
    }
    format!("{}×{}×{}", vba::format_fixed(&V::s(cstr(t)), 1), vba::format_fixed(&V::s(cstr(w)), 0), vba::format_fixed(&V::s(cstr(l)), 0))
}

pub fn lot_rows(lots: &[String]) -> Result<Value, ApiError> {
    let hiki = load_list("hiki")?;
    let order = load_list("order")?;
    let mut out = json!({"hiki": summary("hiki", hiki.as_ref()), "order": summary("order", order.as_ref()), "rows": []});
    let Some(hiki) = hiki else { return Ok(out) };
    let mut vc_by: BTreeMap<String, (V, V)> = BTreeMap::new();
    if let Some(o) = &order {
        for r in rows_of(o) {
            vc_by.insert(ct(&r[0]), (r[8].clone(), r[9].clone()));
        }
    }
    let mut rows = Vec::new();
    for r in rows_of(&hiki) {
        let lot = ct(&r[2]);
        if lots.contains(&lot) {
            let ono = ct(&r[1]);
            let (a, b) = vc_by.get(&ono).cloned().unwrap_or((V::Empty, V::Empty));
            rows.push(json!({"lot": lot, "hiki_no": ct(&r[0]), "order_no": ono, "inspection_no": ct(&r[3]), "adjust_no": ct(&r[20]),
                             "customer": ct(&r[104]), "delivery": ct(&r[105]), "ship_to": ct(&r[106]), "vc": ct(&r[108]),
                             "size": size(&r[74], &r[75], &r[76]), "kind": ct(&r[18]), "amount": ct(&r[19]), "vc_a": ct(&a), "vc_b": ct(&b)}));
        }
    }
    out["rows"] = Value::Array(rows);
    Ok(out)
}

pub fn page(kind: &str, q: &str, offset: usize, limit: usize) -> Result<Value, ApiError> {
    let Some(doc) = load_list(kind)? else { return Ok(json!({"summary": summary(kind, None), "headers": [], "rows": [], "total": 0})) };
    let mut rows = rows_of(&doc);
    if !q.is_empty() {
        rows.retain(|r| r.iter().any(|v| ct(v).contains(q)));
    }
    let sel: Vec<Value> = rows.iter().skip(offset).take(limit).map(|r| json!(r.iter().map(ct).collect::<Vec<_>>())).collect();
    let headers: Vec<String> = doc["headers"].as_array().map(|a| a.iter().map(|h| h.as_str().unwrap_or("").replace("\r\n", "\n")).collect()).unwrap_or_default();
    Ok(json!({"summary": summary(kind, Some(&doc)), "headers": headers, "rows": sel, "total": rows.len(), "offset": offset}))
}

pub fn probe() -> Value {
    let today = crate::clock::today();
    let off: Vec<Value> = ["hiki", "order"].iter().map(|k| json!({"kind": k, "path": text_file(k, today), "ok": std::path::Path::new(&text_file(k, today)).is_file()})).collect();
    json!({"online": sk::probe_db(&db_config()), "offline": off})
}

pub fn dispatch(ctx: &Ctx) -> Option<ApiResult> {
    let r = match (ctx.req.method.as_str(), ctx.req.path.as_str()) {
        ("GET", "/api/shikake/status") => (|| {
            let mut st = status()?;
            st["report_lots"] = json!(crate::report::report_lots()?);
            Ok(Resp::json(200, &st))
        })(),
        ("POST", "/api/shikake/import") => (|| {
            let k = ctx.body_get("kind");
            let k = if k.is_null() { "both".to_string() } else { crate::pyval::py_str(&k) };
            let kinds: Vec<String> = if k == "both" { vec!["hiki".into(), "order".into()] } else { vec![k] };
            let (mut done, mut errors) = (Vec::new(), Vec::new());
            for k in &kinds {
                match import_list(k) {
                    Ok(v) => done.push(v),
                    Err(e) if e.status == 422 && e.code == "refused" => errors.push(e.message),
                    Err(e) => return Err(e),
                }
            }
            if !errors.is_empty() && done.is_empty() {
                return Err(ApiError::new(errors.join("\n"), 422, "not_loaded"));
            }
            Ok(Resp::json(200, &json!({"done": done, "errors": errors})))
        })(),
        ("GET", "/api/shikake/lot") => (|| {
            let mut lots: Vec<String> = ctx.arg("lots", "").split(',').filter(|x| !x.is_empty()).map(|s| s.to_string()).collect();
            if lots.is_empty() {
                lots = crate::report::report_lots()?;
            }
            let mut out = lot_rows(&lots)?;
            out["lots"] = json!(lots);
            Ok(Resp::json(200, &out))
        })(),
        ("GET", "/api/shikake/list") => (|| {
            let kind = ctx.arg("kind", "hiki");
            if kind != "hiki" && kind != "order" {
                return Err(ApiError::refused("一覧の種類が正しくありません"));
            }
            let bad = || ApiError::refused("表示する範囲が正しくありません");
            let off = vba::py_int(&ctx.arg("offset", "0")).ok_or_else(bad)?.max(0) as usize;
            let lim = vba::py_int(&ctx.arg("limit", "200")).ok_or_else(bad)?.clamp(1, 500) as usize;
            Ok(Resp::json(200, &page(&kind, ctx.arg("q", "").trim(), off, lim)?))
        })(),
        ("GET", "/api/shikake/probe") => Ok(Resp::json(200, &probe())),
        _ => return None,
    };
    Some(r)
}
