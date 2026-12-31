//! 校正記録の業務処理と API(Python 版 calib_service.py・api_calib.py・reports.py の校正記録と同じ)。

use crate::calibration::{self as cal, CalibSheet};
use crate::db::DbErr;
use crate::lot::{self, need_reach, resolve};
use crate::router::{ApiError, ApiResult, Ctx, Resp};
use crate::value::V;
use rusqlite::Connection;
use serde_json::{json, Map, Value};
use std::path::Path;

pub fn dispatch(ctx: &Ctx) -> Option<ApiResult> {
    let r = match (ctx.req.method.as_str(), ctx.req.path.as_str()) {
        ("GET", "/api/calib") => state().map(|v| Resp::json(200, &v)),
        ("POST", "/api/calib/load") => load(ctx),
        ("POST", "/api/calib/save") => save(ctx),
        ("POST", "/api/calib/judge") => with_sheet(version(ctx), |s| {
            cal::judge(s).map_err(ApiError::refused)?;
            cal::judge_1x2(s);
            Ok(())
        }),
        ("POST", "/api/calib/clear") => with_sheet(version(ctx), |s| {
            cal::clear(s);
            Ok(())
        }),
        ("POST", "/api/calib/settings") => settings(ctx),
        ("POST", "/api/calib/blank") => blank(ctx),
        ("POST", "/api/calib/baselines") => set_baselines(ctx),
        ("POST", "/api/calib/edit") => edit(ctx),
        ("GET", "/report/calibration") => report(),
        ("POST", "/api/excel/calibration") => excel(),
        ("POST", "/api/import/workbook") => import_route(ctx),
        _ => return None,
    };
    Some(r)
}

fn version(ctx: &Ctx) -> Result<i64, ApiError> {
    let v = ctx.body_get("version");
    if v.is_null() {
        return Ok(0);
    }
    crate::pyval::py_int(&v).ok_or_else(|| ApiError::new(format!("処理中にエラーが起きました。invalid literal for int() with base 10: {}", crate::pyval::py_repr(&v)), 500, "unexpected"))
}

fn conflict() -> ApiError {
    ApiError::new("ほかの画面で校正記録が変わりました。読み直してからやり直してください。", 409, "conflict")
}

fn write<T>(f: impl Fn(&Connection) -> Result<T, ApiError>) -> Result<T, ApiError> {
    crate::db::write(f).map_err(|e| match e {
        DbErr::App(a) => a,
        DbErr::Db(s) => ApiError::refused(s),
    })
}

/// 版を確かめてシートを変え、保存する
fn with_sheet(ver: Result<i64, ApiError>, f: impl Fn(&mut CalibSheet) -> Result<(), ApiError>) -> ApiResult {
    let ver = ver?;
    write(|conn| {
        let (mut s, cur) = cal::load_sheet(conn)?;
        if cur != ver {
            return Err(conflict());
        }
        f(&mut s)?;
        cal::store_sheet(conn, &s, cur)?;
        Ok(())
    })?;
    state().map(|v| Resp::json(200, &v))
}

pub fn rebase_day(s: &CalibSheet, kousei: &Value, today: chrono::NaiveDate) -> i64 {
    let last = s.last_row(3);
    let at = kousei.get("at").map(crate::pyval::py_str).unwrap_or_default();
    let loaded_today = at.chars().take(10).collect::<String>() == today.format("%Y-%m-%d").to_string();
    let row_ok = kousei.get("row").and_then(|v| v.as_i64()) == Some(last);
    let day = if loaded_today && row_ok && last >= cal::FIRST_ROW { last - 8 } else { last - 7 };
    day.clamp(1, 31)
}

fn settings_info(s: &CalibSheet, kousei: &Value, today: chrono::NaiveDate) -> Value {
    let touch: Vec<Value> = cal::TOUCH_ITEMS.iter().map(|(n, l)| json!({"name": n, "label": l, "human": cal::human_ref(n), "true12": cal::true12_ref(n), "tol": cal::tol(n)})).collect();
    let rs: Map<String, Value> = cal::row_baselines(s).into_iter().map(|(r, i)| (r.to_string(), json!(i))).collect();
    json!({
        "touch": touch,
        "laser": cal::LASER_REFS.iter().map(|(k, r)| json!({"name": k, "ref": r})).collect::<Vec<_>>(),
        "laser_tol": cal::LASER_TOL_REFS.iter().map(|(k, r)| json!({"name": k, "ref": r})).collect::<Vec<_>>(),
        "memo": {"laser": cal::MEMO_LASER, "touch": cal::MEMO_TOUCH},
        "missing": cal::missing_settings(s),
        "baselines": cal::baselines(s),
        "row_sets": rs,
        "next_day": rebase_day(s, kousei, today),
    })
}

pub fn state() -> Result<Value, ApiError> {
    let (s, ver) = crate::db::reading(cal::load_sheet)?;
    let loaded = lot::data_sheet_info()?;
    let st = settings_info(&s, &loaded["kousei"], crate::clock::today());
    Ok(json!({"sheet": s.to_doc(), "version": ver, "loaded": loaded, "settings": st}))
}

fn merge(a: Value, b: Value) -> Value {
    let mut m = a.as_object().cloned().unwrap_or_default();
    for (k, v) in b.as_object().cloned().unwrap_or_default() {
        m.insert(k, v);
    }
    Value::Object(m)
}

fn mtime(p: &Path) -> f64 {
    std::fs::metadata(p).and_then(|m| m.modified()).ok().and_then(|t| t.duration_since(std::time::UNIX_EPOCH).ok()).map(|d| d.as_secs_f64()).unwrap_or(0.0)
}

/// os.listdir と同じ並び(ディレクトリの中の並び)で名前を返す
fn listdir(dir: &str) -> Vec<String> {
    std::fs::read_dir(dir).map(|rd| rd.flatten().map(|e| e.file_name().to_string_lossy().to_string()).collect()).unwrap_or_default()
}

fn latest_kousei_folder(base: &str, today: chrono::NaiveDate) -> Result<String, ApiError> {
    let msg = || ApiError::refused("操作盤で校正を行い、データ出力後にLoadしてください。");
    if !Path::new(base).is_dir() {
        return Err(msg());
    }
    let (mut best, mut best_t) = (String::new(), -1.0);
    for name in listdir(base) {
        let p = crate::pypath::join(base, &name);
        if Path::new(&p).is_dir() {
            let t = mtime(Path::new(&p));
            if t > best_t {
                best = name;
                best_t = t;
            }
        }
    }
    if best.chars().take(8).collect::<String>() != today.format("%Y%m%d").to_string() {
        return Err(msg());
    }
    Ok(best)
}

fn latest_file(folder: &str) -> String {
    let (mut best, mut best_t) = (String::new(), -1.0);
    for name in listdir(folder) {
        let p = crate::pypath::join(folder, &name);
        if Path::new(&p).is_file() {
            let t = mtime(Path::new(&p));
            if t > best_t {
                best = p;
                best_t = t;
            }
        }
    }
    best
}

fn file_in_use(path: &str) -> bool {
    std::fs::OpenOptions::new().append(true).open(path).is_err()
}

fn read_kousei_cells(path: &str, folder_name: &str) -> Result<Value, ApiError> {
    let ext = crate::pypath::splitext(path).1.to_lowercase();
    let mut out = Map::new();
    if ext == ".xlsx" || ext == ".xlsm" {
        let want = format!("{folder_name}_KOUSEI");
        let names = crate::xlsx_read::sheet_names(path).map_err(|e| ApiError::new(format!("処理中にエラーが起きました。{e}"), 500, "unexpected"))?;
        if !names.contains(&want) {
            return Err(ApiError::refused(format!("校正ファイルにシート「{want}」がありません: {path}")));
        }
        let vals = crate::xlsx_read::read_sheet(path, &want).map_err(|e| ApiError::new(format!("処理中にエラーが起きました。{e}"), 500, "unexpected"))?;
        for r in cal::KOUSEI_REFS {
            let k = crate::xlsx::split_ref(r).unwrap();
            out.insert(r.into(), vals.get(&k).map(|v| v.to_json()).unwrap_or(Value::Null));
        }
        return Ok(Value::Object(out));
    }
    let rows = crate::nas::csv_rows_as_cells(path).map_err(|e| ApiError::refused(e.to_string()))?;
    for r in cal::KOUSEI_REFS {
        let (rr, cc) = crate::xlsx::split_ref(r).unwrap();
        let v = rows.get(rr as usize - 1).and_then(|row| row.get(cc as usize - 1)).cloned().unwrap_or(V::Empty);
        out.insert(r.into(), v.to_json());
    }
    Ok(Value::Object(out))
}

fn load(ctx: &Ctx) -> ApiResult {
    let (folder, lot_, plate, test) = ctx.lot_args();
    let today = crate::clock::today();
    if !test {
        return Err(ApiError::refused("テスト材測定後にLoadしてください。"));
    }
    let e = resolve(&folder, &lot_, test)?;
    let st = crate::nas::plate_state(&lot::data_dir()?, &e, &plate);
    if !st.has_jyouban {
        return Err(ApiError::refused("テスト材測定後にLoadしてください。"));
    }
    let j = lot::read_jyouban(&e, &plate)?;
    let data_cells = crate::analysis::data_cells_from_jyouban(&j);
    lot::store_data_sheet(data_cells.clone(), "校正値Load", &format!("{} {plate}", e.label))?;
    let base = need_reach(&crate::settings::get_str("kousei_dir"), "校正データのフォルダ(KOUSEI)")?;
    let kfolder = latest_kousei_folder(&base, today)?;
    let kfile = latest_file(&crate::pypath::join(&base, &kfolder));
    if kfile.is_empty() {
        return Err(ApiError::refused("校正ファイルがありません"));
    }
    if file_in_use(&kfile) {
        return Err(ApiError::refused("ファイルが開いています"));
    }
    let cells = read_kousei_cells(&kfile, &kfolder)?;
    let at = crate::db::now_text();
    let row = write(|conn| {
        let (mut s, cur) = cal::load_sheet(conn)?;
        let row = cal::transfer(&mut s, &data_cells, &cells);
        let obj = json!({"cells": cells, "file": kfile, "folder": kfolder, "at": at, "row": row});
        crate::docs::set_meta_json(conn, lot::META_KOUSEI, &obj)?;
        if row.is_some() {
            cal::store_sheet(conn, &s, cur)?;
        }
        Ok(row)
    })?;
    let out = json!({"message": "出力OK", "file": kfile, "row": row});
    Ok(Resp::json(200, &merge(out, state()?)))
}

fn save(ctx: &Ctx) -> ApiResult {
    let ver = version(ctx)?;
    let today = crate::clock::today();
    let s = write(|conn| {
        let (s, cur) = cal::load_sheet(conn)?;
        if cur != ver {
            return Err(conflict());
        }
        cal::store_sheet(conn, &s, cur)?;
        cal::archive(conn, &s, today)?;
        Ok(s)
    })?;
    let files = cal::save_files(&s, &crate::settings::get_list("calib_output_dirs"), today);
    Ok(Resp::json(200, &merge(json!({"row": null, "files": files}), state()?)))
}

fn text_of(v: &Value) -> String {
    match v {
        Value::Null => String::new(),
        o => crate::pyval::py_str(o).trim().to_string(),
    }
}

fn settings(ctx: &Ctx) -> ApiResult {
    let ver = version(ctx);
    let values = ctx.body_get("values").as_object().cloned().unwrap_or_default();
    let mut allowed = cal::setting_refs();
    allowed.push(cal::MEMO_LASER.into());
    allowed.push(cal::MEMO_TOUCH.into());
    let memo = [cal::MEMO_LASER, cal::MEMO_TOUCH];
    let mut clean: Vec<(String, Value)> = Vec::new();
    for (r, v) in &values {
        if !allowed.contains(r) {
            return Err(ApiError::new(format!("{r} は基準値の欄ではありません"), 400, "bad_ref"));
        }
        let t = text_of(v);
        let val = if memo.contains(&r.as_str()) {
            if t.is_empty() {
                Value::Null
            } else {
                json!(t)
            }
        } else if t.is_empty() {
            Value::Null
        } else if crate::vba::is_numeric_str(&t) {
            crate::value::num_json(crate::vba::to_double(&V::s(t.clone())).unwrap_or(0.0))
        } else {
            return Err(ApiError::new(format!("数値を入れてください: {t}"), 400, "not_number"));
        };
        clean.push((r.clone(), val));
    }
    with_sheet(ver, |s| {
        let is_touch = |r: &str| cal::NAMES.iter().any(|n| cal::human_ref(n) == r || cal::true12_ref(n) == r) || r == cal::MEMO_TOUCH;
        let touch: Vec<&(String, Value)> = clean.iter().filter(|(r, _)| is_touch(r)).collect();
        for (r, v) in &clean {
            if is_touch(r) {
                continue;
            }
            if v.is_null() {
                s.values.shift_remove(r);
            } else {
                s.values.insert(r.clone(), v.clone());
            }
        }
        if !touch.is_empty() {
            let mut sets = cal::baselines(s);
            let latest = sets.last_mut().unwrap();
            for n in cal::NAMES {
                if let Some((_, v)) = touch.iter().find(|(r, _)| *r == cal::human_ref(n)) {
                    latest["human"][n] = v.clone();
                }
                if let Some((_, v)) = touch.iter().find(|(r, _)| *r == cal::true12_ref(n)) {
                    latest["true12"][n] = v.clone();
                }
            }
            if let Some((_, v)) = touch.iter().find(|(r, _)| r == cal::MEMO_TOUCH) {
                latest["memo"] = if v.is_null() { json!("") } else { v.clone() };
            }
            cal::set_baselines(s, &sets).map_err(|m| ApiError::new(format!("処理中にエラーが起きました。{m}"), 500, "unexpected"))?;
        }
        Ok(())
    })
}

fn py_int_text(t: &str) -> Option<i64> {
    crate::vba::py_int(t.trim())
}

fn blank(ctx: &Ctx) -> ApiResult {
    let ver = version(ctx);
    let dv = ctx.body_get("day");
    let d = py_int_text(&crate::pyval::py_str(&dv)).ok_or_else(|| ApiError::new("日を選んでください", 400, "bad_day"))?;
    let part = match ctx.body_get("part") {
        Value::Null => String::new(),
        o => crate::pyval::py_str(&o),
    };
    with_sheet(ver, |s| cal::mark_blank(s, d, &part).map_err(|m| ApiError::new(m, 400, "bad_value")))
}

fn set_baselines(ctx: &Ctx) -> ApiResult {
    let ver = version(ctx);
    let items = ctx.body_get("baselines").as_array().cloned().unwrap_or_default();
    let mut clean = Vec::new();
    for b in &items {
        let from = b.get("from").cloned().unwrap_or(json!(""));
        let day = py_int_text(&crate::pyval::py_str(&from)).ok_or_else(|| ApiError::new("使い始める日を 1〜31 の数で入れてください", 400, "bad_day"))?;
        let memo = b.get("memo").filter(|v| crate::pyval::truthy(v)).map(|v| crate::pyval::py_str(v).trim().to_string()).unwrap_or_default();
        let mut item = json!({"from": day, "memo": memo, "human": {}, "true12": {}});
        for key in ["human", "true12"] {
            for n in cal::NAMES {
                let raw = b.get(key).filter(|v| crate::pyval::truthy(v)).and_then(|m| m.get(n)).cloned().unwrap_or(Value::Null);
                let t = text_of(&raw);
                if !t.is_empty() && !crate::vba::is_numeric_str(&t) {
                    return Err(ApiError::new(format!("数値を入れてください: {t}"), 400, "not_number"));
                }
                item[key][n] = if t.is_empty() { Value::Null } else { crate::value::num_json(crate::vba::to_double(&V::s(t)).unwrap_or(0.0)) };
            }
        }
        clean.push(item);
    }
    with_sheet(ver, |s| cal::set_baselines(s, &clean).map_err(|m| ApiError::new(m, 400, "bad_baselines")))
}

fn edit(ctx: &Ctx) -> ApiResult {
    let cells = ctx.body_get("cells");
    let cells = match cells {
        Value::Null => Map::new(),
        Value::Object(m) => m,
        o if !crate::pyval::truthy(&o) => Map::new(),
        _ => return Err(ApiError::new("入力が不正です", 400, "bad_value")),
    };
    with_sheet(version(ctx), |s| {
        for (r, v) in &cells {
            let (rr, cc) = crate::xlsx::split_ref(r).ok_or_else(|| ApiError::new(format!("処理中にエラーが起きました。{r}"), 500, "unexpected"))?;
            s.set(rr, cc, V::from_json(v));
        }
        Ok(())
    })
}

fn report() -> ApiResult {
    let (s, _) = crate::db::reading(cal::load_sheet)?;
    Ok(crate::api_reports::html(crate::sheet_view::render_page(&cal::print_sheet(&s), "校正記録", false, 1.0, "両面印刷(表=記録・裏=基準値で1枚)にしてください。")))
}

fn excel() -> ApiResult {
    let (s, _) = crate::db::reading(cal::load_sheet)?;
    let files = cal::save_files(&s, &crate::settings::get_list("calib_output_dirs"), crate::clock::today());
    Ok(Resp::json(200, &json!({"files": files})))
}

/// 旧ブック(.xlsm/.xlsx)から GOT設定値・変更履歴・校正記録を取り込む
pub fn import_workbook(path: &str) -> Result<Value, ApiError> {
    if !Path::new(path).is_file() {
        return Err(ApiError::refused(format!("ファイルが見つかりません: {path}")));
    }
    let bad = |e: String| ApiError::new(format!("処理中にエラーが起きました。{e}"), 500, "unexpected");
    let names = crate::xlsx_read::sheet_names(path).map_err(bad)?;
    let rd = |n: &str| -> Result<Option<std::collections::BTreeMap<(i64, i64), V>>, ApiError> {
        if names.iter().any(|x| x == n) {
            Ok(Some(crate::xlsx_read::read_sheet(path, n).map_err(bad)?))
        } else {
            Ok(None)
        }
    };
    let got_vals = rd("板厚補正値")?.unwrap_or_default();
    let hist = rd("変更履歴")?.unwrap_or_default();
    let calib = rd("校正記録")?;
    write(|conn| {
        let mut out = Map::new();
        if !got_vals.is_empty() || !hist.is_empty() {
            for (k, v) in crate::got::import_from_workbook(conn, &got_vals, &hist)?.as_object().unwrap() {
                out.insert(k.clone(), v.clone());
            }
        }
        if let Some(c) = &calib {
            let s = cal::import_sheet(c);
            let (_s, cur) = cal::load_sheet(conn)?;
            cal::store_sheet(conn, &s, cur)?;
            out.insert("calibration".into(), json!(true));
        }
        Ok(Value::Object(out))
    })
}

pub fn import_route(ctx: &Ctx) -> ApiResult {
    let p = ctx.body_get("path");
    let p = if crate::pyval::truthy(&p) { crate::pyval::py_str(&p).trim().to_string() } else { String::new() };
    if p.is_empty() {
        return Err(ApiError::new("取り込むブックのパスを入力してください", 400, "bad_value"));
    }
    let mut out = import_workbook(&p)?;
    out["message"] = json!("取り込みました");
    Ok(Resp::json(200, &out))
}
