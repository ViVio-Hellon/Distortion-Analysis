//! ロット・板・写真・工程バー(Python 版 lot_service.py と同じ)。

use crate::nas::{self, LotEntry};
use crate::router::ApiError;
use serde_json::{json, Value};
use std::path::Path;

pub const META_DATA: &str = "data_sheet";
pub const META_KOUSEI: &str = "kousei_data";

/// 共有フォルダに届くかを短い時間で確かめる。届かなければすぐ断る
pub fn need_reach(path: &str, what: &str) -> Result<String, ApiError> {
    if !crate::reach::reachable(path) {
        crate::logs::warn("workspace", &format!("届きません: {what} {path}"));
        return Err(ApiError::new(
            format!("{what}({path})に届きません。ネットワーク(NAS)につながっているか、設定の参照先を確かめてください。"),
            503,
            "unreachable",
        ));
    }
    Ok(path.to_string())
}

pub fn data_dir() -> Result<String, ApiError> {
    need_reach(&crate::settings::get_str("nas_data_dir"), "検査データのフォルダ")
}

pub fn lots(test_mode: bool) -> Result<Vec<Value>, ApiError> {
    let d = data_dir()?;
    let path = crate::pypath::join(&d, "DIRINFO2.csv");
    if !Path::new(&d).is_dir() {
        return Err(ApiError::refused(format!("{d} に参照フォルダがありません。設定の「検査データのフォルダ」を確認してください。")));
    }
    if !Path::new(&path).is_file() {
        return Err(ApiError::refused(format!("ファイルが見つかりません: {path}")));
    }
    Ok(nas::list_lots(&d, test_mode)
        .map_err(ApiError::refused)?
        .iter()
        .map(|e| {
            let mut v = e.to_json();
            v["lot8"] = json!(e.lot8());
            v
        })
        .collect())
}

pub fn resolve(folder: &str, lot: &str, test_mode: bool) -> Result<LotEntry, ApiError> {
    let d = data_dir()?;
    for e in nas::list_lots(&d, test_mode).map_err(ApiError::refused)? {
        if e.folder == folder && e.lot == lot {
            return Ok(e);
        }
    }
    Err(ApiError::new("ロット一覧が更新されています。ロットを選び直してください。", 409, "lot_changed"))
}

pub fn lot_detail(folder: &str, lot: &str, test_mode: bool) -> Result<Value, ApiError> {
    let e = resolve(folder, lot, test_mode)?;
    let st = nas::lot_state(&data_dir()?, &e);
    let info = match &st.lotinfo {
        None => Value::Null,
        Some(li) => json!({"material": li.material(), "temper": li.temper(), "thickness": li.thickness_text(),
            "width": li.width_text(), "length": li.length_text(), "use_code": li.get(19), "use_name": li.get(20),
            "vc_upper": li.get(14), "vc_lower": li.get(15)}),
    };
    Ok(json!({"entry": e.to_json(), "has_itainfo": st.has_itainfo, "has_lotinfo": st.lotinfo.is_some(),
        "plate_count": st.plate_count_label, "plates": st.plates, "info": info}))
}

pub fn plate_path(e: &LotEntry, plate: &str, name: &str) -> Result<String, ApiError> {
    if plate.is_empty() || plate.contains('/') || plate.contains('\\') || plate.contains("..") {
        return Err(ApiError::new("板番号が不正です", 400, "bad_value"));
    }
    Ok(crate::pypath::join_all(&[&data_dir()?, &e.folder, plate, name]))
}

pub fn plate_images(folder: &str, lot: &str, plate: &str, test_mode: bool) -> Result<Value, ApiError> {
    let e = resolve(folder, lot, test_mode)?;
    let pdir = crate::pypath::dirname(&plate_path(&e, plate, "x")?);
    let mut out = crate::plate_images::layout(&pdir);
    out["plate"] = json!(plate);
    Ok(out)
}

pub fn plate_image_file(folder: &str, lot: &str, plate: &str, test_mode: bool, name: &str) -> Result<(String, String), ApiError> {
    if !crate::plate_images::safe_name(name) {
        return Err(ApiError::new("画像の名前が正しくありません", 400, "bad_value"));
    }
    let e = resolve(folder, lot, test_mode)?;
    let path = plate_path(&e, plate, name)?;
    if !Path::new(&path).is_file() {
        return Err(ApiError::new("画像がありません", 404, "not_found"));
    }
    Ok((path, crate::plate_images::mime(name)))
}

pub fn plate_detail(folder: &str, lot: &str, plate: &str, test_mode: bool) -> Result<Value, ApiError> {
    let e = resolve(folder, lot, test_mode)?;
    Ok(nas::plate_state(&data_dir()?, &e, plate).to_json())
}

pub fn store_data_sheet(cells: Value, source: &str, label: &str) -> Result<(), ApiError> {
    let obj = json!({"cells": if cells.is_null() { json!({}) } else { cells }, "source": source, "label": label, "at": crate::db::now_text()});
    crate::db::write(|conn| crate::docs::set_meta_json(conn, META_DATA, &obj)).map_err(crate::docs::db_err::<rusqlite::Error>)
}

impl From<rusqlite::Error> for crate::db::DbErr<rusqlite::Error> {
    fn from(e: rusqlite::Error) -> Self {
        crate::db::DbErr::App(e)
    }
}

pub fn data_sheet_info() -> Result<Value, ApiError> {
    let (d, k) = crate::db::reading(|conn| Ok((crate::docs::get_meta_json(conn, META_DATA)?, crate::docs::get_meta_json(conn, META_KOUSEI)?)))?;
    Ok(json!({"data": d, "kousei": k}))
}

fn sl(s: &str, a: usize, b: usize) -> String {
    s.chars().skip(a).take(b.saturating_sub(a)).collect()
}

pub fn progress(folder: &str, lot: &str, plate: &str, test_mode: bool) -> Result<Value, ApiError> {
    let e = resolve(folder, lot, test_mode)?;
    let target = format!("{} {plate}", e.label);
    let (d, g, rep, hiki_row, hy) = crate::db::reading(|conn| {
        let d = crate::docs::get_meta_json(conn, META_DATA)?;
        let g: Option<String> = rusqlite::OptionalExtension::optional(conn.query_row(
            "SELECT created_at FROM got_history WHERE lot_text=? AND plate=? ORDER BY id DESC LIMIT 1",
            rusqlite::params![e.label, plate],
            |r| r.get(0),
        ))?;
        let rep = crate::docs::load(conn, "report", "current")?.0;
        let hiki: Option<String> = rusqlite::OptionalExtension::optional(
            conn.query_row("SELECT updated_at FROM lot_documents WHERE kind='hiki_list' AND lot_key='current'", [], |r| r.get(0)),
        )?;
        let hy = crate::docs::load(conn, "hyoudai", "current")?.0;
        Ok((d, g, rep, hiki, hy))
    })?;
    let hz = d.filter(|d| d.get("label").and_then(|v| v.as_str()) == Some(target.as_str()));
    let rl = rep.as_ref().and_then(|r| r.get("lot")).cloned().unwrap_or(Value::Null);
    let rep_ok = rep.as_ref().filter(|_| rl.get("folder").and_then(|v| v.as_str()) == Some(e.folder.as_str()) && rl.get("lot").and_then(|v| v.as_str()) == Some(e.lot.as_str()));
    let s = |v: &Value, k: &str| v.get(k).map(crate::pyval::py_str).unwrap_or_default();
    // 工程⑤
    let last = hy.as_ref().and_then(|h| h.get("last")).filter(|v| crate::pyval::truthy(v)).cloned().unwrap_or(json!({}));
    let created = rep.as_ref().map(|r| s(r, "created_at").replace('T', " ")).unwrap_or_default();
    let op = last.get("op").and_then(|v| v.as_str()).unwrap_or("");
    let at = s(&last, "at");
    let hiki = if (op == "paste" || op == "simple") && !created.is_empty() && at >= created {
        json!({"done": true, "text": format!("{} {}", s(&last, "label"), sl(&at, 11, 16))})
    } else if let Some(w) = hiki_row {
        json!({"done": false, "text": format!("引当一覧 {}", sl(&w, 5, 16).replace('-', "/"))})
    } else {
        json!({"done": false, "text": "仕掛データ未取込"})
    };
    Ok(json!({
        "label": e.label,
        "analysis": {"done": hz.is_some(), "text": hz.as_ref().map(|h| format!("{} {}", s(h, "source"), sl(&s(h, "at"), 11, 16))).unwrap_or_default()},
        "got": {"done": g.is_some(), "text": g.as_ref().map(|x| format!("反映済 {}", sl(x, 5, 16).replace('-', "/"))).unwrap_or_default()},
        "hiki": hiki,
        "report": {"done": rep_ok.is_some(), "text": rep_ok.map(|r| format!("出力済 {}", sl(&s(r, "created_at"), 11, 16))).unwrap_or_default()},
    }))
}

pub fn read_jyouban(e: &LotEntry, plate: &str) -> Result<nas::Jyouban, ApiError> {
    let path = plate_path(e, plate, "JYOUBAN.csv")?;
    if !Path::new(&path).is_file() {
        return Err(ApiError::refused("対象パスなし"));
    }
    Ok(nas::parse_jyouban(&nas::read_text(&path).map_err(|e| ApiError::refused(e.to_string()))?))
}

pub fn jyouban_text(folder: &str, lot: &str, plate: &str, test_mode: bool) -> Result<String, ApiError> {
    let e = resolve(folder, lot, test_mode)?;
    let path = plate_path(&e, plate, "JYOUBAN.csv")?;
    if !Path::new(&path).is_file() {
        return Err(ApiError::refused("対象パスなし"));
    }
    nas::read_text(&path).map_err(|e| ApiError::refused(e.to_string()))
}
