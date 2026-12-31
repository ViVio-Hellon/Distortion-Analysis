//! 歪・板厚の画面の手続き(Python 版 analysis_service.py の前半と同じ)。

use crate::lot::{self, plate_path, resolve};
use crate::nas::{self, JErr};
use crate::router::ApiError;
use crate::{hizumi, itaatsu};
use serde_json::{json, Map, Value};

pub const DATA_REFS: [&str; 7] = ["A1", "B9", "B10", "B11", "B18", "B19", "A23"];

/// "B10" → (10, 2)
pub fn split_ref(r: &str) -> (i64, i64) {
    let letters: String = r.chars().take_while(|c| c.is_ascii_alphabetic()).collect();
    let row: i64 = r[letters.len()..].parse().unwrap_or(0);
    let mut col = 0i64;
    for c in letters.to_ascii_uppercase().chars() {
        col = col * 26 + (c as i64 - 'A' as i64 + 1);
    }
    (row, col)
}

pub fn data_cells_from_jyouban(j: &nas::Jyouban) -> Value {
    let mut m = Map::new();
    for r in DATA_REFS {
        let (row, col) = split_ref(r);
        m.insert(r.to_string(), j.cell(row, col).to_json());
    }
    Value::Object(m)
}

fn ita(e: &nas::LotEntry, plate: &str) -> Result<itaatsu::ItaatsuResult, ApiError> {
    itaatsu::analyze(&plate_path(e, plate, "ITAATSU.csv")?).map_err(|m| ApiError::new(format!("処理中にエラーが起きました。{m}"), 500, "unexpected"))
}

pub fn main_extract(folder: &str, lot_: &str, plate: &str, test: bool, remove: bool) -> Result<Value, ApiError> {
    let e = resolve(folder, lot_, test)?;
    let st = nas::plate_state(&lot::data_dir()?, &e, plate);
    if !(st.has_jyouban && st.has_itaatsu) {
        return Err(ApiError::refused("対象のデータがありません。"));
    }
    let j = lot::read_jyouban(&e, plate)?;
    let h = hizumi::analyze(&j, remove)?;
    let it = ita(&e, plate)?;
    lot::store_data_sheet(data_cells_from_jyouban(&j), "対象板データ抽出", &format!("{} {plate}", e.label))?;
    Ok(json!({"kind": "main", "label": format!("LOT情報 {} {plate}", e.label), "hizumi": h.to_dict(), "itaatsu": it.to_dict()}))
}

pub fn auto_view(folder: &str, lot_: &str, plate: &str, test: bool, remove: bool) -> Result<Value, ApiError> {
    let e = resolve(folder, lot_, test)?;
    let st = nas::plate_state(&lot::data_dir()?, &e, plate);
    let label = format!("LOT情報 {} {plate}", e.label);
    if st.has_jyouban && st.has_itaatsu {
        // 歪の部分が無い JYOUBAN.csv なら板厚だけ出す
        let j = lot::read_jyouban(&e, plate)?;
        return match hizumi::analyze(&j, remove) {
            Err(JErr::Jyouban(_)) => {
                let it = ita(&e, plate)?;
                Ok(json!({"kind": "itaatsu", "view_only": true, "label": label, "hizumi": null, "itaatsu": it.to_dict(), "notice": "歪のデータがありません"}))
            }
            Err(other) => Err(other.into()),
            Ok(_) => main_extract(folder, lot_, plate, test, remove),
        };
    }
    if st.has_jyouban {
        return match hizumi::analyze(&lot::read_jyouban(&e, plate)?, remove) {
            Err(JErr::Jyouban(_)) => Ok(json!({"kind": null, "label": label, "hizumi": null, "itaatsu": null, "notice": "歪のデータがありません"})),
            Err(o) => Err(o.into()),
            Ok(h) => Ok(json!({"kind": "hizumi", "view_only": true, "label": label, "hizumi": h.to_dict(), "itaatsu": null})),
        };
    }
    if st.has_itaatsu {
        let it = ita(&e, plate)?;
        return Ok(json!({"kind": "itaatsu", "view_only": true, "label": label, "hizumi": null, "itaatsu": it.to_dict()}));
    }
    Ok(json!({"kind": null, "label": label, "hizumi": null, "itaatsu": null}))
}

pub fn hizumi_only(folder: &str, lot_: &str, plate: &str, test: bool, remove: bool) -> Result<Value, ApiError> {
    let e = resolve(folder, lot_, test)?;
    let st = nas::plate_state(&lot::data_dir()?, &e, plate);
    if !st.has_jyouban {
        return Err(ApiError::refused("対象のデータがありません。"));
    }
    let j = lot::read_jyouban(&e, plate)?;
    let h = hizumi::analyze(&j, remove)?;
    lot::store_data_sheet(data_cells_from_jyouban(&j), "寸法歪データ強制読込", &format!("{} {plate}", e.label))?;
    Ok(json!({"kind": "hizumi", "label": format!("LOT情報 {} {plate}", e.label), "hizumi": h.to_dict(), "itaatsu": null}))
}

pub fn itaatsu_only(folder: &str, lot_: &str, plate: &str, test: bool) -> Result<Value, ApiError> {
    let e = resolve(folder, lot_, test)?;
    let st = nas::plate_state(&lot::data_dir()?, &e, plate);
    if !st.has_itaatsu {
        return Err(ApiError::refused("対象のデータがありません。"));
    }
    let it = ita(&e, plate)?;
    lot::store_data_sheet(json!({}), "板厚データ強制読込", &format!("{} {plate}", e.label))?;
    Ok(json!({"kind": "itaatsu", "label": format!("LOT情報 {} {plate}", e.label), "hizumi": null, "itaatsu": it.to_dict()}))
}

// ---------------------------------------------------------------------------
// GOT
// ---------------------------------------------------------------------------

pub struct GotContext {
    pub entry: nas::LotEntry,
    pub plate: String,
    pub info: Value,
    pub laser: Value,
}

pub fn got_context(folder: &str, lot_: &str, plate: &str, test: bool) -> Result<GotContext, ApiError> {
    let e = resolve(folder, lot_, test)?;
    let path = plate_path(&e, plate, "ITAATSU.csv")?;
    if !std::path::Path::new(&path).is_file() {
        return Err(ApiError::refused("板厚のデータがありません"));
    }
    let it = ita(&e, plate)?;
    let detail = lot::lot_detail(folder, lot_, test)?;
    if !crate::pyval::truthy(&detail["info"]) {
        return Err(ApiError::refused("LOTINFO.csv がありません(板幅が分からないためGOT区分を決められません)"));
    }
    Ok(GotContext { entry: e, plate: plate.to_string(), info: detail["info"].clone(), laser: itaatsu::laser_edges(&it) })
}

pub fn got_panel(ctx: &GotContext, cls: Option<&str>) -> Result<Value, ApiError> {
    let vals = crate::db::reading(|c| crate::got::current_values(c))?;
    let width = ctx.info["width"].as_str().unwrap_or("").to_string();
    let auto = crate::got::size_class(&width)?;
    let use_ = match cls {
        Some(c) if crate::got::class_keys(c).is_some() => c.to_string(),
        _ => auto.clone(),
    };
    let p = crate::got::build_panel(&vals, &use_, &width, &ctx.laser);
    Ok(json!({"panel": p, "auto_class": auto, "values": crate::got::vals_json(&vals), "signature": crate::got::values_signature(&vals)}))
}

pub struct ForPrint {
    pub label: String,
    pub lot: nas::LotEntry,
    pub hizumi: Option<hizumi::HizumiResult>,
    pub itaatsu: Option<itaatsu::ItaatsuResult>,
}

/// 印刷・Excel 用(DATA は書き換えない)
pub fn analysis_for_print(folder: &str, lot_: &str, plate: &str, test: bool, remove: bool) -> Result<ForPrint, ApiError> {
    let e = resolve(folder, lot_, test)?;
    let st = nas::plate_state(&lot::data_dir()?, &e, plate);
    let h = if st.has_jyouban { Some(hizumi::analyze(&lot::read_jyouban(&e, plate)?, remove)?) } else { None };
    let it = if st.has_itaatsu { Some(ita(&e, plate)?) } else { None };
    Ok(ForPrint { label: format!("LOT情報 {} {plate}", e.label), lot: e, hizumi: h, itaatsu: it })
}
