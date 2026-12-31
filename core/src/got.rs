//! GOT 設定値(板厚補正値)の計算・反映・変更履歴(Python 版 got_correction.py と同じ)。

use crate::router::ApiError;
use crate::value::V;
use crate::vba;
use rusqlite::{params, Connection};
use serde_json::{json, Map, Value};

pub const KEYS: [&str; 7] = ["n5x10", "n4x8", "n1x2", "center", "s1x2", "s4x8", "s5x10"];
pub const HISTORY_LABELS: [&str; 7] = ["北5×10", "北4×8", "北1×2", "中央", "南1×2", "南4×8", "南5×10"];
pub const TOL: f64 = 0.005;

pub fn label(k: &str) -> &'static str {
    match k {
        "n5x10" => "北  5×10",
        "n4x8" => "北  4×8",
        "n1x2" => "北  1×2",
        "center" => "中央",
        "s1x2" => "南  1×2",
        "s4x8" => "南  4×8",
        _ => "南  5×10",
    }
}

/// (北, 南) のキー
pub fn class_keys(cls: &str) -> Option<(&'static str, &'static str)> {
    match cls {
        "1x2" => Some(("n1x2", "s1x2")),
        "4x8" => Some(("n4x8", "s4x8")),
        "5x10" => Some(("n5x10", "s5x10")),
        _ => None,
    }
}

pub type Vals = Vec<(String, Option<f64>)>;

pub fn current_values(conn: &Connection) -> rusqlite::Result<Vals> {
    let mut st = conn.prepare("SELECT key, value FROM got_values")?;
    let rows: Vec<(String, Option<f64>)> = st.query_map([], |r| Ok((r.get(0)?, r.get(1)?)))?.collect::<Result<_, _>>()?;
    Ok(KEYS.iter().map(|k| (k.to_string(), rows.iter().rev().find(|(kk, _)| kk == k).and_then(|x| x.1))).collect())
}

fn get(vals: &Vals, k: &str) -> Option<f64> {
    vals.iter().find(|(kk, _)| kk == k).and_then(|x| x.1)
}

fn ov(x: Option<f64>) -> V {
    x.map(V::Num).unwrap_or(V::Empty)
}

pub fn vals_json(vals: &Vals) -> Value {
    Value::Object(vals.iter().map(|(k, v)| (k.clone(), v.map(crate::value::num_json).unwrap_or(Value::Null))).collect())
}

pub fn values_signature(vals: &Vals) -> String {
    KEYS.iter().map(|k| vba::general_text(&ov(get(vals, k)))).collect::<Vec<_>>().join("|")
}

pub fn size_class(width_text: &str) -> Result<String, ApiError> {
    if width_text.is_empty() {
        return Err(ApiError::refused("ロットの板幅がありません(LOTINFO.csv を確認してください)"));
    }
    let w = vba::f32r(vba::to_double(&V::s(width_text)).map_err(|m| ApiError::new(format!("処理中にエラーが起きました。{m}"), 500, "unexpected"))?);
    Ok(if w <= 1235.0 {
        "1x2"
    } else if w <= 1505.0 {
        "4x8"
    } else {
        "5x10"
    }
    .into())
}

fn td(s: &str) -> f64 {
    vba::to_double(&V::s(s)).unwrap_or(0.0)
}

fn f3(x: f64) -> String {
    vba::format_fixed_f(x, 3)
}

/// UserForm2 の表示(Panel を JSON のまま持つ)
pub fn build_panel(vals: &Vals, cls: &str, width_text: &str, laser: &Value) -> Value {
    let (n, s) = class_keys(cls).unwrap();
    let w = vba::format_fixed_f(vba::f32r(td(width_text)), 1);
    let ls = |k: &str| laser.get(k).and_then(|v| v.as_str()).unwrap_or("").to_string();
    json!({
        "size_class": cls, "width_text": w,
        "current_north": vba::format_fixed(&ov(get(vals, n)), 3), "current_center": vba::format_fixed(&ov(get(vals, "center")), 3),
        "current_south": vba::format_fixed(&ov(get(vals, s)), 3),
        "laser_north": ls("north"), "laser_center": ls("center"), "laser_south": ls("south"),
        "micro": ["0", "0", "0"], "new_north": "", "new_center": "", "new_south": "",
        "err_north": "", "err_center": "", "err_south": "", "message": "", "red": [false, false, false],
    })
}

/// 「計算」/「確認」(reload)
pub fn calculate(p: &mut Map<String, Value>, micro: &[Value], reload: bool) -> Result<(), ApiError> {
    let m: Vec<String> = (0..3).map(|i| micro.get(i).map(|x| if x.is_null() { String::new() } else { crate::pyval::py_str(x).trim().to_string() }).unwrap_or_default()).collect();
    p.insert("micro".into(), json!(m));
    p.insert("message".into(), json!(""));
    if !reload {
        let mut zero_or_bad = false;
        for x in &m {
            match vba::to_double(&V::s(x.clone())) {
                Ok(v) if v == 0.0 => {
                    zero_or_bad = true;
                    break;
                }
                Ok(_) => {}
                Err(_) => {
                    zero_or_bad = true;
                    break;
                }
            }
        }
        if zero_or_bad {
            p.insert("message".into(), json!("ﾏｲｸﾛﾒｰﾀ測定値を入力してください"));
            return Ok(());
        }
    }
    let mut mm = Vec::new();
    for x in &m {
        mm.push(vba::to_double(&V::s(x.clone())).map_err(|_| ApiError::new("ﾏｲｸﾛﾒｰﾀ測定値は数値で入力してください", 400, "bad_value"))?);
    }
    let g = |k: &str| td(p.get(k).and_then(|v| v.as_str()).unwrap_or(""));
    let (cn, cc, cs, ln, lc, lsth) = (g("current_north"), g("current_center"), g("current_south"), g("laser_north"), g("laser_center"), g("laser_south"));
    p.insert("new_north".into(), json!(f3(cn - (ln - mm[0]))));
    p.insert("new_center".into(), json!(f3(cc - (lc - mm[1]))));
    p.insert("new_south".into(), json!(f3(cs - (lsth - mm[2]))));
    let en = f3(ln - mm[0]);
    let ec = f3(lc - mm[1]);
    let es = f3(lsth - mm[2]);
    let e = [td(&en), td(&ec), td(&es)];
    p.insert("err_north".into(), json!(en));
    p.insert("err_center".into(), json!(ec));
    p.insert("err_south".into(), json!(es));
    p.insert("red".into(), json!(e.iter().map(|x| *x > TOL || *x < -TOL).collect::<Vec<_>>()));
    if e.iter().any(|x| *x > TOL || *x < -TOL) {
        p.insert("message".into(), json!("誤差±0.005超え"));
    }
    Ok(())
}

pub fn is_yes(v: &Value) -> bool {
    matches!(v.as_str(), Some("YES") | Some("yes"))
}

pub struct LotContext {
    pub material: String,
    pub temper: String,
    pub thickness_text: String,
    pub width_text: String,
    pub length_text: String,
    pub lot_label: String,
    pub plate: String,
}

#[allow(clippy::too_many_arguments)]
pub fn apply(conn: &Connection, mode: &str, size_cls: &str, signature: &str, new_n: &str, new_c: &str, new_s: &str, value: &Value, lot: &LotContext) -> Result<Vals, ApiError> {
    let vals = current_values(conn)?;
    if values_signature(&vals) != signature {
        return Err(ApiError::new("ほかの画面でGOT設定値が変わりました。画面を読み直してからやり直してください。", 409, "conflict"));
    }
    let (n, s) = class_keys(size_cls).ok_or_else(|| ApiError::new(format!("処理中にエラーが起きました。'{size_cls}'"), 500, "unexpected"))?;
    let bad = |m: &str| ApiError::new(m, 400, "bad_value");
    let f3v = |x: &V| -> Result<f64, ApiError> { vba::to_double(&V::s(vba::format_fixed(x, 3))).map_err(|_| bad("補正値を入力してください")) };
    let mut changes: Vec<(&str, f64)> = Vec::new();
    if mode == "calc" {
        if new_n.is_empty() || new_c.is_empty() || new_s.is_empty() {
            return Err(bad("先に「計算」を押してください"));
        }
        changes.push(("center", f3v(&V::s(new_c))?));
        changes.push((n, f3v(&V::s(new_n))?));
        changes.push((s, f3v(&V::s(new_s))?));
    } else if mode == "north" || mode == "center" || mode == "south" {
        let vv = V::from_json(value);
        let blank = value.is_null() || matches!(value.as_str(), Some("") | Some(" "));
        if blank || vba::to_double(&vv).map(|x| x == 0.0).unwrap_or(true) {
            return Err(bad("補正値を入力してください"));
        }
        let key = match mode {
            "center" => "center",
            "north" => n,
            _ => s,
        };
        changes.push((key, f3v(&vv)?));
    } else {
        return Err(bad("反映の種類が不正です"));
    }
    let now = crate::db::now_text();
    for (k, v) in &changes {
        conn.execute("UPDATE got_values SET value=?, updated_at=?, updated_by=? WHERE key=?", params![v, now, crate::db::pc_name(), k])?;
    }
    let vals = current_values(conn)?;
    append_history(conn, &vals, lot)?;
    Ok(vals)
}

fn append_history(conn: &Connection, vals: &Vals, lot: &LotContext) -> rusqlite::Result<()> {
    let num = |s: String| if s.is_empty() { V::Empty } else { vba::cell_value_str(&s) };
    let mut p: Vec<rusqlite::types::Value> = vec![rusqlite::types::Value::Text(crate::clock::today().format("%Y-%m-%d").to_string())];
    for k in KEYS {
        p.push(crate::docs::opt_f(get(vals, k)));
    }
    p.push(lot.material.clone().into());
    p.push(lot.temper.clone().into());
    p.push(crate::docs::v_sql(&num(vba::format_fixed(&V::s(lot.thickness_text.clone()), 3))));
    p.push(crate::docs::v_sql(&num(vba::format_fixed(&V::s(lot.width_text.clone()), 1))));
    p.push(crate::docs::v_sql(&num(vba::format_fixed(&V::s(lot.length_text.clone()), 1))));
    p.push(lot.lot_label.clone().into());
    p.push(lot.plate.clone().into());
    p.push("app".to_string().into());
    p.push(crate::db::now_text().into());
    p.push(crate::db::pc_name().into());
    conn.execute(
        "INSERT INTO got_history(date, n5x10, n4x8, n1x2, center, s1x2, s4x8, s5x10, material, temper, thickness, width, length, lot_text, plate, source, created_at, pc) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
        rusqlite::params_from_iter(p),
    )?;
    Ok(())
}

/// 変更履歴(dedupe は VBA `DeleteSameValue` の見せ方)
pub fn history(conn: &Connection, dedupe: bool) -> rusqlite::Result<Vec<Value>> {
    let mut st = conn.prepare("SELECT * FROM got_history ORDER BY id")?;
    let rows: Vec<Map<String, Value>> = st.query_map([], |r| crate::docs::row_json(r))?.collect::<Result<_, _>>()?;
    let numbered: Vec<(i64, Map<String, Value>)> = rows.into_iter().enumerate().map(|(i, r)| (i as i64 + 1, r)).collect();
    let with_no = |n: i64, mut r: Map<String, Value>| {
        r.insert("no".into(), json!(n));
        Value::Object(r)
    };
    if !dedupe {
        return Ok(numbered.into_iter().map(|(n, r)| with_no(n, r)).collect());
    }
    let mut order: Vec<String> = Vec::new();
    let mut latest: Vec<(String, i64, Map<String, Value>)> = Vec::new();
    for (n, r) in numbered {
        let key = r.get("lot_text").and_then(|v| v.as_str()).unwrap_or("").to_string();
        if let Some(x) = latest.iter_mut().find(|x| x.0 == key) {
            x.1 = n;
            x.2 = r;
        } else {
            order.push(key.clone());
            latest.push((key, n, r));
        }
    }
    Ok(order.iter().map(|k| latest.iter().find(|x| &x.0 == k).map(|x| with_no(x.1, x.2.clone())).unwrap()).collect())
}

/// 旧ブックの板厚補正値シート(C3:C9)と変更履歴シート(4行目〜、B:P)を取り込む
pub fn import_from_workbook(conn: &Connection, sheet_values: &std::collections::BTreeMap<(i64, i64), V>, hist: &std::collections::BTreeMap<(i64, i64), V>) -> rusqlite::Result<Value> {
    let now = crate::db::now_text();
    for (i, k) in KEYS.iter().enumerate() {
        let v = sheet_values.get(&(3 + i as i64, 3));
        let num = match v {
            Some(V::Num(f)) => Some(*f),
            Some(V::Int(n)) => Some(*n as f64),
            Some(V::Bool(b)) => Some(*b as i64 as f64),
            _ => None,
        };
        if let Some(f) = num {
            conn.execute("UPDATE got_values SET value=?, updated_at=?, updated_by=? WHERE key=?", params![f, now, "取り込み(旧ブック)", k])?;
        }
    }
    conn.execute("DELETE FROM got_history WHERE source='import'", [])?;
    let last = hist.keys().filter(|k| k.1 == 15).map(|k| k.0).max().unwrap_or(3);
    let mut count = 0;
    let s_ = |v: Option<&V>| match v {
        None | Some(V::Empty) => String::new(),
        Some(x) => vba::general_text(x),
    };
    let n_ = |v: Option<&V>| -> rusqlite::types::Value {
        match v {
            Some(V::Num(f)) => rusqlite::types::Value::Real(*f),
            Some(V::Int(n)) => rusqlite::types::Value::Real(*n as f64),
            Some(V::Bool(b)) => rusqlite::types::Value::Real(*b as i64 as f64),
            _ => rusqlite::types::Value::Null,
        }
    };
    for r in 4..=last {
        let g = |c: i64| hist.get(&(r, c));
        if g(15).map(|v| v.is_blank()).unwrap_or(true) && g(2).map(|v| v.is_blank()).unwrap_or(true) {
            continue;
        }
        let date: rusqlite::types::Value = match g(2) {
            Some(V::Dt(d)) => d.date().format("%Y-%m-%d").to_string().into(),
            Some(v) if crate::sheet::cstr(v).is_empty() || !v.truthy() => rusqlite::types::Value::Null,
            Some(V::Time(t)) => t.format("%H:%M:%S").to_string().into(),
            Some(v) => vba::py_str(v).into(),
            None => rusqlite::types::Value::Null,
        };
        let mut p: Vec<rusqlite::types::Value> = vec![date];
        for c in 3..10 {
            p.push(n_(g(c)));
        }
        p.push(s_(g(10)).into());
        p.push(s_(g(11)).into());
        p.push(n_(g(12)));
        p.push(n_(g(13)));
        p.push(n_(g(14)));
        p.push(s_(g(15)).into());
        p.push(s_(g(16)).into());
        p.push("import".to_string().into());
        p.push(now.clone().into());
        p.push(crate::db::pc_name().into());
        conn.execute(
            "INSERT INTO got_history(date, n5x10, n4x8, n1x2, center, s1x2, s4x8, s5x10, material, temper, thickness, width, length, lot_text, plate, source, created_at, pc) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
            rusqlite::params_from_iter(p),
        )?;
        count += 1;
    }
    Ok(json!({"history": count}))
}
