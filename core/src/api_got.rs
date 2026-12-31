//! GOT 補正値の API(Python 版 api_analysis.py の GOT の部分と同じ)。

use crate::analysis::{got_context, got_panel};
use crate::got;
use crate::router::{ApiError, ApiResult, Ctx, Resp};
use serde_json::{json, Value};

pub fn dispatch(ctx: &Ctx) -> Option<ApiResult> {
    let r = match (ctx.req.method.as_str(), ctx.req.path.as_str()) {
        ("GET", "/api/got") => get(ctx),
        ("POST", "/api/got/calc") => calc(ctx),
        ("POST", "/api/got/apply") => apply(ctx),
        ("GET", "/api/got/values") => values(),
        ("GET", "/api/zeropoint") => crate::zero_point::route(ctx),
        ("GET", "/api/got/history") => history(ctx),
        _ => return None,
    };
    Some(r)
}

fn s(v: &Value) -> String {
    match v {
        Value::Null => String::new(),
        Value::String(s) => s.clone(),
        o => crate::pyval::py_str(o),
    }
}

fn get(ctx: &Ctx) -> ApiResult {
    let (f, l, p, t) = ctx.lot_args();
    let c = got_context(&f, &l, &p, t)?;
    let cls = ctx.arg("cls", "");
    Ok(Resp::json(200, &got_panel(&c, if cls.is_empty() { None } else { Some(&cls) })?))
}

fn calc(ctx: &Ctx) -> ApiResult {
    let (f, l, p, t) = ctx.lot_args();
    let c = got_context(&f, &l, &p, t)?;
    let cls = ctx.body_get("cls");
    let mut out = got_panel(&c, cls.as_str())?;
    let micro = match ctx.body_get("micro") {
        Value::Array(a) if !a.is_empty() => a,
        _ => vec![json!("0"), json!("0"), json!("0")],
    };
    let mut panel = out["panel"].as_object().cloned().unwrap();
    got::calculate(&mut panel, &micro, crate::pyval::truthy(&ctx.body_get("reload")))?;
    out["panel"] = Value::Object(panel);
    Ok(Resp::json(200, &out))
}

fn apply(ctx: &Ctx) -> ApiResult {
    let (f, l, p, t) = ctx.lot_args();
    let confirm = ctx.body_get("confirm");
    if !got::is_yes(&confirm) {
        if confirm.is_null() || matches!(confirm.as_str(), Some("") | Some(" ")) {
            return Err(ApiError::new("反映を取りやめました", 422, "cancelled"));
        }
        return Err(ApiError::new("何やて？(反映する場合は「YES」を入力してください)", 422, "not_yes"));
    }
    let c = got_context(&f, &l, &p, t)?;
    let detail = crate::lot::lot_detail(&f, &l, t)?;
    let info = &detail["info"];
    let gi = |k: &str| info.get(k).and_then(|v| v.as_str()).unwrap_or("").to_string();
    let lot = got::LotContext {
        material: gi("material"),
        temper: gi("temper"),
        thickness_text: gi("thickness"),
        width_text: gi("width"),
        length_text: gi("length"),
        lot_label: c.entry.label.clone(),
        plate: p.clone(),
    };
    let b = |k: &str| ctx.body_get(k);
    let cls = if crate::pyval::truthy(&b("cls")) { s(&b("cls")) } else { got::size_class(c.info["width"].as_str().unwrap_or(""))? };
    crate::db::write(|conn| got::apply(conn, &s(&b("mode")), &cls, &s(&b("signature")), &s(&b("new_north")), &s(&b("new_center")), &s(&b("new_south")), &b("value"), &lot))
        .map_err(crate::docs::db_err::<ApiError>)?;
    Ok(Resp::json(200, &got_panel(&c, Some(&cls))?))
}

fn values() -> ApiResult {
    let (vals, meta) = crate::db::reading(|conn| {
        let vals = got::current_values(conn)?;
        let mut st = conn.prepare("SELECT key, updated_at, updated_by FROM got_values")?;
        let meta: Vec<(String, Value, Value)> = st
            .query_map([], |r| {
                let m = crate::docs::row_json(r)?;
                Ok((m["key"].as_str().unwrap_or("").to_string(), m["updated_at"].clone(), m["updated_by"].clone()))
            })?
            .collect::<Result<_, _>>()?;
        Ok((vals, meta))
    })?;
    let rows: Vec<Value> = got::KEYS
        .iter()
        .map(|k| {
            let v = vals.iter().find(|x| x.0 == *k).and_then(|x| x.1);
            let mut o = json!({"key": k, "label": got::label(k), "value": v.map(|x| crate::vba::format_fixed_f(x, 3)).unwrap_or_default()});
            if let Some(m) = meta.iter().rev().find(|m| m.0 == *k) {
                o["updated_at"] = m.1.clone();
                o["updated_by"] = m.2.clone();
            }
            o
        })
        .collect();
    Ok(Resp::json(200, &json!({"values": rows})))
}

fn history(ctx: &Ctx) -> ApiResult {
    let mut rows = crate::db::reading(|c| got::history(c, !ctx.flag("all", false)))?;
    if ctx.flag("newest_first", true) {
        rows.reverse();
    }
    Ok(Resp::json(200, &json!({"rows": rows, "labels": got::HISTORY_LABELS})))
}
