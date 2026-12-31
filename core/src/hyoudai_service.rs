//! 表題・積合せ票の保存とボタンの呼び分け(Python 版 hyoudai_service.py と同じ)。

use crate::hyoudai::{self as hd, Form, ListSheet};
use crate::router::{ApiError, ApiResult, Ctx, Resp};
use crate::sheet::{Sheet, VbaRuntimeError};
use crate::value::V;
use serde_json::{json, Value};

const KIND: &str = "hyoudai";
const KEY: &str = "current";
const SHEETS: [&str; 3] = [hd::TITLE, hd::SLIP, hd::TITLE2];

fn new_doc() -> Value {
    json!({"kougai": Sheet::new("公差外").to_doc(), "sheets": {}, "items": [], "selected": []})
}

pub fn current() -> Result<(Value, i64), ApiError> {
    let (d, v) = crate::db::reading(|c| crate::docs::load(c, KIND, KEY))?;
    Ok((d.unwrap_or_else(new_doc), v))
}

fn list_sheet(kind: &str) -> Result<Option<ListSheet>, ApiError> {
    let Some(doc) = crate::shikake_service::load_list(kind)? else { return Ok(None) };
    let headers = doc.get("headers").and_then(|v| v.as_array()).map(|a| a.iter().map(V::from_json).collect()).unwrap_or_default();
    let rows = doc.get("rows").and_then(|v| v.as_array()).map(|a| a.iter().map(|r| r.as_array().map(|x| x.iter().map(V::from_json).collect()).unwrap_or_default()).collect()).unwrap_or_default();
    Ok(Some(ListSheet { headers, rows }))
}

struct Cx {
    kg: Sheet,
    sheets: Vec<(String, Sheet)>,
    report: Option<Value>,
}

impl Cx {
    fn report(&mut self) -> Result<Value, ApiError> {
        if self.report.is_none() {
            let (rep, _) = crate::report::current()?;
            self.report = Some(rep.ok_or_else(|| ApiError::refused("帳票を出力して下さい(表題・積合せ票は帳票の判定とロットから作ります)"))?);
        }
        Ok(self.report.clone().unwrap())
    }
    fn cho(&mut self) -> Result<Sheet, ApiError> {
        Ok(Sheet::from_doc(&self.report()?["sheet"]))
    }
    fn form(&mut self) -> Result<Form, ApiError> {
        let r = self.report()?;
        let f = r.get("form").cloned().unwrap_or(json!({}));
        let m = f.get("M").and_then(|v| v.as_array()).filter(|a| !a.is_empty()).map(|a| a.iter().map(|x| if x.is_string() { x.as_str().unwrap().to_string() } else { crate::pyval::py_str(x) }).collect()).unwrap_or_else(|| vec!["0".to_string(); 6]);
        Ok(Form { m, giji: f.get("giji").map(crate::pyval::truthy).unwrap_or(false) })
    }
    fn put_sheet(&mut self, name: &str, s: Sheet) {
        match self.sheets.iter_mut().find(|x| x.0 == name) {
            Some(x) => x.1 = s,
            None => self.sheets.push((name.to_string(), s)),
        }
    }
}

enum Stop {
    Api(ApiError),
    Vba(VbaRuntimeError),
}

impl From<ApiError> for Stop {
    fn from(e: ApiError) -> Stop {
        Stop::Api(e)
    }
}
impl From<VbaRuntimeError> for Stop {
    fn from(e: VbaRuntimeError) -> Stop {
        Stop::Vba(e)
    }
}

fn op_label(op: &str) -> Option<&'static str> {
    Some(match op {
        "paste" => "貼付け出力",
        "simple" => "簡易貼付け出力",
        "candidates" => "直近Lot抜き取り",
        "select" => "候補の選択",
        "clear_select" => "選択の解除",
        _ => return None,
    })
}

fn do_op(op: &str, cx: &mut Cx, doc: &mut Value, p: &Value) -> Result<(), Stop> {
    match op {
        "paste" => {
            let cho = cx.cho()?;
            let form = cx.form()?;
            cx.put_sheet(hd::TITLE, hd::sheet_copy());
            let (hiki, order) = (list_sheet("hiki")?, list_sheet("order")?);
            hd::lot_search(&cho, hiki.as_ref(), &mut cx.kg)?;
            hd::order_vc(hiki.as_ref(), order.as_ref(), &mut cx.kg)?;
            let mut title = cx.sheets.iter().find(|x| x.0 == hd::TITLE).unwrap().1.clone();
            hd::write_title(&cx.kg, &mut title, &cho, &form);
            cx.put_sheet(hd::TITLE, title);
            let slip = hd::stack_slip(&cx.kg, &cho);
            cx.put_sheet(hd::SLIP, slip);
        }
        "simple" => {
            let cho = cx.cho()?;
            let (hiki, order) = (list_sheet("hiki")?, list_sheet("order")?);
            hd::lot_search(&cho, hiki.as_ref(), &mut cx.kg)?;
            hd::order_vc(hiki.as_ref(), order.as_ref(), &mut cx.kg)?;
            let mut slip = hd::stack_slip(&cx.kg, &cho);
            let items = doc.get("items").and_then(|v| v.as_array()).cloned().unwrap_or_default();
            let sel: Vec<i64> = doc.get("selected").and_then(|v| v.as_array()).map(|a| a.iter().filter_map(|x| x.as_i64()).collect()).unwrap_or_default();
            let r = hd::title_one(&cx.kg, Some(&mut slip), &items, &sel);
            cx.put_sheet(hd::SLIP, slip);
            cx.put_sheet(hd::TITLE2, r?);
        }
        "candidates" => {
            let cho = cx.cho()?;
            match hd::recent_lots(&crate::lot::data_dir()?, &cho)? {
                None => {
                    if doc.get("notes").is_none() {
                        doc["notes"] = json!([]);
                    }
                    doc["notes"].as_array_mut().unwrap().push(json!("同じ板厚の直近ロットがありません(候補は前のままです)"));
                }
                Some(items) => {
                    doc["items"] = json!(items);
                    doc["selected"] = json!([]);
                }
            }
        }
        "select" => {
            let n = doc.get("items").and_then(|v| v.as_array()).map(|a| a.len()).unwrap_or(0) as i64;
            let sel = p.get("selected").cloned().unwrap_or(Value::Null);
            let ok = sel.as_array().map(|a| a.iter().all(|i| i.as_i64().map(|x| !i.is_f64() && (0..n).contains(&x)).unwrap_or(false))).unwrap_or(false);
            if !ok {
                return Err(Stop::Api(ApiError::refused("選んだ行の指定が正しくありません")));
            }
            let mut v: Vec<i64> = sel.as_array().unwrap().iter().filter_map(|x| x.as_i64()).collect();
            v.sort();
            v.dedup();
            doc["selected"] = json!(v);
        }
        "clear_select" => doc["selected"] = json!([]),
        _ => {}
    }
    Ok(())
}

fn store(doc: &Value, version: i64) -> Result<i64, ApiError> {
    crate::db::write(|conn| crate::docs::store(conn, KIND, KEY, doc, version, "ほかの画面で表題・積合せ票が変わりました。読み直してからやり直してください。"))
        .map_err(crate::docs::db_err::<ApiError>)
}

pub fn run(op: &str, version: i64, params: &Value) -> Result<Value, ApiError> {
    let label = op_label(op).ok_or_else(|| ApiError::refused("できない操作です"))?;
    let (mut doc, cur) = current()?;
    if cur != version {
        return Err(ApiError::new("ほかの画面で表題・積合せ票が変わりました。読み直してからやり直してください。", 409, "conflict"));
    }
    doc.as_object_mut().unwrap().shift_remove("notes");
    let sheets: Vec<(String, Sheet)> = doc.get("sheets").and_then(|v| v.as_object()).map(|m| m.iter().map(|(k, v)| (k.clone(), Sheet::from_doc(v))).collect()).unwrap_or_default();
    let mut cx = Cx { kg: Sheet::from_doc(&doc["kougai"]), sheets, report: None };
    let mut runtime = None;
    match do_op(op, &mut cx, &mut doc, params) {
        Ok(()) => {}
        Err(Stop::Vba(v)) => runtime = Some(v),
        Err(Stop::Api(a)) => return Err(a),
    }
    doc["kougai"] = cx.kg.to_doc();
    doc["sheets"] = Value::Object(cx.sheets.iter().map(|(k, s)| (k.clone(), s.to_doc())).collect());
    if (op == "paste" || op == "simple") && runtime.is_none() {
        let lot = cx.report.as_ref().and_then(|r| r.get("lot")).and_then(|l| l.get("label")).cloned().unwrap_or(json!(""));
        doc["last"] = json!({"op": op, "label": label, "at": crate::db::now_text(), "lot": lot});
    }
    let nv = store(&doc, version)?;
    let mut out = json!({"version": nv, "done": label, "notes": doc.get("notes").cloned().unwrap_or(json!([]))});
    if let Some(e) = runtime {
        out["runtime_error"] = json!(format!("{}。VBA と同じく、ここで処理が止まりました(ここまでの書き換えは残っています)。", e.message()));
    }
    Ok(out)
}

pub fn view() -> Result<Value, ApiError> {
    let (doc, version) = current()?;
    let (rep, _) = crate::report::current()?;
    let f = rep.as_ref().and_then(|r| r.get("form")).filter(|v| crate::pyval::truthy(v)).cloned().unwrap_or(json!({}));
    let hiki = crate::shikake_service::load_list("hiki")?;
    let order = crate::shikake_service::load_list("order")?;
    let kg = Sheet::from_doc(&doc["kougai"]);
    let six0 = json!(["0", "0", "0", "0", "0", "0"]);
    let fg = |k: &str, d: Value| f.get(k).filter(|v| crate::pyval::truthy(v)).cloned().unwrap_or(d);
    let report = rep.as_ref().map(|r| {
        json!({"lot": r.get("lot").and_then(|l| l.get("label")).cloned().unwrap_or(json!("")),
               "lot_tmp": f.get("lot_tmp").cloned().unwrap_or(json!("")), "temp_atu": f.get("temp_atu").cloned().unwrap_or(json!("")),
               "M": fg("M", six0.clone()), "H": fg("H", six0.clone()), "giji": f.get("giji").map(crate::pyval::truthy).unwrap_or(false)})
    });
    let have: Vec<&str> = SHEETS.iter().cloned().filter(|k| doc.get("sheets").and_then(|s| s.get(*k)).is_some()).collect();
    let g = |k: &str| doc.get(k).filter(|v| crate::pyval::truthy(v)).cloned().unwrap_or(json!([]));
    Ok(json!({
        "version": version, "report": report.unwrap_or(Value::Null), "lists": {"hiki": hiki.is_some(), "order": order.is_some()},
        "sheets": have, "items": g("items"), "selected": g("selected"), "last": doc.get("last").cloned().unwrap_or(Value::Null),
        "work": {"high_lot": kg.get(1, 100).to_json(), "mid_lot": kg.get(1, 101).to_json()},
    }))
}

pub fn sheet(name: &str) -> Result<Sheet, ApiError> {
    if !SHEETS.contains(&name) {
        return Err(ApiError::new("ないシートです", 404, "not_found"));
    }
    let (doc, _) = current()?;
    let d = doc.get("sheets").and_then(|s| s.get(name)).cloned().ok_or_else(|| ApiError::refused(format!("「{name}」はまだ作っていません")))?;
    Ok(Sheet::from_doc(&d))
}

fn zoom(ctx: &Ctx, def: &str) -> f64 {
    let d: f64 = def.parse().unwrap();
    crate::vba::py_float(&ctx.arg("zoom", def)).map(|z| z.max(0.1).min(1.0)).unwrap_or(d)
}

pub fn dispatch(ctx: &Ctx) -> Option<ApiResult> {
    let r = match (ctx.req.method.as_str(), ctx.req.path.as_str()) {
        ("GET", "/api/hyoudai") => view().map(|v| Resp::json(200, &v)),
        ("POST", "/api/hyoudai/op") => (|| {
            let op = ctx.body_get("op");
            let op = if op.is_null() { String::new() } else { crate::pyval::py_str(&op) };
            let v = ctx.body_get("version");
            let ver = if crate::pyval::truthy(&v) { crate::pyval::py_int(&v).unwrap_or(0) } else { 0 };
            let p = ctx.body_get("params");
            let p = if crate::pyval::truthy(&p) { p } else { json!({}) };
            Ok(Resp::json(200, &run(&op, ver, &p)?))
        })(),
        ("GET", "/report/hyoudai") => (|| {
            let name = ctx.arg("sheet", "表題");
            let ws = sheet(&name)?;
            Ok(crate::api_reports::html(crate::sheet_view::render_page(&ws, &name, ctx.flag("embed", false), zoom(ctx, "0.4"), "")))
        })(),
        ("GET", "/report/checksheet") => {
            let ws = crate::templates::template("目視チェックシート", true);
            Ok(crate::api_reports::html(crate::sheet_view::render_page(&ws, "目視チェックシート", ctx.flag("embed", false), zoom(ctx, "0.6"), "")))
        }
        _ => return None,
    };
    Some(r)
}
