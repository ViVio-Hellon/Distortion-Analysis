//! 旧ブックから書き出した雛形(inspection_tool/templates/sheet_templates.json を exe に埋め込む)。

use crate::sheet::Sheet;
use crate::value::V;
use once_cell::sync::Lazy;
use serde_json::{json, Map, Value};

static TEMPLATES: Lazy<Value> = Lazy::new(|| serde_json::from_str(include_str!("../../inspection_tool/templates/sheet_templates.json")).expect("雛形"));

pub fn all() -> &'static Value {
    &TEMPLATES
}

fn f(v: &Value) -> f64 {
    v.as_f64().unwrap_or(0.0)
}

/// 雛形シートの写し(with_page=false は新しいシートのページ設定)
pub fn template(name: &str, with_page: bool) -> Sheet {
    let t = &*TEMPLATES;
    let src = &t["sheets"][name];
    let mut ws = Sheet::new(name);
    ws.base = src.get("base").unwrap_or(&t["base"]).as_object().cloned().unwrap_or_default();
    for c in src["cells"].as_array().unwrap() {
        let a = c.as_array().unwrap();
        let (r, cc) = (a[0].as_i64().unwrap(), a[1].as_i64().unwrap());
        if !a[2].is_null() {
            ws.put(r, cc, V::from_json(&a[2]));
        }
        if let Some(st) = a[3].as_object() {
            if !st.is_empty() {
                ws.fmt.insert((r, cc), st.clone());
            }
        }
    }
    ws.col_widths = src["col_widths"].as_object().unwrap().iter().map(|(c, w)| (c.parse().unwrap(), f(w))).collect();
    ws.row_heights = src["row_heights"].as_object().unwrap().iter().map(|(c, w)| (c.parse().unwrap(), f(w))).collect();
    ws.default_col_width = f(&src["default_col_width"]);
    ws.default_row_height = f(&src["default_row_height"]);
    ws.merges = src["merges"].as_array().unwrap().iter().map(|m| m.as_array().unwrap().iter().map(|x| x.as_i64().unwrap()).collect()).collect();
    ws.shapes = src.get("shapes").and_then(|v| v.as_array()).cloned().unwrap_or_default();
    ws.page = if with_page { src["page"].as_object().cloned().unwrap() } else { new_sheet_page() };
    ws
}

pub fn new_sheet_page() -> Map<String, Value> {
    json!({"print_area": null, "landscape": false, "fit": false, "zoom": 100, "center_h": false,
           "center_v": false, "margins_in": [0.7, 0.7, 0.75, 0.75, 0.3, 0.3]})
    .as_object()
    .cloned()
    .unwrap()
}
