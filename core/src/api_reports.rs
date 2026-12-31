//! 印刷ページと「Excelで保存」(Python 版 app/routes/reports.py と同じ)。

use crate::router::{ApiError, ApiResult, Ctx, Resp};
use once_cell::sync::Lazy;
use regex::Regex;
use serde_json::json;

static SAFE: Lazy<Regex> = Lazy::new(|| Regex::new(r#"[\\/:*?"<>|\s]+"#).unwrap());

pub fn safe(name: &str) -> String {
    let s = SAFE.replace_all(name, "_").trim_matches('_').to_string();
    if s.is_empty() {
        "noname".into()
    } else {
        s
    }
}

pub fn excel_path(kind: &str, filename: &str) -> Result<String, ApiError> {
    let base = crate::settings::get_str("excel_output_dir");
    if base.is_empty() {
        return Err(ApiError::new("設定の「帳票・日報などのExcel保存先」が空です", 422, "no_output_dir"));
    }
    if !crate::reach::reachable(&base) {
        return Err(ApiError::new(format!("Excel保存先({base})に届きません。ネットワークか設定を確かめてください。"), 503, "unreachable"));
    }
    Ok(crate::pypath::join_all(&[&base, kind, &format!("{}.xlsx", safe(filename))]))
}

pub fn html(s: String) -> Resp {
    Resp::new(200, "text/html; charset=utf-8", s.into_bytes())
}

pub fn save_wb(wb: &crate::xlsx::Workbook, path: &str) -> ApiResult {
    wb.save(path).map_err(|e| ApiError::new(format!("保存できませんでした: {path}({})", crate::pyerr::os_error(&e, path)), 422, "os_error"))?;
    Ok(Resp::json(200, &json!({"path": path, "message": format!("保存しました: {path}")})))
}

pub fn dispatch(ctx: &Ctx) -> Option<ApiResult> {
    let r = match (ctx.req.method.as_str(), ctx.req.path.as_str()) {
        ("GET", "/report/hizumi") => hizumi(ctx, false),
        ("POST", "/api/excel/hizumi") => hizumi(ctx, true),
        _ => return None,
    };
    Some(r)
}

fn hizumi(ctx: &Ctx, excel: bool) -> ApiResult {
    let (f, l, p, t) = ctx.lot_args();
    let d = crate::analysis::analysis_for_print(&f, &l, &p, t, ctx.flag("anomaly", true))?;
    let kind = ctx.arg("kind", "main");
    let res = if kind == "main" || kind == "hizumi" { d.hizumi.as_ref() } else { None };
    let it = if kind == "main" || kind == "itaatsu" { d.itaatsu.as_ref() } else { None };
    if res.is_none() && it.is_none() {
        return Err(ApiError::refused("対象のデータがありません。"));
    }
    if !excel {
        let marks = ctx.arg("marks", "");
        return Ok(html(crate::hizumi_sheet::print_page(&d.label, res, it, if marks.is_empty() { None } else { Some(&marks) })));
    }
    let wb = crate::hizumi_sheet::to_workbook(&d.label, res, it);
    let lot8 = d.lot.lot8().trim().to_string();
    let path = excel_path("HIZUMI", &format!("{}_{lot8}_{p}", crate::clock::now().format("%Y%m%d_%H%M")))?;
    save_wb(&wb, &path)
}
