//! 業務の API(機能ごとのファイルへ振り分ける)。まだ移していない経路は None。

use crate::router::{ApiResult, App, Ctx, Resp};
use serde_json::json;

pub fn dispatch(app: &App, ctx: &Ctx) -> Option<ApiResult> {
    let m = ctx.req.method.as_str();
    let p = ctx.req.path.as_str();
    let r = match (m, p) {
        ("GET", "/api/lots") => lots(ctx),
        ("GET", "/api/lot") => {
            let (f, l, _p, t) = ctx.lot_args();
            crate::lot::lot_detail(&f, &l, t).map(|v| Resp::json(200, &v))
        }
        ("GET", "/api/plate") => {
            let (f, l, pl, t) = ctx.lot_args();
            crate::lot::plate_detail(&f, &l, &pl, t).map(|v| Resp::json(200, &v))
        }
        ("GET", "/api/plate/images") => {
            let (f, l, pl, t) = ctx.lot_args();
            crate::lot::plate_images(&f, &l, &pl, t).map(|v| Resp::json(200, &v))
        }
        ("GET", "/api/plate/image") => plate_image(ctx),
        ("GET", "/api/progress") => {
            let (f, l, pl, t) = ctx.lot_args();
            crate::lot::progress(&f, &l, &pl, t).map(|v| Resp::json(200, &v))
        }
        ("GET", "/api/jyouban/raw") => {
            let (f, l, pl, t) = ctx.lot_args();
            crate::lot::jyouban_text(&f, &l, &pl, t).map(|s| Resp::new(200, "text/plain; charset=utf-8", s.into_bytes()))
        }
        ("POST", "/api/analysis/main") => an(ctx, crate::analysis::main_extract),
        ("POST", "/api/analysis/auto") => an(ctx, crate::analysis::auto_view),
        ("POST", "/api/analysis/hizumi") => an(ctx, crate::analysis::hizumi_only),
        ("POST", "/api/analysis/itaatsu") => {
            let (f, l, pl, t) = ctx.lot_args();
            crate::analysis::itaatsu_only(&f, &l, &pl, t).map(|v| Resp::json(200, &v))
        }
        _ => return crate::api_got::dispatch(ctx).or_else(|| crate::api_calib::dispatch(ctx)).or_else(|| crate::report::dispatch(ctx)).or_else(|| crate::shikake_service::dispatch(ctx)).or_else(|| crate::hyoudai_service::dispatch(ctx)).or_else(|| crate::api_reports::dispatch(ctx)).or_else(|| crate::api_more::dispatch(app, ctx)),
    };
    Some(r)
}

fn lots(ctx: &Ctx) -> ApiResult {
    Ok(Resp::json(200, &json!({"lots": crate::lot::lots(ctx.flag("test", false))?})))
}

fn plate_image(ctx: &Ctx) -> ApiResult {
    let (f, l, pl, t) = ctx.lot_args();
    let (path, mime) = crate::lot::plate_image_file(&f, &l, &pl, t, &ctx.arg("name", ""))?;
    let data = std::fs::read(&path).map_err(|e| crate::router::ApiError::refused(e.to_string()))?;
    let mut r = Resp::new(200, &mime, data);
    r.set_header("Cache-Control", "private, max-age=3600");
    Ok(r)
}

type AnFn = fn(&str, &str, &str, bool, bool) -> Result<serde_json::Value, crate::router::ApiError>;

fn an(ctx: &Ctx, f: AnFn) -> ApiResult {
    let (fo, l, pl, t) = ctx.lot_args();
    f(&fo, &l, &pl, t, ctx.flag("anomaly", true)).map(|v| Resp::json(200, &v))
}
