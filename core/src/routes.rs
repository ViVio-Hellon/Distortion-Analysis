//! 経路 → 処理(Python 版 app/routes/*.py の 56 経路と同じ)。

use crate::router::{ApiError, ApiResult, App, Ctx, Resp};
use serde_json::{json, Value};

/// まだ Rust に移していない経路(見本との比べで数える)
fn not_yet(ctx: &Ctx) -> ApiResult {
    Err(ApiError::new(format!("まだ移していません: {} {}", ctx.req.method, ctx.req.path), 501, "not_implemented"))
}

pub fn dispatch(app: &App, ctx: &Ctx) -> ApiResult {
    let m = ctx.req.method.as_str();
    let p = ctx.req.path.as_str();
    if m == "GET" && p.starts_with("/static/") {
        return Ok(crate::pages::static_file(p));
    }
    match (m, p) {
        // ---- 死活・終了 ----
        ("GET", "/api/health") => Ok(health(app)),
        ("POST", "/api/alive") => Ok(alive(app, ctx)),
        ("POST", "/api/shutdown") => Ok(shutdown(app, ctx)),
        // ---- 画面 ----
        ("GET", "/") => Ok(Resp::redirect("/lots")),
        ("GET", "/diag") => Ok(crate::pages::diag(app)),
        ("GET", "/viewer/embed") => Ok(crate::pages::viewer_embed(ctx)),
        // ---- 設定・フォルダ ----
        ("GET", "/api/ui-state") => Ok(ui_state_get()),
        ("POST", "/api/ui-state") => Ok(ui_state_set(ctx)),
        ("GET", "/api/settings") => settings_get(),
        ("POST", "/api/settings") => settings_save(ctx),
        ("GET", "/api/fs/list") => fs_list(ctx),
        // ---- 業務(機能ごと) ----
        _ if p.starts_with("/api/") || p.starts_with("/report/") => crate::api::dispatch(app, ctx).unwrap_or_else(|| not_yet(ctx)),
        ("GET", _) if !p[1..].contains('/') && p.len() > 1 => Ok(crate::pages::page(app, &p[1..])),
        _ => Ok(crate::router::not_found()),
    }
}

pub fn ok(v: Value) -> ApiResult {
    Ok(Resp::json(200, &v))
}

fn health(_app: &App) -> Resp {
    Resp::json(
        200,
        &json!({"app_id": crate::config::app_id(), "version": crate::config::version(), "pid": std::process::id(),
                "uptime_sec": crate::control_started().elapsed().as_secs(), "ready": true}),
    )
}

/// ツールのフォルダの版(exe を入れ替えたのに古い版が動いたまま、を画面で知らせる)
fn file_version() -> String {
    std::fs::read_to_string(crate::config::base_dir().join("config").join("app.json"))
        .ok()
        .and_then(|t| serde_json::from_str::<Value>(&t).ok())
        .and_then(|v| v.get("version").and_then(|x| x.as_str()).map(|s| s.to_string()))
        .unwrap_or_else(crate::config::version)
}

fn alive(app: &App, ctx: &Ctx) -> Resp {
    let b = ctx.body();
    let mut out = json!({"ok": true, "watching": false, "version": crate::config::version(), "file_version": file_version()});
    if let Some(tok) = ctx.req.header("X-Tool-Token") {
        out["token_ok"] = json!(tok == app.token);
    }
    let screen = b.get("screen_id").map(crate::pyval::py_str).unwrap_or_default();
    if app.mode == "browser" {
        out["watching"] = json!(true);
        let truthy = |k: &str| b.get(k).map(crate::pyval::truthy).unwrap_or(false);
        if truthy("leaving") {
            crate::screens::beat(app, &screen, None, true);
        } else if truthy("resumed") {
            crate::screens::beat(app, &screen, Some(b.get("visible") != Some(&Value::Bool(false))), false);
        } else if b.get("visible") == Some(&Value::Bool(false)) {
            crate::screens::beat(app, &screen, Some(false), false);
        } else {
            crate::screens::beat(app, &screen, if crate::pyval::truthy(b.get("visible").unwrap_or(&Value::Null)) { Some(true) } else { None }, false);
        }
        if let Some(d) = b.get("dirty") {
            if let Some(s) = app.screens.lock().unwrap().get_mut(&screen) {
                s.dirty = crate::pyval::truthy(d);
            }
        }
    }
    // 連携契約: 画面ごとの「保存していない変更」・閉じた・表か裏か。届く順番が入れ替わるので、画面の付けた番号で決める
    let yes = |k: &str| b.get(k).map(crate::pyval::truthy).unwrap_or(false);
    let hidden = b.get("visible") == Some(&Value::Bool(false));
    let page = b.get("page_id").and_then(|v| v.as_str()).unwrap_or(&screen);
    crate::contract::client_report(page, b.get("seq").and_then(|v| v.as_u64()), yes("dirty"), yes("leaving"), hidden);
    Resp::json(200, &out)
}

fn shutdown(app: &App, ctx: &Ctx) -> Resp {
    let force = ctx.body().get("force").map(crate::pyval::truthy).unwrap_or(false);
    let others = app.busy() - 1;
    if others > 0 && !force {
        return Resp::json(409, &json!({"error": {"code": "busy", "message": "処理中の操作があります。終わるのを待ってから終了してください。"}}));
    }
    if !app.allow_shutdown || std::env::var("AIM_TOOL_NO_SHUTDOWN").is_ok() {
        return Resp::json(200, &json!({"ok": true, "stopped": false}));
    }
    crate::logs::info("system", &format!("終了の要求を受け付けました(force={})", if force { "True" } else { "False" }));
    let reason = if ctx.req.header("X-Screen-Id").is_none() { "古い版の入れ替え・stop.bat" } else { "画面の「終了」" };
    if let Some(stop) = app.stop.lock().unwrap().clone() {
        let reason = reason.to_string();
        std::thread::spawn(move || {
            std::thread::sleep(std::time::Duration::from_millis(500));
            stop(&reason);
        });
    }
    Resp::json(200, &json!({"ok": true, "stopped": true}))
}

fn log_state() -> Value {
    let today = crate::clock::today();
    json!({"dir": crate::logs::log_dir().display().to_string(), "local": crate::logs::local_dir().display().to_string(),
           "why": crate::logs::fallback_why(), "files": [crate::logs::day_log_name(today), crate::logs::record_log_name(today)]})
}

fn settings_get() -> ApiResult {
    ok(json!({"fields": crate::settings::describe(), "data_dir": crate::config::data_dir().display().to_string(), "log": log_state()}))
}

fn settings_save(ctx: &Ctx) -> ApiResult {
    let values = ctx.body().get("values").and_then(|v| v.as_object().cloned()).unwrap_or_default();
    crate::settings::save(&values).map_err(|e| ApiError::new(e, 400, "bad_value"))?;
    let log = log_state();
    let mut msg = "設定を保存しました".to_string();
    if log["why"].as_str().map(|s| !s.is_empty()).unwrap_or(false) {
        msg.push_str("。ログの出力パスに書けないので、この端末に書きます");
    }
    ok(json!({"fields": crate::settings::describe(), "message": msg, "log": log}))
}

fn fs_list(ctx: &Ctx) -> ApiResult {
    let path = ctx.arg("path", "");
    let exts: Vec<String> = ctx.arg("ext", "").split(',').filter(|e| !e.is_empty()).map(|e| e.to_lowercase()).collect();
    if path.is_empty() {
        let roots: Vec<String> = if cfg!(windows) {
            (b'A'..=b'Z').map(|d| format!("{}:\\", d as char)).filter(|r| crate::reach::reachable_t(r, 1.0)).collect()
        } else {
            vec!["/".into()]
        };
        return ok(json!({"path": "", "parent": "", "dirs": roots, "files": []}));
    }
    if !crate::reach::reachable(&path) {
        return Err(ApiError::new(format!("フォルダに届きません: {path}(ネットワークを確かめてください)"), 503, "unreachable"));
    }
    let pp = std::path::Path::new(&path);
    if !pp.is_dir() {
        return Err(ApiError::new(format!("フォルダが見つかりません: {path}"), 404, "not_found"));
    }
    let mut names: Vec<String> = std::fs::read_dir(pp)
        .map_err(|e| ApiError::new(format!("フォルダを開けません: {e}"), 422, "os_error"))?
        .flatten()
        .map(|e| e.file_name().to_string_lossy().to_string())
        .collect();
    names.sort();
    let (mut dirs, mut files) = (Vec::new(), Vec::new());
    for name in names.into_iter().take(500) {
        let p = pp.join(&name);
        if p.is_dir() {
            dirs.push(name);
        } else if !exts.is_empty() && exts.iter().any(|e| name.to_lowercase().ends_with(e.as_str())) {
            files.push(name);
        }
    }
    let trimmed = path.trim_end_matches(['\\', '/']);
    let head: String = path.chars().take(3).collect();
    let parent = if trimmed != head { crate::pypath::dirname(trimmed) } else { String::new() };
    ok(json!({"path": path, "parent": parent, "dirs": dirs, "files": files}))
}

/// 画面の覚え(localStorage の "aim." の値)。ブラウザ版はポートが毎回変わり localStorage が消えるため、DB にも置く
const UI_STATE: &str = "ui_state";

fn ui_values(conn: &rusqlite::Connection) -> rusqlite::Result<serde_json::Map<String, Value>> {
    Ok(crate::db::get_meta(conn, UI_STATE)?.and_then(|t| serde_json::from_str::<Value>(&t).ok()).and_then(|v| v.as_object().cloned()).unwrap_or_default())
}

fn ui_state_get() -> Resp {
    match crate::db::reading(ui_values) {
        Ok(v) => Resp::json(200, &json!({"values": v})),
        Err(e) => Resp::json(500, &json!({"error": {"code": "unexpected", "message": format!("処理中にエラーが起きました。{e}")}})),
    }
}

fn ui_state_set(ctx: &Ctx) -> Resp {
    let key = ctx.body_get("key");
    let key = if crate::pyval::truthy(&key) { crate::pyval::py_str(&key) } else { String::new() };
    let value = ctx.body_get("value");
    let ok_value = match &value {
        Value::Null => true,
        Value::String(s) => s.chars().count() <= 20000,
        _ => false,
    };
    if !key.starts_with("aim.") || key.chars().count() > 64 || !ok_value {
        return Resp::json(400, &json!({"error": {"code": "bad_value", "message": "覚えておく値が正しくありません"}}));
    }
    let r = crate::db::write(|conn| {
        let mut v = ui_values(conn)?;
        if value.is_null() {
            v.shift_remove(&key);
        } else {
            v.insert(key.clone(), value.clone());
        }
        crate::db::set_meta(conn, UI_STATE, &crate::pyjson::dumps(&Value::Object(v)))
    });
    match r {
        Ok(()) => Resp::json(200, &json!({"ok": true})),
        Err(_) => Resp::json(500, &json!({"error": {"code": "unexpected", "message": "処理中にエラーが起きました。"}})),
    }
}
