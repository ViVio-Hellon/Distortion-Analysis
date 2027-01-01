//! AIM検査データツール(exe は1つ。Python は使わない)
//!
//! ```text
//! AimInspectionTool.exe              デスクトップ版: 窓(WebView) ──app://localhost/…──▶ aim-core の振り分け(ポートを開かない)
//! AimInspectionTool.exe --browser    ブラウザ版(予備): 127.0.0.1 のポート0で待ち受けてブラウザで開く(Start.vbs / start.bat)
//! AimInspectionTool.exe --status [--text]   状態(連携契約 v1 §5)。0 = 使える / 2 = 準備中 / 1 = 動いていない
//! AimInspectionTool.exe --stop [--force]    停止(§6)。0 = 止めた / 3 = 処理中なので止めなかった / 1 = 失敗
//! … --launcher-protocol 1            ランチャー管理下(§2・§3)。標準出力に通知(JSON Lines)を書き、窓・ブラウザを自分で出さない
//! ```
//!
//! - **同時に動かさない**: デスクトップ版とブラウザ版、前の版(Python)とも同時には動かない
//! - 画面(HTML/CSS/JS)は `app/templates`・`app/static` を exe に埋め込んだもの。業務の処理は `core/`(aim-core)
//! - WebView2 が無い PC では、エラーの窓で止まらずにブラウザ版で開く
#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

use std::path::PathBuf;
use std::sync::atomic::{AtomicBool, AtomicU64, Ordering};
use std::sync::Arc;
use std::thread;
use std::time::Duration;

use aim_core::instance::{self, Outcome, BROWSER, DESKTOP};
use aim_core::router::{App, Req, Transport};
use aim_core::{app_config, contract, legacy, web};
use tauri::http::{Request, Response};
use tauri::{AppHandle, Manager, RunEvent, WebviewUrl, WebviewWindow, WebviewWindowBuilder, WindowEvent};
use tauri_plugin_dialog::{DialogExt, MessageDialogButtons, MessageDialogKind, MessageDialogResult};
use tauri_plugin_opener::OpenerExt;

const SCHEME: &str = "app";
const TITLE: &str = "AIM検査データツール";

/// 画面の宛先の頭。Windows(WebView2)は `http://<名前>.localhost`、ほかは `<名前>://localhost`
fn origin() -> String {
    if cfg!(windows) {
        format!("http://{SCHEME}.localhost")
    } else {
        format!("{SCHEME}://localhost")
    }
}

fn app_url(path: &str) -> tauri::Url {
    format!("{}{}", origin(), path).parse().expect("app url")
}

fn is_app_url(url: &tauri::Url) -> bool {
    url.as_str().starts_with(&origin())
}

/// exe のあるフォルダ(WebView2 の固定版を置く所)
fn exe_dir() -> PathBuf {
    std::env::current_exe().ok().and_then(|p| p.parent().map(|d| d.to_path_buf())).unwrap_or_else(|| PathBuf::from("."))
}

#[cfg(windows)]
fn stdout_missing() -> bool {
    #[link(name = "kernel32")]
    extern "system" {
        fn GetStdHandle(n: u32) -> *mut std::ffi::c_void;
    }
    let h = unsafe { GetStdHandle(-11i32 as u32) };
    h.is_null() || h as isize == -1
}

/// コンソールから起こされたとき(start.bat・--status)は、そのコンソールへ書けるようにする
fn attach_console() {
    #[cfg(windows)]
    unsafe {
        #[link(name = "kernel32")]
        extern "system" {
            fn AttachConsole(pid: u32) -> i32;
        }
        if stdout_missing() {
            AttachConsole(u32::MAX);
        }
    }
}

/// 窓がまだ無いときの知らせ。ランチャー管理下・AIM_TOOL_NO_DIALOG では出さない
fn notice(text: &str) {
    eprintln!("{text}");
    if contract::launcher() || std::env::var("AIM_TOOL_NO_DIALOG").map(|v| !v.trim().is_empty()).unwrap_or(false) {
        return;
    }
    #[cfg(windows)]
    unsafe {
        #[link(name = "user32")]
        extern "system" {
            fn MessageBoxW(hwnd: *mut std::ffi::c_void, text: *const u16, caption: *const u16, kind: u32) -> i32;
        }
        let t: Vec<u16> = text.encode_utf16().chain(std::iter::once(0)).collect();
        let c: Vec<u16> = TITLE.encode_utf16().chain(std::iter::once(0)).collect();
        MessageBoxW(std::ptr::null_mut(), t.as_ptr(), c.as_ptr(), 0x30);
    }
}

/// 同じモードでもう動いている: 動いている方の ready(reused)を出して 0 で終わる
fn reused(mode: &str) -> i32 {
    let s = contract::wait_ready(Duration::from_secs(30));
    match s.pid {
        Some(pid) if s.state != "starting" && s.state != "stopped" => {
            let mut extra = serde_json::json!({"reused": true});
            if mode == "browser" {
                extra["url"] = serde_json::json!(s.url);
            }
            contract::emit("ready", mode, pid, extra);
            0
        }
        _ => {
            contract::emit_error(mode, "internal", "もう動いている方の準備が終わりません。");
            1
        }
    }
}

fn refuse_old(mode: &str) -> Option<i32> {
    if legacy::old_version_running() {
        contract::emit_error(mode, "already_running_other_mode", legacy::OLD_RUNNING);
        notice(legacy::OLD_RUNNING);
        return Some(2);
    }
    None
}

/// ブラウザ版(Start.vbs / start.bat から。WebView2 の無い PC の予備)
fn run_browser(args: &[String]) -> i32 {
    let no_browser = args.iter().any(|a| a == "--no-browser");
    if let Some(code) = refuse_old("browser") {
        return code;
    }
    let (outcome, held) = instance::acquire(BROWSER, app_config::APP_ID);
    if outcome != Outcome::Go {
        let text = instance::message(BROWSER, outcome);
        aim_core::logs::warn("起動", &format!("起動しません: {text}"));
        if outcome == Outcome::DesktopRunning {
            if contract::launcher() {
                contract::emit_error("browser", "already_running_other_mode", text);
                return 2;
            }
            notice(text);
            return 2;
        }
        if contract::launcher() {
            return reused("browser");
        }
        let url = web::running_url();
        if !url.is_empty() && !no_browser {
            let _ = webbrowser::open(&url);
        } else {
            notice(text);
        }
        return 0;
    }
    let _held = held;
    contract::begin("browser");
    legacy::startup("ブラウザ版");
    let port = args.iter().position(|a| a == "--port").and_then(|i| args.get(i + 1)).and_then(|p| p.parse().ok());
    match web::run(port, !no_browser) {
        Ok(()) => 0,
        Err(e) => {
            contract::emit_error("browser", "bind_failed", &format!("ブラウザ版を始められませんでした: {e}"));
            contract::finish();
            notice(&format!("ブラウザ版を始められませんでした: {e}"));
            1
        }
    }
}

// ------------------------------------------------------------------
// WebView2 が無い PC
// ------------------------------------------------------------------

/// exe のフォルダの `WebView2\` に置いた固定版ランタイム(オフラインの PC 用)
fn bundled_webview2(root: &std::path::Path) -> Option<PathBuf> {
    let base = root.join("WebView2");
    if base.join("msedgewebview2.exe").is_file() {
        return Some(base);
    }
    for e in std::fs::read_dir(&base).ok()?.flatten() {
        if e.path().join("msedgewebview2.exe").is_file() {
            return Some(e.path());
        }
    }
    None
}

fn webview_ready() -> bool {
    if tauri::webview_version().is_ok() {
        return true;
    }
    if let Some(dir) = bundled_webview2(&exe_dir()) {
        std::env::set_var("WEBVIEW2_BROWSER_EXECUTABLE_FOLDER", &dir);
        return tauri::webview_version().is_ok();
    }
    false
}

// ------------------------------------------------------------------
// 窓
// ------------------------------------------------------------------

static WINDOWS: AtomicU64 = AtomicU64::new(1);

/// 帳票などを別の窓で開く。`url` はアプリの中の経路だけ受ける
#[tauri::command]
async fn open_window(app: AppHandle, url: String, title: Option<String>) -> Result<(), String> {
    if !url.starts_with('/') || url.starts_with("//") {
        return Err("アプリの中の経路だけ開けます".into());
    }
    let label = format!("report-{}", WINDOWS.fetch_add(1, Ordering::SeqCst));
    WebviewWindowBuilder::new(&app, label, WebviewUrl::External(app_url(&url)))
        .title(title.unwrap_or_else(|| TITLE.to_string()))
        .inner_size(1100.0, 900.0)
        .disable_drag_drop_handler()
        .build()
        .map(|_| ())
        .map_err(|e| format!("窓を開けませんでした: {e}"))
}

#[tauri::command]
fn close_window(window: WebviewWindow) {
    let _ = window.close();
}

/// 社内サイトなど、アプリの外のページを既定のブラウザで開く
#[tauri::command]
fn open_external(app: AppHandle, url: String) -> Result<(), String> {
    if !(url.starts_with("http://") || url.starts_with("https://")) {
        return Err("http(s) のアドレスだけ開けます".into());
    }
    app.opener().open_url(url, None::<&str>).map_err(|e| e.to_string())
}

fn to_req(request: &Request<Vec<u8>>) -> Req {
    let mut headers: Vec<(String, String)> = request.headers().iter().filter_map(|(k, v)| Some((k.as_str().to_string(), v.to_str().ok()?.to_string()))).filter(|(k, _)| !k.eq_ignore_ascii_case("host")).collect();
    // 窓からの要求には Host が付かない。宛先から補う(振り分けは Host の無い要求を断る)
    headers.push(("Host".into(), request.uri().host().unwrap_or("app.localhost").to_string()));
    Req {
        method: request.method().as_str().to_string(),
        path: request.uri().path().to_string(),
        query: request.uri().query().unwrap_or("").to_string(),
        headers,
        body: request.body().clone(),
    }
}

/// 画面の移り先(302 など)は、WebView が独自の宛先ではたどらない(「Redirecting...」のまま止まる)。
/// 移り先へ自分で移るページに替える。移り先はアプリの中だけ
fn moving_to(target: &str) -> String {
    let t = if target.starts_with('/') && !target.starts_with("//") { target } else { "/lots" };
    let js = serde_json::to_string(t).unwrap_or_else(|_| "\"/lots\"".into()).replace('<', "\\u003c");
    format!("<!doctype html><html lang=\"ja\"><head><meta charset=\"utf-8\"><title>{TITLE}</title></head><body><script>location.replace({js});</script></body></html>")
}

fn respond(app: &App, request: Request<Vec<u8>>) -> Response<Vec<u8>> {
    let mut reply = app.handle(to_req(&request));
    if (300..400).contains(&reply.status) && reply.status != 304 {
        let to = reply.header("Location").unwrap_or("/lots").to_string();
        reply = aim_core::router::Resp::html(200, moving_to(&to));
        reply.set_header("Cache-Control", "no-store");
    }
    let mut b = Response::builder().status(reply.status);
    for (k, v) in &reply.headers {
        b = b.header(k.as_str(), v.as_str());
    }
    b.body(reply.body).unwrap()
}

static CONFIRMING: AtomicBool = AtomicBool::new(false);
const QUIT_YES: &str = "終了する";
const QUIT_NO: &str = "やめる";

fn chose_quit(answer: &MessageDialogResult) -> bool {
    match answer {
        MessageDialogResult::Custom(label) => label == QUIT_YES,
        MessageDialogResult::Ok => true,
        _ => false,
    }
}

fn shutdown_req(app: &App, force: bool) -> u16 {
    let host = if cfg!(windows) { "app.localhost" } else { "localhost" };
    let body = if force { br#"{"force": true}"#.to_vec() } else { b"{}".to_vec() };
    app.handle(Req {
        method: "POST".into(),
        path: "/api/shutdown".into(),
        query: String::new(),
        headers: vec![("Host".into(), host.into()), ("X-Tool-Token".into(), app.token.clone()), ("X-Screen-Id".into(), "window".into()), ("Content-Type".into(), "application/json".into())],
        body,
    })
    .status
}

/// いちばん大きい窓の × : 画面の「終了」と同じ確認を通る(処理中の操作があれば訊く)
fn confirm_close(handle: AppHandle, app: Arc<App>) {
    if CONFIRMING.swap(true, Ordering::SeqCst) {
        if let Some(w) = handle.get_webview_window("main") {
            let _ = w.unminimize();
            let _ = w.set_focus();
        }
        return;
    }
    thread::spawn(move || {
        if shutdown_req(&app, false) == 409 {
            let answer = handle
                .dialog()
                .message("処理中の操作があります。終わるのを待ってから終了してください。\n中断して終了しますか?")
                .title(TITLE)
                .kind(MessageDialogKind::Warning)
                .buttons(MessageDialogButtons::OkCancelCustom(QUIT_YES.into(), QUIT_NO.into()))
                .blocking_show_with_result();
            if chose_quit(&answer) {
                shutdown_req(&app, true);
                handle.exit(0);
            } else {
                CONFIRMING.store(false, Ordering::SeqCst);
            }
        } else {
            handle.exit(0);
        }
    });
}

fn run_desktop() {
    if cfg!(windows) && !webview_ready() && !contract::launcher() {
        // WebView2 が無い(オフラインで入れられない PC など): ブラウザ版で開く
        aim_core::logs::warn("起動", "WebView2 が無いので、ブラウザ版で開きます");
        let args: Vec<String> = vec!["--browser".into()];
        std::process::exit(run_browser(&args));
    }
    if let Some(code) = refuse_old("desktop") {
        std::process::exit(code);
    }
    let (outcome, held) = instance::acquire(DESKTOP, app_config::APP_ID);
    if outcome == Outcome::BrowserRunning {
        let text = instance::message(DESKTOP, outcome);
        contract::emit_error("desktop", "already_running_other_mode", text);
        notice(text);
        std::process::exit(2);
    }
    if outcome == Outcome::DesktopRunning && contract::launcher() {
        std::process::exit(reused("desktop"));
    }
    let _held = held;
    if outcome == Outcome::Go {
        contract::begin("desktop");
        legacy::startup("デスクトップ版");
    }
    let app = App::new(Some(aim_core::router::new_token()), Transport::Bridge);
    let for_protocol = app.clone();
    let for_close = app.clone();
    let for_setup = app.clone();

    let tapp = tauri::Builder::default()
        .plugin(tauri_plugin_single_instance::init(|app, _args, _cwd| {
            if let Some(w) = app.get_webview_window("main") {
                let _ = w.unminimize();
                let _ = w.show();
                let _ = w.set_focus();
            }
        }))
        .plugin(tauri_plugin_dialog::init())
        .plugin(tauri_plugin_opener::init())
        .register_asynchronous_uri_scheme_protocol(SCHEME, move |_ctx, request, responder| {
            let app = for_protocol.clone();
            thread::spawn(move || responder.respond(respond(&app, request)));
        })
        .invoke_handler(tauri::generate_handler![open_window, close_window, open_external])
        .on_window_event(move |window, event| {
            if let WindowEvent::CloseRequested { api, .. } = event {
                if window.label() == "main" {
                    api.prevent_close();
                    confirm_close(window.app_handle().clone(), for_close.clone());
                }
            }
        })
        .setup(move |tauri_app| {
            if outcome == Outcome::DesktopRunning {
                notice("AIM検査データツールはもう開いています。開いている窓を使ってください。");
                std::process::exit(0);
            }
            let h1 = tauri_app.handle().clone();
            contract::set_exit_hook(move || h1.exit(0));
            let h2 = tauri_app.handle().clone();
            for_setup.set_stop(Arc::new(move |_why: &str| {
                let h = h2.clone();
                thread::spawn(move || {
                    thread::sleep(Duration::from_millis(500));
                    h.exit(0);
                });
            }));
            WebviewWindowBuilder::new(tauri_app, "main", WebviewUrl::External(app_url("/")))
                .title(TITLE)
                .inner_size(1440.0, 900.0)
                .min_inner_size(1024.0, 680.0)
                .center()
                .disable_drag_drop_handler()
                .on_navigation(is_app_url)
                .build()?;
            Ok(())
        })
        .build(tauri::generate_context!())
        .expect("アプリを組み立てられませんでした");

    tapp.run(move |_app, event| {
        if let RunEvent::Exit = event {
            contract::finish();
            aim_core::logs::info("起動", "終了しました");
        }
    });
}

fn main() {
    let args: Vec<String> = std::env::args().skip(1).collect();
    let has = |f: &str| args.iter().any(|a| a == f);
    let launcher = args.iter().position(|a| a == "--launcher-protocol").and_then(|i| args.get(i + 1)).map(|v| v == "1").unwrap_or(false);
    contract::set_launcher(launcher);
    if has("--console") || has("--version") || has("--status") || has("--stop") || has("--browser") {
        attach_console();
    }
    if has("--version") {
        contract::out_line(&format!("{TITLE} {}", app_config::VERSION));
        return;
    }
    if has("--status") {
        let (line, code) = contract::status(has("--text"));
        contract::out_line(&line);
        std::process::exit(code);
    }
    if has("--stop") {
        let (line, code) = contract::stop(has("--force"));
        contract::out_line(&line);
        std::process::exit(code);
    }
    if has("--browser") {
        std::process::exit(run_browser(&args));
    }
    run_desktop();
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn 画面の宛先はosで決まる() {
        assert!(is_app_url(&app_url("/lots")));
        assert!(!is_app_url(&"https://example.com/".parse().unwrap()));
    }

    #[test]
    fn 窓からの要求は宛先をhostにして渡す() {
        for (uri, host) in [("http://app.localhost/lots?a=1", "app.localhost"), ("app://localhost/lots?a=1", "localhost")] {
            let r = to_req(&Request::builder().uri(uri).body(Vec::new()).unwrap());
            assert_eq!((r.header("Host"), r.path.as_str(), r.query.as_str()), (Some(host), "/lots", "a=1"));
        }
    }

    #[test]
    fn 移り先はアプリの中だけ() {
        assert!(moving_to("/lots?x=1").contains(r#"location.replace("/lots?x=1")"#));
        assert!(moving_to("//evil.example/").contains(r#"location.replace("/lots")"#));
        assert_eq!(moving_to("/a</script>").matches("</script>").count(), 1);
    }

    #[test]
    fn 終了の確かめは終了するを押したときだけ終わる() {
        assert!(chose_quit(&MessageDialogResult::Custom(QUIT_YES.into())));
        assert!(!chose_quit(&MessageDialogResult::Custom(QUIT_NO.into())));
        assert!(!chose_quit(&MessageDialogResult::Cancel));
    }

    #[test]
    fn ツールのフォルダのwebview2を見つける() {
        let dir = tempfile::tempdir().unwrap();
        assert!(bundled_webview2(dir.path()).is_none());
        let inner = dir.path().join("WebView2").join("Microsoft.WebView2.FixedVersionRuntime.130.0.2849.80.x64");
        std::fs::create_dir_all(&inner).unwrap();
        std::fs::write(inner.join("msedgewebview2.exe"), b"").unwrap();
        assert_eq!(bundled_webview2(dir.path()), Some(inner));
    }
}
