//! ブラウザ版の待ち受け(Axum・127.0.0.1 のポート0だけ)。中身は `router::App::handle` に渡すだけ。
//!
//! 起動中の URL は `runtime\browser.json` と `runtime\state.json` に書き、2つ目のブラウザ版はそこを開くだけで終わる。

use std::net::SocketAddr;
use std::sync::Arc;

use axum::body::{to_bytes, Body};
use axum::extract::Request;
use axum::http::{HeaderName, HeaderValue, Response, StatusCode};
use axum::Router;
use serde_json::json;

use crate::router::{App, Req, Transport};

pub const BODY_LIMIT: usize = 64 * 1024 * 1024;

pub fn runtime_file() -> std::path::PathBuf {
    crate::app_config::local_dir("runtime").join("browser.json")
}

async fn serve_one(app: Arc<App>, req: Request) -> Response<Body> {
    let method = req.method().as_str().to_string();
    let path = req.uri().path().to_string();
    let query = req.uri().query().unwrap_or("").to_string();
    let headers: Vec<(String, String)> = req.headers().iter().filter_map(|(k, v)| Some((k.as_str().to_string(), v.to_str().ok()?.to_string()))).collect();
    let body = match to_bytes(req.into_body(), BODY_LIMIT).await {
        Ok(b) => b.to_vec(),
        Err(_) => return Response::builder().status(StatusCode::PAYLOAD_TOO_LARGE).body(Body::from("大きすぎます")).unwrap(),
    };
    let reply = tokio::task::spawn_blocking(move || app.handle(Req { method, path, query, headers, body })).await;
    let reply = match reply {
        Ok(r) => r,
        Err(e) => crate::router::Resp::new(500, "text/plain; charset=utf-8", e.to_string().into_bytes()),
    };
    let mut b = Response::builder().status(StatusCode::from_u16(reply.status).unwrap_or(StatusCode::INTERNAL_SERVER_ERROR));
    for (k, v) in &reply.headers {
        if let (Ok(k), Ok(v)) = (HeaderName::try_from(k.as_str()), HeaderValue::from_str(v)) {
            b = b.header(k, v);
        }
    }
    b.body(Body::from(reply.body)).unwrap()
}

/// 待ち受けを作る。port = None ならポート0(OS が選ぶ)。Some(n) は試験用
pub async fn bind(port: Option<u16>) -> std::io::Result<tokio::net::TcpListener> {
    tokio::net::TcpListener::bind((crate::app_config::HOST, port.unwrap_or(0))).await
}

/// ブラウザ版を動かす(止まるまで戻らない)
pub fn run(port: Option<u16>, open_browser: bool) -> Result<(), String> {
    let rt = tokio::runtime::Builder::new_multi_thread().enable_all().build().map_err(|e| e.to_string())?;
    rt.block_on(async move {
        let listener = bind(port).await.map_err(|e| {
            crate::logs::error("起動", &format!("待ち受けを始められません: {e}"));
            e.to_string()
        })?;
        let actual = listener.local_addr().map_err(|e| e.to_string())?.port();
        let app = App::new(Some(crate::router::new_token()), Transport::Http);
        let stop = Arc::new(tokio::sync::Notify::new());
        let s1 = stop.clone();
        app.set_stop(Arc::new(move |_why: &str| s1.notify_one()));
        let s2 = stop.clone();
        crate::contract::set_exit_hook(move || s2.notify_one());
        let url = format!("http://{}:{}/", crate::app_config::HOST, actual);
        let _ = std::fs::write(runtime_file(), crate::pyjson::dumps(&json!({"url": url})));
        crate::logs::info("起動", &format!("ブラウザ版の待ち受けを始めました: {url}{}", if crate::contract::launcher() { "(ランチャー管理下)" } else { "" }));
        crate::contract::ready_browser(&url);
        if !crate::contract::launcher() {
            crate::contract::out_line(&url);
            if open_browser {
                let _ = webbrowser::open(&url);
            }
        }
        let a = app.clone();
        let router = Router::new().fallback(move |req: Request| serve_one(a.clone(), req));
        let served = axum::serve(listener, router.into_make_service_with_connect_info::<SocketAddr>())
            .with_graceful_shutdown(async move {
                tokio::select! {
                    _ = tokio::signal::ctrl_c() => {}
                    _ = stop.notified() => {}
                }
            })
            .await;
        let _ = std::fs::remove_file(runtime_file());
        crate::contract::finish();
        crate::logs::info("起動", "終了しました");
        served.map_err(|e| e.to_string())
    })
}

/// 動いているブラウザ版の URL(runtime\browser.json)
pub fn running_url() -> String {
    std::fs::read_to_string(runtime_file())
        .ok()
        .and_then(|t| serde_json::from_str::<serde_json::Value>(&t).ok())
        .and_then(|v| v.get("url").and_then(|u| u.as_str()).map(str::to_string))
        .unwrap_or_default()
}
