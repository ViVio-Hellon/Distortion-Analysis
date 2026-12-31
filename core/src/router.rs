//! 画面と API の振り分け(Python 版 app/__init__.py と app/routes/*.py と同じ経路・守り・応答の形)。
//!
//! デスクトップ版は窓の要求(app://)を、ブラウザ版は Axum が受けた要求を、どちらも `App::handle` に渡す。
//! 決まり:
//! - Host は 127.0.0.1 / localhost(デスクトップ版は app.localhost も)だけ
//! - `/api/` と `/report/` は起動ごとのトークン(X-Tool-Token か ?t=)が要る(/api/health・/api/alive は要らない)
//! - エラーは {"error": {"code", "message"}}。400=入力の誤り、409=他で変更済み、422=業務上できない

use crate::logs;
use serde_json::{json, Map, Value};
use std::collections::HashMap;
use std::sync::atomic::{AtomicI64, Ordering};
use std::sync::{Arc, Mutex};

pub const TOKEN_PREFIXES: [&str; 2] = ["/api/", "/report/"];
pub const OPEN_PATHS: [&str; 2] = ["/api/health", "/api/alive"];

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Transport {
    /// デスクトップ版(窓の中。ポートなし)
    Bridge,
    /// ブラウザ版(127.0.0.1 で待ち受け)
    Http,
}

#[derive(Clone, Debug)]
pub struct Req {
    pub method: String,
    pub path: String,
    pub query: String,
    pub headers: Vec<(String, String)>,
    pub body: Vec<u8>,
}

impl Req {
    pub fn header(&self, name: &str) -> Option<&str> {
        self.headers.iter().find(|(k, _)| k.eq_ignore_ascii_case(name)).map(|(_, v)| v.as_str())
    }
}

#[derive(Clone, Debug)]
pub struct Resp {
    pub status: u16,
    pub headers: Vec<(String, String)>,
    pub body: Vec<u8>,
}

impl Resp {
    pub fn new(status: u16, ctype: &str, body: Vec<u8>) -> Resp {
        Resp { status, headers: vec![("Content-Type".into(), ctype.into())], body }
    }
    pub fn json(status: u16, v: &Value) -> Resp {
        let mut text = crate::pyjson::dumps_sorted_compact(v);
        text.push('\n');
        Resp::new(status, "application/json", text.into_bytes())
    }
    pub fn html(status: u16, text: String) -> Resp {
        Resp::new(status, "text/html; charset=utf-8", text.into_bytes())
    }
    /// Werkzeug の redirect と同じ本文
    pub fn redirect(location: &str) -> Resp {
        let esc = html_escape(location);
        let body = format!(
            "<!doctype html>\n<html lang=en>\n<title>Redirecting...</title>\n<h1>Redirecting...</h1>\n<p>You should be redirected automatically to the target URL: <a href=\"{esc}\">{esc}</a>. If not, click the link.\n"
        );
        let mut r = Resp::html(302, body);
        r.headers.push(("Location".into(), location.into()));
        r
    }
    pub fn header(&self, name: &str) -> Option<&str> {
        self.headers.iter().find(|(k, _)| k.eq_ignore_ascii_case(name)).map(|(_, v)| v.as_str())
    }
    pub fn set_header(&mut self, name: &str, value: &str) {
        self.headers.retain(|(k, _)| !k.eq_ignore_ascii_case(name));
        self.headers.push((name.into(), value.into()));
    }
}

/// MarkupSafe と同じ書き換え(& < > " ')
pub fn html_escape(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for c in s.chars() {
        match c {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&#34;"),
            '\'' => out.push_str("&#39;"),
            c => out.push(c),
        }
    }
    out
}

/// 業務上の断り・入力の誤り(画面に {"error": …} で返す)
#[derive(Clone, Debug)]
pub struct ApiError {
    pub message: String,
    pub status: u16,
    pub code: String,
}

impl ApiError {
    pub fn new(message: impl Into<String>, status: u16, code: &str) -> ApiError {
        ApiError { message: message.into(), status, code: code.into() }
    }
    /// 422 refused(業務上できない)
    pub fn refused(message: impl Into<String>) -> ApiError {
        ApiError::new(message, 422, "refused")
    }
}

impl From<String> for ApiError {
    fn from(s: String) -> ApiError {
        ApiError::refused(s)
    }
}

pub type ApiResult = Result<Resp, ApiError>;

/// 要求の中身を読む部品(Flask の request.args / get_json と同じ読み方)
pub struct Ctx<'a> {
    pub req: &'a Req,
    pub args: Vec<(String, String)>,
    pub json: Option<Value>,
}

impl<'a> Ctx<'a> {
    pub fn new(req: &'a Req) -> Ctx<'a> {
        let args = parse_query(&req.query);
        let is_json = req.header("Content-Type").map(|c| c.contains("json")).unwrap_or(false);
        let json = if is_json || !req.body.is_empty() { serde_json::from_slice::<Value>(&req.body).ok() } else { None };
        Ctx { req, args, json }
    }
    pub fn arg_opt(&self, name: &str) -> Option<String> {
        if let Some((_, v)) = self.args.iter().find(|(k, _)| k == name) {
            return Some(v.clone());
        }
        match self.body().get(name) {
            None | Some(Value::Null) => None,
            Some(v) => Some(crate::pyval::py_str(v)),
        }
    }
    /// `arg(name, default)`
    pub fn arg(&self, name: &str, default: &str) -> String {
        self.arg_opt(name).unwrap_or_else(|| default.to_string())
    }
    /// `body()`(JSON の辞書でなければ空)
    pub fn body(&self) -> Map<String, Value> {
        match &self.json {
            Some(Value::Object(m)) => m.clone(),
            _ => Map::new(),
        }
    }
    pub fn body_get(&self, name: &str) -> Value {
        self.body().get(name).cloned().unwrap_or(Value::Null)
    }
    /// `flag(name, default)`
    pub fn flag(&self, name: &str, default: bool) -> bool {
        match self.args.iter().find(|(k, _)| k == name) {
            Some((_, v)) => matches!(v.as_str(), "1" | "true" | "on"),
            None => match self.body().get(name) {
                None | Some(Value::Null) => default,
                Some(Value::String(s)) => matches!(s.as_str(), "1" | "true" | "on"),
                Some(v) => crate::pyval::truthy(v),
            },
        }
    }
    /// `lot_args()`: folder, lot, plate, test(テスト材)
    pub fn lot_args(&self) -> (String, String, String, bool) {
        let b = self.body();
        let get = |k: &str| -> String {
            if let Some((_, v)) = self.args.iter().find(|(a, _)| a == k) {
                return v.clone();
            }
            match b.get(k) {
                None | Some(Value::Null) => String::new(),
                Some(v) if !crate::pyval::truthy(v) => String::new(),
                Some(v) => crate::pyval::py_str(v),
            }
        };
        let test = match self.args.iter().find(|(a, _)| a == "test") {
            Some((_, v)) => v.clone(),
            None => crate::pyval::py_str(b.get("test").unwrap_or(&Value::String("0".into()))),
        };
        (get("folder"), get("lot"), get("plate"), matches!(test.as_str(), "1" | "true" | "on" | "True"))
    }
}

/// `a=1&b=x+y` → [(a,1),(b,"x y")](同じ名前が並べば最初のものを使う)
pub fn parse_query(q: &str) -> Vec<(String, String)> {
    let dec = |s: &str| -> String {
        let s = s.replace('+', " ");
        percent_encoding::percent_decode_str(&s).decode_utf8_lossy().to_string()
    };
    q.split('&').filter(|p| !p.is_empty()).map(|p| match p.split_once('=') {
        Some((k, v)) => (dec(k), dec(v)),
        None => (dec(p), String::new()),
    }).collect()
}

/// 終了の頼み(画面の「終了」・--stop)を受ける相手
pub type StopFn = Arc<dyn Fn(&str) + Send + Sync>;

pub struct App {
    pub token: String,
    pub transport: Transport,
    pub busy: AtomicI64,
    pub allow_shutdown: bool,
    pub stop: Mutex<Option<StopFn>>,
    /// 画面の合図(画面番号 → (表に出ているか, 最後の時刻))。自動終了・未保存の判定に使う
    pub screens: Mutex<HashMap<String, crate::screens::ScreenBeat>>,
    pub mode: String,
}

impl App {
    pub fn new(token: Option<String>, transport: Transport) -> Arc<App> {
        let _ = crate::db::prepare();
        Arc::new(App {
            token: token.unwrap_or_else(new_token),
            transport,
            busy: AtomicI64::new(0),
            allow_shutdown: true,
            stop: Mutex::new(None),
            screens: Mutex::new(HashMap::new()),
            mode: if transport == Transport::Bridge { "desktop".into() } else { "browser".into() },
        })
    }

    pub fn set_stop(&self, f: StopFn) {
        *self.stop.lock().unwrap() = Some(f);
    }

    pub fn busy(&self) -> i64 {
        self.busy.load(Ordering::SeqCst)
    }

    /// 要求1件
    pub fn handle(&self, req: Req) -> Resp {
        let host = req.header("Host").unwrap_or("").split(':').next().unwrap_or("").to_string();
        let mut allowed = vec!["127.0.0.1", "localhost"];
        if self.transport == Transport::Bridge {
            allowed.push("app.localhost");
        }
        if !allowed.contains(&host.as_str()) {
            return forbidden();
        }
        let path = req.path.clone();
        let op_id = logs::new_op_id();
        let ctx = Ctx::new(&req);
        if TOKEN_PREFIXES.iter().any(|p| path.starts_with(p)) && !OPEN_PATHS.contains(&path.as_str()) {
            let tok = req.header("X-Tool-Token").map(|s| s.to_string()).or_else(|| ctx.args.iter().find(|(k, _)| k == "t").map(|(_, v)| v.clone()));
            if tok.as_deref() != Some(self.token.as_str()) {
                return Resp::json(401, &json!({"error": {"code": "token", "message": "この画面は無効になりました。画面を読み込み直してください。"}}));
            }
        }
        if !OPEN_PATHS.contains(&path.as_str()) {
            crate::screens::beat_any(self, req.header("X-Screen-Id").unwrap_or(""));
        }
        self.busy.fetch_add(1, Ordering::SeqCst);
        // 連携契約: 書き込みの途中は「処理中」(--stop が止めない)
        let _busy = (req.method == "POST" && !OPEN_PATHS.contains(&path.as_str()) && path != "/api/shutdown").then(crate::contract::Busy::start);
        let t0 = std::time::Instant::now();
        let logged = TOKEN_PREFIXES.iter().any(|p| path.starts_with(p)) && !crate::oplog::QUIET.contains(&path.as_str());
        let (name, is_op) = crate::oplog::op_name(&req.method, &path);
        if logged {
            let mut detail = Map::new();
            detail.insert("method".into(), json!(req.method));
            detail.insert("path".into(), json!(path));
            let args: Map<String, Value> = ctx.args.iter().map(|(k, v)| (k.clone(), json!(v))).collect();
            let brief_args = crate::oplog::brief(&Value::Object(args));
            if ctx.args.iter().any(|(k, _)| k != "t") || !ctx.args.is_empty() {
                detail.insert("args".into(), brief_args.clone());
            }
            if req.method == "POST" && !ctx.body().is_empty() {
                detail.insert("body".into(), crate::oplog::brief(&Value::Object(ctx.body())));
            }
            logs::begin_op(&name, Some(op_id.clone()), detail);
            let a = if ctx.args.is_empty() { String::new() } else { format!(" {}", crate::pyval::py_repr(&brief_args)) };
            logs::info("app", &format!("開始: {name} ({} {path}){a}", req.method));
        }
        let out = crate::routes::dispatch(self, &ctx);
        let mut resp = match out {
            Ok(r) => r,
            Err(e) => {
                logs::warn("app", &format!("断り(処理を中断しました) {path} {}「{}」", e.code, e.message));
                Resp::json(e.status, &json!({"error": {"code": e.code, "message": e.message}}))
            }
        };
        // 部品・API の置き方
        if path == "/api/plate/image" && (resp.status == 200 || resp.status == 304) {
        } else if path.starts_with("/api/") || path.starts_with("/report/") {
            resp.set_header("Cache-Control", "no-store");
        } else if resp.header("Cache-Control").is_none() {
            resp.set_header("Cache-Control", "no-cache");
        }
        self.busy.fetch_sub(1, Ordering::SeqCst);
        if logged {
            let sec = t0.elapsed().as_secs_f64();
            let (slow_w, slow) = logs::slow_label(sec);
            let result = if resp.status < 400 { "成功" } else if resp.status < 500 { "断り" } else { "エラー" };
            let level = if resp.status >= 500 { logs::Level::Error } else if slow_w { logs::Level::Warning } else { logs::Level::Info };
            logs::log(level, "app", &format!("終了: {name} → {} {result} ({sec:.2}秒){slow}", resp.status));
            if is_op {
                let op = logs::current_op();
                let mut f = Map::new();
                f.insert("op_id".into(), json!(op_id));
                f.insert("name".into(), json!(name));
                f.insert("method".into(), json!(req.method));
                f.insert("path".into(), json!(path));
                f.insert("status".into(), json!(resp.status));
                f.insert("result".into(), json!(result));
                f.insert("seconds".into(), json!(crate::pyval::round(sec, 3)));
                f.insert("message".into(), json!(""));
                f.insert("detail".into(), op.map(|o| Value::Object(o.detail)).unwrap_or(json!({})));
                logs::write_record("操作", f);
            }
            logs::end_op();
        }
        resp
    }
}

fn forbidden() -> Resp {
    Resp::html(
        403,
        "<!doctype html>\n<html lang=en>\n<title>403 Forbidden</title>\n<h1>Forbidden</h1>\n<p>You don&#39;t have the permission to access the requested resource. It is either read-protected or not readable by the server.</p>\n".into(),
    )
}

pub fn not_found() -> Resp {
    Resp::html(
        404,
        "<!doctype html>\n<html lang=en>\n<title>404 Not Found</title>\n<h1>Not Found</h1>\n<p>The requested URL was not found on the server. If you entered the URL manually please check your spelling and try again.</p>\n".into(),
    )
}

pub fn new_token() -> String {
    let mut b = [0u8; 32];
    getrandom::getrandom(&mut b).unwrap_or(());
    // secrets.token_urlsafe(32) と同じ字の種類(URL に使える base64)
    const T: &[u8] = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_";
    let mut out = String::new();
    let mut acc: u32 = 0;
    let mut bits = 0;
    for x in b {
        acc = (acc << 8) | x as u32;
        bits += 8;
        while bits >= 6 {
            bits -= 6;
            out.push(T[((acc >> bits) & 63) as usize] as char);
        }
    }
    if bits > 0 {
        out.push(T[((acc << (6 - bits)) & 63) as usize] as char);
    }
    out
}

pub fn hex_token(n: usize) -> String {
    let mut b = vec![0u8; n];
    getrandom::getrandom(&mut b).unwrap_or(());
    b.iter().map(|x| format!("{x:02x}")).collect()
}
