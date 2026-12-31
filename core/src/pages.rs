//! 画面(HTML)・部品(static)・診断ページ(Python 版 app/routes/pages.py・diag.py と同じ)。
//! テンプレート(app/templates)と部品(app/static)は exe に埋め込む。中身は変えない。

use crate::router::{html_escape, App, Ctx, Resp};
use minijinja::{context, Environment, Value as MV};
use once_cell::sync::Lazy;
use rust_embed::RustEmbed;

#[derive(RustEmbed)]
#[folder = "../app/templates/"]
struct Templates;

#[derive(RustEmbed)]
#[folder = "../app/static/"]
pub struct Static;

pub const HEARTBEAT_MS: i64 = 20_000;

/// 工程: (番号, 見出し, 最初に開く画面キー, 下の帯の案内)
pub const STEPS: [(i64, &str, &str, &str); 5] = [
    (1, "ロット・板", "lots", "ロットと板を選んでから次へ。"),
    (2, "歪・板厚", "analysis", "データがあれば開いたときに歪・板厚・表面写真を展開します。確かめたら次へ。"),
    (3, "GOT補正", "got", "ﾏｲｸﾛﾒｰﾀ値を入れて計算・反映したら次へ。"),
    (4, "帳票", "report", "帳票出力・再カウント・梱包振り分けをしたら次へ。"),
    (5, "引当・積合せ", "hiki", "仕掛データを取り込み、表題・積合せ票を出して印刷したら次のロットへ。"),
];
pub const SCREENS: [(&str, i64, &str); 5] =
    [("lots", 1, "ロット・板"), ("analysis", 2, "歪・板厚"), ("got", 3, "GOT補正値"), ("report", 4, "帳票(AIM実績)"), ("hiki", 5, "引当・積合せ")];
pub const TOOLS: [(&str, &str, &str); 4] = [
    ("calibration", "校正記録", "校正値Load・Save・判定"),
    ("zeropoint", "定盤ゼロ点", "DebugHizumiHosei の確認"),
    ("checksheet", "目視チェックシート", "目視チェックの用紙(印刷)"),
    ("settings", "設定", "参照先・出力先・引当DB"),
];
pub const READY: [&str; 9] = ["lots", "analysis", "got", "report", "hiki", "calibration", "zeropoint", "checksheet", "settings"];

/// Flask の拡張子 → 種類(PC の設定に任せない)
pub fn static_type(path: &str) -> Option<&'static str> {
    let ext = path.rsplit_once('.').map(|(_, e)| e.to_ascii_lowercase()).unwrap_or_default();
    Some(match ext.as_str() {
        "js" | "mjs" => "text/javascript",
        "css" => "text/css",
        "json" => "application/json",
        "svg" => "image/svg+xml",
        "html" => "text/html",
        "png" => "image/png",
        "jpg" | "jpeg" => "image/jpeg",
        "bmp" => "image/bmp",
        "ico" => "image/x-icon",
        "woff2" => "font/woff2",
        "wasm" => "application/wasm",
        _ => return None,
    })
}

static ENV: Lazy<Environment<'static>> = Lazy::new(|| {
    let mut env = Environment::new();
    env.set_loader(|name| Ok(Templates::get(name).map(|f| String::from_utf8_lossy(&f.data).to_string())));
    env.set_auto_escape_callback(|name| if name.ends_with(".html") { minijinja::AutoEscape::Html } else { minijinja::AutoEscape::None });
    // MarkupSafe と同じ書き換え(" → &#34;、' → &#39;。/ は書き換えない)
    env.set_formatter(|out, state, value| {
        if state.auto_escape() == minijinja::AutoEscape::None || value.is_safe() {
            return minijinja::escape_formatter(out, state, value);
        }
        let s = if value.is_none() { "None".to_string() } else if value.is_undefined() { String::new() } else { value.to_string() };
        out.write_str(&html_escape(&s)).map_err(|_| minijinja::Error::new(minijinja::ErrorKind::WriteFailure, "write"))
    });
    env.add_function("url_for", |endpoint: String, kwargs: minijinja::value::Kwargs| -> Result<String, minijinja::Error> {
        Ok(match endpoint.as_str() {
            "static" => {
                let f: String = kwargs.get("filename")?;
                format!("/static/{f}")
            }
            "pages.page" => {
                let k: String = kwargs.get("key")?;
                format!("/{k}")
            }
            other => format!("/{other}"),
        })
    });
    env
});

fn url(key: &str) -> String {
    format!("/{key}")
}

fn page_ctx(app: &App, key: &str) -> MV {
    let step = SCREENS.iter().find(|s| s.0 == key).map(|s| s.1).unwrap_or(0);
    let title = SCREENS.iter().find(|s| s.0 == key).map(|s| s.2).or_else(|| TOOLS.iter().find(|t| t.0 == key).map(|t| t.1)).unwrap_or("");
    let (mut prev_url, mut next_url, mut next_label) = (MV::from(()), MV::from(()), String::new());
    if step > 0 {
        if step > 1 {
            prev_url = MV::from(url(STEPS[(step - 2) as usize].2));
        }
        if (step as usize) < STEPS.len() {
            let nxt = STEPS[step as usize];
            next_url = MV::from(url(nxt.2));
            next_label = format!("次へ：{} →", nxt.1);
        } else {
            next_url = MV::from(url("lots"));
            next_label = "次のロットへ →".into();
        }
    }
    let steps: Vec<MV> = STEPS
        .iter()
        .map(|(n, lbl, k, _)| MV::from_serialize(serde_json::json!({"no": n, "label": lbl, "url": url(k), "key": k, "ready": READY.contains(k)})))
        .collect();
    let tools: Vec<MV> =
        TOOLS.iter().map(|(k, lbl, note)| MV::from_serialize(serde_json::json!({"key": k, "label": lbl, "note": note, "url": url(k)}))).collect();
    context! {
        steps => steps, tools => tools, subscreens => Vec::<MV>::new(),
        step => step, hint => if step > 0 { STEPS[(step - 1) as usize].3 } else { "" },
        prev_url => prev_url, next_url => next_url, next_label => next_label,
        ready => READY.to_vec(), current => key,
        token => app.token.clone(), version => crate::config::version(),
        screen_id => crate::router::hex_token(8), alive_ms => HEARTBEAT_MS,
        app_name => crate::config::display_name(), title => title,
    }
}

pub fn render(name: &str, ctx: MV) -> Result<String, String> {
    let t = ENV.get_template(name).map_err(|e| e.to_string())?;
    t.render(ctx).map_err(|e| format!("{e:#}"))
}

/// GET /<key>
pub fn page(app: &App, key: &str) -> Resp {
    let known = SCREENS.iter().any(|s| s.0 == key) || TOOLS.iter().any(|t| t.0 == key);
    if !known {
        return Resp::redirect("/lots");
    }
    let name = if READY.contains(&key) { format!("{key}.html") } else { "pending.html".into() };
    match render(&name, page_ctx(app, key)) {
        Ok(html) => Resp::html(200, html),
        Err(e) => Resp::html(500, format!("<p>{}</p>", html_escape(&e))),
    }
}

/// GET /static/<path>
pub fn static_file(path: &str) -> Resp {
    let rel = path.trim_start_matches("/static/");
    if rel.contains("..") {
        return crate::router::not_found();
    }
    match Static::get(rel) {
        Some(f) => {
            let typ = static_type(rel).map(|t| t.to_string()).unwrap_or_else(|| mime_guess::from_path(rel).first_or_octet_stream().to_string());
            let ctype = if typ.starts_with("text/") { format!("{typ}; charset=utf-8") } else { typ };
            Resp::new(200, &ctype, f.data.to_vec())
        }
        None => crate::router::not_found(),
    }
}

/// GET /viewer/embed
pub fn viewer_embed(ctx: &Ctx) -> Resp {
    let target = "/static/viewer/index.html";
    let qs = &ctx.req.query;
    Resp::redirect(&if qs.is_empty() { target.to_string() } else { format!("{target}?{qs}") })
}

/// GET /diag(画面の部品が動かなくても読めるよう、サーバだけで作る)
pub fn diag(app: &App) -> Resp {
    let mut rows: Vec<(String, bool, String)> = Vec::new();
    let has_js = Static::get("js/app.js").is_some();
    rows.push(("画面の部品のファイル".into(), has_js, "(exe に埋め込み) js/app.js".into()));
    let typ = static_file("/static/js/app.js").header("Content-Type").unwrap_or("").to_string();
    rows.push(("画面の部品の種類(サーバが返す)".into(), typ.contains("javascript"), typ));
    let d = crate::config::data_dir();
    let sp = crate::settings::settings_path();
    rows.push(("データフォルダ".into(), d.is_dir(), d.display().to_string()));
    rows.push(("設定ファイル".into(), true, format!("{}({})", sp.display(), if sp.is_file() { "あり" } else { "なし: すべて既定値" })));
    let dbp = crate::config::db_path();
    rows.push(("DB".into(), dbp.is_file(), dbp.display().to_string()));
    for (key, label) in [
        ("nas_data_dir", "検査データのフォルダ"),
        ("kousei_dir", "校正データのフォルダ"),
        ("hizumi_hosei_dir", "定盤ゼロ点のフォルダ"),
        ("shikake_text_dir", "仕掛データ(テキスト)のフォルダ"),
        ("shikake_db_dir", "仕掛台帳のフォルダ"),
        ("excel_output_dir", "Excel保存先"),
    ] {
        let path = crate::settings::get_str(key);
        let ok = !path.is_empty() && crate::reach::reachable(&path);
        rows.push((format!("{label}に届くか"), ok, format!("{} → {}", if path.is_empty() { "(空)" } else { &path }, if ok { "届く" } else { "届かない(オフライン・パス違い)" })));
    }
    let why = crate::logs::fallback_why();
    rows.push((
        "ログの書き込み先".into(),
        why.is_empty(),
        format!("{}{}", crate::logs::log_dir().display(), if why.is_empty() { String::new() } else { format!("({why})") }),
    ));
    let body: String = rows
        .iter()
        .map(|(k, ok, v)| format!("<tr><td>{}</td><td class=\"{}\">{}</td><td>{}</td></tr>", html_escape(k), if *ok { "ok" } else { "ng" }, if *ok { "○" } else { "×" }, html_escape(v)))
        .collect();
    let exe = std::env::current_exe().map(|p| p.display().to_string()).unwrap_or_default();
    let info = format!(
        "{} 版 {} / PC {} / {}版(Rust) ({}) / ツールの場所 {}",
        html_escape(crate::logs::TOOL_NAME),
        html_escape(&crate::config::version()),
        html_escape(&crate::logs::pc_name()),
        if app.mode == "desktop" { "デスクトップ" } else { "ブラウザ" },
        html_escape(&exe),
        html_escape(&crate::config::base_dir().display().to_string())
    );
    Resp::html(
        200,
        format!(
            "<!doctype html><html lang=\"ja\"><head><meta charset=\"utf-8\"><title>診断 | AIM検査データツール</title>\
<style>body{{font-family:'Meiryo UI',sans-serif;margin:20px;font-size:15px;color:#18212b}}\
table{{border-collapse:collapse;margin-top:10px}}td{{border:1px solid #cfd6de;padding:5px 10px;vertical-align:top}}\
td.ok{{color:#1f7a45;font-weight:700;text-align:center}}td.ng{{color:#b3261e;font-weight:700;text-align:center}}\
p.small{{font-size:13px;color:#566271}}</style></head><body>\
<h1>診断</h1><p>{info}</p>\
<p class=\"small\">× の項目が原因の手がかりです。この画面を写真に撮るか、内容を知らせてください。画面の部品が動かなくても、このページは読めます。</p>\
<table>{body}</table><p><a href=\"/settings\">設定を開く</a> ・ <a href=\"/lots\">作業に戻る</a></p></body></html>"
        ),
    )
}
