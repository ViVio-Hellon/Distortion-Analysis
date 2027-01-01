//! 見本(Python の答え)と比べる。tests/golden/python/ の手順を、同じ世界の上で Rust の振り分けに流す。
//!
//! - 応答: JSON は中身で比べる(数は値で)。HTML は文字で比べる(一時フォルダ・画面番号は印にしてから)
//! - DB: 手順を流し終えたときの表の中身
//! - 書き出したファイル: xlsx は中の XML を1つずつ
//!
//! まだ移していない手順があるあいだは、`golden_must_pass.txt` に書いた手順だけを合格の条件にする(移すたびに増やす)。
//! 結果の一覧は target/golden_report.txt に書く。

use aim_core::router::{App, Req, Transport};
use serde_json::{Map, Value};
use std::collections::BTreeMap;
use std::path::{Path, PathBuf};

fn root() -> PathBuf {
    PathBuf::from(env!("CARGO_MANIFEST_DIR")).parent().unwrap().to_path_buf()
}

fn copy_dir(src: &Path, dst: &Path) {
    std::fs::create_dir_all(dst).unwrap();
    for e in std::fs::read_dir(src).unwrap().flatten() {
        let p = e.path();
        let t = dst.join(e.file_name());
        if p.is_dir() {
            copy_dir(&p, &t);
        } else {
            std::fs::copy(&p, &t).unwrap();
        }
    }
}

struct World {
    _tmp: tempfile::TempDir,
    dirs: Vec<(String, String)>,
}

/// 見本を読む。見本は版 1.5.7 で作ったので、版の番号だけ、いまの版に読み替える(答えは変えない)
fn read_golden(p: PathBuf) -> std::io::Result<String> {
    Ok(std::fs::read_to_string(p)?.replace("1.5.7", &aim_core::config::version()))
}

fn build_world() -> World {
    let tmp = tempfile::Builder::new().prefix("aim_golden_rs_").tempdir().unwrap();
    let base = tmp.path().to_path_buf();
    let g = root().join("tests").join("golden");
    let d = |n: &str| base.join(n).to_string_lossy().to_string();
    copy_dir(&root().join("tests").join("fixtures").join("nas"), &base.join("nas"));
    copy_dir(&g.join("world").join("nas"), &base.join("nas"));
    copy_dir(&g.join("world").join("kousei"), &base.join("kousei"));
    copy_dir(&g.join("world").join("shikake"), &base.join("shikake"));
    copy_dir(&g.join("world").join("shikake_db"), &base.join("shikake_db"));
    copy_dir(&g.join("world").join("old"), &base.join("old"));
    set_mtimes(&base);
    std::fs::create_dir_all(base.join("out")).unwrap();
    std::fs::create_dir_all(base.join("data")).unwrap();
    let dirs = vec![
        ("NAS".to_string(), d("nas")),
        ("KOUSEI".into(), d("kousei")),
        ("SHIKAKE".into(), d("shikake")),
        ("OUT".into(), d("out")),
        ("DATA".into(), d("data")),
        ("SHIKAKE_DB".into(), d("shikake_db")),
        ("OLD".into(), d("old")),
        ("BASE".into(), base.to_string_lossy().to_string()),
    ];
    World { _tmp: tmp, dirs }
}

/// 更新時刻を決まった値に(見本と同じ。写真の一覧に入るため)
fn set_mtimes(dir: &Path) {
    let t = std::time::UNIX_EPOCH + std::time::Duration::from_secs(1795392000);
    for e in std::fs::read_dir(dir).unwrap().flatten() {
        let p = e.path();
        if p.is_dir() {
            set_mtimes(&p);
        } else {
            std::fs::File::options().write(true).open(&p).unwrap().set_modified(t).unwrap();
        }
    }
}

fn fill(v: &Value, dirs: &[(String, String)]) -> Value {
    match v {
        Value::String(s) => {
            let mut s = s.clone();
            for (k, p) in dirs {
                s = s.replace(&format!("{{{k}}}"), p);
            }
            Value::String(s)
        }
        Value::Array(a) => Value::Array(a.iter().map(|x| fill(x, dirs)).collect()),
        Value::Object(m) => Value::Object(m.iter().map(|(k, x)| (k.clone(), fill(x, dirs))).collect()),
        o => o.clone(),
    }
}

fn norm_str(s: &str, dirs: &[(String, String)]) -> String {
    let mut sorted: Vec<&(String, String)> = dirs.iter().collect();
    sorted.sort_by_key(|(_, p)| std::cmp::Reverse(p.len()));
    let mut s = s.to_string();
    for (k, p) in sorted {
        s = s.replace(p.as_str(), &format!("{{{k}}}"));
        s = s.replace(&p.replace('\\', "/"), &format!("{{{k}}}"));
    }
    s
}

fn norm(v: &Value, dirs: &[(String, String)]) -> Value {
    match v {
        Value::String(s) => {
            let t = norm_str(s, dirs);
            // 見本は Linux で作った(区切りは /)。Windows の Rust 版は Python 版と同じく \\ で区切るので、場所の印のある文字だけそろえる
            if cfg!(windows) && dirs.iter().any(|(k, _)| t.contains(&format!("{{{k}}}"))) {
                Value::String(t.replace('\\', "/"))
            } else {
                Value::String(t)
            }
        }
        Value::Array(a) => Value::Array(a.iter().map(|x| norm(x, dirs)).collect()),
        Value::Object(m) => Value::Object(m.iter().map(|(k, x)| (k.clone(), norm(x, dirs))).collect()),
        o => o.clone(),
    }
}

/// 違いの場所(最初の1つ)。同じなら None
fn diff(a: &Value, b: &Value, at: &str) -> Option<String> {
    match (a, b) {
        (Value::Number(x), Value::Number(y)) => {
            if x.as_f64() == y.as_f64() {
                None
            } else {
                Some(format!("{at}: 見本 {x} / Rust {y}"))
            }
        }
        (Value::Object(x), Value::Object(y)) => {
            for (k, v) in x {
                match y.get(k) {
                    None => return Some(format!("{at}.{k}: Rust に無い")),
                    Some(w) => {
                        if let Some(d) = diff(v, w, &format!("{at}.{k}")) {
                            return Some(d);
                        }
                    }
                }
            }
            for k in y.keys() {
                if !x.contains_key(k) {
                    return Some(format!("{at}.{k}: 見本に無い"));
                }
            }
            None
        }
        (Value::Array(x), Value::Array(y)) => {
            if x.len() != y.len() {
                return Some(format!("{at}: 件数 見本 {} / Rust {}", x.len(), y.len()));
            }
            for (i, (p, q)) in x.iter().zip(y).enumerate() {
                if let Some(d) = diff(p, q, &format!("{at}[{i}]")) {
                    return Some(d);
                }
            }
            None
        }
        _ => {
            if a == b {
                None
            } else {
                let s = |v: &Value| {
                    let t = v.to_string();
                    t.chars().take(160).collect::<String>()
                };
                Some(format!("{at}: 見本 {} / Rust {}", s(a), s(b)))
            }
        }
    }
}

fn first_line_diff(a: &str, b: &str) -> String {
    for (i, (x, y)) in a.lines().zip(b.lines()).enumerate() {
        if x != y {
            let cut = |s: &str| s.chars().take(200).collect::<String>();
            return format!("{} 行目: 見本 {} / Rust {}", i + 1, cut(x), cut(y));
        }
    }
    format!("行数 見本 {} / Rust {}", a.lines().count(), b.lines().count())
}

fn query_string(q: &Value) -> String {
    let enc = |s: &str| percent_encoding::utf8_percent_encode(s, percent_encoding::NON_ALPHANUMERIC).to_string();
    match q {
        Value::Object(m) => m.iter().map(|(k, v)| format!("{}={}", enc(k), enc(&aim_core::pyval::py_str(v)))).collect::<Vec<_>>().join("&"),
        _ => String::new(),
    }
}

fn dump_db(path: &Path) -> Value {
    let conn = rusqlite::Connection::open(path).unwrap();
    let mut out = Map::new();
    let names: Vec<String> = {
        let mut st = conn.prepare("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name").unwrap();
        st.query_map([], |r| r.get(0)).unwrap().flatten().collect()
    };
    for name in names {
        let mut st = conn.prepare(&format!("SELECT * FROM {name} ORDER BY rowid")).unwrap();
        let cols: Vec<String> = st.column_names().iter().map(|s| s.to_string()).collect();
        let rows: Vec<Value> = st
            .query_map([], |r| {
                let mut m = Map::new();
                for (i, c) in cols.iter().enumerate() {
                    let v: rusqlite::types::Value = r.get(i)?;
                    let j = match v {
                        rusqlite::types::Value::Null => Value::Null,
                        rusqlite::types::Value::Integer(n) => Value::from(n),
                        rusqlite::types::Value::Real(f) => serde_json::Number::from_f64(f).map(Value::Number).unwrap_or(Value::Null),
                        rusqlite::types::Value::Text(t) => {
                            if (c == "doc" || c == "value") && (t.starts_with('{') || t.starts_with('[')) {
                                serde_json::from_str(&t).unwrap_or(Value::String(t))
                            } else {
                                Value::String(t)
                            }
                        }
                        rusqlite::types::Value::Blob(_) => Value::Null,
                    };
                    m.insert(c.clone(), j);
                }
                Ok(Value::Object(m))
            })
            .unwrap()
            .flatten()
            .collect();
        out.insert(name, Value::Array(rows));
    }
    Value::Object(out)
}

#[test]
fn 見本と同じ() {
    let world = build_world();
    let data = world.dirs.iter().find(|(k, _)| k == "DATA").unwrap().1.clone();
    std::env::set_var("INSPECTION_TOOL_DATA_DIR", &data);
    std::env::set_var("AIM_TOOL_FAKE_NOW", "2026-11-23 10:00:00");
    // 見本を作った PC の名前(DB の updated_by・pc などに入る)。Windows の Actions でも同じにする
    std::env::set_var("COMPUTERNAME", "vm");
    std::env::set_var("AIM_TOOL_NO_SHUTDOWN", "1");
    let gdir = root().join("tests").join("golden").join("python");
    let steps: Vec<Value> = serde_json::from_str(&read_golden(gdir.join("steps.json")).unwrap()).unwrap();
    let app = App::new(Some("golden-token".into()), Transport::Http);

    // 決めて違うものの一覧(手順の名前 <TAB> 理由)
    let allowed: Vec<(String, String)> = std::fs::read_to_string(root().join("core").join("tests").join("golden_allowed_diff.txt"))
        .unwrap_or_default()
        .lines()
        .filter(|l| !l.trim().is_empty() && !l.starts_with('#'))
        .filter_map(|l| l.split_once('\t').map(|(a, b)| (a.trim().to_string(), b.trim().to_string())))
        .collect();
    let mut report = Vec::new();
    let mut ok_names = std::collections::BTreeSet::new();
    let mut ng = 0;
    for s in &steps {
        let name = s["name"].as_str().unwrap().to_string();
        let method = s["method"].as_str().unwrap().to_string();
        let path = s["path"].as_str().unwrap().to_string();
        let query = query_string(&fill(&s["query"], &world.dirs));
        let mut headers = vec![("Host".to_string(), "127.0.0.1".to_string())];
        if s["token"].as_bool().unwrap_or(true) {
            headers.push(("X-Tool-Token".into(), "golden-token".into()));
        }
        let body = if method == "POST" {
            headers.push(("Content-Type".into(), "application/json".into()));
            serde_json::to_vec(&fill(&s["body"], &world.dirs)).unwrap()
        } else {
            Vec::new()
        };
        let resp = app.handle(Req { method: method.clone(), path: path.clone(), query, headers, body });
        let ctype = resp.header("Content-Type").unwrap_or("").split(';').next().unwrap_or("").to_string();
        let mut problem: Option<String> = None;
        if resp.status as i64 != s["status"].as_i64().unwrap() {
            problem = Some(format!("状態 見本 {} / Rust {}", s["status"], resp.status));
        }
        if problem.is_none() {
            if let Some(gj) = s.get("json") {
                match serde_json::from_slice::<Value>(&resp.body) {
                    Ok(mut rj) => {
                        if path == "/api/health" {
                            rj["pid"] = Value::String("{PID}".into());
                            rj.as_object_mut().unwrap().remove("uptime_sec");
                        }
                        problem = diff(gj, &norm(&rj, &world.dirs), "$");
                    }
                    Err(_) => problem = Some(format!("JSON ではない({ctype})")),
                }
            } else if let Some(page) = s.get("html").and_then(|h| h.as_str()) {
                let want = read_golden(gdir.join("pages").join(page)).unwrap();
                let got = String::from_utf8_lossy(&resp.body).to_string();
                let got = regex::Regex::new(r#"screenId: "[0-9a-f]+""#).unwrap().replace_all(&norm_str(&got, &world.dirs), r#"screenId: "{SCREEN}""#).to_string();
                if want != got {
                    problem = Some(format!("HTML: {}", first_line_diff(&want, &got)));
                }
            } else if let Some(sha) = s.get("sha256").and_then(|h| h.as_str()) {
                let got = sha256_hex(&resp.body);
                if got != sha {
                    problem = Some(format!("本文の sha256 が違う(長さ 見本 {} / Rust {})", s["length"], resp.body.len()));
                }
            }
        }
        match &problem {
            None => {
                ok_names.insert(name.clone());
                report.push(format!("○ {:03} {name}", s["i"]));
            }
            Some(p) => match allowed.iter().find(|(n, _)| *n == name) {
                // 決めて違うもの(台帳に理由を書いたもの)。状態と種類は同じでなければならない
                Some((_, why)) if resp.status as i64 == s["status"].as_i64().unwrap() => {
                    report.push(format!("△ {:03} {name}: 決めて違う({why})", s["i"]));
                }
                _ => {
                    ng += 1;
                    report.push(format!("× {:03} {name}: {p}", s["i"]));
                }
            },
        }
    }

    // DB と書き出したファイル
    let want_db: Value = serde_json::from_str(&read_golden(gdir.join("db.json")).unwrap()).unwrap();
    let got_db = norm(&dump_db(&Path::new(&data).join("inspection.db")), &world.dirs);
    let mut tables = BTreeMap::new();
    for (t, rows) in want_db.as_object().unwrap() {
        let d = diff(rows, got_db.get(t).unwrap_or(&Value::Null), &format!("db.{t}"));
        tables.insert(t.clone(), d);
    }
    for (t, d) in &tables {
        match d {
            None => {
                ok_names.insert(format!("db.{t}"));
                report.push(format!("○ DB {t}"));
            }
            Some(p) => {
                ng += 1;
                report.push(format!("× DB {t}: {p}"));
            }
        }
    }
    let out = world.dirs.iter().find(|(k, _)| k == "OUT").unwrap().1.clone();
    let want_files: Vec<String> = serde_json::from_str(&read_golden(gdir.join("files.json")).unwrap()).unwrap();
    for f in &want_files {
        let p = Path::new(&out).join(f);
        let r = compare_file(&p, &gdir.join("files").join(f));
        match r {
            None => {
                ok_names.insert(format!("file.{f}"));
                report.push(format!("○ ファイル {f}"));
            }
            Some(e) => {
                ng += 1;
                report.push(format!("× ファイル {f}: {e}"));
            }
        }
    }

    let total = steps.len() + tables.len() + want_files.len();
    report.insert(0, format!("見本と同じ: {} / {}(違う {ng})", total - ng, total));
    let rp = root().join("core").join("target").join("golden_report.txt");
    let _ = std::fs::create_dir_all(rp.parent().unwrap());
    std::fs::write(&rp, report.join("\n")).unwrap();
    println!("{}", report[0]);
    for l in report.iter().filter(|l| l.starts_with('×')) {
        println!("{}", l.chars().take(600).collect::<String>());
    }

    let must: Vec<String> = std::fs::read_to_string(root().join("core").join("tests").join("golden_must_pass.txt"))
        .unwrap_or_default()
        .lines()
        .map(|l| l.trim().to_string())
        .filter(|l| !l.is_empty() && !l.starts_with('#'))
        .collect();
    let missing: Vec<&String> = must.iter().filter(|m| m.as_str() != "*" && !ok_names.contains(*m)).collect();
    if must.iter().any(|m| m == "*") {
        assert_eq!(ng, 0, "見本と違う手順があります。{} を見てください", rp.display());
    }
    assert!(missing.is_empty(), "合格のはずの手順が違っています: {missing:?}({})", rp.display());
}

fn compare_file(got: &Path, want: &Path) -> Option<String> {
    if !got.exists() {
        return Some("Rust が書き出していない".into());
    }
    if want.is_dir() {
        // xlsx: 中の部品を1つずつ
        let f = std::fs::File::open(got).ok()?;
        let mut z = match zip::ZipArchive::new(f) {
            Ok(z) => z,
            Err(e) => return Some(format!("zip として読めない: {e}")),
        };
        let mut want_parts = Vec::new();
        collect(want, want, &mut want_parts);
        let mut names: Vec<String> = (0..z.len()).map(|i| z.by_index(i).unwrap().name().to_string()).collect();
        names.sort();
        want_parts.sort();
        if names != want_parts {
            return Some(format!("部品の並び 見本 {want_parts:?} / Rust {names:?}"));
        }
        for n in names {
            let mut buf = Vec::new();
            std::io::Read::read_to_end(&mut z.by_name(&n).unwrap(), &mut buf).unwrap();
            let w = std::fs::read(want.join(&n)).unwrap();
            if buf != w {
                return Some(format!("{n}: {}", first_line_diff(&String::from_utf8_lossy(&w), &String::from_utf8_lossy(&buf))));
            }
        }
        None
    } else {
        let a = std::fs::read(got).ok()?;
        let b = std::fs::read(want).ok()?;
        if a == b {
            None
        } else {
            Some("中身が違う".into())
        }
    }
}

fn collect(base: &Path, dir: &Path, out: &mut Vec<String>) {
    for e in std::fs::read_dir(dir).unwrap().flatten() {
        let p = e.path();
        if p.is_dir() {
            collect(base, &p, out);
        } else {
            out.push(p.strip_prefix(base).unwrap().to_string_lossy().replace('\\', "/"));
        }
    }
}

fn sha256_hex(data: &[u8]) -> String {
    use sha2::Digest;
    let mut h = sha2::Sha256::new();
    h.update(data);
    h.finalize().iter().map(|b| format!("{b:02x}")).collect()
}
