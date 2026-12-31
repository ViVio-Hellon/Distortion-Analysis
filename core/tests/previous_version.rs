//! 前の版(Python)が残したデータの場所(inspection.db・settings.json)を、Rust 版がそのまま読めるか。
//! `tests/fixtures/previous_version` は、見本(scripts/make_golden.py)を流し終えた Python 版のデータの写し。
//!
//! - 画面の入口がどれも 200 で、前の版で作った帳票・校正記録・表題・仕掛データ・画面の覚えが見える
//! - 読んだだけでは DB の形(表・列)も中身も変わらない(変換しない・消さない)

use aim_core::router::{App, Req, Transport};
use serde_json::Value;
use std::path::Path;

fn root() -> std::path::PathBuf {
    Path::new(env!("CARGO_MANIFEST_DIR")).parent().unwrap().to_path_buf()
}

fn dump(db: &Path) -> Vec<(String, Vec<String>)> {
    let c = rusqlite::Connection::open(db).unwrap();
    let mut st = c.prepare("SELECT name, sql FROM sqlite_master WHERE type='table' ORDER BY name").unwrap();
    let tables: Vec<(String, String)> = st.query_map([], |r| Ok((r.get(0)?, r.get::<_, Option<String>>(1)?.unwrap_or_default()))).unwrap().map(|x| x.unwrap()).collect();
    let mut out = Vec::new();
    for (t, sql) in tables {
        let mut q = c.prepare(&format!("SELECT * FROM \"{t}\" ORDER BY rowid")).unwrap();
        let n = q.column_count();
        let rows: Vec<String> = q
            .query_map([], |r| {
                let mut s = String::new();
                for i in 0..n {
                    s.push_str(&format!("{:?}|", r.get_ref(i)?));
                }
                Ok(s)
            })
            .unwrap()
            .map(|x| x.unwrap())
            .collect();
        let mut v = vec![sql];
        v.extend(rows);
        out.push((t, v));
    }
    out
}

#[test]
fn 前の版のデータをそのまま読める() {
    let tmp = tempfile::tempdir().unwrap();
    let data = tmp.path().join("data");
    std::fs::create_dir_all(&data).unwrap();
    let fx = root().join("tests").join("fixtures").join("previous_version");
    for f in ["inspection.db", "settings.json"] {
        std::fs::copy(fx.join(f), data.join(f)).unwrap();
    }
    let before = dump(&data.join("inspection.db"));
    let settings_before = std::fs::read(data.join("settings.json")).unwrap();
    std::env::set_var("INSPECTION_TOOL_DATA_DIR", &data);
    std::env::set_var("AIM_TOOL_NO_SHUTDOWN", "1");
    let app = App::new(Some("t0ken".into()), Transport::Http);
    let get = |path: &str, query: &str| {
        let r = app.handle(Req {
            method: "GET".into(),
            path: path.into(),
            query: query.into(),
            headers: vec![("Host".into(), "127.0.0.1".into()), ("X-Tool-Token".into(), "t0ken".into())],
            body: Vec::new(),
        });
        assert_eq!(r.status, 200, "{path}: {}", String::from_utf8_lossy(&r.body));
        r
    };
    let json = |path: &str| -> Value { serde_json::from_slice(&get(path, "").body).unwrap() };
    for p in ["/lots", "/analysis", "/got", "/calibration", "/zeropoint", "/settings", "/report", "/hiki", "/checksheet"] {
        get(p, "");
    }
    assert!(json("/api/got/values")["values"].as_array().unwrap().iter().all(|v| !v["value"].as_str().unwrap().is_empty()), "GOT設定値");
    assert!(!json("/api/got/history")["rows"].as_array().unwrap().is_empty(), "変更履歴");
    let calib = json("/api/calib");
    assert!(calib["version"].as_i64().unwrap() >= 1, "校正記録");
    assert!(json("/api/report")["state"]["sheet"]["cells"].as_array().unwrap().len() > 100, "帳票");
    assert!(!json("/api/hyoudai")["sheets"].as_array().unwrap().is_empty(), "表題・積合せ票");
    let sh = json("/api/shikake/status");
    assert!(sh["lists"].as_array().unwrap().iter().all(|l| l["loaded"] == true), "仕掛データの一覧");
    assert!(json("/api/ui-state")["values"].get("aim.ctx").is_some(), "画面の覚え");
    for (p, q) in [("/report/aim", "t=t0ken"), ("/report/calibration", "t=t0ken"), ("/report/hyoudai", "t=t0ken&sheet=%E8%A1%A8%E9%A1%8C")] {
        get(p, q);
    }
    drop(app);
    assert_eq!(dump(&data.join("inspection.db")), before, "読んだだけで DB の形・中身が変わった");
    assert_eq!(std::fs::read(data.join("settings.json")).unwrap(), settings_before, "読んだだけで settings.json が変わった");
}
