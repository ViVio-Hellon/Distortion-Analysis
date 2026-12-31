//! 画面からの要求1件ごとのログの名前(Python 版 app/oplog.py と同じ)。

use serde_json::{Map, Value};

pub const OPERATIONS: &[(&str, &str)] = &[
    ("POST /api/analysis/main", "対象板データ抽出"),
    ("POST /api/analysis/auto", "歪・板厚の自動展開"),
    ("POST /api/analysis/hizumi", "寸法歪データ強制読込"),
    ("POST /api/analysis/itaatsu", "板厚データ強制読込"),
    ("POST /api/calib/load", "校正値Load"),
    ("POST /api/calib/save", "校正値Save"),
    ("POST /api/calib/judge", "判定Only"),
    ("POST /api/calib/clear", "校正記録の全クリア"),
    ("POST /api/calib/edit", "校正記録の書き換え"),
    ("POST /api/calib/blank", "校正記録を記録なし(-)に・日の記録を消す"),
    ("POST /api/calib/settings", "判定の基準値の保存"),
    ("POST /api/calib/baselines", "校正板の寸法の保存"),
    ("POST /api/excel/calibration", "校正記録のExcel保存"),
    ("POST /api/excel/hizumi", "HIZUMIのExcel保存"),
    ("POST /api/excel/report", "帳票のExcel保存"),
    ("POST /api/got/apply", "GOT補正値の反映"),
    ("POST /api/got/calc", "GOT補正値の計算"),
    ("POST /api/hyoudai/op", "表題・積合せ票"),
    ("POST /api/import/workbook", "旧ブックの取り込み"),
    ("POST /api/report/build", "帳票出力"),
    ("POST /api/report/op", "帳票の操作"),
    ("POST /api/settings", "設定の保存"),
    ("POST /api/shikake/import", "仕掛データの取り込み"),
    ("POST /api/shutdown", "終了"),
];

pub const READS: &[(&str, &str)] = &[
    ("GET /api/calib", "校正記録を開く"),
    ("GET /api/fs/list", "フォルダを見る"),
    ("GET /api/got", "GOT補正値を開く"),
    ("GET /api/got/history", "変更履歴を開く"),
    ("GET /api/got/values", "GOT補正値を読む"),
    ("GET /api/hyoudai", "表題・積合せ票を開く"),
    ("GET /api/jyouban/raw", "JYOUBAN を読む(板歪可視化)"),
    ("GET /api/lot", "ロットを開く"),
    ("GET /api/lots", "ロット一覧"),
    ("GET /api/plate", "板を開く"),
    ("GET /api/plate/images", "表面写真の一覧"),
    ("GET /api/progress", "工程の済・未"),
    ("GET /api/report", "帳票を開く"),
    ("GET /api/settings", "設定を開く"),
    ("GET /api/shikake/list", "仕掛データの一覧"),
    ("GET /api/shikake/lot", "ロットの引当"),
    ("GET /api/shikake/probe", "仕掛データの参照先を確かめる"),
    ("GET /api/shikake/status", "仕掛データの状態"),
    ("GET /api/zeropoint", "定盤ゼロ点"),
    ("GET /report/aim", "帳票の印刷ページ"),
    ("GET /report/calibration", "校正記録の印刷ページ"),
    ("GET /report/checksheet", "目視チェックシートの印刷ページ"),
    ("GET /report/hizumi", "HIZUMIの印刷ページ"),
    ("GET /report/hyoudai", "表題・積合せ票の印刷ページ"),
];

pub const QUIET: [&str; 4] = ["/api/alive", "/api/health", "/api/plate/image", "/api/ui-state"];
const SECRET: [&str; 3] = ["pass", "token", "secret"];
const LONG: usize = 80;

/// (処理名, 操作履歴に残すか)
pub fn op_name(method: &str, path: &str) -> (String, bool) {
    let key = format!("{method} {path}");
    if let Some((_, n)) = OPERATIONS.iter().find(|(k, _)| *k == key) {
        return (n.to_string(), true);
    }
    if let Some((_, n)) = READS.iter().find(|(k, _)| *k == key) {
        return (n.to_string(), false);
    }
    (key, method == "POST")
}

/// 要求の中身をログ向けに短くする
pub fn brief(v: &Value) -> Value {
    brief_d(v, 0)
}

fn brief_d(v: &Value, depth: usize) -> Value {
    match v {
        Value::Object(m) => {
            if depth >= 2 {
                return Value::String(format!("{{{}項目}}", m.len()));
            }
            let mut out = Map::new();
            for (k, x) in m.iter().take(20) {
                let low = k.to_lowercase();
                out.insert(k.clone(), if SECRET.iter().any(|s| low.contains(s)) { Value::String("***".into()) } else { brief_d(x, depth + 1) });
            }
            Value::Object(out)
        }
        Value::Array(a) => {
            if a.len() > 5 || depth >= 2 {
                Value::String(format!("[{}件]", a.len()))
            } else {
                Value::Array(a.iter().map(|x| brief_d(x, depth + 1)).collect())
            }
        }
        Value::String(s) if s.chars().count() > LONG => Value::String(format!("{}…", s.chars().take(LONG).collect::<String>())),
        other => other.clone(),
    }
}
