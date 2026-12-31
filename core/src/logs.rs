//! ログ(Python 版 logging_utils.py・log_names.py と同じ置き場所・名前・行の形)。
//!
//! ```text
//! <ログの出力パス>\aimtool\aimtool_<PC>_<日付>.log          動作ログ
//! <ログの出力パス>\aimtool\aimtool_記録_<PC>_<日付>.jsonl   記録(起動・終了・操作履歴・エラーの詳細)
//! ```
//!
//! 出力パスを決めていない・届かないときは `<データフォルダ>\logs\aimtool` に書く。ログが書けなくても止めない。
//! 行の形: `2026-11-10 08:26:21,785 | INFO | aimtool.読込 | [082622-0009] 読込: …`

use crate::{config, pyjson};
use chrono::Timelike;
use once_cell::sync::Lazy;
use regex::Regex;
use serde_json::{json, Map, Value};
use std::cell::RefCell;
use std::collections::{HashMap, VecDeque};
use std::io::Write;
use std::path::PathBuf;
use std::sync::atomic::{AtomicU64, Ordering};
use std::sync::Mutex;
use std::time::Instant;

pub const TOOL_ID: &str = "aimtool";
pub const TOOL_NAME: &str = "AIM検査データツール";
pub const KIND_RECORD: &str = "記録";
const RECENT_LINES: usize = 40;
const SLOW_STEPS: [f64; 3] = [30.0, 10.0, 3.0];
const RUNNING_STEPS: [f64; 3] = [30.0, 180.0, 600.0];
const DIR_CHECK_SEC: f64 = 30.0;

static COUNTER: AtomicU64 = AtomicU64::new(1);
static DIR_CACHE: Lazy<Mutex<Option<(Instant, PathBuf)>>> = Lazy::new(|| Mutex::new(None));
static FALLBACK_WHY: Lazy<Mutex<String>> = Lazy::new(|| Mutex::new(String::new()));
static WRITE: Lazy<Mutex<()>> = Lazy::new(|| Mutex::new(()));
static RECENT: Lazy<Mutex<VecDeque<String>>> = Lazy::new(|| Mutex::new(VecDeque::new()));
static RUNNING: Lazy<Mutex<HashMap<String, Op>>> = Lazy::new(|| Mutex::new(HashMap::new()));
static PC: Lazy<String> = Lazy::new(|| safe(&crate::db::pc_name()));

pub static DAY_RE: Lazy<Regex> = Lazy::new(|| Regex::new(&format!(r"^{TOOL_ID}_(?P<pc>.+)_(?P<d>\d{{8}})\.log$")).unwrap());
pub static RECORD_RE: Lazy<Regex> =
    Lazy::new(|| Regex::new(&format!(r"^{TOOL_ID}_{KIND_RECORD}_(?P<pc>.+)_(?P<d>\d{{8}})\.jsonl$")).unwrap());

#[derive(Clone, Debug)]
pub struct Op {
    pub id: String,
    pub name: String,
    pub detail: Map<String, Value>,
    pub started: Instant,
    pub at: String,
    pub resources: Vec<String>,
    pub warned: usize,
}

thread_local! {
    static CUR: RefCell<Option<Op>> = const { RefCell::new(None) };
}

/// ファイル名・フォルダ名に使えない字を置き換える
pub fn safe(name: &str) -> String {
    static RE: Lazy<Regex> = Lazy::new(|| Regex::new(r#"[\\/:*?"<>|\s]"#).unwrap());
    let s = RE.replace_all(name, "_").trim_matches('_').to_string();
    if s.is_empty() {
        "この端末".into()
    } else {
        s
    }
}

pub fn pc_name() -> String {
    PC.clone()
}

pub fn local_dir() -> PathBuf {
    config::data_dir().join("logs").join(TOOL_ID)
}

fn configured_base() -> String {
    crate::settings::get_str("log_output_dir").trim().to_string()
}

/// いま書く場所
pub fn log_dir() -> PathBuf {
    {
        let c = DIR_CACHE.lock().unwrap();
        if let Some((t, p)) = c.as_ref() {
            if t.elapsed().as_secs_f64() < DIR_CHECK_SEC {
                return p.clone();
            }
        }
    }
    let base = configured_base();
    let mut folder = local_dir();
    let mut why = String::new();
    let base_ok = if !base.is_empty() && !crate::reach::reachable(&base) {
        why = format!("ログの出力パス {base} に届かないので、この端末({})に書いています", folder.display());
        false
    } else {
        !base.is_empty()
    };
    if base_ok {
        let target = PathBuf::from(&base).join(TOOL_ID);
        let probe = target.join(format!(".{TOOL_ID}_{}.probe", pc_name()));
        let r = std::fs::create_dir_all(&target).and_then(|_| std::fs::write(&probe, "ok")).and_then(|_| std::fs::remove_file(&probe));
        match r {
            Ok(()) => folder = target,
            Err(e) => why = format!("ログの出力パス {base} に書けないので、この端末({})に書いています: {e}", folder.display()),
        }
    }
    let _ = std::fs::create_dir_all(&folder);
    {
        let mut fw = FALLBACK_WHY.lock().unwrap();
        if !why.is_empty() && *fw != why {
            *fw = why.clone();
            drop(fw);
            *DIR_CACHE.lock().unwrap() = Some((Instant::now(), folder.clone()));
            warn("log", &why);
        } else if why.is_empty() {
            fw.clear();
        }
    }
    *DIR_CACHE.lock().unwrap() = Some((Instant::now(), folder.clone()));
    folder
}

pub fn fallback_why() -> String {
    FALLBACK_WHY.lock().unwrap().clone()
}

pub fn forget_dir() {
    *DIR_CACHE.lock().unwrap() = None;
}

pub fn day_log_name(day: chrono::NaiveDate) -> String {
    format!("{TOOL_ID}_{}_{}.log", pc_name(), day.format("%Y%m%d"))
}
pub fn record_log_name(day: chrono::NaiveDate) -> String {
    format!("{TOOL_ID}_{KIND_RECORD}_{}_{}.jsonl", pc_name(), day.format("%Y%m%d"))
}

pub fn day_log_path() -> PathBuf {
    log_dir().join(day_log_name(crate::clock::today()))
}
pub fn record_path() -> PathBuf {
    log_dir().join(record_log_name(crate::clock::today()))
}

// ---------------------------------------------------------------------------
// 処理(操作)
// ---------------------------------------------------------------------------

pub fn new_op_id() -> String {
    let n = crate::clock::now();
    format!("{:02}{:02}{:02}-{:04}", n.hour(), n.minute(), n.second(), COUNTER.fetch_add(1, Ordering::SeqCst))
}

pub fn begin_op(name: &str, op_id: Option<String>, detail: Map<String, Value>) {
    let op = Op {
        id: op_id.unwrap_or_else(new_op_id),
        name: name.to_string(),
        detail,
        started: Instant::now(),
        at: crate::clock::now().format("%Y-%m-%dT%H:%M:%S").to_string(),
        resources: Vec::new(),
        warned: 0,
    };
    RUNNING.lock().unwrap().insert(op.id.clone(), op.clone());
    CUR.with(|c| *c.borrow_mut() = Some(op));
}

pub fn end_op() {
    CUR.with(|c| {
        if let Some(op) = c.borrow_mut().take() {
            RUNNING.lock().unwrap().remove(&op.id);
        }
    });
}

pub fn current_op() -> Option<Op> {
    CUR.with(|c| c.borrow().clone())
}

pub fn note_resource(kind: &str, path: &str) {
    CUR.with(|c| {
        if let Some(op) = c.borrow_mut().as_mut() {
            let item = format!("{kind}: {path}");
            if !op.resources.contains(&item) {
                op.resources.push(item);
                let n = op.resources.len();
                if n > 30 {
                    op.resources.drain(..n - 30);
                }
            }
        }
    });
}

/// 処理時間 → (WARNING か, 書き添える言葉)
pub fn slow_label(sec: f64) -> (bool, String) {
    for step in SLOW_STEPS {
        if sec >= step {
            return (true, format!("(時間がかかりました: {step:.0}秒以上)"));
        }
    }
    (false, String::new())
}

// ---------------------------------------------------------------------------
// 行を書く
// ---------------------------------------------------------------------------

#[derive(Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub enum Level {
    Info,
    Warning,
    Error,
}

impl Level {
    fn name(self) -> &'static str {
        match self {
            Level::Info => "INFO",
            Level::Warning => "WARNING",
            Level::Error => "ERROR",
        }
    }
}

pub fn log(level: Level, name: &str, msg: &str) {
    log_op(level, name, msg, None)
}

pub fn log_op(level: Level, name: &str, msg: &str, op_id: Option<&str>) {
    let n = crate::clock::now();
    let ms = n.and_utc().timestamp_subsec_millis();
    let oid = op_id.map(|s| s.to_string()).or_else(|| current_op().map(|o| o.id)).unwrap_or_default();
    let op = if oid.is_empty() { String::new() } else { format!("[{oid}] ") };
    let line = format!("{},{:03} | {} | aimtool.{} | {}{}", n.format("%Y-%m-%d %H:%M:%S"), ms, level.name(), name, op, msg);
    if level >= Level::Error {
        error_record(name, msg, level);
    }
    {
        let _g = WRITE.lock().unwrap();
        let path = day_log_path();
        let ok = std::fs::OpenOptions::new().create(true).append(true).open(&path).and_then(|mut f| writeln!(f, "{line}")).is_ok();
        if !ok {
            forget_dir();
            let p = local_dir().join(day_log_name(crate::clock::today()));
            let _ = std::fs::create_dir_all(local_dir());
            let _ = std::fs::OpenOptions::new().create(true).append(true).open(p).and_then(|mut f| writeln!(f, "{line}"));
        }
    }
    let mut r = RECENT.lock().unwrap();
    r.push_back(line.split('\n').next().unwrap_or("").to_string());
    while r.len() > RECENT_LINES {
        r.pop_front();
    }
    if std::env::var("AIM_TOOL_LOG_STDERR").is_ok() {
        eprintln!("{line}");
    }
}

pub fn info(name: &str, msg: &str) {
    log(Level::Info, name, msg)
}
pub fn warn(name: &str, msg: &str) {
    log(Level::Warning, name, msg)
}
pub fn error(name: &str, msg: &str) {
    log(Level::Error, name, msg)
}

pub fn recent_lines() -> Vec<String> {
    RECENT.lock().unwrap().iter().cloned().collect()
}

/// データ読み込み: 読込先・件数・時間
pub fn data_read(source: &str, count: &str, sec: f64, what: &str) {
    note_resource("読込", source);
    let (w, slow) = slow_label(sec);
    let what = if what.is_empty() { String::new() } else { format!("{what} ") };
    log(if w { Level::Warning } else { Level::Info }, "読込", &format!("読込: {what}{source} ({count}件, {sec:.2}秒){slow}"));
}

/// データ保存: 保存先・件数・時間
pub fn data_saved(target: &str, count: &str, sec: f64, what: &str) {
    note_resource("保存", target);
    let (w, slow) = slow_label(sec);
    let what = if what.is_empty() { String::new() } else { format!("{what} ") };
    log(if w { Level::Warning } else { Level::Info }, "保存", &format!("保存: {what}{target} ({count}件, {sec:.2}秒){slow}"));
}

pub fn save_failed(target: &str, err: &str, what: &str) {
    note_resource("保存", target);
    let what = if what.is_empty() { String::new() } else { format!("{what} ") };
    error("保存", &format!("保存できません: {what}{target}: {err}"));
}

/// 記録(1件1行の JSON)
pub fn write_record(kind: &str, fields: Map<String, Value>) {
    let mut entry = Map::new();
    entry.insert("at".into(), json!(crate::clock::now().format("%Y-%m-%dT%H:%M:%S").to_string()));
    entry.insert("kind".into(), json!(kind));
    entry.insert("tool".into(), json!(TOOL_NAME));
    entry.insert("tool_id".into(), json!(TOOL_ID));
    entry.insert("version".into(), json!(config::version()));
    entry.insert("pc".into(), json!(pc_name()));
    for (k, v) in fields {
        entry.insert(k, v);
    }
    let line = pyjson::dumps(&Value::Object(entry));
    let _g = WRITE.lock().unwrap();
    let _ = std::fs::OpenOptions::new().create(true).append(true).open(record_path()).and_then(|mut f| writeln!(f, "{line}"));
}

fn error_record(name: &str, msg: &str, level: Level) {
    let op = current_op();
    let mut f = Map::new();
    f.insert("level".into(), json!(level.name()));
    f.insert("logger".into(), json!(format!("aimtool.{name}")));
    f.insert("op_id".into(), json!(op.as_ref().map(|o| o.id.clone()).unwrap_or_default()));
    f.insert(
        "operation".into(),
        json!({"name": op.as_ref().map(|o| o.name.clone()).unwrap_or_default(),
               "detail": op.as_ref().map(|o| Value::Object(o.detail.clone())).unwrap_or(json!({})),
               "started_at": op.as_ref().map(|o| o.at.clone()).unwrap_or_default()}),
    );
    f.insert("error_type".into(), json!("ログのエラー"));
    f.insert("message".into(), json!(msg));
    f.insert("where".into(), json!(""));
    f.insert("traceback".into(), json!(""));
    let mut res: Vec<String> = op.map(|o| o.resources).unwrap_or_default();
    res.push(format!("DB: {}", config::db_path().display()));
    f.insert("resources".into(), json!(res));
    f.insert("recent".into(), json!(recent_lines()));
    write_record("エラー", f);
}

/// 走ったままの処理が段(30秒・3分・10分)を超えたら WARNING を1度ずつ書く
pub fn check_running() -> Vec<String> {
    let mut out = Vec::new();
    let ops: Vec<Op> = RUNNING.lock().unwrap().values().cloned().collect();
    for op in ops {
        let sec = op.started.elapsed().as_secs_f64();
        let reached = RUNNING_STEPS.iter().filter(|s| sec >= **s).count();
        if reached > op.warned {
            if let Some(o) = RUNNING.lock().unwrap().get_mut(&op.id) {
                o.warned = reached;
            }
            let step = RUNNING_STEPS[reached - 1];
            let m = if step >= 60.0 { format!("処理中のまま {:.0}分を超えました", step / 60.0) } else { format!("処理中のまま {step:.0}秒を超えました") };
            log_op(Level::Warning, "見張り", &format!("{m}: {} ({sec:.0}秒) {}", op.name, crate::pyval::py_str(&Value::Object(op.detail.clone()))), Some(&op.id));
            out.push(op.id);
        }
    }
    out
}
