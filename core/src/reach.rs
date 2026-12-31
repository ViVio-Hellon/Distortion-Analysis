//! 共有フォルダ(NAS など)に届くかを、時間を区切って確かめる(Python 版 reach.py と同じ)。
//! 確かめるのは共有の根元(\\サーバ\共有 や Z:\)。結果は覚えておく(届く: 60秒 / 届かない: 15秒)。
//! 確かめは別のスレッドで行い、3秒で見切る。見切ったスレッドが残っている間は、同じ所を重ねて確かめない。

use once_cell::sync::Lazy;
use std::collections::HashMap;
use std::path::Path;
use std::sync::{Arc, Condvar, Mutex};
use std::time::{Duration, Instant};

pub const TIMEOUT_SEC: f64 = 3.0;
const OK_TTL: f64 = 60.0;
const NG_TTL: f64 = 15.0;

static CACHE: Lazy<Mutex<HashMap<String, (bool, Instant)>>> = Lazy::new(|| Mutex::new(HashMap::new()));
static PENDING: Lazy<Mutex<HashMap<String, Arc<(Mutex<bool>, Condvar)>>>> = Lazy::new(|| Mutex::new(HashMap::new()));

/// 確かめる所: UNC は \\サーバ\共有、ドライブは X:\
pub fn root_of(path: &str) -> String {
    let p = path.trim();
    if p.starts_with("\\\\") || p.starts_with("//") {
        let parts: Vec<&str> = p.split(['\\', '/']).filter(|x| !x.is_empty()).collect();
        return if parts.len() >= 2 { format!("\\\\{}\\{}", parts[0], parts[1]) } else { p.to_string() };
    }
    let b = p.as_bytes();
    if b.len() >= 2 && b[1] == b':' && b[0].is_ascii_alphabetic() {
        return format!("{}{}", &p[..2], std::path::MAIN_SEPARATOR);
    }
    if p.starts_with('/') {
        return "/".into();
    }
    p.to_string()
}

pub fn is_network(path: &str) -> bool {
    let p = path.trim();
    p.starts_with("\\\\") || p.starts_with("//")
}

/// そのパスの根元に届くか(届かなければ false をすぐ返す)
pub fn reachable(path: &str) -> bool {
    reachable_t(path, TIMEOUT_SEC)
}

pub fn reachable_t(path: &str, timeout: f64) -> bool {
    if path.is_empty() {
        return false;
    }
    let root = root_of(path);
    let ev = {
        let c = CACHE.lock().unwrap();
        if let Some((ok, t)) = c.get(&root) {
            if t.elapsed().as_secs_f64() < if *ok { OK_TTL } else { NG_TTL } {
                return *ok;
            }
        }
        drop(c);
        let mut pend = PENDING.lock().unwrap();
        if let Some(ev) = pend.get(&root) {
            ev.clone()
        } else {
            let ev = Arc::new((Mutex::new(false), Condvar::new()));
            pend.insert(root.clone(), ev.clone());
            let (r2, p2, e2) = (root.clone(), path.to_string(), ev.clone());
            std::thread::spawn(move || {
                let ok = Path::new(&r2).is_dir() || Path::new(&p2).exists();
                CACHE.lock().unwrap().insert(r2.clone(), (ok, Instant::now()));
                PENDING.lock().unwrap().remove(&r2);
                let (m, cv) = &*e2;
                *m.lock().unwrap() = true;
                cv.notify_all();
            });
            ev
        }
    };
    let (m, cv) = &*ev;
    let guard = m.lock().unwrap();
    let (done, _) = cv.wait_timeout_while(guard, Duration::from_secs_f64(timeout), |d| !*d).unwrap();
    if *done {
        return CACHE.lock().unwrap().get(&root).map(|x| x.0).unwrap_or(false);
    }
    CACHE.lock().unwrap().insert(root, (false, Instant::now()));
    false
}

pub fn forget(path: Option<&str>) {
    match path {
        None => CACHE.lock().unwrap().clear(),
        Some(p) => {
            CACHE.lock().unwrap().remove(&root_of(p));
        }
    }
}
