//! 画面の合図・自動終了・終了の頼み(連携契約 v1 の状態・停止は control の後半で扱う)。

use crate::router::App;
use std::time::Instant;

#[derive(Clone, Debug)]
pub struct ScreenBeat {
    pub visible: bool,
    pub at: Instant,
    pub leaving: bool,
    pub dirty: bool,
}

/// どの要求も「画面が居る」合図にする(画面番号が分かるとき)
pub fn beat_any(app: &App, screen: &str) {
    if screen.is_empty() {
        return;
    }
    let mut s = app.screens.lock().unwrap();
    let e = s.entry(screen.to_string()).or_insert(ScreenBeat { visible: true, at: Instant::now(), leaving: false, dirty: false });
    e.at = Instant::now();
    e.leaving = false;
}

pub fn beat(app: &App, screen: &str, visible: Option<bool>, leaving: bool) {
    let mut s = app.screens.lock().unwrap();
    let e = s.entry(screen.to_string()).or_insert(ScreenBeat { visible: true, at: Instant::now(), leaving: false, dirty: false });
    e.at = Instant::now();
    if let Some(v) = visible {
        e.visible = v;
    }
    e.leaving = leaving;
}
