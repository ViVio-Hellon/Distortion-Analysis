//! 前の版(Python)との引き継ぎ。
//!
//! - データ(inspection.db・settings.json・ログ)は同じ場所・同じ形のまま読み書きする(変換しない)
//! - 前の版はデータの場所の `runtime\instance.lock` を握って動いていた。前の版が動いているあいだは
//!   新しい版を起こさない(同じデータの持ち主を2つにしない)

/// 前の版(Python のブラウザ版・デスクトップ版)が、いま動いているか
pub fn old_version_running() -> bool {
    let p = crate::config::data_dir().join("runtime").join("instance.lock");
    if !p.is_file() {
        return false;
    }
    match std::fs::OpenOptions::new().read(true).write(true).open(&p) {
        Ok(f) => match f.try_lock() {
            Ok(()) => {
                let _ = f.unlock();
                false
            }
            Err(_) => true,
        },
        Err(_) => false,
    }
}

pub const OLD_RUNNING: &str = "前の版(Python 版)の AIM検査データツールが動いています。前の版を終えてから開いてください。";

/// 起動の準備(ブラウザ版・デスクトップ版で同じ)
pub fn startup(mode: &str) {
    crate::logs::info("起動", &format!("起動します {} {}({mode})", crate::config::display_name(), crate::config::version()));
    if let Err(e) = crate::db::prepare() {
        crate::logs::error("起動", &format!("DB を用意できません: {e}"));
    }
}
