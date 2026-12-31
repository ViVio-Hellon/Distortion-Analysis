//! 連携契約の部品(contract・instance)が使う、このツールの名前と置き場所。

/// 連携契約のアプリID(config/app.json と同じ。試験で確かめる)
pub const APP_ID: &str = "nlm.aim-inspection";
pub const VERSION: &str = env!("CARGO_PKG_VERSION");
pub const HOST: &str = "127.0.0.1";

/// この端末の置き場所の下のフォルダ(無ければ作る)
pub fn local_dir(sub: &str) -> std::path::PathBuf {
    let d = crate::config::data_dir().join(sub);
    let _ = std::fs::create_dir_all(&d);
    d
}

#[cfg(test)]
mod tests {
    #[test]
    fn app_json_と同じ() {
        assert_eq!(super::APP_ID, crate::config::app_id());
        assert_eq!(super::VERSION, crate::config::version());
    }
}
