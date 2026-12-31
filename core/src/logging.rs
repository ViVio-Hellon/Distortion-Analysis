//! 連携契約の部品が使うログの入口(中身は logs)。
pub fn info(name: &str, msg: &str) {
    crate::logs::log(crate::logs::Level::Info, if name.is_empty() { "起動" } else { name }, msg);
}
pub fn warning(name: &str, msg: &str) {
    crate::logs::log(crate::logs::Level::Warning, if name.is_empty() { "起動" } else { name }, msg);
}
