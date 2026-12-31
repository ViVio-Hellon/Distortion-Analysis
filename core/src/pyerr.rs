//! Python の OSError の書き方(画面に出す文を Python 版と同じにする)。

/// str(OSError)("[Errno 2] No such file or directory: 'path'" の形)
pub fn os_error(e: &std::io::Error, path: &str) -> String {
    let (no, text) = match e.kind() {
        std::io::ErrorKind::NotFound => (2, "No such file or directory"),
        std::io::ErrorKind::PermissionDenied => (13, "Permission denied"),
        std::io::ErrorKind::AlreadyExists => (17, "File exists"),
        _ => return e.to_string(),
    };
    format!("[Errno {no}] {text}: '{path}'")
}
