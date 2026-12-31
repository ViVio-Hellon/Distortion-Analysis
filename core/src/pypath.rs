//! Python の os.path と同じ書き方(Windows は \ と / の両方を区切りとみなす)。

pub fn is_sep(c: char) -> bool {
    if cfg!(windows) {
        c == '\\' || c == '/'
    } else {
        c == '/'
    }
}

pub const SEP: &str = if cfg!(windows) { "\\" } else { "/" };

/// os.path.join(a, b)
pub fn join(a: &str, b: &str) -> String {
    if a.is_empty() {
        return b.to_string();
    }
    if b.starts_with(is_sep) || (cfg!(windows) && b.len() >= 2 && b.as_bytes()[1] == b':') {
        return b.to_string();
    }
    if a.ends_with(is_sep) {
        format!("{a}{b}")
    } else {
        format!("{a}{SEP}{b}")
    }
}

pub fn join_all(parts: &[&str]) -> String {
    let mut out = String::new();
    for (i, p) in parts.iter().enumerate() {
        out = if i == 0 { p.to_string() } else { join(&out, p) };
    }
    out
}

/// os.path.split の頭(dirname)
pub fn dirname(p: &str) -> String {
    match p.rfind(is_sep) {
        Some(i) => {
            let head = &p[..=i];
            let stripped = head.trim_end_matches(is_sep);
            if stripped.is_empty() || (cfg!(windows) && stripped.len() == 2 && stripped.ends_with(':')) {
                head.to_string()
            } else {
                stripped.to_string()
            }
        }
        None => String::new(),
    }
}

/// os.path.basename
pub fn basename(p: &str) -> String {
    match p.rfind(is_sep) {
        Some(i) => p[i + 1..].to_string(),
        None => p.to_string(),
    }
}

/// os.path.splitext → (root, ext)
pub fn splitext(p: &str) -> (String, String) {
    let base_start = p.rfind(is_sep).map(|i| i + 1).unwrap_or(0);
    let base = &p[base_start..];
    let lead = base.chars().take_while(|c| *c == '.').count();
    match base[lead..].rfind('.') {
        Some(i) => {
            let at = base_start + lead + i;
            (p[..at].to_string(), p[at..].to_string())
        }
        None => (p.to_string(), String::new()),
    }
}
