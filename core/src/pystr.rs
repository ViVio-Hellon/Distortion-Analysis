//! Python の文字列の小さな部品。

/// str.splitlines()(\n \r \r\n などで分け、行末は付けない)
pub fn splitlines(s: &str) -> Vec<String> {
    let mut out = Vec::new();
    let mut cur = String::new();
    let mut chars = s.chars().peekable();
    while let Some(c) = chars.next() {
        match c {
            '\r' => {
                if chars.peek() == Some(&'\n') {
                    chars.next();
                }
                out.push(std::mem::take(&mut cur));
            }
            '\n' | '\u{0b}' | '\u{0c}' | '\u{1c}' | '\u{1d}' | '\u{1e}' | '\u{85}' | '\u{2028}' | '\u{2029}' => out.push(std::mem::take(&mut cur)),
            c => cur.push(c),
        }
    }
    if !cur.is_empty() {
        out.push(cur);
    }
    out
}

/// str.isdigit()(1文字。Unicode の数字。丸数字・上付きも含む)
pub fn isdigit(c: char) -> bool {
    if c.is_ascii_digit() {
        return true;
    }
    // Numeric_Type=Decimal/Digit の主なもの
    c.to_digit(10).is_some()
        || matches!(c as u32, 0x00B2 | 0x00B3 | 0x00B9 | 0x2070 | 0x2074..=0x2079 | 0x2080..=0x2089 | 0x2460..=0x2468 | 0x2474..=0x247C | 0x2488..=0x2490 | 0x24F5..=0x24FD | 0x24EA | 0x24FF | 0x2776..=0x277E | 0x2780..=0x2788 | 0x278A..=0x2792)
        || (c.is_numeric() && unicode_decimal(c))
}

fn unicode_decimal(c: char) -> bool {
    // 全角数字などの Nd(NFKC 後はほぼ ASCII になるので、ここに来るのはまれ)
    let n = c as u32;
    (0xFF10..=0xFF19).contains(&n) || (0x0660..=0x0669).contains(&n) || (0x06F0..=0x06F9).contains(&n) || (0x0966..=0x096F).contains(&n)
}
