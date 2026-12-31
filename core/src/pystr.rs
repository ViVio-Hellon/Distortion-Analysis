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

/// Python 3.12 以降の sum()(浮動小数は補正つきの足し算。結果が Python と同じになる)
pub fn py_sum<I: IntoIterator<Item = f64>>(xs: I) -> f64 {
    let mut f = 0.0f64;
    let mut c = 0.0f64;
    for x in xs {
        let t = f + x;
        if f.abs() >= x.abs() {
            c += (f - t) + x;
        } else {
            c += (x - t) + f;
        }
        f = t;
    }
    if c != 0.0 && c.is_finite() {
        f += c;
    }
    f
}

/// Python の数(int か float)。印刷ページの寸法の書き方(50 / 50.0)を Python と同じにするため
#[derive(Clone, Copy, Debug, PartialEq)]
pub enum PN {
    I(i64),
    F(f64),
}

impl PN {
    pub fn from_json(v: &serde_json::Value) -> PN {
        if let Some(i) = v.as_i64() {
            if !v.is_f64() {
                return PN::I(i);
            }
        }
        PN::F(v.as_f64().unwrap_or(0.0))
    }
    pub fn f(self) -> f64 {
        match self {
            PN::I(i) => i as f64,
            PN::F(f) => f,
        }
    }
    pub fn add(self, o: PN) -> PN {
        match (self, o) {
            (PN::I(a), PN::I(b)) => PN::I(a + b),
            _ => PN::F(self.f() + o.f()),
        }
    }
    pub fn sub(self, o: PN) -> PN {
        match (self, o) {
            (PN::I(a), PN::I(b)) => PN::I(a - b),
            _ => PN::F(self.f() - o.f()),
        }
    }
    /// sum(浮動小数の並び)。空なら 0(int)
    pub fn sum(xs: Vec<f64>) -> PN {
        if xs.is_empty() {
            PN::I(0)
        } else {
            PN::F(py_sum(xs))
        }
    }
}

impl std::fmt::Display for PN {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        match self {
            PN::I(i) => write!(f, "{i}"),
            PN::F(x) => write!(f, "{}", crate::pyjson::float_repr(*x)),
        }
    }
}
