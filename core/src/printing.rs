//! 印刷用ページ(Python 版 printing.py と同じ HTML を作る)。

use crate::pyjson::float_repr;

pub const SAFE_MARGIN_MM: f64 = 6.0;

/// html.escape(quote=True)
pub fn esc(s: &str) -> String {
    s.replace('&', "&amp;").replace('<', "&lt;").replace('>', "&gt;").replace('"', "&quot;").replace('\'', "&#x27;")
}

#[derive(Clone, Debug)]
pub struct PageSetup {
    pub landscape: bool,
    pub margin_mm: f64,
    pub header_left: String,
    pub header_center: String,
    pub header_right: String,
}

impl Default for PageSetup {
    fn default() -> Self {
        PageSetup { landscape: true, margin_mm: SAFE_MARGIN_MM, header_left: String::new(), header_center: String::new(), header_right: String::new() }
    }
}

pub struct Report {
    pub title: String,
    pub setup: PageSetup,
    pub sheets: Vec<String>,
    pub extra_css: String,
}

impl Report {
    pub fn new(title: &str, setup: PageSetup, extra_css: &str) -> Report {
        Report { title: title.into(), setup, sheets: Vec::new(), extra_css: extra_css.into() }
    }
    pub fn add_sheet(&mut self, body: String) {
        self.sheets.push(body);
    }
}

pub const BASE_CSS: &str = "
*{box-sizing:border-box}
html,body{margin:0;padding:0}
body{font-family:\"Meiryo UI\",\"Meiryo\",\"Yu Gothic UI\",sans-serif;color:#000;font-size:9pt}
.sheet{page-break-after:always;position:relative;overflow:hidden}
.sheet:last-child{page-break-after:auto}
.ph{display:flex;justify-content:space-between;font-size:8pt;margin-bottom:2mm}
.fit{transform-origin:top left}
table.g{border-collapse:collapse}
table.g td,table.g th{border:1px solid #000;padding:1px 3px;font-variant-numeric:tabular-nums}
table.g th{background:#f0f0f0}
.r{text-align:right}.c{text-align:center}.b{font-weight:bold}
.red{color:#c00}.blue{color:#00f}
.printbar{position:sticky;top:0;z-index:5;display:flex;gap:8px;align-items:center;padding:8px 12px;
  background:#1f2933;color:#fff;font:14px \"Meiryo UI\",sans-serif;margin:-12px -12px 12px}
.printbar button{font:inherit;padding:6px 14px;border-radius:4px;border:1px solid #9aa5b1;background:#fff;color:#1f2933;cursor:pointer}
.printbar button.primary{background:#2f5f9e;color:#fff;border-color:#2f5f9e}
.printbar .note{opacity:.8;font-size:12px}
@media screen{body{background:#e5e7eb;padding:12px}.sheet{background:#fff;margin:0 auto 12px;box-shadow:0 1px 4px rgba(0,0,0,.3)}}
@media print{.printbar{display:none}body{background:#fff}}
";

pub const CLOSE_JS: &str = "(window.__TAURI__&&window.__TAURI__.core?window.__TAURI__.core.invoke('close_window'):window.close())";

pub fn fit_script() -> String {
    "
<script>
(function(){
  function fit(){
    document.querySelectorAll('.sheet').forEach(function(s){
      var f=s.querySelector('.fit'); if(!f) return;
      f.style.transform='none';
      var sw=s.clientWidth - parseFloat(getComputedStyle(s).paddingLeft)*2;
      var sh=s.clientHeight - parseFloat(getComputedStyle(s).paddingTop)*2;
      var k=Math.min(1, sw/f.scrollWidth, sh/f.scrollHeight);
      f.style.transform='scale('+k+')';
    });
  }
  window.addEventListener('load', fit); window.addEventListener('beforeprint', fit);
  var p=document.getElementById('doPrint'); if(p) p.addEventListener('click', function(){ fit(); window.print(); });
  var c=document.getElementById('doClose'); if(c) c.addEventListener('click', function(){ __CLOSE__; });
})();
</script>
"
    .replace("__CLOSE__", CLOSE_JS)
}

/// 罫線の種類 → 印刷の線
pub fn border_line(w: &str) -> &'static str {
    match w {
        "m" => "2px solid #000",
        "d" => "1px dashed #000",
        "h" | "o" => "1px dotted #000",
        "k" => "3px solid #000",
        "w" => "3px double #000",
        _ => "1px solid #000",
    }
}

pub fn border_css(bd: Option<&serde_json::Value>) -> Vec<String> {
    let empty = vec![serde_json::json!(""); 4];
    let arr = bd.and_then(|v| v.as_array()).filter(|a| !a.is_empty()).cloned().unwrap_or(empty);
    ["left", "top", "right", "bottom"]
        .iter()
        .zip(arr.iter())
        .filter(|(_, w)| crate::pyval::truthy(w))
        .map(|(side, w)| format!("border-{side}:{}", border_line(w.as_str().unwrap_or(""))))
        .collect()
}

pub fn print_bar(note_html: &str) -> String {
    format!("<div class=\"printbar\"><button type=\"button\" class=\"primary\" id=\"doPrint\">印刷する</button><button type=\"button\" id=\"doClose\">閉じる</button><span class=\"note\">{note_html}</span></div>")
}

pub fn render(report: &Report, note: &str) -> String {
    let st = &report.setup;
    let (w, h) = if st.landscape { (297.0, 210.0) } else { (210.0, 297.0) };
    let m = st.margin_mm.max(SAFE_MARGIN_MM);
    let today = crate::clock::today();
    use chrono::Datelike;
    let right = st.header_right.replace("&D", &format!("{}/{}/{}", today.year(), today.month(), today.day()));
    let orient = if st.landscape { "landscape" } else { "portrait" };
    let page_css = format!(
        "@page{{size:A4 {orient};margin:{}mm}}@media screen{{.sheet{{width:{}mm;height:{}mm;padding:{}mm}}}}@media print{{.sheet{{width:{}mm;height:{}mm}}}}",
        float_repr(m),
        float_repr(w),
        float_repr(h),
        float_repr(m),
        float_repr(w - 2.0 * m),
        float_repr(h - 2.0 * m - 1.0)
    );
    let header = if !st.header_left.is_empty() || !st.header_center.is_empty() || !right.is_empty() {
        format!("<div class=\"ph\"><span>{}</span><span>{}</span><span>{}</span></div>", esc(&st.header_left), esc(&st.header_center), esc(&right))
    } else {
        String::new()
    };
    let pages: String = report.sheets.iter().map(|b| format!("<div class=\"sheet\">{header}<div class=\"fit\">{b}</div></div>")).collect();
    let bar = print_bar(&esc(if note.is_empty() { "印刷ダイアログで用紙(A4)と向きを確認してください。色を出すには「背景のグラフィック」を有効にします。" } else { note }));
    format!(
        "<!doctype html><html lang=\"ja\"><head><meta charset=\"utf-8\"><title>{}</title><style>{BASE_CSS}{page_css}{}</style></head><body>{bar}{pages}{}</body></html>",
        esc(&report.title),
        report.extra_css,
        fit_script()
    )
}

/// Excel の3色カラースケール(最小=青 / 50%点=白 / 最大=赤)
pub struct ColorScale {
    lo: f64,
    hi: f64,
    mid: f64,
}

pub fn color_scale_3(values: &[f64]) -> ColorScale {
    let mut s = values.to_vec();
    s.sort_by(|a, b| a.partial_cmp(b).unwrap());
    let n = s.len();
    let rank = 0.5 * (n as f64 - 1.0);
    let k = rank.trunc() as usize;
    let mid = s[k] + (s[(k + 1).min(n - 1)] - s[k]) * (rank - k as f64);
    ColorScale { lo: s[0], hi: s[n - 1], mid }
}

impl ColorScale {
    pub fn color(&self, v: f64) -> String {
        let mix = |a: [f64; 3], b: [f64; 3], t: f64| -> [i64; 3] { [0, 1, 2].map(|i| crate::vba::py_round(a[i] + (b[i] - a[i]) * t) as i64) };
        let (c1, c2, c3) = ([90.0, 138.0, 198.0], [252.0, 253.0, 255.0], [248.0, 105.0, 107.0]);
        let rgb = if v <= self.mid {
            let t = if self.mid == self.lo { 0.0 } else { (v - self.lo) / (self.mid - self.lo) };
            mix(c1, c2, t.clamp(0.0, 1.0))
        } else {
            let t = if self.hi == self.mid { 1.0 } else { (v - self.mid) / (self.hi - self.mid) };
            mix(c2, c3, t.clamp(0.0, 1.0))
        };
        format!("#{:02x}{:02x}{:02x}", rgb[0], rgb[1], rgb[2])
    }
}
