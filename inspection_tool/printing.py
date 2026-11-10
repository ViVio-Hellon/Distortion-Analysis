"""印刷用ページ(VBA のシート作成 + PageSetup の置き換え)。

python-web-tools の printing.py と同じ方式: HTML と印刷用 CSS(`@page`)で紙面を作り、
ブラウザの印刷で出す。ファイルのダウンロードは使わない。

    .Orientation = xlLandscape   → @page { size: A4 landscape }
    .FitToPagesWide/Tall = 1     → 1ページ分の .sheet に収まるよう縮小(fit)
    .LeftHeader / .RightHeader   → ページ上部の左右の文字
"""
from __future__ import annotations

from typing import Any

import datetime as dt
import html
from dataclasses import dataclass, field

LANDSCAPE = "landscape"
PORTRAIT = "portrait"
SAFE_MARGIN_MM = 6.0   # プリンタが印刷できない縁(python-web-tools と同じ下限)
PAPER_MM = {"A4": (210.0, 297.0)}


def esc(v: object) -> str:
    return html.escape("" if v is None else str(v))


@dataclass
class PageSetup:
    paper: str = "A4"
    orientation: str = LANDSCAPE
    margin_mm: float = SAFE_MARGIN_MM
    header_left: str = ""
    header_center: str = ""
    header_right: str = ""      # "&D  印刷" の &D は印刷日に置き換える
    fit_one_page: bool = True

    @property
    def margin(self) -> float:
        return max(self.margin_mm, SAFE_MARGIN_MM)

    def size(self) -> tuple[float, float]:
        w, h = PAPER_MM[self.paper]
        return (h, w) if self.orientation == LANDSCAPE else (w, h)


@dataclass
class Report:
    title: str
    setup: PageSetup = field(default_factory=PageSetup)
    sheets: list[str] = field(default_factory=list)
    extra_css: str = ""

    def add_sheet(self, body: str) -> None:
        self.sheets.append(body)


BASE_CSS = """
*{box-sizing:border-box}
html,body{margin:0;padding:0}
body{font-family:"Meiryo UI","Meiryo","Yu Gothic UI",sans-serif;color:#000;font-size:9pt}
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
  background:#1f2933;color:#fff;font:14px "Meiryo UI",sans-serif;margin:-12px -12px 12px}
.printbar button{font:inherit;padding:6px 14px;border-radius:4px;border:1px solid #9aa5b1;background:#fff;color:#1f2933;cursor:pointer}
.printbar button.primary{background:#2f5f9e;color:#fff;border-color:#2f5f9e}
.printbar .note{opacity:.8;font-size:12px}
@media screen{body{background:#e5e7eb;padding:12px}.sheet{background:#fff;margin:0 auto 12px;box-shadow:0 1px 4px rgba(0,0,0,.3)}}
@media print{.printbar{display:none}body{background:#fff}}
"""

# 「閉じる」: デスクトップ版(Tauri)は外枠にその窓を閉じてもらう。ブラウザ版はタブを閉じる
CLOSE_JS = ("(window.__TAURI__&&window.__TAURI__.core?window.__TAURI__.core.invoke('close_window')"
            ":window.close())")


FIT_SCRIPT = """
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
""".replace("__CLOSE__", CLOSE_JS)


# 罫線の種類(紙面の書式 bd の 1 文字)→ 印刷の線。帳票・表題・積合せ票・校正記録…どの紙面もここを使う
BORDER_CSS = {"t": "1px solid #000", "m": "2px solid #000", "d": "1px dashed #000", "h": "1px dotted #000",
              "o": "1px dotted #000", "k": "3px solid #000", "w": "3px double #000"}


def border_css(bd: Any) -> list[str]:
    """セルの罫線(左・上・右・下)の CSS。知らない種類は細線。"""
    return [f"border-{side}:{BORDER_CSS.get(w, BORDER_CSS['t'])}"
            for side, w in zip(("left", "top", "right", "bottom"), bd or ["", "", "", ""]) if w]


def print_bar(note_html: str) -> str:
    """印刷ページの上の帯(「印刷する」「閉じる」と注意書き)。note_html は無害化済みの文字。"""
    return ('<div class="printbar"><button type="button" class="primary" id="doPrint">印刷する</button>'
            '<button type="button" id="doClose">閉じる</button>'
            f'<span class="note">{note_html}</span></div>')


def render(report: Report, *, note: str = "") -> str:
    st = report.setup
    w, h = st.size()
    m = st.margin
    today = dt.date.today()
    right = st.header_right.replace("&D", f"{today.year}/{today.month}/{today.day}")
    page_css = (f"@page{{size:{st.paper} {st.orientation};margin:{m}mm}}"
                f"@media screen{{.sheet{{width:{w}mm;height:{h}mm;padding:{m}mm}}}}"
                f"@media print{{.sheet{{width:{w - 2 * m}mm;height:{h - 2 * m - 1}mm}}}}")
    header = ""
    if st.header_left or st.header_center or right:
        header = (f'<div class="ph"><span>{esc(st.header_left)}</span><span>{esc(st.header_center)}</span>'
                  f'<span>{esc(right)}</span></div>')
    pages = "".join(f'<div class="sheet">{header}<div class="fit">{body}</div></div>' for body in report.sheets)
    bar = print_bar(esc(note or "印刷ダイアログで用紙(A4)と向きを確認してください。色を出すには「背景のグラフィック」を有効にします。"))
    return (f'<!doctype html><html lang="ja"><head><meta charset="utf-8"><title>{esc(report.title)}</title>'
            f'<style>{BASE_CSS}{page_css}{report.extra_css}</style></head><body>{bar}{pages}{FIT_SCRIPT}</body></html>')


def color_scale_3(values: list[float]):
    """Excel の3色カラースケール(最小=青 / 50%点=白 / 最大=赤)。VBA の色をそのまま使う。

    最小 13011546 = RGB(90,138,198)、50% 16776444 = RGB(252,253,255)、最大 7039480 = RGB(248,105,107)
    50% は PERCENTILE(区間の線形補間)。
    """
    s = sorted(values)
    n = len(s)
    lo, hi = s[0], s[-1]
    rank = 0.5 * (n - 1)
    k = int(rank)
    mid = s[k] + (s[min(k + 1, n - 1)] - s[k]) * (rank - k)
    c1, c2, c3 = (90, 138, 198), (252, 253, 255), (248, 105, 107)

    def mix(a, b, t):
        return tuple(round(a[i] + (b[i] - a[i]) * t) for i in range(3))

    def color(v: float) -> str:
        if v <= mid:
            t = 0.0 if mid == lo else (v - lo) / (mid - lo)
            rgb = mix(c1, c2, max(0.0, min(1.0, t)))
        else:
            t = 1.0 if hi == mid else (v - mid) / (hi - mid)
            rgb = mix(c2, c3, max(0.0, min(1.0, t)))
        return "#%02x%02x%02x" % rgb
    return color
