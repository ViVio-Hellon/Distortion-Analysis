"""表題・積合せ票・表題_2 の印刷用ページ(Excel の紙面をそのまま HTML にする)。

大きさは Excel と同じ単位で決める:
- 列幅(文字数)→ ピクセル = 切り捨て(幅 × 8 + 0.5)(標準フォント 游ゴシック 11 の数字幅 8px)→ pt = px × 0.75
- 行の高さは pt のまま、図形の位置・大きさも pt
ページ設定(印刷範囲・横向き・1ページに収める/拡大率・中央寄せ・余白)はシートが持つ値を使う。
プリンタが印刷できない縁があるので、余白は最低 6mm(python-web-tools と同じ)。
"""
from __future__ import annotations

import math
import re
from typing import Any, Optional

from . import vba_compat as vc
from .printing import BASE_CSS, SAFE_MARGIN_MM, esc
from .sheet_model import Sheet

PT_PER_MM = 72 / 25.4
FONTS = {   # style="…" の中に書くので引用符は '
    "ＭＳ Ｐゴシック": "'ＭＳ Ｐゴシック','MS PGothic','メイリオ','Meiryo'",
    "メイリオ": "'メイリオ','Meiryo'",
    "Meiryo UI": "'Meiryo UI','メイリオ','Meiryo'",
    "游ゴシック": "'游ゴシック','Yu Gothic','YuGothic'",
    "HG丸ｺﾞｼｯｸM-PRO": "'HG丸ｺﾞｼｯｸM-PRO','HGMaruGothicMPRO','メイリオ','Meiryo'",
}
_BORDER = {"t": "1px solid #000", "m": "2px solid #000", "d": "1px dashed #000", "h": "1px dotted #000",
           "o": "1px dotted #000", "k": "3px solid #000", "w": "3px double #000"}


def col_pt(ws: Sheet, c: int) -> float:
    w = ws.col_widths.get(c, ws.default_col_width)
    return math.floor(w * 8 + 0.5) * 0.75


def row_pt(ws: Sheet, r: int) -> float:
    return ws.row_heights.get(r, ws.default_row_height)


def _font(name: Optional[str]) -> str:
    safe = (name or "").replace("'", "").replace('"', "")
    return FONTS.get(safe, f"'{safe}'" if safe else FONTS["游ゴシック"]) + ",sans-serif"


def _cell_css(st: dict[str, Any]) -> str:
    out = [f"font-family:{_font(st.get('fn'))}", f"font-size:{float(st.get('sz', 11))}pt"]
    al = {"l": "left", "c": "center", "r": "right"}.get(st.get("al", ""))
    if al:
        out.append(f"text-align:{al}")
    out.append("vertical-align:" + {"t": "top", "c": "middle"}.get(st.get("va", ""), "bottom"))
    out.append("white-space:pre-wrap" if st.get("w") else "white-space:pre")
    if st.get("b"):
        out.append("font-weight:bold")
    if st.get("fc"):
        out.append(f"color:#{st['fc']}")
    if st.get("bg"):
        out.append(f"background:#{st['bg']}")
    for side, w in zip(("left", "top", "right", "bottom"), st.get("bd") or ["", "", "", ""]):
        if w:
            out.append(f"border-{side}:{_BORDER.get(w, _BORDER['t'])}")
    return ";".join(out)


def _text(v: Any, wrap: bool) -> str:
    if v is None:
        return ""
    s = vc.general_text(v) if not isinstance(v, str) else v
    s = s.replace("\r\n", "\n").replace("\r", "\n")
    if not wrap:
        s = s.replace("\n", "")      # 折り返さないセルでは改行は出ない
    return esc(s)


_NF_DEC = re.compile(r"0\.(0+)")


def num_text(v: Any, nf: str) -> tuple[str, bool]:
    """数値の表示形式(よく使う形だけ): "0.0" "0.000_);[Red]\\(0.000\\)" "0.0_ " など。(文字, 赤か)。

    負の数の書式(2つ目の区切り)に [Red] があれば赤、括弧があれば (1.2) のように出す。日付・文字の書式は標準と同じ。
    """
    secs = nf.split(";")
    pos = secs[0]
    if any(ch in pos.lower() for ch in "ymdh@") or "0" not in pos:
        return vc.general_text(v), False
    m = _NF_DEC.search(pos)
    dec = len(m.group(1)) if m else 0
    if v < 0 and len(secs) > 1:
        t = vc.format_fixed(abs(v), dec)
        return (f"({t})" if "(" in secs[1] else t), "[red]" in secs[1].lower()
    return vc.format_fixed(v, dec), False


def _blank_cell(ws: Sheet, r: int, c: int) -> bool:
    """値も罫線も塗りもないセル(Excel で左の字がはみ出して見える所)。"""
    if ws.get(r, c) not in (None, ""):
        return False
    st = ws.effective(r, c)
    return not any(st.get("bd") or []) and not st.get("bg")


def _spill_cols(ws: Sheet, r: int, c: int, c2: int, cover: dict, span: dict) -> list[int]:
    """左寄せの字(折り返しなし)が右の空いたセルへはみ出す列(Excel と同じ見え方。字を縮めない)。"""
    v = ws.get(r, c)
    st = ws.effective(r, c)
    if not isinstance(v, str) or not v or st.get("w") or st.get("al") in ("c", "r"):
        return []
    if any(st.get("bd") or []):
        return []
    out = []
    for cc in range(c + 1, c2 + 1):
        if (r, cc) in cover or (r, cc) in span or not _blank_cell(ws, r, cc):
            break
        out.append(cc)
    return out


def _cells_html(ws: Sheet, r1: int, r2: int, c1: int, c2: int) -> str:
    cover: dict[tuple[int, int], Any] = {}
    span: dict[tuple[int, int], tuple[int, int]] = {}
    for mr1, mc1, mr2, mc2 in ws.merges:
        span[(mr1, mc1)] = (mr2 - mr1 + 1, mc2 - mc1 + 1)
        for r in range(mr1, mr2 + 1):
            for c in range(mc1, mc2 + 1):
                if (r, c) != (mr1, mc1):
                    cover[(r, c)] = True
    cols = "".join(f'<col style="width:{col_pt(ws, c)}pt">' for c in range(c1, c2 + 1))
    rows = []
    for r in range(r1, r2 + 1):
        tds = []
        spill: set[int] = set()
        for c in range(c1, c2 + 1):
            if (r, c) in cover or c in spill:
                continue
            st = ws.effective(r, c)
            rs, cs = span.get((r, c), (1, 1))
            if (r, c) in span:        # 結合セルの罫線は右下の端のセルの線も使う
                mr2, mc2 = r + rs - 1, c + cs - 1
                bd = list(st.get("bd") or ["", "", "", ""])
                bd[2] = bd[2] or (ws.effective(r, mc2).get("bd") or ["", "", "", ""])[2]
                bd[3] = bd[3] or (ws.effective(mr2, c).get("bd") or ["", "", "", ""])[3]
                st = dict(st, bd=bd)
            if (r, c) not in span:
                cs = 1 + len(_spill_cols(ws, r, c, c2, cover, span))
                spill.update(range(c + 1, c + cs))
            attrs = (f' rowspan="{rs}"' if rs > 1 else "") + (f' colspan="{cs}"' if cs > 1 else "")
            v = ws.get(r, c)
            is_num = isinstance(v, (int, float)) and not isinstance(v, bool)
            if "al" not in st and is_num:
                st = dict(st, al="r")
            if is_num and st.get("nf"):
                text, red = num_text(v, str(st["nf"]))
                if red:
                    st = dict(st, fc="FF0000")
                body = esc(text)
            else:
                body = _text(v, bool(st.get("w")))
            tds.append(f'<td{attrs} style="{_cell_css(st)}">{body}</td>')
        rows.append(f'<tr style="height:{row_pt(ws, r)}pt">{"".join(tds)}</tr>')
    # 幅を列の合計に決める(決めないと固定レイアウトにならず、長い字の列だけ広がる: 目視チェックシートの凡例)
    width = sum(float(col_pt(ws, c)) for c in range(c1, c2 + 1))
    return f'<table class="xs" style="width:{width:.2f}pt"><colgroup>{cols}</colgroup>{"".join(rows)}</table>'


def _shape_html(s: dict[str, Any], dx: float, dy: float) -> str:
    css = [f"left:{s['left'] - dx}pt", f"top:{s['top'] - dy}pt", f"width:{s['width']}pt", f"height:{s['height']}pt",
           f"font-family:{_font(s.get('font'))}", f"font-size:{s.get('size', 11)}pt", f"color:#{s.get('color') or '000000'}"]
    if s.get("line"):
        css.append(f"border:{s['line']}pt solid #{s.get('line_color') or '000000'}")
    if s.get("fill"):
        css.append(f"background:#{s['fill']}")
    if s.get("rotation"):
        css.append(f"transform:rotate({s['rotation']}deg)")
    if s.get("type") == "svg":       # 絵(EMF を SVG にしたもの。枠いっぱいに伸ばす)
        svg = str(s.get("svg", "")).replace("<svg ", '<svg width="100%" height="100%" ', 1)
        return f'<div class="shp pic" style="{";".join(css)}">{svg}</div>'
    if s.get("bold"):
        css.append("font-weight:bold")
    if s.get("type") == "rect":      # 四角(文字の位置は align: l/c/r、anchor: t/m)
        css.append("justify-content:" + {"c": "center", "r": "flex-end"}.get(s.get("align", "l"), "flex-start"))
        css.append("align-items:" + ("center" if s.get("anchor") == "m" else "flex-start"))
        css.append("text-align:" + {"c": "center", "r": "right"}.get(s.get("align", "l"), "left"))
    cls = {"oval": "shp oval", "rect": "shp rc"}.get(str(s.get("type")), "shp tb")
    text = esc(str(s.get("text", "")).replace("\r\n", "\n").replace("\r", "\n"))
    return f'<div class="{cls}" style="{";".join(css)}"><span>{text}</span></div>'


def _area(ws: Sheet) -> tuple[int, int, int, int]:
    area = ws.page.get("print_area")
    if area:
        return tuple(area)  # type: ignore[return-value]
    keys = list(ws.values) + [k for k, f in ws.fmt.items() if f]
    r2 = max([r for r, _c in keys] or [1])
    c2 = max([c for _r, c in keys] or [1])
    return 1, 1, r2, c2


def _used(ws: Sheet, r1: int, c1: int, r2: int, c2: int) -> tuple[int, int, int, int]:
    """印刷範囲のうち、中身(文字・罫線・塗り)のある範囲。空の行・列は紙面に入れない。"""
    used = [(r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)
            if ws.values.get((r, c)) not in (None, "")
            or any((ws.fmt.get((r, c)) or {}).get(k) for k in ("bd", "bg"))]
    for m in ws.merges:                                  # 結合セルは全体を含める
        mr1, mc1, mr2, mc2 = m
        if any(mr1 <= r <= mr2 and mc1 <= c <= mc2 for r, c in used):
            used += [(mr2, mc2)]
    if not used:
        return r1, c1, r2, c2
    return (min(r for r, _c in used), min(c for _r, c in used),
            max(r for r, _c in used), max(c for _r, c in used))


def pages(ws: Sheet) -> tuple[list[str], dict[str, Any]]:
    """紙面(ページごとの HTML)と用紙の設定。"""
    page = ws.page
    r1, c1, r2, c2 = _area(ws)
    landscape = bool(page.get("landscape"))
    paper_w, paper_h = (297.0, 210.0) if landscape else (210.0, 297.0)
    fill = bool(page.get("fill"))                       # 用紙いっぱいに拡大(積合せ票)
    if fill:
        r1, c1, r2, c2 = _used(ws, r1, c1, r2, c2)
    m = ([SAFE_MARGIN_MM] * 4 if fill else
         [max(float(x) * 25.4, SAFE_MARGIN_MM) for x in (page.get("margins_in") or [0.0] * 6)[:4]])
    avail_w = (paper_w - m[0] - m[1]) * PT_PER_MM
    avail_h = (paper_h - m[2] - m[3]) * PT_PER_MM
    x0 = sum(col_pt(ws, c) for c in range(1, c1))
    y0 = sum(row_pt(ws, r) for r in range(1, r1))
    width = sum(col_pt(ws, c) for c in range(c1, c2 + 1))
    heights = [row_pt(ws, r) for r in range(r1, r2 + 1)]
    if not page.get("print_area"):                      # 印刷範囲なし: 図形も入る大きさ
        for s in ws.shapes:
            width = max(width, s["left"] + s["width"] - x0)
    if fill:
        k = min(avail_w / width, avail_h / sum(heights)) if width and sum(heights) else 1.0
        groups = [(r1, r2)]
    elif page.get("fit"):
        k = min(1.0, avail_w / width, avail_h / sum(heights)) if width and sum(heights) else 1.0
        groups = [(r1, r2)]
    else:
        k = float(page.get("zoom", 100)) / 100
        groups, start, acc = [], r1, 0.0
        for i, h in enumerate(heights):
            r = r1 + i
            if acc + h * k > avail_h + 0.01 and r > start:
                groups.append((start, r - 1))
                start, acc = r, 0.0
            acc += h * k
        groups.append((start, r2))
    # 横に入りきらなければ列で区切る(Excel と同じく、下へ進んでから右へ)
    col_groups = [(c1, c2)]
    if not fill and not page.get("fit") and width * k > avail_w + 0.01:
        col_groups, start, acc = [], c1, 0.0
        for c in range(c1, c2 + 1):
            w = col_pt(ws, c)
            if acc + w * k > avail_w + 0.01 and c > start:
                col_groups.append((start, c - 1))
                start, acc = c, 0.0
            acc += w * k
        col_groups.append((start, c2))
    out = []
    for h1, h2 in col_groups:
        gx = sum(col_pt(ws, c) for c in range(1, h1))
        gw = sum(col_pt(ws, c) for c in range(h1, h2 + 1)) if len(col_groups) > 1 else width
        for g1, g2 in groups:
            gy = y0 + sum(row_pt(ws, r) for r in range(r1, g1))
            gh = sum(row_pt(ws, r) for r in range(g1, g2 + 1))
            body = _cells_html(ws, g1, g2, h1, h2)
            shapes = "".join(_shape_html(s, gx, gy) for s in ws.shapes
                             if s["top"] < gy + gh and s["top"] + s["height"] > gy
                             and s["left"] < gx + gw and s["left"] + s["width"] > gx)
            ox = (avail_w - gw * k) / 2 if page.get("center_h") or fill else 0.0
            oy = (avail_h - gh * k) / 2 if page.get("center_v") or fill else 0.0
            out.append(f'<div class="xp" style="left:{max(ox, 0):.2f}pt;top:{max(oy, 0):.2f}pt;width:{gw}pt;'
                       f'height:{gh}pt;transform:scale({k:.4f})">{body}{shapes}</div>')
    return out, {"landscape": landscape, "margins_mm": m, "paper": (paper_w, paper_h)}


CSS = """
.xp{position:absolute;transform-origin:top left;overflow:visible}
table.xs{border-collapse:collapse;table-layout:fixed;color:#000}
table.xs td{padding:0 2px;overflow:hidden;line-height:1.15}
.shp{position:absolute;display:flex;box-sizing:border-box;line-height:1.2;white-space:pre-wrap}
.shp.oval{border-radius:50%;align-items:center;justify-content:center;text-align:center}
.shp.tb{align-items:flex-start;justify-content:flex-start;padding:3.6pt 7.2pt}
.shp.rc{padding:3.6pt 7.2pt}
.shp.pic svg{display:block}
.pg{position:relative;overflow:hidden;background:#fff;page-break-after:always}
.pg:last-child{page-break-after:auto}
body.embed{padding:0;background:#fff}
body.embed .printbar{display:none}
body.embed .pg{box-shadow:none;margin:0 0 6px;outline:1px solid #cbd2d9}
"""


# セルの大きさは変えず、入りきらない文字だけを小さくする(Excel の「縮小して全体を表示」と同じ考え)。
# 幅と高さ(行の高さ)の両方を見る。結合セルは幅だけ見る
FIT_JS = ("function fit(){var tds=document.querySelectorAll('table.xs td');for(var i=0;i<tds.length;i++){"
          "var td=tds[i];if(!td.textContent)continue;var tr=td.parentNode;var hpt=parseFloat(tr.style.height)||0;"
          "var hpx=hpt*96/72;var span=td.rowSpan>1;var fs=parseFloat(getComputedStyle(td).fontSize);var n=0;"
          "while(n<60&&fs>4&&(td.scrollWidth>td.clientWidth+1||(!span&&hpx&&td.offsetHeight>hpx+1))){"
          "fs-=0.5;td.style.fontSize=fs+'px';td.style.lineHeight='1.1';n++;}}}"
          "fit();if(document.fonts&&document.fonts.ready)document.fonts.ready.then(fit);")


def render_page(ws: Sheet, title: str, *, embed: bool = False, zoom: float = 1.0, note: str = "") -> str:
    bodies, setup = pages(ws)
    pw, ph = setup["paper"]
    ml, mr, mt, mb = setup["margins_mm"]
    orient = "landscape" if setup["landscape"] else "portrait"
    page_css = (f"@page{{size:A4 {orient};margin:{mt}mm {mr}mm {mb}mm {ml}mm}}"
                f"@media screen{{.pg{{width:{pw}mm;height:{ph}mm;margin:0 auto 12px;box-shadow:0 1px 4px rgba(0,0,0,.3)}}"
                f".pg>.in{{position:absolute;left:{ml}mm;top:{mt}mm;right:{mr}mm;bottom:{mb}mm}}}}"
                f"@media print{{.pg{{width:{pw - ml - mr}mm;height:{ph - mt - mb - 0.5}mm}}.pg>.in{{position:absolute;inset:0}}}}")
    if embed:
        page_css += f"body.embed .pg{{zoom:{zoom}}}"
    html_pages = "".join(f'<div class="pg"><div class="in">{b}</div></div>' for b in bodies)
    bar = ('<div class="printbar"><button type="button" class="primary" id="doPrint">印刷する</button>'
           '<button type="button" id="doClose">閉じる</button>'
           f'<span class="note">{esc(note) if note else ""}印刷ダイアログで用紙(A4・{"横" if setup["landscape"] else "縦"})と'
           '倍率「100%(既定)」を確認してください。</span></div>')
    script = ("<script>(function(){var p=document.getElementById('doPrint');if(p)p.addEventListener('click',"
              "function(){window.print();});var c=document.getElementById('doClose');if(c)c.addEventListener("
              "'click',function(){window.close();});" + FIT_JS + "})();</script>")
    cls = ' class="embed"' if embed else ""
    return (f'<!doctype html><html lang="ja"><head><meta charset="utf-8"><title>{esc(title)}</title>'
            f'<style>{BASE_CSS}{CSS}{page_css}</style></head><body{cls}>{bar}{html_pages}{script}</body></html>')
