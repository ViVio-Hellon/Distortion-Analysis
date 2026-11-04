"""紙面(sheet_model.Sheet)を、旧ブックと同じ書式の xlsx に書く(校正記録・帳票・HIZUMI の「Excelで保存」)。

旧ブックのシートの書式は雛形(templates/sheet_templates.json の「帳票(書式)」「HIZUMI(書式)」「校正記録」)。
列幅・行の高さ・字・罫線・塗り・表示形式(桁数)・結合・印刷範囲・印刷倍率を写す。
"""
from __future__ import annotations

from typing import Any, Iterable, Optional

from . import xlsx_io
from .sheet_model import Sheet

XL_BORDER = {"t": "thin", "m": "medium", "d": "dashed", "o": "dotted", "h": "hair", "w": "double", "k": "thick"}
XL_ALIGN = {"l": "left", "c": "center", "r": "right"}
XL_VALIGN = {"t": "top", "c": "center"}


def is_num(v: Any) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def xl_style(st: dict[str, Any], v: Any, *, default_font: str = "游ゴシック") -> xlsx_io.Style:
    """紙面の書式(fn sz b fc bg al va w bd nf u dg)→ xlsx の書式。"""
    bd = st.get("bd") or ["", "", "", ""]
    nf = str(st.get("nf") or "")
    if nf and not is_num(v) and not hasattr(v, "year") and not hasattr(v, "hour"):
        nf = ""                                   # 文字のセルには表示形式を付けない
    return xlsx_io.Style(
        bold=bool(st.get("b")), size=float(st.get("sz", 11)), color=st.get("fc", "") or "", fill=st.get("bg", "") or "",
        align=XL_ALIGN.get(st.get("al", ""), ""), valign=XL_VALIGN.get(st.get("va", ""), ""), wrap=bool(st.get("w")),
        font=st.get("fn") or default_font, underline=bool(st.get("u")), diag_up=bool(st.get("dg")),
        edges=tuple(XL_BORDER.get(w, "") for w in (bd[0], bd[2], bd[1], bd[3])), num_fmt=nf)


def overlay(tpl: Sheet, data: Sheet) -> Sheet:
    """雛形(書式)に、紙面の値と、紙面で書き換えた書式(色・太字・罫線など)を重ねる。"""
    out = Sheet(data.name)
    out.base = dict(tpl.base)
    out.col_widths = dict(tpl.col_widths)
    out.row_heights = dict(tpl.row_heights)
    out.default_col_width = tpl.default_col_width
    out.default_row_height = tpl.default_row_height
    out.merges = [list(m) for m in (data.merges or tpl.merges)]
    out.page = dict(tpl.page)
    out.hidden_cols = set(getattr(data, "hidden_cols", set()))
    for k, f in tpl.fmt.items():
        out.fmt[k] = dict(f)
    for c, f in data.col_fmt.items():                 # 列ごとの書き換え(列の書式 → 各セル)
        for (r, cc) in list(set(out.fmt) | set(data.values)):
            if cc == c:
                out.fmt.setdefault((r, cc), {}).update(f)
        out.col_fmt[c] = dict(f)
    for k, f in data.fmt.items():
        if f:
            out.fmt.setdefault(k, {}).update(f)
    for k, v in data.values.items():
        out.values[k] = v
    return out


def write(sh: xlsx_io.Sheet, ws: Sheet, *, rows: Optional[Iterable[int]] = None, max_col: int = 70,
          default_font: str = "游ゴシック") -> None:
    """紙面のセル(値か書式のあるもの)を書く。列幅・行の高さ・結合も写す。"""
    keys = set(ws.values) | {k for k, f in ws.fmt.items() if f}
    allowed = set(rows) if rows is not None else None
    for (r, c) in sorted(keys):
        if c > max_col or (allowed is not None and r not in allowed):
            continue
        v = ws.get(r, c)
        sh.set(r, c, v, xl_style(ws.effective(r, c), v, default_font=default_font))
    for c in range(1, max_col + 1):
        sh.col_widths[c] = float(ws.col_widths.get(c, ws.default_col_width))
    sh.row_heights = {r: float(h) for r, h in ws.row_heights.items() if allowed is None or r in allowed}
    sh.merges = [f"{xlsx_io.col_letter(c1)}{r1}:{xlsx_io.col_letter(c2)}{r2}" for r1, c1, r2, c2 in ws.merges]
    sh.hidden_cols = set(getattr(ws, "hidden_cols", set()))
    sh.shapes = [dict(s) for s in ws.shapes if s.get("type") == "rect"]     # 四角の図形(押印欄など)


def apply_page(sh: xlsx_io.Sheet, page: dict[str, Any], *, area: Optional[list[int]] = None) -> None:
    """印刷範囲・向き・倍率(または1ページに合わせる)・横中央・余白。"""
    a = area or page.get("print_area")
    if a:
        r1, c1, r2, c2 = a
        sh.print_area = f"${xlsx_io.col_letter(c1)}${r1}:${xlsx_io.col_letter(c2)}${r2}"
    sh.landscape = bool(page.get("landscape"))
    sh.fit_one_page = bool(page.get("fit"))
    sh.scale = int(page.get("zoom", 100) or 100)
    sh.center_h = bool(page.get("center_h"))
    m = list(page.get("margins_in") or [])
    if len(m) >= 6:
        sh.margins = {"left": m[0], "right": m[1], "top": m[2], "bottom": m[3], "header": m[4], "footer": m[5]}


def apply_template_to(sh: xlsx_io.Sheet, tpl: Sheet) -> None:
    """直接書いた xlsx のシートに、雛形の書式を足す(書いた色・枠・表示形式はそのまま。足りない所を雛形から)。

    HIZUMI のように、値を xlsx に直接書いているシート用。字の種類・大きさ・表示形式・罫線・揃え・列幅・
    行の高さ・印刷設定を雛形から入れる。雛形にだけ書式のあるセル(罫線だけの枠など)も書く。
    """
    r1, c1, r2, c2 = tpl.page.get("print_area") or [1, 1, 60, 40]
    keys = set(sh.cells) | {k for k, f in tpl.fmt.items() if f and k[0] <= r2 and k[1] <= c2}
    for (r, c) in keys:
        v, st = sh.cells.get((r, c), (None, None))
        t = xl_style(tpl.effective(r, c), v)
        if st is None:
            sh.cells[(r, c)] = (v, t)
            continue
        sh.cells[(r, c)] = (v, xlsx_io.Style(
            bold=st.bold or t.bold, size=t.size, color=st.color or t.color, fill=st.fill or t.fill,
            border=st.border, num_fmt=t.num_fmt or st.num_fmt,   # 表示形式は旧ブックの書き方を優先 align=st.align or t.align, wrap=st.wrap or t.wrap,
            font=t.font, underline=st.underline or t.underline, edges=st.edges or t.edges, diag_up=st.diag_up,
            valign=st.valign or t.valign))
    for c in range(1, c2 + 2):
        sh.col_widths[c] = float(tpl.col_widths.get(c, tpl.default_col_width))
    sh.row_heights = {r: float(h) for r, h in tpl.row_heights.items() if r <= r2}
    if not sh.merges:
        sh.merges = [f"{xlsx_io.col_letter(a)}{b}:{xlsx_io.col_letter(d)}{e}" for b, a, e, d in tpl.merges]
    apply_page(sh, tpl.page)
