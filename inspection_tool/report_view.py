"""帳票(AIM実績)の表示用データ・印刷用ページ・Excel 保存。

印刷は VBA の PageSetup と同じ: A4 横・1ページに収める・印刷範囲 A1:AC(最終行+5)・
非表示列(B:C, G:K, O)は出さない・左ヘッダ「AIM実績」・右ヘッダ「(印刷日)  印刷」。
"""
from __future__ import annotations

import datetime as dt
from typing import Any

from . import vba_compat as vc
from . import xlsx_io
from .printing import PageSetup, Report, esc, render
from .sheet_model import Sheet

MAX_COL = 61
FONT = '"HGPｺﾞｼｯｸM","HGPGothicM","Meiryo UI","Meiryo",sans-serif'


def display_text(v: Any) -> str:
    """Excel の「標準」表示。"""
    return vc.general_text(v)


def edit_text(v: Any) -> str:
    """セルを書き換えるときに入っている文字(数式バーの文字)。"""
    if isinstance(v, dt.datetime):
        if v.hour == 0 and v.minute == 0 and v.second == 0:
            return f"{v.year}/{v.month}/{v.day}"
        return f"{v.year}/{v.month}/{v.day} {v.hour}:{v.minute:02d}:{v.second:02d}"
    if isinstance(v, dt.time):
        return f"{v.hour}:{v.minute:02d}:{v.second:02d}"
    return display_text(v)


def _compact(st: dict[str, Any]) -> dict[str, Any]:
    out = {k: v for k, v in st.items() if k in ("fc", "bg", "u", "b", "sz", "al", "dg") and v}
    bd = st.get("bd")
    if bd and any(bd):
        out["bd"] = bd
    return out


def to_view(doc: dict[str, Any], version: int) -> dict[str, Any]:
    """画面に渡す形(セルは疎に送る)。"""
    ws = Sheet.from_doc(doc["sheet"])
    last = ws.end_up(1)
    max_row = max(ws.used_rows(), last + 21)
    cells = []
    keys = set(ws.values) | {k for k, f in ws.fmt.items() if f}
    for (r, c) in sorted(keys):
        if c > MAX_COL:
            continue
        v = ws.values.get((r, c))
        st = _compact(ws.effective(r, c))
        item: dict[str, Any] = {"r": r, "c": c}
        if v is not None:
            item["t"] = display_text(v)
            item["e"] = edit_text(v)
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                item["n"] = 1
        if st:
            item["s"] = st
        cells.append(item)
    col_styles = {str(c): _compact(f) for c, f in ws.col_fmt.items() if _compact(f)}
    return {
        "version": version,
        "lot": doc.get("lot"),
        "options": doc.get("options"),
        "created_at": doc.get("created_at"),
        "updated_at": doc.get("updated_at"),
        "form": doc.get("form"),
        "show_packing": doc.get("show_packing", False),
        "sheet": {
            "last": last, "max_row": max_row, "max_col": MAX_COL, "cells": cells, "col_styles": col_styles,
            "base": ws.base, "hidden_cols": sorted(ws.hidden_cols), "page": ws.page,
        },
    }


# ---------------------------------------------------------------------------
# 印刷
# ---------------------------------------------------------------------------

_W = {"t": "1px solid #000", "m": "2px solid #000"}


def _cell_css(st: dict[str, Any]) -> str:
    parts = []
    if st.get("fc"):
        parts.append(f"color:#{st['fc']}")
    if st.get("bg"):
        parts.append(f"background:#{st['bg']}")
    if st.get("u"):
        parts.append("text-decoration:underline")
    if st.get("b"):
        parts.append("font-weight:bold")
    if st.get("sz"):
        parts.append(f"font-size:{st['sz']}pt")
    if st.get("al") == "c":
        parts.append("text-align:center")
    bd = st.get("bd") or ["", "", "", ""]
    for side, w in zip(("left", "top", "right", "bottom"), bd):
        if w:
            parts.append(f"border-{side}:{_W[w]}")
    if st.get("dg"):
        parts.append("background-image:linear-gradient(to top right,transparent calc(50% - .6px),#000 50%,"
                     "transparent calc(50% + .6px))")
    return ";".join(parts)


def sheet_table(ws: Sheet, r1: int, r2: int, c1: int, c2: int, *, skip_hidden: bool = True) -> str:
    rows = []
    cols = [c for c in range(c1, c2 + 1) if not (skip_hidden and c in ws.hidden_cols)]
    for r in range(r1, r2 + 1):
        tds = []
        for c in cols:
            v = ws.get(r, c)
            st = ws.effective(r, c)
            cls = "n" if isinstance(v, (int, float)) and not isinstance(v, bool) else ""
            text = esc(display_text(v)).replace("\n", "<br>")
            tds.append(f'<td class="{cls}" style="{_cell_css(st)}">{text}</td>')
        rows.append(f'<tr class="{"h" if r == 1 else ""}">{"".join(tds)}</tr>')
    return f'<table class="rp">{"".join(rows)}</table>'


CSS = f"""
table.rp{{border-collapse:collapse;font-family:{FONT};font-size:12pt}}
table.rp td{{padding:0 4px;height:20px;white-space:nowrap;vertical-align:middle}}
table.rp td.n{{text-align:right}}
table.rp tr.h td{{height:30px;text-align:center;white-space:pre-line;font-size:11pt}}
"""


def print_page(doc: dict[str, Any]) -> str:
    ws = Sheet.from_doc(doc["sheet"])
    page = ws.page
    area = page.get("print_area") or [1, 1, ws.end_up(1) + 5, 29]
    r1, c1, r2, c2 = area
    lot = (doc.get("lot") or {}).get("label", "")
    rep = Report(title=f"帳票 AIM実績 {lot}",
                 setup=PageSetup(header_left=page.get("header_left", "AIM実績"),
                                 header_right=page.get("header_right", "&D  印刷")),
                 extra_css=CSS)
    rep.add_sheet(sheet_table(ws, r1, r2, c1, c2))
    return render(rep)


# ---------------------------------------------------------------------------
# Excel
# ---------------------------------------------------------------------------

_XW = {"t": "thin", "m": "medium"}


def to_workbook(doc: dict[str, Any]) -> xlsx_io.Workbook:
    ws = Sheet.from_doc(doc["sheet"])
    wb = xlsx_io.Workbook()
    sh = wb.add_sheet("帳票")
    keys = set(ws.values) | {k for k, f in ws.fmt.items() if f}
    for c in ws.col_fmt:
        keys |= {(r, c) for (r, cc) in ws.values if cc == c}
    for (r, c) in sorted(keys):
        st = ws.effective(r, c)
        bd = st.get("bd") or ["", "", "", ""]
        style = xlsx_io.Style(
            bold=bool(st.get("b")), size=float(st.get("sz", 11)), color=st.get("fc", ""), fill=st.get("bg", ""),
            align="center" if st.get("al") == "c" else "", wrap=(r == 1), font=st.get("font", "HGPｺﾞｼｯｸM"),
            underline=bool(st.get("u")), diag_up=bool(st.get("dg")),
            edges=tuple(_XW.get(w, "") for w in (bd[0], bd[2], bd[1], bd[3])),
            num_fmt="h:mm" if isinstance(ws.get(r, c), dt.time) else "",
        )
        sh.set(r, c, ws.get(r, c), style)
    sh.hidden_cols = set(ws.hidden_cols)
    page = ws.page
    area = page.get("print_area")
    if area:
        sh.print_area = f"$A$1:${xlsx_io.col_letter(area[3])}${area[2]}"
    sh.header_left = page.get("header_left", "")
    sh.header_right = page.get("header_right", "")
    if page.get("margins"):
        sh.margins = dict(page["margins"])
    for c in range(1, 62):
        sh.col_widths[c] = 7 if c != 8 else 18
    return wb
