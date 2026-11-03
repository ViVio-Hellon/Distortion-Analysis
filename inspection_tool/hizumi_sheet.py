"""HIZUMI シート(歪情報+板厚情報)の印刷ページと Excel 保存。

VBA の HIZUMI シートの配置(印刷範囲 B2:AC45、A4横1ページ、ヘッダ左「LOT情報 ロット 板」):

    B2 【歪情報】            H2 異常値発生場所(データ置き換え済み)  ※G2 が赤枠の見本
                              H3 LOT情報 …
    B3:D6 平均値/最大値/最小値/差(μm、表示 "0")
    B8:D9 幅反り/丈反り(μm)
    B11 歪算出、B12:D20 LT LU LD UP CT DW RU RD RT(OBLIQUEHIZUMI)
    G4 座標(mm)、H4:AB4 X、G5:G45 Y(黒地に白文字、表示 "0")、H5:AB45 歪(3色スケール)
    B22 【板厚情報】、B23:E30 ITAATSU シート B2:E9 の写し、B27 座標
"""
from __future__ import annotations

import math
from typing import Any, Optional

from . import vba_compat as vc
from . import xlsx_io
from .hizumi import EXPLANATION, POSITION_ORDER, POSITIONS, HizumiResult
from .itaatsu import ItaatsuResult
from .printing import PageSetup, Report, color_scale_3, esc, render


def _f0(v: Any) -> str:
    return "" if v in (None, "") else vc.format_fixed(v, 0)


def wireframe_svg(res: HizumiResult, width: int = 520, height: int = 300) -> str:
    """定盤歪グラフ(Excel の 3D ワイヤーフレーム面の代わり)。"""
    g = res.grid
    ny, nx = len(g), len(g[0])
    lo, hi = res.minimum, res.maximum
    span = (hi - lo) or 1.0
    # 斜投影: x は右、y は奥(右上)、z は上
    def proj(r: int, c: int) -> tuple[float, float]:
        x = c / (nx - 1)
        y = 1 - r / (ny - 1)
        z = (g[r][c] - lo) / span
        px = 40 + x * (width - 200) + y * 120
        py = height - 40 - y * 90 - z * (height - 170)
        return px, py
    lines = []
    for r in range(ny):
        pts = " ".join(f"{proj(r, c)[0]:.1f},{proj(r, c)[1]:.1f}" for c in range(nx))
        lines.append(f'<polyline points="{pts}" fill="none" stroke="#2f5f9e" stroke-width="0.6"/>')
    for c in range(nx):
        pts = " ".join(f"{proj(r, c)[0]:.1f},{proj(r, c)[1]:.1f}" for r in range(ny))
        lines.append(f'<polyline points="{pts}" fill="none" stroke="#b03a3d" stroke-width="0.5"/>')
    return (f'<svg viewBox="0 0 {width} {height}" width="{width}" height="{height}" xmlns="http://www.w3.org/2000/svg" '
            f'font-family="Meiryo UI" font-size="10">'
            f'<text x="{width / 2}" y="14" text-anchor="middle" font-size="12" font-weight="bold">定盤歪グラフ</text>'
            + "".join(lines)
            + f'<text x="6" y="{height / 2}" transform="rotate(-90 10 {height / 2})" text-anchor="middle">定盤から板上部までの距離（μm）</text>'
            f'<text x="{width / 2}" y="{height - 8}" text-anchor="middle">定盤位置座標（mm）　中心を（0,0）</text></svg>')


def _grid_table(res: HizumiResult, marks: Optional[str] = None) -> str:
    color = color_scale_3([v for row in res.grid for v in row])
    marked = set(POSITIONS.get(marks, [])) if marks else set()
    head = "".join(f'<th class="ax">{esc(_f0(x))}</th>' for x in res.x_axis)
    rows = []
    for r, row in enumerate(res.grid):
        cells = []
        for c, v in enumerate(row):
            style = f"background:{color(v)}"
            cls = []
            if res.anomaly[r][c]:
                cls.append("anom")
            if (r, c) in marked:
                cls.append("mark")
            cells.append(f'<td class="{" ".join(cls)}" style="{style}">{esc(_f0(v))}</td>')
        rows.append(f'<tr><th class="ax">{esc(_f0(res.y_axis[r]))}</th>{"".join(cells)}</tr>')
    return (f'<table class="g grid"><tr><th class="ax">座標(mm)</th>{head}</tr>{"".join(rows)}</table>')


def _left_block(res: Optional[HizumiResult], it: Optional[ItaatsuResult]) -> str:
    parts = []
    if res is not None:
        st = [("平均値", res.average), ("最大値", res.maximum), ("最小値", res.minimum), ("差", res.difference)]
        rows = "".join(f'<tr><th>{k}</th><td class="r">{esc(_f0(v))}</td><td>μm</td></tr>' for k, v in st)
        sori = (f'<tr><th>幅反り</th><td class="r">{esc(vc.general_text(res.haba_max))}</td><td>μm</td></tr>'
                f'<tr><th>丈反り</th><td class="r">{esc(vc.general_text(res.take_max))}</td><td>μm</td></tr>')
        obl = "".join(f'<tr><th>{esc(k)}</th><td class="r">{esc(vc.general_text(v))}</td><td>μm</td></tr>'
                      for k, v in res.oblique)
        parts.append(f'<div class="b">【歪情報】</div><table class="g s">{rows}</table>'
                     f'<table class="g s" style="margin-top:2mm">{sori}</table>'
                     f'<div class="b" style="margin-top:2mm">歪算出</div><table class="g s">{obl}</table>')
    if it is not None:
        blk = it.sheet_block()
        def cell(v: Any, r: int, j: int) -> str:
            if v is None:
                return "<td></td>"
            if isinstance(v, str):
                return f"<th>{esc(v)}</th>"
            if r >= 5 and j >= 1:   # C7:E9 だけが "0.000"
                return f'<td class="r">{esc(vc.format_fixed(v, 3))}</td>'
            return f'<td class="r">{esc(vc.general_text(v))}</td>'
        body = []
        for i, row in enumerate(blk):
            if i == 4:
                row = ["座標"] + row[1:]
            body.append("<tr>" + "".join(cell(v, i, j) for j, v in enumerate(row)) + "</tr>")
        parts.append(f'<div class="b" style="margin-top:3mm">【板厚情報】</div><table class="g s">{"".join(body)}</table>')
    return "".join(parts)


CSS = """
.wrap{display:flex;gap:4mm;align-items:flex-start}
table.s th{font-weight:normal;text-align:left;background:#fff}
table.grid{font-size:6.2pt}
table.grid td{min-width:7.2mm;text-align:right;padding:0 2px;height:3.4mm}
table.grid th.ax{background:#000;color:#fff;font-weight:normal;padding:0 2px;text-align:right}
td.anom{outline:2px solid #ff0000;outline-offset:-2px}
td.mark{outline:2px solid #00ff00;outline-offset:-2px}
.legend{font-size:7pt;margin-bottom:1mm}
.legend i{display:inline-block;width:5mm;height:3mm;outline:2px solid #ff0000;outline-offset:-2px;vertical-align:middle;margin-right:2mm}
"""


def print_page(label: str, res: Optional[HizumiResult], it: Optional[ItaatsuResult], marks: Optional[str] = None) -> str:
    rep = Report(title=f"HIZUMI {label}", setup=PageSetup(header_left=label), extra_css=CSS)
    right = ""
    if res is not None:
        right = (f'<div class="legend"><i></i>異常値発生場所（データ置き換え済み）</div>'
                 f'<div class="legend">{esc(label)}</div>{_grid_table(res, marks)}')
    left = _left_block(res, it)
    chart = wireframe_svg(res) if res is not None else ""
    rep.add_sheet(f'<div class="wrap"><div>{left}<div style="margin-top:3mm">{chart}</div></div><div>{right}</div></div>')
    return render(rep)


def to_workbook(label: str, res: Optional[HizumiResult], it: Optional[ItaatsuResult]) -> xlsx_io.Workbook:
    """HIZUMI シートと同じ番地に書いた xlsx(グラフ・図形なし)。"""
    wb = xlsx_io.Workbook()
    sh = wb.add_sheet("HIZUMI")
    S = xlsx_io.Style
    small = S(size=8)
    sh.set_ref("B2", "【歪情報】", small)
    if res is not None:
        sh.set_ref("H2", "異常値発生場所（データ置き換え済み）", small)
        sh.merges += ["H2:AB2", "H3:AB3"]
        sh.set_ref("G2", None, S(size=8, color="FF0000", edges=("medium",) * 4))   # 凡例の枠(旧ブックと同じ中線)
        sh.set_ref("H3", label, small)
        for i, (k, v) in enumerate([("平均値", res.average), ("最大値", res.maximum), ("最小値", res.minimum),
                                    ("差", res.difference)]):
            sh.set(3 + i, 2, k, small)
            sh.set(3 + i, 3, v, S(size=8, num_fmt="0"))
            sh.set(3 + i, 4, "μm", small)
        sh.set(8, 2, "幅反り", small); sh.set(8, 3, res.haba_max, small); sh.set(8, 4, "μm", small)
        sh.set(9, 2, "丈反り", small); sh.set(9, 3, res.take_max, small); sh.set(9, 4, "μm", small)
        sh.set(11, 2, "歪算出", small)
        for i, (k, v) in enumerate(res.oblique):
            sh.set(12 + i, 2, k, small); sh.set(12 + i, 3, v, small); sh.set(12 + i, 4, "μm", small)
        axis = S(size=8, color="FFFFFF", fill="000000", num_fmt="0_ ")
        sh.set(4, 7, "座標(mm)", S(size=8, color="FFFFFF", fill="000000"))
        for c, x in enumerate(res.x_axis):
            sh.set(4, 8 + c, x, axis)
        color = color_scale_3([v for row in res.grid for v in row])
        for r, row in enumerate(res.grid):
            sh.set(5 + r, 7, res.y_axis[r], axis)
            for c, v in enumerate(row):
                sh.set(5 + r, 8 + c, v, S(size=8, num_fmt="0_ ;[Red]-0 ", fill=color(v).lstrip("#").upper(),
                                          edges=("medium",) * 4 if res.anomaly[r][c] else ()))
        sh.set(47, 2, EXPLANATION, S(size=8, wrap=True))
        sh.merges.append("B47:AA59")
    if it is not None:
        sh.set(22, 2, "【板厚情報】", small)
        for i, row in enumerate(it.sheet_block()):
            for j, v in enumerate(row):
                if v is not None:
                    sh.set(23 + i, 2 + j, v, S(size=8, num_fmt="0.000_ ;[Red]-0.000 " if i >= 5 and j >= 1 else ""))
        sh.set(27, 2, "座標", small)
    # 旧ブックの HIZUMI シートと同じ書式(列幅・行の高さ・字 游ゴシック 8・表示形式・罫線・印刷 横 1ページ)
    from . import xlsx_sheet
    from .hyoudai import template
    xlsx_sheet.apply_template_to(sh, template("HIZUMI(書式)", with_page=True))
    sh.print_area = "$B$2:$AC$45"
    sh.header_left = label
    return wb


def positions_legend() -> list[dict]:
    return [{"name": k, "cells": POSITIONS[k]} for k in POSITION_ORDER]
