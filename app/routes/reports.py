"""印刷用ページ(/report/…)と「Excelで保存」(/api/excel/…)。

Excel は設定の「帳票・日報などのExcel保存先」の下に種類ごとのフォルダを作って保存する
(ブラウザのダウンロードは使わない)。
"""
from __future__ import annotations

import datetime as dt
import os
import re

from flask import Blueprint, Response, jsonify

from inspection_tool import calibration as cal
from inspection_tool import db, hizumi_sheet, report_service, report_view, settings, workspace
from inspection_tool.printing import PageSetup, Report, esc, render

from .. import ApiError
from .common import arg, flag, lot_args, refusals

bp = Blueprint("reports", __name__)


def _safe(name: str) -> str:
    return re.sub(r'[\\/:*?"<>|\s]+', "_", name).strip("_") or "noname"


def excel_path(kind: str, filename: str) -> str:
    base = settings.get("excel_output_dir")
    if not base:
        raise ApiError("設定の「帳票・日報などのExcel保存先」が空です", 422, "no_output_dir")
    from inspection_tool import reach
    if not reach.reachable(base):
        raise ApiError(f"Excel保存先({base})に届きません。ネットワークか設定を確かめてください。", 503, "unreachable")
    return os.path.join(base, kind, _safe(filename) + ".xlsx")


def _html(s: str) -> Response:
    return Response(s, mimetype="text/html; charset=utf-8")


# ---------------------------------------------------------------------------
# HIZUMI(歪情報+板厚情報)
# ---------------------------------------------------------------------------


@bp.get("/report/hizumi")
@refusals
def report_hizumi():
    folder, lot_, plate_, test = lot_args()
    d = workspace.analysis_for_print(folder, lot_, plate_, test, flag("anomaly", True))
    kind = arg("kind", "main")
    res = d.get("hizumi_obj") if kind in ("main", "hizumi") else None
    it = d.get("itaatsu_obj") if kind in ("main", "itaatsu") else None
    if res is None and it is None:
        raise ApiError("対象のデータがありません。")
    return _html(hizumi_sheet.print_page(d["label"], res, it, arg("marks") or None))


@bp.post("/api/excel/hizumi")
@refusals
def excel_hizumi():
    folder, lot_, plate_, test = lot_args()
    d = workspace.analysis_for_print(folder, lot_, plate_, test, flag("anomaly", True))
    kind = arg("kind", "main")
    res = d.get("hizumi_obj") if kind in ("main", "hizumi") else None
    it = d.get("itaatsu_obj") if kind in ("main", "itaatsu") else None
    if res is None and it is None:
        raise ApiError("対象のデータがありません。")
    wb = hizumi_sheet.to_workbook(d["label"], res, it)
    lot8 = workspace.resolve(folder, lot_, test).lot8.strip()
    path = excel_path("HIZUMI", f"{dt.datetime.now():%Y%m%d_%H%M}_{lot8}_{plate_}")
    try:
        wb.save(path)
    except OSError as e:
        raise ApiError(f"保存できませんでした: {path}({e})", 422, "os_error")
    return jsonify({"path": path, "message": f"保存しました: {path}"})


# ---------------------------------------------------------------------------
# 校正記録
# ---------------------------------------------------------------------------

_CAL_CSS = """
table.cal{font-size:7.5pt}
table.cal td{min-width:9mm;height:4.6mm;text-align:right;padding:0 2px}
table.cal td.big{font-size:12pt;text-align:center}
table.cal th{font-weight:normal}
"""


def calib_table_html(doc: dict, rows: range = range(1, 40), cols: range = range(1, 31)) -> str:
    from inspection_tool import vba_compat as vc
    from inspection_tool import xlsx_io
    vals, styles = doc.get("values", {}), doc.get("styles", {})
    out = []
    for r in rows:
        cells = []
        for c in cols:
            ref = f"{xlsx_io.col_letter(c)}{r}"
            v = vals.get(ref)
            st = styles.get(ref, {})
            cls = "big" if v == "○" else ""
            style = f"color:#{st['color']}" if st.get("color") else ""
            text = calib_display(v, r, c)
            if isinstance(v, (int, float)) and v < 0 and (3 <= c <= 21) and 9 <= r <= 39:
                style = "color:#c00"
            cells.append(f'<td class="{cls}" style="{style}">{esc(text)}</td>')
        out.append("<tr>" + "".join(cells) + "</tr>")
    return '<table class="g cal">' + "".join(out) + "</table>"


def calib_display(v, r: int, c: int) -> str:
    """校正記録のセルの見え方(全クリアで設定した表示形式: 負の数は括弧)。"""
    from inspection_tool import vba_compat as vc
    if not isinstance(v, (int, float)) or isinstance(v, bool):
        return "" if v is None else str(v)
    if 9 <= r <= 39 and 3 <= c <= 13:
        s = vc.format_fixed(abs(v), 1)
        return f"({s})" if v < 0 else s
    if 9 <= r <= 39 and 15 <= c <= 21:
        s = vc.format_fixed(abs(v), 3)
        return f"({s})" if v < 0 else s
    return vc.general_text(v)


@bp.get("/report/calibration")
def report_calibration():
    """VBA の校正記録シートと同じ紙面(B1:AJ40・A4 縦・43%・横は中央)。セルの大きさは変えず、
    入りきらない文字だけ小さくする。列で 2 ページ(表=記録 B〜W・裏=基準値 X〜AJ)。両面印刷で1枚にする。"""
    from inspection_tool import hyoudai_view
    with db.reading() as conn:
        s, _ver = cal.load_sheet(conn)
    return _html(hyoudai_view.render_page(cal.print_sheet(s), "校正記録",
                                          note="両面印刷(表=記録・裏=基準値で1枚)にしてください。"))


@bp.post("/api/excel/calibration")
def excel_calibration():
    """校正記録を「Excelで保存」(履歴保存と同じファイル名で、設定の保存先すべてへ)。"""
    with db.reading() as conn:
        s, _ver = cal.load_sheet(conn)
    files = cal.save_files(s, settings.get("calib_output_dirs"), dt.date.today())
    return jsonify({"files": files})


# ---------------------------------------------------------------------------
# 帳票(AIM実績)
# ---------------------------------------------------------------------------


def _report_doc() -> dict:
    doc, _ver = report_service.current()
    if doc is None:
        raise ApiError("帳票を出力して下さい", 422, "no_report")
    return doc


@bp.get("/report/aim")
def report_aim():
    return _html(report_view.print_page(_report_doc()))


@bp.post("/api/excel/report")
def excel_report():
    doc = _report_doc()
    lot = (doc.get("lot") or {}).get("lot", "")[:8].strip()
    path = excel_path("帳票", f"{dt.datetime.now():%Y%m%d_%H%M}_{lot}")
    try:
        report_view.to_workbook(doc).save(path)
    except OSError as e:
        raise ApiError(f"保存できませんでした: {path}({e})", 422, "os_error")
    return jsonify({"path": path, "message": f"保存しました: {path}"})


# ---------------------------------------------------------------------------
# 表題・積合せ票・表題_2
# ---------------------------------------------------------------------------


@bp.get("/report/hyoudai")
@refusals
def report_hyoudai():
    from inspection_tool import hyoudai_service, hyoudai_view
    name = arg("sheet", "表題")
    ws = hyoudai_service.sheet(name)
    zoom = 0.4
    try:
        zoom = min(1.0, max(0.1, float(arg("zoom", "0.4"))))
    except ValueError:
        pass
    return _html(hyoudai_view.render_page(ws, name, embed=flag("embed"), zoom=zoom))


# ---------------------------------------------------------------------------
# 目視チェックシート(VBA は 高精度公差.xlsx の「目視チェックシート」をそのまま印刷していた)
# ---------------------------------------------------------------------------


@bp.get("/report/checksheet")
def report_checksheet():
    from inspection_tool import hyoudai, hyoudai_view
    ws = hyoudai.template("目視チェックシート", with_page=True)
    zoom = 0.6
    try:
        zoom = min(1.0, max(0.1, float(arg("zoom", "0.6"))))
    except ValueError:
        pass
    return _html(hyoudai_view.render_page(ws, "目視チェックシート", embed=flag("embed"), zoom=zoom))
