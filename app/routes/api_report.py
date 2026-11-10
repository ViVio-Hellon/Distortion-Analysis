"""画面から呼ぶ API: 帳票(AIM実績)・仕掛データ・表題/積合せ票。"""
from __future__ import annotations

from flask import jsonify

from inspection_tool import hyoudai_service, report_service, report_view, shikake_service, workspace

from .. import ApiError
from .api import bp
from .common import arg, body, lot_args, refusals


# ---------------------------------------------------------------------------
# 帳票(AIM実績)
# ---------------------------------------------------------------------------


def _report_reply(out: dict) -> dict:
    """手続きの結果に、保存後の帳票(画面用)を付ける。質問で止まったときはそのまま。"""
    if "prompt" not in out:
        doc, ver = report_service.current()
        out["state"] = report_view.to_view(doc, ver) if doc else None
    return out


@bp.get("/api/report")
@refusals
def report_get():
    doc, ver = report_service.current()
    return jsonify({"state": report_view.to_view(doc, ver) if doc else None, "version": ver})


@bp.post("/api/report/build")
@refusals
def report_build():
    """帳票出力(UserForm1.CommandButton15)"""
    folder, lot_, _plate, test = lot_args()
    b = body()
    entry = workspace.resolve(folder, lot_, test)
    out = report_service.build(entry, workspace.data_dir(), int(b.get("version") or 0), list(b.get("answers") or []),
                               b.get("started"), b.get("options"))
    return jsonify(_report_reply(out))


@bp.post("/api/report/op")
@refusals
def report_op():
    b = body()
    out = report_service.run(str(b.get("op", "")), int(b.get("version") or 0), list(b.get("answers") or []),
                             b.get("started"), b.get("options"), b.get("params") or {})
    return jsonify(_report_reply(out))


# ---------------------------------------------------------------------------
# 仕掛データ(引当一覧・オーダー一覧)
# ---------------------------------------------------------------------------


def _report_lots() -> list[str]:
    """いまの帳票のロットNo(D列、データ行の重複なし)。"""
    from inspection_tool.sheet_model import Sheet, cstr
    doc, _ver = report_service.current()
    if not doc:
        return []
    ws = Sheet.from_doc(doc["sheet"])
    lots: list[str] = []
    for r in range(2, ws.end_up(1) + 1):
        v = cstr(ws.get(r, 4))
        if v and v not in lots:
            lots.append(v)
    return lots


@bp.get("/api/shikake/status")
@refusals
def shikake_status():
    st = shikake_service.status()
    st["report_lots"] = _report_lots()
    return jsonify(st)


@bp.post("/api/shikake/import")
@refusals
def shikake_import():
    """引当表作成 / オーダー更新(kind=both なら両方)"""
    kind = str(body().get("kind", "both"))
    kinds = ["hiki", "order"] if kind == "both" else [kind]
    done, errors = [], []
    for k in kinds:
        try:
            done.append(shikake_service.import_list(k))
        except shikake_service.ShikakeError as e:
            errors.append(str(e))
    if errors and not done:
        raise ApiError("\n".join(errors), 422, "not_loaded")
    return jsonify({"done": done, "errors": errors})


@bp.get("/api/hyoudai")
@refusals
def hyoudai_state():
    return jsonify(hyoudai_service.view())


@bp.post("/api/hyoudai/op")
@refusals
def hyoudai_op():
    b = body()
    return jsonify(hyoudai_service.run(str(b.get("op", "")), int(b.get("version") or 0), b.get("params") or {}))


@bp.get("/api/shikake/lot")
@refusals
def shikake_lot():
    lots = [x for x in arg("lots").split(",") if x] or _report_lots()
    out = shikake_service.lot_rows(lots)
    out["lots"] = lots
    return jsonify(out)


@bp.get("/api/shikake/list")
@refusals
def shikake_list():
    kind = arg("kind", "hiki")
    if kind not in ("hiki", "order"):
        raise ApiError("一覧の種類が正しくありません")
    try:
        offset, limit = max(0, int(arg("offset", "0"))), min(500, max(1, int(arg("limit", "200"))))
    except ValueError:
        raise ApiError("表示する範囲が正しくありません")
    return jsonify(shikake_service.page(kind, arg("q").strip(), offset, limit))


@bp.get("/api/shikake/probe")
@refusals
def shikake_probe():
    return jsonify(shikake_service.probe())
