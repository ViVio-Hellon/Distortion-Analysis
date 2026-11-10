"""画面から呼ぶ API: 歪・板厚・GOT 補正値・定盤ゼロ点。"""
from __future__ import annotations

from flask import jsonify

from inspection_tool import db, got_correction, settings, workspace
from inspection_tool import vba_compat as vc

from .. import ApiError
from .api import bp
from .common import arg, body, flag, lot_args, refusals


# ---------------------------------------------------------------------------
# 歪・板厚
# ---------------------------------------------------------------------------


@bp.post("/api/analysis/main")
@refusals
def analysis_main():
    folder, lot_, plate_, test = lot_args()
    return jsonify(workspace.main_extract(folder, lot_, plate_, test, flag("anomaly", True)))


@bp.post("/api/analysis/auto")
@refusals
def analysis_auto():
    folder, lot_, plate_, test = lot_args()
    return jsonify(workspace.auto_view(folder, lot_, plate_, test, flag("anomaly", True)))


@bp.post("/api/analysis/hizumi")
@refusals
def analysis_hizumi():
    folder, lot_, plate_, test = lot_args()
    return jsonify(workspace.hizumi_only(folder, lot_, plate_, test, flag("anomaly", True)))


@bp.post("/api/analysis/itaatsu")
@refusals
def analysis_itaatsu():
    folder, lot_, plate_, test = lot_args()
    return jsonify(workspace.itaatsu_only(folder, lot_, plate_, test))


# ---------------------------------------------------------------------------
# GOT 補正値
# ---------------------------------------------------------------------------


@bp.get("/api/got")
@refusals
def got_get():
    folder, lot_, plate_, test = lot_args()
    ctx = workspace.got_context(folder, lot_, plate_, test)
    return jsonify(workspace.got_panel(ctx, arg("cls") or None))


@bp.post("/api/got/calc")
@refusals
def got_calc():
    folder, lot_, plate_, test = lot_args()
    ctx = workspace.got_context(folder, lot_, plate_, test)
    out = workspace.got_panel(ctx, body().get("cls"))
    p = got_correction.Panel(**out["panel"])
    micro = body().get("micro") or ["0", "0", "0"]
    try:
        got_correction.calculate(p, tuple(micro), reload=bool(body().get("reload")))
    except got_correction.GotError as e:
        raise ApiError(str(e), 400, "bad_value")
    out["panel"] = p.to_dict()
    return jsonify(out)


@bp.post("/api/got/apply")
@refusals
def got_apply():
    folder, lot_, plate_, test = lot_args()
    b = body()
    if not got_correction.is_yes(b.get("confirm")):
        if b.get("confirm") in (None, "", " "):
            raise ApiError("反映を取りやめました", 422, "cancelled")
        raise ApiError("何やて？(反映する場合は「YES」を入力してください)", 422, "not_yes")
    ctx = workspace.got_context(folder, lot_, plate_, test)
    detail = workspace.lot_detail(folder, lot_, test)
    info = detail["info"] or {}
    lotctx = got_correction.LotContext(
        material=info.get("material", ""), temper=info.get("temper", ""),
        thickness_text=info.get("thickness", ""), width_text=info.get("width", ""),
        length_text=info.get("length", ""), lot_label=ctx.entry.label, plate=plate_)
    cls = b.get("cls") or got_correction.size_class(ctx.info["width"])

    def _do(conn):
        try:
            return got_correction.apply(conn, mode=b.get("mode", ""), size_cls=cls,
                                        signature=b.get("signature", ""),
                                        new_north=b.get("new_north", ""), new_center=b.get("new_center", ""),
                                        new_south=b.get("new_south", ""), value=b.get("value", ""), lot=lotctx)
        except got_correction.GotConflict as e:
            raise ApiError(str(e), 409, "conflict")
        except got_correction.GotError as e:
            raise ApiError(str(e), 400, "bad_value")
    db.write(_do)
    return jsonify(workspace.got_panel(ctx, cls))


@bp.get("/api/got/values")
def got_values():
    with db.reading() as conn:
        vals = got_correction.current_values(conn)
        rows = conn.execute("SELECT key, updated_at, updated_by FROM got_values").fetchall()
    meta = {r["key"]: {"updated_at": r["updated_at"], "updated_by": r["updated_by"]} for r in rows}
    return jsonify({"values": [{"key": k, "label": got_correction.LABELS[k], "value": vc.format_fixed(vals[k], 3)
                                if vals[k] is not None else "", **meta.get(k, {})} for k in got_correction.KEYS]})


@bp.get("/api/got/history")
def got_history():
    with db.reading() as conn:
        rows = got_correction.history(conn, dedupe=not flag("all"))
    return jsonify({"rows": rows[::-1] if flag("newest_first", True) else rows,
                    "labels": got_correction.HISTORY_LABELS})



@bp.get("/api/zeropoint")
@refusals
def zeropoint():
    name = arg("file")
    files = workspace.zero_point_files()
    if not name:
        return jsonify({"files": files, "threshold": vc.general_text(settings.get("zero_point_threshold"))})
    return jsonify({"files": files, "result": workspace.zero_point_analyze(name, arg("threshold", "0"))})
