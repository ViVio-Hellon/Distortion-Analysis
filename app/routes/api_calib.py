"""画面から呼ぶ API: 校正記録。"""
from __future__ import annotations

from flask import jsonify

from inspection_tool import workspace

from .. import ApiError
from .api import bp, _today
from .common import body, lot_args, refusals


# ---------------------------------------------------------------------------
# 校正記録
# ---------------------------------------------------------------------------


@bp.get("/api/calib")
@refusals
def calib_get():
    return jsonify(workspace.calib_state())


@bp.post("/api/calib/load")
@refusals
def calib_load():
    folder, lot_, plate_, test = lot_args()
    out = workspace.calib_load(folder, lot_, plate_, test, _today())
    return jsonify(out | workspace.calib_state())


@bp.post("/api/calib/save")
@refusals
def calib_save():
    out = workspace.calib_save(int(body().get("version", 0)), _today())
    return jsonify(out | workspace.calib_state())


@bp.post("/api/calib/judge")
@refusals
def calib_judge():
    workspace.calib_judge(int(body().get("version", 0)))
    return jsonify(workspace.calib_state())


@bp.post("/api/calib/clear")
@refusals
def calib_clear():
    workspace.calib_clear(int(body().get("version", 0)))
    return jsonify(workspace.calib_state())


@bp.post("/api/calib/settings")
@refusals
def calib_settings():
    """判定の基準値(人測定平均値・1*2真値・ブロックゲージ・許容値・測定日のメモ)。"""
    workspace.calib_set_settings(int(body().get("version", 0)), dict(body().get("values") or {}))
    return jsonify(workspace.calib_state())


@bp.post("/api/calib/blank")
@refusals
def calib_blank():
    """指定した日を記録なし(「-」)にする(part: touch / laser / both)。"""
    b = body()
    workspace.calib_blank(int(b.get("version", 0)), b.get("day"), str(b.get("part", "")))
    return jsonify(workspace.calib_state())


@bp.post("/api/calib/baselines")
@refusals
def calib_baselines():
    """校正板の寸法の組(日ごとの入れ直し)。"""
    workspace.calib_set_baselines(int(body().get("version", 0)), list(body().get("baselines") or []))
    return jsonify(workspace.calib_state())


@bp.post("/api/calib/edit")
@refusals
def calib_edit():
    cells = body().get("cells") or {}
    if not isinstance(cells, dict):
        raise ApiError("入力が不正です", 400, "bad_value")
    workspace.calib_edit(int(body().get("version", 0)), cells)
    return jsonify(workspace.calib_state())


# ---------------------------------------------------------------------------
# 定盤ゼロ点
# ---------------------------------------------------------------------------
