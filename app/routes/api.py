"""画面から呼ぶ API(返すのは画面に必要な値の全体)。"""
from __future__ import annotations

import datetime as dt
import os

from flask import Blueprint, Response, jsonify

from inspection_tool import db, got_correction, hyoudai_service, report_service, report_view, settings, shikake_service, workspace
from inspection_tool import vba_compat as vc

from .. import ApiError
from .common import arg, body, flag, lot_args, refusals

bp = Blueprint("api", __name__)


def _today() -> dt.date:
    return dt.date.today()


# ---------------------------------------------------------------------------
# ロット・板
# ---------------------------------------------------------------------------


@bp.get("/api/lots")
@refusals
def lots():
    return jsonify({"lots": workspace.lots(flag("test"))})


@bp.get("/api/lot")
@refusals
def lot():
    folder, lot_, _plate, test = lot_args()
    return jsonify(workspace.lot_detail(folder, lot_, test))


@bp.get("/api/plate")
@refusals
def plate():
    folder, lot_, plate_, test = lot_args()
    return jsonify(workspace.plate_detail(folder, lot_, plate_, test))


@bp.get("/api/plate/images")
@refusals
def plate_images():
    """画像検査の一覧(表面・裏面 × A〜C × 1〜10)。"""
    folder, lot_, plate_, test = lot_args()
    return jsonify(workspace.plate_images(folder, lot_, plate_, test))


@bp.get("/api/plate/image")
@refusals
def plate_image():
    """画像検査の画像1枚(そのまま返す。名前に更新時刻を付けて呼ぶので長めにキャッシュしてよい)。"""
    from flask import send_file
    folder, lot_, plate_, test = lot_args()
    path, mime = workspace.plate_image_file(folder, lot_, plate_, test, arg("name"))
    resp = send_file(path, mimetype=mime, conditional=True, max_age=3600)
    resp.headers["Cache-Control"] = "private, max-age=3600"
    return resp


@bp.get("/api/progress")
@refusals
def progress():
    """工程バーの済・未(画面の表示用。業務データは変えない)。"""
    folder, lot_, plate_, test = lot_args()
    return jsonify(workspace.progress(folder, lot_, plate_, test))


@bp.get("/api/jyouban/raw")
@refusals
def jyouban_raw():
    """板歪可視化ビューアへ渡す JYOUBAN.csv の中身(ダウンロードではなく画面内で使う)。"""
    folder, lot_, plate_, test = lot_args()
    text = workspace.jyouban_text(folder, lot_, plate_, test)
    return Response(text, mimetype="text/plain; charset=utf-8")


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


@bp.post("/api/itaatsu/match")
@refusals
def itaatsu_match():
    """板厚合わせ(ﾏｲｸﾛﾒｰﾀ入力 → 補正値と段ごとの平均)。"""
    from inspection_tool import itaatsu
    folder, lot_, plate_, test = lot_args()
    res = workspace.itaatsu_for(folder, lot_, plate_, test)
    micro = {}
    for k, v in (body().get("micrometer") or {}).items():
        if v in (None, ""):
            micro[k] = None
        else:
            try:
                micro[k] = vc.to_double(v)
            except ValueError:
                raise ApiError("ﾏｲｸﾛﾒｰﾀの値は数値で入力してください", 400, "bad_value")
    return jsonify({"rows": itaatsu.thickness_match(res, micro)})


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


@bp.get("/api/zeropoint")
@refusals
def zeropoint():
    name = arg("file")
    files = workspace.zero_point_files()
    if not name:
        return jsonify({"files": files, "threshold": vc.general_text(settings.get("zero_point_threshold"))})
    return jsonify({"files": files, "result": workspace.zero_point_analyze(name, arg("threshold", "0"))})


# ---------------------------------------------------------------------------
# 設定・取り込み・フォルダ参照
# ---------------------------------------------------------------------------


def _log_state() -> dict:
    """ログをいまどこに書いているか(出力パスに届かなければ、その理由)。"""
    from inspection_tool import logging_utils, log_names
    return {"dir": logging_utils.log_dir(), "local": logging_utils.local_dir(), "why": logging_utils.fallback_why,
            "files": [log_names.day_log(dt.date.today()), log_names.record_log(dt.date.today())]}


@bp.get("/api/settings")
def settings_get():
    return jsonify({"fields": settings.describe(), "data_dir": settings.config.data_dir(), "log": _log_state()})


@bp.post("/api/settings")
def settings_save():
    try:
        settings.save(body().get("values") or {})
    except settings.SettingsError as e:
        raise ApiError(str(e), 400, "bad_value")
    log = _log_state()
    msg = "設定を保存しました"
    if log["why"]:
        msg += "。ログの出力パスに書けないので、この端末に書きます"
    return jsonify({"fields": settings.describe(), "message": msg, "log": log})


@bp.post("/api/import/workbook")
@refusals
def import_workbook():
    path = str(body().get("path") or "").strip()
    if not path:
        raise ApiError("取り込むブックのパスを入力してください", 400, "bad_value")
    return jsonify(workspace.import_workbook(path) | {"message": "取り込みました"})


@bp.get("/api/fs/list")
def fs_list():
    """フォルダの参照(設定画面用)。フォルダ名と、指定した拡張子のファイル名だけを返す。"""
    path = arg("path")
    exts = tuple(e.lower() for e in arg("ext", "").split(",") if e)
    from inspection_tool import reach
    if not path:
        if os.name == "nt":
            import string
            # 切れたネットワークドライブで待ち続けないよう、時間を区切って確かめる
            roots = [f"{d}:\\" for d in string.ascii_uppercase if reach.reachable(f"{d}:\\", timeout=1.0)]
        else:
            roots = ["/"]
        return jsonify({"path": "", "parent": "", "dirs": roots, "files": []})
    if not reach.reachable(path):
        raise ApiError(f"フォルダに届きません: {path}(ネットワークを確かめてください)", 503, "unreachable")
    if not os.path.isdir(path):
        raise ApiError(f"フォルダが見つかりません: {path}", 404, "not_found")
    dirs, files = [], []
    try:
        for name in sorted(os.listdir(path))[:500]:
            p = os.path.join(path, name)
            if os.path.isdir(p):
                dirs.append(name)
            elif exts and name.lower().endswith(exts):
                files.append(name)
    except OSError as e:
        raise ApiError(f"フォルダを開けません: {e}", 422, "os_error")
    parent = os.path.dirname(path.rstrip("\\/")) if path.rstrip("\\/") != path[:3] else ""
    return jsonify({"path": path, "parent": parent, "dirs": dirs, "files": files})
