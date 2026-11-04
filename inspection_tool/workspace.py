"""画面の操作1つ1つに対応する業務処理(設定・NAS・解析・DB をつなぐ)。

VBA の隠しシートのうち、後の操作が読むもの:
- DATA       … 最後に読み込んだ JYOUBAN(校正値Save が寸法を写す)
- KouseiData … 最後に読み込んだ校正値(校正値Save がレーザー値を写す)
これらはブックに保存されて残っていたので、ここでも PC ごとに DB(app_meta)へ残す。
"""
from __future__ import annotations

import datetime as dt
import json
import os
import sqlite3
from dataclasses import dataclass
from typing import Any, Optional

from . import calibration as cal
from . import db, got_correction, hizumi, itaatsu, jyouban, nas_data, settings, zero_point
from . import vba_compat as vc
from .logging_utils import get_logger


class Refused(Exception):
    """業務上できない(画面に出す文)。"""

    def __init__(self, message: str, status: int = 422, code: str = "refused") -> None:
        super().__init__(message)
        self.message = message
        self.status = status
        self.code = code


def need_reach(path: str, what: str) -> str:
    """共有フォルダに届くかを短い時間で確かめる。届かなければすぐ断る(オフラインで待ち続けて画面が止まらないように)。"""
    from . import reach
    if not reach.reachable(path):
        get_logger("workspace").warning("届きません: %s %s", what, path)
        raise Refused(f"{what}({path})に届きません。ネットワーク(NAS)につながっているか、設定の参照先を確かめてください。",
                      503, "unreachable")
    return path


def data_dir() -> str:
    return need_reach(settings.get("nas_data_dir"), "検査データのフォルダ")


# ---------------------------------------------------------------------------
# ロット・板
# ---------------------------------------------------------------------------


def lots(test_mode: bool) -> list[dict]:
    d = data_dir()
    path = os.path.join(d, "DIRINFO2.csv")
    if not os.path.isdir(d):
        raise Refused(f"{d} に参照フォルダがありません。設定の「検査データのフォルダ」を確認してください。")
    if not os.path.isfile(path):
        raise Refused(f"ファイルが見つかりません: {path}")
    return [e.__dict__ | {"lot8": e.lot8} for e in nas_data.list_lots(d, test_mode)]


def resolve(folder: str, lot: str, test_mode: bool) -> nas_data.LotEntry:
    try:
        return nas_data.resolve_lot(data_dir(), folder, lot, test_mode)
    except nas_data.LotChanged as e:
        raise Refused(str(e), status=409, code="lot_changed")


def lot_detail(folder: str, lot: str, test_mode: bool) -> dict:
    e = resolve(folder, lot, test_mode)
    st = nas_data.lot_state(data_dir(), e)
    li = st.lotinfo
    return {
        "entry": e.__dict__,
        "has_itainfo": st.has_itainfo, "has_lotinfo": st.has_lotinfo,
        "plate_count": st.plate_count_label, "plates": st.plates,
        "info": None if li is None else {
            "material": li.material, "temper": li.temper, "thickness": li.thickness_text,
            "width": li.width_text, "length": li.length_text, "use_code": li.use_code,
            "use_name": li.use_name, "vc_upper": li.vc_upper, "vc_lower": li.vc_lower,
        },
    }


def plate_path(e: nas_data.LotEntry, plate: str, name: str) -> str:
    if not plate or "/" in plate or "\\" in plate or ".." in plate:
        raise Refused("板番号が不正です", status=400, code="bad_value")
    return os.path.join(data_dir(), e.folder, plate, name)


def plate_images(folder: str, lot: str, plate: str, test_mode: bool) -> dict:
    """画像検査の一覧(P00n 直下の F_/B_ 画像。無い枠は空)。"""
    from . import plate_images as pi
    e = resolve(folder, lot, test_mode)
    pdir = os.path.dirname(plate_path(e, plate, "x"))
    out = pi.layout(pdir)
    out["plate"] = plate
    return out


def plate_image_file(folder: str, lot: str, plate: str, test_mode: bool, name: str) -> tuple[str, str]:
    """画像1枚(決まった名前のファイルだけ)。(パス, MIME)"""
    from . import plate_images as pi
    if not pi.safe_name(name):
        raise Refused("画像の名前が正しくありません", status=400, code="bad_value")
    e = resolve(folder, lot, test_mode)
    path = plate_path(e, plate, name)
    if not os.path.isfile(path):
        raise Refused("画像がありません", status=404, code="not_found")
    return path, pi.mime(name)


def plate_detail(folder: str, lot: str, plate: str, test_mode: bool) -> dict:
    e = resolve(folder, lot, test_mode)
    st = nas_data.plate_state(data_dir(), e, plate)
    return st.__dict__


def lot_label_text(e: nas_data.LotEntry) -> str:
    return e.label


# ---------------------------------------------------------------------------
# DATA / KouseiData(PC ごとに残す)
# ---------------------------------------------------------------------------

META_DATA = "data_sheet"
META_KOUSEI = "kousei_data"


def _set_meta_json(conn: sqlite3.Connection, key: str, obj: Any) -> None:
    db.set_meta(conn, key, json.dumps(obj, ensure_ascii=False, default=str))


def _get_meta_json(conn: sqlite3.Connection, key: str) -> Optional[dict]:
    v = db.get_meta(conn, key)
    return json.loads(v) if v else None


def _store_data_sheet(cells: Optional[dict], source: str, label: str) -> None:
    obj = {"cells": cells or {}, "source": source, "label": label, "at": db.now_text()}
    db.write(lambda conn: _set_meta_json(conn, META_DATA, obj))


def data_sheet_info() -> dict:
    with db.reading() as conn:
        d = _get_meta_json(conn, META_DATA)
        k = _get_meta_json(conn, META_KOUSEI)
    return {"data": d, "kousei": k}


def progress(folder: str, lot: str, plate: str, test_mode: bool) -> dict:
    """工程バー用: 選んだロット・板で、この PC で済んだ作業(読むだけ)。

    歪・板厚 = 最後に記録した寸法データ(DATA)がこの板のもの、GOT = 変更履歴にこの板の行がある。
    """
    e = resolve(folder, lot, test_mode)
    target = f"{e.label} {plate}"
    with db.reading() as conn:
        d = _get_meta_json(conn, META_DATA)
        g = conn.execute("SELECT created_at FROM got_history WHERE lot_text=? AND plate=? ORDER BY id DESC LIMIT 1",
                         (e.label, plate)).fetchone()
    hz = d if d and d.get("label") == target else None
    from . import report_service
    rdoc, _ver = report_service.current()
    rl = (rdoc or {}).get("lot") or {}
    rep = rdoc if rl.get("folder") == e.folder and rl.get("lot") == e.lot else None
    return {
        "label": e.label,
        "analysis": {"done": hz is not None, "text": f"{hz['source']} {hz['at'][11:16]}" if hz else ""},
        "got": {"done": g is not None, "text": f"反映済 {g[0][5:16].replace('-', '/')}" if g else ""},
        "hiki": _hiki_progress(),
        "report": {"done": rep is not None,
                   "text": f"出力済 {str(rep.get('created_at', ''))[11:16]}" if rep else ""},
    }


def _hiki_progress() -> dict:
    """工程⑤: いまの帳票で表題・積合せ票を出したか(まだなら仕掛データの取り込み状況)。"""
    import json
    with db.reading() as conn:
        row = conn.execute("SELECT updated_at FROM lot_documents WHERE kind='hiki_list' AND lot_key='current'").fetchone()
        hy = conn.execute("SELECT doc FROM lot_documents WHERE kind='hyoudai' AND lot_key='current'").fetchone()
        rep = conn.execute("SELECT doc FROM lot_documents WHERE kind='report' AND lot_key='current'").fetchone()
    last = (json.loads(hy[0]).get("last") or {}) if hy else {}
    created = str(json.loads(rep[0]).get("created_at", "")).replace("T", " ") if rep else ""
    if last.get("op") in ("paste", "simple") and created and str(last.get("at", "")) >= created:
        return {"done": True, "text": f"{last.get('label', '')} {str(last.get('at', ''))[11:16]}"}
    if row is None:
        return {"done": False, "text": "仕掛データ未取込"}
    when = str(row[0])
    return {"done": False, "text": f"引当一覧 {when[5:16].replace('-', '/')}"}


def _read_jyouban(e: nas_data.LotEntry, plate: str) -> jyouban.Jyouban:
    path = plate_path(e, plate, "JYOUBAN.csv")
    if not os.path.isfile(path):
        raise Refused("対象パスなし")
    return jyouban.parse(nas_data.read_text(path))


def jyouban_text(folder: str, lot: str, plate: str, test_mode: bool) -> str:
    e = resolve(folder, lot, test_mode)
    path = plate_path(e, plate, "JYOUBAN.csv")
    if not os.path.isfile(path):
        raise Refused("対象パスなし")
    return nas_data.read_text(path)


def main_extract(folder: str, lot: str, plate: str, test_mode: bool, remove_anomaly: bool) -> dict:
    """「対象板データ抽出」(メイン処理): JYOUBAN と ITAATSU の両方が必要。"""
    e = resolve(folder, lot, test_mode)
    st = nas_data.plate_state(data_dir(), e, plate)
    if not (st.has_jyouban and st.has_itaatsu):
        raise Refused("対象のデータがありません。")
    j = _read_jyouban(e, plate)
    h = hizumi.analyze(j, remove_anomaly)
    it = itaatsu.analyze(plate_path(e, plate, "ITAATSU.csv"))
    _store_data_sheet(cal.data_cells_from_jyouban(j), "対象板データ抽出", f"{e.label} {plate}")
    return {"kind": "main", "label": f"LOT情報 {e.label} {plate}", "hizumi": h.to_dict(), "itaatsu": it.to_dict()}


def auto_view(folder: str, lot: str, plate: str, test_mode: bool, remove_anomaly: bool) -> dict:
    """画面を開いたときの自動展開(利用者の指示: 押さなくてもデータがあれば出す)。

    JYOUBAN と ITAATSU の両方があれば「対象板データ抽出」と同じ(校正値Save 用の DATA も記録する)。
    片方だけなら表示だけにして DATA は変えない(強制読込は DATA を書き換えるので、押したときだけ)。
    """
    e = resolve(folder, lot, test_mode)
    st = nas_data.plate_state(data_dir(), e, plate)
    label = f"LOT情報 {e.label} {plate}"
    if st.has_jyouban and st.has_itaatsu:
        try:
            return main_extract(folder, lot, plate, test_mode, remove_anomaly)
        except jyouban.JyoubanError:
            # 歪(HIZUMI)の部分が無い JYOUBAN.csv。板厚だけ出して、画面で1回だけ知らせる
            it = itaatsu.analyze(plate_path(e, plate, "ITAATSU.csv"))
            return {"kind": "itaatsu", "view_only": True, "label": label, "hizumi": None, "itaatsu": it.to_dict(),
                    "notice": "歪のデータがありません"}
    if st.has_jyouban:
        try:
            h = hizumi.analyze(_read_jyouban(e, plate), remove_anomaly)
        except jyouban.JyoubanError:
            return {"kind": None, "label": label, "hizumi": None, "itaatsu": None, "notice": "歪のデータがありません"}
        return {"kind": "hizumi", "view_only": True, "label": label, "hizumi": h.to_dict(), "itaatsu": None}
    if st.has_itaatsu:
        it = itaatsu.analyze(plate_path(e, plate, "ITAATSU.csv"))
        return {"kind": "itaatsu", "view_only": True, "label": label, "hizumi": None, "itaatsu": it.to_dict()}
    return {"kind": None, "label": label, "hizumi": None, "itaatsu": None}


def hizumi_only(folder: str, lot: str, plate: str, test_mode: bool, remove_anomaly: bool) -> dict:
    """「寸法歪データ強制読込」: JYOUBAN だけ(ITAATSU シートは消える)。"""
    e = resolve(folder, lot, test_mode)
    st = nas_data.plate_state(data_dir(), e, plate)
    if not st.has_jyouban:
        raise Refused("対象のデータがありません。")
    j = _read_jyouban(e, plate)
    h = hizumi.analyze(j, remove_anomaly)
    _store_data_sheet(cal.data_cells_from_jyouban(j), "寸法歪データ強制読込", f"{e.label} {plate}")
    return {"kind": "hizumi", "label": f"LOT情報 {e.label} {plate}", "hizumi": h.to_dict(), "itaatsu": None}


def itaatsu_only(folder: str, lot: str, plate: str, test_mode: bool) -> dict:
    """「板厚データ強制読込」: ITAATSU だけ(DATA シートは空になる)。"""
    e = resolve(folder, lot, test_mode)
    st = nas_data.plate_state(data_dir(), e, plate)
    if not st.has_itaatsu:
        raise Refused("対象のデータがありません。")
    it = itaatsu.analyze(plate_path(e, plate, "ITAATSU.csv"))
    _store_data_sheet({}, "板厚データ強制読込", f"{e.label} {plate}")
    return {"kind": "itaatsu", "label": f"LOT情報 {e.label} {plate}", "hizumi": None, "itaatsu": it.to_dict()}


def analysis_for_print(folder: str, lot: str, plate: str, test_mode: bool, remove_anomaly: bool) -> dict:
    """印刷・Excel 用(DATA は書き換えない)。"""
    e = resolve(folder, lot, test_mode)
    st = nas_data.plate_state(data_dir(), e, plate)
    out: dict[str, Any] = {"label": f"LOT情報 {e.label} {plate}", "hizumi": None, "itaatsu": None,
                           "lot_label": e.label, "plate": plate}
    if st.has_jyouban:
        out["hizumi_obj"] = hizumi.analyze(_read_jyouban(e, plate), remove_anomaly)
    if st.has_itaatsu:
        out["itaatsu_obj"] = itaatsu.analyze(plate_path(e, plate, "ITAATSU.csv"))
    return out


def itaatsu_for(folder: str, lot: str, plate: str, test_mode: bool) -> itaatsu.ItaatsuResult:
    e = resolve(folder, lot, test_mode)
    path = plate_path(e, plate, "ITAATSU.csv")
    if not os.path.isfile(path):
        raise Refused("板厚のデータがありません")
    return itaatsu.analyze(path)


# ---------------------------------------------------------------------------
# GOT 補正値
# ---------------------------------------------------------------------------


@dataclass
class GotContext:
    entry: nas_data.LotEntry
    plate: str
    info: dict
    laser: dict


def got_context(folder: str, lot: str, plate: str, test_mode: bool) -> GotContext:
    e = resolve(folder, lot, test_mode)
    path = plate_path(e, plate, "ITAATSU.csv")
    if not os.path.isfile(path):
        raise Refused("板厚のデータがありません")
    it = itaatsu.analyze(path)
    detail = lot_detail(folder, lot, test_mode)
    if not detail["info"]:
        raise Refused("LOTINFO.csv がありません(板幅が分からないためGOT区分を決められません)")
    return GotContext(e, plate, detail["info"], itaatsu.laser_edges(it))


def got_panel(ctx: GotContext, cls: Optional[str]) -> dict:
    with db.reading() as conn:
        vals = got_correction.current_values(conn)
    try:
        auto = got_correction.size_class(ctx.info["width"])
    except got_correction.GotError as e:
        raise Refused(str(e))
    use = cls if cls in got_correction.CLASSES else auto
    p = got_correction.build_panel(vals, use, ctx.info["width"], ctx.laser)
    return {"panel": p.to_dict(), "auto_class": auto, "values": vals,
            "signature": got_correction.values_signature(vals)}


# ---------------------------------------------------------------------------
# 校正
# ---------------------------------------------------------------------------


def latest_kousei_folder(base: str, today: dt.date) -> str:
    """`FolderDateCreate`: 更新日時が最も新しいサブフォルダ。名前の先頭8桁が当日でなければ中止。"""
    if not os.path.isdir(base):
        raise Refused("操作盤で校正を行い、データ出力後にLoadしてください。")
    best, best_t = "", -1.0
    for name in os.listdir(base):
        p = os.path.join(base, name)
        if os.path.isdir(p):
            t = os.path.getmtime(p)
            if t > best_t:
                best, best_t = name, t
    if best[:8] != today.strftime("%Y%m%d"):
        raise Refused("操作盤で校正を行い、データ出力後にLoadしてください。")
    return best


def latest_file(folder: str) -> str:
    """`GetLatestModifiedFilePath`: 更新日時が最も新しいファイル。"""
    best, best_t = "", -1.0
    for name in os.listdir(folder):
        p = os.path.join(folder, name)
        if os.path.isfile(p):
            t = os.path.getmtime(p)
            if t > best_t:
                best, best_t = p, t
    return best


def _file_in_use(path: str) -> bool:
    """`IsBookOpened`: 追記で開けなければ使用中(中身は変えない)。"""
    try:
        with open(path, "ab"):
            pass
        return False
    except OSError:
        return True


def read_kousei_cells(path: str, folder_name: str) -> dict[str, Any]:
    """校正ファイルのシート「<フォルダ名>_KOUSEI」から B3, C3, B4, C4。CSV ならその表。"""
    from . import xlsx_io
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xlsm"):
        names = xlsx_io.sheet_names(path)
        want = f"{folder_name}_KOUSEI"
        if want not in names:
            raise Refused(f"校正ファイルにシート「{want}」がありません: {path}")
        vals = xlsx_io.read_sheet(path, want)
        return {ref: vals.get(xlsx_io.split_ref(ref)) for ref in cal.KOUSEI_REFS}
    rows = nas_data.csv_rows_as_cells(path)
    def cell(r: int, c: int) -> Any:
        if r - 1 < len(rows) and c - 1 < len(rows[r - 1]):
            return rows[r - 1][c - 1]
        return None
    return {ref: cell(*xlsx_io.split_ref(ref)) for ref in cal.KOUSEI_REFS}


def calib_load(folder: str, lot: str, plate: str, test_mode: bool, today: dt.date) -> dict:
    """「校正値Load」(CommandButton33)。テスト材を選び、JYOUBAN がある板で行う。"""
    if not test_mode:
        raise Refused("テスト材測定後にLoadしてください。")
    e = resolve(folder, lot, test_mode)
    st = nas_data.plate_state(data_dir(), e, plate)
    if not st.has_jyouban:
        raise Refused("テスト材測定後にLoadしてください。")
    j = _read_jyouban(e, plate)
    _store_data_sheet(cal.data_cells_from_jyouban(j), "校正値Load", f"{e.label} {plate}")
    base = need_reach(settings.get("kousei_dir"), "校正データのフォルダ(KOUSEI)")
    kfolder = latest_kousei_folder(base, today)
    kfile = latest_file(os.path.join(base, kfolder))
    if not kfile:
        raise Refused("校正ファイルがありません")
    if _file_in_use(kfile):
        raise Refused("ファイルが開いています")
    cells = read_kousei_cells(kfile, kfolder)
    obj = {"cells": cells, "file": kfile, "folder": kfolder, "at": db.now_text()}
    db.write(lambda conn: _set_meta_json(conn, META_KOUSEI, obj))
    return {"message": "出力OK", "file": kfile}


def calib_state() -> dict:
    with db.reading() as conn:
        s, ver = cal.load_sheet(conn)
    return {"sheet": s.to_doc(), "version": ver, "loaded": data_sheet_info(), "settings": calib_settings_info(s)}


def calib_settings_info(s: "cal.CalibSheet") -> dict:
    """画面の「判定の基準値」に出すもの(セル番地・名前・許容差・欠けているもの)。"""
    return {
        "touch": [{"name": name, "label": lbl, "human": cal.HUMAN_REFS[name], "true12": cal.TRUE12_REFS[name],
                   "tol": cal._TOL[name]} for name, lbl in cal.TOUCH_ITEMS],
        "laser": [{"name": k, "ref": ref} for k, ref in cal.LASER_REFS.items()],
        "laser_tol": [{"name": k, "ref": ref} for k, ref in cal.LASER_TOL_REFS.items()],
        "memo": cal.MEMO_REFS,
        "missing": cal.missing_settings(s),
        # 校正板の寸法の組(日ごとに入れ直したもの)と、各行に効いている組
        "baselines": cal.baselines(s),
        "row_sets": {str(r): i for r, i in cal.row_baselines(s).items()},
        "next_day": min(31, max(1, s.last_row(3) - 7)),     # 次に記録が入る日(入れ直しの既定)
    }


def calib_blank(version: int, day: Any, part: str) -> None:
    """指定した日を記録なし(「-」)にする。タッチセンサーだけ・定盤レーザーだけ・両方。"""
    try:
        d = int(str(day).strip())
    except ValueError:
        raise Refused("日を選んでください", 400, "bad_day") from None

    def _do(conn: sqlite3.Connection) -> None:
        s, cur = cal.load_sheet(conn)
        if cur != version:
            raise Refused("ほかの画面で校正記録が変わりました。読み直してからやり直してください。", 409, "conflict")
        try:
            cal.mark_blank(s, d, part)
        except ValueError as e:
            raise Refused(str(e), 400, "bad_value") from None
        cal.store_sheet(conn, s, cur)
    db.write(_do)


def calib_set_baselines(version: int, items: list[dict]) -> None:
    """校正板の寸法の組を入れる(何日から使うか・人測定平均値・1*2真値・メモ)。"""
    from . import vba_compat as vc
    clean = []
    for b in items:
        try:
            day = int(str(b.get("from", "")).strip())
        except ValueError:
            raise Refused("使い始める日を 1〜31 の数で入れてください", 400, "bad_day") from None
        item: dict[str, Any] = {"from": day, "memo": str(b.get("memo") or "").strip(), "human": {}, "true12": {}}
        for key in ("human", "true12"):
            for n in cal.NAMES:
                text = str((b.get(key) or {}).get(n) if (b.get(key) or {}).get(n) is not None else "").strip()
                if text and not vc.is_numeric(text):
                    raise Refused(f"数値を入れてください: {text}", 400, "not_number")
                item[key][n] = vc.to_double(text) if text else None
        clean.append(item)

    def _do(conn: sqlite3.Connection) -> None:
        s, cur = cal.load_sheet(conn)
        if cur != version:
            raise Refused("ほかの画面で校正記録が変わりました。読み直してからやり直してください。", 409, "conflict")
        try:
            cal.set_baselines(s, clean)
        except ValueError as e:
            raise Refused(str(e), 400, "bad_baselines") from None
        cal.store_sheet(conn, s, cur)
    db.write(_do)


def calib_set_settings(version: int, values: dict[str, Any]) -> None:
    """判定の基準値を入れる(数値の欄は数値だけ。空にもできる。測定日のメモは文字)。"""
    from . import vba_compat as vc
    allowed = set(cal.SETTING_REFS) | set(cal.MEMO_REFS.values())
    clean: dict[str, Any] = {}
    for ref, v in values.items():
        if ref not in allowed:
            raise Refused(f"{ref} は基準値の欄ではありません", 400, "bad_ref")
        text = "" if v is None else str(v).strip()
        if ref in cal.MEMO_REFS.values():
            clean[ref] = text or None
        elif text == "":
            clean[ref] = None
        elif vc.is_numeric(text):
            clean[ref] = vc.to_double(text)
        else:
            raise Refused(f"数値を入れてください: {text}", 400, "not_number")

    def _do(conn: sqlite3.Connection) -> None:
        s, cur = cal.load_sheet(conn)
        if cur != version:
            raise Refused("ほかの画面で校正記録が変わりました。読み直してからやり直してください。", 409, "conflict")
        touch = {ref: v for ref, v in clean.items()
                 if ref in cal.HUMAN_REFS.values() or ref in cal.TRUE12_REFS.values() or ref == cal.MEMO_REFS["touch"]}
        for ref, v in clean.items():
            if ref in touch:
                continue
            if v is None:
                s.values.pop(ref, None)
            else:
                s.values[ref] = v
        if touch:
            # 校正板の寸法は「いちばん新しい組」を書き換える(組と Z 列がずれないように)
            sets = cal.baselines(s)
            latest = sets[-1]
            for n in cal.NAMES:
                if cal.HUMAN_REFS[n] in touch:
                    latest["human"][n] = touch[cal.HUMAN_REFS[n]]
                if cal.TRUE12_REFS[n] in touch:
                    latest["true12"][n] = touch[cal.TRUE12_REFS[n]]
            if cal.MEMO_REFS["touch"] in touch:
                latest["memo"] = touch[cal.MEMO_REFS["touch"]] or ""
            cal.set_baselines(s, sets)
        cal.store_sheet(conn, s, cur)
    db.write(_do)


def calib_save(version: int, today: dt.date) -> dict:
    """「校正値Save」(CommandButton29): 転記 → 判定 → 1*2 判定 → 履歴保存。"""
    info = data_sheet_info()
    data = info["data"] or {}
    kousei = info["kousei"]
    results: dict[str, Any] = {"row": None, "files": []}

    def _do(conn: sqlite3.Connection) -> cal.CalibSheet:
        s, cur = cal.load_sheet(conn)
        if cur != version:
            raise Refused("ほかの画面で校正記録が変わりました。読み直してからやり直してください。", 409, "conflict")
        if kousei is not None and data.get("cells") is not None:
            results["row"] = cal.transfer(s, cal.LoadedData(data["cells"], kousei["cells"]))
        try:
            cal.judge(s)
        except cal.CalibSettingMissing as e:
            raise Refused(str(e)) from None
        cal.judge_1x2(s)
        cal.store_sheet(conn, s, cur)
        cal.archive(conn, s, today)
        return s

    s = db.write(_do)
    results["files"] = cal.save_files(s, settings.get("calib_output_dirs"), today)
    if kousei is None:
        results["note"] = "校正値Loadが済んでいないため、転記はせず判定と保存だけ行いました。"
    return results


def calib_judge(version: int) -> None:
    def _do(conn: sqlite3.Connection) -> None:
        s, cur = cal.load_sheet(conn)
        if cur != version:
            raise Refused("ほかの画面で校正記録が変わりました。読み直してからやり直してください。", 409, "conflict")
        try:
            cal.judge(s)
        except cal.CalibSettingMissing as e:
            raise Refused(str(e)) from None
        cal.judge_1x2(s)
        cal.store_sheet(conn, s, cur)
    db.write(_do)


def calib_clear(version: int) -> None:
    def _do(conn: sqlite3.Connection) -> None:
        s, cur = cal.load_sheet(conn)
        if cur != version:
            raise Refused("ほかの画面で校正記録が変わりました。読み直してからやり直してください。", 409, "conflict")
        cal.clear(s)
        cal.store_sheet(conn, s, cur)
    db.write(_do)


def calib_edit(version: int, cells: dict[str, Any]) -> None:
    from . import xlsx_io

    def _do(conn: sqlite3.Connection) -> None:
        s, cur = cal.load_sheet(conn)
        if cur != version:
            raise Refused("ほかの画面で校正記録が変わりました。読み直してからやり直してください。", 409, "conflict")
        for ref, v in cells.items():
            r, c = xlsx_io.split_ref(ref)
            s.set(r, c, v)
        cal.store_sheet(conn, s, cur)
    db.write(_do)


# ---------------------------------------------------------------------------
# 定盤ゼロ点
# ---------------------------------------------------------------------------


def zero_point_files() -> list[str]:
    return list(settings.get("hizumi_hosei_files"))


def zero_point_analyze(name: str, threshold: Any) -> dict:
    if name not in zero_point_files():
        raise Refused("ファイルを選んでください", 400, "bad_value")
    path = os.path.join(need_reach(settings.get("hizumi_hosei_dir"), "定盤ゼロ点のフォルダ"), name)
    if not os.path.isfile(path):
        raise Refused(f"ファイルが見つかりません: {path}")
    try:
        return zero_point.analyze(path, name, threshold).to_dict()
    except ValueError as e:
        raise Refused(str(e), 400, "bad_value")


# ---------------------------------------------------------------------------
# 旧ブックの取り込み
# ---------------------------------------------------------------------------


def import_workbook(path: str) -> dict:
    """旧ブック(.xlsm/.xlsx)から GOT設定値・変更履歴・校正記録を取り込む。"""
    from . import xlsx_io
    if not os.path.isfile(path):
        raise Refused(f"ファイルが見つかりません: {path}")
    names = xlsx_io.sheet_names(path)
    out: dict[str, Any] = {}
    got_vals = xlsx_io.read_sheet(path, "板厚補正値") if "板厚補正値" in names else {}
    hist = xlsx_io.read_sheet(path, "変更履歴") if "変更履歴" in names else {}
    calib = xlsx_io.read_sheet(path, "校正記録") if "校正記録" in names else None

    def _do(conn: sqlite3.Connection) -> None:
        if got_vals or hist:
            out.update(got_correction.import_from_workbook(conn, got_vals, hist))
        if calib is not None:
            s = cal.import_sheet(calib)
            _s, cur = cal.load_sheet(conn)
            cal.store_sheet(conn, s, cur)
            out["calibration"] = True
    db.write(_do)
    return out
