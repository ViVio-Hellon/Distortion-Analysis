"""ロット・板・写真・工程バー(どの画面も使う共通の入口)と、業務上の断り(Refused)。

VBA の隠しシートのうち、後の操作が読むもの:
- DATA       … 最後に読み込んだ JYOUBAN(校正値Load が寸法を写す)
- KouseiData … 最後に読み込んだ校正値(校正値Load がレーザー値を写す)
これらはブックに保存されて残っていたので、ここでも PC ごとに DB(app_meta)へ残す(META_DATA / META_KOUSEI)。
"""
from __future__ import annotations

import json
import os
import sqlite3
from typing import Any, Optional

from . import db, jyouban, nas_data, settings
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
