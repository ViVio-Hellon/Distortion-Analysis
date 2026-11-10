"""歪・板厚(対象板データ抽出・強制読込・印刷)・GOT 補正値・定盤ゼロ点の業務処理。"""
from __future__ import annotations

import os
from dataclasses import dataclass
from typing import Any, Optional

from . import calibration as cal
from . import db, got_correction, hizumi, itaatsu, jyouban, nas_data, settings, zero_point
from .lot_service import (Refused, need_reach, data_dir, resolve, lot_detail, plate_path, _store_data_sheet, _read_jyouban)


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
