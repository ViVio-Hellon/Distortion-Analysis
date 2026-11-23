"""校正記録の業務処理(校正値Load・判定Only・校正値Save・記録なし・基準値・設定)と、旧ブックの取り込み。"""
from __future__ import annotations

import datetime as dt
import os
import sqlite3
from typing import Any, Optional

from . import calibration as cal
from . import db, got_correction, nas_data, settings
from .lot_service import (Refused, need_reach, data_dir, resolve, META_KOUSEI, _set_meta_json, _store_data_sheet, data_sheet_info, _read_jyouban)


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
    data_cells = cal.data_cells_from_jyouban(j)
    out: dict[str, Any] = {"message": "出力OK", "file": kfile, "row": None}

    def _do(conn: sqlite3.Connection) -> None:
        s, cur = cal.load_sheet(conn)
        out["row"] = cal.transfer(s, cal.LoadedData(data_cells, cells))   # 数値を日付の行にセット
        obj["row"] = out["row"]          # どの行へ入れたか(入れ直しの既定の日を決めるのに使う)
        _set_meta_json(conn, META_KOUSEI, obj)
        if out["row"] is not None:
            cal.store_sheet(conn, s, cur)
    db.write(_do)
    return out


def calib_state() -> dict:
    with db.reading() as conn:
        s, ver = cal.load_sheet(conn)
    loaded = data_sheet_info()
    return {"sheet": s.to_doc(), "version": ver, "loaded": loaded,
            "settings": calib_settings_info(s, loaded.get("kousei"), dt.date.today())}


def rebase_day(s: "cal.CalibSheet", kousei: Optional[dict], today: dt.date) -> int:
    """「＋ 入れ直す」の既定の日(新しい校正板の寸法を何日の行から使うか)。

    今日 校正値Load した行が、まだ最後の行のまま残っていれば、その日(これから判定する行)。
    手順が「校正値Load → 入れ直す → 判定Only」なので、翌日にすると今日の行に新しい値が効かない。
    今日まだ Load していなければ、次に記録が入る日(前の日の行は前の寸法のまま)。
    """
    last = s.last_row(3)
    k = kousei or {}
    loaded_today = str(k.get("at", ""))[:10] == today.isoformat()
    if loaded_today and k.get("row") == last and last >= cal.FIRST_ROW:
        day = last - 8
    else:
        day = last - 7
    return min(31, max(1, day))


def calib_settings_info(s: "cal.CalibSheet", kousei: Optional[dict] = None,
                        today: Optional[dt.date] = None) -> dict:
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
        "next_day": rebase_day(s, kousei, today or dt.date.today()),     # 入れ直しの既定の日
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
    """「校正値Save」: 保存だけ(数値のセットは校正値Load、判定は判定Only)。"""
    results: dict[str, Any] = {"row": None, "files": []}

    def _do(conn: sqlite3.Connection) -> cal.CalibSheet:
        s, cur = cal.load_sheet(conn)
        if cur != version:
            raise Refused("ほかの画面で校正記録が変わりました。読み直してからやり直してください。", 409, "conflict")
        cal.store_sheet(conn, s, cur)
        cal.archive(conn, s, today)
        return s

    s = db.write(_do)
    results["files"] = cal.save_files(s, settings.get("calib_output_dirs"), today)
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
