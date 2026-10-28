"""帳票(AIM実績)の保存と、画面のボタン → VBA の手続きの呼び分け。

帳票は VBA ではブックの「帳票」シート1枚(帳票出力のたびに作り直す)。ここでも PC ごとに1枚を
`lot_documents`(kind=report, lot_key=current)に持つ。中身はシート(値・書式)と梱包フォームの状態。

手続きは「保存されている帳票の写し」に対して最初からやり直す。確認・入力が要る所で止まったら
質問を返し、答えがそろったら1回で保存する(途中までの書き換えは保存しない)。
ただし VBA が実行時エラーで止まる所では、VBA と同じくそこまでの書き換えを残して止める。
"""
from __future__ import annotations

import datetime as dt
import json
import os
import sqlite3
from typing import Any, Callable, Optional

from . import db, nas_data, settings
from . import report_ops as ro
from .sheet_model import Asker, NeedAnswer, Sheet, VbaRuntimeError

KIND = "report"
KEY = "current"


class ReportError(Exception):
    def __init__(self, message: str, status: int = 422, code: str = "refused") -> None:
        super().__init__(message)
        self.status, self.code = status, code


# ---------------------------------------------------------------------------
# 保存
# ---------------------------------------------------------------------------


def load(conn: sqlite3.Connection) -> tuple[Optional[dict[str, Any]], int]:
    row = conn.execute("SELECT doc, version FROM lot_documents WHERE kind=? AND lot_key=?", (KIND, KEY)).fetchone()
    if row is None:
        return None, 0
    return json.loads(row["doc"]), int(row["version"])


def store(conn: sqlite3.Connection, doc: dict[str, Any], version: int) -> int:
    row = conn.execute("SELECT version FROM lot_documents WHERE kind=? AND lot_key=?", (KIND, KEY)).fetchone()
    cur = int(row["version"]) if row else 0
    if cur != version:
        raise ReportError("ほかの画面で帳票が変わりました。読み直してからやり直してください。", 409, "conflict")
    text = json.dumps(doc, ensure_ascii=False)
    if row:
        conn.execute("UPDATE lot_documents SET doc=?, version=?, updated_at=? WHERE kind=? AND lot_key=?",
                     (text, cur + 1, db.now_text(), KIND, KEY))
    else:
        conn.execute("INSERT INTO lot_documents(kind, lot_key, doc, version, updated_at) VALUES(?,?,?,?,?)",
                     (KIND, KEY, text, 1, db.now_text()))
    return cur + 1


def current() -> tuple[Optional[dict[str, Any]], int]:
    with db.reading() as conn:
        return load(conn)


# ---------------------------------------------------------------------------
# 手続きの呼び分け
# ---------------------------------------------------------------------------


def _options(d: Optional[dict[str, Any]]) -> ro.Options:
    try:
        return ro.Options.from_dict(d, settings.get("high_precision_codes"))
    except ValueError as e:
        raise ReportError(str(e))


def _parse_started(started: Optional[str]) -> dt.datetime:
    if not started:
        return dt.datetime.now().replace(microsecond=0)
    try:
        return dt.datetime.fromisoformat(started)
    except ValueError:
        raise ReportError("開始時刻が正しくありません")


def lot_input(entry: nas_data.LotEntry, data_dir: str) -> tuple[ro.LotInput, list[str]]:
    """帳票出力の入力(ITAINFO.csv / LOTINFO.csv)。ITAINFO が無ければ VBA と同じく何もしない。"""
    folder = os.path.join(data_dir, entry.folder)
    ita_path = os.path.join(folder, "ITAINFO.csv")
    if not os.path.isfile(ita_path):
        raise ReportError("ITAINFO.csv がないため帳票出力できません(VBA でも何もしません)。")
    notes: list[str] = []
    lot_path = os.path.join(folder, "LOTINFO.csv")
    if os.path.isfile(lot_path):
        lot = nas_data.read_lotinfo(lot_path)
        cells = [lot.cell(a) for a in range(1, 26)]
    else:
        cells = [None] * 25
        notes.append("LOTINFO.csv がないため、材質・用途などは空欄です。")
    return ro.LotInput(nas_data.read_itainfo_cells(ita_path), cells, entry.label), notes


def _form(doc: dict[str, Any]) -> dict[str, Any]:
    return doc.setdefault("form", ro.new_form())


def _recount_common(ws: Sheet, doc: dict[str, Any], opts: ro.Options, now: dt.datetime, ask: Asker,
                    clear_start: int, block_last: int) -> None:
    ro.clear_below(ws, clear_start)
    ro.recount(ws, opts, now, ask)
    ro.form_counts(ws, _form(doc), block_last)


def _op_recount(ws: Sheet, doc: dict[str, Any], opts: ro.Options, now: dt.datetime, ask: Asker, p: dict) -> None:
    """UserForm1.CommandButton19「再カウント」"""
    last = ws.end_down(1, 1)
    _recount_common(ws, doc, opts, now, ask, last + 1, last)


def _op_form_dblclick(ws: Sheet, doc: dict[str, Any], opts: ro.Options, now: dt.datetime, ask: Asker,
                      p: dict) -> None:
    """UserForm3 ダブルクリック(再カウントしてフォームの枚数を更新)"""
    last = ws.end_down(1, 1)
    _recount_common(ws, doc, opts, now, ask, ws.end_up(1) + 1, last)


def _op_uf_update(ws: Sheet, doc: dict[str, Any], opts: ro.Options, now: dt.datetime, ask: Asker, p: dict) -> None:
    """UserForm3.CommandButton8「更新」(フォームを閉じて開き直す → 再カウント)"""
    ro.clear_below(ws, ws.end_up(1) + 1)
    try:
        ro.recount(ws, opts, now, ask)
    finally:
        # 閉じたフォームは次に使うときに初期値で開き直す
        doc["form"] = ro.form_initialize(ws)


def _op_pack(ws: Sheet, doc: dict[str, Any], opts: ro.Options, now: dt.datetime, ask: Asker, p: dict) -> None:
    ro.pack_confirm(ws, _form(doc), ask)


def _op_border_reset(ws: Sheet, doc: dict[str, Any], *_a: Any) -> None:
    ro.border_reset(ws)


def _op_tolerance(ws: Sheet, doc: dict[str, Any], *_a: Any) -> None:
    ro.tolerance_fill(ws, _form(doc))


def _op_packing_sort(ws: Sheet, doc: dict[str, Any], opts: ro.Options, now: dt.datetime, ask: Asker, p: dict) -> None:
    ro.packing_sort(ws, ask)


def _op_mid(ws: Sheet, doc: dict[str, Any], opts: ro.Options, now: dt.datetime, ask: Asker, p: dict) -> None:
    ro.mid_precision(ws, _form(doc), ask)


def _op_stack(ws: Sheet, doc: dict[str, Any], *_a: Any) -> None:
    ro.stack_up(ws)


def _op_ng(ws: Sheet, doc: dict[str, Any], opts: ro.Options, now: dt.datetime, ask: Asker, p: dict) -> None:
    ro.ng_check(ws, _form(doc), ask)


def _op_high(ws: Sheet, doc: dict[str, Any], *_a: Any) -> None:
    ro.high_tolerance_check(ws)


def _op_spin(ws: Sheet, doc: dict[str, Any], opts: ro.Options, now: dt.datetime, ask: Asker, p: dict) -> None:
    group = str(p.get("group", ""))
    k = int(p.get("k", 0))
    if group not in ("H", "M") or not 1 <= k <= 5:
        raise ReportError("梱包の指定が正しくありません")
    ro.spin(_form(doc), group, k, bool(p.get("up")))


def _op_form_settings(ws: Sheet, doc: dict[str, Any], opts: ro.Options, now: dt.datetime, ask: Asker,
                      p: dict) -> None:
    """色設定(CheckBox1〜3・TextBox1〜3)と疑似引当(giji)。TextBox は数値でない/0未満/255超えなら 0(TextBox_Change)。"""
    f = _form(doc)
    for k in ("cb1", "cb2", "cb3", "giji"):
        if k in p:
            f[k] = bool(p[k])
    if "rgb" in p:
        vals = []
        for v in list(p["rgb"])[:3]:
            s = str(v).strip()
            from . import vba_compat as vc
            ok = s != "" and vc.is_numeric(s) and 0 <= vc.to_double(s) <= 255
            vals.append(s if ok else "0")
        f["rgb"] = vals


def _op_edit(ws: Sheet, doc: dict[str, Any], opts: ro.Options, now: dt.datetime, ask: Asker, p: dict) -> None:
    """シートを直接書き換える(Excel でセルに入力するのと同じ。文字は数値・日付に変換される)。"""
    from .xlsx_io import split_ref
    cells = p.get("cells") or {}
    if not isinstance(cells, dict) or len(cells) > 200:
        raise ReportError("書き換えの指定が正しくありません")
    for ref, value in cells.items():
        try:
            r, c = split_ref(str(ref))
        except ValueError:
            raise ReportError(f"番地が正しくありません: {ref}")
        if not (1 <= r <= 500 and 1 <= c <= 61):
            raise ReportError(f"書き換えられない番地です: {ref}")
        ws.set(r, c, "" if value is None else str(value))


Handler = Callable[..., None]
OPS: dict[str, tuple[str, Handler]] = {
    "recount": ("再カウント", _op_recount),
    "form_dblclick": ("再カウント(梱包フォーム)", _op_form_dblclick),
    "uf_update": ("更新", _op_uf_update),
    "pack": ("梱包確定", _op_pack),
    "border_reset": ("枠線リセット", _op_border_reset),
    "tolerance": ("公差外塗りつぶし", _op_tolerance),
    "packing_sort": ("梱包並び替え", _op_packing_sort),
    "mid": ("高精度外れ", _op_mid),
    "stack": ("全数を上位判定へ積み上げ", _op_stack),
    "ng": ("NG公差外チェック", _op_ng),
    "high": ("高精度公差チェック", _op_high),
    "spin": ("梱包枚数", _op_spin),
    "form": ("色設定", _op_form_settings),
    "edit": ("セルの書き換え", _op_edit),
}


def _finish(doc: dict[str, Any], ws: Sheet, version: int, ask: Asker, label: str,
            runtime: Optional[VbaRuntimeError]) -> dict[str, Any]:
    doc["sheet"] = ws.to_doc()
    doc["updated_at"] = db.now_text()
    new_version = db.write(lambda conn: store(conn, doc, version))
    out: dict[str, Any] = {"version": new_version, "notices": ask.notices, "done": label}
    if runtime is not None:
        out["runtime_error"] = (f"{runtime}。VBA と同じく、ここで処理が止まりました"
                                "(ここまでの書き換えは残っています)。")
    return out


def build(entry: nas_data.LotEntry, data_dir: str, version: int, answers: list[Any], started: Optional[str],
          options: Optional[dict[str, Any]]) -> dict[str, Any]:
    """帳票出力(UserForm1.CommandButton15)"""
    now = _parse_started(started)
    opts = _options(options)
    li, notes = lot_input(entry, data_dir)
    ask = Asker(answers)
    runtime: Optional[VbaRuntimeError] = None
    try:
        res = ro.build_report(li, opts, now, ask)
        ws, form, show = res.sheet, res.form, res.show_packing
    except NeedAnswer as q:
        return {"prompt": q.to_dict(), "started": now.isoformat()}
    except VbaRuntimeError as e:
        raise ReportError(f"{e}。帳票は作られませんでした。")
    doc = {
        "lot": {"folder": entry.folder, "folder_raw": entry.folder_raw, "lot": entry.lot, "label": entry.label},
        "options": opts.to_dict(), "created_at": now.isoformat(), "form": form, "show_packing": show,
    }
    ask.notices[:0] = notes
    return _finish(doc, ws, version, ask, "帳票出力", runtime)


def run(op: str, version: int, answers: list[Any], started: Optional[str], options: Optional[dict[str, Any]],
        params: Optional[dict[str, Any]] = None) -> dict[str, Any]:
    if op not in OPS:
        raise ReportError("できない操作です")
    label, fn = OPS[op]
    doc, cur = current()
    if doc is None:
        raise ReportError("帳票を出力して下さい")
    if cur != version:
        raise ReportError("ほかの画面で帳票が変わりました。読み直してからやり直してください。", 409, "conflict")
    now = _parse_started(started)
    opts = _options(options)
    ws = Sheet.from_doc(doc["sheet"])
    ask = Asker(answers)
    runtime: Optional[VbaRuntimeError] = None
    try:
        fn(ws, doc, opts, now, ask, params or {})
    except NeedAnswer as q:
        return {"prompt": q.to_dict(), "started": now.isoformat()}
    except VbaRuntimeError as e:
        runtime = e
    except ValueError as e:
        runtime = VbaRuntimeError(13, f"型が一致しません({e})")
    return _finish(doc, ws, version, ask, label, runtime)
