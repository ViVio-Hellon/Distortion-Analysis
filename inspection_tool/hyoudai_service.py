"""表題・積合せ票の保存と、ボタン → VBA の手続きの呼び分け。

VBA ではブックのシート(公差外・表題・積合せ票・表題_2)が残り続ける。ここでも PC ごとに1組を
`lot_documents`(kind=hyoudai, lot_key=current)に持つ:

    kougai   公差外の作業域(CV1:DY3 あたり。ロット検索・オーダー毎VC が書く。消さない列の残りもそのまま)
    sheets   表題 / 積合せ票 / 表題_2
    items    UserForm3.LB1(直近Lot抜き取りの候補)と selected(選んだ行)

ボタン:
    paste     UserForm3「貼付け出力」      シートコピー → ロット検索 → オーダー毎VC → 表題書き写し → 積合せ票発行
    simple    UserForm3「簡易貼付け出力」  ロット検索 → オーダー毎VC → 積合せ票発行 → 表題1枚で出力
    tp        UserForm1「シートコピー」     表題を作り直して「済」・TP提出の文字を入れる
    candidates  直近Lot抜き取り(フォームを開いたとき)/ select・clear_select  LB1 の選択

VBA が実行時エラーで止まる所では、そこまでの書き換えを残して止める(帳票と同じ)。
"""
from __future__ import annotations

import json
import sqlite3
from typing import Any, Callable, Optional

from . import db, settings
from . import hyoudai as hd
from . import report_service, shikake_service
from .sheet_model import Sheet, VbaRuntimeError

KIND = "hyoudai"
KEY = "current"
SHEETS = (hd.TITLE, hd.SLIP, hd.TITLE2)


class HyoudaiError(Exception):
    def __init__(self, message: str, status: int = 422, code: str = "refused") -> None:
        super().__init__(message)
        self.status, self.code = status, code


def new_doc() -> dict[str, Any]:
    return {"kougai": Sheet("公差外").to_doc(), "sheets": {}, "items": [], "selected": []}


def load(conn: sqlite3.Connection) -> tuple[dict[str, Any], int]:
    row = conn.execute("SELECT doc, version FROM lot_documents WHERE kind=? AND lot_key=?", (KIND, KEY)).fetchone()
    if row is None:
        return new_doc(), 0
    return json.loads(row["doc"]), int(row["version"])


def store(conn: sqlite3.Connection, doc: dict[str, Any], version: int) -> int:
    row = conn.execute("SELECT version FROM lot_documents WHERE kind=? AND lot_key=?", (KIND, KEY)).fetchone()
    cur = int(row["version"]) if row else 0
    if cur != version:
        raise HyoudaiError("ほかの画面で表題・積合せ票が変わりました。読み直してからやり直してください。", 409, "conflict")
    text = json.dumps(doc, ensure_ascii=False)
    if row:
        conn.execute("UPDATE lot_documents SET doc=?, version=?, updated_at=? WHERE kind=? AND lot_key=?",
                     (text, cur + 1, db.now_text(), KIND, KEY))
    else:
        conn.execute("INSERT INTO lot_documents(kind, lot_key, doc, version, updated_at) VALUES(?,?,?,?,?)",
                     (KIND, KEY, text, 1, db.now_text()))
    return cur + 1


def current() -> tuple[dict[str, Any], int]:
    with db.reading() as conn:
        return load(conn)


def _list_sheet(kind: str) -> Optional[hd.ListSheet]:
    doc = shikake_service.load_list(kind)
    if doc is None:
        return None
    return hd.ListSheet(shikake_service.NAMES[kind], doc.get("headers") or [], doc.get("rows") or [])


class Ctx:
    """手続きが読み書きするもの(帳票・フォームは読むだけ)。"""

    def __init__(self, doc: dict[str, Any]) -> None:
        self.doc = doc
        self.kg = Sheet.from_doc(doc["kougai"])
        self.sheets = {k: Sheet.from_doc(v) for k, v in doc.get("sheets", {}).items()}
        self._report: Optional[dict[str, Any]] = None

    def report(self) -> dict[str, Any]:
        if self._report is None:
            rep, _v = report_service.current()
            if rep is None:
                raise HyoudaiError("帳票を出力して下さい(表題・積合せ票は帳票の判定とロットから作ります)")
            self._report = rep
        return self._report

    def cho(self) -> Sheet:
        return Sheet.from_doc(self.report()["sheet"])

    def form(self) -> dict[str, Any]:
        f = self.report().get("form") or {}
        return {"M": list(f.get("M") or ["0"] * 6), "giji": bool(f.get("giji"))}

    def save_into(self) -> None:
        self.doc["kougai"] = self.kg.to_doc()
        self.doc["sheets"] = {k: v.to_doc() for k, v in self.sheets.items()}


def _op_paste(cx: Ctx, p: dict) -> None:
    cho, form = cx.cho(), cx.form()
    cx.sheets[hd.TITLE] = title = hd.sheet_copy()
    hiki, order = _list_sheet("hiki"), _list_sheet("order")
    hd.lot_search(cho, hiki, cx.kg)
    hd.order_vc(hiki, order, cx.kg)
    hd.write_title(cx.kg, title, cho, form)
    cx.sheets[hd.SLIP] = hd.stack_slip(cx.kg, cho)


def _op_simple(cx: Ctx, p: dict) -> None:
    cho = cx.cho()
    hiki, order = _list_sheet("hiki"), _list_sheet("order")
    hd.lot_search(cho, hiki, cx.kg)
    hd.order_vc(hiki, order, cx.kg)
    cx.sheets[hd.SLIP] = slip = hd.stack_slip(cx.kg, cho)
    cx.sheets[hd.TITLE2] = hd.title_one(cx.kg, slip, cx.doc.get("items") or [], cx.doc.get("selected") or [])


def _op_tp(cx: Ctx, p: dict) -> None:
    cx.sheets[hd.TITLE] = hd.tp_title()


def _op_candidates(cx: Ctx, p: dict) -> None:
    items = hd.recent_lots(settings.get("nas_data_dir"), cx.cho())
    if items is None:
        cx.doc.setdefault("notes", []).append("同じ板厚の直近ロットがありません(候補は前のままです)")
        return
    cx.doc["items"] = items
    cx.doc["selected"] = []          # 一覧を入れ直すと選択は外れる


def _op_select(cx: Ctx, p: dict) -> None:
    n = len(cx.doc.get("items") or [])
    sel = p.get("selected")
    if not isinstance(sel, list) or not all(isinstance(i, int) and 0 <= i < n for i in sel):
        raise HyoudaiError("選んだ行の指定が正しくありません")
    cx.doc["selected"] = sorted(set(sel))


def _op_clear_select(cx: Ctx, p: dict) -> None:
    cx.doc["selected"] = []


OPS: dict[str, tuple[str, Callable[[Ctx, dict], None]]] = {
    "paste": ("貼付け出力", _op_paste),
    "simple": ("簡易貼付け出力", _op_simple),
    "tp": ("シートコピー(TP提出)", _op_tp),
    "candidates": ("直近Lot抜き取り", _op_candidates),
    "select": ("候補の選択", _op_select),
    "clear_select": ("選択の解除", _op_clear_select),
}


def run(op: str, version: int, params: Optional[dict[str, Any]] = None) -> dict[str, Any]:
    if op not in OPS:
        raise HyoudaiError("できない操作です")
    label, fn = OPS[op]
    doc, cur = current()
    if cur != version:
        raise HyoudaiError("ほかの画面で表題・積合せ票が変わりました。読み直してからやり直してください。", 409, "conflict")
    doc.pop("notes", None)
    cx = Ctx(doc)
    runtime: Optional[VbaRuntimeError] = None
    try:
        fn(cx, params or {})
    except VbaRuntimeError as e:
        runtime = e
    except ValueError as e:
        runtime = VbaRuntimeError(13, f"型が一致しません({e})")
    cx.save_into()
    if op in ("paste", "simple", "tp") and runtime is None:
        doc["last"] = {"op": op, "label": label, "at": db.now_text(),
                       "lot": ((cx._report or {}).get("lot") or {}).get("label", "")}
    new_version = db.write(lambda conn: store(conn, doc, version))
    out: dict[str, Any] = {"version": new_version, "done": label, "notes": doc.get("notes", [])}
    if runtime is not None:
        out["runtime_error"] = (f"{runtime}。VBA と同じく、ここで処理が止まりました"
                                "(ここまでの書き換えは残っています)。")
    return out


def view() -> dict[str, Any]:
    doc, version = current()
    rep, _v = report_service.current()
    f = (rep or {}).get("form") or {}
    hiki, order = shikake_service.load_list("hiki"), shikake_service.load_list("order")
    kg = Sheet.from_doc(doc["kougai"])
    return {
        "version": version,
        "report": None if rep is None else {"lot": (rep.get("lot") or {}).get("label", ""),
                                             "lot_tmp": f.get("lot_tmp", ""), "temp_atu": f.get("temp_atu", ""),
                                             "M": f.get("M") or ["0"] * 6, "H": f.get("H") or ["0"] * 6,
                                             "giji": bool(f.get("giji"))},
        "lists": {"hiki": hiki is not None, "order": order is not None},
        "sheets": [k for k in SHEETS if k in doc.get("sheets", {})],
        "items": doc.get("items") or [], "selected": doc.get("selected") or [],
        "last": doc.get("last"),
        "work": {"high_lot": kg.get(1, 100), "mid_lot": kg.get(1, 101)},
    }


def sheet(name: str) -> Sheet:
    if name not in SHEETS:
        raise HyoudaiError("ないシートです", 404, "not_found")
    doc, _v = current()
    d = doc.get("sheets", {}).get(name)
    if d is None:
        raise HyoudaiError(f"「{name}」はまだ作っていません")
    return Sheet.from_doc(d)
