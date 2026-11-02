"""仕掛データの取り込み(引当表作成・オーダー更新)と、取り込んだ一覧の保存・検索。

取り込んだ一覧は PC の DB(lot_documents: kind=hiki_list / order_list)に置く。VBA でブックの
「引当一覧」「オーダー一覧」シートが残っていたのと同じで、次に読めなくても前回の一覧で作業できる。
"""
from __future__ import annotations

import datetime as dt
import json
import os
import time
import sqlite3
from typing import Any, Optional

from . import logging_utils
from . import config, db, settings
from . import shikake as sk
from .sheet_model import VbaRuntimeError

KINDS = {"hiki": "hiki_list", "order": "order_list"}
NAMES = {"hiki": "引当一覧", "order": "オーダー一覧"}
SOURCE_NAMES = {"text": "オフライン(テキスト)", "db": "オンライン(仕掛台帳)",
                "local_db": "オフライン(テキストのフォルダの仕掛台帳 sqlite3)"}


class ShikakeError(Exception):
    def __init__(self, message: str, status: int = 422, code: str = "refused") -> None:
        super().__init__(message)
        self.status, self.code = status, code


def db_config() -> sk.DbConfig:
    s = settings.load()
    return sk.DbConfig(
        dirs=[s["shikake_db_dir"], s["shikake_db_dir2"]],
        files={"引当": s["shikake_db_hiki"], "受注": s["shikake_db_order"], "ロット": s["shikake_db_lot"]},
        table=s["shikake_db_table"] or "仕掛",
        columns=s["shikake_db_columns"] or sk.DEFAULT_DB_COLUMNS,
        cache_dir=os.path.join(config.data_dir(), "cache", "shikake"),
    )


def _find_text(kind: str, today: dt.date) -> tuple[str, Optional[dt.date]]:
    s = settings.load()
    pattern = s["shikake_text_hiki"] if kind == "hiki" else s["shikake_text_order"]
    return sk.find_text_file(s["shikake_text_dir"], pattern, today)


def _text_file(kind: str, today: dt.date) -> str:
    return _find_text(kind, today)[0]


def _from_text(kind: str, today: dt.date) -> sk.Loaded:
    """当日のファイル。無ければフォルダ内でいちばん新しい日付のファイルを読み、そのことを知らせる。"""
    path, day = _find_text(kind, today)
    if not os.path.isfile(path):
        raise FileNotFoundError(path)
    loaded = sk.load_hiki_text(path, today) if kind == "hiki" else sk.load_order_text(path, today)
    if day is not None and day != today:
        loaded.notes.insert(0, f"{day:%Y/%m/%d}付のファイル({os.path.basename(path)})を読みました"
                               f"(当日 {today:%Y/%m/%d} のファイルはありません)。")
    return loaded


def local_db_config() -> sk.DbConfig:
    """オフライン: テキストと同じフォルダに置いた仕掛台帳(sqlite3)。ファイル名・列の決まりはオンラインと同じ。"""
    cfg = db_config()
    cfg.dirs = [settings.load()["shikake_text_dir"]]
    return cfg


def _from_local_db(kind: str, today: dt.date) -> Optional[sk.Loaded]:
    """テキストのフォルダに仕掛台帳(sqlite3)があれば、オンラインと同じ読み方で読む(利用者の指示: テキストより優先)。"""
    cfg = local_db_config()
    if not sk.find_db(cfg, "引当" if kind == "hiki" else "受注"):
        return None
    loaded = sk.load_db(cfg, kind, today)
    loaded.source = "local_db"
    return loaded


def read(kind: str, today: dt.date) -> sk.Loaded:
    """設定の読み方で読む。自動はオンライン → だめならオフライン。

    オフラインは、テキストのフォルダに仕掛台帳(sqlite3)があればそれを優先し、無ければテキスト。
    """
    mode = settings.get("shikake_source")
    errors: list[str] = []
    if mode in ("auto", "online"):
        try:
            return sk.load_db(db_config(), kind)
        except (OSError, sqlite3.Error) as e:
            errors.append(f"オンライン(仕掛台帳)を読めません: {e}")
            if mode == "online":
                raise ShikakeError(errors[-1])
    try:
        local = _from_local_db(kind, today)
    except (OSError, sqlite3.Error) as e:
        local = None
        errors.append(f"テキストのフォルダの仕掛台帳(sqlite3)を読めません: {e}")
    if local is not None:
        if errors:
            local.notes.insert(0, errors[0] + " → テキストのフォルダの仕掛台帳(sqlite3)を読みました")
        return local
    try:
        loaded = _from_text(kind, today)
    except FileNotFoundError as e:
        errors.append(f"オフラインのファイルがありません: {e}")
        raise ShikakeError("\n".join(errors))
    if errors:
        loaded.notes.insert(0, errors[0] + " → テキストを読みました")
    return loaded


def _store(conn: sqlite3.Connection, kind: str, doc: dict[str, Any]) -> None:
    conn.execute("INSERT INTO lot_documents(kind, lot_key, doc, version, updated_at) VALUES(?, 'current', ?, 1, ?) "
                 "ON CONFLICT(kind, lot_key) DO UPDATE SET doc=excluded.doc, version=lot_documents.version+1, "
                 "updated_at=excluded.updated_at", (KINDS[kind], json.dumps(doc, ensure_ascii=False, default=_enc),
                                                    db.now_text()))


def _enc(v: Any) -> Any:
    if isinstance(v, dt.datetime):
        return {"d": v.isoformat()}
    raise TypeError(type(v))


def _dec_rows(rows: list[list[Any]]) -> list[list[Any]]:
    return [[dt.datetime.fromisoformat(x["d"]) if isinstance(x, dict) and "d" in x else x for x in r] for r in rows]


def import_list(kind: str, now: Optional[dt.datetime] = None) -> dict[str, Any]:
    """引当表作成(kind=hiki) / オーダー更新(kind=order)。"""
    if kind not in KINDS:
        raise ShikakeError("できない操作です")
    now = now or dt.datetime.now()
    try:
        loaded = read(kind, now.date())
    except VbaRuntimeError as e:
        # VBA はシートを作り直したあとで止まり、見出しだけの一覧が残る
        doc = {"source": "text", "path": _text_file(kind, now.date()), "file_time": "", "imported_at": now.isoformat(),
               "headers": sk.HIKI_HEADERS if kind == "hiki" else sk.ORDER_HEADERS, "rows": [], "notes": [],
               "error": f"{e}(VBA と同じく、一覧は見出しだけになりました)"}
        db.write(lambda conn: _store(conn, kind, doc))
        raise ShikakeError(f"{NAMES[kind]}を作れませんでした: {doc['error']}")
    doc = {"source": loaded.source, "path": loaded.path, "file_time": loaded.file_time,
           "imported_at": now.isoformat(timespec="seconds"), "headers": loaded.headers, "rows": loaded.rows,
           "notes": loaded.notes, "error": ""}
    t0 = time.monotonic()
    db.write(lambda conn: _store(conn, kind, doc))
    logging_utils.data_saved(f"DB {config.db_path()}({NAMES[kind]})", len(loaded.rows), time.monotonic() - t0, "仕掛データ")
    for note in loaded.notes:
        if "読めません" in note:          # オンラインに届かずテキストなどで続けた(警告: 処理は続ける)
            logging_utils.get_logger("仕掛データ").warning("取り込みの注意(続けました): %s", note)
    return summary(kind, doc)


def load_list(kind: str) -> Optional[dict[str, Any]]:
    with db.reading() as conn:
        row = conn.execute("SELECT doc FROM lot_documents WHERE kind=? AND lot_key='current'", (KINDS[kind],)).fetchone()
    if row is None:
        return None
    doc = json.loads(row["doc"])
    doc["rows"] = _dec_rows(doc["rows"])
    return doc


def summary(kind: str, doc: Optional[dict[str, Any]]) -> dict[str, Any]:
    if doc is None:
        return {"kind": kind, "name": NAMES[kind], "loaded": False}
    return {"kind": kind, "name": NAMES[kind], "loaded": True, "source": doc["source"],
            "source_name": SOURCE_NAMES.get(doc["source"], doc["source"]), "path": doc["path"],
            "file_time": doc["file_time"], "imported_at": doc["imported_at"], "rows": len(doc["rows"]),
            "notes": doc.get("notes", []), "error": doc.get("error", "")}


def status() -> dict[str, Any]:
    s = settings.load()
    today = dt.date.today()
    return {
        "mode": s["shikake_source"],
        "lists": [summary(k, load_list(k)) for k in KINDS],
        "online": {"dirs": [d for d in (s["shikake_db_dir"], s["shikake_db_dir2"]) if d]},
        "offline": {"hiki": _text_file("hiki", today), "order": _text_file("order", today)},
    }


def _cell_text(v: Any) -> str:
    from . import vba_compat as vc
    return vc.general_text(v)


def lot_rows(lots: list[str]) -> dict[str, Any]:
    """指定ロット(帳票の高精度・中精度ロット)の引当と、オーダー番号でつないだ VC。

    VBA のロット検索・オーダー毎VC と同じく、ロットNo・オーダーNo は完全一致でつなぐ。
    """
    hiki = load_list("hiki")
    order = load_list("order")
    out: dict[str, Any] = {"hiki": summary("hiki", hiki), "order": summary("order", order), "rows": []}
    if hiki is None:
        return out
    vc_by_order: dict[str, tuple[Any, Any]] = {}
    if order is not None:
        for r in order["rows"]:
            vc_by_order[_cell_text(r[0])] = (r[8], r[9])       # 後の一致が勝つ
    want = set(lots)
    for r in hiki["rows"]:
        lot = _cell_text(r[2])
        if lot in want:
            order_no = _cell_text(r[1])
            a, b = vc_by_order.get(order_no, (None, None))
            out["rows"].append({
                "lot": lot, "hiki_no": _cell_text(r[0]), "order_no": order_no, "inspection_no": _cell_text(r[3]),
                "adjust_no": _cell_text(r[20]), "customer": _cell_text(r[104]), "delivery": _cell_text(r[105]),
                "ship_to": _cell_text(r[106]), "vc": _cell_text(r[108]),
                "size": _size(r[74], r[75], r[76]), "kind": _cell_text(r[18]), "amount": _cell_text(r[19]),
                "vc_a": _cell_text(a), "vc_b": _cell_text(b),
            })
    return out


def _size(t: Any, w: Any, l: Any) -> str:
    """`Format$(製造板厚,"0.0") & "×" & Format$(製造板幅,"0") & "×" & Format$(製造板丈,"0")`"""
    from . import vba_compat as vc
    from .sheet_model import cstr
    if all(v in (None, "") for v in (t, w, l)):
        return ""   # ロットの寸法が仕掛台帳に無い(表題も空。利用者の指示)
    return vc.format_fixed(cstr(t), 1) + "×" + vc.format_fixed(cstr(w), 0) + "×" + vc.format_fixed(cstr(l), 0)


def page(kind: str, q: str, offset: int, limit: int) -> dict[str, Any]:
    """一覧の表示(文字で絞り込み)。"""
    doc = load_list(kind)
    if doc is None:
        return {"summary": summary(kind, None), "headers": [], "rows": [], "total": 0}
    rows = doc["rows"]
    if q:
        rows = [r for r in rows if any(q in _cell_text(v) for v in r)]
    sel = rows[offset:offset + limit]
    return {"summary": summary(kind, doc), "headers": [h.replace("\r\n", "\n") for h in doc["headers"]],
            "rows": [[_cell_text(v) for v in r] for r in sel], "total": len(rows), "offset": offset}


def probe() -> dict[str, Any]:
    cfg = db_config()
    today = dt.date.today()
    return {"online": sk.probe_db(cfg),
            "offline": [{"kind": k, "path": _text_file(k, today), "ok": os.path.isfile(_text_file(k, today))}
                        for k in KINDS]}
