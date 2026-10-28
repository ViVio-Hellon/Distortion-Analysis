"""GOT 設定値(板厚補正値)の計算・反映・変更履歴。VBA `UserForm2` と `DeleteSameValue`。

用語:
- GOT設定値 7点(板厚補正値シート C3:C9): 北5×10 / 北4×8 / 北1×2 / 中央 / 南1×2 / 南4×8 / 南5×10
- 区分: 板幅(ロット選択時の表示 "0.0")が 1235 以下 → 1×2、1505 以下 → 4×8、それより大 → 5×10
- レーザー: ITAATSU 点7・8・9(X=+1516.5)/1000 = 北ｴｯｼﾞ・ｾﾝﾀｰ・南ｴｯｼﾞ
- 新補正値 = 現補正値 − (レーザー − ﾏｲｸﾛﾒｰﾀ)、誤差 = レーザー − ﾏｲｸﾛﾒｰﾀ
- 誤差が ±0.005 を超えたら赤字・警告(「確認」で読み直したときだけ中央の上限が 0.005001)

VBA は表示用の文字列("0.000")どうしを引き算していた。ここも同じ文字列から計算する。
"""
from __future__ import annotations

import datetime as dt
import sqlite3
from dataclasses import dataclass
from typing import Any, Optional

from . import db
from . import vba_compat as vc

KEYS = ["n5x10", "n4x8", "n1x2", "center", "s1x2", "s4x8", "s5x10"]   # C3..C9
LABELS = {
    "n5x10": "北  5×10", "n4x8": "北  4×8", "n1x2": "北  1×2", "center": "中央",
    "s1x2": "南  1×2", "s4x8": "南  4×8", "s5x10": "南  5×10",
}
HISTORY_LABELS = ["北5×10", "北4×8", "北1×2", "中央", "南1×2", "南4×8", "南5×10"]
# 旧ブックの値(板厚補正値シート、提供いただいた時点)。DB が空のときだけ使う
INITIAL_VALUES = {"n5x10": 9.945, "n4x8": 9.975, "n1x2": 9.937, "center": 9.969,
                  "s1x2": 9.956, "s4x8": 9.962, "s5x10": 10.001}

CLASSES = {
    "1x2": {"label": "1×2", "north": "n1x2", "south": "s1x2"},   # OptionButton1
    "4x8": {"label": "4×8", "north": "n4x8", "south": "s4x8"},   # OptionButton2
    "5x10": {"label": "5×10", "north": "n5x10", "south": "s5x10"},  # OptionButton3
}

TOL = 0.005
TOL_CENTER_RELOAD = 0.005001


class GotError(ValueError):
    pass


class GotConflict(GotError):
    pass


def seed_defaults(conn: sqlite3.Connection) -> None:
    n = conn.execute("SELECT count(*) FROM got_values").fetchone()[0]
    if n == 0:
        for k in KEYS:
            conn.execute("INSERT INTO got_values(key, value, updated_at, updated_by) VALUES(?,?,?,?)",
                         (k, INITIAL_VALUES[k], db.now_text(), "初期値(旧ブック)"))


def current_values(conn: sqlite3.Connection) -> dict[str, float]:
    rows = conn.execute("SELECT key, value FROM got_values").fetchall()
    vals = {r["key"]: r["value"] for r in rows}
    return {k: vals.get(k) for k in KEYS}


def values_signature(vals: dict[str, Any]) -> str:
    """画面を開いた時点の値(反映時に変わっていないか確かめる)。"""
    return "|".join(vc.general_text(vals.get(k)) for k in KEYS)


def size_class(width_text: str) -> str:
    """`UserForm2_Initialize` の区分(SetAtu は Single)。"""
    if width_text in (None, ""):
        raise GotError("ロットの板幅がありません(LOTINFO.csv を確認してください)")
    w = vc.f32(vc.to_double(width_text))
    if w <= 1235.0:
        return "1x2"
    if w <= 1505.0:
        return "4x8"
    return "5x10"


def _num(s: Any, name: str) -> float:
    try:
        return vc.to_double(s)
    except ValueError:
        raise GotError(f"{name}は数値で入力してください")


@dataclass
class Panel:
    """UserForm2 の表示(すべて "0.000" の文字列)。"""

    size_class: str
    width_text: str
    current_north: str      # Label8
    current_center: str     # Label9
    current_south: str      # Label10
    laser_north: str        # Label3
    laser_center: str       # Label4
    laser_south: str        # Label5
    micro: tuple[str, str, str] = ("0", "0", "0")   # TextBox1..3
    new_north: str = ""     # Label12
    new_center: str = ""    # Label13
    new_south: str = ""     # Label14
    err_north: str = ""     # Label27
    err_center: str = ""    # Label28
    err_south: str = ""     # Label29
    message: str = ""
    red: tuple[bool, bool, bool] = (False, False, False)

    def to_dict(self) -> dict:
        return dict(self.__dict__)


def build_panel(vals: dict[str, float], cls: str, width_text: str, laser: dict[str, str]) -> Panel:
    c = CLASSES[cls]
    f3 = lambda v: vc.format_fixed(v, 3)
    return Panel(
        size_class=cls, width_text=vc.format_fixed(vc.f32(vc.to_double(width_text)), 1),
        current_north=f3(vals[c["north"]]), current_center=f3(vals["center"]), current_south=f3(vals[c["south"]]),
        laser_north=laser["north"], laser_center=laser["center"], laser_south=laser["south"],
    )


def calculate(p: Panel, micro: tuple[Any, Any, Any], *, reload: bool = False) -> Panel:
    """「計算」(CommandButton1)。`reload=True` は「確認」(CommandButton3: 入力の有無を見ない)。"""
    m = tuple("" if x is None else str(x).strip() for x in micro)
    p.micro = m  # type: ignore[assignment]
    p.message = ""
    if not reload:
        try:
            if any(vc.to_double(x) == 0 for x in m):
                p.message = "ﾏｲｸﾛﾒｰﾀ測定値を入力してください"
                return p
        except ValueError:
            p.message = "ﾏｲｸﾛﾒｰﾀ測定値を入力してください"
            return p
    m1, m2, m3 = (_num(x, "ﾏｲｸﾛﾒｰﾀ測定値") for x in m)
    f3 = lambda v: vc.format_fixed(v, 3)
    p.new_north = f3(vc.to_double(p.current_north) - (vc.to_double(p.laser_north) - m1))
    p.new_center = f3(vc.to_double(p.current_center) - (vc.to_double(p.laser_center) - m2))
    p.new_south = f3(vc.to_double(p.current_south) - (vc.to_double(p.laser_south) - m3))
    p.err_north = f3(vc.to_double(p.laser_north) - m1)
    p.err_center = f3(vc.to_double(p.laser_center) - m2)
    p.err_south = f3(vc.to_double(p.laser_south) - m3)
    e = [vc.to_double(p.err_north), vc.to_double(p.err_center), vc.to_double(p.err_south)]
    p.red = tuple(x > TOL or x < -TOL for x in e)  # type: ignore[assignment]
    center_hi = TOL_CENTER_RELOAD if reload else TOL
    if e[0] > TOL or e[1] > center_hi or e[2] > TOL or e[0] < -TOL or e[1] < -TOL or e[2] < -TOL:
        p.message = "誤差±0.005超え"
    return p


def is_yes(text: Optional[str]) -> bool:
    """反映の確認(InputBox に「YES」/「yes」を入力)。"""
    return text in ("YES", "yes")


@dataclass
class LotContext:
    """変更履歴に残すロット情報(UserForm1 のラベルとコンボの表示)。"""
    material: str = ""
    temper: str = ""
    thickness_text: str = ""
    width_text: str = ""
    length_text: str = ""
    lot_label: str = ""
    plate: str = ""


def apply(conn: sqlite3.Connection, *, mode: str, size_cls: str, signature: str,
          new_north: str = "", new_center: str = "", new_south: str = "",
          value: str = "", lot: LotContext) -> dict[str, float]:
    """反映する。mode: "calc"(計算結果を反映: CommandButton2)/
    "north" "center" "south"(個別補正: CommandButton4/5/6)。

    書き込むセル(VBA と同じ):
      calc   … 中央 と 区分の北・南
      north  … 区分の北 / center … 中央 / south … 区分の南
    """
    vals = current_values(conn)
    if values_signature(vals) != signature:
        raise GotConflict("ほかの画面でGOT設定値が変わりました。画面を読み直してからやり直してください。")
    c = CLASSES[size_cls]
    f3 = lambda s: vc.to_double(vc.format_fixed(s, 3))
    changes: dict[str, float] = {}
    if mode == "calc":
        if "" in (new_north, new_center, new_south):
            raise GotError("先に「計算」を押してください")
        changes["center"] = f3(new_center)
        changes[c["north"]] = f3(new_north)
        changes[c["south"]] = f3(new_south)
    elif mode in ("north", "center", "south"):
        try:
            if value in (None, "", " ") or vc.to_double(value) == 0:
                raise GotError("補正値を入力してください")
        except ValueError:
            raise GotError("補正値を入力してください")
        key = "center" if mode == "center" else c[mode]
        changes[key] = f3(value)
    else:
        raise GotError("反映の種類が不正です")
    now = db.now_text()
    for k, v in changes.items():
        conn.execute("UPDATE got_values SET value=?, updated_at=?, updated_by=? WHERE key=?",
                     (v, now, db.pc_name(), k))
    vals = current_values(conn)
    _append_history(conn, vals, lot)
    return vals


def _append_history(conn: sqlite3.Connection, vals: dict[str, float], lot: LotContext) -> None:
    """変更履歴に1行(VBA: 日付, C3..C9, 材質, 調質, 板厚, 板幅, 板丈, ﾛｯﾄ№, 検査板番号)。"""
    num = lambda s: vc.cell_value(s) if s not in (None, "") else None
    conn.execute(
        "INSERT INTO got_history(date, n5x10, n4x8, n1x2, center, s1x2, s4x8, s5x10, material, temper,"
        " thickness, width, length, lot_text, plate, source, created_at, pc)"
        " VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
        (dt.date.today().isoformat(), *[vals[k] for k in KEYS], lot.material, lot.temper,
         num(vc.format_fixed(lot.thickness_text, 3)), num(vc.format_fixed(lot.width_text, 1)),
         num(vc.format_fixed(lot.length_text, 1)), lot.lot_label, lot.plate, "app", db.now_text(), db.pc_name()))


def history(conn: sqlite3.Connection, *, dedupe: bool = True) -> list[dict[str, Any]]:
    """変更履歴。`dedupe=True` は VBA `DeleteSameValue` と同じ見せ方:

    ロット表示文字列ごとに最新の1行だけ、並びはそのロットが最初に出てきた順。
    番号は全件に振った連番のうち、残った行の番号(欠番あり)。
    """
    rows = conn.execute("SELECT * FROM got_history ORDER BY id").fetchall()
    numbered = [(i + 1, dict(r)) for i, r in enumerate(rows)]
    if not dedupe:
        return [dict(r, no=n) for n, r in numbered]
    order: list[str] = []
    latest: dict[str, tuple[int, dict]] = {}
    for n, r in numbered:
        key = r["lot_text"] or ""
        if key not in latest:
            order.append(key)
        latest[key] = (n, r)
    return [dict(latest[k][1], no=latest[k][0]) for k in order]


# ---------------------------------------------------------------------------
# 旧ブックからの取り込み
# ---------------------------------------------------------------------------


def import_from_workbook(conn: sqlite3.Connection, sheet_values: dict[tuple[int, int], Any],
                         history_rows: dict[tuple[int, int], Any]) -> dict[str, int]:
    """板厚補正値シート(C3:C9)と変更履歴シート(4行目〜、B:P)を取り込む。

    変更履歴は取り込み済みの行(source='import')を入れ替える。アプリで追加した行は残す。
    """
    now = db.now_text()
    for i, k in enumerate(KEYS):
        v = sheet_values.get((3 + i, 3))
        if isinstance(v, (int, float)):
            conn.execute("UPDATE got_values SET value=?, updated_at=?, updated_by=? WHERE key=?",
                         (float(v), now, "取り込み(旧ブック)", k))
    conn.execute("DELETE FROM got_history WHERE source='import'")
    last = max((r for (r, c) in history_rows if c == 15), default=3)
    count = 0
    for r in range(4, last + 1):
        g = lambda c: history_rows.get((r, c))
        if g(15) in (None, "") and g(2) in (None, ""):
            continue
        d = g(2)
        date = d.date().isoformat() if isinstance(d, dt.datetime) else (str(d) if d else None)
        nums = [g(c) if isinstance(g(c), (int, float)) else None for c in range(3, 10)]
        conn.execute(
            "INSERT INTO got_history(date, n5x10, n4x8, n1x2, center, s1x2, s4x8, s5x10, material, temper,"
            " thickness, width, length, lot_text, plate, source, created_at, pc)"
            " VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)",
            (date, *nums, _s(g(10)), _s(g(11)), _n(g(12)), _n(g(13)), _n(g(14)), _s(g(15)), _s(g(16)),
             "import", now, db.pc_name()))
        count += 1
    return {"history": count}


def _s(v: Any) -> str:
    return "" if v is None else vc.general_text(v)


def _n(v: Any) -> Optional[float]:
    return float(v) if isinstance(v, (int, float)) else None
