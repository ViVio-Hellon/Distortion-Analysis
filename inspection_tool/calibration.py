"""校正記録(VBA `定盤データ処理.Kousei / Hantei / Hantei1_2 / 履歴保存`、UserForm1 CommandButton29/31/33/34)。

校正記録は VBA では1枚のシートを使い回していた(月が替わったら「全クリア」)。
判定はセル番地で書かれているので、ここでもセル番地("C9" など)をキーにした
1枚のシートとして持ち、VBA と同じ番地に同じ値を書く。

    行 9〜39 … 1日〜31日
    A 温度 / B 日付ラベル / C,E,G 巾(C,D,E) / I,K 丈(A,B) / M 対角(G)  … タッチセンサー
    D,F,H,J,L,N … 判定(○ または 公差からの差)
    O,Q 北10・北15 / S,U 南10・南15 … 定盤レーザー、P,R,T,V … 判定
    W 0点ｾｯﾄ / X 1*2 フラグ
    AB2:AC3 ブロックゲージ基準(北/南 × 10/15)、AD2:AD3 許容値
    Z10:Z15 人測定平均値(C,D,E,A,B,G)、Z18:Z23 1*2 真値
    AA,AB,AC(10〜15,18〜23) … 判定が書く下限・上限・許容

**VBA から直した点(利用者の指示)**: VBA は巾D の上限超えの判定で巾C(C列)を、対角G の上限超えの判定で
丈B(K列)を見ていた(列の写し間違い。上限超えでも空欄のままになることがあった)。各項目の自分の値で判定する。
"""
from __future__ import annotations

import copy
import datetime as dt
import json
import os
import sqlite3
from dataclasses import dataclass
from typing import Any, Optional

from . import db
from . import vba_compat as vc
from . import xlsx_io
from .jyouban import Jyouban
from .sheet_model import Sheet  # noqa: F401  (print_sheet の戻り値)

BLUE = "0000FF"
RED = "FF0000"
BLACK = "000000"

FIRST_ROW, LAST_ROW = 9, 39

# 表示形式(全クリアで設定していたもの)
# 旧ブックの校正記録シートと同じ表示形式(ファイルの中の書き方。色の名前は英語)
FMT_TOUCH = "0.0_);[Red]\\(0.0\\)"      # C9:M39
FMT_LASER = "0.000_);[Red]\\(0.000\\)"  # O9:U39


def _ref(r: int, c: int) -> str:
    return f"{xlsx_io.col_letter(c)}{r}"


class CalibSheet:
    """校正記録シート(値と文字の色・大きさ)。"""

    def __init__(self, doc: Optional[dict] = None) -> None:
        doc = doc or {}
        self.values: dict[str, Any] = dict(doc.get("values", {}))
        self.styles: dict[str, dict] = dict(doc.get("styles", {}))
        # 校正板の寸法の組(日ごとに入れ直したもの)。無ければ Z10:Z15・Z18:Z23 の1組(1日から)
        self.baselines: list[dict] = [dict(b) for b in doc.get("baselines") or []]

    def to_doc(self) -> dict:
        out: dict[str, Any] = {"values": self.values, "styles": self.styles}
        if self.baselines:
            out["baselines"] = self.baselines
        return out

    def get(self, r: int, c: int) -> Any:
        return self.values.get(_ref(r, c))

    def set(self, r: int, c: int, v: Any) -> None:
        v = vc.cell_value(v)
        if isinstance(v, (dt.datetime, dt.time)):
            v = vc.to_serial(v)
        ref = _ref(r, c)
        if v is None:
            self.values.pop(ref, None)
        else:
            self.values[ref] = v

    def style(self, r: int, c: int, **kw: Any) -> None:
        st = self.styles.setdefault(_ref(r, c), {})
        st.update(kw)

    def last_row(self, c: int) -> int:
        """`UR(Kou, c)` = Cells(Rows.Count, c).End(xlUp).Row(その列の最後の値のある行)。"""
        rows = [xlsx_io.split_ref(ref)[0] for ref, v in self.values.items()
                if xlsx_io.split_ref(ref)[1] == c and v not in (None, "")]
        return max(rows) if rows else 1


# ---------------------------------------------------------------------------
# 判定の基準値(VBA ではシートの上に直接入れていた欄。画面の「判定の基準値」で入れる)
# ---------------------------------------------------------------------------

# タッチセンサー: 人測定平均値(通常の判定)と 1*2 真値(1*2 フラグの行)。許容差はコードの固定値(VBA と同じ)
TOUCH_ITEMS = [("C", "C(巾)"), ("D", "D(巾)"), ("E", "E(巾)"), ("A", "A(丈)"), ("B", "B(丈)"), ("G", "G(対角)")]
HUMAN_REFS = {name: f"Z{10 + i}" for i, (name, _l) in enumerate(TOUCH_ITEMS)}
TRUE12_REFS = {name: f"Z{18 + i}" for i, (name, _l) in enumerate(TOUCH_ITEMS)}
# 定盤レーザー: ブロックゲージの値(北/南 × 10mm/15mm)と許容値(北/南)
LASER_REFS = {"北10": "AB2", "北15": "AC2", "南10": "AB3", "南15": "AC3"}
LASER_TOL_REFS = {"北": "AD2", "南": "AD3"}
# 基準値を測った日のメモ(VBA のシートの AB1・Z8 に書いてあったもの)
MEMO_REFS = {"laser": "AB1", "touch": "Z8"}
SETTING_REFS = (list(HUMAN_REFS.values()) + list(TRUE12_REFS.values()) + list(LASER_REFS.values())
                + list(LASER_TOL_REFS.values()))

# 初めて使うときの値(旧ブック 厚板校正・データ.xlsm の校正記録シートに入っていた値)
DEFAULT_SETTINGS: dict[str, Any] = {
    "Z10": 1528.8555555555554, "Z11": 1528.7333333333336, "Z12": 1529.177777777778,
    "Z13": 3053.2777777777783, "Z14": 3053.244444444445, "Z15": 3414.4666666666667,
    "Z18": 1000.4777777777776, "Z19": 1000.688888888889, "Z20": 1000.5444444444446,
    "Z21": 2000.4777777777776, "Z22": 2000.4777777777776, "Z23": 2236.2444444444445,
    "AB2": 9.99, "AC2": 14.96, "AB3": 9.96, "AC3": 15.01, "AD2": 0.15, "AD3": 0.15,
    "AB1": "2025.1.24", "Z8": "2023.10.9",
}


class CalibSettingMissing(ValueError):
    pass


# ---------------------------------------------------------------------------
# 校正板の寸法の入れ直し(利用者の指示)
#
# 校正板の寸法は気温で変わるので、急に暑く(寒く)なると許容値から外れることがあり、そのときの寸法を
# 入れ直していた。VBA は Z 列の1組で全行を判定し直すため、入れ直すと前の日の行が外れることがあった。
# 寸法を「何日から使うか」と組にして持ち、各行(日)はその日に効いている組で判定する。
#   {"from": 日(1〜31), "human": {C..G: 人測定平均値}, "true12": {C..G: 1*2 真値}, "memo": 測った日・気温など}
# いちばん新しい組を Z10:Z15・Z18:Z23・Z8 にも写す(VBA と同じ番地に見える。印刷の基準値の欄)。
# ---------------------------------------------------------------------------

NAMES = [name for name, _l in TOUCH_ITEMS]


def _num_or_none(v: Any) -> Optional[float]:
    return vc.to_double(v) if v not in (None, "") and vc.is_numeric(v) else None


def baselines(s: CalibSheet) -> list[dict]:
    """校正板の寸法の組(1日からの順)。入れ直していなければ Z 列の1組。"""
    if s.baselines:
        return sorted(s.baselines, key=lambda b: int(b["from"]))
    return [{"from": 1, "human": {n: _num_or_none(s.values.get(HUMAN_REFS[n])) for n in NAMES},
             "true12": {n: _num_or_none(s.values.get(TRUE12_REFS[n])) for n in NAMES},
             "memo": str(s.values.get(MEMO_REFS["touch"]) or "")}]


def set_baselines(s: CalibSheet, items: list[dict]) -> None:
    """組を入れる(1日からの組が要る)。いちばん新しい組を Z 列とメモ(Z8)に写す。"""
    items = sorted(items, key=lambda b: int(b["from"]))
    if not items or int(items[0]["from"]) != 1:
        raise ValueError("1日から使う校正板の寸法が要ります")
    days = [int(b["from"]) for b in items]
    if len(set(days)) != len(days) or not all(1 <= d <= 31 for d in days):
        raise ValueError("使い始める日は 1〜31 で、組ごとに違う日にしてください")
    s.baselines = [{"from": int(b["from"]), "human": {n: _num_or_none((b.get("human") or {}).get(n)) for n in NAMES},
                    "true12": {n: _num_or_none((b.get("true12") or {}).get(n)) for n in NAMES},
                    "memo": str(b.get("memo") or "")} for b in items]
    latest = s.baselines[-1]
    for n in NAMES:
        for refs, key in ((HUMAN_REFS, "human"), (TRUE12_REFS, "true12")):
            v = latest[key][n]
            if v is None:
                s.values.pop(refs[n], None)
            else:
                s.values[refs[n]] = v
    if latest["memo"]:
        s.values[MEMO_REFS["touch"]] = latest["memo"]
    else:
        s.values.pop(MEMO_REFS["touch"], None)


def baseline_index(sets: list[dict], row: int) -> int:
    """その行(日 = 行 − 8)に効いている組の番号(0 から)。"""
    day = row - 8
    idx = 0
    for i, b in enumerate(sets):
        if int(b["from"]) <= day:
            idx = i
    return idx


def row_baselines(s: CalibSheet) -> dict[int, int]:
    """行 → 組の番号(画面・印刷の印に使う)。"""
    sets = baselines(s)
    return {row: baseline_index(sets, row) for row in range(FIRST_ROW, LAST_ROW + 1)}


def missing_settings(s: CalibSheet) -> list[str]:
    """判定に要る基準値のうち、入っていないもの(名前)。1*2 真値は 1*2 フラグの行があるときだけ要る。"""
    def empty(ref: str) -> bool:
        v = s.values.get(ref)
        return v in (None, "") or not vc.is_numeric(v)
    sets = baselines(s)
    many = len(sets) > 1
    out = []
    for i, b in enumerate(sets):
        tag = f"({b['from']}日〜)" if many else ""
        out += [f"人測定平均値 {lbl}{tag}" for name, lbl in TOUCH_ITEMS if b["human"].get(name) is None]
    out += [f"ブロックゲージ {k}mm" for k, ref in LASER_REFS.items() if empty(ref)]
    out += [f"許容値 {k}" for k, ref in LASER_TOL_REFS.items() if empty(ref)]
    flagged = {baseline_index(sets, r) for r in range(FIRST_ROW, LAST_ROW + 1) if s.get(r, 24) not in (None, "")}
    for i in sorted(flagged):
        b = sets[i]
        tag = f"({b['from']}日〜)" if many else ""
        out += [f"1*2真値 {lbl}{tag}" for name, lbl in TOUCH_ITEMS if b["true12"].get(name) is None]
    return out


def check_settings(s: CalibSheet) -> None:
    """基準値が欠けていたら判定しない(VBA は空のまま 0 として判定していた)。"""
    miss = missing_settings(s)
    if miss:
        raise CalibSettingMissing("判定の基準値が入っていません: " + "・".join(miss)
                                  + "。画面の「判定の基準値」で入れてください。")


def blank_sheet(title: str = "") -> CalibSheet:
    """見出しだけの校正記録(旧ブックの校正記録シートの見出しと同じ)。"""
    s = CalibSheet()
    fixed = {
        "X1": "↓1*2フラグ", "AD1": "許容値", "C2": "AIM測定実績", "Y2": "定盤ﾌﾞﾛｯｸｹﾞｰｼﾞ　", "AA2": "北",
        "Y3": "ﾃﾞﾌﾟｽｹﾞｰｼﾞ測定値", "AA3": "南", "C7": "ﾀｯﾁｾﾝｻｰ", "O7": "定盤ﾚｰｻﾞｰ", "A8": "温度",
        "C8": "C", "E8": "D", "G8": "E", "I8": "A", "K8": "B", "M8": "G", "O8": "北10mm", "Q8": "北15mm",
        "S8": "南10mm", "U8": "南15mm", "W8": "0点ｾｯﾄ", "Z9": "人測定平均値", "AA9": "許容差±",
        "Y10": "C（巾）", "Y11": "D（巾）", "Y12": "E（巾）", "Y13": "A（丈）", "Y14": "B（丈）", "Y15": "G（対角）",
        "Z17": "1*2真値", "Y18": "C（巾）", "Y19": "D（巾）", "Y20": "E（巾）", "Y21": "A（丈）", "Y22": "B（丈）",
    }
    s.values.update(fixed)
    s.values.update(DEFAULT_SETTINGS)
    if title:
        s.values["C3"] = title
    for i in range(1, 32):
        s.values[f"B{8 + i}"] = f"{i}日"
    return s


# ---------------------------------------------------------------------------
# 全クリア(CommandButton34)
# ---------------------------------------------------------------------------


def clear(s: CalibSheet) -> None:
    """C9:W39 の値を消し、B9:B39 に「1日」〜「31日」。(文字色・大きさは VBA でも残る)"""
    for r in range(9, 40):
        for c in range(3, 24):
            s.set(r, c, None)
        s.values[f"B{r}"] = f"{r - 8}日"
    if s.baselines:                       # 新しい月は、いちばん新しい校正板の寸法を 1日から使う
        latest = dict(baselines(s)[-1], **{"from": 1})
        set_baselines(s, [latest])


# ---------------------------------------------------------------------------
# 記録なし(その日は校正できなかった): 値の欄に「-」、判定の欄は空
# ---------------------------------------------------------------------------
BLANK_PARTS = {"touch": (3, 5, 7, 9, 11, 13), "laser": (15, 17, 19, 21)}


def clear_day(s: CalibSheet, day: int) -> None:
    """その日の行を空にする(温度・測定値・判定・0点ｾｯﾄ・1*2 フラグ。A〜X 列)。間違えて校正値Save したとき用。

    校正値Save は C 列の最後に値がある行の次へ書くので、最後の行を消せば次の Save はまたその日に入る。"""
    if not 1 <= int(day) <= 31:
        raise ValueError("日は 1〜31 で選んでください")
    row = 8 + int(day)
    for c in [1] + list(range(3, 25)):
        s.set(row, c, None)
        s.styles.pop(_ref(row, c), None)


def mark_blank(s: CalibSheet, day: int, part: str) -> None:
    """その日の行のタッチセンサー・定盤レーザー(または両方)を「-」にする(作業の都合で校正できなかった日)。"""
    if not 1 <= int(day) <= 31:
        raise ValueError("日は 1〜31 で選んでください")
    if part == "clear":
        clear_day(s, day)
        return
    parts = ["touch", "laser"] if part == "both" else [part]
    if any(p not in BLANK_PARTS for p in parts):
        raise ValueError("タッチセンサー・定盤レーザーのどちらかを選んでください")
    row = 8 + int(day)
    for p in parts:
        for c in BLANK_PARTS[p]:
            s.set(row, c, "-")
            s.set(row, c + 1, None)               # 判定の欄は空
            s.styles.pop(_ref(row, c + 1), None)


# ---------------------------------------------------------------------------
# 校正値Save の転記(Kousei)
# ---------------------------------------------------------------------------


@dataclass
class LoadedData:
    """校正に使う寸法データ(VBA の DATA シート)とレーザー校正値(KouseiData シート)。"""
    data_cells: dict[str, Any]     # "A1","B9","B10","B11","B18","B19","A23"
    kousei_cells: dict[str, Any]   # "B3","C3","B4","C4"


DATA_REFS = ["A1", "B9", "B10", "B11", "B18", "B19", "A23"]
KOUSEI_REFS = ["B3", "C3", "B4", "C4"]


def data_cells_from_jyouban(j: Jyouban) -> dict[str, Any]:
    out = {}
    for ref in DATA_REFS:
        r, c = xlsx_io.split_ref(ref)
        out[ref] = j.cell(r, c)
    return out


def transfer(s: CalibSheet, data: LoadedData) -> Optional[int]:
    """`Kousei`: 校正記録の C列の最後の行の次へ、寸法とレーザー値を写す。

    DATA!A1 が "HABA" でなければ何もしない(VBA と同じく黙って終わる)。写した行を返す。
    """
    d, k = data.data_cells, data.kousei_cells
    if d.get("A1") != "HABA":
        return None
    er = s.last_row(3) + 1
    s.set(er, 3, d.get("B9"))     # 巾1
    s.set(er, 5, d.get("B10"))    # 巾2
    s.set(er, 7, d.get("B11"))    # 巾3
    s.set(er, 9, d.get("B18"))    # 丈1
    s.set(er, 11, d.get("B19"))   # 丈2
    s.set(er, 13, d.get("A23"))   # 対角線
    s.set(er, 15, k.get("B4"))    # 北10
    s.set(er, 17, k.get("C4"))    # 北15
    s.set(er, 19, k.get("B3"))    # 南10
    s.set(er, 21, k.get("C3"))    # 南15
    return er


# ---------------------------------------------------------------------------
# 判定(Hantei / Hantei1_2)
# ---------------------------------------------------------------------------


def _is_num(v: Any) -> bool:
    return v not in (None, "") and vc.is_numeric(v)


def _sgn(v: Any) -> int:
    x = 0.0 if v in (None, "") else vc.to_double(v)
    return (x > 0) - (x < 0)


def _fmt_dbl(v: Any, n: int) -> float:
    """`Format(Val(x), "0.00")` を Double に入れたもの。"""
    return vc.to_double(vc.format_fixed(vc.vba_val(v), n))


def _laser_judge(s: CalibSheet, er: int) -> None:
    ln10 = _fmt_dbl(s.get(2, 28), 2)
    ln15 = _fmt_dbl(s.get(2, 29), 2)
    ls10 = _fmt_dbl(s.get(3, 28), 2)
    ls15 = _fmt_dbl(s.get(3, 29), 2)
    tol_n = _fmt_dbl(s.get(2, 30), 2)
    tol_s = _fmt_dbl(s.get(3, 30), 2)
    pairs = [(15, ln10, tol_n), (17, ln15, tol_n), (19, ls10, tol_s), (21, ls15, tol_s)]
    for i in range(9, er + 1):
        for col, ref, tol in pairs:
            v = s.get(i, col)
            if v not in (None, "") and vc.is_numeric(v):
                diff = abs(ref - vc.vba_val(v))
                if diff > tol:
                    s.set(i, col + 1, diff)
                else:
                    s.set(i, col + 1, "○")
                    s.style(i, col + 1, size=18)
    for i in range(9, er + 1):
        for col, ref, _tol in pairs:
            res = s.get(i, col + 1)
            # IsNumeric(Empty) は True。判定欄が空(レーザー値が空の行)もここを通る
            if res is None or isinstance(res, (int, float)):
                v = s.get(i, col)
                if v not in (None, "") and not vc.is_numeric(v):
                    continue  # 数値でない文字との比較(VBA の結果が定まらないので触らない)
                vv = vc.to_double(v) if v not in (None, "") else 0.0
                if vv > ref:
                    s.style(i, col + 1, color=BLUE)
                if vv < ref:
                    # "-" & 値: 数値なら Excel が負の数にする。空なら "-" の文字が残る
                    s.set(i, col + 1, "-" if res is None else -float(res))
                    s.style(i, col + 1, color=RED)


# タッチセンサーの項目: (値の列, 判定の列, 上限超えの判定で見る列)
# VBA は D で C列(3)、G で K列(11)を見ていた → 自分の列に直した(利用者の指示)
_TOUCH = [
    ("C", 3, 4, 3),
    ("D", 5, 6, 5),
    ("E", 7, 8, 7),
    ("A", 9, 10, 9),
    ("B", 11, 12, 11),
    ("G", 13, 14, 13),
]
_TOL = {"C": 0.5, "D": 0.5, "E": 0.5, "A": 0.5, "B": 0.5, "G": 1.0}


def _bounds(centers: dict[str, Any]) -> dict[str, tuple[float, float]]:
    """基準(Z 列の値)と許容差から下限・上限(VBA と同じく小数1桁に丸める)。"""
    out = {}
    for name, _v, _r, _x in _TOUCH:
        center = _fmt_dbl(centers.get(name), 1)
        tol = _TOL[name]
        out[name] = (vc.to_double(vc.format_fixed(center - tol, 1)), vc.to_double(vc.format_fixed(center + tol, 1)))
    return out


def _write_bounds(s: CalibSheet, base_row: int, centers: dict[str, Any]) -> None:
    """下限・上限・許容を AA..AC(base_row..base_row+5)へ書く(VBA と同じ番地。いちばん新しい組)。"""
    for n, (name, (lo, hi)) in enumerate(_bounds(centers).items()):
        s.set(base_row + n, 29, _TOL[name])
        s.set(base_row + n, 27, lo)
        s.set(base_row + n, 28, hi)


def _touch_judge_row(s: CalibSheet, row: int, centers: dict[str, Any]) -> None:
    """1行分の判定(centers はその行に効いている校正板の寸法)。"""
    bounds = _bounds(centers)
    for name, vcol, rcol, xcol in _TOUCH:
        lo, hi = bounds[name]
        v = s.get(row, vcol)
        if v not in (None, "") and vc.is_numeric(v):
            x = vc.to_double(v)
            if x < lo or x > hi:
                if _sgn(x - lo) == -1:
                    s.set(row, rcol, x - lo)
                xv = s.get(row, xcol)
                xx = vc.to_double(xv) if xv not in (None, "") and vc.is_numeric(xv) else 0.0
                if _sgn(hi - xx) == -1:
                    s.set(row, rcol, abs(hi - x))
                res = s.get(row, rcol)
                if _sgn(res if isinstance(res, (int, float)) else None) == 1:
                    s.style(row, rcol, color=BLUE)
                if _sgn(res if isinstance(res, (int, float)) else None) == -1:
                    s.style(row, rcol, color=RED)
            else:
                s.set(row, rcol, "○")
                s.style(row, rcol, size=18)


def judge(s: CalibSheet) -> None:
    """`Hantei`(レーザーとタッチセンサー。1*2 フラグの行は除く)。"""
    check_settings(s)
    er = s.last_row(3)
    for i in range(9, er + 1):
        for a in range(4, 23, 2):
            s.set(i, a, None)
            s.style(i, a, color=BLACK)
        s.style(i, 16, size=11)
    for i in range(10, 15):
        for a in (27, 28, 29):
            s.set(i, a, None)
    _laser_judge(s, er)
    sets = baselines(s)
    _write_bounds(s, 10, sets[-1]["human"])
    for row in range(FIRST_ROW, LAST_ROW + 1):
        c = s.get(row, 3)
        if not _is_num(c) or c == "" or s.get(row, 24) not in (None, ""):
            continue
        _touch_judge_row(s, row, sets[baseline_index(sets, row)]["human"])


def judge_1x2(s: CalibSheet) -> None:
    """`Hantei1_2`(X列に 1*2 フラグがある行を、1*2 真値 Z18:Z23 で判定)。"""
    for i in range(18, 24):
        for a in (27, 28, 29):
            s.set(i, a, None)
    sets = baselines(s)
    flagged = [row for row in range(FIRST_ROW, LAST_ROW + 1) if s.get(row, 24) not in (None, "")]
    if flagged:
        _write_bounds(s, 18, sets[-1]["true12"])
    for row in flagged:
        _touch_judge_row(s, row, sets[baseline_index(sets, row)]["true12"])


# ---------------------------------------------------------------------------
# 保存(作業シート・月次控え・xlsx)
# ---------------------------------------------------------------------------

SHEET_KEY = "current"


def load_sheet(conn: sqlite3.Connection) -> tuple[CalibSheet, int]:
    row = conn.execute("SELECT doc, version FROM calib_month WHERE month=?", (SHEET_KEY,)).fetchone()
    if row is None:
        return blank_sheet(), 0
    sheet = CalibSheet(json.loads(row["doc"]))
    if not any(ref in sheet.values for ref in SETTING_REFS):
        # 基準値の欄が1つも無い(基準値の入力欄を作る前の版で始めた記録)。旧ブックの値から始める
        for ref, v in DEFAULT_SETTINGS.items():
            sheet.values.setdefault(ref, v)
    return sheet, int(row["version"])


class CalibConflict(RuntimeError):
    pass


def store_sheet(conn: sqlite3.Connection, s: CalibSheet, version: int) -> int:
    row = conn.execute("SELECT version FROM calib_month WHERE month=?", (SHEET_KEY,)).fetchone()
    cur = int(row["version"]) if row else 0
    if cur != version:
        raise CalibConflict("ほかの画面で校正記録が変わりました。読み直してからやり直してください。")
    doc = json.dumps(s.to_doc(), ensure_ascii=False)
    if row:
        conn.execute("UPDATE calib_month SET doc=?, version=?, updated_at=? WHERE month=?",
                     (doc, cur + 1, db.now_text(), SHEET_KEY))
    else:
        conn.execute("INSERT INTO calib_month(month, doc, version, updated_at) VALUES(?,?,?,?)",
                     (SHEET_KEY, doc, 1, db.now_text()))
    return cur + 1


def archive(conn: sqlite3.Connection, s: CalibSheet, today: dt.date) -> None:
    """保存のたびに、その月の控えを DB にも残す(yyyymm。VBA のファイル名と同じ単位)。"""
    key = today.strftime("%Y%m")
    doc = json.dumps(s.to_doc(), ensure_ascii=False)
    conn.execute("INSERT INTO calib_month(month, doc, version, updated_at) VALUES(?,?,1,?) "
                 "ON CONFLICT(month) DO UPDATE SET doc=excluded.doc, version=calib_month.version+1,"
                 " updated_at=excluded.updated_at", (key, doc, db.now_text()))


_XL_BORDER = {"t": "thin", "m": "medium", "d": "dashed", "o": "dotted", "h": "hair", "w": "double", "k": "thick"}
_XL_ALIGN = {"l": "left", "c": "center", "r": "right"}


def to_workbook(s: CalibSheet) -> xlsx_io.Workbook:
    """校正記録シートを1枚の xlsx に(`履歴保存` の `Worksheets.Copy` 相当)。

    旧ブックの校正記録シートと同じ書式(列幅・行の高さ・字・罫線・塗り・表示形式=桁数・結合・
    印刷範囲 B1:AJ40・A4 縦 43%・横は中央)で書く。値と判定の色・大きさは校正記録から(印刷と同じ紙面)。
    """
    from . import xlsx_sheet
    ws = print_sheet(s)
    wb = xlsx_io.Workbook()
    sh = wb.add_sheet("校正記録")
    xlsx_sheet.write(sh, ws, rows=range(1, 41), max_col=36)
    xlsx_sheet.apply_page(sh, ws.page)
    return wb


def save_files(s: CalibSheet, dirs: list[str], today: dt.date) -> list[dict]:
    """`履歴保存`: 各保存先の yyyy.mm フォルダに yyyymm校正記録.xlsx を書く(同じ月は上書き)。"""
    results = []
    wb = to_workbook(s)
    from . import reach
    for d in dirs:
        month_dir = os.path.join(d, today.strftime("%Y.%m"))
        path = os.path.join(month_dir, today.strftime("%Y%m") + "校正記録.xlsx")
        if not reach.reachable(d):            # 届かない保存先(オフラインの NAS)で待ち続けない
            results.append({"path": path, "ok": False, "error": "保存先に届きません(ネットワークを確かめてください)"})
            continue
        try:
            os.makedirs(month_dir, exist_ok=True)
            wb.save(path)
            results.append({"path": path, "ok": True})
        except OSError as e:
            results.append({"path": path, "ok": False, "error": str(e)})
    return results


def import_sheet(values: dict[tuple[int, int], Any]) -> CalibSheet:
    """旧ブック(または保存した xlsx)の校正記録シートを取り込む(値のみ。色は判定で付け直す)。"""
    s = CalibSheet()
    for (r, c), v in values.items():
        if isinstance(v, (dt.datetime, dt.time)):
            v = vc.to_serial(v)
        if v is None or v == "":
            continue
        s.values[_ref(r, c)] = v
        if v == "○":
            s.style(r, c, size=18)
    return s


CIRCLED = "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳"


def mark(i: int) -> str:
    return CIRCLED[i] if i < len(CIRCLED) else f"({i + 1})"


HISTORY_TOP = 25      # 入れ直しの一覧を書く行(Y25〜。旧ブックのシートで空いている所)


def history_cells(s: CalibSheet) -> dict[tuple[int, int], Any]:
    """印刷・Excel 保存の2ページ目(裏)に書く「校正板の寸法の入れ直し」の一覧。入れ直していなければ空。"""
    sets = baselines(s)
    if len(sets) < 2:
        return {}
    out: dict[tuple[int, int], Any] = {(HISTORY_TOP, 25): "校正板の寸法の入れ直し(人測定平均値)"}
    head = ["使い始め", *[lbl for _n, lbl in TOUCH_ITEMS], "メモ(測った日・気温)"]
    for j, h in enumerate(head):
        out[(HISTORY_TOP + 1, 25 + j)] = h
    for i, b in enumerate(sets[:12]):
        r = HISTORY_TOP + 2 + i
        out[(r, 25)] = f"{mark(i)} {b['from']}日〜"
        for j, n in enumerate(NAMES):
            v = b["human"].get(n)
            out[(r, 26 + j)] = "" if v is None else vc.to_double(vc.format_fixed(v, 1))
        out[(r, 32)] = b.get("memo") or ""
    return out


STAMPS = ("課長", "組長")


def stamp_shapes(ws: "Sheet") -> list[dict]:
    """右上の押印欄(課長・組長)。セルを広げると書式が崩れるので図形で置く(T〜W 列の上、1〜5 行)。"""
    from .hyoudai_view import col_pt, row_pt
    left = sum(col_pt(ws, c) for c in range(1, 20))
    width = sum(col_pt(ws, c) for c in range(20, 24))
    top = 4.0
    height = sum(row_pt(ws, r) for r in range(1, 6)) - 8
    head = 30.0
    w = width / len(STAMPS)
    out = []
    for i, name in enumerate(STAMPS):
        x = left + i * w
        common = {"type": "rect", "left": x, "width": w, "line": 1.5, "line_color": "000000", "fill": "FFFFFF",
                  "font": "Meiryo UI", "color": "000000", "align": "c", "anchor": "m", "rotation": 0}
        out.append(dict(common, top=top, height=head, text=name, size=18, name=f"{name}の見出し"))
        out.append(dict(common, top=top + head, height=height - head, text="", size=11, name=f"{name}の印"))
    return out


def print_sheet(s: CalibSheet) -> "Sheet":
    """印刷用: 旧ブックの校正記録シートの書式(列幅・行の高さ・字・罫線・塗り・表示形式・印刷範囲 B1:AJ40・
    A4 縦 43%)の雛形に、校正記録の値と判定の色・大きさを重ねる。"""
    from .hyoudai import template
    ws = template("校正記録", with_page=True)
    ws.shapes = list(ws.shapes) + stamp_shapes(ws)
    for ref, v in s.values.items():
        r, c = xlsx_io.split_ref(ref)
        ws.put(r, c, v)
    for ref, st in s.styles.items():
        r, c = xlsx_io.split_ref(ref)
        f = ws.fmt.setdefault((r, c), {})
        if st.get("color"):
            f["fc"] = st["color"]
        if st.get("size"):
            f["sz"] = float(st["size"])
    # 校正板の寸法を入れ直した日: 日付の欄に組の印(15日② など)、その行の上に太線
    sets = baselines(s)
    if len(sets) > 1:
        for i, b in enumerate(sets):
            row = 8 + int(b["from"])
            if i > 0 and FIRST_ROW <= row <= LAST_ROW:
                ws.put(row, 2, f"{b['from']}日{mark(i)}")
                for c in range(2, 24):
                    f = ws.fmt.setdefault((row, c), {})
                    bd = list(f.get("bd") or ["", "", "", ""])
                    bd[1] = "m"
                    f["bd"] = bd
        for (r, c), v in history_cells(s).items():
            ws.put(r, c, v)
            f = ws.fmt.setdefault((r, c), {})
            f.update({"fn": "メイリオ", "sz": 16.0 if r == HISTORY_TOP else 12.0, "va": "c",
                      "al": "l" if r == HISTORY_TOP or c in (25, 32) else "c"})
            if r > HISTORY_TOP:
                f["bd"] = ["t", "t", "t", "t"]
            if isinstance(v, float):
                f["nf"] = "0.0"
    return ws


def copy_sheet(s: CalibSheet) -> CalibSheet:
    return CalibSheet(copy.deepcopy(s.to_doc()))
