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

BLUE = "0000FF"
RED = "FF0000"
BLACK = "000000"

FIRST_ROW, LAST_ROW = 9, 39

# 表示形式(全クリアで設定していたもの)
FMT_TOUCH = "0.0_);[赤](0.0)"      # C9:M39
FMT_LASER = "0.000_);[赤](0.000)"  # O9:U39


def _ref(r: int, c: int) -> str:
    return f"{xlsx_io.col_letter(c)}{r}"


class CalibSheet:
    """校正記録シート(値と文字の色・大きさ)。"""

    def __init__(self, doc: Optional[dict] = None) -> None:
        doc = doc or {}
        self.values: dict[str, Any] = dict(doc.get("values", {}))
        self.styles: dict[str, dict] = dict(doc.get("styles", {}))

    def to_doc(self) -> dict:
        return {"values": self.values, "styles": self.styles}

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


def _touch_judge_row(s: CalibSheet, row: int, base_row: int) -> None:
    """1行分の判定。基準は Z(base_row..base_row+5)、下限・上限・許容を AA..AC へ書く。"""
    bounds = {}
    for n, (name, _v, _r, _x) in enumerate(_TOUCH):
        center = _fmt_dbl(s.get(base_row + n, 26), 1)
        tol = _TOL[name]
        hi = vc.to_double(vc.format_fixed(center + tol, 1))
        lo = vc.to_double(vc.format_fixed(center - tol, 1))
        s.set(base_row + n, 29, tol)
        s.set(base_row + n, 27, lo)
        s.set(base_row + n, 28, hi)
        bounds[name] = (lo, hi)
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
    for row in range(FIRST_ROW, LAST_ROW + 1):
        c = s.get(row, 3)
        if not _is_num(c) or c == "" or s.get(row, 24) not in (None, ""):
            continue
        _touch_judge_row(s, row, 10)


def judge_1x2(s: CalibSheet) -> None:
    """`Hantei1_2`(X列に 1*2 フラグがある行を、1*2 真値 Z18:Z23 で判定)。"""
    for i in range(18, 24):
        for a in (27, 28, 29):
            s.set(i, a, None)
    for row in range(FIRST_ROW, LAST_ROW + 1):
        if s.get(row, 24) in (None, ""):
            continue
        _touch_judge_row(s, row, 18)


# ---------------------------------------------------------------------------
# 保存(作業シート・月次控え・xlsx)
# ---------------------------------------------------------------------------

SHEET_KEY = "current"


def load_sheet(conn: sqlite3.Connection) -> tuple[CalibSheet, int]:
    row = conn.execute("SELECT doc, version FROM calib_month WHERE month=?", (SHEET_KEY,)).fetchone()
    if row is None:
        return blank_sheet(), 0
    return CalibSheet(json.loads(row["doc"])), int(row["version"])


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


def to_workbook(s: CalibSheet) -> xlsx_io.Workbook:
    """校正記録シートを1枚の xlsx に(`履歴保存` の `Worksheets.Copy` 相当: 値・色・大きさ)。"""
    wb = xlsx_io.Workbook()
    sh = wb.add_sheet("校正記録")
    for ref, v in s.values.items():
        r, c = xlsx_io.split_ref(ref)
        st = s.styles.get(ref, {})
        fmt = ""
        if 9 <= r <= 39 and 3 <= c <= 13:
            fmt = FMT_TOUCH
        elif 9 <= r <= 39 and 15 <= c <= 21:
            fmt = FMT_LASER
        sh.set(r, c, v, xlsx_io.Style(color=st.get("color", ""), size=float(st.get("size", 11)),
                                      num_fmt=fmt if isinstance(v, (int, float)) else "",
                                      align="center" if v == "○" else ""))
    for ref in ["C7:N7", "O7:W7", "C8:D8", "E8:F8", "G8:H8", "I8:J8", "K8:L8", "M8:N8",
                "O8:P8", "Q8:R8", "S8:T8", "U8:V8"]:
        sh.merges.append(ref)
    sh.landscape = True
    return wb


def save_files(s: CalibSheet, dirs: list[str], today: dt.date) -> list[dict]:
    """`履歴保存`: 各保存先の yyyy.mm フォルダに yyyymm校正記録.xlsx を書く(同じ月は上書き)。"""
    results = []
    wb = to_workbook(s)
    for d in dirs:
        month_dir = os.path.join(d, today.strftime("%Y.%m"))
        path = os.path.join(month_dir, today.strftime("%Y%m") + "校正記録.xlsx")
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


def copy_sheet(s: CalibSheet) -> CalibSheet:
    return CalibSheet(copy.deepcopy(s.to_doc()))
