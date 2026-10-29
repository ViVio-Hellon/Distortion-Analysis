"""帳票(AIM実績)シートの手続き(VBA: 補助1 / 補助2 / UserForm1 CommandButton15・19 / UserForm3)。

VBA と同じ番地・同じ順番でシートを読み書きする。関数名の横の括弧は VBA の手続き名。
確認・入力(MsgBox / InputBox)は `Asker` を通す(答えがそろうまで保存しない)。

列(1始まり):
    A1 枚数 / B2 開始 / C3 終了 / D4 ﾛｯﾄ№ / E5 材質 / F6 調質 / G7 用途ｺｰﾄﾞ / H8 用途名 / I9〜K11 製造寸法
    L12 板厚min / M13 板厚max / N14 偏差 / O15 平均 / P16〜S19 板幅・板丈 / T20 対角線差 / U21 ﾗﾃﾗﾙﾎﾞｰ
    V22 幅反り / W23 丈反り / X24 ゲージ / Y25 フリー反り・欠陥名 / Z26・AA27 欠陥数 / AB28 判定 / AC29 梱包No
    AD30〜AQ43 各測定の判定(H/M/N) / AR44(1行目) LOTINFO(1) / AS45〜AZ52 時刻の境界 / BE57〜BI61 日付・時刻
"""
from __future__ import annotations

import datetime as dt
from dataclasses import dataclass, field
from typing import Any, Optional

from . import vba_compat as vc
from .sheet_model import (BLACK, Asker, Sheet, VbaRuntimeError, compare_literal, compare_variants, cstr, eq, rgb,
                          to_double_cell, vba_replace)

# 色(VBA の RGB)
BLUE_FILL = rgb(60, 130, 255)
BROWN = rgb(150, 100, 0)
RED = rgb(200, 0, 0)
RED_E = rgb(250, 0, 0)
DARK_RED = rgb(150, 0, 0)
MID_FILL = rgb(250, 200, 0)

HIDDEN_COLS = [2, 3, 7, 8, 9, 10, 11, 15]          # B:C, G:K, O:O
DEFAULT_HIGH_PRECISION = ("H162", "H191", "H241", "H242")

HEADERS = {
    1: "枚数", 2: "開始", 3: "終了", 4: "ﾛｯﾄ№", 5: "材質", 6: "調質", 7: "用途ｺｰﾄﾞ", 8: "用途名",
    9: "製造\n板厚", 10: "製造\n板幅", 11: "製造\n板丈", 12: "板厚\nmin", 13: "板厚\nmax", 14: "板厚\n偏差",
    15: "板厚\n平均", 16: "板幅\nmin", 17: "板幅\nmax", 18: "板丈\nmin", 19: "板丈\nmax", 20: "対角\n線差",
    21: "ﾗﾃﾗﾙﾎﾞｰ", 22: "幅反り", 23: "丈反り", 24: "ゲージ", 25: "フリー反り\n欠陥名", 26: "表面\n欠陥数",
    27: "裏面\n欠陥数", 28: "判定", 30: "板厚\nmin", 31: "板厚\nmax", 32: "板厚\n偏差", 33: "板幅\nmin",
    34: "板幅\nmax", 35: "板丈\nmin", 36: "板丈\nmax", 37: "対角線差", 38: "ﾗﾃﾗﾙﾎﾞｰ", 39: "幅反り",
    40: "丈反り", 41: "ゲージ", 42: "フリー反り\n欠陥名", 43: "表面\n欠陥", 58: "開始日付", 59: "終了日付",
    60: "開始時間", 61: "終了時間",
}

# データ書き込み: (帳票の列, ITAINFO の列, 書式)
DATA_COLS = [
    (14, 14, 2), (15, 16, 2), (16, 17, 1), (17, 19, 1), (18, 21, 1), (19, 23, 1), (20, 25, 1), (21, 27, 1),
    (22, 29, 2), (23, 31, 2), (24, 33, 2), (25, 35, 2), (26, 37, 3), (27, 38, 3),
    (30, 11, 3), (31, 13, 3), (32, 15, 2), (33, 18, 1), (34, 20, 1), (35, 22, 1), (36, 24, 1), (37, 26, 1),
    (38, 28, 1), (39, 30, 2), (40, 32, 2), (41, 34, 2), (42, 36, 2), (43, 39, 3),
]

JUDGE_HIGH = {"H": ("高精度", None, BLUE_FILL), "M": ("中精度", BROWN, None), "N": ("廃棄", RED, None),
              "S": ("廃棄(ｽﾎﾟｯﾄ)", RED, None), "K": ("ｽﾄｱ(製品)", None, None), "E": ("異常", RED_E, None),
              "G": ("廃棄(ｽﾄｱ)", RED, None)}
JUDGE_NORMAL = {"H": ("製品", None, None), "M": ("判定待ち", BROWN, None), "N": ("不良", RED, None),
                "S": ("廃棄(ｽﾎﾟｯﾄ)", RED, None), "K": ("ｽﾄｱ(製品)", None, None), "E": ("異常", RED_E, None),
                "G": ("廃棄(ｽﾄｱ)", RED, None)}


@dataclass
class Options:
    """UserForm1 の帳票まわりのオプション(既定は VBA のフォームの初期値)。"""
    force_high: bool = False          # OptionButton19(高精度品扱い)
    lot_convert: bool = True          # OptionButton7(ロットNo 変換 有)
    sort: bool = True                 # OptionButton9(並び替え 有)
    packing: bool = False             # OptionButton11(梱包枚数指定する)
    rounding: str = "as_is"           # OptionButton3 / 4 / 5: as_is / round / outward
    high_codes: tuple[str, ...] = DEFAULT_HIGH_PRECISION

    @classmethod
    def from_dict(cls, d: Optional[dict[str, Any]], high_codes: Optional[list[str]] = None) -> "Options":
        d = d or {}
        o = cls(
            force_high=bool(d.get("force_high", False)),
            lot_convert=bool(d.get("lot_convert", True)),
            sort=bool(d.get("sort", True)),
            packing=bool(d.get("packing", False)),
            rounding=str(d.get("rounding", "as_is")),
            high_codes=tuple(high_codes or DEFAULT_HIGH_PRECISION),
        )
        if o.packing:
            o.sort = True          # OptionButton11_Click: OptionButton9 = True
        if o.rounding not in ("as_is", "round", "outward"):
            raise ValueError("板厚の丸め方が正しくありません")
        return o

    def to_dict(self) -> dict[str, Any]:
        return {"force_high": self.force_high, "lot_convert": self.lot_convert, "sort": self.sort,
                "packing": self.packing, "rounding": self.rounding}


def new_form() -> dict[str, Any]:
    """UserForm3 の既定値(frx の値)。"""
    return {"H": ["0"] * 6, "M": ["0"] * 6, "N0": "0", "cb1": True, "cb2": True, "cb3": False,
            "rgb": ["255", "200", "200"], "lot_tmp": "", "temp_atu": "", "giji": False}


def fill_color(form: dict[str, Any]) -> str:
    r, g, b = (int(vc.to_double(x)) for x in form["rgb"])
    return rgb(r, g, b)


def end_row(ws: Sheet) -> int:
    return ws.end_up(1)


def is_high(ws: Sheet, opts: Options) -> bool:
    """`G2 = "H162" Or … Or OptionButton19`。"""
    return any(eq(ws.get(2, 7), code) for code in opts.high_codes) or opts.force_high


# ---------------------------------------------------------------------------
# 帳票出力(UserForm1.CommandButton15)
# ---------------------------------------------------------------------------


@dataclass
class LotInput:
    itainfo: list[list[Any]]           # ITAINFO読込3 のセル値(行ごと 40列、0 始まり)
    lotinfo: list[Any]                 # LOTINFO読込 / 読込3 のセル値(1..25 → 添字 0..24)
    label: str = ""

    def ita(self, i: int, b: int) -> str:
        """ITAINFO(i, b)(String 配列に入れた値)。i, b は 1 始まり。"""
        row = self.itainfo[i - 1]
        return cstr(row[b - 1]) if b - 1 < len(row) else ""

    def lot(self, b: int) -> str:
        """LOTINFO(b) / LOTINFO2(1, b)。b は 1 始まり。"""
        return cstr(self.lotinfo[b - 1]) if 0 < b <= len(self.lotinfo) else ""


def labels(ws: Sheet) -> None:
    """リストラベル記入"""
    for c, text in HEADERS.items():
        ws.set(1, c, text)


def write_data(ws: Sheet, li: LotInput, opts: Options) -> None:
    """データ書き込み"""
    n = ws.end_up(1) + 1
    high = li.lot(20) in opts.high_codes or opts.force_high
    for i in range(1, len(li.itainfo) + 1):
        ws.set(n, 1, vc.format_fixed(li.ita(i, 1), 0))
        ws.set(n, 2, vc.format_datetime_vba(li.ita(i, 8), "YYYY/mm/dd hh:mm"))
        ws.set(n, 3, vc.format_datetime_vba(li.ita(i, 9), "YYYY/mm/dd hh:mm"))
        ws.set(n, 4, li.lot(2))
        ws.set(n, 5, li.lot(9))
        ws.set(n, 6, li.lot(10))
        ws.set(n, 7, li.lot(20))
        ws.set(n, 8, li.lot(21))
        ws.set(n, 9, vc.format_fixed(li.lot(11), 2))
        ws.set(n, 10, vc.format_fixed(li.lot(12), 1))
        ws.set(n, 11, vc.format_fixed(li.lot(13), 1))
        mn, mx = li.ita(i, 10), li.ita(i, 12)
        if mn == "" or mx == "" or opts.rounding == "as_is":
            ws.set(n, 12, vc.format_fixed(mn, 3))
            ws.set(n, 13, vc.format_fixed(mx, 3))
        elif opts.rounding == "round":
            ws.set(n, 12, vc.format_fixed(vc.excel_round(vc.to_double(mn), 2), 2))
            ws.set(n, 13, vc.format_fixed(vc.excel_round(vc.to_double(mx), 2), 2))
        else:
            ws.set(n, 12, vc.format_fixed(vc.excel_rounddown(vc.to_double(mn), 2), 3))
            ws.set(n, 13, vc.format_fixed(vc.excel_roundup(vc.to_double(mx), 2), 3))
        for col, src, dec in DATA_COLS:
            ws.set(n, col, vc.format_fixed(li.ita(i, src), dec))
        table = JUDGE_HIGH if high else JUDGE_NORMAL
        text, color, fill = table.get(li.ita(i, 6), ("-", None, None))
        ws.set(n, 28, text)
        if fill:
            ws.fill(n, 28, fill)
        if color:
            ws.font_color(n, 28, color)
        ws.style(n, 28, al="c")
        n += 1


def _working_minutes(ws: Sheet, last: int) -> float:
    """作業時間(分)。最も早い開始〜最も遅い終了(帳票印刷設定・CalcWorkingTime)。

    利用者の指示で VBA から2点直した:
    - VBA は `Max/Min(B2, C最終行)` の2つのセルだけを見ていたため、並び替えの前後で値が変わった。
      2行目〜最終行の開始(B)・終了(C)すべての最大・最小にした(並び順によらない)。
    - VBA は時刻を Single で持つため約5.6分きざみでずれた(実際 2877 分 → 2874 分)。Double で計算する。
    """
    cells = [ws.get(r, c) for r in range(2, last + 1) for c in (2, 3)]
    vals = [v for v in cells if v is not None and not isinstance(v, (str, bool))]
    nums = [vc.to_serial(v) if not isinstance(v, (int, float)) else float(v) for v in vals]
    mx = max(nums) if nums else 0.0
    mn = min(nums) if nums else 0.0
    return (mx - mn) * 24 * 60


@dataclass
class Counts:
    a: int = 0
    b: int = 0
    c: int = 0
    d: int = 0
    e: int = 0
    f: int = 0
    o: int = 0
    p: int = 0
    q: int = 0
    R: int = 0
    ss: int = 0
    tt: int = 0
    g: int = 0
    h: int = 0


def _any_eq(ws: Sheet, i: int, cols: tuple[int, ...], text: str) -> bool:
    return any([eq(ws.get(i, c), text) for c in cols])


def count_rows(ws: Sheet, last: int) -> Counts:
    """CountAllRows(帳票印刷設定の集計も同じ)"""
    k = Counts()
    for i in range(2, last + 1):
        v = cstr(ws.get(i, 28))
        if v in ("高精度", "製品"):
            k.a += 1
        elif v in ("中精度", "判定待ち"):
            k.b += 1
            fa = _any_eq(ws, i, (30, 31), "M")
            fh = _any_eq(ws, i, (39, 40, 41), "M")
            if fa and fh:
                k.f += 1
            elif fa:
                k.d += 1
            elif fh:
                k.e += 1
        elif v in ("廃棄", "不良"):
            k.c += 1
            na = _any_eq(ws, i, (30, 31), "N")
            nh = _any_eq(ws, i, (39, 40, 41), "N")
            nw = _any_eq(ws, i, (33, 34), "N")
            nl = _any_eq(ws, i, (35, 36), "N")
            if na and nh:
                k.q += 1
            elif na:
                k.o += 1
            elif nh:
                k.p += 1
            elif nw and nl:
                k.g += 1
            elif nw:
                k.ss += 1
            elif nl:
                k.tt += 1
        elif v in ("NG(ｽﾎﾟｯﾄ)", "スポット", "廃棄(ｽﾎﾟｯﾄ)"):
            k.h += 1
            k.c += 1
    k.R = k.c - k.o - k.p - k.q - k.ss - k.tt - k.g - k.h
    return k


def _summary_rows(ws: Sheet, last: int, k: Counts, time1: float, high: bool) -> None:
    ws.set(last + 3, 4, "高精度" if high else "製品")
    ws.set(last + 4, 4, "中精度" if high else "判定待ち")
    ws.set(last + 3, 5, k.a)
    ws.set(last + 3, 6, "枚")
    ws.set(last + 4, 5, k.b)
    ws.set(last + 4, 6, "枚")
    ws.set(last + 5, 4, "廃棄")
    ws.set(last + 5, 5, k.c)
    ws.set(last + 5, 6, "枚")


def print_setup(ws: Sheet, li: LotInput, opts: Options, ask: Asker) -> None:
    """帳票印刷設定"""
    last = end_row(ws)
    time1 = _working_minutes(ws, last)
    k = count_rows(ws, last)
    high = is_high(ws, opts)
    _summary_rows(ws, last, k, time1, high)
    ws.set(last + 9, 4, "作業時間")
    ws.set(last + 9, 5, vc.format_fixed(time1, 0))
    ws.set(last + 9, 6, "分")
    rows = [(6, "板厚(minmax）", k.d), (7, "歪（巾丈ゲージ）", k.e), (8, "厚＆歪", k.f), (10, "厚公差外", k.o),
            (11, "歪公差外", k.p), (12, "厚＆歪公差外", k.q), (13, "外観異常", k.R)]
    for off, text, val in rows:
        ws.set(last + off, 4, text)
        ws.set(last + off, 5, val)
        ws.set(last + off, 6, "枚")
    if k.R > 0:
        ask.info("外観異常\n異常名称を記入してください")
    for off, text, val in [(14, "巾寸法外れ", k.ss), (15, "丈寸法外れ", k.tt), (16, "巾丈寸法外れ", k.g)]:
        ws.set(last + off, 4, text)
        ws.set(last + off, 5, val)
        ws.set(last + off, 6, "枚")
    ws.set(last + 17, 4, li.lot(15) + " " + li.lot(16))
    ws.set(last + 18, 4, li.lot(2))
    ws.set(1, 44, li.lot(1))
    ws.set(last + 20, 4, "廃棄(ｽﾎﾟｯﾄ)")
    ws.set(last + 20, 5, k.h)
    ws.set(last + 20, 6, "枚")
    # A1 から右へ続く見出しの範囲 × A 列の続く範囲に細罫線
    right = 1
    while ws.get(1, right + 1) is not None:
        right += 1
    down = ws.end_down(1, 1)
    if down <= 1048576 and down >= 1:
        ws.borders(1, 1, min(down, last + 21), right, "t", "t")
    ws.page.update({
        "print_area": [1, 1, last + 5, 29], "landscape": True, "fit": True,
        "header_left": "AIM実績", "header_right": "&D  印刷　",
        "margins": {"left": 0.7, "right": 0.7, "top": 0.5, "bottom": 0.3, "header": 0.3, "footer": 0.3},
        "row_height": 20, "row1_height": 30,
    })
    for c in range(1, 62):
        ws.style(1, c, al="c")


def lot_number_change(ws: Sheet, ask: Asker) -> None:
    """ロットナンバー変更"""
    last = end_row(ws)
    h = m = n = 0
    for i in range(2, last + 1):
        if eq(ws.get(i, 28), "高精度"):
            h += 1
        elif eq(ws.get(i, 28), "中精度"):
            m += 1
        elif eq(ws.get(i, 28), "廃棄"):
            n += 1
    flag = 0
    if m > 0 and n > 0 and h > 0:
        flag = 0
    elif m == 0 and n == 0 and h > 0:
        flag = 1
    elif h == 0 and n == 0 and m > 0:
        flag = 2
    elif h == 0 and m == 0 and n > 0:
        flag = 3
    elif n == 0 and h > 0 and m > 0:
        flag = 4
    elif m == 0 and h > 0 and n > 0:
        flag = 5
    elif h == 0 and m > 0 and n > 0:
        flag = 6

    def d(i: int) -> str:
        return cstr(ws.get(i, 4))

    def as_integer(text: str) -> int:
        """`x = Mid(…, 7, 1)`: x はグローバルの Integer なので数字以外はエラー13。"""
        if text == "" or not vc.is_numeric(text):
            raise VbaRuntimeError(13, f"型が一致しません(ロットNo の7桁目「{text}」を数値にできません)")
        return vc.cint(vc.to_double(text))

    for i in range(2, last + 1):
        if not vc.is_numeric(d(i)[7:8]):
            ws.set(i, 4, d(i)[:7])
            if vc.is_numeric(d(i)[:7]):
                pass
            elif not vc.is_numeric(d(i)[2:3]):
                pass
            else:
                judge = ws.get(i, 28)
                if vc.is_numeric(d(i)[5:7]):
                    if eq(judge, "高精度"):
                        if flag in (0, 1, 4, 5):
                            ws.set(i, 4, d(i)[:6] + "1")
                    elif eq(judge, "中精度"):
                        if flag in (0, 2, 4, 6):
                            ws.set(i, 4, d(i)[:6] + "2")
                    elif eq(judge, "廃棄"):
                        if flag == 5:
                            ws.set(i, 4, d(i)[:6] + "1")
                        elif flag == 3:
                            ws.set(i, 4, d(i)[:7])
                        elif flag in (6, 0):
                            ws.set(i, 4, d(i)[:6] + "2")
                x = as_integer(d(i)[6:7])
                if not vc.is_numeric(d(i)[5:7]):
                    if eq(judge, "高精度"):
                        ws.set(i, 4, d(i)[:6] + str(x))
                    elif eq(judge, "中精度"):
                        if flag in (0, 4):
                            ws.set(i, 4, d(i)[:6] + str(x + 1))
                        elif flag in (2, 6):
                            ws.set(i, 4, d(i)[:6] + str(x))
                    elif eq(judge, "廃棄"):
                        if flag in (3, 5, 6):
                            ws.set(i, 4, d(i)[:6] + str(x))
                        elif flag == 0:
                            ws.set(i, 4, d(i)[:6] + str(x + 1))
        else:
            ask.info("8桁目に数字があります")
            ws.set(i, 4, d(i)[:7])


def time_ranges(ws: Sheet, now: dt.datetime) -> None:
    """時間(SetTimeRanges / CopyTimeAndDateFormats / AdjustNightShiftDates)"""
    today = now.date()
    base = today - dt.timedelta(days=1) if 0 <= now.hour <= 7 else today
    base_text = f"{base.year:04d}/{base.month:02d}/{base.day:02d}"
    for i, t in enumerate(["7:00", "18:59", "19:00", "22:50", "0:00", "7:00", "23:59", "14:59"]):
        ws.set(1, 45 + i, f"{base_text} {t}")
    for i, t in enumerate(["12:00", "12:49", "18:00", "18:49", "2:00", "2:49"]):
        ws.set(5, 45 + i, f"{base_text} {t}")
    for c in range(45, 53):
        ws.set(2, c, vc.format_datetime_vba(ws.get(1, c), "h:mm"))
        ws.set(3, c, vc.format_datetime_vba(ws.get(1, c), "yyyy/m/d"))
    for c in range(45, 51):
        ws.set(6, c, vc.format_datetime_vba(ws.get(5, c), "h:mm"))
    last = end_row(ws)
    for i in range(2, last + 1):
        start = cstr(ws.get(i, 2)).strip()
        end = cstr(ws.get(i, 3)).strip()
        ws.set(i, 58, _fmt_date_text(start, "yyyy/m/d"))
        ws.set(i, 59, _fmt_date_text(end, "yyyy/m/d"))
        ws.set(i, 60, _fmt_date_text(start, "h:mm"))
        ws.set(i, 61, _fmt_date_text(end, "h:mm"))
        if start == "" or end == "" or cstr(ws.get(i, 58)) == "" or cstr(ws.get(i, 59)) == "":
            continue
        lo, hi = ws.get(2, 49), ws.get(2, 45)
        if compare_variants(ws.get(i, 60), lo) >= 0 and compare_variants(ws.get(i, 60), hi) <= 0:
            ws.set(i, 58, vc.format_datetime_vba(_minus_day(ws.get(i, 58)), "yyyy/m/d"))
            ws.set(i, 57, "夜勤日付処理")
            ws.font_color(i, 58, RED)
        if compare_variants(ws.get(i, 61), lo) >= 0 and compare_variants(ws.get(i, 61), hi) <= 0:
            ws.set(i, 59, vc.format_datetime_vba(_minus_day(ws.get(i, 59)), "yyyy/m/d"))
            ws.set(i, 57, "夜勤日付処理")
            ws.font_color(i, 59, RED)
    ws.column_style(45, 61, sz=10)


def _fmt_date_text(text: str, fmt: str) -> str:
    """`Format(文字列, 書式)`: 日付として読めれば書式化、読めなければそのまま。"""
    if text == "":
        return ""
    d = vc.parse_vba_datetime(text)
    return vc.format_datetime_vba(d, fmt) if d else text


def _minus_day(v: Any) -> dt.datetime:
    d = vc.parse_vba_datetime(v)
    if d is None:
        raise VbaRuntimeError(13, "型が一致しません(日付ではありません)")
    return d - dt.timedelta(days=1)


# BE〜BI(夜勤日付処理・開始/終了の日付と時刻)は VBA の並び替え範囲(A:AQ)の外で、行と一緒に動かず
# 別の板の行に残っていた。利用者の指示で、並び替えのとき A:AQ と同じ並びで動かす。
TIME_COLS = (57, 61)


def sort_by_judgement(ws: Sheet) -> None:
    """並び替え: A1:AQ79 を AB 列昇順(ふりがな順)。BE〜BI も一緒に動かす(修正)。"""
    ws.sort_rows(1, 1, 79, 43, key_col=28, also=[TIME_COLS])


def sort_by_number_desc(ws: Sheet) -> None:
    """並び替え2: A1:AQ60 を A 列降順。BE〜BI も一緒に動かす(修正)。"""
    ws.sort_rows(1, 1, 60, 43, key_col=1, descending=True, also=[TIME_COLS])


def sampling(ws: Sheet, last: int) -> None:
    """抜取り検査"""
    a = 0
    for i in range(2, last + 1):
        j = ws.get(i, 28)
        excluded = [eq(j, t) for t in ("廃棄", "不良", "ｽﾎﾟｯﾄ", "廃棄(ｽﾎﾟｯﾄ)", "スポット")]
        if not any(excluded):
            if eq(ws.get(i, 22), ""):
                a += 1
    ws.set(last + 19, 4, "抜取り検査")
    ws.set(last + 19, 5, a)
    ws.set(last + 19, 6, "枚")
    ws.style(last + 19, 4, sz=10)
    ws.style(last + 19, 6, sz=10)


def secured(ws: Sheet, last: int) -> None:
    """必要量確保"""
    a = 0
    for i in range(2, last + 1):
        g = lambda c, t: eq(ws.get(i, c), t)  # noqa: E731
        first = all([g(28, "中精度"), g(30, "H"), g(31, "H"), g(39, "H"), g(40, "H"), g(41, "H")])
        if first:
            a += 1
        elif all([g(28, "中精度"), g(30, "H"), g(31, "H"), g(39, ""), g(40, ""), g(41, "")]):
            a += 1
        ws.set(last + 21, 4, "確保後検査")
        ws.set(last + 21, 5, a)
        ws.set(last + 21, 6, "枚")
        ws.style(last + 21, 4, sz=10)
        ws.style(last + 21, 6, sz=10)


def warp_fix(ws: Sheet, last: int, ask: Asker) -> None:
    """歪値修正(幅反り → 丈反りの順)"""
    for col, name, judge_col in ((22, "巾", 39), (23, "丈", 40)):
        for i in range(2, last + 1):
            if compare_literal(ws.get(i, col), 5) >= 0:
                q = (f"{cstr(ws.get(i, 1))}枚目の{name}歪値が{cstr(ws.get(i, col))}あります\n"
                     "歪の測定結果はピッキングのずれによるものですか？")
                if ask.yes_no(q):
                    if not eq(ws.get(i, col), ""):
                        score = ask.input(f"{cstr(ws.get(i, 1))}枚目　正値入力")
                        if score == "" or score == " ":
                            pass
                        else:
                            ws.set(i, col, score)
                            if eq(ws.get(i, 28), "中精度"):
                                ws.set(i, judge_col, "M")
                            elif eq(ws.get(i, 28), "高精度"):
                                ws.set(i, judge_col, "H")


def appearance(ws: Sheet, last: int, ask: Asker) -> None:
    """外観異常(Y 列が空の廃棄・不良に異常名を入れる)"""
    for i in range(2, last + 1):
        if eq(ws.get(i, 28), "廃棄") or eq(ws.get(i, 28), "不良"):
            y = ws.get(i, 25)
            # VBA は `Y = False` で文字の異常名と比べて実行時エラー13で止まっていた(2回目の再カウント)。
            # 利用者の指示で、異常名が入っていれば聞かずに飛ばす。
            if _blank_y(y):
                if all([not eq(ws.get(i, c), "N") for c in (30, 31, 33, 34, 35, 36, 39, 40, 41)]):
                    score = ask.input(f"{cstr(ws.get(i, 1))}枚目　外観異常名入力")
                    ws.set(i, 25, score)


def _blank_y(y: Any) -> bool:
    """`Y = "" Or Y = " " Or Y = False`(文字の異常名なら False。VBA のようにエラーにしない)。"""
    if eq(y, "") or eq(y, " "):
        return True
    try:
        return eq(y, False)
    except VbaRuntimeError:
        return False


# NG公差外チェックで書き換える判定語(語ごと。ほかの語 ｽﾄｱ(製品)・廃棄(ｽﾎﾟｯﾄ)・異常 などはそのまま)
NG_WORDS = {"高精度": "廃棄", "中精度": "廃棄", "製品": "不良", "判定待ち": "不良"}
# 高精度外れで中精度に書き換える判定語
MID_WORDS = ("高精度", "廃棄", "製品", "判定待ち")


# --- 公差外のマーク -----------------------------------------------------------


def _y_column(ws: Sheet) -> None:
    ws.column_style(25, 25, sz=9, al="c")


def _diag(ws: Sheet, r: int, c: int) -> None:
    """斜線(右上がり + そのセルの四辺を細線)"""
    ws.diagonal(r, c, True)
    for side in "ltrb":
        ws.edge(r, c, side, "t")


def tolerance_fill(ws: Sheet, form: dict[str, Any]) -> None:
    """公差外塗りつぶし"""
    last = end_row(ws)
    use_fill = bool(form["cb2"])
    color = fill_color(form) if use_fill else None
    _y_column(ws)

    def paint(r: int, c: int) -> None:
        ws.font_color(r, c, RED)
        if use_fill:
            ws.fill(r, c, color)

    def write(r: int, c: int, text: str) -> None:
        ws.set(r, c, text)
        paint(r, c)

    for i in range(2, last + 1):
        if eq(ws.get(i, 28), "廃棄") or eq(ws.get(i, 28), "不良"):
            fa = _any_eq(ws, i, (30, 31), "N")
            fh = _any_eq(ws, i, (39, 40), "N")
            for src, dst in zip((33, 34, 35, 36), (16, 17, 18, 19)):
                if eq(ws.get(i, src), "N"):
                    paint(i, dst)
                    _diag(ws, i, dst)
                    write(i, 25, "寸法公差外")
                    break
            if eq(ws.get(i, 30), "N"):
                paint(i, 12)
                _diag(ws, i, 12)
                write(i, 25, "板厚公差外")
            elif eq(ws.get(i, 31), "N"):
                paint(i, 13)
                _diag(ws, i, 13)
                write(i, 25, "板厚公差外")
            for src, dst in zip((39, 40, 41), (22, 23, 24)):
                if eq(ws.get(i, src), "N"):
                    paint(i, dst)
                    _diag(ws, i, dst)
                    write(i, 25, "歪公差外")
                    break
            if fa and fh:
                write(i, 25, "厚・歪公差外")


def ng_check(ws: Sheet, form: dict[str, Any], ask: Asker) -> bool:
    """NG公差外チェック(UserForm3.CommandButton9)。いいえなら False。"""
    last = end_row(ws)
    _y_column(ws)
    if not ask.yes_no("判定を書き換えますか？\n測定値がNGの時\n判定を廃棄に書き換えます"):
        return False
    use_fill = bool(form["cb2"])
    color = fill_color(form) if use_fill else None

    def fmt(i: int, c: int) -> None:
        ws.font_color(i, c, RED)
        if use_fill:
            ws.fill(i, c, color)
        _diag(ws, i, c)

    def judgment(i: int, text: str) -> None:
        ws.set(i, 25, text)
        ws.font_color(i, 25, RED)
        if use_fill:
            ws.fill(i, 25, color)

    # 利用者の指示で VBA から2点直した:
    # - VBA は判定語の一部を置き換えたため「ｽﾄｱ(不良)」など集計に入らない語ができた → 語ごと置き換える
    # - VBA は板厚だけ・歪だけ N のときは判定を書き換えなかった(両方 N でも色付けが外れていると書き換えない)
    #   → 板厚・歪・寸法のどれかが N なら書き換える(確認の文「測定値がNGの時 判定を廃棄に書き換えます」どおり)
    def replace(i: int) -> None:
        ws.set(i, 28, NG_WORDS.get(cstr(ws.get(i, 28)), ws.get(i, 28)))
        ws.font_color(i, 28, RED)

    for i in range(2, last + 1):
        wa = _any_eq(ws, i, (30, 31), "N")
        hz = _any_eq(ws, i, (39, 40), "N")
        ng = False
        if _any_eq(ws, i, (33, 34, 35, 36), "N"):
            col = next((dst for src, dst in zip((33, 34, 35, 36), (16, 17, 18, 19)) if eq(ws.get(i, src), "N")), 0)
            fmt(i, col)
            judgment(i, "寸法公差外")
            ng = True
        for src, dst, text in ((30, 12, "板厚公差外"), (31, 13, "板厚公差外"), (39, 22, "歪公差外"),
                               (40, 23, "歪公差外"), (41, 24, "歪公差外")):
            if eq(ws.get(i, src), "N"):
                fmt(i, dst)
                judgment(i, text)
                ng = True
        if wa and hz:
            judgment(i, "厚・歪公差外")
        if ng:
            replace(i)
    return True


def mid_precision(ws: Sheet, form: dict[str, Any], ask: Asker) -> bool:
    """高精度外れ(UserForm3.CommandButton6)。いいえなら False。"""
    last = end_row(ws)
    _y_column(ws)
    if not ask.yes_no("判定を書き換えますか？\n測定値が中精度公差内の時\n判定を中精度に書き換えます"):
        return False

    # VBA は判定語の一部を置き換えたため「中精度(ｽﾎﾟｯﾄ)」「ｽﾄｱ(中精度)」ができた → 語ごと置き換える(利用者の指示)
    def replace(i: int) -> None:
        if cstr(ws.get(i, 28)) in MID_WORDS:
            ws.set(i, 28, "中精度")
        ws.font_color(i, 28, BROWN)

    for i in range(2, last + 1):
        fa = _any_eq(ws, i, (30, 31), "M")
        fh = _any_eq(ws, i, (39, 40, 41), "M")
        for src, dst, text in ((30, 12, "厚公差外"), (31, 13, "厚公差外"), (39, 22, "歪公差外"),
                               (40, 23, "歪公差外"), (41, 24, "歪公差外")):
            if eq(ws.get(i, src), "M"):
                if form["cb2"]:
                    ws.fill(i, dst, MID_FILL)
                ws.set(i, 25, text)
                replace(i)
        if fa and fh:
            ws.set(i, 25, "厚・歪公差外")
            replace(i)
    return True


# 板厚補正値シートの「高精度板厚(mm) / 公差(mm)」の表(8〜12 は範囲。表に無い板厚は ±0.5% の式)
HIGH_TOLERANCE = {15: 0.08, 16: 0.08, 18: 0.09, 20: 0.10, 22: 0.10, 25: 0.12, 30: 0.15}


def high_tolerance_check(ws: Sheet) -> dict[str, float]:
    """高精度公差チェック(UserForm3.CommandButton13)"""
    last = end_row(ws)
    haba_k, take_k = 0.3, 0.4
    t = vc.vba_val(ws.get(2, 9))
    haba_t, take_t = (1.8, 2.0) if t == 40 else (0.6, 0.7)
    k_min = vc.excel_rounddown(t - t * 0.005, 2)
    k_max = vc.excel_roundup(t + t * 0.005, 2)
    t_min = vc.excel_rounddown(t - t * 0.01, 2)
    t_max = vc.excel_roundup(t + t * 0.01, 2)
    # 高精度の板厚公差は板厚補正値シートの表に合わせる(利用者の指示で修正)。VBA の式は 8・12mm だけを
    # ±0.05 にしていたため、表で ±0.05 の 9〜11mm が ±0.5% の切り上げ(11mm は ±0.06)になっていた。
    k_tol = HIGH_TOLERANCE.get(t)
    if k_tol is None and 8 <= t <= 12:
        k_tol = 0.05
    if k_tol is not None:
        k_min, k_max = t - k_tol, t + k_tol
    if t in (8, 9, 10, 12):
        t_min, t_max = t - 0.1, t + 0.1
    elif t == 13:
        t_min, t_max = t - 0.13, t + 0.13
    elif t in (15, 16, 18, 20, 22):
        t_min, t_max = t - 0.15, t + 0.15
    elif t in (25, 28, 30):
        t_min, t_max = t - 0.2, t + 0.2
    for i in range(2, last + 1):
        w = to_double_cell(ws.get(i, 22))
        ln = to_double_cell(ws.get(i, 23))
        mn = to_double_cell(ws.get(i, 12))
        mx = to_double_cell(ws.get(i, 13))
        ws.set(i, 39, "H" if w <= haba_k else ("M" if w <= haba_t else "N"))
        ws.font_color(i, 39, RED)
        ws.set(i, 40, "H" if ln < take_k else ("M" if ln <= take_t else "N"))
        ws.font_color(i, 40, RED)
        ws.set(i, 30, "H" if mn >= k_min else ("M" if mn >= t_min else "N"))
        ws.font_color(i, 30, RED)
        ws.set(i, 31, "H" if mx <= k_max else ("M" if mx <= t_max else "N"))
        ws.font_color(i, 31, RED)
        codes = [cstr(ws.get(i, c)) for c in (30, 31, 39, 40)]
        if "N" in codes:
            ws.set(i, 28, "廃棄")
            ws.font_color(i, 28, RED)
        elif all(c == "H" for c in codes):
            ws.set(i, 28, "高精度")
            ws.fill(i, 28, BLUE_FILL)
        else:
            ws.set(i, 28, "中精度")
            ws.font_color(i, 28, BROWN)
    ws.set(last + 3, 12, k_min)
    ws.set(last + 3, 13, "～" + vc.vba_str_num(k_max))
    ws.set(last + 4, 12, t_min)
    ws.set(last + 4, 13, "～" + vc.vba_str_num(t_max))
    ws.set(2, 7, "H191")
    ws.set(last + 3, 4, "高精度")
    ws.set(last + 4, 4, "中精度")
    ws.font_color(last + 4, 4, BROWN)
    ws.set(last + 4, 6, "枚")
    return {"k_min": k_min, "k_max": k_max, "t_min": t_min, "t_max": t_max}


def stack_up(ws: Sheet) -> None:
    """UserForm3.CommandButton7: 判定待ち→製品、中精度→高精度(文字色は黒)"""
    last = end_row(ws)
    for i in range(2, last + 1):
        if eq(ws.get(i, 28), "判定待ち"):
            ws.set(i, 28, vba_replace(ws.get(i, 28), "判定待ち", "製品"))
            ws.font_color(i, 28, BLACK)
        if eq(ws.get(i, 28), "中精度"):
            ws.set(i, 28, vba_replace(ws.get(i, 28), "中精度", "高精度"))
            ws.font_color(i, 28, BLACK)


# --- 再カウント ---------------------------------------------------------------


def recount(ws: Sheet, opts: Options, now: dt.datetime, ask: Asker) -> None:
    """再カウント(集計 → 外観異常 → 歪値修正 → 抜取り → 時間 → 必要量確保)"""
    last = end_row(ws)
    time1 = _working_minutes(ws, last)
    k = count_rows(ws, last)
    # OutputCounts
    ws.column_style(4, 27, fc=None)
    high = is_high(ws, opts)
    ws.set(last + 3, 4, "高精度" if high else "製品")
    ws.set(last + 4, 4, "中精度" if high else "判定待ち")
    ws.font_color(last + 4, 4, BROWN)
    ws.set(last + 4, 6, "枚")
    ws.set(last + 3, 5, k.a)
    ws.set(last + 3, 6, "枚")
    ws.set(last + 5, 4, "廃棄")
    ws.font_color(last + 5, 4, RED)
    ws.set(last + 5, 5, k.c)
    ws.set(last + 5, 6, "枚")
    names = ["板厚(minmax）", "歪（巾丈ゲージ）", "厚＆歪", "厚公差外", "歪公差外", "厚＆歪公差外",
             "外観異常", "巾寸法外れ", "丈寸法外れ", "巾丈寸法外れ"]
    vals = [k.d, k.e, k.f, k.o, k.p, k.q, k.R, k.ss, k.tt, k.g]
    for i in range(3):
        ws.set(last + 6 + i, 4, names[i])
        ws.set(last + 6 + i, 5, vals[i])
        ws.set(last + 6 + i, 6, "枚")
    for i in range(3, 10):
        ws.set(last + 7 + i, 4, names[i])
        ws.set(last + 7 + i, 5, vals[i])
        ws.set(last + 7 + i, 6, "枚")
    for i in range(4):
        ws.font_color(last + 6 + i, 4, BROWN)
    for i in range(7):
        ws.font_color(last + 10 + i, 4, DARK_RED)
    ws.set(last + 9, 4, "作業時間")
    ws.set(last + 9, 5, vc.format_fixed(time1, 0))
    ws.set(last + 9, 6, "分")
    ws.font_color(last + 9, 4, BLACK)
    ws.set(last + 20, 4, "廃棄(ｽﾎﾟｯﾄ)")
    ws.set(last + 20, 5, k.h)
    ws.set(last + 20, 6, "枚")
    # FormatOutput
    for r in range(3, 21):
        ws.style(last + r, 4, sz=10)
        ws.style(last + r, 6, sz=10)
    # SetupPage
    ws.page.update({
        "print_area": [1, 1, ws.end_up(1) + 5, 29], "header_left": "AIM実績", "header_right": "&D  印刷",
        "margins": {"left": 0.0, "right": 0.0, "top": 0.5, "bottom": 0.3, "header": 0.3, "footer": 0.3},
        "landscape": True, "fit": True, "row1_height": 30,
    })
    for c in range(1, 62):
        ws.style(1, c, al="c")
    appearance(ws, last, ask)
    warp_fix(ws, last, ask)
    sampling(ws, last)
    time_ranges(ws, now)
    secured(ws, last)


# --- 梱包(UserForm3) ----------------------------------------------------------


def form_initialize(ws: Sheet, form: Optional[dict[str, Any]] = None) -> dict[str, Any]:
    """UserForm_Initialize(枚数・親ロットNo・現帳票の板厚)"""
    f = form or new_form()
    last = ws.end_down(1, 1)
    f["H"][0] = cstr(ws.get(last + 3, 5))
    f["M"][0] = cstr(ws.get(last + 4, 5))
    f["N0"] = cstr(ws.get(last + 5, 5))
    f["lot_tmp"] = cstr(ws.get(2, 4))[:6] + "0"
    f["temp_atu"] = "現帳票:" + cstr(ws.get(2, 9)) + "mm"
    return f


def form_counts(ws: Sheet, form: dict[str, Any], last_block: int) -> None:
    """`UserForm3.H0 = 帳票 E(LastRow+3)` など(H1〜H5 はそのまま)。"""
    form["H"][0] = cstr(ws.get(last_block + 3, 5))
    form["M"][0] = cstr(ws.get(last_block + 4, 5))
    form["N0"] = cstr(ws.get(last_block + 5, 5))


def _cap(v: str) -> float:
    if not vc.is_numeric(v) or v == "":
        raise VbaRuntimeError(13, f"型が一致しません(枚数「{v}」)")
    return vc.to_double(v)


def spin(form: dict[str, Any], group: str, k: int, up: bool) -> None:
    """SpinButton: group "H"/"M"、k=1..5。"""
    caps = form[group]
    ge1 = lambda j: _cap(caps[j]) >= 1  # noqa: E731
    if up:
        ok = ge1(0) if k == 1 else all([ge1(0), ge1(k - 1)])
        if ok:
            caps[0] = vc.vba_str_num(_cap(caps[0]) - 1)
            caps[k] = vc.vba_str_num(_cap(caps[k]) + 1)
    else:
        if k < 5:
            blocked = all([_cap(caps[k]) == 1, ge1(k + 1)])
            if blocked:
                return
        if ge1(k):
            caps[0] = vc.vba_str_num(_cap(caps[0]) + 1)
            caps[k] = vc.vba_str_num(_cap(caps[k]) - 1)


def thick_border(ws: Sheet, r1: int, r2: int) -> None:
    """太枠線記入(A:AB の外枠を中太、内側を細線、斜線なし)"""
    for r in range(r1, r2 + 1):
        for c in range(1, 29):
            ws.diagonal(r, c, False)
    ws.borders(r1, 1, r2, 28, "m", "t")


def emphasize(ws: Sheet, x: int, a: int, form: dict[str, Any]) -> None:
    """強調表示(梱包内の 板厚min最小・板厚max最大・板幅min最小・板幅max最大・板丈min最小・板丈max最大)"""
    cols = [12, 13, 16, 17, 18, 19]
    mm: list[Any] = [ws.get(x, c) for c in cols]
    rows = [x] * 6
    for b in range(6):
        for y in range(1, a + 1):
            v = ws.get(x + y - 1, cols[b])
            if b % 2 == 0:
                if compare_variants(mm[b], v) >= 0 and not eq(v, ""):
                    mm[b] = v
                    rows[b] = x + y - 1
                elif all([eq(v, ""), eq(mm[b], "")]):
                    mm[b] = 1000000
            else:
                if compare_variants(mm[b], v) <= 0:
                    mm[b] = v
                    rows[b] = x + y - 1
    last = end_row(ws)
    for b in range(6):
        for z in range(3, 8):
            if form["cb1"]:
                ws.style(rows[b], cols[b], u=True)
            if form["cb2"]:
                ws.fill(rows[b], cols[b], fill_color(form))
            if form["cb3"]:
                ws.set(last + z, cols[b], mm[b])


def pack_confirm(ws: Sheet, form: dict[str, Any], ask: Asker) -> None:
    """梱包確定(UserForm3.CommandButton1)"""
    x = 2
    for group in ("H", "M"):
        caps = form[group]
        if caps[0] == "0":
            for i in range(5, 0, -1):
                a = vc.cint(_cap(caps[i]))
                if a != 0:
                    thick_border(ws, x, x + a - 1)
                    emphasize(ws, x, a, form)
                    r = x + a - 1
                    if group == "H":
                        ws.edge(r, 29, "b", "m")
                        ws.set(r, 29, f"[No.{i}]")
                        ws.style(r, 29, b=True, sz=9)
                    else:
                        ws.edge(r, 29, "b", "t")
                        ws.set(r, 29, f"[No.{i}]")
                        ws.font_color(r, 29, BROWN)
                        ws.style(r, 29, sz=10)
                    x += a
                if group == "M":
                    ws.column_style(29, 29, al="c")
        else:
            ask.info("高精度が余っています。" if group == "H" else "中精度が余っています。")
            if group == "H":
                # VBA は高精度の行を飛ばさず、中精度の梱包枠が高精度の行に重なっていた(利用者の指示で修正)。
                # 高精度の全枚数(余り+各梱包)の行を飛ばしてから中精度を振り分ける。
                x += sum(vc.cint(_cap(c)) for c in caps[:6])


def border_reset(ws: Sheet) -> None:
    """枠線リセット(UserForm3.CommandButton2: A2:AB最終行)"""
    last = end_row(ws)
    for r in range(2, last + 1):
        for c in range(1, 29):
            ws.fill(r, c, None)
            ws.style(r, c, u=None)
            ws.diagonal(r, c, False)
    ws.borders(2, 1, last, 28, "t", "t")
    ws.clear_column(29)
    for i in range(2, ws.end_up(25) + 1):
        y = ws.get(i, 25)
        for text in ("板厚公差外", "厚公差外", "歪公差外", "寸法公差外", "厚・歪公差外"):
            if eq(y, text):
                ws.set(i, 25, vba_replace(y, text, ""))
                break
    ws.column_style(1, 27, fc=None)


def packing_sort(ws: Sheet, ask: Asker) -> bool:
    """UserForm3.CommandButton4(並び替え2 → 並び替え)"""
    if ask.yes_no("選別じゃなくて梱包なの？"):
        sort_by_number_desc(ws)
        sort_by_judgement(ws)
        return True
    ask.info("何押してんだよ")
    return False


# ---------------------------------------------------------------------------
# まとめ
# ---------------------------------------------------------------------------


@dataclass
class BuildResult:
    sheet: Sheet
    form: dict[str, Any]
    show_packing: bool
    notices: list[str] = field(default_factory=list)


def build_report(li: LotInput, opts: Options, now: dt.datetime, ask: Asker) -> BuildResult:
    """帳票出力(UserForm1.CommandButton15)"""
    ws = Sheet("帳票")
    labels(ws)
    write_data(ws, li, opts)
    print_setup(ws, li, opts, ask)
    last = end_row(ws)
    # 全列 AutoFit、文字サイズ 12、HGPｺﾞｼｯｸM、B:C,G:K,O 非表示
    ws.base = {"sz": 12, "font": "HGPｺﾞｼｯｸM"}
    for f in ws.fmt.values():
        f.pop("sz", None)
    ws.hidden_cols = set(HIDDEN_COLS)
    if opts.lot_convert:
        lot_number_change(ws, ask)
    time_ranges(ws, now)
    if opts.sort:
        sort_by_judgement(ws)
    sampling(ws, last)
    # 公差外塗りつぶし(ここで UserForm3 が読み込まれ、初期値になる)
    form = form_initialize(ws)
    tolerance_fill(ws, form)
    secured(ws, last)
    warp_fix(ws, last, ask)
    return BuildResult(ws, form, opts.packing, ask.notices)


def clear_below(ws: Sheet, start: int) -> None:
    """最終行の下2行(A:AB)の値を消す(再カウント前の決まりの処理)。"""
    ws.clear_contents(start, 1, start + 1, 28)
