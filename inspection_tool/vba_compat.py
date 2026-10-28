"""VBA / Excel と同じ結果を出すための小さな部品。

VBA版の数値はすべて Excel のセルと VBA の型規則を通っていた。Python の
float と素直な丸めで書くと、次のような所で VBA と1桁ずれる:

- `Dim x As Single` に入れた値は 32bit 浮動小数で丸まる(作業時間が約5.6分刻み)
- `Format$(x, "0.000")` は四捨五入(0.5 は 0 から遠い方へ)。VBA の `Round` は銀行丸め
- `Application.RoundUp / RoundDown / Round` は Excel 関数で、15桁に丸めてから処理する
- 文字列をセルへ入れると Excel が数値・日付に変換する("12.00"→12, "04103685"→4103685)

ここの関数は、それぞれ VBA のどの書き方に対応するかを docstring に書く。
業務ロジックはこの部品だけを使い、丸め方を各所で独自に書かない。
"""
from __future__ import annotations

import datetime as dt
import math
import re
import struct
from decimal import ROUND_DOWN, ROUND_HALF_UP, ROUND_UP, Decimal, InvalidOperation
from typing import Any, Optional, Union

Number = Union[int, float]

EXCEL_EPOCH = dt.datetime(1899, 12, 30)

# --------------------------------------------------------------------------
# 型
# --------------------------------------------------------------------------


def f32(x: Number) -> float:
    """VBA `Single` に代入したときの値(32bit 浮動小数へ丸める)。"""
    return struct.unpack("<f", struct.pack("<f", float(x)))[0]


def cint(x: Number) -> int:
    """VBA `CInt` / `CLng`(暗黙の整数化を含む)。0.5 は偶数へ丸める(銀行丸め)。"""
    return int(round(float(x)))


def _dec15(x: Number) -> Decimal:
    """Double を有効15桁の10進に直す(VBA の Format・Excel 関数の内部と同じ扱い)。"""
    f = float(x)
    if math.isnan(f) or math.isinf(f):
        raise ValueError(f"数値ではありません: {x!r}")
    return Decimal(format(f, ".15g"))


# --------------------------------------------------------------------------
# 文字列 → 数値
# --------------------------------------------------------------------------

_VAL_RE = re.compile(r"^[ \t\r\n]*([+-]?)[ \t]*(\d*)(?:\.(\d*))?(?:[eEdD]([+-]?\d+))?")
_NUMERIC_RE = re.compile(r"^\s*[+-]?(?:\d+(?:,\d{3})*(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?\s*$")


def vba_val(s: Any) -> float:
    """VBA `Val()`。先頭から数値として読める所までを読む。読めなければ 0。

    `Val("12.00mm")` = 12、`Val("")` = 0、`Val(" 1 2")` は空白を飛ばして 12。
    """
    if s is None:
        return 0.0
    if isinstance(s, bool):
        return -1.0 if s else 0.0
    if isinstance(s, (int, float)):
        return float(s)
    text = str(s).replace(" ", "").replace("\t", "")
    m = _VAL_RE.match(text)
    if not m:
        return 0.0
    sign, ip, fp, ex = m.groups()
    if not ip and not fp:
        return 0.0
    num = f"{sign}{ip or '0'}.{fp or '0'}"
    if ex:
        num += f"e{ex}"
    try:
        return float(num)
    except ValueError:
        return 0.0


def is_numeric(s: Any) -> bool:
    """VBA `IsNumeric()`(この業務で出てくる範囲: 符号・小数・桁区切り・指数)。"""
    if s is None:
        return True  # IsNumeric(Empty) = True
    if isinstance(s, bool):
        return True
    if isinstance(s, (int, float)):
        return True
    if isinstance(s, (dt.datetime, dt.date, dt.time)):
        return False
    return bool(_NUMERIC_RE.match(str(s)))


def to_double(s: Any) -> float:
    """VBA の暗黙の数値化(`CDbl`)。空は 0、数値にならない文字列は ValueError(実行時エラー13)。"""
    if s is None or s == "":
        if s == "":
            # CDbl("") は型不一致。ただし Variant の Empty は 0
            raise ValueError("型が一致しません: 空の文字列")
        return 0.0
    if isinstance(s, bool):
        return -1.0 if s else 0.0
    if isinstance(s, (int, float)):
        return float(s)
    if isinstance(s, (dt.datetime, dt.time, dt.date)):
        return to_serial(s)
    text = str(s).strip()
    if _NUMERIC_RE.match(text):
        return float(text.replace(",", ""))
    raise ValueError(f"型が一致しません: {s!r}")


# --------------------------------------------------------------------------
# 丸め・書式
# --------------------------------------------------------------------------


def format_fixed(x: Any, decimals: int) -> str:
    """VBA `Format$(x, "0")` / `"0.0"` / `"0.00"` / `"0.000"`。

    - 四捨五入(0.5 は 0 から遠い方)。2進誤差は有効15桁に直してから扱う
    - 引数が空(Empty / "")なら ""、数値にならない文字列はそのまま返す
    - 数値の文字列("10")は数値として整形する("10.000")
    """
    if x is None or x == "":
        return ""
    if isinstance(x, str):
        if not is_numeric(x):
            return x
        x = float(x.strip().replace(",", ""))
    if isinstance(x, bool):
        x = -1.0 if x else 0.0
    d = _dec15(x)
    q = Decimal(1).scaleb(-decimals) if decimals > 0 else Decimal(1)
    r = d.quantize(q, rounding=ROUND_HALF_UP)
    return format(r, "f")


def format_hash(x: Any) -> str:
    """VBA `Format(x, "#")`(整数へ四捨五入、0 は空文字)。"""
    if x is None or x == "":
        return ""
    s = format_fixed(x, 0)
    return "" if s in ("0", "-0") else s


def excel_round(x: Number, digits: int) -> float:
    """Excel `ROUND`(`Application.Round`)。0.5 は 0 から遠い方へ。"""
    return float(_dec15(x).quantize(Decimal(1).scaleb(-digits), rounding=ROUND_HALF_UP))


def excel_roundup(x: Number, digits: int) -> float:
    """Excel `ROUNDUP`(0 から遠い方へ切り上げ)。15桁に丸めてから処理する。

    素朴な `ceil(x*100)/100` では 10+10*0.005 が 10.06 になるが、Excel は 10.05。
    """
    return float(_dec15(x).quantize(Decimal(1).scaleb(-digits), rounding=ROUND_UP))


def excel_rounddown(x: Number, digits: int) -> float:
    """Excel `ROUNDDOWN`(0 方向へ切り捨て)。"""
    return float(_dec15(x).quantize(Decimal(1).scaleb(-digits), rounding=ROUND_DOWN))


def excel_number_format(x: Any, decimals: int) -> str:
    """セルの表示形式 `"0"` / `"0.000"` などで見える文字(値は変えない)。"""
    if x is None or x == "":
        return ""
    if isinstance(x, str):
        return x
    return format_fixed(x, decimals)


def general_text(v: Any) -> str:
    """Excel の「標準」表示に近い文字。整数は小数点なし、末尾の0は出さない。"""
    if v is None:
        return ""
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, (int,)):
        return str(v)
    if isinstance(v, float):
        if math.isnan(v):
            return ""
        if v == int(v) and abs(v) < 1e11:
            return str(int(v))
        s = format(v, ".10g")
        if "e" in s:
            return s
        return s
    if isinstance(v, dt.datetime):
        if v.hour == 0 and v.minute == 0 and v.second == 0:
            return f"{v.year}/{v.month}/{v.day}"
        return f"{v.year}/{v.month}/{v.day} {v.hour}:{v.minute:02d}"
    if isinstance(v, dt.time):
        return f"{v.hour}:{v.minute:02d}"
    if isinstance(v, dt.date):
        return f"{v.year}/{v.month}/{v.day}"
    return str(v)


# --------------------------------------------------------------------------
# 日付シリアル
# --------------------------------------------------------------------------


def to_serial(v: Union[dt.datetime, dt.date, dt.time]) -> float:
    """Excel / VBA の日付シリアル(1899/12/30 起点、整数=日、小数=時刻)。"""
    if isinstance(v, dt.datetime):
        delta = v - EXCEL_EPOCH
        return delta.days + delta.seconds / 86400 + delta.microseconds / 86400e6
    if isinstance(v, dt.date):
        return float((v - EXCEL_EPOCH.date()).days)
    if isinstance(v, dt.time):
        return (v.hour * 3600 + v.minute * 60 + v.second) / 86400
    raise TypeError(f"日付ではありません: {v!r}")


def from_serial(x: float) -> dt.datetime:
    """日付シリアル → datetime(秒未満は四捨五入)。"""
    days = math.floor(x)
    secs = round((x - days) * 86400)
    return EXCEL_EPOCH + dt.timedelta(days=days, seconds=secs)


# --------------------------------------------------------------------------
# セルへの代入(Excel の自動変換)
# --------------------------------------------------------------------------

_DATE_RE = re.compile(r"^\s*(\d{4})/(\d{1,2})/(\d{1,2})(?:\s+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?\s*$")
_TIME_RE = re.compile(r"^\s*(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?\s*$")
_JDATE_RE = re.compile(r"^\s*(\d{4})年(\d{1,2})月(\d{1,2})日\s*$")


def cell_value(v: Any) -> Any:
    """VBA で `Cells(r, c) = v` としたあとセルに残る値(表示形式「標準」のセル)。

    文字列は Excel が「入力されたもの」として解釈する:
    - "" → 空セル(None)
    - 数値に見える文字列 → 数値("12.00"→12.0, "04103685"→4103685.0)
    - "yyyy/mm/dd"・"yyyy/mm/dd hh:mm(:ss)"・"yyyy年m月d日" → datetime
    - "h:mm(:ss)" → time
    - それ以外 → 文字列のまま
    数値・日付はそのまま。
    """
    if v is None:
        return None
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, (dt.datetime, dt.time)):
        return v
    if isinstance(v, dt.date):
        return dt.datetime(v.year, v.month, v.day)
    s = str(v)
    if s == "":
        return None
    if _NUMERIC_RE.match(s):
        try:
            return float(s.strip().replace(",", ""))
        except ValueError:
            return s
    m = _DATE_RE.match(s)
    if m:
        y, mo, d, hh, mm, ss = m.groups()
        try:
            return dt.datetime(int(y), int(mo), int(d), int(hh or 0), int(mm or 0), int(ss or 0))
        except ValueError:
            return s
    m = _JDATE_RE.match(s)
    if m:
        y, mo, d = m.groups()
        try:
            return dt.datetime(int(y), int(mo), int(d))
        except ValueError:
            return s
    m = _TIME_RE.match(s)
    if m:
        hh, mm, ss = m.groups()
        h, mi, se = int(hh), int(mm), int(ss or 0)
        if h < 24 and mi < 60 and se < 60:
            return dt.time(h, mi, se)
        # 24時以上は日付+時刻になる(この業務では出ない)
        return s
    return s


def csv_cell(text: str) -> Any:
    """CSV を `Workbooks.Open` で開いたときのセルの値(Excel の読み込み変換)。

    `cell_value` と同じ規則。日時の秒も保持する。
    """
    return cell_value(text)


def parse_vba_datetime(v: Any) -> Optional[dt.datetime]:
    """VBA で日付として扱われる値を datetime にする(数値はシリアル、文字列は日付形式)。"""
    if v is None or v == "":
        return None
    if isinstance(v, dt.datetime):
        return v
    if isinstance(v, dt.time):
        return EXCEL_EPOCH.replace(hour=v.hour, minute=v.minute, second=v.second)
    if isinstance(v, (int, float)):
        return from_serial(float(v))
    c = cell_value(str(v))
    if isinstance(c, dt.datetime):
        return c
    if isinstance(c, dt.time):
        return EXCEL_EPOCH.replace(hour=c.hour, minute=c.minute, second=c.second)
    return None


def format_datetime_vba(v: Any, fmt: str) -> str:
    """VBA `Format$(日時, fmt)` のうち、この業務で使う書式だけ。

    "YYYY/mm/dd hh:mm" "yyyy/mm/dd" "yyyy/m/d" "h:mm" "hh:mm" "YYYY/MM/DD"
    """
    d = parse_vba_datetime(v)
    if d is None:
        return "" if v is None or v == "" else str(v)
    f = fmt
    table = {
        "YYYY/mm/dd hh:mm": f"{d.year:04d}/{d.month:02d}/{d.day:02d} {d.hour:02d}:{d.minute:02d}",
        "YYYY/MM/DD": f"{d.year:04d}/{d.month:02d}/{d.day:02d}",
        "yyyy/mm/dd": f"{d.year:04d}/{d.month:02d}/{d.day:02d}",
        "YYYY/mm/dd ": f"{d.year:04d}/{d.month:02d}/{d.day:02d} ",
        "yyyy/m/d": f"{d.year}/{d.month}/{d.day}",
        "yyyy.mm": f"{d.year:04d}.{d.month:02d}",
        "yyyymm": f"{d.year:04d}{d.month:02d}",
        "yyyymmdd": f"{d.year:04d}{d.month:02d}{d.day:02d}",
        "h:mm": f"{d.hour}:{d.minute:02d}",
        "hh:mm": f"{d.hour:02d}:{d.minute:02d}",
        " hh:mm": f" {d.hour:02d}:{d.minute:02d}",
    }
    if f not in table:
        raise ValueError(f"未対応の日付書式です: {fmt}")
    return table[f]


def vba_cstr_datetime(v: dt.datetime) -> str:
    """日本語環境の VBA `CStr(日付)`。0:00 ちょうどは日付だけ。"""
    if v.hour == 0 and v.minute == 0 and v.second == 0:
        return f"{v.year:04d}/{v.month:02d}/{v.day:02d}"
    return f"{v.year:04d}/{v.month:02d}/{v.day:02d} {v.hour}:{v.minute:02d}:{v.second:02d}"


def vba_str_num(v: Any) -> str:
    """数値を文字列連結したときの文字(`"～" & x`)。Double の最短表現、整数は "12"。"""
    if v is None:
        return ""
    if isinstance(v, float):
        if v == int(v) and abs(v) < 1e15:
            return str(int(v))
        return format(v, ".15g")
    return str(v)
