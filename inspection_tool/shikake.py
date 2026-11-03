"""仕掛データ(引当一覧・オーダー一覧)の読み込み。

VBA(AIM_引当転記 / オーダー展開)は、ホストが毎日出す固定長テキスト2本を読んで組み合わせていた:
    引当ファイル  sikahik<yyyymmdd>.txt → 引当一覧(1引当=1行、136列)。実質引当の計算(SS_CheckHIKMW)つき
    オーダーファイル sikaodr<yyyymmdd>.txt → オーダー一覧(1オーダー=1行、50列)
表題・積合せ票は「引当一覧のロット → オーダー番号 → オーダー一覧の VC」と2つをつないで使う。

読み方は2通り(設定で選ぶ):
    オフライン … 上のテキスト2本(この PC のフォルダ。VBA と同じ)
    オンライン … 仕掛台帳 SIKAHIKI / SIKAODR / SIKALOT(.sqlite3。python-web-tools と同じ置き場所・読み方)
どちらで読んでも同じ列の「引当一覧」「オーダー一覧」にして PC の DB に保存する(次にネットワークが
無くても、保存した一覧で表題・積合せ票を作れる)。

テキストは VBA と同じ意味で読む: CP932・CR/CRLF 区切り・位置は文字単位、Trim は半角空白だけ。
セルに書いたときの変換(Range.Value への文字列は英語圏の規則で数値・日付に変わる)も再現する。
"""
from __future__ import annotations

import datetime as dt
import os
import re
import time
import shutil
import sqlite3
from dataclasses import dataclass, field
from typing import Any, Callable, Optional

from . import logging_utils
from . import vba_compat as vc
from .sheet_model import VbaRuntimeError, compare_literal, cstr

# ---------------------------------------------------------------------------
# 引当一覧の列(AIM_引当転記 の CB_ 定数と S_LabelSet_HIKI の見出し・書式)
# ---------------------------------------------------------------------------

DATE_FMT = "yyyy/mm/dd"
HIKI_COLS: list[tuple[str, str]] = [   # (見出し, 列の表示形式 "" は文字列)
    ("引当NO", ""), ("ｵｰﾀﾞｰ番号", ""), ("LOT番号", ""), ("検査番号", ""), ("鋳造番号", ""), ("用途コード", ""),
    ("用途名", ""), ("ｵｰﾀﾞｰ材質", ""), ("ｵｰﾀﾞｰ調質", ""), ("ｵｰﾀﾞｰ板厚", "0.000"), ("ｵｰﾀﾞｰ板巾", "0.0"),
    ("ｵｰﾀﾞｰ板丈", "0.0"), ("受注枚数", ""), ("受注重量", "0"), ("営業納期", DATE_FMT), ("引倉区分", ""),
    ("HSEQ", ""), ("HTOTAL", ""), ("引当区分", ""), ("引当量", ""), ("調整NO", ""), ("納入ｱﾛｰｱﾝｽ+", ""),
    ("納入ｱﾛｰｱﾝｽ-", ""), ("余剰区分", ""), ("余剰量", ""), ("ASME", ""), ("強制", ""), ("JHIKM", "0"),
    ("JHIKW", "0"), ("JHIKSTTL", "0"), ("JHIKWTTL", "0"), ("目減計算予定S", "0"), ("目減計算予定W", "0"),
    ("実質引当S", ""), ("実質引当W", ""), ("有効累引済S", ""), ("有効累引済W", ""), ("製品単重", "0.00"),
    ("引当割れ", ""), ("備考1", "0.0"), ("備考2", ""), ("備考3", ""), ("H引当ﾌｧｲﾙ登録日", DATE_FMT),
    ("H管理Aｲﾝﾌﾟｯﾄ", DATE_FMT), ("H管理Bｲﾝﾌﾟｯﾄ", DATE_FMT), ("H管理倉入日", DATE_FMT), ("H管理出荷指示", DATE_FMT),
    ("H管理振替加工", DATE_FMT), ("H引当ﾌｧｲﾙ完了日", DATE_FMT), ("A_良品枚数", ""), ("A_良品重量", ""),
    ("A_製品戻枚数", ""), ("A_製品戻重量", ""), ("A_入庫枚数", ""), ("A_入庫重量", ""), ("A_納品枚数", ""),
    ("A_納品重量", ""), ("A_ｽﾄｱ枚数", ""), ("A_ｽﾄｱ重量", ""), ("総不良重量", ""), ("ﾛｯﾄ倉入枚数", ""),
    ("ﾛｯﾄ倉入重量", ""), ("ﾛｯﾄｱｳﾄｺｰﾄﾞ", ""), ("倉入ｺｰﾄﾞ", ""), ("第2仕掛旧梱包NO", ""), ("第2仕掛旧LOTNO", ""),
    ("第2仕掛払出重量", ""), ("ｹｰｽNO", ""), ("ｹｰｽ開始", ""), ("ｹｰｽ終了", ""), ("倉入集計", ""), ("引当2重量", ""),
    ("製造材質", ""), ("製造調質", ""), ("製造板厚", "0.000"), ("製造板幅", "0.0"), ("製造板丈", "0.0"),
    ("製造用途ｺｰﾄﾞ", ""), ("設計設備ｺｰｽ", ""), ("総工程数", ""), ("最終実績工程", ""), ("最終実績CW", ""),
    ("最終実績AW", ""), ("最終実績作業日", DATE_FMT), ("投入量", ""), ("出来高枚数", ""), ("出来高重量", ""),
    ("検査良品予定数", ""), ("検査良品予定量", ""), ("直倉", ""), ("納符", ""), ("形状", ""), ("ODR", ""),
    ("加工", ""), ("表面", ""), ("表面加工", ""), ("ODR", ""), ("貴注NO", ""), ("OD区分", ""), ("調整FLG", ""),
    ("梱包NO1", ""), ("梱包枚数1", ""), ("梱包重量1", ""), ("梱包ｺｰﾄﾞ1", ""), ("得意先", ""), ("納入先", ""),
    ("送り先", ""), ("送り先住所", ""), ("VC", ""), ("コメントA", ""), ("", ""), ("", ""), ("コメントB", ""),
    ("", ""), ("", ""), ("大ラベルA", ""), ("大ラベルB", ""), ("大ラベルC", ""), ("大ラベルD", ""),
    ("小ラベルa", ""), ("小ラベルb", ""), ("小ラベルc", ""), ("小ラベルd", ""), ("ラベル\nメッセージ", ""),
    ("オ－ダ－厚公差-", ""), ("オ－ダ－厚公差+", ""), ("製造厚公差-", ""), ("製造厚公差+", ""),
    ("オ－ダ－巾公差-", ""), ("オ－ダ－巾公差+", ""), ("製造巾公差-", ""), ("製造巾公差+", ""),
    ("オ－ダ－丈公差-", ""), ("オ－ダ－丈公差+", ""), ("製造丈公差-", ""), ("製造丈公差+", ""),
]
assert len(HIKI_COLS) == 136

# 列番号(1始まり)
C = {
    "HKNO": 1, "JUNO": 2, "LTNO": 3, "KNNO": 4, "CYNO": 5, "YOTOC": 6, "YOTONA": 7, "JUA": 8, "JUB": 9, "JUX": 10,
    "JUY": 11, "JUZ": 12, "JUM": 13, "JUW": 14, "ENOKI": 15, "HIKKRAKBN": 16, "HIKSEQ": 17, "HIKTOTAL": 18,
    "HIKKB": 19, "HIKMW": 20, "HIKCY": 21, "HIKNP": 22, "HIKNM": 23, "HIKIYOKB": 24, "HIKYO": 25, "HIKAS": 26,
    "HIKKY": 27, "HIKJM": 28, "HIKJW": 29, "HIKJTM": 30, "HIKJTW": 31, "JM": 32, "JW": 33, "NETHIKM": 34,
    "NETHIKW": 35, "ACUMM": 36, "ACUMW": 37, "TANW": 38, "HIKDEAD": 39, "BIKO1": 40, "BIKO2": 41, "BIKO3": 42,
    "CTINYMDHMS": 43, "CTAIYMDHMS": 44, "CTBIYMDHMS": 45, "CTKRYMDHMS": 46, "CTSHYMDHMS": 47, "CTSFKMDHMS": 48,
    "CTSOTMDHMS": 49, "JRYM": 50, "JRYW": 51, "MODM": 52, "MODW": 53, "NYUM": 54, "NYUW": 55, "NOHM": 56,
    "NOHW": 57, "STRM": 58, "STRW": 59, "KFW": 60, "LKRAM": 61, "LKRAW": 62, "LTOUT": 63, "HIKCD": 64,
    "OKPNO": 65, "OLTNO": 66, "OKPW": 67, "EXCAS": 68, "EXSTA": 69, "EXEND": 70, "SHUKEI": 71, "HIKI2WT": 72,
    "LTA": 73, "LTB": 74, "LTX": 75, "LTY": 76, "LTZ": 77, "PRYOTO": 78, "SCRS": 79, "ALNO": 80, "SJSBN": 81,
    "SJSBCW": 82, "SJSBAW": 83, "SJSBymd": 84, "TW": 85, "DEKIS": 86, "DEKIW": 87, "RYOS": 88, "RYOW": 89,
    "G1": 90, "G2": 91, "K": 92, "R": 93, "K2": 94, "HYOM": 95, "HYOMK": 96, "ODR": 97, "USRNO": 98, "ODKBN": 99,
    "CHOFLG": 100, "KPNO1": 101, "KPM1": 102, "KPW1": 103, "KPCD1": 104, "TOKUI": 105, "NOUNYU": 106,
    "OKURI": 107, "OKURIZYU": 108, "VC": 109,
}

# 位置そのまま(T=Trim する / R=そのまま): (列, 開始, 長さ, Trim)
# 利用者の指示で VBA から直した: 受注枚数(13列)は VBA では読まず常に空 → Mid(353,7)。
# HTOTAL(18列)は VBA では Mid(577,1) を読んでいた(コメントの位置は 5277)→ Mid(5277,1)。
HIKI_FIELDS: list[tuple[int, int, int, bool]] = [
    (1, 1, 10, True), (2, 11, 10, True), (3, 21, 10, True), (4, 31, 10, True), (5, 41, 10, True),
    (6, 152, 8, True), (7, 321, 20, True), (8, 71, 5, True), (9, 76, 6, True), (10, 82, 8, True),
    (11, 90, 8, True), (12, 98, 8, True), (13, 353, 7, True), (14, 360, 8, True),
    (73, 584, 5, True), (74, 589, 6, True), (75, 595, 8, False), (76, 603, 8, False), (77, 611, 8, False),
    (78, 619, 8, True), (80, 1151, 2, False), (38, 941, 10, False), (85, 3165, 8, False), (87, 3173, 8, False),
    (89, 3189, 8, False),
    (16, 646, 1, True), (17, 5276, 1, True), (18, 5277, 1, True), (21, 3693, 3, True), (22, 3704, 8, True),
    (23, 3712, 8, True), (25, 3720, 8, True), (26, 3691, 1, True), (27, 3690, 1, True),
    (50, 3287, 8, False), (51, 3294, 8, False), (52, 3302, 8, False), (53, 3309, 8, False), (54, 3317, 8, False),
    (55, 3324, 8, False), (56, 3332, 8, False), (57, 3339, 8, False), (58, 3347, 8, False), (59, 3354, 8, False),
    (60, 3362, 8, False), (61, 5283, 6, False), (62, 5290, 8, False), (63, 3481, 4, False), (64, 3685, 2, False),
    (65, 6001, 10, False), (66, 6010, 10, False), (67, 6020, 8, False), (68, 6127, 5, True), (69, 6132, 3, False),
    (70, 6135, 3, False), (71, 6030, 3, False), (72, 6033, 5, False), (24, 6038, 1, False),
    (90, 386, 1, False), (91, 387, 1, False), (92, 106, 2, False), (93, 108, 2, True), (94, 110, 2, False),
    (95, 650, 1, False), (96, 653, 2, False), (97, 666, 1, False),
    (101, 3759, 10, True), (102, 3769, 8, True), (103, 3777, 8, True), (104, 3785, 6, True), (98, 112, 16, True),
    (105, 174, 30, True), (106, 204, 30, True), (107, 234, 30, True), (108, 264, 30, True), (109, 401, 10, True),
    (110, 508, 11, True), (111, 519, 11, True), (112, 530, 11, True), (113, 541, 11, True), (114, 552, 11, True),
    (115, 563, 11, True), (116, 5226, 3, True), (117, 5229, 3, True), (118, 5232, 3, True), (119, 5235, 3, True),
    (120, 5238, 3, True), (121, 5241, 3, True), (122, 5244, 3, True), (123, 5247, 3, True), (124, 5201, 24, True),
    (125, 846, 7, True), (126, 839, 7, True), (127, 860, 7, True), (128, 853, 7, True), (129, 886, 5, True),
    (130, 881, 5, True), (131, 896, 5, True), (132, 891, 5, True), (133, 916, 5, True), (134, 911, 5, True),
    (135, 926, 5, True), (136, 921, 5, True),
]
MANAGEMENT_DATES = [(43, 6253), (44, 6267), (45, 6281), (46, 6295), (47, 6309), (48, 6323), (49, 6365)]
HIKKB_NAMES = {"F": "S指定", "W": "W指定", "T": "調整", "A": "全量"}


def mid(s: str, start: int, length: int) -> str:
    """VBA `Mid(s, start, length)`(1始まり・文字単位。範囲外は "")。"""
    return s[start - 1:start - 1 + length]


def trim(s: str) -> str:
    """VBA `Trim`(半角空白だけを取る)。"""
    return s.strip(" ")


def vba_lines(text: str) -> list[str]:
    """`Line Input` で読む行(CR または CRLF で区切る。LF だけでは区切らない)。

    Ctrl+Z(0x1A)はファイルの終わりとして扱う(VBA の For Input と同じ)。仕掛データのテキストは
    最後に「0x1A + NUL 埋め」の行が付いており、VBA はここで EOF になって読まない。
    """
    cut = text.find("\x1a")
    if cut >= 0:
        text = text[:cut]
    if text == "":
        return []
    parts = re.split(r"\r\n|\r", text)
    if parts and parts[-1] == "":
        parts.pop()
    return parts


def _num(v: Any) -> float:
    """Variant の数値化(空は 0、数値にならない文字列はエラー13)。"""
    if v is None:
        return 0.0
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    s = str(v)
    if s.strip() != "" and vc.is_numeric(s):
        return float(s.strip().replace(",", ""))
    raise VbaRuntimeError(13, f"型が一致しません(「{s}」を数値にできません)")


def _round0(x: float) -> float:
    return vc.excel_round(x, 0)


def _clng(x: Any) -> int:
    """Long への代入(銀行型丸め)。"""
    return vc.cint(_num(x))


def _format_date(s: str, pos: int) -> str:
    return mid(s, pos, 2) + "/" + mid(s, pos + 2, 2) + "/" + mid(s, pos + 4, 2)


# 引当一覧の「表面」(95 列目)。VBA は Mid(650, 1) で2桁の欄の1文字だけを読み、台帳の値(40 など)も
# 意味のない数値なので、どちらの読み方でも空にする(利用者の指示)
BLANK_HIKI_COL = 95


def parse_hiki_line(buf: str) -> dict[int, Any]:
    """SS_HIKITxt転記 の1行分(mydata3 の1行。セルへ書く前の値)。"""
    d: dict[int, Any] = {}
    for col, start, length, do_trim in HIKI_FIELDS:
        v = mid(buf, start, length)
        d[col] = trim(v) if do_trim else v
    d[BLANK_HIKI_COL] = ""          # 表面: 意味のない値なので空にする(利用者の指示)
    # 単重から出来高枚数・検査良品予定枚数
    if compare_literal(d[38], 0) > 0:
        d[86] = _round0(_num(d[87]) / _num(d[38]))
    if compare_literal(d[38], 0) > 0:
        d[88] = _round0(_num(d[89]) / _num(d[38]))
    # 工程(設備)
    alsbno = vc.cint(_num(d[80]))
    scrs = ""
    for t in range(alsbno, 0, -1):
        scrs = (trim(mid(buf, 1153 + 79 * (t - 1), 4)) + " " + scrs).lstrip(" ")
    d[79] = scrs
    stbn, sjsbw, stbjw, sjsbj = "", 0.0, 0.0, ""
    for t in range(alsbno, 0, -1):
        stbjw = _num(_must_text(mid(buf, 1201 + 79 * (t - 1), 8)))
        if stbjw > 0:
            stbn = mid(buf, 1153 + 79 * (t - 1), 4)
            sjsbw = _num(_must_text(mid(buf, 1185 + 79 * (t - 1), 8)))
            sjsbj = _format_date(buf, 1217 + 79 * (t - 1))
            break
    d[81], d[82], d[83], d[84] = stbn, sjsbw, stbjw, sjsbj
    if sjsbw > 0:
        d[32] = _round0(_num(d.get(88)) * stbjw / sjsbw)
        d[33] = _round0(_num(d[89]) * stbjw / sjsbw)
        d[40] = _extended(stbjw, sjsbw, 100)
    # 営業納期
    d[15] = "" if mid(buf, 380, 1) == "0" else _format_date(buf, 380)
    # 引当
    d[19] = HIKKB_NAMES.get(mid(buf, 3692, 1), "")
    d[20] = vc.format_fixed(trim(mid(buf, 3696, 8)), 0)
    for col in (28, 29, 30, 31, 36, 37, 34, 35, 41, 42):
        d[col] = ""
    for col, pos in MANAGEMENT_DATES:
        d[col] = "" if mid(buf, pos, 1) == "0" else _format_date(buf, pos)
    d[99] = "H_ord" if d[44] == "" else "Z_ord"
    return d


def _must_text(s: str) -> str:
    """Double への代入。空文字は CDbl("") で型不一致。"""
    if s.strip(" ") == "":
        raise VbaRuntimeError(13, "型が一致しません(工程の重量が空です)")
    return s


def check_hikmw(rows: list[dict[int, Any]]) -> None:
    """SS_CheckHIKMW(同じロットの複数引当から実質引当数量を出す)。

    VBA は「同じロットの前の行に調整があるか」を前へたどるとき、ファイルの先頭を越えて行0を読みに行き、
    実行時エラーで止まっていた(先頭のロットに引当が2行以上あり、調整が無いとき。引当一覧が見出しだけになる)。
    利用者の指示で直した: 先頭の行まで来たらそこで探すのをやめる。ほかの計算は VBA のまま。
    """
    def g(r: int, col: int) -> Any:
        return rows[r - 1].get(col)

    for r in range(1, len(rows) + 1):
        hjm = hjw = hjtm = hjtw = acm = acw = nm = nw = 0
        dead = ""
        row = rows[r - 1]
        kb = cstr(row.get(19))
        same = r >= 2 and g(r, 3) == g(r - 1, 3)
        if same:
            if kb == "S指定":
                hjm = _clng(row[20])
                hjw = _clng(_num(row[20]) * _num(row[38]))
            elif kb == "W指定":
                hjm = _clng(_round0(_div(row[20], row[38])))
                hjw = _clng(hjm * _num(row[38]))
            elif kb == "全量":
                if _num(row[89]) - _num(g(r - 1, 31)) < 0:
                    hjm = hjw = 0
                else:
                    hjm = _clng(_num(row.get(88)) - _num(g(r - 1, 30)))
                    hjw = _clng(_num(row[89]) - _num(g(r - 1, 31)))
            elif kb == "調整":
                hjm = hjw = 0
            k = 1
            while r - k >= 1 and g(r - (k - 1), 3) == g(r - k, 3):
                if cstr(g(r - k, 19)) == "調整":
                    hjm = hjw = 0
                    row[100] = "調整②"
                    break
                k += 1
            hjtm = _clng(hjm + _num(g(r - 1, 30)))
            hjtw = _clng(hjw + _num(g(r - 1, 31)))
            if _num(row.get(33)) >= hjtw:
                nm, nw = hjm, hjw
            else:
                if _num(row.get(33)) - _num(g(r - 1, 37)) < 0:
                    nm = nw = 0
                else:
                    nm = _clng(_num(row.get(32)) - _num(g(r - 1, 36)))
                    nw = _clng(_num(row.get(33)) - _num(g(r - 1, 37)))
                dead = "Dec"
            acm = _clng(nm + _num(g(r - 1, 36)))
            acw = _clng(nw + _num(g(r - 1, 37)))
        else:
            if kb == "S指定":
                hjm = _clng(row[20])
                hjw = _clng(_num(row[20]) * _num(row[38]))
            elif kb == "W指定":
                hjm = _clng(_round0(_div(row[20], row[38])))
                hjw = _clng(hjm * _num(row[38]))
            elif kb == "全量":
                hjm = _clng(row.get(88))
                hjw = _clng(row[89])
            elif kb == "調整":
                hjm = hjw = 0
                row[100] = "調整①"
            hjtm, hjtw = hjm, hjw
            if _num(row.get(33)) >= hjw:
                nm, nw = hjm, hjw
            else:
                nm = _clng(row.get(32))
                nw = _clng(row.get(33))
                dead = "Dec"
            acm, acw = nm, nw
        row[28], row[29], row[30], row[31] = hjm, hjw, hjtm, hjtw
        row[36], row[37], row[34], row[35] = acm, acw, nm, nw
        row[39] = dead


def _round_bits(x, bits: int):
    """有理数 x を2進 bits 桁の浮動小数に丸める(偶数丸め)。"""
    from fractions import Fraction
    if x == 0:
        return Fraction(0)
    sign = -1 if x < 0 else 1
    x = abs(x)
    e = x.numerator.bit_length() - x.denominator.bit_length()
    if Fraction(2) ** e > x:
        e -= 1
    scale = Fraction(2) ** (bits - 1 - e)
    m = x * scale
    q, r = divmod(m.numerator, m.denominator)
    if 2 * r > m.denominator or (2 * r == m.denominator and q % 2 == 1):
        q += 1
    return sign * Fraction(q) / scale


def _extended(a: float, b: float, k: float) -> float:
    """`a / b * k`。VBA は x87 の拡張精度(仮数64ビット)で1演算ずつ丸め、最後に Double へ丸める。"""
    from fractions import Fraction
    q = _round_bits(Fraction(a) / Fraction(b), 64)
    return float(_round_bits(q * Fraction(k), 64))


def _div(a: Any, b: Any) -> float:
    x, y = _num(a), _num(b)
    if y == 0:
        raise VbaRuntimeError(6 if x == 0 else 11, "オーバーフローしました" if x == 0 else "0 で除算しました")
    return x / y


# ---------------------------------------------------------------------------
# セルへの書き込み(VBA の Range.Value への代入は英語圏の規則で文字列を変換する)
# ---------------------------------------------------------------------------

_US_DATE = re.compile(r"^\s*(\d{1,2})[/-](\d{1,2})(?:[/-](\d{2}|\d{4}))?\s*$")
_ISO_DATE = re.compile(r"^\s*(\d{4})[/-](\d{1,2})[/-](\d{1,2})\s*$")


def us_cell_value(s: str, today: dt.date) -> Any:
    """数値・日付の表示形式の列へ文字列を書いたときに残る値。

    "10/11/22" は 月/日/年 として 2022/10/11、"25/09/19" は月が25で日付にならず文字のまま。
    """
    if s == "":
        return None
    t = s.strip()
    if t != "" and vc.is_numeric(t):
        return float(t.replace(",", ""))
    m = _ISO_DATE.match(t)
    if m:
        try:
            return dt.datetime(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return s
    m = _US_DATE.match(t)
    if m:
        mo, d, y = int(m.group(1)), int(m.group(2)), m.group(3)
        if y is None:
            year = today.year
        elif len(y) == 2:
            year = 2000 + int(y) if int(y) < 30 else 1900 + int(y)
        else:
            year = int(y)
        try:
            return dt.datetime(year, mo, d)
        except ValueError:
            return s
    return s


_YYMMDD = re.compile(r"^\s*(\d{2})/(\d{2})/(\d{2})\s*$")


def to_cell(v: Any, fmt: str, today: dt.date) -> Any:
    """1つの値をセルに書いたときの値。文字列の列では "" も "" のまま残る。

    日付の列の "yy/mm/dd"(引当ファイルの YYMMDD)は 年/月/日 として日付にする。VBA ではセルに書いたとき
    米国式(月/日/年)に読まれ、年が12以下の日付が化けていた(利用者の指示で修正)。
    """
    if v is None:
        return None
    if isinstance(v, str):
        if fmt in ("", "@"):
            if v.startswith("'"):
                return v[1:]
            return v
        if fmt == DATE_FMT:
            m = _YYMMDD.match(v)
            if m:
                yy, mo, d = (int(x) for x in m.groups())
                try:
                    return dt.datetime(2000 + yy if yy < 30 else 1900 + yy, mo, d)
                except ValueError:
                    return v
        return us_cell_value(v, today)
    if isinstance(v, bool):
        return v
    return float(v)


# ---------------------------------------------------------------------------
# オーダー一覧(オーダー展開: オーダー処理)
# ---------------------------------------------------------------------------

# (開始, 長さ, FormatNo, 見出し)。1列目は "'" & Mid(Buff, 2, 8)
# 板厚・板幅: VBA は Mid(Buff, 58, 4)・Mid(Buff, 67, 5) で欄(0001.500・00990.00)の頭しか読まず、
# 1.5mm が 1、53.5 が 53 になっていた。利用者の指示で欄の全体(57〜64・66〜73)を読む(仕掛台帳と同じ値になる)
ORDER_COLS: list[tuple[int, int, int, str]] = [
    (2, 8, 1, "ｵｰﾀﾞｰ\r\n№"), (126, 8, 86, "用途\r\nコード"), (619, 20, 86, "用途名"), (45, 5, 11, "ｵｰﾀﾞｰ\r\n材質"),
    (50, 6, 11, "ｵｰﾀﾞｰ\r\n調質"), (57, 8, 15, "ｵｰﾀﾞｰ\r\n板厚"), (66, 8, 13, "ｵｰﾀﾞｰ\r\n板幅"),
    (77, 6, 13, "ｵｰﾀﾞｰ\r\n板丈"), (251, 7, 81, "VC\r\nA名称"), (645, 7, 81, "VC\r\nB名称"), (665, 8, 11, "合紙"),
    (346, 11, 86, "コメント"), (357, 11, 86, "コメント"), (368, 11, 86, "コメント"), (379, 11, 86, "コメント"),
    (390, 11, 86, "コメント"), (401, 11, 86, "コメント"), (519, 8, 86, "梱包\r\n仕様書"), (678, 30, 86, "取引先"),
    (708, 30, 86, "納入先"), (738, 30, 86, "送り先"), (768, 30, 86, "送り先住所"), (4601, 6, 3, "梱包\r\n単位重量"),
    (4607, 8, 2, "梱包\r\n単位枚数"), (4616, 8, 3, "許容上限"), (4624, 8, 3, "許容下限"), (4632, 5, 2, "制限山数"),
    (4637, 5, 3, "制限製品高さ"), (4642, 5, 3, "制限総高さ"), (4654, 5, 13, "外装巾"), (4659, 5, 13, "外装丈"),
    (4664, 3, 86, "輸出国"), (4805, 3, 11, "ケース開始No"), (4808, 2, 11, "ケース数"),
    (4810, 1, 11, "貴注No\r\n表示有無"), (4811, 5, 11, "荷印"), (4816, 20, 86, "備考"),
    (4836, 5, 13, "梱包指示\r\nケースNo"), (4800, 5, 1, "事務担当"), (3592, 6, 13, "検査持込\r\n予定量"),
    (3598, 6, 13, "検査良品\r\n予定量"), (89, 8, 2, "契約枚数"), (97, 9, 13, "契約重量"), (107, 8, 13, "単価"),
    (1423, 6, 13, "製造厚+"), (1429, 6, 13, "製造厚-"), (1455, 4, 13, "製造幅+"), (1459, 4, 13, "製造幅-"),
    (1479, 4, 13, "製造丈+"), (1483, 4, 13, "製造丈-"),
]
ORDER_FORMAT = {"1": "@", "2": "0", "3": "0.0", "4": "0.00", "5": "0.000", "6": DATE_FMT, "7": "0.00000"}
# VBA はこの行数以上のファイルのときだけ、しかも 2〜2084 行目にだけ列の書式を付けていた(それより下や
# 短いファイルでは数値・日付が文字のまま)。利用者の指示で、全行に同じ書式を付ける。
ORDER_FORMAT_ROWS = 2084


def parse_order_text(text: str, today: dt.date) -> list[list[Any]]:
    """オーダー処理: 1行目は見出しに置き換わる(ファイルの1行目は使われない)。データは2行目から。"""
    lines = vba_lines(text)
    raw: list[list[str]] = []
    for buf in lines[1:]:
        row = []
        for j, (start, length, _fmt, _title) in enumerate(ORDER_COLS):
            v = mid(buf, start, length)
            row.append(trim("'" + v) if j == 0 else trim(v))
        raw.append(row)
    out = []
    for row in raw:
        cells = []
        for j, v in enumerate(row):
            cells.append(to_cell(v, ORDER_FORMAT[str(ORDER_COLS[j][2])[-1]], today))
        out.append(cells)
    return out


ORDER_HEADERS = [c[3] for c in ORDER_COLS]


def parse_hiki_text(text: str, today: dt.date) -> list[list[Any]]:
    """S3_HIKILOT展開: 全行を読み、実質引当を計算してからセルの値にする。"""
    rows = [parse_hiki_line(buf) for buf in vba_lines(text)]
    if len(rows) > 20000:
        raise VbaRuntimeError(9, "インデックスが有効範囲にありません(20000 行を超えています)")
    check_hikmw(rows)
    return [[to_cell(r.get(c), HIKI_COLS[c - 1][1], today) for c in range(1, 137)] for r in rows]


HIKI_HEADERS = [h for h, _f in HIKI_COLS]


# ---------------------------------------------------------------------------
# 読み込み元(オフライン=テキスト / オンライン=仕掛台帳)
# ---------------------------------------------------------------------------


@dataclass
class Loaded:
    kind: str                  # hiki / order
    source: str                # text / db
    path: str
    file_time: str
    headers: list[str]
    rows: list[list[Any]]
    notes: list[str] = field(default_factory=list)


def text_path(folder: str, pattern: str, today: dt.date) -> str:
    """`sikahik{yyyymmdd}.txt` の {yyyymmdd} を今日の日付にする。"""
    name = pattern.replace("{yyyymmdd}", today.strftime("%Y%m%d"))
    return os.path.join(folder, name)


def find_text_file(folder: str, pattern: str, today: dt.date) -> tuple[str, Optional[dt.date]]:
    """読むテキスト: 当日の日付のファイル。無ければフォルダ内でいちばん新しい日付のファイル(利用者の指示)。

    戻り値は (パス, ファイル名の日付)。名前に {yyyymmdd} が無い設定なら日付は None。
    どれも無ければ当日のパス(呼び出し側が「ありません」を出す)。VBA は当日分しか読まなかった。
    """
    path = text_path(folder, pattern, today)
    if "{yyyymmdd}" not in pattern:
        return path, None
    if os.path.isfile(path):
        return path, today
    pre, _, post = pattern.partition("{yyyymmdd}")
    rx = re.compile("^" + re.escape(pre) + r"(\d{8})" + re.escape(post) + "$", re.IGNORECASE)
    try:
        names = os.listdir(folder)
    except OSError:
        return path, today
    best: Optional[tuple[dt.date, str]] = None
    for name in names:
        m = rx.match(name)
        if not m:
            continue
        try:
            d = dt.datetime.strptime(m.group(1), "%Y%m%d").date()
        except ValueError:
            continue
        full = os.path.join(folder, name)
        if os.path.isfile(full) and (best is None or d > best[0]):
            best = (d, full)
    return (best[1], best[0]) if best else (path, today)


def _file_time(path: str) -> str:
    t = dt.datetime.fromtimestamp(os.path.getmtime(path))
    return f"{t.year:04d}/{t.month:02d}/{t.day:02d} {t.hour}:{t.minute:02d}:{t.second:02d}"


def read_text_file(path: str) -> str:
    """CP932(BOM があれば UTF-8)で全体を読む。改行は変えない。"""
    with open(path, "rb") as f:
        data = f.read()
    if data.startswith(b"\xef\xbb\xbf"):
        return data[3:].decode("utf-8", errors="replace")
    return data.decode("cp932", errors="replace")


def load_hiki_text(path: str, today: dt.date) -> Loaded:
    if not os.path.isfile(path):
        raise FileNotFoundError(path)
    t0 = time.monotonic()
    rows = parse_hiki_text(read_text_file(path), today)
    logging_utils.data_read(path, len(rows), time.monotonic() - t0, "仕掛データ(引当・テキスト)")
    return Loaded("hiki", "text", path, _file_time(path), HIKI_HEADERS, rows)


def load_order_text(path: str, today: dt.date) -> Loaded:
    if not os.path.isfile(path):
        raise FileNotFoundError(path)
    t0 = time.monotonic()
    rows = parse_order_text(read_text_file(path), today)
    logging_utils.data_read(path, len(rows), time.monotonic() - t0, "仕掛データ(オーダー・テキスト)")
    return Loaded("order", "text", path, _file_time(path), ORDER_HEADERS, rows)


# --- 仕掛台帳(sqlite3)。python-web-tools の source_db と同じく、手元に写してから読む --------------

DB_KEYS = ("引当", "受注", "ロット")

# 仕掛台帳の列 → 引当一覧・オーダー一覧の列(見出し)。「表.列」、書式を付けるときは「表.列|000」。
# 表: 引当=SIKAHIKI、受注=SIKAODR(受注番号でつなぐ)、ロット=SIKALOT(ﾛｯﾄ番号でつなぐ。工程ごとの行は先頭)。
# 書式 000 は3桁にそろえる(調整NO: 台帳は "0"、テキストは "000" で、VBA は "000" を「調整なし」とする)、
# 0 は整数の文字(引当量: テキストは Format(…,"0") した文字)。
DEFAULT_DB_COLUMNS: dict[str, dict[str, str]] = {
    "引当一覧": {
        "引当NO": "引当.引当番号", "ｵｰﾀﾞｰ番号": "引当.受注番号", "LOT番号": "引当.ﾛｯﾄ番号",
        "検査番号": "引当.検査番号", "鋳造番号": "ロット.鋳造番号",
        "用途コード": "受注.用途ｺｰﾄﾞ", "用途名": "受注.用途名", "ｵｰﾀﾞｰ材質": "受注.受注材質",
        "ｵｰﾀﾞｰ調質": "受注.受注調質", "ｵｰﾀﾞｰ板厚": "受注.受注板厚", "ｵｰﾀﾞｰ板巾": "受注.受注板幅",
        "ｵｰﾀﾞｰ板丈": "受注.受注板丈", "営業納期": "受注.営業納期",
        "引当量": "引当.引当数量|0", "調整NO": "引当.引当調整NO|000", "製品単重": "受注.製品単重",
        "H引当ﾌｧｲﾙ登録日": "引当.引当ﾌｧｲﾙ登録年月日時分秒",
        "製造材質": "ロット.製造材質", "製造調質": "ロット.製造調質", "製造板厚": "ロット.製造板厚",
        "製造板幅": "ロット.製造板幅", "製造板丈": "ロット.製造板丈", "表面加工": "ロット.表面加工",
        "得意先": "引当.受注_取引先名称", "納入先": "引当.受注_納入先名称", "送り先": "受注.送り先名称",
    },
    "オーダー一覧": {
        "ｵｰﾀﾞｰ\r\n№": "受注.受注番号", "用途\r\nコード": "受注.用途ｺｰﾄﾞ", "用途名": "受注.用途名",
        "ｵｰﾀﾞｰ\r\n材質": "受注.受注材質", "ｵｰﾀﾞｰ\r\n調質": "受注.受注調質", "ｵｰﾀﾞｰ\r\n板厚": "受注.受注板厚",
        "ｵｰﾀﾞｰ\r\n板幅": "受注.受注板幅", "ｵｰﾀﾞｰ\r\n板丈": "受注.受注板丈",
        "VC\r\nA名称": "受注.VC_表", "VC\r\nB名称": "受注.VC_裏", "合紙": "受注.合紙", "コメント": "受注.納送用ｺﾒﾝﾄ",
        "梱包\r\n仕様書": "受注.包装仕様NO", "取引先": "受注.取引先名称", "納入先": "受注.納入先名称",
        "送り先": "受注.送り先名称", "梱包\r\n単位重量": "受注.梱包単位_重量", "梱包\r\n単位枚数": "受注.梱包単位_枚数",
        "制限総高さ": "受注.梱包単位_形態制限_総高さ", "輸出国": "受注.梱包単位_梱包形状_輸出先国名",
    },
}


@dataclass
class DbConfig:
    dirs: list[str]
    files: dict[str, str]        # 引当 / 受注 / ロット → ファイル名
    table: str
    columns: dict[str, dict[str, str]]
    cache_dir: str


REACH_TIMEOUT = 5.0     # 共有フォルダに届かないとき(オフライン)に長く待たない


def _isfile(path: str, timeout: float = REACH_TIMEOUT) -> bool:
    """共有フォルダのファイルがあるか。ネットワークが切れていると Windows は数十秒待つので、時間を区切る。"""
    import concurrent.futures as cf
    ex = cf.ThreadPoolExecutor(max_workers=1)
    fut = ex.submit(os.path.isfile, path)
    try:
        return bool(fut.result(timeout=timeout))
    except cf.TimeoutError:
        return False
    finally:
        ex.shutdown(wait=False)


def find_db(cfg: DbConfig, key: str) -> Optional[str]:
    """1つ目のフォルダ → 2つ目のフォルダの順に探す。"""
    name = cfg.files.get(key, "")
    if not name:
        return None
    from . import reach
    for d in cfg.dirs:
        if d and reach.reachable(d):          # 届かないフォルダ(オフラインの共有)は見に行かない
            p = os.path.join(d, name)
            if _isfile(p):
                return p
    return None


def _decode(raw: bytes) -> str:
    try:
        return raw.decode("utf-8")
    except UnicodeDecodeError:
        return raw.decode("cp932", errors="replace")


def _copy_local(path: str, cache_dir: str) -> str:
    """共有フォルダのファイルを手元へ写す(共有側をロックしない・読みかけで変わらない)。"""
    os.makedirs(cache_dir, exist_ok=True)
    st = os.stat(path)
    base = os.path.basename(path)
    dst = os.path.join(cache_dir, f"{base}.{int(st.st_mtime)}.{st.st_size}.sqlite3")
    if not os.path.isfile(dst):
        tmp = dst + ".tmp"
        shutil.copyfile(path, tmp)
        wal = path + "-wal"
        if os.path.isfile(wal):
            shutil.copyfile(wal, tmp + "-wal")
        os.replace(tmp, dst)
        if os.path.isfile(tmp + "-wal"):
            os.replace(tmp + "-wal", dst + "-wal")
        for old in os.listdir(cache_dir):       # 同じファイルの古い写しは消す
            if old.startswith(base + ".") and not old.startswith(os.path.basename(dst)):
                try:
                    os.remove(os.path.join(cache_dir, old))
                except OSError:
                    pass
    return dst


def read_db_table(path: str, table: str, cache_dir: str) -> tuple[list[str], list[dict[str, Any]]]:
    cols, rows, _made = read_db(path, table, cache_dir)
    return cols, rows


def read_db(path: str, table: str, cache_dir: str) -> tuple[list[str], list[dict[str, Any]], str]:
    """表を読む。3つ目は台帳の作成日時(表「_更新情報」の 作成日時。無ければ "")。読込先・件数・時間をログに書く。"""
    t0 = time.monotonic()
    local = _copy_local(path, cache_dir)
    conn = sqlite3.connect(f"file:{local}?mode=ro", uri=True)
    conn.text_factory = _decode
    try:
        conn.execute("SELECT count(*) FROM sqlite_master").fetchone()
        cur = conn.execute(f'SELECT * FROM "{table.replace(chr(34), chr(34) * 2)}"')
        cols = [d[0] for d in cur.description]
        rows = [dict(zip(cols, r)) for r in cur.fetchall()]
        made = ""
        try:
            r = conn.execute('SELECT "値" FROM "_更新情報" WHERE "項目"=?', ("作成日時",)).fetchone()
            made = str(r[0]).replace("T", " ") if r else ""
        except sqlite3.Error:
            pass
    finally:
        conn.close()
    logging_utils.data_read(f"{path}「{table}」", len(rows), time.monotonic() - t0, "仕掛台帳")
    return cols, rows, made


def _key(v: Any) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v == int(v):
        return str(int(v))
    return str(v).strip()


_ISO_DT = re.compile(r"^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2})(?::(\d{2}))?)?$")


def _db_value(v: Any, fmt: str, cell_fmt: str, today: dt.date) -> Any:
    """台帳の値 → 一覧のセルの値(テキストから作った一覧と同じ形にそろえる)。"""
    if v is None:
        return None
    if isinstance(v, (bytes, bytearray)):
        v = _decode(bytes(v))
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        v = vc.vba_str_num(float(v))
    s = str(v).strip(" ")
    if fmt == "000":
        s = s.zfill(3) if s.isdigit() else s
    elif fmt == "0":
        s = vc.format_fixed(s, 0)
    m = _ISO_DT.match(s)
    if m and cell_fmt == DATE_FMT:
        y, mo, d, hh, mi, ss = m.groups()
        return dt.datetime(int(y), int(mo), int(d), int(hh or 0), int(mi or 0), int(ss or 0))
    return to_cell(s, cell_fmt, today)


def _split(spec: str) -> tuple[str, str, str]:
    t, _, rest = spec.partition(".")
    c, _, f = rest.partition("|")
    return t.strip(), c.strip(), f.strip()


def load_db(cfg: DbConfig, kind: str, today: Optional[dt.date] = None) -> Loaded:
    """仕掛台帳から引当一覧(kind=hiki)・オーダー一覧(kind=order)と同じ列の表を作る。"""
    today = today or dt.date.today()
    paths = {k: find_db(cfg, k) for k in DB_KEYS}
    need = {"hiki": ("引当", "受注", "ロット"), "order": ("受注",)}[kind]
    missing = [cfg.files.get(k, k) for k in need[:1] if not paths[k]]
    if missing:
        raise FileNotFoundError("、".join(missing))
    tables: dict[str, tuple[list[str], list[dict[str, Any]]]] = {}
    notes: list[str] = []
    made = ""
    for k in need:
        if paths[k]:
            cols, data, when = read_db(paths[k], cfg.table, cfg.cache_dir)
            tables[k] = (cols, data)
            if k == need[0]:
                made = when
        else:
            notes.append(f"{cfg.files.get(k)} が見つからないため、その列は空です")
    mapping = cfg.columns.get("引当一覧" if kind == "hiki" else "オーダー一覧", {})
    headers = HIKI_HEADERS if kind == "hiki" else ORDER_HEADERS
    for head, spec in mapping.items():
        t, col, _f = _split(spec)
        if t in tables and col not in tables[t][0]:
            notes.append(f"{t}の列「{col}」がありません(「{head.replace(chr(13) + chr(10), '')}」は空)")
    idx = {}
    if "受注" in tables:
        idx["受注"] = {_key(r.get("受注番号")): r for r in tables["受注"][1]}
    if "ロット" in tables:
        lots: dict[str, dict[str, Any]] = {}
        by_insp: dict[str, dict[str, Any]] = {}
        for r in tables["ロット"][1]:
            lots.setdefault(_key(r.get("ﾛｯﾄ番号")), r)       # 工程ごとの行は先頭の行
            i = _key(r.get("検査番号"))
            if i.strip("0"):                                    # 元ロットの行は検査番号が 0000000000
                by_insp.setdefault(i, r)
        idx["ロット"] = lots
        idx["ロット検査番号"] = by_insp
    base = tables["引当"][1] if kind == "hiki" else tables["受注"][1]
    rows = []
    for src in base:
        related = {"引当": src} if kind == "hiki" else {"受注": src}
        if kind == "hiki":
            related["受注"] = idx.get("受注", {}).get(_key(src.get("受注番号")), {})
            related["ロット"] = _find_lot(idx, src)
        row: list[Any] = [None] * len(headers)
        for head, spec in mapping.items():
            if head not in headers or head == "表面":     # 表面は空(利用者の指示)
                continue
            t, col, fmt = _split(spec)
            j = headers.index(head)
            cell_fmt = HIKI_COLS[j][1] if kind == "hiki" else ORDER_FORMAT[str(ORDER_COLS[j][2])[-1]]
            row[j] = _db_value(related.get(t, {}).get(col), fmt, cell_fmt, today)
        rows.append(row)
    p = paths["引当" if kind == "hiki" else "受注"]
    if kind == "hiki":
        notes.append("仕掛台帳には引当区分・単重などが無いため、実質引当の計算の列は空です"
                     "(表題・積合せ票には使いません)。")
    when = f"台帳の作成 {made}" if made else (_file_time(p) if p else "")
    return Loaded(kind, "db", p or "", when, headers, rows, [n for n in notes if n])


def _find_lot(idx: dict[str, dict[str, dict[str, Any]]], src: dict[str, Any]) -> dict[str, Any]:
    """引当のロットの行(製造寸法など)を SIKALOT から探す。

    1. ロット番号が同じ行  2. 検査番号が同じ行
    3. 元ロット(末尾を 0 にしたロット。検査で分けた H573N51・H573N52 の元は H573N50。寸法は同じ)
    """
    lots, by_insp = idx.get("ロット", {}), idx.get("ロット検査番号", {})
    lot = _key(src.get("ﾛｯﾄ番号"))
    if lot in lots:
        return lots[lot]
    insp = _key(src.get("検査番号"))
    if insp.strip("0") and insp in by_insp:
        return by_insp[insp]
    if len(lot) > 1 and lot[-1] != "0" and (lot[:-1] + "0") in lots:
        return lots[lot[:-1] + "0"]
    return {}


def probe_db(cfg: DbConfig) -> list[dict[str, Any]]:
    """設定画面の「確かめる」: 各ファイルの場所・読めるか・列。"""
    out = []
    for k in DB_KEYS:
        p = find_db(cfg, k)
        item: dict[str, Any] = {"key": k, "file": cfg.files.get(k, ""), "path": p or "", "ok": False}
        if p:
            try:
                cols, rows, made = read_db(p, cfg.table, cfg.cache_dir)
                item.update(ok=True, rows=len(rows), columns=cols, time=made or _file_time(p))
            except (OSError, sqlite3.Error) as e:
                item["error"] = str(e)
        else:
            item["error"] = "見つかりません"
        out.append(item)
    return out


Reader = Callable[[], Loaded]
