"""表題・積合せ票(AIM_引当転記.bas の ロット検索 〜 表題1枚で出力、UserForm1/UserForm3 のボタン)。

VBA ではブックのシートどうしがセル番地でつながっている:

    帳票(判定・ロット) ─┐
    引当一覧 ───────────┼→ 公差外の作業域(CV1:DY3) → 表題 / 積合せ票 / 表題_2
    オーダー一覧 ───────┘

ここでも同じ番地・同じ順番で読み書きする。セル → セルの写し(`Cells(..) = 別のセル`)は型のまま、
VBA の文字列をセルへ書くときだけ Excel の変換(数字に見える文字 → 数値)が入る(旧ブックの
表題・積合せ票・公差外で確認: 調整NO「923」やオーダーNO「04103685」は文字のまま)。

雛形(貼り付け用・貼り付け用_2・積合せ票原紙)は旧ブックから書き出した `templates/sheet_templates.json`。
"""
from __future__ import annotations

import datetime as dt
import json
import os
from functools import lru_cache
from typing import Any, Optional, Sequence

from . import nas_data
from . import vba_compat as vc
from .sheet_model import Sheet, VbaRuntimeError, compare_literal, compare_variants, cstr

TITLE, SLIP, TITLE2 = "表題", "積合せ票", "表題_2"
YELLOW, BLUE = "FFFF00", "0070C0"           # Tab.Color 65535 / 12611584
PRE_AIM = "引当前  AIM済"                    # 空白2つ
# 輸出の判定先。VBA の表題は7社を完全一致で見ていたが、利用者の指示で積合せ票(4社・部分一致)にそろえた。
EXPORT_SLIP = ("ﾀｲﾜﾝ", "KIZAN CHUANFU", "KOREA", "ﾁﾕｳｺﾞｸ")
TWO_WAY_TITLE = ("ﾆﾂﾃﾂｽﾐｷﾝﾌﾞﾂｻﾝ(ｶ)ｷﾉｳﾏﾃﾘｱﾙﾌﾞ", "ﾆﾂﾃﾂﾌﾞﾂｻﾝ(ｶ)ｷﾉｳﾏﾃﾘｱﾙﾌﾞ")
TWO_WAY_SLIP = "ﾆﾂﾃﾂｽﾐｷﾝﾌﾞﾂｻﾝ(ｶ)ｷﾉｳﾏﾃﾘｱﾙﾌﾞ"
SHAPE_LINE = "2F528F"                       # 図形の既定の線の色(テーマ アクセント1 の 50% 暗く)


# ---------------------------------------------------------------------------
# 雛形
# ---------------------------------------------------------------------------


@lru_cache(maxsize=1)
def _templates() -> dict[str, Any]:
    path = os.path.join(os.path.dirname(__file__), "templates", "sheet_templates.json")
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def template(name: str, *, with_page: bool) -> Sheet:
    """雛形シートの写し。`Cells.Copy` → 貼り付け はページ設定を写さない(with_page=False)、
    `Sheets(..).Copy` はシートごと写す(with_page=True)。"""
    t = _templates()
    src = t["sheets"][name]
    ws = Sheet(name)
    ws.base = dict(src.get("base", t["base"]))
    for r, c, v, st in src["cells"]:
        if v is not None:
            ws.put(r, c, v)
        if st:
            ws.fmt[(r, c)] = {k: (list(x) if isinstance(x, list) else x) for k, x in st.items()}
    ws.col_widths = {int(c): float(w) for c, w in src["col_widths"].items()}
    ws.row_heights = {int(r): float(h) for r, h in src["row_heights"].items()}
    ws.default_col_width = float(src["default_col_width"])
    ws.default_row_height = float(src["default_row_height"])
    ws.merges = [list(m) for m in src["merges"]]
    ws.shapes = [dict(x) for x in src.get("shapes", [])]
    ws.page = dict(src["page"]) if with_page else new_sheet_page()
    return ws


def new_sheet_page() -> dict[str, Any]:
    """`Worksheets.Add` した新しいシートのページ設定(A4 縦・標準の余白・100%)。"""
    return {"print_area": None, "landscape": False, "fit": False, "zoom": 100, "center_h": False,
            "center_v": False, "margins_in": [0.7, 0.7, 0.75, 0.75, 0.3, 0.3]}


# ---------------------------------------------------------------------------
# 読み取り専用のシート(引当一覧・オーダー一覧)
# ---------------------------------------------------------------------------


class ListSheet:
    """取り込んだ一覧(1行目=見出し、2行目〜=データ)をシートとして読む。"""

    def __init__(self, name: str, headers: Sequence[Any], rows: Sequence[Sequence[Any]]) -> None:
        self.name = name
        self.headers = list(headers)
        self.rows = rows

    def get(self, r: int, c: int) -> Any:
        if r == 1:
            return self.headers[c - 1] if 0 < c <= len(self.headers) else None
        i = r - 2
        if 0 <= i < len(self.rows) and 0 < c <= len(self.rows[i]):
            return self.rows[i][c - 1]
        return None

    def end_up(self, c: int) -> int:
        """`Cells(Rows.Count, c).End(xlUp).Row`(空文字のセルも「値あり」)。"""
        for i in range(len(self.rows) - 1, -1, -1):
            if c <= len(self.rows[i]) and self.rows[i][c - 1] is not None:
                return i + 2
        return 1


def _eq(a: Any, b: Any) -> bool:
    """`セル = セル`(Variant どうし)"""
    return compare_variants(a, b) == 0


def _ne_blank(v: Any) -> bool:
    """`セル <> ""`"""
    return compare_literal(v, "") != 0


def _is_blank(v: Any) -> bool:
    return compare_literal(v, "") == 0


# ---------------------------------------------------------------------------
# ロット検索 / オーダー毎VC(公差外の作業域)
# ---------------------------------------------------------------------------


def lot_search(cho: Sheet, hiki: Optional[ListSheet], kg: Sheet) -> None:
    """ロット検索"""
    if hiki is None:
        raise VbaRuntimeError(9, "インデックスが有効範囲にありません(シート「引当一覧」がありません。引当表作成をしてください)")
    k = hiki.end_up(3)
    last = cho.end_up(28)
    kg.clear(1, 100, 100, 111)    # CV1:DG100
    kg.clear(1, 116, 100, 120)    # DL1:DP100
    kg.clear(1, 125, 100, 129)    # DU1:DY100
    lflag = False
    for i in range(2, last + 1):
        v = cstr(cho.get(i, 28))
        if v in ("高精度", "製品", "判定待ち"):
            kg.put(1, 100, cho.get(i, 4))
            lflag = False
        elif v == "中精度":
            kg.put(1, 101, cho.get(i, 4))
            lflag = True
    tlot = cstr(kg.get(1, 101))[:6]
    if lflag:
        kg.set(1, 100, tlot + "1")   # すべて中精度

    # 調整NO・オーダーNO(6件目からは 112 列目以降へはみ出して書く。VBA と同じ)
    c = d = 0
    for i in range(2, k + 1):
        lot = hiki.get(i, 3)
        if _eq(kg.get(1, 100), lot):
            c += 1
            kg.put(3, 106 + c, hiki.get(i, 2))
            kg.put(1, 106 + c, hiki.get(i, 21))
            if compare_literal(kg.get(1, 106 + c), "000") == 0:
                kg.set(1, 106 + c, "")
        elif _eq(kg.get(1, 101), lot):
            d += 1
            kg.put(2, 106 + d, hiki.get(i, 21))
            if compare_literal(kg.get(2, 106 + d), "000") == 0:
                kg.set(2, 106 + d, "")
    # 得意先・納入先
    e = f = 0
    for i in range(2, k + 1):
        lot = hiki.get(i, 3)
        if _eq(kg.get(1, 100), lot):
            e += 1
            kg.put(1, 115 + e, hiki.get(i, 105))
            kg.put(1, 124 + e, hiki.get(i, 106))
        elif _eq(kg.get(1, 101), lot):
            f += 1
            kg.put(2, 115 + f, hiki.get(i, 105))
            kg.put(2, 124 + f, hiki.get(i, 106))
    # 各種情報(高精度 → 中精度。最後に一致した行が残る)
    for row, key_col in ((1, 100), (2, 101)):
        for a in range(2, k + 1):
            if _eq(kg.get(1, key_col), hiki.get(a, 3)):
                kg.put(row, 102, hiki.get(a, 3))
                kg.put(row, 103, hiki.get(a, 4))
                kg.put(row, 104, hiki.get(a, 107))
                kg.put(row, 105, hiki.get(a, 109))
                size = size_text(hiki.get(a, 75), hiki.get(a, 76), hiki.get(a, 77))
                if size == "":
                    # 仕掛台帳(SIKALOT)にロットが無い(検査を終えて台帳から外れた)ときは、帳票の
                    # 製造板厚・板幅・板丈(I〜K 列。LOTINFO.csv の 11〜13 番目)で補う(利用者の指示)
                    size = size_text(cho.get(2, 9), cho.get(2, 10), cho.get(2, 11))
                kg.set(row, 106, size)


def size_text(t: Any, w: Any, l: Any) -> str:
    """`Format$(板厚,"0.0") & "×" & Format$(板幅,"0") & "×" & Format$(板丈,"0")`

    寸法が3つとも無いとき VBA は「××」になるが、利用者の指示で空にする(仕掛台帳にロットの無いとき)。
    そのときは呼び出し側(lot_search)が帳票の製造寸法で補う。
    """
    if all(v is None or v == "" for v in (t, w, l)):
        return ""
    return vc.format_fixed(t, 1) + "×" + vc.format_fixed(w, 0) + "×" + vc.format_fixed(l, 0)


def order_vc(hiki: Optional[ListSheet], order: Optional[ListSheet], kg: Sheet) -> None:
    """オーダー毎VC"""
    if hiki is None:
        raise VbaRuntimeError(9, "インデックスが有効範囲にありません(シート「引当一覧」がありません)")
    if order is None:
        raise VbaRuntimeError(9, "インデックスが有効範囲にありません(シート「オーダー一覧」がありません。オーダー更新をしてください)")
    k = hiki.end_up(3)
    z = order.end_up(1)
    kg.clear(1, 112, 100, 114)   # DH1:DJ100
    for row, key_col in ((1, 100), (2, 101)):
        for e in range(2, k + 1):
            if _eq(kg.get(1, key_col), hiki.get(e, 3)):
                kg.put(row, 112, hiki.get(e, 2))
    for row in (1, 2):
        for i in range(2, z + 1):
            if _eq(kg.get(row, 112), order.get(i, 1)):
                kg.put(row, 113, order.get(i, 9))
                kg.put(row, 114, order.get(i, 10))


# ---------------------------------------------------------------------------
# 表題(シートコピー → 表題書き写し)
# ---------------------------------------------------------------------------


def sheet_copy() -> Sheet:
    """シートコピー: 「貼り付け用」の全セルを新しい「表題」へ貼り付ける(ページ設定は新しいシートのまま)。"""
    ws = template("貼り付け用", with_page=False)
    ws.name = TITLE
    ws.tab = YELLOW
    return ws


def _oval(left: float, top: float, text: str) -> dict[str, Any]:
    return {"type": "oval", "left": left, "top": top, "width": 228.75, "height": 223.75, "text": text,
            "size": 150, "font": "游ゴシック", "color": "000000", "fill": "", "line": 2.5,
            "line_color": SHAPE_LINE, "align": "c", "anchor": "m", "rotation": 0}


def _unit_count(form: dict[str, Any], data_row: int) -> str:
    """GetUnitCount。dataRow=1 のときだけ中精度梱包 M5→M1 を見る(dataRow=2 は常に "")。"""
    prefix = "台" if data_row == 1 else "組"
    caption = ""                          # ループ内の Dim は初期化し直さない
    for i in range(5, 0, -1):
        if data_row == 1:
            caption = str(form["M"][i])
        if caption != "0" and caption != "":
            return f"{i}{prefix}"
    return ""


def _adjust_numbers(kg: Sheet, row: int) -> str:
    out = ""
    for i in range(107, 112):
        v = kg.get(row, i)
        if _ne_blank(v):
            if out != "":
                out += " "
            out += cstr(v)
    return out


def _flag(kg: Sheet, row: int, c1: int, c2: int, names: Sequence[str]) -> bool:
    for i in range(c1, c2 + 1):
        for nm in names:
            if _eq(kg.get(row, i), nm):
                return True
    return False


def _export(kg: Sheet, row: int) -> bool:
    """輸出か(積合せ票の EX と同じ決まり: 「納入先 改行 得意先」に4社のどれかが含まれる引当がある)。"""
    for k in range(1, 6):
        text = cstr(kg.get(row, 124 + k)) + "\n" + cstr(kg.get(row, 115 + k))
        if any(x in text for x in EXPORT_SLIP):
            return True
    return False


def _set_adjustment(kg: Sheet, ws: Sheet, form: dict[str, Any], data_row: int, target_row: int, export: bool,
                    two_way: bool, reinforced: bool, high: bool) -> None:
    """SetAdjustmentInfo"""
    prefix = "強化ﾊﾟﾚｯﾄ " if reinforced and not export else ""
    unit = _unit_count(form, data_row)
    adj = _adjust_numbers(kg, 1 if high else 2)
    if adj != "":
        text = prefix + "調整 " + adj
        if unit != "":
            text += "\n" + unit
        if export:
            text += "\n" + ("[EX2方向]" if two_way else "[EX]")
        ws.style(target_row, 2, sz=36.0)
    else:
        text = prefix + unit
        if export:
            text += "[EX2方向]" if two_way else "[EX]"
    col = 1 if high else 2
    if text != "":
        ws.set(target_row, col, text)
    ws.style(target_row, col, sz=36.0)


def _set_vc(kg: Sheet, ws: Sheet, form: dict[str, Any], data_row: int, col: int) -> None:
    """SetVCInfo"""
    a, b = cstr(kg.get(data_row, 113)), cstr(kg.get(data_row, 114))
    if a == b and a != "":
        ws.set(2, col, a)
        ws.set(3, col, "WVC")
    elif a != "" and b == "":
        ws.set(2, col, "A面" + a)
    elif a == "" and b != "":
        ws.set(2, col, "B面" + b)
    elif a != "" and b != "":
        ws.set(2, col, "A面" + a + "\n" + "B面" + b)
        ws.style(2, col, sz=43.0)
    elif cstr(ws.get(1, 2)) != PRE_AIM and not form.get("giji"):
        # VC なし → K 印(疑似引当のときは付けない)
        ws.shapes.append(_oval(110 + (col - 1) * 422.5, 11.25 + (col - 1) * 41.25, "K"))


def _reinforced(cho: Sheet) -> bool:
    """`FormAtu = Val(帳票!I2)`(Single) → 13 以下なら強化パレット"""
    return vc.f32(vc.vba_val(cstr(cho.get(2, 9)))) <= 13.0


def write_title(kg: Sheet, ws: Sheet, cho: Sheet, form: dict[str, Any]) -> None:
    """表題書き写し"""
    reinforced = _reinforced(cho)
    # 高精度(A列)
    ws.put(4, 1, kg.get(1, 106))
    ws.style(4, 1, sz=42.0)
    ws.put(6, 1, kg.get(1, 102))
    _set_adjustment(kg, ws, form, 2, 5, _export(kg, 1), _flag(kg, 1, 116, 120, TWO_WAY_TITLE),
                    False, True)
    _set_vc(kg, ws, form, 1, 1)
    # 中精度(B列)
    ws.put(4, 2, kg.get(2, 106))
    ws.style(4, 2, sz=42.0)
    ws.put(6, 2, kg.get(2, 102))
    _set_adjustment(kg, ws, form, 1, 5, _export(kg, 2), _flag(kg, 2, 116, 120, TWO_WAY_TITLE),
                    reinforced, False)
    _set_vc(kg, ws, form, 2, 2)
    # ProcessLotNo補完
    giji = bool(form.get("giji"))
    if _is_blank(ws.get(6, 2)) and not giji:
        ws.set(6, 2, cstr(ws.get(6, 1))[:6] + "2")
        ws.put(4, 2, ws.get(4, 1))
        ws.set(1, 2, PRE_AIM)
        ws.style(1, 2, va="c", al="l", sz=38.0)
        ws.set(3, 2, "")
        ws.set(5, 2, "")
    if cstr(ws.get(1, 2)) == PRE_AIM:
        ws.shapes = []                  # 表題の図形をすべて消す(高精度側の K 印も)
    if giji:
        ws.set(6, 2, cstr(ws.get(6, 1))[:6] + "2")
        ws.put(4, 2, ws.get(4, 1))
        ws.put(3, 2, ws.get(3, 1))
        unit = _unit_count(form, 1)
        text = "強化ﾊﾟﾚｯﾄ " if _reinforced(cho) else ""
        if unit != "":
            text += "\n" + unit
        ws.set(5, 2, text)
    ws.page = {"print_area": [1, 1, 6, 2], "landscape": True, "fit": True, "center_h": False, "center_v": False,
               "margins_in": [0.0] * 6}


# ---------------------------------------------------------------------------
# 積合せ票発行
# ---------------------------------------------------------------------------


def _slip_row(ws: Sheet, kg: Sheet, k: int, check_ex: bool) -> None:
    r = 5 + k
    ws.style(r, 5, sz=15.0)
    ws.style(r, 3, sz=15.0)
    ws.put(r, 5, kg.get(1, 106 + k))     # 調整NO
    ws.put(r, 3, kg.get(3, 106 + k))     # オーダーNO
    ws.set(r, 2, cstr(kg.get(1, 124 + k)) + "\n" + cstr(kg.get(1, 115 + k)))   # 納入先・得意先
    ws.style(r, 2, sz=11.0)
    if check_ex:
        b = cstr(ws.get(r, 2))
        if any(x in b for x in EXPORT_SLIP):
            ws.set(r, 8, "EX")
            ws.style(r, 8, sz=18.0)
            if TWO_WAY_SLIP in b:
                ws.set(r, 8, "EX2方向")
                ws.style(r, 8, sz=18.0)


def stack_slip(kg: Sheet, cho: Sheet) -> Sheet:
    """積合せ票発行"""
    end_row = cho.end_up(1)
    ws = template("積合せ票原紙", with_page=True)
    ws.name = SLIP
    ws.tab = BLUE
    ws.put(3, 7, kg.get(1, 106))
    ws.style(3, 7, sz=15.0)
    ws.put(3, 3, kg.get(1, 102))
    ws.style(3, 3, sz=15.0)
    ws.put(3, 14, cho.get(end_row + 3, 5))
    ws.style(3, 14, sz=15.0)
    flag = _flag(kg, 1, 125, 129, EXPORT_SLIP)
    # flag2(得意先 116〜120 の2方向)は VBA でも求めるだけで使っていない
    if _ne_blank(kg.get(1, 107)):          # 調整NO あり
        for k in range(5, 0, -1):
            if _ne_blank(kg.get(1, 106 + k)):
                _slip_row(ws, kg, k, check_ex=flag)
    else:                                   # 調整なし
        for k in range(5, 0, -1):
            if _ne_blank(kg.get(3, 106 + k)):
                _slip_row(ws, kg, k, check_ex=True)
    page = dict(ws.page)
    page.update({"print_area": [1, 1, 21, 17], "margins_in": [0.0, 0.0, 0.45, 0.0, 0.0, 0.0], "landscape": True,
                 "fit": True,
                 # 印刷ページでは A4 いっぱい(縁は印刷できない 6mm だけ)まで拡大する(利用者の指示)。
                 # Excel の「1ページに合わせる」は縮めるだけなので、VBA では余白が大きく残っていた
                 "fill": True})
    ws.page = page
    return ws


# ---------------------------------------------------------------------------
# 表題1枚で出力(積合せ: 複数ロットを1枚の表題に)
# ---------------------------------------------------------------------------


def selected_items(items: Sequence[Sequence[Any]], selected: Sequence[int]) -> str:
    """GetSelectedItems(LB1 の選んだ行の1列目を半角空白でつなぐ)。"""
    out = ""
    chosen = set(selected)
    for i, row in enumerate(items):
        if i not in chosen:
            continue
        v = cstr(row[0] if row else None)
        if out == "":
            if not (v == out):
                out = v
        else:
            if not (v == out):
                out = out + " " + v
    if out == "":
        return ""
    if out.endswith("_"):
        out = out[:-1]
    return out


def replace_end50_with51(s: str) -> str:
    parts = s.split(" ")
    return " ".join(p[:-2] + "51" if len(p) >= 2 and p[-2:] == "50" else p for p in parts)


def title_one(kg: Sheet, slip: Optional[Sheet], items: Sequence[Sequence[Any]], selected: Sequence[int]) -> Sheet:
    """表題1枚で出力(積合せ票へのロット数・テキストボックスの書き込みも)。"""
    ws = template("貼り付け用_2", with_page=True)
    ws.name = TITLE2
    ws.tab = YELLOW
    a, b = kg.get(1, 113), kg.get(1, 114)
    if _eq(a, b):
        ws.set(2, 1, cstr(a) + "_" + "WVC")
    elif _is_blank(b) and _ne_blank(a):
        ws.set(2, 1, "A面" + cstr(a))
    elif _is_blank(a) and _ne_blank(b):
        ws.set(2, 1, "B面" + cstr(b))
    elif _ne_blank(a) and _ne_blank(b):
        ws.set(2, 1, "A面" + cstr(a) + "\n" + "B面" + cstr(b))
        ws.style(2, 1, sz=43.0)
    temp = selected_items(items, selected)
    parts = [] if temp == "" else temp.split(" ")      # Split("", " ") は要素0個(UBound = -1)
    for i in range(0, min(len(parts) - 1, 6) + 1):
        ws.set(i + 5, 1, parts[i][:6] + "1")
    ws.put(3, 1, kg.get(1, 106))
    ws.style(3, 1, sz=42.0)
    if slip is None:
        raise VbaRuntimeError(9, "インデックスが有効範囲にありません(シート「積合せ票」がありません)")
    slip.set(3, 3, f"{len(parts)}Lot")
    slip.set(3, 14, "")
    text = replace_end50_with51(temp).replace(" ", "\r\n")
    slip.shapes = [s for s in slip.shapes if s.get("type") != "textbox"]
    slip.shapes.append({"type": "textbox", "left": 45.0, "top": 200.0, "width": 400.0, "height": 300.0,
                        "text": text, "size": 25, "font": "Meiryo UI", "color": "000000", "fill": "FFFFFF",
                        "line": 0.75, "line_color": "000000", "align": "l", "anchor": "t", "rotation": 0})
    return ws


# ---------------------------------------------------------------------------
# 直近Lot抜き取り(LB1 の候補: 同じ板厚の直近ロット)
# ---------------------------------------------------------------------------


def _single_cstr(x: float) -> str:
    """Single の CStr(有効7桁)。"""
    s = f"{x:.7g}"
    if "e" in s:
        return s
    if "." in s:
        s = s.rstrip("0").rstrip(".")
    return s


def _mtime_text(path: str) -> str:
    t = dt.datetime.fromtimestamp(os.path.getmtime(path)).replace(microsecond=0)
    return vc.vba_cstr_datetime(t)


def same_thickness(data_dir: str, folder: str, atu: float) -> str:
    """同一板厚抜取: LOTINFO.csv 1行目の 10 番目(製造板厚)が帳票の板厚と同じなら「LotNo_ITAINFO の更新日時」。"""
    lot_path = os.path.join(data_dir, folder, "LOTINFO.csv")
    ita_path = os.path.join(data_dir, folder, "ITAINFO.csv")
    if not os.path.isfile(lot_path):
        return ""
    if not os.path.isfile(ita_path):
        return ""
    modified = _mtime_text(ita_path)
    text = nas_data.read_text(lot_path)
    if text == "":
        raise VbaRuntimeError(9, f"インデックスが有効範囲にありません({lot_path} が空です)")
    first = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")[0]
    fields = first.split(",")
    if len(fields) - 1 >= 10 and vc.vba_val(_single_cstr(atu)) == vc.vba_val(fields[10]):
        return fields[1] + "_" + modified
    return ""


def _cdate_or(v: Any) -> Any:
    d = vc.parse_vba_datetime(v) if isinstance(v, str) and v != "" else None
    return d if d is not None else v


def _lt(a: Any, b: Any) -> bool:
    if isinstance(a, dt.datetime) and isinstance(b, dt.datetime):
        return a < b
    return compare_variants(a, b) < 0


def recent_lots(data_dir: str, cho: Sheet) -> Optional[list[list[str]]]:
    """直近Lot抜き取り。候補が1件もなければ None(VBA は LB1 を前のままにする)。"""
    atu = vc.f32(vc.vba_val(cstr(cho.get(2, 9))))
    path = os.path.join(data_dir, "DIRINFO2.csv")
    if not os.path.isfile(path):
        raise VbaRuntimeError(13, f"型が一致しません(ファイルが見つかりません: {path})")
    rows = nas_data._sort_desc_by_date(nas_data.vba_read_csv(path))
    found: list[list[str]] = []
    for i in range(0, 26):
        if i >= len(rows):
            raise VbaRuntimeError(9, f"インデックスが有効範囲にありません(DIRINFO2.csv が {len(rows)} 行しかありません)")
        row = rows[i]
        date = row[2] if len(row) > 2 else None
        if date is None or date == "":
            continue
        lot = row[1] or ""
        if lot[:1] != "" and vc.is_numeric(lot[:1]):
            continue                           # テスト材
        folder = row[0] or ""
        if not os.path.isdir(os.path.join(data_dir, folder, "P001")):
            continue
        hit = same_thickness(data_dir, folder, atu)
        if hit != "":
            if len(found) >= 25:
                raise VbaRuntimeError(9, "インデックスが有効範囲にありません(候補が25件を超えました)")
            parts = hit.split("_")
            found.append([parts[0], parts[1] if len(parts) > 1 else "", vc.format_fixed(atu, 1) + "mm"])
    if not found:
        return None
    # RemoveEmptyStringsFrom2DArray(25×3 の空文字を詰めて3列に並べ直す)
    flat = [v for r in found for v in r if v != ""]
    packed = [flat[i:i + 3] + [""] * (3 - len(flat[i:i + 3])) for i in range(0, len(flat), 3)]
    # SortArrayByColumn(…, 2, False): 2列目(日時)の降順、入れ替え方式(同じ日時の順は保たれない)
    n = len(packed)
    for i in range(0, n - 1):
        for j in range(i + 1, n):
            if _lt(_cdate_or(packed[i][1]), _cdate_or(packed[j][1])):
                packed[i], packed[j] = packed[j], packed[i]
    return packed
