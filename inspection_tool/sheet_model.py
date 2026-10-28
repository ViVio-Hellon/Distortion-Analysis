"""Excel シートの代わり(値・書式・罫線)と、VBA の Variant 比較。

帳票などの VBA の手続きはセル番地でつながっている(ある手続きが書いたセルを次の手続きが読み直す)。
そのため Python 側も「値と書式を持つシート」を持ち、VBA と同じ番地・同じ順番で読み書きする。

書式はセルごとに次のキーを持つ(無いキーは既定):
    fc 文字色 "RRGGBB" / bg 塗り "RRGGBB" / u 下線 / b 太字 / sz 文字サイズ / fn フォント名
    al 横位置("l" 左 / "c" 中央 / "r" 右) / va 縦位置("t" 上 / "c" 中央。無ければ下) / w 折り返す
    bd 罫線 [左, 上, 右, 下]("" なし / "t" 細線 / "m" 中太線 / "d" 破線) / dg 右上がり斜線
列ごとの既定(列全体に書式を付けた場合)は `col_fmt`、シート全体は `base`。
表題・積合せ票のように紙面の形が決まっているシートは、列幅(文字数)・行の高さ(pt)・
セルの結合・図形(楕円・テキストボックス)・ページ設定も持つ。
"""
from __future__ import annotations

import datetime as dt
import unicodedata
from typing import Any, Callable, Iterable, Optional

from . import vba_compat as vc

Cell = tuple[int, int]


class VbaRuntimeError(Exception):
    """VBA の実行時エラー(ここで処理が止まる)。"""

    def __init__(self, number: int, message: str) -> None:
        super().__init__(f"実行時エラー{number}: {message}")
        self.number = number
        self.detail = message


def rgb(r: int, g: int, b: int) -> str:
    return f"{int(r):02X}{int(g):02X}{int(b):02X}"


BLACK = rgb(0, 0, 0)


# ---------------------------------------------------------------------------
# VBA の文字列化・比較
# ---------------------------------------------------------------------------


def cstr(v: Any) -> str:
    """VBA `CStr`(日本語環境)。セルの値を文字列として扱うとき。"""
    if v is None:
        return ""
    if isinstance(v, bool):
        return "True" if v else "False"
    if isinstance(v, (int, float)):
        return vc.vba_str_num(float(v))
    if isinstance(v, dt.datetime):
        return vc.vba_cstr_datetime(v)
    if isinstance(v, dt.time):
        return f"{v.hour}:{v.minute:02d}:{v.second:02d}"
    if isinstance(v, dt.date):
        return f"{v.year:04d}/{v.month:02d}/{v.day:02d}"
    return str(v)


def _num(v: Any) -> Optional[float]:
    """数値として扱える値なら float(日付はシリアル)。"""
    if isinstance(v, bool):
        return -1.0 if v else 0.0
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, (dt.datetime, dt.date, dt.time)):
        return vc.to_serial(v)
    return None


def _cmp(a: Any, b: Any) -> int:
    return (a > b) - (a < b)


def compare_literal(cell: Any, lit: Any) -> int:
    """`セル(Variant) 演算子 定数` の比較(-1/0/1)。

    VBA の規則:
    - 定数が文字列 → 文字列比較(空セルは "")
    - 定数が数値(Boolean も数値) → 数値比較。空セルは 0。
      数値にできない文字列のセルは「型が一致しません」(実行時エラー13)
    """
    if isinstance(lit, str):
        return _cmp(cstr(cell), lit)
    ln = _num(lit)
    if cell is None:
        return _cmp(0.0, ln)
    cn = _num(cell)
    if cn is None:
        s = str(cell)
        if vc.is_numeric(s):
            cn = float(s.strip().replace(",", ""))
        else:
            raise VbaRuntimeError(13, f"型が一致しません(「{s}」を数値と比べています)")
    return _cmp(cn, ln)


def eq(cell: Any, lit: Any) -> bool:
    return compare_literal(cell, lit) == 0


def compare_variants(a: Any, b: Any) -> int:
    """Variant 同士の比較(セルとセル、セルと配列の要素)。

    数値どうし→数値、文字列どうし→文字列、数値と文字列→数値の方が小さい、
    Empty は相手が数値なら 0、文字列なら "" として比べる。
    """
    if a is None and b is None:
        return 0
    an, bn = _num(a), _num(b)
    if a is None:
        return _cmp(0.0, bn) if bn is not None else _cmp("", str(b))
    if b is None:
        return _cmp(an, 0.0) if an is not None else _cmp(str(a), "")
    if an is not None and bn is not None:
        return _cmp(an, bn)
    if an is not None:
        return -1
    if bn is not None:
        return 1
    return _cmp(str(a), str(b))


def to_double_cell(v: Any) -> float:
    """`Dim x As Double: x = セル` の代入(空は 0、数値にならない文字列はエラー13)。"""
    if v is None:
        return 0.0
    n = _num(v)
    if n is not None:
        return n
    s = str(v)
    if vc.is_numeric(s):
        return float(s.strip().replace(",", ""))
    raise VbaRuntimeError(13, f"型が一致しません(「{s}」を数値にできません)")


def vba_replace(v: Any, find: str, repl: str) -> str:
    """`Replace(セル.Value, find, repl)`。"""
    return cstr(v).replace(find, repl)


# ---------------------------------------------------------------------------
# 並び替え(Excel の Sort。日本語は ふりがな順=読み/JIS 順)
# ---------------------------------------------------------------------------


def _ja_char_key(ch: str) -> tuple[int, int, int]:
    n = unicodedata.normalize("NFKC", ch)
    d = unicodedata.normalize("NFD", n)
    base = d[0] if d else ch
    voiced = 1 if "゙" in d else (2 if "゚" in d else 0)
    o = ord(base)
    if base.isdigit():
        return (1, o, 0)
    if "a" <= base.lower() <= "z":
        return (2, ord(base.lower()), 0)
    if 0x3041 <= o <= 0x3096:            # ひらがな
        return (3, o, voiced)
    if 0x30A1 <= o <= 0x30F6:            # カタカナ(ひらがなと同じ並び)
        return (3, o - 0x60, voiced)
    if o == 0x30FC:                      # 長音
        return (3, 0x3040, 0)
    try:
        code = int.from_bytes(base.encode("cp932"), "big")
    except UnicodeEncodeError:
        code = 0xFFFF + o
    if 0x889F <= code <= 0xEAA4 or 0xED40 <= code <= 0xFC4B:   # 漢字(JIS 第1水準は読み順)
        return (4, code, 0)
    return (0, code, 0)                  # 記号


def ja_text_key(s: str) -> tuple:
    keys = [_ja_char_key(ch) for ch in s]
    primary = tuple((k[0], k[1]) for k in keys)
    secondary = tuple(k[2] for k in keys)
    return (primary, secondary)


def excel_sort_key(v: Any) -> tuple:
    """昇順の並び: 数値 < 文字列 < 論理値。空は呼び出し側で末尾へ。"""
    if isinstance(v, bool):
        return (2, int(v))
    n = _num(v)
    if n is not None:
        return (0, n)
    return (1, ja_text_key(str(v)))


# ---------------------------------------------------------------------------
# シート
# ---------------------------------------------------------------------------


def _enc(v: Any) -> Any:
    if isinstance(v, dt.datetime):
        return {"d": v.isoformat()}
    if isinstance(v, dt.time):
        return {"t": v.isoformat()}
    return v


def _dec(v: Any) -> Any:
    if isinstance(v, dict):
        if "d" in v:
            return dt.datetime.fromisoformat(v["d"])
        if "t" in v:
            return dt.time.fromisoformat(v["t"])
    return v


class Sheet:
    def __init__(self, name: str = "Sheet1") -> None:
        self.name = name
        self.values: dict[Cell, Any] = {}
        self.fmt: dict[Cell, dict[str, Any]] = {}
        self.col_fmt: dict[int, dict[str, Any]] = {}
        self.base: dict[str, Any] = {}
        self.hidden_cols: set[int] = set()
        self.page: dict[str, Any] = {}
        self.col_widths: dict[int, float] = {}      # 文字数(Excel の列幅)
        self.row_heights: dict[int, float] = {}     # pt
        self.default_col_width = 9.0
        self.default_row_height = 18.75
        self.merges: list[list[int]] = []           # [r1, c1, r2, c2]
        self.shapes: list[dict[str, Any]] = []      # 図形(位置・大きさは pt)
        self.tab = ""                               # シート見出しの色

    # -- 値 --
    def get(self, r: int, c: int) -> Any:
        return self.values.get((r, c))

    def set(self, r: int, c: int, v: Any) -> None:
        """`Cells(r, c) = v`(Excel が文字列を数値・日付へ変換する)。"""
        val = vc.cell_value(v)
        if val is None:
            self.values.pop((r, c), None)
        else:
            self.values[(r, c)] = val

    def put(self, r: int, c: int, v: Any) -> None:
        """`Cells(r, c) = 別のセル`(セルからセルへ写すときは型のまま入る。"04103685" は文字のまま)。"""
        if v is None:
            self.values.pop((r, c), None)
        else:
            self.values[(r, c)] = v

    def clear(self, r1: int, c1: int, r2: int, c2: int) -> None:
        """`Range.Clear`(値と書式を消す)。"""
        for key in [k for k in self.values if r1 <= k[0] <= r2 and c1 <= k[1] <= c2]:
            del self.values[key]
        for key in [k for k in self.fmt if r1 <= k[0] <= r2 and c1 <= k[1] <= c2]:
            del self.fmt[key]

    def clear_contents(self, r1: int, c1: int, r2: int, c2: int) -> None:
        for (r, c) in list(self.values):
            if r1 <= r <= r2 and c1 <= c <= c2:
                del self.values[(r, c)]

    def end_up(self, c: int) -> int:
        """`Cells(Rows.Count, c).End(xlUp).Row`(その列に何もなければ 1)。"""
        rows = [r for (r, cc) in self.values if cc == c]
        return max(rows) if rows else 1

    def end_down(self, r: int, c: int) -> int:
        """`Cells(r, c).End(xlDown).Row`(続いている値の最後。下が空なら次の値まで)。"""
        if self.get(r, c) is None or self.get(r + 1, c) is None:
            below = [rr for (rr, cc) in self.values if cc == c and rr > r]
            return min(below) if below else 1048576
        rr = r
        while self.get(rr + 1, c) is not None:
            rr += 1
        return rr

    # -- 書式 --
    def _f(self, r: int, c: int) -> dict[str, Any]:
        return self.fmt.setdefault((r, c), {})

    def style(self, r: int, c: int, **kw: Any) -> None:
        f = self._f(r, c)
        for k, v in kw.items():
            if v is None:
                f.pop(k, None)
            else:
                f[k] = v

    def font_color(self, r: int, c: int, color: str) -> None:
        self.style(r, c, fc=None if color == BLACK else color)

    def fill(self, r: int, c: int, color: Optional[str]) -> None:
        self.style(r, c, bg=color)

    def effective(self, r: int, c: int) -> dict[str, Any]:
        out = dict(self.base)
        out.update(self.col_fmt.get(c, {}))
        out.update(self.fmt.get((r, c), {}))
        return out

    def column_style(self, c1: int, c2: int, **kw: Any) -> None:
        """`Columns("X:Y").Font.xxx = …`: 列の既定を変え、列内の各セルの同じ設定を外す。"""
        for c in range(c1, c2 + 1):
            cf = self.col_fmt.setdefault(c, {})
            for k, v in kw.items():
                if v is None:
                    cf.pop(k, None)
                else:
                    cf[k] = v
            for (r, cc), f in self.fmt.items():
                if cc == c:
                    for k in kw:
                        f.pop(k, None)

    def clear_column(self, c: int) -> None:
        """`Columns(c).Clear`(値と書式を消す)。"""
        for key in [k for k in self.values if k[1] == c]:
            del self.values[key]
        for key in [k for k in self.fmt if k[1] == c]:
            del self.fmt[key]
        self.col_fmt.pop(c, None)
        # 隣の列の、この列に接する罫線も消える
        for (r, cc), f in self.fmt.items():
            bd = f.get("bd")
            if bd and cc == c - 1:
                bd[2] = ""
            if bd and cc == c + 1:
                bd[0] = ""

    # -- 罫線 --
    def _edge(self, r: int, c: int, side: int, w: str) -> None:
        f = self._f(r, c)
        bd = f.setdefault("bd", ["", "", "", ""])
        bd[side] = w
        # 隣のセルの向かい側の線も同じにする(Excel は1本の線として扱う)
        nr, nc, ns = {0: (r, c - 1, 2), 1: (r - 1, c, 3), 2: (r, c + 1, 0), 3: (r + 1, c, 1)}[side]
        if nr >= 1 and nc >= 1:
            g = self._f(nr, nc)
            gb = g.setdefault("bd", ["", "", "", ""])
            gb[ns] = w

    def borders(self, r1: int, c1: int, r2: int, c2: int, outer: str, inner: str) -> None:
        """範囲の外枠を outer、内側を inner にする("" は線なし)。"""
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                self._edge(r, c, 0, outer if c == c1 else inner)
                self._edge(r, c, 2, outer if c == c2 else inner)
                self._edge(r, c, 1, outer if r == r1 else inner)
                self._edge(r, c, 3, outer if r == r2 else inner)

    def edge(self, r: int, c: int, side: str, w: str) -> None:
        self._edge(r, c, "ltrb".index(side), w)

    def diagonal(self, r: int, c: int, on: bool) -> None:
        self.style(r, c, dg=True if on else None)

    # -- 並び替え(`Range.Sort` / Header=xlYes) --
    def sort_rows(self, r1: int, c1: int, r2: int, c2: int, key_col: int, descending: bool = False,
                  also: Iterable[tuple[int, int]] = ()) -> None:
        """r1 は見出し行。r1+1..r2 の行を key_col で並べ替え、c1..c2 の値と書式を動かす。

        Excel と同じく安定ソートで、キーが空の行は昇順・降順どちらでも末尾。
        also の列範囲 [(開始列, 終了列), …] も同じ並びで動かす(範囲外でも行と一緒に動かしたい列)。
        """
        rows = list(range(r1 + 1, r2 + 1))
        blanks = [r for r in rows if self.get(r, key_col) is None]
        filled = [r for r in rows if self.get(r, key_col) is not None]
        filled.sort(key=lambda r: excel_sort_key(self.get(r, key_col)), reverse=descending)
        order = filled + blanks
        cols = list(range(c1, c2 + 1)) + [c for a, b in also for c in range(a, b + 1)]
        snap_v = {(r, c): self.values.get((r, c)) for r in rows for c in cols}
        snap_f = {(r, c): self.fmt.get((r, c)) for r in rows for c in cols}
        for dst, src in zip(rows, order):
            for c in cols:
                v = snap_v[(src, c)]
                if v is None:
                    self.values.pop((dst, c), None)
                else:
                    self.values[(dst, c)] = v
                f = snap_f[(src, c)]
                if f is None:
                    self.fmt.pop((dst, c), None)
                else:
                    self.fmt[(dst, c)] = {k: (list(x) if isinstance(x, list) else x) for k, x in f.items()}

    # -- 保存 --
    def to_doc(self) -> dict[str, Any]:
        return {
            "name": self.name,
            "values": [[r, c, _enc(v)] for (r, c), v in sorted(self.values.items())],
            "fmt": [[r, c, f] for (r, c), f in sorted(self.fmt.items()) if f],
            "col_fmt": {str(c): f for c, f in self.col_fmt.items() if f},
            "base": self.base,
            "hidden_cols": sorted(self.hidden_cols),
            "page": self.page,
            "col_widths": {str(c): w for c, w in self.col_widths.items()},
            "row_heights": {str(r): h for r, h in self.row_heights.items()},
            "default_col_width": self.default_col_width,
            "default_row_height": self.default_row_height,
            "merges": self.merges,
            "shapes": self.shapes,
            "tab": self.tab,
        }

    @classmethod
    def from_doc(cls, d: dict[str, Any]) -> "Sheet":
        s = cls(d.get("name", "Sheet1"))
        s.values = {(r, c): _dec(v) for r, c, v in d.get("values", [])}
        s.fmt = {(r, c): f for r, c, f in d.get("fmt", [])}
        s.col_fmt = {int(c): f for c, f in d.get("col_fmt", {}).items()}
        s.base = d.get("base", {})
        s.hidden_cols = set(d.get("hidden_cols", []))
        s.page = d.get("page", {})
        s.col_widths = {int(c): float(w) for c, w in d.get("col_widths", {}).items()}
        s.row_heights = {int(r): float(h) for r, h in d.get("row_heights", {}).items()}
        s.default_col_width = float(d.get("default_col_width", 9.0))
        s.default_row_height = float(d.get("default_row_height", 18.75))
        s.merges = [list(m) for m in d.get("merges", [])]
        s.shapes = [dict(x) for x in d.get("shapes", [])]
        s.tab = d.get("tab", "")
        return s

    def copy(self) -> "Sheet":
        return Sheet.from_doc(self.to_doc())

    def used_rows(self) -> int:
        rows = [r for (r, _c) in self.values] + [r for (r, _c), f in self.fmt.items() if f]
        return max(rows) if rows else 1


# ---------------------------------------------------------------------------
# 確認(MsgBox / InputBox)
# ---------------------------------------------------------------------------


class NeedAnswer(Exception):
    """続けるには利用者の答えが要る(画面で聞いて、答えを足してやり直す)。"""

    def __init__(self, index: int, kind: str, text: str, default: str = "") -> None:
        super().__init__(text)
        self.index, self.kind, self.text, self.default = index, kind, text, default

    def to_dict(self) -> dict[str, Any]:
        return {"index": self.index, "kind": self.kind, "text": self.text, "default": self.default}


class Asker:
    """VBA の MsgBox(はい/いいえ)・InputBox・お知らせ MsgBox の代わり。

    手続きは保存前の状態から毎回やり直す。答えは聞いた順に `answers` に入っている。
    足りなければ NeedAnswer を投げ、全部そろったときだけ結果を保存する。
    """

    def __init__(self, answers: Optional[Iterable[Any]] = None) -> None:
        self.answers = list(answers or [])
        self.pos = 0
        self.notices: list[str] = []

    def _next(self, kind: str, text: str, default: str = "") -> Any:
        if self.pos < len(self.answers):
            a = self.answers[self.pos]
            self.pos += 1
            return a
        raise NeedAnswer(self.pos, kind, text, default)

    def yes_no(self, text: str) -> bool:
        a = self._next("yesno", text)
        return a is True or a == "yes" or a == "はい"

    def input(self, text: str) -> str:
        """InputBox。キャンセルも "" を返す(VBA と同じ)。"""
        a = self._next("input", text)
        return "" if a is None else str(a)

    def info(self, text: str) -> None:
        self.notices.append(text)


def run_cells(r1: int, r2: int) -> Iterable[int]:
    return range(r1, r2 + 1)


Op = Callable[[Sheet, Asker], Any]
