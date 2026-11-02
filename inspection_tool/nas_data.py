"""検査機がNASへ出すファイルの読み込み(DIRINFO2 / LOTINFO / ITAINFO / 板フォルダ)。

VBA版の対応:
- `ロットのindex作成` … ロット一覧(DIRINFO2 を日付降順)
- `DIRINFO2読込`       … 選んだ表示文字列からフォルダを探す
- `ComboBox2_Change`   … ロット選択時(ITAINFO の行数・板フォルダ・LOTINFO 1行目)
- `ComboBox3_Change`   … 板選択時(JYOUBAN/ITAATSU/FREESORI の有無、作業時刻)
- `ITAINFO読込3` / `LOTINFO読込` … 帳票出力用(Workbooks.Open でセル値として読む)

**VBA との違い(取り違え防止のみ・結果は同じ)**:
VBA は一覧を作った時点の並び順の番号(k)でフォルダを引き直していたため、
一覧を作った後に DIRINFO2 が更新される(検査機がリングバッファを書き進める)と
別のフォルダを読む恐れがあった。ここではフォルダ番号とロット文字列の組で
選択を表し、読むたびに DIRINFO2 と突き合わせる(`resolve_lot`)。
"""
from __future__ import annotations

import datetime as dt
import os
from dataclasses import dataclass, field
from typing import Any, Optional

from . import vba_compat as vc

# ---------------------------------------------------------------------------
# ファイル読み込み
# ---------------------------------------------------------------------------


def read_text(path: str) -> str:
    """検査機のテキストを読む。BOM があれば UTF-8、なければ CP932(読めなければ UTF-8)。読込先・行数・時間をログに書く。"""
    import time
    from . import logging_utils
    t0 = time.monotonic()
    with open(path, "rb") as f:
        raw = f.read()
    if raw.startswith(b"\xef\xbb\xbf"):
        text = raw[3:].decode("utf-8", errors="replace")
    else:
        try:
            text = raw.decode("cp932")
        except UnicodeDecodeError:
            text = raw.decode("utf-8", errors="replace")
    logging_utils.data_read(path, f"{text.count(chr(10)) + (1 if text and not text.endswith(chr(10)) else 0)}行",
                            time.monotonic() - t0, "検査データ")
    return text


def vba_read_csv(path: str) -> list[list[Optional[str]]]:
    """補助2 `ReadCSVFile` と同じ読み方。

    - CR を取り除いて LF で分ける → 空白だけの行は捨てる
    - 列数は1行目で決め、列数の違う行は全列 None(VBA では Empty のまま)
    - 値から `"` と `'` をすべて取り除く
    """
    text = read_text(path)
    lines = [ln for ln in text.replace("\r", "").split("\n") if ln.strip(" ") != ""]
    if not lines:
        raise ValueError(f"データがありません: {path}")
    ncol = len(lines[0].split(","))
    out: list[list[Optional[str]]] = []
    for ln in lines:
        items = ln.split(",")
        if len(items) == ncol:
            out.append([it.replace('"', "").replace("'", "") for it in items])
        else:
            out.append([None] * ncol)
    return out


def vba_line_count(path: str) -> int:
    """補助2 `GetCSVRowCount`(`Line Input #` で数える行数)。

    `Line Input` は CR か CRLF で行を区切り、LF だけでは区切らない。
    """
    with open(path, "rb") as f:
        raw = f.read()
    if not raw:
        return 0
    text = raw.replace(b"\r\n", b"\r")
    parts = text.split(b"\r")
    if parts and parts[-1] == b"":
        parts = parts[:-1]
    return len(parts)


def csv_rows_as_cells(path: str) -> list[list[Any]]:
    """CSV を `Workbooks.Open` で開いたときのセル値(行ごと)。"""
    text = read_text(path)
    rows: list[list[Any]] = []
    for ln in text.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        if ln == "":
            rows.append([])
            continue
        rows.append([vc.csv_cell(v) for v in ln.split(",")])
    while rows and not rows[-1]:
        rows.pop()
    return rows


# ---------------------------------------------------------------------------
# ロット一覧(DIRINFO2)
# ---------------------------------------------------------------------------


@dataclass
class LotEntry:
    folder_raw: str          # DIRINFO2 の1列目(そのまま)
    lot: str                 # DIRINFO2 の2列目(ロット文字列)
    date_text: str           # DIRINFO2 の3列目
    folder: str              # フォルダ名(VBA の folderName)
    label: str               # コンボボックスに出していた表示文字列

    @property
    def lot8(self) -> str:
        return self.lot[:8]


def _vba_numeric_lt(text: str, limit: float) -> bool:
    """`Variant(文字列) < 数値` の比較。数値にできない文字列は「数値より大きい」とみなす。

    (VBA では数値に変換できる文字列は数値として比べる。変換できない文字列を
    比べる分岐は、現場で一覧が出ている事実から「偽」と判断した。不明点一覧 参照)
    """
    if vc.is_numeric(text):
        return vc.to_double(text) < limit
    return False


def _folder_name(folder_raw: str, lot: str, test_mode: bool) -> str:
    """`ロットのindex作成` のフォルダ名の作り方(分岐をそのまま再現)。"""
    n = len(folder_raw)
    if _vba_numeric_lt(folder_raw, 10):
        if n < 3:
            return "00" + folder_raw
        return folder_raw  # n = 3
    if _vba_numeric_lt(lot, 100):
        if not test_mode:
            if n == 2:
                return "0" + folder_raw
            return folder_raw
        if n < 2:
            return "00" + folder_raw
        return folder_raw
    return folder_raw


def _sort_desc_by_date(rows: list[list[Optional[str]]]) -> list[list[Optional[str]]]:
    """補助2 `SortArray(…, 2, True, vbDate)` = 3列目の日付で降順の安定ソート。"""
    def key(r: list[Optional[str]]) -> float:
        v = r[2] if len(r) > 2 else None
        d = vc.parse_vba_datetime(v) if v else None
        return vc.to_serial(d) if d else 0.0
    return sorted(rows, key=key, reverse=True)


def list_lots(data_dir: str, test_mode: bool = False) -> list[LotEntry]:
    """`ロットのindex作成`。日付の新しい順、P001 フォルダがあるロットだけ。

    通常: ロット文字列の先頭が数字でないもの(テスト材以外)、表示はロット先頭8文字
    テスト材: 先頭が数字のもの、表示はロット文字列全体
    """
    rows = _sort_desc_by_date(vba_read_csv(os.path.join(data_dir, "DIRINFO2.csv")))
    out: list[LotEntry] = []
    for r in rows:
        if r[0] is None:
            continue
        folder_raw, lot, date_text = (r + [None, None, None])[:3]
        folder_raw = folder_raw or ""
        lot = lot or ""
        date_text = date_text or ""
        if date_text == "":
            continue
        first_is_num = vc.is_numeric(lot[:1]) and lot[:1] != ""
        if test_mode != first_is_num:
            continue
        folder = _folder_name(folder_raw, lot, test_mode)
        if not os.path.isdir(os.path.join(data_dir, folder, "P001")):
            continue
        shown = lot if test_mode else lot[:8]
        label = f"[{folder_raw}]  {date_text}  {shown}"
        out.append(LotEntry(folder_raw, lot, date_text, folder, label))
    return out


class LotChanged(Exception):
    """選んだロットが DIRINFO2 から消えた/入れ替わった。"""


def resolve_lot(data_dir: str, folder: str, lot: str, test_mode: bool = False) -> LotEntry:
    """フォルダ番号とロット文字列で、いまの DIRINFO2 の行を引く。

    入れ替わっていたら `LotChanged`(VBA は別フォルダを読んでいた所)。
    """
    for e in list_lots(data_dir, test_mode):
        if e.folder == folder and e.lot == lot:
            return e
    raise LotChanged("ロット一覧が更新されています。ロットを選び直してください。")


# ---------------------------------------------------------------------------
# ロットの中身
# ---------------------------------------------------------------------------


@dataclass
class LotInfo:
    """LOTINFO.csv 1行目。`fields` は 0 始まり(VBA の A_LOTINF)。"""

    fields: list[str]

    def get(self, i: int) -> str:
        return self.fields[i] if 0 <= i < len(self.fields) else ""

    # 画面のラベル(ComboBox2_Change)
    @property
    def material(self) -> str: return self.get(8)
    @property
    def temper(self) -> str: return self.get(9)
    @property
    def thickness_text(self) -> str: return vc.format_fixed(self.get(10), 3)
    @property
    def width_text(self) -> str: return vc.format_fixed(self.get(11), 1)
    @property
    def length_text(self) -> str: return vc.format_fixed(self.get(12), 1)
    @property
    def vc_upper(self) -> str: return self.get(14)
    @property
    def vc_lower(self) -> str: return self.get(15)
    @property
    def use_code(self) -> str: return self.get(19)
    @property
    def use_name(self) -> str: return self.get(20)

    def cell(self, a: int) -> Any:
        """`LOTINFO読込`(Workbooks.Open 経由)の LOTINFO(a) = Cells(1, a)。1始まり。"""
        return vc.csv_cell(self.get(a - 1))


def read_lotinfo(path: str) -> LotInfo:
    text = read_text(path)
    first = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")[0]
    return LotInfo(first.split(","))


def plate_name_for(n: Any) -> str:
    """`ITAINFO読込2` の板名(P00n / P0nn)。グローバル Num は常に 0 なので2桁以上は "P0"。"""
    s = vc.general_text(n) if not isinstance(n, str) else n
    try:
        v = vc.to_double(n)
    except ValueError:
        return ""
    if v < 10:
        return "P00" + s
    return "P0" + s


@dataclass
class PlateState:
    plate: str
    has_jyouban: bool
    has_itaatsu: bool
    has_freesori: bool
    work_period: str = ""     # Label28
    work_seconds: str = ""    # Label29


@dataclass
class LotState:
    entry: LotEntry
    has_itainfo: bool
    has_lotinfo: bool
    plate_count_label: str               # Label8(処理枚数)
    plates: list[str] = field(default_factory=list)
    lotinfo: Optional[LotInfo] = None


def lot_state(data_dir: str, entry: LotEntry) -> LotState:
    """`ComboBox2_Change` 相当。"""
    base = os.path.join(data_dir, entry.folder)
    itainfo = os.path.join(base, "ITAINFO.csv")
    lotinfo = os.path.join(base, "LOTINFO.csv")
    has_ita = os.path.isfile(itainfo)
    plates: list[str] = []
    count_label = ""
    if has_ita:
        count_label = str(vba_line_count(itainfo))
        for a in range(1, 51):
            p = f"P0{a:02d}"
            if os.path.isdir(os.path.join(base, p)):
                plates.append(p)
    li = read_lotinfo(lotinfo) if os.path.isfile(lotinfo) else None
    return LotState(entry, has_ita, li is not None, count_label, plates, li)


def plate_state(data_dir: str, entry: LotEntry, plate: str) -> PlateState:
    """`ComboBox3_Change` 相当(ファイルの有無と作業時刻)。"""
    base = os.path.join(data_dir, entry.folder)
    pdir = os.path.join(base, plate)
    st = PlateState(
        plate,
        os.path.isfile(os.path.join(pdir, "JYOUBAN.csv")),
        os.path.isfile(os.path.join(pdir, "ITAATSU.csv")),
        os.path.isfile(os.path.join(pdir, "FREESORI.csv")),
    )
    itainfo = os.path.join(base, "ITAINFO.csv")
    if os.path.isfile(itainfo):
        rows = csv_rows_as_cells(itainfo)
        max_row = _last_row_col_a(rows)
        for i in range(max_row):
            c1 = _cell(rows, i, 0)
            if plate_name_for(c1) == plate:
                start, end = _cell(rows, i, 7), _cell(rows, i, 8)
                st.work_period = f"{_cstr(start)}　～　{_cstr(end)}"
                try:
                    ds = vc.to_double(end) - vc.to_double(start)
                    first_start = vc.to_double(_cell(rows, 0, 7))
                    last_end = vc.to_double(_cell(rows, max_row - 1, 8))
                    st.work_seconds = (
                        vc.format_fixed(ds * 24 * 60 * 60, 0) + "秒"
                        + " (" + vc.format_fixed(ds * 24 * 60, 1) + "分) "
                        + " (ロット作業時間 " + vc.format_fixed(last_end - first_start, 1) + "日/ﾛｯﾄ) "
                    )
                except ValueError:
                    st.work_seconds = ""
    return st


def _cell(rows: list[list[Any]], r: int, c: int) -> Any:
    if r < 0 or r >= len(rows):
        return None
    row = rows[r]
    return row[c] if c < len(row) else None


def _last_row_col_a(rows: list[list[Any]]) -> int:
    """`Cells(Rows.Count, 1).End(xlUp).Row`(A列の最終行。1始まりの行数)。"""
    for i in range(len(rows) - 1, -1, -1):
        if _cell(rows, i, 0) not in (None, ""):
            return i + 1
    return 0


def _cstr(v: Any) -> str:
    if isinstance(v, dt.datetime):
        return vc.vba_cstr_datetime(v)
    return vc.general_text(v)


def read_itainfo_cells(path: str) -> list[list[Any]]:
    """`ITAINFO読込3`: ITAINFO(a, b) = Cells(a, b)(a=1..最終行, b=1..40)。"""
    rows = csv_rows_as_cells(path)
    n = _last_row_col_a(rows)
    out = []
    for i in range(n):
        out.append([_cell(rows, i, b) for b in range(40)])
    return out
