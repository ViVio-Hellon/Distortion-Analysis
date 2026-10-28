"""板厚 3×3 点(ITAATSU.csv)の解析。VBA `板厚データ処理.板厚解析` / `ITA`。

ITAATSU.csv:
    1行目       min,max,差(μm)
    2〜10行目   点番号,X,Y,板厚(μm)   点1〜3: X=−1516.5、点4〜6: X=0、点7〜9: X=+1516.5
                                       (各列の中は Y=+752.5, 0, −752.5 の順)

VBA は値を `ITAATSU(a, b) As Single` に入れ、平均は Double で足して 9 で割り、
`Format$(c, 0)`(整数μmへ四捨五入)してから 1000 で割っていた。
最大・最小は Single(`maxE`/`minE`)、平均との差も整数μmへ四捨五入。
"""
from __future__ import annotations

from dataclasses import dataclass
from typing import Any, Optional

from . import vba_compat as vc
from .nas_data import csv_rows_as_cells, read_text


class ItaatsuError(ValueError):
    pass


@dataclass
class ItaatsuResult:
    raw: list[list[Any]]           # ITAATSU(a, b) a=1..10, b=1..4(Single化した値)
    xs: list[Any]                  # C6:E6
    ys: list[Any]                  # B7:B9
    grid_mm: list[list[float]]     # C7:E9(μm/1000、Single)
    average_mm: float              # C2
    max_mm: float                  # C3
    max_diff_mm: float             # D3
    min_mm: float                  # C4
    min_diff_mm: float             # D4

    def to_dict(self) -> dict:
        f3 = lambda v: vc.format_fixed(v, 3)
        return {
            "xs": [vc.general_text(x) for x in self.xs],
            "ys": [vc.general_text(y) for y in self.ys],
            "grid": [[f3(v) for v in row] for row in self.grid_mm],
            "grid_raw": self.grid_mm,
            "average": vc.general_text(self.average_mm),
            "maximum": vc.general_text(self.max_mm),
            "max_diff": vc.general_text(self.max_diff_mm),
            "minimum": vc.general_text(self.min_mm),
            "min_diff": vc.general_text(self.min_diff_mm),
            "laser": laser_edges(self),
        }

    def sheet_block(self) -> list[list[Any]]:
        """ITAATSU シート B2:E9(HIZUMI シートの B23:E30 へ写す範囲)。"""
        return [
            ["平均値", self.average_mm, None, None],
            ["最大値", self.max_mm, self.max_diff_mm, None],
            ["最小値", self.min_mm, self.min_diff_mm, None],
            [None, None, None, None],
            [None, self.xs[0], self.xs[1], self.xs[2]],
            [self.ys[0], self.grid_mm[0][0], self.grid_mm[0][1], self.grid_mm[0][2]],
            [self.ys[1], self.grid_mm[1][0], self.grid_mm[1][1], self.grid_mm[1][2]],
            [self.ys[2], self.grid_mm[2][0], self.grid_mm[2][1], self.grid_mm[2][2]],
        ]


def _single(v: Any) -> float:
    if v in (None, ""):
        return 0.0
    return vc.f32(vc.to_double(v))


def read(path: str) -> list[list[Any]]:
    """`ITAATSUCSV読込`: ITAATSU(a, b) = Cells(a, b)(a=1..10, b=1..4)を Single で。"""
    rows = csv_rows_as_cells(path)
    out = []
    for a in range(10):
        row = rows[a] if a < len(rows) else []
        out.append([_single(row[b]) if b < len(row) else 0.0 for b in range(4)])
    return out


def analyze_rows(it: list[list[float]]) -> ItaatsuResult:
    """`板厚解析`(ITAATSU は 0 始まりの [a-1][b-1] で受ける)。"""
    A = lambda a, b: it[a - 1][b - 1]
    xs = [A(2, 2), A(5, 2), A(8, 2)]
    ys = [A(2, 3), A(3, 3), A(4, 3)]
    grid = [
        [vc.f32(A(2, 4) / 1000), vc.f32(A(5, 4) / 1000), vc.f32(A(8, 4) / 1000)],
        [vc.f32(A(3, 4) / 1000), vc.f32(A(6, 4) / 1000), vc.f32(A(9, 4) / 1000)],
        [vc.f32(A(4, 4) / 1000), vc.f32(A(7, 4) / 1000), vc.f32(A(10, 4) / 1000)],
    ]
    b = 0.0
    for a in range(2, 11):
        b += A(a, 4)
    c = b / 9
    max_e = vc.f32(c)
    min_e = vc.f32(c)
    for a in range(2, 11):
        d = A(a, 4)
        if d > max_e:
            max_e = vc.f32(d)
        elif d < min_e:
            min_e = vc.f32(d)
    to_mm = lambda v: vc.to_double(vc.format_fixed(v, 0)) / 1000
    return ItaatsuResult(
        raw=it, xs=xs, ys=ys, grid_mm=grid,
        average_mm=to_mm(c),
        max_mm=to_mm(max_e), max_diff_mm=to_mm(max_e - c),
        min_mm=to_mm(min_e), min_diff_mm=to_mm(min_e - c),
    )


def analyze(path: str) -> ItaatsuResult:
    return analyze_rows(read(path))


def laser_edges(res: ItaatsuResult) -> dict:
    """GOT 補正(UserForm2)に使うレーザー値: 点7・8・9(X=+1516.5)の値/1000 を "0.000"。

    Label3 = 北ｴｯｼﾞ(ITAATSU(8,4))、Label4 = ｾﾝﾀｰ(9,4)、Label5 = 南ｴｯｼﾞ(10,4)
    """
    it = res.raw
    return {
        "north": vc.format_fixed(vc.f32(it[7][3] / 1000), 3),
        "center": vc.format_fixed(vc.f32(it[8][3] / 1000), 3),
        "south": vc.format_fixed(vc.f32(it[9][3] / 1000), 3),
    }


# ---------------------------------------------------------------------------
# 板厚合わせ(UserForm1 CommandButton13 が作っていた ITAATSU シートの下半分)
# ---------------------------------------------------------------------------

# マイクロメータ入力欄(結合セル)と、比べる測定値のセル。
# 上段: C13, F13, I13 ↔ C7, D7, E7 / 中段: C19, I19 ↔ C8, E8 / 下段: C26, F26, I26 ↔ C9, D9, E9
MATCH_POINTS = [
    ("上段", [("C13", 0, 0), ("F13", 0, 1), ("I13", 0, 2)]),
    ("中段", [("C19", 1, 0), ("I19", 1, 2)]),
    ("下段", [("C26", 2, 0), ("F26", 2, 1), ("I26", 2, 2)]),
]


def thickness_match(res: ItaatsuResult, micrometer: dict[str, Optional[float]]) -> list[dict]:
    """測定値・ﾏｲｸﾛﾒｰﾀ・補正値(=ﾏｲｸﾛ−測定)と段ごとの平均。

    VBA はセルの式 `=RC[-1]-RC[-2]` と `AVERAGE` だったので、ﾏｲｸﾛ欄が空なら 0 として引き、
    平均もその値を含める(Excel と同じ)。
    """
    out = []
    for name, pts in MATCH_POINTS:
        rows = []
        for cell, r, c in pts:
            measured = res.grid_mm[r][c]
            micro = micrometer.get(cell)
            corr = (micro or 0.0) - measured
            rows.append({"cell": cell, "measured": measured, "micrometer": micro, "correction": corr})
        avg = sum(x["correction"] for x in rows) / len(rows)
        out.append({"name": name, "points": rows, "average": avg})
    return out
