"""定盤ゼロ点データ出力(UserForm1 CommandButton32 / 16、シート「定盤ゼロ点」)。

DebugHizumiHosei*.csv: 1行目 = X 座標(1列目は空)、1列目 = Y 座標、残りが値。80行 × 42列。

VBA の手順:
- `HizumiHosei読込`: HizumiHosei(a, b) = Cells(a, b)(Single、a=1..最終行, b=1..42)
- シートへ Val(値) を 80 × 42 で書き、B2:AP80 に3色カラースケール
- 統計(AS3:AT8): 平均 / 最大 / 最小 / 最大−最小 / 中央値 / 最頻値 を R2C2:R80C42 で(表示 "0")
- 2行目・2列目以降で「値 <= 閾値」のセルに緑枠、一覧(行=Y, 列=X, 数値)を AS11 から
"""
from __future__ import annotations

from collections import Counter
from dataclasses import dataclass
from typing import Any, Optional

from . import vba_compat as vc
from .nas_data import csv_rows_as_cells

ROWS, COLS = 80, 42


@dataclass
class ZeroPointResult:
    file_name: str
    grid: list[list[float]]           # [80][42](1行目・1列目は座標)
    average: float
    maximum: float
    minimum: float
    median: float
    mode: Optional[float]             # 重複がなければ None(Excel では #N/A)
    threshold: str
    hits: list[dict]                  # 行(Y)・列(X)・数値
    marked: list[list[bool]]

    def to_dict(self) -> dict:
        f0 = lambda v: vc.format_fixed(v, 0)
        return {
            "file_name": self.file_name,
            "grid": self.grid,
            "marked": self.marked,
            "stats": {
                "average": f0(self.average), "maximum": f0(self.maximum), "minimum": f0(self.minimum),
                "difference": f0(self.maximum - self.minimum), "median": f0(self.median),
                "mode": "#N/A" if self.mode is None else f0(self.mode),
            },
            "threshold": self.threshold,
            "hits": self.hits,
        }


def _excel_median(vals: list[float]) -> float:
    s = sorted(vals)
    n = len(s)
    return s[n // 2] if n % 2 else (s[n // 2 - 1] + s[n // 2]) / 2


def _excel_mode(vals: list[float]) -> Optional[float]:
    """Excel `MODE`: 最も多い値。同数なら範囲内で先に出てくる値。重複なしは #N/A。"""
    cnt = Counter(vals)
    best = max(cnt.values())
    if best < 2:
        return None
    for v in vals:
        if cnt[v] == best:
            return v
    return None


def analyze(path: str, file_name: str, threshold: Any) -> ZeroPointResult:
    rows = csv_rows_as_cells(path)
    max_row = 0
    for i in range(len(rows) - 1, -1, -1):
        if rows[i] and rows[i][0] not in (None, ""):
            max_row = i + 1
            break
    hh = [[0.0] * (COLS + 1) for _ in range(ROWS + 1)]
    for a in range(1, max_row + 1):
        row = rows[a - 1]
        for b in range(1, COLS + 1):
            v = row[b - 1] if b - 1 < len(row) else None
            hh[a][b] = vc.f32(vc.to_double(v)) if v not in (None, "") and vc.is_numeric(v) else 0.0
    grid = [[vc.vba_val(hh[a][b]) for b in range(1, COLS + 1)] for a in range(1, ROWS + 1)]
    area = [grid[r][c] for r in range(1, ROWS) for c in range(1, COLS)]  # B2:AP80
    try:
        thr = vc.to_double(threshold)
    except ValueError:
        raise ValueError("閾値は数値で入力してください")
    hits = []
    marked = [[False] * COLS for _ in range(ROWS)]
    for a in range(1, ROWS + 1):
        for b in range(1, COLS + 1):
            if a >= 2 and b >= 2 and hh[a][b] <= thr:
                hits.append({"row": vc.general_text(hh[a][1]), "col": vc.general_text(hh[1][b]),
                             "value": vc.general_text(hh[a][b])})
                marked[a - 1][b - 1] = True
    return ZeroPointResult(
        file_name=file_name, grid=grid,
        average=sum(area) / len(area), maximum=max(area), minimum=min(area),
        median=_excel_median(area), mode=_excel_mode(area),
        threshold=vc.general_text(thr), hits=hits, marked=marked,
    )
