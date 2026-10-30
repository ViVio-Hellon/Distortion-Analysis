"""定盤歪の解析(VBA `定盤データ処理.歪解析` と、HIZUMI シートに出していた内容)。

VBA の手順と同じ順で計算する:

1. HIZUMI 節の 861 点を読む(`BaseDATA` は Single)
2. 「異常値除去」を選んだとき: 値 >= 100000 または <= 3500 を 0 にし、
   ファイル順に見て 0 の点を「1つ前の点」(前も 0 なら「1つ後の点」)で置き換える。
   置き換えた点は赤枠(`anomaly`)。後ろの点も異常なら 0 のまま残る
3. シートの配置: ファイルの i 行目(Y)・j 列目(X)を、シート上の
   行 41-i・列 21-j に置く(左上が X=−759, Y=+1521.2)
4. 平均・最大・最小・差(Excel の AVERAGE/MAX/MIN、表示は "0")
5. 幅反り = 41行それぞれの (最大−最小) の最大、丈反り = 21列の同じもの(Single)
6. 歪算出(旧方式) = OBLIQUEHIZUMI の9値をそのまま表示

VBA の `旧方式歪値算出` は再計算していたが結果の書き出しがコメントアウト
されており、画面にも紙にも出ていない。ここでも出さない。
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any

from . import vba_compat as vc
from .jyouban import Jyouban, JyoubanError

NY, NX = 41, 21
ANOMALY_HIGH = 100000
ANOMALY_LOW = 3500

# 歪算出位置表示のボタン(UserForm1 CommandButton2〜10)が枠を付けるセル。
# (グリッド行, グリッド列) はシート配置での位置(0始まり、左上=(0,0))
POSITION_ORDER = ("LT", "LU", "LD", "UP", "CT", "DW", "RU", "RD", "RT")
POSITIONS: dict[str, list[tuple[int, int]]] = {
    "LT": [(39, c) for c in range(3, 18)],
    "LU": [(23 + 2 * n, 8 - n) for n in range(7)],
    "LD": [(23 + 2 * n, 12 + n) for n in range(7)],
    "UP": [(r, 19) for r in range(13, 28)],
    "CT": [(20, c) for c in range(3, 18)],
    "DW": [(r, 1) for r in range(13, 28)],
    "RU": [(5 + 2 * n, 2 + n) for n in range(7)],
    "RD": [(5 + 2 * n, 18 - n) for n in range(7)],
    "RT": [(1, c) for c in range(3, 18)],
}

# HIZUMI シート B47 に書いていた説明(印刷範囲外)
EXPLANATION = (
    "歪算出計算式について。左上を(0,0)とし、\n下記座標データの最大-最小を各ポイントの歪としています。\n"
    "2D対象座標LT=39,3 39,4 39,5 39,6 39,7 39,8 39,9 39,10 39,11 39,12 39,13 39,14 39,15 39,16 39,17\n"
    "2D対象座標LU=23,8 25,7 27,6 29,5 31,4 33,3 35,2\n"
    "2D対象座標LD=23,12 25,13 27,14 29,15 31,16 33,17 35,18\n"
    "2D対象座標UP=13,19 14,19 15,19 16,19 17,19 18,19 19,19 20,19 21,19 22,19 23,19 24,19 25,19 26,19 27,19\n"
    "2D対象座標CT=20,3 20,4 20,5 20,6 20,7 20,8 20,9 20,10 20,11 20,12 20,13 20,14 20,15 20,16 20,17\n"
    "2D対象座標DW=13,1 14,1 15,1 16,1 17,1 18,1 19,1 20,1 21,1 22,1 23,1 24,1 25,1 26,1 27,1\n"
    "2D対象座標RU=5,2 7,3 9,4 11,5 13,6 15,7 17,8\n"
    "2D対象座標RT=1,3 1,4 1,5 1,6 1,7 1,8 1,9 1,10 1,11 1,12 1,13 1,14 1,15 1,16 1,17\n"
    "2D対象座標RD=5,18 7,17 9,16 11,15 13,14 15,13 17,12"
)


@dataclass
class HizumiResult:
    grid: list[list[float]]                 # [41][21] シート配置
    anomaly: list[list[bool]]               # 置き換えたセル
    x_axis: list[Any]                       # 21個(H4:AB4)
    y_axis: list[Any]                       # 41個(G5:G45)
    average: float
    maximum: float
    minimum: float
    haba_rows: list[float]                  # 各行(41)の最大−最小(Single)
    take_cols: list[float]                  # 各列(21)の最大−最小(Single)
    haba_max: float                         # 幅反り(C8)
    take_max: float                         # 丈反り(C9)
    oblique: list[tuple[str, Any]]          # 歪算出(C12:C20)
    remove_anomaly: bool
    anomaly_count: int = 0
    anomaly_found: int = 0       # 異常値(上限以上・下限以下)の点数。除去するかどうかに関係なく数える
    raw_points: int = 0
    notes: list[str] = field(default_factory=list)

    @property
    def difference(self) -> float:
        return self.maximum - self.minimum

    def stat_text(self, v: float) -> str:
        """C3:C6 の表示形式 "0"。"""
        return vc.format_fixed(v, 0)

    def to_dict(self) -> dict:
        return {
            "grid": self.grid,
            "anomaly": self.anomaly,
            "x_axis": [vc.format_fixed(x, 0) if x not in (None, "") else "" for x in self.x_axis],
            "y_axis": [vc.format_fixed(y, 0) if y not in (None, "") else "" for y in self.y_axis],
            "x_axis_raw": self.x_axis,
            "y_axis_raw": self.y_axis,
            "stats": {
                "average": self.stat_text(self.average),
                "maximum": self.stat_text(self.maximum),
                "minimum": self.stat_text(self.minimum),
                "difference": self.stat_text(self.difference),
                "haba": vc.general_text(self.haba_max),
                "take": vc.general_text(self.take_max),
            },
            "oblique": [{"name": k, "value": vc.general_text(v)} for k, v in self.oblique],
            "positions": {k: POSITIONS[k] for k in POSITION_ORDER},
            "remove_anomaly": self.remove_anomaly,
            "anomaly_count": self.anomaly_count,
            "anomaly_found": self.anomaly_found,
            "notes": self.notes,
        }


def analyze(j: Jyouban, remove_anomaly: bool = True) -> HizumiResult:
    """`歪解析`。`remove_anomaly` は UserForm1 の「異常値除去」(OptionButton1)。"""
    hrow = j.find("HIZUMI")
    if hrow is None:
        raise JyoubanError("HIZUMI データがありません")
    st = hrow + 2                                 # stData
    ny, nx = j.hizumi_header()
    end_data = ny * nx
    if (ny, nx) != (NY, NX):
        raise JyoubanError(f"HIZUMI の点数が {ny}×{nx} です(41×21 のみ対応)")

    oblique = j.oblique()

    # 軸(X_axis(22-a) = Cells(st+a-1, 2)、Y は 21 行ごと)
    x_axis: list[Any] = [None] * (NX + 1)
    y_axis: list[Any] = [None] * (NY + 1)
    for a in range(1, 22):
        x_axis[22 - a] = j.cell(st + a - 1, 2)
        y_axis[42 - a] = j.cell(st + (a - 1) * 21, 3)
        y_axis[21 - a] = j.cell(st + (a + 20) * 21, 3)

    # BaseDATA(1..861) Single。BaseDATA(0) と (862) は VBA では一度も代入されず 0
    base = [0.0] * (end_data + 2)
    found = 0
    for a in range(1, end_data + 1):
        v = j.cell(st + a - 1, 4)
        val = vc.f32(vc.to_double(v)) if v not in (None, "") else 0.0
        if val >= ANOMALY_HIGH or val <= ANOMALY_LOW:
            found += 1
            if remove_anomaly:
                val = 0.0
        base[a] = val

    grid = [[0.0] * NX for _ in range(NY)]
    anomaly = [[False] * NX for _ in range(NY)]
    a = 1
    count = 0
    for i in range(NY):
        for jx in range(NX):
            r, c = NY - 1 - i, NX - 1 - jx
            if remove_anomaly and base[a] == 0:
                base[a] = base[a - 1]
                if base[a - 1] == 0:
                    base[a] = base[a + 1]
                anomaly[r][c] = True
                count += 1
            grid[r][c] = base[a]
            a += 1

    flat = [v for row in grid for v in row]
    avg = sum(flat) / len(flat)
    mx, mn = max(flat), min(flat)

    haba_rows = [vc.f32(max(row) - min(row)) for row in grid]
    take_cols = [vc.f32(max(grid[r][c] for r in range(NY)) - min(grid[r][c] for r in range(NY)))
                 for c in range(NX)]
    haba_max = 0.0
    for v in haba_rows:
        if v > haba_max:
            haba_max = v
    take_max = 0.0
    for v in take_cols:
        if v > take_max:
            take_max = v

    res = HizumiResult(
        grid=grid, anomaly=anomaly,
        x_axis=x_axis[1:], y_axis=y_axis[1:],
        average=avg, maximum=mx, minimum=mn,
        haba_rows=haba_rows, take_cols=take_cols,
        haba_max=haba_max, take_max=take_max,
        oblique=oblique, remove_anomaly=remove_anomaly,
        anomaly_count=count, anomaly_found=found, raw_points=end_data,
    )
    return res
