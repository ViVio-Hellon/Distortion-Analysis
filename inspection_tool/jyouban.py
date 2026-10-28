"""JYOUBAN.csv(定盤測定)の読み込み。

ファイルは「見出し語の行」で区切られた節の並び:

    HABA / TAKE / LATERALBOW / DIAGONAL           … 寸法(JYOUBAN_K.csv と同じ)
    HABASORI / TAKESORI / HIZUMI / OBLIQUEHIZUMI  … 反り・歪(JYOUBAN_H.csv と同じ)

HIZUMI は `41,21`(Y方向41行 × X方向21列)の後に 861 行 `id,x,y,z(μm)`。
X が速く変わる(+759 → −759)、Y は −1522 → +1521.2。

VBA は CSV を Excel で開き、シート「DATA」に貼ってからセル番地で読んでいた。
ここでは同じ値を `cell(r, c)`(1始まり・Excel の読み込み変換込み)で返す。
"""
from __future__ import annotations

from dataclasses import dataclass, field
from typing import Any, Optional

from . import vba_compat as vc

SECTION_NAMES = (
    "HABA", "TAKE", "LATERALBOW", "DIAGONAL",
    "HABASORI", "TAKESORI", "HIZUMI", "OBLIQUEHIZUMI",
)


class JyoubanError(ValueError):
    pass


@dataclass
class Jyouban:
    lines: list[str]
    sections: dict[str, int] = field(default_factory=dict)  # 見出し語 → 行番号(1始まり)

    # ---- シート「DATA」としての読み出し ----
    def cell(self, r: int, c: int) -> Any:
        """DATA シートの Cells(r, c)。行・列とも1始まり。"""
        if r < 1 or r > len(self.lines):
            return None
        items = self.lines[r - 1].split(",")
        if c < 1 or c > len(items):
            return None
        return vc.csv_cell(items[c - 1])

    def find(self, word: str) -> Optional[int]:
        """`Cells.Find(word, LookAt:=xlWhole).Row`(最初に見つかった行)。"""
        return self.sections.get(word)

    @property
    def has_hizumi(self) -> bool:
        return "HIZUMI" in self.sections

    @property
    def has_dimensions(self) -> bool:
        """校正値Save(Kousei)の条件: DATA!A1 = "HABA"。"""
        return bool(self.lines) and self.lines[0].split(",")[0] == "HABA"

    # ---- 節ごとの値 ----
    def section_rows(self, name: str) -> list[list[str]]:
        start = self.sections.get(name)
        if start is None:
            return []
        out = []
        for ln in self.lines[start:]:
            head = ln.split(",")[0]
            if head in SECTION_NAMES:
                break
            if ln == "":
                continue
            out.append(ln.split(","))
        return out

    def hizumi_header(self) -> tuple[int, int]:
        r = self.find("HIZUMI")
        if r is None:
            raise JyoubanError("HIZUMI データがありません")
        ny, nx = self.cell(r + 1, 1), self.cell(r + 1, 2)
        return int(vc.to_double(ny)), int(vc.to_double(nx))

    def oblique(self) -> list[tuple[str, Any]]:
        """OBLIQUEHIZUMI の9値(LT LU LD UP CT DW RU RD RT の順)。"""
        r = self.find("OBLIQUEHIZUMI")
        if r is None:
            raise JyoubanError("OBLIQUEHIZUMI データがありません")
        return [(str(self.cell(r + a, 1) or ""), self.cell(r + a, 2)) for a in range(1, 10)]


def parse(text: str) -> Jyouban:
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    while lines and lines[-1] == "":
        lines.pop()
    j = Jyouban(lines)
    for i, ln in enumerate(lines, start=1):
        if ln in SECTION_NAMES and ln not in j.sections:
            j.sections[ln] = i
    return j
