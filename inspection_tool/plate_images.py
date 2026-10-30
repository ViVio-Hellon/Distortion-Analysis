"""画像検査の画像(板フォルダ P00n の直下)を、A・B・C × 1〜10 の一覧にする。

ファイル名は `{面}_{行}_{列}.png`(面 F=表面 / B=裏面、行 A・B・C、列 01〜10)。例: F_A_01.png、B_C_10.png
(検査機の F_HYOUMEN2.csv / B_HYOUMEN2.csv にも同じ名前と板の上の位置が書かれている)。

並びは板の向きどおり(利用者の指示):
    裏面 … 上から A・B・C(B_HYOUMEN2 で A が板の上側)
    表面 … 上から C・B・A(F_HYOUMEN2 で C が板の上側)
    列はどちらの面も 01 が左、10 が右。
画像の無い枠は空欄(エラーにしない)。画像は加工せずにそのまま渡す(追加のライブラリは使わない)。

実寸で並べる(利用者の指示「つぶさないで」):
    検査機の画素は正方形ではない({面}_Image.dat の ResolutionX=0.30・ResolutionY=0.26 mm/画素 など)。
    画素のまま並べると板が横に縮んで見えるので、各画像を mm に直して描く。
    置き場所は {面}_HYOUMEN2.csv(1行目は全体の大きさ、2行目から「X,Y,ファイル名」。X・Y は画像の
    左上の板上の位置 mm で、Y は上向き)。行どうしは少し重なって撮られている(OverlapMB)ので、
    位置どおりに置けば実物と同じつながりになる。どちらかのファイルが無ければ、画素の格子で並べる。
"""
from __future__ import annotations

import os
import re
import struct
from dataclasses import dataclass
from typing import Optional

SIDES = {"F": "表面", "B": "裏面"}
ROWS = {"F": ["C", "B", "A"], "B": ["A", "B", "C"]}
COLS = list(range(1, 11))
EXT_ORDER = (".png", ".jpg", ".jpeg", ".bmp")
NAME_RE = re.compile(r"^([FB])_([ABC])_(\d{2})(\.png|\.jpg|\.jpeg|\.bmp)$", re.IGNORECASE)
MIME = {".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".bmp": "image/bmp"}


@dataclass
class Found:
    name: str
    size: Optional[tuple[int, int]]
    mtime: float


def image_size(path: str) -> Optional[tuple[int, int]]:
    """画像の幅・高さ(PNG / JPEG / BMP の見出しだけを読む)。読めなければ None。"""
    try:
        with open(path, "rb") as f:
            head = f.read(32)
            if head[:8] == b"\x89PNG\r\n\x1a\n" and head[12:16] == b"IHDR":
                w, h = struct.unpack(">II", head[16:24])
                return w, h
            if head[:2] == b"BM" and len(head) >= 26:
                w, h = struct.unpack("<ii", head[18:26])
                return abs(w), abs(h)
            if head[:2] == b"\xff\xd8":
                f.seek(2)
                while True:
                    b = f.read(1)
                    while b and b != b"\xff":
                        b = f.read(1)
                    while b == b"\xff":
                        b = f.read(1)
                    if not b:
                        return None
                    marker = b[0]
                    if marker in (0xD8, 0x01) or 0xD0 <= marker <= 0xD7:
                        continue
                    seg = f.read(2)
                    if len(seg) < 2:
                        return None
                    n = struct.unpack(">H", seg)[0]
                    if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                        data = f.read(5)
                        h, w = struct.unpack(">HH", data[1:5])
                        return w, h
                    f.seek(n - 2, 1)
    except (OSError, struct.error):
        return None
    return None


def scan(plate_dir: str) -> dict[str, dict[tuple[str, int], Found]]:
    """P00n の直下を見て、面ごとに (行, 列) → 画像。フォルダが無ければ空。"""
    out: dict[str, dict[tuple[str, int], Found]] = {"F": {}, "B": {}}
    try:
        names = os.listdir(plate_dir)
    except OSError:
        return out
    best: dict[tuple[str, str, int], tuple[int, str]] = {}
    for name in names:
        m = NAME_RE.match(name)
        if not m:
            continue
        side, row, col, ext = m.group(1).upper(), m.group(2).upper(), int(m.group(3)), m.group(4).lower()
        if col not in COLS:
            continue
        rank = EXT_ORDER.index(ext)
        key = (side, row, col)
        if key not in best or rank < best[key][0]:          # 同じ枠に複数あれば png を優先
            best[key] = (rank, name)
    for (side, row, col), (_r, name) in best.items():
        path = os.path.join(plate_dir, name)
        if not os.path.isfile(path):
            continue
        try:
            mtime = os.path.getmtime(path)
        except OSError:
            continue
        out[side][(row, col)] = Found(name, image_size(path), mtime)
    return out


def read_resolution(plate_dir: str, side: str) -> Optional[tuple[float, float]]:
    """{面}_Image.dat の [Image] ResolutionX・ResolutionY(mm/画素)。読めなければ None。"""
    path = os.path.join(plate_dir, f"{side}_Image.dat")
    try:
        with open(path, "rb") as f:
            text = f.read().decode("cp932", errors="replace")
    except OSError:
        return None
    vals: dict[str, float] = {}
    for line in text.splitlines():
        k, _, v = line.partition("=")
        if k.strip() in ("ResolutionX", "ResolutionY"):
            try:
                vals[k.strip()] = float(v.strip())
            except ValueError:
                pass
    rx, ry = vals.get("ResolutionX"), vals.get("ResolutionY")
    return (rx, ry) if rx and ry and rx > 0 and ry > 0 else None


def read_positions(plate_dir: str, side: str) -> dict[str, tuple[float, float]]:
    """{面}_HYOUMEN2.csv: ファイル名 → 左上の板上の位置 (X, Y) mm。1行目(全体の大きさ)は使わない。"""
    path = os.path.join(plate_dir, f"{side}_HYOUMEN2.csv")
    out: dict[str, tuple[float, float]] = {}
    try:
        with open(path, "rb") as f:
            lines = f.read().decode("cp932", errors="replace").splitlines()
    except OSError:
        return out
    for line in lines[1:]:
        parts = [p.strip() for p in line.split(",")]
        if len(parts) >= 3:
            try:
                out[os.path.splitext(parts[2])[0].upper()] = (float(parts[0]), float(parts[1]))
            except ValueError:
                continue
    return out


def _rects(side: str, cells: dict[tuple[str, int], Found], size: tuple[int, int],
           res: Optional[tuple[float, float]], pos: dict[str, tuple[float, float]]) -> tuple[dict, str]:
    """枠ごとの [左, 上, 幅, 高さ](実寸なら mm、無ければ画素)と単位。"""
    w, h = size
    unit = "mm" if res else "px"
    if res:
        w, h = w * res[0], h * res[1]
    rows = ROWS[side]
    keys = [(r, c) for r in rows for c in COLS]
    stem = {k: f"{side}_{k[0]}_{k[1]:02d}" for k in keys}
    if res and all(stem[k] in pos for k in keys if k in cells) and cells:
        known = [pos[stem[k]] for k in keys if stem[k] in pos]
        x0 = min(x for x, _y in known)
        y0 = max(y for _x, y in known)
        out = {}
        for k in keys:
            if stem[k] in pos:
                x, y = pos[stem[k]]
                out[k] = [round(x - x0, 2), round(y0 - y, 2), round(w, 2), round(h, 2)]
            else:                                           # 位置の無い枠(画像も無い)は格子で
                out[k] = [round((k[1] - 1) * w, 2), round(rows.index(k[0]) * h, 2), round(w, 2), round(h, 2)]
        return out, unit
    return {k: [round((k[1] - 1) * w, 2), round(rows.index(k[0]) * h, 2), round(w, 2), round(h, 2)] for k in keys}, unit


def layout(plate_dir: str) -> dict:
    """画面に渡す一覧(面ごとに行の並び・列・枠の位置)。"""
    found = scan(plate_dir)
    sides = []
    for side in ("F", "B"):
        cells = found[side]
        sizes = [c.size for c in cells.values() if c.size]
        size = max(set(sizes), key=sizes.count) if sizes else None    # 一番多い大きさを枠の大きさにする
        res = read_resolution(plate_dir, side) if size else None
        rects, unit = _rects(side, cells, size or (1074, 2098), res, read_positions(plate_dir, side) if res else {})
        width = max(r[0] + r[2] for r in rects.values())
        height = max(r[1] + r[3] for r in rects.values())
        rows, cols = ROWS[side], COLS
        sides.append({
            "side": side, "name": SIDES[side], "rows": rows, "cols": cols, "count": len(cells),
            "size": list(size) if size else None, "unit": unit, "res": list(res) if res else None,
            "width": round(width, 2), "height": round(height, 2),
            # 見出しの位置(行・列ごとの中心)
            "row_centers": [round(sum(rects[(r, c)][1] + rects[(r, c)][3] / 2 for c in cols) / len(cols), 2) for r in rows],
            "col_centers": [round(sum(rects[(r, c)][0] + rects[(r, c)][2] / 2 for r in rows) / len(rows), 2) for c in cols],
            "cells": [{"row": r, "col": c, "name": f.name, "size": list(f.size) if f.size else None,
                       "rect": rects[(r, c)], "v": int(f.mtime)} for (r, c), f in sorted(cells.items())],
        })
    return {"sides": sides, "total": sum(s["count"] for s in sides)}


def safe_name(name: str) -> bool:
    """画像として出してよいファイル名か(決まった名前だけ。フォルダをたどらせない)。"""
    return bool(NAME_RE.match(name or "")) and os.path.basename(name) == name


def mime(name: str) -> str:
    return MIME[os.path.splitext(name)[1].lower()]
