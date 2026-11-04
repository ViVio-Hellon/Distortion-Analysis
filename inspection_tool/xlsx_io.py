"""標準ライブラリだけで xlsx を読み書きする(追加ライブラリなし)。

書き出し: 校正記録の月次ファイル、帳票・日報などの「Excelで保存」
読み込み: 旧ブック(厚板校正・データ.xlsm)からの取り込み(GOT設定値・変更履歴・校正記録)

書けるのは値・文字色・太字・文字サイズ・塗り・細罫線・表示形式・中央揃え・列幅・
セル結合・用紙設定(A4 縦横・1ページに収める)まで。グラフや図形は書かない。
"""
from __future__ import annotations

import datetime as dt
import io
import os
import re
import zipfile
from dataclasses import dataclass, field
from typing import Any, Optional
from xml.sax.saxutils import escape

from . import vba_compat as vc

# ---------------------------------------------------------------------------
# 番地
# ---------------------------------------------------------------------------


def col_letter(c: int) -> str:
    s = ""
    while c > 0:
        c, r = divmod(c - 1, 26)
        s = chr(65 + r) + s
    return s


def col_index(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n


def split_ref(ref: str) -> tuple[int, int]:
    m = re.match(r"^([A-Z]+)(\d+)$", ref)
    if not m:
        raise ValueError(ref)
    return int(m.group(2)), col_index(m.group(1))


# ---------------------------------------------------------------------------
# 書き出し
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class Style:
    bold: bool = False
    size: float = 11.0
    color: str = ""          # "RRGGBB"
    fill: str = ""           # "RRGGBB"
    border: bool = False
    num_fmt: str = ""        # 例 "0.000"
    align: str = ""          # "center" / "right" / "left"
    wrap: bool = False
    font: str = "Meiryo UI"
    underline: bool = False
    edges: tuple = ()        # (左, 右, 上, 下) それぞれ "" / "thin" / "medium" / "dashed" / "dotted" / "double" / "hair"
    diag_up: bool = False    # 右上がりの斜線
    valign: str = ""         # "center" / "top"(空なら中央)


@dataclass
class Sheet:
    name: str
    cells: dict[tuple[int, int], tuple[Any, Style]] = field(default_factory=dict)
    col_widths: dict[int, float] = field(default_factory=dict)
    merges: list[str] = field(default_factory=list)
    landscape: bool = True
    fit_one_page: bool = True
    print_area: str = ""
    header_left: str = ""
    header_right: str = ""
    hidden_cols: set = field(default_factory=set)
    margins: Optional[dict] = None   # inch: left right top bottom header footer
    row_heights: dict[int, float] = field(default_factory=dict)   # 行 → 高さ(pt)
    scale: int = 0                   # 印刷の倍率(%)。fit_one_page=False のとき
    center_h: bool = False           # 印刷で横は中央
    # 図形(四角と文字)。{left, top, width, height(シートの左上からの pt), text, size, bold}
    shapes: list[dict] = field(default_factory=list)

    def set(self, r: int, c: int, value: Any, style: Optional[Style] = None) -> None:
        self.cells[(r, c)] = (value, style or Style())

    def set_ref(self, ref: str, value: Any, style: Optional[Style] = None) -> None:
        r, c = split_ref(ref)
        self.set(r, c, value, style)


# 表示形式の色の名前。画面(日本語の Excel)では [赤] と見えるが、ファイルの中は英語で書く決まり。
# [赤] のまま書くと、Excel が開くときに「一部の内容に問題が見つかりました」と言って直そうとする
_COLOR_NAMES = {"赤": "Red", "青": "Blue", "黒": "Black", "緑": "Green", "白": "White", "黄": "Yellow",
                "紫": "Magenta", "水": "Cyan"}


def file_format_code(fmt: str) -> str:
    """ファイルに書く表示形式(日本語の色の名前を英語に直す)。"""
    for ja, en in _COLOR_NAMES.items():
        fmt = fmt.replace(f"[{ja}]", f"[{en}]")
    return fmt


def _drawing_xml(shapes: list[dict]) -> str:
    """図形(四角に文字。黒い細線・白い塗り・文字は中央)。位置と大きさは pt → EMU。"""
    emu = lambda pt: int(round(float(pt) * 12700))  # noqa: E731
    parts = []
    for i, sp in enumerate(shapes):
        text = escape(str(sp.get("text", "")))
        size = int(round(float(sp.get("size", 11)) * 100))
        run = (f'<a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="ja-JP" sz="{size}" b="{1 if sp.get("bold") else 0}">'
               f'<a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="{escape(sp.get("font", "Meiryo UI"))}"/>'
               f'<a:ea typeface="{escape(sp.get("font", "Meiryo UI"))}"/></a:rPr><a:t>{text}</a:t></a:r></a:p>'
               if text else '<a:p><a:pPr algn="ctr"/></a:p>')
        parts.append(
            f'<xdr:absoluteAnchor><xdr:pos x="{emu(sp["left"])}" y="{emu(sp["top"])}"/>'
            f'<xdr:ext cx="{emu(sp["width"])}" cy="{emu(sp["height"])}"/>'
            f'<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="{i + 2}" name="{escape(sp.get("name", f"図形 {i + 1}"))}"/>'
            '<xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm>'
            f'<a:off x="{emu(sp["left"])}" y="{emu(sp["top"])}"/><a:ext cx="{emu(sp["width"])}" cy="{emu(sp["height"])}"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>'
            f'<a:ln w="{int(float(sp.get("line", 1.5)) * 12700)}"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></xdr:spPr>'
            '<xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip" rtlCol="0" anchor="ctr"/><a:lstStyle/>'
            f'{run}</xdr:txBody></xdr:sp><xdr:clientData/></xdr:absoluteAnchor>')
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
            'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' + "".join(parts) + "</xdr:wsDr>")


class Workbook:
    def __init__(self) -> None:
        self.sheets: list[Sheet] = []

    def add_sheet(self, name: str) -> Sheet:
        s = Sheet(name[:31])
        self.sheets.append(s)
        return s

    # -- 出力 --
    def to_bytes(self) -> bytes:
        styles: list[Style] = [Style()]
        def sid(st: Style) -> int:
            if st not in styles:
                styles.append(st)
            return styles.index(st)

        shared: list[str] = []
        shared_idx: dict[str, int] = {}
        sheet_xml = []
        for sh in self.sheets:
            rows: dict[int, list[str]] = {}
            for (r, c), (v, st) in sorted(sh.cells.items()):
                ref = f"{col_letter(c)}{r}"
                s = sid(st)
                if v is None or v == "":
                    rows.setdefault(r, []).append(f'<c r="{ref}" s="{s}"/>')
                elif isinstance(v, bool):
                    rows.setdefault(r, []).append(f'<c r="{ref}" s="{s}" t="b"><v>{int(v)}</v></c>')
                elif isinstance(v, (int, float)):
                    rows.setdefault(r, []).append(f'<c r="{ref}" s="{s}"><v>{repr(float(v))}</v></c>')
                elif isinstance(v, (dt.datetime, dt.date, dt.time)):
                    if not st.num_fmt:
                        st2 = Style(**{**st.__dict__, "num_fmt": "h:mm" if isinstance(v, dt.time) else
                                       ("yyyy/m/d h:mm" if isinstance(v, dt.datetime) and (v.hour or v.minute) else "yyyy/m/d")})
                        s = sid(st2)
                    rows.setdefault(r, []).append(f'<c r="{ref}" s="{s}"><v>{vc.to_serial(v)!r}</v></c>')
                else:
                    text = str(v)
                    if text not in shared_idx:
                        shared_idx[text] = len(shared)
                        shared.append(text)
                    rows.setdefault(r, []).append(f'<c r="{ref}" s="{s}" t="s"><v>{shared_idx[text]}</v></c>')
            cols = ""
            col_keys = sorted(set(sh.col_widths) | set(sh.hidden_cols))
            if col_keys:
                cols = "<cols>" + "".join(
                    f'<col min="{c}" max="{c}" width="{sh.col_widths.get(c, 9)}"'
                    + (' customWidth="1"' if c in sh.col_widths else "")
                    + (' hidden="1"' if c in sh.hidden_cols else "") + "/>" for c in col_keys
                ) + "</cols>"
            for r in sh.row_heights:
                rows.setdefault(r, [])
            body = "".join(
                f'<row r="{r}"' + (f' ht="{sh.row_heights[r]}" customHeight="1"' if r in sh.row_heights else "")
                + f'>{"".join(cs)}</row>' for r, cs in sorted(rows.items()))
            merges = ""
            if sh.merges:
                merges = f'<mergeCells count="{len(sh.merges)}">' + "".join(
                    f'<mergeCell ref="{m}"/>' for m in sh.merges) + "</mergeCells>"
            fit = '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>' if sh.fit_one_page else ""
            orient = "landscape" if sh.landscape else "portrait"
            m = {"left": 0.25, "right": 0.25, "top": 0.5, "bottom": 0.3, "header": 0.3, "footer": 0.3}
            m.update(sh.margins or {})
            setup = (('<printOptions horizontalCentered="1"/>' if sh.center_h else "")
                     + f'<pageMargins left="{m["left"]}" right="{m["right"]}" top="{m["top"]}" bottom="{m["bottom"]}"'
                     f' header="{m["header"]}" footer="{m["footer"]}"/>'
                     f'<pageSetup paperSize="9"' + (f' scale="{sh.scale}"' if sh.scale and not sh.fit_one_page else "")
                     + f' orientation="{orient}"'
                     + (' fitToWidth="1" fitToHeight="1"' if sh.fit_one_page else "") + "/>")
            hf = ""
            if sh.header_left or sh.header_right:
                hf = ("<headerFooter><oddHeader>"
                      + (f"&amp;L{escape(sh.header_left)}" if sh.header_left else "")
                      + (f"&amp;R{escape(sh.header_right)}" if sh.header_right else "")
                      + "</oddHeader></headerFooter>")
            sheet_xml.append(
                '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                f"{fit}{cols}<sheetData>{body}</sheetData>{merges}{setup}{hf}"
                + ('<drawing r:id="rId1"/>' if sh.shapes else "") + "</worksheet>")

        # styles.xml
        fmts: dict[str, int] = {}
        for st in styles:
            if st.num_fmt and file_format_code(st.num_fmt) not in fmts:
                fmts[file_format_code(st.num_fmt)] = 164 + len(fmts)
        fonts, fills, borders, xfs = [], ['<fill><patternFill patternType="none"/></fill>',
                                          '<fill><patternFill patternType="gray125"/></fill>'], \
            ['<border><left/><right/><top/><bottom/><diagonal/></border>'], []
        thin = ('<border><left style="thin"><color auto="1"/></left><right style="thin"><color auto="1"/></right>'
                '<top style="thin"><color auto="1"/></top><bottom style="thin"><color auto="1"/></bottom><diagonal/></border>')
        borders.append(thin)

        def border_id(st: Style) -> int:
            if st.border:
                return 1
            if not st.edges and not st.diag_up:
                return 0
            l, r, t, b = (tuple(st.edges) + ("", "", "", ""))[:4]
            side = lambda tag, w: f'<{tag} style="{w}"><color auto="1"/></{tag}>' if w else f"<{tag}/>"  # noqa: E731
            x = ('<border' + (' diagonalUp="1"' if st.diag_up else "") + ">" + side("left", l) + side("right", r)
                 + side("top", t) + side("bottom", b)
                 + ('<diagonal style="thin"><color auto="1"/></diagonal>' if st.diag_up else "<diagonal/>")
                 + "</border>")
            if x not in borders:
                borders.append(x)
            return borders.index(x)

        for st in styles:
            font = (f'<font>{"<b/>" if st.bold else ""}{"<u/>" if st.underline else ""}<sz val="{st.size}"/>'
                    + (f'<color rgb="FF{st.color}"/>' if st.color else "")
                    + f'<name val="{escape(st.font)}"/><family val="3"/><charset val="128"/></font>')
            if font not in fonts:
                fonts.append(font)
            fill_id = 0
            if st.fill:
                fill = f'<fill><patternFill patternType="solid"><fgColor rgb="FF{st.fill}"/><bgColor indexed="64"/></patternFill></fill>'
                if fill not in fills:
                    fills.append(fill)
                fill_id = fills.index(fill)
            align = ""
            if st.align or st.wrap or st.valign:
                align = ('<alignment' + (f' horizontal="{st.align}"' if st.align else "")
                         + f' vertical="{st.valign or "center"}"' + (' wrapText="1"' if st.wrap else "") + "/>")
            xfs.append(
                f'<xf numFmtId="{fmts.get(file_format_code(st.num_fmt), 0)}" fontId="{fonts.index(font)}" fillId="{fill_id}" '
                f'borderId="{border_id(st)}" xfId="0"'
                + (' applyNumberFormat="1"' if st.num_fmt else "")
                + (' applyAlignment="1">' + align + "</xf>" if align else "/>"))
        styles_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            + (f'<numFmts count="{len(fmts)}">' + "".join(
                f'<numFmt numFmtId="{i}" formatCode="{escape(f, {chr(34): "&quot;"})}"/>' for f, i in fmts.items())
               + "</numFmts>" if fmts else "")
            + f'<fonts count="{len(fonts)}">{"".join(fonts)}</fonts>'
            + f'<fills count="{len(fills)}">{"".join(fills)}</fills>'
            + f'<borders count="{len(borders)}">{"".join(borders)}</borders>'
            + '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
            + f'<cellXfs count="{len(xfs)}">{"".join(xfs)}</cellXfs>'
            + '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
            + "</styleSheet>")

        sst = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
               f'<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="{len(shared)}" uniqueCount="{len(shared)}">'
               + "".join(f'<si><t xml:space="preserve">{escape(t)}</t></si>' for t in shared) + "</sst>")
        wb_sheets = "".join(
            f'<sheet name="{escape(s.name, {chr(34): "&quot;"})}" sheetId="{i + 1}" r:id="rId{i + 1}"/>'
            for i, s in enumerate(self.sheets))
        defined = ""
        names = [(i, s) for i, s in enumerate(self.sheets) if s.print_area]
        if names:
            defined = "<definedNames>" + "".join(
                f'<definedName name="_xlnm.Print_Area" localSheetId="{i}">\'{escape(s.name)}\'!{s.print_area}</definedName>'
                for i, s in names) + "</definedNames>"
        workbook = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                    f"<sheets>{wb_sheets}</sheets>{defined}</workbook>")
        n = len(self.sheets)
        wb_rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   + "".join(f'<Relationship Id="rId{i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i + 1}.xml"/>' for i in range(n))
                   + f'<Relationship Id="rId{n + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
                   + f'<Relationship Id="rId{n + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>'
                   + "</Relationships>")
        content_types = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                         '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                         '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                         '<Default Extension="xml" ContentType="application/xml"/>'
                         '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
                         + "".join(f'<Override PartName="/xl/worksheets/sheet{i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' for i in range(n))
                         + '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
                         '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
                         + "".join(f'<Override PartName="/xl/drawings/drawing{i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>'
                                   for i, s in enumerate(self.sheets) if s.shapes)
                         + "</Types>")
        rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
                "</Relationships>")
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("[Content_Types].xml", content_types)
            z.writestr("_rels/.rels", rels)
            z.writestr("xl/workbook.xml", workbook)
            z.writestr("xl/_rels/workbook.xml.rels", wb_rels)
            z.writestr("xl/styles.xml", styles_xml)
            z.writestr("xl/sharedStrings.xml", sst)
            for i, x in enumerate(sheet_xml):
                z.writestr(f"xl/worksheets/sheet{i + 1}.xml", x)
            for i, s in enumerate(self.sheets):
                if s.shapes:
                    z.writestr(f"xl/worksheets/_rels/sheet{i + 1}.xml.rels",
                               '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                               '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                               f'<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing{i + 1}.xml"/>'
                               "</Relationships>")
                    z.writestr(f"xl/drawings/drawing{i + 1}.xml", _drawing_xml(s.shapes))
        return buf.getvalue()

    def save(self, path: str) -> None:
        """一時ファイルに書いてから置き換える(書きかけのファイルを残さない)。保存先・件数・時間をログに書く。"""
        import time
        from . import logging_utils
        t0 = time.monotonic()
        try:
            os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
            data = self.to_bytes()
            tmp = path + ".tmp"
            with open(tmp, "wb") as f:
                f.write(data)
            os.replace(tmp, path)
        except OSError as e:
            logging_utils.save_failed(path, e, "Excel")
            raise
        cells = sum(len(getattr(s, "cells", {})) for s in self.sheets)
        logging_utils.data_saved(path, f"{len(self.sheets)}シート {cells}セル", time.monotonic() - t0, "Excel")


# ---------------------------------------------------------------------------
# 読み込み
# ---------------------------------------------------------------------------

_NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
       "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
       "pr": "http://schemas.openxmlformats.org/package/2006/relationships"}
_DATE_FMT_IDS = set(range(14, 23)) | {45, 46, 47, 55, 56, 57, 58}


def _is_date_format(code: str) -> bool:
    code = re.sub(r'"[^"]*"|\[[^\]]*\]|\\.', "", code)
    return bool(re.search(r"[ymdhs]", code, re.I)) and not re.fullmatch(r"[0#.,_ ;\-()%E+]*", code)


def read_sheet(path: str, sheet_name: str) -> dict[tuple[int, int], Any]:
    """xlsx / xlsm の1シートを {(行, 列): 値} で返す(式は計算済みの値)。読込先・件数・時間をログに書く。"""
    import time
    from . import logging_utils
    t0 = time.monotonic()
    out = _read_sheet(path, sheet_name)
    logging_utils.data_read(f"{path}「{sheet_name}」", f"{len(out)}セル", time.monotonic() - t0, "Excel")
    return out


def _read_sheet(path: str, sheet_name: str) -> dict[tuple[int, int], Any]:
    import xml.etree.ElementTree as ET
    with zipfile.ZipFile(path) as z:
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rid_target = {r.get("Id"): r.get("Target") for r in rels.findall("pr:Relationship", _NS)}
        target = None
        for s in wb.find("m:sheets", _NS).findall("m:sheet", _NS):
            if s.get("name") == sheet_name:
                target = rid_target[s.get(f"{{{_NS['r']}}}id")]
        if target is None:
            raise KeyError(f"シート「{sheet_name}」がありません")
        target = target.lstrip("/")
        if not target.startswith("xl/"):
            target = "xl/" + target
        shared: list[str] = []
        if "xl/sharedStrings.xml" in z.namelist():
            sst = ET.fromstring(z.read("xl/sharedStrings.xml"))
            for si in sst.findall("m:si", _NS):
                shared.append("".join(t.text or "" for t in si.iter(f"{{{_NS['m']}}}t")
                                      if not _in_rph(si, t)))
        date_styles: set[int] = set()
        if "xl/styles.xml" in z.namelist():
            st = ET.fromstring(z.read("xl/styles.xml"))
            custom = {int(n.get("numFmtId")): n.get("formatCode") for n in st.findall("m:numFmts/m:numFmt", _NS)}
            xfs = st.find("m:cellXfs", _NS)
            for i, xf in enumerate(xfs.findall("m:xf", _NS) if xfs is not None else []):
                fid = int(xf.get("numFmtId", "0"))
                if fid in _DATE_FMT_IDS or (fid in custom and _is_date_format(custom[fid])):
                    date_styles.add(i)
        sh = ET.fromstring(z.read(target))
    out: dict[tuple[int, int], Any] = {}
    for c in sh.iter(f"{{{_NS['m']}}}c"):
        r, col = split_ref(c.get("r"))
        t = c.get("t", "n")
        v = c.find("m:v", _NS)
        if t == "s" and v is not None:
            out[(r, col)] = shared[int(v.text)]
        elif t == "inlineStr":
            out[(r, col)] = "".join(x.text or "" for x in c.iter(f"{{{_NS['m']}}}t"))
        elif t == "b" and v is not None:
            out[(r, col)] = v.text == "1"
        elif t in ("str", "e") and v is not None:
            out[(r, col)] = v.text
        elif v is not None and v.text is not None:
            num = float(v.text)
            if int(c.get("s", "0")) in date_styles:
                d = vc.from_serial(num)
                out[(r, col)] = d.time() if num < 1 else d
            else:
                out[(r, col)] = num
    return out


def _in_rph(si, t) -> bool:
    """ふりがな(rPh)の文字は除く。"""
    for rph in si.findall("m:rPh", _NS):
        if t in list(rph.iter()):
            return True
    return False


def sheet_names(path: str) -> list[str]:
    import xml.etree.ElementTree as ET
    with zipfile.ZipFile(path) as z:
        wb = ET.fromstring(z.read("xl/workbook.xml"))
    return [s.get("name") for s in wb.find("m:sheets", _NS).findall("m:sheet", _NS)]
