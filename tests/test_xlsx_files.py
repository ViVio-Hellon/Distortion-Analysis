"""「Excelで保存」のファイルを Excel が直さずに開けること(表示形式はファイル用の書き方)。

日本語の Excel の画面では [赤] と見える色も、ファイルの中は [Red] と書く決まり。[赤] のまま書くと、
開くときに「xlsx の一部の内容に問題が見つかりました。可能な限り内容を回復しますか」と出る(校正記録・HIZUMI)。
"""
import os
import re
import tempfile
import unittest
import zipfile

from inspection_tool import calibration as cal
from inspection_tool import hizumi, hizumi_sheet, itaatsu, jyouban, nas_data, xlsx_io

from . import NAS, VBA_XLSM

ALLOWED = re.compile(r"(Red|Blue|Black|Green|White|Yellow|Magenta|Cyan|Color\d+|[<>=]=?-?[\d.]+|\$[^\]]*|h+|m+|s+)", re.I)


def format_codes(path):
    with zipfile.ZipFile(path) as z:
        st = z.read("xl/styles.xml").decode("utf-8")
    return re.findall(r'formatCode="([^"]*)"', st)


class 表示形式(unittest.TestCase):
    def check(self, path):
        for code in format_codes(path):
            for token in re.findall(r"\[([^\]]*)\]", code):
                self.assertTrue(ALLOWED.fullmatch(token), f"{os.path.basename(path)}: {code}")

    def test_色の名前は英語に直す(self):
        self.assertEqual(xlsx_io.file_format_code("0.0_);[赤](0.0)"), "0.0_);[Red](0.0)")
        self.assertEqual(xlsx_io.file_format_code("[青]0;[黒]-0"), "[Blue]0;[Black]-0")

    def test_校正記録(self):
        s = cal.import_sheet(xlsx_io.read_sheet(VBA_XLSM, "校正記録"))
        cal.judge(s)
        cal.judge_1x2(s)
        path = os.path.join(tempfile.mkdtemp(), "校正記録.xlsx")
        cal.to_workbook(s).save(path)
        codes = format_codes(path)
        self.assertIn("0.0_);[Red]\\(0.0\\)", codes)            # 旧ブックの校正記録と同じ
        self.check(path)

    def test_校正記録は旧ブックの書式で(self):
        """桁数(表示形式)・罫線・列幅・行の高さ・印刷倍率も旧ブックの校正記録シートと同じ。"""
        s = cal.import_sheet(xlsx_io.read_sheet(VBA_XLSM, "校正記録"))
        cal.judge(s)
        wb = cal.to_workbook(s)
        sh = wb.sheets[0]
        v, st = sh.cells[(10, 3)]
        self.assertEqual((v, st.num_fmt, st.size, st.edges[0]), (1529.3, "0.0_);[Red]\\(0.0\\)", 15.0, "thin"))
        self.assertEqual(sh.cells[(9, 4)][1].edges[0], "dashed")
        self.assertEqual(sh.cells[(9, 14)][1].edges[1], "double")
        self.assertEqual(sh.cells[(9, 15)][1].num_fmt, "0.000_);[Red]\\(0.000\\)")
        self.assertEqual((sh.col_widths[3], sh.row_heights[9], sh.scale, sh.print_area), (12.25, 45.0, 43, "$B$1:$AJ$40"))
        path = os.path.join(tempfile.mkdtemp(), "c.xlsx")
        wb.save(path)
        with zipfile.ZipFile(path) as z:
            ws = z.read("xl/worksheets/sheet1.xml").decode()
        order = re.findall(r"<(cols|sheetData|mergeCells|printOptions|pageMargins|pageSetup)[ >]", ws)
        self.assertEqual(order, ["cols", "sheetData", "mergeCells", "printOptions", "pageMargins", "pageSetup"])

    def test_帳票とHIZUMIも旧ブックの書式で(self):
        from inspection_tool import report_view
        from inspection_tool.hyoudai import template
        p = os.path.join(NAS, "117", "P001")
        j = jyouban.parse(nas_data.read_text(os.path.join(p, "JYOUBAN.csv")))
        sh = hizumi_sheet.to_workbook("LOT", hizumi.analyze(j, True), itaatsu.analyze(os.path.join(p, "ITAATSU.csv"))).sheets[0]
        self.assertEqual(sh.cells[(5, 8)][1].num_fmt, "0_ ;[Red]\\-0\\ ")             # 旧ブックの歪の表示形式
        self.assertEqual((sh.cells[(5, 8)][1].font, sh.cells[(5, 8)][1].size), ("游ゴシック", 8.0))
        self.assertEqual(sh.cells[(2, 7)][1].edges, ("medium",) * 4)
        self.assertEqual((sh.col_widths[2], sh.row_heights[2], sh.fit_one_page, sh.landscape), (9.75, 13.5, True, True))
        tpl = template("帳票(書式)", with_page=True)
        doc = {"sheet": tpl.to_doc() if hasattr(tpl, "to_doc") else {}}
        from inspection_tool.sheet_model import Sheet
        ws = Sheet("帳票")
        ws.put(2, 2, __import__("datetime").datetime(2026, 11, 3, 8, 30))
        ws.put(2, 4, "H573N50")
        sh = report_view.to_workbook({"sheet": ws.to_doc()}).sheets[0]
        self.assertEqual(sh.cells[(2, 2)][1].num_fmt, "m/d/yy h:mm")                     # 旧ブックの帳票の日時
        self.assertEqual((sh.cells[(2, 4)][1].font, sh.cells[(2, 4)][1].size), ("HGPｺﾞｼｯｸM", 12.0))
        self.assertEqual((sh.col_widths[2], sh.col_widths[8], sh.row_heights[1]), (18.125, 23.625, 30.0))
        self.assertTrue(sh.fit_one_page and sh.landscape)

    def test_HIZUMI(self):
        p = os.path.join(NAS, "117", "P001")
        j = jyouban.parse(nas_data.read_text(os.path.join(p, "JYOUBAN.csv")))
        path = os.path.join(tempfile.mkdtemp(), "HIZUMI.xlsx")
        hizumi_sheet.to_workbook("LOT", hizumi.analyze(j, True), itaatsu.analyze(os.path.join(p, "ITAATSU.csv"))).save(path)
        self.check(path)

    def test_日本語の色を渡しても_ファイルには英語(self):
        wb = xlsx_io.Workbook()
        sh = wb.add_sheet("試験")
        sh.set(1, 1, -1.5, xlsx_io.Style(num_fmt="0.0;[赤]-0.0"))
        path = os.path.join(tempfile.mkdtemp(), "t.xlsx")
        wb.save(path)
        self.assertEqual(format_codes(path), ["0.0;[Red]-0.0"])


if __name__ == "__main__":
    unittest.main()


class 押印欄(unittest.TestCase):
    def test_校正記録の右上に課長と組長の欄(self):
        s = cal.import_sheet(xlsx_io.read_sheet(VBA_XLSM, "校正記録"))
        ws = cal.print_sheet(s)
        names = [sp["text"] for sp in ws.shapes if sp.get("text")]
        self.assertEqual(names, ["課長", "組長"])
        path = os.path.join(tempfile.mkdtemp(), "c.xlsx")
        cal.to_workbook(s).save(path)
        with zipfile.ZipFile(path) as z:
            names = z.namelist()
            d = z.read("xl/drawings/drawing1.xml").decode("utf-8")
            ws_xml = z.read("xl/worksheets/sheet1.xml").decode("utf-8")
            ct = z.read("[Content_Types].xml").decode("utf-8")
        self.assertIn("xl/worksheets/_rels/sheet1.xml.rels", names)
        self.assertIn("課長", d)
        self.assertIn("組長", d)
        self.assertEqual(d.count("<xdr:sp "), 4)                       # 見出し2つ・印の欄2つ
        self.assertTrue(ws_xml.endswith('<drawing r:id="rId1"/></worksheet>'))
        self.assertIn("/xl/drawings/drawing1.xml", ct)
        import xml.etree.ElementTree as ET
        ET.fromstring(d)
