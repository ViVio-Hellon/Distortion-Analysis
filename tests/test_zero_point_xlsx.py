import datetime as dt
import os
import statistics
import tempfile
import unittest

from inspection_tool import vba_compat as vc
from inspection_tool import xlsx_io, zero_point

from . import NAS

HZ = os.path.join(NAS, "Hizumi")


class 定盤ゼロ点(unittest.TestCase):
    def test_統計と閾値(self):
        r = zero_point.analyze(os.path.join(HZ, "DebugHizumiHosei1A.csv"), "DebugHizumiHosei1A.csv", "-30")
        area = [r.grid[i][j] for i in range(1, 80) for j in range(1, 42)]
        self.assertEqual(len(area), 79 * 41)
        self.assertAlmostEqual(r.average, sum(area) / len(area))
        self.assertEqual(r.median, statistics.median(area))
        self.assertEqual(r.maximum, max(area))
        self.assertTrue(all(float(h["value"]) <= -30 for h in r.hits))
        self.assertEqual(len(r.hits), sum(1 for v in area if v <= -30))
        self.assertEqual(r.grid[0][1], -780.0)   # 1行目は X 座標
        self.assertEqual(r.grid[1][0], 1560.0)   # 1列目は Y 座標

    def test_最頻値は範囲内で先に出てくる値(self):
        self.assertEqual(zero_point._excel_mode([3, 1, 1, 3, 2]), 3)
        self.assertIsNone(zero_point._excel_mode([1, 2, 3]))


class xlsx(unittest.TestCase):
    def test_書いて読む(self):
        wb = xlsx_io.Workbook()
        sh = wb.add_sheet("テスト")
        sh.set_ref("A1", "見出し", xlsx_io.Style(bold=True))
        sh.set_ref("B2", 1.25, xlsx_io.Style(num_fmt="0.000"))
        sh.set_ref("C3", dt.datetime(2025, 9, 24, 13, 50))
        sh.set_ref("D4", -0.5, xlsx_io.Style(color="FF0000"))
        sh.merges.append("A1:B1")
        p = os.path.join(tempfile.mkdtemp(), "x.xlsx")
        wb.save(p)
        back = xlsx_io.read_sheet(p, "テスト")
        self.assertEqual(back[(1, 1)], "見出し")
        self.assertEqual(back[(2, 2)], 1.25)
        self.assertEqual(back[(3, 3)], dt.datetime(2025, 9, 24, 13, 50))
        self.assertEqual(back[(4, 4)], -0.5)
        self.assertEqual(xlsx_io.sheet_names(p), ["テスト"])


if __name__ == "__main__":
    unittest.main()
