import datetime as dt
import os
import tempfile
import unittest

from inspection_tool import calibration as cal
from inspection_tool import xlsx_io

from . import AIM_XLSX, VBA_XLSM


def diff(a: cal.CalibSheet, b: cal.CalibSheet) -> list:
    out = []
    for k in set(a.values) | set(b.values):
        x, y = a.values.get(k), b.values.get(k)
        if isinstance(x, float) and isinstance(y, float):
            if abs(x - y) > 1e-9:
                out.append((k, x, y))
        elif x != y:
            out.append((k, x, y))
    return out


class VBAの判定結果と一致(unittest.TestCase):
    def test_旧ブックとAIM_xlsxの校正記録を判定し直しても同じ(self):
        for src in (VBA_XLSM, AIM_XLSX):
            vals = xlsx_io.read_sheet(src, "校正記録")
            golden = cal.import_sheet(vals)
            s = cal.import_sheet(vals)
            cal.judge(s)
            cal.judge_1x2(s)
            self.assertEqual(diff(golden, s), [], src)

    def test_判定欄を消してから判定しても同じ(self):
        vals = xlsx_io.read_sheet(VBA_XLSM, "校正記録")
        golden = cal.import_sheet(vals)
        s = cal.import_sheet(vals)
        for r in range(9, 40):
            for c in (4, 6, 8, 10, 12, 14, 16, 18, 20, 22):
                s.set(r, c, None)
        cal.judge(s)
        cal.judge_1x2(s)
        self.assertEqual(diff(golden, s), [])


class 判定の規則(unittest.TestCase):
    def base(self):
        s = cal.blank_sheet("2025 年9月")
        for ref, v in {"AB2": 9.99, "AC2": 14.96, "AD2": 0.15, "AB3": 9.96, "AC3": 15.01, "AD3": 0.15,
                       "Z10": 1528.86, "Z11": 1528.73, "Z12": 1529.18, "Z13": 3053.28, "Z14": 3053.24, "Z15": 3414.47}.items():
            s.values[ref] = v
        return s

    def test_範囲内は丸_外は差(self):
        s = self.base()
        r = 9
        for c, v in ((3, 1529.3), (5, 1529.0), (7, 1529.2), (9, 3053.5), (11, 3053.3), (13, 3414.5),
                     (15, 9.987), (17, 15.2), (19, 10.026), (21, 15.048)):
            s.set(r, c, v)
        cal.judge(s)
        self.assertEqual(s.get(9, 4), "○")
        self.assertEqual(s.get(9, 16), "○")
        self.assertAlmostEqual(s.get(9, 18), abs(14.96 - 15.2))     # 北15 が許容外(基準より大=青)
        self.assertEqual(s.styles["R9"]["color"], cal.BLUE)
        self.assertEqual(s.get(10, 27), 1528.4)   # 下限
        self.assertEqual(s.get(10, 28), 1529.4)   # 上限

    def test_下限未満は負の差で赤(self):
        s = self.base()
        s.set(9, 3, 1528.0)
        cal.judge(s)
        self.assertAlmostEqual(s.get(9, 4), 1528.0 - 1528.4)
        self.assertEqual(s.styles["D9"]["color"], cal.RED)

    def test_巾Dの上限超えは巾Cの値で判定する_VBAのまま(self):
        s = self.base()
        s.set(9, 3, 1529.0)      # 巾C は上限内
        s.set(9, 5, 1530.0)      # 巾D は上限(1529.2)超え
        cal.judge(s)
        self.assertIsNone(s.get(9, 6))   # VBA では差が書かれない
        s.set(9, 3, 1530.0)
        cal.judge(s)
        self.assertAlmostEqual(s.get(9, 6), abs(1529.2 - 1530.0))

    def test_レーザー値が空の行は判定欄にハイフン(self):
        s = self.base()
        s.set(9, 3, 1529.3)
        cal.judge(s)
        self.assertEqual(s.get(9, 16), "-")
        self.assertEqual(s.styles["P9"]["color"], cal.RED)

    def test_1x2フラグの行は1x2真値で判定(self):
        s = self.base()
        for ref, v in {"Z18": 1000.48, "Z19": 1000.69, "Z20": 1000.54, "Z21": 2000.48, "Z22": 2000.48}.items():
            s.values[ref] = v
        s.set(9, 3, 1000.5)
        s.set(9, 24, 1)
        cal.judge(s)
        self.assertIsNone(s.get(9, 4))     # 通常の判定ではとばす
        cal.judge_1x2(s)
        self.assertEqual(s.get(9, 4), "○")
        self.assertEqual(s.get(23, 27), -1.0)   # Z23 が空 → 0±1.0


class 転記と保存(unittest.TestCase):
    def test_C列の最後の行の次へ転記(self):
        s = cal.blank_sheet()
        s.set(9, 3, "-")
        data = cal.LoadedData({"A1": "HABA", "B9": 1529.1, "B10": 1529.2, "B11": 1529.3, "B18": 3053.1,
                               "B19": 3052.3, "A23": 3413.6}, {"B3": 10.053, "C3": 15.07, "B4": 10.021, "C4": 15.013})
        row = cal.transfer(s, data)
        self.assertEqual(row, 10)
        self.assertEqual((s.get(10, 3), s.get(10, 13), s.get(10, 15), s.get(10, 21)), (1529.1, 3413.6, 10.021, 15.07))

    def test_寸法がないDATAなら何もしない(self):
        s = cal.blank_sheet()
        self.assertIsNone(cal.transfer(s, cal.LoadedData({"A1": None}, {})))

    def test_全クリア(self):
        s = cal.blank_sheet()
        s.set(12, 3, 1529.0)
        s.set(12, 16, "○")
        cal.clear(s)
        self.assertIsNone(s.get(12, 3))
        self.assertEqual(s.values["B12"], "4日")

    def test_月次ファイルを保存先すべてへ(self):
        s = cal.blank_sheet()
        s.set(9, 3, 1529.0)
        d1, d2 = tempfile.mkdtemp(), tempfile.mkdtemp()
        res = cal.save_files(s, [d1, d2], dt.date(2025, 9, 26))
        self.assertTrue(all(r["ok"] for r in res))
        p = os.path.join(d1, "2025.09", "202509校正記録.xlsx")
        self.assertTrue(os.path.isfile(p))
        back = xlsx_io.read_sheet(p, "校正記録")
        self.assertEqual(back[(9, 3)], 1529.0)


if __name__ == "__main__":
    unittest.main()
