import datetime as dt
import unittest

from inspection_tool import vba_compat as vc


class Single精度(unittest.TestCase):
    def test_日付シリアルは約5_6分刻み(self):
        a = vc.to_serial(dt.datetime(2026, 9, 29, 14, 3))
        b = vc.to_serial(dt.datetime(2026, 10, 2, 11, 44))
        self.assertAlmostEqual((b - a) * 1440, 4181, places=3)
        self.assertEqual(vc.format_fixed((vc.f32(b) - vc.f32(a)) * 24 * 60, 0), "4179")

    def test_整数の測定値は変わらない(self):
        self.assertEqual(vc.f32(9981), 9981.0)


class Format関数(unittest.TestCase):
    def test_四捨五入は0から遠い方(self):
        self.assertEqual(vc.format_fixed(2.5, 0), "3")
        self.assertEqual(vc.format_fixed(-2.5, 0), "-3")
        self.assertEqual(vc.format_fixed(0.0005, 3), "0.001")
        self.assertEqual(vc.format_fixed(9.9449999, 3), "9.945")

    def test_Singleの値も見た目どおり(self):
        self.assertEqual(vc.format_fixed(vc.f32(9.945), 3), "9.945")

    def test_文字列と空(self):
        self.assertEqual(vc.format_fixed("10", 3), "10.000")
        self.assertEqual(vc.format_fixed("", 3), "")
        self.assertEqual(vc.format_fixed(None, 3), "")
        self.assertEqual(vc.format_fixed("abc", 1), "abc")


class Excel関数(unittest.TestCase):
    def test_ROUNDUPは15桁で丸めてから(self):
        self.assertEqual(vc.excel_roundup(10 + 10 * 0.005, 2), 10.05)
        self.assertEqual(vc.excel_rounddown(10 - 10 * 0.005, 2), 9.95)
        self.assertEqual(vc.excel_roundup(13 + 13 * 0.005, 2), 13.07)
        self.assertEqual(vc.excel_rounddown(13 - 13 * 0.005, 2), 12.93)

    def test_ROUND(self):
        self.assertEqual(vc.excel_round(1.005, 2), 1.01)
        self.assertEqual(vc.excel_round(2.675, 2), 2.68)


class セル代入(unittest.TestCase):
    def test_数値に見える文字列は数値になる(self):
        self.assertEqual(vc.cell_value("12.00"), 12.0)
        self.assertEqual(vc.cell_value("04103685"), 4103685.0)
        self.assertEqual(vc.cell_value("-0.036"), -0.036)

    def test_日付と時刻(self):
        self.assertEqual(vc.cell_value("2026/09/29 14:03"), dt.datetime(2026, 9, 29, 14, 3))
        self.assertEqual(vc.cell_value("2026/9/2"), dt.datetime(2026, 9, 2))
        self.assertEqual(vc.cell_value("7:05"), dt.time(7, 5))

    def test_そのまま残るもの(self):
        self.assertEqual(vc.cell_value("○"), "○")
        self.assertEqual(vc.cell_value("-"), "-")
        self.assertIsNone(vc.cell_value(""))
        self.assertEqual(vc.cell_value("H573N50"), "H573N50")


class Val関数(unittest.TestCase):
    def test_先頭から読める所まで(self):
        self.assertEqual(vc.vba_val("12.00mm"), 12.0)
        self.assertEqual(vc.vba_val(""), 0.0)
        self.assertEqual(vc.vba_val(" 1 2"), 12.0)
        self.assertEqual(vc.vba_val("-0.5x"), -0.5)


if __name__ == "__main__":
    unittest.main()
