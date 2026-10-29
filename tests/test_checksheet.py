"""目視チェックシート(旧 高精度公差.xlsx の「目視チェックシート」を雛形にして画面・印刷ページで出す)。"""
import unittest

from inspection_tool import hyoudai, hyoudai_view

from .test_web import TOKEN, WebBase


class 雛形(unittest.TestCase):
    def test_紙面の中身(self):
        ws = hyoudai.template("目視チェックシート", with_page=True)
        self.assertEqual([ws.get(13, c) for c in (2, 3, 6, 8, 9, 12)], ["枚数", "異常", "判定", "枚数", "異常", "判定"])
        self.assertEqual([ws.get(r, 2) for r in range(14, 29)], [float(n) for n in range(1, 16)])
        self.assertEqual([ws.get(r, 8) for r in range(14, 29)], [float(n) for n in range(16, 31)])
        self.assertEqual(ws.get(30, 2), "高精度○　中精度△　NG×")
        self.assertEqual(ws.get(31, 2), "表面目視及び公差内かどうかを評価")
        self.assertIn([14, 3, 14, 5], ws.merges)
        self.assertEqual(ws.effective(14, 2)["bd"], ["t", "t", "t", "t"])
        self.assertEqual((ws.effective(14, 2)["sz"], ws.base["fn"]), (16.0, "ＭＳ Ｐゴシック"))
        p = ws.page
        self.assertEqual((p["print_area"], p["landscape"], p["fit"]), ([2, 2, 31, 12], False, True))
        texts = [s.get("text") for s in ws.shapes]
        self.assertIn("厚板検査ライン　目視チェックシート", texts)
        self.assertIn("LOTNO", texts)
        svg = next(s["svg"] for s in ws.shapes if s["type"] == "svg")
        for word in ("日付", "検査員", "板サイズ", "補正値", "ﾏｲｸﾛ測定値", "補正測定後誤差", "北", "中央", "南"):
            self.assertIn(f">{word}<", svg)

    def test_印刷ページはA4縦1枚(self):
        ws = hyoudai.template("目視チェックシート", with_page=True)
        pages, setup = hyoudai_view.pages(ws)
        self.assertEqual((len(pages), setup["landscape"]), (1, False))
        html = hyoudai_view.render_page(ws, "目視チェックシート")
        self.assertIn("size:A4 portrait", html)
        self.assertIn("厚板検査ライン", html)


class 画面(WebBase):
    def test_画面と印刷ページ(self):
        self.assertIn("目視チェックシート", self._text("/checksheet"))
        self.assertIn("LOTNO", self._text(f"/report/checksheet?t={TOKEN}"))
        self.assertEqual(self._status("/report/checksheet"), 401)


if __name__ == "__main__":
    unittest.main()
