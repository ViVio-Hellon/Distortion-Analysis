"""画面の部品(JavaScript)の種類を PC の設定に任せない(NLM-PC3: レジストリで .js が text/plain)。"""
import mimetypes
import unittest

from .test_web import WebBase


class 部品の種類(WebBase):
    def test_PCの設定がtext_plainでもJavaScriptとして返す(self):
        mimetypes.add_type("text/plain", ".js")        # レジストリが .js を text/plain にしている PC をまねる
        mimetypes.add_type("text/plain", ".css")
        try:
            for path, want in (("/static/js/app.js", "text/javascript"), ("/static/js/views/analysis.js", "text/javascript"),
                               ("/static/css/app.css", "text/css")):
                r = self.c.get(path, headers={"Host": "127.0.0.1"})
                self.assertEqual(r.status_code, 200, path)
                self.assertTrue(r.headers["Content-Type"].startswith(want), (path, r.headers["Content-Type"]))
                r.close()
        finally:
            from app import fix_mimetypes
            fix_mimetypes()

    def test_起動前の確認でも調べる(self):
        import start_app
        self.assertEqual(start_app.static_problems(self.c.application), [])

    def test_部品が動かないときの案内と診断ページ(self):
        html = self._text("/lots")
        self.assertIn('id="jsfail"', html)
        self.assertIn("/diag", html)
        d = self._text("/diag")
        self.assertIn("画面の部品の種類(サーバが返す)", d)
        self.assertIn("text/javascript", d)
        self.assertIn("検査データのフォルダに届くか", d)
        self.assertNotIn("<script", d, "診断ページは部品が動かなくても読める")


if __name__ == "__main__":
    unittest.main()
