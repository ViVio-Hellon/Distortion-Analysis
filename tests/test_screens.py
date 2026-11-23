"""画面を本物のブラウザで開き、主な操作が通ることを確かめる(JS の試験)。

- どの画面も、画面のエラー(JavaScript の例外・500番台の応答)なしに開く。「部品が読めません」の帯が出ない
- 歪・板厚: 対象板データ抽出 → 歪の表 → 板厚タブ(色のグラデーション。板厚合わせは無い)
- 校正記録: 校正値Load で日付の行に数値 → 判定Only → 校正値Save で保存(利用者の指示の順)
- 帳票: 帳票出力 → 表が出て、印刷・Excel が押せる
- ツールのフォルダだけ新しい版になったら、画面の上に「起動し直してください」が出る

ツールを本当に 127.0.0.1 で待ち受けさせて、Chromium から開く。Node.js の Playwright が無い所では飛ばす。
"""
import datetime as dt
import os
import threading
import unittest

from inspection_tool import config

from . import _browser
from .test_web import LOT, TEST_LOT, TOKEN, WebBase

PAGES = ["/lots", "/analysis", "/got", "/calibration", "/zeropoint", "/settings", "/report", "/hiki", "/pending", "/checksheet"]


class 画面の操作(WebBase):
    @classmethod
    def setUpClass(cls):
        _browser.need_browser()
        super().setUpClass()
        import logging
        from werkzeug.serving import make_server
        logging.getLogger("werkzeug").setLevel(logging.ERROR)      # 要求ごとの行を試験の出力に出さない
        app = cls.c.application
        cls.server = make_server("127.0.0.1", 0, app, threaded=True)
        threading.Thread(target=cls.server.serve_forever, daemon=True).start()
        # 校正値Load が読む、今日の KOUSEI ファイル
        kfolder = os.path.join(cls.kousei, dt.date.today().strftime("%Y%m%d") + "_120000")
        os.makedirs(kfolder, exist_ok=True)
        with open(os.path.join(kfolder, os.path.basename(kfolder) + "_KOUSEI.csv"), "w", encoding="cp932", newline="") as f:
            f.write("HIZUMI\r\n40.022,10.137\r\n0.022,10.053,15.07\r\n-0.007,10.021,15.013\r\n")
        h = {"X-Tool-Token": TOKEN, "Host": "127.0.0.1"}
        st = cls.c.get("/api/calib", headers=h).get_json()
        cls.c.post("/api/calib/clear", json={"version": st["version"]}, headers=h)
        cls.r = _browser.run("screens.js", {"base": f"http://127.0.0.1:{cls.server.server_port}",
                                            "lot": LOT, "testLot": TEST_LOT, "pages": PAGES})

    @classmethod
    def tearDownClass(cls):
        if hasattr(cls, "server"):
            cls.server.shutdown()

    def flow(self, name):
        f = self.r["flows"][name]
        self.assertTrue(f["ok"], f"{name}: {f.get('error')}")
        self.assertEqual(f["errors"], [], name)
        return f

    def test_どの画面もエラーなく開く(self):
        for path in PAGES:
            p = self.r["pages"][path]
            self.assertEqual(p["errors"], [], path)
            self.assertFalse(p["jsfail"], f"{path}: 「画面の部品を読み込めません」の帯が出ています")
            self.assertEqual(p["ver"], "VER" + config.version(), path)
            self.assertEqual(p["appJs"], 1, f"{path}: app.js が別の名前で2回読まれ、2つ動いています(心拍が二重になる)")
            self.assertLessEqual(p["beats"], 1, f"{path}: 開いた直後の心拍が {p['beats']} 本(1本のはず)")

    def test_歪と板厚(self):
        f = self.flow("歪・板厚")
        self.assertGreater(f["hzRows"], 5, "歪の表が出る")
        self.assertGreaterEqual(f["colors"], 3, "板厚の表は値で色が変わる(グラデーション)")
        self.assertFalse(f["micrometer"], "板厚合わせ(ﾏｲｸﾛﾒｰﾀ)は削除した")
        self.assertTrue(f["printEnabled"], "読み込んだら印刷用ページが押せる")

    def test_校正値LoadからSaveまで(self):
        f = self.flow("校正記録")
        self.assertIn("1日の行に数値をセットしました", f["load"])
        self.assertEqual(f["c9"], "1528.5", "Load した時点で、日付の行に数値が入っている")
        self.assertIn("保存", f["save"])
        self.assertNotIn("転記", f["save"], "Save は保存だけ(数値のセットは Load)")
        # Load した今日の行(1日)は①の組の範囲。入れ直すと日が重なるので、組を足さずに①を直すよう知らせる
        self.assertIn("1日の行は ①", f["rebase"])
        self.assertEqual(f["chips"], 1)

    def test_帳票出力(self):
        f = self.flow("帳票")
        self.assertGreater(f["rows"], 10)
        self.assertIn("Meiryo UI", f["font"])

    def test_古い版が動いていたら知らせる(self):
        f = self.flow("古い版の知らせ")
        self.assertTrue(f["quiet"], "同じ版なら何も出さない")
        self.assertIn("新しい版(VER9.9.9)", f["text"])
        self.assertIn(f"古い版(VER{config.version()})", f["text"])
        self.assertIn("起動し直してください", f["text"])


if __name__ == "__main__":
    unittest.main()
