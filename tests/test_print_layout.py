"""印刷の見た目を、本物のブラウザで描いて確かめる(帳票・表題・積合せ票・目視チェックシート・校正記録・HIZUMI)。

印刷の直しが続いた(1.4.2〜1.4.7: 色が出ない・下線が罫線と重なる・列幅が左右で違う・右端の罫線が欠ける)のは、
描いた結果を比べる試験が無かったため。ここで数値にして守る。

Node.js の Playwright が無い所では飛ばす(tests/_browser.py)。
"""
import os
import tempfile
import unittest
from urllib.parse import quote

from . import _browser
from .test_web import LOT, TOKEN, WebBase, write_shikake_texts

SHEETS = ("帳票", "表題", "積合せ票", "目視チェックシート", "校正記録", "HIZUMI")


class 印刷の見た目(WebBase):
    @classmethod
    def setUpClass(cls):
        _browser.need_browser()
        super().setUpClass()
        cls.dir = tempfile.mkdtemp(prefix="aim_print_")
        cls.pages = cls._make_pages()
        jobs = [{"name": n, "file": p, "texts": ["1", "16", "高精度○　中精度△　NG×", "枚数"]} for n, p in cls.pages.items()]
        cls.m = _browser.run("measure_print.js", jobs)

    @classmethod
    def _api(cls, method, path, body=None, **params):
        h = {"X-Tool-Token": TOKEN, "Host": "127.0.0.1"}
        r = cls.c.post(path, json=body or {}, headers=h) if method == "POST" else cls.c.get(path, query_string=params, headers=h)
        return r

    @classmethod
    def _save(cls, name, path):
        r = cls.c.get(path, headers={"Host": "127.0.0.1"})
        assert r.status_code == 200, (name, r.status_code, r.get_data(as_text=True)[:300])
        out = os.path.join(cls.dir, f"{len(os.listdir(cls.dir))}.html")
        with open(out, "w", encoding="utf-8") as f:
            f.write(r.get_data(as_text=True))
        r.close()
        return out

    @classmethod
    def _make_pages(cls):
        """画面と同じ手順で紙面を作り、印刷ページ(HTML)を取っておく。"""
        pages = {}
        # 帳票(高精度の色塗り・公差外れの下線が入る)
        st = cls._api("GET", "/api/report").get_json()
        j = cls._api("POST", "/api/report/build", dict(LOT, version=st["version"], answers=[])).get_json()
        assert "version" in j, j
        # 余りが無くなるまで梱包1に振り分けてから梱包確定(太枠・下線・色塗りが付く)
        ver, form = j["version"], j["state"]["form"]
        for group in ("H", "M"):
            while form[group][0] != "0":
                r = cls._api("POST", "/api/report/op", {"op": "spin", "version": ver, "answers": [],
                                                        "params": {"group": group, "k": 1, "up": True}}).get_json()
                ver, form = r["version"], r["state"]["form"]
        r = cls._api("POST", "/api/report/op", {"op": "pack", "version": ver, "answers": []}).get_json()
        assert r["notices"] == [], r["notices"]
        pages["帳票"] = cls._save("帳票", f"/report/aim?t={TOKEN}")
        # 表題・積合せ票
        folder = write_shikake_texts()
        cls._api("POST", "/api/settings", {"values": {"shikake_text_dir": folder, "shikake_source": "offline",
                                                      "shikake_db_dir": os.path.join(folder, "なし")}})
        cls._api("POST", "/api/shikake/import", {"kind": "both"})
        hy = cls._api("GET", "/api/hyoudai").get_json()
        r = cls._api("POST", "/api/hyoudai/op", {"op": "candidates", "version": hy["version"]}).get_json()
        cls._api("POST", "/api/hyoudai/op", {"op": "paste", "version": r["version"]})
        for name in ("表題", "積合せ票"):
            pages[name] = cls._save(name, f"/report/hyoudai?t={TOKEN}&sheet={quote(name)}")
        pages["目視チェックシート"] = cls._save("目視チェックシート", f"/report/checksheet?t={TOKEN}")
        pages["校正記録"] = cls._save("校正記録", f"/report/calibration?t={TOKEN}")
        cls._api("POST", "/api/analysis/main", dict(LOT, anomaly=True))
        q = "&".join(f"{k}={quote(v)}" for k, v in LOT.items())
        pages["HIZUMI"] = cls._save("HIZUMI", f"/report/hizumi?t={TOKEN}&kind=main&anomaly=1&{q}")
        return pages

    def test_どの紙面もエラーなく描ける(self):
        for name in SHEETS:
            self.assertEqual(self.m[name]["errors"], [], name)
            self.assertGreater(self.m[name]["tables"], 0, name)

    def test_表が紙面からはみ出さない_右端の罫線が欠けない(self):
        for name in SHEETS:
            self.assertLessEqual(self.m[name]["overflow"], 0.5, f"{name}: 表が {self.m[name]['overflow']:.1f}px はみ出して右端が切れます")

    def test_ページ数(self):
        want = {"帳票": 1, "表題": 1, "積合せ票": 1, "目視チェックシート": 1, "校正記録": 2, "HIZUMI": 1}
        self.assertEqual({n: self.m[n]["pages"] for n in SHEETS}, want)

    def test_帳票の色塗りは印刷でも出る(self):
        m = self.m["帳票"]
        self.assertGreater(m["colored"], 0, "色つきのセル(高精度・公差外れ)がある")
        self.assertTrue(m["colorExact"], "印刷で背景色を省かない指定(print-color-adjust: exact)")

    def test_帳票の下線は罫線と重ならない(self):
        gap = self.m["帳票"]["underline"]
        self.assertIsNotNone(gap, "下線つきのセル(公差外れ)がある")
        self.assertGreaterEqual(gap, 4.0, f"字の下端からセルの下端まで {gap:.1f}px。下線(字の 2px 下・太さ 1.5px)が罫線と重なります")

    def test_目視チェックシートの枚数の列は左右同じ幅(self):
        w = self.m["目視チェックシート"]["widths"]
        self.assertAlmostEqual(w["1"], w["16"], delta=0.6, msg=f"1〜15 の列 {w['1']:.1f}px / 16〜30 の列 {w['16']:.1f}px")

    def test_目視チェックシートの凡例は縮めずに出す(self):
        f = self.m["目視チェックシート"]["fonts"]
        self.assertGreaterEqual(f["高精度○　中精度△　NG×"], 9.0, "凡例は右の空いたセルへはみ出して、普通の大きさで出す")

    def test_字が切れているセルが無い(self):
        for name in ("表題", "積合せ票", "目視チェックシート", "校正記録"):
            self.assertEqual(self.m[name]["clipped"], [], name)


if __name__ == "__main__":
    unittest.main()
