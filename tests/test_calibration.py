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

    def test_上限超えは各項目の値で判定する(self):
        """VBA は巾D で巾C を、対角G で丈B を見ていた(利用者の指示で直した)。"""
        s = self.base()
        s.set(9, 3, 1529.0)      # 巾C は上限内
        s.set(9, 5, 1530.0)      # 巾D は上限(1529.2)超え
        cal.judge(s)
        self.assertAlmostEqual(s.get(9, 6), abs(1529.2 - 1530.0))
        self.assertEqual(s.get(9, 4), "○")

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
        self.assertEqual(s.get(23, 27), 2235.2)   # Z23(旧ブックの値 2236.24)−1.0

    def test_基準値が欠けていたら判定しない(self):
        """VBA は空の基準値を 0 として判定していた。画面の「判定の基準値」で入れるよう知らせる。"""
        s = self.base()
        s.values.pop("Z11")
        s.values.pop("AD3")
        s.set(9, 3, 1529.3)
        with self.assertRaises(cal.CalibSettingMissing) as cm:
            cal.judge(s)
        self.assertIn("人測定平均値 D(巾)", str(cm.exception))
        self.assertIn("許容値 南", str(cm.exception))
        self.assertIsNone(s.get(9, 4), "判定欄は書き換えない")

    def test_1x2真値は1x2フラグの行があるときだけ要る(self):
        s = self.base()
        s.values.pop("Z23")
        self.assertEqual(cal.missing_settings(s), [])
        s.set(9, 24, 1)
        self.assertEqual(cal.missing_settings(s), ["1*2真値 G(対角)"])

    def test_新しい記録は旧ブックの基準値から始まる(self):
        s = cal.blank_sheet()
        self.assertEqual((s.values["Z10"], s.values["AB2"], s.values["AD2"], s.values["AB1"]),
                         (1528.8555555555554, 9.99, 0.15, "2025.1.24"))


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


class 画面と印刷(unittest.TestCase):
    """判定の基準値の入力と、VBA と同じ紙面の印刷ページ。"""

    @classmethod
    def setUpClass(cls):
        from .test_web import make_client
        cls.c = make_client()
        cls.H = {"X-Tool-Token": "test-token", "Host": "127.0.0.1"}

    def state(self):
        return self.c.get("/api/calib", headers=self.H).get_json()

    def test_基準値を入れて判定に使う(self):
        st = self.state()
        self.assertEqual([t["human"] for t in st["settings"]["touch"]], ["Z10", "Z11", "Z12", "Z13", "Z14", "Z15"])
        r = self.c.post("/api/calib/settings", json={"version": st["version"], "values": {"Z10": "1528.9", "AB1": "2026.10.30"}},
                        headers=self.H)
        self.assertEqual(r.status_code, 200)
        j = r.get_json()
        self.assertEqual((j["sheet"]["values"]["Z10"], j["sheet"]["values"]["AB1"]), (1528.9, "2026.10.30"))

    def test_数値でない基準値と決まった欄以外は断る(self):
        st = self.state()
        r = self.c.post("/api/calib/settings", json={"version": st["version"], "values": {"Z10": "abc"}}, headers=self.H)
        self.assertEqual(r.status_code, 400)
        r = self.c.post("/api/calib/settings", json={"version": st["version"], "values": {"C9": "1"}}, headers=self.H)
        self.assertEqual(r.status_code, 400)

    def test_基準値が欠けていたら判定Onlyは断る(self):
        st = self.state()
        self.c.post("/api/calib/settings", json={"version": st["version"], "values": {"AD2": ""}}, headers=self.H)
        st = self.state()
        self.assertIn("許容値 北", st["settings"]["missing"])
        r = self.c.post("/api/calib/judge", json={"version": st["version"]}, headers=self.H)
        self.assertEqual(r.status_code, 422)
        self.assertIn("許容値 北", r.get_json()["error"]["message"])
        self.c.post("/api/calib/settings", json={"version": st["version"], "values": {"AD2": "0.15"}}, headers=self.H)

    def test_測定値と月を書き換えて判定し直す(self):
        """測定値の書き換え(訂正)ができ、判定Only で判定し直される。月の見出し(C3)も書き換えられる。"""
        st = self.state()
        r = self.c.post("/api/calib/edit", json={"version": st["version"], "cells": {"C30": "1529.0", "C3": "　　2026 年10月"}},
                        headers=self.H)
        st = r.get_json()
        self.assertEqual((st["sheet"]["values"]["C30"], st["sheet"]["values"]["C3"]), (1529.0, "　　2026 年10月"))
        st = self.c.post("/api/calib/judge", json={"version": st["version"]}, headers=self.H).get_json()
        self.assertEqual(st["sheet"]["values"]["D30"], "○")
        st = self.c.post("/api/calib/edit", json={"version": st["version"], "cells": {"C30": "1527.0"}}, headers=self.H).get_json()
        st = self.c.post("/api/calib/judge", json={"version": st["version"]}, headers=self.H).get_json()
        self.assertLess(st["sheet"]["values"]["D30"], 0)                 # 訂正した値で判定し直した(下限割れ)
        html = self.c.get("/report/calibration", headers={"Host": "127.0.0.1"}, query_string={"t": "test-token"})
        self.assertIn("2026 年10月", html.get_data(as_text=True))
        self.assertIn("両面印刷", html.get_data(as_text=True))
        html.close()

    def test_印刷はVBAの紙面と同じく2ページ(self):
        r = self.c.get("/report/calibration", headers={"Host": "127.0.0.1"}, query_string={"t": "test-token"})
        html = r.get_data(as_text=True)
        r.close()
        self.assertEqual(html.count('class="pg"'), 2)            # B〜W(記録)と X〜AJ(基準値)
        self.assertIn("scale(0.4300)", html)                       # VBA の印刷倍率 43%
        self.assertIn("size:A4 portrait", html)
        self.assertIn("ﾀｯﾁｾﾝｻｰ", html)


class 表示形式(unittest.TestCase):
    def test_負の数は括弧で赤(self):
        from inspection_tool import hyoudai_view as hv
        self.assertEqual(hv.num_text(-0.04, "0.000_);[Red]\\(0.000\\)"), ("(0.040)", True))
        self.assertEqual(hv.num_text(1528.86, "0.0_);[Red]\\(0.0\\)"), ("1528.9", False))
        self.assertEqual(hv.num_text(36.1, "0.0_ "), ("36.1", False))
        self.assertEqual(hv.num_text(1, "yyyy/m/d\\ h:mm;@"), ("1", False))


class 校正板の寸法の入れ直し(unittest.TestCase):
    """気温で校正板の寸法が変わったとき、その日から使う寸法を入れ直す。前の日の行は前の寸法のまま判定する。"""

    def sheet(self):
        s = 判定の規則().base()
        s.set(10, 3, 1529.3)          # 2日: 1組目(C 1528.86 → 1528.4〜1529.4)で ○
        s.set(18, 3, 1527.2)          # 10日: 2組目(C 1527.0 → 1526.5〜1527.5)で ○
        sets = cal.baselines(s)
        second = {"from": 10, "human": dict(sets[0]["human"], C=1527.0), "true12": dict(sets[0]["true12"]), "memo": "10日 気温 8℃"}
        cal.set_baselines(s, sets + [second])
        return s

    def test_行ごとにその日の寸法で判定する(self):
        s = self.sheet()
        cal.judge(s)
        self.assertEqual(s.get(10, 4), "○", "前の日の行は前の寸法のまま(VBA では外れていた)")
        self.assertEqual(s.get(18, 4), "○")
        self.assertEqual((s.get(10, 27), s.get(10, 28)), (1526.5, 1527.5), "AA・AB 列はいちばん新しい組")
        self.assertEqual(s.values["Z10"], 1527.0)
        self.assertEqual(s.values["Z8"], "10日 気温 8℃")
        self.assertEqual(cal.row_baselines(s)[17], 0)
        self.assertEqual(cal.row_baselines(s)[18], 1)

    def test_1組だけなら従来どおり(self):
        s = 判定の規則().base()
        s.set(10, 3, 1529.3)
        cal.judge(s)
        self.assertEqual(len(cal.baselines(s)), 1)
        self.assertEqual(s.get(10, 4), "○")

    def test_欠けている寸法は組ごとに知らせる(self):
        s = self.sheet()
        sets = cal.baselines(s)
        sets[1]["human"]["G"] = None
        cal.set_baselines(s, sets)
        self.assertIn("人測定平均値 G(対角)(10日〜)", cal.missing_settings(s))

    def test_1日からの組が要り_同じ日は2つ持てない(self):
        s = self.sheet()
        sets = cal.baselines(s)
        with self.assertRaises(ValueError):
            cal.set_baselines(s, sets[1:])
        with self.assertRaises(ValueError):
            cal.set_baselines(s, sets + [dict(sets[1])])

    def test_全クリアはいちばん新しい寸法を1日から(self):
        s = self.sheet()
        cal.clear(s)
        sets = cal.baselines(s)
        self.assertEqual((len(sets), sets[0]["from"], sets[0]["human"]["C"]), (1, 1, 1527.0))

    def test_印刷に入れ直した日と一覧が出る(self):
        s = self.sheet()
        ws = cal.print_sheet(s)
        self.assertEqual(ws.get(18, 2), "10日②")
        self.assertEqual(ws.fmt[(18, 3)]["bd"][1], "m")                 # その行の上に太線
        self.assertEqual(ws.get(cal.HISTORY_TOP, 25), "校正板の寸法の入れ直し(人測定平均値)")
        self.assertEqual(ws.get(cal.HISTORY_TOP + 3, 25), "② 10日〜")
        self.assertEqual(ws.get(cal.HISTORY_TOP + 3, 26), 1527.0)
        self.assertEqual(ws.get(cal.HISTORY_TOP + 3, 32), "10日 気温 8℃")
        wb = cal.to_workbook(s)
        self.assertEqual(wb.sheets[0].cells[(18, 2)][0], "10日②")

    def test_保存の口(self):
        from .test_web import make_client
        c = make_client()
        H = {"X-Tool-Token": "test-token", "Host": "127.0.0.1"}
        st = c.get("/api/calib", headers=H).get_json()
        sets = st["settings"]["baselines"]
        new = sets + [{"from": "12", "human": dict(sets[-1]["human"], C="1527.0"), "true12": sets[-1]["true12"], "memo": "暑い"}]
        r = c.post("/api/calib/baselines", json={"version": st["version"], "baselines": new}, headers=H)
        self.assertEqual(r.status_code, 200)
        j = r.get_json()
        self.assertEqual([b["from"] for b in j["settings"]["baselines"]], [1, 12])
        self.assertEqual((j["settings"]["row_sets"]["19"], j["settings"]["row_sets"]["20"]), (0, 1))
        bad = [dict(new[1], **{"from": "abc"})]
        self.assertEqual(c.post("/api/calib/baselines", json={"version": j["version"], "baselines": bad}, headers=H).status_code, 400)
        bad = [dict(new[0], human=dict(new[0]["human"], C="x"))]
        self.assertEqual(c.post("/api/calib/baselines", json={"version": j["version"], "baselines": bad}, headers=H).status_code, 400)
        # 元に戻す(ほかのテストに影響させない)
        c.post("/api/calib/baselines", json={"version": j["version"], "baselines": sets}, headers=H)


class 記録なし(unittest.TestCase):
    def test_タッチセンサーだけ_定盤レーザーだけ_両方(self):
        s = 判定の規則().base()
        for c, v in ((3, 1529.3), (5, 1529.0), (15, 9.987), (17, 15.0)):
            s.set(9, c, v)
        cal.judge(s)
        self.assertEqual((s.get(9, 4), s.get(9, 16)), ("○", "○"))
        cal.mark_blank(s, 1, "touch")
        self.assertEqual([s.get(9, c) for c in (3, 5, 7, 9, 11, 13)], ["-"] * 6)
        self.assertIsNone(s.get(9, 4))
        self.assertEqual(s.get(9, 15), 9.987, "定盤レーザーはそのまま")
        cal.judge(s)
        self.assertIsNone(s.get(9, 4), "「-」は判定しない")
        self.assertEqual(s.get(9, 16), "○")
        cal.mark_blank(s, 2, "laser")
        self.assertEqual([s.get(10, c) for c in (15, 17, 19, 21)], ["-"] * 4)
        self.assertIsNone(s.get(10, 3))
        cal.mark_blank(s, 3, "both")
        self.assertEqual((s.get(11, 3), s.get(11, 21)), ("-", "-"))
        with self.assertRaises(ValueError):
            cal.mark_blank(s, 32, "touch")
        with self.assertRaises(ValueError):
            cal.mark_blank(s, 1, "x")

    def test_画面の口(self):
        from .test_web import make_client
        c = make_client()
        H = {"X-Tool-Token": "test-token", "Host": "127.0.0.1"}
        st = c.get("/api/calib", headers=H).get_json()
        r = c.post("/api/calib/blank", json={"version": st["version"], "day": "31", "part": "laser"}, headers=H)
        self.assertEqual(r.status_code, 200)
        self.assertEqual(r.get_json()["sheet"]["values"]["O39"], "-")
        r = c.post("/api/calib/blank", json={"version": r.get_json()["version"], "day": "x", "part": "laser"}, headers=H)
        self.assertEqual(r.status_code, 400)


class 日の記録を消す(unittest.TestCase):
    def test_間違えたSaveを消すと次のSaveはまたその日(self):
        s = 判定の規則().base()
        data = cal.LoadedData({"A1": "HABA", "B9": 1529.1, "B10": 1529.2, "B11": 1529.3, "B18": 3053.1,
                               "B19": 3052.3, "A23": 3413.6}, {"B3": 10.053, "C3": 15.07, "B4": 10.021, "C4": 15.013})
        self.assertEqual(cal.transfer(s, data), 9)
        self.assertEqual(cal.transfer(s, data), 10)          # 間違えてもう1回 Save した(2日に入った)
        cal.judge(s)
        cal.mark_blank(s, 2, "clear")
        self.assertTrue(all(s.get(10, c) is None for c in range(3, 25)))
        self.assertEqual(s.get(10, 2), "2日", "日付の欄は残す")
        self.assertEqual(cal.transfer(s, data), 10, "次の Save はまた 2日")
