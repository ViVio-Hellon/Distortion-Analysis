"""帳票(AIM実績): VBA の帳票シートとの突き合わせと、各手続きの決まり。"""
import datetime as dt
import os
import unittest

from inspection_tool import nas_data, xlsx_io
from inspection_tool import report_ops as ro
from inspection_tool.sheet_model import Asker, NeedAnswer, Sheet, VbaRuntimeError, compare_literal, excel_sort_key

from . import FIXTURES, VBA_XLSM

REPORT = os.path.join(FIXTURES, "report")


def lot_input() -> ro.LotInput:
    ita = nas_data.read_itainfo_cells(os.path.join(REPORT, "ITAINFO.csv"))
    lot = nas_data.read_lotinfo(os.path.join(REPORT, "LOTINFO.csv"))
    return ro.LotInput(ita, [lot.cell(a) for a in range(1, 26)])


def build(opts=None, now=dt.datetime(2025, 9, 26, 10, 0), answers=()):
    ask = Asker(list(answers))
    return ro.build_report(lot_input(), opts or ro.Options(), now, ask), ask


class VBAの帳票と同じ(unittest.TestCase):
    """旧ブックの帳票シート(H892A50、13枚)を、同じ入力から作り直して全セルを比べる。"""

    @unittest.skipUnless(os.path.isfile(VBA_XLSM), "旧ブックなし")
    def test_帳票出力と梱包確定で全セル一致(self):
        res, ask = build()
        ws, form = res.sheet, res.form
        self.assertEqual((form["H"][0], form["M"][0], form["N0"]), ("0", "13", "0"))
        self.assertEqual(form["lot_tmp"], "H892A50")
        # 中精度 13 枚を 1梱包目7・2梱包目3・3梱包目3 に振り分け(スピンボタンで)
        for k, n in ((1, 7), (2, 3), (3, 3)):
            for _ in range(n):
                ro.spin(form, "M", k, True)
        self.assertEqual(form["M"], ["0", "7", "3", "3", "0", "0"])
        ro.pack_confirm(ws, form, Asker())
        gold = xlsx_io.read_sheet(VBA_XLSM, "帳票")
        diff = [(r, c, gold.get((r, c)), ws.values.get((r, c)))
                for (r, c) in sorted(set(gold) | set(ws.values)) if gold.get((r, c)) != ws.values.get((r, c))]
        # 作業時間(E23)だけは利用者の指示で直した(VBA は Single で 2874、正しくは 2877)
        self.assertEqual(diff, [(23, 5, 2874.0, 2877.0)])
        self.assertEqual(len(gold), 711)

    def test_作業時間はDoubleで計算する(self):
        """VBA は Single で約5.6分きざみ(2874)。利用者の指示で直した。"""
        res, _ = build()
        self.assertEqual(res.sheet.get(14 + 9, 5), 2877.0)

    def test_印刷範囲と非表示列(self):
        res, _ = build()
        p = res.sheet.page
        self.assertEqual(p["print_area"], [1, 1, 19, 29])
        self.assertEqual(p["header_right"], "&D  印刷　")
        self.assertEqual(sorted(res.sheet.hidden_cols), [2, 3, 7, 8, 9, 10, 11, 15])


def sheet_with(rows):
    """見出し+データ行だけの帳票(列番号: 値)。"""
    ws = Sheet("帳票")
    ro.labels(ws)
    for i, row in enumerate(rows, start=2):
        for c, v in row.items():
            ws.set(i, c, v)
    return ws


class 並び替え(unittest.TestCase):
    def test_判定はふりがな順(self):
        names = ["不良", "判定待ち", "製品", "廃棄", "中精度", "高精度", "廃棄(ｽﾎﾟｯﾄ)", "異常", "ｽﾄｱ(製品)", "廃棄(ｽﾄｱ)", "-"]
        got = sorted(names, key=excel_sort_key)
        self.assertEqual(got, ["-", "ｽﾄｱ(製品)", "異常", "高精度", "製品", "中精度", "廃棄", "廃棄(ｽﾄｱ)",
                               "廃棄(ｽﾎﾟｯﾄ)", "判定待ち", "不良"])

    def test_時刻の列BEからBIも行と一緒に動く(self):
        """VBA では BE〜BI が並び替えの範囲外で別の板の行に残った(利用者の指示で修正)。"""
        ws = sheet_with([{1: 1, 28: "中精度", 57: "夜勤日付処理", 58: "a"}, {1: 2, 28: "高精度", 58: "b"}])
        ws.font_color(2, 58, ro.RED)
        ro.sort_by_judgement(ws)
        self.assertEqual([ws.get(2, 1), ws.get(3, 1)], [2.0, 1.0])
        self.assertEqual([ws.get(2, 58), ws.get(3, 58)], ["b", "a"])
        self.assertEqual([ws.get(2, 57), ws.get(3, 57)], [None, "夜勤日付処理"])
        self.assertEqual(ws.effective(3, 58).get("fc"), ro.RED)
        ws.put(1, 45, "境界")                          # AS〜AZ の境界の表(1〜6行目)は動かさない
        ro.sort_by_number_desc(ws)
        self.assertEqual(ws.get(1, 45), "境界")
        self.assertEqual([ws.get(2, 58), ws.get(3, 58)], ["b", "a"])

    def test_作業時間は並び順によらない(self):
        """VBA は B2 と C最終行だけを見ていた(並び替えで変わった)。全行の最早開始〜最遅終了にした。"""
        d = lambda h, m: dt.datetime(2026, 10, 1, h, m)  # noqa: E731
        rows = [{1: 1, 2: d(9, 0), 3: d(9, 10), 28: "中精度"}, {1: 2, 2: d(8, 0), 3: d(8, 10), 28: "高精度"},
                {1: 3, 2: d(10, 0), 3: d(10, 30), 28: "中精度"}]
        before = ro._working_minutes(sheet_with(rows), 4)
        ws = sheet_with(rows)
        ro.sort_by_judgement(ws)
        self.assertEqual(ro._working_minutes(ws, 4), before)
        self.assertAlmostEqual(before, 150, places=6)   # 8:00〜10:30


class ロットNo変換(unittest.TestCase):
    def test_高精度と中精度と廃棄(self):
        ws = sheet_with([{1: 1, 4: "H573N50", 28: "高精度"}, {1: 2, 4: "H573N50", 28: "中精度"},
                         {1: 3, 4: "H573N50", 28: "廃棄"}])
        ro.lot_number_change(ws, Asker())
        self.assertEqual([ws.get(r, 4) for r in (2, 3, 4)], ["H573N51", "H573N52", "H573N52"])

    def test_中精度だけなら52(self):
        ws = sheet_with([{1: 1, 4: "H892A50", 28: "中精度"}])
        ro.lot_number_change(ws, Asker())
        self.assertEqual(ws.get(2, 4), "H892A52")

    def test_廃棄だけなら変えない(self):
        ws = sheet_with([{1: 1, 4: "H573N50", 28: "廃棄"}])
        ro.lot_number_change(ws, Asker())
        self.assertEqual(ws.get(2, 4), "H573N50")

    def test_8桁目が数字ならお知らせして7桁に(self):
        ws = sheet_with([{1: 1, 4: "H573N501", 28: "高精度"}])
        ask = Asker()
        ro.lot_number_change(ws, ask)
        self.assertEqual(ws.get(2, 4), "H573N50")
        self.assertEqual(ask.notices, ["8桁目に数字があります"])

    def test_数字だけのテスト材は変えない(self):
        ws = sheet_with([{1: 1, 4: 2561201, 28: "高精度"}])
        ro.lot_number_change(ws, Asker())
        self.assertEqual(ws.get(2, 4), 2561201.0)


class 確認と入力(unittest.TestCase):
    def test_歪値修正は確認してから正値を入れる(self):
        ws = sheet_with([{1: 1, 22: 5.2, 23: 0.2, 28: "中精度", 39: "N"}])
        with self.assertRaises(NeedAnswer) as q:
            ro.warp_fix(ws, 2, Asker())
        self.assertIn("1枚目の巾歪値が5.2あります", q.exception.text)
        ro.warp_fix(ws, 2, Asker([True, "0.25"]))
        self.assertEqual((ws.get(2, 22), ws.get(2, 39)), (0.25, "M"))

    def test_歪値修正で空のままなら変えない(self):
        ws = sheet_with([{1: 1, 22: 6, 28: "高精度", 39: "N"}])
        ro.warp_fix(ws, 2, Asker([True, ""]))
        self.assertEqual((ws.get(2, 22), ws.get(2, 39)), (6.0, "N"))

    def test_外観異常名の入力(self):
        ws = sheet_with([{1: 1, 28: "廃棄", 30: "H"}])
        ro.appearance(ws, 2, Asker(["キズ"]))
        self.assertEqual(ws.get(2, 25), "キズ")

    def test_異常名が入っていれば聞かずに飛ばす(self):
        """VBA は `Cells(i,25) = False` で実行時エラー13 になっていた(利用者の指示で直した)。"""
        ws = sheet_with([{1: 1, 28: "廃棄", 25: "キズ"}, {1: 2, 28: "不良"}])
        ro.appearance(ws, 3, Asker(["ヘコミ"]))          # 2枚目だけ聞く
        self.assertEqual((ws.get(2, 25), ws.get(3, 25)), ("キズ", "ヘコミ"))


class 判定補正(unittest.TestCase):
    def rows(self):
        return sheet_with([
            {1: 1, 12: 9.9, 13: 10.0, 22: 0.9, 28: "廃棄", 30: "N", 31: "H", 39: "N", 40: "H"},
            {1: 2, 12: 9.97, 13: 10.0, 16: 1520, 28: "高精度", 30: "H", 31: "H", 33: "N", 39: "H", 40: "H"},
            {1: 3, 12: 9.96, 13: 10.02, 28: "高精度", 30: "M", 31: "H", 39: "H", 40: "M"},
        ])

    def test_公差外塗りつぶしは廃棄と不良だけ(self):
        ws = self.rows()
        ro.tolerance_fill(ws, ro.new_form())
        self.assertEqual(ws.get(2, 25), "厚・歪公差外")
        self.assertTrue(ws.fmt[(2, 12)]["dg"])
        self.assertEqual(ws.fmt[(2, 12)]["bg"], "FFC8C8")
        self.assertIsNone(ws.get(3, 25))          # 高精度の行は触らない

    def test_NG公差外チェックは寸法NGなら判定を廃棄に(self):
        ws = self.rows()
        self.assertTrue(ro.ng_check(ws, ro.new_form(), Asker([True])))
        self.assertEqual(ws.get(3, 28), "廃棄")
        self.assertEqual(ws.get(3, 25), "寸法公差外")
        self.assertTrue(ws.fmt[(3, 16)]["dg"])

    def test_NG公差外チェックでいいえなら何もしない(self):
        ws = self.rows()
        self.assertFalse(ro.ng_check(ws, ro.new_form(), Asker([False])))
        self.assertEqual(ws.get(3, 28), "高精度")

    def test_高精度外れで中精度へ(self):
        ws = self.rows()
        ro.mid_precision(ws, ro.new_form(), Asker([True]))
        self.assertEqual(ws.get(4, 28), "中精度")
        self.assertEqual(ws.get(4, 25), "厚・歪公差外")
        self.assertEqual(ws.fmt[(4, 12)]["bg"], "FAC800")

    def test_判定語は語ごと置き換える(self):
        """VBA は語の一部を置き換えて「ｽﾄｱ(不良)」「中精度(ｽﾎﾟｯﾄ)」を作っていた(利用者の指示で直した)。"""
        ws = sheet_with([{1: 1, 28: "ｽﾄｱ(製品)", 30: "N"}, {1: 2, 28: "製品", 31: "N"}, {1: 3, 28: "中精度", 39: "N"}])
        ro.ng_check(ws, ro.new_form(), Asker([True]))
        self.assertEqual([ws.get(r, 28) for r in (2, 3, 4)], ["ｽﾄｱ(製品)", "不良", "廃棄"])
        ws = sheet_with([{1: 1, 28: "廃棄(ｽﾎﾟｯﾄ)", 30: "M"}, {1: 2, 28: "廃棄", 40: "M"}])
        ro.mid_precision(ws, ro.new_form(), Asker([True]))
        self.assertEqual([ws.get(r, 28) for r in (2, 3)], ["廃棄(ｽﾎﾟｯﾄ)", "中精度"])

    def test_板厚だけ歪だけのNでも廃棄に(self):
        """VBA は板厚だけ・歪だけ N では判定を書き換えなかった(利用者の指示で直した)。"""
        form = ro.new_form()
        form["cb2"] = False
        ws = sheet_with([{1: 1, 28: "高精度", 30: "N"}, {1: 2, 28: "高精度", 40: "N"},
                         {1: 3, 28: "高精度", 30: "N", 39: "N"}, {1: 4, 28: "高精度", 30: "H"}])
        ro.ng_check(ws, form, Asker([True]))
        self.assertEqual([ws.get(r, 28) for r in (2, 3, 4, 5)], ["廃棄", "廃棄", "廃棄", "高精度"])

    def test_高精度が余っていても中精度の梱包枠は重ならない(self):
        """VBA は高精度を飛ばさず、中精度の枠が高精度の行に重なっていた(利用者の指示で直した)。"""
        ws = sheet_with([{1: n, 28: "高精度"} for n in (1, 2, 3)] + [{1: n, 28: "中精度"} for n in (4, 5)])
        form = ro.new_form()
        form["H"] = ["1", "2", "0", "0", "0", "0"]      # 高精度 3 枚のうち 1 枚が余り
        form["M"] = ["0", "2", "0", "0", "0", "0"]
        ask = Asker()
        ro.pack_confirm(ws, form, ask)
        self.assertIn("高精度が余っています。", ask.notices)
        self.assertEqual(ws.get(6, 29), "[No.1]")       # 中精度の梱包は 5・6 行目(高精度3行の後)
        self.assertIsNone(ws.get(3, 29))

    def test_高精度の板厚公差はシートの表(self):
        """VBA の式では 11mm が ±0.06 になっていた。板厚補正値シートの表(8〜12mm は ±0.05)に合わせた。"""
        ws = sheet_with([{1: 1, 9: 11, 12: 10.95, 13: 11.05, 22: 0.1, 23: 0.1, 28: "製品"}])
        lim = ro.high_tolerance_check(ws)
        self.assertEqual((lim["k_min"], lim["k_max"]), (10.95, 11.05))
        self.assertEqual(ws.get(2, 28), "高精度")

    def test_高精度公差チェック(self):
        ws = sheet_with([{1: 1, 9: 10, 12: 9.95, 13: 10.05, 22: 0.3, 23: 0.39, 28: "製品"},
                         {1: 2, 9: 10, 12: 9.94, 13: 10.05, 22: 0.31, 23: 0.4, 28: "製品"},
                         {1: 3, 9: 10, 22: 0.1, 23: 0.1, 28: "製品"}])
        lim = ro.high_tolerance_check(ws)
        self.assertEqual((lim["k_min"], lim["k_max"], lim["t_min"], lim["t_max"]), (9.95, 10.05, 9.9, 10.1))
        self.assertEqual([ws.get(r, 28) for r in (2, 3, 4)], ["高精度", "中精度", "廃棄"])   # 空は 0 扱い → 板厚N
        self.assertEqual(ws.get(2, 7), "H191")
        self.assertEqual(ws.get(4 + 4, 13), "～10.1")

    def test_積み上げ(self):
        ws = sheet_with([{1: 1, 28: "判定待ち"}, {1: 2, 28: "中精度"}, {1: 3, 28: "不良"}])
        ro.stack_up(ws)
        self.assertEqual([ws.get(r, 28) for r in (2, 3, 4)], ["製品", "高精度", "不良"])


class 梱包(unittest.TestCase):
    def test_スピンの決まり(self):
        f = ro.new_form()
        f["H"][0] = "3"
        ro.spin(f, "H", 2, True)                 # 1梱包目が空なので2梱包目には入らない
        self.assertEqual(f["H"], ["3", "0", "0", "0", "0", "0"])
        ro.spin(f, "H", 1, True)
        ro.spin(f, "H", 2, True)
        self.assertEqual(f["H"], ["1", "1", "1", "0", "0", "0"])
        ro.spin(f, "H", 1, False)                # 後ろが埋まっている間は1梱包目を空にできない
        self.assertEqual(f["H"], ["1", "1", "1", "0", "0", "0"])

    def test_余っていると枠を付けない(self):
        res, _ = build()
        ask = Asker()
        ro.pack_confirm(res.sheet, res.form, ask)
        self.assertEqual(ask.notices, ["中精度が余っています。"])
        self.assertIsNone(res.sheet.get(14, 29))

    def test_梱包確定の太枠と強調(self):
        res, _ = build()
        ws, f = res.sheet, res.form
        for _ in range(13):
            ro.spin(f, "M", 1, True)
        ro.pack_confirm(ws, f, Asker())
        self.assertEqual(ws.get(14, 29), "[No.1]")
        self.assertEqual(ws.fmt[(2, 1)]["bd"][1], "m")       # 上端は中太
        self.assertEqual(ws.fmt[(14, 28)]["bd"][3], "m")     # 下端は中太
        # 板厚min の最小は 6行目(11.941?)ではなく、同値なら下の行。下線が付く
        mins = [ws.get(r, 12) for r in range(2, 15)]
        row = 2 + max(i for i, v in enumerate(mins) if v == min(mins))
        self.assertTrue(ws.fmt[(row, 12)].get("u"))

    def test_枠線リセット(self):
        res, _ = build()
        ws, f = res.sheet, res.form
        for _ in range(13):
            ro.spin(f, "M", 1, True)
        ro.pack_confirm(ws, f, Asker())
        ro.border_reset(ws)
        self.assertIsNone(ws.get(14, 29))
        self.assertEqual(ws.fmt[(2, 1)]["bd"], ["t", "t", "t", "t"])


class 比較の決まり(unittest.TestCase):
    def test_文字列と数値の比較(self):
        self.assertEqual(compare_literal(None, 5), -1)
        self.assertEqual(compare_literal(6.0, 5), 1)
        self.assertEqual(compare_literal("5.5", 5), 1)
        with self.assertRaises(VbaRuntimeError):
            compare_literal("abc", 5)
        self.assertEqual(compare_literal(None, ""), 0)
        self.assertNotEqual(compare_literal(0.0, ""), 0)


if __name__ == "__main__":
    unittest.main()
