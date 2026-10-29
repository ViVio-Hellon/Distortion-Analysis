import os
import unittest

from inspection_tool import db, got_correction as got, xlsx_io

from . import VBA_XLSM

LASER = {"north": "9.969", "center": "10.022", "south": "9.965"}


class 区分と計算(unittest.TestCase):
    def test_板幅で区分(self):
        self.assertEqual(got.size_class("1235.0"), "1x2")
        self.assertEqual(got.size_class("1235.1"), "4x8")
        self.assertEqual(got.size_class("1505.0"), "4x8")
        self.assertEqual(got.size_class("1528.0"), "5x10")

    def test_新補正値と誤差(self):
        vals = dict(got.INITIAL_VALUES)
        p = got.build_panel(vals, "5x10", "1528.0", LASER)
        self.assertEqual((p.current_north, p.current_center, p.current_south), ("9.945", "9.969", "10.001"))
        got.calculate(p, ("9.966", "10.020", "9.970"))
        self.assertEqual(p.new_north, got_fmt(9.945 - (9.969 - 9.966)))
        self.assertEqual(p.err_center, "0.002")
        self.assertEqual(p.err_south, "-0.005")
        self.assertEqual(p.message, "")
        got.calculate(p, ("9.960", "10.020", "9.970"))
        self.assertEqual(p.err_north, "0.009")
        self.assertTrue(p.red[0])
        self.assertEqual(p.message, "誤差±0.005超え")

    def test_マイクロ未入力(self):
        p = got.build_panel(dict(got.INITIAL_VALUES), "5x10", "1528.0", LASER)
        got.calculate(p, ("0", "10.020", "9.970"))
        self.assertEqual(p.message, "ﾏｲｸﾛﾒｰﾀ測定値を入力してください")
        self.assertEqual(p.new_north, "")

    def test_確認ボタンも同じ閾値(self):
        """VBA は「確認」のときだけ中央の上限が 0.005001 だった(利用者の指示で 0.005 にそろえた)。"""
        for reload in (True, False):
            p = got.build_panel(dict(got.INITIAL_VALUES), "5x10", "1528.0", LASER)
            got.calculate(p, ("9.969", "10.017", "9.965"), reload=reload)
            q = got.build_panel(dict(got.INITIAL_VALUES), "5x10", "1528.0", LASER)
            got.calculate(q, ("9.969", "10.016", "9.965"), reload=reload)    # 中央の誤差 0.006
            self.assertEqual((p.message, bool(q.message)), ("", True), reload)

    def test_YESの判定(self):
        self.assertTrue(got.is_yes("YES") and got.is_yes("yes"))
        self.assertFalse(got.is_yes("Yes") or got.is_yes("") or got.is_yes(None))


def got_fmt(v):
    from inspection_tool import vba_compat as vc
    return vc.format_fixed(v, 3)


class 反映と履歴(unittest.TestCase):
    def setUp(self):
        db.prepare()
        def reset(conn):
            conn.execute("DELETE FROM got_history")
            for k, v in got.INITIAL_VALUES.items():
                conn.execute("UPDATE got_values SET value=? WHERE key=?", (v, k))
        db.write(reset)
        self.lot = got.LotContext("F52S", "R", "10.000", "1528.0", "3053.0", "[117]  2026/09/29  H573N50 ", "P001")

    def apply(self, **kw):
        with db.reading() as conn:
            sig = got.values_signature(got.current_values(conn))
        return db.write(lambda conn: got.apply(conn, signature=sig, lot=self.lot, **kw))

    def test_計算結果の反映は中央と区分の北南(self):
        vals = self.apply(mode="calc", size_cls="4x8", new_north="9.970", new_center="9.960", new_south="9.950")
        self.assertEqual((vals["n4x8"], vals["center"], vals["s4x8"]), (9.97, 9.96, 9.95))
        self.assertEqual(vals["n5x10"], got.INITIAL_VALUES["n5x10"])
        with db.reading() as conn:
            h = got.history(conn)
        self.assertEqual(len(h), 1)
        self.assertEqual((h[0]["material"], h[0]["thickness"], h[0]["width"], h[0]["plate"]), ("F52S", 10.0, 1528.0, "P001"))

    def test_個別補正(self):
        vals = self.apply(mode="south", size_cls="1x2", value="9.9")
        self.assertEqual(vals["s1x2"], 9.9)
        with self.assertRaises(got.GotError):
            self.apply(mode="north", size_cls="1x2", value="0")

    def test_他で変わっていたら断る(self):
        with self.assertRaises(got.GotConflict):
            db.write(lambda conn: got.apply(conn, mode="center", size_cls="1x2", value="9.9", signature="x", lot=self.lot))

    def test_重複整理はロットごとに最新を初出の順で(self):
        rows = [("A", 1.0), ("B", 2.0), ("A", 3.0), ("C", 4.0), ("B", 5.0)]
        def ins(conn):
            for lot, v in rows:
                conn.execute("INSERT INTO got_history(date, center, lot_text, source, created_at) VALUES('2025-01-01', ?, ?, 'app', 'x')", (v, lot))
        db.write(ins)
        with db.reading() as conn:
            h = got.history(conn)
            all_rows = got.history(conn, dedupe=False)
        self.assertEqual([(r["lot_text"], r["center"], r["no"]) for r in h], [("A", 3.0, 3), ("B", 5.0, 5), ("C", 4.0, 4)])
        self.assertEqual(len(all_rows), 5)

    @unittest.skipUnless(os.path.isfile(VBA_XLSM), "旧ブックなし")
    def test_旧ブックの取り込み(self):
        vals = xlsx_io.read_sheet(VBA_XLSM, "板厚補正値")
        hist = xlsx_io.read_sheet(VBA_XLSM, "変更履歴")
        out = db.write(lambda conn: got.import_from_workbook(conn, vals, hist))
        self.assertEqual(out["history"], 1690)
        with db.reading() as conn:
            cur = got.current_values(conn)
            h = got.history(conn)
        self.assertEqual(cur["n5x10"], 9.945)
        self.assertEqual(h[-1]["lot_text"], "[048]  2025/09/24  H892A50 ")
        # VBA の重複削除後のシートと同じ件数(旧ブックの変更履歴はすでに整理済み)
        self.assertEqual(len(h), 1690)


if __name__ == "__main__":
    unittest.main()
