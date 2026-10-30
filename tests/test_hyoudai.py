"""表題・積合せ票: 旧ブックの「表題」「積合せ票」「公差外(作業域)」と同じになるか。

旧ブックはロット H892A50(全13枚が中精度、疑似引当あり、中精度3梱包目まで)で
貼付け出力(UserForm3.CommandButton11)をした状態で保存されている。入力も同じブックの
帳票・引当一覧・オーダー一覧シートを使う。
"""
import datetime as dt
import json
import os
import tempfile
import unittest

from inspection_tool import hyoudai as hd
from inspection_tool import xlsx_io
from inspection_tool.sheet_model import Sheet, VbaRuntimeError

from . import FIXTURES, VBA_XLSM

GOLDEN = os.path.join(FIXTURES, "hyoudai", "golden.json")


def _sheet_from(cells, name):
    ws = Sheet(name)
    for (r, c), v in cells.items():
        ws.put(r, c, v)
    return ws


def _list_from(cells, name):
    rmax = max(r for r, _c in cells)
    cmax = max(c for _r, c in cells)
    headers = [cells.get((1, c)) for c in range(1, cmax + 1)]
    rows = [[cells.get((r, c)) for c in range(1, cmax + 1)] for r in range(2, rmax + 1)]
    return hd.ListSheet(name, headers, rows)


_CACHE = {}


def book():
    if not _CACHE:
        _CACHE["cho"] = _sheet_from(xlsx_io.read_sheet(VBA_XLSM, "帳票"), "帳票")
        _CACHE["hiki"] = _list_from(xlsx_io.read_sheet(VBA_XLSM, "引当一覧"), "引当一覧")
        _CACHE["order"] = _list_from(xlsx_io.read_sheet(VBA_XLSM, "オーダー一覧"), "オーダー一覧")
    return _CACHE["cho"], _CACHE["hiki"], _CACHE["order"]


def form(m=("0", "5", "4", "4", "0", "0"), giji=True):
    return {"M": list(m), "giji": giji}


def paste_output(f):
    """UserForm3.CommandButton11 貼付け出力"""
    cho, hiki, order = book()
    kg = Sheet("公差外")
    title = hd.sheet_copy()
    hd.lot_search(cho, hiki, kg)
    hd.order_vc(hiki, order, kg)
    hd.write_title(kg, title, cho, f)
    slip = hd.stack_slip(kg, cho)
    return kg, title, slip


class 旧ブックと同じ(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        with open(GOLDEN, encoding="utf-8") as fp:
            cls.golden = json.load(fp)
        cls.kg, cls.title, cls.slip = paste_output(form())

    def compare(self, ws, name):
        diffs = []
        for key, g in self.golden[name].items():
            r, c = map(int, key.split(","))
            st = ws.effective(r, c)
            got = {"v": ws.get(r, c), "fn": st.get("fn"), "sz": float(st.get("sz")), "al": st.get("al", ""),
                   "va": st.get("va", ""), "w": bool(st.get("w")), "bd": list(st.get("bd") or ["", "", "", ""])}
            for k in g:
                if g[k] != got[k]:
                    diffs.append((key, k, g[k], got[k]))
        self.assertEqual(diffs, [])

    def test_公差外の作業域(self):
        got = {f"{r},{c}": v for (r, c), v in self.kg.values.items() if r <= 3 and 100 <= c <= 129}
        self.assertEqual(got, self.golden["公差外"])

    def test_表題(self):
        self.compare(self.title, "表題")
        self.assertEqual(self.title.shapes, [])           # 疑似引当なので K 印なし
        self.assertEqual(self.title.page["print_area"], [1, 1, 6, 2])

    def test_積合せ票(self):
        self.compare(self.slip, "積合せ票")
        self.assertEqual(self.slip.merges[0], [2, 3, 2, 6])
        self.assertEqual(self.slip.page["print_area"], [1, 1, 21, 17])
        self.assertEqual(self.slip.page["margins_in"][2], 0.45)

    def test_積合せ票の印刷はA4いっぱい(self):
        """空の行(11〜21行目)は紙面に入れず、縁 6mm まで拡大する(利用者の指示)。"""
        import re
        from inspection_tool import hyoudai_view as hv
        out, setup = hv.pages(self.slip)
        self.assertEqual(setup["margins_mm"], [6.0] * 4)
        k = float(re.search(r"scale\(([\d.]+)\)", out[0]).group(1))
        w = float(re.search(r"width:([\d.]+)pt", out[0]).group(1))
        self.assertAlmostEqual(w * k / hv.PT_PER_MM, 297 - 12, delta=0.5)   # 横は用紙いっぱい
        self.assertGreater(k, 0.95)                                        # 前は 0.81 倍


class 表題の分かれ道(unittest.TestCase):
    def kg(self, **cells):
        kg = Sheet("公差外")
        for ref, v in cells.items():
            r, c = xlsx_io.split_ref(ref)
            kg.put(r, c, v)
        return kg

    def cho(self, atu=12.0):
        ws = Sheet("帳票")
        ws.put(2, 9, atu)
        return ws

    def title(self, kg, f, atu=12.0):
        ws = hd.sheet_copy()
        hd.write_title(kg, ws, self.cho(atu), f)
        return ws

    def test_VCなしでK印_疑似引当でなければ(self):
        kg = self.kg(CX1="H1A51", CX2="H1A52", DB1="12.0×1×1", DB2="12.0×1×1")
        ws = self.title(kg, form(giji=False))
        self.assertEqual([(s["text"], s["left"], s["top"]) for s in ws.shapes],
                         [("K", 110.0, 11.25), ("K", 532.5, 52.5)])

    def test_中精度の引当がなければ引当前で図形を全部消す(self):
        kg = self.kg(CX1="H1A51", DB1="12.0×1×1")
        ws = self.title(kg, form(giji=False))
        self.assertEqual(ws.get(1, 2), "引当前  AIM済")
        self.assertEqual(ws.get(6, 2), "H1A512")       # Mid(A6,1,6) & "2"
        self.assertEqual(ws.get(4, 2), "12.0×1×1")
        self.assertEqual(ws.shapes, [])                 # 高精度側の K 印も消える(VBA と同じ)
        self.assertEqual(ws.effective(1, 2)["sz"], 38.0)

    def test_AB面が違うVCと調整_輸出2方向(self):
        kg = self.kg(CX1="H1A51", DI1="208PRFI", DJ1="208PRWH", DC1="923", DD1="924", DU1="ﾀｲﾜﾝ",
                     DL1="ﾆﾂﾃﾂﾌﾞﾂｻﾝ(ｶ)ｷﾉｳﾏﾃﾘｱﾙﾌﾞ", CX2="H1A52", DI2="X")
        ws = self.title(kg, form(giji=False))
        self.assertEqual(ws.get(2, 1), "A面208PRFI\nB面208PRWH")
        self.assertEqual(ws.effective(2, 1)["sz"], 43.0)
        self.assertEqual(ws.get(5, 1), "調整 923 924\n[EX2方向]")
        self.assertEqual(ws.get(2, 2), "A面X")

    def test_中精度は台数と強化パレット(self):
        kg = self.kg(CX1="H1A51", CX2="H1A52", DI2="V", DJ2="V", DC2="351")
        ws = self.title(kg, form(m=("0", "3", "2", "0", "0", "0"), giji=False), atu=10.0)
        self.assertEqual(ws.get(5, 2), "強化ﾊﾟﾚｯﾄ 調整 351\n2台")
        self.assertEqual(ws.get(3, 2), "WVC")

    def test_輸出は積合せ票と同じ4社の部分一致(self):
        """VBA の表題は7社を完全一致で見ていた(利用者の指示で積合せ票にそろえた)。"""
        for deliver, customer, ex in [("ﾀｲﾜﾝ ﾅﾝﾄｶ", "", True), ("NST MALAYSIA", "", False),
                                       ("ﾆﾎﾝ", "KOREA ﾎﾞｳｴｷ", True), ("ﾏﾚ-ｼｱ", "", False)]:
            kg = self.kg(CX1="H1A51", DC1="923", DU1=deliver, DL1=customer, CX2="H1A52", DI2="X")
            ws = self.title(kg, form(giji=False))
            self.assertEqual(ws.get(5, 1).endswith("[EX]"), ex, deliver)

    def test_輸出なら強化パレットを付けない(self):
        kg = self.kg(CX1="H1A51", CX2="H1A52", DI2="V", DU2="KOREA")
        ws = self.title(kg, form(m=("0", "3", "0", "0", "0", "0"), giji=False), atu=10.0)
        self.assertEqual(ws.get(5, 2), "1台[EX]")


class サイズ(unittest.TestCase):
    def test_寸法が無ければ空(self):
        """VBA は「××」になるが、利用者の指示で空にした。"""
        self.assertEqual(hd.size_text(None, None, None), "")
        self.assertEqual(hd.size_text(10.0, "1528", 3053.0), "10.0×1528×3053")


    def _lot_search(self, t, w, l):
        cho = Sheet("帳票")
        cho.put(2, 4, "H892A50")
        cho.put(2, 28, "高精度")
        cho.put(2, 9, 10.0)          # 製造板厚・板幅・板丈(LOTINFO.csv の 11〜13 番目)
        cho.put(2, 10, 1528.0)
        cho.put(2, 11, 3053.0)
        row = [None] * 136
        row[1], row[2] = "80407141", "H892A50"
        row[74], row[75], row[76] = t, w, l
        hiki = hd.ListSheet("引当一覧", [f"h{i}" for i in range(1, 137)], [row])
        kg = Sheet("公差外")
        hd.lot_search(cho, hiki, kg)
        return kg.get(1, 106)

    def test_仕掛台帳にロットが無ければ帳票の製造寸法で補う(self):
        self.assertEqual(self._lot_search(None, None, None), "10.0×1528×3053")

    def test_引当一覧に寸法があればそちら(self):
        self.assertEqual(self._lot_search(12.0, 1250.0, 2500.0), "12.0×1250×2500")


class 積合せ票の分かれ道(unittest.TestCase):
    def slip(self, **cells):
        kg = Sheet("公差外")
        for ref, v in cells.items():
            r, c = xlsx_io.split_ref(ref)
            kg.put(r, c, v)
        cho = Sheet("帳票")
        cho.put(2, 1, 1.0)
        cho.put(5, 5, 7.0)     # EndRow(=2) + 3 行目の E 列
        return hd.stack_slip(kg, cho)

    def test_調整ありで国内なら輸出を見ない(self):
        ws = self.slip(DC1="923", DC3="0001", DU1="ﾆﾎﾝ", DL1="ﾆﾂﾃﾂｽﾐｷﾝﾌﾞﾂｻﾝ(ｶ)ｷﾉｳﾏﾃﾘｱﾙﾌﾞ")
        self.assertEqual((ws.get(6, 5), ws.get(6, 3), ws.get(6, 8), ws.get(3, 14)), ("923", "0001", None, 7.0))

    def test_調整なしはオーダーのある行を載せて輸出を見る(self):
        ws = self.slip(DC3="0001", DD3="0002", DV1="KOREA", DM1="ﾆﾂﾃﾂｽﾐｷﾝﾌﾞﾂｻﾝ(ｶ)ｷﾉｳﾏﾃﾘｱﾙﾌﾞ")
        self.assertEqual(ws.get(6, 8), None)
        self.assertEqual(ws.get(7, 8), "EX2方向")
        self.assertEqual(ws.get(7, 2), "KOREA\nﾆﾂﾃﾂｽﾐｷﾝﾌﾞﾂｻﾝ(ｶ)ｷﾉｳﾏﾃﾘｱﾙﾌﾞ")
        self.assertEqual(ws.effective(7, 8)["sz"], 18.0)

    def test_調整ありで調整NOが空の引当は載らない(self):
        ws = self.slip(DC1="923", DC3="0001", DD3="0002")
        self.assertEqual((ws.get(6, 3), ws.get(7, 3)), ("0001", None))


class 表題1枚で出力(unittest.TestCase):
    def test_選んだロットと積合せ票(self):
        kg = Sheet("公差外")
        kg.put(1, 106, "10.0×1528×3053")
        slip = hd.template("積合せ票原紙", with_page=True)
        items = [["H573N50", "2026/09/27 6:03:56", "10.0mm"], ["H573N60", "2026/09/26 6:00:00", "10.0mm"],
                 ["H11", "x", "10.0mm"]]
        ws = hd.title_one(kg, slip, items, [0, 1])
        self.assertEqual(ws.get(2, 1), "_WVC")          # VC が両方空でも「同じ」扱い
        self.assertEqual([ws.get(5, 1), ws.get(6, 1), ws.get(7, 1)], ["H573N51", "H573N61", None])
        self.assertEqual(slip.get(3, 3), "2Lot")
        self.assertEqual(slip.shapes[-1]["text"], "H573N51\r\nH573N60")
        self.assertEqual(ws.page["print_area"], [1, 1, 10, 2])

    def test_何も選ばなければ0Lot(self):
        slip = hd.template("積合せ票原紙", with_page=True)
        hd.title_one(Sheet("公差外"), slip, [["A", "", ""]], [])
        self.assertEqual(slip.get(3, 3), "0Lot")


class 直近Lot抜き取り(unittest.TestCase):
    def make_nas(self, n_rows=30, thick="10"):
        d = tempfile.mkdtemp()
        lines = []
        for i in range(n_rows):
            folder = f"{i:03d}"
            lot = f"H{i:03d}A50 A55724E 00000000" if i % 5 else f"{2561300 + i}"
            lines.append(f"{folder},{lot},2026/09/{(i % 28) + 1:02d}")
            os.makedirs(os.path.join(d, folder, "P001"))
            with open(os.path.join(d, folder, "LOTINFO.csv"), "w", encoding="cp932") as f:
                f.write(f"{lot},H{i:03d}A50,a,b,c,d,e,f,F52S,R,{thick if i % 2 else '12'},1528,3053\n")
            with open(os.path.join(d, folder, "ITAINFO.csv"), "w", encoding="utf-8") as f:
                f.write("1\n")
            ts = dt.datetime(2026, 9, (i % 28) + 1, 8, 0, 0).timestamp()
            os.utime(os.path.join(d, folder, "ITAINFO.csv"), (ts, ts))
        with open(os.path.join(d, "DIRINFO2.csv"), "w", encoding="ascii") as f:
            f.write("\n".join(lines) + "\n")
        return d

    def test_同じ板厚の直近ロットを新しい順に(self):
        d = self.make_nas()
        cho = Sheet("帳票")
        cho.put(2, 9, 10.0)
        got = hd.recent_lots(d, cho)
        lots = [r[0] for r in got]
        self.assertTrue(all(int(x[1:4]) % 2 == 1 and int(x[1:4]) % 5 for x in lots))
        self.assertEqual(got[0], ["H027A50", "2026/09/28 8:00:00", "10.0mm"])
        dates = [r[1] for r in got]
        self.assertEqual(dates, sorted(dates, reverse=True))

    def test_26行未満は添字エラー(self):
        d = self.make_nas(n_rows=10)
        cho = Sheet("帳票")
        cho.put(2, 9, 10.0)
        with self.assertRaises(VbaRuntimeError):
            hd.recent_lots(d, cho)

    def test_ひとつも無ければNone(self):
        d = self.make_nas(thick="99")
        cho = Sheet("帳票")
        cho.put(2, 9, 10.0)
        self.assertIsNone(hd.recent_lots(d, cho))


if __name__ == "__main__":
    unittest.main()
