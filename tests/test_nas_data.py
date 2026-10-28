import os
import shutil
import tempfile
import unittest

from inspection_tool import nas_data

from . import NAS


class ロット一覧(unittest.TestCase):
    def test_通常材はP001があるものだけ日付の新しい順(self):
        lots = nas_data.list_lots(NAS, False)
        self.assertEqual([e.folder for e in lots], ["117"])
        e = lots[0]
        self.assertEqual(e.label, "[117]  2026/09/29  H573N50 ")
        self.assertEqual(e.lot8, "H573N50 ")

    def test_テスト材は数字のロット(self):
        lots = nas_data.list_lots(NAS, True)
        self.assertEqual([e.folder for e in lots], ["200"])
        self.assertEqual(lots[0].label, "[200]  2025/06/12  2561201")

    def test_並びは日付降順で同じ日付は元の順(self):
        tmp = tempfile.mkdtemp()
        with open(os.path.join(tmp, "DIRINFO2.csv"), "w", encoding="cp932") as f:
            f.write("001,HAAAA50 X,2025/06/01\r\n002,HBBBB50 X,2025/06/03\r\n003,HCCCC50 X,2025/06/03\r\n004,HDDDD50 X,\r\n")
        for d in ("001", "002", "003", "004"):
            os.makedirs(os.path.join(tmp, d, "P001"))
        lots = nas_data.list_lots(tmp, False)
        self.assertEqual([e.folder for e in lots], ["002", "003", "001"])   # 日付空はのぞく
        shutil.rmtree(tmp)

    def test_一覧が入れ替わったら選び直し(self):
        with self.assertRaises(nas_data.LotChanged):
            nas_data.resolve_lot(NAS, "117", "H999Z50 X", False)


class ロットと板(unittest.TestCase):
    def setUp(self):
        self.e = nas_data.list_lots(NAS, False)[0]

    def test_ロットの表示(self):
        st = nas_data.lot_state(NAS, self.e)
        self.assertTrue(st.has_itainfo and st.has_lotinfo)
        self.assertEqual(st.plates, ["P001"])
        self.assertEqual(st.plate_count_label, "13")
        li = st.lotinfo
        self.assertEqual((li.material, li.temper, li.thickness_text, li.width_text, li.length_text),
                         ("F52S", "R", "10.000", "1528.0", "3053.0"))
        self.assertEqual((li.use_code, li.vc_upper, li.vc_lower), ("H162", "208PRFI", "208PRFI"))
        # Workbooks.Open 経由(1始まり、Excel の変換込み)
        self.assertEqual(li.cell(1), "H573N50 N68544B 00000000")
        self.assertEqual(li.cell(3), 0.0)
        self.assertEqual(li.cell(11), 10.0)

    def test_板の作業時刻(self):
        st = nas_data.plate_state(NAS, self.e, "P001")
        self.assertTrue(st.has_jyouban and st.has_itaatsu)
        self.assertFalse(st.has_freesori)
        self.assertEqual(st.work_period, "2026/09/29 14:03:51　～　2026/09/30 9:18:28")
        self.assertEqual(st.work_seconds, "69277秒 (1154.6分)  (ロット作業時間 2.9日/ﾛｯﾄ) ")

    def test_板名(self):
        self.assertEqual(nas_data.plate_name_for(1.0), "P001")
        self.assertEqual(nas_data.plate_name_for(12.0), "P012")

    def test_行数はCRかCRLFで数える(self):
        tmp = tempfile.mkdtemp()
        p = os.path.join(tmp, "a.csv")
        with open(p, "wb") as f:
            f.write(b"a\nb\nc\n")
        self.assertEqual(nas_data.vba_line_count(p), 1)
        with open(p, "wb") as f:
            f.write(b"a\r\nb\r\nc\r\n")
        self.assertEqual(nas_data.vba_line_count(p), 3)
        shutil.rmtree(tmp)


if __name__ == "__main__":
    unittest.main()
