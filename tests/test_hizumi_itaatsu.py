import os
import unittest

from inspection_tool import hizumi, itaatsu, jyouban, nas_data

from . import NAS

P001 = os.path.join(NAS, "117", "P001")
STD = os.path.join(NAS, "200", "P001")


def load(path):
    return jyouban.parse(nas_data.read_text(os.path.join(path, "JYOUBAN.csv")))


class 歪解析(unittest.TestCase):
    def test_サンプル板の統計(self):
        r = hizumi.analyze(load(P001), True)
        d = r.to_dict()["stats"]
        self.assertEqual(d, {"average": "10080", "maximum": "10245", "minimum": "9981", "difference": "264",
                             "haba": "213", "take": "200"})
        self.assertEqual(r.anomaly_count, 0)

    def test_幅反り丈反りは検査機の値と一致(self):
        for path in (P001, STD):
            j = load(path)
            r = hizumi.analyze(j, False)
            self.assertEqual(r.haba_max, float(j.section_rows("HABASORI")[0][0]))
            self.assertEqual(r.take_max, float(j.section_rows("TAKESORI")[0][0]))

    def test_配置は左上がXマイナスYプラス(self):
        r = hizumi.analyze(load(P001), True)
        self.assertEqual(r.x_axis[0], -759.0)
        self.assertEqual(r.x_axis[20], 759.0)
        self.assertEqual(r.y_axis[0], 1521.2)
        self.assertEqual(r.y_axis[40], -1522.0)
        # ファイル1点目(X=759, Y=-1522)は右下
        self.assertEqual(r.grid[40][20], 9981.0)

    def test_旧方式の9値(self):
        r = hizumi.analyze(load(P001), True)
        self.assertEqual([k for k, _ in r.oblique], list(hizumi.POSITION_ORDER))
        self.assertEqual(r.oblique[0][1], 84.012)

    def test_異常値は前の点で置き換え前も0なら後の点(self):
        j = load(P001)
        st = j.find("HIZUMI") + 2
        lines = list(j.lines)
        def setz(idx, z):
            items = lines[st - 1 + idx].split(",")
            items[3] = str(z)
            lines[st - 1 + idx] = ",".join(items)
        setz(0, 200000)   # 1点目: 前(BaseDATA(0))は0 → 後ろの点
        setz(5, 1000)     # 6点目: 前の点
        setz(6, 0)        # 7点目: 前の点(置き換え済みの6点目)
        j2 = jyouban.Jyouban(lines, j.sections)
        r = hizumi.analyze(j2, True)
        self.assertEqual(r.anomaly_count, 3)
        second = float(lines[st].split(",")[3])
        fifth = float(lines[st - 1 + 4].split(",")[3])
        self.assertEqual(r.grid[40][20], second)
        self.assertEqual(r.grid[40][15], fifth)
        self.assertEqual(r.grid[40][14], fifth)
        self.assertTrue(r.anomaly[40][20] and r.anomaly[40][15] and r.anomaly[40][14])
        # 未処理なら置き換えない
        raw = hizumi.analyze(j2, False)
        self.assertEqual(raw.grid[40][20], 200000.0)
        # 異常値の点数は、除去しなくても数える(画面は異常値があるときだけ「異常値除去/未処理」を出す)
        self.assertEqual((r.anomaly_found, raw.anomaly_found, raw.anomaly_count), (3, 3, 0))
        self.assertEqual(hizumi.analyze(load(P001), False).anomaly_found, 0)

    def test_歪算出位置はB47の説明と同じ座標(self):
        text = hizumi.EXPLANATION
        for name, cells in hizumi.POSITIONS.items():
            line = next(ln for ln in text.split("\n") if ln.startswith(f"2D対象座標{name}="))
            pairs = [tuple(int(x) for x in p.split(",")) for p in line.split("=")[1].split()]
            self.assertEqual(pairs, cells, name)


class 板厚(unittest.TestCase):
    def test_サンプル板(self):
        d = itaatsu.analyze(os.path.join(P001, "ITAATSU.csv")).to_dict()
        self.assertEqual(d["average"], "9.977")
        self.assertEqual(d["maximum"], "10.022")
        self.assertEqual(d["max_diff"], "0.045")
        self.assertEqual(d["minimum"], "9.945")
        self.assertEqual(d["min_diff"], "-0.032")
        self.assertEqual(d["grid"][0], ["9.977", "9.967", "9.969"])
        self.assertEqual(d["laser"], {"north": "9.969", "center": "10.022", "south": "9.965"})

    def test_板厚合わせ(self):
        res = itaatsu.analyze(os.path.join(P001, "ITAATSU.csv"))
        rows = itaatsu.thickness_match(res, {"C13": 9.98, "F13": 9.97, "I13": 9.97})
        top = rows[0]
        self.assertAlmostEqual(top["points"][0]["correction"], 9.98 - res.grid_mm[0][0], places=6)
        self.assertAlmostEqual(top["average"], sum(p["correction"] for p in top["points"]) / 3, places=9)
        # 空欄は 0 として引く(シートの式と同じ)
        self.assertAlmostEqual(rows[1]["points"][0]["correction"], -res.grid_mm[1][0], places=6)


if __name__ == "__main__":
    unittest.main()
