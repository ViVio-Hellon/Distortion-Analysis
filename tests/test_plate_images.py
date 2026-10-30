"""画像検査の一覧(P00n 直下の F_/B_ 画像を A〜C × 1〜10 に並べる)。"""
import os
import shutil
import struct
import tempfile
import unittest
import zlib

from inspection_tool import plate_images as pi

from . import NAS
from .test_web import LOT, TOKEN, WebBase


def png_bytes(w, h):
    """w×h の小さな PNG(標準ライブラリだけで作る)。"""
    def chunk(t, data):
        return struct.pack(">I", len(data)) + t + data + struct.pack(">I", zlib.crc32(t + data) & 0xFFFFFFFF)
    raw = b"".join(b"\x00" + b"\x80\x40\x40" * w for _ in range(h))
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))


def jpeg_bytes(w, h):
    """見出し(SOI・APP0・SOF0)だけの JPEG(大きさを読む確認用)。"""
    app0 = b"\xff\xe0" + struct.pack(">H", 16) + b"JFIF\x00\x01\x01\x00\x00\x01\x00\x01\x00\x00"
    sof = b"\xff\xc0" + struct.pack(">HBHHB", 11, 8, h, w, 1) + b"\x01\x11\x00"
    return b"\xff\xd8" + app0 + sof + b"\xff\xd9"


def bmp_bytes(w, h):
    return b"BM" + b"\x00" * 16 + struct.pack("<ii", w, -h) + b"\x00" * 30


class 並べ方(unittest.TestCase):
    def setUp(self):
        self.d = tempfile.mkdtemp()

    def put(self, name, data):
        with open(os.path.join(self.d, name), "wb") as f:
            f.write(data)

    def test_板の向きどおりで無い枠は空(self):
        self.put("B_A_01.png", png_bytes(10, 20))
        self.put("B_C_10.png", png_bytes(10, 20))
        self.put("F_A_03.png", png_bytes(10, 20))
        self.put("F_HYOUMEN2.csv", b"5469,2980\r\n")          # 画像以外は見ない
        self.put("B_D_01.png", png_bytes(10, 20))            # 行は A・B・C だけ
        self.put("B_A_11.png", png_bytes(10, 20))            # 列は 01〜10 だけ
        lay = pi.layout(self.d)
        f, b = lay["sides"]
        self.assertEqual((f["side"], f["name"], f["rows"]), ("F", "表面", ["C", "B", "A"]))
        self.assertEqual((b["side"], b["name"], b["rows"]), ("B", "裏面", ["A", "B", "C"]))
        self.assertEqual(f["cols"], list(range(1, 11)))
        self.assertEqual([(c["row"], c["col"], c["name"]) for c in b["cells"]], [("A", 1, "B_A_01.png"), ("C", 10, "B_C_10.png")])
        self.assertEqual([(c["row"], c["col"]) for c in f["cells"]], [("A", 3)])
        self.assertEqual((b["size"], lay["total"]), ([10, 20], 3))

    def test_フォルダが無くても空(self):
        lay = pi.layout(os.path.join(self.d, "なし"))
        self.assertEqual(lay["total"], 0)
        self.assertIsNone(lay["sides"][0]["size"])

    def test_形式と大きさ(self):
        self.put("B_A_01.jpg", jpeg_bytes(1074, 2098))
        self.put("B_A_02.bmp", bmp_bytes(30, 60))
        self.put("B_A_03.JPG", jpeg_bytes(5, 6))
        self.put("B_A_01.png", png_bytes(7, 8))             # 同じ枠に png と jpg があれば png
        cells = {(c["row"], c["col"]): c for c in pi.layout(self.d)["sides"][1]["cells"]}
        self.assertEqual(cells[("A", 1)]["name"], "B_A_01.png")
        self.assertEqual(cells[("A", 2)]["size"], [30, 60])
        self.assertEqual(cells[("A", 3)]["size"], [5, 6])
        self.assertEqual(pi.image_size(os.path.join(self.d, "B_A_01.jpg")), (1074, 2098))

    def test_実寸で並べる(self):
        """画素は正方形ではない(横 0.30mm・縦 0.26mm)。Image.dat と HYOUMEN2.csv から mm で置く。"""
        for r, y in (("A", 803.1), ("B", 274.8), ("C", -251.4)):
            for c in range(1, 11):
                self.put(f"B_{r}_{c:02d}.png", png_bytes(1074, 2098)) if (r, c) in (("A", 1), ("C", 10)) else None
        self.put("B_Image.dat", "[Work]\r\nLotNo=H573N50\r\n[Image]\r\nResolutionX=0.30\r\nResolutionY=0.26\r\n".encode("cp932"))
        lines = ["5549,3089"] + [f"{-1675.7 + 323.3 * (c - 1):.1f},{y},B_{r}_{c:02d}.png"
                                 for r, y in (("A", 803.1), ("B", 274.8), ("C", -251.4)) for c in range(1, 11)]
        # 行ごとに X がずれていても(利用者の板では約 110mm)、列は揃えて置く
        lines = [ln if not ln.endswith(".png") or "_A_" not in ln else
                 f"{float(ln.split(',')[0]) - 110:.1f},{ln.split(',', 1)[1]}" for ln in lines]
        self.put("B_HYOUMEN2.csv", "\r\n".join(lines).encode())
        b = pi.layout(self.d)["sides"][1]
        self.assertEqual((b["unit"], b["res"]), ("mm", [0.3, 0.26]))
        a1 = next(c for c in b["cells"] if (c["row"], c["col"]) == ("A", 1))
        c10 = next(c for c in b["cells"] if (c["row"], c["col"]) == ("C", 10))
        self.assertEqual(a1["rect"], [0.0, 0.0, 322.2, 545.48])               # 1074×0.30, 2098×0.26
        self.assertAlmostEqual(c10["rect"][1], 803.1 + 251.4, places=1)         # Y は上向き
        self.assertAlmostEqual(c10["rect"][0], 9 * 322.2, places=1)             # 列は幅どおり(隙間なし)
        self.assertAlmostEqual(b["width"] / b["height"], 2.0, delta=0.05)       # 板(3053×1528)と同じ縦横比

    def test_解像度が無ければ画素の格子(self):
        self.put("B_A_01.png", png_bytes(10, 20))
        b = pi.layout(self.d)["sides"][1]
        self.assertEqual((b["unit"], b["width"], b["height"]), ("px", 100, 60))

    def test_出してよい名前(self):
        self.assertTrue(pi.safe_name("F_C_10.png"))
        for bad in ("../B_A_01.png", "B_A_01.png/..", "JYOUBAN.csv", "B_A_1.png", "", "x\\B_A_01.png"):
            self.assertFalse(pi.safe_name(bad), bad)


class 画面とAPI(WebBase):
    @classmethod
    def setUpClass(cls):
        super().setUpClass()
        cls.pdir = os.path.join(NAS, "117", "P001")
        cls.made = []
        for name, data in (("B_A_01.png", png_bytes(4, 8)), ("B_B_05.png", png_bytes(4, 8)),
                           ("F_C_10.png", png_bytes(4, 8))):
            p = os.path.join(cls.pdir, name)
            with open(p, "wb") as f:
                f.write(data)
            cls.made.append(p)

    @classmethod
    def tearDownClass(cls):
        for p in cls.made:
            os.remove(p)
        super().tearDownClass()

    def test_一覧と画像(self):
        j = self.get("/api/plate/images", **LOT).get_json()
        self.assertEqual(j["total"], 3)
        back = j["sides"][1]
        self.assertEqual([(c["row"], c["col"]) for c in back["cells"]], [("A", 1), ("B", 5)])
        r = self.get("/api/plate/image", name="B_B_05.png", **LOT)
        self.assertEqual((r.status_code, r.mimetype), (200, "image/png"))
        self.assertTrue(r.data.startswith(b"\x89PNG"))
        self.assertIn("max-age", r.headers["Cache-Control"])
        r.close()
        # トークンは画像でも必要
        r = self.c.get("/api/plate/image", query_string=dict(name="B_B_05.png", **LOT), headers={"Host": "127.0.0.1"})
        self.assertEqual(r.status_code, 401)
        r.close()

    def test_決まった名前以外と無い画像は断る(self):
        self.assertEqual(self.get("/api/plate/image", name="JYOUBAN.csv", **LOT).status_code, 400)
        self.assertEqual(self.get("/api/plate/image", name="../ITAINFO.csv", **LOT).status_code, 400)
        self.assertEqual(self.get("/api/plate/image", name="F_A_01.png", **LOT).status_code, 404)

    def test_画像の無い板でもエラーにしない(self):
        j = self.get("/api/plate/images", **dict(LOT, plate="P002")).get_json()
        self.assertEqual(j["total"], 0)
        self.assertIn("表面写真", self._text("/analysis"))


if __name__ == "__main__":
    unittest.main()
