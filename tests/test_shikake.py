"""仕掛データ: 旧ブックの引当一覧・オーダー一覧と同じになるか(テキストを組み立て直して読む)。"""
import datetime as dt
import os
import sqlite3
import tempfile
import unittest

from inspection_tool import shikake as sk
from inspection_tool import xlsx_io
from inspection_tool.sheet_model import VbaRuntimeError

from . import VBA_XLSM

TODAY = dt.date(2025, 9, 19)
HIKKB_CODE = {"S指定": "F", "W指定": "W", "調整": "T", "全量": "A", "": " "}


def _text(v):
    if v is None:
        return ""
    if isinstance(v, float):
        return repr(v)[:-2] if v == int(v) else repr(v)
    return str(v)


def _yymmdd(v):
    """セルの日付の値 → テキストの YYMMDD(セルに入れると "yy/mm/dd" になり、月/日/年 で日付化される)。"""
    if v is None or v == "":
        return "0"
    if isinstance(v, dt.datetime):       # "mm/dd/yy" と読まれた → 元は yy=月 mm=日 dd=年
        return f"{v.month:02d}{v.day:02d}{v.year % 100:02d}"
    return v.replace("/", "")


def correct_date(v):
    """旧ブックの日付の列の値 → 年/月/日 で読んだ正しい値。(値, 直ったか)"""
    if v is None or v == "":
        return v, 0
    raw = _yymmdd(v)
    if len(raw) == 6 and raw.isdigit():
        try:
            yy = int(raw[:2])
            d = dt.datetime(2000 + yy if yy < 30 else 1900 + yy, int(raw[2:4]), int(raw[4:]))
        except ValueError:
            return v, 0
        return d, int(isinstance(v, dt.datetime))
    return v, 0


class Line:
    def __init__(self, n):
        self.buf = [" "] * n

    def put(self, start, length, text):
        text = str(text)[:length].ljust(length)
        self.buf[start - 1:start - 1 + length] = list(text)

    def __str__(self):
        return "".join(self.buf)


def hiki_line(s, r):
    ln = Line(6400)
    g = lambda c: s.get((r, c))  # noqa: E731
    for col, start, length, _trim in sk.HIKI_FIELDS:
        if col in (79, 81, 82, 83, 84):
            continue
        ln.put(start, length, _text(g(col)))
    ln.put(3692, 1, HIKKB_CODE[g(19) or ""])
    ln.put(3696, 8, _text(g(20)))
    ln.put(380, 6, _yymmdd(g(15)))
    for col, pos in sk.MANAGEMENT_DATES:
        ln.put(pos, 6, _yymmdd(g(col)))
    names = (g(79) or "").split()
    n = int(g(80))
    names = [""] * (n - len(names)) + names
    stbn, cw, aw = g(81) or "", g(82) or 0.0, g(83) or 0.0
    target = 0
    if stbn.strip():
        target = max(i for i, nm in enumerate(names, start=1) if nm == stbn.strip())
    for t in range(1, n + 1):
        base = 79 * (t - 1)
        ln.put(1153 + base, 4, names[t - 1])
        ln.put(1185 + base, 8, _text(cw))
        if t == target:
            ln.put(1201 + base, 8, _text(aw))
            ln.put(1217 + base, 6, _yymmdd(g(84)))
        elif target == 0 and t == 1:
            ln.put(1201 + base, 8, _text(aw))
        else:
            ln.put(1201 + base, 8, "0")
    return str(ln)


def order_line(s, r):
    ln = Line(4900)
    for j, (start, length, _fmt, _t) in enumerate(sk.ORDER_COLS, start=1):
        ln.put(start, length, _text(s.get((r, j))))
    return str(ln)


@unittest.skipUnless(os.path.isfile(VBA_XLSM), "旧ブックなし")
class 旧ブックと同じ(unittest.TestCase):
    def test_引当一覧(self):
        s = xlsx_io.read_sheet(VBA_XLSM, "引当一覧")
        last = max(r for (r, c) in s if c == 3)
        text = "\r\n".join(hiki_line(s, r) for r in range(2, last + 1)) + "\r\n"
        rows = sk.parse_hiki_text(text, TODAY)
        self.assertEqual(len(rows), last - 1)
        diff = []
        fixed_dates = 0
        for i, row in enumerate(rows, start=2):
            for c in range(1, 137):
                want = s.get((i, c))
                if c == 13 and want is None:
                    want = ""                    # 受注枚数: VBA は読まず空。直したので Trim した文字
                if c == sk.BLANK_HIKI_COL:
                    want = ""                    # 表面: 意味のない値なので空(利用者の指示)
                if sk.HIKI_COLS[c - 1][1] == sk.DATE_FMT:
                    want, changed = correct_date(want)
                    fixed_dates += changed
                got = row[c - 1]
                if want != got:
                    diff.append((i, c, sk.HIKI_HEADERS[c - 1], want, got))
        self.assertEqual(diff[:10], [])
        self.assertGreater(fixed_dates, 40)      # 米国式で化けていた日付(約50件)が直る
        self.assertEqual([s.get((1, c)) for c in range(1, 137)], sk.HIKI_HEADERS)

    def test_オーダー一覧(self):
        s = xlsx_io.read_sheet(VBA_XLSM, "オーダー一覧")
        last = max(r for (r, c) in s if c == 1)
        text = "見出し(捨てられる行)\r\n" + "\r\n".join(order_line(s, r) for r in range(2, last + 1)) + "\r\n"
        rows = sk.parse_order_text(text, TODAY)
        self.assertEqual(len(rows), last - 1)
        def want(i, c):
            v = s.get((i, c))
            if i > sk.ORDER_FORMAT_ROWS:          # VBA は 2084 行目より下に書式を付けず文字のままだった(直した)
                return sk.to_cell(v, sk.ORDER_FORMAT[str(sk.ORDER_COLS[c - 1][2])[-1]], TODAY)
            return v
        diff = [(i, c, want(i, c), row[c - 1]) for i, row in enumerate(rows, start=2)
                for c in range(1, 51) if want(i, c) != row[c - 1]]
        self.assertEqual(diff[:10], [])
        self.assertEqual(rows[0][5], 3.0)
        self.assertEqual(rows[2085 - 2][5], 2.0)   # VBA では "002." の文字のままだった


class 実質引当の計算(unittest.TestCase):
    def row(self, lot, kb, mw="0", tanw="100", ryos=None, ryow="0", jm=None, jw=None):
        return {3: lot, 19: kb, 20: mw, 38: tanw, 88: ryos, 89: ryow, 32: jm, 33: jw}

    def test_S指定と全量の2引当(self):
        rows = [self.row("A", "全量", ryos=3.0, ryow="300", jm=3.0, jw=300.0),
                self.row("L195B10", "S指定", mw="1", tanw="514.75", jm=2.0, jw=924.0),
                self.row("L195B10", "全量", ryos=4.0, ryow="002059.0", jm=2.0, jw=924.0)]
        rows[1][3] = "L195B10"
        # 先頭ロットの次に同じロットが続く例(先頭は単独ロット A)
        sk.check_hikmw(rows)
        r2, r3 = rows[1], rows[2]
        self.assertEqual((r2[28], r2[29]), (1, 515))       # CLng(514.75) = 515
        self.assertEqual((r3[28], r3[29], r3[39]), (3, 1544, "Dec"))
        self.assertEqual((r3[34], r3[35], r3[36], r3[37]), (1, 409, 2, 924))

    def test_先頭のロットが2行でも止まらない(self):
        """VBA は先頭を越えて行0を読みに行き止まっていた(利用者の指示で修正)。"""
        rows = [self.row("X", "S指定", mw="1", jw=1000.0), self.row("X", "S指定", mw="2", jw=1000.0)]
        sk.check_hikmw(rows)
        self.assertEqual((rows[1][28], rows[1][29], rows[1][30], rows[1][31]), (2, 200, 3, 300))
        self.assertNotIn(100, rows[1])

    def test_数値でない引当量は止まる(self):
        rows = [self.row("X", "S指定", mw="")]
        with self.assertRaises(VbaRuntimeError):
            sk.check_hikmw(rows)

    def test_前に調整があれば計算しない(self):
        rows = [self.row("X", "調整"), self.row("X", "S指定", mw="2")]
        sk.check_hikmw(rows)
        self.assertEqual((rows[0][100], rows[1][100], rows[1][28]), ("調整①", "調整②", 0))


class ファイルの終わり(unittest.TestCase):
    """本物の sikahik・sikaodr は最後に「0x1A + NUL 埋め」の行が付く(2026/10/29 の実ファイル)。
    VBA の For Input は Ctrl+Z で EOF になるので、この行は読まない。読むと単重の比較で実行時エラー13。"""

    def test_CtrlZから後は読まない(self):
        self.assertEqual(sk.vba_lines("a\r\nb\r\n\x1a" + "\x00" * 20 + "\r\n"), ["a", "b"])
        self.assertEqual(sk.vba_lines("a\r\nb\x1azz"), ["a", "b"])
        self.assertEqual(sk.vba_lines("\x1a\r\n"), [])

    def test_終わりの印つきの引当ファイルを読める(self):
        ln = Line(6401)
        ln.put(1, 10, "00509118")
        ln.put(941, 10, "0000.21000")
        ln.put(1151, 2, "00")
        for pos in (3165, 3173, 3189):
            ln.put(pos, 8, "00000.00")
        line = str(ln)
        with tempfile.TemporaryDirectory() as d:
            p = os.path.join(d, "sikahik20261029.txt")
            with open(p, "wb") as f:
                f.write((line + "\r\n").encode("cp932") + b"\x1a" + b"\x00" * (len(line) + 1) + b"\r\n")
            loaded = sk.load_hiki_text(p, TODAY)
        self.assertEqual(len(loaded.rows), 1)


class オーダーの板厚と板幅(unittest.TestCase):
    def test_欄の全体を読む(self):
        """VBA は Mid(58, 4)・Mid(67, 5) で 1.5mm を 1、53.5 を 53 にしていた(利用者の指示で直す)。"""
        ln = Line(5000)
        ln.put(2, 8, "65015034")
        ln.put(57, 8, "0001.500")
        ln.put(66, 8, "00053.50")
        ln.put(75, 8, "000000.0")
        rows = sk.parse_order_text("見出し\r\n" + str(ln) + "\r\n", TODAY)
        self.assertEqual((rows[0][5], rows[0][6], rows[0][7]), (1.5, 53.5, 0.0))


class 表面は空(unittest.TestCase):
    def test_テキストでも空(self):
        ln = Line(6401)
        ln.put(941, 10, "0000.21000")
        ln.put(1151, 2, "00")
        for pos in (3165, 3173, 3189):
            ln.put(pos, 8, "00000.00")
        ln.put(649, 2, "40")
        d = sk.parse_hiki_line(str(ln))
        self.assertEqual(d[sk.BLANK_HIKI_COL], "")
        self.assertEqual(sk.HIKI_HEADERS[sk.BLANK_HIKI_COL - 1], "表面")
        self.assertNotIn("表面", sk.DEFAULT_DB_COLUMNS["引当一覧"])


class 当日分が無ければいちばん新しい日付(unittest.TestCase):
    def setUp(self):
        self.d = tempfile.mkdtemp()
        self.day = dt.date(2026, 10, 30)

    def touch(self, name, data=b""):
        with open(os.path.join(self.d, name), "wb") as f:
            f.write(data)

    def test_当日があれば当日(self):
        for n in ("sikahik20261029.txt", "sikahik20261030.txt", "sikahik20261031.txt"):
            self.touch(n)
        path, day = sk.find_text_file(self.d, "sikahik{yyyymmdd}.txt", self.day)
        self.assertEqual((os.path.basename(path), day), ("sikahik20261030.txt", self.day))

    def test_無ければフォルダ内でいちばん新しい日付(self):
        for n in ("sikahik20261027.txt", "sikahik20261029.txt", "SIKAHIK20261028.TXT", "sikaodr20261031.txt",
                  "sikahik2026103.txt", "sikahik20261399.txt", "sikahik20261029.txt.bak"):
            self.touch(n)
        path, day = sk.find_text_file(self.d, "sikahik{yyyymmdd}.txt", self.day)
        self.assertEqual((os.path.basename(path), day), ("sikahik20261029.txt", dt.date(2026, 10, 29)))

    def test_どれも無ければ当日のパス(self):
        path, day = sk.find_text_file(self.d, "sikahik{yyyymmdd}.txt", self.day)
        self.assertEqual((os.path.basename(path), day), ("sikahik20261030.txt", self.day))
        path, day = sk.find_text_file(self.d, "sikahik.txt", self.day)       # 日付の無い名前の設定
        self.assertEqual((os.path.basename(path), day), ("sikahik.txt", None))

    def test_読んだ日付を画面に知らせる(self):
        from unittest import mock
        from inspection_tool import shikake_service as ss
        self.touch("sikaodr20261029.txt", "見出し\r\n".encode("cp932"))
        cfg = {"shikake_text_dir": self.d, "shikake_text_hiki": "sikahik{yyyymmdd}.txt",
               "shikake_text_order": "sikaodr{yyyymmdd}.txt"}
        with mock.patch.object(ss.settings, "load", return_value=cfg):
            loaded = ss._from_text("order", self.day)
            self.assertEqual(loaded.notes[0], "2026/10/29付のファイル(sikaodr20261029.txt)を読みました"
                                              "(当日 2026/10/30 のファイルはありません)。")
            self.touch("sikaodr20261030.txt", "見出し\r\n".encode("cp932"))
            self.assertEqual(ss._from_text("order", self.day).notes, [], "当日分なら知らせない")


class オフラインでもsqlite3を優先(unittest.TestCase):
    """テキストと同じフォルダに仕掛台帳(sqlite3)があれば、オンラインと同じ読み方で先に読む。"""

    def _read(self, mode, local_found, online_ok=False):
        from unittest import mock
        from inspection_tool import shikake_service as ss
        d = tempfile.mkdtemp()
        cfg = {"shikake_source": mode, "shikake_text_dir": d, "shikake_text_hiki": "sikahik{yyyymmdd}.txt",
               "shikake_text_order": "sikaodr{yyyymmdd}.txt", "shikake_db_dir": r"\\srv\台帳", "shikake_db_dir2": "",
               "shikake_db_hiki": "SIKAHIKI.sqlite3", "shikake_db_order": "SIKAODR.sqlite3",
               "shikake_db_lot": "SIKALOT.sqlite3", "shikake_db_table": "仕掛", "shikake_db_columns": None}
        with open(os.path.join(d, "sikaodr20261030.txt"), "wb") as f:
            f.write("見出し\r\n".encode("cp932"))
        seen = []

        def load_db(c, kind, today=None):
            seen.append(c.dirs)
            if c.dirs == [d]:
                return sk.Loaded(kind, "db", os.path.join(d, "SIKAODR.sqlite3"), "", [], [[1]])
            if online_ok:
                return sk.Loaded(kind, "db", "online", "", [], [[2]])
            raise OSError("届きません")
        with mock.patch.object(ss.settings, "load", return_value=cfg), \
             mock.patch.object(ss.settings, "get", side_effect=lambda k: cfg[k]), \
             mock.patch.object(ss.sk, "load_db", side_effect=load_db), \
             mock.patch.object(ss.sk, "find_db", side_effect=lambda c, k: local_found and c.dirs == [d]):
            return ss.read("order", dt.date(2026, 10, 30)), seen, d

    def test_オフラインでsqlite3があればそちら(self):
        loaded, seen, d = self._read("offline", True)
        self.assertEqual((loaded.source, loaded.rows), ("local_db", [[1]]))
        self.assertEqual(seen, [[d]])

    def test_sqlite3が無ければテキスト(self):
        loaded, _seen, _d = self._read("offline", False)
        self.assertEqual(loaded.source, "text")

    def test_自動でオンラインに届かなければ_テキストのフォルダのsqlite3(self):
        loaded, _seen, _d = self._read("auto", True)
        self.assertEqual(loaded.source, "local_db")
        self.assertIn("オンライン(仕掛台帳)を読めません", loaded.notes[0])

    def test_オンラインに届けばオンライン(self):
        loaded, _seen, _d = self._read("auto", True, online_ok=True)
        self.assertEqual(loaded.rows, [[2]])


class 日付の変換(unittest.TestCase):
    def test_月日年として読めるものだけ日付(self):
        self.assertEqual(sk.us_cell_value("10/11/22", TODAY), dt.datetime(2022, 10, 11))
        self.assertEqual(sk.us_cell_value("25/09/19", TODAY), "25/09/19")
        self.assertEqual(sk.us_cell_value("  /  /  ", TODAY), "  /  /  ")
        self.assertEqual(sk.us_cell_value("003545.0", TODAY), 3545.0)


class 仕掛台帳(unittest.TestCase):
    def make_db(self, folder, name, cols, rows):
        conn = sqlite3.connect(os.path.join(folder, name))
        conn.execute(f'CREATE TABLE "仕掛" ({", ".join(chr(34) + c + chr(34) for c in cols)})')
        conn.executemany(f'INSERT INTO "仕掛" VALUES ({",".join("?" * len(cols))})', rows)
        conn.commit()
        conn.close()

    def test_引当と受注とロットをつなぐ(self):
        d1, d2, cache = tempfile.mkdtemp(), tempfile.mkdtemp(), tempfile.mkdtemp()
        # 実際の仕掛台帳と同じ列名(値はすべて文字)
        self.make_db(d1, "SIKAHIKI.sqlite3", ["ﾛｯﾄ番号", "引当番号", "検査番号", "受注番号", "受注_納入先名称",
                                              "受注_取引先名称", "引当数量", "引当調整NO", "引当ﾌｧｲﾙ登録年月日時分秒"],
                     [("H573N51", "00509118", "N050395", "40424020", "ﾀｲﾜﾝ", "ﾆﾂｹｲ", "1.0", "0", "2026-09-27 06:03:56"),
                      ("H573N51", "00509119", "N050395", "40424021", "ﾀｲﾜﾝ", "ﾆﾂｹｲ", "0.0", "923", ""),
                      ("H573N52", "00509120", "N050396", "40424020", "", "", "0.0", "0", ""),
                      ("X999A11", "00509121", "N777777", "40424020", "", "", "0.0", "0", ""),
                      ("Z111B11", "00509122", "N000001", "40424020", "", "", "0.0", "0", "")])
        self.make_db(d2, "SIKAODR.sqlite3", ["受注番号", "送り先名称", "VC_表", "VC_裏", "営業納期"],
                     [("40424020", "NAGOYA", "208PRFI", "208PRFI", "2026-09-30 00:00:00")])
        self.make_db(d1, "SIKALOT.sqlite3", ["検査番号", "ﾛｯﾄ番号", "製造板厚", "製造板幅", "製造板丈", "鋳造番号"],
                     [("N050395", "H573N51", "10", "1528", "3053", "S69720D"),
                      ("N050395", "H573N51", "10", "1528", "3053", "S69720D"),
                      ("0000000000", "H573N50", "10", "1528", "3053", "S69720D"),   # 元ロット
                      ("N777777", "X999A10", "6", "1250", "2500", "")])            # 検査番号で引く
        conn = sqlite3.connect(os.path.join(d1, "SIKAHIKI.sqlite3"))
        conn.execute('CREATE TABLE "_更新情報" ("項目", "値")')
        conn.execute('INSERT INTO "_更新情報" VALUES (?, ?)', ("作成日時", "2026-10-05T13:45:17"))
        conn.commit()
        conn.close()
        cfg = sk.DbConfig([d1, d2], {"引当": "SIKAHIKI.sqlite3", "受注": "SIKAODR.sqlite3", "ロット": "SIKALOT.sqlite3"},
                          "仕掛", sk.DEFAULT_DB_COLUMNS, cache)
        h = sk.load_db(cfg, "hiki")
        self.assertEqual(h.file_time, "台帳の作成 2026-10-05 13:45:17")
        row = dict(zip(sk.HIKI_HEADERS, h.rows[0]))
        self.assertEqual((row["LOT番号"], row["ｵｰﾀﾞｰ番号"], row["検査番号"], row["調整NO"], row["引当量"], row["納入先"],
                          row["得意先"], row["送り先"], row["製造板厚"], row["鋳造番号"]),
                         ("H573N51", "40424020", "N050395", "000", "1", "ﾀｲﾜﾝ", "ﾆﾂｹｲ", "NAGOYA", 10.0, "S69720D"))
        self.assertEqual(row["営業納期"], dt.datetime(2026, 9, 30))
        self.assertEqual(row["H引当ﾌｧｲﾙ登録日"], dt.datetime(2026, 9, 27, 6, 3, 56))
        self.assertEqual(dict(zip(sk.HIKI_HEADERS, h.rows[1]))["調整NO"], "923")
        size = lambda i: tuple(dict(zip(sk.HIKI_HEADERS, h.rows[i]))[k] for k in ("製造板厚", "製造板幅", "製造板丈"))  # noqa: E731
        self.assertEqual(size(2), (10.0, 1528.0, 3053.0))     # H573N52 → 元ロット H573N50
        self.assertEqual(size(3), (6.0, 1250.0, 2500.0))      # 検査番号 N777777
        self.assertEqual(size(4), (None, None, None))         # どこにも無い
        o = sk.load_db(cfg, "order")
        orow = dict(zip(sk.ORDER_HEADERS, o.rows[0]))
        self.assertEqual((orow["ｵｰﾀﾞｰ\r\n№"], orow["VC\r\nA名称"]), ("40424020", "208PRFI"))
        self.assertTrue(any(p["ok"] for p in sk.probe_db(cfg)))


if __name__ == "__main__":
    unittest.main()
