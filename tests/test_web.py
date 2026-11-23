"""画面と API(Flask のテストクライアント)。NAS は tests/fixtures/nas を使う。"""
import datetime as dt
import os
import shutil
import tempfile
import unittest

from inspection_tool import settings

from . import NAS, VBA_XLSM

TOKEN = "test-token"
LOT = {"folder": "117", "lot": "H573N50 N68544B 00000000", "plate": "P001", "test": "0"}
TEST_LOT = {"folder": "200", "lot": "2561201", "plate": "P001", "test": "1"}


def make_client():
    from app import create_app
    app = create_app(TOKEN)
    app.config["ALLOW_SHUTDOWN"] = False
    return app.test_client()


class WebBase(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.out = tempfile.mkdtemp()
        cls.kousei = tempfile.mkdtemp()
        settings.save({"nas_data_dir": NAS, "hizumi_hosei_dir": os.path.join(NAS, "Hizumi"),
                       "kousei_dir": cls.kousei, "calib_output_dirs": [os.path.join(cls.out, "校正履歴")],
                       "excel_output_dir": os.path.join(cls.out, "AIM出力")})
        cls.c = make_client()

    def _text(self, path):
        r = self.c.get(path, headers={"Host": "127.0.0.1"})
        try:
            return r.get_data(as_text=True)
        finally:
            r.close()

    def _status(self, path):
        r = self.c.get(path, headers={"Host": "127.0.0.1"})
        r.close()
        return r.status_code

    def get(self, path, **params):
        return self.c.get(path, query_string=params, headers={"X-Tool-Token": TOKEN, "Host": "127.0.0.1"})

    def post(self, path, body=None):
        return self.c.post(path, json=body or {}, headers={"X-Tool-Token": TOKEN, "Host": "127.0.0.1"})


class 安全(WebBase):
    def test_トークンなしは断る(self):
        r = self.c.get("/api/lots", headers={"Host": "127.0.0.1"})
        self.assertEqual(r.status_code, 401)

    def test_他のホスト名は断る(self):
        r = self.c.get("/lots", headers={"Host": "example.com"})
        self.assertEqual(r.status_code, 403)

    def test_health_はトークン不要(self):
        r = self.c.get("/api/health", headers={"Host": "127.0.0.1"})
        self.assertEqual(r.status_code, 200)


class 版の入れ替え(WebBase):
    def test_心拍は動いている版とファイルの版を返す(self):
        from unittest import mock
        from inspection_tool import config
        h = {"Host": "127.0.0.1"}
        j = self.c.post("/api/alive", json={"screen_id": "a"}, headers=h).get_json()
        self.assertEqual(j["version"], j["file_version"])
        with mock.patch.object(config, "version", return_value="9.9.9"):      # フォルダだけ新しい版に上書きした
            j = self.c.post("/api/alive", json={"screen_id": "a"}, headers=h).get_json()
        self.assertEqual((j["version"] != "9.9.9", j["file_version"]), (True, "9.9.9"))


class 画面(WebBase):
    def test_各画面が開く(self):
        for path in ("/lots", "/analysis", "/got", "/calibration", "/zeropoint", "/settings", "/report", "/hiki"):
            r = self.c.get(path, headers={"Host": "127.0.0.1"})
            self.assertEqual(r.status_code, 200, path)
            self.assertIn(TOKEN, r.get_data(as_text=True))

    def test_工程バーと戻る次へ(self):
        html = self._text("/analysis")
        self.assertIn('class="stepbar"', html)
        self.assertIn('aria-current="step"', html)
        self.assertIn('href="/lots">← 戻る', html)
        self.assertIn("次へ：GOT補正 →", html)
        self.assertIn("次のロットへ →", self._text("/hiki"))
        self.assertIn("引当・積合せ", self._text("/hiki"))
        self.assertEqual(self._status("/daily"), 302)      # 日報・引継ぎは削除
        tool = self._text("/settings")
        self.assertIn("data-resume", tool)
        self.assertNotIn('aria-current="step"', tool)

    def test_ビューアは同梱ファイルだけを読む(self):
        r = self.c.get("/viewer/embed?folder=117", headers={"Host": "127.0.0.1"})
        self.assertEqual(r.status_code, 302)
        html = self._text("/static/viewer/index.html")
        self.assertNotIn("cdnjs", html)
        self.assertNotIn("jsdelivr", html)
        for p in ("vendor/three/three.min.js", "vendor/three/OrbitControls.js", "vendor/chartjs/chart.min.js",
                  "vendor/fontawesome/css/all.min.css", "viewer/viewer-embed.js"):
            self.assertEqual(self._status("/static/" + p), 200, p)


class ロットと解析(WebBase):
    def test_ロット一覧と詳細(self):
        lots = self.get("/api/lots", test=0).get_json()["lots"]
        self.assertEqual(lots[0]["folder"], "117")
        d = self.get("/api/lot", **LOT).get_json()
        self.assertEqual(d["info"]["thickness"], "10.000")
        self.assertEqual(d["plates"], ["P001"])

    def test_対象板データ抽出(self):
        r = self.post("/api/analysis/main", dict(LOT, anomaly=True)).get_json()
        self.assertEqual(r["hizumi"]["stats"]["haba"], "213")
        self.assertEqual(r["itaatsu"]["average"], "9.977")
        info = self.get("/api/calib").get_json()["loaded"]["data"]
        self.assertEqual(info["cells"]["A1"], "HABA")
        self.assertEqual(info["cells"]["B9"], 1529.1)

    def test_開いたときの自動展開は両方あれば対象板データ抽出と同じ(self):
        self.post("/api/analysis/itaatsu", LOT)                  # DATA を空にしておく
        r = self.post("/api/analysis/auto", dict(LOT, anomaly=True)).get_json()
        self.assertEqual((r["kind"], r.get("view_only")), ("main", None))
        self.assertEqual(r["hizumi"]["anomaly_found"], 0)
        info = self.get("/api/calib").get_json()["loaded"]["data"]
        self.assertEqual(info["cells"]["A1"], "HABA")

    def test_開いたときの自動展開は片方だけなら表示だけ(self):
        from unittest import mock
        from inspection_tool import nas_data, workspace
        real = nas_data.plate_state

        def only_jyouban(*a, **k):
            st = real(*a, **k)
            st.has_itaatsu = False
            return st
        self.post("/api/analysis/itaatsu", LOT)                  # DATA は空
        with mock.patch.object(workspace.nas_data, "plate_state", only_jyouban):
            r = self.post("/api/analysis/auto", dict(LOT, anomaly=True)).get_json()
        self.assertEqual((r["kind"], r["view_only"], r["itaatsu"]), ("hizumi", True, None))
        self.assertEqual(self.get("/api/calib").get_json()["loaded"]["data"]["cells"], {}, "DATA は書き換えない")

    def test_板厚強制読込でDATAは空になる(self):
        self.post("/api/analysis/itaatsu", LOT)
        info = self.get("/api/calib").get_json()["loaded"]["data"]
        self.assertEqual(info["cells"], {})

    def test_工程の済未(self):
        self.post("/api/analysis/main", dict(LOT, anomaly=True))
        p = self.get("/api/progress", **LOT).get_json()
        self.assertTrue(p["analysis"]["done"])
        self.assertTrue(p["analysis"]["text"].startswith("対象板データ抽出"))
        p2 = self.get("/api/progress", **dict(LOT, plate="P002")).get_json()
        self.assertFalse(p2["analysis"]["done"])

    def test_ロット文字列が違えば選び直し(self):
        r = self.post("/api/analysis/main", dict(LOT, lot="H000A50 X"))
        self.assertEqual(r.status_code, 409)

    def test_印刷ページとExcel保存(self):
        r = self.get("/report/hizumi", t=TOKEN, kind="main", anomaly="1", **LOT)
        self.assertEqual(r.status_code, 200)
        self.assertIn("定盤歪グラフ", r.get_data(as_text=True))
        x = self.post("/api/excel/hizumi", dict(LOT, kind="main")).get_json()
        self.assertTrue(os.path.isfile(x["path"]))

    def test_ビューア用の生データ(self):
        r = self.get("/api/jyouban/raw", **LOT)
        self.assertTrue(r.get_data(as_text=True).startswith("HABA"))


class GOT(WebBase):
    def test_計算から反映まで(self):
        st = self.get("/api/got", **LOT).get_json()
        self.assertEqual(st["auto_class"], "5x10")
        calc = self.post("/api/got/calc", dict(LOT, cls="5x10", micro=["9.966", "10.020", "9.970"])).get_json()
        p = calc["panel"]
        r = self.post("/api/got/apply", dict(LOT, mode="calc", confirm="no", cls="5x10", signature=st["signature"]))
        self.assertEqual(r.status_code, 422)
        r = self.post("/api/got/apply", dict(LOT, mode="calc", confirm="YES", cls="5x10", signature=st["signature"],
                                             new_north=p["new_north"], new_center=p["new_center"], new_south=p["new_south"]))
        self.assertEqual(r.status_code, 200, r.get_json())
        self.assertEqual(r.get_json()["panel"]["current_center"], p["new_center"])
        # 同じ署名でもう一度 → 他で変わった扱い
        r2 = self.post("/api/got/apply", dict(LOT, mode="center", value="9.9", confirm="YES", cls="5x10", signature=st["signature"]))
        self.assertEqual(r2.status_code, 409)
        hist = self.get("/api/got/history").get_json()["rows"]
        self.assertEqual(hist[0]["plate"], "P001")


class 校正記録(WebBase):
    def test_Load_Save_判定(self):
        today = dt.date.today()
        kfolder = os.path.join(self.kousei, today.strftime("%Y%m%d") + "_120000")
        os.makedirs(kfolder, exist_ok=True)
        name = os.path.basename(kfolder)
        with open(os.path.join(kfolder, f"{name}_KOUSEI.csv"), "w", encoding="cp932", newline="") as f:
            f.write("HIZUMI\r\n40.022,10.137\r\n0.022,10.053,15.07\r\n-0.007,10.021,15.013\r\n")
        st = self.get("/api/calib").get_json()
        self.post("/api/calib/clear", {"version": st["version"]})
        # 通常材では Load できない
        r = self.post("/api/calib/load", LOT)
        self.assertEqual(r.status_code, 422)
        r = self.post("/api/calib/load", TEST_LOT)
        self.assertEqual(r.status_code, 200, r.get_json())
        st = r.get_json()
        self.assertEqual(st["row"], 9)             # Load で日付の行に数値がセットされる
        v = st["sheet"]["values"]
        self.assertEqual(v["C9"], 1528.5)          # 標準板の HABA 1行目(巾1)
        self.assertEqual(v["O9"], 10.021)          # 北10 = KouseiData B4
        st = self.post("/api/calib/judge", {"version": st["version"]}).get_json()
        r = self.post("/api/calib/save", {"version": st["version"]}).get_json()
        self.assertEqual(r["sheet"]["values"]["C9"], 1528.5)   # Save は保存だけ(行は増えない)
        self.assertNotIn("C10", r["sheet"]["values"])
        self.assertTrue(all(f["ok"] for f in r["files"]))
        self.assertTrue(os.path.isfile(r["files"][0]["path"]))
        # 古い版での書き込みは断る
        old = self.post("/api/calib/judge", {"version": st["version"]})
        self.assertEqual(old.status_code, 409)

    def test_Loadしたあとに入れ直すと今日の行から新しい値で判定する(self):
        """利用者の指摘: Load → 入れ直す → 判定Only で、新しい値が効かず①の値で判定し続けた。
        入れ直しの既定が「最後の行の翌日」だったため。今日 Load した行があれば、その日から使う。"""
        from inspection_tool import calibration as cal
        today = dt.date.today()
        kfolder = os.path.join(self.kousei, today.strftime("%Y%m%d") + "_130000")
        os.makedirs(kfolder, exist_ok=True)
        with open(os.path.join(kfolder, os.path.basename(kfolder) + "_KOUSEI.csv"), "w", encoding="cp932", newline="") as f:
            f.write("HIZUMI\r\n40.022,10.137\r\n0.022,10.053,15.07\r\n-0.007,10.021,15.013\r\n")
        st = self.get("/api/calib").get_json()
        st = self.post("/api/calib/clear", {"version": st["version"]}).get_json()
        # 1〜4日の記録(①の寸法 1600 で判定するので、巾1 1528.5 は外れる)
        cells = {f"C{r}": "1528.5" for r in range(9, 13)}
        st = self.post("/api/calib/edit", {"version": st["version"], "cells": cells}).get_json()
        one = {"from": 1, "human": {n: 1600 for n in cal.NAMES}, "true12": {n: 1600 for n in cal.NAMES}, "memo": ""}
        st = self.post("/api/calib/baselines", {"version": st["version"], "baselines": [one]}).get_json()
        self.assertEqual(st["settings"]["next_day"], 5, "Load 前は、次に記録が入る日(5日)")
        st = self.post("/api/calib/load", TEST_LOT).get_json()
        self.assertEqual(st["row"], 13)                     # 5日の行に入った
        self.assertEqual(st["settings"]["next_day"], 5, "Load したあとも、今日の行(5日)から使う")
        # 5日から新しい寸法(巾1 1528.5 に合う値)を入れて判定
        two = {"from": 5, "human": {n: 1528.5 for n in cal.NAMES}, "true12": {n: 1528.5 for n in cal.NAMES}, "memo": "気温"}
        st = self.post("/api/calib/baselines", {"version": st["version"], "baselines": [one, two]}).get_json()
        self.assertEqual(st["settings"]["row_sets"]["13"], 1, "5日の行は新しい組")
        self.assertEqual(st["settings"]["row_sets"]["12"], 0, "4日の行は前の組のまま")
        r = self.post("/api/calib/judge", {"version": st["version"]})
        if r.status_code == 422:                            # レーザーの基準値が無い試験データでは判定できない
            self.skipTest(r.get_json()["error"]["message"])
        v = r.get_json()["sheet"]["values"]
        self.assertEqual(v["D13"], "○", "5日の行は新しい寸法で判定して ○")
        self.assertEqual(v["D12"], -71.0, "4日の行は①の寸法のまま判定(外れの量)")

    def test_入れ直しの既定は今日Loadしたときだけその日(self):
        from inspection_tool import calib_service as cs
        from inspection_tool import calibration as cal
        s = cal.blank_sheet()
        for r in range(9, 14):
            s.set(r, 3, 1528.5)
        today = dt.date(2026, 11, 23)
        self.assertEqual(cs.rebase_day(s, None, today), 6, "Load していなければ次の日")
        self.assertEqual(cs.rebase_day(s, {"row": 13, "at": "2026-11-23 08:00:00"}, today), 5, "今日 Load した行が最後")
        self.assertEqual(cs.rebase_day(s, {"row": 13, "at": "2026-11-22 08:00:00"}, today), 6, "昨日の Load は関係ない")
        self.assertEqual(cs.rebase_day(s, {"row": 12, "at": "2026-11-23 08:00:00"}, today), 6, "そのあと別の行が入った")

    def test_当日の校正フォルダがなければ中止(self):
        shutil.rmtree(self.kousei)
        os.makedirs(self.kousei)
        r = self.post("/api/calib/load", TEST_LOT)
        self.assertEqual(r.status_code, 422)
        self.assertIn("操作盤で校正", r.get_json()["error"]["message"])

    @unittest.skipUnless(os.path.isfile(VBA_XLSM), "旧ブックなし")
    def test_旧ブック取り込み(self):
        r = self.post("/api/import/workbook", {"path": VBA_XLSM}).get_json()
        self.assertEqual(r["history"], 1690)
        v = self.get("/api/calib").get_json()["sheet"]["values"]
        self.assertEqual(v["C10"], 1529.3)


class 帳票(WebBase):
    def test_出力から再カウントまで(self):
        st = self.get("/api/report").get_json()
        r = self.post("/api/report/build", dict(LOT, version=st["version"], answers=[]))
        self.assertEqual(r.status_code, 200, r.get_json())
        j = r.get_json()
        sheet = j["state"]["sheet"]
        cells = {(x["r"], x["c"]): x.get("t") for x in sheet["cells"]}
        self.assertEqual(cells[(sheet["last"] + 9, 5)], "4181")       # 作業時間(VBA の Single では 4179)
        self.assertIn("外観異常", j["notices"][0])
        ver = j["version"]
        # 再カウントは外観異常名を聞いてくる → 答えると保存
        r = self.post("/api/report/op", {"op": "recount", "version": ver, "answers": []}).get_json()
        self.assertEqual(r["prompt"]["kind"], "input")
        self.assertEqual(self.get("/api/report").get_json()["version"], ver)   # 途中では保存しない
        r = self.post("/api/report/op", {"op": "recount", "version": ver, "answers": ["キズ"],
                                         "started": r["started"]}).get_json()
        self.assertEqual(r["version"], ver + 1)
        y = {(x["r"], x["c"]): x.get("t") for x in r["state"]["sheet"]["cells"]}
        self.assertIn("キズ", y.values())
        # 古い版での操作は断る
        old = self.post("/api/report/op", {"op": "stack", "version": ver, "answers": []})
        self.assertEqual(old.status_code, 409)
        # 印刷・Excel・工程バー
        self.assertIn("AIM実績", self._text(f"/report/aim?t={TOKEN}"))
        x = self.post("/api/excel/report").get_json()
        self.assertTrue(os.path.isfile(x["path"]))
        self.assertTrue(self.get("/api/progress", **LOT).get_json()["report"]["done"])

    def test_セルの書き換えと梱包の枚数(self):
        st = self.get("/api/report").get_json()
        j = self.post("/api/report/build", dict(LOT, version=st["version"], answers=[])).get_json()
        ver = j["version"]
        r = self.post("/api/report/op", {"op": "edit", "version": ver, "params": {"cells": {"Y14": "ワレ"}}}).get_json()
        cells = {(x["r"], x["c"]): x.get("t") for x in r["state"]["sheet"]["cells"]}
        self.assertEqual(cells[(14, 25)], "ワレ")
        r = self.post("/api/report/op", {"op": "spin", "version": r["version"], "params": {"group": "M", "k": 1, "up": True}}).get_json()
        self.assertEqual(r["state"]["form"]["M"][:2], ["10", "1"])


def write_shikake_texts():
    """その日の sikahik・sikaodr(H573N51 に引当1件、オーダー 40424020 の VC 208PRFI)。"""
    import datetime as _dt
    folder = tempfile.mkdtemp()
    today = _dt.date.today().strftime("%Y%m%d")
    line = list(" " * 6400)

    def put(pos, text):
        line[pos - 1:pos - 1 + len(text)] = list(text)
    put(1, "00000001"); put(11, "40424020"); put(21, "H573N51"); put(31, "N050395")
    put(80 + 1071, "01"); put(1153, "KEN "); put(1185, "    1000"); put(1201, "    1000"); put(1217, "250919")
    put(941, "  100.0"); put(3173, "  1000.0"); put(3189, "  1000.0"); put(3692, "A"); put(3693, "923")
    put(204, "ﾀｲﾜﾝ"); put(595, "  10.000"); put(603, "  1528.0"); put(611, "  3053.0")
    with open(os.path.join(folder, f"sikahik{today}.txt"), "w", encoding="cp932", newline="") as f:
        f.write("".join(line) + "\r\n")
    oline = list(" " * 4900)
    oline[1:9] = list("40424020"); oline[250:257] = list("208PRFI")
    with open(os.path.join(folder, f"sikaodr{today}.txt"), "w", encoding="cp932", newline="") as f:
        f.write(" " * 10 + "\r\n" + "".join(oline) + "\r\n")
    return folder


class 仕掛データ(WebBase):
    def test_オフラインのテキストを取り込んで帳票のロットを引く(self):
        folder = write_shikake_texts()
        self.post("/api/settings", {"values": {"shikake_text_dir": folder, "shikake_db_dir": os.path.join(folder, "なし"),
                                               "shikake_source": "auto"}})
        r = self.post("/api/shikake/import", {"kind": "both"}).get_json()
        self.assertEqual([d["source"] for d in r["done"]], ["text", "text"])
        self.assertIn("オンライン", r["done"][0]["notes"][0])          # 自動: 仕掛台帳が無い → テキスト
        rows = self.get("/api/shikake/lot", lots="H573N51").get_json()["rows"]
        self.assertEqual((rows[0]["order_no"], rows[0]["adjust_no"], rows[0]["delivery"], rows[0]["vc_a"], rows[0]["size"]),
                         ("40424020", "923", "ﾀｲﾜﾝ", "208PRFI", "10.0×1528×3053"))
        lst = self.get("/api/shikake/list", kind="hiki", q="H573").get_json()
        self.assertEqual(lst["total"], 1)
        probe = self.get("/api/shikake/probe").get_json()
        self.assertTrue(all(p["ok"] for p in probe["offline"]))
        # ファイルが無い日は取り込めない(前回の一覧は残る)
        self.post("/api/settings", {"values": {"shikake_text_dir": os.path.join(folder, "x")}})
        self.assertEqual(self.post("/api/shikake/import", {"kind": "hiki"}).status_code, 422)
        self.assertTrue(self.get("/api/shikake/status").get_json()["lists"][0]["loaded"])


class 表題と積合せ票(WebBase):
    def test_貼付け出力から印刷まで(self):
        st = self.get("/api/report").get_json()
        j = self.post("/api/report/build", dict(LOT, version=st["version"], answers=[])).get_json()
        folder = write_shikake_texts()
        self.post("/api/settings", {"values": {"shikake_text_dir": folder, "shikake_db_dir": os.path.join(folder, "なし"),
                                               "shikake_source": "offline"}})
        self.post("/api/shikake/import", {"kind": "both"})
        hy = self.get("/api/hyoudai").get_json()
        self.assertTrue(hy["lists"]["hiki"] and hy["report"])
        r = self.post("/api/hyoudai/op", {"op": "candidates", "version": hy["version"]}).get_json()
        self.assertNotIn("runtime_error", r)
        r = self.post("/api/hyoudai/op", {"op": "paste", "version": r["version"]}).get_json()
        self.assertNotIn("runtime_error", r, r)
        hy = self.get("/api/hyoudai").get_json()
        self.assertEqual(hy["sheets"], ["表題", "積合せ票"])
        page = self._text(f"/report/hyoudai?t={TOKEN}&sheet=%E8%A1%A8%E9%A1%8C")
        self.assertIn("H573N51", page)
        slip = self._text(f"/report/hyoudai?t={TOKEN}&sheet=%E7%A9%8D%E5%90%88%E3%81%9B%E7%A5%A8&embed=1")
        self.assertIn("40424020", slip)
        self.assertIn("923", slip)
        self.assertTrue(self.get("/api/progress", **LOT).get_json()["hiki"]["done"])
        # 疑似引当は帳票のフォーム(UserForm3)に持つ
        rep = self.get("/api/report").get_json()
        self.post("/api/report/op", {"op": "form", "version": rep["version"], "params": {"giji": True}})
        self.assertTrue(self.get("/api/hyoudai").get_json()["report"]["giji"])
        # 簡易貼付け出力(候補を選んで表題_2)
        hy = self.get("/api/hyoudai").get_json()
        ver = hy["version"]
        if hy["items"]:
            ver = self.post("/api/hyoudai/op", {"op": "select", "version": ver, "params": {"selected": [0]}}).get_json()["version"]
        r = self.post("/api/hyoudai/op", {"op": "simple", "version": ver}).get_json()
        self.assertNotIn("runtime_error", r, r)
        self.assertEqual(self.get("/api/hyoudai").get_json()["sheets"], ["表題", "積合せ票", "表題_2"])
        # 古い版は断る / TP提出(シートコピー)は移植しない
        self.assertEqual(self.post("/api/hyoudai/op", {"op": "simple", "version": ver}).status_code, 409)
        hy = self.get("/api/hyoudai").get_json()
        self.assertEqual(self.post("/api/hyoudai/op", {"op": "tp", "version": hy["version"]}).status_code, 422)
        self.post("/api/settings", {"values": {"shikake_source": "auto"}})

    def test_引当一覧がなければシートコピーのあとで止まる(self):
        from inspection_tool import db
        st = self.get("/api/report").get_json()
        self.post("/api/report/build", dict(LOT, version=st["version"], answers=[]))
        db.write(lambda conn: conn.execute("DELETE FROM lot_documents WHERE kind IN ('hiki_list','hyoudai')"))
        hy = self.get("/api/hyoudai").get_json()
        r = self.post("/api/hyoudai/op", {"op": "paste", "version": hy["version"]}).get_json()
        self.assertIn("実行時エラー9", r["runtime_error"])
        hy = self.get("/api/hyoudai").get_json()
        self.assertEqual(hy["sheets"], ["表題"])            # VBA と同じく、空の表題だけ残る
        self.assertIsNone(hy["last"])
        self.assertFalse(self.get("/api/progress", **LOT).get_json()["hiki"]["done"])


class ゼロ点と設定(WebBase):
    def test_ゼロ点(self):
        r = self.get("/api/zeropoint").get_json()
        self.assertIn("DebugHizumiHosei1A.csv", r["files"])
        z = self.get("/api/zeropoint", file="DebugHizumiHosei1A.csv", threshold="-30").get_json()["result"]
        self.assertIn("median", z["stats"])

    def test_設定の保存と既定値(self):
        fields = {f["key"]: f for f in self.get("/api/settings").get_json()["fields"]}
        self.assertEqual(fields["high_precision_codes"]["default"], ["H162", "H191", "H241", "H242"])
        self.assertEqual(fields["shikake_source"]["default"], "auto")
        self.assertEqual(fields["shikake_db_dir"]["default"], r"\\nlmsrvngy03\Read\【New】仕掛\台帳")
        r = self.post("/api/settings", {"values": {"shikake_text_dir": r"D:\仕掛", "shikake_source": "offline"}}).get_json()
        got = {f["key"]: f["value"] for f in r["fields"]}
        self.assertEqual((got["shikake_text_dir"], got["shikake_source"]), (r"D:\仕掛", "offline"))
        bad = self.post("/api/settings", {"values": {"shikake_source": "xx"}})
        self.assertEqual(bad.status_code, 400)
        self.post("/api/settings", {"values": {"shikake_source": "auto"}})


if __name__ == "__main__":
    unittest.main()
