"""ログの置き場所・名前の決まり(all-tools・日報複合ツールと同じ)と、残す中身。"""
import datetime as dt
import json
import logging
import os
import re
import tempfile
import time
import unittest
from unittest import mock

from inspection_tool import config, log_names, settings
from inspection_tool import logging_utils as lu

from .test_web import LOT, WebBase


def _read(path):
    try:
        with open(path, encoding="utf-8") as f:
            return f.read()
    except FileNotFoundError:
        return ""


def _records(kind=None):
    out = []
    for line in _read(lu.record_path()).splitlines():
        j = json.loads(line)
        if kind is None or j["kind"] == kind:
            out.append(j)
    return out


class 置き場所と名前(unittest.TestCase):
    def setUp(self):
        lu.forget_dir()
        self.addCleanup(lu.forget_dir)

    def test_ツールIDのフォルダの中にツールIDとPC名で始まる名前(self):
        today = dt.date.today()
        self.assertEqual(log_names.TOOL_ID, "aimtool")
        self.assertTrue(re.fullmatch(r"[a-z]+", log_names.TOOL_ID))
        self.assertEqual(lu.log_dir(), os.path.join(config.data_dir(), "logs", "aimtool"))
        pc = log_names.pc_name()
        self.assertTrue(pc)
        self.assertEqual(os.path.basename(lu.day_log_path()), f"aimtool_{pc}_{today:%Y%m%d}.log")
        self.assertEqual(os.path.basename(lu.record_path()), f"aimtool_記録_{pc}_{today:%Y%m%d}.jsonl")

    def test_PC名はファイル名に使える形(self):
        self.assertEqual(log_names.safe('NLM:NGY/24*0638'), "NLM_NGY_24_0638")
        self.assertEqual(log_names.safe(""), "この端末")

    def test_出力パスを決めればその下のツールIDのフォルダ(self):
        base = tempfile.mkdtemp()
        with mock.patch.object(settings, "get", side_effect=lambda k: base if k == "log_output_dir" else settings.DEFAULTS.get(k)):
            lu.forget_dir()
            self.assertEqual(lu.log_dir(), os.path.join(base, "aimtool"))
            lu.get_logger("試験").info("出力パスへ")
            self.assertIn("出力パスへ", _read(lu.day_log_path()))
            self.assertEqual(os.listdir(base), ["aimtool"], "出力パスの直下にファイルを置かない")

    def test_出力パスに届かなければこの端末に書き_止めない(self):
        bad = os.path.join(tempfile.mkdtemp(), "ファイル")
        with open(bad, "w") as f:
            f.write("x")                                    # フォルダにできない
        with mock.patch.object(settings, "get", side_effect=lambda k: bad if k == "log_output_dir" else settings.DEFAULTS.get(k)):
            lu.forget_dir()
            self.assertEqual(lu.log_dir(), lu.local_dir())
            self.assertIn("書けない", lu.fallback_why)
            lu.get_logger("試験").info("届かないとき")
        lu.forget_dir()
        self.assertIn("届かないとき", _read(lu.day_log_path()))

    def test_前の場所には書かず_読むときは前の場所の自分のログも読む(self):
        old_dir = os.path.join(config.data_dir(), "logs")
        os.makedirs(old_dir, exist_ok=True)
        pc = log_names.pc_name()
        mine = os.path.join(old_dir, f"aimtool_{pc}_20261001.log")
        other_pc = os.path.join(old_dir, "aimtool_OTHERPC_20261001.log")
        other_tool = os.path.join(old_dir, "inspection_20261001_" + pc + ".log")
        for p in (mine, other_pc, other_tool):
            with open(p, "w") as f:
                f.write("old\n")
        before = set(os.listdir(old_dir))
        lu.get_logger("試験").info("いまの場所")
        self.assertEqual(set(os.listdir(old_dir)), before, "前の場所に新しいファイルを作らない")
        files = lu.own_log_files()
        self.assertIn(mine, files)
        self.assertNotIn(other_pc, files)
        self.assertNotIn(other_tool, files)
        self.assertIn(lu.day_log_path(), files)


class 処理時間とエラー(unittest.TestCase):
    def test_処理の開始と終了を対で_時間で段を変える(self):
        log = lu.get_logger("試験")
        with self.assertLogs("aimtool.試験", level="INFO") as cm:
            with lu.timed("速い処理", log):
                pass
        self.assertEqual([r.levelno for r in cm.records], [logging.INFO, logging.INFO])
        self.assertTrue(cm.records[0].getMessage().startswith("開始: 速い処理"))
        self.assertTrue(cm.records[1].getMessage().startswith("終了: 速い処理"))
        for sec, label in ((3.2, "3秒以上"), (12, "10秒以上"), (45, "30秒以上")):
            level, text = lu.slow_label(sec)
            self.assertEqual(level, logging.WARNING)
            self.assertIn(label, text)
        self.assertEqual(lu.slow_label(2.9), (logging.INFO, ""))

    def test_エラーは記録に詳しく残す(self):
        log = lu.get_logger("試験")
        token = lu.begin_op("試験の処理", path="/api/試験")
        try:
            lu.note_resource("読込", r"\\NLM-LANDISK\disk1\Data\117\ITAINFO.csv")
            log.info("直前の処理です")
            with self.assertRaises(ZeroDivisionError):
                with lu.timed("割り算", log):
                    1 / 0
        finally:
            lu.end_op(token)
        rec = _records("エラー")[-1]
        for key in ("at", "tool", "version", "pc", "operation", "error_type", "message", "where", "traceback", "resources", "recent"):
            self.assertIn(key, rec)
        self.assertEqual((rec["tool"], rec["version"], rec["pc"]), (log_names.TOOL_NAME, config.version(), log_names.pc_name()))
        self.assertEqual(rec["operation"]["name"], "試験の処理")
        self.assertEqual(rec["error_type"], "ZeroDivisionError")
        self.assertIn("ZeroDivisionError", rec["traceback"])
        self.assertIn("test_logging.py", rec["where"])
        self.assertTrue(any("ITAINFO.csv" in r for r in rec["resources"]))
        self.assertTrue(any("DB:" in r for r in rec["resources"]))
        self.assertTrue(any("直前の処理です" in r for r in rec["recent"]))

    def test_走ったままの処理を段ごとに1度知らせる(self):
        token = lu.begin_op("止まった処理")
        try:
            start = lu.current_op()["started"]
            self.assertEqual(lu.check_running(start + 10), [])
            with self.assertLogs("aimtool.見張り", level="WARNING") as cm:
                self.assertEqual(len(lu.check_running(start + 31)), 1)
                self.assertEqual(lu.check_running(start + 40), [], "同じ段は1度だけ")
                self.assertEqual(len(lu.check_running(start + 601)), 1)
            self.assertIn("30秒", cm.records[0].getMessage())
            self.assertIn("分", cm.records[-1].getMessage())
        finally:
            lu.end_op(token)

    def test_読込と保存のログ(self):
        with self.assertLogs("aimtool", level="INFO") as cm:
            lu.data_read(r"C:\x\ITAINFO.csv", 25, 0.1, "検査データ")
            lu.data_saved(r"C:\AIM出力\a.xlsx", 3, 4.0, "Excel")
        self.assertIn("読込: 検査データ C:\\x\\ITAINFO.csv (25件, 0.10秒)", cm.output[0])
        self.assertIn("WARNING", cm.output[1])
        self.assertIn("3秒以上", cm.output[1])


class 画面からの要求(WebBase):
    def test_要求ごとに開始と終了が対で同じ番号(self):
        r = self.get("/api/lots", test=0)
        r.close()
        lines = [ln for ln in _read(lu.day_log_path()).splitlines() if "ロット一覧" in ln]
        start = [ln for ln in lines if "開始: ロット一覧" in ln][-1]
        end = [ln for ln in lines if "終了: ロット一覧" in ln][-1]
        op = re.search(r"\[(\S+)\]", start).group(1)
        self.assertIn(f"[{op}]", end)
        self.assertIn("200 成功", end)

    def test_業務の操作は操作履歴に残し_断りは警告(self):
        r = self.post("/api/analysis/main", dict(LOT, plate="P009"))
        self.assertGreaterEqual(r.status_code, 400)
        rec = [x for x in _records("操作") if x["name"] == "対象板データ抽出"][-1]
        self.assertEqual(rec["result"], "断り")
        self.assertTrue(rec["message"])
        self.assertIn("WARNING", [ln for ln in _read(lu.day_log_path()).splitlines() if "断り(処理を中断しました)" in ln][-1])

    def test_設定画面でログの出力パスを決め_いまの書き込み先が分かる(self):
        base = tempfile.mkdtemp()
        j = self.get("/api/settings").get_json()
        self.assertIn("log_output_dir", [f["key"] for f in j["fields"] if f["group"] == "ログ"])
        self.assertEqual(j["log"]["dir"], lu.local_dir())
        try:
            j = self.post("/api/settings", {"values": {"log_output_dir": base}}).get_json()
            self.assertEqual(j["log"]["dir"], os.path.join(base, "aimtool"))
            self.assertEqual(j["log"]["why"], "")
            self.assertTrue(os.path.isfile(os.path.join(base, "aimtool", log_names.day_log(dt.date.today()))))
            bad = os.path.join(base, "f")
            open(bad, "w").close()
            j = self.post("/api/settings", {"values": {"log_output_dir": bad}}).get_json()
            self.assertEqual(j["log"]["dir"], lu.local_dir())
            self.assertIn("書けない", j["log"]["why"])
            self.assertIn("この端末に書きます", j["message"])
        finally:
            self.post("/api/settings", {"values": {"log_output_dir": ""}})
            lu.forget_dir()

    def test_心拍は書かない(self):
        before = _read(lu.day_log_path()).count("/api/alive")
        self.c.post("/api/alive", json={}, headers={"Host": "127.0.0.1"}).close()
        self.assertEqual(_read(lu.day_log_path()).count("/api/alive"), before)


if __name__ == "__main__":
    unittest.main()
