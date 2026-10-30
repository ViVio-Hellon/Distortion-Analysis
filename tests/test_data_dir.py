"""データフォルダはツールのフォルダの外。前の版の data/ は初回に写す(利用者の指示)。"""
import os
import tempfile
import unittest
from unittest import mock

from inspection_tool import config
from inspection_tool import launch_guard as lg


class 置き場所(unittest.TestCase):
    def test_WindowsではLOCALAPPDATAの下(self):
        with mock.patch.dict(os.environ, {"LOCALAPPDATA": r"C:\Users\NLM\AppData\Local"}):
            self.assertEqual(config.default_data_dir(), os.path.join(r"C:\Users\NLM\AppData\Local", "AIM検査データツール"))

    def test_ツールのフォルダの中ではない(self):
        with mock.patch.dict(os.environ, {"LOCALAPPDATA": tempfile.gettempdir()}):
            self.assertFalse(config.default_data_dir().startswith(config.BASE_DIR))


class 前の版から写す(unittest.TestCase):
    def setUp(self):
        self.src = tempfile.mkdtemp()
        self.dst = tempfile.mkdtemp()
        env = mock.patch.dict(os.environ, {"INSPECTION_TOOL_DATA_DIR": self.dst})
        env.start()
        self.addCleanup(env.stop)

    def put(self, *parts, text="x"):
        p = os.path.join(self.src, *parts)
        os.makedirs(os.path.dirname(p), exist_ok=True)
        with open(p, "w", encoding="utf-8") as f:
            f.write(text)

    def test_DB_設定_ログを写しロックと一時ファイルは写さない(self):
        self.put("inspection.db", text="db")
        self.put("settings.json", text="{}")
        self.put("logs", "app.log")
        self.put("runtime", "app.lock")
        self.put("cache", "shikake", "SIKAHIKI.sqlite3")
        self.assertEqual(config.migrate_legacy(self.src), self.src)
        self.assertEqual(open(os.path.join(self.dst, "inspection.db"), encoding="utf-8").read(), "db")
        self.assertTrue(os.path.exists(os.path.join(self.dst, "logs", "app.log")))
        self.assertFalse(os.path.exists(os.path.join(self.dst, "runtime")))
        self.assertFalse(os.path.exists(os.path.join(self.dst, "cache")))
        self.assertTrue(os.path.exists(os.path.join(self.dst, config.MIGRATED_MARK)))
        self.assertTrue(os.path.exists(os.path.join(self.src, "inspection.db")), "元は消さない")

    def test_新しいほうにDBがあれば上書きしない(self):
        self.put("inspection.db", text="old")
        with open(os.path.join(self.dst, "inspection.db"), "w", encoding="utf-8") as f:
            f.write("new")
        self.assertIsNone(config.migrate_legacy(self.src))
        self.assertEqual(open(os.path.join(self.dst, "inspection.db"), encoding="utf-8").read(), "new")

    def test_前の版のデータが無ければ何もしない(self):
        self.assertIsNone(config.migrate_legacy(self.src))
        self.assertIsNone(config.migrate_legacy(os.path.join(self.src, "なし")))


class 前の置き場所で動いている版を止める(unittest.TestCase):
    def setUp(self):
        self.old = os.path.join(tempfile.mkdtemp(), "runtime", "app.lock")
        os.makedirs(os.path.dirname(self.old))
        p = mock.patch.object(lg, "legacy_lock_path", return_value=self.old)
        p.start()
        self.addCleanup(p.stop)

    def _write(self):
        import json
        info = lg._new_info(8740, "old-token")
        info.pid = 4321
        with open(self.old, "w", encoding="utf-8") as f:
            json.dump(lg.asdict(info), f)

    def test_無ければそのまま起動(self):
        self.assertTrue(lg.stop_legacy().should_start)

    def test_動いていれば終了を頼んでから起動(self):
        self._write()
        answers = iter([{"app_id": lg.app_id(), "version": "1.1.0"}, None])
        with mock.patch.object(lg, "is_process_alive", return_value=True), \
             mock.patch.object(lg, "probe_health", side_effect=lambda *a, **k: next(answers)), \
             mock.patch.object(lg, "request_shutdown", return_value=True) as req:
            self.assertTrue(lg.stop_legacy().should_start)
        req.assert_called_once_with(8740, "old-token")

    def test_処理中で止められなければ合流(self):
        self._write()
        with mock.patch.object(lg, "is_process_alive", return_value=True), \
             mock.patch.object(lg, "probe_health", return_value={"app_id": lg.app_id()}), \
             mock.patch.object(lg, "request_shutdown", return_value=False):
            g = lg.stop_legacy()
        self.assertFalse(g.should_start)
        self.assertEqual(g.url, "http://127.0.0.1:8740/")


if __name__ == "__main__":
    unittest.main()
