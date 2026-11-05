"""stop.bat(process_manager)。このツールだけを止め、プロセスが消えるまで確かめる。"""
import os
import signal
import subprocess
import sys
import threading
import time
import unittest
from unittest import mock

import process_manager as pm
from inspection_tool import launch_guard as lg

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))


def _start_tool():
    """本物のツールを --no-browser で立てて、ロックにポートが入るまで待つ。"""
    proc = subprocess.Popen([sys.executable, os.path.join(ROOT, "start_app.py"), "--no-browser"],
                            cwd=ROOT, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    # 終わったら回収する(回収しないと Linux ではゾンビとして残り、生きているように見える)
    threading.Thread(target=proc.wait, daemon=True).start()
    deadline = time.monotonic() + 20
    while time.monotonic() < deadline:
        info = lg.read_lock()
        if info and info.pid == proc.pid and info.port and lg.probe_health(info.port, timeout=0.3):
            return proc, info
        time.sleep(0.1)
    proc.kill()
    raise AssertionError("ツールが立ち上がりませんでした")


@unittest.skipIf(os.name == "nt", "Linux のプロセスで確かめる")
class 本物のツールを止める(unittest.TestCase):
    def setUp(self):
        if not lg.is_port_free(lg.base_port()):
            self.skipTest("既定のポートを別のツールが使っています(そちらに合流してしまう)")
        lg.remove_lock()
        self.proc, self.info = _start_tool()

    def tearDown(self):
        if self.proc.poll() is None:
            self.proc.kill()
            self.proc.wait(5)
        lg.remove_lock()

    def test_頼んで止め_プロセスが消えるまで見る(self):
        r = pm.stop()
        self.assertTrue(r.stopped, r.message)
        self.assertEqual(r.method, "graceful")
        self.assertIsNotNone(self.proc.wait(5))
        self.assertIsNone(lg.read_lock())
        self.assertEqual(pm.main([]), 0, "止まったあとは「起動していません」で 0")

    def test_応答しなければPIDで_forceなら強制終了(self):
        os.kill(self.proc.pid, signal.SIGSTOP)          # 固まって応答しない
        with mock.patch.object(pm, "FORCE_WAIT_SEC", 1.0), mock.patch.object(lg, "HEALTH_TIMEOUT_SEC", 0.3):
            r = pm.stop()
            self.assertFalse(r.stopped)
            self.assertIn("--force", r.message)
            r = pm.stop(force=True)
        self.assertTrue(r.stopped, r.message)
        self.assertEqual(r.method, "sigkill")
        self.assertIsNone(lg.read_lock())

    def test_状態を見るだけ(self):
        self.assertEqual(pm.status()["_lock"]["pid"], self.proc.pid)


class 止めない場面(unittest.TestCase):
    def setUp(self):
        lg.remove_lock()
        self.addCleanup(lg.remove_lock)

    def _lock(self, pid):
        lg.write_lock(8799, "tok")
        info = lg.read_lock()
        info.pid = pid
        import json
        with open(lg.lock_path(), "w", encoding="utf-8") as f:
            json.dump(lg.asdict(info), f)
        return info

    def test_処理中なら止めずに2(self):
        self._lock(12345)
        with mock.patch.object(lg, "probe_health", return_value={"app_id": lg.app_id()}), \
             mock.patch.object(pm, "_request_shutdown", return_value={"ok": False, "busy": True, "message": "処理中"}):
            self.assertEqual(pm.main([]), 2)
        self.assertIsNotNone(lg.read_lock())

    def test_使い回されたPIDは止めずにロックだけ片付ける(self):
        self._lock(12345)
        with mock.patch.object(lg, "probe_health", return_value=None), \
             mock.patch.object(lg, "is_process_alive", return_value=True), \
             mock.patch.object(lg, "process_command_line", return_value="python other_app.py"), \
             mock.patch.object(pm.os, "kill") as kill:
            r = pm.stop(force=True)
        kill.assert_not_called()                       # 番号を使い回した別のプログラムは止めない
        self.assertTrue(r.stopped)                     # 残ったロックは片付ける(次の起動・stop.bat で詰まらない)
        self.assertIsNone(lg.read_lock())
        self.assertIn("Start.vbs", r.message)

    def test_ほかのツールのstart_appは止めない(self):
        self._lock(12345)
        with mock.patch.object(lg, "probe_health", return_value=None), \
             mock.patch.object(lg, "is_process_alive", return_value=True), \
             mock.patch.object(lg, "process_command_line", return_value=r"python C:\tools\other\start_app.py"), \
             mock.patch.object(pm.os, "kill") as kill:
            pm.stop(force=True)
        kill.assert_not_called()

    def test_居ないプロセスのロックは片付ける(self):
        self._lock(999999)
        with mock.patch.object(lg, "probe_health", return_value=None), \
             mock.patch.object(lg, "is_process_alive", return_value=False):
            r = pm.stop()
        self.assertTrue(r.stopped)
        self.assertIsNone(lg.read_lock())


class stop_bat(unittest.TestCase):
    def test_CP932とCRLFで_process_managerを呼ぶ(self):
        raw = open(os.path.join(ROOT, "stop.bat"), "rb").read()
        text = raw.decode("cp932")
        self.assertNotIn("\n", text.replace("\r\n", ""), "改行は CRLF")
        self.assertIn("python process_manager.py %*", text)
        self.assertIn("chcp 932", text)


if __name__ == "__main__":
    unittest.main()
