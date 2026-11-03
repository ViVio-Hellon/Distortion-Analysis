"""オフライン(届かない共有フォルダ)で画面が止まらないこと。"""
import os
import threading
import time
import unittest
from unittest import mock

from inspection_tool import reach, settings

from .test_web import LOT, WebBase


class 根元と見切り(unittest.TestCase):
    def setUp(self):
        reach.forget()
        self.addCleanup(reach.forget)

    def test_確かめる所(self):
        self.assertEqual(reach.root_of(r"\\NLM-LANDISK\disk1\Data\117"), r"\\NLM-LANDISK\disk1")
        self.assertEqual(reach.root_of("//srv/share/x"), r"\\srv\share")
        self.assertEqual(reach.root_of("/tmp/まだ無い保存先"), "/")

    def test_届くフォルダ(self):
        self.assertTrue(reach.reachable(os.path.dirname(__file__)))
        self.assertFalse(reach.reachable(""))

    def test_止まる共有は時間で見切り_重ねて確かめない(self):
        calls = []
        release = threading.Event()

        def slow_isdir(p):
            calls.append(p)
            release.wait(5)
            return True
        with mock.patch.object(reach.os.path, "isdir", side_effect=slow_isdir):
            t0 = time.monotonic()
            self.assertFalse(reach.reachable(r"\\NLM-LANDISK\disk1\Data", timeout=0.3))
            self.assertLess(time.monotonic() - t0, 1.0)
            t0 = time.monotonic()
            self.assertFalse(reach.reachable(r"\\NLM-LANDISK\disk1\Data\117", timeout=0.3))
            self.assertLess(time.monotonic() - t0, 0.2, "見切った結果を覚えていて、すぐ返す")
            self.assertEqual(len(calls), 1, "止まっている間は同じ所を重ねて確かめない")
            release.set()
            time.sleep(0.1)
        reach.forget()


class 画面が止まらない(WebBase):
    def setUp(self):
        reach.forget()
        self.addCleanup(reach.forget)

    def test_NASに届かなければすぐ断り_設定は読める(self):
        release = threading.Event()
        real = os.path.isdir
        unc = r"\\NLM-LANDISK\disk1\Data"
        real_get = settings.get

        def isdir(p):
            if str(p) == r"\\NLM-LANDISK\disk1":
                release.wait(10)                          # 届かない NAS(Windows は数十秒待つ)
                return False
            return real(p)
        self.addCleanup(release.set)
        with mock.patch.object(reach.os.path, "isdir", side_effect=isdir), \
             mock.patch.object(settings, "get", side_effect=lambda k: unc if k == "nas_data_dir" else real_get(k)):
            results = []

            def call():
                t0 = time.monotonic()
                r = self.get("/api/lots", test=0)
                results.append((r.status_code, time.monotonic() - t0, r.get_json()["error"]["message"]))
                r.close()
            ts = [threading.Thread(target=call) for _ in range(10)]   # 何度も開き直した
            [t.start() for t in ts]
            [t.join(15) for t in ts]
            self.assertEqual(len(results), 10)
            self.assertTrue(all(st == 503 for st, _s, _m in results))
            self.assertLess(max(sec for _st, sec, _m in results), reach.TIMEOUT_SEC + 1.5)
            self.assertIn("届きません", results[0][2])
            t0 = time.monotonic()
            r = self.get("/api/settings")
            self.assertEqual(r.status_code, 200)
            self.assertLess(time.monotonic() - t0, 1.0)
            self.assertTrue(r.get_json()["fields"])
            r.close()


if __name__ == "__main__":
    unittest.main()
