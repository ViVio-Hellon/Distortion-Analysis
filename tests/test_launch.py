"""多重起動対策・放置対策(自動終了)・スリープ明け・確実な停止。python-web-tools と同じ決まりを確かめる。"""
import json
import os
import socket
import threading
import time
import unittest
from unittest import mock

from inspection_tool import config, idle_exit
from inspection_tool import launch_guard as lg

from .test_web import TOKEN, WebBase


def _free_port():
    with socket.socket() as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


# ==================================================================
# 自動終了の見張り
# ==================================================================
class 見張り(unittest.TestCase):
    def setUp(self):
        self.stopped = []
        self.busy = False
        idle_exit.reset()
        self.addCleanup(idle_exit.reset)

    def watch(self, **kw):
        return idle_exit.IdleWatch(lambda: self.stopped.append(1), lambda: self.busy, **kw)

    def _run(self, w, wait=3.0):
        w.start()
        self.addCleanup(w.cancel)
        deadline = time.monotonic() + wait
        while time.monotonic() < deadline and not self.stopped:
            time.sleep(0.01)

    # --- 裏に回った画面 ---
    def test_裏に回った画面は心拍が途切れても落とさない(self):
        w = self.watch(idle_sec=0.0)
        w.beat("A", visible=True)
        self.assertIsNotNone(w.overdue())
        w.hidden("A")
        self.assertIsNone(w.overdue())

    def test_裏の画面の業務の要求は表にしない(self):
        w = self.watch(idle_sec=0.0)
        w.hidden("A")
        w.beat("A")
        self.assertIsNone(w.overdue())

    def test_裏のまま閉じたら猶予のあとで落とす(self):
        w = self.watch(idle_sec=0.0, grace_sec=0.0)
        w.hidden("A")
        w.leaving("A")
        self.assertEqual(w.overdue(), idle_exit.CLOSED)

    def test_表に戻れば心拍でまた見る(self):
        w = self.watch(idle_sec=0.0)
        w.hidden("A")
        w.resumed("A")
        self.assertIsNotNone(w.overdue())

    def test_裏のままスリープ明けに気づいても裏のまま(self):
        w = self.watch(idle_sec=0.0)
        w.hidden("A")
        w.resumed("A", gap_sec=3600, visible=False)
        self.assertIsNone(w.overdue())

    def test_閉じた合図のあとに裏に回った合図が届いても閉じたまま(self):
        w = self.watch(idle_sec=60.0, grace_sec=0.0)
        w.beat("A", visible=True)
        w.leaving("A")
        w.hidden("A")
        self.assertEqual(w.overdue(), idle_exit.CLOSED)

    def test_番号の無い要求は猶予の長さで切れる(self):
        w = self.watch(idle_sec=60.0, grace_sec=0.0)
        w.beat("")
        w.beat("A", visible=True)
        w.leaving("A")
        self.assertEqual(w.overdue(), idle_exit.CLOSED)

    # --- 画面ごと ---
    def test_2つのうち1つを閉じても落とさない(self):
        w = self.watch(idle_sec=60.0, grace_sec=0.0)
        w.beat("A", visible=True)
        w.beat("B", visible=True)
        w.leaving("A")
        self.assertIsNone(w.overdue())
        w.leaving("B")
        self.assertEqual(w.overdue(), idle_exit.CLOSED)

    def test_閉じた画面と裏の画面なら落とさない(self):
        w = self.watch(idle_sec=0.0, grace_sec=0.0)
        w.beat("A", visible=True)
        w.hidden("B")
        w.leaving("A")
        self.assertIsNone(w.overdue())

    # --- スリープ ---
    def test_スリープから戻ったら待ち直す(self):
        w = self.watch(idle_sec=60.0, sleep_gap_sec=30.0)
        w.beat("A", visible=True)
        w._screens["A"].seen -= 3600
        self.assertIsNotNone(w.overdue(), "前提: このままだと落ちる")
        self.assertTrue(w.check_sleep(3600))
        self.assertIsNone(w.overdue(), "戻った直後は待つ")

    def test_ふつうの間隔はスリープと見なさない(self):
        w = self.watch(sleep_gap_sec=30.0)
        self.assertFalse(w.check_sleep(w.tick_sec + 1))

    def test_壁時計が追いついていなくても_経過時間で気づく(self):
        w = self.watch(idle_sec=60.0, sleep_gap_sec=30.0)
        self.assertTrue(w.check_sleep(2.0, 7200.0))     # 壁時計はまだ 2 秒
        self.assertTrue(w.check_sleep(-7200.0, 2.0))    # 時刻合わせで戻された
        self.assertFalse(w.check_sleep(2.0, 2.0))

    def test_時計を差し替えて回しても_スリープ明け_時刻合わせ_黙ったタブで終わらない(self):
        class Clock:
            mono, wall = 1000.0, 1_700_000_000.0
        fake = type("T", (), {"monotonic": staticmethod(lambda: Clock.mono),
                              "time": staticmethod(lambda: Clock.wall)})
        cases = {"壁時計が追いついていない": [(7200, 2, 1), (2, 2, 3)],
                 "時刻合わせで戻された": [(7200, -10, 1), (2, 2, 3)],
                 "表のタブが2分黙った": [(2, 2, 60)]}
        for label, script in cases.items():
            with self.subTest(label), mock.patch.object(idle_exit, "time", fake):
                stopped = threading.Event()
                w = idle_exit.IdleWatch(stopped.set, lambda: False, tick_sec=0.02)
                w.beat("A", visible=True)
                w.start()
                try:
                    for mono, wall, n in script:
                        for _ in range(n):
                            Clock.mono += mono
                            Clock.wall += wall
                            time.sleep(0.03)
                    time.sleep(0.1)
                finally:
                    w.cancel()
                self.assertFalse(stopped.is_set(), label)

    def test_既定の長さ(self):
        self.assertGreaterEqual(idle_exit.IDLE_SEC, 600.0)
        self.assertLessEqual(idle_exit.GRACE_SEC, 10.0)
        self.assertEqual(idle_exit.HEARTBEAT_MS, 20000)

    # --- 落とす・落とさない ---
    def test_1度も繋がっていなければ落とさない(self):
        self.assertIsNone(self.watch(idle_sec=0.0).overdue())

    def test_心拍があるうちは落とさない(self):
        w = self.watch(idle_sec=10.0)
        w.beat()
        self.assertIsNone(w.overdue())

    def test_心拍が途切れたら落とす(self):
        w = self.watch(idle_sec=0.0)
        w.beat()
        self.assertIsNotNone(w.overdue())

    def test_画面を移っただけで落とさない(self):
        w = self.watch(idle_sec=90.0, grace_sec=0.0)
        w.beat()
        w.leaving()                      # 古いページの pagehide
        self.assertIsNotNone(w.overdue())
        w.beat()                         # 新しいページの要求が届いた
        self.assertIsNone(w.overdue())

    def test_猶予のあいだは落とさない(self):
        w = self.watch(idle_sec=999.0, grace_sec=999.0)
        w.beat()
        w.leaving()
        self.assertIsNone(w.overdue())

    def test_処理中は落とさず_終われば落とす(self):
        self.busy = True
        w = self.watch(idle_sec=0.0, grace_sec=0.0, tick_sec=0.01)
        w.beat()
        w.start()
        self.addCleanup(w.cancel)
        time.sleep(0.15)
        self.assertEqual(self.stopped, [])
        self.busy = False
        deadline = time.monotonic() + 3
        while time.monotonic() < deadline and not self.stopped:
            time.sleep(0.02)
        self.assertEqual(self.stopped, [1])

    def test_閉じたら猶予のあとで止める(self):
        w = self.watch(idle_sec=999.0, grace_sec=0.0, tick_sec=0.01)
        w.beat("A", visible=True)
        w.leaving("A")
        self._run(w)
        self.assertEqual(self.stopped, [1])

    def test_見張りは1つ(self):
        self.assertIs(idle_exit.install(lambda: None, lambda: False),
                      idle_exit.install(lambda: None, lambda: False))


# ==================================================================
# 多重起動
# ==================================================================
class 多重起動(unittest.TestCase):
    def setUp(self):
        lg.remove_lock()
        self.addCleanup(lg.remove_lock)

    def _write(self, **kw):
        info = lg._new_info(kw.pop("port", 8733), kw.pop("token", "tok"))
        for k, v in kw.items():
            setattr(info, k, v)
        os.makedirs(os.path.dirname(lg.lock_path()), exist_ok=True)
        with open(lg.lock_path(), "w", encoding="utf-8") as f:
            json.dump(lg.asdict(info), f)
        return info

    def test_ロックは1つしか取れない(self):
        self.assertTrue(lg.try_acquire())
        self.assertFalse(lg.try_acquire(), "続けて押した2つ目は必ず外れる")
        info = lg.read_lock()
        self.assertEqual((info.pid, info.port, info.app_id), (os.getpid(), lg.STARTING_PORT, lg.app_id()))

    def test_同時に取りに行っても1つだけ(self):
        got = []
        barrier = threading.Barrier(8)

        def go():
            barrier.wait()
            got.append(lg.try_acquire())
        ts = [threading.Thread(target=go) for _ in range(8)]
        [t.start() for t in ts]
        [t.join() for t in ts]
        self.assertEqual(got.count(True), 1)

    def test_死んだロックは掃除して起動する(self):
        self._write(pid=999999)
        with mock.patch.object(lg, "is_process_alive", return_value=False):
            g = lg.check_existing()
        self.assertTrue(g.should_start)
        self.assertIsNone(lg.read_lock())
        self.assertTrue(lg.try_acquire())

    def test_同じ版なら合流する(self):
        info = self._write(pid=12345, port=8740)
        health = {"app_id": lg.app_id(), "version": config.version()}
        with mock.patch.object(lg, "is_process_alive", return_value=True), \
             mock.patch.object(lg, "probe_health", return_value=health):
            g = lg.check_existing()
        self.assertFalse(g.should_start)
        self.assertEqual(g.url, info.url)
        self.assertIsNotNone(lg.read_lock(), "合流するときはロックを残す")

    def test_別のアプリなら掃除して起動する(self):
        self._write(pid=12345)
        with mock.patch.object(lg, "is_process_alive", return_value=True), \
             mock.patch.object(lg, "probe_health", return_value={"app_id": "other"}):
            self.assertTrue(lg.check_existing().should_start)
        self.assertIsNone(lg.read_lock())

    def test_違う版は止めてから起動し直す(self):
        self._write(pid=12345, port=8740, token="old-token")
        answers = iter([{"app_id": lg.app_id(), "version": "0.0.1"}, None])
        with mock.patch.object(lg, "is_process_alive", return_value=True), \
             mock.patch.object(lg, "probe_health", side_effect=lambda *a, **k: next(answers)), \
             mock.patch.object(lg, "request_shutdown", return_value=True) as req:
            g = lg.check_existing()
        req.assert_called_once_with(8740, "old-token")
        self.assertTrue(g.should_start)
        self.assertIsNone(lg.read_lock())

    def test_違う版が処理中なら止めずに合流する(self):
        self._write(pid=12345, port=8740)
        with mock.patch.object(lg, "is_process_alive", return_value=True), \
             mock.patch.object(lg, "probe_health", return_value={"app_id": lg.app_id(), "version": "0.0.1"}), \
             mock.patch.object(lg, "request_shutdown", return_value=False):
            g = lg.check_existing()
        self.assertFalse(g.should_start)
        self.assertIsNotNone(lg.read_lock())

    def test_起動中の1つ目を待って合流する(self):
        self.assertTrue(lg.try_acquire())          # 1 つ目(まだポート 0)

        def ready():
            time.sleep(0.5)
            lg.write_lock(8741, "tok")
        threading.Thread(target=ready).start()
        with mock.patch.object(lg, "is_process_alive", return_value=True):
            g = lg.check_existing()
        self.assertFalse(g.should_start)
        self.assertEqual(g.url, "http://127.0.0.1:8741/")

    def test_起動中のまま立ち上がらなければ引き継ぐ(self):
        self.assertTrue(lg.try_acquire())
        with mock.patch.object(lg, "is_process_alive", return_value=True), \
             mock.patch.object(lg, "STARTING_WAIT_SEC", 0.5):
            self.assertTrue(lg.check_existing().should_start)
        self.assertIsNone(lg.read_lock())

    def test_壊れたロックは書いている途中なら待ち_古ければ掃除する(self):
        os.makedirs(os.path.dirname(lg.lock_path()), exist_ok=True)
        with open(lg.lock_path(), "w") as f:
            f.write("{")
        self.assertTrue(lg.check_existing().should_start)
        self.assertTrue(os.path.exists(lg.lock_path()), "書いている途中かもしれないので消さない")
        old = time.time() - 60
        os.utime(lg.lock_path(), (old, old))
        lg.check_existing()
        self.assertFalse(os.path.exists(lg.lock_path()))

    def test_他人のロックは消さない(self):
        self._write(pid=12345)
        self.assertFalse(lg.remove_lock(owner_pid=os.getpid()))
        self.assertIsNotNone(lg.read_lock())
        self.assertTrue(lg.remove_lock(owner_pid=12345))

    def test_読んだあとに替わったロックは消さない(self):
        first = self._write(pid=12345)
        self._write(pid=23456)
        self.assertFalse(lg.remove_lock(expect=first))
        self.assertEqual(lg.read_lock().pid, 23456)

    def test_使われているポートは飛ばす(self):
        with socket.socket() as s:
            s.bind(("127.0.0.1", 0))
            s.listen()
            busy = s.getsockname()[1]
            with mock.patch.object(lg, "base_port", return_value=busy):
                self.assertNotEqual(lg.pick_port(), busy)
                self.assertFalse(lg.is_port_free(busy))

    def test_自分のプロセスは生きている(self):
        self.assertTrue(lg.is_process_alive(os.getpid()))
        self.assertFalse(lg.is_process_alive(0))


# ==================================================================
# 停止(残った接続まで閉じる・止まらなければ落とす)
# ==================================================================
class 停止(unittest.TestCase):
    def _server(self):
        import start_app
        from app import create_app
        port = _free_port()
        srv = start_app.AppServer(create_app(TOKEN), "127.0.0.1", port)
        thread = srv.run_in_background()
        deadline = time.monotonic() + 10
        while time.monotonic() < deadline and lg.probe_health(port, timeout=0.3) is None:
            time.sleep(0.05)
        return srv, thread, port

    def test_接続を張ったままでも止まる(self):
        srv, thread, port = self._server()
        held = []
        for _ in range(3):
            sock = socket.create_connection(("127.0.0.1", port), timeout=3)
            sock.sendall(b"GET /api/health HTTP/1.1\r\nHost: 127.0.0.1\r\nConnection: keep-alive\r\n\r\n")
            sock.recv(4096)
            held.append(sock)
        self.addCleanup(lambda: [s.close() for s in held])
        srv.stop()
        thread.join(timeout=10)
        self.assertFalse(thread.is_alive(), "keep-alive の接続が残ると受付の輪が終わらない")

    def test_2回止めても安全(self):
        srv, thread, _port = self._server()
        self.assertFalse(srv.stop_requested)
        srv.stop()
        srv.stop()
        thread.join(timeout=10)
        self.assertTrue(srv.stop_requested)
        self.assertFalse(thread.is_alive())

    def test_上限を過ぎたら落とす(self):
        import start_app
        srv = mock.Mock(stop_requested=True)
        thread = mock.Mock()
        thread.is_alive.return_value = True
        with mock.patch.object(start_app, "_hard_exit") as hard, mock.patch.object(start_app, "EXIT_WAIT_SEC", 0.01):
            start_app._hold_until_stopped(srv, thread)
        hard.assert_called_once()

    def test_終わったなら落とさない(self):
        import start_app
        srv = mock.Mock(stop_requested=True)
        thread = mock.Mock()
        thread.is_alive.side_effect = [True, False]
        with mock.patch.object(start_app, "_hard_exit") as hard, mock.patch.object(start_app, "EXIT_WAIT_SEC", 0.01):
            start_app._hold_until_stopped(srv, thread)
        hard.assert_not_called()


# ==================================================================
# 画面との口(/api/alive・/api/shutdown)
# ==================================================================
class 心拍と終了(WebBase):
    def setUp(self):
        idle_exit.reset()
        self.addCleanup(idle_exit.reset)
        self.w = idle_exit.IdleWatch(lambda: None, lambda: False, idle_sec=0.0, grace_sec=0.0)
        idle_exit._watch = self.w

    def alive(self, body, token=None):
        h = {"Host": "127.0.0.1"}
        if token is not None:
            h["X-Tool-Token"] = token
        r = self.c.post("/api/alive", data=json.dumps(body), headers=h, content_type="text/plain")
        try:
            return r.status_code, r.get_json()
        finally:
            r.close()

    def test_トークンなしで通る(self):
        st, j = self.alive({"screen_id": "A"})
        self.assertEqual((st, j["watching"]), (200, True))
        self.assertIn("A", self.w._screens)

    def test_古いトークンを知らせる(self):
        self.assertTrue(self.alive({}, TOKEN)[1]["token_ok"])
        self.assertFalse(self.alive({}, "前の起動のトークン")[1]["token_ok"])

    def test_裏_戻り_閉じた合図が届く(self):
        self.alive({"screen_id": "A", "visible": False})
        self.assertTrue(self.w._screens["A"].hidden)
        self.alive({"screen_id": "A", "resumed": True, "visible": True, "gap_ms": 3600000})
        self.assertFalse(self.w._screens["A"].hidden)
        self.alive({"screen_id": "A", "leaving": True})
        self.assertIsNotNone(self.w._screens["A"].leaving_at)
        self.assertEqual(self.w.overdue(), idle_exit.CLOSED)

    def test_業務の要求も在席の合図(self):
        self.alive({"screen_id": "A", "leaving": True})
        r = self.c.get("/api/lots", headers={"X-Tool-Token": TOKEN, "Host": "127.0.0.1", "X-Screen-Id": "A"})
        r.close()
        self.assertIsNone(self.w._screens["A"].leaving_at, "画面を移った直後の要求で取り消す")

    def test_起動確認は在席の合図にしない(self):
        r = self.c.get("/api/health", headers={"Host": "127.0.0.1"})
        r.close()
        self.assertEqual(self.w._screens, {})

    def test_処理中なら終了を断り_forceなら受ける(self):
        pres = self.c.application.config["PRESENCE"]
        with pres.lock:
            pres.busy += 1                       # ほかの要求が処理中
        try:
            r = self.post("/api/shutdown")
            self.assertEqual((r.status_code, r.get_json()["error"]["code"]), (409, "busy"))
            r = self.post("/api/shutdown", {"force": True})
            self.assertEqual(r.status_code, 200)
        finally:
            with pres.lock:
                pres.busy -= 1
        r = self.post("/api/shutdown")
        self.assertEqual(r.status_code, 200)

    def test_画面に番号と心拍の間隔が入る(self):
        html = self._text("/lots")
        self.assertIn('screenId: "', html)
        self.assertIn(f"aliveMs: {idle_exit.HEARTBEAT_MS}", html)


if __name__ == "__main__":
    unittest.main()
