"""デスクトップ版: ポートを使わない bridge.py・ブラウザ版との同時起動の防止・stop.bat。"""
import json
import os
import subprocess
import sys
import tempfile
import textwrap
import time
import unittest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# ソケットを開こうとしたら落ちるようにする(ポートを使っていないことの確かめ)
NO_SOCKET = textwrap.dedent("""
    import socket
    class _NoSocket(socket.socket):
        def __init__(self, *a, **k):
            raise RuntimeError("ソケットは使わない約束")
    socket.socket = _NoSocket
""")

HOLD = textwrap.dedent("""
    import sys, time
    sys.path.insert(0, {root!r})
    from inspection_tool import instance_lock as il
    assert il.acquire(sys.argv[1])
    print("held", flush=True)
    time.sleep(60)
""")


def _env(data_dir, extra_path=None):
    env = dict(os.environ, INSPECTION_TOOL_DATA_DIR=data_dir, PYTHONIOENCODING="utf-8", AIM_TOOL_NO_DIALOG="1")
    if extra_path:
        env["PYTHONPATH"] = extra_path + os.pathsep + env.get("PYTHONPATH", "")
    return env


class _Base(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.data = os.path.join(self.tmp.name, "data")
        os.makedirs(self.data)

    def hold(self, kind):
        """別のプロセスに錠を握らせる(外枠 exe の代わり)。"""
        p = subprocess.Popen([sys.executable, "-c", HOLD.format(root=ROOT), kind], env=_env(self.data),
                             stdout=subprocess.PIPE, text=True)
        self.addCleanup(lambda: (p.kill(), p.wait(5)))
        self.assertEqual(p.stdout.readline().strip(), "held")
        return p


class 同時起動の錠(_Base):
    def test_握っているプロセスが終われば外れる(self):
        p = self.hold("desktop")
        code = ("import sys;sys.path.insert(0,%r);from inspection_tool import instance_lock as il;"
                "print(il.holder())" % ROOT)
        out = subprocess.run([sys.executable, "-c", code], env=_env(self.data), capture_output=True, text=True, encoding="utf-8").stdout
        self.assertIn("'kind': 'desktop'", out)
        p.kill()
        p.wait(5)
        out = subprocess.run([sys.executable, "-c", code], env=_env(self.data), capture_output=True, text=True, encoding="utf-8").stdout
        self.assertEqual(out.strip(), "None", "落ちたら OS が錠を外す(PID の使い回しに左右されない)")

    def test_デスクトップ版が動いていればブラウザ版は起動しない(self):
        self.hold("desktop")
        r = subprocess.run([sys.executable, os.path.join(ROOT, "start_app.py"), "--no-browser"], env=_env(self.data),
                           capture_output=True, text=True, encoding="utf-8", timeout=60)
        self.assertEqual(r.returncode, 0)
        self.assertIn("デスクトップ版が動いています", r.stdout)
        self.assertFalse(os.path.exists(os.path.join(self.data, "runtime", "app.lock")), "待ち受けのロックも残さない")


class ポートを使わない入口(_Base):
    def start_bridge(self):
        sc = os.path.join(self.tmp.name, "nosock")
        os.makedirs(sc)
        with open(os.path.join(sc, "sitecustomize.py"), "w", encoding="utf-8") as f:
            f.write(NO_SOCKET)
        env = _env(self.data, sc)
        env["AIM_TOOL_TOKEN"] = "tok-123"
        p = subprocess.Popen([sys.executable, os.path.join(ROOT, "bridge.py")], env=env, stdin=subprocess.PIPE,
                             stdout=subprocess.PIPE, stderr=subprocess.DEVNULL)
        self.addCleanup(lambda: (p.kill(), p.wait(5)))
        self.p = p
        head = self.read()
        self.assertEqual(head[0].get("event"), "started", head)
        return p

    def read(self):
        line = self.p.stdout.readline()
        head = json.loads(line)
        body = self.p.stdout.read(head.get("len", 0)) if head.get("len") else b""
        return head, body

    def call(self, i, method, path, body=b"", host="app.localhost", token="tok-123"):
        headers = [["Host", host], ["Content-Type", "application/json"]]
        if token:
            headers.append(["X-Tool-Token", token])
        head = {"id": i, "method": method, "path": path, "query": "", "headers": headers, "len": len(body)}
        self.p.stdin.write(json.dumps(head).encode() + b"\n" + body)
        self.p.stdin.flush()
        while True:
            h, b = self.read()
            if h.get("id") == i:
                return h, b

    def test_画面と操作と終了がソケットなしで通る(self):
        self.start_bridge()
        h, b = self.call(1, "GET", "/")
        if h["status"] in (301, 302):                 # 最初の画面へ移る(外枠が移り先をたどる)
            from urllib.parse import urlsplit
            h, b = self.call(11, "GET", urlsplit(dict(h["headers"])["Location"]).path)
        self.assertEqual(h["status"], 200)
        self.assertIn("AIM", b.decode("utf-8"))
        self.assertIn("__TAURI__", b.decode("utf-8"), "デスクトップ版の別窓の仕掛けが入っている")
        h, b = self.call(2, "GET", "/static/js/app.js")
        self.assertEqual(h["status"], 200)
        self.assertIn("javascript", dict(h["headers"])["Content-Type"])
        h, b = self.call(3, "GET", "/api/health")
        self.assertEqual(json.loads(b)["ready"], True)
        h, _ = self.call(4, "GET", "/api/settings", token="")
        self.assertEqual(h["status"], 401, "トークンの守りは生きている")
        h, _ = self.call(5, "GET", "/", host="evil.example")
        self.assertEqual(h["status"], 403, "Host の守りも生きている")
        h, _ = self.call(6, "POST", "/api/shutdown", b"{}")
        self.assertEqual(h["status"], 200)
        ev, _ = self.read()
        self.assertEqual(ev.get("event"), "quit")
        self.p.stdin.close()
        self.assertEqual(self.p.wait(15), 0, "標準入力が閉じたら終わる")

    def test_stop_batの印で止まる(self):
        self.start_bridge()
        self.hold("desktop")
        import process_manager as pm
        os.environ["INSPECTION_TOOL_DATA_DIR"], old = self.data, os.environ["INSPECTION_TOOL_DATA_DIR"]
        self.addCleanup(os.environ.__setitem__, "INSPECTION_TOOL_DATA_DIR", old)
        stop = os.path.join(self.data, "runtime", "desktop_stop.request")
        with open(stop, "w") as f:
            f.write("x")
        deadline = time.monotonic() + 10
        ev = {}
        while time.monotonic() < deadline:
            ev, _ = self.read()
            if ev.get("event") == "quit":
                break
        self.assertEqual(ev.get("event"), "quit")
        self.assertTrue(callable(pm.stop_desktop))



class 版のそろい(unittest.TestCase):
    def test_app_json_tauri_conf_Cargo_tomlの版が同じ(self):
        import re
        with open(os.path.join(ROOT, "config", "app.json"), encoding="utf-8") as f:
            app = json.load(f)["version"]
        with open(os.path.join(ROOT, "src-tauri", "tauri.conf.json"), encoding="utf-8") as f:
            conf = json.load(f)["version"]
        with open(os.path.join(ROOT, "src-tauri", "Cargo.toml"), encoding="utf-8") as f:
            cargo = re.search(r'^version = "([^"]+)"', f.read(), re.M).group(1)
        self.assertEqual({app, conf, cargo}, {app}, "版は3か所で同じにする")


if __name__ == "__main__":
    unittest.main()
