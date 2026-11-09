#!/usr/bin/env python3
"""デスクトップ版(exe)を本当に起動して確かめる(GitHub Actions の Windows でも流す)。

確かめること:
    1. 窓の画面(WebView)が Python から届き、画面が API を呼んでいる(動作ログに「開始:」が出る)
    2. **どのプロセスもポートで待ち受けていない**(exe・Python・WebView の子)
    3. 2つ目の exe はすぐ終わる。1つ目は動いたまま
    4. デスクトップ版が動いている間、ブラウザ版(start_app.py)は「デスクトップ版が動いています」で止まる
    5. stop.bat(process_manager)で止めると、exe も Python も残らない

使い方:
    python scripts/desktop_smoke.py --exe src-tauri/target/release/AimInspectionTool(.exe)
    (Linux では画面が要る。例: xvfb-run -a python scripts/desktop_smoke.py --exe ...)

作業用のデータフォルダは一時フォルダに作る。本番のデータは触らない。
"""
from __future__ import annotations

import argparse
import os
import subprocess
import sys
import tempfile
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
WINDOWS = os.name == "nt"


def children(pid: int) -> list[int]:
    """pid の子孫(孫も)。

    **親より先に生まれたプロセスは子として数えない。** Windows は終わったプロセスの番号を
    使い回し、子の側の「親の番号」は書き換えない。親が先に終わった無関係なプロセス
    (CI では exe を組み立てたときの vctip)の「親の番号」が、たまたまこの exe の子孫の
    番号と同じになると、子孫に見えてしまう(「止めても残ったプロセスがあります: [vctip]」で落ちた)。
    """
    if WINDOWS:
        out = subprocess.run(
            ["powershell", "-NoProfile", "-Command",
             "Get-CimInstance Win32_Process | ForEach-Object"
             " { \"$($_.ProcessId) $($_.ParentProcessId) $($_.CreationDate.Ticks)\" }"],
            capture_output=True, text=True).stdout
        rows = []
        for line in out.splitlines():
            cols = line.split()
            if len(cols) >= 2 and all(c.isdigit() for c in cols[:2]):
                born = int(cols[2]) if len(cols) > 2 and cols[2].isdigit() else 0
                rows.append((int(cols[0]), int(cols[1]), born))
    else:
        rows = []
        for name in os.listdir("/proc"):
            if name.isdigit():
                try:
                    fields = Path(f"/proc/{name}/stat").read_text().rsplit(")", 1)[1].split()
                    rows.append((int(name), int(fields[1]), int(fields[19])))
                except (OSError, ValueError, IndexError):
                    pass
    born_at = {child: born for child, _, born in rows}
    found, frontier = [], [pid]
    while frontier:
        parent = frontier.pop()
        for child, ppid, born in rows:
            if ppid == parent and child not in found and born >= born_at.get(parent, 0):
                found.append(child)
                frontier.append(child)
    return found


def listening_ports(pids: set[int]) -> dict[int, list[int]]:
    """その pid たちが待ち受けている TCP ポート。"""
    result: dict[int, list[int]] = {}
    if WINDOWS:
        out = subprocess.run(["netstat", "-ano", "-p", "TCP"], capture_output=True, text=True).stdout
        out += subprocess.run(["netstat", "-ano", "-p", "TCPv6"], capture_output=True, text=True).stdout
        for line in out.splitlines():
            cols = line.split()
            if len(cols) >= 5 and cols[3].upper() == "LISTENING" and cols[4].isdigit():
                pid = int(cols[4])
                if pid in pids:
                    result.setdefault(pid, []).append(int(cols[1].rsplit(":", 1)[1]))
        return result
    inodes: dict[str, int] = {}
    for name in ("/proc/net/tcp", "/proc/net/tcp6"):
        if os.path.exists(name):
            for line in Path(name).read_text().splitlines()[1:]:
                cols = line.split()
                if cols[3] == "0A":
                    inodes[cols[9]] = int(cols[1].split(":")[1], 16)
    for pid in pids:
        try:
            fds = os.listdir(f"/proc/{pid}/fd")
        except OSError:
            continue
        for fd in fds:
            try:
                target = os.readlink(f"/proc/{pid}/fd/{fd}")
            except OSError:
                continue
            if target.startswith("socket:[") and target[8:-1] in inodes:
                result.setdefault(pid, []).append(inodes[target[8:-1]])
    return result


def alive(pid: int) -> bool:
    if WINDOWS:
        out = subprocess.run(["tasklist", "/FI", f"PID eq {pid}", "/NH"], capture_output=True, text=True).stdout
        return str(pid) in out
    return os.path.exists(f"/proc/{pid}")


def log_text(data: Path) -> str:
    out = []
    for p in data.rglob("*.log"):
        try:
            out.append(p.read_text(encoding="utf-8", errors="replace"))
        except OSError:
            pass
    return "\n".join(out)


def fail(msg: str) -> int:
    print("NG:", msg)
    return 1


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--exe", required=True)
    ap.add_argument("--wait", type=float, default=90.0)
    args = ap.parse_args()
    exe = str(Path(args.exe).resolve())
    data = Path(tempfile.mkdtemp(prefix="aim_smoke_"))
    env = dict(os.environ, INSPECTION_TOOL_DATA_DIR=str(data), AIM_TOOL_ROOT=str(ROOT),
               AIM_TOOL_PYTHON=sys.executable, PYTHONIOENCODING="utf-8",
               AIM_TOOL_NO_DIALOG="1")          # ブラウザ版の知らせの窓(MessageBox)を出さない
    first = subprocess.Popen([exe], env=env)
    try:
        # 1. 画面が届き、画面が API を呼ぶまで待つ
        deadline = time.monotonic() + args.wait
        while time.monotonic() < deadline and "開始:" not in log_text(data):
            if first.poll() is not None:
                return fail(f"exe がすぐ終わりました(戻り値 {first.returncode})\n{log_text(data)[-2000:]}")
            time.sleep(0.5)
        if "開始:" not in log_text(data):
            return fail("画面が API を呼びませんでした(WebView → Rust → Python が通っていない)\n" + log_text(data)[-3000:])
        print("OK 1: 画面が Python から届き、API が通った")

        # 2. ポートで待ち受けていない
        pids = {first.pid, *children(first.pid)}
        ports = listening_ports(pids)
        if ports:
            return fail(f"待ち受けているプロセスがあります: {ports}")
        print(f"OK 2: 待ち受けなし(見たプロセス {len(pids)} 個)")

        # 3. 2つ目の exe はすぐ終わる
        second = subprocess.run([exe], env=env, timeout=60)
        if second.returncode != 0 or first.poll() is not None:
            return fail(f"2つ目: 戻り値 {second.returncode} / 1つ目が終わった: {first.poll() is not None}")
        print("OK 3: 2つ目の exe はすぐ終わり、1つ目は動いたまま")

        # 4. ブラウザ版は止まる
        br = subprocess.run([sys.executable, str(ROOT / "start_app.py"), "--no-browser"], env=env,
                            capture_output=True, text=True, encoding="utf-8", timeout=60)
        if "デスクトップ版が動いています" not in br.stdout:
            return fail("ブラウザ版が止まりませんでした: " + br.stdout[-500:] + br.stderr[-500:])
        print("OK 4: デスクトップ版が動いている間、ブラウザ版は起動しない")

        # 5. stop.bat で止まる
        kids = set(children(first.pid))
        st = subprocess.run([sys.executable, str(ROOT / "process_manager.py")], env=env, capture_output=True,
                            text=True, encoding="utf-8", timeout=60)
        try:
            first.wait(20)
        except subprocess.TimeoutExpired:
            return fail("stop.bat で exe が終わりません: " + st.stdout)
        deadline = time.monotonic() + 15          # WebView の子は少し遅れて終わる
        left = [p for p in kids if alive(p)]
        while left and time.monotonic() < deadline:
            time.sleep(0.5)
            left = [p for p in kids if alive(p)]
        if left:
            return fail(f"止めても残ったプロセスがあります: {left}")
        print("OK 5: stop.bat で exe も Python も終わった:", st.stdout.strip())
        deadline = time.monotonic() + 10
        while "終了: デスクトップ版" not in log_text(data) and time.monotonic() < deadline:
            time.sleep(0.5)
        if "終了: デスクトップ版" not in log_text(data):
            return fail("デスクトップ版の Python が終わりの記録を書かずに終わりました")
        print("OK 5b: デスクトップ版の Python は終わりを記録してから終わった")

        # 6. ブラウザ版が先に動いていれば、exe は Python を起こさずに終わる
        served = log_text(data).count("外枠からの要求を受け付けます")
        br = subprocess.Popen([sys.executable, str(ROOT / "start_app.py"), "--no-browser"], env=env,
                              stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        try:
            lock = data / "runtime" / "app.lock"
            deadline = time.monotonic() + 30
            while time.monotonic() < deadline and '"port": 0' in (lock.read_text("utf-8") if lock.exists() else '"port": 0'):
                time.sleep(0.3)
            r = subprocess.run([exe], env=env, timeout=60)
            if log_text(data).count("外枠からの要求を受け付けます") != served or br.poll() is not None:
                return fail("ブラウザ版が動いているのに、デスクトップ版が動き出しました")
            print(f"OK 6: ブラウザ版が先に動いていれば、exe は終わる(戻り値 {r.returncode})")
        finally:
            subprocess.run([sys.executable, str(ROOT / "process_manager.py"), "--force"], env=env,
                           capture_output=True, timeout=60)
            try:
                br.wait(20)
            except subprocess.TimeoutExpired:
                br.kill()

        # 7. WebView2 が無い PC: エラーで止まらず、ブラウザ版(Start.vbs)で開く(Windows だけ)
        if WINDOWS:
            env7 = dict(env, WEBVIEW2_BROWSER_EXECUTABLE_FOLDER=str(data / "no-webview2"))
            r = subprocess.run([exe], env=env7, timeout=60)
            lock = data / "runtime" / "app.lock"
            deadline = time.monotonic() + 60
            while time.monotonic() < deadline and not (lock.exists() and '"port": 0' not in lock.read_text("utf-8")):
                time.sleep(0.5)
            ok = lock.exists()
            subprocess.run([sys.executable, str(ROOT / "process_manager.py"), "--force"], env=env,
                           capture_output=True, timeout=60)
            if not ok:
                return fail("WebView2 が無いとき、ブラウザ版が起動しませんでした")
            print(f"OK 7: WebView2 が無いときは、ブラウザ版で開いた(exe の戻り値 {r.returncode})")
        return 0
    finally:
        if first.poll() is None:
            first.kill()


if __name__ == "__main__":
    raise SystemExit(main())
