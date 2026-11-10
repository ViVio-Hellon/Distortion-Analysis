"""本物のブラウザ(Chromium + Playwright)で確かめる試験の共通部分。

Playwright は Node.js のものを使う(Python には何も足さない)。入っていない所(ライン PC・Windows の CI)では
試験を飛ばす。GitHub Actions の「画面と印刷の確かめ」(Linux)で必ず流す。
"""
from __future__ import annotations

import json
import os
import shutil
import subprocess
import tempfile
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
SCRIPTS = os.path.join(HERE, "browser")
_env: dict | None = None


def node_env() -> dict | None:
    """Node.js と Playwright が使えれば、その環境変数。使えなければ None。"""
    global _env
    if _env is not None:
        return _env or None
    _env = {}
    node, npm = shutil.which("node"), shutil.which("npm")
    if not node:
        return None
    env = dict(os.environ)
    paths = [os.path.join(os.path.dirname(HERE), "node_modules")]
    if npm:
        try:
            paths.append(subprocess.run([npm, "root", "-g"], capture_output=True, text=True, timeout=30).stdout.strip())
        except (OSError, subprocess.SubprocessError):
            pass
    env["NODE_PATH"] = os.pathsep.join([p for p in paths if p] + [env.get("NODE_PATH", "")])
    ok = subprocess.run([node, "-e", "require('playwright')"], env=env, capture_output=True, timeout=60).returncode == 0
    if ok:
        _env = env
    return _env or None


def need_browser() -> None:
    if node_env() is None:
        if os.environ.get("AIM_TOOL_REQUIRE_BROWSER"):
            raise AssertionError("ブラウザの試験が要るのに、Node.js の Playwright が見つかりません")
        raise unittest.SkipTest("Node.js の Playwright が無いので飛ばします(GitHub Actions で流します)")


def run(script: str, payload) -> dict:
    """tests/browser/<script> に JSON を渡して、返ってきた JSON を読む。"""
    with tempfile.NamedTemporaryFile("w", suffix=".json", delete=False, encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False)
    try:
        r = subprocess.run(["node", os.path.join(SCRIPTS, script), f.name], env=node_env(), capture_output=True,
                           text=True, encoding="utf-8", timeout=300)
    finally:
        os.remove(f.name)
    if r.returncode != 0:
        raise AssertionError(f"{script} が失敗しました:\n{r.stderr[-3000:]}")
    return json.loads(r.stdout)
