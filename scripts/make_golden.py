"""Rust 移行の見本(Python の答え)を作る。 python scripts/make_golden.py

決めた手順(tests/golden/scenario.py の STEPS)を、Python 版(Flask のテストクライアント)に流し、
次を tests/golden/python/ に保存する。Rust の試験(core/tests/golden.rs)が同じ手順を流して比べる。

- steps.json … 手順ごとの 要求(方式・経路・本文)と 応答(状態・種類・本文)
- pages/<n>.html … 応答が HTML のもの(画面・印刷ページ)
- db.json … 手順を流し終えたときの DB の中身(表ごと。JSON の列は読み解いて入れる)
- files/… … 書き出したファイル(xlsx は中の XML を1つずつ)

時計は 2026-11-23 10:00:00 に止める(freezegun)。毎回変わるもの(一時フォルダ・pid・稼働秒)は印に置き換える。
試験用のデータ(tests/fixtures・tests/golden/world)だけを使う。共有フォルダ・実データには触らない。
"""
from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import sqlite3
import sys
import tempfile
import zipfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
GOLDEN = os.path.join(ROOT, "tests", "golden")
OUT = os.path.join(GOLDEN, "python")
FROZEN = "2026-11-23 10:00:00"
TOKEN = "golden-token"
FIXED_MTIME = 1795392000              # 2026-11-23 00:00 UTC


def build_world(base: str) -> dict:
    """一時フォルダに、手順が読む世界(NAS・KOUSEI・仕掛テキスト・保存先)を作る。"""
    world = os.path.join(GOLDEN, "world")
    dirs = {"NAS": os.path.join(base, "nas"), "KOUSEI": os.path.join(base, "kousei"),
            "SHIKAKE": os.path.join(base, "shikake"), "OUT": os.path.join(base, "out"),
            "DATA": os.path.join(base, "data"), "SHIKAKE_DB": os.path.join(base, "shikake_db"),
            "OLD": os.path.join(base, "old")}
    shutil.copytree(os.path.join(ROOT, "tests", "fixtures", "nas"), dirs["NAS"])
    shutil.copytree(os.path.join(world, "nas"), dirs["NAS"], dirs_exist_ok=True)      # 写真など
    shutil.copytree(os.path.join(world, "kousei"), dirs["KOUSEI"])
    shutil.copytree(os.path.join(world, "shikake"), dirs["SHIKAKE"])
    shutil.copytree(os.path.join(world, "shikake_db"), dirs["SHIKAKE_DB"])
    shutil.copytree(os.path.join(world, "old"), dirs["OLD"])
    dirs["BASE"] = base
    for dirpath, _d, files in os.walk(base):                 # 更新時刻を決まった値に(写真の一覧に入るため)
        for f in files:
            os.utime(os.path.join(dirpath, f), (FIXED_MTIME, FIXED_MTIME))
    os.makedirs(dirs["OUT"])
    os.makedirs(dirs["DATA"])
    return dirs


def normalize(obj, dirs: dict):
    """一時フォルダの場所を印({NAS} など)に置き換える(文字列の中も)。"""
    if isinstance(obj, str):
        for k, v in sorted(dirs.items(), key=lambda kv: -len(kv[1])):
            obj = obj.replace(v, "{" + k + "}")
            obj = obj.replace(v.replace("\\", "/"), "{" + k + "}")
        return obj
    if isinstance(obj, list):
        return [normalize(x, dirs) for x in obj]
    if isinstance(obj, dict):
        return {k: normalize(v, dirs) for k, v in obj.items()}
    return obj


def dump_db(path: str) -> dict:
    conn = sqlite3.connect(path)
    conn.row_factory = sqlite3.Row
    out = {}
    for (name,) in conn.execute("SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name"):
        rows = []
        for r in conn.execute(f"SELECT * FROM {name} ORDER BY rowid"):
            d = dict(r)
            for k in ("doc", "value"):
                if isinstance(d.get(k), str) and d[k][:1] in "{[":
                    try:
                        d[k] = json.loads(d[k])
                    except ValueError:
                        pass
            rows.append(d)
        out[name] = rows
    conn.close()
    return out


def dump_files(root: str, dest: str) -> list[str]:
    """書き出したファイル。xlsx は中の部品を1つずつ(zip の時刻などは比べない)。"""
    listed = []
    for dirpath, _dirs, files in os.walk(root):
        for f in sorted(files):
            src = os.path.join(dirpath, f)
            rel = os.path.relpath(src, root).replace("\\", "/")
            listed.append(rel)
            if f.lower().endswith((".xlsx", ".xlsm")):
                with zipfile.ZipFile(src) as z:
                    for name in sorted(z.namelist()):
                        target = os.path.join(dest, rel, name)
                        os.makedirs(os.path.dirname(target), exist_ok=True)
                        with open(target, "wb") as w:
                            w.write(z.read(name))
            else:
                target = os.path.join(dest, rel)
                os.makedirs(os.path.dirname(target), exist_ok=True)
                shutil.copy2(src, target)
    return sorted(listed)


def main() -> int:
    from freezegun import freeze_time

    base = tempfile.mkdtemp(prefix="aim_golden_")
    dirs = build_world(base)
    os.environ["INSPECTION_TOOL_DATA_DIR"] = dirs["DATA"]
    os.environ["COMPUTERNAME"] = "vm"             # DB に入る PC の名前を決まった値に(Rust の試験も同じ)
    sys.path.insert(0, ROOT)
    sys.path.insert(0, GOLDEN)
    import scenario  # tests/golden/scenario.py

    if os.path.isdir(OUT):
        shutil.rmtree(OUT)
    os.makedirs(os.path.join(OUT, "pages"))
    with freeze_time(FROZEN):
        from app import create_app
        app = create_app(TOKEN)
        app.config["ALLOW_SHUTDOWN"] = False
        client = app.test_client()
        records = []
        gen = scenario.steps(dirs)
        step, i = next(gen), 0
        while True:
            method, path = step["method"], step["path"]
            headers = {"Host": "127.0.0.1"}
            if step.get("token", True):
                headers["X-Tool-Token"] = TOKEN
            kw = {"headers": headers, "query_string": step.get("query") or None}
            if method == "POST":
                kw["json"] = step.get("body") or {}
            r = client.open(path, method=method, **kw)
            ctype = r.headers.get("Content-Type", "")
            rec = {"i": i, "name": step["name"], "method": method, "path": path,
                   "query": normalize(step.get("query"), dirs), "body": normalize(step.get("body"), dirs),
                   "token": step.get("token", True), "status": r.status_code, "content_type": ctype.split(";")[0]}
            data = r.get_data()
            if "json" in ctype:
                body = json.loads(data.decode("utf-8"))
                if path == "/api/health":
                    body["pid"] = "{PID}"                  # プロセス番号(毎回変わる)
                    body.pop("uptime_sec", None)
                rec["json"] = normalize(body, dirs)
            elif "text/html" in ctype:
                page = f"{i:03d}.html"
                with open(os.path.join(OUT, "pages", page), "w", encoding="utf-8", newline="") as f:
                    html = normalize(data.decode("utf-8"), dirs)
                    html = re.sub(r'screenId: "[0-9a-f]+"', 'screenId: "{SCREEN}"', html)   # 画面ごとの番号(毎回変わる)
                    f.write(html)
                rec["html"] = page
            else:
                rec["sha256"] = hashlib.sha256(data).hexdigest()
                rec["length"] = len(data)
            r.close()
            records.append(rec)
            try:
                step = gen.send(json.loads(data.decode("utf-8")) if "json" in ctype else None)
            except StopIteration:
                break
            i += 1
        scenario.after(records)
    with open(os.path.join(OUT, "steps.json"), "w", encoding="utf-8", newline="\n") as f:
        json.dump(records, f, ensure_ascii=False, indent=1)
    with open(os.path.join(OUT, "db.json"), "w", encoding="utf-8", newline="\n") as f:
        json.dump(normalize(dump_db(os.path.join(dirs["DATA"], "inspection.db")), dirs), f, ensure_ascii=False, indent=1)
    # 前の版(Python)が残したデータの場所の写し(Rust 版が同じ形のまま読めるかの試験に使う)
    prev = os.path.join(ROOT, "tests", "fixtures", "previous_version")
    shutil.rmtree(prev, ignore_errors=True)
    os.makedirs(prev)
    src = sqlite3.connect(os.path.join(dirs["DATA"], "inspection.db"))
    dst = sqlite3.connect(os.path.join(prev, "inspection.db"))
    src.backup(dst)
    dst.execute("PRAGMA journal_mode=DELETE")
    dst.close()
    src.close()
    shutil.copyfile(os.path.join(dirs["DATA"], "settings.json"), os.path.join(prev, "settings.json"))
    listed = dump_files(dirs["OUT"], os.path.join(OUT, "files"))
    with open(os.path.join(OUT, "files.json"), "w", encoding="utf-8", newline="\n") as f:
        json.dump(listed, f, ensure_ascii=False, indent=1)
    print(f"見本: {len(records)} 手順 / 書き出し {len(listed)} 個 → {OUT}")
    shutil.rmtree(base, ignore_errors=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
