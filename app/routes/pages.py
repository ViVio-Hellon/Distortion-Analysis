"""画面(HTML)。中身は各画面の JS が API から読み込んで描く。

画面の枠は「工程ガイド」: 上の工程バー(①〜⑤)を順に進め、順番の外の作業は右上の「管理」から開く。
"""
from __future__ import annotations

import secrets

from flask import Blueprint, current_app, redirect, render_template, request, url_for

from inspection_tool import idle_exit

bp = Blueprint("pages", __name__)

# 工程: (番号, 見出し, 最初に開く画面キー, 下の帯の案内)
STEPS = [
    (1, "ロット・板", "lots", "ロットと板を選んでから次へ。"),
    (2, "歪・板厚", "analysis", "データがあれば開いたときに歪・板厚・表面写真を展開します。確かめたら次へ。"),
    (3, "GOT補正", "got", "ﾏｲｸﾛﾒｰﾀ値を入れて計算・反映したら次へ。"),
    (4, "帳票", "report", "帳票出力・再カウント・梱包振り分けをしたら次へ。"),
    (5, "引当・積合せ", "hiki", "仕掛データを取り込み、表題・積合せ票を出して印刷したら次のロットへ。"),
]
# 画面キー → (工程番号, 見出し)
SCREENS = {
    "lots": (1, "ロット・板"),
    "analysis": (2, "歪・板厚"),
    "got": (3, "GOT補正値"),
    "report": (4, "帳票(AIM実績)"),
    "hiki": (5, "引当・積合せ"),
}
SUBSCREENS: dict[int, list[tuple[str, str]]] = {}   # 日報・引継ぎは移植しない(利用者の指示で削除)
# 管理(順番の外の作業)
TOOLS = [
    ("calibration", "校正記録", "校正値Load・Save・判定"),
    ("zeropoint", "定盤ゼロ点", "DebugHizumiHosei の確認"),
    ("checksheet", "目視チェックシート", "目視チェックの用紙(印刷)"),
    ("settings", "設定", "参照先・出力先・引当DB"),
]
READY = {"lots", "analysis", "got", "report", "hiki", "calibration", "zeropoint", "checksheet", "settings"}


def _url(key: str) -> str:
    return url_for("pages.page", key=key)


def ctx(key: str) -> dict:
    step = SCREENS.get(key, (0, ""))[0]
    title = SCREENS[key][1] if key in SCREENS else next(t[1] for t in TOOLS if t[0] == key)
    prev_url = next_url = None
    next_label = ""
    if step:
        prev_url = _url(STEPS[step - 2][2]) if step > 1 else None
        if step < len(STEPS):
            nxt = STEPS[step]
            next_url, next_label = _url(nxt[2]), f"次へ：{nxt[1]} →"
        else:
            next_url, next_label = _url("lots"), "次のロットへ →"
    return {
        "steps": [{"no": n, "label": lbl, "url": _url(k), "key": k, "ready": k in READY} for n, lbl, k, _h in STEPS],
        "tools": [{"key": k, "label": lbl, "note": note, "url": _url(k)} for k, lbl, note in TOOLS],
        "subscreens": [{"key": k, "label": lbl, "url": _url(k), "ready": k in READY} for k, lbl in SUBSCREENS.get(step, [])],
        "step": step, "hint": STEPS[step - 1][3] if step else "",
        "prev_url": prev_url, "next_url": next_url, "next_label": next_label,
        "ready": READY, "current": key,
        "token": current_app.config["TOKEN"], "version": current_app.config["VERSION"],
        "screen_id": secrets.token_hex(8), "alive_ms": idle_exit.HEARTBEAT_MS,
        "app_name": current_app.config["APP_NAME"], "title": title,
    }


@bp.get("/")
def index():
    return redirect(url_for("pages.page", key="lots"))


@bp.get("/<key>")
def page(key: str):
    keys = set(SCREENS) | {t[0] for t in TOOLS}
    if key not in keys:
        return redirect(url_for("pages.page", key="lots"))
    if key not in READY:
        return render_template("pending.html", **ctx(key))
    return render_template(f"{key}.html", **ctx(key))


@bp.get("/viewer/embed")
def viewer_embed():
    """板歪可視化ビューア(iframe の中身)。同梱した静的ページへ、選んだ板の指定を付けて渡す。"""
    target = url_for("static", filename="viewer/index.html")
    qs = request.query_string.decode("ascii", "ignore")
    return redirect(f"{target}?{qs}" if qs else target)
