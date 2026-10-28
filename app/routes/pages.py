"""画面(HTML)。中身は各画面の JS が API から読み込んで描く。"""
from __future__ import annotations

from flask import Blueprint, current_app, redirect, render_template, url_for

bp = Blueprint("pages", __name__)

# 左メニュー: (キー, 見出し, URL, 説明)
NAV = [
    ("lots", "ロット・板", "/lots", "ロットと板を選ぶ"),
    ("analysis", "歪・板厚", "/analysis", "歪解析・板歪可視化・板厚"),
    ("got", "GOT補正値", "/got", "板厚補正値の計算と反映"),
    ("calibration", "校正記録", "/calibration", "校正値Load・Save・判定"),
    ("zeropoint", "定盤ゼロ点", "/zeropoint", "DebugHizumiHosei の確認"),
    ("report", "帳票(AIM実績)", "/report", "ロットの検査実績と梱包"),
    ("daily", "日報・引継ぎ", "/daily", "AIM日報・引継ぎ用・重量"),
    ("hiki", "引当・積合せ", "/hiki", "引当一覧・表題・積合せ票"),
    ("settings", "設定", "/settings", "参照先・出力先・引当DB"),
]
READY = {"lots", "analysis", "got", "calibration", "zeropoint", "settings"}


def ctx(key: str) -> dict:
    return {
        "nav": NAV, "ready": READY, "current": key,
        "token": current_app.config["TOKEN"], "version": current_app.config["VERSION"],
        "app_name": current_app.config["APP_NAME"],
        "title": next((n[1] for n in NAV if n[0] == key), ""),
    }


@bp.get("/")
def index():
    return redirect(url_for("pages.page", key="lots"))


@bp.get("/<key>")
def page(key: str):
    keys = {n[0] for n in NAV}
    if key not in keys:
        return redirect(url_for("pages.page", key="lots"))
    if key not in READY:
        return render_template("pending.html", **ctx(key))
    return render_template(f"{key}.html", **ctx(key))


@bp.get("/viewer/embed")
def viewer_embed():
    """板歪可視化ビューア(iframe の中身)。同梱した静的ページへ、選んだ板の指定を付けて渡す。"""
    from flask import request
    target = url_for("static", filename="viewer/index.html")
    qs = request.query_string.decode("ascii", "ignore")
    return redirect(f"{target}?{qs}" if qs else target)
