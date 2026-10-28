"""板歪可視化アプリ(分割版)を、このツールに組み込む形へ変換する。

使い方:
    python scripts/build_viewer.py <板歪可視化アプリのフォルダ>

すること:
- css/ と js/ を app/static/viewer/ へ写す
- index.html の CDN の読み込みを、同梱したライブラリ(app/static/vendor/)に置き換える
  (dat.gui は使われていないので外す。サンプルデータも読み込まない)
- 組み込み用の viewer-embed.css / viewer-embed.js を足す
  (ファイル選択・ドラッグ&ドロップ・サンプル・ダウンロード系の出力・仮の品質点数を出さない、
   サーバーから選んだ板の JYOUBAN.csv を受け取って表示する)
元の JS には手を入れない。
"""
from __future__ import annotations

import os
import shutil
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
OUT = os.path.join(ROOT, "app", "static", "viewer")

CDN_LINES = {
    '<link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.4.0/css/all.min.css">':
        '<link rel="stylesheet" href="../vendor/fontawesome/css/all.min.css">',
    '<script src="https://cdnjs.cloudflare.com/ajax/libs/three.js/r128/three.min.js"></script>':
        '<script src="../vendor/three/three.min.js"></script>',
    '<script src="https://cdnjs.cloudflare.com/ajax/libs/dat-gui/0.7.9/dat.gui.min.js"></script>': "",
    '<script src="https://cdn.jsdelivr.net/npm/three@0.128.0/examples/js/controls/OrbitControls.min.js"></script>':
        '<script src="../vendor/three/OrbitControls.js"></script>',
    '<script src="https://cdnjs.cloudflare.com/ajax/libs/Chart.js/3.9.1/chart.min.js"></script>':
        '<script src="../vendor/chartjs/chart.min.js"></script>',
    '<script src="data/sample-data.js"></script>': "",
}


def build(src: str) -> None:
    for sub in ("css", "js"):
        d = os.path.join(OUT, sub)
        os.makedirs(d, exist_ok=True)
        for name in os.listdir(os.path.join(src, sub)):
            shutil.copyfile(os.path.join(src, sub, name), os.path.join(d, name))
    with open(os.path.join(src, "index.html"), encoding="utf-8") as f:
        html = f.read()
    for old, new in CDN_LINES.items():
        if old not in html:
            raise SystemExit(f"想定した行が見つかりません: {old}")
        html = html.replace(old, new)
    html = html.replace('<link rel="stylesheet" href="css/responsive.css">',
                        '<link rel="stylesheet" href="css/responsive.css">\n    <link rel="stylesheet" href="viewer-embed.css">')
    html = html.replace('<script src="js/app.js"></script>',
                        '<script src="js/app.js"></script>\n    <script src="viewer-embed.js"></script>')
    if "cdn" in html.lower() and "cdnjs" in html.lower():
        raise SystemExit("CDN の読み込みが残っています")
    with open(os.path.join(OUT, "index.html"), "w", encoding="utf-8") as f:
        f.write(html)
    print("書き出しました:", OUT)


if __name__ == "__main__":
    if len(sys.argv) != 2:
        raise SystemExit(__doc__)
    build(sys.argv[1])
