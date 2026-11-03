"""診断ページ(/diag)。**画面の部品(JavaScript)が動かなくても読める**よう、サーバだけで作る。

現場の PC で「画面が空」「何も読めない」になったとき、USB で持ち帰らずにその場で原因が分かるように、
起動の状態・ファイルの種類(MIME)・データフォルダと設定・共有フォルダに届くか・ログの場所を1枚に出す。
"""
from __future__ import annotations

import mimetypes
import os
import platform
import sys

from flask import Blueprint, current_app

from inspection_tool import config, log_names, logging_utils, reach, settings
from inspection_tool.printing import esc

bp = Blueprint("diag", __name__)


def registry_js_type() -> str:
    """Windows のレジストリが .js に付けている種類(Python はこれを使う)。Windows 以外は空。"""
    if os.name != "nt":
        return ""
    try:
        import winreg
        with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, ".js") as k:
            return str(winreg.QueryValueEx(k, "Content Type")[0])
    except OSError:
        return "(なし)"


def checks() -> list[tuple[str, bool, str]]:
    """(項目, 良いか, 内容)。"""
    out: list[tuple[str, bool, str]] = []
    app_js = os.path.join(current_app.static_folder or "", "js", "app.js")
    out.append(("画面の部品のファイル", os.path.isfile(app_js), app_js))
    with current_app.test_client() as c:
        r = c.get("/static/js/app.js", headers={"Host": "127.0.0.1"})
        typ = r.headers.get("Content-Type", "")
        r.close()
    out.append(("画面の部品の種類(サーバが返す)", "javascript" in typ, typ))
    reg = registry_js_type()
    if reg:
        out.append(("Windows のレジストリの .js の種類(参考)", True,
                    f"{reg}(text/plain などでも、ツールは text/javascript に直して返します)"))
    out.append(("Python が推定する .js の種類", "javascript" in (mimetypes.guess_type("a.js")[0] or ""),
                str(mimetypes.guess_type("a.js")[0])))
    d = config.data_dir()
    sp = settings.settings_path()
    out.append(("データフォルダ", os.path.isdir(d), d))
    out.append(("設定ファイル", True, f"{sp}({'あり' if os.path.isfile(sp) else 'なし: すべて既定値'})"))
    out.append(("DB", os.path.isfile(config.db_path()), config.db_path()))
    for key, label in (("nas_data_dir", "検査データのフォルダ"), ("kousei_dir", "校正データのフォルダ"),
                       ("hizumi_hosei_dir", "定盤ゼロ点のフォルダ"), ("shikake_text_dir", "仕掛データ(テキスト)のフォルダ"),
                       ("shikake_db_dir", "仕掛台帳のフォルダ"), ("excel_output_dir", "Excel保存先")):
        path = str(settings.get(key) or "")
        ok = bool(path) and reach.reachable(path)
        out.append((f"{label}に届くか", ok, f"{path or '(空)'} → {'届く' if ok else '届かない(オフライン・パス違い)'}"))
    out.append(("ログの書き込み先", not logging_utils.fallback_why, logging_utils.log_dir()
                + (f"({logging_utils.fallback_why})" if logging_utils.fallback_why else "")))
    return out


@bp.get("/diag")
def diag():
    rows = "".join(
        f'<tr><td>{esc(k)}</td><td class="{"ok" if ok else "ng"}">{"○" if ok else "×"}</td><td>{esc(v)}</td></tr>'
        for k, ok, v in checks())
    info = (f"{esc(log_names.TOOL_NAME)} 版 {esc(config.version())} / PC {esc(log_names.pc_name())} / "
            f"Python {esc(platform.python_version())} ({esc(sys.executable)}) / ツールの場所 {esc(config.BASE_DIR)}")
    return (
        '<!doctype html><html lang="ja"><head><meta charset="utf-8"><title>診断 | AIM検査データツール</title>'
        "<style>body{font-family:'Meiryo UI',sans-serif;margin:20px;font-size:15px;color:#18212b}"
        "table{border-collapse:collapse;margin-top:10px}td{border:1px solid #cfd6de;padding:5px 10px;vertical-align:top}"
        "td.ok{color:#1f7a45;font-weight:700;text-align:center}td.ng{color:#b3261e;font-weight:700;text-align:center}"
        "p.small{font-size:13px;color:#566271}</style></head><body>"
        "<h1>診断</h1>"
        f"<p>{info}</p>"
        '<p class="small">× の項目が原因の手がかりです。この画面を写真に撮るか、内容を知らせてください。'
        '画面の部品が動かなくても、このページは読めます。</p>'
        f"<table>{rows}</table>"
        '<p><a href="/settings">設定を開く</a> ・ <a href="/lots">作業に戻る</a></p>'
        "</body></html>"
    )
