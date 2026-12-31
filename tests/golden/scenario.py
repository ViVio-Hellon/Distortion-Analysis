"""見本の手順(Python で作り、Rust でも同じ要求を流して比べる)。

steps(dirs) は手順を1つずつ yield する生成関数。直前の応答(JSON)を send で受け取り、版の番号などを次の要求に使う。
Rust 側は、ここで記録された要求(steps.json)をそのまま流す(版の番号も、答えが同じなら同じになる)。
"""
from __future__ import annotations

LOT = {"folder": "117", "lot": "H573N50 N68544B 00000000", "plate": "P001", "test": "0"}
TEST_LOT = {"folder": "200", "lot": "2561201", "plate": "P001", "test": "1"}
PAGES = ["/", "/lots", "/analysis", "/got", "/calibration", "/zeropoint", "/settings", "/report", "/hiki",
         "/pending", "/checksheet", "/diag", "/viewer/embed"]


def G(name, path, query=None, token=True):
    return {"name": name, "method": "GET", "path": path, "query": query, "token": token}


def P(name, path, body=None, token=True):
    return {"name": name, "method": "POST", "path": path, "body": body or {}, "token": token}


def steps(d: dict):
    nas = d["NAS"]
    # ---- 設定(世界の場所) ----
    yield P("設定: 参照先と保存先", "/api/settings", {"values": {
        "nas_data_dir": nas, "hizumi_hosei_dir": nas + "/Hizumi", "kousei_dir": d["KOUSEI"],
        "calib_output_dirs": [d["OUT"] + "/校正履歴"], "excel_output_dir": d["OUT"] + "/AIM出力",
        "shikake_text_dir": d["SHIKAKE"], "shikake_db_dir": d["SHIKAKE"] + "/なし", "shikake_source": "offline"}})
    yield G("設定を開く", "/api/settings")
    # ---- 守り ----
    yield G("トークンなし", "/api/lots", token=False)
    yield G("health", "/api/health", token=False)
    # ---- 画面 ----
    for p in PAGES:
        yield G(f"画面 {p}", p)
    # ---- ロット・板 ----
    yield G("ロット一覧", "/api/lots", {"test": "0"})
    yield G("ロット一覧(テスト材)", "/api/lots", {"test": "1"})
    yield G("ロット", "/api/lot", LOT)
    yield G("板", "/api/plate", LOT)
    yield G("写真の一覧", "/api/plate/images", LOT)
    yield G("写真", "/api/plate/image", dict(LOT, name="B_A_01.png"))
    yield G("写真(無いもの)", "/api/plate/image", dict(LOT, name="X_A_01.png"))
    yield G("JYOUBAN", "/api/jyouban/raw", LOT)
    yield G("工程バー(前)", "/api/progress", LOT)
    # ---- 歪・板厚 ----
    yield P("自動展開(前)", "/api/analysis/auto", dict(LOT, anomaly=True))
    yield P("寸法歪 強制読込", "/api/analysis/hizumi", dict(LOT, anomaly=False))
    yield P("板厚 強制読込", "/api/analysis/itaatsu", dict(LOT))
    yield P("対象板データ抽出", "/api/analysis/main", dict(LOT, anomaly=True))
    yield P("自動展開(後)", "/api/analysis/auto", dict(LOT, anomaly=True))
    yield P("ロット文字列の違い", "/api/analysis/main", dict(LOT, lot="H000A50 X"))
    yield G("HIZUMI 印刷", "/report/hizumi", dict(LOT, t="golden-token", kind="main", anomaly="1"), token=False)
    yield G("HIZUMI 印刷(印つき)", "/report/hizumi", dict(LOT, t="golden-token", kind="hizumi", anomaly="0", marks="0,3"), token=False)
    yield P("HIZUMI Excel", "/api/excel/hizumi", dict(LOT, kind="main"))
    yield G("工程バー(後)", "/api/progress", LOT)
    # ---- GOT 補正値 ----
    st = yield G("GOT を開く", "/api/got", LOT)
    sig = (st or {}).get("signature", "")
    yield G("GOT 区分 4x8", "/api/got", dict(LOT, cls="4x8"))
    yield P("GOT 計算", "/api/got/calc", dict(LOT, cls="5x10", micro=["9.966", "10.020", "9.970"]))
    yield P("GOT 反映(確認なし)", "/api/got/apply", dict(LOT, mode="calc", confirm="no", cls="5x10", signature=sig))
    yield P("GOT 反映(計算)", "/api/got/apply", dict(LOT, mode="calc", confirm="YES", cls="5x10", signature=sig,
                                                     new_north="0.010", new_center="0.020", new_south="0.030"))
    yield P("GOT 反映(古い署名)", "/api/got/apply", dict(LOT, mode="center", value="9.9", confirm="YES", cls="5x10", signature=sig))
    st = yield G("GOT を開き直す", "/api/got", LOT)
    yield P("GOT 反映(中央)", "/api/got/apply", dict(LOT, mode="center", value="0.015", confirm="YES", cls="5x10",
                                                     signature=(st or {}).get("signature", "")))
    yield G("GOT 値", "/api/got/values")
    yield G("変更履歴", "/api/got/history")
    yield G("変更履歴(全部・古い順)", "/api/got/history", {"all": "1", "newest_first": "0"})
    # ---- 定盤ゼロ点 ----
    yield G("ゼロ点 一覧", "/api/zeropoint")
    for f in ("DebugHizumiHosei1A.csv", "DebugHizumiHosei2B5.csv"):
        yield G(f"ゼロ点 {f}", "/api/zeropoint", {"file": f, "threshold": "-30"})
    yield G("ゼロ点 選んでいない名前", "/api/zeropoint", {"file": "x.csv"})
    # ---- 校正記録 ----
    st = yield G("校正記録を開く", "/api/calib")
    v = lambda s: (s or {}).get("version", 0)
    st = yield P("全クリア", "/api/calib/clear", {"version": v(st)})
    st = yield G("校正記録(クリア後)", "/api/calib")
    st = yield P("基準値", "/api/calib/settings", {"version": v(st), "values": {"Z10": "1528.9", "AB1": "2026.10.30"}})
    st = yield P("基準値(数値でない)", "/api/calib/settings", {"version": v(st), "values": {"Z10": "abc"}})
    st = yield G("校正記録(基準値後)", "/api/calib")
    st = yield P("通常材で Load", "/api/calib/load", LOT)
    st = yield G("校正記録", "/api/calib")
    st = yield P("校正値Load", "/api/calib/load", TEST_LOT)
    ver = v(st)
    sets = (st or {}).get("settings", {}).get("baselines", [])
    if sets:
        two = dict(sets[0], **{"from": 2, "memo": "気温"})
        st = yield P("校正板の寸法 入れ直し", "/api/calib/baselines", {"version": ver, "baselines": [sets[0], two]})
        ver = v(st) or ver
        st = yield G("校正記録(入れ直し後)", "/api/calib")
        ver = v(st)
    st = yield P("判定Only", "/api/calib/judge", {"version": ver})
    ver = v(st) or ver
    st = yield P("校正値Save", "/api/calib/save", {"version": ver})
    ver = v(st) or ver
    st = yield P("書き換え", "/api/calib/edit", {"version": ver, "cells": {"C30": "1529.0", "C3": "　　2026 年11月"}})
    ver = v(st) or ver
    st = yield P("記録なし(-)", "/api/calib/blank", {"version": ver, "day": 3, "part": "laser"})
    ver = v(st) or ver
    st = yield P("古い版で判定", "/api/calib/judge", {"version": 1})
    yield G("校正記録 印刷", "/report/calibration", {"t": "golden-token"}, token=False)
    yield P("校正記録 Excel", "/api/excel/calibration", {})
    # ---- 帳票 ----
    st = yield G("帳票を開く", "/api/report")
    st = yield P("帳票出力", "/api/report/build", dict(LOT, version=v(st), answers=[]))
    ver = v(st)
    form = (st or {}).get("state", {}).get("form") or {}
    st = yield P("再カウント(聞く)", "/api/report/op", {"op": "recount", "version": ver, "answers": []})
    started = (st or {}).get("started")
    st = yield P("再カウント(答える)", "/api/report/op", {"op": "recount", "version": ver, "answers": ["キズ"], "started": started})
    ver = v(st) or ver
    st = yield P("古い版の操作", "/api/report/op", {"op": "stack", "version": 1, "answers": []})
    st = yield P("セル書き換え", "/api/report/op", {"op": "edit", "version": ver, "params": {"cells": {"Y14": "ワレ"}}})
    ver = v(st) or ver
    form = (st or {}).get("state", {}).get("form") or form
    for group in ("H", "M"):
        guard = 0
        while form.get(group, ["0"])[0] != "0" and guard < 40:
            st = yield P(f"梱包枚数 {group}", "/api/report/op", {"op": "spin", "version": ver, "answers": [],
                                                              "params": {"group": group, "k": 1, "up": True}})
            ver = v(st) or ver
            form = (st or {}).get("state", {}).get("form") or form
            guard += 1
    st = yield P("梱包確定", "/api/report/op", {"op": "pack", "version": ver, "answers": []})
    ver = v(st) or ver
    for op in ("tolerance", "high", "border_reset", "form"):
        params = {"cb1": True, "cb2": True, "cb3": True, "rgb": ["255", "200", "x"]} if op == "form" else {}
        st = yield P(f"帳票 {op}", "/api/report/op", {"op": op, "version": ver, "answers": [], "params": params})
        ver = v(st) or ver
    st = yield P("帳票 ng(はい)", "/api/report/op", {"op": "ng", "version": ver, "answers": [True]})
    ver = v(st) or ver
    st = yield P("帳票 知らない操作", "/api/report/op", {"op": "nope", "version": ver, "answers": []})
    yield G("帳票 印刷", "/report/aim", {"t": "golden-token"}, token=False)
    yield P("帳票 Excel", "/api/excel/report", {})
    yield G("帳票を開く(後)", "/api/report")
    # ---- 仕掛データ ----
    yield G("仕掛 状態(前)", "/api/shikake/status")
    yield G("仕掛 参照先", "/api/shikake/probe")
    yield P("仕掛 取り込み", "/api/shikake/import", {"kind": "both"})
    yield G("仕掛 状態(後)", "/api/shikake/status")
    yield G("仕掛 ロット", "/api/shikake/lot", {"lots": "H573N51"})
    yield G("仕掛 ロット(帳票のロット)", "/api/shikake/lot")
    yield G("仕掛 一覧 引当", "/api/shikake/list", {"kind": "hiki", "q": "H573"})
    yield G("仕掛 一覧 オーダー", "/api/shikake/list", {"kind": "order", "q": "", "offset": "0", "limit": "5"})
    # ---- 表題・積合せ票 ----
    hy = yield G("表題 開く", "/api/hyoudai")
    st = yield P("表題 候補", "/api/hyoudai/op", {"op": "candidates", "version": v(hy)})
    st = yield P("表題 貼付け出力", "/api/hyoudai/op", {"op": "paste", "version": v(st)})
    hy = yield G("表題 開く(後)", "/api/hyoudai")
    for name in ("表題", "積合せ票"):
        yield G(f"印刷 {name}", "/report/hyoudai", {"t": "golden-token", "sheet": name}, token=False)
    yield G("印刷 積合せ票(埋め込み)", "/report/hyoudai", {"t": "golden-token", "sheet": "積合せ票", "embed": "1", "zoom": "0.5"}, token=False)
    st = yield P("表題 選択", "/api/hyoudai/op", {"op": "select", "version": v(hy), "params": {"selected": [0]}})
    st = yield P("表題 1枚で出力", "/api/hyoudai/op", {"op": "simple", "version": v(st)})
    st = yield P("表題 知らない操作", "/api/hyoudai/op", {"op": "tp", "version": v(st)})
    yield G("目視チェックシート 印刷", "/report/checksheet", {"t": "golden-token"}, token=False)
    # ---- 旧ブック・フォルダ ----
    yield P("旧ブック(無い)", "/api/import/workbook", {"path": d["NAS"] + "/無い.xlsm"})
    yield G("フォルダを見る", "/api/fs/list", {"path": nas})
    yield G("フォルダを見る(csv)", "/api/fs/list", {"path": nas, "ext": ".csv"})
    # ---- 画面の覚え(localStorage の値を DB にも) ----
    yield G("画面の覚え(前)", "/api/ui-state")
    yield P("画面の覚え 書く", "/api/ui-state", {"key": "aim.ctx", "value": '{"folder":"117","lot":"H573N50 N68544B 00000000"}'})
    yield P("画面の覚え 書く(明暗)", "/api/ui-state", {"key": "aim.theme", "value": "dark"})
    yield P("画面の覚え 消す", "/api/ui-state", {"key": "aim.theme", "value": None})
    yield P("画面の覚え(違う名前)", "/api/ui-state", {"key": "other", "value": "x"})
    yield P("画面の覚え(文字でない)", "/api/ui-state", {"key": "aim.x", "value": 3})
    yield G("画面の覚え(後)", "/api/ui-state")
    # ---- 仕掛台帳(sqlite3) ----
    yield P("設定: 仕掛台帳", "/api/settings", {"values": {"shikake_db_dir": d["SHIKAKE_DB"], "shikake_source": "online"}})
    yield G("仕掛台帳 参照先", "/api/shikake/probe")
    yield P("仕掛台帳 取り込み", "/api/shikake/import", {"kind": "both"})
    yield G("仕掛台帳 状態", "/api/shikake/status")
    yield G("仕掛台帳 ロット", "/api/shikake/lot", {"lots": "H573N51,H573N52,X999A11"})
    yield G("仕掛台帳 一覧 引当", "/api/shikake/list", {"kind": "hiki", "q": ""})
    yield G("仕掛台帳 一覧 オーダー", "/api/shikake/list", {"kind": "order", "q": ""})
    yield P("設定: 自動(台帳なし→テキスト)", "/api/settings", {"values": {"shikake_db_dir": d["SHIKAKE"] + "/なし", "shikake_source": "auto"}})
    yield P("仕掛 取り込み(自動)", "/api/shikake/import", {"kind": "hiki"})
    yield G("仕掛 状態(自動)", "/api/shikake/status")
    # ---- 旧ブックの取り込み ----
    yield P("旧ブック 取り込み", "/api/import/workbook", {"path": d["OLD"] + "/厚板校正・データ.xlsm"})
    yield G("GOT 値(取り込み後)", "/api/got/values")
    yield G("変更履歴(取り込み後・全部)", "/api/got/history", {"all": "1"})
    yield G("校正記録(取り込み後)", "/api/calib")
    yield G("校正記録 印刷(取り込み後)", "/report/calibration", {"t": "golden-token"}, token=False)
    yield G("工程バー(最後)", "/api/progress", LOT)
    yield P("終了", "/api/shutdown", {})


def after(records: list) -> None:
    """記録の後始末(いまは無し)。"""
