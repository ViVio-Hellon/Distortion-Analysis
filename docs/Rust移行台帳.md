# Rust 移行台帳(AIM検査データツール / app_id `nlm.aim-inspection`)

Python(Flask)約12,500行 + Tauri の窓 → **Rust の EXE 1つ**(Tauri の窓 + `--browser` の Axum)。
最終成果物に Python を残さない。判定・校正記録・印刷の紙面は変えない。

- 始めた版: 1.5.7(既定ブランチの先頭を `before-rust` に保存。コミット 0b6d137)
- 手本: all-lines-graph-analysis(コミット 66825d5。読むだけ)
- 契約: 連携契約 v1(python-business-tools-launcher の docs/連携契約_v1.md、コミット 1937092。写しを docs/ に置く)
- 進め方: この台帳で機能を区切り、小さいものから Rust に移して Python の見本と比べる。
  Rust 版は全機能が見本と一致するまで配らない(現場は Python 版のまま)。同じデータの持ち主を2つにしないため。

状態の書き方: `未` / `移行中` / `一致`(見本と比べて同じ) / `実機待ち`(実機でしか確かめられない)

---

## 1. 作りの対応

| いま(Python) | Rust での置き場所 | 備考 |
|---|---|---|
| `start_app.py`(ブラウザ版の起動・多重起動・自動終了) | `src-tauri/src/main.rs` の `--browser` + `core/src/control.rs`・`instance.rs` | 固定ポート 8733 をやめ、127.0.0.1 のポート0 |
| `bridge.py`(デスクトップ版の標準入出力の入口) | 不要(同じプロセスの中で `core::router::handle` を呼ぶ) | 手本と同じ |
| `process_manager.py` / `stop.bat` | `<exe> --stop` / `--stop --force`、stop.bat は EXE の呼び出しだけ | 契約 §6 |
| `inspection_tool/launch_guard.py`・`instance_lock.py`・`idle_exit.py` | `core/src/instance.rs`(名前付きの錠)・`control.rs`(状態・停止の頼み・画面の合図) | 契約 §5・§6・§10 |
| `app/__init__.py`(守り・在席・操作ログ) | `core/src/router.rs` | Host/トークンの守り、`/api/` と `/report/` のトークン |
| `app/routes/*.py`(56 経路) | `core/src/router.rs` + 機能ごとの `api_*.rs` | 経路・方式・応答の形を変えない |
| Jinja のテンプレート(`app/templates`) | 同じファイルを EXE に埋め込み、minijinja で描く | HTML はそのまま |
| `app/static`(JS・CSS・3D 表示) | 同じファイルを EXE に埋め込む | JS はそのまま |
| `inspection_tool/*`(業務) | `core/src/*.rs`(同じ名前の単位) | 見本と比べて移す |

## 2. 機能の一覧と移す順番(小さい順)

| # | 機能(Python のファイル) | 行数 | 主な相手 | 状態 |
|---|---|---|---|---|
| 1 | VBA 互換の関数(`vba_compat`) | 361 | すべて | 済(見本と同じ) |
| 2 | 設定(`settings`)・置き場所(`config`)・DB(`db`) | 439 | すべて | 済(見本と同じ) |
| 3 | ログ・記録(`logging_utils`・`log_names`・`app/oplog`) | 593 | すべて | 済(見本と同じ) |
| 4 | 共有フォルダの見切り(`reach`) | 86 | NAS | 済(見本と同じ) |
| 5 | 検査データの読み込み(`nas_data`・`jyouban`) | 454 | NAS の CSV | 済(見本と同じ) |
| 6 | 歪・板厚の計算(`hizumi`・`itaatsu`) | 314 | JYOUBAN.csv・ITAATSU.csv | 済(見本と同じ) |
| 7 | ロット・板・写真・工程バー(`lot_service`・`plate_images`) | 403 | NAS | 済(見本と同じ) |
| 8 | 定盤ゼロ点(`zero_point`) | 102 | Hizumi の CSV | 済(見本と同じ) |
| 9 | GOT 補正値・変更履歴(`got_correction`) | 284 | DB | 済(見本と同じ) |
| 10 | 紙面の型(`sheet_model`) | 483 | 帳票・表題・校正 | 済(見本と同じ) |
| 11 | xlsx の読み書き(`xlsx_io`・`xlsx_sheet`) | 568 | 保存・取り込み | 済(見本と同じ) |
| 12 | 印刷ページ(`printing`・`sheet_view`・`report_view`・`hizumi_sheet`) | 849 | 紙面 | 済(見本と同じ) |
| 13 | 校正記録(`calibration`・`calib_service`) | 986 | DB・KOUSEI・保存先 | 済(見本と同じ) |
| 14 | 歪・板厚の画面の処理(`analysis_service`) | 153 | 6・7 | 済(見本と同じ) |
| 15 | 帳票 AIM実績(`report_ops`・`report_service`) | 1,289 | DB | 済(見本と同じ) |
| 16 | 仕掛データ(`shikake`・`shikake_service`) | 1,069 | テキスト・仕掛台帳 sqlite | 済(見本と同じ) |
| 17 | 表題・積合せ票(`hyoudai`・`hyoudai_service`) | 784 | 15・16 | 済(見本と同じ) |
| 18 | 起動・停止・状態(連携契約 v1) | 約1,300 | ランチャー | 済(契約の確認は Windows の Actions) |

## 3. API(56 経路 + 画面の覚え 2 経路。経路・方式・応答の形を変えない)

| 方式 | 経路 | 機能 |
|---|---|---|
| GET | `/`・`/<画面>`(lots analysis got calibration zeropoint settings report hiki pending checksheet) | 画面 |
| GET | `/viewer/embed`・`/static/*`・`/diag` | 3D 表示・部品・診断 |
| GET | `/api/health` | 契約 §4(`app_id`・`pid`・`ready`・`mode`・`version`) |
| GET・POST | `/api/ui-state` | 画面の覚え(localStorage の aim. の値)を DB にも置く(Rust へ移すときに足した。Python 版にも足して見本を作った) |
| POST | `/api/alive`・`/api/shutdown` | 画面の合図・終了 |
| GET | `/api/lots` `/api/lot` `/api/plate` `/api/plate/images` `/api/plate/image` `/api/progress` `/api/jyouban/raw` | ロット・板 |
| POST | `/api/analysis/main` `auto` `hizumi` `itaatsu` | 歪・板厚 |
| GET/POST | `/api/got` `/api/got/calc` `/api/got/apply` `/api/got/values` `/api/got/history` | GOT 補正値 |
| GET/POST | `/api/calib` `load` `save` `judge` `clear` `edit` `blank` `settings` `baselines` | 校正記録 |
| GET | `/api/zeropoint` | 定盤ゼロ点 |
| GET/POST | `/api/report` `/api/report/build` `/api/report/op` | 帳票 |
| GET/POST | `/api/shikake/status` `import` `lot` `list` `probe` | 仕掛データ |
| GET/POST | `/api/hyoudai` `/api/hyoudai/op` | 表題・積合せ票 |
| GET/POST | `/api/settings` `/api/import/workbook` `/api/fs/list` | 設定・旧ブック・フォルダ |
| POST | `/api/excel/report` `hizumi` `calibration` | Excel 保存(決めた保存先へ直接書く) |
| GET | `/report/aim` `hizumi` `calibration` `checksheet` `hyoudai` | 印刷ページ |

## 4. データ(形を変えない。前の版のデータをそのまま読み書きする)

置き場所: `%LOCALAPPDATA%\AIM検査データツール`(`INSPECTION_TOOL_DATA_DIR` で変更可)。

| ファイル | 中身 | Rust での扱い |
|---|---|---|
| `inspection.db`(SQLite) | `app_meta` / `got_values` / `got_history` / `calib_month` / `lot_documents`(帳票・表題・引当一覧の JSON) | 同じ表・同じ JSON の形で読み書き |
| `settings.json` | 設定 22 項目 | 同じ形 |
| `logs\`・ログの出力パス `aimtool\` | 動作ログ・記録(jsonl) | 同じ名前の決まり |
| `runtime\` | `app.lock`(Python 版のブラウザ版)・`instance.lock`/`instance.json`(同時起動)・`desktop_stop.request` | 契約の `state.json`・`stop_request.json` に替える。前の版の残りは読んで片付ける |
| `cache\` | 仕掛台帳の写し | 同じ |
| ツールのフォルダの `data\`(1.1.0 まで) | 前の版のデータ | 引き継ぎ(初回だけ写す)を残す |

画面が localStorage に残している値(ブラウザ版はポートが毎回変わり消えるため、**サーバ側の設定へ移す**):
`aim.ctx`(選んだロット・板)・`aim.reportOpts`(帳票の選択肢)・`aim.reportView`・`aim.anaTab`・`aim.hzSplit`・`aim.imgZoomPx`・`aim.imgSide`・`aim.hySheet`・表示の明暗・最後に開いた画面。

## 5. 外とのつながり(試験で実データ・共有フォルダを書き換えない)

| 相手 | 読む/書く | 備考 |
|---|---|---|
| NAS `\\NLM-LANDISK\disk1\Data`(DIRINFO2.csv・LOTINFO.csv・ITAINFO.csv・JYOUBAN*.csv・ITAATSU.csv・KENSA.csv・写真) | 読む | 届かなければ 3 秒で見切る |
| KOUSEI フォルダ(当日の校正ファイル xlsx/csv) | 読む | 使用中なら断る |
| Hizumi フォルダ(DebugHizumiHosei*.csv) | 読む | |
| 仕掛台帳 `\\nlmsrvngy03\Read\【New】仕掛\台帳\*.sqlite3` | 読む(ローカルへ写してから) | |
| 仕掛テキスト `sikahik{yyyymmdd}.txt`・`sikaodr…` | 読む | CP932・固定長・Ctrl+Z |
| 校正履歴 `C:\校正履歴`・`\\NLM-LANDISK\disk1\PC3\校正履歴` | 書く(xlsx) | |
| Excel 保存先 `C:\AIM出力\<種類>\` | 書く(xlsx) | 画面からのダウンロードは使わない |
| 旧ブック(.xlsm)の取り込み | 読む | |
| Access・Excel の自動操作 | 使っていない | |

## 6. 見本(Python の答え)の固め方

- `tests/golden/`(Python で作り、Rust の試験が読む)。手順は `scripts/make_golden.py`
- 決めた手順(試験用のデータ `tests/fixtures/` だけを使う)を Python に流し、次を保存する:
  API の応答の本文 / DB の中身(表ごとの JSON) / 書き出した xlsx の中の XML / 印刷ページの HTML
- 時刻・トークン・一時フォルダの名前のように毎回変わるものは、比べる前に同じ印に置き換える(置き換える箇所はこの台帳に書く)

## 7. 決めたこと(理由つき)

| 日付 | 決めたこと | 理由 |
|---|---|---|
| 2026-12-31 | Rust 版は全機能が見本と一致するまで配らず、現場は Python 版のままにする | 同じデータ(DB・設定)の持ち主を2つにしないため |
| 2026-12-31 | テンプレートは Jinja のまま minijinja で描く | HTML をそのまま使うため |
| 2026-12-31 | ブラウザ版の localStorage の値はサーバ側(DB の app_meta)へ移す | ポート0で毎回消えるため(契約 §4) |

- 見本と比べる手順は 136(要求)+ DB 5 表 + 書き出したファイル 3 個 = 144 件。すべて同じになることを `core/tests/golden.rs` で確かめる(`golden_must_pass.txt` は `*`)。
- 決めて違うものは `core/tests/golden_allowed_diff.txt` に書く。いまは「画面 /diag」だけ: 動いている環境(Python の版・PC 名・Python の場所)を出す診断の画面なので、Rust 版は exe の版と場所を出す。
- 見本には、仕掛台帳(sqlite3)からの取り込み・自動(台帳なし→テキスト)・旧ブック(実物の 厚板校正・データ.xlsm)の取り込みも入れた(テキストだけでは通らない道を確かめるため)。
- 浮動小数の足し算は Python 3.12 以降の `sum()`(補正つき)と同じものを使う(`py_sum`)。合計が最後の桁で違うと印刷の寸法がずれるため。
- 仕掛データの「備考1」(a / b × 100)は VBA の x87 拡張精度(仮数 64 ビット)を整数で正確に丸めて再現した(Python 版と 3000 件で同じ)。

| 2026-12-31 | 自動終了・状態・停止は連携契約 v1 の決まりにした(画面が無くなって 15 秒、合図の途切れ 3 分、裏のタブ 12 時間、スリープは数えない) | 利用者の指示(起動・通知・状態・停止は契約に合わせる)。前の版は「タブを閉じて約 8〜10 秒・合図なし 10 分」だった |
| 2026-12-31 | `stop.bat` の戻り値は前の版のまま(2 = 処理中なので止めなかった)。ランチャー用の `launcher_stop.bat` は契約どおり 3 | 人が使う入口の動きを変えない |
| 2026-12-31 | 画面の覚え(localStorage の aim. の10個)を DB(app_meta の ui_state)にも置く。`ui_state.js` を足し、app.js は変えない | ポートが毎回変わり、ブラウザに覚えさせた値が消えるため(契約 §4)。DB の表の形は変えない(app_meta に1行足すだけ) |
| 2026-12-31 | 前の版(Python)が動いているあいだは起動しない(前の版の `runtime\instance.lock` の錠を確かめる) | 同じデータの持ち主を2つにしない |
| 2026-12-31 | Python を取り除いた。見本(tests/golden/python)は固めたまま残す。作り直すときは、Python が残っている最後のコミット `17bfadc` で `scripts/make_golden.py` を流す | 最終成果物に Python を残さないため |

## 8. Python の動きに合わせたうえで記録した点(誤りと思うもの)

| # | 場所 | Python の動き | 誤りと思う理由 | Rust |
|---|---|---|---|---|
| 1 | xlsx_sheet.apply_template_to | 揃え(align)と折り返し(wrap)を渡す引数がコメントの中に入っていて、雛形の揃え・折り返しが HIZUMI の Excel に入らない | 書いた人の意図(コメントの前半)と違う | 同じく渡さない(Excel の中身を同じにする) |
| 2 | plate_images.layout | 写真の大きさが同じ数だけあるとき、どれを枠の大きさにするかが Python の set の並び(hash)で決まる | 決め方として意味がない | CPython の set の並びを再現して同じものを選ぶ(pyset.rs) |

## 9. 実機待ち

- 印刷ダイアログから紙が出ること・WebView2 の窓・× の確認(デスクトップ版)
- ランチャー(新・旧)からの起動・停止
- 本物の NAS・仕掛台帳・KOUSEI での読み込み
- 前の版(Python 1.5.7)から入れ替えた PC で、データ(DB・設定・ログ)がそのまま見えること(Actions では写しで確かめた)
- 前の版が動いたままのとき、新しい版が「前の版が動いています」と出して止まること(Windows の錠の重なり)
- オフラインの PC で WebView2 の固定版(exe と同じフォルダの `WebView2\`)を使うこと
- ブラウザ版の画面の覚え(選んだロット・明暗など)が、開き直しても戻ること

## 10. Windows の Actions の結果

- 2027-01-01 run 53077998916(コミット 9b 以降の最新): すべて合格。見本 151/151・前の版のデータ・exe の試験・標準出力・連携契約 v1 -Strict 23/23・Python の無い状態での起動・画面と印刷 108/108。成果物 `AimInspectionTool-windows`(exe・Start.vbs・*.bat)

## 11. 1.5.8 で直したこと(2027-01-01)

- **窓の版(デスクトップ版)が 1.5.7 の Rust 版では「Forbidden」と出て使えなかった。** 窓からの要求に Host が付かないのを補う処理と、最初の画面への転送(302)を WebView がたどらないときの処理を、Python の橋渡しを外したときに落としていた。Actions は ready の予備(20 秒)で通ってしまい、窓の中身を見ていなかった。中身を確かめる試験(tests/browser/desk_stop.js)を足した。
- ブラウザ版を × で閉じても終わらないことがあった(「閉じた」のあとに「裏に回った」が届き、12 時間待ちに戻っていた)。「戻る」で戻った画面が閉じたままと数えられ、15 秒で終わることもあった。
- 「画面は保存していない入力を持たない」としていたのは誤り。入力があることを画面から知らせるようにした。
- 本物の Edge での確かめ(tests/browser/edge_life.js)を Windows の Actions に足した。

## 12. 1.5.9 で直したこと(2027-01-02)

- 校正記録: 定盤レーザーの数値が空の日を判定すると、判定の欄に「-」が入っていた(VBA・Python 版からの動き)。利用者の指示で、「-」は数値の欄に入れ、判定の欄は空にした。前に判定の欄へ入った「-」は、判定し直すと直る。見本(151 件)にこの場合は無く、見本は変えていない。
