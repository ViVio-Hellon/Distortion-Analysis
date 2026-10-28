## Short summary

**Report file not written.** The harness blocked writing `/tmp/claude-0/-home-user-Distortion-Analysis/a5bfeaf4-5ffd-5aa2-a598-54584c0f3358/scratchpad/report_pwt.md` from a subagent ("Subagents should return findings as text"). The full report is below so you can save it. Appendix A (every keyword hit as `path (count): line,…`) is also already on disk at `/tmp/claude-0/-home-user-Distortion-Analysis/a5bfeaf4-5ffd-5aa2-a598-54584c0f3358/scratchpad/grep_grouped.md`. I changed nothing in the repo.

1. **The repo does not follow the stdlib-only plan.** It runs on Flask 3 with Jinja2 templates and plain ES-module JS in a browser, served by waitress on 127.0.0.1 (ports 8713 and 8723). There is also a Tauri/Rust desktop exe that talks to Python over stdin/stdout instead of a port, but it still needs Flask.
2. **`requirements.txt` is `Flask~=3.0` and `waitress~=3.0`**, and Flask brings Werkzeug, Jinja2, MarkupSafe, itsdangerous, click and blinker with it. Python is not bundled; each PC must already have Python ≥3.9 and these packages installed with pip. `start_app.check_packages()` refuses to start without them.
3. **tkinter is banned by a test.** `tests/test_no_tkinter.py` fails if any app module imports it.
4. **There is no cscript, VBScript, ADODB or ACE OLE DB anywhere.** Normal data comes from `.sqlite3` files on SMB shares that were converted from Access upstream. The only place that reads `.accdb` ("表を持ってくる", `table_bring.py`) starts a child Python with `subprocess`. That child runs the bundled `accdb_converter` code: pyodbc with the ACE ODBC driver if installed, otherwise the bundled pure-Python `access_parser`.
5. **The business package `packaging_tool/` does not use Flask.** Only `app/`, `server.py` and `bridge.py` import it, so these modules can be reused as-is: `sqlite_toolkit`, `source_db`, `outbox_sync`, `logging_utils`/`log_names`/`trace_log`, `jobs`, `printing`, `user_settings`, `app_config`.
6. **SQLite setup:**
   - Each PC has its own DB at `<app>\data\packaging_tool.db`, opened in WAL mode with `busy_timeout=10000`.
   - A connection is opened per request and closed at teardown.
   - A process-wide RLock lets only one write request (anything except GET/HEAD/OPTIONS) run at a time.
   - Shared files are imported by full table replacement. They are read from a local snapshot copy and never held open on the share.
   - Local writes go back to the shared file through an outbox: unique index on 送信ID, `BEGIN IMMEDIATE`, and UPDATEs that check the row hasn't changed.
7. **None of the inspection features exist.** JYOUBAN, ITAATSU, HYOUMEN, LOTINFO, ITAINFO, DIRINFO, 歪, 定盤, 積合せ, 梱包実績, 公差 and 校正 all have 0 hits, and there is no CSV import code at all. 日報 only appears as the name of a sibling tool, 「日報複合ツール」.
8. **Real overlaps:**
   - Lot lookup from 仕掛台帳 (SIKALOT/SIKAHIKI/SIKAODR), including 引当 rows and 受注/オーダー info.
   - A Lot貼付用 label printed as an HTML A4 page from the browser. There is no label-printer integration.
   - A browser for server-side folders, a master-table editor, and CSV export (UTF-8 with BOM, keeps leading zeros in Excel).
9. **"AIM" here is not an external-system interface.** It is a line/location name, the kanban table `看板_AIM`, and a folder in the default shared path.

---

# Report: python-web-tools (梱包資材総合ツール VER4.8.114)

The clone is shallow: branch `claude/inventory-data-import-x3wedf`, one commit visible (`252a160`), clean tree, 438 tracked files.

## 1. Overall architecture

### 1.1 How it starts and stops

```
Start.vbs ─▶ pythonw start_app.py ─▶ launch_guard (lock/port) ─▶ server.AppServer (waitress, threads=8)
                                     ├─ boot_server.BootApp (stdlib WSGI: waiting page only)
                                     └─ Handover.install(app.create_app(mode, token, port))
start.bat ─▶ python start_app.py --check ; python start_app.py %*   (diagnostic console)
stop.bat  ─▶ python process_manager.py --all → POST /api/shutdown, else kill by PID
梱包資材総合ツール.exe (src-tauri, WebView2) ─▶ python bridge.py (stdin/stdout frames, no socket) ─▶ same Flask WSGI app
tab closed ─▶ heartbeat stops ─▶ idle_exit ─▶ AppServer.stop()
```

**`Start.vbs`** (saved as CP932 with CRLF line endings)
- Checks that `start_app.py`, `python` and `pythonw` exist.
- Runs `pythonw "<abs>\start_app.py"` without waiting and without passing any arguments (for launcher compatibility).

**`start.bat`**
- Runs `chcp 932` first, then `pushd "%~dp0"` so it works from a UNC share.
- Runs `python start_app.py --check`, then `python start_app.py %*`.

**`start_app.py`**
- `run_environment_checks()` checks Python ≥3.9, the required packages `(("flask","Flask"),("waitress","waitress"))`, and that `%LOCALAPPDATA%\PackagingTool` is writable.
- `resolve_mode()` picks the mode from the アクセス権限 master; `launch_guard.try_acquire()` and `pick_port()` handle locking and the port.
- Then: `AppServer`, `run_in_background`, open the browser, `srv.build()`, `_initialize()`.
- `_initialize()` does, in order: apply the 配布設定 file, `db.prepare()`, `user_log.keep_on_disk()`, `source_db.sweep_old_copies()`, start the idle watch, `_diagnose_sources()`, and `_start_auto_import()` (the waiting page lasts at most 120 s).
- `start_bridge()` is the desktop variant: no port, no lock file, no idle exit.

**`boot_server.py`**
- A WSGI app that answers only `GET /`, `GET /api/health` and `POST /api/shutdown` before Flask is imported.
- `Handover` swaps in the real app without reopening the socket. The waiting-page HTML comes from `packaging_tool/boot_screen.py`, which is stdlib only.

**`server.py`**
- `create_server(self.wsgi, host, port, threads=8, ident=...)`.
- `stop()` also closes open keep-alive connections.

**`bridge.py`**
- Frames are a JSON header line followed by the body: `{"id","method","path","query","headers","len"}\n<body>`.
- `call_wsgi()` calls the Flask app; requests run in a `ThreadPoolExecutor` with 8 workers; the maximum body is 512 MB.

**`src-tauri/`**
- Rust files: `main.rs`, `bridge.rs`, `pages.rs`.
- Python is found from `PACKAGING_TOOL_PYTHON`, then `python.exe`, then `py.exe -3`.
- Built by `.github/workflows/desktop-windows.yml`, which runs pytest, `cargo test`, `cargo build` and `scripts/desktop_smoke.py`.

### 1.2 Framework: Flask (not stdlib `http.server`)

`app/__init__.py:create_app()`:
- Builds `Flask(__name__, template_folder=app/templates, static_folder=app/static)`.
- Config keys: `MODE`, `TOKEN` (`secrets.token_urlsafe(32)`, new each launch), `PORT`, `VERSION`, `READY`, `STAGE`, `STARTUP_GRANT`.

Request hooks, registered in this order:

| Hook | What it does |
|---|---|
| `_register_trace` | Gives each request an operation id, writes one footprint log line, and turns unexpected exceptions into an error with a numbered reference. |
| `_register_security` | Host must be 127.0.0.1 or localhost (plus `app.localhost` for the desktop app). Checks `Sec-Fetch-Site`. Requires the token for `TOKEN_REQUIRED_PREFIXES = ("/api/", "/report/")`, sent as `X-Tool-Token` or `?t=`. Returns 409 for an old tab (screen lock). Sets cache policy. |
| `_register_db` | Opens/closes the DB connection and takes the write lock (see §3). |
| `_register_mode_follow` | Re-checks the mode permission on every request and switches mode if it was revoked. |
| `_register_static_version` | Adds `?v=<version>` to static URLs. |
| `_register_routes` | Registers the blueprints listed below. |

`_register_routes()` registers these blueprints:
- `health`, `manual`, `catalog` (`/__catalog`, a sample page of UI components), `settings`, `trace`, `master`
- `warehouse`, `warehouse.field_only`, `log`, `selection`, `layout`, `lot`, `spec_sheet`, `inventory`, `warehouse.material_only`
- `pending.register(app)`, which creates automatic "準備中" pages for menu items whose screen isn't built yet.

Permission is checked on every request, not only at registration:
- `_guard_field_screens` returns 404 for blueprints in `FIELD_SCREEN_BLUEPRINTS={"log","selection","layout"}` when the PC has no field permission.
- `field_only` and `material_only` return 403 when the PC is in the wrong mode.

**Routes:**

| Area | Page | Main APIs |
|---|---|---|
| health | `/` | `/api/health`, `/api/jobs`, `/api/alive`, `/api/shutdown`, `/api/mode`, `/api/theme` |
| lot | `/lot` | `/api/lot/<no>`; `/peek`; `/hiki/<hiki_no>`; `/api/lot/list` (filter add/remove/clear/quick, search, sort, page-size, saved filters, suggest); `/api/lot/expand`; `/api/lot/plans*` |
| selection | `/selection` | About 35 `/api/selection/*` endpoints; `/report/<name>` for `label`, `cut-request` and `plan` |
| inventory | `/inventory` | search, position, receive, issue, map edit |
| warehouse | `/warehouse` | orders, send, confirm, unconfirm, cancel, comment, export, refresh, lot-plan, stock/plan; `/api/cut-requests*`; `/report/cut-sent/<id>` |
| layout | `/layout` | search, select, base-point, map editing |
| log | `/log` | `/api/log?since=`, days, day, clear |
| settings | `/settings` | state, save, import, write-back, recompute, dedupe, table-bring, admin-auth, admin-password, distribution, board-usage export; **`/api/fs/list`**; `/report/import-diag` |
| master | (inside settings) | browse, access, row save/add/delete, table create/rebuild/drop, column add |
| trace | (inside settings) | errors, slow, log-dir, `/api/client-error` |

### 1.3 Templates and JS

**`app/templates/base.html`** is the shared page frame:
- **Ribbon (top bar):** version badge; Lot/パレット/製品/拠点/共有 slots; mode chips; running-job strip; mode switch; 説明書, theme and 終了 buttons.
- **Left menu (`nav.rail`):** numbered screen links.
- **Content and scripts:**
  - `<main id="main">` and the toasts area.
  - `window.APP={token, screenId, mode, healthPollMs, logPollMs, alivePollMs, authEpoch, dataEpoch}`.
  - The page script goes in `{% block scripts %}` inside `#pagescripts`.
- Template blocks: `title`, `head`, `content`, `scripts`.

**Pages and partials:**
- Pages: `lot`, `selection`, `inventory`, `warehouse`, `layout`, `log`, `settings`, `manual`, `catalog`, `pending`.
- Partials: `_lot_modal.html`, `_arrange.html`.
- Print page: `plan_report.html`.

**JavaScript** (no build step):
- `app.js` wires the ribbon buttons, the F1–F7 menu hotkeys and `nav.start`.
- `api.js` is the single `fetch` wrapper; it adds `X-Tool-Token`, `X-Screen-Id` and `X-Tool-Page`, and raises `ApiError`.
- `nav.js` moves between screens by swapping the ribbon/menu/main/scripts without a full reload. It is not an SPA. `pageSignal()` and `onLeave()` handle cleanup.
- Other shared modules: `health.js`, `jobs.js`, `running.js`, `busy.js`, `toast.js`, `askbox.js`, `errorlog.js`, `screen.js`, `unsaved.js`, `drafts.js`, `datasync.js`, `authsync.js`, `desktop.js`, `svgplan.js`, `lotdetail.js`.
- One file per screen in `views/<x>.js`, each exporting `start()`.

**CSS:** `tokens.css` is the only source of colours (three themes, checked by `scripts/check_contrast.py`), plus `base.css`, `components.css`, `layout.css`, `lotmodal.css`.

**Design rules** (`docs/設計.md §1`):
- All business decisions are in Python; JS only renders what the server sends.
- APIs return the whole updated view model, not a diff.
- Errors are `{"error":{"code","message"}}` with status 400 (bad input), 422 (business refusal), 403 (not allowed now) or 409 (someone else changed it).
- Message text is owned by the server.
- Colours come only from `tokens.css`.
- Layout: results on the left, controls on the right.

### 1.4 Adding a new screen (step by step)

1. **Logic:** put business logic in `packaging_tool/<x>_service.py` and a view-model builder in `packaging_tool/presenters/<x>.py`, both without Flask. If the screen needs state that survives between requests, add `packaging_tool/<x>_session.py` that receives the request's connection via `bind(conn)`.
2. **Routes:** create `app/routes/<x>.py`:
   - `bp=Blueprint("<x>",__name__)`.
   - Page route: `@bp.get("/<x>")` returning `render_template("<x>.html", initial=..., **shell_context("<x>"))`.
   - API routes under `@bp.get/post("/api/<x>/...")`, each returning `jsonify(full view model)`.
   - Use `from .. import get_db, current_mode` and `from ..shell import shell_context`.
3. **Register:** call `app.register_blueprint(x.bp)` in `app/__init__._register_routes()`. If it is a field-only screen, add the name to `FIELD_SCREEN_BLUEPRINTS`. Any new URL prefix that returns business data must go in `TOKEN_REQUIRED_PREFIXES`.
4. **Menu:** in `app/shell.py`, add `(key,label,url,note)` to `FIELD_NAV` and/or `MATERIAL_NAV`, and the key to `READY_SCREENS`.
5. **Template:** `app/templates/<x>.html` extends `base.html`; its scripts block does `import { start } from "{{ url_for('static', filename='js/views/<x>.js') }}"`.
6. **View JS:** `app/static/js/views/<x>.js` uses `api` from `../api.js` and `pageSignal`/`onLeave` from `../nav.js`, and contains no business logic.
7. **Writes:** nothing to do; the global write lock serialises them automatically.
8. **Tests and docs that fix the current shape and must be updated:**
   - `tests/test_web_log.py` asserts there are exactly 7 field-mode menu items.
   - The F1–F7 hotkeys in `app.js`.
   - `tests/test_no_tkinter.py:WEB_MODULES`, `test_screen_layout.py`, `test_templates.py`.
   - The README screen table and `docs/設計.md` API table.
   - The version bump (§13).
   - Use `tests/_web.py` for the new API tests.

## 2. requirements.txt and distribution

**Required at runtime:**
- Browser version: Flask and waitress, plus Flask's dependencies (Werkzeug, Jinja2, MarkupSafe, itsdangerous, click, blinker).
- Desktop exe: Flask only (`BRIDGE_PACKAGES`).
- Optional: pyodbc with the ACE ODBC driver, for exact Access reading.

**Python is not bundled.** `docs/デスクトップ版.md`: "Python は**同梱しません**…(python.exe → py.exe -3)".

**`scripts/make_dist.py`** (wrapped by `make_dist.bat`):
- Copies only the `INCLUDE` list: README, requirements, Start.vbs, start.bat, stop.bat, start_app.py, server.py, boot_server.py, launch_guard.py, process_manager.py, bridge.py, `app`, `config`, `docs`, `packaging_tool`, `scripts`, `vendor`.
- Output goes to `<parent>\資材複合ツール_VER<ver>`.
- Adds `PackagingTool.exe` renamed to `梱包資材総合ツール.exe` if present, and optionally the `配布設定\` folder.
- Stops if `data/*.db`, `user_config.json`, `tests` or `.git` would leak into the copy, and writes `配布メモ.txt`, which tells the installer to make sure Flask and waitress are present.

**Deployment model:** copy the whole folder to each PC (for example `C:\業務ツール\総合ツール\`); on upgrade, copy `data\` across.

**Suggestion (not implemented):** the repo already bundles pure-Python libraries and appends them to `sys.path` (`vendor/accdb_converter/_libs`). Flask and its dependencies, and waitress, are also pure Python, so the same trick could remove the pip step.

## 3. Database access

### 3.1 Local DB: `db.py` and `sqlite_toolkit.py`

**Location:**
- `config.DB_PATH = env PACKAGING_TOOL_DB_PATH or <app>/data/packaging_tool.db`, so it is local when the app folder is local.
- `app_config.py` plans a move to `%LOCALAPPDATA%\PackagingTool\data`, but that is "Phase 0" and not implemented.

**Connect function:**
```python
conn = sqlite3.connect(str(path), timeout=10)   # isolation_level default (DEFERRED)
conn.row_factory = sqlite3.Row
conn.execute("PRAGMA foreign_keys = ON")
conn.execute("PRAGMA busy_timeout = 10000")
sqlite_toolkit.enable_wal(conn)                 # PRAGMA journal_mode = WAL; logs and continues if refused (e.g. on SMB)
```

**Startup (`db.prepare()`):**
- Applies `schema.sql` (all `CREATE TABLE IF NOT EXISTS`, about 45 tables).
- Runs migrations (`_migrate_before_schema`/`_after_schema`: drop and re-import for copied tables, `ALTER ADD COLUMN` for user-data tables) and seeds default rows.
- If the file is corrupt, it is moved aside as `*.壊れていた_<stamp>.db` (with its `-wal`/`-shm`) and recreated.

**`sqlite_toolkit.py`** is stdlib only and documented as meant to be copied to other VBA-migration projects:

| Function | VBA original / behaviour |
|---|---|
| `execute_with_retry` | VBA `ExecuteSQLWithRetry`. Retries only on lock errors, 3 times with `1.0*n` s waits. |
| `fetch_all` | Returns `None` on failure and `[]` for zero rows. |
| `fetch_one` | First row or `None`. |
| `update_record` | VBA `adoSQL`: checks the row exists, then UPDATE, all in one transaction. |
| `insert_record` | Plain insert. |
| `is_lock_error`, `enable_wal`, `now_db_string`, `sanitize_for_db` | Helpers. |

**Connection lifetime:**
- One connection per request: `app.get_db()` stores it in `flask.g.db` and `teardown_appcontext` closes it.
- Background threads open their own with `with db.connect()`.

**Writes:**
- `_WRITE_LOCK = threading.RLock()` is taken in `before_request` for every method except GET/HEAD/OPTIONS. A few paths are exempt (`/api/jobs`, `/api/mode`, `/api/log`, `/api/alive`, `/api/client-error`). It is released in `teardown_request`.
- Some updates are optimistic: `UPDATE … WHERE 管理番号=? AND 更新日時=?` (`pallet_service`), and `confirm_order` adds `AND 未確認 AND 未取消` to its WHERE.

### 3.2 Shared files: `source_db.py`

**Default locations** (`config.py`):
- Masters: `\\nlmfangyshrd\各課共有\0130_日軽稲沢\梱包課\AIM\【■】_参照用ファイル` (梱包資材マスタ.sqlite3, 看板マスタ.sqlite3, PalletThresholdMaster.sqlite3).
- 仕掛台帳: `\\nlmsrvngy03\Read\【New】仕掛\台帳` (SIKALOT, SIKAHIKI and SIKAODR `.sqlite3`; the table in each is `仕掛`).
- Optional second ledger folder and file names, plus `LS4LOT`.

**Reading (`_open`)** tries these in order:
1. Copy to a local temp folder (`pkgsrc_*`). The copy is taken while holding a read lock; copies are cached by size and mtime.
2. URI `file:…?mode=ro`, with UNC paths written as `file:////server/share/...`.
3. Plain path with `PRAGMA query_only=1`.

Further rules:
- 仕掛台帳 files are only ever read from a copy.
- Every open runs a test query `SELECT count(*) FROM sqlite_master`.
- The text encoding (UTF-8 or CP932) is detected per file (`sniff_encoding`).
- WAL files and leftover `-wal` files on the share are handled safely.
- `probe()` returns a diagnosis, which is logged at every start and shown in settings.

**Writing (`SourceConnection`):**
- `execute` commits each statement; `update` and `delete` refuse an empty WHERE.
- `transaction()` uses `BEGIN IMMEDIATE` and rolls back on error.

### 3.3 Import (shared → local)

`data_sync` is the entry module; the work is split across `sync_sources`, `sync_import`, `sync_auto` and `sync_refresh`.

**Column mapping (`import_specs.py`):**
- `IMPORT_SPECS[table] = [(local_col, source_col, converter)]`.
- `LOT_IMPORT_SPECS` covers the ledger: 仕掛ロット 26 columns, 仕掛引当 5, 仕掛受注 13. Source column names use half-width kana (`ﾛｯﾄ番号`, `ｵｰﾀﾞｰ板厚`).
- Also: `REQUIRED_KEY_COLUMNS` (a table without its key column is not imported), `OPTIONAL_TABLES`, and the converters `to_int`, `to_real`, `to_text`, `to_datetime_text`.

**Import modes:**
- **Normal import:** full replacement inside a transaction. Unsent local rows are pushed first, then `outbox_sync.mark_all_sent`, then `master_state.touch`.
- **At startup:** `sync_auto` imports only files whose modification time changed (recorded in the `Access取込記録` table).
- **Manual:** imports from settings run as a background job (HTTP 202).
- **Orders only:** `sync_refresh.refresh_orders(only_if_changed=True)` re-reads only the order tables when the file changed. It is called on many warehouse, inventory and selection requests.

### 3.4 Write-back (local → shared)

**`outbox_sync.py`** knows nothing about specific tables. Each table is described by a `WriteBackSpec` (key column, `送信ID` column, columns updated later, row-number column, insert hook, …). The mechanics:
- Sent/unsent state is kept in the `Access同期記録` table (`送信中` / `済`).
- Rows are claimed before sending. A claim stuck for more than 10 minutes is retried with the same 送信ID.
- A unique index on 送信ID (and on each row's permanent id) in the shared file means a duplicate insert counts as "already delivered".
- One failed row doesn't stop the rest.
- Row numbers are assigned as `MAX+1` inside the same transaction.
- Fields changed after sending (確認済み etc.) are pushed afterwards.
- Rows that came from an import are never sent back.

**`sync_writeback.WRITEBACK_SPECS`** lists 9 tables:
- 資材パレット注文管理
- パレット入出庫履歴 (its insert hook `apply_stock` also adjusts the stock count in the same transaction)
- ボード使用実績, 発注コメント, 発注コメント閲覧, 切断依頼, 切断依頼状態, パレット在庫引当, 予定ロット

**When it runs:**
- `write_back_in_background()` after each user write.
- `retry_unsent_in_background()` on the heartbeat (`/api/health?beat=1`), at most every 30 s.
- Manually from settings.

`shared_link.bind()` refuses to send rows that were created against a different shared master (for example production vs. the test environment). A local save always succeeds; sending is deferred if the share is unreachable.

### 3.5 How Access (.accdb) is read

**There is no VBScript or ADODB.** `docs/設計.md §8`: the old ODBC/mdbtools branch went away when the sources became sqlite3.

The only Access path is `table_bring._convert()` ("表を持ってくる"):
- It runs `[sys.executable | py -3 | python] -c _CONVERT_SCRIPT <vendor/accdb_converter> <src> <out.sqlite3> <_libs>`.
- `_run_child()` uses `subprocess.Popen` with `CREATE_NO_WINDOW` and a timeout, and keeps track of the child so `kill_children()` can stop it when the app exits.
- The child reads with pyodbc (`DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};DBQ=…`) if available, else with `access_parser`. It writes the sqlite3 file and prints one JSON line on stdout.

**Suggestion:** this is the same shape as your planned cscript bridge. Keep `_run_child`, the timeout, the kill-on-exit and the JSON-line output; change only the command line.

### 3.6 Multiple PCs at once

- Each PC has its own local DB, so nothing locks across PCs.
- Within one PC: WAL, `busy_timeout`, the write lock and the retry helpers.
- Across PCs, protection is on the shared files:
  - Reads come from snapshot copies.
  - Writes use `BEGIN IMMEDIATE`, unique 送信ID indexes and the optimistic UPDATEs.
  - Some tables only ever have rows added (切断依頼状態, 予定ロット, パレット在庫引当). The current state is worked out from the full history, so two PCs never overwrite each other.
- Duplicate tools: `data_sync.duplicate_count`, `scripts/dedupe_writeback.py`.

## 4. Master data viewing and editing

**Modules:**
- `master_admin.py` (`save_row`, `add_row`, `delete_row`; it checks the row hasn't changed since the screen read it).
- `master_common.py` (`MANAGED`, `VIEW_ONLY_WHY`, `can_edit`, `source_for`, `_follow`).
- `master_columns.py`, `master_schema.py` (create/rebuild/drop table, add column), `master_browse.py` (200 rows per page), `master_state.py`.
- `routes/master.py`, and `views/master.js`, which `settings.js` loads on demand (it is the "マスタ管理" tab of the settings screen).

**Editing works on the shared file, not the local copy:**
- The editor writes to the shared source and identifies rows by the source file's `rowid`.
- `_follow()` then re-imports just that table, so the local copy catches up immediately.

**Which masters can be edited (`MANAGED`):**
- Materials: PalletMaster, BoardMaster, CornerboardMaster, 梱包保護材, 松板角材.
- Access and rules: アクセス権限, プロテック条件, パレット限定条件, 看板置き場.
- Pallet thresholds and codes: Pallet{Dake,Haba,Ashi,Keta}Threshold, PalletSymbolMaster, PalletIndustryMaster, PalletComboMaster.

View-only tables, with the reason shown on screen: PalletPatterns, 資材パレット注文管理, パレット入出庫履歴, パレット在庫引当, Form状態管理. Tables added through 表を持ってくる are recorded in a registry table `ツールで足した表`, and added columns in `ツールで足した列`; both registries live inside the shared master.

**Who can edit (`can_edit`):**
- The PC needs `mode:material` in アクセス権限, matched on Windows `USERNAME`/`COMPUTERNAME`.
- The user must also enter the admin password. It is checked by `admin_password.verify` against a PBKDF2 hash in `user_config.json`; the default is env `PACKAGING_TOOL_ADMIN_PASSWORD` or "nisk".
- If no permission rows exist yet, the password alone is enough. The アクセス権限 table itself can always be edited with just the password, as a recovery path.
- The admin login seems to last until the app restarts; I found no timeout (unverified).
- Refusal codes map to HTTP: `bad_value` 400, `not_allowed` 403, `no_row` / `already` 409, everything else 422.

**Adding a new master table:**
1. Add it to `schema.sql`.
2. Add its column mapping to `import_specs.IMPORT_SPECS`. If the shared file might not have it yet, add it to `OPTIONAL_TABLES` (that also lets the screen create it), and list key columns in `REQUIRED_KEY_COLUMNS`.
3. Add `Managed(table, label, mark, note)` to `master_common.MANAGED`.
4. If it lives in a different shared file, extend `source_for`/`source_label`/`source_dir` and add a finder plus a settings path key.
5. If it needs default rows, add a `seed()` and call it from `db._seed_thresholds`.
6. Add tests.

Without code, you can also bring an Access or SQLite table in with 表を持ってくる. It becomes editable in マスタ管理 but is not imported into the local DB.

## 5. Configuration

**`config/app.json`, read by `app_config.py`:**
- App identity: `app_id`, `display_name`, `version 4.8.114`, `monitor_level 2`, `local_dir_name PackagingTool`.
- Server: `host 127.0.0.1`, field port 8713, material port 8723, `port_retry 3`.
- Polling: `health_poll_seconds 15`, `job_poll_ms 300`.
- `local_root()` is `%LOCALAPPDATA%\PackagingTool`, with subfolders `runtime`, `logs`, `pycache`, `cache`, `work`, `backup`, `data`.

**`packaging_tool/config.py`:**
- Paths: `BASE_DIR`, `DB_PATH`, `LOG_DIR`, and `USER_CONFIG_PATH = <app>/data/user_config.json`.
- Default UNC folders for the shared files, and getters `master_db_dir()`, `lot_db_dir()`, `lot_db_dir2()`, `kanban_db_dir()`, `threshold_db_dir()`, `export_dir()`, `order_csv_dir()`.
- `resolve_dir()`: a relative path is taken from the app folder.
- Table-name constants `TBL_*`, `ADMIN_PASSWORD`, and retry settings.
- Environment overrides: `PACKAGING_TOOL_DB_PATH`, `PACKAGING_TOOL_MASTER_DB_DIR`, `_LOT_DB_DIR`, `_KANBAN_DB_DIR`, `_THRESHOLD_DB_DIR`, `_EXPORT_DIR`, `_LOG_DIR`, `_CONFIG_PATH`, `_LOCAL_DIR`, `_ADMIN_PASSWORD`, `_LOGIN_ID`, `_PC_NAME`, `_PYTHON`.
- The README says not to edit the defaults; use environment variables for development.

**Per-PC settings (`user_settings.py`):**
- Stored in `data/user_config.json`, which git ignores. It replaces the VBA `GetSetting`/`SaveSetting` registry calls and is re-read on every call.
- Holds: 拠点 (default L-1), theme, folder overrides, saved lot filters, password hash, log folder.

**`distribution.py`:**
- An exported `<app>\配布設定\設定.json` (plus `配置図\*.json`) is applied at startup, filling only settings the PC has left empty or unchanged.

**Settings screen** (`routes/settings.py`, `presenters/settings.py`, `settings.html`, `views/settings.js`):
- Tabs: run, status, master, source, behavior, password, distribution, filters, boards, history, logs, storage.
- Changing any shared-file location needs the admin password (`PROTECTED_LABELS` → `need_password`). The folder picker uses `/api/fs/list`.

## 6. Printing

**`printing.py`** replaces the VBA approach of writing to an Excel sheet and calling `PrintOut`:
- `PageSetup` (A4, landscape or portrait, margin at least 6 mm) becomes an `@page` CSS rule. `Report.add_sheet()` adds one page per `.sheet`.
- Helpers `table()` and `label_pairs()`. `editable()` makes cells editable on the preview and posts the edits back.
- `print_bar()` adds a 印刷する button (`window.print()`), 閉じる, and optionally 倉庫へ送る.
- `render_html()` returns the page.
- It produces only an HTML string. There is no PDF library, no Excel, and no label-printer, raw-printing or `win32print` code. A PDF is only possible through the browser's "PDFとして保存".

**`reports.py`** builds the content:
- **Lot貼付用 label:** A4 landscape. Left side: VC/寸法/パレット/梱包数/LotNo. Right side: an 引当 block (7 pt when there are 3 or more 引当), addresses, comments. A "K" circle is drawn when VC表 is empty.
- **切断依頼書:** A4 portrait.

**How a report is shown:**
- `GET /report/<label|cut-request|plan>` returns the HTML.
- The screen opens it with `window.open()`; the desktop app opens a separate Tauri window.
- Refusals are also returned as HTML pages.

**Other print pages:**
- `plan_report.html`: the placement diagram, rendered with `svgplan.js`.
- `/report/cut-sent/<id>` and `/report/import-diag`.

**Related:** `spec_sheet.py` fetches 包装仕様書 drawings over HTTP with `urllib.request` from a URL template set in settings.

**Out-of-date README:** the README still describes `print_report(direct=True)`, `os.startfile(path,"print")` and `open_with_system_print`. None of these exist any more.

## 7. File I/O

**CSV import:** none. There is no `csv.reader` anywhere. Inputs are sqlite3, plus Access (and xlsx via the vendor readers, which I did not check in detail) through 表を持ってくる.

**CSV export:**
- `order_export.py` (`export(conn, kind, start, end)`, kinds 集計 and 発注データ) and `board_usage.py`.
- Encoding `utf-8-sig`, written with `csv.writer` and `newline=""`.
- Code columns are written as `="058901"` (`excel_text`) so Excel keeps the leading zero.
- Output folder: `config.export_dir()` / `order_csv_dir()`, default `<app>/export`.

**Folder browsing (`presenters/fs_browse.py`):**
- `browse(path_text, access=False)` returns folder names and source-file names only (`.sqlite3`/`.db`, plus `.accdb`/`.mdb` when `access=True`), at most 300 entries. `_roots()` lists drives.
- Exposed as `GET /api/fs/list` (token required). It never returns file contents.

**Command-line import:** `scripts/import_source.py` (`--master-only`, `--lot-only`, `--check`) for Task Scheduler.

**Encoding rules:**
- Python, HTML, JS and Markdown are UTF-8.
- `.bat` and `.vbs` are CP932 with CRLF and no BOM. `.bat` files must be ASCII until the `chcp 932` line. `tests/test_launch_files.py` checks this.
- Source-data text may be CP932, so it is detected per file.
- `scripts/check_encoding.py` tells apart text that is only being read with the wrong encoding from data that is already corrupted in the file.

## 8. Errors and logging

**`logging_utils.py`** (stdlib `logging`):
- Line format: `"%(asctime)s | %(name)s | %(levelname)s | %(op)s%(message)s"`. `DailyFileHandler` switches to a new file when the date changes.
- Every request gets an operation id, written as `[id]` at the start of each log line from that request.
- ERROR and above get a reference number and are also written to a JSONL error file (with the last 40 log lines, traceback, user and PC).
- No console output under `pythonw`.

**`log_names.py`** follows the same rules as the sibling 日報複合ツール:
- Folder `<root>\packagingtool\`.
- Files `packagingtool_<PC>_YYYYMMDD.log`, `packagingtool_エラー記録_<PC>_YYYYMM.jsonl`, `packagingtool_取り込み診断_<PC>_YYYYMMDD.log`.
- Default root is `%LOCALAPPDATA%\PackagingTool\logs`. A shared folder can be set in settings (password needed); the PC name in each file name keeps machines apart.

**`trace_log.py`:**
- `apply_log_dir()` decides the log folder; `prune()` deletes old logs (90 days, error files 24 months).
- For investigating: `list_errors`, `find_error`, `operation_lines` (all lines from one operation), `why_why_text` (a なぜなぜ analysis template), `mask_input` (hides passwords), `slow_operations`.

**Other logs:**
- `user_log.py` is the VBA `UserLog` equivalent (the reasons behind a selection). `selection_log_store.py` keeps it as one JSONL file per day.
- `import_diag.py` writes the import diagnostic log.

**Request logging** (`app._register_trace`):
- Each request writes one line: `操作 … → 200 (Nms) 入力 {…}` on success, or `断り … → 422 code「msg」` on refusal.
- Unexpected exceptions return 500 with an "エラー番号".

**Frontend:**
- `toast.js`: ok 4 s, info 5 s, warn 8 s; errors stay until closed. `toastError` for `ApiError`.
- `errorlog.js` sends JS errors to `POST /api/client-error` and shows the reference number (at most 10 per page).
- `askbox.js` (confirm dialog), `screen.js` (overlay on an old tab), and an offline banner driven by `health.js`.

**Health route** (`GET /api/health`, no token):
- Returns: `app_id`, `version`, `app_root`, `mode`, `port`, `pid`, `ready`, `stage`, `startup_error`, `uptime_sec`, `screen_ok`, `modes`, `unsaved`, `auth`, `data_epoch`, `lot_plans_unseen`, `lot_plans_rev`, `job`.
- With `?beat=1` it also starts `retry_unsent_in_background()`.

## 9. Behaviour when left open for a long time

**Automatic exit** (`idle_exit.IdleWatch`, browser version only):
- The page sends `/api/alive` every 20 s.
- The app exits after 600 s of silence (`IDLE_SEC`), or 8 s after the page says it is closing.
- It never exits while a job is running, before any page has connected, or (without a close message) while there are unsaved edits.
- Hidden tabs count as alive, and any request counts as presence.
- After PC sleep it starts waiting again from zero (a gap over 30 s between wall-clock and monotonic time).
- `IDLE_SEC` was 90 s before VER4.8.114, and `docs/設計.md §2.6` still says 90 s.
- The desktop exe has no idle exit.

**Backend unreachable:** `health.js` polls every 15 s and when the tab gets focus, and shows the "バックエンドに接続できません" banner with 再接続 and 再読込.

**Old token after a restart:** requests get 401 "この画面は無効になりました…".

**Two tabs open** (`screen_lock`): the newest tab wins; the older one gets 409 `screen_taken` and an overlay with "このタブで続ける".

**Long jobs** (`jobs.JobRegistry`):
- Only one at a time (`JobBusy` otherwise). Steps are taken from progress messages. State is kept in `cache/jobs.json`; after a restart, a job that was running is shown as interrupted.
- The screen polls with `jobs.js` (every 0.7 s while running, 15 s idle) and shows progress in the ribbon via `running.js`.
- Shutdown and the idle exit both refuse while a job runs.

**Buttons while waiting** (`busy.js`): after 250 ms the pressed button shows a spinner and is disabled; after 1.2 s it shows elapsed seconds.

**Unsaved input:**
- `unsaved.js` asks before leaving if the server reports unsaved layout or map edits.
- `drafts.js` keeps half-typed input in `localStorage` and restores it only if the original value hasn't changed. Drafts expire, and passwords are never stored.

**Master data changed elsewhere:**
- `master_state` keeps a counter (`epoch`) that goes up on master edits, imports and permission re-reads.
- `/api/health` returns `data_epoch`. When it differs from `window.APP.dataEpoch`, `datasync.js` fires `tool:data-changed` and tells other tabs through `BroadcastChannel`.
- Per-table `table_rev()` lets the selection and layout sessions drop their cached rows.
- `auth_state` and `authsync.js` do the same for the admin login.

**Orders and permissions:**
- `refresh_orders(only_if_changed)` keeps orders current on long-open screens.
- `access_control.resolve_for_screen` re-reads permissions when the file changes, or every 30 s.
- `follow_grant()` switches mode if the current mode's permission was removed.

**Date change:**
- Logs start a new file each day.
- `work_context` keeps the current lot past midnight but shows a "M/Dから" chip.
- **New 仕掛台帳 data is not re-imported automatically at the day change.** It is only read at startup (if the file changed) or by a manual import; order tables still refresh on demand.

**Exit:** `stop()` closes keep-alive sockets. If shutdown takes longer than 6 s, the process calls `kill_children()` and then `os._exit(0)`.

## 10. Existing features that overlap

### 10.1 Lot lookup

**Single lot** (`lot_service.search_lot`, `_load_lot_info`, `_load_hiki`, `_load_odr`):
- Enter a 7-character lot number to get three blocks:
  - **ロット情報**, grouped by `presenters/lot.py:LOT_FIELD_GROUPS` into 品目 / 製造寸法 (板厚・板幅・板丈) / オーダー寸法 / 設備コース.
  - **引当情報**, sorted by 引当番号, each row flagged by `HIKI_ADJUSTED`, `HIKI_QUANTITY` or `HIKI_ALL`.
  - **受注情報** (`ODR_FIELDS`): 納入先名称, 包装仕様NO, 取引先名称, 送り先名称, 納送用コメント, 工場用コメント, VC_表, VC_裏.
- Business rules: dimensions swapped to BOX actuals for BOX courses, 包装仕様NO overridden to 1P0122, 試験指示票 required or not (`AdvanceCheck`), package-count calculation (`calc_total_packages`, `packages_by_order`).

**Lot list:**
- `lot_query.py` defines filterable columns (`COLUMNS`), operators by column type, and 引当 existence/count subqueries.
- `lot_browse_session` holds the filters; saved filters go to user settings.
- UI: `routes/lot.py`, `lot.html`, `_lot_modal.html`, `lotdetail.js`, `views/lot.js`, `views/lotlist.js`.

**Data source:** local tables 仕掛ロット, 仕掛引当 and 仕掛受注, imported from SIKALOT, SIKAHIKI and SIKAODR `.sqlite3`. These are host-system exports; the old VBA read the `.accdb` versions with ACE OLEDB at `\\nlmsrvngy03\Read\【New】仕掛\台帳\`.

### 10.2 Other overlapping areas

| Feature | What it does | Data |
|---|---|---|
| **予定ロット** (`lot_plans.py`) | A team leader assigns lots to production lines; PCs on that line get a notice. | Shared table where rows are only ever added. |
| **Orders to the warehouse** (`warehouse_service.py`, `presenters/warehouse.py`, `routes/warehouse.py`, `order_comments.py`, `cut_requests.py`, `order_export.py`) | Pallet and material purchase orders (資材パレット注文管理): create, confirm, unconfirm, cancel, comments, cut requests, CSV export. | Local, written back to 梱包資材マスタ.sqlite3. These are not AIM orders. |
| **`stock_reserve.py`** | Here "引当" means reserving **pallet stock** against a material order (パレット在庫引当 rows, 引当 − 持出 shown on the map). This is a different meaning from your 引当一覧. | Shared. |
| **Inventory** (`pallet_service.py`, `presenters/inventory.py`) | Pallet stock by location, receive and issue (with the optimistic UPDATE check), map editing. | PalletMaster, パレット入出庫履歴. |
| **Kanban** (`kanban_shelves.py`, `material_service.py`) | Low-stock kanban tables (看板_L1, 看板_AIM, …) mapped to shelves. | 看板マスタ.sqlite3. |
| **Shelf search** (`location_service.py`, `floor_plan.py`, `layout_session.py`) | Finds the nearest shelf and a walking-effort score. | BoardMaster データラベル + `floor_plan.json`. |
| **Reports** | §6. | — |
| **Master editing** | §4. | — |

### 10.3 Keyword grep

Searched the whole repo except `.git` and `vendor/`. Every hit, as `path:line`, is in Appendix A.

| Keyword | Hits | What they are |
|---|---|---|
| LOTINFO, ITAINFO, DIRINFO, JYOUBAN, ITAATSU, HYOUMEN | 0 | — |
| 歪, 定盤, 積合せ, 積合, 梱包実績, 公差, 校正 | 0 | — |
| 日報 | 18 hits in 11 files | All refer to 日報複合ツール or to rules shared with "ほかのツール(看板・日報)". |
| AIM | 32 hits in 18 files | Line or location name. `outbox_sync.py:57,624` match because `STALE_CLAIM_MINUTES` contains "AIM" (false positive). |
| HIKI | 93 hits in 24 files | The SIKAHIKI file name and the `HIKI_*` flags. |
| 引当 | 382 hits in 51 files | Lot allocation (仕掛引当) and pallet stock reservation (在庫引当). |
| オーダー | 416 hits in 47 files | Mostly オーダー板厚/板幅/板丈, オーダー meaning 受注番号, and EXオーダー. |
| 板厚 | 283 hits in 50 files | Lot dimensions, 保護材 ranges, reports. |
| ラベル | 270 hits in 55 files | Mostly データラベル (shelf IDs like lblItem…), plus the Lot貼付用 label. |

### 10.4 Sibling repos

From `list_repos`; names only, I did not look inside: vba-daily-report-python-migration, vba-inspection-sheet-python-migration, packing-details-python-web, packing-pena-label-python-web, packing-material-calculation-python-web, all-tools (統合ツール), python-business-tools-launcher, accdb_converter, db-viewer. Some of these may already cover 日報 or labels — worth checking.

## 11. Tests

**Layout of `tests/`** (144 entries):
- `test_*.py`: unittest `TestCase` classes, many with Japanese method names.
- `tests/__init__.py` points logs, config, the local folder and the DB to temp folders before `packaging_tool` is imported.
- `_isolation.py` fixes those paths if the tests were run without `-t .`; `test_isolation.py` checks it.
- `_web.py` provides `TOKEN`, `memory_db()` (`:memory:` + `db.apply_schema`), `bind_db(case, routes, conn)` (patches `routes.get_db` and undoes it on cleanup), `make_client(mode, port, ready, grant)` and `auth()`.
- `conftest.py` has a pytest fixture that sends `import_diag` output to a temp path.
- `tests/js/*.mjs` test JS logic under Node.
- `tests/golden/selection_placement.json` holds 41 real pallet/product cases.

**How tests run:**
- README: `python3 -m unittest discover -s tests -t . -v` (`-t .` is required).
- CI and the handover notes use `python -m pytest -q -p no:cacheprovider` (or `-p no:logging`): about 3,000 tests, about 2.5 minutes.
- Tests that need the real shared `.sqlite3` files are skipped when the files are missing.

**Guard tests:**
- `test_no_tkinter.py`, `test_launch_files.py`.
- `test_app_config.py`: version format, a changelog section for the current version, an up-to-date changelog index and constants doc.
- `test_web_settings.RepoRootTests.ALLOWED`: only allowed top-level entries may be tracked.
- `test_screen_layout.py`, `test_data_sync.py`, and a test that compares `docs/モード一覧.md` with the code.

**Scripts:** `compare_ui.py` (compare against the golden file), `check_contrast.py`, `desktop_smoke.py`, and Playwright UI checks (development only).

## 12. README, docs and conventions

**README.md** records the business spec:
- How the VBA forms map to the 7 screens: ロット検索=`CreatePage1`, 資材選択=`MaterialMasterForm`, 簡易在庫=`UFMAP`, 倉庫連携=`frmWarehouseOrder`/`frmSendConfirm`, 棚検索=`frmLayout`, 選定ログ=`txtUserLog`, plus 設定.
- VBA quirks kept on purpose, and VBA dead code not ported (with how that was proven).
- Access→SQLite differences: AUTOINCREMENT instead of `MAX+1`, placeholders instead of `BuildSQLLiteral`, optimistic UPDATEs.
- How to start and stop, where data lives, import, tests, folder layout.
- How large modules are split: `data_sync`→`sync_*`, `master_admin`→`master_*`, `board_selection_algorithm`→`board_selection_*`.

**docs/設計.md**: the design rules, security, modes and permissions, API list, the write lock (§8.5), known gaps (real-size labels unverified, no master change history, no bulk CSV edit), and a VBA→Python glossary: `frmProgress`→`jobs.py`, `GetSetting`→`user_settings.py`, `PrintOut`→HTML.

**docs/UIUX設計指針.md**: UI rules based on cognitive psychology (Gestalt, Fitts, Hick, working memory), designed for a 1920×1080 screen, colour rules, and a checklist.

**Other docs:**
- `はじめに読む_起動と使い方.md` (operator manual), `デスクトップ版.md`, `ランチャー連携.md`.
- `決め打ちの値一覧.md` (generated by `scripts/make_constants_doc.py`), `モード一覧.md`, `データラベルの書き方.md`, `BoardMasterに拠点を足す.md`, `疲労度の計算.md`.
- Handover notes: `引き継ぎ_2026-10-09_VER4.7.11.md` and `引き継ぎ_2026-10-10_VER4.8.8.md`.

**No CLAUDE.md.** `.claude/settings.json` only registers a session-start hook (`.claude/hooks/session-start.sh`), which in cloud sessions creates a venv at `~/.cache/python-web-tools/venv` and installs `requirements.txt` and pytest.

**Working rules from the handover notes (§1 and §6-2):**
- Reply in Japanese, explain concretely what appears on screen, and say what was not verified.
- After a handover, don't change code until the user has confirmed.
- Workflow:
  1. Fix.
  2. Run the full tests.
  3. Break the code on purpose to see the tests fail.
  4. Check in Playwright.
  5. Bump the version in 5 places.
  6. Add a changelog section.
  7. Regenerate the changelog index and the constants doc.
  8. Commit with the `Co-Authored-By` and `Claude-Session` trailers, push to `claude/inventory-data-import-x3wedf`, and check CI by commit SHA.
- Don't merge `origin/claude/master-sort-numeric`, and don't force-push.

**Code style:** long Japanese docstrings explaining *why*, often quoting shop-floor feedback (現場の声); type hints; `from __future__ import annotations`; dataclasses; `REFUSE_*` constants for refusal reasons; a strong rule that each fact has exactly one source.

**Internal spec:** the docs constantly cite 社内「汎用Webアプリ作成 基盤仕様書」, which is not in the repo.

## 13. Versioning

- `config/app.json` `"version": "4.8.114"` is the single source. `app_config.version_label()` shows it as "VER4.8.114" in the ribbon, waiting page, settings and `/api/health`, and it is the `?v=` cache-buster for static files.
- Must be kept in sync: README line 1, `src-tauri/tauri.conf.json`, `src-tauri/Cargo.toml`, `Cargo.lock` line 2372.
- **Changelog** (`docs/変更履歴.md`, 10.7k lines):
  - Major/minor/patch is decided by what the shop floor would have to relearn.
  - New `## VERx.y.z` sections go right after `<!-- 目次ここまで -->`; headings carry a category word.
  - The index is regenerated with `scripts/make_changelog_index.py`, and `test_app_config.py` checks it.
- Commit messages look like "VER4.8.114 <短い要約>".

## 14. What this means for the migration (my assessment)

**Your constraint conflicts with this repo.** Adding your tool as a screen here means:
- Line PCs need Python plus Flask and waitress installed with pip.
- The UI must be HTML/JS, because tkinter is banned by a test.

Options:
- Bundle Flask and its dependencies as pure-Python libraries, the same way `vendor/accdb_converter/_libs` is done. This is not done today and would change how the tool is installed.
- Build a separate stdlib/tkinter tool that reuses the Flask-free modules: `sqlite_toolkit`, `source_db`, `outbox_sync`, `logging_utils`/`log_names`/`trace_log`, `jobs`, `printing`, `user_settings`, `app_config`.

**Access bridge:** there is nothing to reuse for ADODB. The pattern to copy is `table_bring._run_child` / `kill_children` / one JSON line on stdout.

**引当一覧 / オーダー一覧:** the 仕掛台帳 import may already hold that data if it comes from the same host system. Whether the AIM exports are the same data is unknown; there is no AIM integration here.

**積合せ票, labels, 日報:** these fit the `printing.Report` + `/report/<name>` pattern. There is no label-printer path, and the docs flag real-size labels as needing a check on the actual printer.

**Entirely new work:** reading CSVs per lot/plate folder, tolerance judgement, 歪 analysis, 校正 records, the 公差外 list.

**Docs that disagree with the code:**
- Idle timeout: `docs/設計.md` says 90 s, the code says 600.
- The README printing API no longer exists.
- The README says "Flask と waitress の2つだけ", but that is really 8 packages including dependencies.
- The `work_context` docstring says field and material modes run as separate processes; modes can now be switched inside one process.

---

## Appendix A — every keyword hit (whole repo excluding .git and vendor/)

Keywords with zero hits: LOTINFO, ITAINFO, DIRINFO, JYOUBAN, ITAATSU, HYOUMEN, 歪, 定盤, 積合せ, 積合, 梱包実績, 公差, 校正.

### AIM — 32 hits (all lines)

```
packaging_tool/line_names.py:10:    L-1 / LVC / HVC / 機側 / AIM / コイル / トット / バランサー / NS1
packaging_tool/line_names.py:26:OFFICIAL: tuple[str, ...] = ("L-1", "LVC", "HVC", "機側", "AIM", "コイル", "トット", "バランサー", "NS1")
packaging_tool/presenters/settings.py:1029:  "正規の呼び名で書くと(L-1 / LVC / HVC / 機側 / AIM / …"
packaging_tool/config.py:83:        r"\\nlmfangyshrd\各課共有\0130_日軽稲沢\梱包課\AIM\【■】_参照用ファイル")))
packaging_tool/config.py:430:    "看板_大板小板", "看板_AIM", "看板_HVC", "看板_LVC", "看板_L1", "看板_コイル",
packaging_tool/outbox_sync.py:57:STALE_CLAIM_MINUTES = 10            (false positive)
packaging_tool/outbox_sync.py:624:  f"-{STALE_CLAIM_MINUTES} minutes"  (false positive)
packaging_tool/schema.sql:435:CREATE TABLE IF NOT EXISTS 看板_AIM (
app/routes/lot.py:116:  "(L-1 / LVC / HVC / 機側 / AIM / コイル / トット / バランサー / NS1。…"
README.md:645:写っている棚(L1/HVC/LVC/AIM/SVC/中板18-22/小板13-16等)
tests/test_material_service.py:146,159 (INSERT INTO 看板_AIM)
tests/test_lot_plans.py:163,177,182,185
tests/test_source_db.py:35 (shared path …\梱包課\AIM)
tests/test_web_settings.py:237 ; tests/test_data_sync.py:1433 ; tests/test_kanban_shelves.py:66
tests/js/lotplans_fold.mjs:59,68
docs/疲労度の計算.md:367 ; docs/変更履歴.md:163,477,479,528,9678 ; docs/はじめに読む_起動と使い方.md:158,789,999,1001
```

### 日報 — 18 hits (all lines)

```
packaging_tool/access_control.py:330  ほかのツール(看板・日報)と同じ読み方
packaging_tool/line_names.py:7,55      ほかのツール(看板・日報)と同じ
packaging_tool/config.py:47            日報複合ツールに合わせた決まり
packaging_tool/logging_utils.py:50     日報複合ツールに合わせた
packaging_tool/log_names.py:1          ログの置き場所と名前の決まり(日報複合ツールに合わせる)
packaging_tool/trace_log.py:12,86
app/templates/settings.html:995
tests/test_logging_utils.py:89 ; tests/test_trace_log.py:148,297,301 (297/301 = fixture string "日報")
docs/変更履歴.md:134,136,478 ; docs/はじめに読む_起動と使い方.md:156,1163
```

### HIKI — 93 hits (`path (count): lines`)

```
README.md (1): 825
app/routes/lot.py (1): 564
app/static/js/lotdetail.js (1): 174
app/templates/settings.html (1): 380
docs/はじめに読む_起動と使い方.md (7): 228,232,239,257,258,269,274
docs/変更履歴.md (10): 691,706,707,712,717,1955,2518,7051,7761,8499
packaging_tool/config.py (2): 145,248
packaging_tool/import_specs.py (1): 575
packaging_tool/lot_query.py (8): 30,31,102,105,112,127,132,134
packaging_tool/lot_service.py (10): 15,70,71,72,288,537,539,541,675,831
packaging_tool/presenters/settings.py (2): 103,963
packaging_tool/reports.py (2): 163,165
packaging_tool/schema.sql (2): 567,669
packaging_tool/source_db.py (1): 407
packaging_tool/sync_import.py (1): 553
tests/test_data_sync.py (2): 102,936
tests/test_lot_query.py (1): 221
tests/test_lot_second_dir.py (11): 93,112,113,136,137,140,143,549,559,565,647
tests/test_lot_service.py (19): 347,489,494,500,507,513,519,525,526,534,535,541,546,566,573,580,600,606,611
tests/test_ls4lot_settings.py (3): 4,5,195
tests/test_outputs_presenter.py (3): 39,46,54
tests/test_real_master.py (2): 266,270
tests/test_web_lot.py (1): 678
tests/test_web_lot_list.py (1): 108
```

### 引当 — 382 hits

```
README.md (7): 208,253,263,281,478,480,830
app/routes/lot.py (13): 4,20,23,528,556,560,562,565,566,567,573,583,597
app/routes/warehouse.py (1): 464
app/shell.py (1): 57
app/static/css/components.css (2): 866,935
app/static/js/busy.js (1): 150
app/static/js/lotdetail.js (8): 170,173,174,183,184,195,210,523
app/static/js/views/lot.js (1): 5
app/templates/_lot_modal.html (3): 27,54,58
app/templates/lot.html (1): 159
app/templates/manual.html (4): 135,139,193,210
app/templates/warehouse.html (1): 67
docs/UIUX設計指針.md (2): 238,263
docs/はじめに読む_起動と使い方.md (5): 242,530,615,616,799
docs/変更履歴.md (62): 673,1689,1690,1726,1728,1730,1844,1846,1850,1854,1859,1860,1861,1884,1885,1893,1894,1899,1900,1901,2924,3537,3607,3609,3611,3612,3613,3614,3615,3738,3754,3755,3757,3758,3759,6266,6719,6731,6748,7759,7761,7767,7768,7771,7778,8474,8495,8497,8500,8502,8506,8508,8509,8515,8517,8519,8523,8528,8532,8535,9322,9327
docs/設計.md (2): 397,407
packaging_tool/config.py (4): 145,415,416,417
packaging_tool/db.py (4): 205,218,219,220
packaging_tool/import_specs.py (6): 224,226,626,629,630,632
packaging_tool/lot_query.py (19): 30,31,76,79,83,102,104,109,110,111,126,127,130,131,133,134,396,440,441
packaging_tool/lot_service.py (46): 3,19,69,70,71,275,278,279,280,282,292,294,295,306,319,524,527,528,533,534,535,546,593,600,603,636,639,673,676,679,682,686,689,692,696,697,707,711,749,750,786,795,798,811,830,832
packaging_tool/pallet_service.py (1): 757
packaging_tool/presenters/inventory.py (1): 360
packaging_tool/presenters/lot.py (6): 11,346,349,354,369,371
packaging_tool/presenters/outputs.py (3): 512,514,524
packaging_tool/presenters/selection.py (1): 263
packaging_tool/presenters/settings.py (1): 1456
packaging_tool/reports.py (12): 142,158,160,164,166,167,171,173,174,246,255,262
packaging_tool/schema.sql (18): 405,406,407,408,409,410,412,423,424,669,671,675,676,677,679,680,683,686
packaging_tool/stock_reserve.py (12): 1,8,23,45,64,86,90,92,238,244,261,278
packaging_tool/sync_import.py (1): 595
packaging_tool/sync_refresh.py (1): 131
packaging_tool/sync_writeback.py (3): 94,123,173
packaging_tool/warehouse_service.py (2): 159,160
packaging_tool/work_context.py (1): 91
tests/test_busy_wiring.py (3): 12,64,69
tests/test_handoff_vba_spec.py (5): 7,220,221,231,232
tests/test_lot_plans.py (1): 235
tests/test_lot_query.py (11): 221,231,235,243,249,250,270,272,282,284,290
tests/test_lot_second_dir.py (23): 61,62,93,96,98,111,112,113,119,137,140,143,149,151,152,491,496,499,502,507,636,647,660
tests/test_lot_service.py (18): 47,211,329,333,341,343,345,348,349,350,366,382,394,401,409,499,506,518
tests/test_ls4lot_settings.py (2): 82,87
tests/test_order_pick.py (4): 4,44,45,197
tests/test_outputs_presenter.py (1): 5
tests/test_protec_rules.py (1): 283
tests/test_real_master.py (6): 254,256,257,258,261,268
tests/test_reports.py (8): 39,40,41,42,48,50,51,55
tests/test_stock_reserve.py (17): 1,9,10,12,100,111,128,139,147,149,162,180,189,264,279,360,399
tests/test_web_lot.py (14): 405,406,416,429,518,526,673,675,677,679,700,708,714,864
tests/test_web_lot_list.py (11): 89,92,93,95,101,103,107,108,110,117,119
tests/test_web_warehouse.py (1): 841
```

### オーダー — 416 hits

```
README.md (3): 298,378,478
app/routes/lot.py (15): 449,450,526,529,530,532,533,534,535,550,562,565,566,587,588
app/routes/warehouse.py (10): 225,236,238,252,272,441,512,514,515,532
app/static/css/lotmodal.css (1): 96
app/static/js/lotdetail.js (4): 175,199,235,236
app/static/js/views/warehouse.js (7): 809,1028,1030,1032,1044,1061,1070
app/templates/catalog.html (2): 160,161
app/templates/manual.html (6): 139,159,208,210,211,212
app/templates/selection.html (1): 877
app/templates/warehouse.html (2): 70,71
docs/UIUX設計指針.md (3): 47,48,57
docs/はじめに読む_起動と使い方.md (7): 799,800,801,802,803,928,929
docs/モード一覧.md (14): 83,109,117,241,242,243,252,254,259,261,272,273,276,303
docs/変更履歴.md (70): 401,402,773,776,780,781,810,813,846,1068,1070,1073,1074,1075,1079,1081,1095,1097,1149,1523,1526,1528,1529,1530,1531,1532,1533,1534,1535,1537,1538,1566,1568,1651,1654,1684,1686,1688,1690,1691,1692,1694,1704,1721,1723,1724,1727,1730,1731,1733,1734,1735,1736,1737,1738,1739,1740,1741,1744,1745,1747,2139,2141,3031,8500,8501,8519,8601,8610,10385
packaging_tool/board_selection_protec.py (1): 3
packaging_tool/import_specs.py (16): 312,439,440,441,442,443,444,457,458,459,460,461,462,590,591,592
packaging_tool/lot_query.py (4): 120,144,145,146
packaging_tool/lot_service.py (14): 164,165,166,489,490,491,635,636,638,676,677,813,814,815
packaging_tool/master_browse.py (2): 162,163
packaging_tool/master_columns.py (3): 77,87,89
packaging_tool/master_common.py (1): 69
packaging_tool/pallet_limit_rules.py (12): 16,18,19,25,52,54,55,56,75,76,77,138
packaging_tool/presenters/lot.py (5): 26,44,45,46,47
packaging_tool/presenters/outputs.py (21): 338,406,410,425,443,449,451,452,453,480,482,495,505,514,515,516,525,526,579,580,597
packaging_tool/presenters/selection.py (11): 299,319,373,535,610,645,666,674,675,677,1304
packaging_tool/presenters/warehouse.py (17): 49,50,101,102,103,135,346,361,364,369,377,378,380,382,388,413,414
packaging_tool/protec_rules.py (17): 12,13,14,19,43,44,45,53,54,55,60,62,63,64,66,67,68
packaging_tool/reports.py (1): 255
packaging_tool/schema.sql (19): 295,296,299,595,596,597,731,742,743,744,745,746,747,780,781,782,783,784,785
packaging_tool/selection_session.py (3): 531,532,533
packaging_tool/special_packaging.py (3): 16,92,141
packaging_tool/sync_writeback.py (1): 196
packaging_tool/warehouse_service.py (1): 264
packaging_tool/work_context.py (5): 91,92,93,168,172
tests/test_condition_tables_review.py (14): 16,81,107,109,140,155,158,159,175,200,201,204,207,224
tests/test_handoff_vba_spec.py (2): 232,233
tests/test_lot_query.py (2): 464,465
tests/test_lot_second_dir.py (1): 386
tests/test_lot_service.py (4): 23,345,348,349
tests/test_order_pick.py (35): 1,4,5,6,7,44,77,89,93,110,120,127,128,129,142,155,162,171,172,173,175,182,193,195,196,207,216,221,231,237,244,264,265,281,291
tests/test_orderer.py (1): 5
tests/test_pallet_limit_rules.py (25): 171,189,197,201,207,221,222,223,224,232,239,246,260,261,278,298,304,305,310,311,476,489,490,493,501
tests/test_protec_rules.py (16): 47,48,66,67,68,132,153,175,176,201,272,285,333,334,343,345
tests/test_selection_presenter.py (3): 359,398,416
tests/test_special_packaging.py (1): 337
tests/test_web_lot.py (9): 206,232,283,284,288,294,295,677,679
tests/test_web_selection.py (1): 150
```

### 板厚 — 283 hits

```
README.md (6): 258,261,267,283,382,845
app/__init__.py (1): 59
app/routes/lot.py (1): 21
app/static/css/lotmodal.css (1): 96
app/templates/_lot_modal.html (1): 47
docs/UIUX設計指針.md (4): 48,56,57,113
docs/はじめに読む_起動と使い方.md (7): 243,245,250,254,261,453,608
docs/モード一覧.md (6): 80,103,241,254,273,303
docs/変更履歴.md (43): 776,813,1068,1073,1144,1153,1386,1397,1788,1790,1798,1967,2130,2134,2135,2143,2404,2405,2408,2451,2464,2466,2468,2480,2482,2491,2506,2510,2511,2515,3615,4881,4989,5446,5731,6453,9083,9457,9463,9464,9469,10385,10386
docs/引き継ぎ_2026-10-09_VER4.7.11.md (1): 64
docs/引き継ぎ_2026-10-10_VER4.8.8.md (2): 68,131
docs/設計.md (1): 243
packaging_tool/db.py (1): 225
packaging_tool/import_specs.py (9): 261,262,263,457,458,587,590,595,619
packaging_tool/lot_query.py (6): 85,140,144,166,206,402
packaging_tool/lot_service.py (20): 46,56,88,104,105,106,123,161,164,188,224,230,261,369,411,430,431,486,489,502
packaging_tool/master_common.py (1): 63
packaging_tool/material_service.py (2): 170,189
packaging_tool/pallet_auto_select.py (5): 117,119,217,221,252
packaging_tool/pallet_common.py (2): 12,432
packaging_tool/pallet_limit_rules.py (5): 16,54,75,123,221
packaging_tool/pallet_list.py (3): 253,397,398
packaging_tool/placement_render.py (1): 564
packaging_tool/presenters/lot.py (7): 26,40,45,84,235,244,329
packaging_tool/presenters/selection.py (6): 299,461,462,558,583,630
packaging_tool/protec_rules.py (2): 3,12
packaging_tool/reports.py (1): 35
packaging_tool/schema.sql (17): 199,200,211,212,213,592,595,600,622,627,637,639,651,731,742,743,775
packaging_tool/special_packaging.py (2): 141,195
packaging_tool/sync_import.py (7): 600,604,612,769,771,813,819
packaging_tool/sync_sources.py (2): 207,209
packaging_tool/tiling_algorithm.py (1): 856
tests/test_audit_fixes.py (1): 89
tests/test_board_selection_service.py (7): 254,262,358,672,674,702,799
tests/test_condition_tables_review.py (3): 81,155,158
tests/test_data_sync.py (3): 641,669,678
tests/test_lot_query.py (13): 36,69,169,196,199,203,204,364,383,386,462,464,466
tests/test_lot_second_dir.py (27): 196,201,209,210,211,214,216,218,222,224,226,232,241,278,286,289,332,342,345,349,373,424,425,430,432,527,535
tests/test_lot_service.py (20): 22,23,25,31,34,125,132,133,172,194,234,238,245,247,254,257,264,266,275,417
tests/test_ls4lot_settings.py (1): 34
tests/test_material_service.py (1): 124
tests/test_pallet_limit_rules.py (7): 189,222,260,304,310,489,493
tests/test_pallet_symbol.py (1): 8
tests/test_placement_render.py (1): 590
tests/test_protec_rules.py (2): 6,285
tests/test_real_master.py (3): 274,282,289
tests/test_selection_presenter.py (1): 467
tests/test_special_packaging.py (1): 337
tests/test_web_lot.py (15): 124,133,142,151,158,164,175,206,209,210,284,566,936,937,940
tests/test_web_selection.py (2): 330,331
```

### ラベル — 270 hits

```
.gitattributes (1): 5
README.md (12): 23,245,313,315,317,318,347,453,636,637,650,653
app/routes/settings.py (1): 159
app/routes/warehouse.py (3): 361,950,971
app/static/css/base.css (2): 75,78
app/static/css/components.css (1): 275
app/static/js/views/layout.js (2): 65,201
app/static/js/views/warehouse.js (4): 359,363,934,942
app/templates/layout.html (5): 136,139,140,150,233
docs/BoardMasterに拠点を足す.md (4): 20,45,62,71
docs/UIUX設計指針.md (3): 115,331,710
docs/はじめに読む_起動と使い方.md (9): 186,191,788,866,870,887,985,1005,1264
docs/データラベルの書き方.md (10): 1,3,30,50,62,90,99,100,103,113
docs/変更履歴.md (42): 265,292,515,570,886,901,913,916,983,985,986,987,989,994,996,997,998,999,1006,1013,1016,1029,3418,5578,5628,5663,5666,5681,5685,5756,5766,5844,5878,6060,6083,6158,6159,6182,6188,6189,6193,7428
docs/疲労度の計算.md (3): 184,346,350
docs/設計.md (1): 728
packaging_tool/board_selection_algorithm.py (2): 139,140
packaging_tool/board_selection_service.py (1): 163
packaging_tool/floor_plan.py (4): 8,9,18,105
packaging_tool/import_specs.py (2): 161,240
packaging_tool/kanban_shelves.py (3): 26,36,110
packaging_tool/layout_session.py (12): 76,91,134,148,188,307,385,543,560,692,693,704
packaging_tool/location_service.py (38): 6,7,9,10,11,14,70,72,74,107,112,116,145,147,168,181,182,194,200,251,256,272,278,303,308,313,331,334,340,346,350,353,366,369,379,382,388,391
packaging_tool/master_columns.py (7): 71,72,73,74,75,79,81
packaging_tool/material_service.py (4): 270,293,302,313
packaging_tool/presenters/layout.py (6): 10,36,49,119,151,217
packaging_tool/presenters/selection.py (2): 284,753
packaging_tool/presenters/settings.py (1): 284
packaging_tool/presenters/warehouse.py (2): 110,142
packaging_tool/printing.py (2): 35,474
packaging_tool/schema.sql (4): 95,105,117,759
packaging_tool/selection_session.py (2): 252,324
packaging_tool/special_packaging.py (3): 82,409,411
tests/test_angle_service.py (1): 125
tests/test_base_points_master.py (8): 1,3,5,27,127,129,140,141
tests/test_board_scoring.py (3): 176,187,189
tests/test_board_selection_algorithm.py (2): 2100,2101
tests/test_board_selection_service.py (3): 190,191,192
tests/test_board_usage_shared.py (1): 35
tests/test_condition_tables_review.py (1): 60
tests/test_cut_vs_carry.py (3): 9,63,66
tests/test_data_sync.py (7): 595,597,607,609,688,1344,1855
tests/test_fatigue_consistency.py (2): 64,148
tests/test_handoff.py (3): 44,51,205
tests/test_launch_files.py (2): 78,157
tests/test_location_service.py (13): 78,136,175,182,191,210,220,226,259,269,279,289,292
tests/test_lot_plans.py (4): 486,694,696,707
tests/test_master_admin.py (1): 39
tests/test_master_follow_modes.py (1): 136
tests/test_master_state.py (1): 73
tests/test_selection_presenter.py (1): 163
tests/test_stock_aware.py (1): 133
tests/test_web_layout.py (11): 42,166,204,214,239,256,265,316,344,917,929
tests/test_web_master.py (1): 192
tests/test_web_warehouse.py (2): 919,973
```