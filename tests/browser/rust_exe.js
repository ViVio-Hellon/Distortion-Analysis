// exe(Rust)をブラウザ版で本当に起動し、本物のブラウザ(Chromium)で画面の操作と印刷の見た目を確かめる。
//   node tests/browser/rust_exe.js <exe のパス>
// Python は使わない。画面の操作は screens.js、印刷の見た目は measure_print.js(前の版の試験と同じもの)。
// 共有フォルダ・実データは使わない(一時フォルダに試験の世界を作る)。
"use strict";
const fs = require("fs");
const os = require("os");
const path = require("path");
const { spawn, spawnSync } = require("child_process");

const ROOT = path.resolve(__dirname, "..", "..");
const EXE = path.resolve(process.argv[2] || "");
const VERSION = JSON.parse(fs.readFileSync(path.join(ROOT, "config", "app.json"), "utf-8")).version;
const LOT = { folder: "117", lot: "H573N50 N68544B 00000000", plate: "P001", test: "0" };
const TEST_LOT = { folder: "200", lot: "2561201", plate: "P001", test: "1" };
const PAGES = ["/lots", "/analysis", "/got", "/calibration", "/zeropoint", "/settings", "/report", "/hiki", "/pending", "/checksheet"];
const SHEETS = ["帳票", "表題", "積合せ票", "目視チェックシート", "校正記録", "HIZUMI"];

const fails = [];
let checks = 0;
function ok(cond, msg) { checks++; if (!cond) { fails.push(msg); console.error("× " + msg); } }
function eq(a, b, msg) { ok(JSON.stringify(a) === JSON.stringify(b), `${msg}: ${JSON.stringify(a)} ≠ ${JSON.stringify(b)}`); }

function copyDir(src, dst) {
  fs.mkdirSync(dst, { recursive: true });
  for (const e of fs.readdirSync(src, { withFileTypes: true })) {
    const s = path.join(src, e.name), d = path.join(dst, e.name);
    if (e.isDirectory()) copyDir(s, d); else fs.copyFileSync(s, d);
  }
}

function ymd(d) { return `${d.getFullYear()}${String(d.getMonth() + 1).padStart(2, "0")}${String(d.getDate()).padStart(2, "0")}`; }

function world() {
  const base = fs.mkdtempSync(path.join(os.tmpdir(), "aim_rust_exe_"));
  const w = { base, nas: path.join(base, "nas"), kousei: path.join(base, "kousei"), shikake: path.join(base, "shikake"),
              out: path.join(base, "out"), data: path.join(base, "data"), lock: path.join(base, "lock") };
  copyDir(path.join(ROOT, "tests", "fixtures", "nas"), w.nas);
  for (const d of [w.kousei, w.shikake, w.out, w.data, w.lock]) fs.mkdirSync(d, { recursive: true });
  // 校正値Load が読む、今日の KOUSEI ファイル(前の版の試験と同じ中身)
  const kf = path.join(w.kousei, ymd(new Date()) + "_120000");
  fs.mkdirSync(kf);
  fs.writeFileSync(path.join(kf, path.basename(kf) + "_KOUSEI.csv"), "HIZUMI\r\n40.022,10.137\r\n0.022,10.053,15.07\r\n-0.007,10.021,15.013\r\n");
  // その日の仕掛テキスト(H573N51 に引当1件、オーダー 40424020 の VC 208PRFI)。半角だけなので CP932 と同じ
  const line = Array(6400).fill(" ");
  const put = (arr, pos, text) => { for (let i = 0; i < text.length; i++) arr[pos - 1 + i] = text[i]; };
  [[1, "00000001"], [11, "40424020"], [21, "H573N51"], [31, "N050395"], [1151, "01"], [1153, "KEN "], [1185, "    1000"],
   [1201, "    1000"], [1217, "250919"], [941, "  100.0"], [3173, "  1000.0"], [3189, "  1000.0"], [3692, "A"], [3693, "923"],
   [595, "  10.000"], [603, "  1528.0"], [611, "  3053.0"]].forEach(([p, t]) => put(line, p, t));
  // 204 の「ﾀｲﾜﾝ」(半角カナ)は CP932 で1文字1バイト
  const head = Buffer.from(line.join(""), "latin1");
  Buffer.from([0xc0, 0xb2, 0xdc, 0xdd]).copy(head, 203);
  fs.writeFileSync(path.join(w.shikake, `sikahik${ymd(new Date())}.txt`), Buffer.concat([head, Buffer.from("\r\n")]));
  const oline = Array(4900).fill(" ");
  put(oline, 2, "40424020"); put(oline, 251, "208PRFI");
  fs.writeFileSync(path.join(w.shikake, `sikaodr${ymd(new Date())}.txt`), " ".repeat(10) + "\r\n" + oline.join("") + "\r\n");
  // 設定(前の版と同じ settings.json の形)
  fs.writeFileSync(path.join(w.data, "settings.json"), JSON.stringify({
    nas_data_dir: w.nas, hizumi_hosei_dir: path.join(w.nas, "Hizumi"), kousei_dir: w.kousei,
    calib_output_dirs: [path.join(w.out, "校正履歴")], excel_output_dir: path.join(w.out, "AIM出力"),
    shikake_text_dir: w.shikake, shikake_source: "offline", shikake_db_dir: path.join(w.shikake, "なし"),
  }, null, 2));
  return w;
}

function env(w) {
  return { ...process.env, INSPECTION_TOOL_DATA_DIR: w.data, AIM_LOCK_DIR: w.lock, AIM_TOOL_NO_DIALOG: "1" };
}

function start(w) {
  return new Promise((resolve, reject) => {
    const p = spawn(EXE, ["--browser", "--no-browser", "--launcher-protocol", "1"], { env: env(w), stdio: ["ignore", "pipe", "pipe"] });
    let buf = "";
    const timer = setTimeout(() => reject(new Error("ready が来ません: " + buf)), 60000);
    p.stdout.on("data", (d) => {
      buf += d.toString("utf-8");
      for (const l of buf.split("\n")) {
        try { const j = JSON.parse(l); if (j.event === "ready") { clearTimeout(timer); resolve({ proc: p, url: j.url }); } } catch (e) { /* 途中 */ }
      }
    });
    p.on("exit", (c) => reject(new Error("exe が終わりました: " + c + " " + buf)));
  });
}

function runScript(script, payload) {
  const f = path.join(os.tmpdir(), `aim_job_${process.pid}_${Date.now()}.json`);
  fs.writeFileSync(f, JSON.stringify(payload));
  const r = spawnSync(process.execPath, [path.join(__dirname, script), f], { encoding: "utf-8", maxBuffer: 64 * 1024 * 1024, timeout: 600000 });
  fs.unlinkSync(f);
  if (r.status !== 0) throw new Error(`${script} が失敗しました:\n${(r.stderr || "").slice(-3000)}`);
  return JSON.parse(r.stdout);
}

async function main() {
  if (!fs.existsSync(EXE)) throw new Error("exe がありません: " + EXE);
  const w = world();
  const { proc, url } = await start(w);
  const base = url.replace(/\/$/, "");
  const html = await (await fetch(base + "/lots")).text();
  const token = (html.match(/token: "([^"]+)"/) || [])[1];
  ok(!!token, "画面にトークンが入っている");
  const api = async (method, p, body) => {
    const r = await fetch(base + p, { method, headers: { "X-Tool-Token": token, "Content-Type": "application/json" }, body: method === "POST" ? JSON.stringify(body || {}) : undefined });
    return r.json();
  };
  const st = await api("GET", "/api/calib");
  await api("POST", "/api/calib/clear", { version: st.version });

  // ---- 画面の操作 ----
  const r = runScript("screens.js", { base, lot: LOT, testLot: TEST_LOT, pages: PAGES });
  for (const p of PAGES) {
    const g = r.pages[p];
    eq(g.errors, [], `${p}: 画面のエラー`);
    ok(!g.jsfail, `${p}: 「画面の部品を読み込めません」の帯が出ています`);
    eq(g.ver, "VER" + VERSION, `${p}: 版`);
    eq(g.appJs, 1, `${p}: app.js が2回読まれています`);
    ok(g.beats <= 1, `${p}: 開いた直後の心拍が ${g.beats} 本(1本のはず)`);
  }
  const flow = (name) => { const f = r.flows[name]; ok(f && f.ok, `${name}: ${f && f.error}`); eq(f ? f.errors : null, [], `${name}: エラー`); return f || {}; };
  let f = flow("歪・板厚");
  ok(f.hzRows > 5, "歪の表が出る"); ok(f.colors >= 3, "板厚の表は値で色が変わる"); ok(!f.micrometer, "板厚合わせは無い"); ok(f.printEnabled, "印刷用ページが押せる");
  f = flow("校正記録");
  ok(String(f.load).includes("1日の行に数値をセットしました"), "校正値Load: " + f.load);
  eq(f.c9, "1528.5", "Load した時点で日付の行に数値");
  ok(String(f.save).includes("保存") && !String(f.save).includes("転記"), "校正値Save は保存だけ: " + f.save);
  ok(String(f.rebase).includes("1日の行は ①"), "入れ直しの知らせ: " + f.rebase);
  eq(f.chips, 1, "組の数");
  f = flow("帳票");
  ok(f.rows > 10, "帳票の行"); ok(String(f.font).includes("Meiryo UI"), "帳票の字: " + f.font);
  f = flow("古い版の知らせ");
  ok(f.quiet, "同じ版なら何も出さない");
  ok(String(f.text).includes("新しい版(VER9.9.9)") && String(f.text).includes(`古い版(VER${VERSION})`) && String(f.text).includes("起動し直してください"), "古い版の知らせ: " + f.text);

  // ---- 印刷の見た目 ----
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "aim_print_"));
  const save = async (name, p) => {
    const res = await fetch(base + p);
    ok(res.status === 200, `${name}: 印刷ページ ${res.status}`);
    const out = path.join(dir, `${fs.readdirSync(dir).length}.html`);
    fs.writeFileSync(out, await res.text());
    return out;
  };
  const pages = {};
  let s = await api("GET", "/api/report");
  let j = await api("POST", "/api/report/build", { ...LOT, version: s.version, answers: [] });
  let ver = j.version, form = j.state.form;
  for (const g of ["H", "M"]) {
    while (form[g][0] !== "0") {
      const x = await api("POST", "/api/report/op", { op: "spin", version: ver, answers: [], params: { group: g, k: 1, up: true } });
      ver = x.version; form = x.state.form;
    }
  }
  const pk = await api("POST", "/api/report/op", { op: "pack", version: ver, answers: [] });
  eq(pk.notices, [], "梱包確定のお知らせ");
  pages["帳票"] = await save("帳票", `/report/aim?t=${token}`);
  await api("POST", "/api/shikake/import", { kind: "both" });
  const hy = await api("GET", "/api/hyoudai");
  const c = await api("POST", "/api/hyoudai/op", { op: "candidates", version: hy.version });
  await api("POST", "/api/hyoudai/op", { op: "paste", version: c.version });
  for (const n of ["表題", "積合せ票"]) pages[n] = await save(n, `/report/hyoudai?t=${token}&sheet=${encodeURIComponent(n)}`);
  pages["目視チェックシート"] = await save("目視チェックシート", `/report/checksheet?t=${token}`);
  pages["校正記録"] = await save("校正記録", `/report/calibration?t=${token}`);
  await api("POST", "/api/analysis/main", { ...LOT, anomaly: true });
  const q = Object.entries(LOT).map(([k, v]) => `${k}=${encodeURIComponent(v)}`).join("&");
  pages["HIZUMI"] = await save("HIZUMI", `/report/hizumi?t=${token}&kind=main&anomaly=1&${q}`);
  const m = runScript("measure_print.js", Object.entries(pages).map(([name, file]) => ({ name, file, texts: ["1", "16", "高精度○　中精度△　NG×", "枚数"] })));
  for (const n of SHEETS) {
    eq(m[n].errors, [], `${n}: 紙面のエラー`);
    ok(m[n].tables > 0, `${n}: 表がある`);
    ok(m[n].overflow <= 0.5, `${n}: 表が ${m[n].overflow}px はみ出しています`);
  }
  eq(Object.fromEntries(SHEETS.map((n) => [n, m[n].pages])), { "帳票": 1, "表題": 1, "積合せ票": 1, "目視チェックシート": 1, "校正記録": 2, "HIZUMI": 1 }, "ページ数");
  ok(m["帳票"].colored > 0 && m["帳票"].colorExact, "帳票の色塗りは印刷でも出る");
  ok(m["帳票"].underline !== null && m["帳票"].underline >= 4.0, `帳票の下線と罫線の間 ${m["帳票"].underline}`);
  const wd = m["目視チェックシート"].widths;
  ok(Math.abs(wd["1"] - wd["16"]) <= 0.6, `目視チェックシートの列幅 ${wd["1"]} / ${wd["16"]}`);
  ok(m["目視チェックシート"].fonts["高精度○　中精度△　NG×"] >= 9.0, "凡例は縮めない");
  for (const n of ["表題", "積合せ票", "目視チェックシート", "校正記録"]) eq(m[n].clipped, [], `${n}: 字が切れているセル`);

  // ---- 止める(連携契約 --stop) ----
  const stop = spawnSync(EXE, ["--stop"], { env: env(w), encoding: "utf-8", timeout: 60000 });
  eq(stop.status, 0, "--stop: " + stop.stdout);
  await new Promise((res) => { if (proc.exitCode !== null) res(); else proc.on("exit", res); setTimeout(res, 15000); });
  ok(proc.exitCode !== null, "--stop で終わる");
  console.log(`画面と印刷の確かめ(exe): ${checks - fails.length} / ${checks} 合格`);
  process.exit(fails.length ? 1 : 0);
}

main().catch((e) => { console.error(e.stack || e); process.exit(1); });
