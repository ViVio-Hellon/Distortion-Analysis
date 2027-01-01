// 画面の一生を本物のブラウザ(Edge)で確かめる: 裏で休ませても終わらない・閉じたら決めた秒数で終わる。
//   node tests/browser/edge_life.js <exe> <ブラウザの実行ファイル> [裏で休ませる秒数=310]
// Playwright は「いつも表」に見せるので使わない。ブラウザを自分で起こし、DevTools の口(CDP)だけを使う。
// 錠は端末に1つなので、2つの流れは順に流す。
"use strict";
const fs = require("fs"), os = require("os"), path = require("path");
const { spawn, spawnSync } = require("child_process");
const EXE = path.resolve(process.argv[2]), BROWSER = process.argv[3], CLOSE_ONLY = process.argv[4] === "close";   // close: 開いて閉じるだけ
const REST = CLOSE_ONLY ? 0 : Number(process.argv[4] || 310);
const GRACE = 15;                                  // 決めた秒数(画面が無くなってから)
const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "aim_life_"));
const env = { ...process.env, INSPECTION_TOOL_DATA_DIR: path.join(tmp, "data"), AIM_LOCK_DIR: tmp, AIM_TOOL_NO_DIALOG: "1" };
fs.mkdirSync(env.INSPECTION_TOOL_DATA_DIR);
const sleep = (s) => new Promise((r) => setTimeout(r, s * 1000));
let checks = 0, fails = 0;
const ok = (c, m) => { checks++; if (!c) fails++; console.log(`${c ? "○" : "×"} ${m}`); };

function startTool() {
  return new Promise((resolve, reject) => {
    const p = spawn(EXE, ["--browser", "--launcher-protocol", "1"], { env, stdio: ["ignore", "pipe", "ignore"] });
    let buf = "";
    p.exited = new Promise((r) => p.on("exit", r));
    p.stdout.on("data", (d) => { buf += d; const m = buf.match(/"event":"ready".*"url":"([^"]+)"/); if (m) resolve({ p, url: m[1] }); });
    setTimeout(() => reject(new Error("ready が来ません: " + buf)), 30000);
  });
}
const running = (t) => t.p.exitCode === null;
async function endsIn(t, limit) { const a = Date.now(); await Promise.race([t.p.exited, sleep(limit)]); return running(t) ? null : (Date.now() - a) / 1000; }

class Cdp {
  static async open(ws) {
    const c = new Cdp(); c.n = 0; c.wait = new Map(); c.ws = new WebSocket(ws);
    c.ws.onmessage = (e) => { const m = JSON.parse(e.data); const w = c.wait.get(m.id); if (w) { c.wait.delete(m.id); m.error ? w[1](new Error(m.error.message)) : w[0](m.result); } };
    await new Promise((r, j) => { c.ws.onopen = r; c.ws.onerror = j; });
    return c;
  }
  send(method, params = {}, sessionId) { const id = ++this.n; return new Promise((r, j) => { this.wait.set(id, [r, j]); this.ws.send(JSON.stringify({ id, method, params, sessionId })); }); }
}
async function startBrowser(url, k) {
  const dir = path.join(tmp, "profile" + k);
  const p = spawn(BROWSER, [`--user-data-dir=${dir}`, "--remote-debugging-port=0", "--no-first-run", "--no-default-browser-check",
    ...(process.platform === "linux" ? ["--no-sandbox"] : []), "--new-window", url], { stdio: "ignore" });
  const f = path.join(dir, "DevToolsActivePort");
  for (let i = 0; i < 150 && !(fs.existsSync(f) && fs.readFileSync(f, "utf-8").includes("\n")); i++) await sleep(0.2);
  const [port, ws] = fs.readFileSync(f, "utf-8").split("\n");
  const c = await Cdp.open(`ws://127.0.0.1:${port}${ws.trim()}`);
  c.proc = p;
  c.tab = async (targetId) => {
    const { sessionId } = await c.send("Target.attachToTarget", { targetId, flatten: true });
    const s = (m, a) => c.send(m, a, sessionId);
    return { id: targetId, send: s, js: async (e) => (await s("Runtime.evaluate", { expression: e, awaitPromise: true, returnByValue: true })).result.value };
  };
  c.newTab = async (u) => c.tab((await c.send("Target.createTarget", { url: u })).targetId);
  c.first = async () => { for (let i = 0; i < 100; i++) { const t = (await c.send("Target.getTargets")).targetInfos.find((x) => x.type === "page" && x.url.startsWith("http://127.0.0.1")); if (t) return c.tab(t.targetId); await sleep(0.2); } throw new Error("画面が開きません"); };
  c.version = (await c.send("Browser.getVersion")).product;
  return c;
}
const alive = async (t) => { for (let i = 0; i < 100; i++) { try { if (await t.js("document.readyState==='complete' && !document.getElementById('jsfail') && !!window.APP")) return; } catch (e) { /* 移る途中 */ } await sleep(0.2); } throw new Error("画面が動きません"); };
const exe = (...a) => spawnSync(EXE, a, { env, encoding: "utf-8" });

async function resting() {
  const tool = await startTool(), b = await startBrowser(tool.url, 1), t = await b.first();
  console.log(`-- 裏で休ませる ${REST} 秒(${b.version})`);
  await alive(t);
  await t.js("window.__last=Date.now(),window.__gap=0,setInterval(()=>{const n=Date.now();window.__gap=Math.max(window.__gap,n-window.__last);window.__last=n},1000),1");
  const other = await b.newTab("about:blank");
  await b.send("Target.activateTarget", { targetId: other.id });
  await sleep(2);
  ok(await t.js("document.visibilityState") === "hidden", "別のタブを開くと、画面は裏に回る");
  await t.send("Page.setWebLifecycleState", { state: "frozen" });
  await sleep(REST);
  ok(running(tool), `裏で ${REST} 秒休んでも、ツールは終わらない`);
  ok(exe("--status").status === 0, "休んでいるあいだの --status は 0");
  await t.send("Page.setWebLifecycleState", { state: "active" });
  await b.send("Target.activateTarget", { targetId: t.id });
  await sleep(3);
  const gap = await t.js("window.__gap") / 1000;
  ok(gap > REST * 0.9, `画面は本当に止まっていた(${Math.round(gap)} 秒)`);
  ok(await t.js("document.visibilityState") === "visible", "戻すと表に出る");
  ok(await t.js("fetch('/api/settings',{headers:{'X-Tool-Token':window.APP.token}}).then(r=>r.status)") === 200, "戻したら使える");
  ok(await t.js("document.getElementById('offline').hidden"), "「接続できません」は出ていない");
  await b.send("Target.closeTarget", { targetId: t.id });
  const s = await endsIn(tool, 30);
  ok(s !== null && s >= GRACE - 1 && s <= GRACE + 5, `閉じると ${GRACE} 秒で終わる(${s === null ? "終わらない" : s.toFixed(1) + " 秒"})`);
  await b.send("Browser.close").catch(() => {});
}

async function opening() {
  const tool = await startTool(), b = await startBrowser(tool.url, 2), t = await b.first();
  console.log("-- 移る・戻る・2つ開く・保存前の入力・× で閉じる");
  await alive(t);
  await t.js("location.href='/settings',1"); await sleep(2); await alive(t);
  await t.js("window.__kept=1");
  await t.js("location.href='/lots',1"); await sleep(2); await alive(t);
  await t.js("history.back(),1"); await sleep(2); await alive(t);
  console.log(`   「戻る」は${await t.js("window.__kept===1") ? "止めてあった画面がそのまま戻った(bfcache)" : "読み直し"}`);
  await sleep(GRACE + 5);
  ok(running(tool), "「戻る」で戻った画面は、開いていると数える");
  await t.send("Page.reload"); await sleep(GRACE + 5);
  ok(running(tool), "再読み込みでは終わらない");
  const u = await b.newTab(tool.url + "settings"); await alive(u); await sleep(1);
  await b.send("Target.closeTarget", { targetId: u.id }); await sleep(GRACE + 5);
  ok(running(tool), "同じ画面を2つ開いて1つだけ閉じても終わらない");
  // 保存前の入力があると --stop は断る。元に戻る(保存・読み直し)と止められる
  await alive(t);
  await t.js("document.querySelector('#groups input[type=text]').focus(),1"); await t.send("Input.insertText", { text: "x" }); await sleep(1);
  ok(exe("--stop").status === 3, "保存していない入力があると --stop は 3");
  await t.send("Page.reload"); await sleep(2); await alive(t);
  ok(running(tool), "断ったあとも動いている");
  if (process.platform === "win32") {
    // 窓の × と同じ(WM_CLOSE)
    spawnSync("powershell", ["-NoProfile", "-Command", `Get-Process msedge | Where-Object { $_.MainWindowHandle -ne 0 } | ForEach-Object { [void]$_.CloseMainWindow() }`]);
  } else await b.send("Target.closeTarget", { targetId: t.id });
  const s = await endsIn(tool, 30);
  ok(s !== null && s >= GRACE - 1 && s <= GRACE + 6, `窓の × で閉じると ${GRACE} 秒で終わる(${s === null ? "終わらない" : s.toFixed(1) + " 秒"})`);
  await Promise.race([b.send("Browser.close").catch(() => {}), sleep(3)]);
  if (running(tool)) exe("--stop", "--force");
}
async function closing() {
  const tool = await startTool(), b = await startBrowser(tool.url, 3), t = await b.first();
  await alive(t); await sleep(2);
  await b.send("Target.closeTarget", { targetId: t.id });
  const s = await endsIn(tool, 40);
  ok(s !== null && s <= GRACE + 6, `開いて閉じると ${GRACE} 秒で終わる(${s === null ? "終わらない" : s.toFixed(1) + " 秒"})`);
  await Promise.race([b.send("Browser.close").catch(() => {}), sleep(3)]);
  if (running(tool)) exe("--stop", "--force");
}
(async () => {
  if (CLOSE_ONLY) await closing(); else await opening();
  if (REST > 0) await resting();
  console.log(`画面の一生(本物のブラウザ): ${checks - fails} / ${checks} 合格`);
  process.exit(fails ? 1 : 0);
})().catch((e) => { console.error(e); exe("--stop", "--force"); process.exit(1); });
