// 窓の版(デスクトップ版): 起動した直後・最小化から戻した直後に止めても、断らずに止まる。
//   node tests/browser/desk_stop.js <exe>
"use strict";
const fs = require("fs"), os = require("os"), path = require("path");
const { spawn, spawnSync } = require("child_process");
const EXE = path.resolve(process.argv[2]);
const sleep = (s) => new Promise((r) => setTimeout(r, s * 1000));
let checks = 0, fails = 0;
const ok = (c, m) => { checks++; if (!c) fails++; console.log(`${c ? "○" : "×"} ${m}`); };
async function round(name, before, needReady) {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), "aim_desk_")), data = path.join(tmp, "data");
  fs.mkdirSync(data);
  const env = { ...process.env, INSPECTION_TOOL_DATA_DIR: data, AIM_LOCK_DIR: tmp, AIM_TOOL_NO_DIALOG: "1" };
  const exe = (...a) => spawnSync(EXE, a, { env, encoding: "utf-8" });
  const p = spawn(EXE, ["--launcher-protocol", "1"], { env, stdio: ["ignore", "pipe", "ignore"] });
  const t0 = Date.now(); let ready = null, buf = "";
  const exited = new Promise((r) => p.on("exit", r));
  p.stdout.on("data", (d) => { buf += d; if (ready === null && buf.includes('"event":"ready"')) ready = (Date.now() - t0) / 1000; });
  while (!fs.existsSync(path.join(data, "runtime", "state.json")) && Date.now() - t0 < 20000) await sleep(0.02);
  if (needReady) {
    while (ready === null && Date.now() - t0 < 30000) await sleep(0.05);
    // 20 秒たつと、画面が答えなくても ready を出す。それより早ければ、画面が本当に動いて答えた
    ok(ready !== null && ready < 15, `${name}: 画面が動いて答えた(${ready} 秒)`);
    // 窓の中身が本当に出ている(「Forbidden」などの断りの画面ではない): 画面がロットの一覧を読みに行った
    const logs = () => { const d = path.join(data, "logs", "aimtool"); return fs.existsSync(d) ? fs.readdirSync(d).map((f) => fs.readFileSync(path.join(d, f), "utf-8")).join("") : ""; };
    for (let i = 0; i < 50 && !logs().includes("GET /api/lots"); i++) await sleep(0.1);
    ok(logs().includes("GET /api/lots"), `${name}: 窓に「ロット・板」の画面が出ている`);
  }
  await before(p.pid);
  const a = Date.now(), r = exe("--stop"), s = (Date.now() - a) / 1000;
  ok(r.status === 0 && s < 15, `${name}: --stop は ${r.status}(${s.toFixed(1)} 秒)「${(r.stdout || "").trim()}」`);
  await Promise.race([exited, sleep(5)]);
  ok(p.exitCode !== null, `${name}: プロセスが残らない`);
  if (p.exitCode === null) exe("--stop", "--force");
}
const show = (pid, n) => spawnSync("powershell", ["-NoProfile", "-Command",
  `$t = Add-Type -Name W -Namespace A -PassThru -MemberDefinition '[DllImport("user32.dll")] public static extern bool ShowWindow(System.IntPtr h, int n);'; [void]$t::ShowWindow((Get-Process -Id ${pid}).MainWindowHandle, ${n})`]);
(async () => {
  for (const d of [0, 0.5, 1.5, 4]) await round(`起動の ${d} 秒後に停止`, () => sleep(d), false);
  await round("画面が出てすぐ停止", () => {}, true);
  if (process.platform === "win32") await round("最小化して戻した直後に停止", async (pid) => { show(pid, 6); await sleep(5); show(pid, 9); }, true);
  console.log(`窓の版の停止: ${checks - fails} / ${checks} 合格`);
  process.exit(fails ? 1 : 0);
})();
