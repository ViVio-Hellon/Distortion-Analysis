// 帳票(AIM実績)。VBA: UserForm1 帳票出力・再カウント、UserForm3 梱包枚数指定・判定補正
import { setUnsaved, api, ask, busy, ctxParams, el, getCtx, refreshSteps, reportUrl, toast, toastError } from "../app.js";

const ctx = getCtx();
let state = null;
const OPT_KEY = "aim.reportOpts";
const QUIET = new Set(["spin", "form", "edit"]);   // 結果は画面で分かるので知らせない
const VIEW_KEY = "aim.reportView";
const colLetter = (c) => { let s = ""; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; };

// ---- 出力オプション(UserForm1 のオプションボタン。この PC のブラウザに覚える) ----
function loadOpts() {
  let o = {};
  try { o = JSON.parse(localStorage.getItem(OPT_KEY) || "{}"); } catch (e) { o = {}; }
  return { force_high: !!o.force_high, lot_convert: o.lot_convert !== false, sort: o.sort !== false, packing: !!o.packing, rounding: o.rounding || "as_is" };
}
function saveOpts(o) { try { localStorage.setItem(OPT_KEY, JSON.stringify(o)); } catch (e) { /* なし */ } }
function readOpts() {
  const v = (n) => document.querySelector(`input[name=${n}]:checked`)?.value;
  const o = { force_high: document.getElementById("optForceHigh").checked, lot_convert: v("optLot") === "1",
    sort: v("optSort") === "1", packing: v("optPack") === "1", rounding: v("optRound") || "as_is" };
  if (o.packing && !o.sort) { o.sort = true; document.querySelector('input[name=optSort][value="1"]').checked = true; }
  saveOpts(o);
  return o;
}
function showOpts(o) {
  document.getElementById("optForceHigh").checked = o.force_high;
  document.querySelector(`input[name=optLot][value="${o.lot_convert ? 1 : 0}"]`).checked = true;
  document.querySelector(`input[name=optSort][value="${o.sort ? 1 : 0}"]`).checked = true;
  document.querySelector(`input[name=optPack][value="${o.packing ? 1 : 0}"]`).checked = true;
  document.querySelector(`input[name=optRound][value="${o.rounding}"]`).checked = true;
}
showOpts(loadOpts());
document.getElementById("optMenu").addEventListener("change", readOpts);

// ---- 表示する列 ----
function viewPrefs() {
  let v = {}; try { v = JSON.parse(localStorage.getItem(VIEW_KEY) || "{}"); } catch (e) { v = {}; }
  return v;
}
["showHidden", "showJudge", "showTime"].forEach((id) => {
  const box = document.getElementById(id);
  box.checked = !!viewPrefs()[id];
  box.addEventListener("change", () => {
    const v = viewPrefs(); v[id] = box.checked;
    try { localStorage.setItem(VIEW_KEY, JSON.stringify(v)); } catch (e) { /* なし */ }
    renderSheet();
  });
});

// ---- 手続きの実行(確認・入力が出たら聞いて、答えを足してやり直す) ----
async function run(path, body) {
  const answers = [];
  try { return await runAsking(path, body, answers); } finally { setUnsaved("答えの途中", false); }
}

async function runAsking(path, body, answers) {
  let started = null;
  for (;;) {
    const r = await api(path, { method: "POST", body: { ...body, answers, started, version: state?.version || 0, options: readOpts() } });
    if (r.prompt) {
      started = r.started;
      setUnsaved("答えの途中", answers.length > 0);      // ここまでの答えは、全部そろうまで保存されない
      const p = r.prompt;
      if (p.kind === "yesno") answers.push(await ask(p.text, { okLabel: "はい", cancelLabel: "いいえ" }));
      else { const a = await ask(p.text, { input: true, value: p.default || "" }); answers.push(a === null ? "" : a); }
      continue;
    }
    if (r.state !== undefined) { state = r.state; render(); }
    (r.notices || []).forEach((n) => toast(n, "warn"));
    if (r.runtime_error) toast(r.runtime_error, "bad");
    else if (r.done && !QUIET.has(body.op)) toast(`${r.done}をしました`, "ok");
    refreshSteps(ctx);
    return r;
  }
}

async function op(name, params = {}) {
  if (!state) { toast("帳票を出力して下さい", "warn"); return; }
  try { await run("/api/report/op", { op: name, params }); }
  catch (e) { toastError(e); if (e.status === 409) load(); }
}

// ---- 描画 ----
function visibleCols(sh) {
  const v = viewPrefs();
  const hidden = new Set(v.showHidden ? [] : sh.hidden_cols);
  const cols = [];
  for (let c = 1; c <= 29; c++) if (!hidden.has(c)) cols.push(c);
  if (v.showJudge) for (let c = 30; c <= 43; c++) cols.push(c);
  if (v.showTime) for (let c = 44; c <= 61; c++) cols.push(c);
  return cols;
}

function cellStyle(s) {
  if (!s) return "";
  const parts = [];
  if (s.fc) parts.push(`color:#${s.fc}`);
  if (s.bg) parts.push(`background-color:#${s.bg}`);
  if (s.u) parts.push("text-decoration:underline;text-decoration-thickness:1.5px;text-underline-offset:1px;text-decoration-skip-ink:none");
  if (s.b) parts.push("font-weight:bold");
  if (s.sz) parts.push(`font-size:${Math.round(s.sz * 1.05)}px`);
  if (s.al === "c") parts.push("text-align:center");
  const W = { t: "1px solid #444", m: "2.5px solid #111" };
  if (s.bd) ["left", "top", "right", "bottom"].forEach((side, i) => { if (s.bd[i]) parts.push(`border-${side}:${W[s.bd[i]]}`); });
  return parts.join(";");
}

function renderSheet() {
  const box = document.getElementById("sheet");
  if (!state) { box.replaceChildren(el("p", { class: "muted" }, "帳票はまだありません。ロットを選んで「帳票出力」を押してください。")); return; }
  const sh = state.sheet;
  const map = new Map(sh.cells.map((x) => [`${x.r},${x.c}`, x]));
  const cols = visibleCols(sh);
  const head = el("tr", {}, el("th", { class: "corner" }, ""), ...cols.map((c) => el("th", {}, colLetter(c))));
  const rows = [head];
  const area = sh.page?.print_area;
  for (let r = 1; r <= sh.max_row; r++) {
    const tds = [el("th", { class: area && r > area[2] ? "outprint" : "" }, String(r))];
    for (const c of cols) {
      const x = map.get(`${r},${c}`);
      const st = { ...(sh.col_styles[String(c)] || {}), ...(x?.s || {}) };
      const td = el("td", { class: (x?.n ? "n " : "") + (st.dg ? "dg " : "") + (r === 1 ? "hd" : ""), style: cellStyle(st), "data-ref": `${colLetter(c)}${r}` }, x?.t ?? "");
      tds.push(td);
    }
    rows.push(el("tr", {}, ...tds));
  }
  const table = el("table", { class: "rp-grid" }, ...rows);
  table.addEventListener("dblclick", (ev) => {
    const td = ev.target.closest("td[data-ref]");
    if (td) editCell(td.dataset.ref);
  });
  box.replaceChildren(table);
}

function renderForm() {
  const f = state?.form;
  const grid = document.getElementById("packGrid");
  if (!f) { grid.replaceChildren(); return; }
  document.getElementById("lotTmp").textContent = f.lot_tmp ? `親ロット ${f.lot_tmp}` : "";
  document.getElementById("tempAtu").textContent = f.temp_atu || "";
  const hi = state.sheet && isHighLabel();
  const names = { H: hi ? "高精度" : "製品", M: hi ? "中精度" : "判定待ち" };
  const ctl = (group, k) => el("div", { class: "pk-c" },
    el("button", { type: "button", class: "btn sm", "aria-label": `${names[group]} ${k}梱包目を1枚減らす`, onclick: () => op("spin", { group, k, up: false }) }, "－"),
    el("b", { class: "pk-n" }, f[group][k]),
    el("button", { type: "button", class: "btn sm", "aria-label": `${names[group]} ${k}梱包目に1枚足す`, onclick: () => op("spin", { group, k, up: true }) }, "＋"));
  const rows = [
    el("tr", {}, el("th", {}, ""), el("th", {}, names.H), el("th", {}, names.M)),
    el("tr", { class: "pk-total" }, el("th", {}, "未割当"),
      el("td", {}, el("b", { class: "pk-n" + (f.H[0] === "0" ? " zero" : "") }, f.H[0])),
      el("td", {}, el("b", { class: "pk-n" + (f.M[0] === "0" ? " zero" : "") }, f.M[0]))),
  ];
  for (let k = 1; k <= 5; k++) rows.push(el("tr", {}, el("th", {}, `${k}梱包目`), el("td", {}, ctl("H", k)), el("td", {}, ctl("M", k))));
  grid.replaceChildren(el("table", { class: "pk" }, ...rows), el("div", { class: "pk-n0" }, `廃棄 ${f.N0} 枚 ・ 未割当が 0 になった方だけ梱包確定で枠が付きます`));
  document.getElementById("cb1").checked = !!f.cb1;
  document.getElementById("cb2").checked = !!f.cb2;
  document.getElementById("cb3").checked = !!f.cb3;
  ["rgbR", "rgbG", "rgbB"].forEach((id, i) => { document.getElementById(id).value = f.rgb[i]; });
  document.getElementById("swatch").style.background = `rgb(${f.rgb.map((x) => Number(x) || 0).join(",")})`;
}

function isHighLabel() {
  const sh = state.sheet;
  const c = sh.cells.find((x) => x.r === sh.last + 3 && x.c === 4);
  return !c || c.t !== "製品";
}

function render() {
  const has = !!state;
  ["btnRecount", "btnPrint", "btnExcel"].forEach((id) => { document.getElementById(id).disabled = !has; });
  document.querySelectorAll("[data-op]").forEach((b) => { b.disabled = !has; });
  const info = document.getElementById("reportInfo");
  if (has) {
    const lot = state.lot || {};
    const same = ctx.folder === lot.folder && ctx.lot === lot.lot;
    info.replaceChildren(
      el("span", {}, `この PC の帳票: ${lot.label || ""}(出力 ${String(state.created_at || "").replace("T", " ").slice(0, 16)})`),
      same || !ctx.folder ? "" : el("span", { class: "red", style: "margin-left:10px" }, "※ 工程①で選んだロットと違います。「帳票出力」で作り直せます。"));
  } else info.textContent = "";
  renderSheet();
  renderForm();
}

async function editCell(ref) {
  const sh = state.sheet;
  const x = sh.cells.find((c) => `${colLetter(c.c)}${c.r}` === ref);
  const v = await ask(`${ref} を書き換えます`, { input: true, value: x?.e ?? "" });
  if (v === null) return;
  await op("edit", { cells: { [ref]: v } });
}

async function load() {
  try { const r = await api("/api/report"); state = r.state; render(); } catch (e) { toastError(e); }
}

// ---- ボタン ----
document.getElementById("target").textContent = ctx.folder
  ? `${ctx.test === "1" ? "テスト材 " : ""}${ctx.label || ctx.folder}` : "ロットが選ばれていません(工程①で選択)";
document.getElementById("btnBuild").disabled = !ctx.folder;
document.getElementById("btnBuild").addEventListener("click", (e) => busy(e.currentTarget, async () => {
  if (state && !(await ask("帳票を作り直します(今の帳票は消えます)。よろしいですか？"))) return;
  const r = await run("/api/report/build", ctxParams(ctx));
  if (r.state && r.state.show_packing) document.getElementById("packPanel").scrollIntoView({ behavior: "smooth" });
}));
document.getElementById("btnRecount").addEventListener("click", (e) => busy(e.currentTarget, () => op("recount")));
document.querySelectorAll("[data-op]").forEach((b) => b.addEventListener("click", (e) => busy(e.currentTarget, () => op(b.dataset.op))));
document.getElementById("btnPrint").addEventListener("click", () => window.open(reportUrl("/report/aim", {}), "_blank"));
document.getElementById("btnExcel").addEventListener("click", (e) => busy(e.currentTarget, async () => {
  const r = await api("/api/excel/report", { method: "POST", body: {} });
  toast(r.message, "ok");
}));
["cb1", "cb2", "cb3"].forEach((id) => document.getElementById(id).addEventListener("change", (e) => op("form", { [id]: e.target.checked })));
["rgbR", "rgbG", "rgbB"].forEach((id) => document.getElementById(id).addEventListener("change", () =>
  op("form", { rgb: ["rgbR", "rgbG", "rgbB"].map((x) => document.getElementById(x).value) })));

load();
