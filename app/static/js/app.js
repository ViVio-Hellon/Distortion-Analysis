// 画面共通: API 呼び出し、通知、確認、ハートビート、選択中のロット・板
const T = () => window.APP.token;

export class ApiError extends Error {
  constructor(message, status, code) { super(message); this.status = status; this.code = code; }
}

export async function api(path, { method = "GET", body = null, params = null } = {}) {
  let url = path;
  if (params) {
    const q = new URLSearchParams();
    Object.entries(params).forEach(([k, v]) => { if (v !== undefined && v !== null) q.set(k, String(v)); });
    url += (url.includes("?") ? "&" : "?") + q.toString();
  }
  const opt = { method, headers: { "X-Tool-Token": T() } };
  if (body !== null) { opt.headers["Content-Type"] = "application/json"; opt.body = JSON.stringify(body); }
  let res;
  try { res = await fetch(url, opt); }
  catch (e) { showOffline(true); throw new ApiError("バックエンドに接続できません", 0, "offline"); }
  showOffline(false);
  const ct = res.headers.get("Content-Type") || "";
  if (!res.ok) {
    let msg = `エラー(${res.status})`, code = "error";
    if (ct.includes("json")) { const j = await res.json(); msg = j.error?.message || msg; code = j.error?.code || code; }
    throw new ApiError(msg, res.status, code);
  }
  return ct.includes("json") ? res.json() : res.text();
}

export function toast(text, kind = "info", ms = null) {
  const box = document.getElementById("toasts");
  const el = document.createElement("div");
  el.className = `toast ${kind}`;
  el.textContent = text;
  const close = document.createElement("button");
  close.className = "btn ghost"; close.type = "button"; close.textContent = "閉じる";
  close.addEventListener("click", () => el.remove());
  el.appendChild(close);
  box.appendChild(el);
  const life = ms ?? (kind === "bad" ? 0 : kind === "warn" ? 8000 : 4500);
  if (life) setTimeout(() => el.remove(), life);
}

export function toastError(e) { toast(e?.message || String(e), "bad"); }

// 確認(VBA の MsgBox vbYesNo / InputBox の代わり)。input=true なら文字入力
export function ask(text, { input = false, okLabel = "OK", cancelLabel = "やめる", value = "" } = {}) {
  const dlg = document.getElementById("askbox");
  document.getElementById("askText").textContent = text;
  const inp = document.getElementById("askInput");
  inp.hidden = !input; inp.value = value;
  document.getElementById("askOk").textContent = okLabel;
  document.getElementById("askCancel").textContent = cancelLabel;
  return new Promise((resolve) => {
    dlg.onclose = () => resolve(dlg.returnValue === "ok" ? (input ? inp.value : true) : (input ? null : false));
    dlg.returnValue = "";
    dlg.showModal();
    if (input) { inp.focus(); inp.select(); }
  });
}

// 押したボタンを処理中にする
export async function busy(btn, fn) {
  if (btn) { btn.disabled = true; btn.classList.add("busy"); }
  try { return await fn(); }
  catch (e) { toastError(e); return undefined; }
  finally { if (btn) { btn.disabled = false; btn.classList.remove("busy"); } }
}

function showOffline(on) { const el = document.getElementById("offline"); if (el) el.hidden = !on; }

// ---- 選択中のロット・板(URL が優先、なければこのブラウザに残した値) ----
const CTX_KEY = "aim.ctx";
export function getCtx() {
  const q = new URLSearchParams(location.search);
  let saved = {};
  try { saved = JSON.parse(localStorage.getItem(CTX_KEY) || "{}"); } catch (e) { saved = {}; }
  const ctx = { ...saved };
  ["folder", "lot", "plate", "test", "label"].forEach((k) => { if (q.has(k)) ctx[k] = q.get(k); });
  ctx.test = ctx.test === true || ctx.test === "1" || ctx.test === "true" ? "1" : "0";
  return ctx;
}
export function setCtx(ctx) {
  try { localStorage.setItem(CTX_KEY, JSON.stringify(ctx)); } catch (e) { /* 保存できなくても動く */ }
  refreshSteps(ctx);
}
export function ctxParams(ctx, extra = {}) {
  return { folder: ctx.folder || "", lot: ctx.lot || "", plate: ctx.plate || "", test: ctx.test || "0", ...extra };
}

// ---- 工程バーの済・未(①は選んだロット・板、②③はこの PC の記録から) ----
function setStep(no, text, done) {
  const st = document.querySelector(`.stepbar [data-st="${no}"]`);
  if (!st) return;
  st.textContent = text;
  st.closest(".step").classList.toggle("done", !!done);
}
let stepSeq = 0;
export async function refreshSteps(ctx = getCtx()) {
  const seq = ++stepSeq;
  const chosen = !!(ctx.folder && ctx.plate);
  setStep(1, chosen ? `${ctx.test === "1" ? "テスト材 " : ""}${ctx.label || ctx.folder} ${ctx.plate}` : "未選択", chosen);
  const next = document.getElementById("nextBtn");
  if (next && window.APP.step === 1) next.classList.toggle("off", !chosen);
  const lotChosen = !!ctx.folder;
  if (!chosen) {
    setStep(2, "ロット未選択", false); setStep(3, "ロット未選択", false);
    if (!lotChosen) { setStep(4, "ロット未選択", false); return; }
  }
  try {
    const p = await api("/api/progress", { params: ctxParams(ctx) });
    if (seq !== stepSeq) return;
    if (chosen) {
      setStep(2, p.analysis.done ? p.analysis.text : "未抽出", p.analysis.done);
      setStep(3, p.got.done ? p.got.text : "未反映", p.got.done);
    }
    setStep(4, p.report.done ? p.report.text : "未出力", p.report.done);
    setStep(5, p.hiki.text, p.hiki.done);
  } catch (e) {
    if (seq !== stepSeq) return;
    setStep(2, "", false); setStep(3, "", false); setStep(4, "", false);
  }
}
export function reportUrl(path, params) {
  const q = new URLSearchParams({ ...params, t: T() });
  return `${path}?${q.toString()}`;
}

export function el(tag, attrs = {}, ...children) {
  const e = document.createElement(tag);
  Object.entries(attrs || {}).forEach(([k, v]) => {
    if (k === "class") e.className = v;
    else if (k === "style") e.setAttribute("style", v);
    else if (k.startsWith("on") && typeof v === "function") e.addEventListener(k.slice(2), v);
    else if (v !== false && v !== null && v !== undefined) e.setAttribute(k, v === true ? "" : v);
  });
  children.flat().forEach((c) => { if (c !== null && c !== undefined) e.append(c instanceof Node ? c : String(c)); });
  return e;
}

// ---- 共通の起動処理 ----
function startClock() {
  const c = document.getElementById("clock");
  const tick = () => { const d = new Date(); c.textContent = d.toLocaleString("ja-JP", { hour12: false }); };
  tick(); setInterval(tick, 1000);
}
function startHeartbeat() {
  const beat = () => fetch("/api/alive", { method: "POST", headers: { "X-Tool-Token": T() } })
    .then((r) => { showOffline(false); if (r.status === 401) toast("この画面は無効になりました。読み込み直してください。", "bad"); })
    .catch(() => showOffline(true));
  beat(); setInterval(beat, 20000);
  document.addEventListener("visibilitychange", () => { if (!document.hidden) beat(); });
}
function theme() {
  const k = "aim.theme";
  const apply = (v) => { if (v === "dark") document.documentElement.setAttribute("data-theme", "dark"); else document.documentElement.removeAttribute("data-theme"); };
  let cur = "light"; try { cur = localStorage.getItem(k) || "light"; } catch (e) { /* なし */ }
  apply(cur);
  document.getElementById("themeBtn").addEventListener("click", () => {
    cur = cur === "dark" ? "light" : "dark"; apply(cur); try { localStorage.setItem(k, cur); } catch (e) { /* なし */ }
  });
}
document.getElementById("quitBtn")?.addEventListener("click", async () => {
  if (!(await ask("ツールを終了しますか？"))) return;
  try { await api("/api/shutdown", { method: "POST", body: {} }); } catch (e) { /* 止まっていれば失敗する */ }
  document.body.innerHTML = "<p style='padding:24px;font-size:18px'>終了しました。このタブは閉じてください。</p>";
});
document.getElementById("reloadBtn")?.addEventListener("click", () => location.reload());
function stepNav() {
  const k = "aim.lastStep";
  if (window.APP.step) { try { localStorage.setItem(k, location.pathname); } catch (e) { /* なし */ } }
  const resume = document.querySelector("[data-resume]");
  if (resume) { let u = "/lots"; try { u = localStorage.getItem(k) || u; } catch (e) { /* なし */ } resume.href = u; }
  const next = document.getElementById("nextBtn");
  next?.addEventListener("click", (ev) => {
    if (next.classList.contains("off")) { ev.preventDefault(); toast("ロットと板を選んでください。", "warn"); }
  });
}
startClock(); startHeartbeat(); theme(); stepNav(); refreshSteps(getCtx());
