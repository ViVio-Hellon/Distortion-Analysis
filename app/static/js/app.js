// 画面共通: API 呼び出し、通知、確認、ハートビート、選択中のロット・板
// 部品が動いた。サーバが出している「部品が動いていません」の帯を消す
document.getElementById("jsfail")?.remove();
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
  const opt = { method, headers: { "X-Tool-Token": T(), "X-Screen-Id": window.APP.screenId || "" } };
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

function showOffline(on) { const el = document.getElementById("offline"); if (el) el.hidden = !on && !staleToken; }
let staleToken = false;   // ツールが起動し直されて、この画面のトークンが古くなった
function showStale() {
  if (staleToken) return;
  staleToken = true;
  const t = document.getElementById("offlineText");
  if (t) t.textContent = "ツールが起動し直されたため、この画面は古くなりました。再読込してください。";
  const el = document.getElementById("offline"); if (el) el.hidden = false;
}

// ツールのフォルダを新しい版に入れ替えたのに、古い版が動いたまま(「直したのに変わっていない」の元)
function showNewVersion(running, file) {
  if (staleToken) return;
  staleToken = true;
  const t = document.getElementById("offlineText");
  if (t) t.textContent = `新しい版(VER${file})のファイルが入っていますが、動いているのは古い版(VER${running})です。「終了」してから起動し直してください。`;
  const el = document.getElementById("offline"); if (el) el.hidden = false;
}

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
/* ---- 画面が居ることを伝える(python-web-tools の health.js と同じ作り) ----
  窓の無いツールなので、タブを閉じても Python は残る。開いているあいだは心拍を送り、
  閉じたことは sendBeacon で即座に伝える(閉じる瞬間の fetch は捨てられることがある)。
    裏に回る・固まる … 「隠れます」(visible:false)。サーバは心拍が途切れても落とさない
    表に戻る・戻る/進む・focus・online … 「戻りました」(resumed)
    スリープ … タイマーの間隔が大きく空いたら「戻りました」(止まっていた長さ gap_ms を添える)
  2 回続けて届かなければ「接続できません」を出す(1 回の取りこぼしでは出さない)。 */
const MISSES_BEFORE_OFFLINE = 2;
let misses = 0, lastTick = Date.now(), lastResume = 0;
const isVisible = () => document.visibilityState === "visible";
// この画面の番号(タブの複製や「戻る」で同じ HTML が使い回されても、画面ごとに違う)と、知らせの通し番号。
// 「閉じた」のすぐあとに「裏に回った」が出て、届く順番も入れ替わる。閉じたあとの知らせには「閉じた」を付け続け、
// 「戻る」で本当に戻ってきたら外す。サーバは番号の大きいほうを採る
const PAGE_ID = `${window.APP.screenId || ""}.${Math.random().toString(36).slice(2, 10)}`;
let seq = 0, gone = false;

// ---- 保存していない入力(あるあいだは、ツールが勝手に終わらない・停止を断る) ----
const unsaved = new Set();
let typing = null, told = false;
/** 画面ごとの「まだ保存していない」。name ごとに付け外しする */
export function setUnsaved(name, on) { if (on) unsaved.add(name); else unsaved.delete(name); tellUnsaved(); }
const hasUnsaved = () => unsaved.size > 0 || !!(typing && typing.isConnected && typing.getClientRects().length);
function tellUnsaved() { if (!gone && hasUnsaved() !== told) alive({ visible: isVisible() }); }
// 欄に打っている途中(確定すると各画面の処理が保存するか、setUnsaved で覚える)。絞り込みなど保存しない欄は数えない
const NOT_SAVED = new Set(["filter", "q", "threshold", "importPath"]);
document.addEventListener("input", (ev) => {
  const t = ev.target;
  if (!(t.matches?.("textarea, input:not([type=checkbox]):not([type=radio]):not([type=range])")) || NOT_SAVED.has(t.id)) return;
  typing = t; tellUnsaved();
});
const typed = () => setTimeout(() => { typing = null; tellUnsaved(); }, 0);
document.addEventListener("change", typed);
document.addEventListener("focusout", typed);
setInterval(tellUnsaved, 1000);

function alive(body) {
  told = hasUnsaved();
  const payload = JSON.stringify({ ...(body || {}), screen_id: window.APP.screenId || "", page_id: PAGE_ID, seq: ++seq,
    dirty: told, ...(gone ? { leaving: true } : {}) });
  body = gone ? { leaving: true } : body;
  if (body && (body.leaving || body.visible === false) && navigator.sendBeacon) {
    navigator.sendBeacon("/api/alive", new Blob([payload], { type: "application/json" }));
    return;
  }
  fetch("/api/alive", { method: "POST", cache: "no-store",
    headers: { "Content-Type": "application/json", "X-Tool-Token": T() }, body: payload })
    .then((r) => r.json())
    .then((j) => {
      if (misses >= MISSES_BEFORE_OFFLINE) showOffline(false);
      misses = 0;
      if (j && j.token_ok === false) showStale();
      else if (j && j.version && j.file_version && j.version !== j.file_version) showNewVersion(j.version, j.file_version);
    })
    .catch(() => { if (++misses >= MISSES_BEFORE_OFFLINE) showOffline(true); });
}
function comeBack(gapMs, must) {
  const now = Date.now();
  if (now - lastResume < 1000 && !gapMs && !must) return;   // visibilitychange・focus・pageshow が同時に来る
  lastResume = now; lastTick = now;
  misses = MISSES_BEFORE_OFFLINE - 1;              // 戻ってすぐ届かなければ、すぐ知らせる
  alive({ resumed: true, visible: isVisible(), gap_ms: gapMs || 0 });
}
const goAway = () => alive({ visible: false });
function startHeartbeat() {
  const period = window.APP.aliveMs || 20000;
  alive({ visible: isVisible() });
  setInterval(() => {
    const now = Date.now(), gap = now - lastTick;
    lastTick = now;
    if (gap > Math.max(period * 3, 120000)) { comeBack(gap); return; }   // PC が寝ていた
    alive({ visible: isVisible() });
  }, period);
  // 再読込でも pagehide は飛ぶが、読み直した画面がサーバの猶予のうちに知らせる。「戻る」で戻ったら(persisted)開いていると知らせ直す
  window.addEventListener("pagehide", () => { gone = true; alive({ leaving: true }); });
  window.addEventListener("pageshow", (ev) => { if (ev.persisted) { gone = false; comeBack(0, true); } });
  document.addEventListener("visibilitychange", () => { if (isVisible()) comeBack(0); else goAway(); });
  document.addEventListener("freeze", goAway);
  document.addEventListener("resume", () => comeBack(0));
  window.addEventListener("focus", () => comeBack(0));
  window.addEventListener("online", () => comeBack(0));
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
  try { await api("/api/shutdown", { method: "POST", body: {} }); }
  catch (e) {
    if (e.code !== "busy") { /* 止まっていれば失敗する */ }
    else if (!(await ask("処理中の操作があります。中断して終了しますか？"))) return;
    else { try { await api("/api/shutdown", { method: "POST", body: { force: true } }); } catch (e2) { /* 止まった */ } }
  }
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
