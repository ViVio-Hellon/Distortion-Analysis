// 引当・積合せ(仕掛データの取り込みと、帳票のロットの引当)
import { api, busy, el, refreshSteps, reportUrl, toast, toastError } from "../app.js";

const MODE = { auto: "読み方: 自動(オンライン時は仕掛台帳 sqlite・オフライン時はテキスト)", online: "読み方: いつもオンライン(仕掛台帳)", offline: "読み方: いつもオフライン(テキスト)" };
let offset = 0;
const LIMIT = 200;

function card(s, st) {
  const where = s.kind === "hiki" ? st.offline.hiki : st.offline.order;
  if (!s.loaded) {
    return el("div", { class: "shk-card" }, el("b", {}, s.name), el("div", { class: "small muted" }, "まだ取り込んでいません"),
      el("div", { class: "small muted" }, `オフラインのファイル: ${where}`));
  }
  return el("div", { class: "shk-card" + (s.error ? " bad" : "") },
    el("b", {}, `${s.name} ${s.rows} 件`),
    el("div", { class: "small" }, `${s.source_name}　取り込み ${String(s.imported_at).replace("T", " ").slice(0, 16)}`),
    el("div", { class: "small muted", title: s.path }, `元: ${s.path}${s.file_time ? `(${s.file_time})` : ""}`),
    s.error ? el("div", { class: "small red" }, s.error) : "",
    ...(s.notes || []).map((n) => el("div", { class: "small warn-text" }, n)));
}

async function loadStatus() {
  const st = await api("/api/shikake/status");
  document.getElementById("mode").textContent = MODE[st.mode] || "";
  document.getElementById("cards").replaceChildren(...st.lists.map((s) => card(s, st)));
  return st;
}

async function loadLot() {
  const r = await api("/api/shikake/lot");
  document.getElementById("lots").textContent = r.lots.length ? `帳票のロット: ${r.lots.join("・")}` : "帳票がありません(工程④で帳票出力)";
  const box = document.getElementById("lotTable");
  if (!r.hiki.loaded) { box.replaceChildren(el("p", { class: "muted" }, "引当一覧を取り込んでください。")); return; }
  if (!r.rows.length) { box.replaceChildren(el("p", { class: "muted" }, "このロットの引当は引当一覧にありません。")); return; }
  const H = ["ロット", "引当NO", "オーダーNO", "検査番号", "引当区分", "引当量", "調整NO", "得意先", "納入先", "送り先", "サイズ", "VC(引当)", "VC A面", "VC B面"];
  const K = ["lot", "hiki_no", "order_no", "inspection_no", "kind", "amount", "adjust_no", "customer", "delivery", "ship_to", "size", "vc", "vc_a", "vc_b"];
  box.replaceChildren(el("table", { class: "t" }, el("tr", {}, ...H.map((h) => el("th", {}, h))),
    ...r.rows.map((x) => el("tr", {}, ...K.map((k) => el("td", {}, x[k] || ""))))));
}

async function loadList() {
  const kind = document.querySelector("input[name=listKind]:checked").value;
  const r = await api("/api/shikake/list", { params: { kind, q: document.getElementById("q").value.trim(), offset, limit: LIMIT } });
  document.getElementById("listInfo").textContent = r.total ? `${offset + 1}〜${Math.min(offset + LIMIT, r.total)} / ${r.total} 件` : "0 件";
  document.getElementById("prev").disabled = offset <= 0;
  document.getElementById("next").disabled = offset + LIMIT >= r.total;
  if (!r.headers.length) { document.getElementById("list").replaceChildren(el("p", { class: "muted" }, "まだ取り込んでいません。")); return; }
  const head = el("tr", {}, ...r.headers.map((h) => el("th", { style: "white-space:pre;vertical-align:bottom" }, h)));
  document.getElementById("list").replaceChildren(el("table", { class: "t small" }, head,
    ...r.rows.map((row) => el("tr", {}, ...row.map((v) => el("td", {}, v))))));
}

async function doImport(kind, btn) {
  await busy(btn, async () => {
    const r = await api("/api/shikake/import", { method: "POST", body: { kind } });
    r.done.forEach((d) => toast(`${d.name}を取り込みました(${d.source_name}・${d.rows} 件)`, "ok"));
    r.errors.forEach((e) => toast(e, "bad"));
    await refresh().then(() => {
  // UserForm_Activate と同じく、開くたびに直近Lot抜き取り(一覧を入れ直すので選択は外れる)
  if (hy && hy.report) hyOp("candidates");
});
    refreshSteps();
  });
}

// ---- 表題・積合せ票 ----
let hy = null;
let hySheet = localStorage.getItem("aim.hySheet") || "表題";

function hyInfo(s) {
  const r = s.report;
  if (!r) return "帳票がありません(工程④で帳票出力)";
  const m = r.M.slice(1).map((v, i) => `${i + 1}:${v}`).join(" ");
  const last = s.last ? `　前回: ${s.last.label} ${String(s.last.at).slice(11, 16)}` : "";
  return `現帳票 ${r.lot_tmp || ""} ${r.temp_atu || ""}　中精度梱包 ${m}${last}`;
}

function renderItems(s) {
  const box = document.getElementById("hyItems");
  if (!s.items.length) { box.replaceChildren(el("p", { class: "muted small" }, "候補がありません。「候補を読み直す」で NAS から探します。")); return; }
  const sel = new Set(s.selected);
  const rows = s.items.map((it, i) => el("tr", { class: "click" + (sel.has(i) ? " sel" : ""), onclick: () => toggleItem(i) },
    el("td", {}, el("input", { type: "checkbox", checked: sel.has(i), tabindex: "-1" })),
    ...it.map((v) => el("td", {}, v || ""))));
  box.replaceChildren(el("table", { class: "t small" },
    el("tr", {}, el("th", {}, ""), el("th", {}, "LotNo"), el("th", {}, "最終更新(ITAINFO)"), el("th", {}, "板厚")), ...rows));
}

function renderPreview(s) {
  const tabs = document.getElementById("hyTabs");
  const names = ["表題", "積合せ票", "表題_2"];
  if (!s.sheets.includes(hySheet) && s.sheets.length) hySheet = s.sheets[0];
  tabs.replaceChildren(...names.map((n) => el("label", {},
    el("input", { type: "radio", name: "hySheet", value: n, checked: n === hySheet, disabled: !s.sheets.includes(n),
      onchange: () => { hySheet = n; localStorage.setItem("aim.hySheet", n); renderPreview(hy); } }),
    el("span", {}, n))));
  const box = document.getElementById("hyPreview");
  document.getElementById("hyPrint").disabled = !s.sheets.includes(hySheet);
  if (!s.sheets.includes(hySheet)) { box.replaceChildren(el("p", { class: "muted small", style: "padding:8px" }, "まだ作っていません。")); return; }
  box.replaceChildren(el("iframe", { title: hySheet, src: reportUrl("/report/hyoudai", { sheet: hySheet, embed: 1, zoom: 0.55, v: s.version }) }));
}

async function loadHy() {
  hy = await api("/api/hyoudai");
  document.getElementById("hyInfo").textContent = hyInfo(hy);
  const g = document.getElementById("giji");
  g.checked = !!hy.report?.giji; g.disabled = !hy.report;
  document.querySelectorAll("[data-hy=paste],[data-hy=simple],[data-hy=candidates]").forEach((b) => { b.disabled = !hy.report; });
  renderItems(hy);
  renderPreview(hy);
}

async function hyOp(op, params = {}, btn = null) {
  const go = async () => {
    try {
      const r = await api("/api/hyoudai/op", { method: "POST", body: { op, version: hy.version, params } });
      (r.notes || []).forEach((n) => toast(n, "info"));
      if (r.runtime_error) toast(r.runtime_error, "bad", 12000);
      else if (["paste", "simple", "tp"].includes(op)) {
        toast(`${r.done}をしました`, "ok");
        hySheet = op === "simple" ? "表題_2" : "表題";
      }
    } catch (e) { toastError(e); }
    await loadHy();
    refreshSteps();
  };
  if (btn) await busy(btn, go); else await go();
}

function toggleItem(i) {
  const sel = new Set(hy.selected);
  if (sel.has(i)) sel.delete(i); else sel.add(i);
  hyOp("select", { selected: [...sel] });
}

document.querySelectorAll("[data-hy]").forEach((b) => b.addEventListener("click", (e) => hyOp(b.dataset.hy, {}, e.currentTarget)));
document.getElementById("hyPrint").addEventListener("click", () => window.open(reportUrl("/report/hyoudai", { sheet: hySheet }), "_blank"));
document.getElementById("giji").addEventListener("change", async (e) => {
  try {
    const rep = await api("/api/report");
    await api("/api/report/op", { method: "POST", body: { op: "form", version: rep.version, params: { giji: e.target.checked } } });
  } catch (err) { toastError(err); }
  await loadHy();
});

async function refresh() {
  try { await loadStatus(); await loadLot(); await loadHy(); if (document.getElementById("listPanel").open) await loadList(); }
  catch (e) { toastError(e); }
}

document.getElementById("btnBoth").addEventListener("click", (e) => doImport("both", e.currentTarget));
document.querySelectorAll("[data-kind]").forEach((b) => b.addEventListener("click", (e) => doImport(b.dataset.kind, e.currentTarget)));
document.getElementById("listPanel").addEventListener("toggle", (e) => { if (e.target.open) loadList().catch(toastError); });
document.querySelectorAll("input[name=listKind]").forEach((r) => r.addEventListener("change", () => { offset = 0; loadList().catch(toastError); }));
let timer = null;
document.getElementById("q").addEventListener("input", () => { clearTimeout(timer); timer = setTimeout(() => { offset = 0; loadList().catch(toastError); }, 300); });
document.getElementById("prev").addEventListener("click", () => { offset = Math.max(0, offset - LIMIT); loadList().catch(toastError); });
document.getElementById("next").addEventListener("click", () => { offset += LIMIT; loadList().catch(toastError); });
refresh().then(() => {
  // UserForm_Activate と同じく、開くたびに直近Lot抜き取り(一覧を入れ直すので選択は外れる)
  if (hy && hy.report) hyOp("candidates");
});
