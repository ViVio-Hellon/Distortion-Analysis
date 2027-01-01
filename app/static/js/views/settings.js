// 設定(参照先・仕掛データ・出力先・判定の決まり)
import { api, busy, el, setUnsaved, toast, toastError } from "../app.js";

let fields = [];
let logState = null;

function inputFor(f) {
  const v = f.value;
  if (f.kind === "choice") {
    return el("select", { "data-key": f.key }, ...f.choices.map(([val, label]) => el("option", { value: val, selected: val === v }, label)));
  }
  if (f.kind === "json") {
    return el("textarea", { rows: 10, "data-key": f.key, style: "font-family:var(--f-num);font-size:12.5px" }, JSON.stringify(v, null, 2));
  }
  if (f.kind === "dirs" || f.kind === "list") {
    return el("textarea", { rows: Math.max(2, (v || []).length + 1), "data-key": f.key }, (v || []).join("\n"));
  }
  const inp = el("input", { type: "text", value: v ?? "", "data-key": f.key, style: "flex:1;min-width:360px" });
  if (["dir", "file", "file_or_dir"].includes(f.kind)) {
    const b = el("button", { type: "button", class: "btn", onclick: () => browse(inp, f.kind) }, "参照…");
    return el("div", { class: "row", style: "align-items:center" }, inp, b);
  }
  return inp;
}

function render() {
  setUnsaved("設定", false);
  const groups = {};
  fields.forEach((f) => { (groups[f.group] ||= []).push(f); });
  document.getElementById("groups").replaceChildren(...Object.entries(groups).map(([g, list]) =>
    el("section", { class: "panel" }, el("h2", {}, g),
      ...list.map((f) => el("label", { class: "field", style: "margin-bottom:10px" },
        el("span", {}, el("b", { style: "color:var(--ink)" }, f.label), f.is_default ? el("span", { class: "small" }, "(既定値)") : ""),
        inputFor(f), el("span", { class: "small" }, f.help),
        f.key === "log_output_dir" ? logBox() : "")),
      g.startsWith("仕掛データ") ? probeBox() : "")));
}

function logBox() {
  // いまの書き込み先(保存した設定で)。出力パスに届かなければ、その理由
  if (!logState) return "";
  return el("div", { class: "logstate" + (logState.why ? " bad" : "") },
    el("div", {}, el("b", {}, "いまの書き込み先: "), el("code", {}, logState.dir)),
    el("div", { class: "small muted" }, `ファイル: ${logState.files.join(" / ")}`),
    logState.why ? el("div", { class: "small" }, logState.why) : "");
}

function probeBox() {
  const out = el("div", { class: "probe", id: "probeOut" });
  const b = el("button", { type: "button", class: "btn", onclick: (e) => busy(e.currentTarget, probe) }, "いまの参照先を確かめる(保存した設定で)");
  return el("div", {}, b, out);
}

async function probe() {
  const r = await api("/api/shikake/probe");
  const li = (ok, text) => el("li", { class: ok ? "" : "red" }, `${ok ? "○" : "×"} ${text}`);
  document.getElementById("probeOut").replaceChildren(
    el("b", {}, "オンライン(仕掛台帳)"),
    el("ul", {}, ...r.online.map((p) => li(p.ok, p.ok ? `${p.file}: ${p.path}(${p.rows} 行・${p.time})列: ${p.columns.join(" / ")}` : `${p.file}: ${p.error}`))),
    el("b", {}, "オフライン(今日のテキスト)"),
    el("ul", {}, ...r.offline.map((p) => li(p.ok, `${p.path}${p.ok ? "" : " がありません"}`))));
}

async function load() {
  let r;
  try { r = await api("/api/settings"); }
  catch (e) {
    document.getElementById("groups").replaceChildren(el("section", { class: "panel" },
      el("p", { class: "red" }, `設定を読めませんでした: ${e.message}`),
      el("button", { type: "button", class: "btn", onclick: () => location.reload() }, "読み直す")));
    return;
  }
  fields = r.fields; logState = r.log;
  document.getElementById("dataDir").textContent = r.data_dir;
  render();
}

async function save() {
  const values = {};
  document.querySelectorAll("[data-key]").forEach((x) => {
    const f = fields.find((ff) => ff.key === x.dataset.key);
    const raw = x.value;
    values[f.key] = raw.trim() === "" && !["dirs", "list", "json"].includes(f.kind) && f.kind !== "text" ? f.default : raw;
    if (["dirs", "list"].includes(f.kind) && raw.trim() === "") values[f.key] = f.default;
  });
  const r = await api("/api/settings", { method: "POST", body: { values } });
  fields = r.fields; logState = r.log || logState; render(); toast(r.message, r.log && r.log.why ? "warn" : "ok");
}

// フォルダ・ファイルの参照(サーバーの PC のフォルダを見る)
async function browse(target, kind) {
  const dlg = document.getElementById("browse");
  let cur = target.value || "";
  let picked = cur;
  const exts = kind === "dir" ? "" : ".sqlite3,.db,.accdb,.mdb,.xlsx,.xlsm,.txt,.csv";
  async function show(path) {
    try {
      const r = await api("/api/fs/list", { params: { path, ext: exts } });
      cur = r.path; picked = r.path;
      document.getElementById("browsePath").textContent = r.path || "(ドライブ)";
      const items = [];
      if (r.path) items.push(el("li", {}, el("button", { type: "button", class: "btn ghost", onclick: () => show(r.parent) }, "↑ 上へ")));
      r.dirs.forEach((d) => items.push(el("li", {}, el("button", { type: "button", class: "btn ghost", onclick: () => show(r.path ? (r.path.replace(/[\\/]$/, "") + (r.path.includes("/") && !r.path.includes("\\") ? "/" : "\\") + d) : d) }, `📁 ${d}`))));
      r.files.forEach((f) => items.push(el("li", {}, el("button", { type: "button", class: "btn ghost", onclick: () => { picked = r.path.replace(/[\\/]$/, "") + (r.path.includes("/") && !r.path.includes("\\") ? "/" : "\\") + f; document.getElementById("browsePath").textContent = picked; } }, `📄 ${f}`))));
      document.getElementById("browseList").replaceChildren(...items);
    } catch (e) { toastError(e); if (path) show(""); }
  }
  dlg.onclose = () => { if (dlg.returnValue === "ok" && picked && picked !== target.value) { target.value = picked; setUnsaved("設定", true); } };
  dlg.showModal();
  show(cur);
}

["input", "change"].forEach((n) => document.getElementById("groups").addEventListener(n, () => setUnsaved("設定", true)));
document.getElementById("btnSave").addEventListener("click", (e) => busy(e.currentTarget, save));
load().catch(toastError);
