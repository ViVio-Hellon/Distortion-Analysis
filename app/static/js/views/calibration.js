// 校正記録(VBA: 校正値Load / 校正値Save / 判定Only / 全クリア)
import { api, ask, busy, ctxParams, el, getCtx, reportUrl, toast, toastError } from "../app.js";

const ctx = getCtx();
let state = null;
const RESULT_COLS = new Set([4, 6, 8, 10, 12, 14, 16, 18, 20, 22]);
const colLetter = (c) => { let s = ""; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; };

function display(v, r, c) {
  if (typeof v !== "number") return v === null || v === undefined ? "" : String(v);
  const fix = (x, n) => { const m = 10 ** n; return (Math.sign(x) * Math.round(Math.abs(x) * m + 1e-9) / m).toFixed(n); };
  if (r >= 9 && r <= 39 && c >= 3 && c <= 13) { const s = fix(Math.abs(v), 1); return v < 0 ? `(${s})` : s; }
  if (r >= 9 && r <= 39 && c >= 15 && c <= 21) { const s = fix(Math.abs(v), 3); return v < 0 ? `(${s})` : s; }
  return Number.isInteger(v) ? String(v) : String(Math.round(v * 1e10) / 1e10);
}

function render() {
  const vals = state.sheet.values, styles = state.sheet.styles;
  const head = el("tr", {}, el("th", {}, ""), ...Array.from({ length: 30 }, (_, i) => el("th", {}, colLetter(i + 1))));
  const rows = [];
  for (let r = 1; r <= 39; r++) {
    const tds = [el("th", {}, String(r))];
    for (let c = 1; c <= 30; c++) {
      const ref = `${colLetter(c)}${r}`;
      const v = vals[ref];
      const st = styles[ref] || {};
      const isResult = r >= 9 && RESULT_COLS.has(c);
      const colorStyle = st.color ? `color:#${st.color}` : (typeof v === "number" && v < 0 && r >= 9 && c >= 3 && c <= 21 ? "color:var(--red-text)" : "");
      if (isResult) {
        tds.push(el("td", { class: "res" + (v === "○" ? " big" : ""), style: colorStyle }, display(v, r, c)));
      } else {
        const align = typeof v === "number" ? "" : "text-align:left;";
        const inp = el("input", { type: "text", value: display(v, r, c), "data-ref": ref, style: align + colorStyle, title: `${ref} ${v ?? ""}` });
        inp.addEventListener("change", () => edit(ref, inp));
        tds.push(el("td", {}, inp));
      }
    }
    rows.push(el("tr", {}, ...tds));
  }
  document.getElementById("sheet").replaceChildren(el("table", { class: "cal" }, head, ...rows));
  const d = state.loaded?.data, k = state.loaded?.kousei;
  document.getElementById("loaded").textContent =
    `校正に使う寸法データ: ${d ? `${d.label}(${d.source} ${d.at})${d.cells && d.cells.A1 === "HABA" ? "" : " ※寸法なし"}` : "なし"}　/　校正値: ${k ? `${k.folder}(${k.at})` : "なし(校正値Load が必要)"}`;
}

async function load() {
  try { state = await api("/api/calib"); render(); } catch (e) { toastError(e); }
}

async function edit(ref, inp) {
  try {
    state = await api("/api/calib/edit", { method: "POST", body: { version: state.version, cells: { [ref]: inp.value } } });
    render();
  } catch (e) { toastError(e); load(); }
}

document.getElementById("btnLoad").addEventListener("click", (e) => busy(e.currentTarget, async () => {
  if (!(ctx.test === "1" && ctx.folder && ctx.plate)) { toast("テスト材測定後にLoadしてください。(工程①「ロット・板」でテスト材の板を選びます)", "warn"); return; }
  const r = await api("/api/calib/load", { method: "POST", body: ctxParams(ctx) });
  state = r; render(); toast(r.message || "出力OK", "ok");
}));
document.getElementById("btnSave").addEventListener("click", (e) => busy(e.currentTarget, async () => {
  const r = await api("/api/calib/save", { method: "POST", body: { version: state.version } });
  state = r; render();
  const ng = (r.files || []).filter((f) => !f.ok);
  toast([r.row ? `${r.row}行目に転記しました。` : "", r.note || "", ...(r.files || []).map((f) => `${f.ok ? "保存" : "保存できません"}: ${f.path}${f.ok ? "" : `(${f.error})`}`)].filter(Boolean).join("\n"), ng.length ? "warn" : "ok");
}));
document.getElementById("btnJudge").addEventListener("click", (e) => busy(e.currentTarget, async () => {
  state = await api("/api/calib/judge", { method: "POST", body: { version: state.version } }); render(); toast("判定しました", "ok");
}));
document.getElementById("btnClear").addEventListener("click", async (e) => {
  if (!(await ask("クリアしますか？"))) return;
  busy(e.currentTarget, async () => { state = await api("/api/calib/clear", { method: "POST", body: { version: state.version } }); render(); });
});
document.getElementById("btnPrint").addEventListener("click", () => window.open(reportUrl("/report/calibration", {}), "_blank"));
document.getElementById("btnExcel").addEventListener("click", (e) => busy(e.currentTarget, async () => {
  const r = await api("/api/excel/calibration", { method: "POST", body: {} });
  toast(r.files.map((f) => `${f.ok ? "保存" : "保存できません"}: ${f.path}${f.ok ? "" : `(${f.error})`}`).join("\n"), r.files.every((f) => f.ok) ? "ok" : "warn");
}));
document.getElementById("btnImport").addEventListener("click", async (e) => {
  const path = document.getElementById("importPath").value.trim();
  if (!(await ask(`取り込みますか？\n${path}`))) return;
  busy(e.currentTarget, async () => { const r = await api("/api/import/workbook", { method: "POST", body: { path } }); toast(`${r.message}(変更履歴 ${r.history ?? 0} 件)`, "ok"); load(); });
});
load();
