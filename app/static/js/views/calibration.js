// 校正記録(VBA: 校正値Load / 校正値Save / 判定Only / 全クリア)
// 画面は見やすさ優先(Excel の升目にはしない)。印刷は VBA の校正記録シートと同じ紙面(印刷用ページ)。
import { api, ask, busy, ctxParams, el, getCtx, reportUrl, toast, toastError } from "../app.js";

const ctx = getCtx();
let state = null;
const colLetter = (c) => { let s = ""; while (c > 0) { const m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; };
const ref = (r, c) => `${colLetter(c)}${r}`;

// 記録の列(値の列・判定の列)。VBA のシートと同じ番地
const TOUCH = [["C", 3], ["D", 5], ["E", 7], ["A", 9], ["B", 11], ["G", 13]];
const LASER = [["北10mm", 15], ["北15mm", 17], ["南10mm", 19], ["南15mm", 21]];

const fix = (x, n) => { const m = 10 ** n; return (Math.sign(x) * Math.round(Math.abs(x) * m + 1e-9) / m).toFixed(n); };
const shown = (v, n) => (typeof v === "number" ? fix(v, n) : v === null || v === undefined ? "" : String(v));

function judgeCell(v, n) {
  // ○ / 公差からの差(+ は上限超え=青、− は下限割れ=赤)/ 空
  if (v === "○") return el("i", { class: "j ok" }, "○");
  if (typeof v === "number") return el("i", { class: `j ${v < 0 ? "minus" : "plus"}` }, fix(v, n));
  if (v === "-") return el("i", { class: "j minus" }, "-");
  return v ? el("i", { class: "j" }, String(v)) : "";
}

function valueInput(r, c, n, cls = "") {
  const v = state.sheet.values[ref(r, c)];
  const inp = el("input", { type: "text", class: `cv ${cls}`, value: shown(v, n), inputmode: "decimal", "data-ref": ref(r, c), title: ref(r, c) });
  inp.addEventListener("change", () => edit({ [ref(r, c)]: inp.value }));
  return inp;
}

function renderRecords() {
  const vals = state.sheet.values;
  const head1 = el("tr", {}, el("th", { rowspan: 2, class: "day" }, "日"), el("th", { rowspan: 2 }, "温度"),
    el("th", { colspan: 12, class: "grp" }, "タッチセンサー(mm)"), el("th", { colspan: 8, class: "grp" }, "定盤レーザー(mm)"),
    el("th", { rowspan: 2 }, "0点", el("br"), "ｾｯﾄ"), el("th", { rowspan: 2, title: "この行を 1*2 真値で判定する(X 列)" }, "1*2"));
  const head2 = el("tr", {}, ...TOUCH.map(([n]) => el("th", { colspan: 2 }, n)), ...LASER.map(([n]) => el("th", { colspan: 2 }, n)));
  const rows = [];
  for (let r = 9; r <= 39; r++) {
    const has = TOUCH.some(([, c]) => vals[ref(r, c)] !== undefined && vals[ref(r, c)] !== "-") || LASER.some(([, c]) => typeof vals[ref(r, c)] === "number");
    rows.push(el("tr", { class: has ? "has" : "" },
      el("th", { class: "day" }, String(vals[ref(r, 2)] ?? `${r - 8}日`)),
      el("td", {}, valueInput(r, 1, 1, "t")),
      ...TOUCH.flatMap(([, c]) => [el("td", {}, valueInput(r, c, 1)), el("td", { class: "jc" }, judgeCell(vals[ref(r, c + 1)], 1))]),
      ...LASER.flatMap(([, c]) => [el("td", {}, valueInput(r, c, 3)), el("td", { class: "jc" }, judgeCell(vals[ref(r, c + 1)], 3))]),
      el("td", {}, valueInput(r, 23, 0, "s")),
      el("td", {}, valueInput(r, 24, 0, "s"))));
  }
  document.getElementById("records").replaceChildren(el("table", { class: "calrec" }, el("thead", {}, head1, head2), el("tbody", {}, ...rows)));
  // 月の見出し(C3)。旧ブックは先頭の空白で位置を合わせていたので、空白はそのまま残す
  const raw = String(vals.C3 ?? "");
  const lead = (raw.match(/^[\s\u3000]*/) || [""])[0];
  const month = document.getElementById("calMonth");
  month.value = raw.slice(lead.length);
  month.onchange = () => edit({ C3: month.value.trim() ? lead + month.value.trim() : "" });
}

function renderSettings() {
  const v = state.sheet.values, set = state.settings;
  const num = (r, n = 1) => {
    const x = v[r];
    // 平均値は小数が長いので4桁まで見せる(入っている値は title に全部出す。書き換えなければそのまま)
    const inp = el("input", { type: "text", class: "sv", "data-ref": r, value: typeof x === "number" ? String(Math.round(x * 1e4) / 1e4) : (x ?? ""),
      inputmode: "decimal", title: `${r}${typeof x === "number" ? ` = ${x}` : ""}` });
    return inp;
  };
  const memo = (r) => el("input", { type: "text", class: "memo", "data-ref": r, value: v[r] ?? "", placeholder: "例 2025.1.24" });
  const range = (r, tol) => {
    const x = v[r];
    if (typeof x !== "number") return el("span", { class: "muted" }, "—");
    const c = Number(fix(x, 1));
    return el("span", { class: "rng" }, `${fix(c - tol, 1)}〜${fix(c + tol, 1)}`);
  };
  const touch = el("table", { class: "settbl touch" },
    el("tr", {}, el("th", {}, "項目"), el("th", {}, "人測定平均値"), el("th", {}, "許容差"), el("th", {}, "○ の範囲"), el("th", {}, "1*2 真値")),
    ...set.touch.map((t) => el("tr", {}, el("th", {}, t.label), el("td", {}, num(t.human)), el("td", { class: "tol" }, `±${t.tol.toFixed(1)}`),
      el("td", {}, range(t.human, t.tol)), el("td", {}, num(t.true12)))));
  const laser = el("table", { class: "settbl" },
    el("tr", {}, el("th", {}, ""), el("th", {}, "10mm"), el("th", {}, "15mm"), el("th", {}, "許容値 ±")),
    ...["北", "南"].map((side) => el("tr", {}, el("th", {}, side),
      el("td", {}, num(set.laser.find((x) => x.name === `${side}10`).ref, 2)),
      el("td", {}, num(set.laser.find((x) => x.name === `${side}15`).ref, 2)),
      el("td", {}, num(set.laser_tol.find((x) => x.name === side).ref, 2)))));
  const miss = set.missing.length
    ? el("p", { class: "setmiss" }, `入っていない基準値: ${set.missing.join("・")}(判定できません)`) : "";
  const save = el("button", { type: "button", class: "btn primary" }, "基準値を保存");
  const saveJudge = el("button", { type: "button", class: "btn" }, "保存して判定");
  const box = document.getElementById("settings");
  box.replaceChildren(
    el("h2", {}, "判定の基準値"),
    el("p", { class: "small muted" }, "VBA ではシートの上に直接入れていた値です。校正値Save・判定Only はこの値で判定します。"),
    miss,
    el("h3", {}, "タッチセンサー"),
    el("p", { class: "small muted" }, "人測定平均値 ± 許容差に入れば ○。1*2 フラグの行は 1*2 真値で判定します。許容差は VBA と同じ固定値です。"),
    touch,
    el("label", { class: "memorow" }, "人測定の日 ", memo(set.memo.touch)),
    el("h3", {}, "定盤レーザー(ブロックゲージ)"),
    el("p", { class: "small muted" }, "ﾃﾞﾌﾟｽｹﾞｰｼﾞで測ったブロックゲージの値との差が許容値以内なら ○。"),
    laser,
    el("label", { class: "memorow" }, "測った日 ", memo(set.memo.laser)),
    el("div", { class: "row", style: "margin-top:10px;gap:8px" }, save, saveJudge));
  box.querySelectorAll("input[data-ref]").forEach((i) => { i.dataset.orig = i.value; });
  // 書き換えた欄だけ送る(表示を丸めた平均値を、触っていないのに丸めて保存しない)
  const collect = () => {
    const out = {};
    box.querySelectorAll("input[data-ref]").forEach((i) => { if (i.value !== i.dataset.orig) out[i.dataset.ref] = i.value; });
    return out;
  };
  save.addEventListener("click", () => busy(save, async () => {
    state = await api("/api/calib/settings", { method: "POST", body: { version: state.version, values: collect() } });
    render(); toast("基準値を保存しました", "ok");
  }));
  saveJudge.addEventListener("click", () => busy(saveJudge, async () => {
    state = await api("/api/calib/settings", { method: "POST", body: { version: state.version, values: collect() } });
    state = await api("/api/calib/judge", { method: "POST", body: { version: state.version } });
    render(); toast("基準値を保存して判定しました", "ok");
  }));
}

function render() {
  renderRecords();
  renderSettings();
  const d = state.loaded?.data, k = state.loaded?.kousei;
  document.getElementById("loaded").textContent =
    `校正に使う寸法データ: ${d ? `${d.label}(${d.source} ${d.at})${d.cells && d.cells.A1 === "HABA" ? "" : " ※寸法なし"}` : "なし"}　/　校正値: ${k ? `${k.folder}(${k.at})` : "なし(校正値Load が必要)"}`;
}

async function load() {
  try { state = await api("/api/calib"); render(); } catch (e) { toastError(e); }
}

async function edit(cells) {
  try {
    state = await api("/api/calib/edit", { method: "POST", body: { version: state.version, cells } });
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
  toast([r.row ? `${r.row - 8}日の行に転記しました。` : "", r.note || "", ...(r.files || []).map((f) => `${f.ok ? "保存" : "保存できません"}: ${f.path}${f.ok ? "" : `(${f.error})`}`)].filter(Boolean).join("\n"), ng.length ? "warn" : "ok");
}));
document.getElementById("btnJudge").addEventListener("click", (e) => busy(e.currentTarget, async () => {
  state = await api("/api/calib/judge", { method: "POST", body: { version: state.version } }); render(); toast("判定しました", "ok");
}));
document.getElementById("btnClear").addEventListener("click", async (e) => {
  if (!(await ask("クリアしますか？(1日〜31日の測定値と判定を消します。判定の基準値は残ります)"))) return;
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
