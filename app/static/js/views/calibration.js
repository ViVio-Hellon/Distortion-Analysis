// 校正記録(VBA: 校正値Load / 校正値Save / 判定Only / 全クリア)
// 画面は見やすさ優先(Excel の升目にはしない)。印刷は VBA の校正記録シートと同じ紙面(印刷用ページ)。
import { setUnsaved, api, ask, busy, ctxParams, el, getCtx, reportUrl, toast, toastError } from "../app.js";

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
  const sets = state.settings.baselines, rowSets = state.settings.row_sets, many = sets.length > 1;
  const head1 = el("tr", {}, el("th", { rowspan: 2, class: "day" }, "日"),
    ...(many ? [el("th", { rowspan: 2, class: "bset", title: "その日の判定に使う校正板の寸法" }, "寸法")] : []),
    el("th", { rowspan: 2 }, "温度"),
    el("th", { colspan: 12, class: "grp" }, "タッチセンサー(mm)"), el("th", { colspan: 8, class: "grp" }, "定盤レーザー(mm)"),
    el("th", { rowspan: 2 }, "0点", el("br"), "ｾｯﾄ"), el("th", { rowspan: 2, title: "この行を 1*2 真値で判定する(X 列)" }, "1*2"));
  const head2 = el("tr", {}, ...TOUCH.map(([n]) => el("th", { colspan: 2 }, n)), ...LASER.map(([n]) => el("th", { colspan: 2 }, n)));
  const rows = [];
  for (let r = 9; r <= 39; r++) {
    const has = TOUCH.some(([, c]) => vals[ref(r, c)] !== undefined && vals[ref(r, c)] !== "-") || LASER.some(([, c]) => typeof vals[ref(r, c)] === "number");
    const si = rowSets[String(r)] ?? 0;
    const start = many && si > 0 && Number(sets[si].from) === r - 8;
    rows.push(el("tr", { class: (has ? "has" : "") + (start ? " bstart" : "") },
      el("th", { class: "day" }, String(vals[ref(r, 2)] ?? `${r - 8}日`)),
      ...(many ? [el("td", { class: "bset" + (start ? " on" : ""), title: `校正板の寸法 ${mark(si)}(${sets[si].from}日〜)${sets[si].memo ? ` ${sets[si].memo}` : ""}` },
        start ? `${mark(si)} 入れ直し` : mark(si))] : []),
      el("td", {}, valueInput(r, 1, 1, "t")),
      ...TOUCH.flatMap(([, c]) => [el("td", { class: c === 3 ? "gs" : "" }, valueInput(r, c, 1)), el("td", { class: "jc" }, judgeCell(vals[ref(r, c + 1)], 1))]),
      ...LASER.flatMap(([, c]) => [el("td", { class: c === 15 ? "gs" : "" }, valueInput(r, c, 3)), el("td", { class: "jc" }, judgeCell(vals[ref(r, c + 1)], 3))]),
      el("td", { class: "gs" }, valueInput(r, 23, 0, "s")),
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

// ---- 判定の基準値 ----
// 校正板の寸法は気温で変わるので、日ごとに入れ直せる(組: 何日から使うか・人測定平均値・1*2真値・メモ)。
// 各行(日)はその日に効いている組で判定する。前の日の行は前の寸法のまま。
const MARK = "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳";
const mark = (i) => MARK[i] || `(${i + 1})`;
let draft = null, draftVer = -1, sel = 0, dirty = false;
const show4 = (x) => (typeof x === "number" ? String(Math.round(x * 1e4) / 1e4) : (x ?? ""));

function renderSettings() {
  const v = state.sheet.values, set = state.settings;
  if (!draft || draftVer !== state.version) {
    draft = JSON.parse(JSON.stringify(set.baselines));
    draftVer = state.version; dirty = false;
    sel = Math.min(sel, draft.length - 1);
    if (sel < 0) sel = draft.length - 1;
  }
  setUnsaved("校正板の寸法", dirty); setUnsaved("定盤レーザー", false);
  const box = document.getElementById("settings");
  const b = draft[sel];
  const range = (x, tol) => {
    const n = Number(x);
    if (x === null || x === undefined || x === "" || Number.isNaN(n)) return el("span", { class: "muted" }, "—");
    const c = Number(fix(n, 1));
    return el("span", { class: "rng" }, `${fix(c - tol, 1)}〜${fix(c + tol, 1)}`);
  };
  const cellInput = (key, name) => {
    const inp = el("input", { type: "text", class: "sv", value: show4(b[key][name]), inputmode: "decimal",
      title: typeof b[key][name] === "number" ? `${b[key][name]}` : "" });
    inp.addEventListener("change", () => { b[key][name] = inp.value.trim(); dirty = true; renderSettings(); });
    return inp;
  };
  // 組の切り替え
  const chips = el("div", { class: "bchips" },
    ...draft.map((x, i) => el("button", { type: "button", class: "bchip" + (i === sel ? " on" : ""), onclick: () => { sel = i; renderSettings(); } },
      `${mark(i)} ${x.from}日〜`)),
    el("button", { type: "button", class: "bchip add", title: "その日の気温に合った校正板の寸法を入れ直す", onclick: () => {
      const last = draft[draft.length - 1];
      // 既定の日: 今日 校正値Load した行があればその日(これから判定する行)、なければ次に記録が入る日
      if (set.next_day <= Number(last.from)) {
        // その日はもう最後の組の範囲。組を足すと日が重なるので、その組の値を直してもらう
        sel = draft.length - 1; renderSettings();
        toast(`${set.next_day}日の行は ${mark(sel)}(${last.from}日〜)の組で判定します。この組の値を直して「保存して判定」を押してください`, "warn");
        return;
      }
      draft.push({ from: set.next_day, human: { ...last.human }, true12: { ...last.true12 }, memo: "" });
      sel = draft.length - 1; dirty = true; renderSettings();
    } }, "＋ 入れ直す"));
  const fromInput = el("input", { type: "number", min: 1, max: 31, class: "from", value: b.from, ...(sel === 0 ? { disabled: "", title: "1つ目は 1日から" } : {}) });
  fromInput.addEventListener("change", () => { b.from = Number(fromInput.value); dirty = true; renderSettings(); });
  const memoInput = el("input", { type: "text", class: "memo", value: b.memo || "", placeholder: "例 10/30 気温 12℃" });
  memoInput.addEventListener("change", () => { b.memo = memoInput.value; dirty = true; setUnsaved("校正板の寸法", true); });
  const del = sel > 0 ? el("button", { type: "button", class: "btn sm danger", onclick: () => { draft.splice(sel, 1); sel = Math.max(0, sel - 1); dirty = true; renderSettings(); } }, "この組を消す") : "";
  const touch = el("table", { class: "settbl touch" },
    el("tr", {}, el("th", {}, "項目"), el("th", {}, "人測定平均値"), el("th", {}, "許容差"), el("th", {}, "○ の範囲"), el("th", {}, "1*2 真値")),
    ...set.touch.map((t) => el("tr", {}, el("th", {}, t.label), el("td", {}, cellInput("human", t.name)),
      el("td", { class: "tol" }, `±${t.tol.toFixed(1)}`), el("td", {}, range(b.human[t.name], t.tol)), el("td", {}, cellInput("true12", t.name)))));
  // 定盤レーザー(1組)
  const num = (r) => el("input", { type: "text", class: "sv", "data-ref": r, value: show4(v[r]), inputmode: "decimal", title: r });
  const laser = el("table", { class: "settbl" },
    el("tr", {}, el("th", {}, ""), el("th", {}, "10mm"), el("th", {}, "15mm"), el("th", {}, "許容値 ±")),
    ...["北", "南"].map((side) => el("tr", {}, el("th", {}, side),
      el("td", {}, num(set.laser.find((x) => x.name === `${side}10`).ref)),
      el("td", {}, num(set.laser.find((x) => x.name === `${side}15`).ref)),
      el("td", {}, num(set.laser_tol.find((x) => x.name === side).ref)))));
  const laserMemo = el("input", { type: "text", class: "memo", "data-ref": set.memo.laser, value: v[set.memo.laser] ?? "", placeholder: "例 2025.1.24" });
  const miss = set.missing.length ? el("p", { class: "setmiss" }, `入っていない基準値: ${set.missing.join("・")}(判定できません)`) : "";
  const save = el("button", { type: "button", class: "btn primary" }, "基準値を保存");
  const saveJudge = el("button", { type: "button", class: "btn" }, "保存して判定");
  box.replaceChildren(
    el("h2", {}, "判定の基準値"),
    el("p", { class: "small muted" }, "VBA ではシートの上に直接入れていた値です。校正値Save・判定Only はこの値で判定します。"),
    miss,
    el("h3", {}, "校正板の寸法(タッチセンサー)"),
    el("p", { class: "small muted" }, "人測定平均値 ± 許容差に入れば ○(1*2 フラグの行は 1*2 真値)。気温で寸法が変わったら「＋ 入れ直す」で、その日から使う寸法を足します。各日の行は、その日に効いている寸法で判定します(前の日の行は前の寸法のまま)。許容差は VBA と同じ固定値です。"),
    chips,
    el("div", { class: "bhead" }, el("label", {}, "使い始める日 ", fromInput, " 日から"), el("span", { class: "grow" }), del),
    touch,
    el("label", { class: "memorow" }, "メモ(測った日・気温など) ", memoInput),
    dirty ? el("p", { class: "small warn-text", style: "margin:4px 0 0" }, "校正板の寸法を変えました。「基準値を保存」で保存されます。") : "",
    el("h3", {}, "定盤レーザー(ブロックゲージ)"),
    el("p", { class: "small muted" }, "ﾃﾞﾌﾟｽｹﾞｰｼﾞで測ったブロックゲージの値との差が許容値以内なら ○。"),
    laser,
    el("label", { class: "memorow" }, "測った日 ", laserMemo),
    el("div", { class: "row", style: "margin-top:10px;gap:8px" }, save, saveJudge));
  box.querySelectorAll("input[data-ref]").forEach((i) => { i.dataset.orig = i.value; });
  // レーザーは書き換えた欄だけ送る(表示を丸めた値を、触っていないのに丸めて保存しない)
  const laserChanges = () => {
    const out = {};
    box.querySelectorAll("input[data-ref]").forEach((i) => { if (i.value !== i.dataset.orig) out[i.dataset.ref] = i.value; });
    return out;
  };
  box.querySelectorAll("input[data-ref]").forEach((i) => i.addEventListener("input", () => setUnsaved("定盤レーザー", Object.keys(laserChanges()).length > 0)));
  const doSave = async () => {
    const lc = laserChanges();
    if (dirty) state = await api("/api/calib/baselines", { method: "POST", body: { version: state.version, baselines: draft } });
    if (Object.keys(lc).length) state = await api("/api/calib/settings", { method: "POST", body: { version: state.version, values: lc } });
  };
  save.addEventListener("click", () => busy(save, async () => { await doSave(); render(); toast("基準値を保存しました", "ok"); }));
  saveJudge.addEventListener("click", () => busy(saveJudge, async () => {
    await doSave();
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

// 記録なし(-)にする: 日を選んで、タッチセンサーだけ・定盤レーザーだけ・両方
(() => {
  const sel = document.getElementById("blankDay");
  const today = new Date().getDate();
  sel.replaceChildren(...Array.from({ length: 31 }, (_, i) => el("option", { value: i + 1, selected: i + 1 === today }, `${i + 1}日`)));
  const names = { touch: "タッチセンサー", laser: "定盤レーザー", both: "タッチセンサーと定盤レーザー" };
  const question = (part, day) => (part === "clear"
    ? `${day}日の記録(温度・測定値・判定)をすべて消しますか？\n消した日が最後の記録なら、次の校正値Saveはまたこの日に入ります。`
    : `${day}日の${names[part]}を記録なし(-)にしますか？(入っている値と判定は消えます)`);
  const done = (part, day) => (part === "clear" ? `${day}日の記録を消しました` : `${day}日の${names[part]}を記録なし(-)にしました`);
  document.querySelectorAll(".blankbar [data-part]").forEach((b) => b.addEventListener("click", async (e) => {
    const part = b.dataset.part, day = sel.value;
    if (!(await ask(question(part, day)))) return;
    busy(e.currentTarget, async () => {
      state = await api("/api/calib/blank", { method: "POST", body: { version: state.version, day, part } });
      render(); toast(done(part, day), "ok");
    });
  }));
})();

document.getElementById("btnLoad").addEventListener("click", (e) => busy(e.currentTarget, async () => {
  if (!(ctx.test === "1" && ctx.folder && ctx.plate)) { toast("テスト材測定後にLoadしてください。(工程①「ロット・板」でテスト材の板を選びます)", "warn"); return; }
  const r = await api("/api/calib/load", { method: "POST", body: ctxParams(ctx) });
  state = r; render(); toast(r.row ? `${r.row - 8}日の行に数値をセットしました。不要な所は「-」にしてから判定Only → 校正値Save` : (r.message || "出力OK"), "ok");
}));
document.getElementById("btnSave").addEventListener("click", (e) => busy(e.currentTarget, async () => {
  const r = await api("/api/calib/save", { method: "POST", body: { version: state.version } });
  state = r; render();
  const ng = (r.files || []).filter((f) => !f.ok);
  toast([...(r.files || []).map((f) => `${f.ok ? "保存" : "保存できません"}: ${f.path}${f.ok ? "" : `(${f.error})`}`)].filter(Boolean).join("\n"), ng.length ? "warn" : "ok");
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
