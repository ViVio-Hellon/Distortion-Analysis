// GOT 補正値(VBA UserForm2)
import { api, ask, busy, ctxParams, el, getCtx, refreshSteps, setUnsaved, toast, toastError } from "../app.js";

const ctx = getCtx();
let state = null;            // /api/got の結果
let micro = ["0", "0", "0"];

const CLS = [["1x2", "1×2"], ["4x8", "4×8"], ["5x10", "5×10"]];

async function load(cls) {
  const box = document.getElementById("gotPanel");
  if (!ctx.folder || !ctx.plate) return;
  try {
    state = await api("/api/got", { params: ctxParams(ctx, { cls: cls || "" }) });
    render();
  } catch (e) { box.replaceChildren(el("p", { class: "red" }, e.message)); }
}

async function calc(reload) {
  state = await api("/api/got/calc", { method: "POST", body: ctxParams(ctx, { cls: state.panel.size_class, micro, reload }) });
  render();
  if (state.panel.message) toast(state.panel.message, state.panel.message.includes("超え") ? "warn" : "info");
}

async function applyMode(mode, value = "") {
  const yes = await ask("本当に反映しますか？反映する場合は、「YES」を入力", { input: true });
  if (yes === null) return;
  const p = state.panel;
  try {
    state = await api("/api/got/apply", {
      method: "POST",
      body: ctxParams(ctx, { mode, value, confirm: yes, cls: p.size_class, signature: state.signature,
        new_north: p.new_north, new_center: p.new_center, new_south: p.new_south }),
    });
    toast("反映しました(変更履歴に追加)", "ok");
    setUnsaved("ﾏｲｸﾛﾒｰﾀ", false);
    render(); loadValues(); loadHistory(); refreshSteps(ctx);
  } catch (e) { if (e.code !== "cancelled") toastError(e); }
}

function render() {
  const p = state.panel;
  const box = document.getElementById("gotPanel");
  const radios = el("div", { class: "row", style: "align-items:center" },
    el("span", { class: "muted" }, "区分"),
    ...CLS.map(([k, label]) => {
      const r = el("input", { type: "radio", name: "cls", value: k, checked: p.size_class === k });
      r.addEventListener("change", () => load(k));
      return el("label", {}, r, ` ${label}`, k === state.auto_class ? el("span", { class: "small muted" }, "(板幅から)") : "");
    }),
    el("span", { class: "muted small" }, `板幅 ${p.width_text}`));
  const inp = (i) => {
    const x = el("input", { type: "text", class: "num", value: micro[i], inputmode: "decimal" });
    x.addEventListener("input", () => { micro[i] = x.value; setUnsaved("ﾏｲｸﾛﾒｰﾀ", micro.some((m) => m.trim() !== "" && Number(m) !== 0)); });
    return x;
  };
  const red = (on) => (on ? "red" : "");
  const t = el("table", { class: "t" },
    el("tr", {}, el("th", {}, ""), el("th", {}, "北ｴｯｼﾞ"), el("th", {}, "ｾﾝﾀｰ"), el("th", {}, "南ｴｯｼﾞ")),
    el("tr", {}, el("th", {}, "現補正値"), el("td", { class: "n" }, p.current_north), el("td", { class: "n" }, p.current_center), el("td", { class: "n" }, p.current_south)),
    el("tr", {}, el("th", {}, "ﾚｰｻﾞｰｾﾝｻ"), el("td", { class: "n" }, p.laser_north), el("td", { class: "n" }, p.laser_center), el("td", { class: "n" }, p.laser_south)),
    el("tr", {}, el("th", {}, "ﾏｲｸﾛﾒｰﾀ"), el("td", {}, inp(0)), el("td", {}, inp(1)), el("td", {}, inp(2))),
    el("tr", {}, el("th", {}, "誤差"), el("td", { class: "n " + red(p.red[0]) }, p.err_north), el("td", { class: "n " + red(p.red[1]) }, p.err_center), el("td", { class: "n " + red(p.red[2]) }, p.err_south)),
    el("tr", {}, el("th", {}, "補正値"), el("td", { class: "n" }, p.new_north), el("td", { class: "n" }, p.new_center), el("td", { class: "n" }, p.new_south)));
  const btns = el("div", { class: "row", style: "margin-top:8px" },
    el("button", { type: "button", class: "btn primary", onclick: (e) => busy(e.currentTarget, () => calc(false)) }, "計算"),
    el("button", { type: "button", class: "btn", onclick: (e) => busy(e.currentTarget, () => calc(true)) }, "確認(読み直し)"),
    el("button", { type: "button", class: "btn warn", onclick: () => applyMode("calc"), disabled: !p.new_center }, "反映"));
  const indiv = (mode, label) => {
    const x = el("input", { type: "text", class: "num", inputmode: "decimal" });
    x.addEventListener("input", () => setUnsaved(`個別補正 ${mode}`, x.value.trim() !== ""));
    return el("label", { class: "field" }, label, el("div", { class: "row" }, x,
      el("button", { type: "button", class: "btn", onclick: () => applyMode(mode, x.value) }, "反映")));
  };
  ["north", "center", "south"].forEach((m) => setUnsaved(`個別補正 ${m}`, false));   // 欄は描き直すと空になる
  box.replaceChildren(
    el("h2", {}, `GOT 補正値  ${ctx.label || ""} ${ctx.plate || ""}`),
    radios, t, btns,
    p.message ? el("p", { class: "msg " + (p.message.includes("超え") ? "warn" : "") }, p.message) : "",
    el("h3", {}, "個別補正"),
    el("div", { class: "row" }, indiv("north", "北ｴｯｼﾞ"), indiv("center", "ｾﾝﾀｰ"), indiv("south", "南ｴｯｼﾞ")),
    el("p", { class: "small muted" }, "誤差が ±0.005 を超えると赤字になります。反映は「YES」の入力で確定します(VBA と同じ)。"));
}

async function loadValues() {
  const r = await api("/api/got/values");
  document.querySelector("#gotValues tbody").replaceChildren(...r.values.map((v) =>
    el("tr", {}, el("th", {}, v.label), el("td", { class: "n" }, v.value), el("td", { class: "small muted" }, v.updated_at || ""))));
}

async function loadHistory() {
  const r = await api("/api/got/history", { params: { all: document.getElementById("histAll").checked ? 1 : 0 } });
  const cols = ["no", "date", ...["n5x10", "n4x8", "n1x2", "center", "s1x2", "s4x8", "s5x10"], "material", "temper", "thickness", "width", "length", "lot_text", "plate"];
  const heads = ["No", "日付", ...r.labels, "材質", "調質", "板厚", "板幅", "板丈", "ﾛｯﾄ№", "検査板番号"];
  document.querySelector("#hist thead").replaceChildren(el("tr", {}, ...heads.map((h) => el("th", {}, h))));
  const f = (k, v) => (v === null || v === undefined ? "" : (["n5x10", "n4x8", "n1x2", "center", "s1x2", "s4x8", "s5x10"].includes(k) ? Number(v).toFixed(3) : String(v)));
  document.querySelector("#hist tbody").replaceChildren(...r.rows.map((row) =>
    el("tr", {}, ...cols.map((k) => el("td", { class: typeof row[k] === "number" ? "n" : "" }, f(k, row[k]))))));
}

document.getElementById("histAll").addEventListener("change", () => loadHistory().catch(toastError));
load(); loadValues().catch(toastError); loadHistory().catch(toastError);
