// ロット・板の選択(VBA UserForm1 のロット選択・板番号と、ファイル有無・作業時刻の表示)
import { api, busy, ctxParams, el, getCtx, setCtx, toastError } from "../app.js";

let ctx = getCtx();
let lots = [];

const tbody = document.querySelector("#lotTable tbody");
const testBox = document.getElementById("testMode");
testBox.checked = ctx.test === "1";

async function loadLots() {
  tbody.replaceChildren(el("tr", {}, el("td", { colspan: 3, class: "muted" }, "読み込み中…")));
  try {
    const r = await api("/api/lots", { params: { test: testBox.checked ? 1 : 0 } });
    lots = r.lots;
    renderLots();
  } catch (e) { tbody.replaceChildren(el("tr", {}, el("td", { colspan: 3, class: "red" }, e.message))); }
}

function renderLots() {
  const f = document.getElementById("filter").value.trim();
  const rows = lots.filter((l) => !f || l.label.includes(f)).map((l) => {
    const tr = el("tr", { class: "click" + (l.folder === ctx.folder && l.lot === ctx.lot ? " sel" : "") },
      el("td", { class: "n" }, l.folder_raw), el("td", {}, l.date_text), el("td", {}, testBox.checked ? l.lot : l.lot8));
    tr.addEventListener("click", () => selectLot(l));
    return tr;
  });
  tbody.replaceChildren(...(rows.length ? rows : [el("tr", {}, el("td", { colspan: 3, class: "muted" }, "該当するロットがありません"))]));
}

async function selectLot(l) {
  ctx = { folder: l.folder, lot: l.lot, label: l.label, test: testBox.checked ? "1" : "0", plate: "" };
  setCtx(ctx);
  renderLots();
  await showLot();
}

function flag(on, text) { return el("span", { class: "flag" + (on ? " on" : "") }, `${text} ${on ? "1" : "0"}`); }

async function showLot() {
  const panel = document.getElementById("lotPanel");
  if (!ctx.folder) return;
  try {
    const d = await api("/api/lot", { params: ctxParams(ctx) });
    const i = d.info || {};
    panel.replaceChildren(
      el("h2", {}, d.entry.label),
      el("div", { class: "row" },
        el("dl", { class: "kv" },
          el("dt", {}, "材質"), el("dd", {}, i.material ?? ""), el("dt", {}, "調質"), el("dd", {}, i.temper ?? ""),
          el("dt", {}, "板厚"), el("dd", {}, i.thickness ?? ""), el("dt", {}, "板幅"), el("dd", {}, i.width ?? ""),
          el("dt", {}, "板丈"), el("dd", {}, i.length ?? "")),
        el("dl", { class: "kv" },
          el("dt", {}, "用途ｺｰﾄﾞ"), el("dd", {}, i.use_code ?? ""), el("dt", {}, "用途名"), el("dd", {}, i.use_name ?? ""),
          el("dt", {}, "VC 上"), el("dd", {}, i.vc_upper ?? ""), el("dt", {}, "VC 下"), el("dd", {}, i.vc_lower ?? ""),
          el("dt", {}, "処理枚数"), el("dd", {}, d.plate_count ?? ""))),
      el("div", { class: "flags", style: "margin-top:8px" }, flag(d.has_itainfo, "ITAINFO.CSV"), flag(d.has_lotinfo, "LOTINFO.CSV")),
    );
    renderPlates(d.plates);
  } catch (e) {
    panel.replaceChildren(el("p", { class: "red" }, e.message));
    if (e.code === "lot_changed") { ctx = {}; setCtx(ctx); loadLots(); }
  }
}

function renderPlates(plates) {
  const p = document.getElementById("platePanel");
  p.hidden = false;
  const list = el("div", { class: "row" }, ...plates.map((name) => {
    const b = el("button", { type: "button", class: "btn" + (ctx.plate === name ? " primary" : "") }, name);
    b.addEventListener("click", () => { ctx.plate = name; setCtx(ctx); renderPlates(plates); showPlate(); });
    return b;
  }));
  const detail = el("div", { id: "plateDetail", style: "margin-top:10px" });
  p.replaceChildren(el("h2", {}, "板番号"), plates.length ? list : el("p", { class: "muted" }, "板フォルダがありません"), detail);
  if (!ctx.plate && plates.length) { ctx.plate = plates[0]; setCtx(ctx); renderPlates(plates); }
  if (ctx.plate) showPlate();
}

async function showPlate() {
  const box = document.getElementById("plateDetail");
  try {
    const s = await api("/api/plate", { params: ctxParams(ctx) });
    const go = (path) => () => { location.href = `${path}?${new URLSearchParams(ctxParams(ctx, { label: ctx.label }))}`; };
    box.replaceChildren(
      el("div", { class: "flags" }, flag(s.has_jyouban, "JYOBAN.CSV"), flag(s.has_itaatsu, "ITAATSU.CSV"), flag(s.has_freesori, "FREESORI.CSV")),
      el("dl", { class: "kv", style: "margin-top:8px" },
        el("dt", {}, "作業日時"), el("dd", {}, s.work_period || ""),
        el("dt", {}, "正味作業時間"), el("dd", {}, s.work_seconds || "")),
      el("div", { class: "row", style: "margin-top:10px" },
        el("button", { type: "button", class: "btn primary", onclick: go("/analysis") }, "歪・板厚を見る"),
        el("button", { type: "button", class: "btn", onclick: go("/got"), disabled: !s.has_itaatsu }, "GOT補正値"),
        el("button", { type: "button", class: "btn", onclick: go("/calibration"), disabled: !(ctx.test === "1" && s.has_jyouban) }, "校正記録(テスト材)")),
    );
  } catch (e) { box.replaceChildren(el("p", { class: "red" }, e.message)); }
}

testBox.addEventListener("change", () => { ctx = { test: testBox.checked ? "1" : "0" }; setCtx(ctx); document.getElementById("platePanel").hidden = true; loadLots(); });
document.getElementById("filter").addEventListener("input", renderLots);
document.getElementById("reloadLots").addEventListener("click", (ev) => busy(ev.currentTarget, loadLots));

loadLots().then(() => { if (ctx.folder) showLot(); });
