// 歪・板厚(VBA: 対象板データ抽出 / 寸法歪データ強制読込 / 板厚データ強制読込 / 歪算出位置表示 / 板厚合わせ)
import { api, busy, ctxParams, el, getCtx, refreshSteps, reportUrl, toast } from "../app.js";

const ctx = getCtx();
let last = null;          // 直近の結果
let marks = null;         // 歪算出位置表示(LT…RD)

const ready = ctx.folder && ctx.plate;
document.getElementById("target").textContent = ready
  ? `${ctx.test === "1" ? "テスト材 " : ""}${ctx.label || ctx.folder}  ${ctx.plate}` : "ロット・板が選ばれていません(工程①で選択)";
["btnMain", "btnHizumi", "btnItaatsu"].forEach((id) => { document.getElementById(id).disabled = !ready; });

const anomaly = () => document.querySelector("input[name=anomaly]:checked").value;

// kind: main(対象板データ抽出)/ hizumi・itaatsu(強制読込)/ auto(画面を開いたとき。データがあれば展開)
async function run(kind, btn) {
  await busy(btn, async () => {
    const path = { main: "/api/analysis/main", hizumi: "/api/analysis/hizumi", itaatsu: "/api/analysis/itaatsu",
      auto: "/api/analysis/auto" }[kind];
    last = await api(path, { method: "POST", body: ctxParams(ctx, { anomaly: anomaly() === "1" }) });
    last.via = kind;
    marks = null;
    render();
    const has = !!(last.hizumi || last.itaatsu);
    document.getElementById("btnPrint").disabled = !has;
    document.getElementById("btnExcel").disabled = !has;
    document.getElementById("loadedNote").textContent = !has ? "この板には歪・板厚のデータ(JYOUBAN.csv・ITAATSU.csv)がありません。"
      : last.view_only ? `${last.hizumi ? "歪" : "板厚"}のデータだけあるので表示だけしています。校正値Save に使う寸法データ(DATA)にするには「強制読込」を押してください。`
      : last.kind === "itaatsu" ? "校正値Save に使う寸法データ(DATA)は空になりました(VBA の板厚データ強制読込と同じ)。"
      : "この板の寸法データを、校正値Save に使う寸法データ(DATA)として記録しました。";
    refreshSteps(ctx);
  });
}

// 3色カラースケール(Excel と同じ: 最小=青 / 50%点=白 / 最大=赤)
function scale(values) {
  const s = [...values].sort((a, b) => a - b);
  const n = s.length, lo = s[0], hi = s[n - 1];
  const rank = 0.5 * (n - 1), k = Math.floor(rank);
  const mid = s[k] + (s[Math.min(k + 1, n - 1)] - s[k]) * (rank - k);
  const c1 = [90, 138, 198], c2 = [252, 253, 255], c3 = [248, 105, 107];
  const mix = (a, b, t) => a.map((x, i) => Math.round(x + (b[i] - x) * t));
  return (v) => {
    const rgb = v <= mid ? mix(c1, c2, mid === lo ? 0 : (v - lo) / (mid - lo)) : mix(c2, c3, hi === mid ? 1 : (v - mid) / (hi - mid));
    return `rgb(${rgb.join(",")})`;
  };
}
const fmt0 = (v) => { const r = Math.sign(v) * Math.round(Math.abs(v)); return String(r); };

function hizumiPanel(h) {
  const grid = h.grid;
  const color = scale(grid.flat());
  const markSet = new Set((marks ? h.positions[marks] : []).map(([r, c]) => `${r},${c}`));
  const head = el("tr", {}, el("th", {}, "座標(mm)"), ...h.x_axis.map((x) => el("th", {}, x)));
  const rows = grid.map((row, r) => el("tr", {}, el("th", {}, h.y_axis[r]),
    ...row.map((v, c) => el("td", {
      class: (h.anomaly[r][c] ? "anom " : "") + (markSet.has(`${r},${c}`) ? "mark" : ""),
      style: `background:${color(v)}`, title: `X ${h.x_axis_raw[c]} / Y ${h.y_axis_raw[r]} : ${v}`,
    }, fmt0(v)))));
  const posBtns = el("div", { class: "posbtns" },
    ...["LU", "LT", "LD", "UP", "CT", "DW", "RU", "RT", "RD"].map((k) => el("button", {
      type: "button", class: "btn" + (marks === k ? " on" : ""), onclick: () => { marks = k; render(); },
    }, k)),
    el("button", { type: "button", class: "btn", onclick: () => { marks = null; render(); } }, "クリア"));
  return el("div", { class: "panel" },
    el("div", { class: "row", style: "align-items:center;margin-bottom:6px;gap:8px" },
      el("h2", { style: "margin:0" }, "定盤歪(μm)"),
      el("span", { class: "small muted" }, "左上 X=−759 / Y=+1521.2、最小=青・中央値=白・最大=赤"),
      h.anomaly_found ? el("span", { class: "small warn-text" }, h.remove_anomaly
        ? `異常値 ${h.anomaly_found} 点 → 除去して置き換え ${h.anomaly_count} 点(赤枠)` : `異常値 ${h.anomaly_found} 点(未処理)`) : null),
    el("div", { class: "row", style: "align-items:center;margin-bottom:6px;gap:6px" },
      el("span", { class: "small muted" }, "歪算出位置表示(対象座標に緑枠)"), posBtns),
    el("div", { class: "scroll" }, el("table", { class: "hz compact" }, head, ...rows)));
}

// 数値(歪情報・板厚情報・歪算出)をタイルで上に並べる
function tilesPanel(h, it) {
  const tile = (k, v, u) => el("div", { class: "tile" }, el("div", { class: "k" }, k), el("div", { class: "v" }, v), el("div", { class: "u" }, u));
  const tiles = [];
  if (h) {
    const st = h.stats;
    tiles.push(tile("歪 平均値", st.average, "μm"), tile("最大値", st.maximum, "μm"), tile("最小値", st.minimum, "μm"),
      tile("差", st.difference, "μm"), tile("幅反り", st.haba, "μm"), tile("丈反り", st.take, "μm"));
  }
  if (h && it) tiles.push(el("div", { class: "tile sep" }));
  if (it) tiles.push(tile("板厚 平均値", it.average, "mm"), tile("最大値", it.maximum, `差 ${it.max_diff}`), tile("最小値", it.minimum, `差 ${it.min_diff}`));
  return el("div", { class: "panel" },
    el("div", { class: "tiles" }, ...tiles),
    h ? el("div", { class: "obl" }, el("span", { class: "small muted" }, "歪算出(μm)"),
      ...h.oblique.map((o) => el("span", {}, el("b", {}, o.name), o.value))) : null);
}

function itaatsuPanel(it) {
  const head = el("tr", {}, el("th", {}, ""), ...it.xs.map((x) => el("th", {}, x)));
  const rows = it.grid.map((row, r) => el("tr", {}, el("th", {}, it.ys[r]), ...row.map((v) => el("td", { class: "n" }, v))));
  const micro = el("div", { id: "match" });
  const p = el("div", { class: "panel" },
    el("h2", {}, "【板厚情報】"),
    el("table", { class: "t" }, head, ...rows),
    el("h3", {}, "板厚合わせ(ﾏｲｸﾛﾒｰﾀ)"),
    el("p", { class: "small muted" }, "ﾏｲｸﾛﾒｰﾀの実測値を入れると、補正値(=ﾏｲｸﾛ−測定値)と段ごとの平均を出します。空欄は 0 として計算します(VBA のシートの式と同じ)。"),
    micro);
  renderMatch(micro, {});
  return p;
}

async function renderMatch(box, values) {
  try {
    const r = await api("/api/itaatsu/match", { method: "POST", body: ctxParams(ctx, { micrometer: values }) });
    const f3 = (v) => (v === null || v === undefined ? "" : Number(v).toFixed(3));
    const tables = r.rows.map((sec) => el("table", { class: "t" },
      el("tr", {}, el("th", {}, sec.name), el("th", {}, "測定値"), el("th", {}, "ﾏｲｸﾛﾒｰﾀ"), el("th", {}, "補正値")),
      ...sec.points.map((pt) => {
        const inp = el("input", { type: "text", class: "num", value: pt.micrometer ?? "", "data-cell": pt.cell, inputmode: "decimal" });
        inp.addEventListener("change", () => {
          const vals = {}; box.querySelectorAll("input[data-cell]").forEach((i) => { vals[i.dataset.cell] = i.value; });
          renderMatch(box, vals);
        });
        return el("tr", {}, el("td", {}, pt.cell), el("td", { class: "n" }, f3(pt.measured)), el("td", {}, inp), el("td", { class: "n" }, f3(pt.correction)));
      }),
      el("tr", {}, el("th", { colspan: 3 }, "平均"), el("td", { class: "n" }, f3(sec.average)))));
    box.replaceChildren(el("div", { class: "row" }, ...tables));
  } catch (e) { box.replaceChildren(el("p", { class: "red" }, e.message)); }
}

// 3D は見えているときに読み込む(隠れたまま読み込むと描画の大きさが 0 になる)
let viewerFrame = null;
function viewerPanel() {
  const src = `/viewer/embed?${new URLSearchParams(ctxParams(ctx, { t: window.APP.token, label: ctx.label || "" }))}`;
  if (!viewerFrame) viewerFrame = el("iframe", { class: "viewerframe", title: "板歪可視化" });
  viewerFrame.dataset.src = src;
  if (tab === "hizumi" && viewerFrame.getAttribute("src") !== src) viewerFrame.setAttribute("src", src);
  return el("div", { class: "panel viewerpane" },
    el("div", { class: "row", style: "align-items:center;margin-bottom:6px" }, el("h2", { style: "margin:0" }, "板歪可視化(3D・ヒートマップ・分析)"),
      el("span", { class: "small muted" }, "選んだ板の JYOUBAN.csv")),
    viewerFrame);
}

const none = (text) => el("div", { class: "panel" }, el("p", { class: "muted", style: "margin:0" }, text));

function render() {
  const h = last?.hizumi, it = last?.itaatsu;
  document.getElementById("summary").replaceChildren(h || it ? tilesPanel(h, it) : "");
  document.getElementById("tabHizumi").replaceChildren(h
    ? el("div", { class: "hzrow" }, hizumiPanel(h), viewerPanel())
    : none("この板には歪のデータ(JYOUBAN.csv)がありません。"));
  document.getElementById("tabItaatsu").replaceChildren(it ? itaatsuPanel(it) : none("この板には板厚のデータ(ITAATSU.csv)がありません。"));
  // 「異常値除去 / 未処理」は異常値があるときだけ出す
  document.getElementById("anomalySeg").hidden = !(h && h.anomaly_found > 0);
  tabBadges();
}

// ---- 歪・板厚・表面写真のタブ ----
const TAB_KEY = "aim.anaTab";
let tab = "hizumi";
try { const t = localStorage.getItem(TAB_KEY); if (["hizumi", "itaatsu", "img"].includes(t)) tab = t; } catch (e) { /* 既定 */ }

function tabBadges() {
  const badge = (id, label, note, warn) => {
    const b = document.getElementById(id);
    b.replaceChildren(label, note ? el("small", { class: warn ? "" : "muted" }, note) : "");
  };
  const h = last?.hizumi, it = last?.itaatsu;
  badge("tabBtnHizumi", "歪", !last ? "" : h ? (h.anomaly_found ? `異常値 ${h.anomaly_found}` : "") : "なし", !!h?.anomaly_found);
  badge("tabBtnItaatsu", "板厚", !last ? "" : it ? "" : "なし", false);
  badge("tabBtnImg", "表面写真", imgs ? (imgs.total ? `${imgs.total} 枚` : "なし") : "", false);
}

function setTab(t) {
  tab = t;
  try { localStorage.setItem(TAB_KEY, t); } catch (e) { /* 保存できなくても動く */ }
  document.querySelectorAll("#anaTabs [data-tab]").forEach((b) => {
    const on = b.dataset.tab === t;
    b.classList.toggle("on", on);
    b.setAttribute("aria-selected", on ? "true" : "false");
  });
  document.querySelectorAll("[data-pane]").forEach((p) => { p.hidden = p.dataset.pane !== t; });
  if (t === "hizumi" && viewerFrame?.dataset.src && viewerFrame.getAttribute("src") !== viewerFrame.dataset.src) {
    viewerFrame.setAttribute("src", viewerFrame.dataset.src);
  }
  if (t === "img") layoutImgs();
}
document.querySelectorAll("#anaTabs [data-tab]").forEach((b) => b.addEventListener("click", () => setTab(b.dataset.tab)));

document.getElementById("btnMain").addEventListener("click", (e) => run("main", e.currentTarget));
// 異常値除去 / 未処理 を切り替えたら、同じ読み方で読み直す
document.querySelectorAll("input[name=anomaly]").forEach((r) => r.addEventListener("change", () => {
  if (last) run(last.via === "auto" ? "auto" : last.kind, document.getElementById("btnMain"));
}));
const closeMenu = (e) => { e.currentTarget.closest("details").open = false; };
document.getElementById("btnHizumi").addEventListener("click", (e) => { closeMenu(e); run("hizumi", e.currentTarget); });
document.getElementById("btnItaatsu").addEventListener("click", (e) => { closeMenu(e); run("itaatsu", e.currentTarget); });
document.getElementById("btnPrint").addEventListener("click", () => {
  if (!last) return;
  window.open(reportUrl("/report/hizumi", ctxParams(ctx, { kind: last.kind, anomaly: anomaly(), marks: marks || "" })), "_blank");
});
document.getElementById("btnExcel").addEventListener("click", (e) => busy(e.currentTarget, async () => {
  const r = await api("/api/excel/hizumi", { method: "POST", body: ctxParams(ctx, { kind: last.kind, anomaly: anomaly() === "1" }) });
  toast(r.message, "ok");
}));

// ---- 画像検査(P00n 直下の F_/B_ 画像を A〜C × 1〜10 で枠なしにつなぎ、枠の中を拡大) ----
// 座標は「つないだ1枚の画素」(幅 10×W、高さ 3×H。W×H は画像1枚の大きさ)で持つ。
let imgs = null;
let imgSide = localStorage.getItem("aim.imgSide") || "F";
const view = { W: 1074, H: 2098, rows: [], cols: [], cells: [], z: 0.25, cx: 0, cy: 0, ovScale: 1 };
try { const z = parseFloat(localStorage.getItem("aim.imgZoom")); if (z > 0) view.z = z; } catch (e) { /* 既定 */ }

function imgUrl(name, v) {
  return reportUrl("/api/plate/image", { ...ctxParams(ctx), name, v });
}

function mosaic(target) {
  // 30枠を1枚に並べる(画像の無い枠は何も置かない=地の色)
  const { W, H } = view;
  target.style.width = `${10 * W}px`;
  target.style.height = `${3 * H}px`;
  target.replaceChildren(...view.cells.map((c) => el("img", {
    src: imgUrl(c.name, c.v), alt: c.name, decoding: "async", draggable: "false",
    style: `left:${(c.col - 1) * W}px;top:${view.rows.indexOf(c.row) * H}px;width:${W}px;height:${H}px`,
  })));
}

function renderImgs() {
  const side = imgs.sides.find((s) => s.side === imgSide) || imgs.sides[0];
  document.getElementById("imgSide").replaceChildren(...imgs.sides.map((s) => el("label", {},
    el("input", { type: "radio", name: "imgSide", value: s.side, checked: s.side === side.side,
      onchange: () => { imgSide = s.side; localStorage.setItem("aim.imgSide", s.side); renderImgs(); } }),
    el("span", {}, `${s.name}(${s.count})`))));
  document.getElementById("imgInfo").textContent = imgs.total
    ? `${ctx.plate}　表面 ${imgs.sides[0].count} 枚・裏面 ${imgs.sides[1].count} 枚`
    : `${ctx.plate} には画像検査の画像がありません`;
  [view.W, view.H] = side.size || [1074, 2098];
  view.rows = side.rows;
  view.cols = side.cols;
  view.cells = side.cells;
  const cols = document.getElementById("ovCols");
  cols.style.gridTemplateColumns = "repeat(10, 1fr)";
  cols.replaceChildren(...side.cols.map((c) => el("div", {}, String(c))));
  const rows = document.getElementById("ovRows");
  rows.style.gridTemplateRows = "repeat(3, 1fr)";
  rows.replaceChildren(...side.rows.map((r) => el("div", {}, r)));
  mosaic(document.getElementById("ovMos"));
  mosaic(document.getElementById("zmMos"));
  if (!view.cx) { view.cx = 5 * view.W; view.cy = 1.5 * view.H; }
  layoutImgs();
}

function layoutImgs() {
  if (!imgs || document.getElementById("imgPanel").hidden) return;   // 隠れている間は大きさが測れない
  const { W, H } = view;
  const ov = document.getElementById("ov");
  const maxW = ov.parentElement.clientWidth - 22;
  const maxH = Math.max(240, window.innerHeight - Math.max(0, ov.getBoundingClientRect().top) - 90);
  const ovW = Math.min(maxW, maxH * (10 * W) / (3 * H));
  view.ovScale = ovW / (10 * W);
  ov.style.width = `${ovW}px`;
  ov.style.height = `${3 * H * view.ovScale}px`;
  ov.style.flex = "none";
  document.getElementById("ovCols").style.width = `${ovW}px`;
  document.getElementById("ovRows").style.height = ov.style.height;
  document.getElementById("ovMos").style.transform = `scale(${view.ovScale})`;
  const zm = document.getElementById("zm");
  zm.style.height = ov.style.height;
  // 拡大率の下限 = 1枚全体が拡大側に入る大きさ
  const zr = document.getElementById("zmRange");
  const minZ = Math.min(zm.clientWidth / (10 * W), zm.clientHeight / (3 * H));
  zr.min = String(Math.max(0.01, +minZ.toFixed(3)));
  updateZoom();
}

function clampCenter() {
  const zm = document.getElementById("zm");
  const hw = zm.clientWidth / view.z / 2, hh = zm.clientHeight / view.z / 2;
  const TW = 10 * view.W, TH = 3 * view.H;
  view.cx = hw * 2 >= TW ? TW / 2 : Math.min(Math.max(view.cx, hw), TW - hw);
  view.cy = hh * 2 >= TH ? TH / 2 : Math.min(Math.max(view.cy, hh), TH - hh);
}

function updateZoom() {
  const zr = document.getElementById("zmRange");
  view.z = Math.min(Math.max(view.z, +zr.min), +zr.max);
  zr.value = String(view.z);
  clampCenter();
  const zm = document.getElementById("zm");
  const vw = zm.clientWidth / view.z, vh = zm.clientHeight / view.z;    // 拡大側に見えている範囲(画素)
  const x0 = view.cx - vw / 2, y0 = view.cy - vh / 2;
  document.getElementById("zmMos").style.transform = `translate(${-x0 * view.z}px, ${-y0 * view.z}px) scale(${view.z})`;
  const f = document.getElementById("ovFrame"), s = view.ovScale;
  f.style.left = `${x0 * s}px`; f.style.top = `${y0 * s}px`;
  f.style.width = `${vw * s}px`; f.style.height = `${vh * s}px`;
  document.getElementById("zmText").textContent = `${view.z.toFixed(3)} 倍`;
  const r = view.rows[Math.min(2, Math.max(0, Math.floor(view.cy / view.H)))];
  const c = view.cols[Math.min(9, Math.max(0, Math.floor(view.cx / view.W)))];
  document.getElementById("zmPos").textContent = r && c ? `中心 ${r}-${c}` : "";
  try { localStorage.setItem("aim.imgZoom", String(view.z)); } catch (e) { /* 保存できなくても動く */ }
}

function setZoom(z, keep = null) {
  // keep: 拡大側でこの点(画素)を同じ画面位置に保つ(ホイールのとき)
  if (keep) {
    const old = view.z;
    const zz = Math.min(Math.max(z, +document.getElementById("zmRange").min), 2);
    const px = (keep.x - view.cx) * old, py = (keep.y - view.cy) * old;    // 中心からの画面上のずれ
    view.cx = keep.x - px / zz; view.cy = keep.y - py / zz;
    view.z = zz;
  } else {
    view.z = z;
  }
  updateZoom();
}

// 全体図: 押した所へ枠を移す・枠をドラッグ
(() => {
  const ov = document.getElementById("ov");
  let dragging = false, grab = { x: 0, y: 0 };
  const toPx = (e) => {
    const r = ov.getBoundingClientRect();
    return { x: (e.clientX - r.left) / view.ovScale, y: (e.clientY - r.top) / view.ovScale };
  };
  ov.addEventListener("pointerdown", (e) => {
    if (!imgs) return;
    const p = toPx(e);
    if (e.target.id !== "ovFrame") { view.cx = p.x; view.cy = p.y; updateZoom(); }
    grab = { x: p.x - view.cx, y: p.y - view.cy };
    dragging = true;
    ov.setPointerCapture(e.pointerId);
  });
  ov.addEventListener("pointermove", (e) => {
    if (!dragging) return;
    const p = toPx(e);
    view.cx = p.x - grab.x; view.cy = p.y - grab.y;
    updateZoom();
  });
  const end = () => { dragging = false; };
  ov.addEventListener("pointerup", end);
  ov.addEventListener("pointercancel", end);
})();

// 拡大側: ドラッグで移動・ホイールで拡大縮小
(() => {
  const zm = document.getElementById("zm");
  let last = null;
  zm.addEventListener("pointerdown", (e) => { last = { x: e.clientX, y: e.clientY }; zm.classList.add("drag"); zm.setPointerCapture(e.pointerId); });
  zm.addEventListener("pointermove", (e) => {
    if (!last) return;
    view.cx -= (e.clientX - last.x) / view.z; view.cy -= (e.clientY - last.y) / view.z;
    last = { x: e.clientX, y: e.clientY };
    updateZoom();
  });
  const end = () => { last = null; zm.classList.remove("drag"); };
  zm.addEventListener("pointerup", end);
  zm.addEventListener("pointercancel", end);
  zm.addEventListener("wheel", (e) => {
    if (!imgs) return;
    e.preventDefault();
    const r = zm.getBoundingClientRect();
    const keep = { x: view.cx + (e.clientX - r.left - r.width / 2) / view.z, y: view.cy + (e.clientY - r.top - r.height / 2) / view.z };
    setZoom(view.z * (e.deltaY < 0 ? 1.15 : 1 / 1.15), keep);
  }, { passive: false });
})();

document.getElementById("zmRange").addEventListener("input", (e) => setZoom(parseFloat(e.target.value)));
document.getElementById("zmIn").addEventListener("click", () => setZoom(view.z * 1.25));
document.getElementById("zmOut").addEventListener("click", () => setZoom(view.z / 1.25));
window.addEventListener("resize", () => layoutImgs());

async function loadImgs() {
  const panel = document.getElementById("imgPanel");
  if (!ready) { panel.hidden = true; return; }
  try {
    imgs = await api("/api/plate/images", { params: ctxParams(ctx) });
    if (!imgs.sides.find((s) => s.side === imgSide)?.count) {
      const other = imgs.sides.find((s) => s.count);
      if (other) imgSide = other.side;
    }
    renderImgs();
  } catch (e) {
    imgs = null;
    document.getElementById("imgInfo").textContent = e.message;
  }
  tabBadges();
}

document.getElementById("imgReload").addEventListener("click", loadImgs);
setTab(tab);
loadImgs();
// 押さなくても、データがあれば歪・板厚を展開しておく(利用者の指示)
if (ready) run("auto", document.getElementById("btnMain"));
