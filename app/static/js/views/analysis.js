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
    if (last.notice) toast(last.notice, "warn");          // 歪のデータが無いなどは、短く1回だけ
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
      "data-rc": `${r},${c}`,
      style: `background:${color(v)}`, title: `X ${h.x_axis_raw[c]} / Y ${h.y_axis_raw[r]} : ${v}`,
    }, fmt0(v)))));
  // 歪算出位置は表の緑枠とボタンだけを書き換える(全体を描き直すと板歪可視化が読み込み直され、
  // Z軸強調倍率などの表示設定が元に戻ってしまう)
  const setMarks = (k) => {
    marks = k;
    const on = new Set((k ? h.positions[k] : []).map(([r, c]) => `${r},${c}`));
    document.querySelectorAll("#tabHizumi table.hz td[data-rc]").forEach((td) => td.classList.toggle("mark", on.has(td.dataset.rc)));
    document.querySelectorAll("#tabHizumi .posbtns [data-mark]").forEach((b) => b.classList.toggle("on", b.dataset.mark === k));
  };
  const posBtns = el("div", { class: "posbtns" },
    ...["LU", "LT", "LD", "UP", "CT", "DW", "RU", "RT", "RD"].map((k) => el("button", {
      type: "button", class: "btn" + (marks === k ? " on" : ""), "data-mark": k, onclick: () => setMarks(k),
    }, k)),
    el("button", { type: "button", class: "btn", onclick: () => setMarks(null) }, "クリア"));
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

// 数値は1行にまとめる(歪は歪タブ、板厚は板厚タブの中だけ)
const stat = (k, v, u) => el("span", { class: "st" }, el("b", {}, k), v, u ? el("i", {}, u) : "");
function hizumiStats(h) {
  const st = h.stats;
  return el("div", { class: "statline" },
    stat("歪 平均", st.average), stat("最大", st.maximum), stat("最小", st.minimum), stat("差", st.difference),
    stat("幅反り", st.haba), stat("丈反り", st.take, "μm"),
    el("span", { class: "sep" }),
    el("span", { class: "st" }, el("b", {}, "歪算出(μm)")), ...h.oblique.map((o) => stat(o.name, o.value)));
}
function itaatsuStats(it) {
  return el("div", { class: "statline" },
    stat("板厚 平均", it.average, "mm"), stat("最大", it.maximum, `(差 ${it.max_diff})`), stat("最小", it.minimum, `(差 ${it.min_diff})`));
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

// 定盤歪 | 板歪可視化 の幅の比率(仕切りをドラッグ。ダブルクリックで半分ずつ。比率は覚える)
const SPLIT_KEY = "aim.hzSplit";
let split = 50;
try { const v = parseFloat(localStorage.getItem(SPLIT_KEY)); if (v >= 15 && v <= 85) split = v; } catch (e) { /* 既定 */ }

function fitTable(box) {
  // 表を左の枠の幅に合わせて拡大・縮小する(比率を変えたら表の大きさも変わる)
  const t = box?.querySelector("table.hz");
  if (!t || !box.clientWidth) return;
  t.style.zoom = "1";
  const k = Math.min(1.6, Math.max(0.45, (box.clientWidth - 4) / t.offsetWidth));
  t.style.zoom = String(k.toFixed(3));
}

function splitView(leftPanel, right) {
  const left = el("div", { class: "hzleft" }, leftPanel);
  const wrap = el("div", { class: "hzsplit" });
  const bar = el("div", { class: "hzbar", role: "separator", "aria-orientation": "vertical", title: "ドラッグで比率を変える(ダブルクリックで半分ずつ)" });
  const apply = () => {
    left.style.flexBasis = `${split}%`;
    fitTable(left.querySelector(".scroll"));
  };
  bar.addEventListener("pointerdown", (e) => {
    bar.setPointerCapture(e.pointerId);
    wrap.classList.add("dragging");                 // 3D の iframe がポインタを取らないように
    const move = (ev) => {
      const r = wrap.getBoundingClientRect();
      split = Math.min(85, Math.max(15, ((ev.clientX - r.left) / r.width) * 100));
      apply();
    };
    const up = () => {
      wrap.classList.remove("dragging");
      bar.removeEventListener("pointermove", move);
      try { localStorage.setItem(SPLIT_KEY, String(split.toFixed(1))); } catch (e2) { /* 保存できなくても動く */ }
    };
    bar.addEventListener("pointermove", move);
    bar.addEventListener("pointerup", up, { once: true });
    bar.addEventListener("pointercancel", up, { once: true });
  });
  bar.addEventListener("dblclick", () => { split = 50; apply(); try { localStorage.setItem(SPLIT_KEY, "50"); } catch (e) { /* なし */ } });
  wrap.append(left, bar, right);
  requestAnimationFrame(apply);
  return wrap;
}

function render() {
  const h = last?.hizumi, it = last?.itaatsu;
  const box = document.getElementById("tabHizumi");
  const keep = box.querySelector(".hzsplit");
  if (h && keep) {
    // 読み直しでは表と数値だけ差し替える(板歪可視化はそのまま。表示設定を戻さない)
    box.querySelector(".statline")?.replaceWith(hizumiStats(h));
    keep.querySelector(".hzleft").replaceChildren(hizumiPanel(h));
    requestAnimationFrame(() => fitTable(keep.querySelector(".hzleft .scroll")));
  } else {
    box.replaceChildren(...(h
      ? [hizumiStats(h), splitView(hizumiPanel(h), viewerPanel())]
      : [none("この板には歪のデータ(JYOUBAN.csv)がありません。")]));
  }
  document.getElementById("tabItaatsu").replaceChildren(...(it
    ? [itaatsuStats(it), itaatsuPanel(it)] : [none("この板には板厚のデータ(ITAATSU.csv)がありません。")]));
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

function setTab(t, remember = true) {
  tab = t;
  if (remember) { try { localStorage.setItem(TAB_KEY, t); } catch (e) { /* 保存できなくても動く */ } }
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
  if (t === "hizumi") fitTable(document.querySelector("#tabHizumi .scroll"));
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

// ---- 表面写真(P00n 直下の F_/B_ 画像を A〜C × 1〜10 で枠なしにつなぎ、枠の中を拡大) ----
// 座標は「板の上の実寸(mm)」で持つ。検査機の画素は正方形ではない(横 0.30mm・縦 0.26mm など)ので、
// 画素のまま並べると板がつぶれて見える。サーバが {面}_Image.dat の解像度と {面}_HYOUMEN2.csv の位置から
// 各画像の [左, 上, 幅, 高さ] を出す(無い板は画素の格子 = unit "px")。
let imgs = null;
let imgSide = localStorage.getItem("aim.imgSide") || "F";
const view = { TW: 1, TH: 1, res: 1, rows: [], cols: [], cells: [], side: null, z: 0, cx: 0, cy: 0, ovScale: 1 };
const ZOOM_KEY = "aim.imgZoomPx";        // 拡大率は「画像の1画素が画面の何px か」で覚える(単位に左右されない)
let zoomPx = 0.5;
try { const z = parseFloat(localStorage.getItem(ZOOM_KEY)); if (z > 0) zoomPx = z; } catch (e) { /* 既定 */ }

function imgUrl(name, v) {
  return reportUrl("/api/plate/image", { ...ctxParams(ctx), name, v });
}

function mosaic(target) {
  // 30枠を1枚に並べる(画像の無い枠は何も置かない=地の色)。画像は実寸の枠いっぱいに描く(画素が正方形でないぶんを直す)
  target.style.width = `${view.TW}px`;
  target.style.height = `${view.TH}px`;
  target.replaceChildren(...view.cells.map((c) => el("img", {
    src: imgUrl(c.name, c.v), alt: c.name, decoding: "async", draggable: "false",
    style: `left:${c.rect[0]}px;top:${c.rect[1]}px;width:${c.rect[2]}px;height:${c.rect[3]}px`,
  })));
}

function renderImgs() {
  const side = imgs.sides.find((s) => s.side === imgSide) || imgs.sides[0];
  document.getElementById("imgSide").replaceChildren(...imgs.sides.map((s) => el("label", {},
    el("input", { type: "radio", name: "imgSide", value: s.side, checked: s.side === side.side,
      onchange: () => { imgSide = s.side; localStorage.setItem("aim.imgSide", s.side); renderImgs(); } }),
    el("span", {}, `${s.name}(${s.count})`))));
  const real = side.unit === "mm";
  document.getElementById("imgInfo").textContent = imgs.total
    ? `${ctx.plate}　表面 ${imgs.sides[0].count} 枚・裏面 ${imgs.sides[1].count} 枚` +
      (real ? `　実寸で表示(1画素 横 ${side.res[0]}mm・縦 ${side.res[1]}mm)` : "　画素のまま表示(解像度・位置のファイルなし)")
    : `${ctx.plate} には画像検査の画像がありません`;
  if (view.side !== side.side) { view.cx = 0; view.cy = 0; }
  view.side = side.side;
  view.TW = side.width; view.TH = side.height;
  view.res = real ? Math.min(side.res[0], side.res[1]) : 1;     // 1画素の大きさ(拡大率の換算)
  view.rows = side.rows; view.cols = side.cols; view.cells = side.cells;
  view.rowCenters = side.row_centers; view.colCenters = side.col_centers;
  mosaic(document.getElementById("ovMos"));
  mosaic(document.getElementById("zmMos"));
  if (!view.cx) { view.cx = view.TW / 2; view.cy = view.TH / 2; }
  layoutImgs();
}

function layoutImgs() {
  if (!imgs || document.getElementById("imgPanel").hidden) return;   // 隠れている間は大きさが測れない
  const ov = document.getElementById("ov");
  const maxW = ov.parentElement.clientWidth - 22;
  const maxH = Math.max(320, window.innerHeight - Math.max(0, ov.getBoundingClientRect().top) - 70);
  const ovW = Math.min(maxW, maxH * view.TW / view.TH);
  view.ovScale = ovW / view.TW;
  const ovH = view.TH * view.ovScale;
  ov.style.width = `${ovW}px`;
  ov.style.height = `${ovH}px`;
  ov.style.flex = "none";
  // 見出し(列 1〜10・行 A〜C)は各画像の中心に置く
  const cols = document.getElementById("ovCols");
  cols.style.width = `${ovW}px`;
  cols.replaceChildren(...view.cols.map((c, i) => el("span", { style: `left:${view.colCenters[i] * view.ovScale}px` }, String(c))));
  const rows = document.getElementById("ovRows");
  rows.style.height = `${ovH}px`;
  rows.replaceChildren(...view.rows.map((r, i) => el("span", { style: `top:${view.rowCenters[i] * view.ovScale}px` }, r)));
  document.getElementById("ovMos").style.transform = `scale(${view.ovScale})`;
  const zm = document.getElementById("zm");
  zm.style.height = `${Math.max(ovH, 320)}px`;
  // 拡大率の下限 = 板全体が拡大側に入る大きさ、上限 = 画像の1画素が画面の 3px
  const zr = document.getElementById("zmRange");
  const minZ = Math.min(zm.clientWidth / view.TW, zm.clientHeight / view.TH);
  zr.min = String(minZ);
  zr.max = String(3 / view.res);
  zr.step = "any";
  view.z = zoomPx / view.res;
  updateZoom();
}

function clampCenter() {
  const zm = document.getElementById("zm");
  const hw = zm.clientWidth / view.z / 2, hh = zm.clientHeight / view.z / 2;
  const { TW, TH } = view;
  view.cx = hw * 2 >= TW ? TW / 2 : Math.min(Math.max(view.cx, hw), TW - hw);
  view.cy = hh * 2 >= TH ? TH / 2 : Math.min(Math.max(view.cy, hh), TH - hh);
}

function cellAt(x, y) {
  // 中心がどの枠か(重なっているところは後に描いた枠)
  let hit = null;
  for (const c of view.cells) {
    const [l, t, w, h] = c.rect;
    if (x >= l && x < l + w && y >= t && y < t + h) hit = c;
  }
  return hit;
}

function updateZoom() {
  const zr = document.getElementById("zmRange");
  view.z = Math.min(Math.max(view.z, +zr.min), +zr.max);
  zr.value = String(view.z);
  zoomPx = view.z * view.res;
  clampCenter();
  const zm = document.getElementById("zm");
  const vw = zm.clientWidth / view.z, vh = zm.clientHeight / view.z;    // 拡大側に見えている範囲
  const x0 = view.cx - vw / 2, y0 = view.cy - vh / 2;
  document.getElementById("zmMos").style.transform = `translate(${-x0 * view.z}px, ${-y0 * view.z}px) scale(${view.z})`;
  const f = document.getElementById("ovFrame"), s = view.ovScale;
  f.style.left = `${x0 * s}px`; f.style.top = `${y0 * s}px`;
  f.style.width = `${vw * s}px`; f.style.height = `${vh * s}px`;
  document.getElementById("zmText").textContent = `${zoomPx.toFixed(2)} 倍`;
  const c = cellAt(view.cx, view.cy);
  document.getElementById("zmPos").textContent = c ? `中心 ${c.row}-${c.col}` : "";
  try { localStorage.setItem(ZOOM_KEY, String(zoomPx)); } catch (e) { /* 保存できなくても動く */ }
}

function setZoom(z, keep = null) {
  // keep: 拡大側でこの点を同じ画面位置に保つ(ホイールのとき)
  const zr = document.getElementById("zmRange");
  const zz = Math.min(Math.max(z, +zr.min), +zr.max);
  if (keep) {
    const px = (keep.x - view.cx) * view.z, py = (keep.y - view.cy) * view.z;
    view.cx = keep.x - px / zz; view.cy = keep.y - py / zz;
  }
  view.z = zz;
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
window.addEventListener("resize", () => { layoutImgs(); fitTable(document.querySelector("#tabHizumi .scroll")); });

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
  // 写真が1枚も無い板では、表面写真のタブごと出さない(黒い背景だけになるので)
  const none = !imgs || !imgs.total;
  document.getElementById("tabBtnImg").hidden = none;
  if (none && tab === "img") setTab("hizumi", false);
  tabBadges();
}

document.getElementById("imgReload").addEventListener("click", loadImgs);
setTab(tab);
loadImgs();
// 押さなくても、データがあれば歪・板厚を展開しておく(利用者の指示)
if (ready) run("auto", document.getElementById("btnMain"));
