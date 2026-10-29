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

async function run(kind, btn) {
  await busy(btn, async () => {
    const path = { main: "/api/analysis/main", hizumi: "/api/analysis/hizumi", itaatsu: "/api/analysis/itaatsu" }[kind];
    last = await api(path, { method: "POST", body: ctxParams(ctx, { anomaly: anomaly() === "1" }) });
    marks = null;
    render();
    document.getElementById("btnPrint").disabled = false;
    document.getElementById("btnExcel").disabled = false;
    document.getElementById("loadedNote").textContent = last.kind === "itaatsu"
      ? "校正値Save に使う寸法データ(DATA)は空になりました(VBA の板厚データ強制読込と同じ)。"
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
      el("span", { class: "small muted" }, h.remove_anomaly ? `異常値除去: 置き換え ${h.anomaly_count} 点(赤枠)` : "異常値除去: 未処理")),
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

function viewerPanel() {
  const src = `/viewer/embed?${new URLSearchParams(ctxParams(ctx, { t: window.APP.token, label: ctx.label || "" }))}`;
  return el("div", { class: "panel viewerpane" },
    el("div", { class: "row", style: "align-items:center;margin-bottom:6px" }, el("h2", { style: "margin:0" }, "板歪可視化(3D・ヒートマップ・分析)"),
      el("span", { class: "small muted" }, "選んだ板の JYOUBAN.csv")),
    el("iframe", { class: "viewerframe", src, title: "板歪可視化" }));
}

function render() {
  const box = document.getElementById("result");
  const parts = [];
  if (last?.hizumi || last?.itaatsu) parts.push(tilesPanel(last.hizumi, last.itaatsu));
  if (last?.hizumi) parts.push(el("div", { class: "hzrow" }, hizumiPanel(last.hizumi), viewerPanel()));
  if (last?.itaatsu) parts.push(itaatsuPanel(last.itaatsu));
  box.replaceChildren(el("div", { class: "col" }, ...parts));
}

document.getElementById("btnMain").addEventListener("click", (e) => run("main", e.currentTarget));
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

// ---- 画像検査(P00n 直下の F_/B_ 画像を A〜C × 1〜10 に並べる) ----
let imgs = null;
let imgSide = localStorage.getItem("aim.imgSide") || "F";
let dlgList = [], dlgIndex = 0;

function imgUrl(name, v) {
  return reportUrl("/api/plate/image", { ...ctxParams(ctx), name, v });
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
  const [w, h] = side.size || [1074, 2098];
  const byKey = new Map(side.cells.map((c) => [`${c.row}${c.col}`, c]));
  dlgList = [];
  const grid = [el("div", {})];
  side.cols.forEach((c) => grid.push(el("div", { class: "ih" }, String(c))));
  side.rows.forEach((r) => {
    grid.push(el("div", { class: "ih rh" }, r));
    side.cols.forEach((c) => {
      const cell = byKey.get(`${r}${c}`);
      if (!cell) { grid.push(el("div", { class: "cell empty", style: `aspect-ratio:${w}/${h}`, title: `${r}-${c}(画像なし)` })); return; }
      const i = dlgList.push(cell) - 1;
      grid.push(el("div", { class: "cell", style: `aspect-ratio:${w}/${h}`, title: cell.name },
        el("img", { src: imgUrl(cell.name, cell.v), alt: cell.name, loading: "lazy", decoding: "async",
          onclick: () => openDlg(i) })));
    });
  });
  // 3行が画面の高さに収まる幅にする(縦横比は画像のまま)
  const k = (10 * w / h / 3).toFixed(4);
  document.getElementById("imgGrid").replaceChildren(el("div", {
    class: "ig", style: `width:min(100%, calc((100vh - 330px) * ${k} + 60px))`,
  }, ...grid));
}

function openDlg(i) {
  dlgIndex = (i + dlgList.length) % dlgList.length;
  const c = dlgList[dlgIndex];
  document.getElementById("imgDlgName").textContent = `${c.name}(${c.row}-${c.col})`;
  document.getElementById("imgDlgImg").src = imgUrl(c.name, c.v);
  const d = document.getElementById("imgDlg");
  if (!d.open) d.showModal();
}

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
    document.getElementById("imgInfo").textContent = e.message;
    document.getElementById("imgGrid").replaceChildren();
  }
}

document.getElementById("imgReload").addEventListener("click", loadImgs);
document.getElementById("imgPrev").addEventListener("click", () => openDlg(dlgIndex - 1));
document.getElementById("imgNext").addEventListener("click", () => openDlg(dlgIndex + 1));
document.getElementById("imgClose").addEventListener("click", () => document.getElementById("imgDlg").close());
document.getElementById("imgDlg").addEventListener("click", (e) => { if (e.target.id === "imgDlg") e.currentTarget.close(); });
loadImgs();
