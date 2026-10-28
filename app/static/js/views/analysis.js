// 歪・板厚(VBA: 対象板データ抽出 / 寸法歪データ強制読込 / 板厚データ強制読込 / 歪算出位置表示 / 板厚合わせ)
import { api, busy, ctxParams, el, getCtx, reportUrl, toast } from "../app.js";

const ctx = getCtx();
let last = null;          // 直近の結果
let marks = null;         // 歪算出位置表示(LT…RD)

const ready = ctx.folder && ctx.plate;
document.getElementById("target").textContent = ready
  ? `${ctx.test === "1" ? "テスト材 " : ""}${ctx.label || ctx.folder}  ${ctx.plate}` : "ロット・板が選ばれていません(「ロット・板」で選択)";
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
  const st = h.stats;
  return el("div", { class: "row" },
    el("div", { class: "col", style: "flex:0 0 260px" },
      el("div", { class: "panel" }, el("h2", {}, "【歪情報】"),
        el("dl", { class: "kv" },
          el("dt", {}, "平均値"), el("dd", {}, `${st.average} μm`), el("dt", {}, "最大値"), el("dd", {}, `${st.maximum} μm`),
          el("dt", {}, "最小値"), el("dd", {}, `${st.minimum} μm`), el("dt", {}, "差"), el("dd", {}, `${st.difference} μm`),
          el("dt", {}, "幅反り"), el("dd", {}, `${st.haba} μm`), el("dt", {}, "丈反り"), el("dd", {}, `${st.take} μm`)),
        el("h3", {}, "歪算出"),
        el("dl", { class: "kv" }, ...h.oblique.flatMap((o) => [el("dt", {}, o.name), el("dd", {}, `${o.value} μm`)])),
        el("p", { class: "small muted" }, h.remove_anomaly ? `異常値除去: 置き換え ${h.anomaly_count} 点(赤枠)` : "異常値除去: 未処理")),
      el("div", { class: "panel" }, el("h2", {}, "歪算出位置表示"), posBtns,
        el("p", { class: "small muted" }, "各ポイントの歪(最大−最小)の対象座標に緑枠を付けます。"))),
    el("div", { class: "panel grow" },
      el("div", { class: "row", style: "align-items:center;margin-bottom:6px" },
        el("h2", { style: "margin:0" }, "定盤歪(μm)"),
        el("span", { class: "small muted" }, "左上 X=−759 / Y=+1521.2、3色スケール(最小=青・中央値=白・最大=赤)")),
      el("div", { class: "scroll" }, el("table", { class: "hz" }, head, ...rows))));
}

function itaatsuPanel(it) {
  const head = el("tr", {}, el("th", {}, ""), ...it.xs.map((x) => el("th", {}, x)));
  const rows = it.grid.map((row, r) => el("tr", {}, el("th", {}, it.ys[r]), ...row.map((v) => el("td", { class: "n" }, v))));
  const micro = el("div", { id: "match" });
  const p = el("div", { class: "panel" },
    el("h2", {}, "【板厚情報】"),
    el("div", { class: "row" },
      el("dl", { class: "kv" },
        el("dt", {}, "平均値"), el("dd", {}, it.average),
        el("dt", {}, "最大値"), el("dd", {}, `${it.maximum}  (${it.max_diff})`),
        el("dt", {}, "最小値"), el("dd", {}, `${it.minimum}  (${it.min_diff})`)),
      el("table", { class: "t" }, head, ...rows)),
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
  return el("div", { class: "panel" },
    el("div", { class: "row", style: "align-items:center" }, el("h2", { style: "margin:0" }, "板歪可視化(3D・ヒートマップ・分析)"),
      el("span", { class: "small muted" }, "選んだ板の JYOUBAN.csv を表示します。")),
    el("iframe", { class: "viewerframe", src, title: "板歪可視化" }));
}

function render() {
  const box = document.getElementById("result");
  const parts = [];
  if (last?.hizumi) parts.push(hizumiPanel(last.hizumi));
  if (last?.itaatsu) parts.push(itaatsuPanel(last.itaatsu));
  if (last?.hizumi) parts.push(viewerPanel());
  box.replaceChildren(el("div", { class: "col" }, ...parts));
}

document.getElementById("btnMain").addEventListener("click", (e) => run("main", e.currentTarget));
document.getElementById("btnHizumi").addEventListener("click", (e) => run("hizumi", e.currentTarget));
document.getElementById("btnItaatsu").addEventListener("click", (e) => run("itaatsu", e.currentTarget));
document.getElementById("btnPrint").addEventListener("click", () => {
  if (!last) return;
  window.open(reportUrl("/report/hizumi", ctxParams(ctx, { kind: last.kind, anomaly: anomaly(), marks: marks || "" })), "_blank");
});
document.getElementById("btnExcel").addEventListener("click", (e) => busy(e.currentTarget, async () => {
  const r = await api("/api/excel/hizumi", { method: "POST", body: ctxParams(ctx, { kind: last.kind, anomaly: anomaly() === "1" }) });
  toast(r.message, "ok");
}));
