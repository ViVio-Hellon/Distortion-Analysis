// 定盤ゼロ点(VBA CommandButton32: DebugHizumiHosei*.csv の統計と閾値以下のセル)
import { api, busy, el, toastError } from "../app.js";

function scale(values) {
  const s = [...values].sort((a, b) => a - b);
  const n = s.length, lo = s[0], hi = s[n - 1];
  const rank = 0.5 * (n - 1), k = Math.floor(rank);
  const mid = s[k] + (s[Math.min(k + 1, n - 1)] - s[k]) * (rank - k);
  const c1 = [90, 138, 198], c2 = [252, 253, 255], c3 = [248, 105, 107];
  const mix = (a, b, t) => a.map((x, i) => Math.round(x + (b[i] - x) * t));
  return (v) => `rgb(${(v <= mid ? mix(c1, c2, mid === lo ? 0 : (v - lo) / (mid - lo)) : mix(c2, c3, hi === mid ? 1 : (v - mid) / (hi - mid))).join(",")})`;
}

async function init() {
  const r = await api("/api/zeropoint");
  document.getElementById("file").replaceChildren(...r.files.map((f) => el("option", { value: f }, f)));
  document.getElementById("threshold").value = r.threshold;
}

async function run() {
  const r = await api("/api/zeropoint", { params: { file: document.getElementById("file").value, threshold: document.getElementById("threshold").value } });
  const z = r.result;
  const area = z.grid.slice(1).flatMap((row) => row.slice(1));
  const color = scale(area);
  const rows = z.grid.map((row, i) => el("tr", {}, ...row.map((v, j) => {
    if (i === 0 || j === 0) return el("th", {}, i === 0 && j === 0 ? "" : String(v));
    return el("td", { class: z.marked[i][j] ? "mark" : "", style: `background:${color(v)}`, title: `${z.grid[i][0]} / ${z.grid[0][j]}` }, String(v));
  })));
  const st = z.stats;
  document.getElementById("out").replaceChildren(
    el("div", { class: "col", style: "flex:0 0 280px" },
      el("div", { class: "panel" }, el("h2", {}, z.file_name),
        el("dl", { class: "kv" }, el("dt", {}, "Ave."), el("dd", {}, st.average), el("dt", {}, "MAX"), el("dd", {}, st.maximum),
          el("dt", {}, "MIN"), el("dd", {}, st.minimum), el("dt", {}, "MAX-MIN"), el("dd", {}, st.difference),
          el("dt", {}, "MEDIAN"), el("dd", {}, st.median), el("dt", {}, "MODE"), el("dd", {}, st.mode))),
      el("div", { class: "panel" }, el("h2", {}, `閾値 ${z.threshold} 以下: ${z.hits.length} 件`),
        el("div", { class: "scroll", style: "max-height:50vh" }, el("table", { class: "t" },
          el("tr", {}, el("th", {}, "行"), el("th", {}, "列"), el("th", {}, "数値")),
          ...z.hits.map((h) => el("tr", {}, el("td", { class: "n" }, h.row), el("td", { class: "n" }, h.col), el("td", { class: "n" }, h.value))))))),
    el("div", { class: "panel grow" }, el("div", { class: "scroll", style: "max-height:80vh" }, el("table", { class: "hz" }, ...rows))));
}

document.getElementById("btnRun").addEventListener("click", (e) => busy(e.currentTarget, run));
init().catch(toastError);
