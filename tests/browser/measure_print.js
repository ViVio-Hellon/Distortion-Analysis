// 印刷ページを本物のブラウザで描いて測る(tests/test_print_layout.py から呼ぶ)。
//   node measure_print.js <jobs.json>   jobs = [{name, file, texts: [...]}]
// 返す(標準出力に JSON): 紙面ごとに
//   overflow  … 表が紙面(切り取る枠)から右へはみ出した px(罫線が欠ける)
//   clipped   … 字が入りきらず切れているセル
//   underline … 下線つきセルの「字の下端からセルの下端まで」の最小 px(小さいと罫線と重なる)
//   colorExact… 色つきセルが、印刷でも色を出す指定(print-color-adjust: exact)になっているか
//   widths    … 指定した字のセルの幅 / fonts … その字の大きさ
//   pages     … PDF にしたときのページ数
const fs = require("fs");
const { chromium } = require("playwright");

(async () => {
  const jobs = JSON.parse(fs.readFileSync(process.argv[2], "utf-8"));
  const browser = await chromium.launch();
  const out = {};
  for (const job of jobs) {
    const page = await browser.newPage({ viewport: { width: 1300, height: 900 } });
    const errors = [];
    page.on("pageerror", (e) => errors.push(String(e)));
    await page.goto("file://" + job.file);
    await page.emulateMedia({ media: "print" });
    await page.waitForTimeout(150);                       // 字を縮める処理(fit)が終わるのを待つ
    const m = await page.evaluate((texts) => {
      const res = { overflow: 0, clipped: [], underline: null, colored: 0, colorExact: true, widths: {}, fonts: {}, tables: 0 };
      const clipBox = (el) => {
        for (let p = el.parentElement; p; p = p.parentElement) {
          const o = getComputedStyle(p).overflowX;
          if (o === "hidden" || o === "clip") return p.getBoundingClientRect();
        }
        return document.documentElement.getBoundingClientRect();
      };
      for (const t of document.querySelectorAll("table")) {
        res.tables += 1;
        const r = t.getBoundingClientRect();
        res.overflow = Math.max(res.overflow, r.right - clipBox(t).right);
      }
      for (const td of document.querySelectorAll("td")) {
        const text = td.textContent.trim();
        if (!text) continue;
        const cs = getComputedStyle(td);
        if (td.scrollWidth > td.clientWidth + 1) res.clipped.push(text.slice(0, 20));
        const bg = cs.backgroundColor;
        if (bg && bg !== "rgba(0, 0, 0, 0)" && bg !== "rgb(255, 255, 255)") {
          res.colored += 1;
          if (cs.printColorAdjust !== "exact" && cs.webkitPrintColorAdjust !== "exact") res.colorExact = false;
        }
        if (cs.textDecorationLine.includes("underline")) {
          const range = document.createRange();
          range.selectNodeContents(td);
          const gap = td.getBoundingClientRect().bottom - range.getBoundingClientRect().bottom;
          res.underline = res.underline === null ? gap : Math.min(res.underline, gap);
        }
        if (texts.includes(text)) {
          res.widths[text] = td.getBoundingClientRect().width;
          res.fonts[text] = parseFloat(cs.fontSize);
        }
      }
      return res;
    }, job.texts || []);
    const pdf = await page.pdf({ preferCSSPageSize: true, printBackground: true });
    m.pages = (pdf.toString("latin1").match(/\/Type\s*\/Page(?![s])/g) || []).length;
    m.errors = errors;
    out[job.name] = m;
    await page.close();
  }
  await browser.close();
  process.stdout.write(JSON.stringify(out));
})().catch((e) => { console.error(e); process.exit(1); });
