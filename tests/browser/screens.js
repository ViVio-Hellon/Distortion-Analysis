// 画面を本物のブラウザで開いて操作する(tests/test_screens.py から呼ぶ)。
//   node screens.js <job.json>   job = {base, lot, testLot, pages}
// 返す(標準出力に JSON):
//   pages[path] … {errors: [画面のエラー・500番台の応答], jsfail: 部品が読めない帯が出たか, ver: 版の表示}
//   flows[name] … {ok, …}(操作の流れごとの結果。失敗したら error に理由)
const fs = require("fs");
const { chromium } = require("playwright");

const qs = (o) => Object.entries(o).map(([k, v]) => `${k}=${encodeURIComponent(v)}`).join("&");

(async () => {
  const job = JSON.parse(fs.readFileSync(process.argv[2], "utf-8"));
  const browser = await chromium.launch();
  const context = await browser.newContext({ viewport: { width: 1400, height: 900 } });
  const out = { pages: {}, flows: {} };

  const open = async (path) => {
    const page = await context.newPage();
    const errors = [];
    page.on("pageerror", (e) => errors.push("画面のエラー: " + String(e)));
    page.on("console", (m) => { if (m.type() === "error") errors.push("console: " + m.text()); });
    page.on("response", (r) => { if (r.status() >= 500) errors.push(`${r.status()} ${r.url()}`); });
    const appJs = new Set();                              // app.js を何通りの名前で読んだか(2つなら2回動く)
    page.on("request", (r) => { const u = new URL(r.url()); if (u.pathname === "/static/js/app.js") appJs.add(u.search); });
    await page.goto(job.base + path, { waitUntil: "load" });
    return { page, errors, appJs };
  };
  const lastToast = async (page, contains) => {
    const t = page.locator("#toasts .toast", { hasText: contains }).last();
    await t.waitFor({ timeout: 8000 });
    return (await t.textContent()).replace("閉じる", "");
  };
  const flow = async (name, fn) => {
    try { out.flows[name] = { ok: true, ...(await fn()) }; } catch (e) { out.flows[name] = { ok: false, error: String(e).slice(0, 600) }; }
  };

  // 1. どの画面もエラーなく開く
  for (const path of job.pages) {
    const beats = [];
    const { page, errors, appJs } = await open(path);
    page.on("request", (r) => { if (r.url().endsWith("/api/alive") && r.method() === "POST") beats.push(Date.now()); });
    await page.waitForTimeout(3000);                       // 「部品が読めません」の帯は 2.5 秒後に出る
    out.pages[path] = {
      errors, appJs: appJs.size, beats: beats.length,
      jsfail: await page.locator("#jsfail").isVisible().catch(() => false),
      ver: (await page.locator(".brand .ver").textContent().catch(() => "")) || "",
    };
    await page.close();
  }

  // 2. 歪・板厚: 対象板データ抽出 → 歪の表 → 板厚タブ(色のグラデーション・板厚合わせは無い)
  await flow("歪・板厚", async () => {
    const { page, errors } = await open("/analysis?" + qs(job.lot));
    await page.click("#btnMain");
    await page.locator("#tabHizumi table.hz").waitFor({ timeout: 15000 });
    const hzRows = await page.locator("#tabHizumi table.hz tr").count();
    await page.click("#tabBtnItaatsu");
    await page.locator("#tabItaatsu table.t td.n").first().waitFor({ timeout: 8000 });
    const colors = await page.locator("#tabItaatsu table.t td.n").evaluateAll((tds) => [...new Set(tds.map((t) => getComputedStyle(t).backgroundColor))]);
    const text = await page.locator("#tabItaatsu").textContent();
    const printEnabled = await page.locator("#btnPrint").isEnabled();
    await page.close();
    return { errors, hzRows, colors: colors.length, micrometer: text.includes("板厚合わせ"), printEnabled };
  });

  // 3. 校正記録: 校正値Load(日付の行にセット)→ 判定Only → 校正値Save(保存)
  await flow("校正記録", async () => {
    const { page, errors } = await open("/calibration?" + qs(job.testLot));
    await page.locator("#records table").first().waitFor({ timeout: 10000 });
    await page.click("#btnLoad");
    const load = await lastToast(page, "日の行に数値をセット");
    const c9 = await page.locator('#records input[data-ref="C9"]').first().evaluate((e) => e.value ?? e.textContent).catch(() => "");
    // 今日の行(1日)はもう①の組の範囲: 組を足さずに「この組の値を直して」と知らせる
    await page.click(".bchip.add");
    const rebase = await lastToast(page, "日の行は");
    const chips = await page.locator(".bchip:not(.add)").count();
    await page.click("#btnJudge");
    const judge = await lastToast(page, "判定しました");
    await page.click("#btnSave");
    const save = await lastToast(page, "保存");
    await page.close();
    return { errors, load, judge, save, c9, rebase, chips };
  });

  // 4. 帳票: 帳票出力 → 表が出る → 印刷・Excel のボタンが押せる
  await flow("帳票", async () => {
    const { page, errors } = await open("/report?" + qs(job.lot));
    await page.waitForTimeout(800);
    await page.click("#btnBuild");
    const ok = page.locator("#askOk");   // 作り直しの確認が出たら進む
    if (await ok.isVisible({ timeout: 1500 }).catch(() => false)) await ok.click();
    await page.locator("#sheet table tr").nth(3).waitFor({ timeout: 15000 });
    await page.locator("#btnPrint:not([disabled])").waitFor({ timeout: 8000 });
    const rows = await page.locator("#sheet table tr").count();
    const font = await page.locator("#sheet table").first().evaluate((t) => getComputedStyle(t).fontFamily);
    await page.close();
    return { errors, rows, font };
  });

  // 5. フォルダだけ新しい版に入れ替わったら、画面の上に「起動し直してください」が出る(同じ版なら出ない)
  await flow("古い版の知らせ", async () => {
    const same = await open("/lots");
    await same.page.waitForTimeout(1200);
    const quiet = !(await same.page.locator("#offline").isVisible());
    await same.page.close();
    const page = await context.newPage();
    await page.route("**/api/alive", async (route) => {
      const r = await route.fetch();
      const j = await r.json();
      await route.fulfill({ response: r, json: { ...j, file_version: "9.9.9" } });
    });
    await page.goto(job.base + "/lots", { waitUntil: "load" });
    await page.locator("#offline").waitFor({ state: "visible", timeout: 8000 });
    const text = await page.locator("#offlineText").textContent();
    await page.close();
    return { errors: [], quiet, text };
  });

  await browser.close();
  process.stdout.write(JSON.stringify(out));
})().catch((e) => { console.error(e); process.exit(1); });
