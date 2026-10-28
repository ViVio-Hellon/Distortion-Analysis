// 板歪可視化アプリを、このツールの「歪・板厚」画面に組み込むための差し込み。
// - 選んだ板の JYOUBAN.csv をサーバーから受け取って表示する(ファイル選択はしない)
// - ダウンロード方式の出力(CSV/JSON/PNG/HTML)は使わない
// - 仮の閾値で作られた品質点数・S〜E評価は出さない(業務の判定ではないため)
(function () {
  "use strict";
  var q = new URLSearchParams(location.search);

  // ドラッグ&ドロップでファイルを読ませない(元アプリは document 全体で受けている)
  ["dragenter", "dragover", "dragleave", "drop"].forEach(function (t) {
    window.addEventListener(t, function (e) { e.stopPropagation(); e.preventDefault(); }, true);
  });

  // ダウンロード関数を無効化(元アプリの書き出しボタンは CSS で隠している)
  var refuse = function () { if (window.showAlert) showAlert("この画面ではファイルを保存できません。", "warning"); };
  window.downloadFile = refuse;
  window.downloadCanvasAsImage = refuse;

  function hideQuality() {
    ["flatness-score", "quality-score"].forEach(function (id) {
      var v = document.getElementById(id);
      if (v && v.parentElement) v.parentElement.style.display = "none";
    });
    var opt = document.querySelector('#analysis-type option[value="quality"]');
    if (opt) opt.remove();
  }

  function setStatus(text) {
    var s = document.querySelector("#file-status span");
    if (s) s.textContent = text;
  }

  window.addEventListener("load", function () {
    var w = document.getElementById("welcome-overlay");
    if (w) w.style.display = "none";
    hideQuality();
    var app = window.app;
    if (!app) { document.body.insertAdjacentHTML("afterbegin", "<p style='padding:12px;color:#c00'>可視化の部品を読み込めませんでした。</p>"); return; }
    var params = new URLSearchParams({ folder: q.get("folder") || "", lot: q.get("lot") || "", plate: q.get("plate") || "", test: q.get("test") || "0" });
    var label = (q.get("label") || "") + " " + (q.get("plate") || "");
    document.getElementById("loading-spinner").style.display = "block";
    fetch("/api/jyouban/raw?" + params.toString(), { headers: { "X-Tool-Token": q.get("t") || "" }, cache: "no-store" })
      .then(function (r) {
        if (!r.ok) return r.json().then(function (j) { throw new Error((j.error && j.error.message) || "読み込めませんでした"); });
        return r.text();
      })
      .then(function (text) {
        app.dataManager.data.fileName = "JYOUBAN.csv";
        if (!app.dataManager.parseFileContent(text)) throw new Error("HIZUMIデータが見つかりません。");
        app.afterDataProcessed();
        hideQuality();
        setStatus(label.trim() + " / JYOUBAN.csv");
      })
      .catch(function (e) { if (window.showAlert) showAlert(e.message, "danger"); setStatus("読み込めませんでした"); })
      .finally(function () { document.getElementById("loading-spinner").style.display = "none"; });
  });
})();
