/* 画面の覚え(選んだロット・表示の切り替え・色の明暗など、localStorage の "aim." の値)を、この PC の保存先(DB)にも残す。
   ブラウザ版はポートが毎回変わり、ブラウザの localStorage はポートごとに別なので、開くたびに消えてしまう。
   開いたときに保存先の値を localStorage へ戻し、書いたときは保存先へも書く(app.js は変えない)。 */
(function () {
  var A = window.APP || {};
  var P = "aim.";
  try {
    var x = new XMLHttpRequest();
    x.open("GET", "/api/ui-state", false);           // app.js より先に戻す(同期)
    x.setRequestHeader("X-Tool-Token", A.token || "");
    x.send(null);
    if (x.status === 200) {
      var s = JSON.parse(x.responseText).values || {};
      for (var k in s) { if (k.indexOf(P) === 0 && s[k] !== null) localStorage.setItem(k, s[k]); }
    }
  } catch (e) { /* 戻せなくても動く */ }
  var wait = {};
  function send(k, v) {
    k = String(k);
    if (k.indexOf(P) !== 0) return;
    clearTimeout(wait[k]);                            // 続けて書く値(つまみを動かす間など)はまとめる
    wait[k] = setTimeout(function () {
      try {
        fetch("/api/ui-state", { method: "POST", keepalive: true, cache: "no-store",
          headers: { "X-Tool-Token": A.token || "", "Content-Type": "application/json" },
          body: JSON.stringify({ key: k, value: v }) });
      } catch (e) { /* 書けなくても動く */ }
    }, 300);
  }
  var S = Storage.prototype, set = S.setItem, rm = S.removeItem;
  S.setItem = function (k, v) { set.call(this, k, v); if (this === window.localStorage) send(k, String(v)); };
  S.removeItem = function (k) { rm.call(this, k); if (this === window.localStorage) send(k, null); };
})();
