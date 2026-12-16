// 設定画面の上の切り替え（幅とキー操作／モデル自動選択／機能のオン・オフ／ヘルプ）。最後に開いた画面を覚える
(() => {
  const pages = ["toolkit", "model", "features", "help"];
  function show(p) {
    if (!pages.includes(p)) p = "toolkit";
    for (const k of pages) document.getElementById("page-" + k).hidden = k !== p;
    document.querySelectorAll("#pagetabs button").forEach((b) => b.classList.toggle("on", b.dataset.page === p));
    try { localStorage.setItem("cpwPopupPage", p); } catch (_) {}
  }
  document.querySelectorAll("#pagetabs button").forEach((b) => b.addEventListener("click", () => show(b.dataset.page)));
  let last = "toolkit";
  try { last = localStorage.getItem("cpwPopupPage") || "toolkit"; } catch (_) {}
  show(last);
  // 機能の検索から、設定メニューの中の画面を開くときに使う
  globalThis.cpwPopupShowPage = show;
})();
