// 設定メニュー：「ZIPツール」の2つの処理で共用するパスワード(3パターン)
// version: 1.1.1
// 保存先は chrome.storage.local(このブラウザーの中だけ。ほかの PC には同期しない)
(() => {
  const $ = (id) => document.getElementById(id);
  const ids = ["zipPw1", "zipPw2", "zipPw3"];
  const today = () => { const d = new Date(); return String(d.getFullYear()) + String(d.getMonth() + 1).padStart(2, "0") + String(d.getDate()).padStart(2, "0"); };
  const DATE_RE = /(?:yyyy|yy|mm|dd)(?:[-_./]?(?:yyyy|yy|mm|dd))+|yyyy/gi; // zip-extract.js と同じ
  const hasDate = (p) => { DATE_RE.lastIndex = 0; return DATE_RE.test(String(p || "")); };
  const expand = (p) => { const d = new Date(), y = String(d.getFullYear()), val = { yyyy: y, yy: y.slice(-2), mm: String(d.getMonth() + 1).padStart(2, "0"), dd: String(d.getDate()).padStart(2, "0") };
    return String(p || "").replace(DATE_RE, (s) => s.replace(/yyyy|yy|mm|dd/gi, (t) => val[t.toLowerCase()])); };
  function preview() {
    const shown = $("zipPwShow").checked;
    ids.forEach((id) => { $(id).type = shown ? "text" : "password"; });
    const lines = ids.map((id, i) => { const v = $(id).value; if (!v) return null; return (i + 1) + "：" + (hasDate(v) ? (shown ? expand(v) : "（日付の部分を今日の日付に読み替え）") : (shown ? v : "（登録済み）")); }).filter(Boolean);
    $("zipPwPreview").textContent = lines.length ? "今日試す順：" + lines.join(" → ") : "パスワードは未登録です（パスワード付きの ZIP は、解凍時に1回だけ入力を求めます）。";
  }
  $("zipToday").textContent = today();
  // 「選んで添付」で1回に添付する上限(既定 20)
  chrome.storage.local.get({ cpwZipAttachMax: 20 }, (v) => { $("zipAttachMax").value = v.cpwZipAttachMax || 20; });
  $("zipAttachMax").addEventListener("change", async () => {
    const n = Math.min(100, Math.max(1, Math.floor(Number($("zipAttachMax").value) || 20)));
    $("zipAttachMax").value = n;
    await chrome.storage.local.set({ cpwZipAttachMax: n });
  });
  chrome.storage.local.get({ cpwZipPasswords: [] }, (v) => {
    const a = v.cpwZipPasswords || [];
    ids.forEach((id, i) => { $(id).value = a[i] || ""; });
    preview();
  });
  ids.forEach((id) => $(id).addEventListener("input", () => { $("zipPwStatus").textContent = ""; preview(); }));
  $("zipPwShow").addEventListener("change", preview);
  $("zipPwSave").addEventListener("click", async () => {
    await chrome.storage.local.set({ cpwZipPasswords: ids.map((id) => $(id).value) });
    $("zipPwStatus").textContent = "保存しました";
  });
  $("zipPwClear").addEventListener("click", async () => {
    ids.forEach((id) => { $(id).value = ""; });
    await chrome.storage.local.set({ cpwZipPasswords: [] });
    $("zipPwStatus").textContent = "消しました"; preview();
  });
})();
