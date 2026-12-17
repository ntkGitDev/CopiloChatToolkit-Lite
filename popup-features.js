// 設定メニュー：機能の検索窓と、機能のオン・オフ（定義は feature-flags.js）
(() => {
  const F = globalThis.cpwFeatures;
  const $ = (id) => document.getElementById(id);
  const input = $("featSearch"), results = $("featResults"), status = $("featStatus"), toggles = $("featToggles"), resetBtn = $("featReset");
  if (!F || !input || !results || !toggles) return;
  const el = (tag, attrs, ...kids) => {
    const e = document.createElement(tag);
    for (const [k, v] of Object.entries(attrs || {})) {
      if (k.startsWith("on")) e.addEventListener(k.slice(2), v);
      else if (k === "text") e.textContent = v;
      else if (v != null && v !== false) e.setAttribute(k, v === true ? "" : v);
    }
    kids.flat().forEach((x) => x != null && e.append(x));
    return e;
  };
  const say = (text, kind) => { status.textContent = text || ""; status.dataset.kind = kind || ""; };
  // チェーンは順番待ちの仕組みで送るので、順番待ちがオフなら使えない
  const usable = (id) => id === "chain" ? F.on("chain") && F.on("queue") : F.on(id);
  const offReason = (id) => id === "chain" && F.on("chain") && !F.on("queue") ? "順番待ちがオフのため使えません" : "オフになっています";

  // ---- 機能のオン・オフ ----
  function renderToggles() {
    toggles.textContent = "";
    const group = (title, kind) => {
      toggles.append(el("h3", { class: "tool-heading", text: title }));
      for (const f of F.LIST.filter((x) => x.kind === kind)) {
        const cb = el("input", { type: "checkbox", id: "feat-" + f.id });
        cb.checked = F.on(f.id);
        cb.addEventListener("change", async () => { await F.set(f.id, cb.checked); say((cb.checked ? "オンにしました：" : "オフにしました：") + f.label.replace(/^\S+\s/, ""), "ok"); });
        const dep = f.id === "chain" && !F.on("queue") ? el("small", { class: "ft-dep", text: "順番待ちがオフの間は使えません。" }) : null;
        const child = f.parent && kind === "feature";
        toggles.append(el("label", { class: "ft-row" + (child ? " child" : ""), for: "feat-" + f.id }, cb,
          el("span", {}, el("b", { text: f.label }), el("small", { text: f.desc }), dep)));
      }
    };
    group("カプセル（入力欄の上）", "capsule");
    group("会話の右の列", "rail");
    group("機能", "feature");
  }

  // ---- 機能の検索 ----
  let shown = [];
  function renderResults() {
    const q = input.value.trim();
    results.textContent = "";
    shown = q ? F.search(q) : [];
    if (!q) return;
    if (!shown.length) { results.append(el("li", {}, el("span", { class: "fr-main", text: "「" + q + "」に当てはまる機能は見つかりませんでした。" }))); return; }
    shown.slice(0, 12).forEach((e, i) => {
      const off = e.feature && e.kind !== "rail" ? !usable(e.feature) : false;
      const name = el("span", { class: "fr-name", text: e.label });
      const main = el("span", { class: "fr-main" }, name, off ? el("span", { class: "fr-off", text: "（" + offReason(e.feature) + "）" }) : null, e.desc ? el("span", { class: "fr-desc", text: e.desc }) : null);
      const row = el("li", {}, main);
      if (e.toggle && e.kind === "rail") {
        // 会話の右の列の部品は、開く画面がないので、その場でオン・オフを切り替える
        const nowOn = F.on(e.id);
        row.append(el("button", { type: "button", text: nowOn ? "オフにする" : "オンにする", onclick: async () => { await F.set(e.id, !nowOn); say(e.label + " を" + (nowOn ? "オフ" : "オン") + "にしました。", "ok"); } }));
      } else if (off) {
        row.append(el("button", { type: "button", text: "オンにする", title: "［機能］でオンにします", onclick: async () => { await F.set(e.feature, true); if (e.feature === "chain" && !F.on("queue")) await F.set("queue", true); say(e.label + " をオンにしました。もう一度［開く］を押すと呼び出せます。", "ok"); } }));
      } else {
        row.append(el("button", { type: "button", class: i === 0 ? "primary-action" : "", text: e.where === "popup" ? "表示する" : "開く", onclick: () => openEntry(e) }));
      }
      results.append(row);
    });
  }
  async function openEntry(e) {
    if (!e) return;
    if (e.where === "popup") {
      if (typeof globalThis.cpwPopupShowPage === "function") globalThis.cpwPopupShowPage(e.page);
      input.value = ""; renderResults(); say("");
      const target = e.anchor && $(e.anchor);
      if (target) { target.scrollIntoView({ block: "center" }); try { if (target.focus) target.focus({ preventScroll: true }); } catch (_) {} }
      return;
    }
    if (e.feature && !usable(e.feature)) { say(e.label + " は" + offReason(e.feature) + "。", "error"); return; }
    let tab = null;
    try { [tab] = await chrome.tabs.query({ active: true, currentWindow: true }); } catch (_) {}
    if (!tab || tab.id == null) { say("開いているタブが見つかりません。", "error"); return; }
    let res = null;
    try { res = await chrome.tabs.sendMessage(tab.id, { type: "cpw-open-feature", id: e.open, mode: e.mode || "" }); } catch (_) { res = null; }
    if (res && res.ok) { window.close(); return; }
    const r = res && res.result;
    say(r === "off" ? e.label + " はオフになっています。"
      : r === "busy" ? "ZIPツールが処理中です。終わってからもう一度試してください。"
      : r === "unsupported" ? "SharePoint・OneDrive の Copilot にはモデルの選択がないため、" + e.label + " は使えません。Copilot Chat で開いてください。"
      : "このタブでは開けませんでした。Copilot の入力欄が表示されているタブで試してください（拡張機能を更新した直後は、タブの再読み込みが必要です）。", "error");
  }
  input.addEventListener("input", () => { say(""); renderResults(); });
  input.addEventListener("keydown", (ev) => {
    if (ev.isComposing || ev.keyCode === 229) return;
    if (ev.key === "Enter") { ev.preventDefault(); const first = shown.find((e) => !(e.feature && !usable(e.feature)) && e.kind !== "rail"); if (first) void openEntry(first); }
    else if (ev.key === "Escape" && input.value) { ev.preventDefault(); input.value = ""; renderResults(); say(""); }
  });
  resetBtn.addEventListener("click", async () => { await F.reset(); say("初期値に戻しました。", "ok"); });
  F.subscribe(() => { renderToggles(); renderResults(); });
  F.ready.then(() => { renderToggles(); renderResults(); });
  renderToggles();
  setTimeout(() => { try { input.focus(); } catch (_) {} }, 0);
})();
