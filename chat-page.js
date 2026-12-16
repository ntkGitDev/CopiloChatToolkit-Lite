// Web 版 Copilot Chat／Workspace／Cowork：会話の表示幅（ドラッグ対応）と Enter キーの動き
// content.js（Office 用）とは切り離して動かす。
(() => {
  if (window.__cpwChatPageLoaded) return;
  window.__cpwChatPageLoaded = true;
  const spoFrame = (() => { try { return typeof cpwSharePointChatFromUrl === "function" && cpwSharePointChatFromUrl(location.href); } catch (_) { return false; } })();
  const teamsCopilotFrame = (() => { try { return typeof cpwTeamsCopilotFrame === "function" && cpwTeamsCopilotFrame(); } catch (_) { return false; } })();
  if (window !== window.top && !spoFrame && !teamsCopilotFrame) return;
  const isChat = () => {
    try {
      if (typeof cpwConversationFromUrl === "function") return cpwConversationFromUrl(location.href);
      return typeof cpwChatFromUrl === "function" && cpwChatFromUrl(location.href);
    } catch (_) { return false; }
  };
  const pageKind = () => { try { return typeof cpwPageKindFromUrl === "function" ? cpwPageKindFromUrl(location.href) : "chat"; } catch (_) { return "chat"; } };
  const primaryComposer = () => {
    try { if (typeof cpwFindPrimaryComposer === "function") return cpwFindPrimaryComposer(); } catch (_) {}
    let best = null, y = -1;
    for (const el of document.querySelectorAll("textarea,[contenteditable='true']")) {
      if (el.closest("[id^='cpw-'],[class*='cpw-'],[role='dialog'],nav,aside")) continue;
      const r = el.getBoundingClientRect();
      if (r.width >= 150 && r.height > 0 && r.bottom > y) { best = el; y = r.bottom; }
    }
    return best;
  };
  // 拡張機能を再読み込みしたあとに古いタブで動き続けても、エラーを出さずに止まる
  let alive = true;
  const ok = () => { try { return alive && !!(chrome.runtime && chrome.runtime.id); } catch (_) { alive = false; return false; } };
  const clampPct = (v) => Math.min(100, Math.max(20, Math.round(Number(v) || 50)));

  let S = { wide: false, widthPct: 50, enterNewline: false, ctrlEnterSend: false };
  function load() {
    if (!ok()) return;
    try {
      chrome.storage.sync.get(null, (all) => {
        if (!ok()) return;
        try { S = cpwEffective(cpwNormalize(all), spoFrame ? "sharepoint" : "chat"); } catch (_) {}
        apply();
      });
    } catch (_) { alive = false; }
  }
  try { chrome.storage.onChanged.addListener((ch, area) => { if (area === "sync" && ch.cpwSettings) load(); }); } catch (_) {}
  const save = (patch) => { if (ok()) cpwPatch(spoFrame ? "sharepoint" : "chat", patch).catch(() => {}); };

  // ================= 会話の表示幅 =================
  const STOP_SEL = ".fai-CopilotChat,[class*='Virtualizer'],main,nav,aside,[role='navigation']";
  function container() {
    const teams = typeof cpwTeamsCopilotContext === "function" ? cpwTeamsCopilotContext() : null;
    if (teams) {
      if (teams.mode !== "A" || !teams.root) return null;
      const r = teams.root.getBoundingClientRect();
      return { left: r.left, right: r.right, top: r.top, bottom: r.bottom, width: r.width, height: r.height };
    }
    const c = document.querySelector(".fai-CopilotChat") || document.querySelector("main");
    if (!c) return null;
    const raw = c.getBoundingClientRect();
    let left = raw.left, right = raw.right;
    // Workspace can put a tall contents pane inside <main>. Keep the handles around the
    // conversation area instead of placing the right handle over that pane.
    for (const side of c.querySelectorAll("aside,nav,[role='complementary'],[role='navigation']")) {
      const r = side.getBoundingClientRect();
      if (r.width < 90 || r.height < raw.height * 0.45) continue;
      if (r.left <= left + 24 && r.right < raw.right - 160) left = Math.max(left, r.right);
      else if (r.right >= right - 24 && r.left > raw.left + 160) right = Math.min(right, r.left);
    }
    if (right - left < 300) { left = raw.left; right = raw.right; }
    return { left, right, top: raw.top, bottom: raw.bottom, width: right - left, height: raw.height };
  }
  function css() {
    if (document.getElementById("cpw-chatpage-style")) return;
    const st = document.createElement("style");
    st.id = "cpw-chatpage-style";
    st.textContent = `
      html[data-cpw-chatwide] [data-cpw-cw]{ max-width:var(--cpw-cw) !important; }
      .cpw-chat-handle{ position:fixed; z-index:2147483000; width:14px; cursor:ew-resize; display:none; background:transparent;
        touch-action:none; user-select:none; pointer-events:auto; }
      .cpw-chat-handle::after{ content:""; position:absolute; left:5px; top:50%; width:2px; height:40px; margin-top:-20px;
        border-radius:2px; background:rgba(128,128,128,.4); }
      .cpw-chat-handle:hover, .cpw-chat-handle.on{ background:rgba(15,108,189,.22); }
      .cpw-chat-shield{ position:fixed; inset:0; z-index:2147482999; cursor:ew-resize; user-select:none; pointer-events:none;
        display:flex; align-items:center; justify-content:center; font:600 22px "Segoe UI",sans-serif; color:#0f6cbd; }`;
    (document.head || document.documentElement).appendChild(st);
  }
  // 本文・プロンプト・入力欄から外側へたどり、幅を絞っている箱に印を付ける。
  // 会話全体（仮想スクロールの箱）より外には付けない。
  function mark(cw, cr) {
    const teams = typeof cpwTeamsCopilotContext === "function" ? cpwTeamsCopilotContext() : null;
    const scope = teams && teams.root ? teams.root : document;
    const anchors = [...scope.querySelectorAll(
      ".fai-CopilotMessage__content,.fai-CopilotMessage,[class*='CopilotMessage__content']")];
    const composer = primaryComposer();
    if (composer) anchors.push(composer);
    for (const a of anchors) {
      if (a.closest("[id^='cpw-'],[class*='cpw-'],[role='dialog'],nav,aside")) continue;
      for (let el = a; el && el !== document.body; el = el.parentElement) {
        if (el.matches(STOP_SEL)) break;
        const r = el.getBoundingClientRect();
        if (r.width >= cr.width - 40) break;
        if (el.hasAttribute("data-cpw-cw")) continue;
        const cs = getComputedStyle(el);
        if (cs.display === "inline" || cs.display === "contents" || cs.maxWidth === "none") continue;
        if (r.width < 200) continue;
        el.setAttribute("data-cpw-cw", "");
      }
    }
  }
  function unmark() {
    document.documentElement.removeAttribute("data-cpw-chatwide");
    document.querySelectorAll("[data-cpw-cw]").forEach((el) => el.removeAttribute("data-cpw-cw"));
    hideHandles();
  }
  let handles = null, dragPct = null, dragState = null;
  function makeHandles() {
    if (handles && handles[0].isConnected) return;
    handles = ["left", "right"].map((side) => {
      const h = document.createElement("div");
      h.className = "cpw-chat-handle"; h.dataset.side = side;
      h.title = "ドラッグで会話の幅を変えます（ダブルクリックで 50% に戻ります）";
      h.setAttribute("role", "separator");
      h.setAttribute("aria-orientation", "vertical");
      h.tabIndex = 0;
      h.addEventListener("pointerdown", startDrag);
      h.addEventListener("dblclick", (e) => { e.preventDefault(); save({ widthPct: 50 }); });
      document.body.appendChild(h);
      return h;
    });
  }
  function hideHandles() { if (handles) handles.forEach((h) => (h.style.display = "none")); }
  function placeHandles(cr, cw) {
    makeHandles();
    const mid = cr.left + cr.width / 2;
    for (const h of handles) {
      const x = h.dataset.side === "left" ? mid - cw / 2 : mid + cw / 2;
      h.style.display = "block";
      h.style.left = Math.round(x - 7) + "px";
      h.style.top = Math.round(cr.top) + "px";
      h.style.height = Math.round(cr.height) + "px";
    }
  }
  function apply() {
    if (!ok()) return;
    // The SharePoint/OneDrive iframe uses content.js' SharePoint/OneDrive column-width logic.  Do not
    // add a second pair of drag handles inside the iframe; chat-page still owns its composer
    // diagnostic and Enter-key behavior there.
    if (spoFrame) { unmark(); return; }
    const teams = typeof cpwTeamsCopilotContext === "function" ? cpwTeamsCopilotContext() : null;
    if (!isChat() || (teams && teams.mode !== "A") || !S.wide || document.documentElement.hasAttribute("data-cpw-pageoff")) { unmark(); return; }
    const cr = container();
    if (!cr || cr.width < 300) { hideHandles(); return; }
    css();
    const pct = dragPct != null ? dragPct : clampPct(S.widthPct);
    const cw = Math.min(cr.width, Math.max(Math.min(400, cr.width), Math.round(cr.width * pct / 100)));
    const root = document.documentElement;
    root.style.setProperty("--cpw-cw", cw + "px");
    root.setAttribute("data-cpw-chatwide", "");
    mark(cw, cr);
    placeHandles(cr, cw);
  }
  function startDrag(e) {
    if (dragState || (e.button != null && e.button !== 0) || e.isPrimary === false) return;
    e.preventDefault(); e.stopImmediatePropagation();
    const cr = container();
    if (!cr) return;
    const handle = e.currentTarget;
    const pointerId = e.pointerId;
    try { handle.setPointerCapture(pointerId); } catch (_) {}
    const shield = document.createElement("div");
    shield.className = "cpw-chat-shield";
    document.body.appendChild(shield);
    handles.forEach((h) => h.classList.add("on"));
    const mid = cr.left + cr.width / 2;
    const move = (ev) => {
      if (ev.pointerId !== pointerId) return;
      dragPct = clampPct(Math.abs(ev.clientX - mid) * 2 / cr.width * 100);
      shield.textContent = dragPct + "%";
      apply();
    };
    const up = (ev) => {
      if (ev && ev.pointerId !== pointerId) return;
      window.removeEventListener("pointermove", move, true);
      window.removeEventListener("pointerup", up, true);
      window.removeEventListener("pointercancel", up, true);
      try { handle.releasePointerCapture(pointerId); } catch (_) {}
      shield.remove();
      handles.forEach((h) => h.classList.remove("on"));
      if (dragPct != null) { S.widthPct = dragPct; save({ widthPct: dragPct }); }
      dragPct = null;
      dragState = null;
      apply();
    };
    dragState = { pointerId, handle };
    window.addEventListener("pointermove", move, true);
    window.addEventListener("pointerup", up, true);
    window.addEventListener("pointercancel", up, true);
  }
  let queued = false;
  const queue = () => { if (queued) return; queued = true; setTimeout(() => { queued = false; apply(); }, 150); };
  const startObs = () => {
    if (!document.body) return setTimeout(startObs, 200);
    new MutationObserver((recs) => {
      if (recs.every((r) => r.target.nodeType === 1 && r.target.closest && r.target.closest("[id^='cpw-'],.cpw-chat-handle"))) return;
      queue();
    }).observe(document.body, { childList: true, subtree: true });
  };
  startObs();
  window.addEventListener("resize", queue);
  setInterval(() => { if (ok()) apply(); }, 1500);

  // ================= Enter で改行、Ctrl+Enter で送信 =================
  const editable = (el) => el && el.nodeType === 1 && (el.tagName === "TEXTAREA" || el.isContentEditable);
  function insertNewline(t) {
    if (t.tagName === "TEXTAREA") {
      if (!document.execCommand("insertText", false, "\n")) t.setRangeText("\n", t.selectionStart, t.selectionEnd, "end");
      return;
    }
    const before = t.innerText;
    const ev = new KeyboardEvent("keydown", { key: "Enter", code: "Enter", keyCode: 13, which: 13, shiftKey: true, bubbles: true, cancelable: true, composed: true });
    Object.defineProperty(ev, "__cpwPass", { value: true });
    t.dispatchEvent(ev);
    setTimeout(() => {
      if (t.innerText === before && !document.execCommand("insertLineBreak")) document.execCommand("insertParagraph");
    }, 0);
  }
  function send(t) {
    const re = /送信|\bsend\b|submit/i, stop = /停止|中止|\bstop\b/i;
    const teams = typeof cpwTeamsCopilotContext === "function" ? cpwTeamsCopilotContext() : null;
    const boundary = teams ? teams.frame : null;
    for (let n = t, i = 0; n && i < 10; n = n.parentElement, i++) {
      for (const b of n.querySelectorAll("button,[role='button']")) {
        const lab = [b.getAttribute("aria-label"), b.getAttribute("title")].join(" ");
        if (re.test(lab) && !stop.test(lab)) {
          if (!b.disabled && b.getAttribute("aria-disabled") !== "true") b.click();
          return;
        }
      }
      if (boundary && n === boundary) break;
    }
    const ev = new KeyboardEvent("keydown", { key: "Enter", code: "Enter", keyCode: 13, which: 13, bubbles: true, cancelable: true, composed: true });
    Object.defineProperty(ev, "__cpwPass", { value: true });
    t.dispatchEvent(ev);
  }
  let swallow = false;
  window.addEventListener("keydown", (e) => {
    if (e.key !== "Enter" || e.__cpwPass || !isChat() || !S.enterNewline) return;
    if (e.isComposing || e.keyCode === 229) return;   // 日本語の変換確定はそのまま
    const t = (e.composedPath && e.composedPath()[0]) || e.target;
    if (!editable(t)) return;
    if (t.closest("[id^='cpw-'],[class*='cpw-'],[role='dialog']")) return;
    try { if (typeof cpwIsPrimaryComposer === "function" && !cpwIsPrimaryComposer(t)) return; } catch (_) { return; }
    const ctrl = e.ctrlKey || e.metaKey;
    if (!ctrl && !e.shiftKey && !e.altKey) {
      e.preventDefault(); e.stopImmediatePropagation(); swallow = true; insertNewline(t);
    } else if (ctrl && !e.shiftKey && !e.altKey) {
      e.preventDefault(); e.stopImmediatePropagation(); swallow = true; send(t);
    }
  }, true);
  window.addEventListener("keyup", (e) => { if (e.key === "Enter" && swallow) { swallow = false; e.stopImmediatePropagation(); } }, true);

  load();
  window.__cpwChatPageDiag = () => { const teams = typeof cpwTeamsCopilotContext === "function" ? cpwTeamsCopilotContext() : null; return ({ chat: isChat(), kind: pageKind(), settings: S, on: document.documentElement.hasAttribute("data-cpw-chatwide"),
    cw: document.documentElement.style.getPropertyValue("--cpw-cw"), marked: document.querySelectorAll("[data-cpw-cw]").length,
    handles: !!(handles && handles[0].isConnected && handles[0].style.display === "block"), dragging: !!dragState, spoFrame,
    composer: !!primaryComposer(), teams: teams ? { mode: teams.mode, root: !!teams.root, feed: !!teams.feed, embedded: !!teams.embedded, hostApp: teams.hostApp || null } : null,
    build: typeof CPW_BUILD_NAME === "string" ? CPW_BUILD_NAME : null, teamsCopilotFrame }); };
})();
