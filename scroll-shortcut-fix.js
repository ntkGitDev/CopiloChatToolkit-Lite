// Copilot Chat Toolkit v2.6.3 hotfix
// 1) Width-ON + image/card responses can cause the Virtualizer to restore an older scroll position.
//    After the user's native "scroll to bottom" action, hold the real scroller at bottom briefly,
//    but only while chat-width mode is ON.
// 2) Page-level fallback for Alt+Shift+W if Edge's chrome.commands shortcut is not delivered.
(() => {
  if (window.__cpwScrollShortcutFix) return;
  window.__cpwScrollShortcutFix = true;

  const isChat = () => {
    try { return (typeof cpwTeamsCopilotContext === 'function' && !!cpwTeamsCopilotContext()) || (typeof cpwChatFromUrl === 'function' && cpwChatFromUrl(location.href)); }
    catch (_) { return /\/chat(?:\/|$)/i.test(location.pathname); }
  };

  function findConversationScroller() {
    const teams = typeof cpwTeamsCopilotContext === 'function' ? cpwTeamsCopilotContext() : null;
    const root = teams ? (teams.root || teams.feed || teams.frame) : document;
    const seed = root.querySelector('.fai-CopilotChat, [class*="CopilotChat"], [role="feed"][aria-label="チャットの会話"]');
    if (!seed) return document.scrollingElement || document.documentElement;
    for (let el = seed; el && el !== document.documentElement; el = el.parentElement) {
      const cs = getComputedStyle(el);
      if (/(auto|scroll|overlay)/.test(cs.overflowY) && el.scrollHeight > el.clientHeight + 4) return el;
    }
    return document.scrollingElement || document.documentElement;
  }

  function labelOf(el) {
    return [el && el.getAttribute && el.getAttribute('aria-label'),
      el && el.getAttribute && el.getAttribute('title'), el && el.textContent]
      .filter(Boolean).join(' ').replace(/\s+/g, ' ').trim();
  }

  function isNativeBottomButton(el) {
    const b = el && el.closest && el.closest('button,[role="button"]');
    if (!b || b.closest('[id^="cpw-"],[class*="cpw-"]')) return null;
    const lab = labelOf(b);
    // Japanese/English labels plus conservative arrow-only fallback.
    if (/一番下|最下部|末尾|下までスクロール|scroll.*bottom|jump.*bottom|go.*bottom/i.test(lab)) return b;
    const txt = (b.textContent || '').trim();
    if (/^[↓⇩▼⌄˅]$/.test(txt)) return b;
    return null;
  }

  let holdToken = 0;
  function holdBottom() {
    if (!isChat() || !document.documentElement.hasAttribute('data-cpw-chatwide')) return;
    const sc = findConversationScroller();
    if (!sc) return;
    const token = ++holdToken;
    const started = performance.now();
    let lastHeight = -1;
    let stable = 0;
    const step = () => {
      if (token !== holdToken) return;
      // Stop after ~1.6 s or once layout is stable for several frames.
      const h = sc.scrollHeight;
      const bottom = Math.max(0, h - sc.clientHeight);
      if (Math.abs(sc.scrollTop - bottom) > 1) sc.scrollTop = bottom;
      if (h === lastHeight) stable++; else stable = 0;
      lastHeight = h;
      if (performance.now() - started > 1600 || stable >= 12) return;
      requestAnimationFrame(step);
    };
    requestAnimationFrame(step);
  }

  // Let Copilot's own handler run first, then stabilize only its explicit bottom jump.
  document.addEventListener('click', (e) => {
    if (!isChat() || !document.documentElement.hasAttribute('data-cpw-chatwide')) return;
    if (!isNativeBottomButton(e.target)) return;
    setTimeout(holdBottom, 0);
  }, true);

  // Any manual wheel/touch interaction cancels our temporary bottom hold.
  window.addEventListener('wheel', () => { holdToken++; }, { capture: true, passive: true });
  window.addEventListener('touchstart', () => { holdToken++; }, { capture: true, passive: true });

  // Alt+Shift+W fallback. chrome.commands remains the primary route; this catches the key
  // when the page itself has focus and Edge does not deliver the command.
  let lastToggle = 0;
  window.addEventListener('keydown', async (e) => {
    if (!(e.altKey && e.shiftKey && !e.ctrlKey && !e.metaKey && e.code === 'KeyW')) return;
    try { const teams = typeof cpwTeamsCopilotContext === 'function' ? cpwTeamsCopilotContext() : null; if (teams && teams.mode === 'B') return; } catch (_) {}
    const now = Date.now();
    if (now - lastToggle < 350) return;
    lastToggle = now;
    e.preventDefault();
    e.stopImmediatePropagation();
    try {
      let p = null;
      if (isChat()) p = 'chat';
      else if (typeof cpwProductFromUrl === 'function') p = cpwProductFromUrl(location.href);
      if (!p && typeof cpwProductFromHost === 'function') {
        try {
          const ao = location.ancestorOrigins;
          for (let i = 0; ao && i < ao.length && !p; i++) p = cpwProductFromHost(new URL(ao[i]).hostname);
        } catch (_) {}
      }
      if (!p || typeof cpwLoad !== 'function' || typeof cpwEffective !== 'function' || typeof cpwPatch !== 'function') return;
      const st = await cpwLoad();
      const cur = cpwEffective(st, p);
      await cpwPatch(p, { wide: !cur.wide });
    } catch (err) {
      console.warn('[Copilot Chat Toolkit] Alt+Shift+W fallback failed', err);
    }
  }, true);
})();
