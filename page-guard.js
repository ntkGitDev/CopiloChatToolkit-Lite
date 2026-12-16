// Copilot Chat Toolkit: page routing and safe composer detection.
// Runs before the feature scripts so ordinary Chat, Workspace/Notebook and Cowork use
// the same Chat settings, while unrelated Copilot pages remain untouched.
(() => {
  if (window.__cpwGuardLoaded) return;
  window.__cpwGuardLoaded = true;

  const BLOCKED_WORDS = [
    "pages", "library", "loop", "create", "gallery", "image", "images",
    "designer", "file", "files", "search"
  ];
  const BLOCKED = new RegExp("^/(chat/)?(" + BLOCKED_WORDS.join("|") + ")(/|$)", "i");
  const WORKSPACE = /^\/(?:chat\/)?(?:notebook|notebooks|workspace|workspaces)(?:\/|$)/i;
  const COWORK = /^\/(?:chat\/)?cowork(?:\/|$)/i;
  const isBlockedPath = (path) => BLOCKED.test(path == null ? location.pathname : path);

  // SharePoint and OneDrive for Business host Copilot in a same-tenant chat.aspx iframe.
  // The exact chat.aspx path keeps ordinary SharePoint/OneDrive pages out of the chat route.
  function sharePointChatFromUrl(url) {
    try {
      const u = new URL(url, location.href);
      return /(^|\.)sharepoint\.com$/i.test(u.hostname)
        && /\/_layouts\/15\/chat\.aspx$/i.test(u.pathname);
    } catch (_) { return false; }
  }

  // OneDrive is the narrower subtype. Keep the existing helper and storage identity intact.
  function oneDriveChatFromUrl(url) {
    try {
      const u = new URL(url, location.href);
      return /-my\.sharepoint\.com$/i.test(u.hostname)
        && /\/_layouts\/15\/chat\.aspx$/i.test(u.pathname)
        && /^OneDriveForBusiness/i.test(u.searchParams.get("app") || "");
    } catch (_) { return false; }
  }

  if (typeof cpwChatFromUrl !== "function") return;
  const originalChatFromUrl = cpwChatFromUrl;

  function pageKindFromUrl(url) {
    let u;
    try { u = new URL(url, location.href); } catch (_) { return "other"; }
    if (typeof cpwTeamsSurface === "function" && cpwTeamsSurface()) {
      const ctx = typeof cpwTeamsCopilotContext === "function" ? cpwTeamsCopilotContext() : null;
      return ctx ? "teams-" + String(ctx.mode || "").toLowerCase() : "other";
    }
    if (sharePointChatFromUrl(u.href)) return "chat";
    if (!originalChatFromUrl(u.href)) return "other";
    if (isBlockedPath(u.pathname)) return "blocked";
    if (COWORK.test(u.pathname)) return "cowork";
    if (WORKSPACE.test(u.pathname)) return "workspace";
    return "chat";
  }
  const conversationFromUrl = (url) => ["chat", "workspace", "cowork", "teams-a", "teams-b"].includes(pageKindFromUrl(url));

  // Keep the existing function name for all older feature files, but make the supported
  // Workspace/Notebook and Cowork routes explicit instead of treating them as exclusions.
  cpwChatFromUrl = function (url) { return conversationFromUrl(url); };
  window.cpwPageKindFromUrl = pageKindFromUrl;
  window.cpwConversationFromUrl = conversationFromUrl;
  window.cpwSharePointChatFromUrl = sharePointChatFromUrl;
  window.cpwOneDriveChatFromUrl = oneDriveChatFromUrl;

  const shown = (el) => {
    if (!el || !el.isConnected) return false;
    const r = el.getBoundingClientRect();
    if (r.width < 150 || r.height < 18) return false;
    const cs = getComputedStyle(el);
    return cs.display !== "none" && cs.visibility !== "hidden";
  };
  const words = (el) => [
    el.getAttribute("aria-label"), el.getAttribute("placeholder"), el.getAttribute("title"),
    el.getAttribute("data-placeholder"), el.getAttribute("data-testid")
  ].filter(Boolean).join(" ");
  const composerWords = /(copilot|プロンプト|メッセージ|message|prompt|ask|質問|タスクを開始|start a task)/i;
  const sendWords = /送信|send|submit|実行|run|開始|start/i;
  const stopWords = /停止|中止|stop|cancel/i;

  function nearbyButtons(el) {
    for (let p = el, i = 0; p && i < 10; p = p.parentElement, i++) {
      const r = p.getBoundingClientRect();
      if (r.width > innerWidth * 0.92 || r.height > innerHeight * 0.7) break;
      const buttons = [...p.querySelectorAll("button,[role='button']")];
      if (buttons.some((b) => sendWords.test(words(b) + " " + (b.textContent || "")) && !stopWords.test(words(b)))) return true;
    }
    return false;
  }
  function candidateScore(el) {
    if (!shown(el)) return -Infinity;
    if (el.closest("[id^='cpw-'],[class*='cpw-'],[role='dialog'],nav,aside,[role='navigation']")) return -Infinity;
    const r = el.getBoundingClientRect();
    const label = words(el);
    const semantic = composerWords.test(label);
    const nearSend = nearbyButtons(el);
    // Workspace pages can contain document editors. Only a semantic composer or an input
    // with its own send/start control may win there.
    if (/^(workspace|cowork)$/.test(pageKindFromUrl(location.href)) && !semantic && !nearSend) return -Infinity;
    if (el.matches(".ProseMirror,[data-slate-editor='true'],[class*='PageEditor'],[class*='pageEditor']") && !semantic && !nearSend) return -Infinity;
    let score = 0;
    if (semantic) score += 120;
    if (nearSend) score += 80;
    if (el.closest("form,[class*='omposer'],[data-testid*='omposer']")) score += 55;
    if (el.tagName === "TEXTAREA") score += 15;
    score += Math.max(0, Math.min(40, r.bottom / Math.max(1, innerHeight) * 40));
    score += Math.min(20, r.width / Math.max(1, innerWidth) * 20);
    return score;
  }
  function findPrimaryComposer() {
    if (typeof cpwTeamsSurface === "function" && cpwTeamsSurface()) {
      const ctx = typeof cpwTeamsCopilotContext === "function" ? cpwTeamsCopilotContext() : null;
      return ctx ? ctx.composer : null;
    }
    let best = null, bestScore = -Infinity;
    for (const el of document.querySelectorAll("textarea,[contenteditable='true']")) {
      const score = candidateScore(el);
      if (score > bestScore) { best = el; bestScore = score; }
    }
    return best;
  }
  function isPrimaryComposer(node) {
    const el = node && (node.nodeType === 1 ? node : node.parentElement);
    const primary = findPrimaryComposer();
    return !!(el && primary && (el === primary || primary.contains(el) || el.contains(primary)));
  }
  window.cpwFindPrimaryComposer = findPrimaryComposer;
  window.cpwIsPrimaryComposer = isPrimaryComposer;
  // Keep route/composer diagnostics available in supported embedded frames as well as the
  // outer Copilot page.  The remaining cleanup below is still outer-page-only.
  window.__cpwGuardDiag = () => ({
    path: location.pathname,
    kind: pageKindFromUrl(location.href),
    nonChat: isBlockedPath(),
    composer: !!findPrimaryComposer(),
    teams: typeof cpwTeamsCopilotContext === "function" ? (() => { const c = cpwTeamsCopilotContext(); return c ? { active: true, mode: c.mode, root: !!c.root, feed: !!c.feed, embedded: !!c.embedded, hostApp: c.hostApp || null } : { active: false }; })() : null
  });

  // The rest only belongs in the outer Copilot page.
  let host = "";
  try { host = location.hostname.toLowerCase(); } catch (_) {}
  const onCopilotHost = ["copilot.cloud.microsoft", "m365.cloud.microsoft", "www.microsoft365.com", "microsoft365.com", "www.office.com", "office.com"].includes(host)
    || /(^|\.)m365copilot\.com$/.test(host);
  if (!onCopilotHost || window !== window.top) return;

  const style = document.createElement("style");
  style.textContent = "html[data-cpw-pageoff] .cpw-chat-handle,html[data-cpw-pageoff] .cpw-chat-shield{display:none!important}";
  (document.head || document.documentElement).appendChild(style);

  function clean() {
    const root = document.documentElement;
    if (!isBlockedPath()) { root.removeAttribute("data-cpw-pageoff"); return; }
    root.setAttribute("data-cpw-pageoff", "");
    root.removeAttribute("data-cpw-chatwide");
    document.querySelectorAll("[data-cpw-cw]").forEach((el) => el.removeAttribute("data-cpw-cw"));
    document.querySelectorAll("[data-cpw-sugg]").forEach((el) => { el.removeAttribute("data-cpw-sugg"); el.style.removeProperty("padding-left"); });
  }
  new MutationObserver(() => { if (isBlockedPath()) clean(); })
    .observe(document.documentElement, { attributes: true, subtree: true, attributeFilter: ["data-cpw-cw", "data-cpw-chatwide"] });
  setInterval(clean, 500);
  clean();

  window.addEventListener("keydown", (e) => {
    if (e.key === "Enter" && isBlockedPath()) {
      try { Object.defineProperty(e, "__cpwPass", { value: true }); } catch (_) {}
    }
  }, true);
})();
