(() => {
  if (window.__cpwLoaded) return;
  window.__cpwLoaded = true;
  // Teams の中央アプリ（予定表の Outlook hosted iframe 等）は Copilot 領域ではない。
  // ただし実画面の Copilot DOM は m365copilotapp.svc.cloud.microsoft iframe 内にあるため、
  // その専用 frame だけは診断とチャット機能の起動を継続する。
  try { if (typeof cpwInsideTeamsFrame === "function" && cpwInsideTeamsFrame()
    && !(typeof cpwTeamsCopilotFrame === "function" && cpwTeamsCopilotFrame())) return; } catch (_) {}

  const VERSION = "3.0.27";
  let S = { ...CPW_BASE, customSelector: "" };
  let drawerW = null, curDrawer = null, dHandle = null, dragging = false, paneDragging = false;
  let isCopilotFrame = false;
  // SharePoint・OneDrive の Copilot の中のページ（/_layouts/15/chat.aspx）
  const SPO_FRAME = (() => {
    try { return /(^|\.)sharepoint\.com$/i.test(location.hostname) && /\/_layouts\/15\/chat\.aspx$/i.test(location.pathname); } catch (_) { return false; }
  })();
  // SharePoint/OneDrive の外側のシェルは FileBrowser.aspx のことがある。
  // ここには Copilot Chat の iframe と「アイテムを選択」ダイアログが同居するため、
  // Copilot の幅だけは通常の SharePoint ペインと同じ方法で変え、重なり順は変えない。
  const FILE_BROWSER_FRAME = (() => {
    try { return /(^|\.)sharepoint\.com$/i.test(location.hostname) && /\/_layouts\/15\/FileBrowser\.aspx$/i.test(location.pathname); } catch (_) { return false; }
  })();
  if (SPO_FRAME) isCopilotFrame = true;
  // OneNote の Copilot(resources.office.net の専用ページ)。枠そのものは外側で広げるが、枠の中の会話の列には
  // Copilot 自身の最大幅(px)が付いていて、枠を広げても細いままになる。SharePoint と同じ方法で、その上限をそろえる
  const ONENOTE_INNER = (() => {
    try { return /(^|\.)resources\.office\.net$/i.test(location.hostname) && /\/index_onenotejs\.html$/i.test(location.pathname) && window.parent !== window; } catch (_) { return false; }
  })();
  function oneNoteCopilotDocument() {
    try {
      const u = new URL(location.href);
      const dedicated = /(^|\.)resources\.office\.net$/i.test(u.hostname) && /\/index_onenotejs\.html$/i.test(u.pathname);
      const hostFrame = /(^|[.-])onenote\.officeapps\.live\.com$/i.test(u.hostname) && /\/o\/onenoteframe\.aspx$/i.test(u.pathname);
      return (dedicated || hostFrame) && !!document.querySelector("#m365-chat-editor-target-element[role='textbox']");
    } catch (_) { return false; }
  }
  const loadedAt = Date.now();
  const isTop = window === window.top;
  const COPILOT_RE = /copilot/i;
  const clampPct = (v) => Math.min(100, Math.max(20, Math.round(Number(v) || 50)));

  // どの製品（Excel・Word・PowerPoint・OneNote）の画面か。
  // 自分のアドレスで決まらないとき（Copilot の中のページなど）は、
  // ブラウザーが教えてくれる「外側の画面のホスト名」（location.ancestorOrigins）で決める。
  // それでも決まらないときだけ、親の画面からの知らせ、最後にチャット履歴の見出しを使う。
  function detectProduct() {
    const own = cpwProductFromUrl(location.href);
    if (own) return { p: own, by: "own-url" };
    try {
      const ao = location.ancestorOrigins;
      if (ao) for (let i = 0; i < ao.length; i++) {
        const p = cpwProductFromHost(new URL(ao[i]).hostname);
        if (p) return { p, by: "ancestor:" + new URL(ao[i]).hostname };
      }
    } catch (_) {}
    if (isTop) {
      const byName = [...document.querySelectorAll("iframe[name^='WacFrame_']")].map((f) => (f.name.match(/^WacFrame_([A-Za-z]+)/) || [])[1]).find(Boolean);
      const p = byName && { excel: "excel", word: "word", powerpoint: "powerpoint" }[byName.toLowerCase()];
      if (p) return { p, by: "wacframe" };
      const t = cpwProductFromExt(document.title);
      if (t) return { p: t, by: "title-ext" };
    }
    return null;
  }
  const det = detectProduct();
  let PRODUCT = det ? det.p : null;
  let productBy = det ? det.by : null;
  // SharePoint・OneDrive の Copilot の中のページは、必ず「SharePoint/OneDrive」の設定を使う
  if (SPO_FRAME && !PRODUCT) { PRODUCT = "sharepoint"; productBy = "own-url"; }
  // settings.js では、ファイル選択画面そのものに SharePoint 用の処理を広げないため null にしている。
  // content.js だけは、同じシェル内に実在する Copilot iframe を探して幅を変える。Lists 扱いにはしない。
  if (FILE_BROWSER_FRAME && !PRODUCT) { PRODUCT = "sharepoint"; productBy = "filebrowser-shell"; }
  const RANK = { "own-url": 4, ancestor: 4, wacframe: 3, "title-ext": 2, parent: 2, heading: 1 };
  const rankOf = (by) => RANK[(by || "").split(":")[0]] || 0;
  const officeProduct = () => PRODUCT;

  // ================= 設定 =================
  function applySettings(all) {
    const st = cpwNormalize(all);
    const eff = cpwEffective(st, PRODUCT);
    S = { ...eff, customSelector: (all && all.customSelector) || "" };
    if (!dragging) { drawerW = eff.drawerW; applyDrawerWidth(); }
  }
  function reloadSettings(rescan) {
    chrome.storage.sync.get(null, (all) => {
      applySettings(all);
      if (rescan) {
        listsBlocked = new WeakSet();
        const root = document.querySelector("[data-cpw-pane]");
        if (root && !S.wide) unwide(root);
        scan();
      }
    });
  }
  chrome.storage.onChanged.addListener((ch, area) => {
    if (area === "sync" && (ch.cpwSettings || ch.customSelector)) reloadSettings(true);
  });
  const savePatch = (patch) => cpwPatch(PRODUCT, patch);

  // より確かな方法で決まった製品は、あとから弱い方法で上書きしない
  function setProduct(p, by) {
    if (!p) { loadLists(); return; }
    if (PRODUCT && rankOf(by) < rankOf(productBy)) { loadLists(); return; }
    productBy = by;
    if (p === PRODUCT) { loadLists(); return; }
    PRODUCT = p;
    reloadSettings(false);
    loadLists();
  }

  // ================= スタイル（Office 側） =================
  function ensureStyle() {
    if (document.getElementById("cpw-style")) return;
    const st = document.createElement("style");
    st.id = "cpw-style";
    st.textContent = `
      [data-cpw-wide]{
        position:fixed !important;
        top:var(--cpw-top) !important; bottom:var(--cpw-bottom) !important;
        right:0 !important;
        width:auto !important; max-width:none !important; min-width:0 !important;
        height:auto !important; max-height:none !important;
        margin:0 !important; transform:none !important;
        box-sizing:border-box !important;
        padding-left:var(--cpw-pad) !important; padding-right:var(--cpw-pad) !important;
        left:var(--cpw-left, 0px) !important;
        background:var(--cpw-bg) !important;
      }
      [data-cpw-wide]:not([data-cpw-noz]){ z-index:2147483000 !important; }
      [data-cpw-lthide]{ display:none !important; }
      iframe[data-cpw-onwide]{
        position:fixed !important; left:var(--cpw-onl) !important; top:var(--cpw-ont) !important;
        width:var(--cpw-onw) !important; height:var(--cpw-onh) !important; max-width:none !important; min-width:0 !important;
        right:auto !important; bottom:auto !important; margin:0 !important; transform:none !important; z-index:2147483000 !important;
        background:#fff;
      }
      [data-cpw-listswide]{padding-left:0 !important;padding-right:0 !important;bottom:auto !important;height:var(--cpw-lists-height) !important;overflow:hidden !important;isolation:isolate !important;}
      [data-cpw-listswide] > iframe[data-cpw-listsframe], [data-cpw-listswide] iframe[data-cpw-listsframe]{
        position:absolute !important;inset:0 !important;left:0 !important;top:0 !important;right:auto !important;bottom:auto !important;
        width:100% !important;height:100% !important;max-width:none !important;min-width:0 !important;margin:0 !important;transform:none !important;
        display:block !important;visibility:visible !important;opacity:1 !important;z-index:2147483001 !important;background:#fff;
      }
      [data-cpw-wide] [data-cpw-chain]{
        width:100% !important; max-width:none !important; min-width:0 !important;
        margin-left:0 !important; margin-right:0 !important;
      }
      .cpw-handle{
        position:fixed; width:10px; z-index:2147483001; cursor:ew-resize; display:none;
        background:transparent; transition:background .15s;
      }
      .cpw-handle::after{
        content:""; position:absolute; left:4px; top:50%; width:2px; height:40px; margin-top:-20px;
        border-radius:2px; background:rgba(0,0,0,.18);
      }
      .cpw-handle:hover{ background:rgba(16,124,65,.30); }
      .cpw-shield{
        position:fixed; inset:0; z-index:2147483002; cursor:ew-resize;
        display:flex; align-items:center; justify-content:center;
        font:600 22px "Segoe UI",sans-serif; color:#107c41; background:rgba(255,255,255,.04);
        user-select:none; pointer-events:none;
      }
      .cpw-shield[data-cpw-drag-active="1"]{ pointer-events:auto; }`;
    (document.head || document.documentElement).appendChild(st);
  }

  // ================= Copilot ペインを探す =================
  function labelOf(el) {
    return [el.id, typeof el.className === "string" ? el.className : "", el.getAttribute("aria-label"),
      el.getAttribute("title"), el.getAttribute("name"), el.tagName === "IFRAME" ? el.src : ""].join(" ");
  }
  // Copilot の iframe かどうか：タイトル・名前の表示・id だけで見る
  // （「テンプレートの管理」など、同じ場所に置かれる別の作業ウィンドウを取り違えないため）
  function isCopilotIframe(f) {
    const lab = [f.title, f.getAttribute("aria-label"), f.id].join(" ");
    return COPILOT_RE.test(lab) && !/contentassembly|template|テンプレート/i.test(lab + " " + (f.src || ""));
  }
  function isOneNoteLearningToolsIframe(f) {
    const lab = [f.title, f.getAttribute("aria-label"), f.id, f.src].join(" ");
    return /onenote\.com\/officeaddins\/learningtools|OneNote\s*学習ツール|learning\s*tools/i.test(lab);
  }
  // 画面に実際に見えているか（隠れたタブの中にあるものは見えていない扱い）
  function shown(el) {
    if (!el || !el.isConnected) return false;
    if (el.checkVisibility && !el.checkVisibility({ checkOpacity: true, checkVisibilityCSS: true })) return false;
    const r = el.getBoundingClientRect();
    return r.width > 0 && r.height > 0;
  }
  function filePickerShown() {
    if (!FILE_BROWSER_FRAME) return false;
    return [...document.querySelectorAll("[role='dialog'],[role='alertdialog'],[aria-modal='true']")]
      .some((el) => shown(el) && /アイテムを選択|項目を選択|select\s+(?:an?\s+)?items?|cloud\s+files?/i.test((el.textContent || "").slice(0, 1200)));
  }
  // Copilot 以外の作業ウィンドウ（テンプレートの管理など）が見えているか
  function otherPaneShown(root) {
    for (const f of root.querySelectorAll("iframe")) {
      if (isCopilotIframe(f)) continue;
      // OneNote は Copilot と学習ツールの iframe を同じ領域に保持する。
      // 学習ツールを別の作業ウィンドウと誤認して Copilot の処理を止めない。
      if (PRODUCT === "onenote" && isOneNoteLearningToolsIframe(f)) continue;
      const r = f.getBoundingClientRect();
      if (r.width >= 200 && r.height >= 250 && shown(f)) return true;
    }
    return false;
  }
  // SharePoint・OneDrive で Copilot アイコンにカーソルを合わせたときに出る小さな窓は広げない。
  // 右端に上から下まで張り付いた作業ウィンドウだけを広げ、画面の下側に浮かぶ窓は対象外にする。
  function spoFlyout(el) {
    if (PRODUCT !== "sharepoint" || !el) return false;
    const r = el.getBoundingClientRect();
    const vh = window.innerHeight || document.documentElement.clientHeight;
    return r.top > vh * 0.25 || r.height < vh * 0.6;
  }
  function listsChatUrl(raw) {
    try {
      const u = new URL(raw || "", location.href);
      return /\/_layouts\/15\/chat\.aspx$/i.test(u.pathname)
        && /^true$/i.test(u.searchParams.get("isFromFab") || "")
        && /^SharePointLists$/i.test(u.searchParams.get("app") || "");
    } catch (_) { return false; }
  }
  function isListsHost() {
    try {
      if (PRODUCT !== "sharepoint" || FILE_BROWSER_FRAME) return false;
      if (/\/Lists(?:\/|$)/i.test(location.pathname)) return true;
      if (listsChatUrl(location.href)) return true;
      return [...document.querySelectorAll("iframe")].some((f) => listsChatUrl(f.src));
    } catch (_) { return false; }
  }
  function isListsFrame(f) {
    if (!f || f.tagName !== "IFRAME" || !isListsHost()) return false;
    if (listsChatUrl(f.src)) return true;
    const exactPane = f.id === "chatpane-frame"
      || /(^|\s)chatpane-frame(\s|$)/i.test(typeof f.className === "string" ? f.className : "")
      || /^chatpane(?:-frame)?$/i.test(f.name || "");
    return exactPane && isCopilotIframe(f);
  }
  const setStyleIfChanged = (el, k, v, pri = "important") => { if (el.style.getPropertyValue(k) !== v || el.style.getPropertyPriority(k) !== pri) el.style.setProperty(k, v, pri); };
  let listsStack = [], listsWideInfo = null, listsDragUntil = 0, listsBlocked = new WeakSet();
  function findTarget() {
    if (S.customSelector) {
      try { const el = document.querySelector(S.customSelector); if (el) return el; } catch (_) {}
    }
    let best = null, bestArea = 0;
    for (const f of document.querySelectorAll("iframe")) {
      if (!isCopilotIframe(f) && !isListsFrame(f)) continue;
      const lf = isListsFrame(f), r = f.getBoundingClientRect(), pr = f.parentElement && f.parentElement.getBoundingClientRect();
      if (!shown(f) && !(lf && pr && pr.height >= 250)) continue;
      if ((!lf && r.width < 200) || Math.max(r.height, pr ? pr.height : 0) < 250) continue;
      if (spoFlyout(f)) continue;
      const area = lf ? Math.max(r.width * r.height, pr ? pr.width * pr.height : 0) : r.width * r.height;
      if (area > bestArea) { best = f; bestArea = area; }
    }
    if (best) return best;
    const maxW = window.innerWidth * 0.75;
    for (const el of document.querySelectorAll("[aria-label],[title],[id],[class]")) {
      if (!COPILOT_RE.test(labelOf(el))) continue;
      const r = el.getBoundingClientRect();
      if (r.width < 250 || r.height < 300 || r.width > maxW) continue;
      if (spoFlyout(el)) continue;
      if (r.width * r.height > bestArea) { best = el; bestArea = r.width * r.height; }
    }
    return best;
  }
  function findRoot(target) {
    if (isListsFrame(target)) {
      const named = target.closest("#rightpane,.rightpane,[id*='rightpane' i],[class*='rightpane' i],[data-automation-id*='rightpane' i]");
      if (named && named !== target) return named;
      let best = target.parentElement;
      for (let p = target.parentElement, i = 0; p && i < 6 && p !== document.body; p = p.parentElement, i++) {
        const r = p.getBoundingClientRect(); if (r.height >= 250) best = p;
        if (/rightpane|chatpane|copilot/i.test([p.id, p.className, p.getAttribute("data-automation-id")].join(" "))) return p;
      }
      return best || target;
    }
    const tr = target.getBoundingClientRect();
    let cur = target;
    while (cur.parentElement && cur.parentElement !== document.body && cur.parentElement !== document.documentElement) {
      const pr = cur.parentElement.getBoundingClientRect();
      if (pr.width > tr.width + 60 || pr.width < tr.width - 2) break;
      cur = cur.parentElement;
    }
    return cur;
  }
  function bgOf(el) {
    for (let n = el; n && n.nodeType === 1; n = n.parentElement) {
      const c = getComputedStyle(n).backgroundColor;
      if (c && c !== "transparent" && !/rgba\(.*,\s*0\)$/.test(c)) return c;
    }
    return "#ffffff";
  }
  function markPane(target) {
    const old = document.querySelector("[data-cpw-pane]");
    const root = findRoot(target);
    if (old && old !== root) { unwide(old); old.removeAttribute("data-cpw-pane"); }
    root.setAttribute("data-cpw-pane", "");
    document.querySelectorAll("[data-cpw-chain]").forEach((n) => n.removeAttribute("data-cpw-chain"));
    for (let n = target; n && n !== root; n = n.parentElement) n.setAttribute("data-cpw-chain", "");
    return root;
  }

  // ================= 全幅表示 =================
  function listsStackApply(root) {
    if (!listsStack.length) {
      const chain = []; for (let p = root; p && p !== document.body && p !== document.documentElement && chain.length < 8; p = p.parentElement) chain.push(p);
      listsStack = chain.map((el) => ({ el, z: el.style.getPropertyValue("z-index"), zp: el.style.getPropertyPriority("z-index") }));
    }
    listsStack.forEach((x, i) => { if (x.el.isConnected) setStyleIfChanged(x.el, "z-index", String(2147483000 - i * 50)); });
  }
  function listsWide(root, target) {
    if (!root || !target || !isListsHost() || !isListsFrame(target) || FILE_BROWSER_FRAME) return;
    if (listsBlocked.has(target)) return;
    root.removeAttribute("data-cpw-noz");
    const rr0 = root.getBoundingClientRect(), tr0 = target.getBoundingClientRect(), half = isHalf(), first = !root.hasAttribute("data-cpw-listswide");
    if (first) {
      root.dataset.cpwListsTop = String(Math.max(0, Math.round(rr0.top || tr0.top)));
      root.dataset.cpwListsHeight = String(Math.max(200, Math.round(rr0.height || tr0.height)));
      setStyleIfChanged(root, "--cpw-top", "0px", ""); setStyleIfChanged(root, "--cpw-bottom", "0px", "");
      setStyleIfChanged(root, "--cpw-lists-height", root.dataset.cpwListsHeight + "px", "");
      setStyleIfChanged(root, "--cpw-left", "0px", ""); setStyleIfChanged(root, "--cpw-pad", "0px", "");
      setStyleIfChanged(root, "--cpw-bg", bgOf(root), ""); root.setAttribute("data-cpw-wide", ""); root.setAttribute("data-cpw-listswide", "");
      const probe = root.getBoundingClientRect(); root.dataset.cpwListsOriginX = String(Math.round(probe.left)); root.dataset.cpwListsOriginY = String(Math.round(probe.top));
    }
    if (!root.hasAttribute("data-cpw-wide")) root.setAttribute("data-cpw-wide", "");
    if (!root.hasAttribute("data-cpw-listswide")) root.setAttribute("data-cpw-listswide", "");
    if (target !== root && !target.hasAttribute("data-cpw-listsframe")) target.setAttribute("data-cpw-listsframe", "");
    const pp = half ? (dragPct != null ? dragPct : clampPane(S.panePct)) : 100, desiredLeft = half ? window.innerWidth * (100 - pp) / 100 : 0;
    const ox = Number(root.dataset.cpwListsOriginX) || 0, oy = Number(root.dataset.cpwListsOriginY) || 0, desiredTop = Number(root.dataset.cpwListsTop) || 0;
    setStyleIfChanged(root, "--cpw-left", Math.round(desiredLeft - ox) + "px", "");
    setStyleIfChanged(root, "--cpw-top", Math.round(desiredTop - oy) + "px", "");
    setStyleIfChanged(root, "--cpw-lists-height", (Number(root.dataset.cpwListsHeight) || Math.round(rr0.height)) + "px", "");
    setStyleIfChanged(root, "--cpw-pad", "0px", "");
    listsStackApply(root);
    const rr = root.getBoundingClientRect(), tr = target.getBoundingClientRect();
    const unsafe = rr.width < 240 || rr.height < 200 || tr.width < 220 || tr.height < 180 || Math.abs(tr.width - rr.width) > 80;
    const info = { mode: half ? "half" : "full", pane: Math.round(rr.width) + "x" + Math.round(rr.height) + "@" + Math.round(rr.left) + "," + Math.round(rr.top), frame: Math.round(tr.width) + "x" + Math.round(tr.height) + "@" + Math.round(tr.left) + "," + Math.round(tr.top), expected: Math.round(rr.width), actual: Math.round(tr.width), dragProtected: Date.now() < listsDragUntil, origin: { x: ox, y: oy }, safe: !unsafe, fallback: unsafe ? "standard-pane" : null, stack: listsStack.map((x) => ({ tag: x.el.tagName, id: x.el.id, cls: String(x.el.className || "").slice(0, 60), zIndex: getComputedStyle(x.el).zIndex })) };
    if (unsafe) {
      listsBlocked.add(target);
      listsUnwide(root);
      root.removeAttribute("data-cpw-wide");
      listsWideInfo = info;
      hideHandles();
      return;
    }
    listsWideInfo = info;
    if (half) placeHandles(root, null, pp); else placeHandles(root, 100);
  }
  function listsUnwide(root) {
    (root ? [root] : [...document.querySelectorAll("[data-cpw-listswide]")]).forEach((x) => x && x.removeAttribute("data-cpw-listswide"));
    document.querySelectorAll("[data-cpw-listsframe]").forEach((x) => x.removeAttribute("data-cpw-listsframe"));
    for (const x of listsStack) if (x.el && x.el.isConnected) { if (x.z) x.el.style.setProperty("z-index", x.z, x.zp); else x.el.style.removeProperty("z-index"); }
    if (root) ["cpwListsTop", "cpwListsHeight", "cpwListsOriginX", "cpwListsOriginY"].forEach((k) => delete root.dataset[k]);
    listsStack = []; listsWideInfo = null;
  }
  function wide(root, target) {
    if (target && isListsFrame(target) && isListsHost()) { listsWide(root, target); return; }
    // SharePoint/OneDrive の通常ペインは、標準ダイアログとの重なり順を変えない。
    if (PRODUCT === "sharepoint") root.setAttribute("data-cpw-noz", ""); else root.removeAttribute("data-cpw-noz");
    if (!root.hasAttribute("data-cpw-wide")) {
      const r = root.getBoundingClientRect();
      setStyleIfChanged(root, "--cpw-top", Math.max(0, r.top) + "px", "");
      setStyleIfChanged(root, "--cpw-bottom", Math.max(0, window.innerHeight - r.bottom) + "px", "");
      setStyleIfChanged(root, "--cpw-bg", bgOf(root), "");
      root.setAttribute("data-cpw-wide", "");
    }
    if (isHalf()) {
      // 画面の右側に、panePct% の幅で表示する（左側はシートなどがそのまま見える）
      const pp = dragPct != null ? dragPct : clampPane(S.panePct);
      setStyleIfChanged(root, "--cpw-left", (100 - pp) + "vw", "");
      setStyleIfChanged(root, "--cpw-pad", "0px", "");
      placeHandles(root, null, pp);
      return;
    }
    setStyleIfChanged(root, "--cpw-left", "0px", "");
    const pct = dragPct != null ? dragPct : clampPct(S.widthPct);
    setStyleIfChanged(root, "--cpw-pad", ((100 - pct) / 2) + "vw", "");
    placeHandles(root, pct);
  }
  const isHalf = () => S.paneMode === "half";
  const clampPane = (v) => Math.min(90, Math.max(25, Math.round(Number(v) || 50)));
  // ---- OneNote:Copilot の枠そのものを広げる ----
  let oneNoteWideInfo = null, oneNoteOrigin = null, oneNoteBg = "#ffffff";
  function oneNoteCopilotFrame() {
    let best = null;
    for (const f of document.querySelectorAll("iframe")) {
      if (!isCopilotIframe(f) || isOneNoteLearningToolsIframe(f)) continue;
      if (!f.hasAttribute("data-cpw-onwide") && !shown(f)) continue;
      best = f;
    }
    return best;
  }
  function oneNoteWide(f) {
    // 右半分の表示:画面の右から panePct%。全幅の表示:中央に widthPct%
    const half = isHalf();
    const pp = half ? (dragPct != null ? dragPct : clampPane(S.panePct)) : (dragPct != null ? dragPct : clampPct(S.widthPct));
    if (!f.hasAttribute("data-cpw-onwide")) {
      const r = f.getBoundingClientRect();
      f.dataset.cpwOnTop = Math.max(0, Math.round(r.top));
      f.dataset.cpwOnBottom = Math.max(0, Math.round(window.innerHeight - r.bottom));
      // 固定位置の基準(親に transform などがあると、画面の左上からずれる)を、いったん 0,0 に置いて測る
      f.style.setProperty("--cpw-onl", "0px"); f.style.setProperty("--cpw-ont", "0px");
      f.style.setProperty("--cpw-onw", Math.round(r.width) + "px"); f.style.setProperty("--cpw-onh", Math.round(r.height) + "px");
      f.setAttribute("data-cpw-onwide", "");
      const o = f.getBoundingClientRect(); oneNoteOrigin = { x: Math.round(o.left), y: Math.round(o.top) };
    }
    const o = oneNoteOrigin || { x: 0, y: 0 };
    const W = window.innerWidth, wpx = W * pp / 100, left = half ? W - wpx : (W - wpx) / 2;
    const top = Number(f.dataset.cpwOnTop) || 0, bottom = Number(f.dataset.cpwOnBottom) || 0;
    f.style.setProperty("--cpw-onl", Math.round(left - o.x) + "px");
    f.style.setProperty("--cpw-ont", Math.round(top - o.y) + "px");
    f.style.setProperty("--cpw-onw", Math.round(wpx) + "px");
    f.style.setProperty("--cpw-onh", Math.max(200, Math.round(window.innerHeight - top - bottom)) + "px");
    document.querySelectorAll("iframe").forEach((x) => { if (isOneNoteLearningToolsIframe(x)) x.setAttribute("data-cpw-lthide", ""); });
    const r = f.getBoundingClientRect();
    oneNoteWideInfo = { mode: half ? "half" : "full", want: Math.round(wpx), got: Math.round(r.width), left: Math.round(r.left), origin: o };
    // 全幅の表示:左右の余白を、Copilot と同じ背景色で覆う(ほかの Office と同じ見た目。OneNote のページが左右に見えないように)
    let bd = document.getElementById("cpw-onbackdrop");
    if (!half) {
      // Copilot の枠の、すぐ前に置く(同じ重なりの階層にして、Copilot の枠の下に敷く)。位置は、枠と同じ基準で計算する
      if (!bd) { bd = document.createElement("div"); bd.id = "cpw-onbackdrop"; }
      if (bd.nextSibling !== f) f.parentNode.insertBefore(bd, f);
      // 背景板は見た目だけの要素。OneNote のホスト側の重なり順が変わっても、
      // 入力欄やナビゲーションのマウス操作を横取りしないよう click-through にする。
      bd.style.cssText = "position:fixed;left:" + Math.round(-o.x) + "px;width:" + W + "px;top:" + Math.round(top - o.y) + "px;height:" + Math.max(200, Math.round(window.innerHeight - top - bottom)) + "px;z-index:2147482999;background:" + oneNoteBg + ";pointer-events:none;";
    } else if (bd) bd.remove();
    if (half) placeHandles(f, null, pp); else placeHandles(f, pp);
  }
  function oneNoteUnwide() {
    document.querySelectorAll("[data-cpw-onwide]").forEach((f) => f.removeAttribute("data-cpw-onwide"));
    document.getElementById("cpw-onbackdrop")?.remove();
    oneNoteOrigin = null;
  }
  function unwide(root) {
    if (root && root.hasAttribute("data-cpw-listswide")) listsUnwide(root);
    root.removeAttribute("data-cpw-wide");
    root.removeAttribute("data-cpw-noz");
    document.querySelectorAll("[data-cpw-lthide]").forEach((f) => f.removeAttribute("data-cpw-lthide"));
    hideHandles();
  }

  // ================= 左右の端をドラッグして幅を変える =================
  let handles = null, dragPct = null;
  function makeHandles() {
    if (handles && handles[0].isConnected) return;
    handles = ["left", "right"].map((side) => {
      const h = document.createElement("div");
      h.className = "cpw-handle";
      h.dataset.side = side;
      h.title = "ドラッグで幅を変えます（ダブルクリックで 50% に戻ります）";
      h.addEventListener("mousedown", startDrag);
      h.addEventListener("dblclick", () => savePatch(isHalf() ? { panePct: 50 } : { widthPct: 50 }));
      document.body.appendChild(h);
      return h;
    });
  }
  function placeHandles(root, pct, panePct) {
    makeHandles();
    // ファイル選択ダイアログが開いている間は、拡張機能のドラッグつまみも前に置かない。
    // ペイン本体の幅は保ち、標準ダイアログを必ず最前面のままにする。
    if (filePickerShown()) { hideHandles(); return; }
    const r = root.getBoundingClientRect();
    if (panePct != null) {
      // 右半分の表示では、Copilot の左端だけをつまみにする
      const x = window.innerWidth * (100 - panePct) / 100;
      for (const h of handles) {
        h.style.display = h.dataset.side === "left" ? "block" : "none";
        h.style.top = r.top + "px"; h.style.height = r.height + "px";
        h.style.left = Math.max(0, x - 5) + "px";
        h.title = "ドラッグで Copilot の幅を変えます（ダブルクリックで画面の半分に戻ります）";
      }
      return;
    }
    const padPx = window.innerWidth * (100 - pct) / 200;
    for (const h of handles) {
      h.title = "ドラッグで幅を変えます（ダブルクリックで 50% に戻ります）";
      h.style.display = "block";
      h.style.top = r.top + "px";
      h.style.height = r.height + "px";
      const x = h.dataset.side === "left" ? padPx : window.innerWidth - padPx;
      h.style.left = Math.min(window.innerWidth - 10, Math.max(0, x - 5)) + "px";
    }
  }
  function hideHandles() { if (handles) handles.forEach((h) => (h.style.display = "none")); }
  function startDrag(e) {
    e.preventDefault();
    const root = document.querySelector("[data-cpw-pane]");
    const oneNoteFrame = PRODUCT === "onenote" ? oneNoteCopilotFrame() : null;
    if (!root && !oneNoteFrame) return;
    const target = root && (root.querySelector("iframe[data-cpw-listsframe]") || (isListsFrame(root) ? root : null));
    const shield = document.createElement("div");
    shield.className = "cpw-shield";
    shield.setAttribute("data-cpw-drag-active", "1");
    document.body.appendChild(shield);
    paneDragging = true;
    const half = isHalf();
    const move = (ev) => {
      if (half) {
        dragPct = clampPane((window.innerWidth - ev.clientX) / window.innerWidth * 100);
        if (oneNoteFrame) oneNoteWide(oneNoteFrame); else wide(root, target);
        shield.textContent = "Copilot の幅 " + dragPct + "%";
        return;
      }
      const dist = Math.abs(ev.clientX - window.innerWidth / 2);
      dragPct = clampPct((dist * 2 / window.innerWidth) * 100);
      if (oneNoteFrame) oneNoteWide(oneNoteFrame); else wide(root, target);
      shield.textContent = dragPct + "%";
    };
    let finished = false;
    const up = () => {
      if (finished) return; finished = true;
      window.removeEventListener("mousemove", move, true);
      window.removeEventListener("mouseup", up, true);
      window.removeEventListener("blur", up, true);
      shield.remove();
      if (dragPct != null) {
        if (half) { S.panePct = dragPct; savePatch({ panePct: dragPct }); }
        else { S.widthPct = dragPct; savePatch({ widthPct: dragPct }); }
      }
      dragPct = null; paneDragging = false; listsDragUntil = Date.now() + 1000;
    };
    window.addEventListener("mousemove", move, true);
    window.addEventListener("mouseup", up, true);
    // iframe 外でボタンを離すと、この document に mouseup が戻らないことがある。
    // blur でも必ず片付け、全画面 shield が残って Tab だけ効く状態を防ぐ。
    window.addEventListener("blur", up, true);
  }

  // ================= 閉じたときに元へ戻す =================
  let suppressUntil = 0;
  function release() {
    const root = document.querySelector("[data-cpw-pane]");
    if (root) { unwide(root); root.removeAttribute("data-cpw-pane"); }
    if (PRODUCT === "onenote") oneNoteUnwide();
    hideHandles();
    document.querySelectorAll("[data-cpw-chain]").forEach((n) => n.removeAttribute("data-cpw-chain"));
    suppressUntil = Date.now() + 600;
  }
  function notifyClosed() {
    let w = window;
    while (w !== w.parent) { w = w.parent; try { w.postMessage({ __cpw: "closed" }, "*"); } catch (_) {} }
  }
  const CLOSE_RE = /閉じる|close|dismiss/i;
  window.addEventListener("click", (e) => {
    const path = e.composedPath ? e.composedPath() : [e.target];
    const btn = path.find((n) => n && n.nodeType === 1 && (n.tagName === "BUTTON" || n.getAttribute("role") === "button"));
    if (!btn || btn.classList.contains("cpw-pinbtn") || btn.closest("[data-cpw-drawer],#cpw-extra,#cpw-fmenu")) return;
    // 設定画面などの小さな画面の × は対象外
    if (btn.closest("[role='dialog'],[role='alertdialog'],[aria-modal='true']")) return;
    const lab = [btn.getAttribute("aria-label"), btn.getAttribute("title"), btn.getAttribute("data-automation-id"), btn.id].join(" ");
    if (!CLOSE_RE.test(lab) || /ナビゲーション|navigation|menu|メニュー|履歴|history/i.test(lab)) return;
    if (isCopilotFrame) {
      if (btn.id === "sessionPaneCloseButton" || /copilot/i.test(lab)) notifyClosed();
      return;
    }
    if (btn.closest("[data-cpw-pane]")) release();
  }, true);

  function paneStillOpen(root, target) {
    if (!root.isConnected || !target.isConnected) return false;
    if (!shown(target) && !(isListsFrame(target) && root.getBoundingClientRect().height >= 250)) return false;
    // ほかの作業ウィンドウに切り替わったら、Copilot は閉じた扱いにする
    if (target.tagName === "IFRAME" && otherPaneShown(root)) return false;
    if (target.tagName === "IFRAME" && PRODUCT !== "sharepoint" && (!target.src || target.src === "about:blank")) return false;
    if (target.tagName !== "IFRAME" &&
        !root.querySelector("iframe,textarea,[contenteditable='true'],[role='textbox']") &&
        !COPILOT_RE.test((root.innerText || "").slice(0, 2000))) return false;
    return true;
  }

  // 旧版で mouseup を iframe 外へ逃したタブには、全画面のドラッグ shield が
  // DOM に残っていることがある。キーボードフォーカスは動くのにクリックだけ届かない
  // という状態になるため、現在ドラッグ中でない shield だけを安全に除去する。
  function cleanupStalePointerShields() {
    if (paneDragging || dragging) return 0;
    const stale = [...document.querySelectorAll(".cpw-shield,.cpw-dshield")];
    stale.forEach((el) => el.remove());
    return stale.length;
  }

  // Copilot のページだと知らせるのは、Copilot の iframe だけにする
  // （同じ場所にある「テンプレートの管理」などの別のページには知らせない）
  function tellCopilotFrames(root, target) {
    const frames = target.tagName === "IFRAME" ? [target]
      : [...target.querySelectorAll("iframe")].filter((f) => COPILOT_RE.test(labelOf(f)));
    for (const f of frames) {
      try { f.contentWindow && f.contentWindow.postMessage({ __cpw: "copilot-frame", product: officeProduct(), lists: isListsFrame(f) }, "*"); } catch (_) {}
    }
  }

  function scan() {
    cleanupStalePointerShields();
    // 新しい OneNote は Copilot DOM を onenoteframe.aspx 自身へ描画する。外側の Office
    // ペインと誤認すると AppForOfficePanel1 へ幅・履歴用の印を付けてしまうため、専用 editor を
    // 実際に確認した時点で内側 Copilot frame として昇格し、誤って付けた印を戻す。
    if (!isCopilotFrame && oneNoteCopilotDocument()) {
      const mistaken = document.querySelector("[data-cpw-pane]");
      if (mistaken) { unwide(mistaken); mistaken.removeAttribute("data-cpw-pane"); }
      oneNoteUnwide();
      isCopilotFrame = true;
    }
    if (isCopilotFrame) { propagateFlag(); return; }
    if (Date.now() < suppressUntil) return;
    if (!isTop && Date.now() - loadedAt < 5000) return;
    if (!officeProduct()) return;
    ensureStyle();

    let root = document.querySelector("[data-cpw-pane]");
    let target = null;
    if (root && root.isConnected) {
      target = root.querySelector("[data-cpw-chain]:not(:has([data-cpw-chain]))") || root;
      if (!paneStillOpen(root, target) || spoFlyout(target)) { release(); return; }
    } else {
      target = findTarget();
      if (!target) return;
      root = markPane(target);
      if (target.tagName === "IFRAME" && otherPaneShown(root)) { release(); return; }
    }
    // OneNote:Copilot の枠(iframe)は、作業ウィンドウの箱の中ではなく、OneNote が別に重ねて置いている。
    // 箱を広げても Copilot の枠はついてこない(学習ツールの枠だけが広がって、かぶる)。
    // そこで OneNote では、箱は広げず、Copilot の枠そのものを、画面の右側に広げる。学習ツールの枠は、広げている間だけ隠す
    if (PRODUCT === "onenote") {
      unwide(root);
      const cf = oneNoteCopilotFrame();
      if (S.wide && cf) oneNoteWide(cf); else oneNoteUnwide();
    } else if (S.wide) wide(root, target); else unwide(root);
    tellCopilotFrames(root, target);
  }

  setInterval(scan, 5000);
  // 画面の部品が増減したら、すぐに確かめる（待ち時間を短くするため）
  let scanQueued = false;
  const queueScan = () => {
    if (scanQueued || isCopilotFrame) return;
    scanQueued = true;
    setTimeout(() => { scanQueued = false; scan(); }, 120);
  };
  const startObserver = () => {
    if (!document.body) return setTimeout(startObserver, 200);
    const opt = { childList: true, subtree: true };
    // FileBrowser シェルだけは、標準の「アイテムを選択」が同じ要素の class/style 切替で開く版も監視する。
    // ほかの製品では従来どおり childList だけにして、不要な監視を増やさない。
    if (FILE_BROWSER_FRAME) Object.assign(opt, { attributes: true, attributeFilter: ["class", "style", "aria-hidden", "aria-modal"] });
    new MutationObserver(queueScan).observe(document.body, opt);
  };
  if (officeProduct()) startObserver();
  window.addEventListener("resize", () => {
    listsBlocked = new WeakSet();
    const root = document.querySelector("[data-cpw-pane]");
    if (root) { if (!root.hasAttribute("data-cpw-listswide")) unwide(root); requestAnimationFrame(scan); }
  });

  // ================= Copilot フレームの判定 =================
  window.addEventListener("message", (e) => {
    if (!e.data) return;
    if (e.data.__cpw === "frame-bg") {
      const f = document.querySelector("iframe[data-cpw-onwide]");
      if (f && e.source === f.contentWindow && typeof e.data.bg === "string" && /^rgba?\([\d.,\s]+\)$/.test(e.data.bg)) {
        oneNoteBg = e.data.bg; const b = document.getElementById("cpw-onbackdrop"); if (b) b.style.background = oneNoteBg;
      }
      return;
    }
    if (e.data.__cpw === "closed") { if (document.querySelector("[data-cpw-pane]")) release(); return; }
    if (e.source === window.parent && e.data.__cpw === "copilot-frame") {
      if (!isCopilotFrame && !looksLikeCopilotPage()) return;
      const first = !isCopilotFrame;
      isCopilotFrame = true;
      if (e.data.lists) document.documentElement.setAttribute("data-cpw-listsframe", "");
      else document.documentElement.removeAttribute("data-cpw-listsframe");
      if (e.data.product) setProduct(e.data.product, "parent");
      else loadLists();
      if (first) { propagateFlag(); tick(); }
    }
  });
  function looksLikeCopilotPage() {
    if (document.querySelector(".fai-CopilotProvider,#sessionPaneCloseButton,[class*='fai-Copilot']")) return true;
    // OneNote の Copilot は resources.office.net の専用 iframe で、従来の
    // sessionPaneCloseButton / CopilotProvider を持たない。URL と会話専用の
    // 入力欄を両方確認し、学習ツールやノート本文を対象にしない。
    try {
      const u = new URL(location.href);
      return oneNoteCopilotDocument();
    } catch (_) { return false; }
  }
  function propagateFlag() {
    // OneNote:親の画面が、全幅表示の左右の余白を、Copilot と同じ背景色で塗れるように、背景色を知らせる
    try {
      if (PRODUCT === "onenote" && window.parent !== window) {
        let bg = "";
        for (const el of [document.querySelector(".fai-CopilotProvider,.fui-FluentProvider"), document.body, document.documentElement]) {
          if (!el) continue; const c = getComputedStyle(el).backgroundColor;
          if (c && c !== "transparent" && !/rgba\(.*,\s*0\)$/.test(c)) { bg = c; break; }
        }
        if (bg) window.parent.postMessage({ __cpw: "frame-bg", bg }, "*");
      }
    } catch (_) {}
    for (const f of document.querySelectorAll("iframe")) {
      try { f.contentWindow && f.contentWindow.postMessage({ __cpw: "copilot-frame", product: PRODUCT, lists: document.documentElement.hasAttribute("data-cpw-listsframe") }, "*"); } catch (_) {}
    }
  }
  const inCopilotArea = (el) => isCopilotFrame || !!(el && el.closest && el.closest("[data-cpw-pane]"));

  // ================= Enter で改行、Ctrl+Enter で送信 =================
  function isEditable(el) {
    if (!el || el.nodeType !== 1) return false;
    if (el.tagName === "TEXTAREA" || el.isContentEditable) return true;
    return el.getAttribute("role") === "textbox" || el.getAttribute("role") === "combobox" && el.isContentEditable;
  }
  function isOneNoteComposer(el) {
    if (!el || el.nodeType !== 1) return false;
    if (el.id === "m365-chat-editor-target-element") return true;
    const label = [el.getAttribute("aria-label"), el.getAttribute("data-placeholder"), el.getAttribute("placeholder")].join(" ");
    return /Copilot|メッセージを送る|send a message/i.test(label) && !!findSendButton(el);
  }
  function insertNewline(t) {
    if (t.tagName === "TEXTAREA") {
      t.focus();
      if (!document.execCommand("insertText", false, "\n")) {
        t.setRangeText("\n", t.selectionStart, t.selectionEnd, "end");
        t.dispatchEvent(new InputEvent("input", { bubbles: true, inputType: "insertLineBreak" }));
      }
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
  function findSendButton(t) {
    const re = /送信|send|submit/i;
    let n = t;
    for (let i = 0; i < 10 && n; i++, n = n.parentElement) {
      for (const b of n.querySelectorAll("button,[role='button']")) {
        const lab = [b.getAttribute("aria-label"), b.getAttribute("title"), b.getAttribute("type") === "submit" ? "submit" : "", b.textContent].join(" ");
        if (re.test(lab)) return b;
      }
    }
    return null;
  }
  function send(t) {
    const b = findSendButton(t);
    if (b && !b.disabled && b.getAttribute("aria-disabled") !== "true") { b.click(); return; }
    const ev = new KeyboardEvent("keydown", { key: "Enter", code: "Enter", keyCode: 13, which: 13, bubbles: true, cancelable: true, composed: true });
    Object.defineProperty(ev, "__cpwPass", { value: true });
    t.dispatchEvent(ev);
  }
  let swallowKeyup = false;
  window.addEventListener("keydown", (e) => {
    if (e.key !== "Enter" || e.__cpwPass || !S.enterNewline) return;
    if (e.isComposing || e.keyCode === 229) return; // 日本語の変換確定は邪魔しない
    const t = (e.composedPath && e.composedPath()[0]) || e.target;
    if (!isEditable(t) || !inCopilotArea(t)) return;
    if (PRODUCT === "onenote" && !isOneNoteComposer(t)) return;
    if (SPO_FRAME && !(t.closest && t.closest("#copilot-chat-input,[data-cluster='chat-input.root']"))) return;
    if (t.closest && (t.closest("#cpw-extra,#cpw-fmenu") || (PRODUCT !== "onenote" && !SPO_FRAME && t.closest("[role='dialog']")))) return;
    const ctrl = e.ctrlKey || e.metaKey;
    if (!ctrl && !e.shiftKey && !e.altKey) {
      e.preventDefault(); e.stopImmediatePropagation(); swallowKeyup = true;
      insertNewline(t);
    } else if (ctrl && !e.shiftKey && !e.altKey && S.ctrlEnterSend) {
      e.preventDefault(); e.stopImmediatePropagation(); swallowKeyup = true;
      send(t);
    }
  }, true);
  window.addEventListener("keyup", (e) => {
    if (e.key === "Enter" && swallowKeyup) { swallowKeyup = false; e.stopImmediatePropagation(); }
  }, true);

  // ================= 左のナビゲーション（チャット履歴）を探す =================
  const NEWCHAT_RE = /^[+＋⊕\s]*(新しいチャット|new chat)$/i;
  const HEADING_RE = /(内のチャット|^チャット$|^最近のチャット$|chats? in |^chats$|^recent( chats)?$)/i;
  function scopeRoot() {
    if (isCopilotFrame) return document.body;
    return document.querySelector("[data-cpw-pane]");
  }
  function visible(el) {
    const r = el.getBoundingClientRect();
    return r.width > 0 && r.height > 0;
  }
  function findNewChat(root) {
    let best = null, bestLen = 1e9;
    for (const el of root.querySelectorAll("button,[role='button'],a,[role='menuitem'],[role='link'],[role='option'],div,span")) {
      if (el.closest(".cpw-dhandle,#cpw-extra,#cpw-fmenu")) continue;
      const t = (el.textContent || "").trim();
      if (t.length > 20 || !NEWCHAT_RE.test(t) || !visible(el)) continue;
      const btn = el.closest("button,[role='button'],a,[role='menuitem'],[role='link'],[role='option']") || el;
      const len = (btn.textContent || "").length;
      if (len < bestLen || (len === bestLen && btn.contains(best))) { best = btn; bestLen = len; }
    }
    return best;
  }
  function findDrawer() {
    const root = scopeRoot();
    if (!root) return null;
    const semantic = [...root.querySelectorAll(
      ".fai-CopilotNavDrawer,[aria-label='チャット履歴'],[aria-label='Chat history'],[aria-label*='チャット履歴'],[aria-label*='Chat history']"
    )].filter(visible).sort((a, b) => {
      const ar = a.getBoundingClientRect(), br = b.getBoundingClientRect();
      return br.width * br.height - ar.width * ar.height;
    })[0];
    if (semantic) return promoteDrawerForHistory(semantic, root);
    const nc = findNewChat(root);
    if (!nc) return null;
    const vh = window.innerHeight;
    let drawer = null;
    for (let n = nc.parentElement; n && n !== document.body && n !== document.documentElement; n = n.parentElement) {
      if (root !== document.body && !root.contains(n)) break;
      const r = n.getBoundingClientRect();
      if (r.height >= Math.min(vh * 0.5, 300)) drawer = n;
      if (n.matches("[role='dialog'],.fai-CopilotNavDrawer")) break;
    }
    return promoteDrawerForHistory(drawer, root);
  }
  function findHeading(drawer) {
    if (!drawer) return null;
    let best = null;
    for (const el of drawer.querySelectorAll("*")) {
      if (el.children.length > 2) continue;
      const t = (el.textContent || "").trim();
      if (t.length > 30 || !HEADING_RE.test(t) || !visible(el)) continue;
      if (el.closest("button,a,[role='button'],#cpw-extra,#cpw-fmenu")) continue;
      if (!best || best.contains(el)) best = el;
    }
    return best;
  }
  const OFFICE_HISTORY_GRID_SEL = "[role='group'] div[role='grid'].fui-List,[role='group'] [role='grid'],div[role='grid'].fui-List";
  function officeHistoryGrid(root, heading) {
    if (!root) return null;
    const all = [...root.querySelectorAll(OFFICE_HISTORY_GRID_SEL)].filter((g) => {
      const r = g.getBoundingClientRect(), cs = getComputedStyle(g);
      // 上部スタックに押し出されて高さ 0 になった grid も、修復対象から落とさない。
      return r.width > 0 && cs.display !== "none" && cs.visibility !== "hidden";
    });
    if (!all.length) return null;
    const after = heading ? all.filter((g) => heading.compareDocumentPosition(g) & Node.DOCUMENT_POSITION_FOLLOWING) : all;
    const candidates = after.length ? after : all;
    if (!heading) return candidates[0];
    const hr = heading.getBoundingClientRect();
    return candidates.sort((a, b) => {
      const ar = a.getBoundingClientRect(), br = b.getBoundingClientRect();
      return Math.abs(ar.left - hr.left) - Math.abs(br.left - hr.left) || Math.abs(ar.top - hr.bottom) - Math.abs(br.top - hr.bottom);
    })[0];
  }
  function commonElement(a, b) {
    if (!a || !b) return null;
    const seen = new Set();
    for (let n = a; n && n.nodeType === 1; n = n.parentElement) seen.add(n);
    for (let n = b; n && n.nodeType === 1; n = n.parentElement) if (seen.has(n)) return n;
    return null;
  }
  // Office の一部ビルドでは、aria-label=チャット履歴の要素が上部操作スタックだけを囲み、
  // 実際の履歴 grid はその直後の兄弟にある。上部だけを drawer と誤認すると、高さ補正も履歴行装飾も届かない。
  function promoteDrawerForHistory(drawer, root) {
    if (!drawer) return null;
    const heading = findHeading(drawer);
    if (!heading || officeHistoryGrid(drawer, heading)) return drawer;
    const grid = officeHistoryGrid(root, heading);
    const common = commonElement(drawer, grid);
    if (!common || common === document.body || common === document.documentElement) return drawer;
    const dr = drawer.getBoundingClientRect(), cr = common.getBoundingClientRect();
    // 画面全体の Provider まで昇格させず、同じサイドパネル幅の共通祖先だけを採用する。
    if (cr.width <= 0 || cr.height <= 0 || cr.width > dr.width + 24) return drawer;
    return common;
  }

  // ================= ナビゲーションの幅をドラッグで変える =================
  function drawerCss() {
    if (document.getElementById("cpw-drawer-style")) return;
    const st = document.createElement("style");
    st.id = "cpw-drawer-style";
    st.textContent = `
      [data-cpw-drawer][data-cpw-dw]{
        width:var(--cpw-dw) !important; min-width:var(--cpw-dw) !important; max-width:none !important;
        flex-basis:var(--cpw-dw) !important; flex-shrink:0 !important;
      }
      [data-cpw-drawer][data-cpw-dw] [data-cpw-dfill]{
        width:100% !important; min-width:0 !important; max-width:none !important;
      }
      /* Office の履歴一覧では、見出しより上のスタックへホスト側の height:100% が残る版がある。
         #cpw-extra・見出し・実在する role=grid の関係を実行時に確認できた経路だけを縮める。 */
      [data-cpw-history-shell]{ min-height:0 !important; }
      [data-cpw-history-shell] > [data-cpw-history-head],
      [data-cpw-history-head-path]{
        height:auto !important; min-height:0 !important; max-height:none !important; flex:0 0 auto !important;
      }
      [data-cpw-history-list]{ min-height:160px !important; flex:1 1 160px !important; }
      [data-cpw-drawer] [data-cpw-item]{ width:100% !important; max-width:none !important; min-width:0 !important; box-sizing:border-box !important; }
      .cpw-dhandle{
        position:fixed; width:8px; cursor:ew-resize; z-index:2147483600; display:none;
        background:transparent; transition:background .15s;
      }
      .cpw-dhandle::after{
        content:""; position:absolute; left:3px; top:50%; width:2px; height:36px; margin-top:-18px;
        border-radius:2px; background:rgba(0,0,0,.18);
      }
      .cpw-dhandle:hover,.cpw-dhandle.on{ background:rgba(16,124,65,.30); }
      .cpw-dshield{
        position:fixed; inset:0; z-index:2147483601; cursor:ew-resize; user-select:none;
        display:flex; align-items:center; justify-content:center;
        font:600 18px "Segoe UI",sans-serif; color:#107c41; pointer-events:none;
      }`;
    (document.head || document.documentElement).appendChild(st);
  }
  function markFill(drawer) {
    if (drawer.hasAttribute("data-cpw-dfill-done")) return;
    const w = drawer.getBoundingClientRect().width;
    // OneNote などは、ドロワーが開くときに幅が 0 から広がる。その途中の幅で測ると、アイコンのような小さな部品まで
    // 「ドロワーと同じ幅」と見なして幅 100% を付けてしまい、横に伸びる。開き終わる(十分な幅になる)まで、印は付けない
    if (w < 200) return;
    const heading = findHeading(drawer), grid = officeHistoryGrid(scopeRoot(), heading);
    for (const el of drawer.querySelectorAll("*")) {
      if (el.closest("#cpw-extra,#cpw-fmenu")) continue;
      // 幅合わせ用の印を、操作類＋見出しだけの縦 100% スタックへ付けない。
      // このスタックは Office 側の flex/height:100% と組み合わさると grid を画面下へ押し出す。
      if (heading && el.contains(heading) && (!grid || !el.contains(grid))) { el.removeAttribute("data-cpw-dfill"); continue; }
      const r = el.getBoundingClientRect();
      if (r.width >= 100 && r.width >= w - 2 && r.width <= w + 2) el.setAttribute("data-cpw-dfill", "");
    }
    drawer.setAttribute("data-cpw-dfill-done", "");
  }
  function applyDrawerWidth() {
    const d = curDrawer;
    if (!d || !d.isConnected) return;
    if (drawerW) {
      markFill(d);
      d.style.setProperty("--cpw-dw", drawerW + "px");
      d.setAttribute("data-cpw-dw", "");
    } else {
      d.removeAttribute("data-cpw-dw");
    }
    placeDrawerHandle();
  }
  function updateDrawerCompact() {
    const d = curDrawer;
    if (!d || !d.isConnected) return;
    const w = d.getBoundingClientRect().width;
    d.toggleAttribute("data-cpw-compact", w > 0 && w < 430);
  }
  function placeDrawerHandle() {
    if (!dHandle || !dHandle.isConnected) {
      dHandle = document.createElement("div");
      dHandle.className = "cpw-dhandle";
      dHandle.title = "ドラッグで一覧の幅を変えます（ダブルクリックで元の幅に戻ります）";
      dHandle.addEventListener("mousedown", startDrawerDrag);
      dHandle.addEventListener("dblclick", () => { drawerW = null; savePatch({ drawerW: null }); applyDrawerWidth(); });
      document.body.appendChild(dHandle);
    }
    const d = curDrawer;
    if (!d || !d.isConnected || !visible(d)) { dHandle.style.display = "none"; return; }
    const r = d.getBoundingClientRect();
    dHandle.style.display = "block";
    dHandle.style.left = (r.right - 4) + "px";
    dHandle.style.top = r.top + "px";
    dHandle.style.height = r.height + "px";
  }
  function startDrawerDrag(e) {
    e.preventDefault(); e.stopPropagation();
    const d = curDrawer;
    if (!d) return;
    dragging = true;
    dHandle.classList.add("on");
    const left = d.getBoundingClientRect().left;
    const shield = document.createElement("div");
    shield.className = "cpw-dshield";
    shield.setAttribute("data-cpw-drag-active", "1");
    shield.style.pointerEvents = "auto";
    document.body.appendChild(shield);
    const vw = document.documentElement.clientWidth || window.innerWidth;
    const move = (ev) => {
      drawerW = Math.round(Math.min(vw - 120, Math.max(140, ev.clientX - left)));
      applyDrawerWidth();
      shield.textContent = drawerW + "px";
    };
    let finished = false;
    const up = () => {
      if (finished) return; finished = true;
      window.removeEventListener("mousemove", move, true);
      window.removeEventListener("mouseup", up, true);
      window.removeEventListener("blur", up, true);
      shield.remove();
      dHandle.classList.remove("on");
      dragging = false;
      savePatch({ drawerW });
    };
    window.addEventListener("mousemove", move, true);
    window.addEventListener("mouseup", up, true);
    window.addEventListener("blur", up, true);
  }

  // ================= チャット履歴：ピン留め・フォルダー・絞り込み =================
  // ピン留めとフォルダーは製品ごとに分けて保存する（Excel は以前の版と同じ保存先）
  let PIN_KEY = null, FOLDER_KEY = null, SMART_KEY = null, listsReady = false, listToken = 0;
  let smarts = [];           // スマートフォルダー [{ id, name, words, open }]
  let pins = [];
  let folders = [];          // [{ id, name, open, items:[{title,nth}] }]
  let filterText = "";
  let lastItems = [];
  let historyOrganizerSuppressed = false;
  const historyOrganizerAllowed = () => !!PRODUCT && isCopilotFrame && !SPO_FRAME && !ONENOTE_INNER && PRODUCT !== "onenote";
  function suppressHistoryOrganizer() {
    if (historyOrganizerSuppressed && !document.getElementById("cpw-extra") && !document.querySelector(".cpw-acts,[data-cpw-hidden],[data-cpw-filtered],[data-cpw-history-head],[data-cpw-history-head-path],[data-cpw-history-list]")) return;
    historyOrganizerSuppressed = true;
    listToken++; listsReady = false; PIN_KEY = null; FOLDER_KEY = null; SMART_KEY = null;
    pins = []; folders = []; smarts = []; filterText = ""; lastItems = [];
    cleanupExcept([]); closeMenu();
    document.getElementById("cpw-extra")?.remove();
    document.querySelectorAll("[data-cpw-history-head],[data-cpw-history-head-path],[data-cpw-history-list]").forEach((el) => {
      el.removeAttribute("data-cpw-history-head"); el.removeAttribute("data-cpw-history-head-path"); el.removeAttribute("data-cpw-history-list");
    });
  }
  function loadLists() {
    // OneNote の専用 Copilot ペインは、標準の履歴をそのまま使う。履歴整理 UI は Office の
    // Excel/Word/PowerPoint だけに限定し、以前付けた印や非表示状態も必ず戻す。
    if (!historyOrganizerAllowed()) {
      if (ONENOTE_INNER || PRODUCT === "onenote") suppressHistoryOrganizer();
      return;
    }
    historyOrganizerSuppressed = false;
    const pk = PRODUCT === "excel" ? "cpwPins" : "cpwPins_" + PRODUCT;
    const fk = PRODUCT === "excel" ? "cpwFolders" : "cpwFolders_" + PRODUCT;
    const sk = PRODUCT === "excel" ? "cpwSmart" : "cpwSmart_" + PRODUCT;
    if (pk === PIN_KEY) return;
    // 製品が変わったら、前の製品の表示をいったん片付ける
    PIN_KEY = pk; FOLDER_KEY = fk; SMART_KEY = sk; listsReady = false;
    pins = []; folders = []; smarts = [];
    cleanupExcept([]);
    const old = document.getElementById("cpw-extra"); if (old) old.remove();
    closeMenu();
    const tok = ++listToken;
    chrome.storage.sync.get({ [pk]: [] }, (v) => {
      if (tok !== listToken) return;
      pins = v[pk] || [];
      chrome.storage.local.get({ [fk]: [], [sk]: [] }, (w) => {
        if (tok !== listToken) return;
        folders = w[fk] || [];
        smarts = w[sk] || [];
        listsReady = true;
        tick();
      });
    });
  }
  chrome.storage.onChanged.addListener((ch, area) => {
    if (!listsReady) return;
    if (area === "sync" && ch[PIN_KEY]) { pins = ch[PIN_KEY].newValue || []; tick(); }
    if (area === "local" && ch[FOLDER_KEY]) { folders = ch[FOLDER_KEY].newValue || []; tick(); }
    if (area === "local" && SMART_KEY && ch[SMART_KEY]) { smarts = ch[SMART_KEY].newValue || []; tick(); }
  });
  const savePins = () => { if (listsReady && PIN_KEY) chrome.storage.sync.set({ [PIN_KEY]: pins }); };
  const saveFolders = () => { if (listsReady && FOLDER_KEY) chrome.storage.local.set({ [FOLDER_KEY]: folders }); };
  const saveSmarts = () => { if (listsReady && SMART_KEY) chrome.storage.local.set({ [SMART_KEY]: smarts }); };
  // スマートフォルダーの条件：スペース区切りの語をすべて含む。先頭に「-」を付けた語は含まないもの
  function smartMatch(rule, title) {
    const t = (title || "").toLowerCase();
    const words = (rule.words || "").toLowerCase().split(/\s+/).filter(Boolean);
    if (!words.length) return false;
    return words.every((w) => (w.startsWith("-") && w.length > 1 ? !t.includes(w.slice(1)) : t.includes(w)));
  }
  const keyOf = (it) => it.title + "#" + it.nth;
  const isPinned = (it) => pins.some((p) => keyOf(p) === keyOf(it));
  const getF = (id) => folders.find((x) => x.id === id);
  const folderOf = (it) => folders.find((f) => f.items.some((x) => keyOf(x) === keyOf(it))) || null;
  const matchFilter = (title) => !filterText || title.toLowerCase().includes(filterText.toLowerCase());
  const cleanTitle = (el) => {
    const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    let n;
    while ((n = w.nextNode())) {
      if (n.parentElement && n.parentElement.closest(".cpw-acts,.cpw-pinbtn")) continue;
      const t = n.nodeValue.trim();
      if (t && !/^[\s.…⋯・📌📍×]*$/u.test(t)) return t;
    }
    return "";
  };

  // ---- アイコン（SVG） ----
  const PIN_PATH = "M10.6 1.6l3.8 3.8-1.3.7-2.5 2.5.3 2.9-1.4 1.4-2.6-2.6L3.3 13.9H2.1v-1.2l3.6-3.6-2.6-2.6 1.4-1.4 2.9.3 2.5-2.5z";
  const FOLDER_PATH = "M1.5 3.5h4.2l1.5 1.5h7.3v8h-13z";
  const svg = (inner) => `<svg viewBox="0 0 16 16" width="18" height="18" aria-hidden="true" style="display:block">${inner}</svg>`;
  const ICON_PIN_OUTLINE = svg(`<path d="${PIN_PATH}" fill="none" stroke="currentColor" stroke-width="1.45" stroke-linejoin="round"/>`);
  const ICON_PIN_FILLED  = svg(`<path d="${PIN_PATH}" fill="currentColor"/>`);
  const ICON_PIN_OFF     = svg(`<path d="${PIN_PATH}" fill="none" stroke="currentColor" stroke-width="1.45" stroke-linejoin="round"/><path d="M1.8 1.8l12.4 12.4" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/>`);
  const ICON_FOLDER      = svg(`<path d="${FOLDER_PATH}" fill="none" stroke="currentColor" stroke-width="1.45" stroke-linejoin="round"/>`);
  const ICON_FOLDER_ADD  = svg(`<path d="${FOLDER_PATH}" fill="none" stroke="currentColor" stroke-width="1.45" stroke-linejoin="round"/><path d="M8 7v4.5M5.75 9.25h4.5" stroke="currentColor" stroke-width="1.45" stroke-linecap="round"/>`);
  const ICON_FOLDER_OUT  = svg(`<path d="${FOLDER_PATH}" fill="none" stroke="currentColor" stroke-width="1.45" stroke-linejoin="round"/><path d="M5.75 9.25h4.5" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/>`);
  const ICON_CHEV_R      = svg(`<path d="M6 4l4 4-4 4" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/>`);
  const ICON_CHEV_D      = svg(`<path d="M4 6l4 4 4-4" fill="none" stroke="currentColor" stroke-width="1.7" stroke-linecap="round" stroke-linejoin="round"/>`);
  const ICON_EDIT        = svg(`<path d="M10.5 2.5l3 3-8 8H2.5v-3z" fill="none" stroke="currentColor" stroke-width="1.45" stroke-linejoin="round"/>`);
  const ICON_TRASH       = svg(`<path d="M3 4.5h10M6.5 4.5V3h3v1.5M4.5 4.5l.6 9h5.8l.6-9" fill="none" stroke="currentColor" stroke-width="1.45" stroke-linejoin="round"/>`);
  const ICON_SEARCH      = svg(`<circle cx="7" cy="7" r="4.3" fill="none" stroke="currentColor" stroke-width="1.5"/><path d="M10.2 10.2l3.6 3.6" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/>`);
  const ICON_CLEAR       = svg(`<path d="M4.5 4.5l7 7M11.5 4.5l-7 7" stroke="currentColor" stroke-width="1.7" stroke-linecap="round"/>`);

  function pinCss() {
    if (document.getElementById("cpw-pin-style")) return;
    const st = document.createElement("style");
    st.id = "cpw-pin-style";
    st.textContent = `
      [data-cpw-item]{ position:relative !important; }
      [data-cpw-hidden],[data-cpw-filtered]{ display:none !important; }
      .cpw-acts{ position:absolute; right:var(--cpw-pin-right, 36px); top:0; bottom:0; z-index:5;
        display:none; align-items:center; gap:2px; padding:0 4px 0 18px;
        background:linear-gradient(to right, rgba(0,0,0,0), var(--cpw-row-bg, #fafafa) 16px); }
      [data-cpw-item]:hover > .cpw-acts{ display:flex; }
      .cpw-pinbtn{ position:static; flex:0 0 auto; border:none; background:transparent; border-radius:4px;
        cursor:pointer; line-height:0; padding:4px; color:#616161; }
      .cpw-pinbtn:hover{ background:rgba(0,0,0,.08); color:#242424; }
      .cpw-pinbtn{ padding:3px !important; border-radius:6px !important; }
      .cpw-pinbtn svg{ width:20px !important; height:20px !important; }
      #cpw-extra .cpw-ib{ padding:3px !important; border-radius:6px !important; }
      #cpw-extra .cpw-ib svg, #cpw-extra .cpw-fh .cpw-chev svg, #cpw-extra .cpw-fh .cpw-ficon svg{ width:19px !important; height:19px !important; }
      #cpw-extra .cpw-h .cpw-ib svg{ width:19px !important; height:19px !important; }
      #cpw-extra .cpw-h .cpw-pinmark svg{ width:15px !important; height:15px !important; }
      #cpw-filter > svg{ width:16px; height:16px; flex:0 0 auto; }

      #cpw-extra{ display:block !important; box-sizing:border-box !important; width:100% !important;
        max-width:100% !important; min-width:0 !important; align-self:stretch !important; flex:0 1 auto !important;
        max-height:min(28vh,220px) !important; overflow-x:hidden !important; overflow-y:auto !important;
        overscroll-behavior:contain; scrollbar-gutter:stable; margin:2px 0 8px !important; padding:3px 0 6px;
        border-top:1px solid rgba(0,0,0,.15); border-bottom:1px solid rgba(0,0,0,.15); font-family:inherit; }
      #cpw-extra .cpw-sec + .cpw-sec{ border-top:1px solid rgba(0,0,0,.08); margin-top:4px; padding-top:2px; }
      #cpw-extra .cpw-h{ display:flex; align-items:center; gap:4px; font-size:11px; color:#666; padding:3px 8px 2px 12px; }
      #cpw-extra .cpw-h > span{ flex:1; }
      #cpw-extra .cpw-h svg{ width:12px; height:12px; }
      #cpw-extra .cpw-h .cpw-pinmark{ color:#0f6cbd; }
      #cpw-extra .cpw-p{ display:flex; align-items:center; gap:6px; padding:0 8px 0 var(--cpw-pl, 12px);
        min-height:var(--cpw-rh, 28px); font-size:var(--cpw-fs, 14px); font-family:var(--cpw-ff, inherit);
        font-weight:var(--cpw-fw, 400); line-height:1.25; color:var(--cpw-fc, inherit);
        border-radius:6px; cursor:pointer; white-space:nowrap; min-width:0; box-sizing:border-box; width:100%; }
      #cpw-extra .cpw-p:hover{ background:rgba(0,0,0,.06); }
      #cpw-extra .cpw-p > span{ display:block; overflow:hidden; text-overflow:ellipsis; flex:1 1 auto; min-width:0; }
      #cpw-extra .cpw-in .cpw-p{ padding-left:calc(var(--cpw-pl, 12px) + 22px); }
      #cpw-extra .cpw-ib{ flex:0 0 auto; border:none; background:none; cursor:pointer;
        line-height:0; padding:4px; border-radius:4px; color:#8a8a8a; }
      #cpw-extra .cpw-ib:hover{ color:#242424; background:rgba(0,0,0,.08); }
      #cpw-extra .cpw-ib.cpw-danger:hover, #cpw-extra .cpw-ib.cpw-armed{ color:#c50f1f; background:rgba(197,15,31,.10); }
      #cpw-extra .cpw-hov{ opacity:0; }
      #cpw-extra .cpw-p:hover .cpw-hov, #cpw-extra .cpw-hov.cpw-armed{ opacity:1; }
      #cpw-extra .cpw-gone{ opacity:.45; }
      #cpw-extra .cpw-fh{ font-weight:600; }
      #cpw-extra .cpw-fh .cpw-count{ flex:0 0 auto; font-size:11px; color:#8a8a8a; font-weight:400; }
      #cpw-extra .cpw-ficon{ color:#616161; }
      #cpw-extra .cpw-fh .cpw-chev, #cpw-extra .cpw-fh .cpw-ficon{ flex:0 0 auto; color:#616161; line-height:0; }
      #cpw-extra .cpw-empty{ font-size:12px; color:#8a8a8a; padding:2px 12px 4px calc(var(--cpw-pl, 12px) + 22px); }
      #cpw-extra input.cpw-text{ flex:1 1 auto; min-width:0; box-sizing:border-box; font:inherit; font-size:13px;
        padding:3px 6px; border:1px solid #c7c7c7; border-radius:4px; outline:none; background:#fff; color:#242424; }
      #cpw-extra input.cpw-text:focus{ border-color:#0f6cbd; }
      #cpw-filter{ display:flex; align-items:center; gap:6px; margin:4px 8px 4px 8px; padding:0 6px;
        border:1px solid #d1d1d1; border-radius:6px; background:#fff; color:#616161; }
      #cpw-filter:focus-within{ border-color:#0f6cbd; }
      #cpw-filter input{ flex:1 1 auto; min-width:0; border:none; outline:none; background:transparent;
        font:inherit; font-size:13px; padding:6px 0; color:#242424; }
      #cpw-filter .cpw-ib{ visibility:hidden; }
      #cpw-filter.cpw-has .cpw-ib{ visibility:visible; }
      #cpw-extra .cpw-nohit{ font-size:12px; color:#8a8a8a; padding:4px 12px; }

      /* color-scheme と実背景から dark と確認できた履歴欄だけを補正する。ライトテーマは変更しない。 */
      #cpw-extra[data-cpw-dark]{ border-top-color:rgba(255,255,255,.46); border-bottom-color:rgba(255,255,255,.46); }
      #cpw-extra[data-cpw-dark] .cpw-sec + .cpw-sec{ border-top-color:rgba(255,255,255,.30); }
      #cpw-extra[data-cpw-dark] .cpw-h{ color:#d7d9ee; }
      #cpw-extra[data-cpw-dark] :is(.cpw-pinbtn,.cpw-ib,.cpw-ficon,.cpw-fh .cpw-chev){ color:#c9ccff; }
      #cpw-extra[data-cpw-dark] :is(.cpw-pinbtn,.cpw-ib):hover{ color:#fff; background:rgba(255,255,255,.17); }
      #cpw-extra[data-cpw-dark] .cpw-p:hover{ background:rgba(255,255,255,.11); }
      #cpw-extra[data-cpw-dark] .cpw-count,#cpw-extra[data-cpw-dark] .cpw-empty,#cpw-extra[data-cpw-dark] .cpw-nohit{ color:#b9bbd2; }
      /* 通常履歴行のピン/フォルダーボタンは #cpw-extra の外にあるため、drawer の dark 印で補正する。 */
      [data-cpw-drawer][data-cpw-history-dark] [data-cpw-item] > .cpw-acts .cpw-pinbtn{ color:#c9ccff; }
      [data-cpw-drawer][data-cpw-history-dark] [data-cpw-item] > .cpw-acts .cpw-pinbtn:hover{
        color:#fff; background:rgba(255,255,255,.17); }

      #cpw-fmenu{ position:fixed; z-index:2147483646; min-width:200px; max-width:280px; padding:4px;
        background:#fff; border-radius:8px; box-shadow:0 4px 16px rgba(0,0,0,.18); font-family:inherit; font-size:13px; color:#242424; }
      #cpw-fmenu .cpw-mh{ font-size:11px; color:#8a8a8a; padding:4px 8px; }
      #cpw-fmenu .cpw-mi{ display:flex; align-items:center; gap:8px; width:100%; box-sizing:border-box; text-align:left;
        border:none; background:none; border-radius:4px; padding:6px 8px; cursor:pointer; font:inherit; color:inherit; }
      #cpw-fmenu .cpw-mi:hover{ background:rgba(0,0,0,.06); }
      #cpw-fmenu .cpw-mi > span{ flex:1; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
      #cpw-fmenu .cpw-mi .cpw-check{ color:#0f6cbd; font-weight:700; }
      #cpw-fmenu hr{ border:none; border-top:1px solid #e0e0e0; margin:4px 0; }
      #cpw-fmenu input{ width:100%; box-sizing:border-box; font:inherit; padding:5px 6px; border:1px solid #0f6cbd; border-radius:4px; outline:none; }
      #cpw-fmenu[data-cpw-dark]{ background:var(--cpw-fmenu-bg,#1f2038); color:var(--cpw-fmenu-fg,#f5f5f5);
        border:1px solid rgba(255,255,255,.24); box-shadow:0 6px 20px rgba(0,0,0,.48); }
      #cpw-fmenu[data-cpw-dark] .cpw-mh{ color:#b9bbd2; }
      #cpw-fmenu[data-cpw-dark] .cpw-mi:hover{ background:rgba(255,255,255,.12); }
      #cpw-fmenu[data-cpw-dark] .cpw-mi .cpw-check{ color:#c9ccff; }
      #cpw-fmenu[data-cpw-dark] hr{ border-top-color:rgba(255,255,255,.28); }
      #cpw-fmenu[data-cpw-dark] input{ background:var(--cpw-fmenu-bg,#1f2038); color:var(--cpw-fmenu-fg,#f5f5f5);
        border-color:#9da2e8; caret-color:#fff; }
      [data-cpw-drawer][data-cpw-compact] #cpw-extra{ margin-left:0 !important; margin-right:0 !important; }
      [data-cpw-drawer][data-cpw-compact] #cpw-extra .cpw-h{ padding-left:8px; padding-right:6px; }
      [data-cpw-drawer][data-cpw-compact] #cpw-extra .cpw-p{ padding-right:4px; gap:3px; }
      [data-cpw-drawer][data-cpw-compact] #cpw-extra .cpw-ib{ padding:3px; }
      [data-cpw-drawer][data-cpw-compact] #cpw-filter{ margin-left:5px; margin-right:5px; padding:0 4px; }
      [data-cpw-drawer][data-cpw-compact] #cpw-filter input{ font-size:12px; }
      [data-cpw-drawer][data-cpw-compact] .cpw-acts{ right:var(--cpw-pin-right, 28px); gap:0; padding-left:12px; padding-right:1px; }
      [data-cpw-drawer][data-cpw-compact] .cpw-pinbtn{ padding:3px; }
      [data-cpw-drawer][data-cpw-compact] .cpw-pinbtn svg{ width:18px !important; height:18px !important; }
    `;
    (document.head || document.documentElement).appendChild(st);
  }

  // 一覧の項目：見出しより下にあるチャット名の文字を集め、
  // 「ほかのチャット名を含まない、いちばん外側の1行の箱」を1項目とみなす。
  const JUNK_RE = /^[\s.…⋯・📌📍×]*$/u;
  // 「チャットはまだありません」のような案内文は項目にしない
  const EMPTY_RE = /チャットはまだありません|まだチャットがありません|no chats yet|no conversations/i;
  const HIDDEN_SEL = "[data-cpw-hidden],[data-cpw-filtered]";
  function titleTextParents(drawer, heading, nc) {
    const list = [];
    const walker = document.createTreeWalker(drawer, NodeFilter.SHOW_TEXT);
    let node;
    while ((node = walker.nextNode())) {
      const text = node.nodeValue.trim();
      if (!text || JUNK_RE.test(text)) continue;
      const pe = node.parentElement;
      if (!pe || pe.closest("#cpw-extra,#cpw-fmenu,.cpw-acts,.cpw-pinbtn,[role='tooltip']")) continue;
      if (heading && (heading.contains(pe) || !(heading.compareDocumentPosition(pe) & Node.DOCUMENT_POSITION_FOLLOWING))) continue;
      if (nc && nc.contains(pe)) continue;
      if (NEWCHAT_RE.test(text) || HEADING_RE.test(text) || EMPTY_RE.test(text)) continue;
      // 隠した行の中の文字も数える（隣の行を1つの行と取り違えないため）
      if (!pe.closest(HIDDEN_SEL) && !visible(pe)) continue;
      if (!list.includes(pe)) list.push(pe);
    }
    return list;
  }
  function findHistoryItems(drawer, heading, nc) {
    const tps = titleTextParents(drawer, heading, nc);
    // チャット名を2つ以上含む箱に印が付いていたら外す（取り違えの後始末）
    drawer.querySelectorAll("[data-cpw-item]").forEach((el) => {
      if (tps.filter((t) => el.contains(t)).length > 1) {
        el.removeAttribute("data-cpw-item"); el.removeAttribute("data-cpw-hidden"); el.removeAttribute("data-cpw-filtered");
        el.querySelectorAll(":scope > .cpw-acts").forEach((g) => g.remove());
      }
    });
    const out = [];
    for (const pe of tps) {
      const marked = pe.closest("[data-cpw-item]");
      let row = marked && drawer.contains(marked) ? marked : null;
      if (!row) {
        row = pe;
        for (let n = pe.parentElement; n && n !== drawer; n = n.parentElement) {
          const r = n.getBoundingClientRect();
          if (r.height > 64 || r.height <= 0) break;
          if (tps.some((o) => o !== pe && !pe.contains(o) && !o.contains(pe) && n.contains(o))) break;
          row = n;
        }
      }
      if (row === drawer) continue;
      if (out.some((o) => o === row || o.contains(row))) continue;
      for (let i = out.length - 1; i >= 0; i--) if (row.contains(out[i])) out.splice(i, 1);
      out.push(row);
    }
    out.sort((a, b) => (a.compareDocumentPosition(b) & Node.DOCUMENT_POSITION_FOLLOWING) ? -1 : 1);
    return out;
  }

  function cleanupExcept(keep) {
    document.querySelectorAll("[data-cpw-item]").forEach((el) => {
      if (keep.includes(el)) return;
      el.removeAttribute("data-cpw-item");
      el.removeAttribute("data-cpw-hidden");
      el.removeAttribute("data-cpw-filtered");
    });
    document.querySelectorAll(".cpw-acts").forEach((g) => { if (!keep.includes(g.parentElement)) g.remove(); });
  }

  const stopAll = (el) => ["mousedown", "pointerdown", "mouseup", "pointerup"].forEach((n) => el.addEventListener(n, (e) => e.stopPropagation(), true));
  const iconBtn = (cls, icon, title, onClick) => {
    const b = document.createElement("button");
    b.type = "button"; b.className = "cpw-ib " + (cls || ""); b.innerHTML = icon;
    b.title = title; b.setAttribute("aria-label", title);
    stopAll(b);
    b.addEventListener("click", (e) => { e.preventDefault(); e.stopPropagation(); onClick(e, b); });
    return b;
  };

  // 行の見た目の背景色を、重なった半透明の色も合わせて1色にする
  function parseColor(c) {
    const m = c && c.match(/rgba?\(([^)]+)\)/);
    if (!m) return null;
    const v = m[1].split(/[ ,\/]+/).filter(Boolean).map(Number);
    return { r: v[0], g: v[1], b: v[2], a: v.length > 3 ? v[3] : 1 };
  }
  function rowBackground(row) {
    let start = row;
    const hovered = [...row.querySelectorAll(":hover")].filter((n) => !n.closest(".cpw-acts")).pop();
    if (hovered) start = hovered;
    const layers = [];
    for (let n = start; n && n.nodeType === 1; n = n.parentElement) {
      const c = parseColor(getComputedStyle(n).backgroundColor);
      if (c && c.a > 0) { layers.push(c); if (c.a >= 1) break; }
    }
    let out = { r: 255, g: 255, b: 255 };
    for (let i = layers.length - 1; i >= 0; i--) {
      const c = layers[i];
      out = { r: c.r * c.a + out.r * (1 - c.a), g: c.g * c.a + out.g * (1 - c.a), b: c.b * c.a + out.b * (1 - c.a) };
    }
    return `rgb(${Math.round(out.r)},${Math.round(out.g)},${Math.round(out.b)})`;
  }

  function decorateHistory(drawer, heading) {
    if (!drawer || !listsReady) {
      cleanupExcept([]); lastItems = []; closeMenu();
      const old = document.getElementById("cpw-extra"); if (old) old.remove();
      return;
    }
    const nc = findNewChat(drawer);
    const found = findHistoryItems(drawer, heading, nc);
    cleanupExcept(found);
    const seen = {};
    lastItems = found.map((el) => {
      const title = cleanTitle(el);
      seen[title] = (seen[title] || 0) + 1;
      return { el, title, nth: seen[title] };
    });
    pinCss();
    for (const it of lastItems) {
      it.el.setAttribute("data-cpw-item", "");
      let acts = it.el.querySelector(":scope > .cpw-acts");
      let b, fb;
      if (!acts) {
        acts = document.createElement("span");
        acts.className = "cpw-acts";
        // ボタンの外側（下地）を押したときだけ、行の動き（チャットを開く）を止める
        ["mousedown", "pointerdown", "mouseup", "pointerup", "click"].forEach((n) =>
          acts.addEventListener(n, (e) => { e.stopPropagation(); if (n === "click") e.preventDefault(); }));
        fb = document.createElement("button");
        fb.className = "cpw-pinbtn cpw-fbtn"; fb.type = "button";
        fb.innerHTML = ICON_FOLDER_ADD; fb.title = "フォルダーに入れる"; fb.setAttribute("aria-label", fb.title);
        fb.addEventListener("click", (e) => {
          e.preventDefault(); e.stopPropagation();
          openFolderMenu(fb, { title: fb.dataset.title, nth: Number(fb.dataset.nth) });
        });
        b = document.createElement("button");
        b.className = "cpw-pinbtn cpw-pbtn"; b.type = "button";
        b.innerHTML = ICON_PIN_OUTLINE; b.title = "ピン留めする"; b.setAttribute("aria-label", b.title);
        b.addEventListener("click", (e) => {
          e.preventDefault(); e.stopPropagation();
          const cur = { title: b.dataset.title, nth: Number(b.dataset.nth) };
          if (!isPinned(cur)) { pins = [cur, ...pins]; savePins(); tick(); }
        });
        acts.appendChild(fb); acts.appendChild(b);
        it.el.appendChild(acts);
        const row = it.el;
        row.addEventListener("mouseenter", () => requestAnimationFrame(() => {
          const bg = rowBackground(row);
          if (bg) row.style.setProperty("--cpw-row-bg", bg);
        }));
      } else {
        fb = acts.querySelector(".cpw-fbtn"); b = acts.querySelector(".cpw-pbtn");
      }
      b.dataset.title = fb.dataset.title = it.title;
      b.dataset.nth = fb.dataset.nth = it.nth;
      // ピン留め・フォルダーに入れたチャットは下の一覧から隠す
      if (isPinned(it) || folderOf(it)) it.el.setAttribute("data-cpw-hidden", ""); else it.el.removeAttribute("data-cpw-hidden");
      if (!matchFilter(it.title)) it.el.setAttribute("data-cpw-filtered", ""); else it.el.removeAttribute("data-cpw-filtered");
      // 「…」メニューボタンのすぐ左に置く
      if (!it.el.hasAttribute("data-cpw-hidden") && !it.el.hasAttribute("data-cpw-filtered")) {
        const ir = it.el.getBoundingClientRect();
        let right = 36;
        for (const ob of it.el.querySelectorAll("button,[role='button']")) {
          if (ob.closest(".cpw-acts")) continue;
          const r = ob.getBoundingClientRect();
          if (r.width > 0 && r.left > ir.left + ir.width / 2) right = Math.max(right, Math.round(ir.right - r.left));
        }
        if (it.el.style.getPropertyValue("--cpw-pin-right") !== right + "px") it.el.style.setProperty("--cpw-pin-right", right + "px");
      }
    }
    renderExtra(heading);
  }

  // ---- フォルダー選択のメニュー ----
  let menuEl = null;
  function closeMenu() { if (menuEl) { menuEl.remove(); menuEl = null; } }
  document.addEventListener("mousedown", (e) => { if (menuEl && !menuEl.contains(e.target)) closeMenu(); }, true);
  document.addEventListener("keydown", (e) => { if (menuEl && e.key === "Escape") { e.stopPropagation(); closeMenu(); } }, true);
  function moveToFolder(item, folderId) {
    for (const f of folders) f.items = f.items.filter((x) => keyOf(x) !== keyOf(item));
    const f = getF(folderId);
    if (f) f.items.push({ title: item.title, nth: item.nth });
    saveFolders(); tick();
  }
  function newFolder(name) {
    const f = { id: "f" + Date.now().toString(36) + Math.random().toString(36).slice(2, 6), name: (name || "").trim() || "新しいフォルダー", open: true, items: [] };
    folders.push(f);
    return f;
  }
  function openFolderMenu(anchor, item) {
    closeMenu();
    pinCss();
    const cur = folderOf(item);
    const m = document.createElement("div");
    m.id = "cpw-fmenu";
    const dark = historyDarkSurface(curDrawer || anchor);
    m.toggleAttribute("data-cpw-dark", dark);
    if (dark) {
      m.style.setProperty("--cpw-fmenu-bg", rowBackground(anchor));
      m.style.setProperty("--cpw-fmenu-fg", getComputedStyle(anchor).color || "#f5f5f5");
    }
    stopAll(m);
    m.addEventListener("click", (e) => e.stopPropagation());
    const h = document.createElement("div"); h.className = "cpw-mh"; h.textContent = "フォルダーに入れる"; m.appendChild(h);
    for (const f of folders) {
      const b = document.createElement("button");
      b.type = "button"; b.className = "cpw-mi";
      b.innerHTML = ICON_FOLDER + "<span></span>" + (cur && cur.id === f.id ? '<b class="cpw-check">✓</b>' : "");
      b.querySelector("span").textContent = f.name;
      const fid = f.id;
      b.addEventListener("click", () => { closeMenu(); moveToFolder(item, fid); });
      m.appendChild(b);
    }
    if (folders.length) m.appendChild(document.createElement("hr"));
    const add = document.createElement("button");
    add.type = "button"; add.className = "cpw-mi";
    add.innerHTML = ICON_FOLDER_ADD + "<span>新しいフォルダーを作って入れる</span>";
    add.addEventListener("click", () => {
      const inp = document.createElement("input");
      inp.placeholder = "フォルダー名を入力して Enter";
      add.replaceWith(inp);
      stopAll(inp);
      const grab = () => { if (inp.isConnected && document.activeElement !== inp) inp.focus({ preventScroll: true }); };
      grab(); setTimeout(grab, 0); setTimeout(grab, 60);
      inp.addEventListener("blur", () => setTimeout(() => { if (inp.isConnected && menuEl && !menuEl.contains(document.activeElement)) grab(); }, 0));
      let made = false;
      inp.addEventListener("keydown", (e) => {
        e.stopPropagation();
        if (e.isComposing || e.keyCode === 229) return;
        if (e.key === "Enter" && !made) { e.preventDefault(); made = true; const f = newFolder(inp.value); closeMenu(); moveToFolder(item, f.id); }
        if (e.key === "Escape") closeMenu();
      });
    });
    m.appendChild(add);
    // チャット履歴の欄の中に置く（欄の外に置くと、入力欄に文字を入れられないため）
    (curDrawer || document.body).appendChild(m);
    const r = anchor.getBoundingClientRect();
    const mr = m.getBoundingClientRect();
    const vw = document.documentElement.clientWidth, vh = document.documentElement.clientHeight;
    const wantL = Math.max(4, Math.min(vw - mr.width - 4, r.right - mr.width));
    const wantT = r.bottom + mr.height + 4 < vh ? r.bottom + 4 : Math.max(4, r.top - mr.height - 4);
    m.style.left = wantL + "px"; m.style.top = wantT + "px";
    const got = m.getBoundingClientRect();
    m.style.left = (wantL + (wantL - got.left)) + "px";
    m.style.top = (wantT + (wantT - got.top)) + "px";
    menuEl = m;
  }

  // ピン留め・フォルダーの欄から元のチャットを開く。
  // 「…」メニューのボタンではなく、チャット名の文字そのものを押したことにする。
  function openItem(row) {
    let tEl = null;
    const w = document.createTreeWalker(row, NodeFilter.SHOW_TEXT);
    let n;
    while ((n = w.nextNode())) {
      const pe = n.parentElement;
      if (!pe || pe.closest(".cpw-acts")) continue;
      if (n.nodeValue.trim() && !/^[\s.…⋯・]*$/u.test(n.nodeValue)) { tEl = pe; break; }
    }
    const MENU_RE = /その他|オプション|メニュー|more|options|menu|操作/i;
    let target = tEl || row;
    const clickable = tEl && tEl.closest("a,button,[role='button'],[role='link'],[role='menuitem'],[role='option'],[role='treeitem'],[role='listitem']");
    if (clickable && row.contains(clickable) && !MENU_RE.test(clickable.getAttribute("aria-label") || "")) target = clickable;
    const wasHidden = row.hasAttribute("data-cpw-hidden"), wasFiltered = row.hasAttribute("data-cpw-filtered");
    row.removeAttribute("data-cpw-hidden"); row.removeAttribute("data-cpw-filtered");
    const r = target.getBoundingClientRect();
    const opt = { bubbles: true, cancelable: true, composed: true, view: window, button: 0,
      clientX: r.left + Math.min(20, r.width / 2), clientY: r.top + r.height / 2 };
    try {
      target.dispatchEvent(new PointerEvent("pointerdown", { ...opt, pointerType: "mouse", isPrimary: true }));
      target.dispatchEvent(new MouseEvent("mousedown", opt));
      target.dispatchEvent(new PointerEvent("pointerup", { ...opt, pointerType: "mouse", isPrimary: true }));
      target.dispatchEvent(new MouseEvent("mouseup", opt));
      target.dispatchEvent(new MouseEvent("click", opt));
    } finally {
      if (wasHidden || wasFiltered) setTimeout(tick, 50);
    }
  }
  const openByKey = (p) => { const it = lastItems.find((i) => keyOf(i) === keyOf(p)); if (it && it.el.isConnected) openItem(it.el); };

  // ---- 「新しいチャット」の下に置く欄（絞り込み・ピン留め・フォルダー） ----
  let editing = null;        // { type:"new" } | { type:"rename", id }
  const armed = {};          // 削除の確認待ち
  function chatRow(p, actions) {
    const exists = lastItems.some((it) => keyOf(it) === keyOf(p));
    const row = document.createElement("div");
    row.className = "cpw-p" + (exists ? "" : " cpw-gone");
    row.title = exists ? p.title : p.title + "（一覧に見つかりません）";
    const sp = document.createElement("span"); sp.textContent = p.title; row.appendChild(sp);
    actions.forEach((a) => row.appendChild(a));
    row.addEventListener("click", () => openByKey(p));
    return row;
  }
  function textInput(value, placeholder, onDone) {
    const inp = document.createElement("input");
    inp.className = "cpw-text"; inp.value = value || ""; inp.placeholder = placeholder;
    stopAll(inp);
    inp.addEventListener("click", (e) => e.stopPropagation());
    let done = false;
    const finish = (ok) => { if (done) return; done = true; editing = null; onDone(ok ? inp.value.trim() : null); };
    inp.addEventListener("keydown", (e) => {
      e.stopPropagation();
      if (e.isComposing || e.keyCode === 229) return;
      if (e.key === "Enter") { e.preventDefault(); finish(true); }
      if (e.key === "Escape") { e.preventDefault(); finish(false); }
    });
    // 画面の作り直しで入力欄が消えたときは何もしない。外をクリックしたときだけ確定する
    inp.addEventListener("blur", () => setTimeout(() => { if (inp.isConnected) finish(true); }, 0));
    setTimeout(() => { inp.focus({ preventScroll: true }); inp.select(); }, 0);
    setTimeout(() => { if (inp.isConnected && document.activeElement !== inp) inp.focus({ preventScroll: true }); }, 80);
    return inp;
  }

  function buildFilter() {
    const wrap = document.createElement("div");
    wrap.id = "cpw-filter";
    wrap.innerHTML = ICON_SEARCH;
    const inp = document.createElement("input");
    inp.type = "text"; inp.placeholder = "チャットを絞り込む"; inp.setAttribute("aria-label", "チャットを絞り込む");
    inp.value = filterText;
    stopAll(inp);
    let composing = false;
    const apply = () => { filterText = inp.value.trim(); wrap.classList.toggle("cpw-has", !!filterText); tick(); };
    inp.addEventListener("compositionstart", () => { composing = true; });
    inp.addEventListener("compositionend", () => { composing = false; apply(); });
    inp.addEventListener("input", (e) => { if (composing || e.isComposing) return; apply(); });
    inp.addEventListener("keydown", (e) => { e.stopPropagation(); if (e.key === "Escape") { inp.value = ""; apply(); } });
    wrap.appendChild(inp);
    wrap.appendChild(iconBtn("", ICON_CLEAR, "絞り込みを解除", () => { inp.value = ""; apply(); inp.focus(); }));
    wrap.classList.toggle("cpw-has", !!filterText);
    return wrap;
  }

  function buildPins() {
    const list = pins.filter((p) => matchFilter(p.title));
    if (!list.length) return null;
    const sec = document.createElement("div"); sec.className = "cpw-sec";
    const h = document.createElement("div"); h.className = "cpw-h";
    h.innerHTML = `<span class="cpw-pinmark" style="flex:0 0 auto">${ICON_PIN_FILLED}</span><span>ピン留め</span>`;
    sec.appendChild(h);
    for (const p of list) {
      sec.appendChild(chatRow(p, [iconBtn("cpw-danger", ICON_PIN_OFF, "ピン留めを外す", () => { pins = pins.filter((q) => keyOf(q) !== keyOf(p)); savePins(); tick(); })]));
    }
    return sec;
  }

  function buildFolders() {
    const sec = document.createElement("div"); sec.className = "cpw-sec";
    const h = document.createElement("div"); h.className = "cpw-h";
    h.innerHTML = "<span>フォルダー</span>";
    h.appendChild(iconBtn("", ICON_FOLDER_ADD, "新しいフォルダー", () => { editing = { type: "new" }; renderExtra(null, true); }));
    sec.appendChild(h);
    if (editing && editing.type === "new") {
      const row = document.createElement("div"); row.className = "cpw-p";
      row.innerHTML = `<span class="cpw-ficon" style="flex:0 0 auto;display:block;line-height:0">${ICON_FOLDER}</span>`;
      row.appendChild(textInput("", "フォルダー名を入力して Enter", (v) => { if (v) { newFolder(v); saveFolders(); } renderExtra(null, true); }));
      sec.appendChild(row);
    }
    for (const f of folders) {
      const fid = f.id;
      const items = f.items.filter((x) => matchFilter(x.title));
      const nameHit = filterText && matchFilter(f.name);
      if (filterText && !items.length && !nameHit) continue;
      const open = filterText ? true : f.open;
      const head = document.createElement("div"); head.className = "cpw-p cpw-fh";
      head.innerHTML = `<span class="cpw-chev">${open ? ICON_CHEV_D : ICON_CHEV_R}</span><span class="cpw-ficon">${ICON_FOLDER}</span>`;
      if (editing && editing.type === "rename" && editing.id === fid) {
        head.appendChild(textInput(f.name, "フォルダー名", (v) => { const ff = getF(fid); if (v && ff) { ff.name = v; saveFolders(); } renderExtra(null, true); }));
      } else {
        const nm = document.createElement("span"); nm.textContent = f.name; head.appendChild(nm);
        const cnt = document.createElement("span"); cnt.className = "cpw-count"; cnt.textContent = f.items.length; head.appendChild(cnt);
        head.appendChild(iconBtn("cpw-hov", ICON_EDIT, "名前を変える", () => { editing = { type: "rename", id: fid }; renderExtra(null, true); }));
        head.appendChild(iconBtn("cpw-hov cpw-danger" + (armed[fid] ? " cpw-armed" : ""), ICON_TRASH,
          armed[fid] ? "もう一度押すと削除します（チャットは一覧に戻ります）" : "フォルダーを削除", () => {
            if (armed[fid]) {
              delete armed[fid];
              folders = folders.filter((x) => x.id !== fid); saveFolders(); tick();
            } else {
              armed[fid] = true; renderExtra(null, true);
              setTimeout(() => { if (armed[fid]) { delete armed[fid]; renderExtra(null, true); } }, 3000);
            }
          }));
        head.addEventListener("click", () => { if (filterText) return; const ff = getF(fid); if (!ff) return; ff.open = !ff.open; saveFolders(); renderExtra(null, true); });
      }
      sec.appendChild(head);
      if (open) {
        const box = document.createElement("div"); box.className = "cpw-in";
        const list = nameHit && !items.length ? f.items : items;
        if (!list.length) {
          const em = document.createElement("div"); em.className = "cpw-empty";
          em.textContent = "チャットの右にあるフォルダーのボタンから入れられます";
          box.appendChild(em);
        }
        for (const x of list) {
          box.appendChild(chatRow(x, [iconBtn("cpw-hov", ICON_FOLDER_OUT, "フォルダーから出す", () => {
            const ff = getF(fid); if (!ff) return;
            ff.items = ff.items.filter((q) => keyOf(q) !== keyOf(x)); saveFolders(); tick();
          })]));
        }
        sec.appendChild(box);
      }
    }
    return sec;
  }

  function buildSmart() {
    const sec = document.createElement("div"); sec.className = "cpw-sec";
    const h = document.createElement("div"); h.className = "cpw-h";
    h.innerHTML = "<span>スマートフォルダー</span>";
    h.title = "チャット名に含まれる語で自動的にまとめます（スペース区切りで「すべて含む」、先頭に - で「含まない」）";
    h.appendChild(iconBtn("", ICON_FOLDER_ADD, "新しいスマートフォルダー", () => { editing = { type: "smartnew" }; renderExtra(null, true); }));
    sec.appendChild(h);
    if (editing && editing.type === "smartnew") {
      const row = document.createElement("div"); row.className = "cpw-p";
      row.innerHTML = `<span class="cpw-ficon" style="flex:0 0 auto;display:block;line-height:0">${ICON_SEARCH}</span>`;
      row.appendChild(textInput("", "含める語（例：Copilot 設計 -テスト）", (v) => {
        if (v) { smarts.push({ id: "s" + Date.now().toString(36) + Math.random().toString(36).slice(2, 6), name: v, words: v, open: true }); saveSmarts(); }
        renderExtra(null, true);
      }));
      sec.appendChild(row);
    }
    const seenKeys = new Set();
    const uniq = lastItems.filter((it) => { const k = keyOf(it); if (seenKeys.has(k)) return false; seenKeys.add(k); return true; });
    for (const f of smarts) {
      const fid = f.id;
      const hits = uniq.filter((it) => smartMatch(f, it.title) && matchFilter(it.title));
      if (filterText && !hits.length && !matchFilter(f.name)) continue;
      const open = filterText ? true : f.open !== false;
      const head = document.createElement("div"); head.className = "cpw-p cpw-fh";
      head.innerHTML = `<span class="cpw-chev">${open ? ICON_CHEV_D : ICON_CHEV_R}</span><span class="cpw-ficon">${ICON_SEARCH}</span>`;
      if (editing && editing.type === "smartedit" && editing.id === fid) {
        head.appendChild(textInput(f.words, "含める語", (v) => { const ff = smarts.find((x) => x.id === fid); if (v && ff) { ff.words = v; ff.name = v; saveSmarts(); } renderExtra(null, true); }));
      } else {
        const nm = document.createElement("span"); nm.textContent = f.name; nm.title = "条件：" + f.words; head.appendChild(nm);
        const cnt = document.createElement("span"); cnt.className = "cpw-count"; cnt.textContent = hits.length; head.appendChild(cnt);
        head.appendChild(iconBtn("cpw-hov", ICON_EDIT, "条件を変える", () => { editing = { type: "smartedit", id: fid }; renderExtra(null, true); }));
        head.appendChild(iconBtn("cpw-hov cpw-danger" + (armed[fid] ? " cpw-armed" : ""), ICON_TRASH,
          armed[fid] ? "もう一度押すと削除します（チャットは消えません）" : "スマートフォルダーを削除", () => {
            if (armed[fid]) { delete armed[fid]; smarts = smarts.filter((x) => x.id !== fid); saveSmarts(); tick(); }
            else { armed[fid] = true; renderExtra(null, true); setTimeout(() => { if (armed[fid]) { delete armed[fid]; renderExtra(null, true); } }, 3000); }
          }));
        head.addEventListener("click", () => { if (filterText) return; const ff = smarts.find((x) => x.id === fid); if (!ff) return; ff.open = !(ff.open !== false); saveSmarts(); renderExtra(null, true); });
      }
      sec.appendChild(head);
      if (open) {
        const box = document.createElement("div"); box.className = "cpw-in";
        if (!hits.length) {
          const em = document.createElement("div"); em.className = "cpw-empty";
          em.textContent = "条件に合うチャットは一覧にありません";
          box.appendChild(em);
        }
        for (const it of hits) box.appendChild(chatRow({ title: it.title, nth: it.nth }, []));
        sec.appendChild(box);
      }
    }
    return sec;
  }
  function historyDarkSurface(el) {
    for (let n = el; n && n.nodeType === 1; n = n.parentElement) {
      const cs = getComputedStyle(n);
      if ((cs.colorScheme || "").split(/\s+/).includes("dark")) return true;
      const c = parseColor(cs.backgroundColor);
      if (c && c.a >= .8) return (c.r * .2126 + c.g * .7152 + c.b * .0722) < 110;
    }
    return false;
  }
  function repairOfficeHistoryLayout(drawer, heading, wrap) {
    const oldHeads = [...document.querySelectorAll("[data-cpw-history-shell],[data-cpw-history-head],[data-cpw-history-head-path],[data-cpw-history-list]")];
    const clear = () => oldHeads.forEach((e) => {
      e.removeAttribute("data-cpw-history-shell"); e.removeAttribute("data-cpw-history-head");
      e.removeAttribute("data-cpw-history-head-path"); e.removeAttribute("data-cpw-history-list");
    });
    if (!drawer || !heading || !wrap || !drawer.contains(heading) || !drawer.contains(wrap)) { clear(); return null; }
    // grid が aria-label=チャット履歴の要素の外にある Office 実構造も対象にする。
    const grid = officeHistoryGrid(scopeRoot(), heading);
    if (!grid) { clear(); return null; }
    const group = grid.closest("[role='group']") || grid;
    const shell = commonElement(wrap, grid);
    if (!shell || shell === document.body || shell === document.documentElement) { clear(); return null; }
    let head = wrap;
    while (head.parentElement && head.parentElement !== shell) head = head.parentElement;
    if (head.parentElement !== shell || head.contains(grid) || !head.contains(heading)) { clear(); return null; }
    clear();
    shell.setAttribute("data-cpw-history-shell", "");
    head.setAttribute("data-cpw-history-head", "");
    group.setAttribute("data-cpw-history-list", "");
    for (let n = wrap.parentElement; n && head.contains(n); n = n.parentElement) {
      n.setAttribute("data-cpw-history-head-path", "");
      // markFill が幅調整用に付けた印を、縦方向の 100% スタックへ残さない。
      n.removeAttribute("data-cpw-dfill");
      if (n === head) break;
    }
    return { shell, head, group, grid };
  }
  function renderExtra(heading, force) {
    if (!listsReady || !curDrawer) return;
    let wrap = document.getElementById("cpw-extra");
    if (!wrap) { wrap = document.createElement("div"); wrap.id = "cpw-extra"; }
    // 置き場所：「新しいチャット」のすぐ下（一覧の見出しより上）
    if (heading !== null || !wrap.isConnected) {
      const target = heading || findHeading(curDrawer) || (lastItems[0] && lastItems[0].el);
      const nc = findNewChat(curDrawer);
      let parent = null, before = null;
      if (nc && target) {
        let blk = nc;
        while (blk.parentElement && !blk.parentElement.contains(target)) blk = blk.parentElement;
        if (blk.parentElement) {
          parent = blk.parentElement;
          before = blk.nextElementSibling === wrap ? wrap.nextElementSibling : blk.nextElementSibling;
        }
      }
      if (!parent && target) {
        let blk = target;
        while (blk.parentElement && blk.parentElement !== curDrawer && !blk.parentElement.contains(nc || target)) blk = blk.parentElement;
        parent = blk.parentElement; before = blk;
      }
      if (!parent) return;
      if (wrap.parentElement !== parent || wrap.nextElementSibling !== before) parent.insertBefore(wrap, before);
    }
    // 親の履歴列に対する 100% 幅だけを使う。実測値を CSS 変数へ書き、次の tick で消して
    // 再計算する旧処理は、100% 幅と px 幅を交互に往復させて左右の揺れを起こしていた。
    wrap.style.removeProperty("width");
    wrap.style.removeProperty("--cpw-extra-w");
    const historyDark = historyDarkSurface(curDrawer);
    wrap.toggleAttribute("data-cpw-dark", historyDark);
    curDrawer.toggleAttribute("data-cpw-history-dark", historyDark);
    repairOfficeHistoryLayout(curDrawer, heading || findHeading(curDrawer), wrap);
    // 文字の大きさなどを一覧の項目にそろえる
    // 前の実行で残った 36px 等のインライン値を必ず上書きし、参照行を取れない周期も広い行へ戻さない。
    wrap.style.setProperty("--cpw-rh", "28px");
    const ref = lastItems.find((i) => !i.el.hasAttribute("data-cpw-hidden") && !i.el.hasAttribute("data-cpw-filtered"));
    if (ref) {
      let tEl = null;
      const w = document.createTreeWalker(ref.el, NodeFilter.SHOW_TEXT);
      let n;
      while ((n = w.nextNode())) { if (n.nodeValue.trim() && !n.parentElement.closest(".cpw-acts")) { tEl = n.parentElement; break; } }
      if (tEl) {
        const cs = getComputedStyle(tEl);
        wrap.style.setProperty("--cpw-fs", cs.fontSize);
        wrap.style.setProperty("--cpw-ff", cs.fontFamily);
        wrap.style.setProperty("--cpw-fw", cs.fontWeight);
        wrap.style.setProperty("--cpw-fc", cs.color);
        const nativeH = Math.round(ref.el.getBoundingClientRect().height);
        const fs = parseFloat(cs.fontSize) || 14, line = parseFloat(cs.lineHeight) || fs * 1.35;
        // 拡張欄は見出し・操作アイコンも持つため、ホスト行の外枠高(実測 36px など)を
        // そのまま複製せず、同じ文字の行高を基準に 26〜28px へ収める。
        const compactH = Math.max(26, Math.min(28, Math.round(line + 4)));
        wrap.style.setProperty("--cpw-rh", Math.min(nativeH || compactH, compactH) + "px");
        wrap.style.setProperty("--cpw-pl", Math.max(0, Math.round(tEl.getBoundingClientRect().left - ref.el.getBoundingClientRect().left)) + "px");
      }
    }
    // 絞り込みの入力欄は作り直さない（入力中の文字を保つため）
    let filter = document.getElementById("cpw-filter");
    if (!filter) { filter = buildFilter(); wrap.insertBefore(filter, wrap.firstChild); }
    const ae = document.activeElement;
    if (!force && ae && wrap.contains(ae) && ae.classList.contains("cpw-text")) return;
    const sig = JSON.stringify([PIN_KEY, pins, folders, smarts, filterText, editing, armed, lastItems.map(keyOf)]);
    if (!force && wrap.dataset.sig === sig) return;
    wrap.dataset.sig = sig;
    [...wrap.children].forEach((c) => { if (c !== filter) c.remove(); });
    const ps = buildPins(); if (ps) wrap.appendChild(ps);
    wrap.appendChild(buildFolders());
    wrap.appendChild(buildSmart());
    if (filterText && !lastItems.some((it) => matchFilter(it.title))) {
      const nh = document.createElement("div"); nh.className = "cpw-nohit"; nh.textContent = "一致するチャットはありません"; wrap.appendChild(nh);
    }
  }

  // ================= 定期チェック =================
  function tick() {
    if (dragging) return;
    // SharePoint・OneDrive の Copilot は、チャット履歴が「…」メニューの中にあるので、履歴の整理は付けない
    if (SPO_FRAME) return;
    if (isCopilotFrame && !PIN_KEY) loadLists();
    if (!isCopilotFrame && !document.querySelector("[data-cpw-pane]")) {
      if (dHandle) dHandle.style.display = "none";
      return;
    }
    let d = null;
    try { d = findDrawer(); } catch (_) {}
    if (d !== curDrawer && curDrawer) { curDrawer.removeAttribute("data-cpw-drawer"); curDrawer.removeAttribute("data-cpw-history-dark"); }
    curDrawer = d;
    if (d) { drawerCss(); d.setAttribute("data-cpw-drawer", ""); }
    applyDrawerWidth();
    updateDrawerCompact();
    if (!d && dHandle) dHandle.style.display = "none";
    if (ONENOTE_INNER || PRODUCT === "onenote") { suppressHistoryOrganizer(); return; }
    const heading = d ? findHeading(d) : null;
    // 見出しの文字（「PowerPoint 内のチャット」など）でどの製品かを確かめる
    if (heading && isCopilotFrame) setProduct(cpwProductFromHeading(heading.textContent), "heading");
    decorateHistory(d, heading);
  }
  setInterval(tick, 700);
  window.addEventListener("resize", () => placeDrawerHandle());
  document.addEventListener("scroll", () => placeDrawerHandle(), true);

  // 以前の版で保存した日時の記録を消す
  try { chrome.storage.local.remove("cpwTimes"); } catch (_) {}

  // ================= 左に寄った設定画面を中央に置く =================
  function centerDialogs() {
    if (!isCopilotFrame || SPO_FRAME) return;
    const vw = document.documentElement.clientWidth || window.innerWidth;
    document.querySelectorAll("[role='dialog'],[role='alertdialog'],[aria-modal='true']").forEach((d) => {
      if (d.matches("[data-cpw-drawer],.fai-CopilotNavDrawer") || d.closest("[data-cpw-drawer],.fai-CopilotNavDrawer")) return;
      d.style.removeProperty("translate");
      const r = d.getBoundingClientRect();
      if (r.width === 0 || r.height === 0) return;
      if (r.width > vw * 0.85) return;
      if (r.left > 60) return;             // もともと中央にある画面には手を付けない
      const dx = Math.round((vw - r.width) / 2 - r.left);
      if (Math.abs(dx) < 8) return;
      d.style.setProperty("translate", dx + "px 0", "important");
    });
  }
  setInterval(centerDialogs, 300);
  window.addEventListener("resize", centerDialogs);

  // ================= SharePoint・OneDrive の Copilot の中の会話幅 =================
  // chat.aspx の中の会話・入力欄には最大幅（px）が付いていて、外側で Copilot の枠を広げても
  // 一定の幅で止まる。設定の値から会話の幅（px）をここで決め、その幅にそろえる。
  //   広げない        ：何もしない（SharePoint の標準のまま）
  //   画面の右側に広げる：広げた枠いっぱい（左右に少し余白）
  //   画面いっぱいに広げる：画面の幅 × 会話の幅（%）。枠より広くはしない
  const SPO_ANCHORS = ".fai-CopilotMessage__content,.fai-CopilotMessage,[class*='CopilotMessage'],[class*='ChatMessage'],"
    + "[data-copilot-response-body='true'],[data-automation-id='copilot-message-answer'],[data-testid*='message' i],[role='article'],"
    + "#copilot-chat-input,[data-cluster='chat-input.root'],textarea,[contenteditable='true']";
  const SPO_SKIP = "[role='dialog'],[role='alertdialog'],[role='menu'],[role='listbox'],[role='tooltip'],[aria-modal='true'],#cpw-extra,#cpw-fmenu,[id^='cpw-']";
  const SPO_MSG = ".fai-CopilotMessage,[class*='CopilotMessage'],[class*='ChatMessage'],.user-message,.copilot-message,[role='article']";
  let spoSeen = new WeakSet(), spoCol = 0;
  function spoInnerCss() {
    if (document.getElementById("cpw-spowidth-style")) return;
    const st = document.createElement("style");
    st.id = "cpw-spowidth-style";
    st.textContent = `
      html[data-cpw-spwide] [data-cpw-spw]{ max-width:min(100%, var(--cpw-spcol)) !important; }
      /* 会話の列は、親の幅を超えない範囲で設定の幅まで広げる（固定の px 幅にすると、親の余白のぶん横にはみ出す） */
      html[data-cpw-spwide] [data-cpw-spw="fill"]{ width:100% !important; max-width:min(100%, var(--cpw-spcol)) !important;
        box-sizing:border-box !important; margin-left:auto !important; margin-right:auto !important; }`;
    (document.head || document.documentElement).appendChild(st);
  }
  function spoInnerReset() {
    const html = document.documentElement;
    html.removeAttribute("data-cpw-spwide");
    html.style.removeProperty("--cpw-spcol");
    document.querySelectorAll("[data-cpw-spw]").forEach((n) => n.removeAttribute("data-cpw-spw"));
    spoSeen = new WeakSet(); spoCol = 0;
  }
  function spoTopWidth() {
    try { if (window.top.innerWidth) return window.top.innerWidth; } catch (_) {}
    return (window.screen && window.screen.availWidth) || window.innerWidth;
  }
  function spoColumnWidth() {
    const fw = document.documentElement.clientWidth || window.innerWidth;
    const room = Math.max(320, fw - 32);
    if (isHalf() || ONENOTE_INNER) return room; // OneNote は、枠そのものを設定の幅にしてあるので、枠いっぱいに使う
    return Math.min(room, Math.max(320, Math.round(spoTopWidth() * clampPct(S.widthPct) / 100)));
  }
  function spoInnerWide() {
    if ((!SPO_FRAME && !ONENOTE_INNER) || !document.body) return;
    const html = document.documentElement;
    if (!S.wide) { if (html.hasAttribute("data-cpw-spwide")) spoInnerReset(); return; }
    spoInnerCss();
    const col = spoColumnWidth();
    if (col !== spoCol) {
      // 幅が変わったら印を付け直す（狭くしたときに、前の印が残らないように）
      document.querySelectorAll("[data-cpw-spw]").forEach((n) => n.removeAttribute("data-cpw-spw"));
      html.removeAttribute("data-cpw-spwide");
      spoSeen = new WeakSet(); spoCol = col;
    }
    html.style.setProperty("--cpw-spcol", col + "px");
    const fw = html.clientWidth || window.innerWidth;
    const anchors = [...document.querySelectorAll(SPO_ANCHORS)].filter((a) => !a.closest(SPO_SKIP));
    for (const a of anchors.slice(-60)) {
      for (let el = a; el && el !== document.body && el !== html; el = el.parentElement) {
        if (spoSeen.has(el)) break;
        spoSeen.add(el);
        if (el.hasAttribute("data-cpw-spw")) continue;
        const cs = getComputedStyle(el);
        if (cs.position === "fixed" || cs.position === "absolute" || cs.display === "inline" || cs.display === "contents") continue;
        // 割合（%）の上限は、吹き出しなどの見た目のための指定なので残す
        if (cs.maxWidth === "none" || !/px$/.test(cs.maxWidth)) continue;
        if (parseFloat(cs.maxWidth) >= col) continue;   // もともと十分広い
        const w = el.getBoundingClientRect().width;
        if (w < 150 || w >= fw - 8) continue;
        const column = !!el.querySelector("#copilot-chat-input,[data-cluster='chat-input.root'],textarea,[contenteditable='true']") || el.querySelectorAll(SPO_MSG).length >= 2;
        el.setAttribute("data-cpw-spw", column ? "fill" : "");
      }
    }
    html.setAttribute("data-cpw-spwide", "");
  }
  if (SPO_FRAME || ONENOTE_INNER) {
    setInterval(spoInnerWide, 800);
    window.addEventListener("resize", () => { spoCol = -1; spoInnerWide(); });
    // 設定の読み直し（reloadSettings）が終わってから反映する
    chrome.storage.onChanged.addListener((ch, area) => {
      if (area === "sync" && ch.cpwSettings) setTimeout(() => { spoCol = -1; spoInnerWide(); }, 300);
    });
  }

  reloadSettings(true);

  // ================= 診断 =================
  window.__cpwDiag = () => {
    const rect = (el) => { const r = el.getBoundingClientRect(); return `${Math.round(r.width)}x${Math.round(r.height)}@${Math.round(r.left)},${Math.round(r.top)}`; };
    const cut = (s, n = 160) => (s || "").toString().slice(0, n);
    const pane = document.querySelector("[data-cpw-pane]");
    let hist = [], drawerInfo = null;
    try {
      const d = findDrawer();
      if (d) {
        const hd = findHeading(d);
        drawerInfo = { tag: d.tagName, cls: cut(d.className, 100), role: d.getAttribute("role"), label: d.getAttribute("aria-label"), rect: rect(d), heading: hd ? cut(hd.textContent, 40) : null };
        hist = findHistoryItems(d, hd, findNewChat(d)).slice(0, 8).map((el) => ({ tag: el.tagName, role: el.getAttribute("role"), text: cut(cleanTitle(el), 40), rect: rect(el) }));
      }
    } catch (e) { hist = String(e); }
    return {
      version: VERSION, build: typeof CPW_BUILD_NAME === "string" ? CPW_BUILD_NAME : null, href: cut(location.href, 200), title: cut(document.title, 80), isTop, isCopilotFrame, spoFrame: SPO_FRAME, fileBrowserFrame: FILE_BROWSER_FRAME, filePickerShown: filePickerShown(), listsHost: isListsHost(),
      teams: typeof cpwTeamsDiagnostic === "function" ? cpwTeamsDiagnostic() : null,
      spoInner: SPO_FRAME ? { overflowX: Math.max(0, document.documentElement.scrollWidth - document.documentElement.clientWidth), product: PRODUCT, settingWide: S.wide, mode: S.paneMode, widthPct: S.widthPct, col: spoCol, wide: document.documentElement.hasAttribute("data-cpw-spwide"), marked: document.querySelectorAll("[data-cpw-spw]").length, filled: document.querySelectorAll("[data-cpw-spw='fill']").length } : null,
      product: PRODUCT, productBy, ancestors: (() => { try { return [...location.ancestorOrigins]; } catch (_) { return null; } })(), pinKey: PIN_KEY, listsReady,
      pane: pane ? { tag: pane.tagName, id: pane.id, cls: cut(pane.className, 120), label: pane.getAttribute("aria-label"), rect: rect(pane), wide: pane.hasAttribute("data-cpw-wide"), listsWide: pane.hasAttribute("data-cpw-listswide") } : null, oneNoteWide: oneNoteWideInfo, listsWide: listsWideInfo,
      pointerGuards: { paneDragging, drawerDragging: dragging, staleShields: document.querySelectorAll(".cpw-shield:not([data-cpw-drag-active='1']),.cpw-dshield:not([data-cpw-drag-active='1'])").length, backdropPointerEvents: (() => { const b = document.getElementById("cpw-onbackdrop"); return b ? getComputedStyle(b).pointerEvents : null; })() },
      drawer: drawerInfo, drawerWidth: drawerW, historyItems: hist, pins: pins.length, folders: folders.length,
      historyOrganizer: { enabled: historyOrganizerAllowed(), suppressed: historyOrganizerSuppressed, oneNoteNative: ONENOTE_INNER || PRODUCT === "onenote", extra: !!document.getElementById("cpw-extra"), rowActions: document.querySelectorAll(".cpw-acts").length },
      iframes: [...document.querySelectorAll("iframe")].slice(0, 30).map((f) => ({ src: cut(f.src), title: f.title, name: cut(f.name, 60), label: f.getAttribute("aria-label"), rect: rect(f) })),
      copilotish: [...document.querySelectorAll("[aria-label],[id]")].filter((el) => COPILOT_RE.test(labelOf(el))).slice(0, 15)
        .map((el) => ({ tag: el.tagName, id: el.id, label: el.getAttribute("aria-label"), role: el.getAttribute("role"), rect: rect(el) }))
    };
  };
})();
