// プロンプトの順番待ち（キュー）と、保存した手順をまとめて流すチェーン
// Web 版 Copilot Chat・Workspace・Cowork と、Excel・Word・PowerPoint・OneNote・SharePoint・OneDrive の Copilot の画面で動く。
// ※ content.js より先に読み込む（自分の入力欄のキー操作を、先に受け取るため）
(() => {
  if (window.__cpwQueueLoaded) return;
  window.__cpwQueueLoaded = true;
  const QUEUE_VERSION = "2.28.0";
  const RUN_EVENT = "cpw-workflow-run";
  const runEvent = (type, detail = {}) => window.dispatchEvent(new CustomEvent(RUN_EVENT, { detail: { type, at: new Date().toISOString(), ...detail } }));
  // 拡張機能の再読み込み後、古いタブに残った timer から API を呼ぶと Promise を返す前に
  // Extension context invalidated が投げられることがある。全 runtime／local storage 呼び出しを
  // この境界で止め、利用者にはタブの再読み込みが必要だと画面上で知らせる。
  let extensionContextInvalidated = false, reloadNoticePending = false;
  const invalidContextError = (error) => /Extension context invalidated|context invalidated/i.test(String(error && error.message || error));
  function showReloadNotice() {
    if (document.getElementById("cpw-reload-notice")) return;
    if (!document.body) { if (!reloadNoticePending) { reloadNoticePending = true; setTimeout(() => { reloadNoticePending = false; showReloadNotice(); }, 250); } return; }
    const el = document.createElement("div");
    el.id = "cpw-reload-notice"; el.setAttribute("role", "alert");
    el.textContent = "CopiloChatToolkit が更新されました。このページを再読み込みしてください。";
    el.style.cssText = "position:fixed;z-index:2147483647;left:50%;top:12px;transform:translateX(-50%);max-width:min(560px,92vw);padding:10px 14px;border:2px solid #8f1f2d;border-radius:9px;background:#fff;color:#1f2a5c;box-shadow:0 8px 28px rgba(0,0,0,.32);font:600 13px/1.5 'Segoe UI','Yu Gothic UI',sans-serif;text-align:center;";
    document.body.appendChild(el);
  }
  function containContextError(error) {
    if (invalidContextError(error)) { extensionContextInvalidated = true; showReloadNotice(); }
  }
  const storageFallback = (keys) => keys && !Array.isArray(keys) && typeof keys === "object" ? { ...keys } : {};
  function qGet(keys, callback) {
    const fallback = storageFallback(keys);
    let request;
    if (extensionContextInvalidated) request = Promise.resolve(fallback);
    else try { request = chrome.storage.local.get(keys); } catch (error) { containContextError(error); request = Promise.resolve(fallback); }
    const out = Promise.resolve(request).catch((error) => { containContextError(error); return fallback; });
    if (typeof callback === "function") void out.then(callback);
    return out;
  }
  function qSet(items) {
    if (extensionContextInvalidated) return Promise.resolve(false);
    try { return Promise.resolve(chrome.storage.local.set(items)).then(() => true).catch((error) => { containContextError(error); return false; }); }
    catch (error) { containContextError(error); return Promise.resolve(false); }
  }
  function qSend(message) {
    if (extensionContextInvalidated) return Promise.resolve(null);
    try { return Promise.resolve(chrome.runtime.sendMessage.call(chrome.runtime, message)).catch((error) => { containContextError(error); return null; }); }
    catch (error) { containContextError(error); return Promise.resolve(null); }
  }

  // ---- どの画面で動かすか ----
  const teamsContext = () => { try { return typeof cpwTeamsCopilotContext === "function" ? cpwTeamsCopilotContext() : null; } catch (_) { return null; } };
  const inTeamsFrame = () => { try { return typeof cpwInsideTeamsFrame === "function" && cpwInsideTeamsFrame(); } catch (_) { return false; } };
  const scopeRoot = () => { const c = teamsContext(); return c ? (c.root || c.feed || c.frame) : document; };
  const isChatPage = () => {
    try {
      if (teamsContext()) return true;
      if (typeof cpwConversationFromUrl === "function") return cpwConversationFromUrl(location.href);
      return typeof cpwChatFromUrl === "function" && cpwChatFromUrl(location.href);
    } catch (_) { return false; }
  };
  // OneNote の Copilot（resources.office.net の専用ページ）。判定は conversation-tools.js と同じ
  function isOneNoteCopilotPane() {
    try {
      if (inTeamsFrame()) return false;
      const u = new URL(location.href);
      const dedicated = /(^|\.)resources\.office\.net$/i.test(u.hostname) && /\/index_onenotejs\.html$/i.test(u.pathname);
      // OneNote の新しい実画面では、Copilot DOM が resources.office.net の孫 frame ではなく
      // jpc-onenote.officeapps.live.com/o/onenoteframe.aspx 自身へ描画される。URL だけで広げず、
      // OneNote ホストと専用 editor id の組み合わせで限定する。
      const hostFrame = /(^|[.-])onenote\.officeapps\.live\.com$/i.test(u.hostname) && /\/o\/onenoteframe\.aspx$/i.test(u.pathname);
      if (!dedicated && !hostFrame) return false;
      return !!document.querySelector("#m365-chat-editor-target-element[role='textbox']");
    } catch (_) { return false; }
  }
  // SharePoint・OneDrive の Copilot（/_layouts/15/chat.aspx の中）。判定は conversation-tools.js と同じ
  function isSpoCopilotPane() {
    try {
      if (inTeamsFrame()) return false;
      if (!/(^|\.)sharepoint\.com$/i.test(location.hostname) || !/\/_layouts\/15\/chat\.aspx$/i.test(location.pathname)) return false;
      return !!document.querySelector("#copilot-chat-input,#ChatWrapperId") || !!document.querySelector(
        "[data-cluster='chat-input.root'],[role='feed'][data-automation-id='chat-view-transcript']");
    } catch (_) { return false; }
  }
  const isOfficePane = () => (!inTeamsFrame() && !!document.querySelector("#sessionPaneCloseButton") && !!document.querySelector(".fai-CopilotProvider"))
    || isOneNoteCopilotPane() || isSpoCopilotPane();
  const active = () => (!inTeamsFrame() || !!teamsContext()) && (isChatPage() || isOfficePane());
  // 機能のオン・オフ（feature-flags.js）。読み込めないときは、従来どおりすべてオンとして動く
  const feat = (id) => { try { return !globalThis.cpwFeatures || globalThis.cpwFeatures.on(id); } catch (_) { return true; } };
  // チェーンは順番待ちの仕組みで送るため、順番待ちがオフの間は使えない
  const featChain = () => feat("chain") && feat("queue");
  const featBatchView = () => feat("batch") || feat("schedule");
  // 一括実行とスケジュールは、Copilot の入力欄を持つ Microsoft 365 製品で共通に使う。
  const BATCH_PRODUCTS = ["excel", "word", "powerpoint", "onenote", "sharepoint", "chat"];
  const BATCH_LABEL = { excel: "Excel", word: "Word", powerpoint: "PowerPoint", onenote: "OneNote", sharepoint: "SharePoint/OneDrive", chat: "Copilot Chat" };
  function batchHostProduct() {
    try {
      if (isChatPage()) return "chat";
      if (isSpoCopilotPane()) return "sharepoint";
      if (isOneNoteCopilotPane()) return "onenote";
      const ao = location.ancestorOrigins;
      if (ao) for (let i = 0; i < ao.length; i++) { const p = cpwProductFromHost(new URL(ao[i]).hostname); if (p) return p; }
      const p = cpwProductFromUrl(location.href);
      return BATCH_PRODUCTS.includes(p) ? p : null;
    } catch (_) { return null; }
  }
  const isBatchPane = () => active() && !!batchHostProduct();
  const UI_SEL = "#cpw-q,#cpw-qpill,#cpw-toolpill,#cpw-comparepill,#cpw-zippill,#cpw-ziptoast,#cpw-zipdlg,#cpw-zipmodedlg,#cpw-zipstructdlg,#cpw-zipselectdlg,#cpw-chains,#cpw-workflows";
  const inUi = (n) => { const el = n && (n.nodeType === 1 ? n : n.parentElement); return !!(el && el.closest(UI_SEL)); };
  const shown = (el) => { if (!el || !el.isConnected) return false; const r = el.getBoundingClientRect(); return r.width > 0 && r.height > 0; };
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const labelOf = (b) => [b.getAttribute("aria-label"), b.getAttribute("title"), b.getAttribute("data-testid")].join(" ");

  // ---- 入力欄 ----
  function findComposer() {
    const teams = teamsContext();
    if (teams) return shown(teams.composer) ? teams.composer : null;
    try { if (typeof cpwTeamsTopPage === "function" && cpwTeamsTopPage()) return null; } catch (_) {}
    try {
      if (isChatPage() && typeof cpwFindPrimaryComposer === "function") return cpwFindPrimaryComposer();
    } catch (_) {}
    // SharePoint・OneDrive と OneNote は、入力欄の場所が決まっているので、それを使う
    const fixed = document.querySelector("[data-cluster='chat-input.root'] [data-cluster='chat-input.editor'] [contenteditable='true'][role='textbox'],#copilot-chat-input [contenteditable='true'],#copilot-chat-input textarea,#m365-chat-editor-target-element[contenteditable='true']");
    if (fixed && shown(fixed) && !inUi(fixed)) return fixed;
    let best = null, y = -1;
    for (const el of document.querySelectorAll("[contenteditable='true'],textarea")) {
      if (inUi(el) || el.closest("[role='dialog'],[class*='cpw-'],[id^='cpw-']") || !shown(el)) continue;
      const r = el.getBoundingClientRect();
      if (r.width < 150) continue;
      if (r.bottom > y) { best = el; y = r.bottom; }
    }
    return best;
  }
  // 入力欄の枠。長い文で、文字を打つ部分そのものが入力欄の中でスクロールしていると、その高さは画面よりずっと大きくなる。
  // 高さは「画面に見えている部分」で比べる(スクロールの位置によって枠が見つからず、カプセルが画面の外に行くのを防ぐ)
  function composerFrame(ed) {
    const teams = teamsContext();
    if (teams && ed === teams.composer) return { el: teams.frame, box: teams.frame.getBoundingClientRect(), btns: [...teams.frame.querySelectorAll("button,[role='button']")].filter((b) => shown(b) && !inUi(b)) };
    const er = ed.getBoundingClientRect();
    const exact = ed.closest("[data-cluster='chat-input.root']");
    if (exact) return { el: exact, box: exact.getBoundingClientRect(), btns: [...exact.querySelectorAll("button,[role='button']")].filter((b) => shown(b) && !inUi(b)) };
    let vis = er.height;
    for (let p = ed.parentElement, i = 0; p && i < 6; p = p.parentElement, i++) {
      if (/(auto|scroll|hidden|clip)/.test(getComputedStyle(p).overflowY)) { const pr = p.getBoundingClientRect(); vis = Math.max(0, Math.min(er.bottom, pr.bottom) - Math.max(er.top, pr.top)); break; }
    }
    for (let p = ed.parentElement, i = 0; p && i < 10; p = p.parentElement, i++) {
      const btns = [...p.querySelectorAll("button,[role='button']")].filter((b) => shown(b) && !inUi(b));
      const r = p.getBoundingClientRect();
      if (btns.length && r.width >= er.width && r.height > vis + 8 && r.top > -4 && r.height < window.innerHeight) return { el: p, box: r, btns };
    }
    return { el: ed.parentElement, box: er, btns: [] };
  }
  // カプセルを置く基準は、文字入力部分だけでなく、Copilot 自身の添付カード列も含む入力欄全体。
  // conversation-tools が付けた印を優先し、ない場合は入力枠の外にある添付らしい部品を含む近い祖先を使う。
  function composerPlacement(c) {
    const inner = composerFrame(c), ir = inner.box;
    const exact = c.closest("[data-cluster='chat-input.root']");
    if (exact && shown(exact)) return { ...inner, el: exact, box: exact.getBoundingClientRect(), how: "onedrive-chat-input-root", innerBox: ir, attachmentParts: exact.querySelectorAll("input[type='file']").length };
    const marked = [...document.querySelectorAll("[data-cpw-cwrap]")].find((el) => el.contains(c) && shown(el));
    if (marked) {
      const r = marked.getBoundingClientRect();
      if (r.width >= ir.width - 8 && r.width <= ir.width + 64 && r.height >= ir.height) return { ...inner, el: marked, box: r, how: "marked-composer-wrap", innerBox: ir };
    }
    const extraSel = "img,canvas,[role='listitem'],[data-testid*='attachment' i],[data-testid*='file' i],[class*='attachment' i],[class*='file-card' i]";
    for (let el = inner.el && inner.el.parentElement, i = 0; el && i < 7 && el !== document.body; el = el.parentElement, i++) {
      const r = el.getBoundingClientRect();
      if (r.width < ir.width - 8) continue;
      if (r.width > ir.width + 64 || r.height > window.innerHeight * 0.8) break;
      if (el.querySelectorAll("[contenteditable='true'],textarea").length > 1) break;
      const extras = [...el.querySelectorAll(extraSel)].filter((x) => !inner.el.contains(x) && shown(x));
      if (extras.length && r.height > ir.height + 8) return { ...inner, el, box: r, how: "attachment-ancestor", innerBox: ir, attachmentParts: extras.length };
    }
    return { ...inner, how: "composer-frame", innerBox: ir, attachmentParts: 0 };
  }
  const composerText = (c) => (c.tagName === "TEXTAREA" ? c.value : (c.innerText || "")).replace(/[\u200b\ufeff]/g, "").trim();

  // ---- 直前に実際に送信したプロンプト ----
  // 確認カードを、同じタブ・同じ会話で直前に実際に送信したプロンプトへ結び付ける。
  // 入力欄へ入れただけでは送信扱いにせず、送信ボタンまたは送信キーで入力欄が空になった時点だけを記録する。
  const PROMPT_PAGE_TOKEN = "page-" + Math.random().toString(36).slice(2) + Date.now().toString(36);
  function promptContextKey() {
    let url = String(location.href || "");
    try { const u = new URL(location.href); u.hash = ""; url = u.origin + u.pathname + u.search; } catch (_) {}
    const c = findComposer();
    const attrs = ["data-conversation-id", "data-chat-id", "data-thread-id", "data-session-id"];
    for (let el = c, depth = 0; el && depth < 12; el = el.parentElement, depth++) {
      for (const name of attrs) { const value = String(el.getAttribute?.(name) || "").trim(); if (value) return url + "|" + name + "=" + value; }
    }
    return url;
  }
  let pendingCatalogDraft = null, lastSubmittedPrompt = null;
  function rememberCatalogDraft(key, template, text) {
    pendingCatalogDraft = { key: String(key || ""), template: String(template || ""), text: String(text || ""), at: Date.now() };
  }
  function rememberPromptSubmission(text, source) {
    const prompt = String(text || "").trim(); if (!prompt) return null;
    const draft = pendingCatalogDraft && Date.now() - pendingCatalogDraft.at < 30 * 60 * 1000 && pendingCatalogDraft.text.trim() === prompt ? pendingCatalogDraft : null;
    lastSubmittedPrompt = { text: prompt, source: String(source || "manual"), at: Date.now(), pageToken: PROMPT_PAGE_TOKEN, contextKey: promptContextKey(), catalogKey: draft ? draft.key : "", template: draft ? draft.template : "" };
    pendingCatalogDraft = null;
    return { ...lastSubmittedPrompt };
  }
  const recentSubmittedPrompt = (maxAgeMs = 10 * 60 * 1000) => lastSubmittedPrompt && Date.now() - lastSubmittedPrompt.at <= maxAgeMs ? { ...lastSubmittedPrompt } : null;
  globalThis.__cpwPromptSubmission = { version: "2.0.0", pageToken: PROMPT_PAGE_TOKEN, contextKey: promptContextKey, rememberCatalogDraft, rememberPromptSubmission, recent: recentSubmittedPrompt };

  // ---- 応答中かどうか ----
  const STOP_STRONG = /(応答|生成|回答|返信).{0,4}(停止|中止)|stop\s*(generating|responding|response)/i;
  const STOP_NEAR = /停止|中止|\bstop\b/i;
  const SEND_RE = /送信|\bsend\b|submit/i;
  function stopButton() {
    for (const b of scopeRoot().querySelectorAll("button,[role='button']")) {
      if (inUi(b) || !shown(b)) continue;
      if (STOP_STRONG.test(labelOf(b))) return b;
    }
    const c = findComposer();
    if (c) for (const b of composerFrame(c).btns) if (STOP_NEAR.test(labelOf(b))) return b;
    return null;
  }
  const isGenerating = () => !!stopButton();
  function sendButton(c) {
    for (const b of composerFrame(c).btns) {
      const l = labelOf(b);
      if (SEND_RE.test(l) && !STOP_NEAR.test(l)) return b;
    }
    return null;
  }
  const enabled = (b) => b && !b.disabled && b.getAttribute("aria-disabled") !== "true";

  // ---- 入力欄に文字を入れる・消す ----
  function selectAllIn(c) {
    c.focus();
    if (c.tagName === "TEXTAREA") { c.select(); return; }
    const rg = document.createRange(); rg.selectNodeContents(c);
    const sel = getSelection(); sel.removeAllRanges(); sel.addRange(rg);
  }
  function caretToEnd(c) {
    c.focus();
    if (c.tagName === "TEXTAREA") { c.setSelectionRange(c.value.length, c.value.length); return; }
    const rg = document.createRange(); rg.selectNodeContents(c); rg.collapse(false);
    const sel = getSelection(); sel.removeAllRanges(); sel.addRange(rg);
  }
  function clearComposer(c) {
    if (c.tagName === "TEXTAREA") {
      const set = Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, "value").set;
      set.call(c, ""); c.dispatchEvent(new Event("input", { bubbles: true })); return;
    }
    selectAllIn(c); document.execCommand("delete");
  }
  // 今の選択範囲（またはカーソルの位置）に文を入れる
  async function insertAtSelection(c, text) {
    if (c.tagName === "TEXTAREA") {
      c.setRangeText(text, c.selectionStart, c.selectionEnd, "end");
      c.dispatchEvent(new Event("input", { bubbles: true })); return;
    }
    const before = composerText(c);
    // 貼り付けとして入れる（改行を含む文も崩れにくい）
    try {
      const dt = new DataTransfer(); dt.setData("text/plain", text);
      c.dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true, cancelable: true }));
    } catch (_) {}
    await sleep(120);
    if (composerText(c) === before) document.execCommand("insertText", false, text);
  }
  async function putText(c, text) {
    if (c.tagName === "TEXTAREA") {
      const set = Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, "value").set;
      set.call(c, text); c.dispatchEvent(new Event("input", { bubbles: true })); return;
    }
    selectAllIn(c);
    await insertAtSelection(c, text);
  }
  // 送らずに入力欄に入れる。書きかけの文があれば、その後ろに改行して足す
  async function placeInComposer(text) {
    const c = findComposer();
    if (!c) return false;
    if (composerText(c)) { caretToEnd(c); await insertAtSelection(c, "\n" + text); }
    else await putText(c, text);
    caretToEnd(c);
    return true;
  }
  // ---- 画像の添付(貼り付けとして入れる) ----
  const ATT_RE = /添付ファイル|attachment|\.(png|jpe?g|gif|webp)\b|^image_/i;
  function attachCount(c) {
    const f = composerFrame(c);
    const labelled = [...f.el.querySelectorAll("button,[role='button'],[role='listitem'],img")].filter((b) => shown(b) && !inUi(b) && ATT_RE.test(labelOf(b) + " " + (b.getAttribute("alt") || ""))).length;
    return labelled;
  }
  // Copilot は添付ファイルの拡張子で形式を判断する。クリップボードの画像は「貼り付け画像 12:34:56」のような
  // 拡張子のない名前で保存していたため、実行時に「この形式は対応していません」となっていた。
  // ファイルにするときに、ファイル名に使えない文字を置き換え、画像の種類に合った拡張子を必ず付ける。
  const IMG_EXT = { "image/png": "png", "image/jpeg": "jpg", "image/jpg": "jpg", "image/gif": "gif", "image/webp": "webp", "image/bmp": "bmp" };
  function attachFileName(name, mime) {
    let n = String(name || "image").replace(/[\\/:*?"<>|\u0000-\u001f]/g, "-").replace(/\s+/g, " ").trim() || "image";
    const ext = IMG_EXT[String(mime || "").toLowerCase()] || "png";
    if (!/\.(png|jpe?g|gif|webp|bmp)$/i.test(n)) n += "." + ext;
    return n;
  }
  function dataUrlToFile(d, name) {
    const m = /^data:([^;,]+)?(;base64)?,(.*)$/.exec(d || ""); if (!m) return null;
    const bin = atob(m[3]), u8 = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
    const mime = m[1] || "image/png";
    return new File([u8], attachFileName(name, mime), { type: mime });
  }
  let lastAttachInfo = "";
  // 入力欄まわりの「添付された」しるし(画像・添付ボタン・ファイル名を含むラベル)
  function attachState(c, names) {
    const f = composerFrame(c).el, scope = f && f.parentElement ? f.parentElement : f;
    const imgs = [...scope.querySelectorAll("img,canvas")].filter((x) => shown(x) && !inUi(x)).length;
    const btns = [...scope.querySelectorAll("button,[role='button'],[role='listitem']")].filter((x) => shown(x) && !inUi(x));
    const labels = btns.map((x) => (labelOf(x) + " " + (x.textContent || "")).trim());
    const named = names.some((n) => labels.some((l) => l.toLowerCase().includes(n)));
    return { imgs, btnCount: btns.length, att: attachCount(c), named, labels };
  }
  const attachChanged = (now, before) => now.named || now.imgs > before.imgs || now.att > before.att || now.btnCount > before.btnCount;
  async function waitAttach(c, before, names, ms) {
    for (let t = 0; t < ms; t += 250) { if (attachChanged(attachState(c, names), before)) { await sleep(1200); return true; } await sleep(250); }
    return false;
  }
  async function attachImages(c, images) {
    return attachFileList(c, images.map((im) => dataUrlToFile(im.data, im.name)).filter(Boolean));
  }
  // 書きかけの復元(conversation-tools.js)から、保存した貼り付け画像を元の入力欄へ戻す。
  globalThis.__cpwAttachDraftImages = async (images) => { const c = findComposer(); return !!(c && await attachImages(c, Array.isArray(images) ? images : [])); };
  // File の一覧を入力欄に添付する(画像以外のファイルも可。2つの ZIP 機能でも使う)
  async function attachFileList(c, files) {
    if (!files.length) return true;
    const names = files.map((f) => f.name.toLowerCase().slice(0, 14));
    const before = attachState(c, names);
    const mkdt = () => { const dt = new DataTransfer(); files.forEach((f) => dt.items.add(f)); return dt; };
    const tried = [];
    // 1) 貼り付け
    c.focus(); caretToEnd(c);
    try { c.dispatchEvent(new ClipboardEvent("paste", { clipboardData: mkdt(), bubbles: true, cancelable: true })); tried.push("paste"); } catch (e) { tried.push("paste×"); }
    if (await waitAttach(c, before, names, 5000)) return true;
    // 2) ドラッグ&ドロップ
    try {
      const fr = composerFrame(c).el || c, dt = mkdt();
      for (const t of ["dragenter", "dragover", "drop"]) fr.dispatchEvent(new DragEvent(t, { dataTransfer: dt, bubbles: true, cancelable: true }));
      tried.push("drop");
    } catch (e) { tried.push("drop×"); }
    if (await waitAttach(c, before, names, 5000)) return true;
    // 3) ファイル選択の入力欄(あれば)
    try {
      const inp = [...document.querySelectorAll("input[type=file]")].find((x) => !inUi(x));
      if (inp) { inp.files = mkdt().files; inp.dispatchEvent(new Event("change", { bubbles: true })); inp.dispatchEvent(new Event("input", { bubbles: true })); tried.push("input"); }
      else tried.push("input無し");
    } catch (e) { tried.push("input×"); }
    if (await waitAttach(c, before, names, 5000)) return true;
    const now = attachState(c, names);
    lastAttachInfo = "試した方法: " + tried.join("→") + " / 周辺ボタン数 " + before.btnCount + "→" + now.btnCount + " / 画像要素 " + before.imgs + "→" + now.imgs +
      " / ボタン: " + now.labels.slice(0, 8).map((s) => s.slice(0, 30)).join(" | ");
    return false;
  }

  // ---- 画像の取り込み(クリップボードの貼り付け・ファイル選択)と、チップ表示 ----
  const IMG_MAX = 5, IMG_TOTAL = 8e6;
  function quickHash(text) {
    let x = 2166136261; for (let i = 0; i < String(text || "").length; i++) { x ^= String(text).charCodeAt(i); x = Math.imul(x, 16777619); }
    return "fnv1a32:" + (x >>> 0).toString(16).padStart(8, "0");
  }
  function attachmentMeta(images) {
    return (images || []).map((im) => ({ name: String(im.name || "attachment").slice(0, 200),
      size: im.data ? Math.max(0, Math.floor((String(im.data).split(",")[1] || "").length * 3 / 4)) : null,
      fingerprint: im.data ? quickHash(im.data) : null }));
  }
  const fileToImg = (f) => new Promise((r) => { const fr = new FileReader(); fr.onload = () => r({ name: f.name || "image", data: fr.result }); fr.onerror = () => r(null); fr.readAsDataURL(f); });
  const stamp = () => { const d = new Date(); return String(d.getHours()).padStart(2, "0") + ":" + String(d.getMinutes()).padStart(2, "0") + ":" + String(d.getSeconds()).padStart(2, "0"); };
  async function imgsFromPaste(e) {
    const out = [];
    for (const it of [...((e.clipboardData && e.clipboardData.items) || [])]) {
      if (it.kind === "file" && /^image\//.test(it.type)) {
        const f = it.getAsFile(); if (!f) continue;
        const im = await fileToImg(f); if (im) { if (!f.name || /^image\.(png|jpe?g)$/i.test(f.name)) im.name = attachFileName("貼り付け画像_" + stamp().replace(/:/g, ""), f.type); out.push(im); }
      }
    }
    return out;
  }
  // list に追加(上限つき)。追加できたら true
  function addImgs(list, add) {
    let total = list.reduce((a, x) => a + (x.data || "").length, 0), ok = false;
    for (const im of add) { if (list.length >= IMG_MAX || total + im.data.length > IMG_TOTAL) break; list.push(im); total += im.data.length; ok = true; }
    return ok;
  }
  function pasteInto(el, list, after) {
    el.addEventListener("paste", async (e) => {
      const has = [...((e.clipboardData && e.clipboardData.items) || [])].some((i) => i.kind === "file" && /^image\//.test(i.type));
      if (!has) return;
      e.preventDefault(); e.stopPropagation();
      const ims = await imgsFromPaste(e);
      if (!addImgs(list, ims)) setStatus("画像を追加できませんでした(最大5枚・合計約6MB)");
      after();
    });
  }
  function imgChips(list, after) {
    const box = h("div", { style: "display:flex;flex-wrap:wrap;gap:4px;margin:2px 0" });
    list.forEach((im, i) => box.append(h("span", { style: "border:1px solid rgba(127,127,127,.45);border-radius:10px;padding:0 6px;font-size:11px;white-space:nowrap" }, "🖼 " + im.name.slice(0, 22) + " ",
      h("a", { href: "#", text: "✕", title: "この画像を外す", onclick: (e) => { e.preventDefault(); list.splice(i, 1); after(); } }))));
    return box;
  }
  function pickImages(list, after) {
    const inp = h("input", { type: "file", accept: "image/*", multiple: "multiple", style: "display:none" });
    inp.onchange = async () => { const ims = (await Promise.all([...inp.files].map(fileToImg))).filter(Boolean); addImgs(list, ims); after(); };
    return h("span", {}, h("button", { class: "cpw-b", type: "button", text: "＋ 画像", title: "ファイルから選ぶ(スクリーンショットは、入力欄で Ctrl+V でも貼り付けられます)", onclick: () => inp.click() }), inp);
  }
  // 戻り値："ok"・"busy"（まだ送れない）・"typing"（書きかけの文字がある）・"fail"
  async function sendText(text, images) {
    const c = findComposer();
    if (!c) return "fail";
    if (composerText(c)) return "typing";
    await putText(c, text);
    await sleep(300);
    if (!composerText(c)) return "fail";
    if (images && images.length && !(await attachImages(c, images))) { clearComposer(c); return "noimage"; }
    let b = null;
    for (let i = 0; i < 10; i++) { b = sendButton(c); if (enabled(b) || isGenerating()) break; await sleep(150); }
    if (isGenerating() || (b && !enabled(b))) { clearComposer(c); return "busy"; }
    rememberPromptSubmission(text, "queue-or-chain");
    if (b) b.click();
    else {
      const ev = new KeyboardEvent("keydown", { key: "Enter", code: "Enter", keyCode: 13, which: 13, bubbles: true, cancelable: true, composed: true });
      Object.defineProperty(ev, "__cpwPass", { value: true });
      c.dispatchEvent(ev);
    }
    for (let i = 0; i < 20; i++) { await sleep(150); const cc = findComposer(); if (!cc || !composerText(cc)) return "ok"; }
    clearComposer(c);
    return "fail";
  }
  // 利用者が直接送信ボタンを押した場合。click の既定処理より前なので、消える前の本文を取得できる。
  document.addEventListener("click", (e) => {
    const c = findComposer(); if (!c) return;
    const b = sendButton(c), t = e.target && (e.target.nodeType === 1 ? e.target : e.target.parentElement);
    if (b && t && (t === b || b.contains(t)) && enabled(b)) rememberPromptSubmission(composerText(c), e.isTrusted ? "manual-button" : "toolkit-button");
  }, true);
  // Enter は設定により改行にもなるため、入力欄が実際に空になったことを確認してから送信として記録する。
  document.addEventListener("keydown", (e) => {
    if (e.key !== "Enter" || e.isComposing || e.keyCode === 229 || e.shiftKey || e.altKey) return;
    const c = findComposer(), t = (e.composedPath && e.composedPath()[0]) || e.target;
    if (!c || !(t === c || c.contains?.(t))) return;
    const text = composerText(c); if (!text) return;
    let tries = 0;
    const verify = () => {
      if (!c.isConnected || !composerText(c) || isGenerating()) { rememberPromptSubmission(text, e.ctrlKey || e.metaKey ? "manual-ctrl-enter" : "manual-enter"); return; }
      if (++tries < 8) setTimeout(verify, 50);
    };
    setTimeout(verify, 0);
  }, true);

  // ---- 順番待ち ----
  let queue = [];            // [{ id, text, images }]
  let paused = false, phase = "idle", sentAt = 0, lastBusy = 0, status = "", sending = false;
  let addDraft = { text: "", images: [] };
  let waitUserSend = false;  // 入力欄に入れた1つ目を、自分で送るまで続きを待つ
  let panelOpen = false, editingId = null;
  const CONFIRMATION_MODES = new Set(["off", "body-match", "own-request"]);
  const normalizeConfirmationMode = (value) => CONFIRMATION_MODES.has(String(value || "")) ? String(value) : "off";
  const confirmationModeLabel = (value) => ({ off: "オフ", "body-match": "本文一致のときだけ", "own-request": "自分の依頼で出たカードはすべて" }[normalizeConfirmationMode(value)]);
  let confirmationAutoApproveMode = "off";
  try { qGet({ cpwConfirmationAutoApproveMode: "off" }, (v) => { confirmationAutoApproveMode = normalizeConfirmationMode(v.cpwConfirmationAutoApproveMode); if (qEl || (chEl && chView.mode === "tools")) { if (qEl) render(); if (chEl) renderChains(); } }); } catch (_) {}
  try { chrome.storage.onChanged.addListener((ch, area) => { if (area === "local" && ch.cpwConfirmationAutoApproveMode) { confirmationAutoApproveMode = normalizeConfirmationMode(ch.cpwConfirmationAutoApproveMode.newValue); if (qEl) render(); if (chEl && chView.mode === "tools") renderChains(); } }); } catch (_) {}
  let queuePolicy = "global", queueContinueOnCancel = false, queueRun = null, activeRunStep = null;
  const newId = () => Math.random().toString(36).slice(2, 9);
  // 旧チェーン／再現パックの confirmationPolicy は読み込めるが、判定には使わない。
  const validPolicy = () => "global";
  function startQueueRun(meta, items) {
    if (queueRun) return;
    const m = meta || {};
    queueRun = { id: newId() + Date.now().toString(36), kind: m.kind || "queue", name: m.name || "", variables: m.variables || {},
      policy: "global", autoApprovalMode: confirmationModeLabel(confirmationAutoApproveMode), continueOnCancel: Object.prototype.hasOwnProperty.call(m, "continueOnCancel") ? m.continueOnCancel === true : queueContinueOnCancel, startedAt: new Date().toISOString() };
    runEvent("start", { run: { ...queueRun }, conditions: { url: location.href, product: curProduct ? curProduct() : null, itemCount: items.length } });
  }
  function finishActiveStep(result, reason) {
    if (!activeRunStep) return;
    runEvent("step-complete", { runId: queueRun && queueRun.id, stepId: activeRunStep.id, prompt: activeRunStep.text,
      result: result || "completed", reason: reason || "", answer: typeof lastAnswer === "function" ? lastAnswer() : "" });
    activeRunStep = null;
  }
  function finishQueueRun(result, reason) {
    finishActiveStep(result === "completed" ? "completed" : result, reason);
    if (!queueRun) return;
    runEvent("finish", { runId: queueRun.id, result, reason: reason || "" });
    queueRun = null;
  }
  function enqueue(texts, front, imgs, meta) {
    if (!feat("queue")) { zipToast("順番待ちはオフになっています。設定メニューの［機能］でオンにすると使えます。", "error", 8000); return; }
    const items = texts.map((t, i) => ({ id: newId(), text: t, images: ((imgs && imgs[i]) || []).slice() })).filter((x) => x.text.trim());
    if (!items.length) return;
    // 空の順番待ちに最初のプロンプトを入れたときは、一時停止の状態から始める（「▶ 再開」を押すまで送らない）
    const wasEmpty = !queue.length;
    queue = front ? [...items, ...queue] : [...queue, ...items];
    if (wasEmpty) startQueueRun(meta, items);
    if (wasEmpty) { paused = true; waitUserSend = false; setStatus("一時停止中です。「▶ 再開」を押すと順に送ります"); }
    panelOpen = true; render();
  }
  // ---- 完了の通知(順番待ち・チェーン) ----
  // 順番待ちから送ったプロンプトの回答がすべて終わったとき、ブラウザの通知で知らせる。止まったときも知らせる
  let runSent = 0, runNotified = false;
  function notifyQueue(title, message) {
    try { void qSend({ type: "cpw-notify", title, message }).catch(() => {}); } catch (_) {}
  }
  async function tickQueue() {
    if (!active()) { removeUi(); return; }
    checkConversation();
    place();
    // 順番待ちをオフにしている間は、送信を止める（並んでいる内容は消さず、オンに戻すと続きから動く）
    if (!feat("queue")) return;
    // 最後の1件を送ったあと(順番待ちが空)でも、「応答が始まるのを待つ」状態を解除する。これがないと、完了を検知できない
    if (phase === "waitStart" && !queue.length) {
      if (isGenerating()) { phase = "idle"; lastBusy = Date.now(); }
      else if (Date.now() - sentAt > 8000) phase = "idle";
    }
    // 送ったものの回答まで、すべて終わった(順番待ちが空で、応答中でもない)
    if (!queue.length && isGenerating()) lastBusy = Date.now();
    if (!sending && !paused && !queue.length && runSent > 0 && !runNotified && phase !== "waitStart" && !isGenerating() && Date.now() - lastBusy > 2500) {
      finishActiveStep("completed", "answer-finished");
      runNotified = true;
      notifyQueue("順番待ちが終わりました", runSent + " 件のプロンプトの回答が終わりました。");
      runSent = 0;
      finishQueueRun("completed", "queue-empty");
    }
    if (sending || paused || !queue.length) { if (!queue.length && phase !== "waitStart") { waitUserSend = false; setStatus(""); } return; }
    const gen = isGenerating();
    if (waitUserSend) {
      if (gen) { waitUserSend = false; lastBusy = Date.now(); setStatus("応答を待っています"); }
      else setStatus("入力欄の1つ目を送ると、続きを順に送ります");
      return;
    }
    if (phase === "waitStart") {
      if (gen) { phase = "idle"; lastBusy = Date.now(); setStatus("応答を待っています"); }
      else if (Date.now() - sentAt > 8000) phase = "idle";
      return;
    }
    if (gen) { lastBusy = Date.now(); setStatus("応答を待っています"); return; }
    if (Date.now() - lastBusy < 1500) return;
    finishActiveStep("completed", "next-step-ready");
    sending = true;
    const item = queue[0];
    setStatus("次のプロンプトを送ります…");
    const r = await sendText(item.text, item.images);
    sending = false;
    if (r === "ok") { queue.shift(); phase = "waitStart"; sentAt = Date.now(); setStatus("送信しました"); runSent++; runNotified = false;
      activeRunStep = { id: item.id, text: item.text }; runEvent("step-sent", { runId: queueRun && queueRun.id, stepId: item.id, prompt: item.text, attachments: attachmentMeta(item.images || []) }); }
    else if (r === "busy") { lastBusy = Date.now(); setStatus("応答を待っています"); runEvent("retry", { runId: queueRun && queueRun.id, stepId: item.id, reason: "Copilot is busy" }); }
    else if (r === "typing") { setStatus("入力欄に書きかけの文字があるので待っています"); runEvent("stop", { runId: queueRun && queueRun.id, reason: "composer-has-draft" }); }
    else if (r === "noimage") { paused = true; setStatus("画像を添付できなかったので一時停止しました(" + lastAttachInfo.slice(0, 80) + ")"); notifyQueue("順番待ちが止まりました", "画像を添付できなかったので一時停止しました。残り " + queue.length + " 件です。"); runEvent("stop", { runId: queueRun && queueRun.id, reason: "attachment-failed", detail: lastAttachInfo }); }
    else { paused = true; setStatus("送信できなかったので一時停止しました"); notifyQueue("順番待ちが止まりました", "送信できなかったので一時停止しました。残り " + queue.length + " 件です。"); runEvent("stop", { runId: queueRun && queueRun.id, reason: "send-failed", detail: r }); }
    render();
  }
  setInterval(tickQueue, 700);

  // 会話が切り替わったら一時停止する（別の会話に送らないため）
  let convKey = null;
  function currentConv() {
    if (isChatPage()) return location.pathname;
    const first = document.querySelector("[class*='CopilotMessage__content']");
    return first ? (first.innerText || "").replace(/\s+/g, "").slice(0, 40) : "";
  }
  function checkConversation() {
    const k = currentConv();
    if (convKey === null) { convKey = k; return; }
    const changed = isChatPage() ? k !== convKey
      : (convKey && !(k.startsWith(convKey) || convKey.startsWith(k)));
    if (changed && queue.length && !paused) { paused = true; waitUserSend = false; setStatus("会話が切り替わったので一時停止しました"); render(); }
    convKey = k;
  }
  function setStatus(s) { if (s === status) return; status = s; const el = qEl && qEl.querySelector(".cpw-qs"); if (el) el.textContent = s; }

  // ---- チェーン（保存した手順） ----
  let chains = [];
  let lastVars = {};         // { チェーンの id: { 変数名: 前回入れた中身 } }
  qGet({ cpwChains: [], cpwChainVars: {} }, (v) => { chains = v.cpwChains || []; lastVars = v.cpwChainVars || {}; });
  chrome.storage.onChanged.addListener((ch, area) => {
    if (area !== "local") return;
    if (ch.cpwChains) { chains = ch.cpwChains.newValue || []; if (chEl) renderChains(); }
    if (ch.cpwChainVars) lastVars = ch.cpwChainVars.newValue || {};
  });
  const saveChains = () => qSet({ cpwChains: chains });
  function rememberVars(ch, vals) {
    lastVars[ch.id] = { ...(lastVars[ch.id] || {}), ...vals };
    // 消したチェーンの記録は残さない
    for (const k of Object.keys(lastVars)) if (!chains.some((c) => c.id === k)) delete lastVars[k];
    qSet({ cpwChainVars: lastVars });
  }
  const varsOf = (steps) => [...new Set(steps.join("\n").match(/\{\{\s*[^{}]+?\s*\}\}/g) || [])].map((v) => v.replace(/^\{\{\s*|\s*\}\}$/g, ""));
  const fillVars = (s, vals) => s.replace(/\{\{\s*([^{}]+?)\s*\}\}/g, (m, k) => (k in vals ? vals[k] : m));

  // ---- 見た目 ----
  function css() {
    if (document.getElementById("cpw-q-style")) return;
    const st = document.createElement("style");
    st.id = "cpw-q-style";
    st.textContent = `
      #cpw-q,#cpw-qpill,#cpw-toolpill,#cpw-comparepill,#cpw-chains{ font:13px/1.45 "Segoe UI","Yu Gothic UI",sans-serif; box-sizing:border-box; }
      #cpw-q *,#cpw-chains *{ box-sizing:border-box; }
      :root{ --cpw-action-band:linear-gradient(90deg,#171b4d 0%,#3d1e45 45%,#68213d 75%,#a72631 100%); }
      #cpw-qpill{ position:fixed; z-index:2147483004; border-radius:14px; padding:2px 10px; cursor:pointer; font-size:12px; opacity:.75; }
      #cpw-qpill:hover{ opacity:1; }
      #cpw-toolpill{ position:fixed; z-index:2147483004; border-radius:14px; padding:2px 10px; cursor:pointer; font-size:12px; opacity:.75; }
      #cpw-toolpill:hover{ opacity:1; }
      #cpw-comparepill{ position:fixed; z-index:2147483004; border-radius:14px; padding:2px 10px; cursor:pointer; font-size:12px; opacity:.75; }
      #cpw-comparepill:hover{ opacity:1; }
      #cpw-zippill{ position:fixed; z-index:2147483004; border-radius:14px; padding:2px 10px;
        cursor:pointer; font:12px/1.45 "Segoe UI","Yu Gothic UI",sans-serif; opacity:.75; box-sizing:border-box; }
      /* 入力欄右上の全カプセルは、テーマ面を内側に保ち、外周 1px だけを共通グラデーションにする。
         place() は background shorthand を使わず --cpw-capsule-bg だけを更新するため、製品をまたいでも枠が消えない。 */
      :is(#cpw-qpill,#cpw-toolpill,#cpw-comparepill,#cpw-zippill){
        --cpw-capsule-bg:Canvas; border:1px solid transparent;
        background-color:var(--cpw-capsule-bg); background-image:linear-gradient(var(--cpw-capsule-bg),var(--cpw-capsule-bg)),var(--cpw-action-band);
        background-origin:border-box; background-clip:padding-box,border-box; box-shadow:none;
      }
      #cpw-zippill:hover{ opacity:1; }
      #cpw-zippill[data-busy="1"]{ cursor:progress; opacity:1; }
      #cpw-qpill[data-cpw-capsule-hidden="1"],#cpw-toolpill[data-cpw-capsule-hidden="1"],#cpw-comparepill[data-cpw-capsule-hidden="1"],#cpw-zippill[data-cpw-capsule-hidden="1"]{ display:none !important; }
      #cpw-ziptoast{ position:fixed; z-index:2147483005; max-width:min(520px,90vw); padding:8px 12px; border-radius:8px; white-space:pre-wrap;
        font:12px/1.5 "Segoe UI","Yu Gothic UI",sans-serif; box-shadow:0 6px 20px rgba(0,0,0,.22); border:1px solid rgba(127,127,127,.4); box-sizing:border-box; }
      #cpw-ziptoast[data-kind="error"]{ border-color:#c50f1f; border-left:4px solid #c50f1f; }
      #cpw-ziptoast[data-kind="ok"]{ border-left:4px solid #107c41; }
      #cpw-ziptoast[data-kind="busy"]{ border-left:4px solid var(--cpw-accent,#0f6cbd); }
      #cpw-q{ position:fixed; z-index:2147483004; display:flex; flex-direction:column; border-radius:10px; overflow:hidden;
        border:1px solid rgba(127,127,127,.4); box-shadow:0 6px 20px rgba(0,0,0,.22); max-height:46vh; }
      #cpw-q[data-cpw-suspended="1"],#cpw-chains[data-cpw-suspended="1"],#cpw-qpill[data-cpw-suspended="1"],#cpw-toolpill[data-cpw-suspended="1"],#cpw-comparepill[data-cpw-suspended="1"],#cpw-zippill[data-cpw-suspended="1"]{ visibility:hidden !important; pointer-events:none !important; }
      /* Copilot の履歴ドロワー自体が role=dialog の画面でも、ドロワー内に差し込んだ
         #cpw-extra / #cpw-filter と、そのフォルダーメニューは操作できるようにする。
         標準モーダルの後ろへ退避するのは、画面上に固定・浮動表示する拡張 UI だけ。 */
      html[data-cpw-native-modal="1"] :is(#cpw-q,#cpw-chains,#cpw-qpill,#cpw-toolpill,#cpw-comparepill,#cpw-zippill,#cpw-ziptoast,#cpw-zipdlg,#cpw-zipmodedlg,#cpw-zipstructdlg,#cpw-zipselectdlg,#cpw-workflows,#cpw-layer,#cpw-rail,#cpw-tip,#cpw-map,#cpw-histbadge,#cpw-pop,#cpw-draft,#cpw-blk-layer,#cpw-automation-confirm,#cpw-catalog-import,#cpw-catalog-restore,[id^="copilot-model-"]){ visibility:hidden !important; pointer-events:none !important; }
      #cpw-q .hd{ display:flex; align-items:center; gap:6px; padding:6px 8px 6px 12px; border-bottom:1px solid rgba(127,127,127,.25); }
      #cpw-q .hd b{ white-space:nowrap; }
      #cpw-q .cpw-qs{ flex:1; min-width:0; opacity:.7; font-size:12px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
      .cpw-b{ border:1px solid rgba(127,127,127,.45); background:transparent; color:inherit; border-radius:6px; padding:2px 8px;
        cursor:pointer; font:inherit; font-size:12px; white-space:nowrap; }
      .cpw-b:hover{ background:rgba(127,127,127,.15); }
      .cpw-b.pri{ background-color:#171b4d; background-image:var(--cpw-action-band); border-color:transparent; color:#fff; font-weight:600; }
      .cpw-b.pri:hover{ filter:brightness(1.08); }
      .cpw-b:disabled{ opacity:.4; cursor:default; }
      .cpw-i{ border:none; background:transparent; color:inherit; cursor:pointer; opacity:.55; padding:2px 5px; border-radius:4px; font-size:13px; line-height:1; }
      .cpw-i:hover{ opacity:1; background:rgba(127,127,127,.18); }
      .cpw-close{ width:28px; height:28px; display:inline-flex; align-items:center; justify-content:center; padding:0; font-size:18px; line-height:1; }
      /* 送信ボタンの2色は カスタムテーマのときだけ。テーマなし（デフォルト）では Copilot 本来の見た目のままにする */
      html[data-cpw-look="custom"] button[data-cpw-send]{ background-color:#171b4d !important; background-image:var(--cpw-action-band) !important; border-color:transparent !important; color:#fff !important; }
      html[data-cpw-look="custom"] button[data-cpw-send] :is(svg,path){ color:inherit !important; fill:currentColor !important; }
      #cpw-q .ls{ overflow-y:auto; padding:4px; flex:1 1 auto; }
      #cpw-q .row{ display:flex; align-items:flex-start; gap:6px; padding:4px 6px; border-radius:6px; }
      #cpw-q .row:hover{ background:rgba(127,127,127,.12); }
      #cpw-q .row .n{ flex:0 0 auto; min-width:18px; text-align:right; opacity:.55; font-size:12px; padding-top:2px; }
      #cpw-q .row .t{ flex:1 1 auto; min-width:0; cursor:text; overflow:hidden; display:-webkit-box; -webkit-line-clamp:2;
        -webkit-box-orient:vertical; white-space:pre-wrap; word-break:break-all; }
      #cpw-q .row.next .n{ color:var(--cpw-accent,#0f6cbd); opacity:1; font-weight:700; }
      #cpw-q textarea,#cpw-chains textarea,#cpw-chains input[type=text]{ width:100%; font:inherit; color:inherit; background:transparent;
        border:1px solid rgba(127,127,127,.5); border-radius:6px; padding:4px 8px; outline:none; resize:vertical; }
      #cpw-q textarea:focus,#cpw-chains textarea:focus,#cpw-chains input[type=text]:focus{ border-color:var(--cpw-accent,#0f6cbd); }
      #cpw-q .add{ display:flex; gap:6px; padding:6px 8px; border-top:1px solid rgba(127,127,127,.25); align-items:flex-end; }
      #cpw-q .add textarea{ min-height:30px; height:30px; }
      #cpw-q .hint{ padding:6px 12px; opacity:.6; font-size:12px; }
      #cpw-chains{ position:fixed; z-index:2147483020; display:flex; flex-direction:column; border-radius:10px; overflow:hidden;
        border:1px solid rgba(127,127,127,.4); box-shadow:0 10px 40px rgba(0,0,0,.35); }
      #cpw-chains .hd{ display:flex; align-items:center; gap:8px; padding:10px 10px 8px 16px; border-bottom:1px solid rgba(127,127,127,.25); }
      #cpw-chains .hd b{ flex:1; font-size:14px; }
      #cpw-chains .bd{ overflow-y:auto; padding:8px 12px; flex:1 1 auto; }
      #cpw-chains .ft{ display:flex; gap:6px; justify-content:flex-end; padding:7px 12px; border-top:1px solid rgba(127,127,127,.25); flex-wrap:wrap; }
      #cpw-chains .ch{ display:flex; align-items:center; gap:8px; padding:8px; border-radius:8px; border:1px solid rgba(127,127,127,.25); margin-bottom:6px; }
      #cpw-chains .ch .nm{ flex:1; min-width:0; }
      #cpw-chains .ch .nm div:first-child{ font-weight:600; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
      #cpw-chains .ch .nm div:last-child{ font-size:12px; opacity:.65; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
      #cpw-chains .st{ display:flex; gap:6px; align-items:flex-start; margin:6px 0; }
      #cpw-chains .st .n{ flex:0 0 auto; width:20px; text-align:right; opacity:.6; padding-top:5px; }
      #cpw-chains .st textarea{ min-height:52px; }
      #cpw-chains .st .ops{ display:flex; flex-direction:column; }
      #cpw-chains label.f{ display:block; margin:10px 0 4px; font-size:12px; opacity:.8; }
      #cpw-chains .note{ font-size:12px; opacity:.65; margin:4px 0 8px; }
      #cpw-chains .prev{ white-space:pre-wrap; word-break:break-all; font-size:12px; padding:8px; border-radius:6px;
        border:1px dashed rgba(127,127,127,.45); margin-top:10px; max-height:160px; overflow:auto; }
      #cpw-chains .empty{ opacity:.6; padding:12px 0; }
      #cpw-chains .prev .var{ background:var(--cpw-accent-soft,rgba(15,108,189,.25)); border-bottom:2px solid var(--cpw-accent,#0f6cbd); border-radius:3px; padding:0 2px; }
      #cpw-chains .prev .var.empty{ background:rgba(242,180,0,.18); border-bottom:2px dashed #f2b400; opacity:.9; }
      #cpw-chains .ft .warn{ flex:1; font-size:12px; color:#f2b400; align-self:center; }
      #cpw-chains .cpw-batch-tabs{display:flex;gap:4px;padding:3px;border-radius:8px;background:rgba(127,127,127,.10);margin-bottom:6px}
      #cpw-chains .cpw-batch-tabs .cpw-b{flex:1;padding:6px 8px;border-color:transparent}
      #cpw-chains .cpw-batch-step{border:1px solid rgba(127,127,127,.3);border-radius:8px;padding:7px 9px;margin:5px 0;background:rgba(127,127,127,.035)}
      #cpw-chains .cpw-batch-step-head{display:flex;align-items:center;gap:7px;margin-bottom:5px}
      #cpw-chains .cpw-batch-step-num{display:inline-flex;align-items:center;justify-content:center;flex:0 0 20px;width:20px;height:20px;border-radius:50%;background:var(--cpw-action-band);color:#fff;font-weight:700;font-size:11px}
      #cpw-chains .cpw-batch-step-title{font-weight:700;font-size:13px}
      #cpw-chains .cpw-batch-count{margin-left:auto;padding:2px 7px;border-radius:999px;background:rgba(15,108,189,.15);color:var(--cpw-accent,#0f6cbd);font-size:11px;font-weight:700;white-space:nowrap}
      #cpw-chains .cpw-batch-tools{border:1px dashed rgba(127,127,127,.35);border-radius:7px;margin:4px 0 6px;padding:0 9px}
      #cpw-chains .cpw-batch-tools summary{cursor:pointer;padding:6px 0;font-weight:600;font-size:12px}
      #cpw-chains .cpw-batch-tools[open]{padding-bottom:7px}
      #cpw-chains .cpw-batch-summary{display:grid;grid-template-columns:auto 1fr;gap:3px 9px;padding:6px 7px;border-radius:7px;background:rgba(127,127,127,.09);font-size:12px;margin:4px 0}
      #cpw-chains .cpw-batch-summary b{font-weight:600;opacity:.72}
      #cpw-zipstructdlg,#cpw-zipmodedlg,#cpw-zipselectdlg{ position:fixed; z-index:2147483007; left:50%; top:50%; transform:translate(-50%,-50%); width:min(760px,94vw); max-height:86vh;
        display:flex; flex-direction:column; border:1px solid rgba(127,127,127,.5); border-radius:12px; box-shadow:0 12px 40px rgba(0,0,0,.38); overflow:hidden;
        font:13px/1.45 "Segoe UI","Yu Gothic UI",sans-serif; box-sizing:border-box; }
      #cpw-zipstructdlg .hd,#cpw-zipmodedlg .hd,#cpw-zipselectdlg .hd{ display:flex; gap:8px; align-items:center; padding:10px 14px; border-bottom:1px solid rgba(127,127,127,.25); }
      #cpw-zipstructdlg .hd b,#cpw-zipmodedlg .hd b,#cpw-zipselectdlg .hd b{ flex:1; }
      #cpw-zipstructdlg .bd,#cpw-zipmodedlg .bd,#cpw-zipselectdlg .bd{ overflow:auto; padding:10px 14px; }
      #cpw-zipmodedlg{ width:min(560px,94vw); }
      #cpw-zipmodedlg .choices{ display:grid; gap:10px; }
      #cpw-zipmodedlg .choice{ padding:10px 12px; text-align:left; white-space:normal; }
      #cpw-zipmodedlg .choice b{ display:block; margin-bottom:3px; }
      #cpw-zipmodedlg .choice span{ display:block; opacity:.75; font-size:12px; }
      #cpw-zipstructdlg .tree{ white-space:pre; overflow:auto; max-height:150px; padding:8px; border:1px dashed rgba(127,127,127,.35); border-radius:6px; font:12px/1.4 ui-monospace,Consolas,monospace; }
      #cpw-zipstructdlg .zr{ display:grid; grid-template-columns:minmax(180px,1fr) minmax(180px,1fr); gap:8px; align-items:center; margin:6px 0; }
      #cpw-zipstructdlg .zr code{ overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
      #cpw-zipstructdlg .zr .auto{ overflow:hidden; text-overflow:ellipsis; white-space:nowrap; border:1px solid rgba(127,127,127,.3); border-radius:6px; padding:4px 7px; }
      #cpw-zipstructdlg .ft,#cpw-zipmodedlg .ft,#cpw-zipselectdlg .ft{ display:flex; gap:8px; justify-content:flex-end; align-items:center; padding:9px 14px; border-top:1px solid rgba(127,127,127,.25); }
      #cpw-zipstructdlg .msg{ flex:1; font-size:12px; color:#c50f1f; }
      #cpw-zipselectdlg .tb{ display:flex; gap:8px; align-items:center; flex-wrap:wrap; margin:0 0 8px; }
      #cpw-zipselectdlg .cnt{ flex:1; font-size:12px; opacity:.85; min-width:140px; }
      #cpw-zipselectdlg .zl{ border:1px solid rgba(127,127,127,.3); border-radius:8px; overflow:auto; max-height:min(52vh,460px); }
      #cpw-zipselectdlg .zi{ display:flex; gap:8px; align-items:center; padding:5px 10px; border-bottom:1px solid rgba(127,127,127,.15); cursor:pointer; margin:0; }
      #cpw-zipselectdlg .zi:last-child{ border-bottom:none; }
      #cpw-zipselectdlg .zi:hover{ background:rgba(127,127,127,.1); }
      #cpw-zipselectdlg .zi input{ flex:none; margin:0; }
      #cpw-zipselectdlg .zp{ flex:1; min-width:0; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
      #cpw-zipselectdlg .zp .dir{ opacity:.6; }
      #cpw-zipselectdlg .zs{ flex:none; font-size:12px; opacity:.75; }
      #cpw-zipselectdlg .msg{ flex:1; font-size:12px; color:#c50f1f; }`;
    (document.head || document.documentElement).appendChild(st);
  }
  let queueThemeDiag = null;
  function theme(ref) {
    // Office の Copilot 枠では、入力欄の局所背景ではなく Copilot 面全体で解決した
    // ライト／ダーク判定を使う。SharePoint/OneDrive の chat.aspx と同じ受け渡しを、
    // Excel・Word・PowerPoint・OneNote の一括実行面にも適用する。
    if (isOfficePane() && typeof globalThis.__cpwResolvedTheme === "function") {
      try {
        const resolved = globalThis.__cpwResolvedTheme();
        if (resolved && typeof resolved.dark === "boolean") {
          const p = document.documentElement.getAttribute("data-cpw-look") === "custom" && globalThis.CPW_LOOK?.THEMES?.custom
            ? globalThis.CPW_LOOK.THEMES.custom[resolved.dark ? "dark" : "light"] : null;
          queueThemeDiag = { dark: resolved.dark, by: resolved.by || null, source: "shared-chat-theme" };
          return p ? { color: p.fg[0], bg: p.card } : { color: resolved.dark ? "#f5f5f5" : "#242424", bg: resolved.dark ? "#292929" : "#ffffff" };
        }
      } catch (_) {}
    }
    const color = getComputedStyle(ref).color;
    for (let el = ref; el && el.nodeType === 1; el = el.parentElement) {
      const c = getComputedStyle(el).backgroundColor;
      const m = c && c.match(/rgba?\(([^)]+)\)/);
      if (m) { const v = m[1].split(/[ ,\/]+/).filter(Boolean).map(Number); if (v.length < 4 || v[3] >= 0.95) { queueThemeDiag = { dark: null, by: "local-background", source: "legacy" }; return { color, bg: c }; } }
    }
    const m = (color || "").match(/\d+/g);
    const light = m && (Number(m[0]) + Number(m[1]) + Number(m[2])) / 3 > 128;
    queueThemeDiag = { dark: !!light, by: "local-text", source: "legacy" };
    return { color, bg: light ? "#292929" : "#ffffff" };
  }
  const h = (tag, attrs, ...kids) => {
    const el = document.createElement(tag);
    for (const [k, v] of Object.entries(attrs || {})) {
      if (k.startsWith("on")) el.addEventListener(k.slice(2), v);
      else if (k === "text") el.textContent = v;
      else if (v != null) el.setAttribute(k, v);
    }
    kids.flat().forEach((c) => c != null && el.append(c));
    return el;
  };

  // ---- 順番待ちの欄 ----
  let qEl = null, pillEl = null, toolEl = null, compareEl = null, chEl = null, zipEl = null, zipToastEl = null;
  let lastPlacement = null;
  let lastCapsuleVisibility = { reason: "not-placed", capsules: [] };
  let lastQueueFocus = null, foregroundReturnFocus = null;
  // id -> capsule owner.  Toolkit-owned foregrounds keep their own entry capsule visible;
  // unrelated/native foregrounds still suspend every capsule so the host UI stays on top.
  const externalForegrounds = new Map();
  let uiBuilt = false;
  function removeUi() { [qEl, pillEl, toolEl, compareEl, chEl, zipEl, zipToastEl, document.getElementById("cpw-zipmodedlg"), document.getElementById("cpw-zipstructdlg"), document.getElementById("cpw-zipselectdlg")].forEach((e) => e && e.remove()); qEl = pillEl = toolEl = compareEl = chEl = zipEl = zipToastEl = null; uiBuilt = false; }
  // パネルを開いたとき(と、パネルの中で押した操作で作り直したとき)、フォーカスをパネルの中へ移す。
  // こうすると、Esc は「フォーカスのあるパネル」に届く。Copilot の入力欄にフォーカスがあるときは、奪わない
  const focusPanel = (el) => { try { if (el && el.isConnected) { el.setAttribute("tabindex", "-1"); el.style.outline = "none"; el.focus({ preventScroll: true }); } } catch (_) {} };
  const zipSurfaceOpen = () => !!document.querySelector("#cpw-zipmodedlg,#cpw-zipstructdlg,#cpw-zipselectdlg,#cpw-zipdlg");
  function activeCapsuleKey() {
    if ([...externalForegrounds.keys()].some((id) => id !== "workflows")) return "";
    if (externalForegrounds.has("workflows")) return externalForegrounds.get("workflows") === "compare" ? "compare" : "queue";
    if (zipSurfaceOpen() || zipBusy) return "zip";
    if (chEl) return chView.mode === "tools" ? "tool" : "queue";
    if (qEl) return "queue";
    return "";
  }
  // SharePoint・OneDrive の Copilot にはモデルの選択がないため、2モデル・回答比較は出さない。
  const compareUsable = () => feat("compare") && !isSpoCopilotPane();
  function applyForegroundState() {
    if (qEl) qEl.dataset.cpwSuspended = (chEl || externalForegrounds.size) ? "1" : "";
    if (chEl) chEl.dataset.cpwSuspended = externalForegrounds.size ? "1" : "";
    const blockedByHost = [...externalForegrounds.keys()].some((id) => id !== "workflows");
    const activeKey = activeCapsuleKey();
    const capsules = [["queue", pillEl], ["tool", toolEl], ["compare", compareEl], ["zip", zipEl]];
    // カプセル画面では入口になったカプセルだけを残し、ほかのカプセルだけを隠す。
    // 目次・ミニマップ・書き出し・入力文字数・全体集計は conversation-tools 側で維持する。
    for (const [key, el] of capsules) if (el) {
      el.dataset.cpwSuspended = blockedByHost ? "1" : "";
      el.disabled = false;
      el.setAttribute("aria-disabled", "false");
      if (activeKey && key !== activeKey) el.setAttribute("data-cpw-capsule-hidden", "1"); else el.removeAttribute("data-cpw-capsule-hidden");
    }
  }
  function restoreExtensionFocus() {
    requestAnimationFrame(() => {
      const preferred = foregroundReturnFocus;
      foregroundReturnFocus = null;
      if (preferred && preferred.isConnected && !preferred.closest('[data-cpw-suspended="1"]')) { try { preferred.focus({ preventScroll: true }); return; } catch (_) {} }
      if (chEl && !chEl.dataset.cpwSuspended) focusPanel(chEl);
      else if (qEl && !qEl.dataset.cpwSuspended) focusPanel(qEl);
      else if (toolEl && toolEl.isConnected) toolEl.focus({ preventScroll: true });
    });
  }
  document.addEventListener("focusin", (e) => { if (qEl && qEl.contains(e.target)) lastQueueFocus = e.target; }, true);
  window.addEventListener("cpw-extension-foreground", (e) => {
    const d = e.detail || {}, id = String(d.id || "external");
    if (d.open) {
      if (!externalForegrounds.size) foregroundReturnFocus = (chEl && chEl.contains(document.activeElement)) ? document.activeElement : (lastQueueFocus && lastQueueFocus.isConnected ? lastQueueFocus : (qEl || document.activeElement));
      externalForegrounds.set(id, String(d.owner || ""));
    } else externalForegrounds.delete(id);
    applyForegroundState();
    place();
    if (!d.open && !externalForegrounds.size) restoreExtensionFocus();
  });
  function render(opts) {
    const had = !!(qEl && qEl.contains(document.activeElement));
    renderInner();
    if (qEl && !chEl && !externalForegrounds.size && !nativeModalShown && (had || (opts && opts.focus))) focusPanel(qEl);
  }
  function renderChains() {
    const was = !!chEl, had = !!(chEl && chEl.contains(document.activeElement));
    if (!was) foregroundReturnFocus = lastQueueFocus && lastQueueFocus.isConnected ? lastQueueFocus : (qEl || document.activeElement);
    renderChainsInner();
    applyForegroundState();
    if (chEl && !externalForegrounds.size && !nativeModalShown && (!was || had)) focusPanel(chEl);
  }
  function renderInner() {
    if (!active() || !document.body) return;
    css();
    uiBuilt = true;
    // オフにしたカプセルは作らない（作ってあれば外す）。開いていた欄も閉じる
    const drop = (el) => { if (el) el.remove(); return null; };
    if (!feat("queue")) { pillEl = drop(pillEl); panelOpen = false; }
    else if (!pillEl || !pillEl.isConnected) {
      pillEl = h("button", { id: "cpw-qpill", type: "button", onclick: () => { panelOpen = !panelOpen; render({ focus: panelOpen }); } });
      document.body.appendChild(pillEl);
    }
    if (!feat("tool")) toolEl = drop(toolEl);
    else if (!toolEl || !toolEl.isConnected) {
      toolEl = h("button", { id: "cpw-toolpill", type: "button", text: "🔎 M365呼び出し", title: "Copilot でできることの一覧と文例",
        onclick: () => { if (chEl && chView.mode === "tools") { closeChains(); return; } openTools(); } });
      document.body.appendChild(toolEl);
    }
    if (!compareUsable()) compareEl = drop(compareEl);
    else if (!compareEl || !compareEl.isConnected) {
      compareEl = h("button", { id: "cpw-comparepill", type: "button", text: "⚖ 2モデル・回答比較", title: "同じ質問の2モデル実行と、既存2回答の比較",
        onclick: () => window.dispatchEvent(new CustomEvent("cpw-open-workflows", { detail: { view: "compare" } })) });
      document.body.appendChild(compareEl);
    }
    if (!feat("zip")) zipEl = drop(zipEl);
    else if (!zipEl || !zipEl.isConnected) {
      zipEl = h("button", { id: "cpw-zippill", type: "button", text: "🗜 ZIPツール",
        title: "ZIP を選び、構造アップロード・選んで添付から処理を選びます",
        onclick: () => pickZipTool() });
      document.body.appendChild(zipEl);
    }
    applyPillLabels();
    if (!panelOpen) { if (qEl) { qEl.remove(); qEl = null; } applyForegroundState(); place(); return; }
    if (qEl) qEl.remove();
    qEl = h("div", { id: "cpw-q", role: "region", "aria-label": "プロンプトの順番待ち" });
    const pauseBtn = h("button", { class: "cpw-b", type: "button", text: paused ? "▶ 再開" : "⏸ 一時停止",
      onclick: () => { paused = !paused; if (!paused) { lastBusy = 0; setStatus(""); } else setStatus("一時停止中"); render(); } });
    qEl.append(h("div", { class: "hd" },
      h("b", { text: `⏳ 順番待ち ${queue.length}` }),
      h("span", { class: "cpw-qs", text: status || (paused ? "一時停止中" : queue.length ? "" : "応答中に入力欄で Tab を押すと、ここに並びます") }),
      queue.length ? pauseBtn : null,
      queue.length && featChain() ? h("button", { class: "cpw-b", type: "button", text: "チェーンとして保存", title: "今の順番待ちを、くり返し使える手順として保存します", onclick: () => openChains({ steps: queue.map((q) => q.text), images: queue.map((q) => (q.images || []).slice()) }) }) : null,
      featChain() ? h("button", { class: "cpw-b", type: "button", text: "チェーン", onclick: () => openChains() }) : null,
      feat("runlog") ? h("button", { class: "cpw-b", type: "button", text: "実行記録・再現", onclick: () => window.dispatchEvent(new CustomEvent("cpw-open-workflows", { detail: { view: "run" } })) }) : null,
      isBatchPane() && featBatchView() ? h("button", { class: "cpw-b", type: "button", text: feat("batch") ? "一括実行" : "スケジュール", title: "複数の Microsoft 365 タブに同じプロンプトまたはチェーンを実行します", onclick: () => openBatch(feat("batch") ? "run" : "sched") }) : null,
      queue.length ? h("button", { class: "cpw-i", type: "button", text: "🗑", title: "すべて消す", onclick: () => { queue = []; waitUserSend = false; runSent = 0; finishQueueRun("stopped", "discarded-by-user"); render(); } }) : null,
      h("button", { class: "cpw-i cpw-close", type: "button", text: "×", title: "閉じる", "aria-label": "閉じる", onclick: () => { panelOpen = false; render(); } })));
    const cont = h("input", { type: "checkbox" }); cont.checked = queueContinueOnCancel; cont.onchange = () => { queueContinueOnCancel = cont.checked; if (queueRun) { queueRun.continueOnCancel = cont.checked; runEvent("config", { runId: queueRun.id, policy: queueRun.policy, continueOnCancel: cont.checked }); } };
    // 自動承認は M365 呼び出し画面の共通3段階設定だけを使い、順番待ち固有の上書きは持たない。
    qEl.append(h("div", { style: "display:flex;gap:8px;align-items:center;padding:4px 10px;border-bottom:1px solid rgba(127,127,127,.2);font-size:12px;flex-wrap:wrap" },
      h("span", { text: "確認カード: 共通設定に従う（" + confirmationModeLabel(confirmationAutoApproveMode) + "）" }), h("label", {}, cont, " キャンセル後も次へ進む")));
    const ls = h("div", { class: "ls" });
    queue.forEach((it, i) => {
      const move = (d) => { const j = i + d; if (j < 0 || j >= queue.length) return; [queue[i], queue[j]] = [queue[j], queue[i]]; render(); };
      let body;
      if (editingId === it.id) {
        const ta = h("textarea", { rows: 3 });
        ta.value = it.text;
        const done = (ok) => { if (ok && ta.value.trim()) it.text = ta.value; editingId = null; render(); };
        ta.__cpwKey = (e) => {
          if (e.isComposing || e.keyCode === 229) return;
          if (e.key === "Enter" && (e.ctrlKey || e.metaKey)) { e.preventDefault(); done(true); }
          if (e.key === "Escape") { e.preventDefault(); done(false); }
        };
        pasteInto(ta, it.images = it.images || [], () => { const v = ta.value; editingId = it.id; it.text = v; render(); });
        ta.addEventListener("blur", () => setTimeout(() => { if (ta.isConnected && !(document.activeElement && qEl && qEl.contains(document.activeElement))) done(true); }, 0));
        setTimeout(() => { ta.focus(); ta.setSelectionRange(ta.value.length, ta.value.length); }, 0);
        body = ta;
      } else {
        body = h("div", { class: "t", text: it.text, title: "クリックで書き直す", onclick: () => { editingId = it.id; render(); } });
      }
      const bodyWrap = h("div", { style: "flex:1;min-width:0" }, body, (it.images && it.images.length) ? imgChips(it.images, render) : null);
      ls.append(h("div", { class: "row" + (i === 0 ? " next" : "") },
        h("span", { class: "n", text: String(i + 1) }), bodyWrap,
        h("button", { class: "cpw-i", type: "button", text: "↑", title: "上へ", onclick: () => move(-1) }),
        h("button", { class: "cpw-i", type: "button", text: "↓", title: "下へ", onclick: () => move(1) }),
        h("button", { class: "cpw-i", type: "button", text: "✕", title: "削除", onclick: () => { queue = queue.filter((q) => q.id !== it.id); render(); } })));
    });
    if (!queue.length) ls.append(h("div", { class: "hint", text: "下の欄に書いて「追加」を押すか、Copilot の応答中に入力欄で Tab を押すと、順番待ちに入ります。応答が終わると、上から順に自動で送ります。" }));
    qEl.append(ls);
    const add = h("textarea", { rows: 1, placeholder: "プロンプトを追加（Ctrl+Enter で追加。画像は Ctrl+V で貼り付け）" });
    add.value = addDraft.text; add.addEventListener("input", () => { addDraft.text = add.value; });
    pasteInto(add, addDraft.images, () => { addDraft.text = add.value; render(); setTimeout(() => { const a = qEl && qEl.querySelector(".add textarea"); if (a) a.focus(); }, 0); });
    const doAdd = () => { const t = add.value; if (!t.trim()) return; const im = addDraft.images.slice(); addDraft = { text: "", images: [] }; enqueue([t], false, [im]); setTimeout(() => { const a = qEl && qEl.querySelector(".add textarea"); if (a) a.focus(); }, 0); };
    add.__cpwKey = (e) => { if (e.isComposing || e.keyCode === 229) return; if (e.key === "Escape" && !e.ctrlKey && !e.altKey && !e.metaKey && !e.shiftKey) { e.preventDefault(); panelOpen = false; render(); return; } if (e.key === "Enter" && (e.ctrlKey || e.metaKey)) { e.preventDefault(); doAdd(); } };
    if (addDraft.images.length) qEl.append(h("div", { style: "padding:2px 12px" }, imgChips(addDraft.images, render)));
    qEl.append(h("div", { class: "add" }, add, pickImages(addDraft.images, render), h("button", { class: "cpw-b pri", type: "button", text: "追加", onclick: doAdd })));
    document.body.appendChild(qEl);
    applyForegroundState();
    place();
  }
  // 入力欄の幅がせまいときは、カプセルを絵文字だけにして、ほかの表示とぶつからないようにする(名前はマウスを乗せると出る)
  const COMPACT_W = 600;
  let compactPills = false;
  function applyPillLabels() {
    const cp = compactPills;
    if (pillEl) {
      const n = queue.length;
      pillEl.textContent = cp ? (n ? `⏳ ${n}${paused ? "⏸" : ""}` : "⏳") : (n ? `⏳ 順番待ち ${n}${paused ? "（停止中）" : ""}` : "⏳ 順番待ち・チェーン");
      pillEl.title = n ? `順番待ち ${n} 件${paused ? "(停止中)" : ""}` : "順番待ちとチェーン";
      pillEl.setAttribute("aria-label", pillEl.title);
    }
    if (toolEl) { toolEl.textContent = cp ? "🔎" : "🔎 M365呼び出し"; toolEl.setAttribute("aria-label", "M365呼び出し"); }
    if (compareEl) { compareEl.textContent = cp ? "⚖" : "⚖ 2モデル・回答比較"; compareEl.setAttribute("aria-label", "2モデル・回答比較"); }
    if (zipEl) {
      zipEl.textContent = zipBusy ? (zipBusyMode === "structure" ? (cp ? "🗂…" : "🗂 構造を解析中…") : (cp ? "📦…" : "📦 解凍中…")) : (cp ? "🗜" : "🗜 ZIPツール");
      zipEl.setAttribute("aria-label", "ZIPツール");
    }
  }
  function place() {
    if (!active()) return;
    if (!uiBuilt) { render(); return; }
    const c = findComposer();
    if (!c) { document.querySelectorAll("[data-cpw-send]").forEach((b) => b.removeAttribute("data-cpw-send")); if (pillEl) pillEl.style.display = "none"; if (toolEl) toolEl.style.display = "none"; if (compareEl) compareEl.style.display = "none"; if (zipEl) zipEl.style.display = "none"; if (qEl) qEl.style.display = "none"; recordCapsuleVisibility("extension-hidden:no-composer"); return; }
    const send = sendButton(c);
    document.querySelectorAll("[data-cpw-send]").forEach((b) => { if (b !== send) b.removeAttribute("data-cpw-send"); });
    if (send && !send.hasAttribute("data-cpw-send")) send.setAttribute("data-cpw-send", "");
    const f = composerPlacement(c), r = f.box;
    lastPlacement = { how: f.how, attachmentParts: f.attachmentParts || 0,
      outer: Math.round(r.width) + "x" + Math.round(r.height) + "@" + Math.round(r.left) + "," + Math.round(r.top),
      inner: Math.round(f.innerBox.width) + "x" + Math.round(f.innerBox.height) + "@" + Math.round(f.innerBox.left) + "," + Math.round(f.innerBox.top) };
    { const cp = r.width < COMPACT_W; if (cp !== compactPills) { compactPills = cp; } applyPillLabels(); }
    // 入力欄や、カプセルの位置が、ほかの画面(履歴の一覧・メニュー・ダイアログなど)に覆われているときは、カプセルを隠す。
    // カプセルは画面の最前面に置いているので、隠さないと、それらの画面の上に出てしまう
    if (pillsCovered(f.el || c, r)) {
      if (pillEl) pillEl.style.display = "none"; if (toolEl) toolEl.style.display = "none"; if (compareEl) compareEl.style.display = "none"; if (zipEl) zipEl.style.display = "none";
      if (qEl) qEl.style.display = "none"; recordCapsuleVisibility("extension-hidden:host-overlay"); return;
    }
    const blockedByHost = [...externalForegrounds.keys()].some((id) => id !== "workflows");
    if (blockedByHost) {
      for (const el of [pillEl, toolEl, compareEl, zipEl, zipToastEl, qEl]) if (el) el.style.display = "none";
      recordCapsuleVisibility("extension-hidden:foreground"); return;
    }
    const th = theme(f.el || c);
    // カプセルは2層背景で 1px のグラデーション枠を描く。background shorthand で
    // background-image / background-clip を消さず、内側のテーマ色だけ変える。
    for (const el of [pillEl, toolEl, compareEl, zipEl]) if (el) {
      el.style.color = th.color; el.style.removeProperty("background"); el.style.setProperty("--cpw-capsule-bg", th.bg);
    }
    for (const el of [zipToastEl, qEl, chEl]) if (el) { el.style.color = th.color; el.style.background = th.bg; }
    const activeKey = activeCapsuleKey();
    if (activeKey) {
      const activeEl = activeKey === "queue" ? pillEl : activeKey === "tool" ? toolEl : activeKey === "compare" ? compareEl : zipEl;
      for (const el of [pillEl, toolEl, compareEl, zipEl]) if (el) el.style.display = "";
      if (activeEl) {
        const ar = activeEl.getBoundingClientRect();
        activeEl.style.left = Math.max(4, Math.min(window.innerWidth - ar.width - 4, Math.round(r.right - ar.width))) + "px";
        activeEl.style.top = Math.max(4, Math.round(r.top - ar.height - 6)) + "px";
      }
      if (qEl) {
        qEl.style.display = qEl.dataset.cpwSuspended === "1" ? "none" : "flex";
        qEl.style.left = Math.round(r.left) + "px";
        qEl.style.width = Math.round(r.width) + "px";
        qEl.style.top = "";
        qEl.style.bottom = Math.round(window.innerHeight - r.top + 6) + "px";
      }
      placeZipToast();
      recordCapsuleVisibility("placed-active");
      return;
    }
    // 右から 順番待ち → M365呼び出し → 回答比較 → ZIPツール の順に並べる。オフにしたカプセルの分は詰める
    let prevRect = null;
    if (pillEl) {
      pillEl.style.display = "";
      const pr = pillEl.getBoundingClientRect();
      pillEl.style.left = Math.max(4, Math.min(window.innerWidth - pr.width - 4, Math.round(r.right - pr.width))) + "px";
      pillEl.style.top = Math.max(4, Math.round(r.top - pr.height - 6)) + "px";
      prevRect = pillEl.getBoundingClientRect();
    }
    if (qEl) {
      qEl.style.display = "flex";
      qEl.style.left = Math.round(r.left) + "px";
      qEl.style.width = Math.round(r.width) + "px";
      qEl.style.top = "";
      qEl.style.bottom = Math.round(window.innerHeight - r.top + 6) + "px";
    }
    for (const el of [toolEl, compareEl, zipEl]) {
      if (!el) continue;
      el.style.display = "";
      const er = el.getBoundingClientRect();
      if (prevRect) { el.style.left = Math.max(4, Math.round(prevRect.left - er.width - 6)) + "px"; el.style.top = Math.max(4, Math.round(prevRect.top)) + "px"; }
      else { el.style.left = Math.max(4, Math.min(window.innerWidth - er.width - 4, Math.round(r.right - er.width))) + "px"; el.style.top = Math.max(4, Math.round(r.top - er.height - 6)) + "px"; }
      prevRect = el.getBoundingClientRect();
    }
    placeZipToast();
    recordCapsuleVisibility("placed");
  }
  window.addEventListener("resize", () => place());
  // 覆っている画面:一覧の引き出し・メニュー・ダイアログ・ポップアップなど
  const OVERLAY_SEL = "[role='dialog'],[role='alertdialog'],[aria-modal='true'],[role='menu'],[role='listbox'],[role='tooltip'],.fui-OverlayDrawer,.fui-DialogSurface,[class*='DialogSurface'],[class*='Drawer'],[role='navigation']";
  // その点で、いちばん手前にある(拡張機能自身のものを除いた)要素
  function topAt(x, y) {
    if (x < 0 || y < 0 || x >= window.innerWidth || y >= window.innerHeight) return null;
    for (const el of document.elementsFromPoint(x, y)) if (!inUi(el)) return el;
    return null;
  }
  const listsFrame = () => document.documentElement.hasAttribute("data-cpw-listsframe");
  const visibleBox = (el) => { if (!el || inUi(el)) return false; const r = el.getBoundingClientRect(), cs = getComputedStyle(el); return r.width >= 40 && r.height >= 40 && cs.display !== "none" && cs.visibility !== "hidden" && Number(cs.opacity || 1) > 0; };
  const outputWord = (s) => /(?:^|\s|\d)(?:出力|outputs?)(?:\s|$)/i.test(String(s || ""));
  function nativeOutputSurface(el, frameEl, r) {
    if (!el || el.contains(frameEl) || frameEl.contains(el)) return false;
    // 右上の［出力］トリガーは常時表示される。トリガーの存在や、回答本文内の
    // 出力／ダウンロードカードだけでは「一覧が開いている」と扱わない。
    if (el.closest("[data-cpw-turn='assistant'],[class*='CopilotMessage'],[role='feed'],[role='log']")) return false;
    const b = el.getBoundingClientRect(), cs = getComputedStyle(el);
    const marked = el.matches("[data-cpw-native-front='output']");
    const positioned = /(fixed|absolute|sticky)/.test(cs.position);
    const large = b.width >= 220 && b.height >= Math.min(220, innerHeight * .28);
    const rightSide = b.right >= innerWidth - 48 && b.left < innerWidth - 120;
    const intersectsPage = b.bottom > 0 && b.top < innerHeight;
    const interactive = el.querySelectorAll("a,button,[role='button'],[role='link'],[role='listitem']").length;
    const scrollable = el.scrollHeight > el.clientHeight + 8;
    const overlaps = b.right > r.left && b.left < r.right && b.bottom > r.top - 80 && b.top < r.bottom;
    return marked || (positioned && large && rightSide && intersectsPage && (interactive >= 2 || scrollable) && (overlaps || b.left >= r.right - 80));
  }
  function nativeOverlayOpen(frameEl, r) {
    for (const el of document.querySelectorAll(OVERLAY_SEL + ",[aria-label*='出力'],[aria-label*='output' i],[data-testid*='output' i]")) {
      if (!visibleBox(el) || el.contains(frameEl) || frameEl.contains(el)) continue;
      // Lists の Copilot 本体は外側のグリッドと重なって見えるため、点の被覆だけでは標準オーバーレイ扱いにしない。
      // Lists でも、実際の dialog/menu/listbox/aria-modal は通常どおり隠す。
      if (listsFrame() && !el.matches("[role='dialog'],[role='alertdialog'],[aria-modal='true'],[role='menu'],[role='listbox']")) continue;
      const b = el.getBoundingClientRect(), overlaps = b.right > r.left && b.left < r.right && b.bottom > r.top - 80 && b.top < r.bottom;
      const label = [el.getAttribute("aria-label"), el.getAttribute("title"), el.id, el.className, (el.textContent || "").slice(0, 80)].join(" ");
      const semantic = el.matches(OVERLAY_SEL);
      const outputLike = el.matches("[data-cpw-native-front='output'],[aria-label*='出力'],[aria-label*='output' i],[data-testid*='output' i]") || outputWord(label);
      if (outputLike && nativeOutputSurface(el, frameEl, r)) return true;
      // 通常のダイアログ／メニュー等は、入力欄またはカプセル位置を実際に覆う場合だけ隠す。
      // ナビゲーション内に常設の［出力］ボタンがあっても、文字列だけで隠さない。
      if (semantic && overlaps) return true;
      if (semantic && /prompt\s*lab|プロンプト\s*ラボ/i.test(label) && b.width >= 180 && b.height >= 100) return true;
    }
    return false;
  }
  function pillsCovered(frameEl, r) {
    try {
      if (nativeOverlayOpen(frameEl, r)) return true;
      // OneNote の常設ペインは複数の重なったレイアウト層で入力欄を作る版がある。
      // 中央点の最前面要素だけでは、その兄弟層をモーダルと誤認するため、OneNote は
      // 上の意味的な dialog/menu/listbox 判定だけを使う。
      if (isOneNoteCopilotPane()) return false;
      if (!listsFrame()) {
        const cx = r.left + r.width / 2, cy = r.top + r.height / 2, t1 = topAt(cx, cy);
        if (t1 && !frameEl.contains(t1) && !t1.contains(frameEl)) return true;
      }
      for (const [x, y] of [[r.right - 40, r.top - 14], [r.right - 160, r.top - 14]]) {
        const t2 = topAt(x, y), ov = t2 && t2.closest(OVERLAY_SEL);
        if (ov && !ov.contains(frameEl) && (!listsFrame() || ov.matches("[role='dialog'],[role='alertdialog'],[aria-modal='true'],[role='menu'],[role='listbox']"))) return true;
      }
      return false;
    } catch (_) { return false; }
  }

  function capsuleVisibility(el) {
    if (!el || !el.isConnected) return { id: el && el.id || null, state: "missing" };
    const cs = getComputedStyle(el), r = el.getBoundingClientRect();
    const selfHidden = cs.display === "none" || cs.visibility === "hidden" || Number(cs.opacity || 1) === 0
      || el.hidden || el.getAttribute("aria-hidden") === "true" || el.dataset.cpwSuspended === "1" || el.dataset.cpwCapsuleHidden === "1";
    const inViewport = r.width > 0 && r.height > 0 && r.right > 0 && r.bottom > 0 && r.left < innerWidth && r.top < innerHeight;
    let coveredBy = null;
    if (!selfHidden && inViewport) {
      const x = Math.max(0, Math.min(innerWidth - 1, r.left + r.width / 2)), y = Math.max(0, Math.min(innerHeight - 1, r.top + r.height / 2));
      const top = document.elementFromPoint(x, y);
      if (top && !el.contains(top)) coveredBy = [top.tagName, top.id && "#" + top.id, typeof top.className === "string" && top.className.split(/\s+/).slice(0, 2).join(".")].filter(Boolean).join("");
    }
    return { id: el.id, state: selfHidden ? "extension-hidden" : !inViewport ? "offscreen" : coveredBy ? "covered" : "visible",
      rect: `${Math.round(r.width)}x${Math.round(r.height)}@${Math.round(r.left)},${Math.round(r.top)}`, display: cs.display, visibility: cs.visibility, coveredBy };
  }
  function recordCapsuleVisibility(reason) {
    lastCapsuleVisibility = { reason, capsules: [zipEl, compareEl, toolEl, pillEl].map(capsuleVisibility) };
  }

  // Copilot 本体のダイアログ・確認カードが出たときは、拡張機能の固定 UI を一時的に隠す。
  // DOM は外さないため、順番待ち、書きかけ、実行中の状態はそのまま維持される。
  const ownSurface = (el) => !!(el && el.closest && el.closest("[id^='cpw-'],[class*='cpw-']"));
  function modalViewportRect(el) {
    if (!el || !el.isConnected) return null;
    const r = el.getBoundingClientRect(), cs = getComputedStyle(el);
    if (r.width < 1 || r.height < 1 || cs.display === "none" || cs.visibility === "hidden" || Number(cs.opacity || 1) === 0) return null;
    const w = Math.max(0, Math.min(innerWidth, r.right) - Math.max(0, r.left));
    const h = Math.max(0, Math.min(innerHeight, r.bottom) - Math.max(0, r.top));
    // 閉じた OneNote NavDrawer は 305px 幅のまま left:-320px などへ退避する。
    // getBoundingClientRect の width/height だけでは「表示中」になるため、実際に画面内へ
    // 8px 以上（または各辺の10%以上）出ている面だけをモーダルとして扱う。
    if (w < Math.min(8, r.width * .1) || h < Math.min(8, r.height * .1)) return null;
    return { left: r.left, top: r.top, right: r.right, bottom: r.bottom, width: r.width, height: r.height, visibleWidth: w, visibleHeight: h };
  }
  function visibleNativeModal() {
    const composer = findComposer();
    return [...document.querySelectorAll("[role='dialog'],[role='alertdialog'],[aria-modal='true']")]
      .find((el) => !ownSurface(el) && !!modalViewportRect(el)
        // OneNote/Office の Copilot ペイン本体が role=dialog の版では、これは入力欄を
        // 内包する常設面であり、前面モーダルではない。ここを隠すと全カプセルが消える。
        && !(composer && el.contains(composer))
        && !(typeof cpwTransientNativePopover === "function" && cpwTransientNativePopover(el)));
  }
  let nativeModalShown = false, nativeModalSyncPending = false;
  function syncNativeModal() {
    nativeModalSyncPending = false;
    const dlg = visibleNativeModal(), open = !!dlg;
    if (open) document.documentElement.setAttribute("data-cpw-native-modal", "1");
    else document.documentElement.removeAttribute("data-cpw-native-modal");
    if (open && !nativeModalShown && ownSurface(document.activeElement)) {
      const target = dlg.querySelector("[autofocus],button:not([disabled]),[href],input:not([disabled]),select:not([disabled]),textarea:not([disabled]),[tabindex]:not([tabindex='-1'])");
      try { (target || dlg).focus({ preventScroll: true }); } catch (_) {}
    }
    nativeModalShown = open;
  }
  const scheduleNativeModalSync = () => { if (!nativeModalSyncPending) { nativeModalSyncPending = true; requestAnimationFrame(syncNativeModal); } };
  const nativeModalObserver = new MutationObserver(scheduleNativeModalSync);
  const startNativeModalObserver = () => {
    if (!document.documentElement) return setTimeout(startNativeModalObserver, 200);
    nativeModalObserver.observe(document.documentElement, { childList: true, subtree: true, attributes: true, attributeFilter: ["role", "aria-modal", "style", "class", "hidden"] });
    syncNativeModal();
  };
  startNativeModalObserver();

  // ---- チェーンの画面 ----
  let chView = { mode: "list" };   // list | edit | vars
  function openChains(draft) {
    if (!featChain()) { zipToast(feat("queue") ? "チェーンはオフになっています。設定メニューの［機能］でオンにすると使えます。" : "順番待ちがオフのため、チェーンは使えません。設定メニューの［機能］で順番待ちをオンにしてください。", "error", 8000); return; }
    chView = draft ? editState(null, { steps: draft.steps.slice(), imgs: draft.steps.map((_, i) => ((draft.images && draft.images[i]) || []).slice()) }) : { mode: "list" };
    renderChains();
  }
  function closeChains(restoreFocus = true) {
    if (chEl) chEl.remove();
    chEl = null;
    applyForegroundState();
    place();
    if (restoreFocus) restoreExtensionFocus(); else foregroundReturnFocus = null;
  }
  // 実行：手順をすべて順番待ちに入れて、自動で送る
  function runChain(ch, vals) {
    if (vals) rememberVars(ch, vals);
    queuePolicy = "global";
    queueContinueOnCancel = ch.continueOnCancel === true;
    enqueue(ch.steps.map((s) => fillVars(s, vals || {})), false, ch.images || [], { kind: "chain", name: ch.name, variables: vals || {}, policy: queuePolicy, continueOnCancel: queueContinueOnCancel });
    paused = false; waitUserSend = false; lastBusy = 0; setStatus("");
    closeChains(false); render(); touchChain(ch);
  }
  // 入力欄に入れる：1つ目を送らずに入力欄へ入れる。2つ目からは順番待ちに入れ、1つ目を自分で送ったら続きを送る
  async function insertChain(ch, vals) {
    if (vals) rememberVars(ch, vals);
    const texts = ch.steps.map((s) => fillVars(s, vals || {}));
    closeChains(false); touchChain(ch);
    const first = (ch.images && ch.images[0]) || [];
    let ok = await placeInComposer(texts[0]);
    if (ok && first.length) { const c0 = findComposer(); if (c0 && !(await attachImages(c0, first))) setStatus("画像を添付できませんでした"); }
    if (!ok) { enqueue([texts[0]], true, [first]); setStatus("入力欄が見つからないので、順番待ちに入れました"); }
    if (texts.length > 1) {
      enqueue(texts.slice(1), false, (ch.images || []).slice(1));
      paused = false; waitUserSend = ok; lastBusy = 0;
      setStatus(ok ? "入力欄の1つ目を送ると、続きを順に送ります" : "");
    }
    render();
    const c = findComposer(); if (c && ok) caretToEnd(c);
  }
  function startChain(ch, how) {
    const vars = varsOf(ch.steps);
    if (vars.length) { chView = { mode: "vars", id: ch.id, vars, how }; renderChains(); }
    else if (how === "insert") insertChain(ch);
    else runChain(ch);
  }

  // ---- Microsoft 365 製品をまたぐ一括実行。処理は background.js と共通 ----
  const bs = { tab: "run", product: batchHostProduct() || "excel", setProduct: "all", setQuery: "", scheduleProduct: "all", scheduleQuery: "",
    warnSig: null, log: null, schedules: null, sf: { editId: "", name: "", set: "", repeat: "daily", time: "09:00", date: "", allow: false, dows: [1], dom: "1" },
    mode: "single", chainId: "", chainVars: {}, tabs: null, sel: new Set(), extra: [], sets: [], recent: [], images: [], prompt: "", status: "", running: false, timer: null };
  const bsend = (m) => { try { return qSend(m); } catch (_) { return Promise.resolve(null); } };
  const bbase = (u) => String(u || "").split("#")[0];
  const batchProductOf = (it) => {
    const p = it && it.product;
    if (BATCH_PRODUCTS.includes(p)) return p;
    try { const q = cpwProductFromTab(it && it.url, it && it.title); return BATCH_PRODUCTS.includes(q) ? q : null; } catch (_) { return null; }
  };
  const setProducts = (set) => [...new Set((set && Array.isArray(set.items) ? set.items : []).map(batchProductOf).filter(Boolean))];
  const productsText = (set) => { const ps = setProducts(set); return ps.length ? ps.map((p) => BATCH_LABEL[p]).join("・") : "製品不明"; };
  const matchesSetFilter = (set, product, query) => {
    if (product && product !== "all" && !setProducts(set).includes(product)) return false;
    const q = String(query || "").trim().toLowerCase();
    return !q || [set.name, set.chainName, set.prompt, ...(set.items || []).flatMap((x) => [x.title, x.url])].join("\n").toLowerCase().includes(q);
  };
  function batchProductSelect(value, onChange, includeAll = true, label = "製品") {
    const sel = h("select", { style: "min-width:150px", "aria-label": label });
    if (includeAll) sel.add(new Option("すべての製品", "all"));
    BATCH_PRODUCTS.forEach((p) => sel.add(new Option(BATCH_LABEL[p], p)));
    sel.value = includeAll && value === "all" ? "all" : (BATCH_PRODUCTS.includes(value) ? value : (includeAll ? "all" : "excel"));
    sel.onchange = () => onChange(sel.value);
    return sel;
  }
  async function batchLoad() {
    const r = await bsend({ type: "cpw-batch-list", product: bs.product }); bs.tabs = (r && r.tabs) || [];
    const v = await qGet(["cpwBatchSets", "cpwBatchRecent", "cpwBatchImages"]);
    bs.sets = Array.isArray(v.cpwBatchSets) ? v.cpwBatchSets : [];
    bs.recent = Array.isArray(v.cpwBatchRecent) ? v.cpwBatchRecent : [];
    bs.images = Array.isArray(v.cpwBatchImages) ? v.cpwBatchImages : [];
    if (chEl && chView.mode === "batch") renderChains();
  }
  function batchPoll() {
    clearInterval(bs.timer);
    bs.timer = setInterval(async () => {
      if (!chEl || chView.mode !== "batch") { clearInterval(bs.timer); return; }
      const s = await bsend({ type: "cpw-batch-status" }); if (!s) return;
      const was = bs.running; bs.running = !!s.running;
      const el = chEl && chEl.querySelector(".cpw-bst"); if (el) el.textContent = (s.running ? "実行中 " + s.index + "/" + s.total + "：" + s.current + "\n" : "") + (s.log || []).slice(-6).join("\n");
      if (was !== bs.running) renderChains();
    }, 1500);
  }
  // 一括実行の画面で開けるタブ。一括実行・スケジュールのオン・オフに合わせて絞る（更新履歴は一括実行の一部）
  const batchTabIds = () => [feat("batch") ? "run" : null, feat("schedule") ? "sched" : null, feat("batch") ? "log" : null].filter(Boolean);
  function openBatch(tab) {
    const allowed = batchTabIds();
    if (!allowed.length) { zipToast("一括実行とスケジュールはオフになっています。設定メニューの［機能］でオンにすると使えます。", "error", 8000); return false; }
    bs.tabs = null; bs.tab = allowed.includes(tab) ? tab : allowed[0]; chView = { mode: "batch" }; renderChains(); return true;
  }
  function openTools() {
    if (!feat("tool")) { zipToast("M365呼び出しはオフになっています。設定メニューの［機能］でオンにすると使えます。", "error", 8000); return false; }
    resetTools(); chView = { mode: "tools" }; renderChains(); return true;
  }
  function renderBatch(head, body, foot) {
    if (bs.tabs === null) { bs.tabs = []; void batchLoad(); }
    { const allowed = batchTabIds(); if (allowed.length && !allowed.includes(bs.tab)) bs.tab = allowed[0]; }
    chEl.append(head("一括実行：複数の Microsoft 365 で同じ作業"));
    batchPoll();
    body.append(batchTabs());
    if (bs.tab === "sched") { renderSched(body); return; }
    if (bs.tab === "log") { renderLog(body, foot); return; }

    const step = (num, title, desc, badge) => {
      const el = h("section", { class: "cpw-batch-step", title: desc || "" });
      el.append(h("div", { class: "cpw-batch-step-head" }, h("span", { class: "cpw-batch-step-num", text: String(num) }),
        h("div", { class: "cpw-batch-step-title", text: title }),
        badge ? h("span", { class: "cpw-batch-count", text: badge }) : null));
      return el;
    };
    const addItem = (it) => { const product = batchProductOf(it); const o = bs.tabs.find((t) => bbase(t.url) === bbase(it.url)); if (o) bs.sel.add(o.id); else if (!bs.extra.some((x) => x.url === it.url)) bs.extra.push({ title: it.title, url: it.url, product }); };

    // 既存セットや共有機能は「準備済みの設定」にまとめ、初見の利用者には3ステップを主役として見せる。
    const saved = h("details", { class: "cpw-batch-tools" }, h("summary", { text: `準備済みの設定を使う（保存セット ${bs.sets.length} 件・最近の対象・書き出し/取り込み）` }));
    const setProduct = batchProductSelect(bs.setProduct, (v) => { bs.setProduct = v; renderChains(); }, true, "保存済み一括処理の製品フィルター");
    const setQuery = h("input", { type: "search", placeholder: "セット名・対象名を検索", "aria-label": "保存済み一括処理を検索", style: "flex:1;min-width:150px" });
    setQuery.value = bs.setQuery; setQuery.oninput = () => { bs.setQuery = setQuery.value; }; setQuery.onchange = () => renderChains();
    setQuery.onkeydown = (e) => { if (e.key === "Enter") { e.preventDefault(); bs.setQuery = setQuery.value; renderChains(); } };
    saved.append(h("div", { style: "display:flex;gap:6px;align-items:center;flex-wrap:wrap;margin-bottom:4px" }, setProduct, setQuery));
    const sets = h("select", { style: "flex:1;min-width:0;margin:4px 0" }); sets.add(new Option("保存セットを選んで読み込む…", ""));
    bs.sets.forEach((x, i) => { if (matchesSetFilter(x, bs.setProduct, bs.setQuery)) sets.add(new Option(x.name + " [" + productsText(x) + "] (" + x.items.length + "件)", String(i))); });
    sets.onchange = async () => { const x = bs.sets[Number(sets.value)]; if (!x) return; bs.sel.clear(); bs.extra = []; x.items.forEach(addItem);
      bs.mode = x.mode === "chain" ? "chain" : "single";
      if (bs.mode === "chain") { const c = chains.find((y) => y.name === x.chainName) || chains.find((y) => y.id === x.chainId); bs.chainId = c ? c.id : ""; if (!c) bs.status = "セットのチェーン「" + (x.chainName || "") + "」が見つかりません"; }
      if (x.prompt != null) bs.prompt = x.prompt; bs.images = Array.isArray(x.images) ? x.images.slice() : []; await qSet({ cpwBatchImages: bs.images });
      bs.curSet = x.name; bs.status = "セット「" + x.name + "」を読み込みました"; renderChains(); };
    const delSet = h("button", { class: "cpw-b", type: "button", text: "削除", title: "選んだ保存セットを削除", onclick: async (e) => {
      const x = bs.sets[Number(sets.value)]; if (!x) { bs.status = "削除するセットを選んでください"; renderChains(); return; }
      const b = e.currentTarget; if (!b.dataset.armed) { b.dataset.armed = "1"; b.textContent = "本当に削除"; b.style.color = "#c50f1f"; setTimeout(() => { if (b.isConnected) { delete b.dataset.armed; b.textContent = "削除"; b.style.color = ""; } }, 3000); return; }
      bs.sets = bs.sets.filter((y) => y !== x); await qSet({ cpwBatchSets: bs.sets }); bs.status = "セット「" + x.name + "」を削除しました"; renderChains(); } });
    const rec = h("select", { style: "width:100%;margin:4px 0" }); rec.add(new Option("最近使った対象を追加…", ""));
    bs.recent.filter((x) => (bs.product === "all" || batchProductOf(x) === bs.product) && !bs.tabs.some((t) => bbase(t.url) === bbase(x.url))).forEach((x) => rec.add(new Option("[" + (BATCH_LABEL[batchProductOf(x)] || "製品不明") + "] " + x.title, x.url)));
    rec.onchange = () => { const x = bs.recent.find((y) => y.url === rec.value); if (x) { addItem(x); renderChains(); } };
    saved.append(h("div", { style: "display:flex;gap:6px;align-items:center" }, sets, delSet), rec, shareRow()); body.append(saved);

    const targetStep = step(1, "実行先を選ぶ", "開いている対象を選択します。最近使った未オープンの対象は上の設定欄から追加できます。", `${bs.sel.size + bs.extra.length} 件選択`);
    const targetProduct = batchProductSelect(bs.product, (v) => { bs.product = v; bs.tabs = null; bs.sel.clear(); bs.extra = []; renderChains(); }, true, "一括実行の対象製品");
    const allBtn = h("button", { class: "cpw-b", type: "button", text: "表示中をすべて選択", onclick: () => { bs.tabs.forEach((t) => bs.sel.add(t.id)); renderChains(); } });
    const clearBtn = h("button", { class: "cpw-b", type: "button", text: "選択解除", onclick: () => { bs.sel.clear(); bs.extra = []; renderChains(); } });
    targetStep.append(h("div", { style: "display:flex;gap:6px;align-items:center;flex-wrap:wrap" }, h("span", { class: "note", style: "margin:0", text: "表示する製品:" }), targetProduct, allBtn, clearBtn));
    const list = h("div", { style: "max-height:88px;overflow:auto;border:1px solid rgba(127,127,127,.28);border-radius:7px;padding:4px 7px;margin:5px 0 0" });
    for (const t of bs.tabs) {
      const cb = h("input", { type: "checkbox" }); cb.checked = bs.sel.has(t.id); cb.onchange = () => { cb.checked ? bs.sel.add(t.id) : bs.sel.delete(t.id); renderChains(); };
      list.append(h("label", { style: "display:block;padding:4px 2px;cursor:pointer" }, cb, " [" + (BATCH_LABEL[t.product] || "製品不明") + "] " + t.title.replace(/ - (Excel|Word|PowerPoint|OneNote).*$/i, "")));
    }
    for (const x of bs.extra) { const cb = h("input", { type: "checkbox" }); cb.checked = true; cb.onchange = () => { bs.extra = bs.extra.filter((y) => y !== x); renderChains(); };
      list.append(h("label", { style: "display:block;padding:4px 2px;opacity:.82;cursor:pointer" }, cb, " [" + (BATCH_LABEL[batchProductOf(x)] || "製品不明") + "] " + x.title + "（実行時に開く）")); }
    if (!bs.tabs.length && !bs.extra.length) list.append(h("div", { class: "empty", text: "対象になる Microsoft 365 のタブがありません。先に対象ファイルまたは Copilot Chat を開いてください。" }));
    targetStep.append(list); body.append(targetStep);

    const contentStep = step(2, "実行内容を選ぶ", "1回だけ送る指示、または複数手順をまとめたチェーンを選びます。", bs.mode === "chain" ? "チェーン" : "単発プロンプト");
    const modeSel = h("select", { style: "width:100%" }); [["single", "単発プロンプト — 同じ指示を各対象へ1回送る"], ["chain", "チェーン — 保存済みの複数手順を各対象で順に実行"]].forEach(([v, t]) => modeSel.add(new Option(t, v)));
    modeSel.value = bs.mode; modeSel.onchange = () => { bs.mode = modeSel.value; renderChains(); }; contentStep.append(modeSel);
    if (bs.mode === "single") {
      const ta = h("textarea", { rows: 3, placeholder: "例：このファイルの要点を3つにまとめ、未決事項を列挙してください" }); ta.value = bs.prompt; ta.oninput = () => { bs.prompt = ta.value; };
      const fromBox = h("button", { class: "cpw-b", type: "button", text: "現在の入力欄からコピー", onclick: () => { const c = findComposer(); if (c) { bs.prompt = composerText(c); renderChains(); } } });
      contentStep.append(h("div", { style: "margin-top:9px;display:flex;gap:6px;align-items:center" }, h("b", { text: "送るプロンプト" }), fromBox), ta);
    } else {
      const cs = h("select", { style: "width:100%;margin-top:8px" }); cs.add(new Option("実行するチェーンを選ぶ…", ""));
      sortChains(chains.filter((c) => bs.chainAll || c.id === bs.chainId || bs.product === "all" || forProduct(c, bs.product)), "auto", bs.product === "all" ? null : bs.product)
        .forEach((c) => cs.add(new Option((c.fav ? "★ " : "") + c.name + " [" + placeLabel(c) + "] (" + c.steps.length + "手順" + ((c.images || []).some((x) => x && x.length) ? "・画像あり" : "") + ")", c.id)));
      cs.value = chains.some((c) => c.id === bs.chainId) ? bs.chainId : ""; cs.onchange = () => { bs.chainId = cs.value; renderChains(); }; cs.style.flex = "1"; cs.style.minWidth = "0";
      const editSelected = h("button", { class: "cpw-b", type: "button", text: "チェーンを編集", onclick: () => { const selected = chains.find((c) => c.id === bs.chainId); if (!selected || bs.running) return; chView = editState(selected, { returnTo: "batch" }); renderChains(); } }); editSelected.disabled = bs.running || !chains.some((c) => c.id === bs.chainId);
      contentStep.append(h("div", { style: "display:flex;gap:6px;align-items:center" }, cs, editSelected));
      const allCb = h("input", { type: "checkbox" }); allCb.checked = !!bs.chainAll; allCb.onchange = () => { bs.chainAll = allCb.checked; renderChains(); };
      contentStep.append(h("label", { style: "display:block;font-size:12px;margin-top:4px" }, allCb, " 他製品向けを含むすべてのチェーンを表示"));
      const ch = chains.find((c) => c.id === bs.chainId);
      if (ch) {
        const vs = varsOf(ch.steps), prev = lastVars[ch.id] || {}, preview = h("div", { class: "prev" });
        ch.steps.forEach((s, i) => {
          const imageNote = ch.images && ch.images[i] && ch.images[i].length ? "  🖼×" + ch.images[i].length : "";
          preview.append(h("div", {}, `${i + 1}. ${s.length > 110 ? s.slice(0, 110) + "…" : s}${imageNote}`));
        });
        contentStep.append(preview);
        if (vs.length) contentStep.append(h("div", { class: "note", text: "{{ }} の値は全対象共通です。{{対象名}} と {{ブック名}} は各対象名へ自動置換します。" }));
        vs.filter((v) => v !== "ブック名" && v !== "対象名").forEach((v) => { const t = h("textarea", { rows: 2, placeholder: "{{" + v + "}}" }); t.value = bs.chainVars[v] != null ? bs.chainVars[v] : (prev[v] || ""); t.oninput = () => { bs.chainVars[v] = t.value; }; bs.chainVars[v] = t.value; contentStep.append(h("label", { class: "f", text: v }), t); });
      } else contentStep.append(h("div", { class: "empty", text: "チェーンは入力欄上の［チェーン］から作成できます。" }));
    }
    if (bs.mode === "single") {
      const file = h("input", { type: "file", accept: "image/*", multiple: "multiple", style: "display:none" });
      file.onchange = async () => { const cur = bs.images.slice(); let total = cur.reduce((a, x) => a + x.data.length, 0); for (const f of file.files) { if (cur.length >= 5) break; const data = await new Promise((r) => { const fr = new FileReader(); fr.onload = () => r(fr.result); fr.readAsDataURL(f); }); if (total + data.length > 8e6) { bs.status = "画像の合計が大きすぎます（約6MBまで）"; break; } cur.push({ name: f.name, data }); total += data.length; } bs.images = cur; await qSet({ cpwBatchImages: cur }); renderChains(); };
      const imageTools = h("details", { class: "cpw-batch-tools", style: "margin-top:5px" }, h("summary", { text: bs.images.length ? `画像を添付（${bs.images.length} 件）` : "画像を添付（任意）" }));
      const imgRow = h("div", { style: "display:flex;flex-wrap:wrap;gap:6px;align-items:center" }, h("button", { class: "cpw-b", type: "button", text: "＋ 画像を選ぶ", onclick: () => file.click() }), file);
      bs.images.forEach((im, i) => imgRow.append(h("span", { style: "border:1px solid rgba(127,127,127,.45);border-radius:10px;padding:0 6px;font-size:11px" }, im.name.slice(0, 24) + " ", h("a", { href: "#", text: "✕", onclick: async (e) => { e.preventDefault(); bs.images.splice(i, 1); await qSet({ cpwBatchImages: bs.images }); renderChains(); } }))));
      const zone = h("input", { type: "text", placeholder: "クリックして Ctrl+V：クリップボード画像を貼り付け", style: "margin-top:4px" }); pasteInto(zone, bs.images, async () => { await qSet({ cpwBatchImages: bs.images }); renderChains(); });
      imageTools.append(imgRow, zone, h("div", { class: "note", text: bs.images.length ? "選んだ画像をすべての対象へ添付します。" : "画像を追加しない場合はテキストだけを送ります。" })); contentStep.append(imageTools);
    }
    body.append(contentStep);

    const selectedN = bs.sel.size + bs.extra.length, texts = batchTexts(), mutating = texts.some((t) => hintsOf(t).length);
    const confirmStep = step(3, "内容を確認して実行", "選択数・実行方式・エラー時の動きを確認します。", bs.running ? "実行中" : "準備");
    confirmStep.append(h("div", { class: "cpw-batch-summary" },
      h("b", { text: "実行先" }), h("span", { text: selectedN ? selectedN + " 件" : "未選択" }),
      h("b", { text: "実行内容" }), h("span", { text: bs.mode === "chain" ? ((chains.find((c) => c.id === bs.chainId) || {}).name || "チェーン未選択") : (bs.prompt.trim() ? (bs.prompt.trim().slice(0, 80) + (bs.prompt.trim().length > 80 ? "…" : "")) : "プロンプト未入力") }),
      h("b", { text: "結果" }), h("span", { text: "対象ごとの回答を Markdown で自動保存" })));
    const stop = h("input", { type: "checkbox" }); stop.checked = !!bs.stopOnError; stop.onchange = () => { bs.stopOnError = stop.checked; };
    confirmStep.append(h("label", { style: "display:block;margin-top:7px;font-size:12px" }, stop, " 1件失敗したら、その時点で一括実行を止める"));
    if (bs.warnSig && bs.warnSig === batchSig()) {
      const fl = texts.map((t, i) => ({ i, hints: hintsOf(t) })).filter((x) => x.hints.length);
      confirmStep.append(h("div", { style: "margin-top:8px;padding:9px;border-radius:7px;border:1px solid #f2b400;background:rgba(242,180,0,.15);font-size:12px" },
        h("b", { text: "⚠ 更新・送信・削除などを含む可能性があります" }), ...fl.map((x) => h("div", { text: "・手順 " + (x.i + 1) + ": " + x.hints.join("、") })),
        h("div", { style: "margin-top:4px", text: selectedN + " 件の対象へ実行します。対象と内容を確認後、下の確認済みボタンを押してください。" })));
    } else if (mutating) confirmStep.append(h("div", { class: "note", style: "color:#f2b400;margin-top:7px", text: "更新系の可能性があるため、実行ボタンを押した後に最終確認を表示します。" }));
    confirmStep.append(h("div", { class: "cpw-bst", style: "margin-top:8px;white-space:pre-wrap;font-size:12px;opacity:.85", text: bs.status })); body.append(confirmStep);

    const nm = h("input", { type: "text", placeholder: "この設定の名前", style: "width:145px" }); nm.value = bs.curSet || "";
    foot.append(nm, h("button", { class: "cpw-b", type: "button", text: "設定をセットとして保存", onclick: async () => {
      const items = [...bs.tabs.filter((t) => bs.sel.has(t.id)).map((t) => ({ title: t.title.replace(/ - (Excel|Word|PowerPoint|OneNote).*$/i, ""), url: t.url, product: t.product })), ...bs.extra.map((x) => ({ ...x, product: batchProductOf(x) }))];
      if (!items.length) { bs.status = "保存する実行先を選んでください"; renderChains(); return; }
      const name = nm.value.trim() || "セット" + (bs.sets.length + 1); bs.sets = [...bs.sets.filter((x) => x.name !== name), { name, items, mode: bs.mode, chainId: bs.mode === "chain" ? bs.chainId : "", chainName: bs.mode === "chain" ? ((chains.find((c) => c.id === bs.chainId) || {}).name || "") : "", prompt: bs.prompt, images: bs.mode === "single" ? bs.images.slice() : [] }];
      await qSet({ cpwBatchSets: bs.sets }); bs.status = "セット「" + name + "」を保存しました"; renderChains(); } }));
    if (bs.running) foot.append(h("button", { class: "cpw-b", type: "button", text: "実行を中断", onclick: () => bsend({ type: "cpw-batch-cancel" }) }));
    else foot.append(h("button", { class: "cpw-b pri", type: "button", text: (bs.warnSig && bs.warnSig === batchSig()) ? "確認済み：この内容で実行" : `選んだ ${selectedN || 0} 件に実行`, onclick: async () => {
      if (!bs.sel.size && !bs.extra.length) { bs.status = "手順1で実行先を選んでください"; renderChains(); return; }
      const cch = bs.mode === "chain" ? chains.find((c) => c.id === bs.chainId) : null;
      if (bs.mode === "chain" && !cch) { bs.status = "手順2でチェーンを選んでください"; renderChains(); return; }
      if (bs.mode === "single" && !bs.prompt.trim()) { bs.status = "手順2でプロンプトを入力してください"; renderChains(); return; }
      if (batchTexts().some((t) => hintsOf(t).length)) { const sig = batchSig(); if (bs.warnSig !== sig) { bs.warnSig = sig; bs.status = "更新系の可能性があります。手順3を確認してください。"; renderChains(); return; } }
      bs.warnSig = null; if (cch) { rememberVars(cch, bs.chainVars); touchChain(cch); }
      const targets = [...bs.tabs.filter((t) => bs.sel.has(t.id)).map((t) => ({ tabId: t.id, product: t.product })), ...bs.extra.map((x) => ({ url: x.url, title: x.title, product: batchProductOf(x) }))];
      const steps = cch ? cch.steps.map((s, i) => ({ text: s, images: (cch.images && cch.images[i]) || [] })) : null;
      const vars = {}; if (cch) for (const v of varsOf(cch.steps)) if (v !== "ブック名" && v !== "対象名") vars[v] = bs.chainVars[v] || "";
      const r = await bsend({ type: "cpw-batch-run", targets, prompt: cch ? "チェーン: " + cch.name : bs.prompt, steps, vars, stopOnError: !!bs.stopOnError, images: cch ? [] : bs.images });
      bs.status = r && r.ok ? "一括実行を始めました" : ((r && r.error) || "開始できませんでした"); bs.running = !!(r && r.ok); renderChains(); } }));
    batchPoll();
  }
  // ---- 一括実行の補助：更新系の確認・書き出し/取り込み・スケジュール・更新系ログ ----
  const fmtAt = (v) => { try { return new Date(v).toLocaleString("ja-JP", { month: "2-digit", day: "2-digit", hour: "2-digit", minute: "2-digit" }); } catch (_) { return ""; } };
  const hintsOf = (t) => (typeof cpwMutationHints === "function" ? cpwMutationHints(t) : []);
  const stampFile = () => { const d = new Date(), p = (n) => String(n).padStart(2, "0"); return d.getFullYear() + p(d.getMonth() + 1) + p(d.getDate()) + "-" + p(d.getHours()) + p(d.getMinutes()); };
  function batchTexts() {
    const cch = bs.mode === "chain" ? chains.find((c) => c.id === bs.chainId) : null;
    return cch ? cch.steps.slice() : [bs.prompt || ""];
  }
  const batchSig = () => JSON.stringify([bs.mode, bs.chainId, batchTexts(), [...bs.sel].sort(), bs.extra.map((x) => x.url)]);
  function setTexts(set) {
    if (!set) return [];
    if (set.mode === "chain") { const c = chains.find((y) => y.name === set.chainName) || chains.find((y) => y.id === set.chainId); return c ? c.steps : []; }
    return [set.prompt || ""];
  }
  function batchTabs() {
    const mk = (id, label) => h("button", { class: "cpw-b" + (bs.tab === id ? " pri" : ""), type: "button", text: label, onclick: (event) => {
      event.preventDefault(); event.stopPropagation(); bs.tab = id;
      try { renderChains(); } catch (error) { bs.status = label + "を開けませんでした: " + String(error && error.message || error); containContextError(error); console.warn("[CopiloChatToolkit]", bs.status); }
    } });
    const labels = { run: "▶ 今すぐ実行", sched: "◷ 予約実行", log: "▤ 更新履歴" };
    return h("nav", { class: "cpw-batch-tabs", "aria-label": "一括実行の画面" }, ...batchTabIds().map((id) => mk(id, labels[id])));
  }
  // ファイルに書き出す。小さいものは、会話の書き出しと同じ経路(背景)で保存する。大きいものはリンクで保存する
  async function saveTextFile(baseName, ext, text, mime) {
    if (text.length < 1.5e6) {
      try { const r = await qSend({ type: "cpw-download", name: baseName, ext, text }); if (r && r.ok) return true; } catch (_) {}
    }
    try {
      const url = URL.createObjectURL(new Blob([text], { type: mime }));
      const a = document.createElement("a"); a.href = url; a.download = baseName + "." + ext; a.style.display = "none";
      document.body.appendChild(a); a.click(); setTimeout(() => { a.remove(); URL.revokeObjectURL(url); }, 2000);
      return true;
    } catch (_) { return false; }
  }

  // ---- チェーンとセットの書き出し・取り込み ----
  async function exportShare() {
    const v = await qGet("cpwBatchSets");
    const data = { app: "copilot-chat-toolkit", kind: "chains-and-sets", version: 1, exportedAt: new Date().toISOString(),
      chains: chains.map((c) => ({ name: c.name, steps: c.steps, images: c.images || [], places: chPlaces(c), tags: c.tags || [], fav: !!c.fav,
        confirmationPolicy: validPolicy(c.confirmationPolicy), continueOnCancel: c.continueOnCancel === true })),
      sets: (v.cpwBatchSets || []).map((s) => ({ name: s.name, items: (s.items || []).map((it) => ({ ...it, product: batchProductOf(it) })), products: setProducts(s), mode: s.mode || "single", chainName: s.chainName || "", prompt: s.prompt || "", images: s.images || [] })) };
    const ok = await saveTextFile("copilot-toolkit-share-" + stampFile(), "json", JSON.stringify(data, null, 1), "application/json");
    return ok ? "書き出しました(チェーン " + data.chains.length + " 件、セット " + data.sets.length + " 件)。前回入力した変数・ログ・スケジュールは含みません。" : "書き出せませんでした。";
  }
  const IMG_RE = /^data:image\/(png|jpe?g|gif|webp);base64,/;
  function cleanImgs(arr) {
    const out = []; let total = 0;
    for (const im of (Array.isArray(arr) ? arr : [])) {
      if (out.length >= 5 || !im || typeof im.name !== "string" || typeof im.data !== "string") continue;
      const m = IMG_RE.exec(im.data); if (!m || /[^A-Za-z0-9+/=]/.test(im.data.slice(m[0].length))) continue;
      if (total + im.data.length > 8e6) break;
      total += im.data.length; out.push({ name: im.name.slice(0, 80), data: im.data });
    }
    return out;
  }
  const importBatchProduct = (it) => {
    try {
      if (!it || new URL(it.url).protocol !== "https:") return null;
      const p = BATCH_PRODUCTS.includes(it.product) ? it.product : cpwProductFromTab(it.url, it.title);
      return BATCH_PRODUCTS.includes(p) ? p : null;
    } catch (_) { return null; }
  };
  async function importShare(file) {
    if (!file) return "";
    if (file.size > 40e6) return "ファイルが大きすぎます(40MB まで)。";
    let data; try { data = JSON.parse(await file.text()); } catch (_) { return "JSON として読み取れませんでした。"; }
    if (!data || data.app !== "copilot-chat-toolkit" || data.kind !== "chains-and-sets" || data.version !== 1) return "この拡張機能の書き出しファイルではありません。";
    let dropped = 0;
    const takenC = new Set(chains.map((c) => c.name)), nameMap = {}, addC = [];
    const uniq = (name, taken) => { if (!taken.has(name)) { taken.add(name); return name; } let k = 1, n; do { n = name + " (取り込み" + (k > 1 ? k : "") + ")"; k++; } while (taken.has(n)); taken.add(n); return n; };
    for (const c of (Array.isArray(data.chains) ? data.chains : []).slice(0, 200)) {
      if (!c || typeof c.name !== "string" || !Array.isArray(c.steps)) { dropped++; continue; }
      const steps = [], images = [];
      c.steps.slice(0, 50).forEach((s, i) => { if (typeof s === "string" && s.trim()) { steps.push(s.slice(0, 20000)); images.push(cleanImgs(c.images && c.images[i])); } });
      if (!steps.length) { dropped++; continue; }
      const nm = uniq(c.name.slice(0, 200) || "名前なし", takenC); nameMap[c.name] = nm;
       addC.push({ id: newId(), name: nm, steps, images, places: Array.isArray(c.places) ? c.places.filter((p) => CPW_PRODUCTS.includes(p)).slice(0, 6) : [], tags: parseTags(Array.isArray(c.tags) ? c.tags.join(",") : ""), fav: c.fav === true,
         // 新規取り込みは、元データの方針に関係なく未確認として手動確認から始める。
         confirmationPolicy: "manual", continueOnCancel: false });
    }
    const v = await qGet("cpwBatchSets"); const curSets = v.cpwBatchSets || [];
    const takenS = new Set(curSets.map((s) => s.name)), addS = [];
    for (const s of (Array.isArray(data.sets) ? data.sets : []).slice(0, 200)) {
      if (!s || typeof s.name !== "string" || !Array.isArray(s.items)) { dropped++; continue; }
      const items = s.items.slice(0, 100).map((it) => ({ it, product: importBatchProduct(it) })).filter((x) => x.product)
        .map(({ it, product }) => ({ title: String(it.title || "").slice(0, 200), url: it.url.slice(0, 2000), product }));
      if (!items.length) { dropped++; continue; }
      const cn = typeof s.chainName === "string" ? s.chainName.slice(0, 200) : "";
      addS.push({ name: uniq(s.name.slice(0, 200) || "名前なし", takenS), items, mode: s.mode === "chain" ? "chain" : "single", chainId: "", chainName: nameMap[cn] || cn,
        prompt: typeof s.prompt === "string" ? s.prompt.slice(0, 20000) : "", images: cleanImgs(s.images) });
    }
    if (addC.length) { chains = [...chains, ...addC]; await saveChains(); }
    if (addS.length) { bs.sets = [...curSets, ...addS]; await qSet({ cpwBatchSets: bs.sets }); }
    return "取り込みました(チェーン " + addC.length + " 件、セット " + addS.length + " 件" + (dropped ? "、読み込めず除外 " + dropped + " 件" : "") + ")。同じ名前は「(取り込み)」を付けています。";
  }
  function shareButtons(onDone) {
    const inp = h("input", { type: "file", accept: ".json,application/json", style: "display:none" });
    inp.onchange = async () => { const m = await importShare(inp.files[0]); inp.value = ""; onDone(m); };
    return h("span", { style: "display:inline-flex;gap:6px" },
      h("button", { class: "cpw-b", type: "button", text: "書き出し", title: "チェーンと保存済みセットを JSON ファイルに書き出します(共有用)", onclick: async () => onDone(await exportShare()) }),
      h("button", { class: "cpw-b", type: "button", text: "取り込み", title: "書き出したファイルから、チェーンとセットを取り込みます", onclick: () => inp.click() }), inp);
  }
  const shareRow = () => h("div", { style: "display:flex;gap:6px;align-items:center;margin:4px 0" }, h("span", { class: "note", style: "margin:0", text: "共有:" }), shareButtons((m) => { bs.status = m; renderChains(); }));

  // ---- スケジュール実行 ----
  const REPEAT_LABEL = { daily: "毎日", weekdays: "平日(月〜金)", weekly: "毎週(曜日を選ぶ)", monthly: "毎月(日にちを選ぶ)", once: "1回だけ" };
  const DOW = ["日", "月", "火", "水", "木", "金", "土"];
  const repeatText = (s) => s.repeat === "weekly" ? "毎週 " + (s.dows || []).slice().sort().map((d) => DOW[d]).join("・")
    : s.repeat === "monthly" ? "毎月 " + (s.dom === "last" ? "月末" : (s.dom || 1) + "日") : (REPEAT_LABEL[s.repeat] || s.repeat);
  async function loadSched() { const v = await qGet("cpwSchedules"); bs.schedules = Array.isArray(v.cpwSchedules) ? v.cpwSchedules.filter((s) => s && typeof s === "object") : []; if (chEl && chView.mode === "batch" && bs.tab === "sched") renderChains(); }
  function renderSched(body) {
    if (bs.schedules === null) { bs.schedules = []; void loadSched(); }
    if (!Array.isArray(bs.schedules)) bs.schedules = [];
    if (!Array.isArray(bs.sets)) bs.sets = [];
    if (!bs.sets.length) void qGet("cpwBatchSets").then((v) => { const saved = Array.isArray(v.cpwBatchSets) ? v.cpwBatchSets : []; if (!bs.sets.length && saved.length) { bs.sets = saved; renderChains(); } });
    body.append(h("div", { class: "note", text: "保存済みのセット(対象タブ、チェーンまたはプロンプト、画像)を、決めた時刻に自動で実行します。ブラウザが開いている間だけ動き、実行中はタブが前面に切り替わります。チェーンの {{ }} には、前回入力した内容を使います。結果は Markdown でダウンロードされます。" }));
    const scheduleProduct = batchProductSelect(bs.scheduleProduct, (v) => { bs.scheduleProduct = v; renderChains(); }, true, "スケジュールの製品フィルター");
    const scheduleQuery = h("input", { type: "search", placeholder: "スケジュールを検索", "aria-label": "スケジュールを検索", style: "flex:1;min-width:150px" });
    scheduleQuery.value = bs.scheduleQuery; scheduleQuery.oninput = () => { bs.scheduleQuery = scheduleQuery.value; }; scheduleQuery.onchange = () => renderChains();
    scheduleQuery.onkeydown = (e) => { if (e.key === "Enter") { e.preventDefault(); bs.scheduleQuery = scheduleQuery.value; renderChains(); } };
    body.append(h("div", { style: "display:flex;gap:6px;align-items:center;margin:4px 0 8px;flex-wrap:wrap" }, scheduleProduct, scheduleQuery));
    const shownSchedules = bs.schedules.filter((s) => {
      const set = bs.sets.find((x) => x.name === s.setName);
      if (bs.scheduleProduct !== "all" && (!set || !setProducts(set).includes(bs.scheduleProduct))) return false;
      const q = String(bs.scheduleQuery || "").trim().toLowerCase();
      return !q || [s.name, s.setName, set && set.chainName, set && set.prompt, set && productsText(set)].join("\n").toLowerCase().includes(q);
    });
    for (const s of shownSchedules) {
      const set = bs.sets.find((x) => x.name === s.setName);
      const card = h("div", { class: "ch", style: "display:block" },
        h("div", { style: "font-weight:600", text: (s.name || s.setName) + (s.enabled ? "" : "(無効)") }),
        h("div", { style: "font-size:12px;opacity:.8", text: `${repeatText(s)} ${s.date && s.repeat === "once" ? s.date + " " : ""}${s.time} ・ ${set ? productsText(set) + " ・ " : ""}セット「${s.setName}」${set ? "" : "(見つかりません)"}${s.allowWrite ? " ・ 更新系を許可" : ""}` }),
        h("div", { style: "font-size:12px;opacity:.8", text: `次回: ${s.enabled && s.next ? fmtAt(s.next) : "—"} ／ 前回: ${s.lastRun ? fmtAt(s.lastRun) + " " + (s.lastResult || "") : "まだ実行していません"}` }));
      const nowBtn = h("button", { class: "cpw-b", type: "button", text: "今すぐ試す", title: "いま、このスケジュールの内容を1回実行します", onclick: async () => {
        const r = await bsend({ type: "cpw-batch-sched-now", id: s.id }); bs.status = r && r.ok ? "実行を始めました" : ((r && r.error) || "開始できませんでした"); renderChains(); } });
      const togBtn = h("button", { class: "cpw-b", type: "button", text: s.enabled ? "無効にする" : "有効にする", onclick: async () => {
        s.enabled = !s.enabled; s.nextSig = ""; await qSet({ cpwSchedules: bs.schedules }); renderChains(); } });
      const editBtn = h("button", { class: "cpw-b", type: "button", text: "編集", onclick: () => {
        bs.sf = { editId: s.id, name: s.name || "", set: s.setName || "", repeat: s.repeat || "daily", time: s.time || "09:00", date: s.date || "", allow: !!s.allowWrite,
          dows: Array.isArray(s.dows) ? s.dows.slice() : [1], dom: s.dom || "1" };
        renderChains();
      } });
      const delBtn = h("button", { class: "cpw-i", type: "button", text: "🗑", title: "削除", onclick: async (e) => {
        const b = e.currentTarget;
        if (b.dataset.armed) { bs.schedules = bs.schedules.filter((x) => x !== s); await qSet({ cpwSchedules: bs.schedules }); renderChains(); }
        else { b.dataset.armed = "1"; b.textContent = "削除する"; b.style.color = "#c50f1f"; setTimeout(() => { if (b.isConnected) { delete b.dataset.armed; b.textContent = "🗑"; b.style.color = ""; } }, 3000); } } });
      card.append(h("div", { style: "display:flex;gap:6px;margin-top:6px" }, nowBtn, editBtn, togBtn, delBtn)); body.append(card);
    }
    if (!bs.schedules.length) body.append(h("div", { class: "empty", text: "まだスケジュールはありません。" }));
    else if (!shownSchedules.length) body.append(h("div", { class: "empty", text: "条件に一致するスケジュールはありません。" }));
    const f = bs.sf;
    body.append(h("div", { style: "font-weight:700;margin:10px 0 4px", text: f.editId ? "スケジュールを編集" : "スケジュールを追加" }));
    if (!bs.sets.length) { body.append(h("div", { class: "note", text: "先に「実行」タブで、対象タブとチェーン(またはプロンプト)を選んで、セットとして保存してください。" })); return; }
    const nm = h("input", { type: "text", placeholder: "名前(省略可)" }); nm.value = f.name; nm.oninput = () => { f.name = nm.value; };
    const ss = h("select", { style: "width:100%;margin-top:4px" }); ss.add(new Option("実行するセットを選ぶ…", "")); bs.sets.forEach((x) => ss.add(new Option(x.name + " [" + productsText(x) + "] (" + x.items.length + "件)", x.name)));
    ss.value = bs.sets.some((x) => x.name === f.set) ? f.set : ""; ss.onchange = () => { f.set = ss.value; renderChains(); };
    const rp = h("select", {}); Object.entries(REPEAT_LABEL).forEach(([v, t]) => rp.add(new Option(t, v))); rp.value = f.repeat; rp.onchange = () => { f.repeat = rp.value; renderChains(); };
    const tm = h("input", { type: "time", style: "width:auto" }); tm.value = f.time; tm.oninput = () => { f.time = tm.value; };
    const row = h("div", { style: "display:flex;gap:6px;align-items:center;margin-top:4px" }, rp, tm);
    if (f.repeat === "once") { const dt = h("input", { type: "date", style: "width:auto" }); dt.value = f.date; dt.oninput = () => { f.date = dt.value; }; row.append(dt); }
    body.append(nm, ss, row);
    if (f.repeat === "weekly") {
      const dr = h("div", { style: "display:flex;gap:8px;flex-wrap:wrap;margin-top:6px;font-size:12px" });
      DOW.forEach((n, d) => { const c = h("input", { type: "checkbox" }); c.checked = f.dows.includes(d); c.onchange = () => { f.dows = c.checked ? [...new Set([...f.dows, d])] : f.dows.filter((x) => x !== d); };
        dr.append(h("label", {}, c, " " + n)); });
      body.append(h("div", { class: "note", style: "margin-bottom:0", text: "実行する曜日(複数選べます)" }), dr);
    }
    if (f.repeat === "monthly") {
      const dm = h("select", { style: "width:auto" });
      for (let d = 1; d <= 31; d++) dm.add(new Option(d + "日", String(d)));
      dm.add(new Option("月末", "last")); dm.value = f.dom; dm.onchange = () => { f.dom = dm.value; };
      body.append(h("div", { style: "display:flex;gap:6px;align-items:center;margin-top:6px;font-size:12px" }, "毎月", dm, "に実行"),
        h("div", { class: "note", text: "29〜31日を選んだ月に、その日がないときは、その月の最終日に実行します。" }));
    }
    const chosen = bs.sets.find((x) => x.name === f.set), flagged = chosen && setTexts(chosen).some((t) => hintsOf(t).length);
    const al = h("input", { type: "checkbox" }); al.checked = !!f.allow; al.onchange = () => { f.allow = al.checked; };
    body.append(h("label", { style: "display:block;margin-top:6px;font-size:12px" }, al, " 更新系の手順を含む場合も、確認なしで自動実行する"),
      h("div", { class: "note", style: flagged ? "color:#f2b400" : "", text: flagged ? "このセットには、更新系の可能性がある手順が含まれます。上のチェックを入れないと、自動実行は止まります(ログに残ります)。" : "自動実行では、実行前の確認ができません。更新系の可能性がある手順は、チェックがなければ実行されません。" }));
    const saveSchedule = h("button", { class: "cpw-b pri", type: "button", text: f.editId ? "変更を保存" : "スケジュールを追加", onclick: async () => {
      if (!f.set) { bs.status = "セットを選んでください"; renderChains(); return; }
      if (!f.time) { bs.status = "時刻を入れてください"; renderChains(); return; }
      if (f.repeat === "weekly" && !f.dows.length) { bs.status = "曜日を1つ以上選んでください"; renderChains(); return; }
      if (f.repeat === "once") { const d = new Date(f.date + "T" + f.time + ":00"); if (!f.date || isNaN(d) || d.getTime() <= Date.now()) { bs.status = "1回だけの場合は、これから先の日付と時刻を入れてください"; renderChains(); return; } }
      const old = f.editId ? bs.schedules.find((s) => s.id === f.editId) : null;
      const saved = { id: old ? old.id : newId(), name: f.name.trim(), setName: f.set, products: setProducts(bs.sets.find((x) => x.name === f.set)), repeat: f.repeat, time: f.time,
        date: f.repeat === "once" ? f.date : "", dows: f.repeat === "weekly" ? f.dows.slice() : [], dom: f.repeat === "monthly" ? f.dom : "", allowWrite: !!f.allow,
        enabled: old ? old.enabled !== false : true, next: null, nextSig: "", lastRun: old ? old.lastRun || "" : "", lastResult: old ? old.lastResult || "" : "" };
      bs.schedules = old ? bs.schedules.map((s) => s === old ? saved : s) : [...bs.schedules, saved];
      await qSet({ cpwSchedules: bs.schedules });
      bs.sf = { editId: "", name: "", set: "", repeat: "daily", time: "09:00", date: "", allow: false, dows: [1], dom: "1" };
      bs.status = old ? "スケジュールの変更を保存しました" : "スケジュールを追加しました"; renderChains(); } });
    body.append(saveSchedule);
    if (f.editId) body.append(" ", h("button", { class: "cpw-b", type: "button", text: "編集を取り消す", onclick: () => {
      bs.sf = { editId: "", name: "", set: "", repeat: "daily", time: "09:00", date: "", allow: false, dows: [1], dom: "1" }; renderChains();
    } }));
    body.append(h("div", { class: "cpw-bst", style: "margin-top:6px;white-space:pre-wrap;font-size:12px;opacity:.85", text: bs.status }));
  }

  // ---- 更新系ログ ----
  async function loadLog() { const v = await qGet("cpwActionLog"); bs.log = v.cpwActionLog || []; if (chEl && chView.mode === "batch" && bs.tab === "log") renderChains(); }
  const TRIG = { manual: "手動", schedule: "スケジュール" };
  function renderLog(body, foot) {
    if (bs.log === null) { bs.log = []; void loadLog(); }
    body.append(h("div", { class: "note", text: "更新系の可能性がある手順(更新・削除・作成・送信などの語を含むもの)を、送った内容と回答つきで、日時とともに記録します。この端末の中だけに保存され、最大300件です。語は目安なので、実際に更新されたかは回答や対象で確認してください。" }));
    const rows = bs.log.slice().reverse().slice(0, 60);
    if (!rows.length) body.append(h("div", { class: "empty", text: "まだ記録はありません。" }));
    for (const e of rows) {
      body.append(h("details", { style: "margin:4px 0;border:1px solid rgba(127,127,127,.3);border-radius:6px;padding:4px 8px" },
        h("summary", { style: "cursor:pointer", text: `${fmtAt(e.at)}  ${e.ok ? "✓" : "✕"}  ${e.product && BATCH_LABEL[e.product] ? "[" + BATCH_LABEL[e.product] + "] " : ""}${e.book || ""}  [${TRIG[e.trigger] || e.trigger}${e.schedule ? ":" + e.schedule : ""}]` }),
        h("div", { style: "font-size:12px;opacity:.8;margin-top:4px", text: "検出した語: " + (e.hints || []).join("、") }),
        h("div", { style: "font-size:12px;white-space:pre-wrap;margin-top:4px", text: "送信: " + e.prompt }),
        h("div", { style: "font-size:12px;white-space:pre-wrap;margin-top:4px;max-height:160px;overflow:auto", text: e.ok ? "回答: " + (e.answer || "") : "失敗: " + (e.note || "") })));
    }
    foot.append(h("button", { class: "cpw-b", type: "button", text: "Markdown で書き出し", onclick: async () => {
      const md = "# 更新系ログ\n\n" + bs.log.slice().reverse().map((e) => `## ${new Date(e.at).toLocaleString("ja-JP")} ${e.ok ? "完了" : "失敗"} — ${e.book || ""}\n\n- 製品: ${BATCH_LABEL[e.product] || "不明"}\n- 起動: ${TRIG[e.trigger] || e.trigger}${e.schedule ? "(" + e.schedule + ")" : ""}\n- 検出した語: ${(e.hints || []).join("、")}\n\n**送信:** ${e.prompt}\n\n${e.ok ? e.answer || "" : "失敗: " + (e.note || "")}\n`).join("\n");
      bs.status = (await saveTextFile("copilot-action-log-" + stampFile(), "md", md, "text/markdown")) ? "書き出しました" : "書き出せませんでした"; renderChains(); }}),
      h("button", { class: "cpw-b", type: "button", text: "ログを消す", onclick: async (e) => {
        const b = e.currentTarget;
        if (b.dataset.armed) { bs.log = []; await qSet({ cpwActionLog: [] }); renderChains(); }
        else { b.dataset.armed = "1"; b.textContent = "本当に消す"; b.style.color = "#c50f1f"; setTimeout(() => { if (b.isConnected) { delete b.dataset.armed; b.textContent = "ログを消す"; b.style.color = ""; } }, 3000); } } }));
  }
  try { chrome.storage.onChanged.addListener((ch, area) => {
    if (area !== "local") return;
    if (ch.cpwSchedules) { bs.schedules = ch.cpwSchedules.newValue || []; if (chEl && chView.mode === "batch" && bs.tab === "sched") renderChains(); }
    if (ch.cpwActionLog) { bs.log = ch.cpwActionLog.newValue || []; if (chEl && chView.mode === "batch" && bs.tab === "log") renderChains(); }
  }); } catch (_) {}

  // ---- M365呼び出しパネル(辞典は tool-catalog.js) ----
  // M365 に詳しくない人にも「チャット以外にこんなことができる」と伝わるように、3段の折りたたみにする。
  //  1段目：アプリ(メール・予定表など)と、できることの見出しを1行で
  //  2段目：開くと「できること」の見出し(送信・返信など)が並ぶ
  //  3段目：見出しを押すと、やり方(説明・文例・入力欄へ送るボタン)が開く
  const TOOL_PRODUCTS = ["chat", "excel", "word", "powerpoint", "onenote", "sharepoint", "onedrive", "lists"];
  const TOOL_PRODUCT_LABEL = { chat: "Copilot Chat", excel: "Excel", word: "Word", powerpoint: "PowerPoint", onenote: "OneNote", sharepoint: "SharePoint", onedrive: "OneDrive", lists: "Microsoft Lists" };
  const tools = { q: "", dom: "", kind: "", product: "", open: null, vals: {}, marks: {}, openDom: new Set(), openItem: new Set() };
  let toolCatalogOverride = null;
  try { qGet({ cpwToolMarks: {}, cpwToolCatalogOverride: null }, (v) => {
    tools.marks = v.cpwToolMarks || {};
    const x = normalizeImportedCatalog(v.cpwToolCatalogOverride, false);
    toolCatalogOverride = x && x.catalog;
    if (chEl && chView.mode === "tools") renderChains();
  }); } catch (_) {}
  const currentToolCatalog = () => toolCatalogOverride || (typeof CPW_TOOL_CATALOG !== "undefined" ? CPW_TOOL_CATALOG : null);
  globalThis.__cpwCurrentToolCatalog = currentToolCatalog;
  const isoDateValue = (v) => { const m = String(v || "").match(/^(\d{4}-\d{2}-\d{2})/); return m ? m[1] : ""; };
  const isoDate = (v) => !!isoDateValue(v);
  const urlOk = (v) => { try { return new URL(v).protocol === "https:"; } catch (_) { return false; } };
  const asArray = (v) => Array.isArray(v) ? v : (v == null ? [] : [v]);
  const firstValue = (o, keys, fallback = "") => { for (const k of keys) if (o && o[k] != null && o[k] !== "") return o[k]; return fallback; };
  const keyToken = (v) => String(v || "").toLowerCase().normalize("NFKC").replace(/^.*?[\/:.]/, "").replace(/[^a-z0-9ぁ-んァ-ヶ一-龠]+/g, "");
  const stableId = (v, prefix) => {
    const raw = String(v || "").trim(), ascii = raw.toLowerCase().normalize("NFKC").replace(/[^a-z0-9]+/g, "-").replace(/^-+|-+$/g, "").slice(0, 64);
    if (ascii) return ascii;
    let h = 2166136261; for (const c of raw) { h ^= c.codePointAt(0); h = Math.imul(h, 16777619); }
    return raw ? `${prefix || "item"}-${(h >>> 0).toString(36)}` : "";
  };
  const objectRows = (v, idKey = "id") => {
    if (Array.isArray(v)) return v;
    if (!v || typeof v !== "object") return [];
    return Object.entries(v).map(([k, x]) => x && typeof x === "object" ? ({ [idKey]: k, ...x }) : ({ [idKey]: k, title: String(x || k) }));
  };
  const productAliases = { copilot: "chat", copilotchat: "chat", m365copilot: "chat", m365chat: "chat", ppt: "powerpoint", powerpoint: "powerpoint", sp: "sharepoint", spo: "sharepoint", sharepoint: "sharepoint", onedrive: "onedrive", microsoftlists: "lists", list: "lists", lists: "lists" };
  const defaultProducts = (domainId) => {
    const m = { mail: ["chat"], calendar: ["chat"], teams: ["chat"], people: ["chat"], planner: ["chat"], cowork: ["chat"], workiq: ["chat"],
      sharepoint: ["chat", "sharepoint", "lists"], onedrive: ["chat", "onedrive"], word: ["chat", "word"], excel: ["chat", "excel"], powerpoint: ["chat", "powerpoint"], onenote: ["chat", "onenote"],
      search: TOOL_PRODUCTS.slice() };
    return (m[domainId] || TOOL_PRODUCTS).slice();
  };
  function productsOf(value, domainId, fallbackValue) {
    let raw = value;
    if (raw == null || raw === "") raw = fallbackValue;
    if (typeof raw === "string") raw = raw.split(/[,、，;|\/\s]+/);
    const out = [];
    for (const v of asArray(raw)) {
      const t = keyToken(typeof v === "object" ? firstValue(v, ["id", "product", "name", "label"], "") : v);
      if (!t) continue;
      if (/^(all|any|every|全製品|すべて)$/.test(t)) { TOOL_PRODUCTS.forEach((p) => out.push(p)); continue; }
      if (/^(office|officeapps|microsoft365apps)$/.test(t)) { ["excel", "word", "powerpoint", "onenote"].forEach((p) => out.push(p)); continue; }
      const p = productAliases[t] || (TOOL_PRODUCTS.includes(t) ? t : ""); if (p) out.push(p);
    }
    return [...new Set(out.length ? out : defaultProducts(domainId))];
  }
  const PROMPT_SLOT_RE = /\{\{[^{}]{1,50}\}\}/;
  const slot = (name) => "{{" + name + "}}";
  function normalizePromptExample(value, domainId) {
    let text = String(value || "").replace(/\s+/g, " ").trim(); if (!text) return "";
    // 既存の {{プレースホルダー}} は一時退避し、名前や対象物の正規化で壊さない。
    const kept = [];
    text = text.replace(/\{\{[^{}]{1,50}\}\}/g, (m) => { kept.push(m); return `\uE000${kept.length - 1}\uE001`; });
    const personSlot = domainId === "people" ? "名前" : domainId === "calendar" ? "参加者" : domainId === "mail" ? "相手" : "人物名";
    text = text.replace(/(?:[一-龠々]{1,10}|[ァ-ヶー]{2,20}|[A-Z][A-Za-z'’-]{1,30}(?:\s+[A-Z][A-Za-z'’-]{1,30})?)\s*(さん|様)/g, (_, honorific) => slot(personSlot) + (honorific === "様" ? " 様" : " さん"));
    // 拡張子つきファイル名は、後続の「リスト」「フォルダー」判定より先に退避する。
    text = text.replace(/(?:[A-Za-z0-9一-龠々ァ-ヶー_()（）-]{1,80}\.(?:docx?|xlsx?|pptx?|pdf|csv|txt|md|json|zip))\b/gi, slot("ファイル名"));
    if (domainId === "sharepoint") {
      text = text.replace(/(?:[一-龠々ァ-ヶーA-Za-z0-9_-]{2,30})サイト/g, slot("サイト名") + " サイト");
      text = text.replace(/(?:[一-龠々ァ-ヶーA-Za-z0-9_-]{2,30})リスト/g, slot("リスト名") + " リスト");
    }
    if (domainId === "teams") text = text.replace(/(?:[一-龠々ァ-ヶーA-Za-z0-9_-]{2,30})チャンネル/g, slot("チャンネル名") + " チャンネル");
    if (["mail", "sharepoint", "onedrive"].includes(domainId)) text = text.replace(/(?:[一-龠々ァ-ヶーA-Za-z0-9_-]{2,30})フォルダー/g, slot("フォルダー名") + " フォルダー");
    const contextual = [
      [/この(?:ファイル|文書|資料|プレゼン(?:テーション)?|ノート|メモ|企画書|草案)/g, slot("ファイル名")],
      [/このフォルダー/g, slot("フォルダー名") + " フォルダー"], [/このサイト/g, slot("サイト名") + " サイト"],
      [/このリスト/g, slot("リスト名") + " リスト"], [/このチャンネル/g, slot("チャンネル名") + " チャンネル"],
      [/この(?:プラン|計画)/g, slot("プラン名")], [/このチャット/g, slot("チャット名")],
      [/このデータ(?:セット)?/g, slot("データ")], [/このテーマ/g, slot("テーマ")], [/この依頼/g, slot("依頼内容")],
      [/この(?:内容|概要)/g, slot("内容")]
    ];
    contextual.forEach(([re, replacement]) => { text = text.replace(re, replacement); });
    text = text.replace(/\uE000(\d+)\uE001/g, (_, i) => kept[Number(i)] || "");
    return text.replace(/\s+/g, " ").trim();
  }
  function normalizePromptList(value, domainId, known) {
    const prior = asArray(known && known.prompts).filter((x) => typeof x === "string" && x.trim());
    const incoming = asArray(value).map((x) => typeof x === "string" ? x : firstValue(x, ["prompt", "text", "example"], "")).filter((x) => typeof x === "string" && x.trim());
    const out = incoming.map((x, i) => {
      // 既存項目で、新しい取得結果が具体例だけになった場合は、旧カタログの再利用可能な文例を優先する。
      if (!PROMPT_SLOT_RE.test(x) && prior[i] && PROMPT_SLOT_RE.test(prior[i])) return prior[i];
      if (!PROMPT_SLOT_RE.test(x) && prior.length === 1 && PROMPT_SLOT_RE.test(prior[0])) return prior[0];
      return normalizePromptExample(x, domainId);
    }).filter(Boolean);
    return [...new Set(out)].slice(0, 20);
  }
  const sourceUrlsOf = (v) => {
    const out = [];
    const add = (x) => { if (typeof x === "string") { const ms = x.match(/https:\/\/[^\s\]})>,"']+/g) || []; ms.forEach((u) => { if (urlOk(u)) out.push(u); }); }
      else if (x && typeof x === "object") add(firstValue(x, ["url", "href", "sourceUrl"])); };
    asArray(v).forEach(add); return [...new Set(out)];
  };
  function unwrapCatalog(raw) {
    if (Array.isArray(raw)) return { domains: raw };
    let x = raw;
    for (let i = 0; i < 4 && x && typeof x === "object"; i++) {
      if (Array.isArray(x.domains) || Array.isArray(x.apps) || Array.isArray(x.categories)) return x;
      if ((x.domains && typeof x.domains === "object") || (x.apps && typeof x.apps === "object") || (x.categories && typeof x.categories === "object")) return x;
      const nx = firstValue(x, ["catalog", "toolCatalog", "data", "result", "payload"], null);
      if (!nx || nx === x) break; x = nx;
    }
    // domain を各項目に持つフラットな tools/functions 形式も、domain ごとの形へ直す。
    if (x && typeof x === "object") {
      const flat = firstValue(x, ["tools", "functions", "capabilities", "items"], null);
      if (Array.isArray(flat) && flat.length) {
        const dm = new Map();
        for (const it of flat) {
          if (!it || typeof it !== "object") continue;
          const did = String(firstValue(it, ["domainId", "domain", "appId", "app", "category"], "other"));
          if (!dm.has(did)) dm.set(did, { id: did, name: String(firstValue(it, ["domainName", "appName", "categoryName"], did)), items: [] });
          dm.get(did).items.push(it);
        }
        if (dm.size) return { ...x, domains: [...dm.values()] };
      }
    }
    return x;
  }
  function catalogForExport(raw) {
    const C = raw || {}; const checked = isoDateValue(C.retrieved) || isoDateValue(C.updatedAt) || new Date().toISOString().slice(0, 10);
    const sources = asArray(C.sources).filter((x) => x && urlOk(x.url)).map((x) => ({ title: String(x.title || x.url), url: x.url, checkedDate: isoDateValue(x.checkedDate) || checked }));
    const allUrls = sources.map((x) => x.url);
    const policy = (it) => ({ operationClass: String(it.operationClass || (it.kind === "read" ? "read" : "write")),
      automation: { allowOnce: it.automation && it.automation.allowOnce === true, scope: String(it.automation && it.automation.scope || "manual-only") },
      recommendedAction: String(it.recommendedAction || "manual-confirm"),
      confirmation: { toolAliases: asArray(it.confirmation && it.confirmation.toolAliases).map(String).slice(0, 20), operationAliases: asArray(it.confirmation && it.confirmation.operationAliases).map(String).slice(0, 30), targetRequired: !it.confirmation || it.confirmation.targetRequired !== false } });
    return { schemaVersion: 4, catalogVersion: String(C.catalogVersion || checked), updatedAt: isoDateValue(C.updatedAt) || checked, retrieved: checked,
      confirmationPolicy: C.confirmationPolicy || { schemaVersion: 1, defaultForMissing: "manual" },
      notes: asArray(C.notes).filter((x) => typeof x === "string").slice(0, 30), sources,
      domains: objectRows(C.domains, "id").map((d) => ({ id: String(d.id || ""), name: String(d.name || ""), basis: String(d.basis || ""),
        items: objectRows(d.items, "id").map((it) => ({ id: String(it.id || ""), title: String(it.title || ""), kind: it.kind === "write" ? "write" : "read", desc: String(it.desc || ""),
          prompts: normalizePromptList(it.prompts, d.id, null),
          products: productsOf(firstValue(it, ["products", "availableProducts", "callerProducts", "surfaces", "hosts", "product"], null), d.id, firstValue(d, ["products", "availableProducts", "callerProducts", "surfaces", "hosts", "product"], null)),
          sourceUrls: (sourceUrlsOf(it.sourceUrls).length ? sourceUrlsOf(it.sourceUrls) : allUrls).slice(0, 12), checkedDate: isoDateValue(it.checkedDate) || checked, ...policy(it),
          ...(it.deleted ? { deleted: true } : {}) })) })) };
  }
  function normalizeImportedCatalog(input, strict = true, base = currentToolCatalog()) {
    const raw = unwrapCatalog(input); if (!raw || typeof raw !== "object") return null;
    const dropped = [], baseCatalog = catalogForExport(base || {}), checked = isoDateValue(firstValue(raw, ["retrieved", "updatedAt", "checkedDate", "lastChecked"]));
    const sourceRaw = firstValue(raw, ["sources", "references", "officialSources"], []);
    const sourceList = Array.isArray(sourceRaw) ? sourceRaw : (sourceRaw && typeof sourceRaw === "object" ? Object.values(sourceRaw) : asArray(sourceRaw));
    const sources = sourceList.map((x) => typeof x === "string" ? { title: x, url: x } : x).filter((x) => x && urlOk(firstValue(x, ["url", "href", "sourceUrl"]))).map((x) => {
      const url = firstValue(x, ["url", "href", "sourceUrl"]); return { title: String(firstValue(x, ["title", "name", "label"], url)).slice(0, 300), url, checkedDate: isoDateValue(firstValue(x, ["checkedDate", "checkedAt", "verifiedAt"], checked)) || checked };
    });
    const allUrls = sources.map((x) => x.url), rawDomains = firstValue(raw, ["domains", "apps", "categories"], []), domains = [], seen = new Set();
    const domainAliases = { outlook: "mail", email: "mail", events: "calendar", schedule: "calendar", users: "people", person: "people", files: "onedrive", office365search: "search" };
    const resolveDomain = (d) => {
      const supplied = String(firstValue(d, ["id", "domainId", "key", "slug", "code"], "")).trim(), tk = keyToken(supplied), nameTk = keyToken(firstValue(d, ["name", "title", "displayName", "label"], ""));
      const exact = baseCatalog.domains.find((x) => x.id === supplied) || baseCatalog.domains.find((x) => keyToken(x.id) === tk || keyToken(x.name) === tk || keyToken(x.name) === nameTk);
      return exact ? exact.id : (domainAliases[tk] || supplied);
    };
    const normalizeKind = (v) => { const t = String(v || "").toLowerCase(); if (/write|mutat|update|create|delete|action|edit|send|post|更新|作成|削除|送信|投稿/.test(t)) return "write"; if (/read|search|fetch|get|list|view|参照|取得|検索|閲覧/.test(t)) return "read"; return ""; };
    for (const d of objectRows(rawDomains, "id")) {
      if (!d || typeof d !== "object") { dropped.push({ key: "domain:?", label: "ドメイン", reason: "オブジェクトではありません" }); continue; }
      let id = resolveDomain(d), name = String(firstValue(d, ["name", "title", "displayName", "label"], id)).trim(), rawItems = firstValue(d, ["items", "tools", "capabilities", "actions", "features", "functions"], null);
      id = id || stableId(name, "domain"); name = name || id;
      const itemRows = objectRows(rawItems, "id");
      if (!id || !name || (!Array.isArray(rawItems) && (!rawItems || typeof rawItems !== "object"))) { dropped.push({ key: "domain:" + (id || "?"), label: name || id || "ドメイン", reason: "名前または項目のまとまりを読み取れません" }); continue; }
      const baseDomain = baseCatalog.domains.find((x) => x.id === id), items = [];
      for (const it of itemRows) {
        if (!it || typeof it !== "object") { dropped.push({ key: id + "/?", label: name + " / 項目", reason: "オブジェクトではありません" }); continue; }
        const supplied = String(firstValue(it, ["id", "itemId", "toolId", "key", "slug", "code", "functionName"], "")).trim();
        let itemId = supplied.replace(new RegExp("^" + id.replace(/[.*+?^${}()|[\]\\]/g, "\\$&") + "[/:._-]", "i"), "");
        let title = String(firstValue(it, ["title", "name", "displayName", "label", "summary"], "")).trim();
        itemId = itemId || stableId(title, "item"); title = title || supplied || itemId;
        const tk = keyToken(itemId);
        const known = baseDomain && (baseDomain.items.find((x) => x.id === itemId) || baseDomain.items.find((x) => keyToken(x.id) === tk || keyToken(x.title) === tk || keyToken(x.title) === keyToken(title)));
        if (known) itemId = known.id;
        const desc = String(firstValue(it, ["desc", "description", "summary", "details", "basis"], title));
        const kind = normalizeKind(firstValue(it, ["kind", "access", "operation", "type", "mode"], "")) || normalizeKind([itemId, title, desc].join(" ")) || "read";
        const prompts = normalizePromptList(firstValue(it, ["prompts", "examples", "samplePrompts", "promptExamples"], []), id, known);
        const domainUrls = sourceUrlsOf(firstValue(d, ["sourceUrls", "sourceUrl", "sources", "references", "urls"], allUrls));
        const urls = sourceUrlsOf(firstValue(it, ["sourceUrls", "sourceUrl", "sources", "references", "urls"], domainUrls.length ? domainUrls : allUrls));
        const itemChecked = isoDateValue(firstValue(it, ["checkedDate", "checkedAt", "verifiedAt", "lastChecked"], checked)) || checked;
        const key = id + "/" + (itemId || "?");
        if (!itemId || !title) { dropped.push({ key, label: name + " / " + (title || supplied || "項目"), reason: "項目名と ID のどちらも読み取れません" }); continue; }
        if (seen.has(key)) { dropped.push({ key, label: name + " / " + title, reason: "同じ ID の項目が重複しています" }); continue; }
        const conf = it.confirmation && typeof it.confirmation === "object" ? it.confirmation : {};
        seen.add(key); items.push({ id: itemId.slice(0, 80), title: title.slice(0, 300), kind, desc: desc.slice(0, 3000), prompts: prompts.map((x) => x.slice(0, 20000)),
          products: productsOf(firstValue(it, ["products", "availableProducts", "callerProducts", "surfaces", "hosts", "product"], null), id, firstValue(d, ["products", "availableProducts", "callerProducts", "surfaces", "hosts", "product"], null)),
          sourceUrls: urls.slice(0, 12), checkedDate: itemChecked,
          operationClass: String(it.operationClass || (kind === "read" ? "read" : "write")),
          automation: { allowOnce: kind === "read" && it.automation && it.automation.allowOnce === true, scope: String(it.automation && it.automation.scope || "manual-only") },
          recommendedAction: String(it.recommendedAction || "manual-confirm"),
          confirmation: { toolAliases: asArray(conf.toolAliases).map(String).slice(0, 20), operationAliases: asArray(conf.operationAliases).map(String).slice(0, 30), targetRequired: conf.targetRequired !== false },
          ...(!strict && it.deleted ? { deleted: true } : {}) });
      }
      if (items.length) domains.push({ id: id.slice(0, 80), name: name.slice(0, 300), basis: String(firstValue(d, ["basis", "description", "desc", "summary"], "")).slice(0, 3000), items });
      else dropped.push({ key: "domain-empty:" + id, label: name, reason: "取り込める項目が1件もありません" });
    }
    if (!domains.length) return null;
    return { catalog: { schemaVersion: 4, catalogVersion: String(firstValue(raw, ["catalogVersion", "version"], raw.updatedAt || "imported")).slice(0, 80), updatedAt: isoDateValue(raw.updatedAt) || checked, retrieved: checked,
      confirmationPolicy: raw.confirmationPolicy || { schemaVersion: 1, defaultForMissing: "manual" },
      notes: asArray(firstValue(raw, ["notes", "warnings"], [])).filter((x) => typeof x === "string").slice(0, 30), sources, domains }, dropped };
  }
  const itemSignature = (d, it) => JSON.stringify([d.name, d.basis, it.title, it.kind, it.desc, it.prompts, it.products, it.sourceUrls, it.checkedDate]);
  function catalogEntries(C, activeOnly = false) {
    const m = new Map(); for (const d of asArray(C && C.domains)) for (const it of asArray(d.items)) if (!activeOnly || !it.deleted) m.set(d.id + "/" + it.id, { key: d.id + "/" + it.id, label: d.name + " / " + it.title + " (" + d.id + "/" + it.id + ")", sig: itemSignature(d, it), deleted: !!it.deleted }); return m;
  }
  function catalogDiff(a, b) {
    const A = catalogEntries(a), activeA = catalogEntries(a, true), B = catalogEntries(b), add = [], change = [], missing = [];
    B.forEach((v, k) => { if (!A.has(k)) add.push(v); else if (A.get(k).sig !== v.sig) change.push(v); }); activeA.forEach((v, k) => { if (!B.has(k)) missing.push(v); });
    return { add, change, missing };
  }
  function mergeCatalogs(base, incoming, deleteKeys = new Set(), includeAddKeys = null) {
    const A = catalogForExport(base), B = catalogForExport(incoming), out = structuredClone(A), dm = new Map(out.domains.map((d) => [d.id, d]));
    for (const nd of B.domains) {
      let d = dm.get(nd.id); if (!d) { d = { ...nd, items: [] }; out.domains.push(d); dm.set(d.id, d); }
      else { d.name = nd.name; d.basis = nd.basis; }
      const im = new Map(d.items.map((it, i) => [it.id, i]));
      for (const ni of nd.items) { const pos = im.get(ni.id), key = nd.id + "/" + ni.id; if (pos == null) { if (includeAddKeys && !includeAddKeys.has(key)) continue; d.items.push({ ...ni }); im.set(ni.id, d.items.length - 1); } else { const wasDeleted = !!d.items[pos].deleted; d.items[pos] = { ...ni, ...(wasDeleted ? { deleted: true } : {}) }; } }
    }
    out.domains = out.domains.filter((d) => d.items.length);
    for (const d of out.domains) for (const it of d.items) if (deleteKeys.has(d.id + "/" + it.id)) it.deleted = true;
    const sourceMap = new Map([...A.sources, ...B.sources].map((s) => [s.url, s]));
    return { ...out, schemaVersion: 4, catalogVersion: B.catalogVersion, updatedAt: B.updatedAt, retrieved: B.retrieved, notes: B.notes.length ? B.notes : A.notes, sources: [...sourceMap.values()] };
  }
  function restoreCatalogKeys(C, keys) { const out = structuredClone(catalogForExport(C)); for (const d of out.domains) for (const it of d.items) if (keys.has(d.id + "/" + it.id)) delete it.deleted; return out; }
  const hiddenCatalogEntries = (C) => [...catalogEntries(C).values()].filter((x) => x.deleted);
  function catalogIdTable() {
    const C = catalogForExport(currentToolCatalog()); return C.domains.map((d) => `- domain: ${d.id} = ${d.name}\n${d.items.map((it) => `  - item: ${d.id}/${it.id} = ${it.title}${it.deleted ? "（現在は非表示）" : ""}`).join("\n")}`).join("\n");
  }
  async function exportToolCatalog() {
    const C = currentToolCatalog(); if (!C) return false;
    const data = catalogForExport(C); return saveTextFile("copilot-tool-catalog-" + data.updatedAt, "json", JSON.stringify(data, null, 2), "application/json");
  }
  function latestCatalogPrompt() {
    return `Microsoft の公式情報だけを調べ、Microsoft 365 Copilot から呼び出せるアプリ・ツールの最新一覧を作成してください。推測は入れず、公式ページで確認できた項目だけを収録してください。

調査範囲は、次の3系統です。各起点ページから関連する公式ページもたどって確認してください。
1. Agent 365 の MCP サーバーと Work IQ MCP のツール
   - https://learn.microsoft.com/en-us/microsoft-agent-365/tooling-servers-overview
   - https://learn.microsoft.com/en-us/microsoft-365/copilot/extensibility/work-iq/mcp/tool-reference
2. Copilot Cowork
   - https://learn.microsoft.com/en-us/copilot/cowork/
3. Word、Excel、PowerPoint、Outlook、Teams、SharePoint、OneDrive、Planner など、各アプリ内の Copilot
   - https://learn.microsoft.com/en-us/copilot/plan/copilot-overview

次の対応表は、この拡張機能が現在のカタログから自動生成したものです。利用者に現行カタログの書き出しや添付を求めないでください。既存項目に対応するものは、domain と item の id を必ずこの表と同じ値にしてください。新規項目だけ、意味が分かる小文字の英数字 id を付けてください。

${catalogIdTable()}

出力要件:
- schemaVersion は 4。
- domains[].items[] の各項目に、公式根拠の sourceUrls（https URL の配列、1件以上）と checkedDate（YYYY-MM-DD）を付ける。
- domains[].items[] の各項目に、その機能を呼び出せる製品を products の配列で付ける。値は chat、excel、word、powerpoint、onenote、sharepoint、onedrive、lists から選ぶ。複数可。
- prompts は、利用者が実行時に値を入力できる再利用可能な日本語テンプレートにする。人物名、日時・期間、サイト名、リスト名、列名、ファイル名、フォルダー名、チャンネル名、プロジェクト名、検索語、条件、内容など、利用者ごと・実行ごとに変わる箇所を必ず {{名前}}、{{日時}}、{{サイト名}} のような二重波括弧のプレースホルダーにする。
- 「田中さん」「営業サイト」「案件管理リスト」「共有フォルダー」「予算.xlsx」のような架空・実在を問わない固定の固有名詞を prompts に保存しない。公式ページに具体例しかない場合も、意味を保ったまま安全なプレースホルダーへ抽象化する。
- 「このファイル」「このリスト」のような実行時コンテキスト依存の対象も、可能な限り {{ファイル名}}、{{リスト名}} のように明示する。既存項目のプレースホルダーは維持する。
- sourceUrls は文字列ではなく配列にする。
- 各項目に operationClass、automation.allowOnce、automation.scope、recommendedAction、confirmation.toolAliases、confirmation.operationAliases、confirmation.targetRequired を付ける。allowOnce=true は参照操作だけにし、送信・更新・削除・共有・権限変更・作成では必ず false にする。
- 確認できなかった既存項目を、削除するよう指示しない。新しいファイルにない項目は、拡張機能側が差分として扱う。
- 結果は、UTF-8 の JSON ファイル「copilot-tool-catalog-YYYY-MM-DD.json」として作成して渡す。JSON 全文をチャット本文へ貼り付けない。チャット本文は、ファイルを作成したことの短い案内だけにする。

JSON の形（この見本も有効な JSON です）:
{
  "schemaVersion": 4,
  "catalogVersion": "YYYY.MM.DD",
  "updatedAt": "YYYY-MM-DD",
  "retrieved": "YYYY-MM-DD",
  "notes": ["注意点"],
  "sources": [
    {"title": "公式ページ名", "url": "https://learn.microsoft.com/...", "checkedDate": "YYYY-MM-DD"}
  ],
  "domains": [
    {
      "id": "mail",
      "name": "メール(Outlook)",
      "basis": "公式情報の要約",
      "items": [
        {
          "id": "search",
          "title": "できること",
          "kind": "read",
          "desc": "説明",
          "prompts": ["{{相手}} に関する {{期間}} のメールを探して、要点をまとめて"],
          "products": ["chat", "sharepoint"],
          "sourceUrls": ["https://learn.microsoft.com/..."],
          "checkedDate": "YYYY-MM-DD"
          ,"operationClass": "read",
          "automation": {"allowOnce": true, "scope": "matched-card-only"},
          "recommendedAction": "catalog-once",
          "confirmation": {"toolAliases": ["Outlook", "メール"], "operationAliases": ["検索", "参照"], "targetRequired": true}
        }
      ]
    }
  ]
}`;
  }
  function showCatalogImportPreview(parsed) {
    document.getElementById("cpw-catalog-import")?.remove();
    const before = catalogForExport(currentToolCatalog()), d = catalogDiff(before, parsed.catalog), selected = new Set(), selectedAdd = new Set(d.add.map((x) => x.key)), th = (() => { const c = findComposer(); return c ? theme(composerFrame(c).el || c) : { color: "#222", bg: "#fff" }; })();
    const dlg = h("div", { id: "cpw-catalog-import", role: "dialog", "aria-modal": "true", "aria-label": "M365呼び出し一覧の取り込み確認", style: `position:fixed;z-index:2147483040;left:50%;top:50%;transform:translate(-50%,-50%);width:min(760px,94vw);max-height:82vh;overflow:auto;padding:14px 16px;border:1px solid rgba(127,127,127,.5);border-radius:10px;box-shadow:0 12px 36px rgba(0,0,0,.35);color:${th.color};background:${th.bg};font:13px/1.5 'Segoe UI','Yu Gothic UI',sans-serif` });
    const list = (title, xs) => h("details", { open: xs.length > 0 }, h("summary", { text: title + " " + xs.length + "件" }), h("div", { style: "white-space:pre-wrap;max-height:130px;overflow:auto", text: xs.length ? xs.map((x) => "・" + (x.label || x)).join("\n") : "なし" }));
    const missing = h("details", { open: d.missing.length > 0 }, h("summary", { text: "新しいファイルにない既存項目 " + d.missing.length + "件" }), h("div", { class: "note", text: "自動では消しません。今回、一覧から隠したい項目だけを選んでください。あとから戻せます。" }));
    const additions = h("details", { open: d.add.length > 0 }, h("summary", { text: "追加候補 " + d.add.length + "件" }), h("div", { class: "note", text: "新しい domain の項目も候補です。取り込みたい項目だけチェックしてください。" }));
    for (const x of d.add) { const cb = h("input", { type: "checkbox" }); cb.checked = true; cb.onchange = () => { if (cb.checked) selectedAdd.add(x.key); else selectedAdd.delete(x.key); updateImportText(); }; additions.append(h("label", { style: "display:block;margin:4px 0" }, cb, " " + x.label)); }
    if (!d.add.length) additions.append(h("div", { text: "なし" }));
    const importBtn = h("button", { class: "cpw-b pri", type: "button", text: "取り込む" });
    const updateImportText = () => { importBtn.textContent = `取り込む（追加 ${selectedAdd.size} 件${selected.size ? `・非表示 ${selected.size} 件` : ""}）`; };
    if (d.missing.length) for (const x of d.missing) { const cb = h("input", { type: "checkbox" }); cb.onchange = () => { if (cb.checked) selected.add(x.key); else selected.delete(x.key); updateImportText(); }; missing.append(h("label", { style: "display:block;margin:4px 0" }, cb, " " + x.label)); }
    else missing.append(h("div", { text: "なし" }));
    const close = () => { dlg.remove(); if (chEl) focusPanel(chEl); };
    importBtn.onclick = async () => { const merged = mergeCatalogs(before, parsed.catalog, selected, selectedAdd); toolCatalogOverride = merged; await qSet({ cpwToolCatalogOverride: merged }); close(); resetTools(); renderChains(); };
    dlg.append(h("h3", { style: "margin:0 0 8px", text: "M365呼び出し一覧 — 取り込み前の比較" }),
      h("div", { text: "名前の違い・新しい domain・不足している任意項目は読み替えます。壊れていて項目名を特定できないものだけを除外します。" }), additions, list("変わる項目", d.change), missing,
      list("壊れているため除外", (parsed.dropped || []).map((x) => typeof x === "string" ? x : `${x.label || x.key} — ${x.reason}`)),
      h("div", { style: "display:flex;justify-content:flex-end;gap:8px;margin-top:12px" }, h("button", { class: "cpw-b", type: "button", text: "キャンセル", onclick: close }), importBtn));
    updateImportText();
    document.body.appendChild(dlg);
  }
  function showCatalogRestoreDialog() {
    document.getElementById("cpw-catalog-restore")?.remove(); const C = currentToolCatalog(), hidden = hiddenCatalogEntries(C), selected = new Set();
    if (!hidden.length) { zipToast("非表示の項目はありません。", "", 5000); return; }
    const th = (() => { const c = findComposer(); return c ? theme(composerFrame(c).el || c) : { color: "#222", bg: "#fff" }; })();
    const dlg = h("div", { id: "cpw-catalog-restore", role: "dialog", "aria-modal": "true", "aria-label": "非表示項目を戻す", style: `position:fixed;z-index:2147483040;left:50%;top:50%;transform:translate(-50%,-50%);width:min(700px,94vw);max-height:82vh;overflow:auto;padding:14px 16px;border:1px solid rgba(127,127,127,.5);border-radius:10px;box-shadow:0 12px 36px rgba(0,0,0,.35);color:${th.color};background:${th.bg};font:13px/1.5 'Segoe UI','Yu Gothic UI',sans-serif` });
    const restore = h("button", { class: "cpw-b pri", type: "button", text: "選んだ項目を戻す", disabled: true });
    for (const x of hidden) { const cb = h("input", { type: "checkbox" }); cb.onchange = () => { if (cb.checked) selected.add(x.key); else selected.delete(x.key); restore.disabled = !selected.size; }; dlg.append(h("label", { style: "display:block;margin:4px 0" }, cb, " " + x.label)); }
    const close = () => { dlg.remove(); if (chEl) focusPanel(chEl); }; restore.onclick = async () => { const out = restoreCatalogKeys(C, selected); toolCatalogOverride = out; await qSet({ cpwToolCatalogOverride: out }); close(); resetTools(); renderChains(); };
    dlg.prepend(h("h3", { style: "margin:0 0 8px", text: "非表示にした項目を戻す" }), h("div", { text: "一覧へ戻したい項目を選んでください。" }));
    dlg.append(h("div", { style: "display:flex;justify-content:flex-end;gap:8px;margin-top:12px" }, h("button", { class: "cpw-b", type: "button", text: "キャンセル", onclick: close }), restore)); document.body.appendChild(dlg);
  }
  // 確認カードの自動承認（共通設定）。表示領域を取らないよう、初期表示では折りたたみ、
  // 見出しの行に現在の設定だけを出す。開くと3つの選択肢と注意書きが見える。
  // 開閉の状態は、一覧の描き直しで閉じないよう、ページを開いている間だけ覚える。
  let autoApprovalOpen = false;
  function globalAutoApprovalSettings() {
    const root = h("details", { class: "cpw-autoappr", style: "margin:7px 0 10px;padding:6px 10px;border:1px solid rgba(127,127,127,.35);border-radius:8px" });
    root.open = autoApprovalOpen;
    root.addEventListener("toggle", () => { autoApprovalOpen = root.open; });
    const current = h("span", { style: "font-weight:400;margin-left:6px" });
    const paint = (v) => {
      current.textContent = "現在：" + confirmationModeLabel(v);
      current.style.color = v === "off" ? "" : "#c50f1f";
    };
    paint(confirmationAutoApproveMode);
    root.append(h("summary", { style: "cursor:pointer;font-weight:700;list-style-position:inside" }, "確認カードの自動承認（共通設定）【実験的機能】", current));
    root.append(h("div", { class: "note", style: "margin:6px 0;color:#c50f1f", text: "実験的機能です。Copilot の画面の変化で、押すべきでないカードを押したり、押すべきカードを押さなかったりするおそれがあります。削除・上書き・送信などを頼むときは［オフ］にしてください。" }));
    const rows = [
      ["off", "オフ", "確認カードを自動で押しません。"],
      ["body-match", "本文一致のときだけ", "カード本文が正規化後の直前のプロンプトに含まれるときだけ押します。正規化後3文字未満の本文は押しません。"],
      ["own-request", "自分の依頼で出たカードはすべて", "同じタブ・同じ会話で、直前のプロンプト送信後に出たカードを押します。Copilot が作った内容もそのまま送信されます。"]
    ];
    const status = h("div", { class: "note", style: "margin-top:5px", text: "" });
    for (const [value, title, desc] of rows) {
      const radio = h("input", { type: "radio", name: "cpw-confirmation-auto-mode", value }); radio.checked = confirmationAutoApproveMode === value;
      radio.onchange = async () => { if (!radio.checked) return; confirmationAutoApproveMode = value; await qSet({ cpwConfirmationAutoApproveMode: value }); paint(value); status.textContent = "保存しました: " + confirmationModeLabel(value); };
      root.append(h("label", { style: "display:block;margin:5px 0;cursor:pointer" }, radio, " ", h("b", { text: title }), h("span", { style: value === "own-request" ? "display:block;margin-left:22px;color:#c50f1f" : "display:block;margin-left:22px;opacity:.82", text: desc })));
    }
    root.append(status, h("div", { class: "note", text: "各項目の［未確認］メモは試した結果の記録だけで、自動承認の判定には使いません。既定は［オフ］です。" }));
    return root;
  }
  // パネルを開くたびに、検索・絞り込み・開いた見出し・入力した内容をすべて初期状態に戻す(「使えた／使えなかった」のメモは残す)
  function resetTools() { Object.assign(tools, { q: "", dom: "", kind: "", product: curToolProduct() || "", open: null, vals: {}, openDom: new Set(), openItem: new Set() }); }
  const DOM_ICON = { mail: "📧", calendar: "📅", teams: "💬", sharepoint: "🗂", onedrive: "☁", word: "📝", people: "👥", planner: "✅", search: "🔍", cowork: "🤝" };
  function renderTools(head, body, foot) {
    const C = catalogForExport(currentToolCatalog());
    chEl.append(head("M365呼び出し(Copilot でできること)"));
    if (!C) { body.append(h("div", { class: "empty", text: "一覧を読み込めませんでした。" })); return; }
    const pick = chView.pick || null; // チェーンの編集画面から開いたときは、その編集中の内容
    if (pick) {
      body.append(h("div", { style: "display:flex;gap:8px;align-items:center;margin:2px 0 6px" },
        h("button", { class: "cpw-b", type: "button", text: "← チェーンの編集に戻る", onclick: () => { chView = pick; renderChains(); } }),
        h("span", { class: "note", style: "margin:0", text: "「手順に追加」を押すと、その文例が手順に入ります。" })));
    }
    body.append(h("div", { style: "font-size:13px;margin:2px 0 4px", text: "項目を開き、文例の {{ }} を書き換えて使います。詳しい使い方は README を確認してください。" }), globalAutoApprovalSettings());
    const importFile = h("input", { type: "file", accept: "application/json,.json", style: "display:none" });
    importFile.onchange = async () => { const f = importFile.files && importFile.files[0]; importFile.value = ""; if (!f) return; try { const parsed = normalizeImportedCatalog(JSON.parse(await f.text()), true); if (!parsed) { zipToast("M365呼び出し一覧として読み取れる項目がありません。JSON の内容を確認してください。", "error", 9000); return; } showCatalogImportPreview(parsed); } catch (_) { zipToast("JSON を読み込めませんでした。", "error", 8000); } };
    body.append(h("div", { style: "display:flex;gap:6px;flex-wrap:wrap;margin:6px 0 8px" },
      h("button", { class: "cpw-b", type: "button", text: "一覧を書き出し", title: "現在の一覧を、形の版番号と項目ごとの出典・確認日つき JSON にします", onclick: async () => { zipToast((await exportToolCatalog()) ? "M365呼び出し一覧を書き出しました。" : "書き出せませんでした。", "", 6000); } }),
      h("button", { class: "cpw-b", type: "button", text: "一覧を取り込み", title: "増える・変わる・消える項目を確認してから取り込みます", onclick: () => importFile.click() }),
      h("button", { class: "cpw-b pri", type: "button", text: "最新一覧を作るプロンプト", title: "現在の id 対応表を自動で含めた、公式情報調査用の文を入力欄に入れます。自動送信しません。", onclick: async () => { const ok = await placeInComposer(latestCatalogPrompt()); if (ok) { closeChains(false); const c = findComposer(); if (c) caretToEnd(c); } } }),
      hiddenCatalogEntries(C).length ? h("button", { class: "cpw-b", type: "button", text: "非表示の項目を戻す (" + hiddenCatalogEntries(C).length + ")", onclick: showCatalogRestoreDialog }) : null, importFile));
    body.append(h("div", { class: "note", text: (C.notes && C.notes[0]) || "Microsoft の公式情報を基にした一覧です。" }));
    body.append(h("details", { style: "margin:4px 0 8px;font-size:12px" }, h("summary", { style: "cursor:pointer", text: "確認方法・注意と、出典" }),
      ...(C.notes || []).slice(1).map((n) => h("div", { style: "margin:4px 0;opacity:.85", text: "・" + n })),
      ...(C.sources || []).map((s) => h("div", { style: "margin:2px 0" }, h("a", { href: s.url, target: "_blank", rel: "noopener noreferrer", text: s.title })))));
    const q = h("input", { type: "text", placeholder: "検索(例: リスト、予定、Teams、削除)" }); q.value = tools.q;
    const product = h("select", { style: "flex:1;min-width:0" }); product.add(new Option("すべての呼び出し元", "")); TOOL_PRODUCTS.forEach((p) => product.add(new Option(TOOL_PRODUCT_LABEL[p], p))); product.value = TOOL_PRODUCTS.includes(tools.product) ? tools.product : ""; tools.product = product.value;
    const dom = h("select", { style: "flex:1;min-width:0" }); dom.add(new Option("すべての対象アプリ", "")); C.domains.filter((d) => d.items.some((it) => !it.deleted)).forEach((d) => dom.add(new Option(d.name, d.id))); dom.value = tools.dom;
    const kind = h("select", {}); [["", "参照も更新系も"], ["read", "参照のみ"], ["write", "更新系のみ"]].forEach(([v, t]) => kind.add(new Option(t, v))); kind.value = tools.kind;
    body.append(h("div", { style: "display:flex;gap:6px;margin:4px 0" }, product, dom, kind), q);
    const btn = (text, fn, pri) => h("button", { class: "cpw-b" + (pri ? " pri" : ""), type: "button", text, onclick: fn });
    const tools2 = h("div", { style: "display:flex;gap:6px;justify-content:flex-end;margin-top:6px" });
    body.append(tools2);
    const box = h("div", { style: "margin-top:4px" }); body.append(box);
    const badge = (write) => h("span", { style: `flex:none;font-size:11px;border-radius:8px;padding:0 6px;border:1px solid ${write ? "#c50f1f" : "rgba(127,127,127,.5)"};color:${write ? "#c50f1f" : "inherit"}`, text: write ? "更新系" : "参照" });
    const productBadges = (it) => h("span", { style: "display:inline-flex;gap:3px;flex-wrap:wrap;justify-content:flex-end" }, ...productsOf(it.products, "").map((p) => h("span", { style: chipStyle + ";margin:0;opacity:.8", text: TOOL_PRODUCT_LABEL[p] })));
    const fold = (open) => h("span", { style: "flex:none;display:inline-block;width:1em;opacity:.7", text: open ? "▼" : "▶" });
    // 3段目：やり方
    const howTo = (d, it, key) => {
      const mark = tools.marks[key] || "", write = it.kind === "write";
      const markBtn = h("button", { class: "cpw-b", type: "button", text: mark === "ok" ? "✓ 使えた" : mark === "ng" ? "✕ 使えなかった" : "未確認", title: "自分の環境で試した結果のメモ(この端末にだけ保存)", onclick: async () => {
        const nx = mark === "" ? "ok" : mark === "ok" ? "ng" : ""; if (nx) tools.marks[key] = nx; else delete tools.marks[key];
        await qSet({ cpwToolMarks: tools.marks }); paint(); } });
      const c = h("div", { style: "padding:4px 4px 6px 22px" },
        h("div", { style: "display:flex;gap:6px;align-items:flex-start" }, h("div", { style: "flex:1;font-size:12px;opacity:.85", text: it.desc }), markBtn));
      if (write && it.prompts.length) c.append(h("div", { style: "font-size:11px;color:#c50f1f;margin-top:2px", text: "更新系です。送る前に、対象と内容を確認してください。" }));
      it.prompts.forEach((t, pi) => {
        const pk = key + "#" + pi, vs = varsOf([t]);
        const act = (to) => { const vals = Object.fromEntries(Object.entries(tools.vals[pk] || {}).filter(([, v]) => v)); const text = fillVars(t, vals);
          if (pick) { // 編集中のチェーンの手順に入れて、編集画面に戻る。最後の手順が空ならそこに入れ、空でなければ手順を足す
            const last = pick.steps.length - 1;
            if (last >= 0 && !String(pick.steps[last]).trim()) pick.steps[last] = text; else { pick.steps.push(text); (pick.imgs = pick.imgs || []).push([]); }
            chView = pick; renderChains(); setTimeout(() => { const ts = chEl && chEl.querySelectorAll(".st textarea"); if (ts && ts.length) ts[ts.length - 1].scrollIntoView({ block: "nearest" }); }, 0); return;
          }
          closeChains(false); if (to === "queue") enqueue([text]); else void placeInComposer(text).then((ok) => { if (ok) rememberCatalogDraft(key, t, text); }); };
        const row = h("div", { style: "margin-top:6px;padding:6px;border-radius:6px;background:rgba(127,127,127,.12)" }, h("div", { style: "white-space:pre-wrap;font-size:12px", text: t }));
        if (tools.open === pk && vs.length) {
          vs.forEach((v) => { const inp = h("input", { type: "text", placeholder: v, style: "margin-top:4px" }); inp.value = (tools.vals[pk] || {})[v] || ""; inp.oninput = () => { (tools.vals[pk] = tools.vals[pk] || {})[v] = inp.value; }; row.append(inp); });
          row.append(h("div", { style: "margin-top:6px;display:flex;gap:6px;flex-wrap:wrap" }, btn(pick ? "手順に追加" : "入力欄へ入れる", () => act("composer"), true), pick || !feat("queue") ? null : btn("順番待ちへ登録", () => act("queue")), btn("閉じる", () => { tools.open = null; paint(); })),
            h("div", { class: "note", text: "空欄の {{ }} は、そのまま入ります。" + (pick ? "チェーンでは、使うときに入力欄が出ます。" : "入力欄で書き換えられます。") }));
        } else row.append(h("div", { style: "margin-top:4px;display:flex;gap:6px" }, btn(pick ? "手順に追加" : "入力欄へ", () => { if (vs.length) { tools.open = pk; paint(); } else act("composer"); }, true), pick ? null : btn("順番待ちへ登録", () => { if (vs.length) { tools.open = pk; paint(); } else act("queue"); })));
        c.append(row);
      });
      return c;
    };
    let visible = [];
    const paint = () => {
      box.textContent = ""; tools2.textContent = ""; visible = [];
      const nd = tools.q.trim().toLowerCase(), searching = !!nd;
      for (const d of C.domains) {
        if (tools.dom && d.id !== tools.dom) continue;
        const items = d.items.filter((it) => !it.deleted).filter((it) => (!tools.product || productsOf(it.products, d.id).includes(tools.product)) && (!tools.kind || it.kind === tools.kind) && (!nd || [d.name, it.title, it.desc, ...it.prompts, ...productsOf(it.products, d.id).map((p) => TOOL_PRODUCT_LABEL[p])].join(" ").toLowerCase().includes(nd)));
        if (!items.length) continue;
        visible.push({ d, items });
        // 検索中・アプリを1つに絞ったときは、アプリの段を開いて見せる
        const dOpen = searching || !!tools.dom || tools.openDom.has(d.id);
        const sec = h("div", { style: "border:1px solid rgba(127,127,127,.25);border-radius:8px;margin-bottom:6px;overflow:hidden" });
        const hdr = h("div", { role: "button", tabindex: "0", "aria-expanded": String(dOpen), style: "display:flex;gap:6px;align-items:center;padding:8px;cursor:pointer" + (dOpen ? ";background:rgba(127,127,127,.10)" : ""),
          onclick: () => { if (tools.openDom.has(d.id)) tools.openDom.delete(d.id); else tools.openDom.add(d.id); paint(); },
          onkeydown: (e) => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); e.currentTarget.click(); } } },
          fold(dOpen),
          h("div", { style: "flex:1;min-width:0" },
            h("div", { style: "font-weight:700;line-height:1.6", text: (DOM_ICON[d.id] ? DOM_ICON[d.id] + " " : "") + d.name + "  でできること" })),
          h("span", { style: "flex:none;font-size:11px;opacity:.65;white-space:nowrap", text: items.length + " 件" }));
        sec.append(hdr);
        if (dOpen) {
          const list = h("div", { style: "padding:0 8px 6px" });
          for (const it of items) {
            const key = d.id + "/" + it.id, iOpen = tools.openItem.has(key), mk = tools.marks[key];
            const ih = h("div", { role: "button", tabindex: "0", "aria-expanded": String(iOpen), title: iOpen ? "閉じる" : "やり方を見る",
              style: "display:flex;gap:6px;align-items:center;padding:6px 4px;border-top:1px solid rgba(127,127,127,.18);cursor:pointer",
              onclick: () => { if (tools.openItem.has(key)) tools.openItem.delete(key); else tools.openItem.add(key); paint(); },
              onkeydown: (e) => { if (e.key === "Enter" || e.key === " ") { e.preventDefault(); e.currentTarget.click(); } } },
              fold(iOpen), h("span", { style: "flex:1;min-width:0;font-weight:600", text: it.title }), productBadges(it),
              mk ? h("span", { style: "flex:none;font-size:11px;opacity:.75", text: mk === "ok" ? "✓" : "✕" }) : null,
              iOpen ? null : h("span", { style: "flex:none;font-size:11px;opacity:.6;white-space:nowrap", text: "どうやる？" }),
              badge(it.kind === "write"));
            list.append(ih);
            if (iOpen) list.append(howTo(d, it, key));
          }
          sec.append(list);
        }
        box.append(sec);
      }
      if (!visible.length) { box.append(h("div", { class: "empty", text: "該当する項目がありません。" })); return; }
      if (!searching && !tools.dom) {
        tools2.append(btn("アプリをすべて開く", () => { C.domains.forEach((d) => tools.openDom.add(d.id)); paint(); }),
          btn("すべて閉じる", () => { tools.openDom.clear(); tools.openItem.clear(); tools.open = null; paint(); }));
      } else tools2.append(btn("やり方をすべて閉じる", () => { tools.openItem.clear(); tools.open = null; paint(); }));
    };
    q.oninput = () => { tools.q = q.value; paint(); }; product.onchange = () => { tools.product = product.value; paint(); }; dom.onchange = () => { tools.dom = dom.value; paint(); }; kind.onchange = () => { tools.kind = kind.value; paint(); };
    paint();
    foot.append(h("span", { class: "note", style: "margin:0", text: "情報の確認日: " + C.retrieved + "。使えるかどうかは、テナントの設定によります。" }));
  }

  // ---- チェーンの「使う場所」・タグ・お気に入り ----
  // places: 製品の ID の配列。空(または未設定)は「全製品」。既存のチェーンは、そのまま全製品向けになる
  const chPlaces = (c) => (Array.isArray(c && c.places) ? c.places.filter((p) => CPW_PRODUCTS.includes(p)) : []);
  const parseTags = (t) => [...new Set(String(t || "").split(/[,、，\s]+/).map((x) => x.replace(/^[#＃]/, "").trim().slice(0, 20)).filter(Boolean))].slice(0, 10);
  function curProduct() {
    try {
      if (isChatPage()) return "chat";
      if (isSpoCopilotPane()) return "sharepoint";
      if (isOneNoteCopilotPane()) return "onenote";
      const ao = location.ancestorOrigins;
      if (ao) for (let i = 0; i < ao.length; i++) { const p = cpwProductFromHost(new URL(ao[i]).hostname); if (p) return p; }
      return cpwProductFromUrl(location.href) || null;
    } catch (_) { return null; }
  }
  // M365呼び出しの「呼び出し元」は、設定画面の製品区分より細かく SharePoint / OneDrive / Lists を分ける。
  function curToolProduct() {
    const p = curProduct();
    if (p !== "sharepoint") return TOOL_PRODUCTS.includes(p) ? p : null;
    try {
      const urls = [location.href];
      const ao = location.ancestorOrigins; if (ao) for (let i = 0; i < ao.length; i++) urls.push(ao[i]);
      for (const raw of urls) {
        const u = new URL(raw);
        if (/\/Lists(?:\/|$)/i.test(u.pathname) || /\/listedit\.aspx$/i.test(u.pathname)) return "lists";
        if (/-my\.sharepoint\.com$/i.test(u.hostname) || /\/(?:personal|_layouts\/15\/(?:onedrive|my))\b/i.test(u.pathname)) return "onedrive";
      }
    } catch (_) {}
    return "sharepoint";
  }
  const lv = { q: "", scope: "here", tag: "", fav: false, sort: "auto" };
  const forProduct = (c, p) => !p || chPlaces(c).length === 0 || chPlaces(c).includes(p);
  function sortChains(list, mode, prod) {
    const idx = new Map(chains.map((c, i) => [c, i]));
    const rank = (c) => (chPlaces(c).length && prod && chPlaces(c).includes(prod)) ? 0 : (chPlaces(c).length === 0 ? 1 : 2);
    const used = (c) => c.lastUsed || 0;
    return list.slice().sort((a, b) => {
      if (mode === "name") return String(a.name).localeCompare(String(b.name), "ja");
      if (mode === "recent") return used(b) - used(a) || idx.get(a) - idx.get(b);
      return (b.fav ? 1 : 0) - (a.fav ? 1 : 0) || rank(a) - rank(b) || used(b) - used(a) || idx.get(a) - idx.get(b);
    });
  }
  const touchChain = (ch) => { if (!ch) return; ch.lastUsed = Date.now(); saveChains(); };
  const placeLabel = (c) => chPlaces(c).length ? chPlaces(c).map((p) => CPW_LABEL[p]).join("・") : "全製品";
  const chipStyle = "display:inline-block;font-size:11px;border-radius:8px;padding:0 6px;margin:0 4px 2px 0;border:1px solid rgba(127,127,127,.5)";
  function editState(ch, extra) {
    const prod = curProduct();
    const d = ch ? { id: ch.id, name: ch.name, steps: ch.steps.slice(), imgs: ch.steps.map((_, i) => ((ch.images && ch.images[i]) || []).map((x) => ({ ...x }))),
        places: chPlaces(ch), tagsText: (ch.tags || []).join(", "), fav: !!ch.fav,
        confirmationPolicy: validPolicy(ch.confirmationPolicy), continueOnCancel: ch.continueOnCancel === true }
      : { id: null, name: "", steps: [""], imgs: [[]], places: prod ? [prod] : [], tagsText: "", fav: false, confirmationPolicy: "manual", continueOnCancel: false };
    return { mode: "edit", ...d, ...(extra || {}) };
  }
  function placesUi() {
    const wrap = h("div", {});
    const row = h("div", { style: "display:flex;flex-wrap:wrap;gap:4px 12px;font-size:12px" });
    for (const p of CPW_PRODUCTS) {
      const c = h("input", { type: "checkbox" }); c.checked = chView.places.includes(p);
      c.onchange = () => { chView.places = c.checked ? [...new Set([...chView.places, p])] : chView.places.filter((x) => x !== p); renderChains(); };
      row.append(h("label", {}, c, " " + CPW_LABEL[p]));
    }
    const tg = h("input", { type: "text", placeholder: "例: 議事録, 週次(カンマで区切る)" }); tg.value = chView.tagsText || ""; tg.oninput = () => { chView.tagsText = tg.value; };
    const fv = h("input", { type: "checkbox" }); fv.checked = !!chView.fav; fv.onchange = () => { chView.fav = fv.checked; };
    wrap.append(h("label", { class: "f", text: "使う場所(複数選べます)" }), row,
      h("div", { class: "note", text: chView.places.length ? "選んだ製品の一覧に出します(その製品では上のほうに出ます)。" : "何も選ばないと、どの製品の一覧にも出します(全製品)。" }),
      h("label", { class: "f", text: "タグ" }), tg,
      h("label", { style: "display:block;margin-top:6px;font-size:12px" }, fv, " ★ お気に入り(一覧の上に出す)"));
    return wrap;
  }
  function renderChainList(body) {
    const prod = curProduct();
    const q = h("input", { type: "text", placeholder: "名前・手順・タグで検索" }); q.value = lv.q;
    const scope = h("select", { style: "flex:1;min-width:0" });
    const opts = [...(prod ? [["here", CPW_LABEL[prod] + " で使えるチェーン"]] : []), ["all", "すべての製品のチェーン"]];
    opts.forEach(([v, t]) => scope.add(new Option(t, v)));
    if (!opts.some(([v]) => v === lv.scope)) lv.scope = prod ? "here" : "all";
    scope.value = lv.scope;
    const tagSel = h("select", {}); tagSel.add(new Option("タグ: すべて", ""));
    [...new Set(chains.flatMap((c) => c.tags || []))].sort((a, b) => a.localeCompare(b, "ja")).forEach((t) => tagSel.add(new Option("#" + t, t)));
    tagSel.value = [...tagSel.options].some((o) => o.value === lv.tag) ? lv.tag : ""; lv.tag = tagSel.value;
    const sortSel = h("select", {}); [["auto", "おすすめ順"], ["recent", "最近使った順"], ["name", "名前順"]].forEach(([v, t]) => sortSel.add(new Option(t, v))); sortSel.value = lv.sort;
    const fav = h("input", { type: "checkbox" }); fav.checked = lv.fav;
    body.append(h("div", { style: "display:flex;gap:6px;margin:4px 0" }, scope, tagSel), q,
      h("div", { style: "display:flex;gap:10px;align-items:center;margin:4px 0;font-size:12px" }, sortSel, h("label", {}, fav, " ★のみ")));
    const info = h("div", { class: "note", style: "margin:2px 0 6px" }), box = h("div", {}); body.append(info, box);
    const paint = () => {
      box.textContent = "";
      const nd = lv.q.trim().toLowerCase();
      let list = chains.filter((c) => {
        if (lv.scope === "here") { if (!forProduct(c, prod)) return false; }
        if (lv.tag && !(c.tags || []).includes(lv.tag)) return false;
        if (lv.fav && !c.fav) return false;
        return !nd || [c.name, ...(c.steps || []), ...(c.tags || [])].join("\n").toLowerCase().includes(nd);
      });
      list = sortChains(list, lv.sort, prod);
      info.textContent = chains.length ? "全 " + chains.length + " 件中 " + list.length + " 件を表示" + (lv.sort === "auto" ? "(★、この製品向け、どこでも使えるものの順)" : "") : "";
      if (!chains.length) { box.append(h("div", { class: "empty", text: "まだチェーンはありません。" })); return; }
      if (!list.length) { box.append(h("div", { class: "empty", text: "該当するチェーンがありません。絞り込みを変えてください。" })); return; }
      for (const ch of list) {
        const favBtn = h("button", { class: "cpw-i", type: "button", text: ch.fav ? "★" : "☆", title: "お気に入りを切り替える", style: ch.fav ? "color:#f2b400" : "", onclick: async () => { ch.fav = !ch.fav; await saveChains(); paint(); } });
        const badges = h("div", { style: "display:flex;flex-wrap:wrap;margin:1px 0 2px" },
          h("span", { style: chipStyle + (chPlaces(ch).length ? ";border-color:var(--cpw-accent,#0f6cbd);color:var(--cpw-accent,#0f6cbd)" : ""), text: placeLabel(ch) }),
          ...(ch.tags || []).map((t) => h("span", { style: chipStyle + ";opacity:.85", text: "#" + t })));

        box.append(h("div", { class: "ch" }, favBtn,
          h("div", { class: "nm" }, h("div", { text: ch.name || "名前のないチェーン" }), badges,
            h("div", { text: `${ch.steps.length} 手順${(ch.images || []).some((a) => a && a.length) ? "(画像あり)" : ""}${ch.lastUsed ? " ・ 前回 " + fmtAt(ch.lastUsed) : ""} ・ ${ch.steps[0] ? ch.steps[0].replace(/\s+/g, " ").slice(0, 50) : ""}` })),
          // 並び順：いちばん右に、着色した主ボタン「実行」を置く
          h("button", { class: "cpw-i", type: "button", text: "🗑", title: "削除", onclick: (e) => {
            const b = e.currentTarget;
            if (b.dataset.armed) { chains = chains.filter((x) => x.id !== ch.id); saveChains(); renderChains(); }
            else { b.dataset.armed = "1"; b.textContent = "削除する"; b.style.color = "#c50f1f"; setTimeout(() => { if (b.isConnected) { delete b.dataset.armed; b.textContent = "🗑"; b.style.color = ""; } }, 3000); }
          } }),
          h("button", { class: "cpw-b", type: "button", text: "編集", onclick: () => { chView = editState(ch, {}); renderChains(); } }),
          h("button", { class: "cpw-b", type: "button", text: "入力欄へ", title: "送らずに入力欄に入れます（2つ目からは、1つ目を送ったあとに順に送ります）", onclick: () => startChain(ch, "insert") }),
          h("button", { class: "cpw-b pri", type: "button", text: "実行", title: "すべての手順を順番待ちに入れて、自動で送ります", onclick: () => startChain(ch, "run") })));
      }
    };
    q.oninput = () => { lv.q = q.value; paint(); };
    scope.onchange = () => { lv.scope = scope.value; paint(); }; tagSel.onchange = () => { lv.tag = tagSel.value; paint(); };
    sortSel.onchange = () => { lv.sort = sortSel.value; paint(); }; fav.onchange = () => { lv.fav = fav.checked; paint(); };
    paint();
  }

  function renderChainsInner() {
    css();
    if (chEl) chEl.remove();
    chEl = h("div", { id: "cpw-chains", role: "dialog", "aria-label": "チェーン" });
    const vw = document.documentElement.clientWidth, vh = window.innerHeight;
    const w = Math.min(chView.mode === "batch" ? 760 : 600, vw - 24);
    const top = chView.mode === "batch" ? 24 : 40;
    Object.assign(chEl.style, { width: w + "px", left: Math.round((vw - w) / 2) + "px", top: top + "px", maxHeight: (vh - top * 2) + "px" });
    const c = findComposer();
    const th = theme(c ? composerFrame(c).el : document.body);
    chEl.style.color = th.color; chEl.style.background = th.bg;
    const head = (title) => h("div", { class: "hd" }, h("b", { text: title }), h("button", { class: "cpw-i cpw-close", type: "button", text: "×", title: "閉じる", "aria-label": "閉じる", onclick: closeChains }));
    const body = h("div", { class: "bd" }), foot = h("div", { class: "ft" });
    if (chView.mode === "batch") { renderBatch(head, body, foot); chEl.append(body, foot); document.body.appendChild(chEl); return; }
    if (chView.mode === "tools") { renderTools(head, body, foot); chEl.append(body, foot); document.body.appendChild(chEl); return; }

    if (chView.mode === "list") {
      chEl.append(head("チェーン（保存した手順）"));
      body.append(h("div", { class: "note", text: "複数の手順を保存して実行します。{{名前}} は実行時に入力できます。詳細は README を確認してください。" }));
      if (chView.msg) body.append(h("div", { class: "note", style: "color:#f2b400", text: chView.msg }));
      renderChainList(body);
      foot.append(shareButtons((m) => { chView.msg = m; renderChains(); }),
        h("button", { class: "cpw-b", type: "button", text: "会話から候補", onclick: () => window.dispatchEvent(new CustomEvent("cpw-open-workflows", { detail: { view: "chain" } })) }),
        h("button", { class: "cpw-b pri", type: "button", text: "＋ 新しいチェーン", onclick: () => { chView = editState(null, {}); renderChains(); } }));
    }

    if (chView.mode === "edit") {
      chEl.append(head(chView.id ? "チェーンを編集" : "新しいチェーン"));
      const name = h("input", { type: "text", placeholder: "例：議事録から次の行動を作る" });
      name.value = chView.name || "";
      name.addEventListener("input", () => { chView.name = name.value; });
      body.append(h("label", { class: "f", text: "名前" }), name);
      body.append(placesUi());
      const coc = h("input", { type: "checkbox" }); coc.checked = chView.continueOnCancel === true; coc.onchange = () => { chView.continueOnCancel = coc.checked; };
      body.append(h("label", { class: "f", text: "確認カード" }),
        h("div", { class: "note", text: "共通の自動承認設定（現在: " + confirmationModeLabel(confirmationAutoApproveMode) + "）に従います。チェーンごとの上書きはありません。" }),
        h("label", { style: "display:block;font-size:12px" }, coc, " キャンセル後も後続手順へ進む（既定は停止）"));
      body.append(h("label", { class: "f", text: "手順（上から順に送ります）" }),
        h("div", { class: "note", text: "変数は {{名前}} の形式で書きます。例：{{資料名}} の要点を3つにまとめて" }));
      if (!chView.imgs) chView.imgs = chView.steps.map(() => []);
      chView.steps.forEach((s, i) => {
        const ta = h("textarea", { rows: 2, placeholder: `手順 ${i + 1}(画像は Ctrl+V で貼り付け)` });
        ta.value = s;
        if (!chView.imgs[i]) chView.imgs[i] = [];
        pasteInto(ta, chView.imgs[i], () => renderChains());
        ta.addEventListener("input", () => { chView.steps[i] = ta.value; });
        const move = (d) => { const j = i + d; if (j < 0 || j >= chView.steps.length) return; [chView.steps[i], chView.steps[j]] = [chView.steps[j], chView.steps[i]]; [chView.imgs[i], chView.imgs[j]] = [chView.imgs[j], chView.imgs[i]]; renderChains(); };
        body.append(h("div", { class: "st" }, h("span", { class: "n", text: String(i + 1) }), h("div", { style: "flex:1;min-width:0" }, ta, chView.imgs[i].length ? imgChips(chView.imgs[i], renderChains) : null, pickImages(chView.imgs[i], renderChains)),
          h("div", { class: "ops" },
            h("button", { class: "cpw-i", type: "button", text: "↑", title: "上へ", onclick: () => move(-1) }),
            h("button", { class: "cpw-i", type: "button", text: "↓", title: "下へ", onclick: () => move(1) }),
            h("button", { class: "cpw-i", type: "button", text: "✕", title: "削除", onclick: () => { chView.steps.splice(i, 1); chView.imgs.splice(i, 1); if (!chView.steps.length) { chView.steps.push(""); chView.imgs.push([]); } renderChains(); } }))));
      });
      body.append(h("button", { class: "cpw-b", type: "button", text: "＋ 手順を追加", onclick: () => { chView.steps.push(""); chView.imgs.push([]); renderChains(); setTimeout(() => { const t = chEl && chEl.querySelectorAll(".st textarea"); if (t && t.length) t[t.length - 1].focus(); }, 0); } }),
        " ", !feat("tool") ? null : h("button", { class: "cpw-b", type: "button", text: "🔎 M365呼び出しから追加", title: "Copilot でできることの文例を、手順に入れる", onclick: () => { resetTools(); chView = { mode: "tools", pick: chView }; renderChains(); } }));
      const save = async (how) => {
        const keep = chView.steps.map((s, i) => ({ s: s.trim(), im: chView.imgs[i] || [] })).filter((x) => x.s);
        const steps = keep.map((x) => x.s), images = keep.map((x) => x.im);
        if (!steps.length) return;
        const nm = (chView.name || "").trim() || steps[0].replace(/\s+/g, " ").slice(0, 30);
        let ch = chains.find((x) => x.id === chView.id);
        const meta = { places: CPW_PRODUCTS.filter((p) => chView.places.includes(p)), tags: parseTags(chView.tagsText), fav: !!chView.fav,
          confirmationPolicy: validPolicy(chView.confirmationPolicy), continueOnCancel: chView.continueOnCancel === true };
        if (ch) Object.assign(ch, { name: nm, steps, images, ...meta }); else { ch = { id: newId(), name: nm, steps, images, ...meta }; chains.push(ch); }
        const backToBatch = chView.returnTo === "batch";
        await saveChains();
        if (how) startChain(ch, how);
        else { if (backToBatch) { bs.chainId = ch.id; bs.status = "チェーンを保存しました。次回の一括実行に反映されます。"; }
          chView = { mode: backToBatch ? "batch" : "list" }; renderChains(); }
      };
      const fromBatch = chView.returnTo === "batch";
      if (fromBatch) {
        // 一括実行から来たときは、戻る導線の2つだけ(「入力欄へ」「実行」は、いまのブックだけで動くため出さない)
        foot.append(h("button", { class: "cpw-b", type: "button", text: "保存せず一括実行に戻る", onclick: () => { chView = { mode: "batch" }; renderChains(); } }),
          h("button", { class: "cpw-b pri", type: "button", text: "保存して一括実行に戻る", onclick: () => save(null) }));
      } else {
        foot.append(h("button", { class: "cpw-b", type: "button", text: "戻る", onclick: () => { chView = { mode: "list" }; renderChains(); } }),
          h("button", { class: "cpw-b", type: "button", text: "保存", onclick: () => save(null) }),
          h("button", { class: "cpw-b", type: "button", text: "保存して入力欄へ", onclick: () => save("insert") }),
          h("button", { class: "cpw-b pri", type: "button", text: "保存して実行", onclick: () => save("run") }));
      }
    }

    if (chView.mode === "vars") {
      const ch = chains.find((x) => x.id === chView.id);
      if (!ch) { chView = { mode: "list" }; return renderChains(); }
      chEl.append(head(`「${ch.name}」を使う`));
      body.append(h("div", { class: "note", text: "{{ }} に入れる内容を確認してください。前回値を初期表示しています。" }));
      const prev = lastVars[ch.id] || {};
      const inputs = {};
      const preview = h("div", { class: "prev" });
      const vals = () => { const v = {}; for (const [k, ta] of Object.entries(inputs)) v[k] = ta.value; return v; };
      // できあがりの中で、差し込む場所を色付きで示す。まだ空のところは {{名前}} のまま出す
      const updatePreview = () => {
        const v = vals();
        preview.textContent = "";
        ch.steps.forEach((s, i) => {
          if (i) preview.append("\n\n");
          if (ch.steps.length > 1) preview.append(`${i + 1}. `);
          let last = 0;
          s.replace(/\{\{\s*([^{}]+?)\s*\}\}/g, (m, k, at) => {
            preview.append(s.slice(last, at));
            const filled = (v[k] || "") !== "";
            const span = document.createElement("span");
            span.className = "var" + (filled ? "" : " empty");
            span.textContent = filled ? v[k] : `{{${k}}}`;
            span.title = filled ? `{{${k}}} に入る内容` : `{{${k}}} はまだ空です`;
            preview.append(span);
            last = at + m.length;
            return m;
          });
          preview.append(s.slice(last));
        });
      };
      chView.vars.forEach((v, i) => {
        const ta = h("textarea", { rows: 2 });
        ta.value = prev[v] != null ? prev[v] : "";
        ta.addEventListener("input", updatePreview);
        inputs[v] = ta;
        body.append(h("label", { class: "f", text: `{{${v}}}` }), ta);
        if (i === 0) setTimeout(() => { ta.focus(); ta.select(); }, 0);
      });
      body.append(h("label", { class: "f", text: "できあがり" }), preview);
      updatePreview();
      // 空の欄があるときは、1回目は知らせるだけにして、もう一度押したら進める
      const warn = h("span", { class: "warn" });
      let warned = false;
      const guard = (fn) => () => {
        const empty = Object.entries(vals()).filter(([, x]) => !x.trim()).map(([k]) => k);
        if (empty.length && !warned) { warned = true; warn.textContent = `「${empty.join("」「")}」が空です。このまま進めるなら、もう一度押してください。`; return; }
        fn(vals());
      };
      for (const ta of Object.values(inputs)) ta.addEventListener("input", () => { warned = false; warn.textContent = ""; });
      const insertBtn = h("button", { class: "cpw-b" + (chView.how === "insert" ? " pri" : ""), type: "button", text: "入力欄に入れる", onclick: guard((v) => insertChain(ch, v)) });
      const runBtn = h("button", { class: "cpw-b" + (chView.how === "insert" ? "" : " pri"), type: "button", text: "順番待ちに入れて実行", onclick: guard((v) => runChain(ch, v)) });
      foot.append(warn, h("button", { class: "cpw-b", type: "button", text: "戻る", onclick: () => { chView = { mode: "list" }; renderChains(); } }), insertBtn, runBtn);
      // Ctrl+Enter で、選んだほうの動き（入力欄へ／実行）をする
      for (const ta of Object.values(inputs)) ta.__cpwKey = (e) => {
        if (e.isComposing || e.keyCode === 229) return;
        if (e.key === "Enter" && (e.ctrlKey || e.metaKey)) { e.preventDefault(); (chView.how === "insert" ? insertBtn : runBtn).click(); }
      };
    }
    chEl.append(body, foot);
    document.body.appendChild(chEl);
  }

  // ---- ZIP解凍して添付／ZIP構造アップロード(解凍・復号の本体は zip-extract.js) ----
  // どちらも同じパスワード候補と入力ダイアログを使う。内部 id・保存の鍵は互換性のため変えない。
  // ZIP解凍して添付: ZIP を選ぶ → ブラウザーの中で解凍 → 中のファイルを入力欄に添付する。
  // フォルダーを含む ZIP は解凍しない。パスワード付きなら、設定メニューで登録した3パターン(yyyymmdd は今日の日付)を順に試す
  let zipBusy = false, zipBusyMode = "", zipToastTimer = 0, zipModeReturnFocus = null;
  function zipToast(text, kind, ms, actions) {
    clearTimeout(zipToastTimer);
    if (!text) { if (zipToastEl) { zipToastEl.remove(); zipToastEl = null; } return; }
    if (!zipToastEl || !zipToastEl.isConnected) {
      zipToastEl = h("div", { id: "cpw-ziptoast", role: "status", "aria-live": "polite", title: "クリックで閉じる", onclick: () => { if (!zipToastEl || !zipToastEl.querySelector(".cpw-ziptoast-acts")) zipToast(""); } });
      document.body.appendChild(zipToastEl);
    }
    zipToastEl.textContent = text; zipToastEl.dataset.kind = kind || "";
    // 再実行などの操作ボタン(押してもトーストは閉じない)
    if (actions && actions.length) {
      const row = h("div", { class: "cpw-ziptoast-acts", style: "display:flex;gap:6px;flex-wrap:wrap;margin-top:6px" });
      for (const a of actions) row.append(h("button", { class: "cpw-b" + (a.primary ? " pri" : ""), type: "button", text: a.label, onclick: (ev) => { ev.stopPropagation(); a.run(); } }));
      zipToastEl.append(row);
    }
    const c = findComposer(); if (c) { const th = theme(composerFrame(c).el || c); zipToastEl.style.color = th.color; zipToastEl.style.background = th.bg; }
    placeZipToast();
    if (ms) zipToastTimer = setTimeout(() => zipToast(""), ms);
  }
  function placeZipToast() {
    if (!zipToastEl || !zipToastEl.isConnected) return;
    const anchor = zipEl && zipEl.style.display !== "none" ? zipEl.getBoundingClientRect() : null;
    const c = findComposer(); const r = anchor || (c ? composerFrame(c).box : null);
    if (!r) return;
    const tr = zipToastEl.getBoundingClientRect();
    zipToastEl.style.left = Math.max(4, Math.min(Math.round(r.left), window.innerWidth - tr.width - 4)) + "px";
    zipToastEl.style.top = Math.max(4, Math.round(r.top - tr.height - 6)) + "px";
  }
  function setZipBusy(b, mode) {
    zipBusy = b;
    zipBusyMode = b ? (mode || zipBusyMode || "attach") : "";
    if (zipEl) zipEl.dataset.busy = b ? "1" : "";
    applyForegroundState();
    applyPillLabels();
    place();
  }
  function pickZipTool() {
    if (zipBusy || !feat("zip")) return;
    if (!globalThis.cpwZip || typeof globalThis.cpwZip.extractStructure !== "function") { zipToast("ZIPツールの機能を読み込めませんでした。ページを再読み込みしてください。", "error", 8000); return; }
    showZipModeDialog();
  }
  function pickZipFile(mode) {
    const inp = document.createElement("input");
    inp.type = "file"; inp.accept = ".zip,application/zip,application/x-zip-compressed"; inp.style.display = "none";
    inp.addEventListener("change", () => {
      const f = inp.files && inp.files[0]; inp.remove();
      if (!f) return;
      if (!/\.zip$/i.test(f.name || "") && !/zip/i.test(f.type || "")) { zipToast("ZIP ファイル(.zip)を選んでください。", "error", 8000); return; }
      if (f.size > 300 * 1024 * 1024) { zipToast("ZIP ファイルが大きすぎます(" + fmtSize(f.size) + "、上限 300 MB)。", "error", 8000); return; }
      // 「解凍して添付」は「選んで添付」へ一本化した。古い呼び出し(attach)も選択画面を開く。
      if (mode === "structure") void zipStructureUpload(f); else void zipSelectOpen(f);
    });
    document.body.appendChild(inp);
    inp.click();
    // キャンセル時は change が来ないブラウザーがあるため、選択画面から戻ったあとに後始末する。
    window.addEventListener("focus", () => setTimeout(() => inp.remove(), 800), { once: true });
  }
  function closeZipModeDialog(restoreFocus = true) {
    document.getElementById("cpw-zipmodedlg")?.remove();
    const back = zipModeReturnFocus; zipModeReturnFocus = null;
    applyForegroundState(); place();
    if (restoreFocus && back && back.isConnected) requestAnimationFrame(() => { try { back.focus({ preventScroll: true }); } catch (_) {} });
  }
  function showZipModeDialog(focusMode) {
    if (!feat("zip")) return;
    document.getElementById("cpw-zipmodedlg")?.remove();
    zipModeReturnFocus = document.activeElement;
    const c = findComposer(), th = c ? theme(composerFrame(c).el || c) : { color: "#222", bg: "#fff" };
    const dlg = h("div", { id: "cpw-zipmodedlg", role: "dialog", "aria-modal": "true", "aria-label": "ZIPツールの処理を選択", tabindex: "-1", style: `color:${th.color};background:${th.bg}` });
    const close = () => closeZipModeDialog();
    // file input.click() は利用者のクリック処理の中で同期的に呼び、ブラウザーに止められないようにする。
    const choose = (mode) => { closeZipModeDialog(false); pickZipFile(mode); };
    const body = h("div", { class: "bd" },
      h("div", { style: "font-size:12px;opacity:.8;margin-bottom:10px", text: "先に処理を選び、その後で対象の ZIP ファイルを選びます。" }),
      h("div", { class: "choices" },
        zipPending ? h("button", { class: "cpw-b choice pri", type: "button", "data-mode": "resume", onclick: () => { closeZipModeDialog(false); void zipResume(); } }, h("b", { text: "↻ 残りを添付（" + zipPending.files.length + " 個）" }), h("span", { text: "「" + zipPending.zipName + "」の、まだ添付していないファイルを続けて添付します。" })) : null,
        h("button", { class: "cpw-b choice pri", type: "button", "data-mode": "structure", onclick: () => choose("structure") }, h("b", { text: "🗂 構造アップロード" }), h("span", { text: "構造を保つ添付名と OneDrive 再構成用の依頼文を作ります。" })),
        h("button", { class: "cpw-b choice pri", type: "button", "data-mode": "select", onclick: () => choose("select") }, h("b", { text: "☑ 選んで添付" }), h("span", { text: "中のファイルを一覧にし、チェックしたものを解凍して添付します。全部なら「すべて選ぶ」を押します。" }))));
    dlg.append(h("div", { class: "hd" }, h("b", { text: "🗜 ZIPツール — 処理を選択" }), h("button", { class: "cpw-i cpw-close", type: "button", text: "×", title: "閉じる", "aria-label": "閉じる", onclick: close })), body,
      h("div", { class: "ft" }, h("button", { class: "cpw-b", type: "button", text: "キャンセル", onclick: close })));
    document.body.appendChild(dlg);
    applyForegroundState(); place();
    setTimeout(() => (dlg.querySelector('.choice[data-mode="' + (focusMode || "") + '"]') || dlg.querySelector(".choice"))?.focus(), 0);
  }
  // パスワードの入力ダイアログ(伏せ字・最大3回)。入力した文字を返す。キャンセル・空欄は null
  function askZipPassword(name, info) {
    return new Promise((resolve) => {
      zipToast("");
      document.getElementById("cpw-zipdlg")?.remove();
      const th = (() => { const c = findComposer(); return c ? theme(composerFrame(c).el || c) : { color: "#222", bg: "#fff" }; })();
      const inp = h("input", { type: "password", autocomplete: "off", spellcheck: "false", "aria-label": "ZIP のパスワード", style: "width:100%;padding:6px 8px;margin:8px 0 4px;border:1px solid rgba(127,127,127,.6);border-radius:6px;background:transparent;color:inherit;font:inherit;box-sizing:border-box" });
      const show = h("input", { type: "checkbox", id: "cpw-zipdlg-show" });
      show.addEventListener("change", () => { inp.type = show.checked ? "text" : "password"; inp.focus(); });
      const done = (v) => { dlg.remove(); applyForegroundState(); place(); resolve(v); };
      const ok = h("button", { class: "cpw-b pri", type: "button", text: "開く", onclick: () => done(inp.value || null) });
      const cancel = h("button", { class: "cpw-b", type: "button", text: "キャンセル", onclick: () => done(null) });
      inp.__cpwKey = (e) => { if (e.isComposing || e.keyCode === 229) return; if (e.key === "Enter") { e.preventDefault(); done(inp.value || null); } else if (e.key === "Escape") { e.preventDefault(); done(null); } };
      const head = info.wrong ? "パスワードが違います。もう一度入力してください。" : info.tried ? "登録したパスワード(" + info.tried + "パターン)では開けませんでした。" : "パスワード付きの ZIP です。";
      const dlg = h("div", { id: "cpw-zipdlg", role: "dialog", "aria-modal": "true", "aria-label": "ZIP のパスワード",
        style: `position:fixed;z-index:2147483006;left:50%;top:50%;transform:translate(-50%,-50%);width:min(380px,92vw);padding:14px 16px;border-radius:10px;border:1px solid rgba(127,127,127,.5);box-shadow:0 10px 32px rgba(0,0,0,.35);font:13px/1.5 'Segoe UI','Yu Gothic UI',sans-serif;box-sizing:border-box;color:${th.color};background:${th.bg}` },
        h("div", { style: "font-weight:700;margin-bottom:2px", text: "ZIP のパスワードを入力" }),
        h("div", { style: info.wrong ? "color:#c50f1f" : "", text: head }),
        h("div", { style: "font-size:12px;opacity:.8;word-break:break-all", text: "ファイル: " + name + "(" + info.attempt + " / " + info.max + " 回目)" }),
        inp,
        h("label", { style: "display:flex;gap:6px;align-items:center;font-size:12px;margin:4px 0 10px" }, show, "パスワードを表示する"),
        h("div", { style: "display:flex;gap:8px;justify-content:flex-end" }, cancel, ok));
      document.body.appendChild(dlg);
      applyForegroundState(); place();
      setTimeout(() => inp.focus(), 0);
    });
  }
  const fmtSize = (n) => n >= 1048576 ? (n / 1048576).toFixed(1) + " MB" : n >= 1024 ? Math.round(n / 1024) + " KB" : n + " B";
  async function zipPasswords() {
    try { const v = await qGet({ cpwZipPasswords: [] }); return (v.cpwZipPasswords || []).slice(0, 3); } catch (_) { return []; }
  }
  async function zipExtractOptions(file) {
    return {
      passwords: await zipPasswords(),
      onProgress: (s) => zipToast(s, "busy"),
      // 登録した3パターンがすべて合わないときは、従来と同じダイアログで手入力を求める。
      askPassword: (info) => askZipPassword(file.name, info),
    };
  }
  async function zipUpload(file) {
    if (zipBusy) return;
    setZipBusy(true, "attach");
    try {
      if (!/\.zip$/i.test(file.name || "") && !/zip/i.test(file.type || "")) { zipToast("ZIP ファイル(.zip)を選んでください。", "error", 8000); return; }
      if (file.size > 300 * 1024 * 1024) { zipToast("ZIP ファイルが大きすぎます(" + fmtSize(file.size) + "、上限 300 MB)。", "error", 8000); return; }
      zipToast("「" + file.name + "」を読み込んでいます…", "busy");
      const buf = await file.arrayBuffer();
      const res = await globalThis.cpwZip.extract(buf, await zipExtractOptions(file));
      const c = findComposer();
      if (!c) { zipToast("Copilot の入力欄が見つかりませんでした。", "error", 8000); return; }
      zipToast(res.files.length + " 個のファイルを入力欄に添付しています…", "busy");
      const ok = await attachFileList(c, res.files);
      const list = res.items.slice(0, 8).map((it) => "・" + it.name + "(" + fmtSize(it.size) + ")").join("\n") + (res.items.length > 8 ? "\n…ほか " + (res.items.length - 8) + " 個" : "");
      const wrapNote = res.wrapper ? "(フォルダー「" + res.wrapper + "」の中身)" : "";
      const pwNote = res.usedPassword == null ? "" : res.usedPassword === 0 ? "(入力したパスワードで解凍)" : "(パスワード " + res.usedPassword + " 番目で解凍)";
      if (ok) zipToast("「" + file.name + "」を解凍して " + res.files.length + " 個のファイルを添付しました" + wrapNote + pwNote + "\n" + list, "ok", 9000);
      else zipToast("解凍はできましたが、入力欄に添付できませんでした(Copilot の添付の上限や、この画面がファイルの添付に対応していない可能性があります)。\n" + list, "error", 15000);
    } catch (e) {
      zipToast(e && e.message ? e.message : "解凍できませんでした。", "error", e && e.code === "nested" ? 15000 : 10000);
    } finally { setZipBusy(false); }
  }

  // ---- 選んで添付 ----
  // ZIP の中のファイルを、フォルダーを問わず平たく一覧にする。チェックしたものだけを解凍して入力欄に添付する。
  // 一覧は中央ディレクトリから作るので、パスワード付きでも一覧の表示にパスワードはいらない。
  // 解凍するときのパスワードの扱い・上限（300 MB）・見た目・Esc で閉じるのは、ほかの2つと同じ。
  let zipSelectReturnFocus = null;
  function closeZipSelectDialog(restoreFocus = true) {
    const had = document.getElementById("cpw-zipselectdlg");
    if (!had) return;
    had.remove();
    const back = zipSelectReturnFocus; zipSelectReturnFocus = null;
    applyForegroundState(); place();
    if (restoreFocus && back && back.isConnected) requestAnimationFrame(() => { try { back.focus({ preventScroll: true }); } catch (_) {} });
  }
  async function zipSelectOpen(file) {
    if (zipBusy) return;
    if (typeof globalThis.cpwZip.listEntries !== "function") { zipToast("ZIPツールの機能を読み込めませんでした。ページを再読み込みしてください。", "error", 8000); return; }
    let buf, list;
    setZipBusy(true, "attach");
    try {
      zipToast("「" + file.name + "」の中身を読み込んでいます…", "busy");
      buf = await file.arrayBuffer();
      list = globalThis.cpwZip.listEntries(buf);
      zipToast("");
    } catch (e) {
      zipToast(e && e.message ? e.message : "ZIP の中身を読み取れませんでした。", "error", 10000);
      return;
    } finally { setZipBusy(false); }
    showZipSelectDialog(file, buf, list);
  }
  function showZipSelectDialog(file, buf, list) {
    document.getElementById("cpw-zipselectdlg")?.remove();
    zipSelectReturnFocus = document.activeElement;
    const MAX = globalThis.cpwZip.SELECT_MAX || 200, perSend = zipAttachLimit;
    const c = findComposer(), th = c ? theme(composerFrame(c).el || c) : { color: "#222", bg: "#fff" };
    const dlg = h("div", { id: "cpw-zipselectdlg", role: "dialog", "aria-modal": "true", "aria-label": "ZIPツール — 選んで添付", tabindex: "-1", style: `color:${th.color};background:${th.bg}` });
    const picked = new Set();
    const boxes = [];
    const cnt = h("span", { class: "cnt", "aria-live": "polite" });
    const msg = h("span", { class: "msg", "aria-live": "polite" });
    const attach = h("button", { class: "cpw-b pri", type: "button", text: "添付する" });
    const anyEnc = list.some((x) => x.encrypted);
    const sync = () => {
      const n = picked.size, size = list.filter((x) => picked.has(x.path)).reduce((t, x) => t + x.size, 0);
      cnt.textContent = "選択 " + n + " / " + list.length + " 個" + (n ? "（解凍後 " + fmtSize(size) + "）" : "");
      const over = n > MAX;
      attach.disabled = n === 0 || over;
      attach.setAttribute("aria-disabled", String(attach.disabled));
      attach.textContent = n > perSend ? "添付する（まず " + perSend + " 個）" : n ? "添付する（" + n + " 個）" : "添付する";
      msg.textContent = n === 0 ? "添付するファイルを1つ以上選んでください。" : over ? "一度に選べるのは " + MAX + " 個までです。"
        : n > perSend ? "1回に添付できるのは " + perSend + " 個までです。残りは送信後に［残りを添付］で続けられます。" : "";
      boxes.forEach(([cb, it]) => { cb.checked = picked.has(it.path); });
    };
    const rows = h("div", { class: "zl", role: "group", "aria-label": "ZIP の中のファイル" });
    list.forEach((it) => {
      const cb = h("input", { type: "checkbox", "aria-label": it.path });
      cb.addEventListener("change", () => { if (cb.checked) picked.add(it.path); else picked.delete(it.path); sync(); });
      boxes.push([cb, it]);
      rows.append(h("label", { class: "zi", title: it.path }, cb,
        h("span", { class: "zp" }, it.folder ? h("span", { class: "dir", text: it.folder + "/" }) : null, it.name),
        it.encrypted ? h("span", { class: "zs", title: "パスワード付き", text: "🔒" }) : null,
        h("span", { class: "zs", text: fmtSize(it.size) })));
    });
    const all = h("button", { class: "cpw-b", type: "button", text: "すべて選ぶ", onclick: () => { list.forEach((x) => picked.add(x.path)); sync(); } });
    const none = h("button", { class: "cpw-b", type: "button", text: "すべて外す", onclick: () => { picked.clear(); sync(); } });
    const close = () => closeZipSelectDialog();
    attach.addEventListener("click", () => {
      if (!picked.size || picked.size > MAX) { sync(); return; }
      const paths = list.filter((x) => picked.has(x.path)).map((x) => x.path);
      closeZipSelectDialog(false);
      void zipSelectedUpload(file, buf, paths, list);
    });
    dlg.append(
      h("div", { class: "hd" }, h("b", { text: "🗜 ZIPツール — 選んで添付" }), h("button", { class: "cpw-i cpw-close", type: "button", text: "×", title: "閉じる", "aria-label": "閉じる", onclick: close })),
      h("div", { class: "bd" },
        h("div", { style: "font-size:12px;opacity:.8;margin-bottom:8px;word-break:break-all", text: "「" + file.name + "」の中のファイルです。添付するものにチェックを入れてください。" + (anyEnc ? "🔒 はパスワード付きで、解凍するときに登録したパスワードを使います。" : "") }),
        h("div", { class: "tb" }, all, none, cnt), rows),
      h("div", { class: "ft" }, msg, h("button", { class: "cpw-b", type: "button", text: "キャンセル", onclick: close }), attach));
    document.body.appendChild(dlg);
    sync();
    applyForegroundState(); place();
    setTimeout(() => (boxes[0] ? boxes[0][0] : all).focus(), 0);
  }
  // 1回のメッセージに添付できる上限。Copilot Chat は 20 個までの前提で、設定画面で変えられる。
  let zipAttachLimit = 20;
  const loadZipAttachLimit = () => qGet({ cpwZipAttachMax: 20 }).then((v) => { const n = Math.floor(Number(v.cpwZipAttachMax)); zipAttachLimit = Number.isFinite(n) && n >= 1 && n <= 100 ? n : 20; }).catch(() => {});
  void loadZipAttachLimit();
  try { chrome.storage.onChanged.addListener((ch, area) => { if (area === "local" && ch.cpwZipAttachMax) void loadZipAttachLimit(); }); } catch (_) {}
  // 解凍済みで、まだ添付していない分(上限超えの残り・失敗した分)。送信後に続きから添付する。
  let zipPending = null; // { zipName, files: File[], paths: string[] }
  // 入力欄に、この名前のファイルが添付されているか(標準の添付カードの表示名で確かめる)
  function attachedNames(c) {
    const f = composerFrame(c).el, scope = f && f.parentElement ? f.parentElement : f;
    return [...scope.querySelectorAll("button,[role='button'],[role='listitem'],img,[title],[aria-label]")].filter((x) => shown(x) && !inUi(x))
      .map((x) => (labelOf(x) + " " + (x.getAttribute("title") || "") + " " + (x.getAttribute("alt") || "") + " " + (x.textContent || "")).toLowerCase()).join("\n");
  }
  const nameSeen = (hay, name) => { const n = name.toLowerCase(), dot = n.lastIndexOf("."); const stem = dot > 0 ? n.slice(0, dot) : n; return hay.includes(n) || (stem.length >= 6 && hay.includes(stem.slice(0, 24))); };
  // まとめて添付し、名前が見えないファイルだけを1つずつやり直す。最後まで見えなければ失敗として返す。
  async function attachVerified(c, files, onStep) {
    const before = attachedNames(c), beforeCount = attachCount(c);
    await attachFileList(c, files);
    await sleep(600);
    let hay = attachedNames(c);
    const okNames = (fs) => fs.filter((f) => nameSeen(hay, f.name) && !nameSeen(before, f.name));
    // 名前が画面に出ない製品では、添付数の増え方で判断する
    if (!okNames(files).length && attachCount(c) - beforeCount >= files.length) return { ok: files, failed: [] };
    let failed = files.filter((f) => !nameSeen(hay, f.name));
    const ok = files.filter((f) => nameSeen(hay, f.name));
    const still = [];
    for (let i = 0; i < failed.length; i++) {
      if (onStep) onStep(i + 1, failed.length, failed[i].name);
      const one = await attachFileList(c, [failed[i]]);
      hay = attachedNames(c);
      if (one && nameSeen(hay, failed[i].name)) ok.push(failed[i]); else still.push(failed[i]);
    }
    return { ok, failed: still };
  }
  async function zipAttachBatch(zipName, files, paths) {
    const comp = findComposer();
    if (!comp) { zipToast("Copilot の入力欄が見つかりませんでした。", "error", 8000); return; }
    const room = Math.max(0, zipAttachLimit - attachCount(comp));
    if (!room) {
      zipPending = { zipName, files, paths };
      zipToast("入力欄にはすでに " + zipAttachLimit + " 個添付されています。送信してから［残りを添付］を押してください（残り " + files.length + " 個）。", "error", 0,
        [{ label: "残りを添付（" + files.length + " 個）", primary: true, run: () => zipResume() }, { label: "やめる", run: () => { zipPending = null; zipToast(""); } }]);
      return;
    }
    const now = files.slice(0, room), nowPaths = paths.slice(0, room), later = files.slice(room), laterPaths = paths.slice(room);
    zipToast(now.length + " 個のファイルを入力欄に添付しています…", "busy");
    const res = await attachVerified(comp, now, (i, n, name) => zipToast("添付を確かめられなかったファイルを1つずつやり直しています（" + i + " / " + n + "）\n" + name, "busy"));
    const failedPaths = res.failed.map((f) => nowPaths[now.indexOf(f)]);
    const restFiles = res.failed.concat(later), restPaths = failedPaths.concat(laterPaths);
    zipPending = restFiles.length ? { zipName, files: restFiles, paths: restPaths } : null;
    const lines = [];
    lines.push("「" + zipName + "」から " + res.ok.length + " 個を添付しました。");
    if (res.failed.length) {
      lines.push("添付できなかったファイル（" + res.failed.length + " 個）。Copilot が受け付けない形式か、容量の上限の可能性があります：");
      res.failed.slice(0, 8).forEach((f, i) => lines.push("・" + f.name + (failedPaths[i] && failedPaths[i] !== f.name ? "（" + failedPaths[i] + "）" : "") + "（" + fmtSize(f.size) + "）"));
      if (res.failed.length > 8) lines.push("…ほか " + (res.failed.length - 8) + " 個");
    }
    if (later.length) lines.push("1回の上限（" + zipAttachLimit + " 個）を超えた " + later.length + " 個は、まだ添付していません。送信してから［残りを添付］を押してください。");
    const acts = [];
    if (res.failed.length) acts.push({ label: "失敗した分だけ再実行（" + res.failed.length + " 個）", primary: true, run: () => zipResume(res.failed.length) });
    if (later.length) acts.push({ label: "残りを添付（" + restFiles.length + " 個）", primary: !res.failed.length, run: () => zipResume() });
    if (acts.length) acts.push({ label: "やめる", run: () => { zipPending = null; zipToast(""); } });
    zipToast(lines.join("\n"), res.failed.length ? "error" : "ok", acts.length ? 0 : 9000, acts);
  }
  // 残り(または先頭の失敗分だけ)を、もう一度添付する。成功した分は重ねて添付しない。
  async function zipResume(onlyFirst) {
    if (zipBusy || !zipPending) return;
    const p = zipPending, n = onlyFirst ? Math.min(onlyFirst, p.files.length) : p.files.length;
    const files = p.files.slice(0, n), paths = p.paths.slice(0, n);
    const keepFiles = p.files.slice(n), keepPaths = p.paths.slice(n);
    setZipBusy(true, "attach");
    try {
      await zipAttachBatch(p.zipName, files, paths);
      if (keepFiles.length) {
        const cur = zipPending || { zipName: p.zipName, files: [], paths: [] };
        zipPending = { zipName: p.zipName, files: cur.files.concat(keepFiles), paths: cur.paths.concat(keepPaths) };
      }
    } catch (e) { zipToast(e && e.message ? e.message : "添付できませんでした。", "error", 10000); }
    finally { setZipBusy(false); }
  }
  async function zipSelectedUpload(file, buf, paths) {
    if (zipBusy) return;
    setZipBusy(true, "attach");
    try {
      if (!paths.length) { zipToast("添付するファイルが選ばれていません。", "error", 8000); return; }
      const res = await globalThis.cpwZip.extractSelected(buf, paths, await zipExtractOptions(file));
      // 違うフォルダーに同じ名前があるときだけ、フォルダー名を付けた名前にして重なりを防ぐ（構造アップロードと同じ規則）
      const names = structureNames(res.items);
      const files = res.items.map((it, i) => new File([it.data], names[i], { type: it.type }));
      await zipAttachBatch(file.name, files, res.items.map((it) => it.path || it.name));
    } catch (e) {
      zipToast(e && e.message ? e.message : "解凍できませんでした。", "error", 10000);
    } finally { setZipBusy(false); }
  }

  // ---- ZIP構造アップロード ----
  const safeUploadName = (s) => String(s || "").replace(/[<>:"/\\|?*\u0000-\u001f]/g, "_").replace(/[. ]+$/g, "").trim().slice(0, 160) || "file";
  // 平らにしたときに同じ名前になるファイルだけ、フォルダー名を前に付ける(例: src_util_index.js)。
  // フォルダー名が長くて上限(120 文字)を超えるときは、上の階層から削り、元の場所を区別する短い記号を付ける。
  // ファイル名の本体と拡張子は削らない。
  const NAME_MAX = 120;
  const shortTag = (t) => { let x = 2166136261; for (let i = 0; i < t.length; i++) { x ^= t.charCodeAt(i); x = Math.imul(x, 16777619); } return (x >>> 0).toString(36).slice(0, 5); };
  function prefixedName(path, base) {
    const dirs = path.split("/").filter(Boolean).slice(0, -1).map((d) => safeUploadName(d));
    let full = dirs.concat(base).join("_");
    if (full.length <= NAME_MAX) return full;
    const tag = "~" + shortTag(path) + "_";
    const keep = [];
    for (let i = dirs.length - 1; i >= 0; i--) { const next = [dirs[i]].concat(keep); if ((tag + next.join("_") + "_" + base).length > NAME_MAX) break; keep.unshift(dirs[i]); }
    let name = tag + (keep.length ? keep.join("_") + "_" : "") + base;
    if (!keep.length && dirs.length) { // 直近のフォルダー名1つも入らないほど長いときは、その名前を途中で切る
      const room = NAME_MAX - tag.length - base.length - 1;
      name = tag + (room > 3 && dirs.length ? dirs[dirs.length - 1].slice(0, room) + "_" : "") + base;
    }
    return name.length > 160 ? name.slice(0, 160) : name;
  }
  function structureNames(items) {
    const used = new Set(), baseCount = new Map();
    items.forEach((it) => { const b = safeUploadName((it.path || it.name).split("/").pop()); baseCount.set(b.toLowerCase(), (baseCount.get(b.toLowerCase()) || 0) + 1); });
    return items.map((it) => {
      const path = it.path || it.name, base = safeUploadName(path.split("/").pop());
      const stem = baseCount.get(base.toLowerCase()) > 1 ? prefixedName(path, base) : base;
      let name = stem, n = 2;
      while (used.has(name.toLowerCase())) { const dot = stem.lastIndexOf("."), a = dot > 0 ? stem.slice(0, dot) : stem, x = dot > 0 ? stem.slice(dot) : ""; name = (a.slice(0, 145) + "_" + n++ + x).slice(0, 160); }
      used.add(name.toLowerCase()); return name;
    });
  }
  function structureTree(paths) {
    const root = {};
    for (const path of paths) { let cur = root; for (const p of path.split("/").filter(Boolean)) cur = cur[p] || (cur[p] = {}); }
    const lines = [];
    const walk = (node, pad) => Object.keys(node).sort((a, b) => a.localeCompare(b, "ja")).forEach((k, i, arr) => {
      const last = i === arr.length - 1, kids = Object.keys(node[k]);
      lines.push(pad + (last ? "└─ " : "├─ ") + k + (kids.length ? "/" : ""));
      if (kids.length) walk(node[k], pad + (last ? "   " : "│  "));
    });
    walk(root, ""); return lines.join("\n");
  }
  function structurePrompt(zipName, items, names) {
    const map = items.map((it, i) => "- " + names[i] + " → " + (it.path || it.name)).join("\n");
    return "次の添付ファイルは、ZIP『" + zipName + "』をブラウザー内で解凍し、フォルダー構造を保つために一時的に平らな名前へ変えたものです。\n"
      + "OneDrive に元のフォルダー構造を再構成してください。既存の同名ファイルやフォルダーは上書きせず、実行前に作成内容を確認してください。\n\n"
      + "【元の構造】\n" + structureTree(items.map((it) => it.path || it.name)) + "\n\n【添付名 → 元の相対パス】\n" + map;
  }
  async function attachStructure(file, res) {
    const names = structureNames(res.items), comp = findComposer();
    if (!comp) { zipToast("Copilot の入力欄が見つかりません。", "error", 8000); return false; }
    zipToast("構造を読み取り、" + res.items.length + " 個のファイルを添付しています…", "busy");
    const files = res.items.map((it, i) => new File([it.data], names[i], { type: it.type }));
    const ok = await attachFileList(comp, files);
    if (!ok) { zipToast("解凍はできましたが、入力欄に添付できませんでした。添付数・容量の上限も確認してください。", "error", 12000); return false; }
    const promptOk = await placeInComposer(structurePrompt(file.name, res.items, names));
    if (!promptOk) { zipToast("ファイルは添付しましたが、依頼文を入力できませんでした。", "error", 12000); return false; }
    zipToast("ZIP の構造を読み取り、" + files.length + " 個のファイルと OneDrive 再構成用の依頼文を入力しました。内容を確認してから送信してください。", "ok", 12000);
    const c = findComposer(); if (c) caretToEnd(c);
    return true;
  }
  async function zipStructureUpload(file) {
    if (zipBusy) return;
    setZipBusy(true, "structure");
    try {
      if (!/\.zip$/i.test(file.name || "") && !/zip/i.test(file.type || "")) { zipToast("ZIP ファイル(.zip)を選んでください。", "error", 8000); return; }
      if (file.size > 300 * 1024 * 1024) { zipToast("ZIP ファイルが大きすぎます(" + fmtSize(file.size) + "、上限 300 MB)。", "error", 8000); return; }
      zipToast("「" + file.name + "」の構造を読み込んでいます…", "busy");
      const res = await globalThis.cpwZip.extractStructure(await file.arrayBuffer(), await zipExtractOptions(file));
      zipToast(""); await attachStructure(file, res);
    } catch (e) {
      zipToast(e && e.message ? e.message : "ZIP の構造を読み取れませんでした。", "error", 12000);
    } finally { setZipBusy(false); }
  }

  // ---- キー操作 ----
  // content.js より先に受け取る。自分の欄の中のキー操作は、ほかへ渡さない
  window.addEventListener("keydown", (e) => {
    const t = (e.composedPath && e.composedPath()[0]) || e.target;
    // Esc:フォーカスがあるパネルだけを閉じる。Copilot の入力欄など、パネルの外にフォーカスがあるときは何もしない。
    // 変換中の Esc や、項目の編集中の Esc(編集のキャンセル)は、ここでは扱わない
    if (e.key === "Escape" && !e.isComposing && e.keyCode !== 229 && !e.ctrlKey && !e.altKey && !e.metaKey && !e.shiftKey && !(t && t.__cpwKey) && t && t.closest) {
      if (document.getElementById("cpw-zipmodedlg")) { closeZipModeDialog(); e.preventDefault(); e.stopImmediatePropagation(); return; }
      if (document.getElementById("cpw-zipselectdlg")) { closeZipSelectDialog(); e.preventDefault(); e.stopImmediatePropagation(); return; }
      if (chEl && chEl.contains(t)) { closeChains(); e.preventDefault(); e.stopImmediatePropagation(); return; }
      if (qEl && qEl.contains(t)) { panelOpen = false; render(); e.preventDefault(); e.stopImmediatePropagation(); return; }
      // 「M365呼び出し」「順番待ち」のカプセル自体にフォーカスがあるとき(押した直後など)は、開いているパネルを閉じる
      if ((toolEl && toolEl.contains(t)) || (pillEl && pillEl.contains(t))) {
        if (chEl) { closeChains(); e.preventDefault(); e.stopImmediatePropagation(); return; }
        if (qEl && panelOpen) { panelOpen = false; render(); e.preventDefault(); e.stopImmediatePropagation(); return; }
      }
      // 順番待ちを開いたあとに Copilot 側へフォーカスが移っても、前面画面がほかに無ければ Esc で閉じる。
      if (qEl && panelOpen && !externalForegrounds.size) { panelOpen = false; render(); e.preventDefault(); e.stopImmediatePropagation(); return; }
    }
    // workflow-tools has its own Escape/menu handling and is loaded after this file.
    // Do not consume its key events here even though it is an owned surface for overlay detection.
    if (t && t.closest && t.closest("#cpw-workflows")) return;
    if (inUi(t)) {
      if (e.key === "Escape" && chEl && chEl.contains(t) && !(t.__cpwKey)) { closeChains(); e.stopImmediatePropagation(); return; }
      if (t.__cpwKey) t.__cpwKey(e);
      e.stopImmediatePropagation();
      return;
    }
    // Copilot の入力欄で Tab：応答中か、順番待ちがあるときは、書いた文を順番待ちに入れる
    if (e.key !== "Tab" || e.shiftKey || e.ctrlKey || e.altKey || e.metaKey || e.isComposing || e.keyCode === 229) return;
    if (!active() || !feat("queue")) return; // 順番待ちがオフなら、Tab は Copilot の標準の動きのまま
    const c = findComposer();
    if (!c || !(c === t || c.contains(t))) return;
    const text = c.tagName === "TEXTAREA" ? c.value : (c.innerText || "");
    if (!text.trim()) return;
    if (!isGenerating() && !queue.length) return;
    e.preventDefault(); e.stopImmediatePropagation();
    enqueue([text.replace(/\n+$/, "")]);
    clearComposer(c);
    c.focus();
  }, true);
  ["keyup", "keypress"].forEach((n) => window.addEventListener(n, (e) => {
    const t = (e.composedPath && e.composedPath()[0]) || e.target;
    if (inUi(t)) e.stopImmediatePropagation();
  }, true));
  // 欄の外を押したらチェーンの画面を閉じる
  document.addEventListener("mousedown", (e) => {
    const native = e.target && e.target.closest && e.target.closest("[role='dialog'],[role='alertdialog'],[aria-modal='true']");
    if (chEl && !chEl.contains(e.target) && !ownSurface(e.target) && !native) closeChains();
  }, true);

  // ---- 機能のオン・オフの反映と、検索からの呼び出し ----
  // オフにした機能の画面が開いていれば閉じ、カプセルを作り直す
  function applyFeatureFlags() {
    if (chEl) {
      const m = chView.mode;
      const off = (m === "tools" && !feat("tool")) || (m === "batch" && !featBatchView()) || (["list", "edit", "vars"].includes(m) && !featChain());
      if (off) closeChains(false); else if (m === "batch") renderChains();
    }
    if (!feat("zip")) { closeZipModeDialog(false); closeZipSelectDialog(false); }
    if (!feat("queue")) panelOpen = false;
    if (active()) { render(); place(); }
  }
  try { if (globalThis.cpwFeatures) { globalThis.cpwFeatures.subscribe(() => applyFeatureFlags()); } } catch (_) {}
  // 設定メニューの検索から呼ばれる。入力欄のある画面（フレーム）だけが応答する
  function openFeature(id, mode) {
    switch (id) {
      case "queue": if (!feat("queue")) return "off"; panelOpen = true; render({ focus: true }); return "ok";
      case "chain": if (!featChain()) return "off"; openChains(); return "ok";
      case "tool": return openTools() ? "ok" : "off";
      case "compare": if (!feat("compare")) return "off"; if (isSpoCopilotPane()) return "unsupported"; window.dispatchEvent(new CustomEvent("cpw-open-workflows", { detail: { view: "compare" } })); return "ok";
      case "runlog": if (!feat("runlog")) return "off"; window.dispatchEvent(new CustomEvent("cpw-open-workflows", { detail: { view: "run" } })); return "ok";
      case "batch": if (!feat("batch")) return "off"; return openBatch("run") ? "ok" : "off";
      case "schedule": if (!feat("schedule")) return "off"; return openBatch("sched") ? "ok" : "off";
      case "actionlog": if (!feat("batch")) return "off"; return openBatch("log") ? "ok" : "off";
      case "zip": if (!feat("zip")) return "off"; if (zipBusy) return "busy"; showZipModeDialog(mode); return "ok";
      case "totalTime": return "ok"; // 画面に常に出ているので、開く操作はない
      default: return "unknown";
    }
  }
  try {
    chrome.runtime.onMessage.addListener((msg, sender, reply) => {
      if (!msg || msg.type !== "cpw-open-feature") return;
      if (sender && sender.id && sender.id !== chrome.runtime.id) return;
      // Office では、入力欄を持つ Copilot のフレームだけが受け持つ
      if (!active() || !findComposer()) return;
      let result = "error";
      try { result = openFeature(String(msg.id || ""), msg.mode ? String(msg.mode) : ""); } catch (e) { result = "error"; containContextError(e); }
      reply({ ok: result === "ok", result, frame: location.hostname });
    });
  } catch (_) {}

  // ---- 起動と診断 ----
  const startUp = () => { if (!document.body) return setTimeout(startUp, 300); if (active()) render(); try { if (globalThis.cpwToolCatalogReady) globalThis.cpwToolCatalogReady.then(() => { if (chEl && chView.mode === "tools") renderChains(); }); } catch (_) {} };
  const capsuleMissing = () => [["queue", pillEl], ["tool", toolEl], ["compare", compareEl], ["zip", zipEl]].some(([id, el]) => (id === "compare" ? compareUsable() : feat(id)) ? !(el && el.isConnected) : !!el);
  setInterval(() => { if (active() && capsuleMissing()) render(); }, 2000);
  startUp();

  // ---- 一括実行（Excel の複数ブック）用の部品。background.js から executeScript で呼ばれる ----
  const batch = { st: { phase: "idle", error: "", answer: "", artifacts: [] }, token: 0 };
  const transientAnswer = (text) => {
    const lines = String(text || "").replace(/\r/g, "").split("\n").map((x) => x.replace(/\s+/g, " ").trim()).filter(Boolean)
      .filter((x) => !/^\d[\d,]*\s*文字$|^\d+(?:\.\d+)?s\s*間の推論$/i.test(x));
    return !lines.length || lines.every((x) => /^(?:イメージを作成しています|画像を生成しています|コーディングと実行|一連のステップを処理しています|推論が\s*\d+\s*ステップ|creating (?:an? )?image|coding and execution|processing (?:a )?(?:series of )?steps|reasoning)[…。\s]*$/i.test(x));
  };
  const lastAnswer = () => {
    // conversation-tools が分類した回答を優先し、進捗カードやツールバーを本文へ混ぜない。
    try {
      const rows = typeof globalThis.__cpwConversationData === "function" ? globalThis.__cpwConversationData() : [];
      for (let i = rows.length - 1; i >= 0; i--) { const text = String(rows[i] && rows[i].answer || "").trim(); if (text && !transientAnswer(text)) return text; }
    } catch (_) {}
    const all = [...document.querySelectorAll("[class*='CopilotMessage__content']")];
    for (let i = all.length - 1; i >= 0; i--) {
      const copy = all[i].cloneNode(true); copy.querySelectorAll(".cpw-answer-meta,[role='toolbar'],button,[role='button'],[aria-hidden='true']").forEach((x) => x.remove());
      const text = (copy.innerText || copy.textContent || "").trim(); if (text && !transientAnswer(text)) return text;
    }
    return "";
  };
  window.__cpwBatch = {
    // この枠が Copilot の入力欄を持つか
    probe() { try { const c = active() ? findComposer() : null; return { composer: !!c, generating: !!c && isGenerating(), typing: !!c && !!composerText(c) }; } catch (e) { return null; } },
    // ペインを開くボタン（閉じているとき、ブック側の枠にある）を押す。押したら true
    openPane() {
      try {
        if (active() && findComposer()) return "already";
        let b = document.getElementById("CopilotDAB");
        if (!b || !shown(b)) {
          b = [...document.querySelectorAll("button,[role='button']")].find((x) => shown(x) && !inUi(x) && !/sessionPane/.test(x.id || "") &&
            /^(Copilot( とチャット| Chat)?|Copilot を開く|Open Copilot)$/i.test((x.getAttribute("aria-label") || x.textContent || "").trim()));
        }
        if (b) { b.click(); return "clicked"; }
        return "";
      } catch (e) { return ""; }
    },
    // 送信して、応答が終わるまで見守る(結果は state() で読む)
    async start(arg) {
      const text = typeof arg === "string" ? arg : (arg && arg.text) || "", images = (arg && arg.images) || [];
      const my = ++batch.token;
      batch.st = { phase: "sending", error: "", answer: "", artifacts: [] };
      try {
        const r = await sendText(text, images);
        if (my !== batch.token) return;
        if (r === "noimage") { batch.st = { phase: "error", error: "画像を添付できませんでした(" + lastAttachInfo + ")", answer: "" }; return; }
        if (r === "typing") { batch.st = { phase: "error", error: "入力欄に書きかけの文字があります", answer: "" }; return; }
        if (r !== "ok") { batch.st = { phase: "error", error: "送信できませんでした(" + r + ")", answer: "" }; return; }
        batch.st.phase = "waiting";
        const t0 = Date.now(); let seen = false, idleSince = 0;
        while (my === batch.token && Date.now() - t0 < 15 * 60 * 1000) {
          await sleep(1000);
          if (isGenerating()) { seen = true; idleSince = 0; continue; }
          if (!idleSince) idleSince = Date.now();
          // 応答が始まる前に待ちすぎない(20秒)。始まった後は、止まって3秒たてば完了
          // 生成表示が消えても、処理中カードだけなら完了にしない。実際の最終回答を確認してから終える。
          const finalAnswer = lastAnswer();
          if (finalAnswer && ((seen && Date.now() - idleSince > 3000) || (!seen && Date.now() - t0 > 20000))) break;
        }
        if (my !== batch.token) return;
        const timedOut = Date.now() - t0 >= 15 * 60 * 1000;
        let artifacts = [];
        if (!timedOut && typeof globalThis.__cpwBatchArtifacts === "function") { try { artifacts = await globalThis.__cpwBatchArtifacts(); } catch (_) {} }
        batch.st = { phase: timedOut ? "error" : "done", error: timedOut ? "15分以内に終わりませんでした" : "", answer: lastAnswer(), artifacts };
      } catch (e) { batch.st = { phase: "error", error: String(e && e.message || e), answer: "" }; }
    },
    state() { return batch.st; },
    // 画像は本文の完了表示より少し遅れて回答カードへ入ることがある。
    // 2モデル比較の background 側が、完了後に現在の成果物だけを再確認するための読み取り専用経路。
    async artifacts() {
      if (typeof globalThis.__cpwBatchArtifacts !== "function") return [];
      try { return await globalThis.__cpwBatchArtifacts(); } catch (_) { return []; }
    },
    async prepareArtifacts(arg) {
      if (typeof globalThis.__cpwPrepareBatchArtifacts === "function") {
        try { return await globalThis.__cpwPrepareBatchArtifacts(arg || {}); } catch (_) {}
      }
      const artifacts = typeof globalThis.__cpwBatchArtifacts === "function" ? await globalThis.__cpwBatchArtifacts().catch(() => []) : [];
      const images = artifacts.filter((x) => x && x.kind === "image");
      return { artifacts, diagnostic: { stage: images.length ? "image-detected-body-unavailable" : "image-not-detected", hidden: document.hidden, detectedImages: images.length, embeddedImages: 0, unavailableImages: images.length } };
    },
    cancel() { batch.token++; batch.st = { phase: "idle", error: "", answer: "", artifacts: [] }; }
  };
  window.__cpwQueueApi = {
    version: QUEUE_VERSION,
    replay(payload) {
      const p = payload || {}, items = Array.isArray(p.items) ? p.items : [];
      const texts = items.map((x) => String(x && (x.prompt || x.text) || "").slice(0, 50000)).filter((x) => x.trim());
      if (!texts.length) return { ok: false, error: "復元できるプロンプトがありません" };
      queuePolicy = validPolicy(p.confirmationPolicy);
      queueContinueOnCancel = p.continueOnCancel === true;
      enqueue(texts, false, texts.map(() => []), { kind: p.kind === "chain" ? "chain" : "queue", name: String(p.name || "再現パック"), variables: p.variables || {}, policy: queuePolicy, continueOnCancel: queueContinueOnCancel });
      paused = true; waitUserSend = false; panelOpen = true;
      setStatus("再現パックから実行条件を復元しました。内容を確認して「▶ 再開」を押してください。同じ回答になるとは限りません。"); render({ focus: true });
      return { ok: true, count: texts.length };
    },
    draftChain(draft) {
      const d = draft || {}, steps = (Array.isArray(d.steps) ? d.steps : []).map((x) => String(x || "").slice(0, 50000)).filter((x) => x.trim());
      if (!steps.length) return { ok: false, error: "手順がありません" };
      chView = editState(null, { name: String(d.name || "").slice(0, 200), steps, imgs: steps.map(() => []), tagsText: Array.isArray(d.tags) ? d.tags.join(", ") : "",
        confirmationPolicy: validPolicy(d.confirmationPolicy), continueOnCancel: d.continueOnCancel === true });
      renderChains(); return { ok: true };
    },
    pause(reason) { paused = true; setStatus(reason || "手動確認のため一時停止しました"); runEvent("stop", { runId: queueRun && queueRun.id, reason: reason || "manual-confirmation" }); render(); },
    confirmation(decision, info) {
      runEvent("confirmation", { runId: queueRun && queueRun.id, decision, reason: info && info.reason || "", card: info && info.card || null, prompt: info && info.prompt || "" });
      if (decision === "manual") { paused = true; setStatus("確認カードを手動で確認してください"); render(); return; }
      if (decision === "cancel") {
        paused = true; setStatus("確認カードをキャンセルしました（成功扱いではありません）");
        if (!(queueRun && queueRun.continueOnCancel)) { queue = []; finishQueueRun("cancelled", info && info.reason || "confirmation-cancelled"); }
        render();
      }
    },
    context() { return { running: !!queueRun, run: queueRun ? { ...queueRun } : null, queue: queue.map((x) => ({ id: x.id, text: x.text, attachments: attachmentMeta(x.images || []) })), paused }; }
  };
  function clickProbe(el) {
    if (!el || !shown(el)) return null;
    const r = el.getBoundingClientRect(), x = Math.max(0, Math.min(innerWidth - 1, r.left + r.width / 2)), y = Math.max(0, Math.min(innerHeight - 1, r.top + r.height / 2));
    const stack = document.elementsFromPoint(x, y).filter((n) => n && n.nodeType === 1).slice(0, 6);
    const top = stack.find((n) => getComputedStyle(n).pointerEvents !== "none") || null;
    const brief = (n) => n ? { tag: n.tagName, id: n.id || null, cls: String(n.className || "").slice(0, 100), role: n.getAttribute("role"), label: labelOf(n).trim().slice(0, 80) } : null;
    return { point: [Math.round(x), Math.round(y)], target: brief(el), top: brief(top), targetReceivesPoint: !!(top && (top === el || el.contains(top))), stack: stack.map(brief) };
  }
  function oneNoteMenuButton() {
    const candidates = [...document.querySelectorAll("button,[role='button']")].filter(shown);
    const named = candidates.find((b) => /ナビゲーション|navigation|ハンバーガー|チャット履歴|chat history/i.test(labelOf(b)));
    if (named) return named;
    // ラベルが空の版は、上端・左端にある aria-expanded 付きの小型ボタンだけを
    // 診断候補にする。自動クリックやホスト DOM の変更はしない。
    return candidates.filter((b) => b.hasAttribute("aria-expanded")).sort((a, b) => {
      const x = a.getBoundingClientRect(), y = b.getBoundingClientRect(); return x.top - y.top || x.left - y.left;
    })[0] || null;
  }
  window.__cpwQueueDiag = () => {
    const c = findComposer();
    const sb = c ? sendButton(c) : null, stop = stopButton();
    const modal = visibleNativeModal();
    return {
      version: QUEUE_VERSION, active: active(), where: isChatPage() ? "chat" : isSpoCopilotPane() ? "sharepoint" : isOneNoteCopilotPane() ? "onenote" : isOfficePane() ? "office" : null, queue: queue.length, paused, waitUserSend, phase, status, chains: chains.length,
      composer: !!c, composerText: c ? composerText(c).length : null,
      sendButton: sb ? { label: labelOf(sb).trim().slice(0, 60), enabled: enabled(sb) } : null,
      stopButton: stop ? labelOf(stop).trim().slice(0, 60) : null,
      frameButtons: c ? composerFrame(c).btns.slice(0, 10).map((b) => labelOf(b).trim().slice(0, 40)) : null,
      placement: lastPlacement, capsuleVisibility: lastCapsuleVisibility, theme: queueThemeDiag,
      clickTargets: isOneNoteCopilotPane() ? { composer: clickProbe(c), menu: clickProbe(oneNoteMenuButton()) } : null,
      nativeModal: { open: nativeModalShown, root: document.documentElement.hasAttribute("data-cpw-native-modal"),
        candidate: modal ? { tag: modal.tagName, role: modal.getAttribute("role"), cls: String(modal.className || "").slice(0, 120), rect: modalViewportRect(modal) } : null },
      zip: { extractor: globalThis.cpwZip && globalThis.cpwZip.version || null, busy: zipBusy, mode: zipBusyMode,
        toolPill: !!(zipEl && zipEl.isConnected), modeDialog: !!document.getElementById("cpw-zipmodedlg"), excel: batchHostProduct() === "excel", batchProduct: batchHostProduct() }
    };
  };
})();
