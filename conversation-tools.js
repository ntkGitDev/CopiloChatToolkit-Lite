// 会話の便利機能：右側の目次（クリックで移動）・先頭への移動・ミニマップ・星・
// 文字数の表示・応答ごとの Markdown コピー・会話全体の Markdown 書き出し
// Web 版 Copilot Chat の画面と、Excel・Word・PowerPoint・OneNote の Copilot の画面で動く。
(() => {
  if (window.__cpwToolsLoaded) return;
  window.__cpwToolsLoaded = true;
  const TOOLS_VERSION = "2.16.9";

  const T_DEF = { nav: true, count: true, composerCount: true, copyMd: true, minimap: true, fontScale: 100 };
  let T = { ...T_DEF };
  let enterAll = null;   // cpwSettings（Enter キーの動きを入力欄に表示するため）
  const nativePasteBusy = () => Number(globalThis.__cpwNativePasteUntil || 0) > performance.now();
  chrome.storage.sync.get(null, (v) => { enterAll = v; schedulePos(); });
  function enterNewline() {
    try { const p = settingsProduct(); const eff = cpwEffective(cpwNormalize(enterAll || {}), p); return !!eff.enterNewline; } catch (_) { return false; }
  }
  chrome.storage.sync.get({ cpwTools: T_DEF }, (v) => { T = { ...T_DEF, ...(v.cpwTools || {}) }; schedule(); });

  // 星（会話ごとに保存）とミニマップの開閉
  let stars = {};
  let mapState = { open: false, heads: false, starOnly: false };
  chrome.storage.local.get({ cpwStars: {}, cpwMapState: mapState }, (v) => {
    stars = v.cpwStars || {}; mapState = { ...mapState, ...(v.cpwMapState || {}) }; schedule();
  });
  chrome.storage.onChanged.addListener((ch, area) => {
    if (area === "sync" && ch.cpwTools) { T = { ...T_DEF, ...(ch.cpwTools.newValue || {}) }; schedule(); schedulePos(); }
    if (area === "sync" && ch.cpwSettings) { enterAll = { ...(enterAll || {}), cpwSettings: ch.cpwSettings.newValue }; schedulePos(); }
    if (area === "local" && ch.cpwStars) { stars = ch.cpwStars.newValue || {}; applyStars(); renderMap(true); schedulePos(); }
  });
  // 機能のオン・オフ（応答時間の合計など）が変わったら、表示を作り直す
  try { if (globalThis.cpwFeatures) globalThis.cpwFeatures.subscribe(() => { try { schedule(); schedulePos(); } catch (_) {} }); } catch (_) {}
  const saveMapState = () => chrome.storage.local.set({ cpwMapState: { open: mapState.open, heads: mapState.heads, starOnly: mapState.starOnly } });

  // ---- どの画面で動かすか ----
  const teamsContext = () => { try { return typeof cpwTeamsCopilotContext === "function" ? cpwTeamsCopilotContext() : null; } catch (_) { return null; } };
  const inTeamsFrame = () => { try { return typeof cpwInsideTeamsFrame === "function" && cpwInsideTeamsFrame(); } catch (_) { return false; } };
  const teamsCompact = () => teamsContext()?.mode === "B";
  const scopeRoot = () => { const c = teamsContext(); return c ? (c.root || c.feed || c.frame) : document; };
  const isChatPage = () => { try { return !!teamsContext() || (typeof cpwChatFromUrl === "function" && cpwChatFromUrl(location.href)); } catch (_) { return false; } };
  function isOneNoteCopilotPane() {
    try {
      if (inTeamsFrame()) return false;
      const u = new URL(location.href);
      const dedicated = /(^|\.)resources\.office\.net$/i.test(u.hostname) && /\/index_onenotejs\.html$/i.test(u.pathname);
      const hostFrame = /(^|[.-])onenote\.officeapps\.live\.com$/i.test(u.hostname) && /\/o\/onenoteframe\.aspx$/i.test(u.pathname);
      if (!dedicated && !hostFrame) return false;
      return !!document.querySelector("#m365-chat-editor-target-element[role='textbox']")
        && !!document.querySelector(".fai-CopilotMessage,[id^='m365-copilot-message-'],[data-testid='markdown-reply']");
    } catch (_) { return false; }
  }
  // SharePoint・OneDrive の Copilot（/_layouts/15/chat.aspx の中）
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
  // Copilot ノートブック(ワークスペース)の画面か(URL が /workspaces/ や /notebooks/ のとき)。Copilot Chat・Office の Copilot は false
  const pageIsWorkspace = () => { try { return typeof cpwPageKindFromUrl === "function" && cpwPageKindFromUrl(location.href) === "workspace"; } catch (_) { return false; } };

  // 末尾の数個の文字が「日付＋時刻」だけでできているとき、それを取り除く(本文の最初の文字は必ず残す)。日付の書式は、月・日・/ のどれかを含み、時刻(1:21 など)で終わるもの
  const TS_TAIL = /^[\s\d年月日\/\-.,，:：]*\d{1,2}[:：]\d{2}(?:[:：]\d{2})?\s*(?:[AaPp][Mm]|午前|午後)?\s*$/;
  function dropTimestampTail(nodes) {
    for (let k = Math.min(6, nodes.length - 1); k >= 1; k--) { // 長い範囲から照合する(日時が複数の文字列に分かれていても、全部取り除く)
      const tail = nodes.slice(-k).map((n) => n.nodeValue).join("");
      if (/[月日\/]/.test(tail) && TS_TAIL.test(tail)) return nodes.slice(0, -k);
    }
    return nodes;
  }
  function officeName() {
    try {
      const ao = location.ancestorOrigins;
      for (let i = 0; ao && i < ao.length; i++) {
        const h = new URL(ao[i]).hostname;
        if (/excel/i.test(h)) return "Excel";
        if (/word/i.test(h)) return "Word";
        if (/powerpoint/i.test(h)) return "PowerPoint";
        if (/onenote/i.test(h)) return "OneNote";
      }
    } catch (_) {}
    if (isOneNoteCopilotPane()) return "OneNote";
    if (isSpoCopilotPane()) return /-my\.sharepoint\.com$/i.test(location.hostname) ? "OneDrive" : "SharePoint";
    return "Office";
  }
  // Enter キーの設定を読むときの製品名
  function settingsProduct() {
    if (isSpoCopilotPane()) return "sharepoint";
    if (isChatPage()) return "chat";
    return { Excel: "excel", Word: "word", PowerPoint: "powerpoint", OneNote: "onenote", SharePoint: "sharepoint", OneDrive: "sharepoint" }[officeName()] || null;
  }

  // ---- 会話の中身を集める ----
  const RESP_SEL = ".fai-CopilotMessage,[id^='m365-copilot-message-'],[role='article'].copilot-message[data-automation-id='copilot-message-answer']";
  const CONTENT_SEL = "[class*='CopilotMessage__content'],[data-copilot-response-body='true'],[data-testid='markdown-reply']";
  const MINE_SEL = "#cpw-layer,#cpw-rail,#cpw-tip,#cpw-map,#cpw-histbadge,#cpw-pop,#cpw-draft,#cpw-spopins,.cpw-spopin,.cpw-sphandle,.cpw-answer-meta,.cpw-local-prompt-count,.cpw-local-md";
  const SKIP_SEL = "[role='toolbar'],button,[role='button'],svg,style,script,noscript,.fai-ReferenceList,.fai-Timestamp,[class*='Timestamp'],time,[data-testid*='timestamp' i],[class*='accessibleHeading'],[class*='cpw-'],[id^='cpw-']";
  const shownEl = (el) => { const r = el.getBoundingClientRect(); return r.width > 0 && r.height > 0; };

  function topLevel(list) { return list.filter((el) => !list.some((o) => o !== el && o.contains(el))); }
  function findResponses() {
    const root = scopeRoot();
    let r = topLevel([...root.querySelectorAll(RESP_SEL)]).filter(shownEl);
    if (!r.length) r = topLevel([...root.querySelectorAll(CONTENT_SEL)]).filter(shownEl);
    return r;
  }
  function lca(nodes) {
    let a = nodes[0];
    while (a && !nodes.every((n) => a.contains(n))) a = a.parentElement;
    return a;
  }
  function findList(resps) {
    if (!resps.length) return null;
    const root = scopeRoot();
    const transcript = root.querySelector("[role='feed'][data-automation-id='chat-view-transcript'],[role='feed'][aria-label='チャットの会話'].fui-Virtualizer-Scroll-View-Dynamic__container");
    if (transcript && resps.every((r) => transcript.contains(r))) return transcript;
    let list = resps.length > 1 ? lca(resps) : resps[0].parentElement;
    while (list && list.matches && list.matches(RESP_SEL)) list = list.parentElement;
    if (resps.length === 1) {
      while (list && list !== document.body && [...list.children].filter(shownEl).length < 2) list = list.parentElement;
    }
    return list;
  }
  function textNodesOf(root, excludes) {
    const out = [];
    const w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
    let n;
    while ((n = w.nextNode())) {
      if (!n.nodeValue.trim()) continue;
      const p = n.parentElement;
      if (!p || p.closest(SKIP_SEL)) continue;
      if (excludes.some((e) => e.contains(n))) continue;
      if (!rendered(n)) continue;
      out.push(n);
    }
    return out;
  }
  // 画面に実際に描かれている文字だけを数える（読み上げ用の隠れた写しなどを数えないため）
  function rendered(n) {
    const p = n.parentElement;
    if (!p) return false;
    const hidden = p.closest("[aria-hidden='true'],[hidden],template");
    if (hidden) {
      // OneNote の実回答は、画面に描画された div[data-testid="markdown-reply"] 自身へ
      // aria-hidden="true" が付く版がある。一般の aria-hidden は従来どおり除外し、
      // この実要素自身だけを、寸法と表示状態を確認して読み取る。
      const reply = p.closest("[data-testid='markdown-reply']");
      if (!reply || hidden !== reply || !reply.closest(RESP_SEL)) return false;
      const rr = reply.getBoundingClientRect(), rcs = getComputedStyle(reply);
      if (rr.width <= 0 || rr.height <= 0 || rcs.display === "none" || rcs.visibility === "hidden") return false;
    }
    const rg = document.createRange();
    rg.selectNodeContents(n);
    if (rg.getClientRects().length) return true;
    // 折りたたまれて隠れている部分は、箱の外にはみ出しているだけなので数える
    const cs = getComputedStyle(p);
    return cs.display !== "none" && cs.visibility !== "hidden" && p.offsetParent !== null;
  }
  function visibleText(root) {
    const parts = [];
    const w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
    let n;
    while ((n = w.nextNode())) if (n.nodeValue && rendered(n)) parts.push(n.nodeValue);
    return parts.join("");
  }
  const countChars = (s) => [...(s || "").replace(/[\s\p{Cf}]/gu, "")].length;
  const oneLine = (s) => (s || "").replace(/\s+/g, " ").trim();

  // ---- 仮想化された会話の、安定した識別子と順序 ----
  // Copilot Chat は、画面外のメッセージを DOM から外して同じ表示枠を使い回す。
  // data-rendered-index や要素の id はそのたびに変わるため使わない。
  // 一度読み込んだプロンプトは data-virtualizer-key で記録し、会話内の順番は
  // data-message-index / data-virtualizer-index / aria-posinset の順で確定する。
  let loadedScope = "";
  const loadedPrompts = new Map();

  function scopeKey() {
    return `${location.origin}${location.pathname}${location.search}`;
  }
  function resetLoadedIfNeeded() {
    const k = scopeKey();
    if (k === loadedScope) return;
    loadedScope = k;
    loadedPrompts.clear();
    navTargets = [];
    if (ticksBox) delete ticksBox.dataset.sig;
    if (mapList) delete mapList.dataset.sig;
  }
  function intAttr(el, name) {
    if (!el) return null;
    const v = Number(el.getAttribute(name));
    return Number.isFinite(v) ? v : null;
  }
  function closestAttr(start, name, stop) {
    for (let el = start; el && el !== stop && el !== document.body; el = el.parentElement) {
      if (el.nodeType === 1 && el.hasAttribute(name)) return el;
    }
    return null;
  }
  function stableMeta(e) {
    const start = e.first && e.first.parentElement ? e.first.parentElement : e.el;
    const virtual = closestAttr(start, "data-virtualizer-key", null)
      || (e.el && e.el.matches && e.el.matches("[data-virtualizer-key]") ? e.el : null);
    if (!virtual) return null;
    const key = virtual.getAttribute("data-virtualizer-key");
    if (!key) return null;
    const message = closestAttr(start, "data-message-index", virtual.parentElement)
      || virtual.querySelector("[data-message-index]");
    const article = closestAttr(start, "aria-posinset", virtual.parentElement)
      || virtual.querySelector("[aria-posinset]");
    return {
      key,
      messageIndex: intAttr(message, "data-message-index"),
      virtualizerIndex: intAttr(virtual, "data-virtualizer-index"),
      ariaPos: intAttr(article, "aria-posinset"),
      ariaSize: intAttr(article, "aria-setsize")
    };
  }
  function orderValue(x) {
    if (Number.isFinite(x.messageIndex)) return x.messageIndex;
    if (Number.isFinite(x.virtualizerIndex)) return x.virtualizerIndex;
    if (Number.isFinite(x.ariaPos)) return x.ariaPos;
    return Number.MAX_SAFE_INTEGER;
  }
  function comparePromptOrder(a, b) {
    const d = orderValue(a) - orderValue(b);
    if (d) return d;
    const av = Number.isFinite(a.virtualizerIndex) ? a.virtualizerIndex : Number.MAX_SAFE_INTEGER;
    const bv = Number.isFinite(b.virtualizerIndex) ? b.virtualizerIndex : Number.MAX_SAFE_INTEGER;
    if (av !== bv) return av - bv;
    const ap = Number.isFinite(a.ariaPos) ? a.ariaPos : Number.MAX_SAFE_INTEGER;
    const bp = Number.isFinite(b.ariaPos) ? b.ariaPos : Number.MAX_SAFE_INTEGER;
    return ap !== bp ? ap - bp : a.key.localeCompare(b.key);
  }
  function accumulatedTargets() {
    return [...loadedPrompts.values()].sort(comparePromptOrder);
  }

  let entries = [];
  let listEl = null;
  // 拡張機能画面の開閉でも位置を再計算する。拡張機能自身の画面は host の重ね画面とは
  // 扱わず、目次・ミニマップ・書き出し・Enter 表示・文字数・全体集計を残す。
  window.addEventListener("cpw-extension-foreground", (ev) => {
    try { syncLocalTurnTools(); } catch (_) {}
    schedulePos();
  });
  function collect() {
    resetLoadedIfNeeded();
    const resps = findResponses();
    listEl = findList(resps);
    const out = [];
    if (!listEl) { entries = out; return; }
    for (const turn of [...listEl.children]) {
      if (!shownEl(turn) || turn.closest(SKIP_SEL)) continue;
      // トップ画面の挨拶・見出しとテンプレート群は、利用者の発言ではない。
      if (turn.matches("[data-cpw-greeting],[data-cpw-template-group]") || turn.querySelector("[data-cpw-greeting],[data-cpw-template-group]")) continue;
      if (!turn.querySelector(RESP_SEL + "," + CONTENT_SEL) && turn.querySelectorAll(".fai-PromptStarter,[class*='PromptStarter']").length >= 2) continue;
      const inResp = turn.matches(RESP_SEL) || turn.matches(CONTENT_SEL) ? [turn]
        : topLevel([...turn.querySelectorAll(RESP_SEL)]).length ? topLevel([...turn.querySelectorAll(RESP_SEL)])
        : topLevel([...turn.querySelectorAll(CONTENT_SEL)]);
      let userNodes = textNodesOf(turn, inResp);
      // Copilot ノートブック(ワークスペース)だけの補正:プロンプトの後ろに付く日時の表示(例「23 11 月, 1:21」)を、文字数に含めない
      if (pageIsWorkspace()) userNodes = dropTimestampTail(userNodes);
      if (userNodes.length) {
        const text = userNodes.map((n) => n.nodeValue).join("");
        out.push({ role: "user", el: turn, text, count: countChars(text), first: userNodes[0], last: userNodes[userNodes.length - 1], excludes: inResp });
      }
      for (const r of inResp) {
        const content = r.matches(CONTENT_SEL) ? r : (r.querySelector(CONTENT_SEL) || r);
        const t = textNodesOf(content, []).map((n) => n.nodeValue).join("");
        // 推論や処理中カードだけのまとまりは、同じターンの最終回答とは別なので数えない。
        // 画像生成では「イメージを作成しています」、コード実行では「コーディングと実行」が
        // 一時的に回答らしい箱へ入るため、これらだけを最終回答として比較へ渡さない。
        const progressLines = String(content.innerText || content.textContent || "").split(/[\r\n]+/).map(oneLine).filter(Boolean);
        const progressOnly = progressLines.length > 0 && progressLines.every((line) => /^(?:一連のステップを処理しています|推論が\s*\d+\s*ステップ|イメージを作成しています|画像を生成しています|コーディングと実行|processing (?:a )?(?:series of )?steps|reasoning|creating (?:an? )?image|coding and execution)[…。\s]*$/i.test(line));
        if (progressOnly || (inResp.length > 1 && ((!countChars(t)) || (parseReasoning(t) && countChars(t) < 120)))) continue;
        out.push({ role: "assistant", el: r, content, text: t, count: countChars(t) });
      }
    }
    // Copilot Chat の新しい仮想化 DOM では、質問の吹き出しと回答が listEl の
    // 別階層に置かれ、回答から求めた listEl.children だけでは質問を拾えないことがある。
    // theme.js の保守的なバックアップ印を、回答や既存の質問と重ならない場合だけ利用する。
    // これにより比較用タブでも質問と最終回答の対応を保つが、印から本文を推測はしない。
    const existingUsers = out.filter((x) => x.role === "user");
    const markedUsers = topLevel([...scopeRoot().querySelectorAll("[data-cpw-turn='user']")]).filter((el) => shownEl(el)
      && !el.closest(MINE_SEL + "," + RESP_SEL + "," + CONTENT_SEL)
      && !existingUsers.some((x) => x.el === el || x.el.contains(el) || el.contains(x.el)));
    for (const el of markedUsers) {
      const nodes = textNodesOf(el, []); if (!nodes.length) continue;
      const text = nodes.map((n) => n.nodeValue).join("");
      if (!countChars(text)) continue;
      out.push({ role: "user", el, text, count: countChars(text), first: nodes[0], last: nodes[nodes.length - 1], excludes: [] });
    }
    out.sort((a, b) => a.el === b.el ? 0 : (a.el.compareDocumentPosition(b.el) & Node.DOCUMENT_POSITION_FOLLOWING ? -1 : 1));
    // 前回の DOM 要素は仮想化によって切断済みかもしれないため、現在表示中の参照だけを張り直す。
    loadedPrompts.forEach((r) => { r.live = null; r.el = null; });
    const seen = {};
    for (const e of out) {
      if (e.role !== "user") continue;
      const meta = stableMeta(e);
      if (meta) {
        e.stableKey = meta.key;
        e.messageIndex = meta.messageIndex;
        e.virtualizerIndex = meta.virtualizerIndex;
        e.ariaPos = meta.ariaPos;
        e.ariaSize = meta.ariaSize;
        e.skey = "vk:" + meta.key;
        const old = loadedPrompts.get(meta.key);
        const rec = old || { role: "user", key: meta.key, skey: e.skey };
        Object.assign(rec, meta, {
          role: "user", skey: e.skey, text: e.text, count: e.count,
          live: e, el: e.el, first: e.first, last: e.last, excludes: e.excludes
        });
        loadedPrompts.set(meta.key, rec);
      } else {
        // Office など安定属性のない画面では、従来どおり現在の DOM 内だけを扱う。
        // この値は星の保存用で、蓄積目次の識別・並べ替えには使わない。
        const base = oneLine(e.text).slice(0, 60);
        seen[base] = (seen[base] || 0) + 1;
        e.skey = base + "#" + seen[base];
      }
    }
    entries = out;
    // 見た目のテーマ(theme.js)が、発言と回答の領域を塗り分けられるように、印だけを付ける(表示は変えない)
    try {
      for (const e of out) {
        const mark = e.role === "user" ? "user" : "assistant";
        const el = e.role === "user" ? userArea(e) : e.el;
        if (el && el.getAttribute("data-cpw-turn") !== mark) el.setAttribute("data-cpw-turn", mark);
      }
    } catch (_) {}
  }
  // 発言の領域:発言の文字を含み、背景のある、いちばん内側の箱。背景のある箱がなければ、文字の外側で、「発言の行」の直下の箱
  // (回答や、ほかの発言を含むところまでは広げない)
  function userArea(e) {
    const inResp = (n) => (e.excludes || []).some((r) => r.contains(n) || n.contains(r));
    let fallback = null;
    for (let p = e.first && e.first.parentElement; p; p = p.parentElement) {
      if (inResp(p)) break;                       // 回答を含む箱に達したら、そこより外には出ない
      fallback = p;
      const bg = getComputedStyle(p).backgroundColor;
      if (bg && !/rgba\(.*,\s*0\)$/.test(bg) && bg !== "transparent") return p;
      if (p === e.el) break;
    }
    // 背景がない発言:文字を含む、いちばん外側の箱(回答や、1つの発言の行に収まる範囲)
    return fallback && fallback !== e.el ? fallback : (e.first && e.first.parentElement);
  }

  // ---- 見えている範囲の計算 ----
  // 折りたたまれたプロンプトのように、はみ出た部分が隠れている箱の「見えている四角」を返す
  function inter(a, b) {
    return { left: Math.max(a.left, b.left), top: Math.max(a.top, b.top), right: Math.min(a.right, b.right), bottom: Math.min(a.bottom, b.bottom) };
  }
  function promptBox(e) {
    const rg = document.createRange();
    try { rg.setStartBefore(e.first); rg.setEndAfter(e.last); } catch (_) { return null; }
    const tr = rg.getBoundingClientRect();
    // line-clamp、長文の折りたたみ、仮想化直後は Range が 0x0 を返すことがある。
    // その場合は、実際に確認できた利用者発言の箱を使う。文字列は DOM にある本文だけを数え、
    // 取得できない全文を推測して位置や文字数を作らない。
    const area = userArea(e), ar = area && area.getBoundingClientRect();
    const base = tr.width > 0 && tr.height > 0 ? tr : (ar && ar.width > 0 && ar.height > 0 ? ar : null);
    if (!base) return null;
    let box = { left: base.left, top: base.top, right: base.right, bottom: base.bottom };
    let bubble = null;
    for (let p = e.first.parentElement; p && p !== e.el.parentElement; p = p.parentElement) {
      const cs = getComputedStyle(p);
      if (cs.overflowY !== "visible" || cs.overflowX !== "visible") {
        const r = p.getBoundingClientRect();
        if (r.width && r.height) { box = inter(box, r); bubble = r; }
      }
    }
    // 吹き出しの枠（背景の付いた箱）
    if (!bubble) {
      for (let p = e.first.parentElement; p && p !== e.el; p = p.parentElement) {
        const bg = getComputedStyle(p).backgroundColor;
        if (bg && !/rgba\(.*,\s*0\)$/.test(bg) && bg !== "transparent") { bubble = p.getBoundingClientRect(); break; }
      }
    }
    return { text: box, bubble: bubble || (ar && ar.width ? ar : box), clipped: tr.height > 0 ? tr.bottom > box.bottom + 2 : !!(area && area.scrollHeight > area.clientHeight + 2), rangeFallback: !(tr.width > 0 && tr.height > 0) };
  }

  // ---- 星 ----
  function convKey() {
    if (isChatPage()) return "chat:" + location.pathname;
    const first = entries.find((e) => e.role === "user");
    return "office:" + officeName() + ":" + (first ? oneLine(first.text).slice(0, 60) : "");
  }
  const starList = () => stars[convKey()] || [];
  const isStarred = (e) => !!(e && e.skey && starList().includes(e.skey));
  function toggleStar(e) {
    if (!e || !e.skey) return;
    const k = convKey();
    const list = new Set(stars[k] || []);
    if (list.has(e.skey)) list.delete(e.skey); else list.add(e.skey);
    if (list.size) stars[k] = [...list]; else delete stars[k];
    chrome.storage.local.set({ cpwStars: stars });
    applyStars(); renderMap(true); schedulePos();
  }

  // ---- スクロールと入力欄 ----
  function findScroller() {
    for (let el = listEl; el && el !== document.documentElement; el = el.parentElement) {
      const cs = getComputedStyle(el);
      if (/(auto|scroll|overlay)/.test(cs.overflowY) && el.scrollHeight > el.clientHeight + 4) return el;
    }
    return document.scrollingElement || document.documentElement;
  }
  function scrollerRect() {
    const sc = findScroller();
    if (sc === document.scrollingElement || sc === document.documentElement) return { left: 0, top: 0, right: document.documentElement.clientWidth, bottom: window.innerHeight };
    const r = sc.getBoundingClientRect();
    return { left: r.left, top: r.top, right: r.right, bottom: r.bottom };
  }
  function findComposer() {
    const teams = teamsContext();
    if (teams) return shownEl(teams.composer) ? teams.composer : null;
    try { if (typeof cpwTeamsTopPage === "function" && cpwTeamsTopPage()) return null; } catch (_) {}
    const exact = document.querySelector("[data-cluster='chat-input.root'] [data-cluster='chat-input.editor'] [contenteditable='true'][role='textbox']");
    if (exact && shownEl(exact)) return exact;
    // OneNote の常設 Copilot ペイン自体が role=dialog の版でも、既知の入力欄は有効。
    // 一般走査の dialog 除外より先に、実構造の id で確定する。
    const oneNote = document.querySelector("#m365-chat-editor-target-element[contenteditable='true'][role='textbox']");
    if (oneNote && shownEl(oneNote)) return oneNote;
    let best = null, y = -1;
    for (const el of document.querySelectorAll("[contenteditable='true'],textarea")) {
      if (el.closest("[role='dialog'],[class*='cpw-'],[id^='cpw-']") || !shownEl(el)) continue;
      const r = el.getBoundingClientRect();
      if (r.width < 150) continue;
      if (r.bottom > y) { best = el; y = r.bottom; }
    }
    return best;
  }
  // 入力欄の枠（送信ボタンまで含む箱）
  // 長い文で、文字を打つ部分そのものがスクロールしているときは、画面に見えている高さで比べる
  function composerFrame(ed) {
    const teams = teamsContext();
    if (teams && ed === teams.composer) return { box: teams.frame.getBoundingClientRect(), btns: [...teams.frame.querySelectorAll("button,[role='button']")].filter(shownEl) };
    const er = ed.getBoundingClientRect();
    const exact = ed.closest("[data-cluster='chat-input.root']");
    if (exact) return { box: exact.getBoundingClientRect(), btns: [...exact.querySelectorAll("button,[role='button']")].filter(shownEl) };
    let vis = er.height;
    for (let p = ed.parentElement, i = 0; p && i < 6; p = p.parentElement, i++) {
      if (/(auto|scroll|hidden|clip)/.test(getComputedStyle(p).overflowY)) { const pr = p.getBoundingClientRect(); vis = Math.max(0, Math.min(er.bottom, pr.bottom) - Math.max(er.top, pr.top)); break; }
    }
    for (let p = ed.parentElement, i = 0; p && i < 10; p = p.parentElement, i++) {
      const btns = [...p.querySelectorAll("button,[role='button']")].filter(shownEl);
      const r = p.getBoundingClientRect();
      if (btns.length && r.width >= er.width && r.height > vis + 8 && r.top > -4 && r.height < window.innerHeight) return { box: r, btns };
    }
    return { box: er, btns: [] };
  }
  // 会話の本文の右端（目次はこのすぐ右に置く）
  function contentRight() {
    let right = 0;
    for (const e of entries) {
      const el = e.role === "assistant" ? e.content : null;
      if (el && el.isConnected) right = Math.max(right, el.getBoundingClientRect().right);
      else if (e.role === "user") { const b = promptBox(e); if (b) right = Math.max(right, b.bubble.right); }
    }
    return right;
  }
  function pageBg(textColor) {
    for (let el = listEl; el && el.nodeType === 1; el = el.parentElement) {
      const c = getComputedStyle(el).backgroundColor;
      const m = c && c.match(/rgba?\(([^)]+)\)/);
      if (m) { const v = m[1].split(/[ ,\/]+/).filter(Boolean).map(Number); if (v.length < 4 || v[3] >= 0.95) return c; }
    }
    const m = (textColor || "").match(/\d+/g);
    const light = m && (Number(m[0]) + Number(m[1]) + Number(m[2])) / 3 > 128;
    return light ? "#292929" : "#ffffff";
  }

  // ---- 見た目 ----
  function css() {
    if (document.getElementById("cpw-tools-style")) return;
    const st = document.createElement("style");
    st.id = "cpw-tools-style";
    st.textContent = `
      #cpw-layer{ position:fixed; inset:0; pointer-events:none; z-index:2147483000; }
      #cpw-layer .cpw-cnt{ position:fixed; font:11px/1.4 "Segoe UI","Yu Gothic UI",sans-serif; opacity:.6; white-space:nowrap; }
      #cpw-layer .cpw-cnt.cpw-prompt-count{ opacity:.92; padding:1px 6px; border:1px solid rgba(127,127,127,.42); border-radius:10px;
        background:Canvas; color:CanvasText; box-shadow:0 1px 4px rgba(0,0,0,.18); pointer-events:none; }
      #cpw-layer .cpw-ib{ position:fixed; pointer-events:auto; width:32px; height:32px; border:none; border-radius:4px;
        background:transparent; color:inherit; opacity:.6; cursor:pointer; padding:0; display:flex; align-items:center; justify-content:center; }
      #cpw-layer .cpw-ib:hover{ opacity:1; background:rgba(127,127,127,.18); }
      #cpw-layer .cpw-ib svg{ width:22px; height:22px; display:block; }
      #cpw-layer .cpw-enter{ position:fixed; font:600 11px/1.5 "Segoe UI","Yu Gothic UI",sans-serif; opacity:.72; white-space:nowrap;
        padding:0 6px; border-radius:6px; border:1px solid transparent; background:transparent; isolation:isolate; }
      #cpw-layer .cpw-enter::before{ content:""; position:absolute; inset:-1px; border-radius:inherit; padding:1px; pointer-events:none;
        background:var(--cpw-action-band,linear-gradient(90deg,#1f2a5c 0%,#8f1f2d 100%));
        -webkit-mask:linear-gradient(#000 0 0) content-box,linear-gradient(#000 0 0); -webkit-mask-composite:xor;
        mask:linear-gradient(#000 0 0) content-box,linear-gradient(#000 0 0); mask-composite:exclude; }
      #cpw-layer .cpw-cinfo{ position:fixed; display:flex; align-items:center; gap:8px; white-space:nowrap; border-radius:6px; }
      #cpw-layer .cpw-cinfo > *{ position:static !important; }
      #cpw-layer .cpw-cinfo.outside{ padding:1px 4px; }
      #cpw-layer .cpw-ib.done{ color:#107c41; opacity:1; }
      #cpw-layer .cpw-star{ font-size:17px; line-height:1; opacity:.35; }
      #cpw-layer .cpw-star.on{ color:#f2b400; opacity:1; }
      #cpw-rail{ position:fixed; z-index:2147483001; width:34px; display:flex; flex-direction:column; align-items:center; gap:4px;
        font:12px "Segoe UI","Yu Gothic UI",sans-serif; }
      #cpw-rail .cpw-rb{ width:32px; height:32px; border-radius:8px; border:none; background:transparent; color:inherit;
        opacity:.45; cursor:pointer; display:flex; align-items:center; justify-content:center; padding:0; flex:0 0 auto; }
      #cpw-rail .cpw-rb:hover, #cpw-rail .cpw-rb.on{ opacity:1; }
      #cpw-rail .cpw-rb:hover{ background:rgba(127,127,127,.18); }
      #cpw-rail .cpw-rb.on{ background:var(--cpw-accent-soft,rgba(15,108,189,.2)); color:var(--cpw-accent,#0f6cbd); }
      #cpw-rail .cpw-rb.busy{ opacity:1; animation:cpwSpin 1s linear infinite; }
      @keyframes cpwSpin{ to{ transform:rotate(360deg);} }
      #cpw-rail .cpw-rb svg{ width:22px; height:22px; display:block; }
      #cpw-rail .cpw-ticks{ flex:0 1 auto; min-height:0; width:26px; overflow-y:auto; overflow-x:hidden; scrollbar-width:none;
        display:flex; flex-direction:column; align-items:center; }
      #cpw-rail .cpw-ticks::-webkit-scrollbar{ display:none; }
      #cpw-rail .cpw-tick{ flex:0 0 auto; width:26px; display:flex; align-items:center; justify-content:center; cursor:pointer; user-select:none; }
      #cpw-rail .cpw-tick i{ display:block; width:12px; height:3px; border-radius:2px; background:currentColor; opacity:.35; transition:all .12s; }
      #cpw-rail .cpw-tick:hover i{ width:20px; opacity:.9; }
      #cpw-rail .cpw-tick.on i{ width:20px; opacity:1; background:var(--cpw-accent,#0f6cbd); }
      #cpw-rail .cpw-tick.busy i{ width:20px; opacity:1; background:var(--cpw-accent,#0f6cbd); animation:cpwTickBusy .7s ease-in-out infinite alternate; }
      @keyframes cpwTickBusy{ from{ transform:scaleX(.45); } to{ transform:scaleX(1); } }
      #cpw-rail .cpw-tick.asst i{ width:6px; }
      #cpw-rail .cpw-tick.star i{ width:16px; height:5px; opacity:1; background:#f2b400; }
      #cpw-rail .cpw-tick.star.on i{ width:22px; box-shadow:0 0 0 2px var(--cpw-accent,rgba(15,108,189,.8)); }
      #cpw-tip{ position:fixed; z-index:2147483003; max-width:360px; padding:6px 10px; border-radius:6px; pointer-events:none;
        background:rgba(36,36,36,.96); color:#fff; font:12px/1.5 "Segoe UI","Yu Gothic UI",sans-serif;
        box-shadow:0 2px 8px rgba(0,0,0,.3); white-space:pre-wrap; display:none; }
      #cpw-tip.cpw-total-tip{ max-width:260px; padding:5px 8px; font-size:11px; line-height:1.45; }
      #cpw-map{ position:fixed; z-index:2147483002; width:300px; display:none; flex-direction:column; box-sizing:border-box;
        border-radius:8px; border:1px solid rgba(127,127,127,.35); box-shadow:0 6px 24px rgba(0,0,0,.25);
        font:13px/1.45 "Segoe UI","Yu Gothic UI",sans-serif; overflow:hidden; }
      /* 出力一覧の前面化では浮動 UI だけを退避する。履歴内の #cpw-extra / #cpw-filter、
         #cpw-spopins、各行のピンは一覧そのものの一部なので、包括的な id 前方一致で隠さない。 */
      html[data-cpw-native-output-open="1"] :is(#cpw-layer,#cpw-rail,#cpw-tip,#cpw-map,#cpw-histbadge,#cpw-pop,#cpw-draft,#cpw-q,#cpw-qpill,#cpw-toolpill,#cpw-comparepill,#cpw-zippill,#cpw-ziptoast,#cpw-zipdlg,#cpw-zipmodedlg,#cpw-zipstructdlg,#cpw-zipselectdlg,#cpw-chains,#cpw-workflows,#cpw-blk-layer,.cpw-answer-meta,.cpw-local-prompt-count,.cpw-local-md,[id^="copilot-model-"]){
        visibility:hidden !important; pointer-events:none !important; }
      #cpw-map .cpw-mh{ display:flex; align-items:center; gap:6px; padding:8px 8px 4px 12px; font-weight:600; }
      #cpw-map .cpw-mh span{ flex:1; }
      #cpw-map .cpw-x{ border:none; background:none; color:inherit; cursor:pointer; opacity:.6; font-size:16px; line-height:1; padding:2px 6px; border-radius:4px; }
      #cpw-map .cpw-x:hover{ opacity:1; background:rgba(127,127,127,.18); }
      #cpw-map input[type=text]{ margin:4px 10px; padding:5px 8px; border-radius:6px; border:1px solid rgba(127,127,127,.5);
        background:transparent; color:inherit; font:inherit; outline:none; }
      #cpw-map input[type=text]:focus{ border-color:var(--cpw-accent,#0f6cbd); }
      #cpw-map .cpw-opts{ display:flex; gap:12px; padding:2px 12px 6px; font-size:12px; opacity:.85; }
      #cpw-map .cpw-opts label{ display:flex; align-items:center; gap:4px; cursor:pointer; }
      #cpw-map .cpw-list{ flex:1 1 auto; overflow-y:auto; padding:2px 4px 8px; border-top:1px solid rgba(127,127,127,.25); }
      #cpw-map .cpw-row{ display:flex; align-items:flex-start; gap:6px; padding:5px 6px; border-radius:6px; cursor:pointer; }
      #cpw-map .cpw-row:hover{ background:rgba(127,127,127,.15); }
      #cpw-map .cpw-row.on{ background:var(--cpw-accent-soft,rgba(15,108,189,.22)); }
      #cpw-map .cpw-row .n{ flex:0 0 auto; min-width:20px; text-align:right; opacity:.55; font-size:12px; padding-top:1px; }
      #cpw-map .cpw-row .t{ flex:1 1 auto; min-width:0; overflow:hidden; display:-webkit-box; -webkit-line-clamp:2; -webkit-box-orient:vertical; word-break:break-all; }
      #cpw-map .cpw-row.head .t{ -webkit-line-clamp:1; opacity:.75; font-size:12px; }
      #cpw-map .cpw-row .s{ flex:0 0 auto; border:none; background:none; cursor:pointer; padding:0 2px; font-size:14px; line-height:1.3;
        color:inherit; opacity:0; }
      #cpw-map .cpw-row:hover .s{ opacity:.6; }
      #cpw-map .cpw-row .s.on{ opacity:1; color:#f2b400; }
      #cpw-map .cpw-empty{ padding:10px 12px; opacity:.6; font-size:12px; }`;
    (document.head || document.documentElement).appendChild(st);
  }
  const svg = (p, w) => `<svg viewBox="0 0 20 20" aria-hidden="true"><path d="${p}" fill="none" stroke="currentColor" stroke-width="${w || 1.6}" stroke-linecap="round" stroke-linejoin="round"/></svg>`;
  const ICON_TOP = svg("M4 3.5h12M10 16.5V7.5M5.5 12L10 7.5l4.5 4.5");
  const ICON_MD = svg("M5 2.5h6.5L15 6v11.5H5zM11.5 2.5V6H15M10 9v5.5M7.5 12l2.5 2.5 2.5-2.5");
  const ICON_MAP = svg("M3.5 4h13v12h-13zM6.5 7.5h7M6.5 10h7M6.5 12.5h4");
  const ICON_COPY_MD = svg("M7 6h9.5v11.5H7zM4 13.5V3h9.5M9.3 15v-5l1.95 2.3L13.2 10v5", 1.5);
  const ICON_CHECK = svg("M4.5 10.5l3.5 3.5 7.5-8", 2);
  const ICON_PREV = svg("M5 12.5l5-5 5 5", 1.8);
  const ICON_NEXT = svg("M5 7.5l5 5 5-5", 1.8);
  const ICON_POS = svg("M6 3h8a1 1 0 0 1 1 1v13l-5-3.5L5 17V4a1 1 0 0 1 1-1z");
  const ICON_UNREAD = svg("M10 3v9M6 8.5l4 4 4-4M4 16.5h12");
  let layer = null, rail = null, tip = null, ticksBox = null, tickEls = [], navTargets = [], mapBtn = null, topBtn = null;
  // 会話の右の列の部品ごとのオン・オフ（feature-flags.js の toc / minimap / jump / export）
  const railFeat = (id) => { try { return !globalThis.cpwFeatures || globalThis.cpwFeatures.on(id); } catch (_) { return true; } };
  let prevBtn = null, nextBtn = null, posBtn = null, unreadBtn = null, mdBtn = null;
  function ensureUi() {
    css();
    if (!layer || !layer.isConnected) { layer = document.createElement("div"); layer.id = "cpw-layer"; document.body.appendChild(layer); }
    if (!tip || !tip.isConnected) { tip = document.createElement("div"); tip.id = "cpw-tip"; document.body.appendChild(tip); }
    if (!rail || !rail.isConnected) {
      rail = document.createElement("div"); rail.id = "cpw-rail";
      const btn = (icon, title, fn) => {
        const b = document.createElement("button"); b.type = "button"; b.className = "cpw-rb"; b.innerHTML = icon;
        b.setAttribute("aria-label", title);
        b.addEventListener("mouseenter", () => showTip(b, title));
        b.addEventListener("mouseleave", hideTip);
        b.addEventListener("click", (e) => { e.preventDefault(); e.stopPropagation(); fn(b); });
        return b;
      };
      ticksBox = document.createElement("div"); ticksBox.className = "cpw-ticks";
      topBtn = btn(ICON_TOP, "先頭へ移動（古いやり取りを読み込みながら移動します）", (b) => scrollToTop(b));
      mapBtn = btn(ICON_MAP, "ミニマップを開く・閉じる", () => { mapState.open = !mapState.open; saveMapState(); renderMap(true); reposition(); });
      prevBtn = btn(ICON_PREV, "前の目次へ", (b) => stepNav(-1, b));
      nextBtn = btn(ICON_NEXT, "次の目次へ", (b) => stepNav(1, b));
      posBtn = btn(ICON_POS, "前回の位置へ戻る", (b) => goPrevPosition(b));
      unreadBtn = btn(ICON_UNREAD, "未読の位置へ移動", (b) => goUnread(b));
      unreadBtn.classList.add("cpw-hl");
      mdBtn = btn(ICON_MD, "書き出す（Markdown・HTML）", (b) => exportMenu(b));
      posBtn.style.display = "none"; unreadBtn.style.display = "none";
      rail.append(topBtn, prevBtn, ticksBox, nextBtn, posBtn, unreadBtn, mapBtn, mdBtn);
      document.body.appendChild(rail);
      tickEls = [];
    }
  }
  function showTip(anchor, text, below) {
    if (!tip) return;
    tip.classList.remove("cpw-total-tip");
    tip.textContent = text; tip.style.display = "block";
    const r = anchor.getBoundingClientRect(), t = tip.getBoundingClientRect();
    if (below) {
      tip.style.left = Math.max(4, Math.min(window.innerWidth - t.width - 4, r.left + r.width / 2 - t.width / 2)) + "px";
      tip.style.top = Math.min(window.innerHeight - t.height - 4, r.bottom + 6) + "px";
    } else {
      tip.style.left = Math.max(4, r.left - t.width - 8) + "px";
      tip.style.top = Math.min(window.innerHeight - t.height - 4, Math.max(4, r.top + r.height / 2 - t.height / 2)) + "px";
    }
  }
  function showTotalTip(anchor, text) {
    if (!tip) return;
    tip.classList.add("cpw-total-tip"); tip.textContent = text; tip.style.display = "block";
    const r = anchor.getBoundingClientRect(), t = tip.getBoundingClientRect();
    // 目次のボタン列とは反対側へ寄せ、合計表示のすぐ近くに置く。
    let left = r.left - t.width - 6;
    if (left < 4) left = Math.max(4, Math.min(window.innerWidth - t.width - 4, r.left));
    tip.style.left = left + "px";
    tip.style.top = Math.min(window.innerHeight - t.height - 4, Math.max(4, r.top + r.height / 2 - t.height / 2)) + "px";
  }
  function hideTip() { if (tip) { tip.style.display = "none"; tip.classList.remove("cpw-total-tip"); } }
  function removeUi() {
    [layer, rail, tip, mapEl, popEl, draftEl].forEach((e) => e && e.remove());
    layer = rail = tip = mapEl = popEl = draftEl = null; tickEls = [];
  }

  // 先頭へ：古いやり取りは、上に近づくと少しずつ読み込まれるので、
  // いちばん上に着いて、読み込みが止まるまで何度かくり返す
  let topRun = 0;
  function scrollToTop(b) {
    const run = ++topRun;
    if (b) b.classList.add("busy");
    let stable = 0, lastH = -1, tries = 0;
    const step = () => {
      if (run !== topRun) return;
      const sc = findScroller();
      ownScrollAt = Date.now();
      sc.scrollTop = 0;
      const h = sc.scrollHeight;
      if (sc.scrollTop <= 1 && h === lastH) stable++; else stable = 0;
      lastH = h;
      if (stable >= 3 || ++tries > 60) { if (b) b.classList.remove("busy"); schedule(); return; }
      setTimeout(step, 250);
    };
    step();
  }
  // 途中で手でスクロールしたら止める
  window.addEventListener("wheel", () => { if (topRun) { topRun++; if (topBtn) topBtn.classList.remove("busy"); } }, { passive: true, capture: true });
  function jumpEl(el) { if (el && el.isConnected) { ownScrollAt = Date.now() + 800; el.scrollIntoView({ behavior: "smooth", block: "start" }); } }

  // 仮想化で DOM から外れたプロンプトを、安定した key と index だけで再表示する。
  // 本文一致、data-rendered-index、スクロールした向きの記憶は使わない。
  let jumpRun = 0;
  function cssEscape(s) {
    if (window.CSS && typeof CSS.escape === "function") return CSS.escape(s);
    return String(s).replace(/[^a-zA-Z0-9_-]/g, (c) => `\\${c.codePointAt(0).toString(16)} `);
  }
  function liveVirtual(key) {
    return key ? scopeRoot().querySelector(`[data-virtualizer-key="${cssEscape(key)}"]`) : null;
  }
  function renderedPromptAnchors() {
    const out = [];
    for (const el of scopeRoot().querySelectorAll("[data-virtualizer-key]")) {
      const key = el.getAttribute("data-virtualizer-key");
      if (!key) continue;
      const msg = el.querySelector("[data-message-index]");
      const article = el.querySelector("[aria-posinset]");
      const a = {
        key,
        el,
        messageIndex: intAttr(msg, "data-message-index"),
        virtualizerIndex: intAttr(el, "data-virtualizer-index"),
        ariaPos: intAttr(article, "aria-posinset")
      };
      if (orderValue(a) !== Number.MAX_SAFE_INTEGER) out.push(a);
    }
    return out.sort(comparePromptOrder);
  }
  function finishJump(run, tick, ok) {
    if (run !== jumpRun) return;
    if (tick) tick.classList.remove("busy");
    if (!ok && tick) showTip(tick, "対象を再表示できませんでした。もう一度押してください");
    schedule();
  }
  function jumpTarget(target, tick) {
    if (!target || !target.key) { jumpEl(target && target.el); return; }
    const run = ++jumpRun;
    if (tick) tick.classList.add("busy");
    let tries = 0;
    const step = () => {
      if (run !== jumpRun) return;
      try { collect(); } catch (_) {}
      const rec = loadedPrompts.get(target.key) || target;
      const direct = (rec.live && rec.live.el && rec.live.el.isConnected && rec.live.el)
        || liveVirtual(target.key);
      ownScrollAt = Date.now() + 800;
      if (direct) {
        direct.scrollIntoView({ behavior: tries ? "auto" : "smooth", block: "start" });
        finishJump(run, tick, true);
        return;
      }
      if (++tries > 40) { finishJump(run, tick, false); return; }
      const sc = findScroller();
      const max = Math.max(0, sc.scrollHeight - sc.clientHeight);
      if (!max) { finishJump(run, tick, false); return; }
      const anchors = renderedPromptAnchors();
      const targetOrder = orderValue(target);
      let next = sc.scrollTop;

      // aria-posinset / aria-setsize は、応答も含む feed 全体での絶対位置。
      // 最初はこの比率で目的の付近へ移し、その後は安定した index の差で収束させる。
      if (tries === 1 && Number.isFinite(target.ariaPos) && Number.isFinite(target.ariaSize) && target.ariaSize > 1) {
        next = max * Math.max(0, Math.min(1, (target.ariaPos - 1) / (target.ariaSize - 1)));
      } else if (anchors.length && Number.isFinite(targetOrder)) {
        const first = anchors[0], last = anchors[anchors.length - 1];
        const firstOrder = orderValue(first), lastOrder = orderValue(last);
        if (targetOrder < firstOrder || targetOrder > lastOrder) {
          const nearest = targetOrder < firstOrder ? first : last;
          const gap = targetOrder - orderValue(nearest);
          const pxPerItem = Math.max(48, Math.min(sc.clientHeight, sc.scrollHeight / Math.max(1,
            Number.isFinite(target.ariaSize) ? target.ariaSize / 2 : Math.abs(lastOrder - firstOrder) + anchors.length)));
          const delta = Math.sign(gap) * Math.max(sc.clientHeight * 0.72,
            Math.min(sc.clientHeight * 3, Math.abs(gap) * pxPerItem));
          next = sc.scrollTop + delta;
        } else {
          // 対象 index が現在の範囲内なのに key がまだ描画されていない場合は、
          // 同じ index の近くの要素を表示中央へ寄せ、仮想化の再描画を促す。
          const nearest = anchors.reduce((a, b) =>
            Math.abs(orderValue(b) - targetOrder) < Math.abs(orderValue(a) - targetOrder) ? b : a);
          const sr = sc === document.scrollingElement || sc === document.documentElement
            ? { top: 0, height: window.innerHeight }
            : sc.getBoundingClientRect();
          const nr = nearest.el.getBoundingClientRect();
          next = sc.scrollTop + nr.top - sr.top - sr.height * 0.35;
        }
      } else if (Number.isFinite(target.ariaPos) && Number.isFinite(target.ariaSize) && target.ariaSize > 1) {
        next = max * Math.max(0, Math.min(1, (target.ariaPos - 1) / (target.ariaSize - 1)));
      } else {
        finishJump(run, tick, false);
        return;
      }
      next = Math.max(0, Math.min(max, next));
      if (Math.abs(next - sc.scrollTop) < 2) next = Math.max(0, Math.min(max, next + (tries % 2 ? -0.6 : 0.6) * sc.clientHeight));
      sc.scrollTop = next;
      setTimeout(step, 140);
    };
    step();
  }
  function cancelJumpFromUser(e) {
    if (!jumpRun || (e.target && e.target.closest && e.target.closest("#cpw-rail,#cpw-map"))) return;
    jumpRun++;
    tickEls.forEach((d) => d.classList.remove("busy"));
  }
  window.addEventListener("wheel", cancelJumpFromUser, { passive: true, capture: true });

  // ---- 読んでいる位置が、勝手に上へ押し戻されるのを防ぐ(手当て) ----
  // 利用者が操作していないのに上へ 40px より大きくずれたときだけ、ずれる前に見ていた発言・回答の位置へ戻す。
  // 利用者の操作や、この拡張機能自身の移動(目次・先頭へ など)の直後は、何もしない。起きたことは診断の scrollJumps に記録する
  let ownScrollAt = 0, userInputAt = 0;
  const jumpLog = [];
  ["wheel", "keydown", "touchstart", "pointerdown", "mousedown"].forEach((ev) => window.addEventListener(ev, () => { userInputAt = Date.now(); }, { passive: true, capture: true }));
  let anchor = null, lastTop = null, lastSc = null, fixAt = 0;
  function takeAnchor(sc) {
    const sr = sc === document.scrollingElement || sc === document.documentElement ? { top: 0, left: 0, width: window.innerWidth, height: window.innerHeight } : sc.getBoundingClientRect();
    const atEnd = sc.scrollHeight - sc.scrollTop - sc.clientHeight < 32;
    let el = null;
    for (const fy of [0.3, 0.5, 0.15]) {
      const h = document.elementFromPoint(sr.left + sr.width / 2, sr.top + sr.height * fy);
      el = h && sc.contains(h) ? (h.closest("[data-virtualizer-key],[data-cpw-turn]") || null) : null;
      if (el) break;
    }
    anchor = { el, top: el ? el.getBoundingClientRect().top : 0, atEnd, h: sc.scrollHeight };
  }
  window.addEventListener("scroll", (ev) => {
    try {
      if (!active()) return;
      const sc = findScroller(); if (!sc) return;
      if (ev.target !== sc && !(ev.target === document && (sc === document.scrollingElement || sc === document.documentElement))) return;
      if (sc !== lastSc) { lastSc = sc; lastTop = sc.scrollTop; takeAnchor(sc); return; }
      const now = Date.now(), top = sc.scrollTop, prev = lastTop; lastTop = top;
      const quiet = now - userInputAt > 700 && now - ownScrollAt > 1200 && now - fixAt > 400;
      if (quiet && prev != null && prev - top > 40 && anchor) {
        let fixed = "none";
        if (anchor.atEnd) { sc.scrollTop = sc.scrollHeight; fixed = "end"; }
        else if (anchor.el && anchor.el.isConnected) {
          const d = anchor.el.getBoundingClientRect().top - anchor.top;
          if (Math.abs(d) > 4) { sc.scrollTop = top + d; fixed = "anchor"; }
        }
        if (fixed !== "none") { fixAt = now; lastTop = sc.scrollTop; }
        jumpLog.push({ at: new Date(now).toISOString().slice(11, 19), from: Math.round(prev), to: Math.round(top), fixed, hBefore: anchor.h, hAfter: sc.scrollHeight, gen: !!genState });
        if (jumpLog.length > 20) jumpLog.shift();
      }
      requestAnimationFrame(() => takeAnchor(sc));
    } catch (_) {}
  }, { passive: true, capture: true });
  window.addEventListener("touchstart", cancelJumpFromUser, { passive: true, capture: true });

  // ---- 目次（線） ----
  function buildTicks() {
    const users = entries.filter((e) => e.role === "user");
    const accumulated = accumulatedTargets();
    navTargets = accumulated.length ? accumulated : (users.length ? users : entries.filter((e) => e.role === "assistant"));
    const sig = navTargets.map((e) => e.key || e.skey || oneLine(e.text).slice(0, 20)).join("|") + navTargets.length;
    if (ticksBox.dataset.sig === sig) { applyStars(); return; }
    ticksBox.dataset.sig = sig;
    ticksBox.textContent = "";
    tickEls = navTargets.map((e, i) => {
      const d = document.createElement("div");
      d.className = "cpw-tick" + (e.role === "assistant" ? " asst" : "");
      d.innerHTML = "<i></i>";
      const label = () => (isStarred(e) ? "★ " : "") + (e.role === "user"
        ? `${i + 1}. ${oneLine(e.text).slice(0, 80)}\n（長押しか右クリックで星を${isStarred(e) ? "外す" : "付ける"}）`
        : `${i + 1}. Copilot の応答`);
      let lp = null, fired = false;
      d.addEventListener("mouseenter", () => showTip(d, label()));
      d.addEventListener("mouseleave", () => { hideTip(); clearTimeout(lp); });
      d.addEventListener("pointerdown", (ev) => {
        if (ev.button !== 0 || e.role !== "user") return;
        fired = false;
        lp = setTimeout(() => { fired = true; toggleStar(e); showTip(d, label()); }, 500);
      });
      ["pointerup", "pointercancel"].forEach((n) => d.addEventListener(n, () => clearTimeout(lp)));
      d.addEventListener("click", (ev) => { ev.preventDefault(); ev.stopPropagation(); if (fired) { fired = false; return; } jumpTarget(e, d); });
      d.addEventListener("contextmenu", (ev) => { if (e.role !== "user") return; ev.preventDefault(); toggleStar(e); showTip(d, label()); });
      ticksBox.appendChild(d);
      return d;
    });
    applyStars();
  }
  function applyStars() { tickEls.forEach((d, i) => d.classList.toggle("star", isStarred(navTargets[i]))); }

  // ---- ミニマップ ----
  let mapEl = null, mapList = null, mapItems = [], mapFilter = "", lastMapCur = -2;
  function ensureMap() {
    if (mapEl && mapEl.isConnected) return;
    mapEl = document.createElement("div"); mapEl.id = "cpw-map";
    mapEl.innerHTML = `<div class="cpw-mh"><span>ミニマップ</span><button type="button" class="cpw-x" aria-label="閉じる（Esc）" title="閉じる（Esc）">×</button></div>
      <input type="text" placeholder="プロンプトを絞り込む" aria-label="プロンプトを絞り込む">
      <div class="cpw-opts"><label><input type="checkbox" class="o-heads"> 応答の見出しも表示</label><label><input type="checkbox" class="o-star"> 星付きだけ</label></div>
      <div class="cpw-list"></div>`;
    mapList = mapEl.querySelector(".cpw-list");
    const inp = mapEl.querySelector("input[type=text]");
    inp.value = mapFilter;
    let composing = false;
    inp.addEventListener("compositionstart", () => { composing = true; });
    inp.addEventListener("compositionend", () => { composing = false; mapFilter = inp.value.trim(); renderMap(true); });
    inp.addEventListener("input", (e) => { if (composing || e.isComposing) return; mapFilter = inp.value.trim(); renderMap(true); });
    inp.addEventListener("keydown", (e) => {
      e.stopPropagation();
      if (e.key === "Escape") { if (inp.value) { inp.value = ""; mapFilter = ""; renderMap(true); } else { mapState.open = false; saveMapState(); renderMap(true); } }
    });
    mapEl.querySelector(".cpw-x").addEventListener("click", () => { mapState.open = false; saveMapState(); renderMap(true); });
    const oh = mapEl.querySelector(".o-heads"), os = mapEl.querySelector(".o-star");
    oh.checked = !!mapState.heads; os.checked = !!mapState.starOnly;
    oh.addEventListener("change", () => { mapState.heads = oh.checked; saveMapState(); renderMap(true); });
    os.addEventListener("change", () => { mapState.starOnly = os.checked; saveMapState(); renderMap(true); });
    document.body.appendChild(mapEl);
  }
  function renderMap(force) {
    const allowMap = !teamsCompact() && railFeat("minimap");
    const show = allowMap && mapState.open && navTargets.length && rail && rail.style.display !== "none";
    if (mapBtn) { mapBtn.style.display = allowMap ? "" : "none"; mapBtn.classList.toggle("on", !!(allowMap && mapState.open)); }
    if (!show) { if (mapEl) mapEl.style.display = "none"; return; }
    ensureMap();
    mapEl.style.display = "flex";
    const sig = JSON.stringify([navTargets.map((e) => e.skey || e.text.slice(0, 20)), mapFilter, mapState, starList(), entries.length]);
    if (!force && mapList.dataset.sig === sig) return;
    mapList.dataset.sig = sig; lastMapCur = -2;
    extrasCss(); renderSelBar();
    const items = [];
    const q = mapFilter.toLowerCase();
    if (loadedPrompts.size) {
      const headsByKey = new Map();
      let owner = null;
      for (const e of entries) {
        if (e.role === "user") owner = e.stableKey || null;
        else if (owner && mapState.heads) {
          const list = headsByKey.get(owner) || [];
          for (const h of e.content.querySelectorAll("h1,h2,h3,h4")) {
            const t = oneLine(h.textContent); if (t) list.push({ type: "head", el: h, text: t });
          }
          headsByKey.set(owner, list);
        }
      }
      navTargets.forEach((e, i) => {
        items.push({ type: "prompt", e, n: i + 1, text: oneLine(e.text) });
        if (mapState.heads) items.push(...(headsByKey.get(e.key) || []));
      });
    } else {
      const hasUser = entries.some((x) => x.role === "user");
      let num = 0;
      for (const e of entries) {
        if (e.role === "user" || !hasUser) {
          num++;
          items.push({ type: "prompt", e, n: num, text: e.role === "user" ? oneLine(e.text) : "Copilot の応答 " + num });
        } else if (mapState.heads) {
          for (const h of e.content.querySelectorAll("h1,h2,h3,h4")) {
            const t = oneLine(h.textContent); if (t) items.push({ type: "head", el: h, text: t });
          }
        }
      }
    }
    mapItems = items.filter((it) => {
      if (mapState.starOnly && !(it.type === "prompt" && isStarred(it.e))) return false;
      return !q || it.text.toLowerCase().includes(q);
    });
    mapList.textContent = "";
    if (!mapItems.length) { const d = document.createElement("div"); d.className = "cpw-empty"; d.textContent = "当てはまるプロンプトはありません"; mapList.appendChild(d); return; }
    for (const it of mapItems) {
      const row = document.createElement("div");
      row.className = "cpw-row" + (it.type === "head" ? " head" : "");
      if (mapState.select && it.type === "prompt" && idOf(it.e)) {
        const ck = document.createElement("input"); ck.type = "checkbox"; ck.className = "ck";
        ck.checked = selectedIds.has(idOf(it.e)); ck.title = "書き出す対象に含める";
        ck.addEventListener("click", (ev) => { ev.stopPropagation(); if (ck.checked) selectedIds.add(idOf(it.e)); else selectedIds.delete(idOf(it.e)); renderSelBar(); });
        row.appendChild(ck);
      }
      const n = document.createElement("span"); n.className = "n"; n.textContent = it.type === "prompt" ? it.n : "└"; row.appendChild(n);
      const t = document.createElement("span"); t.className = "t"; t.textContent = it.text; t.title = it.text; row.appendChild(t);
      if (it.type === "prompt" && it.e.skey) {
        const s = document.createElement("button"); s.type = "button";
        const on = isStarred(it.e);
        s.className = "s" + (on ? " on" : ""); s.textContent = on ? "★" : "☆";
        s.title = on ? "星を外す" : "星を付ける";
        s.addEventListener("click", (ev) => { ev.stopPropagation(); toggleStar(it.e); });
        row.appendChild(s);
      }
      row.addEventListener("click", () => it.type === "prompt" ? jumpTarget(it.e, row) : jumpEl(it.el));
      it.row = row;
      mapList.appendChild(row);
    }
  }


  // Copilot 標準の「出力」一覧は回答中の出力カードと同じ output 系の印を持つことがある。
  // 実画面では、一覧本体は ul の中にファイル種別アイコンと OneDrive/SharePoint を開く
  // target=_blank のリンクを持つ li が並ぶ。この構造と実際のクリップ後表示範囲から一覧を
  // 特定し、その ul を覆う fixed/absolute 配置の最も外側の祖先を前面化する。
  let nativeOutputFront = null, nativeOutputOpen = false, nativeOutputUserUntil = 0;
  const nativePopoverFronts = new Set();
  const outputLabel = (el) => oneLine([el?.getAttribute?.("aria-label"), el?.getAttribute?.("title"), el?.textContent].filter(Boolean).join(" "));
  const outputWord = (s) => /(?:^|\s|\d)(?:出力|outputs?)(?:\s|$)/i.test(String(s || ""));
  const OUTPUT_ANSWER_SCOPE = RESP_SEL + "," + CONTENT_SEL + ",[data-cpw-turn='assistant'],[role='feed'],[role='log']";
  function syncNativePopoverFronts() {
    const next = new Map();
    const root = scopeRoot();
    if (typeof cpwCreditUsagePopover === "function") {
      for (const el of root.querySelectorAll("div[role='dialog'].fui-PopoverSurface.fai-bebop")) {
        const surface = cpwCreditUsagePopover(el);
        if (surface) next.set(surface, "popover-credit");
      }
    }
    if (typeof cpwEnterpriseProtectionSeed === "function" && typeof cpwNativePopoverSurface === "function") {
      for (const link of root.querySelectorAll("a[href*='linkid=2346448' i]")) {
        const seed = cpwEnterpriseProtectionSeed(link), surface = seed && cpwNativePopoverSurface(seed);
        if (surface) next.set(surface, "popover-protection");
      }
    }
    for (const el of nativePopoverFronts) if (!next.has(el) && el.isConnected && String(el.getAttribute("data-cpw-native-front") || "").startsWith("popover-")) el.removeAttribute("data-cpw-native-front");
    nativePopoverFronts.clear();
    for (const [el, kind] of next) { if (el.getAttribute("data-cpw-native-front") !== kind) el.setAttribute("data-cpw-native-front", kind); nativePopoverFronts.add(el); }
    return next;
  }
  function clippedVisibleRect(el) {
    if (!el || !el.isConnected) return null;
    const own = el.getBoundingClientRect();
    let left = Math.max(0, own.left), top = Math.max(0, own.top), right = Math.min(innerWidth, own.right), bottom = Math.min(innerHeight, own.bottom);
    if (right <= left || bottom <= top) return null;
    for (let p = el; p && p !== document.documentElement; p = p.parentElement) {
      const cs = getComputedStyle(p);
      if (cs.display === "none" || cs.visibility === "hidden" || Number(cs.opacity) === 0 || cs.contentVisibility === "hidden") return null;
      if (p !== el && /(hidden|clip|auto|scroll)/.test([cs.overflow, cs.overflowX, cs.overflowY].join(" "))) {
        const r = p.getBoundingClientRect();
        left = Math.max(left, r.left); top = Math.max(top, r.top); right = Math.min(right, r.right); bottom = Math.min(bottom, r.bottom);
        if (right <= left || bottom <= top) return null;
      }
    }
    return { left, top, right, bottom, width: right - left, height: bottom - top };
  }
  function nativeOutputFileList() {
    let best = null;
    const fileLinks = scopeRoot().querySelectorAll("a.fui-Link.fai-bebop[target='_blank'][href]");
    const lists = new Set([...fileLinks].map((a) => a.closest("ul")).filter(Boolean));
    for (const ul of lists) {
      if (ul.closest(MINE_SEL + ",#cpw-q,#cpw-chains,[id^='cpw-']," + OUTPUT_ANSWER_SCOPE)) continue;
      const vr = clippedVisibleRect(ul);
      if (!vr || vr.width < 150 || vr.height < 32 || vr.right < innerWidth - Math.max(120, innerWidth * .18)) continue;
      const rows = [...ul.querySelectorAll("li")].filter((li) => {
        if (!clippedVisibleRect(li)) return false;
        const icon = li.querySelector("img[data-fui-filetype-icon]");
        const link = li.querySelector("a.fui-Link.fai-bebop[target='_blank'][href]");
        return !!(icon && link);
      });
      if (!rows.length) continue;
      const score = rows.length * 1000000 + vr.width * vr.height;
      if (!best || score > best.score) best = { el: ul, score, rect: vr };
    }
    return best;
  }
  function nativeOutputPanelFor(list, visibleListRect) {
    const rawList = list.getBoundingClientRect();
    let outer = null;
    for (let p = list.parentElement; p && p !== document.body && p !== document.documentElement; p = p.parentElement) {
      if (listEl && p.contains(listEl)) break;
      const cs = getComputedStyle(p), pos = cs.position;
      if (!/(fixed|absolute|sticky)/.test(pos)) continue;
      const raw = p.getBoundingClientRect(), vr = clippedVisibleRect(p);
      if (!vr) continue;
      const coversList = raw.left <= rawList.left + 12 && raw.top <= rawList.top + 12 && raw.right >= rawList.right - 12 && raw.bottom >= rawList.bottom - 12;
      const rightPanel = vr.right >= innerWidth - Math.max(96, innerWidth * .10) && vr.left <= visibleListRect.left + 48;
      const bounded = vr.width <= Math.max(760, innerWidth * .82) && vr.height >= Math.min(80, visibleListRect.height);
      if (coversList && rightPanel && bounded) outer = p; // 上へたどるので最後に残るものが最も外側
    }
    return outer || list;
  }
  function exactNativeOutputSurface() {
    const hit = nativeOutputFileList();
    return hit ? nativeOutputPanelFor(hit.el, hit.rect) : null;
  }
  function rememberNativeOutputIntent(ev) {
    // The toolkit must never synthesize or infer an Output-button activation.  Only a real
    // pointer/click made by the user may authorize the compatibility fallback below.
    // The verified file-list structure itself is sufficient even if Copilot restored it open.
    if (!ev || !ev.isTrusted) return;
    const path = typeof ev.composedPath === "function" ? ev.composedPath() : [];
    const trigger = path.find((el) => el && el.nodeType === 1 && el.matches?.("button,[role='button']"));
    if (teamsContext() && !(typeof cpwTeamsContains === "function" && cpwTeamsContains(trigger))) return;
    if (!trigger || trigger.closest(MINE_SEL + ",#cpw-q,#cpw-chains,[id^='cpw-']," + OUTPUT_ANSWER_SCOPE)) return;
    if (!outputWord(outputLabel(trigger))) return;
    nativeOutputUserUntil = Date.now() + 2500;
  }
  document.addEventListener("pointerdown", rememberNativeOutputIntent, true);
  document.addEventListener("click", rememberNativeOutputIntent, true);
  function nativeOutputSurface() {
    // 実 DOM のファイル一覧は利用者のクリック履歴に依存せず検出する。これにより Copilot 側が
    // 復元した一覧でも、その上に目次・ミニマップ・カプセルを重ねない。
    const exact = exactNativeOutputSurface();
    if (exact) return exact;
    // 既に正しく検出した面は、DOM が差し替わるまで維持する。閉じて非表示になった面は解除する。
    if (nativeOutputFront && nativeOutputFront.isConnected && clippedVisibleRect(nativeOutputFront)) return nativeOutputFront;
    // 構造が異なる版だけ、直前の実ユーザー操作を条件に従来の互換判定を使う。
    if (!listEl || Date.now() > nativeOutputUserUntil) return null;
    const lr = listEl.getBoundingClientRect(), answerScope = OUTPUT_ANSWER_SCOPE;
    const root = scopeRoot();
    const markers = [...root.querySelectorAll("[aria-label*='出力'],[aria-label*='output' i],[title*='出力'],[title*='output' i],[data-testid*='output' i],button,[role='button']")]
      .filter((el) => shownEl(el) && !el.closest(MINE_SEL + ",#cpw-q,#cpw-chains,[id^='cpw-']," + answerScope) && outputWord(outputLabel(el)));
    const candidates = new Map();
    const add = (el, explicit) => {
      if (!el || el === document.body || el === document.documentElement || el.closest(MINE_SEL + ",#cpw-q,#cpw-chains,[id^='cpw-']," + answerScope)) return;
      const r = el.getBoundingClientRect(), cs = getComputedStyle(el);
      if (!/(fixed|absolute|sticky)/.test(cs.position) || r.width < 220 || r.height < Math.min(220, innerHeight * .28)) return;
      if (r.right < innerWidth - 48 || r.left >= lr.right || r.bottom <= lr.top || r.top >= lr.bottom) return;
      if (r.width > innerWidth * .86 || r.height < innerHeight * .32) return;
      const interactive = el.querySelectorAll("a,button,[role='button'],[role='link'],[role='listitem']").length;
      if (!explicit && interactive < 3 && el.scrollHeight <= el.clientHeight + 8) return;
      const old = candidates.get(el); candidates.set(el, !!explicit || !!old);
    };
    for (const m of markers) {
      for (let p = m, i = 0; p && i < 9; p = p.parentElement, i++) add(p, true);
    }
    // トリガーは常時見えるため、開いているときだけ現れる右側の大きな面を併用する。
    if (markers.length) for (const el of root.querySelectorAll("nav,aside,section,[role='navigation'],[class*='Drawer'],[class*='Popover'],[class*='Panel'],div")) add(el, false);
    const rows = [...candidates].map(([el, explicit]) => ({ el, explicit, r: el.getBoundingClientRect() }));
    rows.sort((a, b) => Number(b.explicit) - Number(a.explicit) || a.r.width * a.r.height - b.r.width * b.r.height);
    return rows.length ? rows[0].el : null;
  }
  function syncNativeOutputFront() {
    const next = nativeOutputSurface();
    if (next !== nativeOutputFront) {
      if (nativeOutputFront && nativeOutputFront.isConnected) nativeOutputFront.removeAttribute("data-cpw-native-front");
      nativeOutputFront = next;
      if (nativeOutputFront) nativeOutputFront.setAttribute("data-cpw-native-front", "output");
    }
    const open = !!nativeOutputFront;
    if (open) document.documentElement.setAttribute("data-cpw-native-output-open", "1");
    else document.documentElement.removeAttribute("data-cpw-native-output-open");
    if (open !== nativeOutputOpen) {
      nativeOutputOpen = open;
      window.dispatchEvent(new CustomEvent("cpw-extension-foreground", { detail: { id: "native-output-list", open } }));
    }
    return nativeOutputFront;
  }
  // チャット履歴の欄や設定の画面が会話の上に重なっているか（重なっている間は目次やボタンを隠す）
  function covered() {
    syncNativePopoverFronts();
    if (syncNativeOutputFront()) return true;
    if (!listEl) return false;
    const lr = listEl.getBoundingClientRect(), lists = document.documentElement.hasAttribute("data-cpw-listsframe");
    const sel = ".fai-CopilotNavDrawer,[role='dialog'],[role='alertdialog'],[aria-modal='true'],[role='menu'],[role='listbox'],.fui-MenuPopover,.fui-OverlayDrawer,[class*='DialogSurface'],[aria-label*='出力'],[aria-label*='output' i],[data-testid*='output' i]";
    const composer = findComposer();
    for (const d of scopeRoot().querySelectorAll(sel)) {
      if (d.closest(MINE_SEL + ",#cpw-q,#cpw-chains,[id^='cpw-']")) continue;
      // OneNote/Office の Copilot ペイン本体が role=dialog の版では、会話と入力欄を
      // 両方内包する常設面であり、会話を覆うモーダルではない。
      if (composer && d.contains(listEl) && d.contains(composer)) continue;
      // クレジット使用状況は role="dialog" だが、画面を占有しない小型ポップオーバー。
      // 目次などは残し、このポップオーバーだけを前面化する。
      if (typeof cpwTransientNativePopover === "function" && cpwTransientNativePopover(d)) continue;
      // Lists の通常ペインを NavDrawer と誤認しない。実際の dialog/menu/listbox は Lists でも対象。
      if (lists && !d.matches("[role='dialog'],[role='alertdialog'],[aria-modal='true'],[role='menu'],[role='listbox']")) continue;
      const r = d.getBoundingClientRect();
      if (r.width < 40 || r.height < 40) continue;
      const cs = getComputedStyle(d);
      if (cs.visibility === "hidden" || cs.display === "none" || Number(cs.opacity) === 0) continue;
      // 回答末尾のダウンロードカードや作業の進捗カードにも output に似た印が付く。
      // 会話本文は重ね画面にせず、固定・絶対配置で十分な面積を覆うものだけを
      // 「出力」オーバーレイとして扱う。dialog/menu/drawer の判定は従来どおり。
      const semanticFront = d.matches(".fai-CopilotNavDrawer,[role='dialog'],[role='alertdialog'],[aria-modal='true'],[role='menu'],[role='listbox'],.fui-MenuPopover,.fui-OverlayDrawer,[class*='DialogSurface']");
      const outputLike = d.matches("[aria-label*='出力'],[aria-label*='output' i],[data-testid*='output' i]");
      if (!semanticFront && outputLike) {
        if (!/(fixed|absolute|sticky)/.test(cs.position)) continue;
        if (r.width < window.innerWidth * .32 && r.height < window.innerHeight * .24) continue;
      }
      if (r.right > lr.left && r.left < lr.right && r.bottom > lr.top && r.top < lr.bottom) return true;
    }
    return false;
  }
  // 見出しの部分（閉じるボタンなど）の下端
  function headerBottom() {
    if (isSpoCopilotPane()) {
      const w = document.querySelector("#ChatWrapperId,[role='feed'][data-automation-id='chat-view-transcript']");
      if (w && shownEl(w)) return w.getBoundingClientRect().top;
    }
    const b = document.querySelector("#sessionPaneCloseButton");
    if (!b || !shownEl(b)) return 0;
    let bottom = b.getBoundingClientRect().bottom;
    for (let p = b.parentElement, i = 0; p && i < 4; p = p.parentElement, i++) {
      const r = p.getBoundingClientRect();
      if (r.height && r.height < 90) bottom = Math.max(bottom, r.bottom);
    }
    return bottom;
  }

  // スクロール領域の末尾に着いたかを、通常の scrollTop と Office の
  // 仮想化された会話の両方で判定する。Office では最後の応答が表示済みでも
  // scrollHeight が補正中のことがあるため、最後のプロンプトと応答の位置も見る。
  function atConversationEnd() {
    if (!navTargets.length) return false;
    const sc = findScroller();
    const client = sc === document.scrollingElement || sc === document.documentElement
      ? window.innerHeight : sc.clientHeight;
    const height = Math.max(sc.scrollHeight || 0, client || 0);
    const top = Math.max(0, sc.scrollTop || window.scrollY || 0);
    const tolerance = Math.max(4, Math.min(48, (client || 0) * 0.06));
    if (height > client + 4 && height - client - top <= tolerance) return true;

    if (!isOfficePane()) return false;
    const last = navTargets[navTargets.length - 1];
    const live = (last.live && last.live.el && last.live.el.isConnected && last.live)
      || (last.el && last.el.isConnected && last);
    if (!live || !live.el) return false;

    const sr = scrollerRect();
    const comp = findComposer();
    const cf = comp ? composerFrame(comp) : null;
    const viewTop = Math.max(0, sr.top, headerBottom());
    const viewBottom = Math.min(window.innerHeight, comp ? composerTop(comp) - 4 : sr.bottom);
    const lr = live.el.getBoundingClientRect();
    if (lr.bottom <= viewTop || lr.top >= viewBottom) return false;

    let index = entries.indexOf(live);
    if (index < 0 && last.key) index = entries.findIndex((e) => e.role === "user" && e.stableKey === last.key);
    if (index < 0) return false;
    const tail = entries.slice(index + 1).filter((e) => e.el && e.el.isConnected);
    const finalEntry = tail.length ? tail[tail.length - 1] : null;
    if (!finalEntry || finalEntry.role !== "assistant") return false;
    const fr = finalEntry.el.getBoundingClientRect();
    return fr.bottom > viewTop && fr.bottom <= viewBottom + Math.max(12, tolerance);
  }

  // ---- 目次の位置合わせ ----
  function placeRail() {
    const anyRail = railFeat("toc") || railFeat("minimap") || railFeat("jump") || railFeat("export");
    const showRail = !teamsCompact() && anyRail && (entries.length || accumulatedTargets().length || pairCache.size);
    if (!showRail) {
      rail.style.display = "none"; renderMap();
      if (listEl && listEl.hasAttribute("data-cpw-railpad")) { listEl.removeAttribute("data-cpw-railpad"); listEl.style.removeProperty("padding-right"); }
      return;
    }
    rail.style.display = "flex";
    const tocOn = railFeat("toc"), jumpOn = railFeat("jump");
    ticksBox.style.display = tocOn ? "" : "none";
    prevBtn.style.display = nextBtn.style.display = tocOn ? "" : "none";
    topBtn.style.display = jumpOn ? "" : "none";
    mdBtn.style.display = railFeat("export") ? "" : "none";
    const sr = scrollerRect();
    const comp = findComposer();
    const ref = entries.find((e) => e.role === "assistant");
    const color = getComputedStyle((ref && ref.content) || document.body).color;
    rail.style.color = color;
    // 本文の右端のすぐ右。スクロールバーにかからないよう、右端から 28px は空ける
    // 本文が目次の列の位置まで広がっているときは、会話の一覧の右に、重ならない分だけ余白を作る(製品名では分けない)。
    // 余白は一度広げたら縮めない(行ったり来たりを防ぐ)
    const railX = (c) => Math.max(sr.left + 8, Math.min(sr.right - 28 - 32, c + 20));
    if (listEl) {
      const pad = Number(listEl.getAttribute("data-cpw-railpad")) || 0;
      let need = isOfficePane() ? 64 : 0;
      const cr0 = contentRight();
      if (cr0) {
        const over = cr0 + 12 - railX(cr0);
        if (over > 0) need = Math.max(need, Math.min(240, pad + Math.ceil(over) + 8));
      }
      if (need > pad) {
        listEl.setAttribute("data-cpw-railpad", String(need));
        listEl.style.setProperty("padding-right", need + "px", "important");
        listEl.style.setProperty("box-sizing", "border-box", "important");
      }
    }
    const cr = contentRight() || sr.right - 60;
    const x = railX(cr);
    const top = Math.max(sr.top, 0, headerBottom()) + 12;
    const bottom = Math.min(comp ? composerTop(comp) - 16 : sr.bottom - 12, window.innerHeight - 12);
    const maxH = Math.max(120, Math.round(bottom - top));
    rail.style.left = Math.round(x) + "px";
    rail.style.top = Math.round(top) + "px";
    rail.style.maxHeight = maxH + "px";
    rail.style.height = "";
    const shownBtns = [...rail.querySelectorAll(":scope > .cpw-rb")].filter((b) => b.style.display !== "none").length;
    const avail = Math.max(40, maxH - shownBtns * 36);
    const gap = Math.max(10, Math.min(22, avail / Math.max(1, tickEls.length)));
    tickEls.forEach((d) => { d.style.height = gap + "px"; });
    const line = Math.max(sr.top, 0) + 80;
    let cur = 0;
    let foundLive = false;
    navTargets.forEach((e, i) => {
      if (!e.el || !e.el.isConnected) return;
      if (!foundLive) { cur = i; foundLive = true; }
      if (e.el.getBoundingClientRect().top <= line) cur = i;
    });
    const atEnd = atConversationEnd();
    if (atEnd && navTargets.length) cur = navTargets.length - 1;
    tickEls.forEach((d, i) => d.classList.toggle("on", i === cur));
    lastCur = cur; lastAtEnd = atEnd;
    try { updatePosition(cur, atEnd); updateRailExtras(); } catch (_) {}
    if (tickEls[cur]) {
      const tb = ticksBox.getBoundingClientRect(), dr = tickEls[cur].getBoundingClientRect();
      if (dr.top < tb.top || dr.bottom > tb.bottom) ticksBox.scrollTop += dr.top - tb.top - tb.height / 2;
    }
    renderMap();
    if (mapEl && mapEl.style.display !== "none") {
      mapEl.style.color = color; mapEl.style.background = pageBg(color);
      mapEl.style.left = Math.max(8, Math.round(x - 300 - 10)) + "px";
      mapEl.style.top = Math.round(top) + "px";
      mapEl.style.height = maxH + "px";
      let mcur = -1;
      mapItems.forEach((it, i) => { const el = it.type === "prompt" ? it.e.el : it.el; if (el && el.isConnected && el.getBoundingClientRect().top <= line) mcur = i; });
      if (atEnd) {
        for (let i = mapItems.length - 1; i >= 0; i--) {
          if (mapItems[i].type === "prompt") { mcur = i; break; }
        }
      }
      mapItems.forEach((it, i) => it.row && it.row.classList.toggle("on", i === mcur));
      const r = mapItems[mcur] && mapItems[mcur].row;
      if (r && lastMapCur !== mcur) {
        lastMapCur = mcur;
        const lb = mapList.getBoundingClientRect(), rb = r.getBoundingClientRect();
        if (rb.top < lb.top || rb.bottom > lb.bottom) mapList.scrollTop += rb.top - lb.top - lb.height / 2;
      }
    }
  }

  // ---- Markdown への変換 ----
  function conv(n, ctx) {
    if (n.nodeType === 3) return n.nodeValue.replace(/\s+/g, " ");
    if (n.nodeType !== 1) return "";
    const el = n;
    if (ctx.exclude && ctx.exclude.includes(el)) return "";
    if (el.matches(SKIP_SEL)) return "";
    const kids = (c = ctx) => [...el.childNodes].map((k) => conv(k, c)).join("");
    const tag = el.tagName;
    switch (tag) {
      case "H1": case "H2": case "H3": case "H4": case "H5": case "H6": {
        const lv = Math.min(6, Number(tag[1]) + (ctx.shift || 0));
        return `\n\n${"#".repeat(lv)} ${kids().trim()}\n\n`;
      }
      case "P": return `\n\n${kids().trim()}\n\n`;
      case "DIV": case "SECTION": case "ARTICLE": return `\n${kids()}\n`;
      case "BR": return "  \n";
      case "HR": return "\n\n---\n\n";
      case "STRONG": case "B": { const t = kids().trim(); return t ? `**${t}**` : ""; }
      case "EM": case "I": { const t = kids().trim(); return t ? `*${t}*` : ""; }
      case "DEL": case "S": { const t = kids().trim(); return t ? `~~${t}~~` : ""; }
      case "CODE": return "`" + el.textContent + "`";
      case "PRE": {
        const code = el.querySelector("code");
        const m = ((code && code.className) || el.className || "").match(/language-([\w+#-]+)/);
        return `\n\n\`\`\`${m ? m[1] : ""}\n${el.textContent.replace(/\n$/, "")}\n\`\`\`\n\n`;
      }
      case "A": {
        const t = kids().trim(), h = el.getAttribute("href") || "";
        return /^https?:/i.test(h) ? `[${t || h}](${h})` : t;
      }
      case "IMG": { const s = el.getAttribute("src") || ""; return /^https?:/i.test(s) ? `![${el.alt || ""}](${s})` : ""; }
      case "BLOCKQUOTE": return "\n\n" + kids().trim().split("\n").map((l) => "> " + l).join("\n") + "\n\n";
      case "UL": case "OL": {
        const d = ctx.depth || 0;
        let i = (Number(el.getAttribute("start")) || 1) - 1;
        const lines = [...el.children].filter((c) => c.tagName === "LI").map((li) => {
          i++;
          const body = [...li.childNodes].map((c) => conv(c, { ...ctx, depth: d + 1 })).join("").trim().replace(/\n{2,}/g, "\n");
          return "  ".repeat(d) + (tag === "OL" ? `${i}. ` : "- ") + body;
        });
        return (d ? "\n" : "\n\n") + lines.join("\n") + (d ? "" : "\n\n");
      }
      case "TABLE": {
        const rows = [...el.querySelectorAll("tr")].map((tr) => [...tr.children].map((td) =>
          [...td.childNodes].map((c) => conv(c, ctx)).join("").trim().replace(/\n+/g, "<br>").replace(/\|/g, "\\|")));
        if (!rows.length) return "";
        const w = Math.max(...rows.map((r) => r.length));
        const line = (r) => "| " + Array.from({ length: w }, (_, k) => r[k] || "").join(" | ") + " |";
        return "\n\n" + [line(rows[0]), "| " + Array(w).fill("---").join(" | ") + " |", ...rows.slice(1).map(line)].join("\n") + "\n\n";
      }
      default: return kids();
    }
  }
  const tidy = (s) => s.replace(/[ \t]+\n/g, "\n").replace(/\n{3,}/g, "\n\n").trim();

  // ---- 応答1件を Markdown でコピー ----
  const copiedAt = new WeakMap();
  async function copyText(text) {
    try { await navigator.clipboard.writeText(text); return true; } catch (_) {}
    const ta = document.createElement("textarea");
    ta.value = text; ta.setAttribute("readonly", "");
    ta.style.cssText = "position:fixed;left:-9999px;top:0;opacity:0;";
    document.body.appendChild(ta); ta.select();
    let ok = false;
    try { ok = document.execCommand("copy"); } catch (_) {}
    ta.remove();
    return ok;
  }
  async function copyResponse(e) {
    const ok = await copyText(tidy(conv(e.content, {})) + "\n");
    if (ok) copiedAt.set(e.el, Date.now());
    reposition();
    setTimeout(reposition, 1600);
    return ok;
  }

  // ---- 文字数・星・コピーのボタン ----
  const fmtN = (n) => n.toLocaleString("ja-JP") + " 文字";
  let view = null;   // 表示してよい範囲（会話の部分のうち、入力欄より上）
  const inView = (x, y, h) => view && y >= view.top && y + (h || 14) <= view.bottom && x >= view.left - 40 && x <= view.right + 40;
  function addCount(n, right, top, prefix, extraClass) {
    if (!inView(right, top)) return null;
    const s = document.createElement("span"); s.className = "cpw-cnt" + (extraClass ? " " + extraClass : "");
    s.textContent = (prefix || "") + fmtN(n); s.title = "空白と改行を除いた文字数";
    layer.appendChild(s);
    // 右端を基準に置くバッジは、padding/border を含む最終クラスを付けてから幅を測る。
    // 後付けすると、その増加分だけ右へ伸びて日付・操作列へ重なる。
    s.style.left = Math.round(right - s.getBoundingClientRect().width) + "px";
    s.style.top = Math.round(top) + "px";
    return s;
  }
  function addBtn(x, y, html, cls, label, onClick) {
    if (!inView(x, y, 28)) return null;
    const b = document.createElement("button");
    b.type = "button"; b.className = "cpw-ib " + (cls || ""); b.innerHTML = html;
    b.setAttribute("aria-label", label);
    b.addEventListener("mouseenter", () => showTip(b, label, true));
    b.addEventListener("mouseleave", hideTip);
    b.addEventListener("click", async (ev) => { ev.preventDefault(); ev.stopPropagation(); await onClick(b); });
    layer.appendChild(b);
    b.style.left = Math.round(x) + "px"; b.style.top = Math.round(y) + "px";
    return b;
  }
  // そのやり取りの、プロンプトの下に並ぶ操作ボタン（日付・編集・コピー など）
  const USER_ACTION_DATE_RE = /(?:\b(?:today|yesterday)\b|\b\d{1,2}:\d{2}\b|\b\d{4}[\/-]\d{1,2}[\/-]\d{1,2}\b|\b\d{1,2}[\/-]\d{1,2}\b|\d{1,2}\s*月\s*\d{1,2}\s*日|\d{1,2}\s*月\s*[,，]?\s*\d{1,2}:\d{2}|今日|昨日)/i;
  const USER_ACTION_RE = /編集|edit|コピー|copy|ブックマーク|bookmark|保存|save|共有|share|削除|delete|その他|more options/i;
  const USER_ACTION_BAR_SEL = "[role='toolbar'].fai-UserMessage__actionBar,[role='toolbar'][aria-label*='クイック アクション'],[role='toolbar'][aria-label*='quick action' i]";
  function userActions(e, bubbleBottom) {
    let right = -1, left = Infinity, cy = 0, dateLeft = Infinity, dateRight = -1, dateCy = 0;
    // 実画面では日付・操作列が発言要素の兄弟になる版がある。発言自身だけでなく、
    // 同じやり取りを包む最小の祖先まで探索し、別のやり取りへは広げない。
    const scopes = [e.el];
    for (let p = e.el.parentElement, i = 0; p && p !== document.body && p !== listEl && i < 6; p = p.parentElement, i++) {
      scopes.push(p);
      if (p.querySelector(RESP_SEL + "," + CONTENT_SEL)) break;
    }
    // 現行 Copilot Chat の日付・編集・コピー・ブックマーク列は、発言 article の子にある
    // Popper の絶対配置ツールバー。transform 後の getBoundingClientRect() が実際の表示範囲なので、
    // 個々のアイコンや「12 月 2」という日付文字列を推測せず、表示中のツールバー全体を予約する。
    const article = e.el.closest?.("[role='article']");
    const actionBars = [...new Set([...(article ? article.querySelectorAll(USER_ACTION_BAR_SEL) : []), ...scopes.flatMap((s) => [...s.querySelectorAll(USER_ACTION_BAR_SEL)])])];
    const shownBars = actionBars.map((bar) => {
      const r = bar.getBoundingClientRect(), cs = getComputedStyle(bar);
      const hidden = !r.width || !r.height || cs.display === "none" || cs.visibility === "hidden" || Number(cs.opacity) === 0 || bar.getAttribute("aria-hidden") === "true";
      return hidden ? null : { bar, r };
    }).filter(Boolean).filter(({ r }) => {
      const er = (article || e.el).getBoundingClientRect();
      return r.bottom >= er.top - 24 && r.top <= er.bottom + 120 && r.right >= er.left - 120 && r.left <= er.right + 120;
    });
    if (shownBars.length) {
      // 同じ article 内に補助ツールバーが複数ある場合は、本文下端に最も近いものを使う。
      const picked = shownBars.sort((a, b) => Math.abs(a.r.top - bubbleBottom) - Math.abs(b.r.top - bubbleBottom))[0], r = picked.r;
      return { left: r.left, right: r.right, cy: r.top + r.height / 2, toolbar: r, toolbarEl: picked.bar };
    }
    const buttons = [...new Set(scopes.flatMap((s) => [...s.querySelectorAll("button,[role='button']")]))];
    const near = [];
    for (const b of buttons) {
      if (e.excludes.some((x) => x.contains(b)) || b.closest(MINE_SEL)) continue;
      const r = b.getBoundingClientRect();
      const label = [b.getAttribute("aria-label"), b.getAttribute("title"), b.textContent].filter(Boolean).join(" ");
      if (!r.width || r.top < bubbleBottom - 44 || r.top > bubbleBottom + 80) continue;
      if (r.right < e.el.getBoundingClientRect().left - 120 || r.left > e.el.getBoundingClientRect().right + 120) continue;
      near.push({ b, r, label, recognized: USER_ACTION_RE.test(label) || USER_ACTION_DATE_RE.test(label) });
    }
    // 新しい Copilot UI ではアイコンのラベルが遅れて入ることがある。1つでも標準操作を
    // 識別できた列、または同じ高さに2個以上並ぶ小ボタン列は、列全体を予約する。
    const recognized = near.filter((x) => x.recognized);
    const actionRow = recognized.length ? near.filter((x) => recognized.some((y) => Math.abs(y.r.top - x.r.top) <= 10))
      : near.filter((x) => x.r.width <= 72 && x.r.height <= 48 && near.some((y) => y !== x && Math.abs(y.r.top - x.r.top) <= 8));
    for (const { r } of actionRow) {
      left = Math.min(left, r.left);
      if (r.right > right) { right = r.right; cy = r.top + r.height / 2; }
    }
    // Copilot の日付は操作ボタンの左側にある文字要素で、button ではない版と、
    // 日付自体が button の中に入る版がある。要素の箱は操作列全幅になることもあるため、
    // 短い日付テキストそのものの Range を測り、文字数を日付の左へ確実に退避する。
    const seenDateText = new Set(), addDateRect = (r) => {
      if (!r || !r.width || r.height > 44 || r.top < bubbleBottom - 44 || r.top > bubbleBottom + 80) return;
      const er = e.el.getBoundingClientRect();
      if (r.right < er.left - 120 || r.left > er.right + 120) return;
      const mid = r.top + r.height / 2;
      if (right > 0 && Math.abs(mid - cy) > 18) return;
      dateLeft = Math.min(dateLeft, r.left); dateRight = Math.max(dateRight, r.right); dateCy = mid;
    };
    for (const scope of scopes) {
      const walker = document.createTreeWalker(scope, NodeFilter.SHOW_TEXT);
      for (let n = walker.nextNode(); n; n = walker.nextNode()) {
        if (seenDateText.has(n)) continue; seenDateText.add(n);
        const p = n.parentElement; if (!p || p.closest(MINE_SEL)) continue;
        const text = oneLine(n.nodeValue); if (!text || text.length > 40 || !USER_ACTION_DATE_RE.test(text)) continue;
        try {
          const rg = document.createRange(); rg.selectNodeContents(n);
          const rs = [...rg.getClientRects()].filter((r) => r.width && r.height);
          rs.forEach(addDateRect); rg.detach?.();
        } catch (_) {}
      }
    }
    // time/datetime が空の子要素を持つ場合の補完。クリック可能な日付も除外しない。
    const dateNodes = [...new Set(scopes.flatMap((s) => [...s.querySelectorAll("time,[datetime]")]))];
    for (const x of dateNodes) {
      if (x.closest(MINE_SEL)) continue;
      const text = oneLine(x.textContent || x.getAttribute("datetime"));
      if (!text || text.length > 40 || !USER_ACTION_DATE_RE.test(text)) continue;
      addDateRect(x.getBoundingClientRect());
    }
    if (dateRight > 0) { left = Math.min(left, dateLeft); right = Math.max(right, dateRight); if (!cy) cy = dateCy; }
    const toolbarEl = actionRow.length && actionRow.every((x) => x.b.parentElement === actionRow[0].b.parentElement) ? actionRow[0].b.parentElement : null;
    return right > 0 ? { left, right, cy, toolbarEl } : null;
  }
  const RESP_ACTION_RE = /コピー|copy|いいね|よくない|役に立|like|dislike|thumb|feedback|再生成|regenerate|共有|share/i;
  const RESPONSE_ACTION_BAR_SEL = "[role='toolbar'][data-automation-id='copilot-message-actions'],[role='toolbar']";
  const CARD_LIKE_SEL = "figure,table,pre,blockquote,[class*='card' i],[data-testid*='card' i],[class*='file' i],[data-testid*='file' i],[class*='reference' i],[data-testid*='reference' i]";
  function responseActionRowHost(buttons, limit) {
    const live = (buttons || []).filter((b) => b && b.isConnected);
    if (!live.length) return null;
    // Use the deepest common container of the actual native action buttons.  role=toolbar is
    // often a full-width shell; anchoring to that shell put the Markdown button in the far
    // bottom-right corner.  The inner button row stays beside Copy/Like/Dislike instead.
    for (let p = live[0].parentElement; p; p = p.parentElement) {
      if (live.every((b) => p.contains(b))) return p;
      if (p === limit) break;
    }
    return null;
  }
  function responseActions(e) {
    if (!e || !e.el || !e.content) return null;
    const er = e.el.getBoundingClientRect(), cr = e.content.getBoundingClientRect();
    const cands = [];
    for (const tb of e.el.querySelectorAll(RESPONSE_ACTION_BAR_SEL)) {
      if (tb.closest(MINE_SEL) || !shownEl(tb)) continue;
      const card = tb.closest(CARD_LIKE_SEL);
      if (card && card !== e.el && e.content.contains(card)) continue;
      const r = tb.getBoundingClientRect();
      // 回答本文の末尾より上にあるツールバーは、状態行・確認カード・ファイルカード側の操作列。
      if (r.top < cr.bottom - 56 || r.top > er.bottom + 12) continue;
      const buttons = [...tb.querySelectorAll("button,[role='button']")].filter(shownEl);
      if (!buttons.length) continue;
      const labels = buttons.map((b) => [b.getAttribute("aria-label"), b.getAttribute("title"), b.textContent].join(" ")).join(" ");
      // Copilot 標準の回答操作（コピー・評価・再生成など）がない列は採用しない。
      // これにより「応答しています」や承認確認のボタン行の上には出さない。
      if (!RESP_ACTION_RE.test(labels)) continue;
      const score = 1000 + Math.round(r.top) + Math.min(20, buttons.length);
      cands.push({ tb, r, buttons, score, kind: "toolbar" });
    }
    if (cands.length) {
      const x = cands.sort((a, b) => b.score - a.score)[0];
      const right = Math.max(x.r.left, ...x.buttons.map((b) => b.getBoundingClientRect().right));
      return { right, cy: x.r.top + x.r.height / 2, kind: x.kind, host: responseActionRowHost(x.buttons, x.tb) || x.tb };
    }
    // role=toolbar がない版では、回答の末尾付近にあるコピー・評価ボタンの行を使う。
    const buttons = [...e.el.querySelectorAll("button,[role='button']")].filter((b) => {
      if (b.closest(MINE_SEL) || !shownEl(b)) return false;
      const card = b.closest(CARD_LIKE_SEL); if (card && card !== e.el && e.content.contains(card)) return false;
      const r = b.getBoundingClientRect(), lab = [b.getAttribute("aria-label"), b.getAttribute("title"), b.textContent].join(" ");
      return RESP_ACTION_RE.test(lab) && r.top >= cr.bottom - 80 && r.top <= er.bottom + 12;
    });
    if (!buttons.length) return null;
    const lastTop = Math.max(...buttons.map((b) => b.getBoundingClientRect().top));
    const row = buttons.filter((b) => Math.abs(b.getBoundingClientRect().top - lastTop) <= 8);
    const rects = row.map((b) => b.getBoundingClientRect());
    const host = responseActionRowHost(row, e.el);
    // If the only common container is the whole response, waiting for the real action row is
    // safer than placing a control at an unrelated response corner.
    if (!host || host === e.el) return null;
    return { right: Math.max(...rects.map((r) => r.right)), cy: rects.reduce((n, r) => n + r.top + r.height / 2, 0) / rects.length, kind: "button-row", host };
  }
  function prepareLocalHost(host, kind) {
    if (!host) return null;
    host.setAttribute("data-cpw-local-host", kind || "toolbar");
    // 一度 relative 化した後の computedStyle は relative になるため、毎回 toggle すると
    // 2回目の同期で印が外れて絶対配置の基準が祖先へ飛ぶ。元が static の印は保持する。
    if (kind === "response-toolbar") host.removeAttribute("data-cpw-local-static");
    else if (!host.hasAttribute("data-cpw-local-static") && getComputedStyle(host).position === "static") host.setAttribute("data-cpw-local-static", "");
    return host;
  }
  // プロンプトの文字数と回答の Markdown コピーは、それぞれの標準ツールバーの子に置く。
  // viewport 固定レイヤーへ座標を写さないので、スクロールイベントと rAF の間に遅れず、
  // 元の発言・回答が画面外へ出れば同じフレームで一緒に画面外へ出る。
  function syncLocalTurnTools() {
    if (covered()) {
      document.querySelectorAll(".cpw-local-prompt-count,.cpw-local-md").forEach((x) => x.remove());
      document.querySelectorAll("[data-cpw-local-host]").forEach((x) => { x.removeAttribute("data-cpw-local-host"); x.removeAttribute("data-cpw-local-static"); });
      return;
    }
    const liveCounts = new Set(), liveMd = new Set(), liveHosts = new Set();
    for (const e of entries) {
      if (!e.el || !e.el.isConnected) continue;
      if (e.role === "user" && T.count && Number.isFinite(e.count) && e.count > 0) {
        const pb = promptBox(e); if (!pb) continue;
        const ua = userActions(e, pb.bubble.bottom);
        let host = ua && ua.toolbarEl;
        let kind = "toolbar";
        // 日付・操作列がまだ未生成の瞬間だけ、現行 Bebop 吹き出し自身へ退避する。
        // この host は本文だけを含み、開閉ボタンは兄弟なので標準操作の配置を変えない。
        if (!host) {
          const oneDriveArticle = e.el.matches?.("article.user-message,[role='article'].user-message") ? e.el
            : e.el.querySelector?.("article.user-message,[role='article'].user-message");
          if (oneDriveArticle) { host = oneDriveArticle.querySelector(".user-message__message") || oneDriveArticle; kind = "bubble"; }
          const area = userArea(e);
          // Bebop の吹き出し自身を置き場にすると、文字数の札のために付ける overflow:visible が
          // Copilot の折りたたみ(行数で切る仕組み)を壊し、長いプロンプトが最初から全部広がる・
          // 下の回答に重なる・position:relative で開閉ボタンを覆う、の3つが起きていた(2026-12-15 実画面)。
          // 吹き出しには触れず、その親を置き場にする。
          if (!host && area && area.matches(".fai-UserMessage__message.fai-BebopUserMessage__message")) { host = area.parentElement || null; kind = "bubble-wrap"; }
          else if (!host && area && area.matches(".user-message__message")) { host = area; kind = "bubble"; }
        }
        if (host) {
          prepareLocalHost(host, kind); liveHosts.add(host);
          let s = [...host.children].find((x) => x.classList && x.classList.contains("cpw-local-prompt-count"));
          if (!s) { s = document.createElement("span"); s.className = "cpw-local-prompt-count"; host.appendChild(s); }
          const text = fmtN(e.count); if (s.textContent !== text) s.textContent = text;
          s.title = "空白と改行を除いた文字数"; liveCounts.add(s);
        }
      }
      if (e.role === "assistant" && T.copyMd) {
        const a = responseActions(e), host = a && a.host; if (!host) continue;
        prepareLocalHost(host, "response-toolbar"); liveHosts.add(host);
        let b = [...host.children].find((x) => x.classList && x.classList.contains("cpw-local-md"));
        if (!b) {
          b = document.createElement("button"); b.type = "button"; b.className = "cpw-local-md"; b.innerHTML = ICON_COPY_MD;
          b.addEventListener("mouseenter", () => showTip(b, b.getAttribute("aria-label"), true));
          b.addEventListener("mouseleave", hideTip);
          b.addEventListener("click", async (ev) => {
            ev.preventDefault(); ev.stopPropagation(); const cur = b._cpwEntry;
            const ok = cur && await copyResponse(cur); if (ok && cur) copiedAt.set(cur.el, Date.now());
            showTip(b, ok ? "コピーしました" : "コピーできませんでした", true);
          });
          host.appendChild(b);
        }
        b._cpwEntry = e;
        const done = Date.now() - (copiedAt.get(e.el) || 0) < 1500;
        b.innerHTML = done ? ICON_CHECK : ICON_COPY_MD;
        b.setAttribute("aria-label", done ? "コピーしました" : "この応答を Markdown でコピー");
        b.dataset.cpwCopyAnchor = a.kind; liveMd.add(b);
      }
    }
    document.querySelectorAll(".cpw-local-prompt-count").forEach((x) => { if (!liveCounts.has(x)) x.remove(); });
    document.querySelectorAll(".cpw-local-md").forEach((x) => { if (!liveMd.has(x)) x.remove(); });
    document.querySelectorAll("[data-cpw-local-host]").forEach((x) => {
      if (!liveHosts.has(x)) { x.removeAttribute("data-cpw-local-host"); x.removeAttribute("data-cpw-local-static"); }
    });
  }
  function placeOverlay() {
    layer.textContent = "";
    layer.style.color = rail ? rail.style.color : "";
    const sr = scrollerRect();
    const comp = findComposer();
    const cf = comp ? composerFrame(comp) : null;
    view = { left: sr.left, right: sr.right, top: Math.max(0, sr.top, headerBottom()), bottom: Math.min(window.innerHeight, comp ? composerTop(comp) - 4 : sr.bottom) };
    placeComposerInfo(comp, cf);
  }


  // ---- 入力欄の右下：Enter キーの動きと入力中の文字数 ----
  function placeComposerInfo(comp, cf) {
    if (!comp || !cf || !layer) return;
    const box = cf.box;
    const er = comp.getBoundingClientRect();
    const bottomBtns = cf.btns.map((b) => b.getBoundingClientRect()).filter((r) => r.width && r.bottom >= box.bottom - 48 && r.left > box.left + box.width / 2);
    let right = bottomBtns.length ? Math.min(...bottomBtns.map((r) => r.left)) - 10 : box.right - 12;
    const cy = bottomBtns.length ? bottomBtns.reduce((a, r) => a + r.top + r.height / 2, 0) / bottomBtns.length : box.bottom - 14;
    const g = document.createElement("div"); g.className = "cpw-cinfo";
    const n = T.composerCount ? countChars(comp.tagName === "TEXTAREA" ? comp.value : visibleText(comp)) : 0;
    if (n) {
      const raw = comp.tagName === "TEXTAREA" ? comp.value : visibleText(comp);
      const s = document.createElement("span"); s.className = "cpw-cnt"; s.textContent = "入力中 " + fmtN(n);
      s.title = "空白と改行を除いた文字数です(空白・改行を含めると " + [...raw].length.toLocaleString("ja-JP") + " 文字)。\nCopilot の入力の上限は、別の数え方で判定されるため、この数字とは一致しません";
      g.appendChild(s);
    }
    const nl = enterNewline();
    const k = document.createElement("span"); k.className = "cpw-enter";
    k.textContent = nl ? "Enterキーで改行" : "Enterキーで送信";
    k.title = nl ? "Enter で改行、Ctrl+Enter で送信します（拡張機能の設定で変えられます）" : "Enter で送信、Shift+Enter で改行します（拡張機能の設定で変えられます）";
    g.appendChild(k);
    layer.appendChild(g);
    const gr = g.getBoundingClientRect();
    let left = right - gr.width, top = cy - gr.height / 2;
    const overlap = left < er.right - 2 && left + gr.width > er.left + 2 && top < er.bottom - 2 && top + gr.height > er.top + 2;
    if (overlap) {
      g.classList.add("outside");
      g.style.background = pageBg(getComputedStyle(comp).color);
      const w2 = g.getBoundingClientRect().width, h2 = g.getBoundingClientRect().height;
      left = box.right - w2 - 6;
      top = box.bottom + 3;
      if (top + h2 > window.innerHeight - 1) top = box.top - h2 - 3;
    }
    g.style.left = Math.round(Math.max(2, left)) + "px";
    g.style.top = Math.round(Math.max(2, top)) + "px";
  }
  // ==== 見た目のテーマ(カスタム)用:入力欄の外枠・添付の表示・切り替えのボタン ====
  function composerFrameEl(ed) {
    const er = ed.getBoundingClientRect();
    const exact = ed.closest("[data-cluster='chat-input.root']");
    if (exact) return exact;
    for (let p = ed.parentElement, i = 0; p && i < 10 && p !== document.body; p = p.parentElement, i++) {
      const r = p.getBoundingClientRect();
      if (r.width >= er.width && r.height > Math.min(er.height, 200) + 8 && [...p.querySelectorAll("button,[role='button']")].some(shownEl)) return p;
    }
    return null;
  }
  function customPal() {
    const html = document.documentElement;
    if (html.getAttribute("data-cpw-look") !== "custom" || typeof CPW_LOOK === "undefined" || !CPW_LOOK.THEMES || !CPW_LOOK.THEMES.custom) return null;
    return CPW_LOOK.THEMES.custom[/dark/.test(getComputedStyle(html).colorScheme || "") ? "dark" : "light"];
  }
  function attachCss() {
    const html = document.documentElement;
    let st = document.getElementById("cpw-attach-style");
    const p = customPal();
    if (!p) { if (st) st.remove(); return false; }
    const css = `/* 入力欄の本来の外枠(貼り付けた画像の一覧も含む箱)。外側に枠と地の色を付け、内側の枠の線と影は消す */
      html[data-cpw-look="custom"] [data-cpw-cwrap]{ background-color:${p.card} !important; border:1px solid ${p.stroke[1]} !important; border-radius:16px !important; box-shadow:${p.shadow} !important; }
      html[data-cpw-look="custom"] [data-cpw-cwrap]:focus-within{ border-color:${p.focusStroke || p.brand} !important; box-shadow:0 0 0 3px ${p.focusRing || p.ring},${p.shadow} !important; }
      html[data-cpw-look="custom"] [data-cpw-cwrap] [data-cpw-cwpath]{ background-color:transparent !important; border-color:transparent !important; box-shadow:none !important; }
      html[data-cpw-look="custom"] [data-cpw-cwrap] [data-cpw-cwpath]::before,html[data-cpw-look="custom"] [data-cpw-cwrap] [data-cpw-cwpath]::after{ border-color:transparent !important; background:transparent !important; box-shadow:none !important; }
      /* 添付カード列と入力欄の境界に Copilot 側が置く区切り線だけを消す。外枠とカード自身の枠は残す。 */
      html[data-cpw-look="custom"] [data-cpw-cwrap] > hr,html[data-cpw-look="custom"] [data-cpw-cwrap] [data-cpw-cwpath] > hr{ display:none !important; }
      html[data-cpw-look="custom"] [data-cpw-cwrap] [data-cpw-composer], html[data-cpw-look="custom"] [data-cpw-cwrap] [data-cpw-composer]:focus-within{ border-color:transparent !important; box-shadow:none !important; background-color:transparent !important; }
      /* ダークモード側の部品固有スタイルより確実に優先する。印付けは下の markAttachChips が画面構造を確認して行う。 */
      html[data-cpw-look="custom"] [data-cpw-attach]{ background-color:${p.brand} !important; background-image:${p.band} !important; color:#fff !important;
        border-color:transparent !important; border-radius:999px !important; text-decoration:none !important; }
      html[data-cpw-look="custom"] [data-cpw-attach] :is(div,span,a,u,p,small,strong,b,i,button,[role='button']){ color:#fff !important; background-color:transparent !important;
        background-image:none !important; border-color:transparent !important; }
      /* カードの外側だけをグラデーションにし、画像サムネイルそのものへ背景やフィルターを当てない。 */
      html[data-cpw-look="custom"] [data-cpw-attach] :is(img,canvas,picture,video){ background-image:none !important; filter:none !important; }
      html[data-cpw-look="custom"] [data-cpw-attach]::before,html[data-cpw-look="custom"] [data-cpw-attach]::after{ background:transparent !important; border-color:transparent !important; }`;
    if (!st) { st = document.createElement("style"); st.id = "cpw-attach-style"; (document.head || html).appendChild(st); }
    if (st.textContent !== css) st.textContent = css;
    return true;
  }
  const syncAttr = (attr, set) => { document.querySelectorAll("[" + attr + "]").forEach((e) => { if (!set.has(e)) e.removeAttribute(attr); }); set.forEach((e) => { if (!e.hasAttribute(attr)) e.setAttribute(attr, ""); }); };
  // ---- 添付の表示 ----
  // Copilot Chat では、「コンテンツの追加」やファイルの添付で入ったアイテムは、文字を打つ部分(入力欄)の中に、文字と並んで置かれる。
  // その箱には、Copilot が "reference-" で始まる id を付けている(送信済みのプロンプトの中も同じ)。
  // 以前は「文字を打つ部分の中のものは候補から外す」作りだったため、添付が見つからなかった(診断の attachChips が 0)。
  // コンテキスト追加で Copilot 自身が付けた reference / attachment / context-chip の印だけを使う。
  // ファイル名らしい文字を探す予備判定は使わない。入力した「README.md」や ZIP の構造ツリーを
  // 添付カプセルと取り違えないため。
  const REF_SEL = "[id^='reference-'],[id^='m365-reference-'],[id^='context-reference-'],[data-testid*='reference' i],[data-testid*='attachment' i],[data-testid*='context-chip' i]";
  const UPLOAD_CARD_SEL = "[data-testid*='upload-card' i],[data-testid*='file-card' i],[data-testid*='attachment-card' i],[class*='upload-card' i],[class*='file-card' i],[class*='attachment-card' i]";
  function shownTextOf(el) {
    let t = "";
    const w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
    for (let n = w.nextNode(), k = 0; n && k < 200; n = w.nextNode(), k++) {
      const v = n.nodeValue; if (!v.trim()) continue;
      const p = n.parentElement; if (!p) continue;
      if (p.checkVisibility ? !p.checkVisibility({ opacityProperty: true, visibilityProperty: true }) : !p.getClientRects().length) continue;
      const r = p.getBoundingClientRect(); if (r.width < 2 || r.height < 2) continue;
      t += v;
    }
    return oneLine(t);
  }
  const attachDiag = { rejected: [], how: "", probes: [] };
  const STRUCT_SEPARATE_SEL = "[contenteditable='false'],[data-lexical-decorator='true'],[data-slate-void='true'],[data-testid*='chip' i],[data-testid*='mention' i]";
  const STRUCT_ICON_SEL = "img,svg,canvas,[role='img'],[class*='icon' i]";
  // reference- の箱から、見た目の箱(アイコンと名前をまとめて包む、背の低い箱)を選ぶ
  function refChip(ref) {
    let best = null;
    for (let el = ref, i = 0; el && i < 4; el = el.parentElement, i++) {
      if (el.matches("[contenteditable='true'],[role='textbox'],[data-cpw-turn],[data-cpw-ububble]") || el.closest(MINE_SEL)) break;
      const r = el.getBoundingClientRect();
      if (r.height < 14 || r.height > 120 || r.width < 30 || r.width > 620) { if (best) break; continue; }
      if (el !== ref && oneLine(el.textContent) !== oneLine(ref.textContent)) break;   // ほかの文字まで含む箱には広げない
      best = el;
    }
    return best;
  }
  function underlinedName(el) {
    if (!el || !shownEl(el) || !oneLine(el.textContent)) return false;
    const cs = getComputedStyle(el);
    const deco = String(cs.textDecorationLine || cs.textDecoration || "").toLowerCase();
    const bw = parseFloat(cs.borderBottomWidth || "0");
    return deco.includes("underline") || (bw > 0 && cs.borderBottomStyle !== "none" && cs.borderBottomColor !== "transparent");
  }
  function separateKind(el, comp) {
    if (el.matches(STRUCT_SEPARATE_SEL)) return "self";
    const own = el.querySelector(STRUCT_SEPARATE_SEL); if (own) return "child";
    if (el.matches("button,[role='button'],[role='link'],[role='listitem'],a[href]")) return "interactive";
    const host = el.closest(STRUCT_SEPARATE_SEL);
    return host && comp.contains(host) ? "ancestor" : "";
  }
  // 現行 Copilot Chat では reference-* が付かないことがある。その場合だけ、入力部分の中にある
  // 「アイコン + 下線/点線の名前 + 編集不可の小部品」という3条件をすべて満たす箱を使う。
  // 3条件のどれかが欠ける普通の入力文字(README.md など)は対象にしない。
  function structuralChip(label, comp) {
    const lr = label.getBoundingClientRect();
    for (let el = label, i = 0; el && i < 6 && el !== comp; el = el.parentElement, i++) {
      if (el.closest(MINE_SEL)) return null;
      const r = el.getBoundingClientRect();
      if (r.height < 14 || r.height > 72 || r.width < 24 || r.width > 520) continue;
      const separate = separateKind(el, comp); if (!separate) continue;
      const icon = [...el.querySelectorAll(STRUCT_ICON_SEL)].find((x) => {
        if (!shownEl(x)) return false; const ir = x.getBoundingClientRect();
        const domBefore = !!(x.compareDocumentPosition(label) & Node.DOCUMENT_POSITION_FOLLOWING);
        return ir.width >= 6 && ir.height >= 6 && ir.width <= 64 && ir.height <= 64 && (domBefore || ir.right <= lr.left + 18);
      });
      if (!icon) continue;
      return { chip: el, icon, separate };
    }
    return null;
  }
  function markAttachChips() {
    const marked = new Set(); attachDiag.rejected = []; attachDiag.probes = [];
    let explicit = 0, structural = 0;
    const comp = attachCss() ? findComposer() : null;
    if (comp) {
      const frame = document.querySelector("[data-cpw-cwrap]") || composerFrameEl(comp);
      // 1) reference- / attachment / context-chip の明示的な箱(従来の安全な判定)
      const scopes = [frame || comp.parentElement, ...entries.filter((e) => e.role === "user" && e.el && e.el.isConnected).map((e) => e.el)];
      for (const sc of scopes) {
        if (!sc) continue;
        for (const ref of sc.querySelectorAll(REF_SEL)) {
          if (!shownEl(ref)) { if (attachDiag.rejected.length < 6) attachDiag.rejected.push("hidden:" + ref.tagName); continue; }
          if (ref.closest("[class*='CopilotMessage__content']")) continue;
          const c = refChip(ref);
          if (c) { marked.add(c); explicit++; }
          else if (attachDiag.rejected.length < 6) attachDiag.rejected.push("shape:" + ref.tagName + ":" + oneLine(ref.textContent).slice(0, 24));
        }
      }
      // 1b) 「画像とファイルをアップロード」で追加されるカードは reference-* を持たない版がある。
      // 入力欄の外枠内にあり、カード専用の testid/class と、サムネイルまたはファイル名を持つものだけを対象にする。
      if (frame) for (const seed of frame.querySelectorAll(UPLOAD_CARD_SEL)) {
        if (!shownEl(seed) || seed.closest(MINE_SEL + ",[role='dialog'],[role='menu'],[role='listbox']")) continue;
        const r = seed.getBoundingClientRect(), text = oneLine(seed.textContent);
        const media = !!seed.querySelector("img,canvas,picture,video,[role='img'],svg");
        const fileName = /\.[a-z0-9]{1,10}(?:\s|$)/i.test(text);
        if (r.width < 40 || r.width > 680 || r.height < 20 || r.height > 140 || (!media && !fileName)) {
          if (attachDiag.rejected.length < 6) attachDiag.rejected.push("upload-shape:" + seed.tagName + ":" + text.slice(0, 24));
          continue;
        }
        marked.add(seed); explicit++;
      }
      // 2) 明示的な id がない画面の補完。文字を打つ contenteditable の中だけを調べる。
      let seen = 0;
      for (const label of comp.querySelectorAll("span,a,u,p,small,strong,b,i,div")) {
        if (++seen > 800 || !underlinedName(label)) continue;
        const hit = structuralChip(label, comp);
        const probe = { tag: label.tagName, text: oneLine(label.textContent).slice(0, 48), icon: !!(hit && hit.icon), underline: true,
          separate: hit ? hit.separate : "", rect: (() => { const r = label.getBoundingClientRect(); return Math.round(r.width) + "x" + Math.round(r.height); })(), outcome: hit ? "matched" : "no-icon-or-separate" };
        if (attachDiag.probes.length < 12) attachDiag.probes.push(probe);
        if (hit) { if (!marked.has(hit.chip)) structural++; marked.add(hit.chip); }
        else if (attachDiag.rejected.length < 6) attachDiag.rejected.push("structure:" + label.tagName + ":" + probe.text.slice(0, 24));
      }
      attachDiag.how = [explicit ? "ref" : "", structural ? "icon+underline+separate" : ""].filter(Boolean).join("+");
    }
    syncAttr("data-cpw-attach", marked);
    return marked.size;
  }
  // ---- 色を、要素の style に直接(!important で)書き込む ----
  // Copilot 側の部品ごとの指定が強く、スタイルシートでは塗り替えられないため。もとの値を覚えておき、対象でなくなったら戻す
  const painted = new Map();   // 要素 → { 項目: [もとの値, もとの優先度] }
  const perf = { styleWrites: 0, decorationRuns: 0, measureRuns: 0, recent: [] };
  const noteWrite = () => { perf.styleWrites++; perf.recent.push(Date.now()); while (perf.recent.length && perf.recent[0] < Date.now() - 5000) perf.recent.shift(); };
  const restoreKey = (el, k, o) => { const want = o && o[0] ? o[0] : "", pri = o && o[0] ? o[1] : ""; if (el.style.getPropertyValue(k) === want && el.style.getPropertyPriority(k) === pri) return; if (want) el.style.setProperty(k, want, pri); else el.style.removeProperty(k); noteWrite(); };
  function paintAll(want) {
    painted.forEach((orig, el) => {
      const w = want.get(el);
      for (const k of Object.keys(orig)) if (!w || !(k in w)) { restoreKey(el, k, orig[k]); delete orig[k]; }
      if (!w) painted.delete(el);
    });
    want.forEach((props, el) => {
      const orig = painted.get(el) || {};
      for (const [k, v] of Object.entries(props)) {
        if (!(k in orig)) orig[k] = [el.style.getPropertyValue(k), el.style.getPropertyPriority(k)];
        if (el.style.getPropertyValue(k) !== v || el.style.getPropertyPriority(k) !== "important") { el.style.setProperty(k, v, "important"); noteWrite(); }
      }
      painted.set(el, orig);
    });
  }
  const segState = { groups: [], how: [] };
  function paintTheme() {
    const p = customPal(); const want = new Map();
    if (p) {
      // 添付の表示:濃紺→バーガンディーのカプセル。中の文字・アイコン・✕ は白、中の箱の地は透明
      document.querySelectorAll("[data-cpw-attach]").forEach((c) => {
        const inBubble = !!c.closest("[data-cpw-ububble],[data-cpw-turn='user']:not([data-cpw-uwide])");
        want.set(c, { "background-image": p.band, "background-color": p.brand, "color": "#fff", "border-color": "transparent", "border-radius": "999px",
          "box-shadow": inBubble ? "0 0 0 1px rgba(255,255,255,.55)" : "0 1px 4px rgba(0,0,0,.18)", "padding-left": "8px", "padding-right": "8px", "text-decoration": "none" });
        c.querySelectorAll("div,span,a,u,p,small,strong,b,i,button,[role='button']").forEach((d) => {
          want.set(d, { "color": "#fff", "background-color": "transparent", "background-image": "none", "text-decoration-color": "rgba(255,255,255,.6)", "border-color": "transparent" });
        });
        c.querySelectorAll("svg").forEach((d) => {
          const r = d.getBoundingClientRect();
          // 削除・種類アイコンだけを白くする。大きいインライン SVG は画像サムネイルなので着色しない。
          if (d.closest("button,[role='button']") || (r.width <= 32 && r.height <= 32)) want.set(d, { "color": "#fff" });
        });
      });
      // 切り替えのボタン:外枠は細い線、選んでいる側だけグラデーション、選んでいない側は落ち着いた色の文字だけ
      for (const g of segState.groups) {
        want.set(g.box, { "background-image": "none", "background-color": "transparent", "border": "1px solid " + p.stroke[1], "border-radius": "999px", "box-shadow": "none" });
        (g.deco || []).forEach((d) => want.set(d, { "opacity": "0", "background-color": "transparent", "background-image": "none", "border-color": "transparent", "box-shadow": "none" }));
        g.items.forEach((it) => {
          const on = it === g.on;
          want.set(it, on
            ? { "background-image": p.band, "background-color": p.brand, "color": "#fff", "border-color": "transparent", "border-radius": "999px", "box-shadow": "0 1px 3px rgba(0,0,0,.2)", "font-weight": "600", "outline": "none" }
            : { "background-image": "none", "background-color": "transparent", "color": p.fg[2], "border-color": "transparent", "border-radius": "999px", "box-shadow": "none", "font-weight": "400", "outline": "none" });
          it.querySelectorAll("*").forEach((d) => { if (d.tagName !== "svg" && d.tagName !== "path") want.set(d, { "color": "inherit", "background-color": "transparent", "background-image": "none", "border-color": "transparent", "box-shadow": "none" }); });
        });
      }
    }
    paintAll(want);
  }
  // 入力欄の本来の外枠:テーマの枠(data-cpw-composer)から外側へたどり、幅がほぼ同じで、枠の外に画像やファイルの表示を含む箱
  function markComposerWrap() {
    let wrap = null; const path = new Set();
    const frame = document.querySelector("[data-cpw-composer]");
    const exact = document.querySelector("[data-cluster='chat-input.root']");
    if (exact && frame && exact.contains(frame) && customPal()) {
      wrap = exact;
      for (let p = frame.parentElement; p && p !== exact; p = p.parentElement) path.add(p);
    }
    if (!wrap && frame && customPal()) {
      const fr = frame.getBoundingClientRect(); const kids = [];
      for (let p = frame.parentElement, i = 0; p && i < 6 && p !== document.body; p = p.parentElement, i++) {
        const r = p.getBoundingClientRect();
        if (r.width > fr.width + 48 || r.height > window.innerHeight * 0.8) break;
        if (listEl && (p === listEl || p.contains(listEl))) break;
        if (p.querySelectorAll("[contenteditable='true'],textarea").length > 1) break;
        const extra = [...p.querySelectorAll("img,canvas,[role='listitem'],[data-cpw-attach]")].some((x) => !frame.contains(x) && x.getBoundingClientRect().height > 8);
        if (extra && r.height > fr.height + 8) { wrap = p; break; }
        kids.push(p);
      }
      if (wrap) kids.forEach((k) => path.add(k));
    }
    syncAttr("data-cpw-cwrap", new Set(wrap ? [wrap] : [])); syncAttr("data-cpw-cwpath", path);
    return !!wrap;
  }
  // ---- 切り替えのボタン(ホーム/コード、チャット/Cowork など) ----
  // 対象は、role が tablist・radiogroup の箱か、入力欄の中の箱だけ。
  // 左の一覧(チャットの履歴・ピン留め)の項目は、選択中の印を持つので、以前は切り替えのボタンと間違えて塗っていた。一覧の中は対象にしない
  const SEG_ON = "[aria-selected='true'],[aria-checked='true'],[aria-pressed='true'],[aria-current='true'],[aria-current='page']";
  const SEG_ITEM = "button,[role='tab'],[role='radio'],[role='button'],[role='menuitemradio'],[role='switch'],a,label";
  const SEG_NOT = "[id^='cpw-'],[class*='cpw-'],[class*='CopilotMessage__content'],[role='menu'],[role='listbox'],[role='list'],[role='tree'],[role='grid'],ul,ol,table";
  const alphaOf = (c) => { const m = /rgba?\(([^)]+)\)/.exec(c || ""); if (!m) return 0; const v = m[1].split(",").map(Number); return v.length > 3 ? v[3] : 1; };
  function segGroupOf(g, inComposer) {
    if (!g || g === document.body || g.closest(SEG_NOT)) return null;
    if (!inComposer && !g.matches("[role='tablist'],[role='radiogroup']")) return null;
    if (g.querySelector("[contenteditable='true'],textarea,input[type='text']")) return null;
    const kids = [...g.children].filter(shownEl);
    const deco = kids.filter((c) => !oneLine(c.textContent) && !c.matches(SEG_ITEM) && !c.querySelector(SEG_ITEM));
    const rest = kids.filter((c) => !deco.includes(c));
    if (rest.length < 2 || rest.length > 4 || deco.length > 2) return null;
    const items = rest.map((c) => (c.matches(SEG_ITEM) ? c : (() => { const b = [...c.querySelectorAll(SEG_ITEM)].filter(shownEl); return b.length === 1 ? b[0] : null; })()));
    if (items.some((x) => !x)) return null;
    // 見えている文字で長さを見る(ボタンの中には、幅をそろえるための見えない文字が入っていることがある)
    if (items.some((c) => { const t = shownTextOf(c) || oneLine(c.getAttribute("aria-label") || ""); return !t || t.length > 12; })) return null;
    const r = g.getBoundingClientRect(); if (r.height > 48 || r.width > 420 || r.width < 40) return null;
    return { box: g, items, deco };
  }
  function pickOn(items) {
    const aria = items.filter((c) => c.matches(SEG_ON) || c.querySelector(SEG_ON));
    if (aria.length === 1) return { on: aria[0], how: "aria" };
    const cached = segState.groups.find((g) => g.items.length === items.length && g.items.every((x) => items.includes(x)) && g.on && g.on.isConnected);
    if (cached) return { on: cached.on, how: "keep-cached" };
    perf.measureRuns++;
    const html = document.documentElement; const saved = [];
    for (const it of items) for (const el of [it, ...it.querySelectorAll("*")]) { const orig = painted.get(el); if (orig) { const ks = Object.keys(orig); saved.push([el, ks.map((k) => [k, el.style.getPropertyValue(k)])]); ks.forEach((k) => restoreKey(el, k, orig[k])); } }
    html.setAttribute("data-cpw-measure", "1");
    const box = items[0].parentElement;
    const lum = (c) => { const v = (c.match(/[\d.]+/g) || []).slice(0, 3).map(Number); return v.length === 3 ? (0.2126 * v[0] + 0.7152 * v[1] + 0.0722 * v[2]) / 255 : 0; };
    const scores = items.map((it) => {
      let sc = 0; const cs = getComputedStyle(it);
      const parentBg = getComputedStyle(it.parentElement || box).backgroundColor;
      if (alphaOf(cs.backgroundColor) > 0.08 && cs.backgroundColor !== parentBg) sc += 2;
      if (cs.backgroundImage && cs.backgroundImage !== "none") sc += 2;
      if (parseFloat(cs.borderTopWidth) > 0 && alphaOf(cs.borderTopColor) > 0.2) sc += 1;
      if (cs.boxShadow && cs.boxShadow !== "none") sc += 1;
      if (Number(cs.fontWeight) >= 600) sc += 1;
      sc += alphaOf(cs.backgroundColor) * 0.3 + (parseFloat(cs.borderTopWidth) > 0 ? alphaOf(cs.borderTopColor) * 0.2 : 0) + Math.abs(lum(cs.color) - lum(parentBg)) * 0.1;
      return Math.round(sc * 100) / 100;
    });
    html.removeAttribute("data-cpw-measure");
    for (const [el, kv] of saved) kv.forEach(([k, v]) => v && el.style.setProperty(k, v, "important"));
    const max = Math.max(...scores);
    if (max > 0.05 && scores.filter((x) => Math.abs(x - max) < 0.02).length === 1) return { on: items[scores.indexOf(max)], how: "look:" + scores.join("/") };
    const prev = segState.groups.find((g) => g.items.includes(items[0]));
    if (prev && items.includes(prev.on)) return { on: prev.on, how: "keep:" + scores.join("/") };
    return { on: null, how: "none:" + scores.join("/") };
  }
  function markSegments() {
    const found = [];
    segState.how = [];
    if (customPal()) {
      const seen = new Set();
      const tryG = (g, inComp) => { if (!g || seen.has(g)) return; seen.add(g); const sg = segGroupOf(g, inComp); if (!sg) return; const pk = pickOn(sg.items); if (!pk.on) { segState.how.push(pk.how); return; } found.push({ box: sg.box, items: sg.items, deco: sg.deco || [], on: pk.on, how: pk.how }); };
      // 1) role が tablist・radiogroup の箱(画面のどこでも)
      for (const g of document.querySelectorAll("[role='tablist'],[role='radiogroup']")) if (shownEl(g)) tryG(g, false);
      // 2) 入力欄の中の、文字を持つ押せる項目の並び
      const comp = findComposer(); const frame = comp ? (document.querySelector("[data-cpw-cwrap]") || composerFrameEl(comp)) : null;
      if (frame) for (const b of frame.querySelectorAll(SEG_ITEM)) { if (!shownEl(b) || !oneLine(b.textContent) || b.closest(REF_SEL)) continue; tryG(b.parentElement, true); tryG(b.parentElement && b.parentElement.parentElement, true); }
    }
    segState.groups = found.filter((g) => !found.some((o) => o !== g && g.box.contains(o.box)));
    syncAttr("data-cpw-seg", new Set(segState.groups.map((g) => g.box)));
    syncAttr("data-cpw-segitem", new Set(segState.groups.flatMap((g) => g.items)));
    syncAttr("data-cpw-segon", new Set(segState.groups.map((g) => g.on)));
    return segState.groups.length;
  }
  let decorationTimer = 0, decorationRunning = false;
  const nativePasteDelay = (minimum = 0) => nativePasteBusy()
    ? Math.max(minimum, Math.ceil(Number(globalThis.__cpwNativePasteUntil || 0) - performance.now()) + 100)
    : minimum;
  function runDecorations() {
    decorationTimer = 0;
    // 最初のスクリーンショットカード生成中は、添付候補・切替ボタン・テーマ直書きの
    // 全 DOM 走査を行わない。カードが表示された後に1回だけ追随する。
    if (nativePasteBusy()) { scheduleDecorations(nativePasteDelay(180)); return; }
    if (decorationRunning) return; decorationRunning = true; perf.decorationRuns++;
    try { if (active() || composerOnlyPane()) { markAttachChips(); markComposerWrap(); markSegments(); paintTheme(); } else if (painted.size) paintAll(new Map()); } catch (_) {} finally { decorationRunning = false; }
  }
  function scheduleDecorations(delay = 180) {
    if (decorationTimer) return;
    decorationTimer = setTimeout(runDecorations, nativePasteDelay(delay));
  }
  const startDecorationObserver = () => {
    if (!document.body) return setTimeout(startDecorationObserver, 250);
    new MutationObserver((records) => {
      if (records.every((r) => r.target && r.target.closest && r.target.closest("[id^='cpw-'],[class*='cpw-']"))) return;
      scheduleDecorations();
    }).observe(document.body, { childList: true, subtree: true, attributes: true, attributeFilter: ["class", "aria-selected", "aria-checked", "aria-pressed", "aria-current", "data-state"] });
    scheduleDecorations(0);
  };
  ["click", "input", "change", "transitionend"].forEach((n) => document.addEventListener(n, () => scheduleDecorations(), true));
  setInterval(() => scheduleDecorations(0), 15000);
  startDecorationObserver();
  function composerOnlyPane() {
    const hasConversation = () => !!document.querySelector(RESP_SEL + "," + CONTENT_SEL);
    if (isOneNoteCopilotPane() || isSpoCopilotPane()) return !hasConversation();
    try {
      const u = new URL(location.href);
      return /(^|\.)resources\.office\.net$/i.test(u.hostname) && /\/index_onenotejs\.html$/i.test(u.pathname)
        && !!document.querySelector("#m365-chat-editor-target-element[role='textbox']") && !hasConversation();
    } catch (_) { return false; }
  }
  function drawComposerOnly() {
    const comp = findComposer();
    if (!comp) { if (layer) layer.textContent = ""; return; }
    css(); extrasCss();
    if (!layer || !layer.isConnected) { layer = document.createElement("div"); layer.id = "cpw-layer"; document.body.appendChild(layer); }
    layer.textContent = "";
    layer.style.color = getComputedStyle(comp).color;
    try { placeComposerInfo(comp, composerFrame(comp)); } catch (_) {}
  }

  // ---- 応答の下に出る「次の質問の候補」を、応答の本文の左端にそろえる ----
  // 対象は、会話の列と入力欄をともに含む箱の中だけ（左のメニューには手を出さない）
  function alignSuggestions() {
    const moved = new Set();
    const resp = [...entries].reverse().find((e) => e.role === "assistant" && e.content && e.content.isConnected);
    const comp = findComposer();
    if (resp && comp && listEl) {
      let pane = listEl;
      while (pane && !pane.contains(comp)) pane = pane.parentElement;
      const lr = listEl.getBoundingClientRect();
      const rr = resp.el.getBoundingClientRect(), target = resp.content.getBoundingClientRect().left;
      const ctop = composerTop(comp);
      if (pane && pane !== document.body && pane !== document.documentElement) {
        for (const b of pane.querySelectorAll("button,[role='button']")) {
          if (b.closest(RESP_SEL + ",[role='toolbar'],nav,aside,[role='navigation']," + MINE_SEL + ",#cpw-q,#cpw-qpill,#cpw-chains,[id^='cpw-']")) continue;
          const cur = parseFloat(b.dataset.cpwDx || "0");
          const r = b.getBoundingClientRect();
          const left0 = r.left - cur;
          if (!r.width || r.width < 60 || r.top < rr.bottom - 2 || r.bottom > ctop) continue;
          if (left0 < lr.left || left0 > lr.right) continue;
          if (oneLine(b.textContent).length < 4) continue;
          const dx = Math.round(target - left0);
          moved.add(b);
          if (Math.abs(dx - cur) > 1) { b.style.setProperty("transform", `translateX(${dx}px)`, "important"); b.dataset.cpwDx = String(dx); }
        }
      }
    }
    // 対象から外れたものは元に戻す（以前の版で動かしてしまった左のメニューも含む）
    for (const el of document.querySelectorAll("[data-cpw-dx]")) {
      if (moved.has(el)) continue;
      el.style.removeProperty("transform"); delete el.dataset.cpwDx;
    }
  }

  // ---- チャット履歴の一覧を、ショートカットキーで隠す・出す（Copilot Chat の画面） ----
  const HIST_RE = /チャットを(折りたたむ|折りたたみ|展開|表示)|(最近使用した項目|最近の項目)を(折りたたむ|折りたたみ|展開|表示|開く)|(collapse|expand|show|hide)\s*(chats?|recent( items)?)/i;
  function historyToggle() {
    const cands = [...document.querySelectorAll("button,[role='button'],[aria-expanded]")].filter((b) => !b.closest(MINE_SEL + ",[id^='cpw-']"));
    for (const b of cands) if (HIST_RE.test([b.getAttribute("aria-label"), b.getAttribute("title")].join(" "))) return b;
    for (const b of cands) if (b.hasAttribute("aria-expanded") && /^(チャット|chats?|最近使用した項目|最近の項目|recent( items)?)$/i.test(oneLine(b.textContent).replace(/[\^˄˅⌃⌄∧∨]/g, "").trim())) return b;
    return null;
  }
  function historyCollapsed(b) {
    const ex = b.getAttribute("aria-expanded");
    if (ex === "false") return true;
    if (ex === "true") return false;
    return /展開|表示|開く|expand|show/i.test([b.getAttribute("aria-label"), b.getAttribute("title")].join(" "));
  }
  let histBadge = null;
  function updateHistoryBadge() {
    if (!isChatPage()) { if (histBadge) { histBadge.remove(); histBadge = null; } return; }
    const b = historyToggle();
    if (!b || !historyCollapsed(b) || !shownEl(b)) { if (histBadge) histBadge.style.display = "none"; return; }
    if (!histBadge || !histBadge.isConnected) {
      histBadge = document.createElement("span");
      histBadge.id = "cpw-histbadge";
      histBadge.textContent = "非表示中";
      histBadge.title = "チャット履歴を隠しています。Alt+Shift+Y で表示に戻します";
      histBadge.style.cssText = "position:fixed;z-index:2147483004;pointer-events:none;font:600 11px/1.6 'Segoe UI','Yu Gothic UI',sans-serif;color:#fff;background:#c50f1f;border-radius:8px;padding:0 6px;white-space:nowrap;";
      document.body.appendChild(histBadge);
    }
    // 「チャット」の文字のすぐ右に置く
    const rg = document.createRange(); rg.selectNodeContents(b);
    const tr = rg.getBoundingClientRect(), br = b.getBoundingClientRect();
    histBadge.style.display = "block";
    histBadge.style.left = Math.round((tr.width ? tr.right : br.left + 60) + 8) + "px";
    histBadge.style.top = Math.round(br.top + br.height / 2 - 9) + "px";
  }
  function toggleHistory() {
    const b = historyToggle();
    if (!b) return false;
    b.click();
    setTimeout(updateHistoryBadge, 150); setTimeout(updateHistoryBadge, 500);
    return true;
  }
  setInterval(updateHistoryBadge, 700);
  window.addEventListener("keydown", (e) => {
    if (!(e.altKey && e.shiftKey && !e.ctrlKey && !e.metaKey && e.code === "KeyY")) return;
    if (!isChatPage()) return;
    if (toggleHistory()) { e.preventDefault(); e.stopImmediatePropagation(); }
  }, true);
  chrome.runtime.onMessage.addListener((msg) => { if (msg && msg.type === "cpw-toggle-history" && isChatPage()) toggleHistory(); });


  // ---- Copilot Chat：会話の幅の設定が、応答とプロンプトにも効くように補う ----
  // 幅を広げる処理（content.js）は、一度調べた箱を調べ直さない。読み込みの途中で調べた箱が
  // 対象から外れたままになると、その外側の箱も調べられず、会話の幅が広がらないことがある。
  // ここで毎回、応答とプロンプトから外側へたどり、幅を絞っている箱に印（data-cpw-cw）を付け直す。
  function fixChatWidth() {
    const root = document.documentElement;
    if (!isChatPage() || !root.hasAttribute("data-cpw-chatwide") || !listEl) return 0;
    const lw = listEl.getBoundingClientRect().width;
    let n = 0;
    const climb = (start) => {
      for (let el = start; el && el !== listEl && listEl.contains(el); el = el.parentElement) {
        if (el.closest("[role='toolbar'],pre,table," + MINE_SEL)) continue;
        if (el.hasAttribute("data-cpw-cw")) continue;
        const cs = getComputedStyle(el);
        if (cs.maxWidth === "none" || cs.display === "inline" || cs.display === "contents") continue;
        const w = el.getBoundingClientRect().width;
        if (w < 200 || w >= lw - 40) continue;
        el.setAttribute("data-cpw-cw", "");
        n++;
      }
    };
    for (const e of entries) {
      if (e.role === "assistant") climb(e.content);
      else if (e.first && e.first.parentElement) climb(e.first.parentElement);
    }
    return n;
  }

  // ---- 会話全体の書き出し ----
  function exportMd() {
    collect();
    if (!entries.length) return { ok: false, count: 0, error: "会話が見つかりません" };
    const firstUser = entries.find((e) => e.role === "user");
    const firstText = firstUser ? oneLine(firstUser.text).slice(0, 40) : "";
    let title = isChatPage()
      ? (document.title || "").replace(/\s*[|｜-]\s*(Microsoft 365 )?Copilot.*$/i, "").trim()
      : `Copilot（${officeName()}）${firstText ? " " + firstText : ""}`;
    if (!title) title = firstText || "Copilot の会話";
    const now = new Date();
    const p = (n) => String(n).padStart(2, "0");
    const stamp = `${now.getFullYear()}-${p(now.getMonth() + 1)}-${p(now.getDate())} ${p(now.getHours())}:${p(now.getMinutes())}`;
    let md = `# ${title}\n\n> 書き出し日時：${stamp}\n\n`;
    for (const e of entries) {
      if (e.role === "user") md += `## ${isStarred(e) ? "★ " : ""}あなた\n\n${tidy(conv(e.el, { exclude: e.excludes, shift: 2 }))}\n\n`;
      else md += `## Copilot\n\n${tidy(conv(e.content, { shift: 2 }))}\n\n---\n\n`;
    }
    const name = `${title} ${stamp.replace(/[: ]/g, (m) => (m === ":" ? "" : "_"))}`;
    chrome.runtime.sendMessage({ type: "cpw-download", name, text: md + "\n" }).catch(() => {});
    return { ok: true, count: entries.length };
  }

  // ==================================================================
  // v2.8〜2.9 追加機能
  //  ・前の目次／次の目次　・前回の位置へ戻る（現在位置の記憶）　・未読位置へ戻る
  //  ・書き出し（Markdown／単一 HTML。会話全体・回答だけ・質問だけ・選んだやり取り）
  //  ・回答生成時間と文字数の合計　・長文回答の折りたたみ　・回答内見出しの目次
  //  ・会話の文字サイズ　・入力欄の一時保存　・Esc でミニマップと見出し一覧を閉じる
  // ==================================================================
  const idOf = (e) => (e && (e.key || e.stableKey || e.skey)) || "";
  const ordOf = (e, i) => { const v = e ? orderValue(e) : Number.MAX_SAFE_INTEGER; return v === Number.MAX_SAFE_INTEGER ? i : v; };
  const metaOf = (e) => (e && e.key ? { key: e.key, messageIndex: e.messageIndex, virtualizerIndex: e.virtualizerIndex, ariaPos: e.ariaPos, ariaSize: e.ariaSize } : null);
  let lastCur = 0, lastAtEnd = false, navIntent = -1, navIntentAt = 0;

  // ページのストレージ（同期的に読み書きでき、再読み込みの直前でも確実に残る）
  const LS = {
    get(k, def) { try { const v = window.localStorage.getItem(k); return v == null ? def : JSON.parse(v); } catch (_) { return def; } },
    set(k, v) { try { window.localStorage.setItem(k, JSON.stringify(v)); return true; } catch (_) { return false; } },
    del(k) { try { window.localStorage.removeItem(k); } catch (_) {} }
  };

  // 入力欄の「カード」の上端（添付ファイルの欄などで縦に広がっても、その上端を返す）
  function composerTop(comp) {
    if (!comp) return null;
    const cf = composerFrame(comp);
    let top = cf.box.top;
    const maxW = cf.box.width + 6;
    for (let p = comp.parentElement, i = 0; p && i < 14 && p !== document.body; p = p.parentElement, i++) {
      if (listEl && (p === listEl || p.contains(listEl))) break;
      const r = p.getBoundingClientRect();
      if (!r.width || !r.height) continue;
      if (r.width > maxW) break;
      if (r.height > window.innerHeight * 0.8) break;
      top = Math.min(top, r.top);
    }
    return top;
  }

  function extrasCss() {
    if (document.getElementById("cpw-extras-style")) return;
    const st = document.createElement("style");
    st.id = "cpw-extras-style";
    st.textContent = `
      #cpw-layer .cpw-rbar{ position:fixed; display:flex; align-items:center; gap:6px; white-space:nowrap;
        font:11px/1.4 "Segoe UI","Yu Gothic UI",sans-serif; }
      #cpw-layer .cpw-rbar .cpw-cnt, #cpw-layer .cpw-rbar .cpw-gen{ position:static; opacity:.6; }
      #cpw-layer .cpw-mini{ pointer-events:auto; border:1px solid rgba(127,127,127,.45); background:transparent; color:inherit;
        border-radius:10px; padding:0 7px; font:inherit; font-size:11px; line-height:18px; cursor:pointer; opacity:.75; }
      #cpw-layer .cpw-mini:hover{ opacity:1; background:rgba(127,127,127,.16); }
      #cpw-layer .cpw-unfold{ position:fixed; pointer-events:auto; border:1px solid rgba(127,127,127,.5); border-radius:14px;
        padding:2px 12px; font:12px "Segoe UI","Yu Gothic UI",sans-serif; cursor:pointer; }
      #cpw-layer .cpw-gentotal{ position:fixed; pointer-events:auto; white-space:nowrap; font:600 13px/1.5 "Segoe UI","Yu Gothic UI",sans-serif;
        padding:3px 10px; border-radius:8px; cursor:default; text-align:right;
        background:var(--cpw-tot-bg, rgba(240,240,240,.82)); border:1px solid rgba(127,127,127,.25);
        -webkit-backdrop-filter:blur(4px) saturate(.6); backdrop-filter:blur(4px) saturate(.6);
        box-shadow:0 1px 4px rgba(0,0,0,.08); }
      .cpw-answer-meta{ display:flex; align-items:center; justify-content:flex-start; flex-wrap:wrap; gap:6px; min-height:22px;
        margin:0 0 8px 0; padding:0; font:11px/1.4 "Segoe UI","Yu Gothic UI",sans-serif; color:inherit; }
      .cpw-answer-meta .cpw-cnt,.cpw-answer-meta .cpw-gen{ position:static!important; opacity:.68; white-space:nowrap; }
      .cpw-answer-meta .cpw-mini{ pointer-events:auto; border:1px solid rgba(127,127,127,.45); background:transparent; color:inherit;
        border-radius:10px; padding:0 7px; font:inherit; font-size:11px; line-height:18px; cursor:pointer; opacity:.78; }
      .cpw-answer-meta .cpw-mini:hover{ opacity:1; background:rgba(127,127,127,.16); }
      /* 発言・回答に属する小部品は viewport 固定レイヤーへ置かず、標準ツールバーの子にする。
         これによりスクロールの再計算を待たず、元の発言・回答と同じピクセル量だけ同時に動く。 */
      [data-cpw-local-host]{ overflow:visible !important; }
      [data-cpw-local-host][data-cpw-local-static]{ position:relative !important; }
      .cpw-local-prompt-count{ position:absolute !important; right:calc(100% + 8px) !important; top:50% !important;
        transform:translateY(-50%) !important; z-index:2 !important; box-sizing:border-box !important;
        font:11px/1.4 "Segoe UI","Yu Gothic UI",sans-serif !important; opacity:.92 !important; white-space:nowrap !important;
        padding:1px 6px !important; border:1px solid rgba(127,127,127,.42) !important; border-radius:10px !important;
        background:Canvas !important; color:CanvasText !important; box-shadow:0 1px 4px rgba(0,0,0,.18) !important; pointer-events:none !important; }
      [data-cpw-local-host="bubble"] > .cpw-local-prompt-count,[data-cpw-local-host="bubble-wrap"] > .cpw-local-prompt-count{ right:8px !important; top:-5px !important; transform:translateY(-100%) !important; }
      .cpw-local-md{ position:static !important; inset:auto !important; transform:none !important; order:2147483647 !important;
        z-index:2 !important; pointer-events:auto !important; flex:0 0 32px !important; align-self:center !important; display:inline-flex !important;
        align-items:center !important; justify-content:center !important; vertical-align:middle !important; margin:0 0 0 4px !important;
        width:32px !important; height:32px !important; border:0 !important; border-radius:4px !important;
        background:transparent !important; color:inherit !important; opacity:.65 !important; cursor:pointer !important; padding:5px !important; }
      .cpw-local-md:hover{ opacity:1 !important; background:rgba(127,127,127,.18) !important; }
      .cpw-local-md svg{ width:22px !important; height:22px !important; display:block !important; }
      [data-cpw-folded]{ max-height:280px !important; overflow:hidden !important;
        -webkit-mask-image:linear-gradient(#000 65%, transparent); mask-image:linear-gradient(#000 65%, transparent); }
      #cpw-rail .cpw-rb.cpw-hl{ opacity:1; color:#c50f1f; background:rgba(197,15,31,.12); }
      #cpw-pop{ position:fixed; z-index:2147483006; min-width:220px; max-width:360px; max-height:70vh; overflow:auto; padding:4px;
        border-radius:8px; border:1px solid rgba(127,127,127,.35); box-shadow:0 6px 24px rgba(0,0,0,.28);
        font:13px/1.45 "Segoe UI","Yu Gothic UI",sans-serif; }
      #cpw-pop .ph{ font-size:11px; opacity:.65; padding:6px 8px 2px; }
      #cpw-pop .ph + .ph{ padding-top:2px; }
      #cpw-pop .pi{ display:block; width:100%; text-align:left; border:none; background:none; color:inherit; font:inherit;
        padding:6px 8px; border-radius:6px; cursor:pointer; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
      #cpw-pop .pi:hover{ background:rgba(127,127,127,.16); }
      #cpw-pop hr{ border:none; border-top:1px solid rgba(127,127,127,.3); margin:4px 2px; }
      #cpw-pop .cpw-seg{ display:flex; margin:4px 8px 2px; border:1px solid rgba(127,127,127,.5); border-radius:8px; overflow:hidden; }
      #cpw-pop .cpw-seg button{ flex:1 1 50%; border:none; background:transparent; color:inherit; font:inherit; padding:5px 10px; cursor:pointer; }
      #cpw-pop .cpw-seg button + button{ border-left:1px solid rgba(127,127,127,.5); }
      #cpw-pop .cpw-seg button.on{ background:var(--cpw-accent,#0f6cbd); color:#fff; font-weight:600; }
      #cpw-map .cpw-selbar{ display:flex; flex-wrap:wrap; align-items:center; gap:6px; padding:4px 10px 6px; font-size:12px; }
      #cpw-map .cpw-selbar[hidden]{ display:none; }
      #cpw-map .cpw-selbar span{ flex:1 1 100%; opacity:.8; }
      #cpw-map .cpw-selbar button{ border:1px solid rgba(127,127,127,.45); background:transparent; color:inherit; border-radius:6px;
        padding:1px 8px; font:inherit; cursor:pointer; }
      #cpw-map .cpw-selbar button.pri{ background-color:#171b4d; background-image:var(--cpw-action-band,linear-gradient(90deg,#171b4d 0%,#3d1e45 45%,#68213d 75%,#a72631 100%)); border-color:transparent; color:#fff; font-weight:600; }
      #cpw-map .cpw-row .ck{ flex:0 0 auto; margin:3px 0 0; }
      #cpw-draft{ position:fixed; z-index:2147483004; display:flex; align-items:center; gap:4px; border:1px solid var(--cpw-accent,#0f6cbd);
        border-radius:14px; padding:1px 4px 1px 10px; font:12px "Segoe UI","Yu Gothic UI",sans-serif; box-shadow:0 2px 8px rgba(0,0,0,.15); }
      #cpw-draft button{ border:none; background:none; color:inherit; cursor:pointer; font:inherit; padding:1px 4px; border-radius:8px; }
      #cpw-draft button:hover{ background:rgba(127,127,127,.18); }`;
    (document.head || document.documentElement).appendChild(st);
  }
  function themeOf() {
    const ref = entries.find((e) => e.role === "assistant");
    const color = getComputedStyle((ref && ref.content) || document.body).color;
    return { color, bg: pageBg(color) };
  }

  // ---- ポップアップ（書き出しメニュー・回答内の見出し） ----
  let popEl = null;
  function closePop() { if (popEl) { popEl.remove(); popEl = null; } }
  function openPop(anchor, title, items, below) {
    closePop(); extrasCss();
    popEl = document.createElement("div"); popEl.id = "cpw-pop";
    const th = themeOf(); popEl.style.color = th.color; popEl.style.background = th.bg;
    if (title) { const h = document.createElement("div"); h.className = "ph"; h.textContent = title; popEl.appendChild(h); }
    for (const it of items) {
      if (it.sep) { popEl.appendChild(document.createElement("hr")); continue; }
      if (it.header) { const h = document.createElement("div"); h.className = "ph"; h.textContent = it.header; popEl.appendChild(h); continue; }
      const b = document.createElement("button"); b.type = "button"; b.className = "pi";
      b.textContent = it.label; b.title = it.title || it.label;
      if (it.indent) b.style.paddingLeft = (8 + it.indent * 12) + "px";
      b.addEventListener("click", (e) => { e.preventDefault(); e.stopPropagation(); closePop(); it.fn(); });
      popEl.appendChild(b);
    }
    document.body.appendChild(popEl);
    const r = anchor.getBoundingClientRect(), p = popEl.getBoundingClientRect();
    const vw = document.documentElement.clientWidth, vh = window.innerHeight;
    let left = below ? r.right - p.width : r.left - p.width - 8;
    let top = below ? r.bottom + 4 : r.top + r.height / 2 - p.height / 2;
    left = Math.max(4, Math.min(vw - p.width - 4, left));
    top = Math.max(4, Math.min(vh - p.height - 4, top));
    popEl.style.left = Math.round(left) + "px"; popEl.style.top = Math.round(top) + "px";
  }
  document.addEventListener("mousedown", (e) => { if (popEl && !popEl.contains(e.target)) closePop(); }, true);
  // Esc：開いている順に、見出し一覧などのポップアップ → ミニマップ を閉じる。
  // どこを操作していても効くよう、ページより先に受け取る
  window.addEventListener("keydown", (e) => {
    if (e.key !== "Escape" || e.isComposing) return;
    // カプセル画面が前面にあるときは、その画面の Escape 処理を優先する。
    // 背後のミニマップは表示状態を維持し、カプセル画面を閉じた後も残す。
    const capsuleFront = [...document.querySelectorAll("#cpw-workflows,#cpw-chains,#cpw-zipmodedlg,#cpw-zipstructdlg,#cpw-zipselectdlg,#cpw-q")].find(shownEl);
    if (capsuleFront) return;
    if (tip && tip.style.display !== "none") { hideTip(); e.preventDefault(); e.stopImmediatePropagation(); return; }
    if (popEl) { closePop(); e.preventDefault(); e.stopImmediatePropagation(); return; }
    if (mapEl && mapState.open && mapEl.style.display !== "none") {
      const inp = mapEl.querySelector("input[type=text]");
      if (inp && document.activeElement === inp && inp.value) { inp.value = ""; mapFilter = ""; renderMap(true); }
      else { mapState.open = false; mapState.select = false; selectedIds.clear(); saveMapState(); renderMap(true); }
      e.preventDefault(); e.stopImmediatePropagation();
    }
  }, true);

  // ---- 前の目次／次の目次 ----
  function stepNav(dir, btn) {
    if (!navTargets.length) return;
    let base = (Date.now() - navIntentAt < 1500 && navIntent >= 0) ? navIntent : lastCur;
    base = Math.max(0, Math.min(navTargets.length - 1, base));
    let i = base + dir;
    if (dir < 0 && navIntent !== base) {
      const t = navTargets[base];
      const el = t && t.el && t.el.isConnected ? t.el : null;
      const line = Math.max(scrollerRect().top, 0) + 80;
      if (el && el.getBoundingClientRect().top < line - 24) i = base;
    }
    if (i < 0 || i >= navTargets.length) { if (btn) showTip(btn, dir < 0 ? "最初の目次です" : "最後の目次です"); return; }
    navIntent = i; navIntentAt = Date.now();
    jumpTarget(navTargets[i], tickEls[i]);
  }

  // ---- 現在位置の記憶・未読位置 ----
  const POS_KEY = "cpwPositions";
  let posScope = "", posScopeAt = 0, posPrev = null, posUsed = false;
  let unreadTarget = null, lastSeenCount = 0, seededUnread = false;
  const posAll = () => LS.get(POS_KEY, {}) || {};
  function posSave(k, rec) {
    const all = posAll();
    all[k] = rec;
    const keys = Object.keys(all).sort((a, b) => (all[b].at || 0) - (all[a].at || 0));
    for (const x of keys.slice(300)) delete all[x];
    LS.set(POS_KEY, all);
  }
  function findNavIndexById(id) { return id ? navTargets.findIndex((x) => idOf(x) === id) : -1; }
  function updatePosition(cur, atEnd) {
    if (!navTargets.length) return;
    const k = convKey();
    if (k !== posScope) {
      posScope = k; posScopeAt = Date.now();
      const rec = posAll()[k];
      posPrev = rec ? { ...rec } : null;
      posUsed = false; unreadTarget = null; lastSeenCount = navTargets.length; seededUnread = false;
    }
    const lastOrd = ordOf(navTargets[navTargets.length - 1], navTargets.length - 1);
    if (!seededUnread && posPrev && Number.isFinite(posPrev.readMax)) {
      seededUnread = true;
      const ui = navTargets.findIndex((x, i) => ordOf(x, i) > posPrev.readMax);
      if (ui >= 0 && !atEnd) unreadTarget = navTargets[ui];
    }
    if (navTargets.length > lastSeenCount && !atEnd && !unreadTarget) unreadTarget = navTargets[lastSeenCount];
    if (genState && !atEnd && !unreadTarget) unreadTarget = navTargets[navTargets.length - 1];
    lastSeenCount = navTargets.length;
    if (unreadTarget) {
      const ui = navTargets.indexOf(unreadTarget);
      if (atEnd || ui < 0 || cur >= ui) unreadTarget = null;
    }
    if (Date.now() - posScopeAt < 2500) return;
    const t = navTargets[cur];
    const id = idOf(t);
    if (!id) return;
    const rec = posAll()[k] || {};
    const prevMax = Number.isFinite(rec.readMax) ? rec.readMax : -Infinity;
    const readMax = Math.max(prevMax, atEnd ? lastOrd : ordOf(t, cur));
    if (rec.id !== id || rec.readMax !== readMax || rec.atEnd !== !!atEnd) {
      posSave(k, { id, order: ordOf(t, cur), meta: metaOf(t), text: oneLine(t.text).slice(0, 60), readMax, atEnd: !!atEnd, at: Date.now() });
    }
  }
  function goPrevPosition(btn) {
    if (!posPrev) return;
    posUsed = true;
    const i = findNavIndexById(posPrev.id);
    const target = i >= 0 ? navTargets[i] : (posPrev.meta ? { ...posPrev.meta, role: "user", text: posPrev.text || "" } : null);
    if (!target) { showTip(btn, "前回の位置が見つかりませんでした"); return; }
    jumpTarget(target, i >= 0 ? tickEls[i] : null);
    updateRailExtras();
  }
  function goUnread() {
    const t = unreadTarget;
    if (!t) return;
    const i = navTargets.indexOf(t);
    jumpTarget(t, i >= 0 ? tickEls[i] : null);
  }
  function updateRailExtras() {
    if (!posBtn) return;
    const curId = idOf(navTargets[lastCur]);
    const showPos = !!(posPrev && !posUsed && posPrev.id && !posPrev.atEnd && posPrev.id !== curId);
    const jumpOn = railFeat("jump");
    posBtn.style.display = showPos && jumpOn ? "" : "none";
    if (showPos) posBtn.setAttribute("aria-label", "前回の位置へ戻る：" + (posPrev.text || ""));
    unreadBtn.style.display = unreadTarget && jumpOn ? "" : "none";
  }

  // ---- 回答生成時間 ----
  let genState = false, genStart = 0, genConv = "", genTimes = {}, genTimer = 0;
  const seenAt = new Map();
  chrome.storage.local.get({ cpwGenTimes: {} }, (v) => { genTimes = { ...(v.cpwGenTimes || {}), ...genTimes }; schedulePos(); });
  const STOP_GEN_RE = /(応答|生成|回答|返信).{0,4}(停止|中止)|stop\s*(generating|responding|response)/i;
  function isGeneratingNow() {
    for (const b of scopeRoot().querySelectorAll("button,[role='button']")) {
      if (b.closest(MINE_SEL)) continue;
      const lab = [b.getAttribute("aria-label"), b.getAttribute("title")].join(" ");
      if (!STOP_GEN_RE.test(lab)) continue;
      const r = b.getBoundingClientRect();
      if (r.width > 0 && r.height > 0) return true;
    }
    const c = findComposer();
    if (c) for (const b of composerFrame(c).btns) {
      if (/停止|中止|\bstop\b/i.test([b.getAttribute("aria-label"), b.getAttribute("title")].join(" "))) return true;
    }
    return false;
  }
  function saveGenSoon() {
    clearTimeout(genTimer);
    genTimer = setTimeout(() => {
      const ks = Object.keys(genTimes);
      if (ks.length > 200) for (const k of ks.slice(0, ks.length - 200)) delete genTimes[k];
      try { chrome.storage.local.set({ cpwGenTimes: genTimes }); } catch (_) {}
    }, 800);
  }
  function lastUserTarget() {
    if (navTargets.length && navTargets[navTargets.length - 1].role === "user") return navTargets[navTargets.length - 1];
    return [...entries].reverse().find((e) => e.role === "user") || null;
  }
  function trackGeneration() {
    if (!active()) return;
    let g = false;
    try { g = isGeneratingNow(); } catch (_) {}
    if (g && !genState) { genState = true; genStart = Date.now(); genConv = convKey(); schedulePos(); }
    else if (!g && genState) {
      genState = false;
      const ms = Date.now() - genStart;
      const owner = lastUserTarget();
      const id = idOf(owner);
      const fresh = id && (seenAt.get(id) || 0) >= genStart - 15000;
      const k = convKey();
      try { window.dispatchEvent(new CustomEvent("cpw-gen-done", { detail: { ms } })); } catch (_) {}
      if (ms > 300 && id && fresh && (!isChatPage() || genConv === k)) {
        (genTimes[k] = genTimes[k] || {})[id] = ms;
        saveGenSoon();
      }
      schedulePos();
    } else if (g) schedulePos();
  }
  setInterval(trackGeneration, 300);
  const fmtSec = (ms) => (ms < 60000 ? (ms / 1000).toFixed(1) + " 秒" : Math.floor(ms / 60000) + " 分 " + Math.round((ms % 60000) / 1000) + " 秒");
  function parseReasoning(text) {
    const s = (text || "").slice(0, 60);
    let m = s.match(/^\s*(\d+(?:\.\d+)?)\s*s\s*間の推論/);
    if (m) return Number(m[1]) * 1000;
    m = s.match(/^\s*(?:(\d+)\s*分\s*)?(\d+(?:\.\d+)?)\s*秒\s*間?の推論/);
    if (m) return ((Number(m[1]) || 0) * 60 + Number(m[2])) * 1000;
    m = s.match(/^\s*(\d+)\s*分\s*間?の推論/);
    if (m) return Number(m[1]) * 60000;
    m = s.match(/^\s*Reasoned for\s*(?:(\d+)\s*m(?:in)?\s*)?(\d+(?:\.\d+)?)\s*s/i);
    if (m) return ((Number(m[1]) || 0) * 60 + Number(m[2])) * 1000;
    return 0;
  }
  function answerMs(owner, answerText) {
    const k = convKey();
    const measured = owner && genTimes[k] && genTimes[k][owner];
    if (measured) return { ms: measured, src: "計測" };
    const r = parseReasoning(answerText);
    return r ? { ms: r, src: "推論" } : null;
  }
  // 読み込み済みのやり取りについて、時間の内訳と質問・回答の文字数を合計する。
  // 計測時間には推論中の時間も含まれるため、推論表示がある場合は計測時間の内側で分け、二重加算しない。
  function genSummary() {
    let total = 0, answer = 0, reasoning = 0, known = 0, measured = 0, reasonedOnly = 0, all = 0, promptChars = 0, answerChars = 0;
    const k = convKey();
    for (const p of pairCache.values()) {
      if (!p.answers || !p.answers.length) continue;
      all++;
      promptChars += countChars(p.text || "");
      for (const a of p.answers) if (a && a.count) answerChars += a.count;
      const measuredMs = Math.max(0, Number(genTimes[k] && genTimes[k][p.id]) || 0);
      const reasoningMs = p.answers.reduce((m, a) => Math.max(m, parseReasoning(a && a.text)), 0);
      if (measuredMs) {
        const reasonPart = Math.min(measuredMs, reasoningMs);
        total += measuredMs; answer += measuredMs - reasonPart; reasoning += reasonPart; known++; measured++;
      } else if (reasoningMs) {
        total += reasoningMs; reasoning += reasoningMs; known++; reasonedOnly++;
      }
    }
    return { total, answer, reasoning, known, measured, reasonedOnly, all, promptChars, answerChars, chars: answerChars, totalChars: promptChars + answerChars };
  }

  // ---- 回答後も動く「作業」カードの時間 ----
  // 回答生成とは別に、そのタブが見えている間だけ加算し、会話ごと・カードごとに保存する。
  let workTimes = {}, workCards = new Map(), workSaveTimer = 0, workLastTick = performance.now();
  let workScanDiag = { scanned: 0, stateCandidates: 0, matched: 0 };
  let workDiag = { conv: "", visible: document.visibilityState === "visible", cards: [], storedCards: [], active: 0, measured: 0, unmeasured: 0, totalMs: 0, scan: workScanDiag };
  function mergeWorkTimes(saved) {
    for (const [conv, cards] of Object.entries(saved || {})) {
      const dst = workTimes[conv] || (workTimes[conv] = {});
      for (const [id, rec] of Object.entries(cards || {})) {
        const cur = dst[id];
        if (!cur) dst[id] = { ...rec };
        else dst[id] = { ...rec, ...cur, ms: Math.max(Number(rec.ms) || 0, Number(cur.ms) || 0), seenActive: !!(rec.seenActive || cur.seenActive) };
      }
    }
  }
  chrome.storage.local.get({ cpwWorkTimes: {} }, (v) => { mergeWorkTimes(v.cpwWorkTimes); schedulePos(); });
  const WORK_ACTIVE_RE = /(?:^|[：:\s])(?:処理中|実行中|進行中|作業中|Processing|Working|Running)(?:です|…|\.\.\.)?[。!！]?$/i;
  const WORK_DONE_RE = /(?:^|[：:\s])(?:手順が完了しました|完了しました|終了しました|完了|終了|Completed|Done)[。!！]?$/i;
  const workHash = (s) => { let h = 2166136261; for (const c of s) { h ^= c.codePointAt(0); h = Math.imul(h, 16777619); } return (h >>> 0).toString(36); };
  const cleanWorkText = (s) => oneLine(s).replace(/(?:[：:\s-]+)?(?:処理中|実行中|進行中|作業中|手順が完了しました|完了しました|終了しました|完了|終了|Processing|Working|Running|Completed|Done)[。!！]?$/i, "").trim();
  function workCardOf(stateEl) {
    for (let p = stateEl; p && p !== document.body; p = p.parentElement) {
      if (p.closest(MINE_SEL)) return null;
      const steps = [...p.querySelectorAll("li,[role='listitem'],[class*='step' i],[data-step]")].filter((x) => !x.closest(MINE_SEL));
      const r = p.getBoundingClientRect(), text = oneLine(p.textContent);
      if (steps.length >= 1 && r.width >= 180 && r.height >= 48 && text.length <= 4000) return { el: p, steps };
      if (p.matches("[role='feed'],[role='log'],main")) break;
    }
    return null;
  }
  function findWorkCards() {
    const found = new Map(), states = scopeRoot().querySelectorAll("[role='status'],[aria-live],[aria-busy],span,strong,p,div");
    let scanned = 0, stateCandidates = 0;
    for (const s of states) {
      if (++scanned > 5000 || s.closest(MINE_SEL)) continue;
      const state = oneLine(s.textContent);
      if (state.length > 120 || (!WORK_ACTIVE_RE.test(state) && !WORK_DONE_RE.test(state))) continue;
      stateCandidates++;
      const box = workCardOf(s); if (!box) continue;
      const heading = box.el.querySelector("h1,h2,h3,h4,[role='heading']");
      const stepText = box.steps.slice(0, 6).map((x) => cleanWorkText(x.textContent).slice(0, 100)).filter(Boolean);
      const turn = box.el.closest("[data-virtualizer-key],[data-message-index]");
      const title = cleanWorkText(heading ? heading.textContent : "") || stepText[0] || "作業";
      const base = [box.el.id, box.el.getAttribute("data-testid"), turn && (turn.getAttribute("data-virtualizer-key") || turn.getAttribute("data-message-index")), title, ...stepText].filter(Boolean).join("|");
      const id = "work:" + workHash(base || oneLine(box.el.textContent).slice(0, 300));
      const item = { id, el: box.el, state: WORK_ACTIVE_RE.test(state) ? "active" : "done", stateText: state.slice(0, 120), steps: box.steps.length, title: title.slice(0, 160), evidence: { stateTag: s.tagName, stateRole: s.getAttribute("role"), cardTag: box.el.tagName, cardId: box.el.id || null, testId: box.el.getAttribute("data-testid"), turn: turn && (turn.getAttribute("data-virtualizer-key") || turn.getAttribute("data-message-index")), stepSamples: stepText.slice(0, 4) } };
      const old = found.get(id); if (!old || item.state === "active") found.set(id, item);
    }
    workScanDiag = { scanned, stateCandidates, matched: found.size };
    return found;
  }
  function saveWorkSoon(now = false) {
    clearTimeout(workSaveTimer);
    const save = () => {
      const ks = Object.keys(workTimes); if (ks.length > 100) for (const k of ks.slice(0, ks.length - 100)) delete workTimes[k];
      try { chrome.storage.local.set({ cpwWorkTimes: workTimes }); } catch (_) {}
    };
    if (now) save(); else workSaveTimer = setTimeout(save, 3000);
  }
  function trackWorkCards() {
    if (!active()) return;
    // 作業時間は応答時間の合計にだけ使う。合計をオフにしている間は、計測もしない
    try { if (globalThis.cpwFeatures && !globalThis.cpwFeatures.on("totalTime")) return; } catch (_) {}
    const now = performance.now(), k = convKey(), current = findWorkCards(), visible = document.visibilityState === "visible";
    if (workDiag.conv && workDiag.conv !== k) workCards = new Map();
    const store = workTimes[k] || (workTimes[k] = {});
    const dt = visible ? Math.max(0, Math.min(1500, now - workLastTick)) : 0;
    let changed = false;
    for (const [id, old] of workCards) {
      if (old.state !== "active" || !dt) continue;
      const rec = store[id] || (store[id] = { ms: 0, title: old.title });
      rec.ms = Math.max(0, Number(rec.ms) || 0) + dt; rec.title = old.title; rec.seenActive = true; rec.updatedAt = Date.now(); changed = true;
    }
    for (const [id, c] of current) {
      const rec = store[id] || (store[id] = { ms: 0, title: c.title });
      rec.title = c.title; rec.state = c.state; rec.steps = c.steps; rec.evidence = c.evidence; rec.firstSeenState = rec.firstSeenState || c.state; if (c.state === "active") rec.seenActive = true; rec.updatedAt = Date.now();
      if (c.state === "done" && (!workCards.get(id) || workCards.get(id).state !== "done")) changed = true;
    }
    workCards = current; workLastTick = now;
    const cards = [...current.values()].map((c) => ({ id: c.id, state: c.state, stateText: c.stateText, title: c.title, steps: c.steps, ms: Math.round(Number(store[c.id] && store[c.id].ms) || 0) }));
    const storedCards = Object.entries(store).map(([id, r]) => ({ id, state: r.state || null, title: r.title || "作業", steps: Number(r.steps) || 0, ms: Math.round(Number(r.ms) || 0), measured: !!r.seenActive && Number(r.ms) > 0, firstSeenState: r.firstSeenState || null, evidence: r.evidence || null }));
    workDiag = { conv: k, visible, cards, storedCards, active: cards.filter((c) => c.state === "active").length, measured: storedCards.filter((c) => c.measured).length, unmeasured: storedCards.filter((c) => c.state === "done" && !c.measured).length, totalMs: storedCards.reduce((n, c) => n + c.ms, 0), scan: workScanDiag };
    if (changed) saveWorkSoon(cards.some((c) => c.state === "done"));
    if (cards.length || storedCards.length) schedulePos();
  }
  function workSummary() { return { total: workDiag.totalMs, count: workDiag.storedCards.length, active: workDiag.active, measured: workDiag.measured, unmeasured: workDiag.unmeasured }; }
  setInterval(trackWorkCards, 500);
  document.addEventListener("visibilitychange", () => { workLastTick = performance.now(); if (document.visibilityState !== "visible") saveWorkSoon(true); });
  window.addEventListener("pagehide", () => saveWorkSoon(true));

  // ---- 長文回答の折りたたみ・会話の文字サイズ・書き出し用の控え ----
  const foldSet = new Set();
  let foldScope = "";
  const pairCache = new Map();
  let pairScope = "";
  function promptOwnerBefore(e) {
    const meta = stableMeta(e);
    if (!meta) return null;
    const order = orderValue(meta);
    if (!Number.isFinite(order) || order === Number.MAX_SAFE_INTEGER) return null;
    const prompts = accumulatedTargets().filter((p) => orderValue(p) <= order);
    return prompts.length ? prompts[prompts.length - 1] : null;
  }
  function answerStableId(e, owner, nth) {
    const meta = stableMeta(e);
    if (meta && meta.key) return "answer:" + meta.key;
    return (owner ? owner.id : "none") + "#" + nth;
  }
  function afterCollect() {
    const k = convKey();
    if (k !== foldScope) { foldScope = k; foldSet.clear(); }
    if (k !== pairScope) { pairScope = k; pairCache.clear(); }
    const scale = teamsCompact() ? 100 : (Number(T.fontScale) || 100);
    const zoomOn = scale !== 100;
    let owner = null, nth = 0, idx = 0;
    for (const e of entries) {
      idx++;
      if (e.role === "user") {
        const id = idOf(e);
        if (id && !seenAt.has(id)) seenAt.set(id, Date.now());
        nth = 0;
        owner = null;
        if (id) {
          owner = pairCache.get(id) || { id, skey: e.skey, answers: [] };
          owner.order = ordOf(e, idx);
          const sig = (e.text || "").length + ":" + imgCount(e.el, e.excludes);
          if (owner.userSig !== sig) {
            try { owner.userMd = tidy(conv(e.el, { exclude: e.excludes, shift: 2 })); } catch (_) { owner.userMd = e.text; }
            try { owner.userSnap = snapHtml(e.el, e.excludes); } catch (_) { owner.userSnap = null; }
            owner.userSig = sig;
            owner.text = e.text;
          }
          pairCache.set(id, owner);
        }
        e.pairId = id;
        if (zoomOn && e.first && e.last) {
          const box = lca([e.first.parentElement, e.last.parentElement]);
          if (box && box !== e.el && !box.contains(e.el)) box.setAttribute("data-cpw-fsz", "");
        }
        continue;
      }
      if (!owner) {
        const prior = promptOwnerBefore(e);
        if (prior && prior.key) {
          owner = pairCache.get(prior.key) || { id: prior.key, skey: prior.skey, order: orderValue(prior), text: prior.text || "", userMd: prior.text || "", answers: [] };
          pairCache.set(prior.key, owner);
        }
      }
      e.ownerId = owner ? owner.id : "";
      e.ansId = answerStableId(e, owner, nth);
      if (owner) {
        let a = owner.answers.find((x) => x && x.id === e.ansId);
        if (!a) { a = { id: e.ansId }; owner.answers.push(a); }
        const sig = (e.text || "").length + ":" + imgCount(e.content, []);
        if (a.sig !== sig) {
          try { a.md = tidy(conv(e.content, { shift: 2 })); } catch (_) { a.md = e.text; }
          try { a.snap = snapHtml(e.content, []); } catch (_) { a.snap = null; }
          a.sig = sig;
          a.count = e.count || 0;
          a.text = (e.text || "").slice(0, 80);
        }
      }
      nth++;
      if (e.content) {
        e.content.toggleAttribute("data-cpw-folded", foldSet.has(e.ansId));
        if (zoomOn) e.content.setAttribute("data-cpw-fsz", "");
      }
    }
    applyFontScale(scale);
  }
  function applyFontScale(scale) {
    let st = document.getElementById("cpw-font-style");
    if (scale === 100) {
      if (st) st.remove();
      document.querySelectorAll("[data-cpw-fsz]").forEach((el) => el.removeAttribute("data-cpw-fsz"));
      return;
    }
    if (!st) { st = document.createElement("style"); st.id = "cpw-font-style"; (document.head || document.documentElement).appendChild(st); }
    const css = `[data-cpw-fsz]{ zoom:${scale / 100} !important; }`;
    if (st.textContent !== css) st.textContent = css;
  }
  function isLong(e) {
    if (!e.content) return false;
    if (e.content.hasAttribute("data-cpw-folded")) return true;
    return e.content.scrollHeight > 900 || (e.count || 0) > 1500;
  }
  function toggleFold(e, open) {
    if (!e.ansId || !e.content) return;
    const fold = open === undefined ? !foldSet.has(e.ansId) : !open;
    if (fold) foldSet.add(e.ansId); else foldSet.delete(e.ansId);
    e.content.toggleAttribute("data-cpw-folded", fold);
    if (fold) {
      const r = e.el.getBoundingClientRect();
      if (r.top < scrollerRect().top) { ownScrollAt = Date.now(); e.el.scrollIntoView({ block: "start" }); }
    }
    schedulePos();
  }
  function headingMenu(e, anchor) {
    const hs = [...e.content.querySelectorAll("h1,h2,h3,h4")].filter((h) => oneLine(h.textContent));
    if (!hs.length) return;
    const levels = hs.map((h) => Number(h.tagName[1]));
    const min = Math.min(...levels);
    openPop(anchor, "この回答の見出し（Esc で閉じる）", hs.map((h, i) => ({
      label: oneLine(h.textContent), indent: levels[i] - min,
      fn: () => {
        if (e.content.hasAttribute("data-cpw-folded")) toggleFold(e, true);
        ownScrollAt = Date.now() + 800; requestAnimationFrame(() => h.scrollIntoView({ behavior: "smooth", block: "start" }));
      }
    })), true);
  }
  // 回答の文字数・時間・見出し・折りたたみは、本文を読む前に見える左上へまとめる。
  // 固定レイヤーではなく回答本文の先頭へ置くため、作業カード、ダウンロードカード、
  // 回答末尾の操作列を位置の基準にせず、スクロールや段階読み込みでも本文と一緒に動く。
  function fillAnswerMeta(bar, e) {
    bar.textContent = "";
    const compact = teamsCompact();
    const lastAssistant = [...entries].reverse().find((x) => x.role === "assistant");
    if (!compact && genState && e === lastAssistant) {
      const s = document.createElement("span"); s.className = "cpw-gen"; s.textContent = "⏱ 生成中 " + fmtSec(Date.now() - genStart); bar.appendChild(s);
    } else if (!compact) {
      const a = answerMs(e.ownerId, e.text);
      if (a && a.src === "計測") { const s = document.createElement("span"); s.className = "cpw-gen"; s.textContent = "⏱ " + fmtSec(a.ms); s.title = "回答の生成にかかった時間"; bar.appendChild(s); }
    }
    if (T.count && e.count) {
      const s = document.createElement("span"); s.className = "cpw-cnt"; s.textContent = fmtN(e.count); s.title = "空白と改行を除いた文字数"; bar.appendChild(s);
    }
    const hs = e.content ? e.content.querySelectorAll("h1,h2,h3,h4").length : 0;
    if (!compact && hs >= 2) {
      const b = document.createElement("button"); b.type = "button"; b.className = "cpw-mini";
      b.textContent = "見出し " + hs; b.title = "この回答の見出しの一覧";
      b.addEventListener("click", (ev) => { ev.preventDefault(); ev.stopPropagation(); headingMenu(e, b); });
      bar.appendChild(b);
    }
    if (!compact && isLong(e)) {
      const folded = e.content.hasAttribute("data-cpw-folded");
      const b = document.createElement("button"); b.type = "button"; b.className = "cpw-mini";
      b.textContent = folded ? "展開する" : "折りたたむ"; b.title = folded ? "回答をすべて表示します" : "長い回答を折りたたみます";
      b.addEventListener("click", (ev) => { ev.preventDefault(); ev.stopPropagation(); toggleFold(e); });
      bar.appendChild(b);
    }
    return bar.childNodes.length > 0;
  }
  function syncAnswerMetaBars() {
    const live = new Set();
    for (const e of entries) {
      if (e.role !== "assistant" || !e.content || !e.content.isConnected) continue;
      let bar = [...e.content.children].find((x) => x.classList && x.classList.contains("cpw-answer-meta"));
      if (!bar) { bar = document.createElement("div"); bar.className = "cpw-answer-meta"; e.content.insertBefore(bar, e.content.firstChild); }
      live.add(bar);
      bar.style.display = fillAnswerMeta(bar, e) ? "flex" : "none";
    }
    document.querySelectorAll(".cpw-answer-meta").forEach((bar) => { if (!live.has(bar)) bar.remove(); });
  }
  // 目次の列のすぐ上には「全時間」と「質問＋回答の全文字数」だけを出す。
  // 回答・推論・作業、計測件数、質問・回答の各内訳は小さなポップアップだけに出す。
  function addGenTotal() {
    if (!rail || rail.style.display === "none") return;
    // Lite 版では、会話全体の合計（時間・文字数）を出さない
    try { if (globalThis.cpwFeatures && !globalThis.cpwFeatures.on("totalChars")) return; } catch (_) {}
    const s = genSummary();
    // 「会話全体の応答時間の合計」（機能ID totalTime、初期値オフ）がオフなら、時間の合計は出さず文字数の合計だけを出す
    const timeOn = (() => { try { return !globalThis.cpwFeatures || globalThis.cpwFeatures.on("totalTime"); } catch (_) { return true; } })();
    const ws = timeOn ? workSummary() : { total: 0, measured: 0, count: 0, unmeasured: 0, active: 0 };
    const el = document.createElement("div"); el.className = "cpw-gentotal";
    { const th = themeOf(); const m = (th.bg || "").match(/\d+/g); const dark = m && (Number(m[0]) + Number(m[1]) + Number(m[2])) / 3 < 100;
      el.style.setProperty("--cpw-tot-bg", dark ? "rgba(70,70,70,.82)" : "rgba(240,240,240,.82)"); }
    el.textContent = timeOn ? "読込済　⏱ " + fmtSec(s.total + ws.total) + "　✎ " + fmtN(s.totalChars) : "読込済　✎ " + fmtN(s.totalChars);
    const tipText = !timeOn ? [
      `プロンプト：${fmtN(s.promptChars)}`,
      `回答：${fmtN(s.answerChars)}`,
      `集計範囲：画面に一度読み込まれ、本文を取得できた ${s.all} 件`,
      "応答時間の合計は、設定メニューの［機能］でオンにすると出ます。"
    ].join("\n") : [
      `回答の時間：${fmtSec(s.answer)}`,
      `推論の時間：${fmtSec(s.reasoning)}`,
      `バックグラウンドの作業：${fmtSec(ws.total)}`,
      `回答時間を測れた件数：${s.measured} / ${s.all} 件（推論表示だけ ${s.reasonedOnly} 件）`,
      `作業を測れた件数：${ws.measured} / ${ws.count} 件（測れなかった完了済み ${ws.unmeasured} 件、処理中 ${ws.active} 件）`,
      `プロンプト：${fmtN(s.promptChars)}`,
      `回答：${fmtN(s.answerChars)}`,
      `集計範囲：画面に一度読み込まれ、本文を取得できた ${s.all} 件`,
      "画面にまだ読み込まれていない会話、取得できない全文、計測できなかった時間は合計へ推測加算していません。",
      "推論は回答の計測時間の内側で分け、同じ時間を二重には足していません。",
      "作業時間は、そのタブを表示したまま処理中から完了まで確認できた時間を、会話ごとに保存します。"
    ].filter(Boolean).join("\n");
    el.addEventListener("mouseenter", () => showTotalTip(el, tipText));
    el.addEventListener("mouseleave", hideTip);
    layer.appendChild(el);
    const rr = rail.getBoundingClientRect();
    const w = el.getBoundingClientRect().width;
    const vw = document.documentElement.clientWidth;
    let left = rr.right - w;
    let top = rr.top - 26;
    const blockers = [...document.querySelectorAll("[data-cpw-greeting],[data-cpw-template-group],h1")].filter((x) => !x.closest("[data-cpw-turn],[class*='CopilotMessage__content'],.fai-CopilotMessage") && shownEl(x));
    const safeTop = Math.max(Math.max(2, view ? view.top : 0), ...blockers.map((x) => Math.min(window.innerHeight, x.getBoundingClientRect().bottom + 6)));
    if (top < safeTop) { top = Math.max(rr.top, safeTop); left = rr.left - w - 6; }
    left = Math.max(4, Math.min(vw - w - 6, left));
    el.style.left = Math.round(left) + "px";
    el.style.top = Math.round(top) + "px";
  }

  // ---- 書き出し用：HTML の控えと画像 ----
  const imgData = new Map();     // 画像の場所 → data URL（null は取り込めなかったもの）
  let imgSeq = 0;
  const imgSrcById = new Map();
  function imgCount(root, excludes) {
    if (!root) return 0;
    return [...root.querySelectorAll("img")].filter((im) => !(excludes || []).some((x) => x.contains(im))).length;
  }
  const FILE_ARTIFACT_SEL = "[data-testid*='file-card' i],[class*='file-card' i],[data-testid*='attachment-card' i],[class*='attachment-card' i],a[download],a[href]";
  const FILE_NAME_RE = /([^\s/\\<>:\"|?*]{1,160}\.[A-Za-z0-9]{1,10})/;
  const IMAGE_PROGRESS_RE = /(?:イメージを作成しています|画像を生成しています|creating (?:an? )?image|generating (?:an? )?image)/i;
  function artifactNodes(root, selector) {
    const out = [], seen = new Set(), scan = (scope) => {
      if (!scope || seen.has(scope)) return; seen.add(scope);
      try { for (const el of scope.querySelectorAll(selector)) out.push(el); } catch (_) {}
      try { for (const el of scope.querySelectorAll("*")) if (el.shadowRoot) scan(el.shadowRoot); } catch (_) {}
    };
    scan(root); return out;
  }
  function composedParent(el) {
    if (!el) return null;
    return el.parentElement || (el.getRootNode && el.getRootNode().host) || null;
  }
  function composedClosest(el, selector) {
    for (let p = el; p; p = composedParent(p)) { try { if (p.matches && p.matches(selector)) return p; } catch (_) {} }
    return null;
  }
  function composedContains(root, node) {
    for (let p = node; p; p = composedParent(p)) if (p === root) return true;
    return false;
  }
  function composedOrderNode(node) {
    let p = node;
    while (p && p.getRootNode && p.getRootNode() instanceof ShadowRoot) p = p.getRootNode().host;
    return p || node;
  }
  function imageProgressPlaceholder(el) {
    if (!el) return false;
    const cls = String(el.className || "") + " " + String(el.getAttribute?.("data-testid") || "");
    if (/skeleton|shimmer|placeholder|progress|loading/i.test(cls)) return true;
    let p = el;
    for (let i = 0; p && i < 4; i++, p = p.parentElement) {
      const text = oneLine((p.innerText || p.textContent || "").slice(0, 500));
      if (IMAGE_PROGRESS_RE.test(text)) return true;
    }
    return false;
  }
  function artifactSize(text, el) {
    const raw = el && (el.getAttribute("data-size") || el.getAttribute("data-file-size"));
    if (raw != null && /^\d+$/.test(raw)) return Number(raw);
    const m = String(text || "").match(/(\d+(?:\.\d+)?)\s*(bytes?|KB|MB|GB|バイト)\b/i); if (!m) return null;
    const n = Number(m[1]), u = m[2].toUpperCase(); return Math.round(n * (u === "GB" ? 1073741824 : u === "MB" ? 1048576 : u === "KB" ? 1024 : 1));
  }
  function artifactDownloadName(name, format) {
    let clean = String(name || "artifact").replace(/[\\/:*?"<>|\u0000-\u001f]/g, "_").replace(/[. ]+$/, "").slice(0, 180) || "artifact";
    const ext = String(format || "").replace(/[^A-Za-z0-9]/g, "").toLowerCase();
    if (ext && !/\.[A-Za-z0-9]{1,10}$/.test(clean)) clean += "." + ext;
    return clean;
  }
  function artifactsOf(root, sourceEl, acceptNode) {
    if (!root) return [];
    const rows = [], seen = new Set();
    const media = [...(root.matches && root.matches("img,canvas") ? [root] : []), ...artifactNodes(root, "img,canvas")];
    for (const im of media) {
      if (composedClosest(im, MINE_SEL + ",[role='toolbar'],[aria-hidden='true']")) continue;
      if (acceptNode && !acceptNode(im)) continue;
      const r = im.getBoundingClientRect(), w = Math.max(r.width, im.naturalWidth || im.width || 0), h = Math.max(r.height, im.naturalHeight || im.height || 0);
      if (w < 64 || h < 64 || /avatar|icon|emoji|profile/i.test((im.className || "") + " " + (im.getAttribute("data-testid") || ""))) continue;
      let src = ""; try { src = im.tagName === "CANVAS" ? im.toDataURL("image/png") : (im.currentSrc || im.src || ""); } catch (_) {}
      const link = composedClosest(im, "a[href]"); const href = link && link.href || src;
      const key = "i|" + (src || href || rows.length); if (seen.has(key)) continue; seen.add(key);
      const loaded = im.tagName === "CANVAS" || !("complete" in im) || (im.complete && Number(im.naturalWidth || 0) > 0);
      rows.push({ kind: "image", name: im.getAttribute("alt") || "生成画像", src, href, width: Math.round(w), height: Math.round(h), available: !!src && loaded, sourceEl: sourceEl || im, orderEl: im });
    }
    // 生成画像が img ではなく role=img / CSS background-image で描画される版もある。
    // 実際に URL と十分な表示面積を持つものだけを成果物として扱い、グラデーション等は除外する。
    for (const im of artifactNodes(root, "[role='img'],[style*='background-image']")) {
      if (im.matches("img,canvas") || composedClosest(im, MINE_SEL + ",[role='toolbar'],[aria-hidden='true']")) continue;
      if (acceptNode && !acceptNode(im)) continue;
      const r = im.getBoundingClientRect(); if (r.width < 64 || r.height < 64) continue;
      const bg = getComputedStyle(im).backgroundImage || "", m = /url\(["']?([^"')]+)["']?\)/i.exec(bg);
      if (!m) {
        // 青い生成中カードや skeleton は実画像ではない。空の成果物カードを作らず、
        // prepare API の進行中診断だけで扱う。
        if (imageProgressPlaceholder(im)) continue;
        // 大きな画像面は存在するが、遅延読込前で URL がまだ付いていない状態を
        // 「成果物なし」とは扱わない。小さな一般アイコンは対象外にする。
        const label = im.getAttribute("aria-label") || im.getAttribute("title") || "";
        if (im.getAttribute("role") !== "img" || (r.width < 128 && r.height < 128) || /avatar|icon|emoji|profile/i.test(label + " " + (im.className || ""))) continue;
        const key = "pending-role-img|" + label + "|" + Math.round(r.width) + "x" + Math.round(r.height); if (seen.has(key)) continue; seen.add(key);
        rows.push({ kind: "image", name: label || "生成画像（読込待ち）", src: "", href: "", width: Math.round(r.width), height: Math.round(r.height), available: false, detected: true, detection: "element-without-source", sourceEl: sourceEl || im, orderEl: im });
        continue;
      }
      const src = m[1], key = "i|" + src; if (seen.has(key)) continue; seen.add(key);
      rows.push({ kind: "image", name: im.getAttribute("aria-label") || im.getAttribute("title") || "生成画像", src, href: src, width: Math.round(r.width), height: Math.round(r.height), available: !!src, detected: true, sourceEl: sourceEl || im, orderEl: im });
    }
    for (const seed of artifactNodes(root, FILE_ARTIFACT_SEL)) {
      if (composedClosest(seed, MINE_SEL + ",[role='toolbar']")) continue;
      if (acceptNode && !acceptNode(seed)) continue;
      const links = [...(seed.matches("a[href]") ? [seed] : []), ...artifactNodes(seed, "a[href]")];
      const controls = [...artifactNodes(seed, "button,[role='button'],a")];
      const downloadControl = controls.find((x) => /ダウンロード|download/i.test([x.getAttribute("aria-label"), x.getAttribute("title"), x.textContent].filter(Boolean).join(" ")));
      const urlAttrs = ["href", "data-href", "data-url", "data-download-url", "data-file-url", "data-content-url", "data-src", "formaction"];
      const candidates = [...links, downloadControl, seed, ...controls].filter(Boolean);
      let link = links[0] || null, href = "";
      for (const el of candidates) {
        for (const key of urlAttrs) {
          const raw = key === "href" && el.href ? el.href : el.getAttribute?.(key);
          if (/^(?:https?:|blob:|data:)/i.test(String(raw || ""))) { href = String(raw); link = link || el; break; }
        }
        if (href) break;
      }
      const text = oneLine(seed.textContent), attr = [seed.getAttribute("download"), seed.getAttribute("aria-label"), seed.getAttribute("title"), link && link.getAttribute("download"), link && link.getAttribute("title")].filter(Boolean).join(" ");
      const urlName = (() => { try { return decodeURIComponent(new URL(href).pathname.split("/").pop() || ""); } catch (_) { return ""; } })();
      const m = [attr, link && oneLine(link.textContent), urlName, text].map((x) => String(x || "").match(FILE_NAME_RE)).find(Boolean); if (!m) continue;
      const name = m[1].replace(/[),.;]+$/, ""), ext = (name.split(".").pop() || "").toUpperCase();
      const key = "f|" + name + "|" + href; if (seen.has(key)) continue; seen.add(key);
      rows.push({ kind: "file", name, format: ext, size: artifactSize(attr + " " + text, seed), href, available: !!href, downloadableInSource: !!downloadControl, sourceEl: sourceEl || seed, orderEl: seed });
    }
    rows.sort((a, b) => {
      const ao = composedOrderNode(a.orderEl), bo = composedOrderNode(b.orderEl);
      return ao === bo ? 0 : (ao.compareDocumentPosition(bo) & Node.DOCUMENT_POSITION_FOLLOWING ? -1 : 1);
    });
    return rows.map((x) => { const y = { ...x }; delete y.orderEl; return y; });
  }
  async function serializableArtifacts(root, acceptNode) {
    const out = [];
    for (const a of artifactsOf(root, null, acceptNode).slice(0, 12)) {
      const x = { kind: a.kind, name: a.name, format: a.format || "", size: Number.isFinite(a.size) ? a.size : null, href: a.href || "", src: a.src || "", width: a.width || null, height: a.height || null, available: a.available !== false, detected: a.kind === "image" ? a.detected !== false : undefined, detection: a.detection || "", downloadableInSource: !!a.downloadableInSource };
      if (x.kind === "image") {
        const original = x.src || x.href;
        const data = /^data:image\//i.test(original) ? original : await resolveImg(original);
        // 比較元タブが閉じても表示できるよう、画像は取得元タブで必ず本体へ変換する。
        // URL は「存在したが本体を取得できない」場合に元チャットへ戻る手掛かりとしてだけ残す。
        if (!x.href) x.href = original;
        x.src = data || "";
        x.available = !!data;
        x.embedded = !!data;
      } else if (x.kind === "file") {
        x.downloadName = artifactDownloadName(x.name, x.format);
        if (/^(?:https?:|blob:|data:)/i.test(x.href || "")) {
          try {
            const request = /^https?:/i.test(x.href || "")
              ? chrome.runtime.sendMessage({ type: "cpw-file-data", url: x.href })
              : fetch(x.href, { credentials: "include" }).then(async (r) => { if (!r.ok) throw new Error("HTTP " + r.status); const b = await r.blob(); return { ok: true, data: await blobToDataUrl(b), type: b.type, size: b.size }; });
            const r = await Promise.race([request, new Promise((resolve) => setTimeout(() => resolve({ ok: false, error: "file acquisition timeout" }), 12000))]);
            if (r?.ok && /^data:/i.test(r.data || "")) { x.data = r.data; x.mime = r.type || "application/octet-stream"; x.bodyAvailable = true; if (Number.isFinite(Number(r.size))) x.size = Number(r.size); }
            else { x.data = ""; x.bodyAvailable = false; x.bodyError = r?.error || "file body unavailable"; }
          } catch (e) { x.data = ""; x.bodyAvailable = false; x.bodyError = String(e && e.message || e); }
        }
      }
      out.push(x);
    }
    return out;
  }
  // 通常の会話書き出しは回答スナップを作る時点で、表示済み画像を canvas から
  // data URL 化して imgData に保持している。実Copilotでは生成画像の視覚要素が
  // aria-hidden のラッパー内に置かれる版があり、通常診断は画像を認識できても、
  // 比較用の成果物走査（アクセシビリティ上の非表示要素を除外）だけが0件になり得る。
  // 同じ最終回答に結び付いたスナップだけをフォールバックにし、A/Bを混ぜずに本体を渡す。
  async function cachedAnswerImages(e) {
    if (!e || !e.ansId) return [];
    let snap = null;
    for (const p of pairCache.values()) {
      const a = (p.answers || []).find((x) => x && x.id === e.ansId);
      if (a && a.snap) { snap = a.snap; break; }
    }
    if (!snap) return [];
    const out = [], seen = new Set();
    for (const id of [...new Set([...(snap.imgs || []), ...(snap.extra || [])])]) {
      const info = imgSrcById.get(id) || {}, original = String(info.src || "");
      if (!original || seen.has(original)) continue; seen.add(original);
      const data = /^data:image\//i.test(original) ? original : (imgData.get(original) || await resolveImg(original));
      out.push({ kind: "image", name: info.alt || "生成画像", src: data || "", href: original, width: null, height: null,
        available: !!data, detected: true, embedded: !!data, detection: "answer-snapshot-cache" });
    }
    return out;
  }
  async function serializableAnswerArtifacts(e, root, acceptNode) {
    const out = await serializableArtifacts(root, acceptNode), cached = await cachedAnswerImages(e);
    const hrefs = new Set(out.filter((x) => x.kind === "image").flatMap((x) => [x.href, /^data:image\//i.test(x.src || "") ? x.src : ""]).filter(Boolean));
    for (const a of cached) {
      if ((a.href && hrefs.has(a.href)) || (a.src && hrefs.has(a.src))) continue;
      out.push(a); if (a.href) hrefs.add(a.href); if (a.src) hrefs.add(a.src);
    }
    return out.slice(0, 12);
  }
  function answerArtifactRoot(e) {
    let root = e && (e.el || e.content); if (!root) return null;
    // 本文の兄弟として置かれた生成画像・ファイルカードまで広げる。ただし、別回答や
    // 利用者プロンプトを含む祖先へは上がらず、A/B の対応を混ぜない。
    for (let p = root.parentElement, i = 0; p && p !== document.body && i < 7; p = p.parentElement, i++) {
      const boundary = p === listEl;
      const otherResponses = [...p.querySelectorAll(RESP_SEL)].filter((r) => r !== e.el && !(e.el && e.el.contains(r)));
      const users = [...p.querySelectorAll("[data-cpw-turn='user']")].filter((u) => !(e.el && e.el.contains(u)));
      if (otherResponses.length || users.length) break;
      root = p;
      if (boundary) break;
    }
    return root;
  }
  function comparisonArtifactScope(e) {
    const primary = answerArtifactRoot(e) || e?.el || e?.content;
    const users = entries.filter((x) => x.role === "user" && x.el?.isConnected);
    const answers = entries.filter((x) => x.role === "assistant" && x.content?.isConnected);
    // 2モデル実行は空の新規チャットへ1質問だけ送る。実画面では生成画像が回答カードの
    // 外側のポータルへ置かれることがあるため、この場合だけページ内へ探索を広げる。
    // 利用者発言内の添付、入力欄、別回答は除き、最後の質問より後ろで回答列と重なる成果物だけを採用する。
    if (!primary || users.length !== 1 || answers.length !== 1 || answers[0] !== e) return { root: primary, accept: null, kind: "answer-root" };
    const user = users[0], answerEl = e.el || e.content;
    const ar = answerEl.getBoundingClientRect();
    const accept = (node) => {
      if (!node || node.nodeType !== 1) return false;
      if (primary === node || composedContains(primary, node)) return true;
      if (composedClosest(node, MINE_SEL + ",[data-cpw-turn='user'],[contenteditable='true'],textarea,form,[role='toolbar'],[aria-hidden='true']")) return false;
      const other = composedClosest(node, RESP_SEL + "," + CONTENT_SEL);
      if (other && other !== e.el && other !== e.content && !(e.el && e.el.contains(other))) return false;
      const orderNode = composedOrderNode(node);
      const pos = user.el.compareDocumentPosition(orderNode);
      if (!(pos & Node.DOCUMENT_POSITION_FOLLOWING)) return false;
      const nr = node.getBoundingClientRect();
      if (nr.width > 0 && ar.width > 0) {
        const overlap = Math.max(0, Math.min(nr.right, ar.right) - Math.max(nr.left, ar.left));
        if (overlap < Math.min(64, nr.width * .25)) return false;
      }
      return true;
    };
    return { root: document, accept, kind: "single-turn-page-fallback" };
  }
  function usableImg(im) {
    if (im.closest(MINE_SEL)) return false;
    const r = im.getBoundingClientRect();
    const w = Math.max(r.width, im.naturalWidth || 0), h = Math.max(r.height, im.naturalHeight || 0);
    return w >= 32 && h >= 32;
  }
  function grabImage(im) {
    const src = im.currentSrc || im.src || "";
    if (!src || imgData.has(src)) return src;
    if (/^data:/i.test(src)) { imgData.set(src, src); return src; }
    try {
      if (im.complete && im.naturalWidth) {
        const max = 1800;
        const k = Math.min(1, max / Math.max(im.naturalWidth, im.naturalHeight));
        const c = document.createElement("canvas");
        c.width = Math.max(1, Math.round(im.naturalWidth * k)); c.height = Math.max(1, Math.round(im.naturalHeight * k));
        c.getContext("2d").drawImage(im, 0, 0, c.width, c.height);
        const big = c.width * c.height > 1500000;
        imgData.set(src, c.toDataURL(big ? "image/jpeg" : "image/png", 0.9));
      }
    } catch (_) { /* 別のサーバーの画像で読み取れないときは、書き出すときに取得を試す */ }
    return src;
  }
  // 要素を、書き出しに使える素の HTML にする（ボタン・アイコン・拡張機能の表示は除く）。
  // 添付の画像がボタンの中にあって消える場合は、別に「添付画像」として残す
  function snapHtml(root, excludes) {
    if (!root) return null;
    const ex = excludes || [];
    const imgs = [...root.querySelectorAll("img")].filter((im) => !ex.some((x) => x.contains(im)) && usableImg(im));
    const ids = imgs.map((im) => {
      const id = "i" + (++imgSeq);
      const src = grabImage(im);
      imgSrcById.set(id, { src, alt: im.alt || "" });
      im.setAttribute("data-cpw-imgid", id);
      return id;
    });
    ex.forEach((x) => x.setAttribute("data-cpw-x", ""));
    let clone;
    try { clone = root.cloneNode(true); }
    finally {
      ex.forEach((x) => x.removeAttribute("data-cpw-x"));
      imgs.forEach((im) => im.removeAttribute("data-cpw-imgid"));
    }
    clone.querySelectorAll("[data-cpw-x]").forEach((n) => n.remove());
    clone.querySelectorAll(SKIP_SEL + ",[aria-hidden='true'],[hidden],template,input,textarea,select,video,audio,iframe,canvas").forEach((n) => n.remove());
    const kept = new Set();
    const KEEP = { A: ["href"], IMG: ["data-cpw-imgid", "alt"], TD: ["colspan", "rowspan"], TH: ["colspan", "rowspan"], OL: ["start"] };
    clone.querySelectorAll("*").forEach((n) => {
      const keep = KEEP[n.tagName] || [];
      [...n.attributes].forEach((a) => { if (!keep.includes(a.name)) n.removeAttribute(a.name); });
      if (n.tagName === "IMG") { const id = n.getAttribute("data-cpw-imgid"); if (id) kept.add(id); else n.remove(); }
      if (n.tagName === "A") { const h = n.getAttribute("href") || ""; if (!/^https?:/i.test(h)) n.removeAttribute("href"); else { n.setAttribute("target", "_blank"); n.setAttribute("rel", "noopener"); } }
    });
    return { html: clone.innerHTML, imgs: ids, extra: ids.filter((id) => !kept.has(id)) };
  }
  function blobToDataUrl(b) {
    return new Promise((res) => { const fr = new FileReader(); fr.onload = () => res(fr.result); fr.onerror = () => res(null); fr.readAsDataURL(b); });
  }
  async function resolveImg(src) {
    if (!src) return null;
    if (imgData.has(src) && imgData.get(src)) return imgData.get(src);
    try {
      const ctrl = new AbortController(), timer = setTimeout(() => ctrl.abort(), 12000);
      let r;
      try { r = await fetch(src, { credentials: "include", signal: ctrl.signal }); }
      finally { clearTimeout(timer); }
      if (!r.ok) throw new Error(r.status);
      const b = await r.blob();
      if (!/^image\//i.test(b.type)) throw new Error("type");
      const d = await blobToDataUrl(b);
      imgData.set(src, d);
      return d;
    } catch (_) {
      // content script の fetch が CORS で拒否された画像は、host permission を持つ
      // service worker で取得する。blob: は元タブでしか読めないため上の経路だけを使う。
      if (/^https?:/i.test(src)) {
        try {
          const r = await Promise.race([
            chrome.runtime.sendMessage({ type: "cpw-image-data", url: src }),
            new Promise((resolve) => setTimeout(() => resolve({ ok: false, error: "image acquisition timeout" }), 12000))
          ]);
          if (r && r.ok && /^data:image\//i.test(r.data || "")) { imgData.set(src, r.data); return r.data; }
        } catch (_) {}
      }
      imgData.set(src, null); return null;
    }
  }

  // ---- 書き出し：Markdown／単一 HTML ----
  const selectedIds = new Set();
  function exportTitleStamp() {
    const firstUser = entries.find((e) => e.role === "user");
    const firstText = firstUser ? oneLine(firstUser.text).slice(0, 40) : "";
    let title = isChatPage()
      ? (document.title || "").replace(/\s*[|｜-]\s*(Microsoft 365 )?Copilot.*$/i, "").trim()
      : `Copilot（${officeName()}）${firstText ? " " + firstText : ""}`;
    if (!title) title = firstText || "Copilot の会話";
    const now = new Date();
    const p = (n) => String(n).padStart(2, "0");
    const stamp = `${now.getFullYear()}-${p(now.getMonth() + 1)}-${p(now.getDate())} ${p(now.getHours())}:${p(now.getMinutes())}`;
    return { title, stamp };
  }
  const KIND_LABEL = { all: "会話全体", answers: "回答だけ", questions: "質問だけ", selected: "選んだやり取り" };
  const KIND_FILE = { all: "", answers: "回答のみ", questions: "質問のみ", selected: "選択" };
  function pickPairs(kind) {
    collect(); afterCollect();
    let pairs = [...pairCache.values()].sort((a, b) => a.order - b.order);
    if (kind === "selected") pairs = pairs.filter((p) => selectedIds.has(p.id));
    return pairs;
  }
  const fileName = (title, kind, stamp, ext) => (`${title}${KIND_FILE[kind] ? " " + KIND_FILE[kind] : ""} ${stamp.replace(/:/g, "").replace(/ /g, "_")}`)
    .replace(/[\\/:*?"<>|\u0000-\u001f]/g, "_").slice(0, 150) + "." + ext;
  function exportMarkdown(kind) {
    const pairs = pickPairs(kind);
    if (!pairs.length) return { ok: false, error: kind === "selected" ? "選ばれたやり取りが見つかりません" : "会話が見つかりません" };
    const { title, stamp } = exportTitleStamp();
    let md = `# ${title}\n\n> 書き出し日時：${stamp}\n> 範囲：${KIND_LABEL[kind]}（${pairs.length} 件）\n> 画面に一度読み込まれたやり取りだけを含みます。\n\n`;
    let n = 0, missing = 0;
    for (const p of pairs) {
      n++;
      const answers = (p.answers || []).filter((a) => a && a.md);
      if (!answers.length && kind !== "questions") missing++;
      const star = isStarred({ skey: p.skey }) ? "★ " : "";
      if (kind !== "answers") md += `## ${star}あなた（${n}）\n\n${p.userMd || p.text || ""}\n\n`;
      if (kind !== "questions") for (const a of answers) md += `## ${kind === "answers" ? star : ""}Copilot（${n}）\n\n${a.md}\n\n`;
      md += "---\n\n";
    }
    if (missing) md += `> 回答を読み込めなかったやり取りが ${missing} 件あります。該当箇所までスクロールしてから、もう一度書き出してください。\n`;
    downloadText(fileName(title, kind, stamp, "md"), md + "\n", "text/markdown");
    return { ok: true, count: pairs.length, missing };
  }
  const esc = (s) => String(s || "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  async function snapToHtml(snap, fallbackText, stats) {
    if (!snap) return `<p>${esc(fallbackText || "")}</p>`;
    let html = snap.html;
    const map = {};
    for (const id of snap.imgs) {
      const info = imgSrcById.get(id);
      const d = info ? await resolveImg(info.src) : null;
      if (d) stats.ok++; else stats.ng++;
      map[id] = d ? `<img src="${d}" alt="${esc(info.alt)}">` : `<span class="noimg">［画像を取り込めませんでした${info && info.alt ? "：" + esc(info.alt) : ""}］</span>`;
    }
    html = html.replace(/<img[^>]*data-cpw-imgid="(i\d+)"[^>]*>/g, (m, id) => map[id] || "");
    const extra = snap.extra.map((id) => map[id]).filter(Boolean);
    if (extra.length) html += `<div class="att">${extra.join("")}</div>`;
    return html;
  }
  async function exportHtml(kind) {
    const pairs = pickPairs(kind);
    if (!pairs.length) return { ok: false, error: kind === "selected" ? "選ばれたやり取りが見つかりません" : "会話が見つかりません" };
    const { title, stamp } = exportTitleStamp();
    const stats = { ok: 0, ng: 0 };
    let body = "", n = 0, missing = 0;
    for (const p of pairs) {
      n++;
      const answers = (p.answers || []).filter((a) => a && (a.snap || a.md));
      if (!answers.length && kind !== "questions") missing++;
      const star = isStarred({ skey: p.skey }) ? "★ " : "";
      body += `<section class="turn" id="t${n}">`;
      if (kind !== "answers") body += `<div class="who you">${star}あなた（${n}）</div><div class="msg you">${await snapToHtml(p.userSnap, p.text, stats)}</div>`;
      if (kind !== "questions") for (const a of answers) body += `<div class="who ai">${kind === "answers" ? star : ""}Copilot（${n}）</div><div class="msg ai">${await snapToHtml(a.snap, a.md, stats)}</div>`;
      body += "</section>";
    }
    const toc = pairs.map((p, i) => `<li><a href="#t${i + 1}">${esc(oneLine(p.text).slice(0, 80) || "（質問 " + (i + 1) + "）")}</a></li>`).join("");
    const notes = [];
    if (missing) notes.push(`回答を読み込めなかったやり取りが ${missing} 件あります。該当箇所までスクロールしてから、もう一度書き出してください。`);
    if (stats.ng) notes.push(`取り込めなかった画像が ${stats.ng} 件あります（別のサーバーにある画像など）。`);
    const doc = `<!doctype html><html lang="ja"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>${esc(title)}</title><style>
body{margin:0;background:#f5f5f5;color:#242424;font:15px/1.75 "Segoe UI","Yu Gothic UI","Meiryo",sans-serif}
main{max-width:920px;margin:0 auto;padding:28px 20px 60px}
h1{font-size:22px;margin:0 0 6px}.meta{color:#666;font-size:13px;margin-bottom:16px}
.note{background:#fff4ce;border:1px solid #f2d27a;border-radius:8px;padding:8px 12px;font-size:13px;margin:8px 0}
nav{background:#fff;border:1px solid #e0e0e0;border-radius:10px;padding:10px 16px;margin:12px 0 24px}nav summary{cursor:pointer;font-weight:600}
nav ol{margin:8px 0 0;padding-left:22px}nav a{color:var(--cpw-accent,#0f6cbd);text-decoration:none}
.turn{margin:0 0 28px;padding-top:4px}.who{font-size:12px;font-weight:600;color:#666;margin:14px 0 4px}
.msg{border-radius:12px;padding:10px 16px;overflow-x:auto}.msg.you{background:#e8ebfa;margin-left:12%}.msg.ai{background:#fff;border:1px solid #e3e3e3}
.msg img{max-width:100%;height:auto;border-radius:6px;border:1px solid #ddd;display:block;margin:8px 0}
.att{display:flex;flex-wrap:wrap;gap:8px}.att img{max-width:48%;margin:4px 0}
.noimg{color:#a4262c;font-size:12px}pre{background:#1e1e1e;color:#eee;padding:12px;border-radius:8px;overflow-x:auto;font:13px/1.5 Consolas,monospace}
code{font-family:Consolas,monospace;background:rgba(127,127,127,.15);padding:0 4px;border-radius:4px}pre code{background:none;padding:0}
table{border-collapse:collapse;margin:8px 0}th,td{border:1px solid #ccc;padding:4px 8px;vertical-align:top}th{background:#f0f0f0}
blockquote{border-left:4px solid #ccc;margin:8px 0;padding:2px 12px;color:#555}
@media print{body{background:#fff}nav{display:none}.msg.ai{border-color:#ccc}}
</style></head><body><main>
<h1>${esc(title)}</h1><div class="meta">書き出し日時：${esc(stamp)}　範囲：${KIND_LABEL[kind]}（${pairs.length} 件）　画面に一度読み込まれたやり取りだけを含みます。</div>
${notes.map((x) => `<div class="note">${esc(x)}</div>`).join("")}
<nav><details open><summary>目次（${pairs.length} 件）</summary><ol>${toc}</ol></details></nav>
${body}
</main></body></html>`;
    downloadText(fileName(title, kind, stamp, "html"), doc, "text/html");
    return { ok: true, count: pairs.length, missing, imgOk: stats.ok, imgNg: stats.ng };
  }
  function downloadText(name, text, type) {
    const url = URL.createObjectURL(new Blob([text], { type: type + ";charset=utf-8" }));
    const a = document.createElement("a");
    a.href = url; a.download = name; a.style.display = "none";
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 30000);
  }
  async function runExport(format, kind, anchor) {
    if (kind === "selected" && !selectedIds.size) { showTip(anchor, "書き出すやり取りを選んでください", true); return; }
    if (anchor) showTip(anchor, "書き出しています…", true);
    let r;
    try { r = format === "html" ? await exportHtml(kind) : exportMarkdown(kind); }
    catch (err) { r = { ok: false, error: "書き出せませんでした：" + err.message }; }
    if (!anchor) return r;
    if (!r.ok) { showTip(anchor, r.error, true); return r; }
    let msg = `${r.count} 件を ${format === "html" ? "HTML" : "Markdown"} で書き出しました`;
    if (r.imgNg) msg += `\n取り込めなかった画像：${r.imgNg} 件`;
    if (r.missing) msg += `\n回答を読み込めなかったやり取り：${r.missing} 件`;
    showTip(anchor, msg, true);
    setTimeout(hideTip, 3500);
    return r;
  }
  // 書き出しメニュー：上で形式（Markdown／HTML）を選び、下で範囲を選ぶ。形式は前回の選択を覚えておく
  function exportMenu(btn) {
    closePop(); extrasCss();
    let fmt = LS.get("cpwExportFormat", "md") === "html" ? "html" : "md";
    popEl = document.createElement("div"); popEl.id = "cpw-pop";
    const th = themeOf(); popEl.style.color = th.color; popEl.style.background = th.bg;
    const h = document.createElement("div"); h.className = "ph"; h.textContent = "書き出す（Esc で閉じる）"; popEl.appendChild(h);
    const seg = document.createElement("div"); seg.className = "cpw-seg";
    const note = document.createElement("div"); note.className = "ph";
    const segBtns = [["md", "Markdown"], ["html", "HTML"]].map(([v, label]) => {
      const b = document.createElement("button"); b.type = "button"; b.textContent = label; b.dataset.v = v;
      b.addEventListener("click", (e) => { e.preventDefault(); e.stopPropagation(); fmt = v; LS.set("cpwExportFormat", v); paint(); });
      seg.appendChild(b); return b;
    });
    const paint = () => {
      segBtns.forEach((b) => b.classList.toggle("on", b.dataset.v === fmt));
      note.textContent = fmt === "html" ? "画像も含めた1つの HTML ファイルにします" : "文章だけの .md ファイルにします（画像は含みません）";
    };
    popEl.append(seg, note, document.createElement("hr"));
    const items = [
      ["会話全体", () => runExport(fmt, "all", btn)],
      ["回答だけ", () => runExport(fmt, "answers", btn)],
      ["質問だけ", () => runExport(fmt, "questions", btn)],
      ["質問と回答を選ぶ…", () => { mapState.open = true; mapState.select = true; mapState.selectFormat = fmt; saveMapState(); renderMap(true); reposition(); }]
    ];
    for (const [label, fn] of items) {
      const b = document.createElement("button"); b.type = "button"; b.className = "pi"; b.textContent = label;
      b.addEventListener("click", (e) => { e.preventDefault(); e.stopPropagation(); closePop(); fn(); });
      popEl.appendChild(b);
    }
    paint();
    document.body.appendChild(popEl);
    const r = btn.getBoundingClientRect(), pr = popEl.getBoundingClientRect();
    const vw = document.documentElement.clientWidth, vh = window.innerHeight;
    popEl.style.left = Math.round(Math.max(4, Math.min(vw - pr.width - 4, r.left - pr.width - 8))) + "px";
    popEl.style.top = Math.round(Math.max(4, Math.min(vh - pr.height - 4, r.top + r.height / 2 - pr.height / 2))) + "px";
  }
  function renderSelBar() {
    if (!mapEl) return;
    let bar = mapEl.querySelector(".cpw-selbar");
    if (!bar) {
      bar = document.createElement("div"); bar.className = "cpw-selbar";
      mapEl.insertBefore(bar, mapEl.querySelector(".cpw-list"));
    }
    bar.hidden = !mapState.select;
    if (!mapState.select) return;
    bar.textContent = "";
    const label = document.createElement("span"); label.textContent = `書き出すやり取りを選んでください（選択中 ${selectedIds.size} 件）`;
    const mk = (text, fn, pri) => { const b = document.createElement("button"); b.type = "button"; b.textContent = text; if (pri) b.className = "pri"; b.addEventListener("click", (ev) => { ev.stopPropagation(); fn(b); }); return b; };
    const fmt = mapState.selectFormat === "html" ? "html" : "md";
    bar.append(label,
      mk(fmt === "html" ? "HTML で書き出す" : "Markdown で書き出す", (b) => runExport(fmt, "selected", b), true),
      mk(fmt === "html" ? "Markdown にする" : "HTML にする", () => { mapState.selectFormat = fmt === "html" ? "md" : "html"; renderSelBar(); }),
      mk("すべて", () => { mapItems.forEach((it) => { if (it.type === "prompt" && idOf(it.e)) selectedIds.add(idOf(it.e)); }); renderMap(true); }),
      mk("解除", () => { selectedIds.clear(); renderMap(true); }),
      mk("終了", () => { mapState.select = false; selectedIds.clear(); renderMap(true); }));
  }

  // ---- 入力欄の一時保存 ----
  const DRAFT_KEY = "cpwDrafts";
  let draftKey = "", draftLast = "", draftTyped = false, draftEl = null, draftImages = [], draftActiveId = "", draftPersistTimer = 0, draftRestoreInFlight = false;
  const markNativePaste = (ms = 2800) => { globalThis.__cpwNativePasteUntil = Math.max(Number(globalThis.__cpwNativePasteUntil || 0), performance.now() + ms); };
  const draftId = () => "d-" + Date.now().toString(36) + "-" + Math.random().toString(36).slice(2, 8);
  const draftSlotsFrom = (d) => {
    const src = d && Array.isArray(d.slots) ? d.slots : (d && (d.text || (d.images && d.images.length)) ? [d] : []);
    return src.filter((x) => x && (x.text || (x.images && x.images.length))).map((x, i) => ({ ...x, id: String(x.id || "legacy-" + (x.at || 0) + "-" + i) }));
  };
  // すでに保存済みの重複も、表示の時点で1件にまとめる
  const draftSig = (x) => String(x.text || "").replace(/\s+/g, " ").trim() + "|" + (x.images || []).map((im) => (im.name || "") + ":" + String(im.data || "").length).join(",");
  const draftSlots = (k) => { const seen = new Set(); return draftSlotsFrom(draftsAll()[k]).sort((a, b) => (b.at || 0) - (a.at || 0)).filter((x) => { const g = draftSig(x); if (seen.has(g)) return false; seen.add(g); return true; }); };
  function draftWriteSlots(k, slots) {
    // 同じ文字と同じ画像の控えは、新しい1件だけを残す。ページの読み込み直後や閉じる直前に
    // 別の id で同じ内容を保存すると、同じ文字数・同じ時刻の復元ボタンが2つ並んでいたため。
    const seen = new Set();
    const keep = (slots || []).filter((x) => x && (x.text || (x.images && x.images.length))).sort((a, b) => (b.at || 0) - (a.at || 0))
      .filter((x) => { const sig = String(x.text || "").replace(/\s+/g, " ").trim() + "|" + (x.images || []).map((im) => (im.name || "") + ":" + String(im.data || "").length).join(","); if (seen.has(sig)) return false; seen.add(sig); return true; })
      .slice(0, 5);
    draftSet(k, keep.length ? { schema: 2, slots: keep, at: keep[0].at || Date.now() } : null);
  }
  function draftUpsert(k, d, id) {
    const useId = String(id || draftId()), slots = draftSlots(k).filter((x) => x.id !== useId && !(String(x.text || "").trim() === String(d.text || "").trim() && (x.images || []).length === (d.images || []).length));
    slots.unshift({ ...d, id: useId }); draftWriteSlots(k, slots); return useId;
  }
  function draftRemove(k, id) { draftWriteSlots(k, draftSlots(k).filter((x) => x.id !== id)); }
  const draftFileToImage = (f) => new Promise((resolve) => { if (!f || !/^image\//.test(f.type || "")) return resolve(null); const r = new FileReader(); r.onload = () => resolve({ name: f.name || "貼り付け画像", data: r.result }); r.onerror = () => resolve(null); r.readAsDataURL(f); });
  async function captureDraftImages(files) {
    if (draftRestoreInFlight) return;
    const k = draftScope();
    // 標準貼り付けの同じイベント内で FileReader と同期 localStorage 書込みを始めると、
    // Copilot 側の画像挿入・描画と競合する。まず「現在編集中」とだけ印を付け、
    // 標準貼り付けを完了させてから控えを作る。現在の添付を復元待ちとしては表示しない。
    draftTyped = true; if (!draftActiveId) draftActiveId = draftId();
    // paste イベントの既定処理と Copilot 側の最初の画像カード描画を先に完了させる。
    // 以前は 900ms 後に FileReader と base64 化を始めており、初回カード生成がまだ続く環境では
    // 同じメインスレッドを奪っていた。ネイティブ貼り付け保護期間が終わるまで完全に待つ。
    const wait = nativePasteBusy()
      ? Math.max(0, Math.ceil(Number(globalThis.__cpwNativePasteUntil || 0) - performance.now()) + 120)
      : 900;
    await new Promise((resolve) => setTimeout(resolve, wait));
    const add = (await Promise.all([...files].slice(0, 8).map(draftFileToImage))).filter(Boolean);
    if (!add.length) { const c = findComposer(); if (!(c && composerRaw(c).trim()) && !draftImages.length) { draftTyped = false; draftActiveId = ""; } return; }
    let total = draftImages.reduce((n, x) => n + String(x.data || "").length, 0);
    for (const im of add) { if (draftImages.length >= 8 || total + im.data.length > 8 * 1024 * 1024) break; draftImages.push(im); total += im.data.length; }
    const persist = () => {
      if (k !== draftScope()) return;
      const c = findComposer(), text = c ? composerRaw(c) : draftLast;
      if (text.trim() || draftImages.length) draftActiveId = draftUpsert(k, { text, images: draftImages.slice(), at: Date.now(), count: c ? countChars(c.tagName === "TEXTAREA" ? c.value : visibleText(c)) : countChars(text) }, draftActiveId);
    };
    clearTimeout(draftPersistTimer);
    draftPersistTimer = setTimeout(() => { if (typeof requestIdleCallback === "function") requestIdleCallback(persist, { timeout: 2500 }); else persist(); }, 1200);
  }
  const draftsAll = () => LS.get(DRAFT_KEY, {}) || {};
  function draftSet(k, d) {
    const all = draftsAll();
    if (d) all[k] = d; else delete all[k];
    const limit = Date.now() - 14 * 86400000;
    for (const x of Object.keys(all)) if (!all[x] || (all[x].at || 0) < limit) delete all[x];
    const ks = Object.keys(all).sort((a, b) => (all[b].at || 0) - (all[a].at || 0));
    for (const x of ks.slice(50)) delete all[x];
    LS.set(DRAFT_KEY, all);
  }
  const draftScope = () => (isChatPage() ? "chat:" + location.pathname.replace(/\/+$/, "") : "office:" + officeName());
  const composerRaw = (c) => (c.tagName === "TEXTAREA" ? c.value : (c.innerText || "")).replace(/[\u200b\ufeff]/g, "").replace(/\s+$/, "");
  async function restoreDraft(text, images, k, id) {
    const c = findComposer();
    if (!c) return;
    draftRestoreInFlight = true;
    c.focus();
    if (c.tagName === "TEXTAREA") {
      const set = Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, "value").set;
      set.call(c, text); c.dispatchEvent(new Event("input", { bubbles: true }));
    } else {
      const rg = document.createRange(); rg.selectNodeContents(c);
      const sel = getSelection(); sel.removeAllRanges(); sel.addRange(rg);
      try {
        const dt = new DataTransfer(); dt.setData("text/plain", text);
        c.dispatchEvent(new ClipboardEvent("paste", { clipboardData: dt, bubbles: true, cancelable: true }));
      } catch (_) {}
      await new Promise((r) => setTimeout(r, 150));
      if (!composerRaw(c).trim()) { c.focus(); document.execCommand("insertText", false, text); }
      await new Promise((r) => setTimeout(r, 150));
      if (!composerRaw(c).trim()) {
        c.focus();
        text.split("\n").forEach((line, i) => {
          if (i) c.dispatchEvent(new InputEvent("beforeinput", { inputType: "insertParagraph", bubbles: true, cancelable: true }));
          if (line) c.dispatchEvent(new InputEvent("beforeinput", { inputType: "insertText", data: line, bubbles: true, cancelable: true }));
        });
      }
    }
    await new Promise((r) => setTimeout(r, 120));
    const textOk = !String(text || "").trim() || !!composerRaw(c).trim();
    let imageOk = true;
    if (Array.isArray(images) && images.length) { try { imageOk = typeof globalThis.__cpwAttachDraftImages === "function" && await globalThis.__cpwAttachDraftImages(images); } catch (_) { imageOk = false; } }
    const ok = textOk && imageOk;
    draftRestoreInFlight = false;
    draftTyped = ok; draftActiveId = ok ? String(id || draftId()) : draftActiveId; draftImages = ok ? (images || []).slice() : (images || []).slice();
    draftLast = composerRaw(c);
    if (ok) {
      // 復元した控えはこのセッションの「編集中」スロットとして維持する。
      // 送信で入力欄が空になれば active スロットだけを消し、別の復元待ちは残す。
      draftActiveId = draftUpsert(k || draftScope(), { text: draftLast, images: draftImages.slice(), at: Date.now(), count: countChars(c.tagName === "TEXTAREA" ? c.value : visibleText(c)) }, draftActiveId);
      hideDraft();
    }
    else {
      if (!textOk) try { await navigator.clipboard.writeText(text); } catch (_) {}
      if (draftEl) showTip(draftEl, imageOk ? "入力欄に戻せませんでした。内容をクリップボードにコピーしたので、貼り付けてください" : "文字は戻しましたが、画像を添付できませんでした。", true);
    }
  }
  function hideDraft() { if (draftEl) draftEl.style.display = "none"; }
  function showDraft(c, slots, k) {
    extrasCss();
    // 拡張機能が同じ画面に2回読み込まれても、復元の帯は1つだけにする
    if (!draftEl || !draftEl.isConnected) { draftEl = document.getElementById("cpw-draft") || document.createElement("div"); draftEl.id = "cpw-draft"; if (!draftEl.isConnected) document.body.appendChild(draftEl); }
    document.querySelectorAll("#cpw-draft").forEach((x) => { if (x !== draftEl) x.remove(); });
    const ds = (slots || []).slice(0, 3), sig = k + "|" + ds.map((d) => d.id + ":" + d.at).join("|");
    if (draftEl.dataset.sig !== sig) {
      draftEl.dataset.sig = sig;
      draftEl.textContent = "";
      for (const d of ds) {
        const t = new Date(d.at), when = `${t.getMonth() + 1}/${t.getDate()} ${String(t.getHours()).padStart(2, "0")}:${String(t.getMinutes()).padStart(2, "0")}`;
        const restore = document.createElement("button"); restore.type = "button";
        restore.textContent = `📝 書きかけを復元（${(Number.isFinite(d.count) ? d.count : countChars(d.text)).toLocaleString("ja-JP")} 文字${d.images && d.images.length ? "・画像 " + d.images.length + "枚" : ""}・${when}）`;
        restore.title = String(d.text || "").slice(0, 300);
        restore.addEventListener("click", (ev) => { ev.preventDefault(); ev.stopPropagation(); restoreDraft(d.text || "", d.images || [], k, d.id); });
        const del = document.createElement("button"); del.type = "button"; del.textContent = "×"; del.title = "この書きかけを破棄";
        del.addEventListener("click", (ev) => { ev.preventDefault(); ev.stopPropagation(); draftRemove(k, d.id); const left = draftSlots(k); if (left.length) showDraft(c, left, k); else hideDraft(); });
        draftEl.append(restore, del);
      }
    }
    const th = themeOf(); draftEl.style.color = th.color; draftEl.style.background = th.bg;
    const top = composerTop(c);
    const box = composerFrame(c).box;
    draftEl.style.display = "flex";
    const h = draftEl.getBoundingClientRect().height || 22;
    draftEl.style.left = Math.round(box.left + 8) + "px";
    draftEl.style.top = Math.round((top == null ? box.top : top) - h - 8) + "px";
  }
  // ---- 処理時間の記録（貼り付けが遅い件の調査用）----
  // 50ms 以上かかった処理だけを、直近20件まで覚えて診断情報に出す。動作は変えない。
  const slowLog = [];
  const timed = (name, fn) => function (...args) {
    const t0 = performance.now();
    try { return fn.apply(this, args); }
    finally {
      const ms = performance.now() - t0;
      if (ms >= 50) { slowLog.push({ name, ms: Math.round(ms), at: new Date().toISOString().slice(11, 23), pairs: pairCache.size, paste: nativePasteBusy() }); if (slowLog.length > 20) slowLog.shift(); }
    }
  };
  const trackDraft = timed("trackDraft", trackDraftInner);
  function trackDraftInner() {
    if (nativePasteBusy() && !draftRestoreInFlight) return;
    if (!active()) { hideDraft(); return; }
    const c = findComposer();
    if (!c || covered()) { hideDraft(); return; }
    const k = draftScope();
    const t = composerRaw(c);
    if (k !== draftKey) {
      const prev = draftKey && draftSlots(draftKey);
      if (prev && prev.length) for (const d of prev) if (d.text && entries.some((e) => e.role === "user" && oneLine(e.text).includes(oneLine(d.text).slice(0, 40)))) draftRemove(draftKey, d.id);
      draftKey = k; draftLast = t; draftTyped = !!t.trim(); draftImages = []; draftActiveId = draftTyped ? draftId() : "";
    }
    if (t !== draftLast) {
      if (t.trim() || draftImages.length) { draftTyped = true; if (!draftActiveId) draftActiveId = draftId(); draftActiveId = draftUpsert(k, { text: t, images: draftImages.slice(), at: Date.now(), count: countChars(c.tagName === "TEXTAREA" ? c.value : visibleText(c)) }, draftActiveId); }
      else if (draftTyped) { if (draftActiveId) draftRemove(k, draftActiveId); draftTyped = false; draftImages = []; draftActiveId = ""; }
      draftLast = t;
    }
    const ds = draftSlots(k);
    if (!t.trim() && ds.length && !draftTyped) showDraft(c, ds, k); else hideDraft();
  }
  setInterval(() => { try { trackDraft(); } catch (_) {} }, 500);
  ["input", "keyup", "cut", "compositionend"].forEach((n) =>
    document.addEventListener(n, () => { const wait = nativePasteBusy() ? 1700 : 30; setTimeout(() => { try { trackDraft(); } catch (_) {} }, wait); }, true));
  document.addEventListener("paste", (e) => {
    // document の capture 段階で findComposer() とレイアウト計測を行うと、Copilot の標準 paste
    // より先に同期処理が走る。イベント経路上の入力欄だけを使い、bubble 後の別タスクで控えを作る。
    const path = typeof e.composedPath === "function" ? e.composedPath() : [e.target];
    const c = path.find((n) => n && n.nodeType === 1 && n.matches?.("[contenteditable='true'],textarea"));
    if (!c || c.closest("[role='dialog'],[class*='cpw-'],[id^='cpw-']")) return;
    const fs = [...((e.clipboardData && e.clipboardData.files) || [])].filter((f) => /^image\//.test(f.type || ""));
    // スクリーンショットのネイティブ添付カードは、paste 後もしばらく DOM を差し替える。
    // その間はテーマ再走査・会話全再収集・控えの保存を止め、完成後に1回だけ追随して点滅を防ぐ。
    markNativePaste(fs.length ? 2800 : 350);
    if (fs.length) setTimeout(() => { void captureDraftImages(fs); }, 0);
    // 画像カード生成中の全会話再走査は MutationObserver 側の1回に任せ、ここでは位置と控えだけ更新する。
    setTimeout(() => { try { trackDraft(); schedulePos(); schedule(); } catch (_) {} }, fs.length ? 2880 : 380);
  }, false);
  document.addEventListener("change", (e) => { const t = e.target, c = findComposer(); if (!c || !t || t.tagName !== "INPUT" || t.type !== "file" || !t.files || !t.files.length) return; const near = t.closest("form") || t.parentElement; if (near && (near.contains(c) || c.closest("form") === near)) void captureDraftImages([...t.files].filter((f) => /^image\//.test(f.type || ""))); }, true);
  window.addEventListener("pagehide", () => { try { clearTimeout(draftPersistTimer); trackDraft(); const c = findComposer(), k = draftScope(), text = c ? composerRaw(c) : draftLast; if ((text.trim() || draftImages.length) && draftActiveId) draftActiveId = draftUpsert(k, { text, images: draftImages.slice(), at: Date.now(), count: c ? countChars(c.tagName === "TEXTAREA" ? c.value : visibleText(c)) : countChars(text) }, draftActiveId); } catch (_) {} });
  chrome.storage.local.get({ cpwDrafts: null }, (v) => {
    if (!v.cpwDrafts) return;
    const all = draftsAll();
    for (const [k, d] of Object.entries(v.cpwDrafts)) if (d && (d.text || (d.images && d.images.length)) && !all[k]) all[k] = d;
    LS.set(DRAFT_KEY, all);
    chrome.storage.local.remove("cpwDrafts");
  });


  // ---- 会話の重なりの調べ（文字が二重に重なって見える件の調査用）----
  // 画面に見えている発言・回答の箱どうしが上下に重なっていれば、その箱と、位置を決めている外側の箱の様子を返す。
  function overlapProbe() {
    try {
      const items = [...document.querySelectorAll(".fai-UserMessage,.fai-CopilotMessage")]
        .filter((e) => !e.parentElement || !e.parentElement.closest(".fai-UserMessage,.fai-CopilotMessage"))
        .map((e) => ({ e, r: e.getBoundingClientRect() }))
        .filter((x) => x.r.height > 0 && x.r.bottom > 0 && x.r.top < innerHeight)
        .sort((a, b) => a.r.top - b.r.top);
      const desc = (e) => { const cs = getComputedStyle(e); return { tag: e.tagName, cls: String(e.className || "").slice(0, 80), pos: cs.position, top: e.style.top || null, transform: cs.transform === "none" ? null : cs.transform.slice(0, 40), h: Math.round(e.getBoundingClientRect().height), styleH: e.style.height || null, overflow: cs.overflowY, scrollH: e.scrollHeight, lh: cs.lineHeight }; };
      const chain = (e) => { const out = []; for (let p = e, i = 0; p && p !== document.body && i < 6; p = p.parentElement, i++) out.push(desc(p)); return out; };
      const hits = [];
      for (let i = 1; i < items.length && hits.length < 3; i++) {
        const a = items[i - 1], b = items[i];
        if (b.r.top < a.r.bottom - 4 && !a.e.contains(b.e)) hits.push({ overlapPx: Math.round(a.r.bottom - b.r.top), upper: chain(a.e), lower: chain(b.e) });
      }
      return { visible: items.length, overlaps: hits };
    } catch (e) { return { error: String(e) }; }
  }

  // ---- 更新の段取り ----
  let pending = false, posPending = false, posTimer = 0, lastBuildSig = "";
  const update = timed("update", updateInner);
  function updateInner() {
    pending = false;
    if (nativePasteBusy()) { schedule(); return; }
    if (!active()) {
      if (composerOnlyPane()) { if (rail) rail.style.display = "none"; if (mapEl) mapEl.style.display = "none"; drawComposerOnly(); return; }
      removeUi(); return;
    }
    collect();
    try { afterCollect(); } catch (_) {}
    if (!entries.length && !loadedPrompts.size && !pairCache.size) { lastBuildSig = ""; if (rail) rail.style.display = "none"; if (mapEl) mapEl.style.display = "none"; drawComposerOnly(); return; }
    const buildSig = JSON.stringify([entries.map((e) => [e.role, e.skey || "", e.count, oneLine(e.text).slice(0, 80)]), T, mapState.open, mapState.select, mapState.q]);
    extrasCss();
    syncLocalTurnTools();
    if (buildSig === lastBuildSig && rail && rail.isConnected && layer && layer.isConnected) { reposition(); return; }
    lastBuildSig = buildSig;
    ensureUi();
    buildTicks();
    syncAnswerMetaBars();
    renderMap();
    reposition();
  }
  function reposition() {
    posPending = false;
    if (nativePasteBusy()) { schedulePos(); return; }
    if (!rail || (!entries.length && !loadedPrompts.size && !pairCache.size)) { if (active() || composerOnlyPane()) drawComposerOnly(); return; }
    if (covered()) {
      rail.style.display = "none"; if (layer) layer.textContent = ""; if (mapEl) mapEl.style.display = "none"; hideTip();
      return;
    }
    try { placeRail(); placeOverlay(); addGenTotal(); } catch (_) {}
    try { if (fixChatWidth()) requestAnimationFrame(() => { try { placeRail(); placeOverlay(); addGenTotal(); } catch (_) {} }); } catch (_) {}
    try { alignSuggestions(); } catch (_) {}
  }
  function schedule() {
    if (pending) return;
    pending = true;
    const delay = nativePasteBusy() ? Math.max(450, Math.ceil(Number(globalThis.__cpwNativePasteUntil || 0) - performance.now()) + 80) : 400;
    setTimeout(update, delay);
  }
  function schedulePos() {
    if (nativePasteBusy()) {
      if (posTimer) return;
      posPending = true;
      posTimer = setTimeout(() => { posTimer = 0; posPending = false; schedulePos(); }, nativePasteDelay(120));
      return;
    }
    if (posPending) return;
    posPending = true; requestAnimationFrame(reposition);
  }

  const mine = (n) => n && n.nodeType === 1 ? !!n.closest(MINE_SEL) : !!(n && n.parentElement && n.parentElement.closest(MINE_SEL));
  const start = () => {
    if (!document.body) return setTimeout(start, 300);
    new MutationObserver((recs) => { if (recs.every((r) => mine(r.target))) return; schedule(); schedulePos(); })
      .observe(document.body, { childList: true, subtree: true, characterData: true, attributes: true,
        attributeFilter: ["class", "style", "aria-expanded", "aria-posinset", "aria-setsize", "data-message-index", "data-virtualizer-index", "data-virtualizer-key"] });
    // 発言・回答の小部品は DOM に直結したため、スクロールのたびの全会話再収集は不要。
    // 固定の目次・入力欄情報だけを1フレームに1回位置合わせする。
    document.addEventListener("scroll", (e) => { if (!mine(e.target)) schedulePos(); }, true);
    window.addEventListener("resize", schedulePos);
    document.addEventListener("input", (e) => { if (!mine(e.target)) schedulePos(); }, true);
    document.addEventListener("click", (e) => { if (!mine(e.target)) setTimeout(schedulePos, 150); }, true);
    setInterval(schedule, 15000);
    schedule();
  };
  start();

  // ---- 拡張機能のメニューから呼ぶもの ----
  window.__cpwToolsProbe = () => { try { if (active()) collect(); } catch (_) {} return { active: active(), turns: entries.length }; };
  window.__cpwExportMd = () => { try { return exportMd(); } catch (e) { return { ok: false, error: String(e) }; } };
  window.__cpwConversationData = () => {
    try { if (active()) collect(); } catch (_) {}
    const out = []; let question = "", qi = 0;
    for (const e of entries) {
      if (e.role === "user") { question = oneLine(e.text); qi++; continue; }
      if (e.role === "assistant" && question) {
        // 生成画像は本文要素の兄弟（同じ回答カード内）に置かれることがある。
        // 本文だけでなく回答カード全体を対象にし、質問側の添付までは広げない。
        const artifacts = artifactsOf(answerArtifactRoot(e) || e.el || e.content, e.el);
        if (oneLine(e.text) || artifacts.length) out.push({ id: "turn-" + qi + "-" + out.length, question, answer: (e.text || "").trim(), artifacts, source: { kind: "current-chat" } });
      }
    }
    return out;
  };
  window.__cpwBatchArtifacts = async () => {
    try { if (active()) { collect(); afterCollect(); } } catch (_) {}
    const e = [...entries].reverse().find((x) => x.role === "assistant" && x.content && x.content.isConnected);
    if (!e) return [];
    const scope = comparisonArtifactScope(e);
    return serializableAnswerArtifacts(e, scope.root, scope.accept);
  };
  // 背面の比較用タブで、画像の遅延読込を利用者のタブ切替なしに進める。
  // 認証やアクセス制限は変更せず、現在の DOM にある最終回答範囲だけを読み取る。
  window.__cpwPrepareBatchArtifacts = async (arg) => {
    const opts = arg && typeof arg === "object" ? arg : {};
    const waitMs = Math.max(0, Math.min(6000, Number(opts.waitMs) || 3000));
    const delay = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
    const scrollState = [], remember = (el) => {
      if (!el || scrollState.some((x) => x.el === el)) return;
      if (el === window) scrollState.push({ el, x: window.scrollX, y: window.scrollY });
      else scrollState.push({ el, x: el.scrollLeft, y: el.scrollTop });
    };
    try { if (active()) { collect(); afterCollect(); } } catch (_) {}
    const e = [...entries].reverse().find((x) => x.role === "assistant" && x.content && x.content.isConnected);
    if (!e) return { artifacts: [], diagnostic: { stage: "answer-not-detected", hidden: document.hidden, detectedImages: 0, embeddedImages: 0, unavailableImages: 0 } };
    const scope = comparisonArtifactScope(e), root = scope.root, acceptNode = scope.accept;
    remember(window);
    for (let p = root; p && p !== document.body; p = p.parentElement) if (p.scrollHeight > p.clientHeight + 8 || p.scrollWidth > p.clientWidth + 8) remember(p);
    const deadline = Date.now() + waitMs; let artifacts = [], candidateImages = 0, progressPlaceholders = 0;
    try {
      do {
        const candidates = artifactNodes(root, "img,picture,[role='img'],canvas,[style*='background-image']")
          .filter((node) => !acceptNode || acceptNode(node.matches("picture") ? (node.querySelector("img") || node) : node));
        const progress = candidates.filter((node) => imageProgressPlaceholder(node.matches("picture") ? (node.querySelector("img") || node) : node));
        progressPlaceholders = Math.max(progressPlaceholders, progress.length);
        candidateImages = Math.max(candidateImages, candidates.length - progress.length);
        try { root.scrollIntoView({ block: "center", inline: "nearest", behavior: "auto" }); } catch (_) {}
        for (const node of candidates) {
          const im = node.matches("picture") ? node.querySelector("img") : node;
          if (!im) continue;
          if (im.tagName === "IMG") {
            try { im.loading = "eager"; } catch (_) {}
            if (!im.getAttribute("src")) {
              const lazy = im.getAttribute("data-src") || im.getAttribute("data-lazy-src") || im.getAttribute("data-original") || "";
              if (/^(?:https?:|blob:|data:image\/)/i.test(lazy)) im.setAttribute("src", lazy);
            }
             if (!im.getAttribute("srcset")) {
               const lazySet = im.getAttribute("data-srcset") || im.getAttribute("data-lazy-srcset") || "";
               if (lazySet) im.setAttribute("srcset", lazySet);
             }
             const picture = im.closest("picture");
             if (picture) for (const source of picture.querySelectorAll("source")) {
               if (!source.getAttribute("srcset")) { const lazySet = source.getAttribute("data-srcset") || source.getAttribute("data-lazy-srcset") || ""; if (lazySet) source.setAttribute("srcset", lazySet); }
             }
          }
          try { im.scrollIntoView({ block: "center", inline: "nearest", behavior: "auto" }); } catch (_) {}
        }
        await delay(250);
        artifacts = await serializableAnswerArtifacts(e, root, acceptNode);
        const images = artifacts.filter((x) => x.kind === "image");
        if (images.some((x) => x.available !== false && /^data:image\//i.test(x.src || ""))) break;
      } while (Date.now() < deadline);
    } finally {
      for (let i = scrollState.length - 1; i >= 0; i--) {
        const s = scrollState[i];
        try { if (s.el === window) window.scrollTo(s.x, s.y); else { s.el.scrollLeft = s.x; s.el.scrollTop = s.y; } } catch (_) {}
      }
    }
    const images = artifacts.filter((x) => x.kind === "image"), embedded = images.filter((x) => x.available !== false && /^data:image\//i.test(x.src || "")).length;
    const cachedImages = images.filter((x) => x.detection === "answer-snapshot-cache").length;
    return { artifacts, diagnostic: { stage: embedded ? "image-body-acquired" : (progressPlaceholders ? "image-generation-in-progress" : (images.length || candidateImages ? "image-detected-body-unavailable" : "image-not-detected")), hidden: document.hidden, associationScope: scope.kind, candidateImages, cachedAnswerImages: cachedImages, progressPlaceholders, detectedImages: images.length, embeddedImages: embedded, unavailableImages: images.length - embedded } };
  };
  window.__cpwToolsDiag = () => {
    const cut = (s, n = 60) => (s || "").toString().slice(0, n);
    const rect = (el) => { if (!el) return null; const r = el.getBoundingClientRect ? el.getBoundingClientRect() : el; return `${Math.round(r.right - r.left)}x${Math.round(r.bottom - r.top)}@${Math.round(r.left)},${Math.round(r.top)}`; };
    return {
      version: TOOLS_VERSION, build: typeof CPW_BUILD_NAME === "string" ? CPW_BUILD_NAME : null, railPad: listEl ? (listEl.getAttribute("data-cpw-railpad") || null) : null,
      slow: slowLog.slice(), overlap: overlapProbe(),
      performance: { styleWrites: perf.styleWrites, decorationRuns: perf.decorationRuns, measureRuns: perf.measureRuns, changes5s: (perf.recent = perf.recent.filter((x) => x >= Date.now() - 5000)).length },
      attachChips: document.querySelectorAll("[data-cpw-attach]").length, attachHow: attachDiag.how, attachExplicitOnly: false, attachRejected: attachDiag.rejected,
      attachRules: { explicit: "reference/attachment/context-chip", structural: "composer-only + leading-icon + underlined-or-bottom-bordered-name + separate-noneditable-part", filenameOnly: false },
      attachCandidateProbe: attachDiag.probes,
      attachProbe: [...document.querySelectorAll("[data-cpw-attach]")].slice(0, 3).map((c) => (c.id ? "#" + c.id.slice(0, 18) + " " : "") + c.tagName + ":" + oneLine(c.textContent).slice(0, 24) + "@" + Math.round(c.getBoundingClientRect().width) + "x" + Math.round(c.getBoundingClientRect().height)),
      attachPaint: (() => { const c = document.querySelector("[data-cpw-attach]"); if (!c) return null; const cs = getComputedStyle(c); return { bg: cs.backgroundColor, img: cs.backgroundImage.slice(0, 80), radius: cs.borderTopLeftRadius, color: cs.color, scheme: getComputedStyle(document.documentElement).colorScheme, display: cs.display }; })(),
      refProbe: [...document.querySelectorAll(REF_SEL)].slice(0, 5).map((r) => ({ tag: r.tagName, id: (r.id || "").slice(0, 24), testid: (r.getAttribute("data-testid") || "").slice(0, 40), text: oneLine(r.textContent).slice(0, 30), box: Math.round(r.getBoundingClientRect().width) + "x" + Math.round(r.getBoundingClientRect().height), inEditor: !!r.closest("[contenteditable='true']") })),
      composerWrap: (() => { const w = document.querySelector("[data-cpw-cwrap]"); if (!w) return null; const r = w.getBoundingClientRect(); return Math.round(r.width) + "x" + Math.round(r.height); })(),
      segs: [...document.querySelectorAll("[data-cpw-seg]")].map((g) => [...g.querySelectorAll("[data-cpw-segitem]")].map((c) => (c.hasAttribute("data-cpw-segon") ? "*" : "") + shownTextOf(c)).join("|")),
      segHow: segState.groups.map((g) => g.how).concat(segState.how.map((h) => "skip " + h)),
       scrollJumps: jumpLog.slice(-6), spoPane: isSpoCopilotPane(), composerOnly: composerOnlyPane(), spoPins: window.__cpwSpoPinsDiag ? window.__cpwSpoPinsDiag() : null, enterNewline: enterNewline(), settingsProduct: settingsProduct(), teams: (() => { const c = teamsContext(); return c ? { mode: c.mode, root: !!c.root, feed: !!c.feed, compact: c.mode === "B" } : null; })(), workCards: workDiag, extras: (() => { try { const g = genSummary(); return { fontScale: teamsCompact() ? 100 : T.fontScale, generating: genState, unread: !!unreadTarget, prevPos: posPrev ? cut(posPrev.text, 30) : null, prevPosAtEnd: posPrev ? !!posPrev.atEnd : null, savedPos: !!posAll()[convKey()], pairs: pairCache.size, folded: foldSet.size, draft: !!draftsAll()[draftScope()], draftImages: ((draftsAll()[draftScope()] || {}).images || []).length, draftScope: cut(draftScope(), 60), genTotalMs: g.total, answerTimeMs: g.answer, reasoningTimeMs: g.reasoning, genKnown: g.known, genMeasured: g.measured, reasonedOnly: g.reasonedOnly, genAll: g.all, promptChars: g.promptChars, answerChars: g.answerChars, totalChars: g.totalChars, workTotalMs: workDiag.totalMs, workCount: workDiag.storedCards.length, workMeasured: workDiag.measured, workUnmeasured: workDiag.unmeasured, copyAnchors: [...document.querySelectorAll("[data-cpw-copy-anchor]")].map((b) => b.getAttribute("data-cpw-copy-anchor")), images: imgData.size, composerTop: (() => { const c = findComposer(); return c ? Math.round(composerTop(c)) : null; })() }; } catch (err) { return { error: String(err) }; } })(), queue: window.__cpwQueueDiag ? window.__cpwQueueDiag() : null, blockCopy: window.__cpwBlockCopyDiag ? window.__cpwBlockCopyDiag() : null, active: active(), chatPage: isChatPage(), officePane: isOfficePane(), settings: T, map: mapState,
      convKey: (() => { try { return cut(convKey(), 80); } catch (_) { return null; } })(), stars: starList().length,
      contentRight: (() => { try { return Math.round(contentRight()); } catch (_) { return null; } })(),
      covered: (() => { try { return covered(); } catch (_) { return null; } })(), headerBottom: (() => { try { return Math.round(headerBottom()); } catch (_) { return null; } })(),
      chatWidth: (() => { const r = document.documentElement; return { on: r.hasAttribute("data-cpw-chatwide"), cw: getComputedStyle(r).getPropertyValue("--cpw-cw").trim(), marked: document.querySelectorAll("[data-cpw-cw]").length, lastResp: (() => { const e = [...entries].reverse().find((x) => x.role === "assistant"); if (!e) return null; const out = []; for (let el = e.content; el && el !== listEl && out.length < 10; el = el.parentElement) { const cs = getComputedStyle(el); out.push({ cls: cut(typeof el.className === "string" ? el.className : "", 30), mark: el.hasAttribute("data-cpw-cw"), maxW: cs.maxWidth, w: Math.round(el.getBoundingClientRect().width) }); } return out; })() }; })(),
      history: (() => { const b = historyToggle(); return b ? { label: [b.getAttribute("aria-label"), b.getAttribute("title")].join(" ").trim().slice(0, 40), expanded: b.getAttribute("aria-expanded"), collapsed: historyCollapsed(b) } : null; })(),
      composer: (() => { const c = findComposer(); if (!c) return null; const f = composerFrame(c); const vt = c.tagName === "TEXTAREA" ? c.value : visibleText(c);
        return { frame: rect(f.box), btns: f.btns.length, tag: c.tagName, label: c.getAttribute("aria-label"), innerTextLen: (c.innerText || "").length, textContentLen: (c.textContent || "").length, visibleLen: vt.length, counted: countChars(vt), sample: cut(vt, 20) }; })(),
      list: listEl ? { tag: listEl.tagName, cls: cut(listEl.className), rect: rect(listEl), children: listEl.children.length } : null,
      toc: { loadedPrompts: loadedPrompts.size, ticks: navTargets.length, stable: loadedPrompts.size > 0,
        first: navTargets[0] ? { key: cut(navTargets[0].key, 40), messageIndex: navTargets[0].messageIndex, virtualizerIndex: navTargets[0].virtualizerIndex, ariaPos: navTargets[0].ariaPos } : null,
        last: navTargets.length ? (() => { const e = navTargets[navTargets.length - 1]; return { key: cut(e.key, 40), messageIndex: e.messageIndex, virtualizerIndex: e.virtualizerIndex, ariaPos: e.ariaPos }; })() : null },
      entries: entries.slice(-10).map((e) => {
        const o = { role: e.role, count: e.count, text: cut(e.text, 30), rect: rect(e.el) };
        if (e.role === "user") { const pb = promptBox(e); if (pb) { o.bubble = rect(pb.bubble); o.clipped = pb.clipped; } o.textLen = (e.text || "").length; o.sample = cut(e.text, 12); }
        else o.toolbar = !!e.el.querySelector("[role='toolbar']");
        return o;
      })
    };
  };
  // ---- SharePoint・OneDrive の Copilot：「…」メニューの中のチャット履歴にピン留めを付ける ----
  // 旧画面は表（fui-Table）、新画面は専用の履歴リスト内の role=radio が1チャット。
  // 履歴は読み込み中の表示のあとに出て、表示し直されることもあるので、
  // 変化が続いていても一定間隔で付け、0.4 秒ごとに残っているかを確かめて付け直す。
  (() => {
    let onSpo = false;
    try { onSpo = /(^|\.)sharepoint\.com$/i.test(location.hostname) && /\/_layouts\/15\/chat\.aspx$/i.test(location.pathname); } catch (_) {}
    if (!onSpo) return;
    let app = "SharePoint";
    try {
      const u = new URL(location.href);
      const od = typeof cpwOneDriveChatFromUrl === "function" && cpwOneDriveChatFromUrl(u.href);
      app = od ? "OneDriveForBusiness" : "SharePoint";
    } catch (_) {}
    const KEY = "cpwSpoPins_" + app;
    const OPEN_KEY = "cpwSpoPinsOpen";
    let pinsOpen = true;
    chrome.storage.local.get({ [OPEN_KEY]: true }, (v) => { pinsOpen = v[OPEN_KEY] !== false; const b = document.getElementById("cpw-spopins"); if (b) b.dataset.sig = ""; });
    let pins = [], decorated = 0, reattached = 0, lastRows = 0;
    chrome.storage.local.get({ [KEY]: [] }, (v) => { pins = v[KEY] || []; decorate(); });
    chrome.storage.onChanged.addListener((ch, area) => { if (area === "local" && ch[KEY]) { pins = ch[KEY].newValue || []; decorate(); } });
    const save = () => { try { chrome.storage.local.set({ [KEY]: pins }); } catch (_) {} };
    const pkey = (p) => p.title + "#" + p.nth;
    const isPinned = (p) => pins.some((x) => pkey(x) === pkey(p));
    const PIN = "M10.6 1.6l3.8 3.8-1.3.7-2.5 2.5.3 2.9-1.4 1.4-2.6-2.6L3.3 13.9H2.1v-1.2l3.6-3.6-2.6-2.6 1.4-1.4 2.9.3 2.5-2.5z";
    const icon = (filled) => `<svg viewBox="0 0 16 16" width="18" height="18" aria-hidden="true" style="display:block"><path d="${PIN}" fill="${filled ? "currentColor" : "none"}" stroke="currentColor" stroke-width="1.45" stroke-linejoin="round"/></svg>`;
    function spoCss() {
      if (document.getElementById("cpw-spo-style")) return;
      const st = document.createElement("style"); st.id = "cpw-spo-style";
      st.textContent = `
        tr[data-cpw-spo], [role='radio'][data-cpw-spo]{ position:relative; }
        /* チャット履歴の欄の幅：欄（メニュー）から表までの箱を、欄の幅いっぱいにそろえる */
        [data-cpw-sphist]{ max-width:calc(100vw - 16px) !important; min-width:0 !important; box-sizing:border-box !important; }
        /* 保存済みの幅があるか、利用者がいまドラッグしているときだけ Copilot の既定幅を上書きする。 */
        [data-cpw-sphist][data-cpw-spwidth]{ width:var(--cpw-sphw) !important; }
        [data-cpw-sphist] [data-cpw-spchain]{ width:100% !important; max-width:none !important; min-width:0 !important; box-sizing:border-box !important; }
        [data-cpw-sphist] [data-cpw-spov]{ overflow:visible !important; }
        /* 行（tr）と、チャット名の欄（td）までを、表の幅いっぱいに広げる。SharePoint は行と欄に固定の幅を付けている */
        [data-cpw-sphist] [data-cpw-sprow]{ width:100% !important; max-width:none !important; min-width:0 !important; box-sizing:border-box !important; }
        /* チャット名は1行で表示し、はみ出す分は末尾を「…」にする。
           上下が切れないよう、横方向だけ切り取り（clip）、行の高さを確保する */
        [data-cpw-sphist] [data-cpw-spt]{ display:block !important; width:auto !important; max-width:var(--cpw-sptw, 100%) !important; min-width:0 !important;
          white-space:nowrap !important; overflow:hidden !important; text-overflow:ellipsis !important;
          line-height:20px !important; height:auto !important; padding-top:1px !important; padding-bottom:1px !important; }
        [data-cpw-sphist] [data-cpw-spti]{ width:auto !important; min-width:0 !important; max-width:100% !important; white-space:nowrap !important;
          overflow-x:clip !important; overflow-y:visible !important; height:auto !important; }
        /* チャット名の欄は、行の幅いっぱい（px）に固定する。「…」ボタンとピンはこの欄の右端が基準なので、欄は狭めない。
           名前の文字だけを、ピンの左までの幅（--cpw-sptw）に制限する */
        [data-cpw-sphist] [data-cpw-sptc]{ white-space:nowrap !important; overflow-x:clip !important; overflow-y:visible !important; height:auto !important;
          box-sizing:border-box !important; width:var(--cpw-spcw, 200px) !important; max-width:var(--cpw-spcw, 200px) !important;
          min-width:0 !important; flex:0 0 var(--cpw-spcw, 200px) !important; }
        /* 履歴の一覧は横にスクロールさせない */
        [data-cpw-sphist], [data-cpw-sphist] [data-cpw-spnox]{ overflow-x:hidden !important; }
        .cpw-sphandle{ position:absolute; top:0; bottom:0; width:8px; z-index:10; cursor:ew-resize; background:transparent; touch-action:none; }
        .cpw-sphandle::after{ content:""; position:absolute; left:3px; top:50%; width:2px; height:36px; margin-top:-18px; border-radius:2px; background:rgba(127,127,127,.35); }
        .cpw-sphandle:hover, .cpw-sphandle.on{ background:var(--cpw-accent-soft,rgba(15,108,189,.18)); }
        tr[data-cpw-spo] .cpw-spopin, [role='radio'][data-cpw-spo] .cpw-spopin{ position:absolute; right:var(--cpw-pinr, 38px); top:50%; transform:translateY(-50%); z-index:5;
          border:none; background:transparent; color:#616161; border-radius:6px; padding:3px; cursor:pointer; line-height:0; opacity:.35; }
        tr[data-cpw-spo]:hover .cpw-spopin, tr[data-cpw-spo] .cpw-spopin.on,
        [role='radio'][data-cpw-spo]:hover .cpw-spopin, [role='radio'][data-cpw-spo] .cpw-spopin.on{ opacity:1; }
        tr[data-cpw-spo] .cpw-spopin:hover, [role='radio'][data-cpw-spo] .cpw-spopin:hover{ background:rgba(0,0,0,.08); color:#242424; }
        tr[data-cpw-spo] .cpw-spopin.on, [role='radio'][data-cpw-spo] .cpw-spopin.on{ color:var(--cpw-accent,#0f6cbd); }
        /* 新メニューの行本体は Fluent UI の版により flex または grid になる。
           行の直下へ未知の子を増やすと grid の暗黙列へ送られて切り取られるため、
           ピンは既存の content の末尾へ置き、標準［その他の操作］の左側に保つ。 */
        [role='radio'][data-cpw-spmenu]{ width:100% !important; max-width:none !important; min-width:0 !important; box-sizing:border-box !important; }
        [role='radio'][data-cpw-spmenu] > .fui-MenuItem__content{ width:auto !important; max-width:none !important; min-width:0 !important;
          flex:1 1 auto !important; padding-right:0 !important; box-sizing:border-box !important; }
        [role='radio'][data-cpw-spmenu] > .fui-MenuItem__content > .cpw-spopin{ position:static !important; right:auto !important; top:auto !important; transform:none !important;
          flex:0 0 auto !important; margin-left:2px !important; }
        [role='radio'][data-cpw-spmenu] > .fui-MenuItem__content > span[class*='rowTitle_']{ flex:1 1 auto !important; min-width:0 !important; overflow:hidden !important; text-overflow:ellipsis !important; white-space:nowrap !important; }
        [role='radio'][data-cpw-spmenu] > button[data-automation-id^='copilot-hvc-v2-header-chat-history-row-actions-']{ margin-left:2px !important; flex:0 0 auto !important; }
        /* ピン留めの欄は、下の履歴をスクロールしても上に残す */
        #cpw-spopins{ position:sticky; top:0; z-index:8; margin:0; padding:2px 4px 6px; border-bottom:1px solid rgba(127,127,127,.25);
          box-sizing:border-box; width:100%; max-width:100%; min-width:0; overflow-x:hidden; overflow-y:auto;
          max-height:min(var(--cpw-spmaxh, 120px), 32vh); overscroll-behavior:contain; scrollbar-gutter:stable;
          background:var(--cpw-spbg, #fff); }
        #cpw-spopins .h{ display:flex; align-items:center; gap:4px; font-size:12px; font-weight:600; color:#616161; padding:6px 8px 4px;
          cursor:pointer; user-select:none; position:sticky; top:0; z-index:1; background:var(--cpw-spbg, #fff); }
        #cpw-spopins .h:hover{ color:#242424; }
        #cpw-spopins .h .cnt{ font-weight:400; color:#8a8a8a; }
        #cpw-spopins .h .chev{ margin-left:auto; font-size:10px; color:#8a8a8a; }
        #cpw-spopins.closed{ padding-bottom:2px; }
        #cpw-spopins .r{ display:flex; align-items:center; gap:6px; padding:0 4px 0 10px; min-height:32px; border-radius:4px; cursor:pointer; font-size:14px; }
        #cpw-spopins .r:hover{ background:rgba(0,0,0,.05); }
        #cpw-spopins .r{ min-width:0; }
        #cpw-spopins .r span{ display:block; flex:1 1 auto; min-width:0; overflow:hidden; text-overflow:ellipsis; white-space:nowrap; }
        #cpw-spopins .r.gone span{ opacity:.45; }
        #cpw-spopins .r button{ flex:0 0 auto; border:none; background:none; color:var(--cpw-accent,#0f6cbd); cursor:pointer; padding:3px; border-radius:6px; line-height:0; }
        #cpw-spopins .r button:hover{ background:rgba(0,0,0,.08); }`;
      (document.head || document.documentElement).appendChild(st);
    }
    const stop = (el) => ["pointerdown", "mousedown", "pointerup", "mouseup", "keydown"].forEach((n) =>
      el.addEventListener(n, (e) => e.stopPropagation()));
    // チャット名の文字ノード。最初のマスが空（アイコンだけ）のこともあるので、行全体から探す。
    // 見出しの行（列名）や、ボタン・拡張機能の表示の中の文字は除く。
    function rowTitleNode(tr) {
      if (tr.closest("thead") || tr.querySelector("th,[role='columnheader']")) return null;
      if (tr.matches("[role='radio'][data-automation-id^='copilot-hvc-v2-header-chat-history-entry-']")) {
        const exact = tr.querySelector("span[class*='rowTitle_']") || [...tr.querySelectorAll(".fui-MenuItem__content span")].find((n) =>
          !n.closest("button") && !n.matches("[data-automation-id='copilot-hvc-v2-header-chat-history-current-indicator']") && (n.textContent || "").trim());
        if (exact) return exact.firstChild && exact.firstChild.nodeType === Node.TEXT_NODE ? exact.firstChild : exact;
      }
      const w = document.createTreeWalker(tr, NodeFilter.SHOW_TEXT);
      let n;
      while ((n = w.nextNode())) {
        const pe = n.parentElement;
        if (!pe || pe.closest("button,[role='button'],.cpw-spopin,[aria-hidden='true']")) continue;
        const t = n.nodeValue.trim();
        if (t && !/^[\s.…⋯・]*$/u.test(t)) return n;
      }
      return null;
    }
    function rowTitle(tr) {
      if (tr.matches("[role='radio'][data-automation-id^='copilot-hvc-v2-header-chat-history-entry-']")) {
        const full = (tr.getAttribute("title") || tr.getAttribute("aria-label") || "").trim();
        if (full) return full;
      }
      const n = rowTitleNode(tr);
      return n ? String(n.nodeValue == null ? n.textContent : n.nodeValue).trim() : "";
    }
    // 「チャット履歴」の一覧。新メニューの専用リストを優先し、旧画面の表へフォールバックする。
    function findTable() {
      for (const list of document.querySelectorAll("[data-automation-id='copilot-hvc-v2-header-chat-history-list']")) {
        const r = list.getBoundingClientRect();
        // 現行版では専用リストが role=menu / fui-MenuPopover の直下ではなく、
        // presentation 用の中間要素に包まれることがある。安定した automation-id と
        // 実際の履歴行が見えていれば、外側クラス名には依存しない。
        if (r.width && r.height && list.querySelector("[role='radio'][data-automation-id^='copilot-hvc-v2-header-chat-history-entry-']")) return list;
      }
      for (const pop of document.querySelectorAll(".fui-MenuPopover,[role='menu'],.fui-MenuList")) {
        const r = pop.getBoundingClientRect();
        if (!r.width || !r.height) continue;
        const tbl = pop.querySelector("table, .fui-Table, [role='table'], [role='grid']");
        if (tbl && tbl.querySelector("tr,[role='row']")) return tbl;
      }
      for (const tbl of document.querySelectorAll(".fui-Table, table")) {
        const r = tbl.getBoundingClientRect();
        if (r.width && r.height && tbl.querySelector("button[aria-label*='チャット'],button[aria-label*='Chat' i]")) return tbl;
      }
      return null;
    }
    function rowsOf(tbl) {
      if (tbl.matches("[data-automation-id='copilot-hvc-v2-header-chat-history-list']")) {
        return [...tbl.querySelectorAll(":scope > [role='radio'][data-automation-id^='copilot-hvc-v2-header-chat-history-entry-']")].filter((row) => rowTitle(row));
      }
      return [...tbl.querySelectorAll("tr,[role='row']")].filter((tr) => rowTitle(tr));
    }
    function openRow(tr) {
      if (tr.matches("[role='radio'][data-automation-id^='copilot-hvc-v2-header-chat-history-entry-']")) {
        const r = tr.getBoundingClientRect();
        const opt = { bubbles: true, cancelable: true, composed: true, view: window, button: 0, clientX: r.left + Math.min(24, r.width / 3), clientY: r.top + r.height / 2 };
        tr.dispatchEvent(new PointerEvent("pointerdown", { ...opt, pointerType: "mouse", isPrimary: true }));
        tr.dispatchEvent(new MouseEvent("mousedown", opt));
        tr.dispatchEvent(new PointerEvent("pointerup", { ...opt, pointerType: "mouse", isPrimary: true }));
        tr.dispatchEvent(new MouseEvent("mouseup", opt));
        tr.dispatchEvent(new MouseEvent("click", opt));
        return;
      }
      const tn = rowTitleNode(tr);
      const target = (tn && tn.parentElement) || tr.querySelector("td,[role='cell'],[role='gridcell']") || tr;
      const r = target.getBoundingClientRect();
      const opt = { bubbles: true, cancelable: true, composed: true, view: window, button: 0, clientX: r.left + Math.min(20, r.width / 2), clientY: r.top + r.height / 2 };
      target.dispatchEvent(new PointerEvent("pointerdown", { ...opt, pointerType: "mouse", isPrimary: true }));
      target.dispatchEvent(new MouseEvent("mousedown", opt));
      target.dispatchEvent(new PointerEvent("pointerup", { ...opt, pointerType: "mouse", isPrimary: true }));
      target.dispatchEvent(new MouseEvent("mouseup", opt));
      target.dispatchEvent(new MouseEvent("click", opt));
    }
    // 行の右端の「…」（その他の操作）ボタン。ピン留めはその左に置く
    function menuButton(tr) {
      const exact = tr.querySelector("button[data-automation-id^='copilot-hvc-v2-header-chat-history-row-actions-'][aria-haspopup='menu']");
      if (exact) return exact;
      let best = null, bx = -1;
      for (const btn of tr.querySelectorAll("button,[role='button']")) {
        if (btn.classList.contains("cpw-spopin")) continue;
        const r = btn.getBoundingClientRect();
        if (!r.width || !r.height) continue;
        if (r.right > bx) { best = btn; bx = r.right; }
      }
      return best;
    }
    function layoutRow(tr, pin) {
      if (tr.matches("[role='radio'][data-automation-id^='copilot-hvc-v2-header-chat-history-entry-']")) {
        tr.setAttribute("data-cpw-spmenu", "");
        const content = tr.querySelector(":scope > .fui-MenuItem__content")
          || tr.querySelector(":scope > span[class*='MenuItem__content'],:scope > span[class*='rowContent_']");
        if (content && pin.parentElement !== content) content.appendChild(pin);
        pin.style.removeProperty("--cpw-pinr");
        pin.style.removeProperty("right");
        return;
      }
      const tn = rowTitleNode(tr);
      const te = tn && tn.parentElement;
      const cell = te && (te.closest("td,[role='cell'],[role='gridcell']") || null);
      if (te && cell && tr.contains(cell)) {
        if (!te.hasAttribute("data-cpw-spt")) te.setAttribute("data-cpw-spt", "");
        for (let n = te.parentElement; n && n !== cell; n = n.parentElement) if (!n.hasAttribute("data-cpw-spti")) n.setAttribute("data-cpw-spti", "");
        if (!cell.hasAttribute("data-cpw-sptc")) cell.setAttribute("data-cpw-sptc", getComputedStyle(cell).display === "table-cell" ? "table" : "flex");
        // 行（tr）と、行と欄の間の箱も広げる
        for (let n = cell.parentElement; n && n !== tr.parentElement; n = n.parentElement) if (!n.hasAttribute("data-cpw-sprow")) n.setAttribute("data-cpw-sprow", "");
        for (let n = tr.parentElement; n && !n.hasAttribute("data-cpw-spchain") && !n.matches("table,.fui-Table,[role='table'],[role='grid']"); n = n.parentElement) if (!n.hasAttribute("data-cpw-sprow")) n.setAttribute("data-cpw-sprow", "");
      }
      const pr = pin.getBoundingClientRect();
      if (!pr.width) return;
      // ピンの右端を、「…」ボタンの左端のすぐ左にそろえる。ピンの実際の位置を測って、ずれた分だけ直す
      const mb = menuButton(tr);
      if (mb) {
        const delta = pr.right - (mb.getBoundingClientRect().left - 2);
        if (Math.abs(delta) > 1) {
          const cur = parseFloat(pin.style.getPropertyValue("--cpw-pinr")) || 38;
          pin.style.setProperty("--cpw-pinr", Math.max(0, Math.round(cur + delta)) + "px");
        }
      }
      // 1) 欄の幅＝行の右端（右にほかの欄があればその左）まで。行の幅だけで決め、ピンや文字には左右されない
      if (cell && cell.hasAttribute("data-cpw-sptc")) {
        const trr = tr.getBoundingClientRect(), cr = cell.getBoundingClientRect();
        let rightEdge = trr.right;
        for (let sib = cell.nextElementSibling; sib; sib = sib.nextElementSibling) {
          const sr = sib.getBoundingClientRect();
          if (sr.width > 0 && sr.left >= cr.left) rightEdge = Math.min(rightEdge, sr.left);
        }
        const cw = Math.max(80, Math.floor(rightEdge - cr.left));
        const cur = parseFloat(cell.style.getPropertyValue("--cpw-spcw")) || 0;
        if (Math.abs(cw - cur) > 1) cell.style.setProperty("--cpw-spcw", cw + "px");
        if (cell.style.getPropertyValue("--cpw-sppr")) cell.style.removeProperty("--cpw-sppr");
      }
      // 2) 名前の文字の幅＝文字の左端からピンの左端まで（欄の幅は変えないので、ピンは動かない）
      if (te && te.hasAttribute("data-cpw-spt")) {
        const p2 = pin.getBoundingClientRect();
        const tw = Math.max(24, Math.floor(p2.left - te.getBoundingClientRect().left - 6));
        const cur = parseFloat(te.style.getPropertyValue("--cpw-sptw")) || 0;
        if (Math.abs(tw - cur) > 1) te.style.setProperty("--cpw-sptw", tw + "px");
      }
    }
    // ---- チャット履歴の欄（メニュー）の幅 ----
    let histW = null, histDrag = null;
    const loadHistW = () => chrome.storage.sync.get(null, (all) => {
      try {
        const raw = cpwEffective(cpwNormalize(all), "sharepoint").drawerW;
        histW = Number.isFinite(Number(raw)) && Number(raw) > 0 ? Number(raw) : null;
      } catch (_) { histW = null; }
      applyHistWidth();
    });
    loadHistW();
    chrome.storage.onChanged.addListener((ch, area) => { if (area === "sync" && ch.cpwSettings) loadHistW(); });
    function histPopover(tbl) {
      const pop = tbl && tbl.closest(".fui-MenuPopover,[role='menu']");
      if (!pop) return null;
      return pop.closest(".fui-MenuPopover") || pop;
    }
    let curPop = null;
    function applyHistWidth(tbl) {
      const pop = histPopover(tbl || findTable());
      if (curPop && curPop !== pop) {
        curPop.removeAttribute("data-cpw-sphist"); curPop.removeAttribute("data-cpw-spwidth");
        curPop.style.removeProperty("--cpw-sphw"); curPop.style.removeProperty("translate");
      }
      if (!pop) { curPop = null; return; }
      curPop = pop;
      if (!pop) return;
      if (!pop.hasAttribute("data-cpw-sphist")) pop.setAttribute("data-cpw-sphist", "");
      // 「標準」は Copilot 本体が決めた幅を保つ。保存済みの幅、またはドラッグ中の幅だけを上書きする。
      const custom = histDrag ? histDrag.w : histW;
      const hasCustom = Number.isFinite(Number(custom)) && Number(custom) > 0;
      if (hasCustom) {
        const cw = Math.max(240, Math.min(Math.round(Number(custom)), window.innerWidth - 16));
        if (pop.style.getPropertyValue("--cpw-sphw") !== cw + "px") pop.style.setProperty("--cpw-sphw", cw + "px");
        if (!pop.hasAttribute("data-cpw-spwidth")) pop.setAttribute("data-cpw-spwidth", "");
      } else {
        pop.removeAttribute("data-cpw-spwidth");
        pop.style.removeProperty("--cpw-sphw");
      }
      const tb = tbl || findTable();
      if (tb) for (let n = tb; n && n !== pop; n = n.parentElement) {
        if (!n.hasAttribute("data-cpw-spchain")) n.setAttribute("data-cpw-spchain", "");
        // 縦にスクロールする箱は、横にはスクロールさせない
        if (!n.hasAttribute("data-cpw-spnox") && /(auto|scroll)/.test(getComputedStyle(n).overflowY)) n.setAttribute("data-cpw-spnox", "");
      }
      // 利用者が幅を指定して画面の外にはみ出すときだけ、内側へずらす。
      // 標準幅では Copilot 本体の位置決めをそのまま使う。
      pop.style.removeProperty("translate");
      if (hasCustom) {
        const r = pop.getBoundingClientRect();
        let dx = 0;
        if (r.right > window.innerWidth - 8) dx = window.innerWidth - 8 - r.right;
        if (r.left + dx < 8) dx = 8 - r.left;
        if (dx) pop.style.setProperty("translate", Math.round(dx) + "px 0", "important");
      }
      placeHistHandle(pop);
    }
    function placeHistHandle(pop) {
      let h = pop.querySelector(":scope > .cpw-sphandle");
      if (!h) {
        h = document.createElement("div"); h.className = "cpw-sphandle"; stop(h);
        h.title = "ドラッグでチャット履歴の幅を変えます（ダブルクリックで元の幅に戻ります）";
        h.addEventListener("pointerdown", (e) => {
          e.preventDefault(); e.stopPropagation();
          const r = pop.getBoundingClientRect();
          histDrag = { x: e.clientX, w0: r.width, w: r.width, left: h.dataset.side === "left", moved: false };
          h.classList.add("on");
          try { h.setPointerCapture(e.pointerId); } catch (_) {}
        });
        h.addEventListener("pointermove", (e) => {
          if (!histDrag) return;
          const d = e.clientX - histDrag.x;
          if (!histDrag.moved && Math.abs(d) < 1) return;
          histDrag.moved = true;
          histDrag.w = Math.max(240, Math.min(window.innerWidth - 16, histDrag.w0 + (histDrag.left ? -d : d)));
          applyHistWidth();
        });
        const end = (e, commit) => {
          if (!histDrag) return;
          const drag = histDrag, w = Math.round(histDrag.w); histDrag = null; h.classList.remove("on");
          try { h.releasePointerCapture(e.pointerId); } catch (_) {}
          if (commit && drag.moved) {
            histW = w; applyHistWidth();
            try { cpwPatch("sharepoint", { drawerW: w }).catch(() => {}); } catch (_) {}
          } else applyHistWidth();
        };
        h.addEventListener("pointerup", (e) => end(e, true));
        h.addEventListener("pointercancel", (e) => end(e, false));
        h.addEventListener("dblclick", (e) => {
          e.preventDefault(); e.stopPropagation();
          histW = null; applyHistWidth();
          try { cpwPatch("sharepoint", { drawerW: null }).catch(() => {}); } catch (_) {}
        });
        if (getComputedStyle(pop).position === "static") pop.style.setProperty("position", "relative");
        pop.appendChild(h);
      }
      // 画面の右寄りに出ているメニューは左端を、左寄りなら右端をつまみにする
      const r = pop.getBoundingClientRect();
      const side = (r.left + r.width / 2) > window.innerWidth / 2 ? "left" : "right";
      if (h.dataset.side !== side) {
        h.dataset.side = side;
        h.style.left = side === "left" ? "-4px" : "auto";
        h.style.right = side === "right" ? "-4px" : "auto";
      }
    }
    // ピン留めの欄が上に残るように、途中で内容を切っている箱の切り取りを外し、背景の色を合わせる
    function stickyFix(box) {
      let bg = "";
      for (let n = box.parentElement; n && n.nodeType === 1; n = n.parentElement) {
        const c = getComputedStyle(n).backgroundColor;
        if (c && c !== "transparent" && !/rgba\(.*,\s*0\)$/.test(c)) { bg = c; break; }
      }
      if (bg && box.style.getPropertyValue("--cpw-spbg") !== bg) box.style.setProperty("--cpw-spbg", bg);
      for (let n = box.parentElement; n && n !== document.body; n = n.parentElement) {
        const cs = getComputedStyle(n);
        if (/(auto|scroll)/.test(cs.overflowY)) break;
        if (/(hidden|clip)/.test(cs.overflowY) && !n.hasAttribute("data-cpw-spov")) n.setAttribute("data-cpw-spov", "");
        if (n.matches(".fui-MenuPopover")) break;
      }
    }
    function decorate() {
      const tbl = findTable();
      if (!tbl) { lastRows = 0; return; }
      spoCss();
      if (!histDrag) applyHistWidth(tbl);
      const rows = rowsOf(tbl);
      lastRows = rows.length;
      const seen = {};
      const items = rows.map((tr) => { const title = rowTitle(tr); seen[title] = (seen[title] || 0) + 1; return { tr, title, nth: seen[title] }; });
      for (const it of items) {
        if (!it.tr.hasAttribute("data-cpw-spo")) it.tr.setAttribute("data-cpw-spo", "");
        let b = it.tr.querySelector(".cpw-spopin");
        if (!b) {
          if (it.tr.dataset.cpwSpoDone) reattached++;
          it.tr.dataset.cpwSpoDone = "1";
           b = document.createElement("button"); b.type = "button"; b.className = "cpw-spopin"; b.tabIndex = -1;
          stop(b);
          b.addEventListener("click", (e) => {
            e.preventDefault(); e.stopPropagation();
            const p = { title: b.dataset.title, nth: Number(b.dataset.nth) };
            if (isPinned(p)) pins = pins.filter((x) => pkey(x) !== pkey(p)); else pins = [p, ...pins];
            save(); decorate();
          });
           const cells = it.tr.querySelectorAll("td,[role='cell'],[role='gridcell']");
           const menuContent = it.tr.matches("[role='radio']") && (it.tr.querySelector(":scope > .fui-MenuItem__content")
             || it.tr.querySelector(":scope > span[class*='MenuItem__content'],:scope > span[class*='rowContent_']"));
           (menuContent || (it.tr.matches("[role='radio']") ? it.tr : (cells.length ? cells[cells.length - 1] : it.tr))).appendChild(b);
          decorated++;
        }
        layoutRow(it.tr, b);
        if (b.dataset.title !== it.title) b.dataset.title = it.title;
        if (b.dataset.nth !== String(it.nth)) b.dataset.nth = it.nth;
        const on = isPinned(it);
        if (b.classList.contains("on") !== on || !b.firstChild) {
          b.classList.toggle("on", on); b.innerHTML = icon(on);
          b.title = on ? "ピン留めを外す" : "ピン留めする"; b.setAttribute("aria-label", b.title);
        }
      }
      let box = document.getElementById("cpw-spopins");
      if (!pins.length) { if (box) box.remove(); return; }
      const menuList = tbl.matches("[data-automation-id='copilot-hvc-v2-header-chat-history-list']");
      const placed = box && box.isConnected && (menuList ? box.parentElement === tbl && box === tbl.firstElementChild : box.nextElementSibling === tbl);
      if (!placed) {
        if (box) box.remove();
        box = document.createElement("div"); box.id = "cpw-spopins"; stop(box);
        if (menuList) tbl.insertBefore(box, tbl.firstElementChild);
        else tbl.parentElement.insertBefore(box, tbl);
      }
      stickyFix(box);
      // ピン留めの欄の高さは、履歴の一覧が見える高さの 3 分の 1 まで（最低 3 行ぶん）。それ以上はこの欄の中だけでスクロールする
      let scroller = null;
      for (let n = box.parentElement; n && n !== document.body; n = n.parentElement) if (/(auto|scroll)/.test(getComputedStyle(n).overflowY) && n.clientHeight > 80) { scroller = n; break; }
      const viewH = scroller ? scroller.clientHeight : (box.closest(".fui-MenuPopover") || document.documentElement).clientHeight;
      const maxH = Math.max(30 + 32 * 3, Math.floor(viewH / 3));
      if (box.style.getPropertyValue("--cpw-spmaxh") !== maxH + "px") box.style.setProperty("--cpw-spmaxh", maxH + "px");
      const sig = JSON.stringify([pins, items.map((i) => pkey(i)), pinsOpen]);
      if (box.dataset.sig === sig) return;
      box.dataset.sig = sig; box.textContent = "";
      // 見出しを押すと、ピン留めの欄を閉じる・開く（閉じても見出しだけは残る）
      const h = document.createElement("div"); h.className = "h";
      h.innerHTML = icon(true) + "<span>ピン留め</span><span class='cnt'>（" + pins.length + "）</span><span class='chev'>" + (pinsOpen ? "▲ 閉じる" : "▼ 開く") + "</span>";
      h.title = pinsOpen ? "ピン留めの一覧を閉じる" : "ピン留めの一覧を開く";
      h.addEventListener("click", (e) => { e.stopPropagation(); pinsOpen = !pinsOpen; try { chrome.storage.local.set({ [OPEN_KEY]: pinsOpen }); } catch (_) {} box.dataset.sig = ""; decorate(); });
      box.appendChild(h);
      box.classList.toggle("closed", !pinsOpen);
      if (!pinsOpen) return;
      for (const p of pins) {
        const it = items.find((i) => pkey(i) === pkey(p));
        const r = document.createElement("div"); r.className = "r" + (it ? "" : " gone");
        r.title = it ? p.title : p.title + "（一覧に見つかりません）";
        const s = document.createElement("span"); s.textContent = p.title; r.appendChild(s);
        const x = document.createElement("button"); x.type = "button"; x.innerHTML = icon(true); x.title = "ピン留めを外す";
        x.addEventListener("click", (e) => { e.stopPropagation(); pins = pins.filter((q) => pkey(q) !== pkey(p)); save(); decorate(); });
        r.appendChild(x);
        r.addEventListener("click", (e) => { e.stopPropagation(); const cur = items.find((i) => pkey(i) === pkey(p)); if (cur && cur.tr.isConnected) openRow(cur.tr); });
        box.appendChild(r);
      }
    }
    // 変化が続いても 0.15 秒以内には必ず付ける（止まるのを待たない）
    let queued = false;
    new MutationObserver((recs) => {
      if (recs.every((r) => r.target.nodeType === 1 && r.target.closest && r.target.closest("#cpw-spopins,.cpw-spopin,.cpw-sphandle"))) return;
      if (queued) return;
      queued = true;
      setTimeout(() => { queued = false; try { decorate(); } catch (_) {} }, 150);
    }).observe(document.documentElement, { childList: true, subtree: true });
    setInterval(() => { try { decorate(); } catch (_) {} }, 400);
    window.__cpwSpoPinsDiag = () => ({ key: KEY, pins: pins.length, tableFound: !!findTable(), rows: lastRows,
      buttons: document.querySelectorAll(".cpw-spopin").length, decorated, reattached,
      histWidth: histW, customWidth: !!(curPop && curPop.hasAttribute("data-cpw-spwidth")), popover: curPop ? Math.round(curPop.getBoundingClientRect().width) : null,
      ellipsis: document.querySelectorAll("[data-cpw-spt]").length,
      table: (() => { const tb = findTable(); if (!tb) return null; const r = tb.getBoundingClientRect(); return Math.round(r.width); })(),
      kind: (() => { const tb = findTable(); return tb ? (tb.matches("[data-automation-id='copilot-hvc-v2-header-chat-history-list']") ? "menu-list" : "table") : null; })(),
      row: (() => { const tr = document.querySelector("tr[data-cpw-spo],[role='radio'][data-cpw-spo]"); if (!tr) return null; const c = tr.querySelector("[data-cpw-sptc]"), x = tr.querySelector("[data-cpw-spt]");
        const rr = (el) => el ? Math.round(el.getBoundingClientRect().width) + "x" + Math.round(el.getBoundingClientRect().height) : null;
        const widest = Math.max(0, ...[...document.querySelectorAll("tr[data-cpw-spo] [data-cpw-sptc]")].map((n) => Math.round(n.getBoundingClientRect().width)));
        const sc = [...document.querySelectorAll("[data-cpw-sphist],[data-cpw-spchain]")].filter((n) => n.scrollWidth > n.clientWidth + 1).length;
        return { tr: rr(tr), cell: rr(c), text: rr(x), widestCell: widest, hScroll: sc, textScroll: x ? x.scrollWidth : null, cellStyle: c ? (c.getAttribute("style") || "").slice(0, 120) : null, display: tr ? getComputedStyle(tr).display + "/" + getComputedStyle(tr.parentElement).display : null }; })(),
      sticky: (() => { const b = document.getElementById("cpw-spopins"); return b ? getComputedStyle(b).position : null; })(),
      pinsBox: (() => { const b = document.getElementById("cpw-spopins"); return b ? { open: pinsOpen, h: Math.round(b.getBoundingClientRect().height), max: b.style.getPropertyValue("--cpw-spmaxh") } : null; })() });
  })();
})();
