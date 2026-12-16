// 実行記録・再現パック、2モデル比較、会話からのチェーン候補、確認カード自動承認
(() => {
  if (globalThis.__cpwWorkflowTools) return;
  globalThis.__cpwWorkflowTools = true;
  const VERSION = "1.9.0", RUN_EVENT = "cpw-workflow-run";
  // 機能のオン・オフ（feature-flags.js）。読み込めないときは、すべてオンとして動く
  const feat = (id) => { try { return !globalThis.cpwFeatures || globalThis.cpwFeatures.on(id); } catch (_) { return true; } };
  const viewOn = (view) => view === "compare" ? feat("compare") : view === "chain" ? (feat("chain") && feat("queue")) : feat("runlog");
  const ACTION_BAND = "linear-gradient(90deg,#171b4d 0%,#3d1e45 45%,#68213d 75%,#a72631 100%)";
  const $ = (s, r = document) => r.querySelector(s);
  const $$ = (s, r = document) => [...r.querySelectorAll(s)];
  const h = (tag, attrs, ...kids) => {
    const el = document.createElement(tag);
    for (const [k, v] of Object.entries(attrs || {})) {
      if (k.startsWith("on")) el.addEventListener(k.slice(2), v);
      else if (k === "text") el.textContent = v;
      else if (k === "html") el.innerHTML = v;
      else if (v != null) el.setAttribute(k, v);
    }
    kids.flat().forEach((x) => x != null && el.append(x)); return el;
  };
  const esc = (s) => String(s || "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const stamp = () => new Date().toISOString().replace(/[-:]/g, "").slice(0, 13);
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const download = (name, blob) => { const a = h("a", { href: URL.createObjectURL(blob), download: name, style: "display:none" }); document.body.append(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 3000); };

  // ---- 実行中だけメモリに保持する実行記録 ----
  let currentRun = null, completedRun = null;
  function runMarkdown(r) {
    if (!r) return "";
    const q = (v) => String(v == null ? "" : v).replace(/\r/g, "");
    let out = `# Copilot Chat Toolkit 実行記録\n\n- 実行ID: ${q(r.id)}\n- 種別: ${q(r.kind)}\n- 名前: ${q(r.name)}\n- 開始: ${q(r.startedAt)}\n- 終了: ${q(r.finishedAt)}\n- 結果: ${q(r.result)}\n- URL: ${q(r.conditions && r.conditions.url)}\n- 製品: ${q(r.conditions && r.conditions.product)}\n- 確認カード自動承認: ${q(r.autoApprovalMode || r.policy)}\n- キャンセル後も継続: ${r.continueOnCancel ? "はい" : "いいえ"}\n\n`;
    out += "## 入力した変数\n\n" + (Object.keys(r.variables || {}).length ? Object.entries(r.variables).map(([k, v]) => `- {{${k}}}: ${q(v)}`).join("\n") : "なし") + "\n\n";
    out += "## 手順\n\n";
    (r.steps || []).forEach((s, i) => {
      out += `### ${i + 1}. ${s.result || "未完了"}\n\n**送信したプロンプト**\n\n${q(s.prompt)}\n\n`;
      if (s.attachments && s.attachments.length) out += "**添付メタデータ（本体は含みません）**\n\n" + s.attachments.map((a) => `- ${q(a.name)} / ${a.size == null ? "サイズ不明" : a.size + " bytes"} / ${q(a.fingerprint || "照合値なし")}`).join("\n") + "\n\n";
      out += `**回答・結果**\n\n${q(s.answer || s.reason || "記録なし")}\n\n`;
    });
    out += "## 停止・再試行\n\n" + ((r.events || []).filter((e) => ["stop", "retry"].includes(e.type)).map((e) => `- ${q(e.at)} / ${e.type}: ${q(e.reason || e.detail)}`).join("\n") || "なし") + "\n\n";
    out += "## 確認カード\n\n" + ((r.confirmations || []).map((e) => `- ${q(e.at)} / 選択: ${q(e.decision)} / 理由: ${q(e.reason)} / モード: ${q(e.mode)} / 宛先: ${q(e.card && e.card.recipient)} / 見出し: ${q(e.card && e.card.header)} / 本文: ${q(e.card && e.card.body)} / 直前の送信文: ${q(e.prompt)}`).join("\n") || "なし") + "\n";
    return out;
  }
  function replayData(r) {
    return { app: "copilot-chat-toolkit", kind: "reproduction-pack", schemaVersion: 1, createdAt: new Date().toISOString(),
      notice: "復元するのは実行条件です。モデルやサービスの状態により同じ回答になるとは限りません。読み込み・復元だけでは送信・承認しません。",
      run: { kind: r.kind, name: r.name, variables: r.variables || {}, confirmationPolicy: "global", continueOnCancel: r.continueOnCancel === true,
        models: r.models || [], items: (r.steps || []).map((s) => ({ prompt: s.prompt, attachments: s.attachments || [] })) } };
  }
  window.addEventListener(RUN_EVENT, (ev) => {
    // 実行記録をオフにしている間は、記録しない（途中で切り替えたときは、その実行の記録を捨てる）
    if (!feat("runlog")) { currentRun = null; return; }
    const d = ev.detail || {};
    if (d.type === "start") {
      completedRun = null; // 保存しなかった前回分は蓄積しない
      const r = d.run || {};
      currentRun = { id: r.id, kind: r.kind, name: r.name, variables: r.variables || {}, policy: r.policy || "global", autoApprovalMode: r.autoApprovalMode || "", continueOnCancel: r.continueOnCancel === true,
        startedAt: r.startedAt || d.at, conditions: d.conditions || {}, steps: [], events: [], confirmations: [] };
    } else if (!currentRun || (d.runId && d.runId !== currentRun.id)) return;
    else if (d.type === "step-sent") currentRun.steps.push({ id: d.stepId, sentAt: d.at, prompt: d.prompt, attachments: d.attachments || [], result: "sent", answer: "" });
    else if (d.type === "step-complete") { const s = currentRun.steps.find((x) => x.id === d.stepId) || currentRun.steps.at(-1); if (s) Object.assign(s, { finishedAt: d.at, result: d.result, reason: d.reason, answer: d.answer || "" }); }
    else if (d.type === "config") { currentRun.policy = d.policy || currentRun.policy; currentRun.continueOnCancel = d.continueOnCancel === true; }
    else if (d.type === "confirmation") currentRun.confirmations.push(d);
    else if (["stop", "retry"].includes(d.type)) currentRun.events.push(d);
    else if (d.type === "finish") { currentRun.finishedAt = d.at; currentRun.result = d.result; currentRun.finishReason = d.reason; completedRun = currentRun; currentRun = null; }
    refreshOpenPanel();
  });

  // ---- ZIP（STORE方式）作成 ----
  const u16 = (n) => [n & 255, (n >>> 8) & 255], u32 = (n) => [n & 255, (n >>> 8) & 255, (n >>> 16) & 255, (n >>> 24) & 255];
  const crcTable = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  const crc32 = (b) => { let c = 0xffffffff; for (const x of b) c = crcTable[(c ^ x) & 255] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; };
  function zipStore(files) {
    const enc = new TextEncoder(), local = [], central = []; let off = 0;
    for (const f of files) {
      const n = enc.encode(f.name), b = typeof f.data === "string" ? enc.encode(f.data) : f.data, crc = crc32(b);
      const lh = new Uint8Array([...u32(0x04034b50), ...u16(20), ...u16(0x800), ...u16(0), ...u16(0), ...u16(0), ...u32(crc), ...u32(b.length), ...u32(b.length), ...u16(n.length), ...u16(0), ...n]);
      local.push(lh, b);
      central.push(new Uint8Array([...u32(0x02014b50), ...u16(20), ...u16(20), ...u16(0x800), ...u16(0), ...u16(0), ...u16(0), ...u32(crc), ...u32(b.length), ...u32(b.length), ...u16(n.length), ...u16(0), ...u16(0), ...u16(0), ...u16(0), ...u32(0), ...u32(off), ...n]));
      off += lh.length + b.length;
    }
    const csize = central.reduce((a, x) => a + x.length, 0), end = new Uint8Array([...u32(0x06054b50), ...u16(0), ...u16(0), ...u16(files.length), ...u16(files.length), ...u32(csize), ...u32(off), ...u16(0)]);
    return new Blob([...local, ...central, end], { type: "application/zip" });
  }
  function saveRunMd() { const r = completedRun || currentRun; if (r) download(`copilot-run-${stamp()}.md`, new Blob([runMarkdown(r)], { type: "text/markdown;charset=utf-8" })); }
  function saveRepro() { const r = completedRun || currentRun; if (!r) return; const md = runMarkdown(r), replay = JSON.stringify(replayData(r), null, 2); download(`copilot-repro-${stamp()}.zip`, zipStore([{ name: "execution.md", data: md }, { name: "replay.json", data: replay }])); }

  // ---- 会話の質問・回答 ----
  function dedupeConversationPairs(rows) {
    const out = [], index = new Map();
    const normPairText = (v) => String(v || "").replace(/\s+/g, " ").trim();
    const artifactKey = (a) => [a && a.kind, a && a.name, a && a.href, a && a.src, a && a.format].map(normPairText).join("|");
    for (const raw of Array.isArray(rows) ? rows : []) {
      if (!raw || !normPairText(raw.question) || (!normPairText(raw.answer) && !(Array.isArray(raw.artifacts) && raw.artifacts.length))) continue;
      const artifacts = Array.isArray(raw.artifacts) ? raw.artifacts.filter(Boolean) : [];
      // 同じ回答カードを複数の DOM ラッパーとして検出した場合だけ1候補へまとめる。
      // 本文が空の成果物回答は、別画像・別ファイルを誤って同一視しないよう成果物もキーに含める。
      const key = normPairText(raw.question) + "\u0000" + normPairText(raw.answer) + (normPairText(raw.answer) ? "" : "\u0000" + artifacts.map(artifactKey).sort().join("\u0001"));
      const at = index.get(key);
      if (at == null) { index.set(key, out.length); out.push({ ...raw, artifacts }); continue; }
      const keep = out[at], seen = new Set((keep.artifacts || []).map(artifactKey));
      for (const a of artifacts) { const k = artifactKey(a); if (!seen.has(k)) { seen.add(k); keep.artifacts.push(a); } }
      if (!keep.source && raw.source) keep.source = raw.source;
    }
    return out;
  }
  function conversationPairs() {
    try { if (typeof globalThis.__cpwConversationData === "function") return dedupeConversationPairs(globalThis.__cpwConversationData()); } catch (_) {}
    const as = $$(".fai-CopilotMessage,[class*='CopilotMessage__content'],.copilot-message,[data-copilot-response-body='true']").filter((x) => x.getClientRects().length);
    return dedupeConversationPairs(as.map((a, i) => ({ id: "visible-" + i, question: "表示中の会話", answer: (a.innerText || "").trim() })));
  }

  // ---- 文章・数値・日付・リンクの差分 ----
  // 独立した2回答なので「追加・削除」にはせず、共通行の間にある A/B 固有行を
  // 同じ行へ詰めて対等に並べる。表示の切り替えだけでは Copilot を呼ばない。
  function lineDiff(a, b) {
    const A = String(a || "").replace(/\r\n?/g, "\n").split("\n"), B = String(b || "").replace(/\r\n?/g, "\n").split("\n");
    if (A.length * B.length > 250000) return { rows: [], truncated: true };
    const dp = Array.from({ length: A.length + 1 }, () => new Uint16Array(B.length + 1));
    for (let i = A.length - 1; i >= 0; i--) for (let j = B.length - 1; j >= 0; j--)
      dp[i][j] = A[i] === B[j] ? dp[i + 1][j + 1] + 1 : Math.max(dp[i + 1][j], dp[i][j + 1]);
    const ops = []; let i = 0, j = 0;
    while (i < A.length || j < B.length) {
      if (i < A.length && j < B.length && A[i] === B[j]) { ops.push({ same: A[i] }); i++; j++; }
      else {
        const aa = [], bb = [];
        while (i < A.length || j < B.length) {
          if (i < A.length && j < B.length && A[i] === B[j]) break;
          if (j < B.length && (i === A.length || dp[i][j + 1] >= dp[i + 1][j])) bb.push(B[j++]);
          else if (i < A.length) aa.push(A[i++]);
        }
        for (let k = 0; k < Math.max(aa.length, bb.length); k++) ops.push({ a: aa[k], b: bb[k] });
      }
    }
    return { rows: ops, truncated: false };
  }
  const facts = (s, re) => [...new Set((String(s || "").match(re) || []).map((x) => x.trim()))];
  function factDiff(a, b) {
    const rows = [["数値", /\b\d+(?:[.,]\d+)*(?:%|円|ドル|件|人|日|時間)?\b/g], ["日付", /\b\d{4}[/-]\d{1,2}[/-]\d{1,2}\b|\b\d{1,2}月\d{1,2}日\b/g], ["引用・リンク", /https?:\/\/[^\s)\]}>]+|[「『“"][^」』”"]{2,120}[」』”"]/g]];
    return rows.map(([k, re]) => ({ kind: k, left: facts(a, re), right: facts(b, re) }));
  }

  // ---- チェーン候補JSON ----
  const jsonBody = (s) => { const m = String(s || "").match(/```(?:json)?\s*([\s\S]*?)```/i); return (m ? m[1] : s).trim(); };
  function validateChain(raw) {
    let x; try { x = JSON.parse(jsonBody(raw)); } catch (e) { return { ok: false, errors: ["JSONとして解析できません: " + e.message] }; }
    const errors = [];
    if (!x || typeof x !== "object" || Array.isArray(x)) errors.push("最上位はオブジェクトが必要です");
    if (typeof x?.name !== "string" || !x.name.trim()) errors.push("name が必要です");
    if (!Array.isArray(x?.steps) || !x.steps.length || x.steps.some((s) => typeof s !== "string" || !s.trim())) errors.push("steps は空でない文字列配列が必要です");
    if (!Array.isArray(x?.variables)) errors.push("variables は配列が必要です");
    const defs = new Set((x?.variables || []).map((v) => typeof v === "string" ? v : v && v.name).filter(Boolean));
    const used = new Set(((x?.steps || []).join("\n").match(/\{\{\s*([^{}]+?)\s*\}\}/g) || []).map((m) => m.replace(/^\{\{\s*|\s*\}\}$/g, "")));
    const undef = [...used].filter((v) => !defs.has(v)), unused = [...defs].filter((v) => !used.has(v));
    if (undef.length) errors.push("未定義の変数: " + undef.join("、")); if (unused.length) errors.push("使われていない変数: " + unused.join("、"));
    return errors.length ? { ok: false, errors, value: x } : { ok: true, value: { name: x.name.trim(), steps: x.steps.map((s) => s.trim()), tags: Array.isArray(x.tags) ? x.tags : [], confirmationPolicy: "manual" } };
  }
  async function batchAsk(prompt) {
    const b = globalThis.__cpwBatch; if (!b) throw new Error("Copilotの実行機能を利用できません");
    await b.start({ text: prompt, images: [] });
    for (let i = 0; i < 1000; i++) { const s = b.state(); if (s.phase === "done") return s.answer || ""; if (s.phase === "error") throw new Error(s.error || "失敗"); await sleep(1000); }
    throw new Error("15分以内に完了しませんでした");
  }

  // ---- 確認カード：共通の3段階設定と、直前の送信への応答関係だけで［確認］を押す ----
  const seenCards = new WeakSet(), scheduledCards = new WeakSet(), cardWaits = new WeakMap(), cardIdentities = new WeakMap();
  const cardFirstSeen = new WeakMap();
  const approvalLedger = new Map(), approvalActions = new Set();
  const APPROVAL_LEDGER_KEY = "cpw-approval-decisions-v2", APPROVAL_LEDGER_LIMIT = 240, APPROVAL_LEDGER_TTL = 36 * 60 * 60 * 1000;
  let approvalSequence = 0;
  try {
    const now = Date.now(), saved = JSON.parse(sessionStorage.getItem(APPROVAL_LEDGER_KEY) || "[]");
    for (const row of Array.isArray(saved) ? saved : []) if (row && typeof row.key === "string" && now - Number(row.at || 0) < APPROVAL_LEDGER_TTL) approvalLedger.set(row.key, Number(row.at || now));
  } catch (_) {}
  function approvalHash(value) {
    let h1 = 0x811c9dc5, h2 = 0x9e3779b9;
    for (const c of String(value || "")) { const n = c.codePointAt(0); h1 = Math.imul(h1 ^ n, 0x01000193); h2 = Math.imul(h2 ^ n, 0x85ebca6b); }
    return (h1 >>> 0).toString(36) + (h2 >>> 0).toString(36);
  }
  function approvalAnchor(root) {
    const attrs = ["data-message-id", "data-turn-id", "data-item-id", "data-response-id", "data-request-id", "data-content-index", "data-message-index", "data-turn-index", "aria-posinset"];
    for (let el = root, depth = 0; el && depth < 16; el = el.parentElement, depth++) {
      for (const name of attrs) { const value = exactText(el.getAttribute?.(name)); if (value) return { el, value: name + "=" + value, stable: true }; }
      const testid = exactText(el.getAttribute?.("data-testid"));
      if (testid && testid !== "ConfirmationCard" && /(message|turn|response|answer|conversation)/i.test(testid)) {
        const peers = $$(`[data-testid="${CSS.escape(testid)}"]`), index = peers.indexOf(el);
        return { el, value: "data-testid=" + testid + "#" + index, stable: false };
      }
      const id = exactText(el.id);
      if (id && depth <= 8 && id.length >= 6 && !/^(renderedAC|card|root|main|app|chat|container)$/i.test(id) && /(message|turn|response|request|item|[0-9a-f]{8}-|\d{4,})/i.test(id)) return { el, value: "id=" + id, stable: true };
    }
    return null;
  }
  function approvalIdentity(root) {
    if (cardIdentities.has(root)) return cardIdentities.get(root);
    const anchor = approvalAnchor(root);
    let identity;
    if (anchor) {
      const cards = $$('div[data-testid="ConfirmationCard"]', anchor.el), ordinal = Math.max(0, cards.indexOf(root));
      identity = { key: "native-" + approvalHash(location.origin + location.pathname + "|" + anchor.value + "|card=" + ordinal), stable: anchor.stable };
    } else identity = { key: "node-" + Date.now().toString(36) + "-" + (++approvalSequence).toString(36), stable: false };
    cardIdentities.set(root, identity); return identity;
  }
  function saveApprovalLedger() {
    try {
      const rows = [...approvalLedger].sort((a, b) => b[1] - a[1]).slice(0, APPROVAL_LEDGER_LIMIT).map(([key, at]) => ({ key, at }));
      sessionStorage.setItem(APPROVAL_LEDGER_KEY, JSON.stringify(rows));
    } catch (_) {}
  }
  function rememberApproval(root, decision) {
    if (!root) return;
    const identity = approvalIdentity(root); root.setAttribute("data-cpw-confirmation-processed", decision || "handled"); seenCards.add(root);
    approvalActions.delete(identity.key);
    if (identity.stable) { approvalLedger.set(identity.key, Date.now()); saveApprovalLedger(); }
    if (approvalWait?.key === identity.key) clearApprovalWait("decision-" + (decision || "handled"));
  }
  function rememberedApproval(root) { const identity = approvalIdentity(root); return identity.stable && approvalLedger.has(identity.key); }
  const APPROVAL_ACTION_TEXT = /^(?:確認|承認|許可|許可する|このチャットでは許可|今回のみ許可|常に許可|続行|キャンセル|拒否|許可しない|Confirm|Approve|Allow|Allow once|Allow in this chat|Always allow|Continue|Cancel|Deny)$/i;
  const APPROVAL_NEGATIVE_TEXT = /^(?:キャンセル|拒否|許可しない|Cancel|Deny)$/i;
  const APPROVAL_RESOLVED_TEXT = /(?:承認済み|確認済み|許可済み|キャンセル済み|拒否済み|取り消し済み|処理済み|操作は完了|Approved|Confirmed|Allowed|Cancelled|Canceled|Denied|Completed)/i;
  function approvalControlLabel(control) { return exactText(control?.getAttribute?.("aria-label") || control?.getAttribute?.("title") || control?.value || control?.textContent); }
  function approvalControlState(root) {
    const controls = $$('button,[role="button"],input[type="button"],input[type="submit"]', root);
    const actions = controls.filter((control) => visibleButton(control) && enabledButton(control) && APPROVAL_ACTION_TEXT.test(approvalControlLabel(control)));
    const text = exactText(root?.innerText || root?.textContent || "");
    const selected = controls.some((control) => /^(?:true|checked|selected|complete|completed|success)$/i.test(exactText(control.getAttribute?.("aria-pressed") || control.getAttribute?.("aria-checked") || control.getAttribute?.("data-state"))));
    return { actions, resolved: selected || APPROVAL_RESOLVED_TEXT.test(text), hasNegative: actions.some((control) => APPROVAL_NEGATIVE_TEXT.test(approvalControlLabel(control))) };
  }
  function hasRecentApprovalContext() {
    try { if (globalThis.__cpwQueueApi?.context?.()?.running) return true; } catch (_) {}
    try { const recent = globalThis.__cpwPromptSubmission?.recent?.(); return !!(recent && Number.isFinite(Number(recent.at)) && Date.now() - Number(recent.at) <= 30 * 60 * 1000); } catch (_) { return false; }
  }
  function unknownApprovalState(root) {
    const state = approvalControlState(root);
    // A virtualized historical card can retain confirmation wording while its real
    // action area is absent.  Do not turn wording alone into an approval alert.
    // A card outside the known Adaptive Card structure is pending only when it has
    // live approval controls plus current-run/recent-prompt evidence, or a complete
    // positive/negative choice pair.
    state.pending = !state.resolved && state.actions.length > 0 && (hasRecentApprovalContext() || (state.actions.length > 1 && state.hasNegative));
    return state;
  }
  function hasSubsequentAssistantResponse(root) {
    // SharePoint MCP の確認カードは、確認・キャンセル後も actionSet と有効な
    // ボタンを履歴表示に残すことがある。カードを含む回答より後ろに別の最終回答が
    // 描画済みなら、そのカードは Copilot 側で既に処理されたものとして扱う。
    // 本文やボタン文字は同じカード間で重複し得るため、内容ではなく会話内の順序を使う。
    const turn = root?.closest?.("[data-cpw-turn='assistant']");
    if (!turn) return false;
    return $$('[data-cpw-turn="assistant"]').some((candidate) => candidate !== turn
      && !candidate.contains(turn) && !turn.contains(candidate)
      && !!(turn.compareDocumentPosition(candidate) & Node.DOCUMENT_POSITION_FOLLOWING)
      && exactText(candidate.innerText || candidate.textContent || "").length > 0);
  }
  let approvalWait = null, approvalAudio = null, approvalAlerts = true;
  try { chrome.storage.local.get({ cpwApprovalAlerts: true }, (v) => { approvalAlerts = v.cpwApprovalAlerts !== false; }); } catch (_) {}
  try { chrome.storage.onChanged.addListener((ch, area) => { if (area === "local" && ch.cpwApprovalAlerts) { approvalAlerts = ch.cpwApprovalAlerts.newValue !== false; syncApprovalSurface(); } }); } catch (_) {}
  function approvalBeep() {
    if (!approvalAlerts) return;
    try {
      approvalAudio = approvalAudio || new (window.AudioContext || window.webkitAudioContext)();
      if (approvalAudio.state === "suspended") void approvalAudio.resume();
      const t = approvalAudio.currentTime, g = approvalAudio.createGain();
      g.gain.setValueAtTime(.0001, t); g.gain.exponentialRampToValueAtTime(.16, t + .025); g.gain.exponentialRampToValueAtTime(.0001, t + .72); g.connect(approvalAudio.destination);
      [[784, 0, .18], [988, .2, .18], [784, .42, .24]].forEach(([f, d, len]) => { const o = approvalAudio.createOscillator(); o.type = "sine"; o.frequency.value = f; o.connect(g); o.start(t + d); o.stop(t + d + len); });
    } catch (_) {}
  }
  function approvalNotify(state, detail) {
    if (!approvalAlerts && state === "start") return;
    try { void chrome.runtime.sendMessage({ type: "cpw-approval-waiting", state, detail: detail || {} }).catch(() => {}); } catch (_) {}
  }
  function approvalStyle() {
    if ($("#cpw-approval-style")) return;
    const style = h("style", { id: "cpw-approval-style", text: `
      #cpw-approval-wait{position:fixed;right:18px;bottom:18px;z-index:2147483646;width:min(390px,calc(100vw - 36px));box-sizing:border-box;padding:12px 14px;border:1px solid #f2b400;border-left:5px solid #f2b400;border-radius:10px;background:#201b05;color:#fff;box-shadow:0 12px 36px rgba(0,0,0,.45);font:13px/1.45 "Segoe UI","Yu Gothic UI",sans-serif}
      #cpw-approval-wait .cpw-aw-head{display:flex;gap:8px;align-items:center;font-weight:700;font-size:14px;margin-bottom:4px}
      #cpw-approval-wait .cpw-aw-pulse{width:10px;height:10px;border-radius:50%;background:#ffd335;box-shadow:0 0 0 0 rgba(255,211,53,.65);animation:cpw-aw-pulse 1.4s infinite}
      #cpw-approval-wait .cpw-aw-meta{opacity:.82;white-space:pre-wrap;overflow-wrap:anywhere;margin-top:3px}
      #cpw-approval-wait button{margin-top:9px;border:1px solid rgba(255,255,255,.45);border-radius:6px;padding:4px 9px;background:transparent;color:inherit;cursor:pointer;font:inherit}
      #cpw-approval-wait button:hover{background:rgba(255,255,255,.12)}
      @keyframes cpw-aw-pulse{70%{box-shadow:0 0 0 9px rgba(255,211,53,0)}100%{box-shadow:0 0 0 0 rgba(255,211,53,0)}}` });
    (document.head || document.documentElement).append(style);
  }
  function clearApprovalWait(reason) {
    if (!approvalWait) return;
    const key = approvalWait.key;
    approvalWait.el?.remove(); approvalWait = null;
    approvalNotify("end", { key, reason: reason || "resolved" });
  }
  function approvalInline(wait) {
    if (wait.el?.isConnected) return;
    approvalStyle();
    const root = wait.root, focus = h("button", { type: "button", text: "確認カードを表示", onclick: () => { try { root.scrollIntoView({ block: "center", behavior: "smooth" }); const b = root.querySelector('button:not([disabled])'); (b || root).focus({ preventScroll: true }); } catch (_) {} } });
    wait.el = h("section", { id: "cpw-approval-wait", role: "alert", "aria-live": "assertive", "aria-label": "承認待ち" },
      h("div", { class: "cpw-aw-head" }, h("span", { class: "cpw-aw-pulse" }), h("span", { text: "承認待ちです" })),
      h("div", { text: "Copilot の確認カードで操作を選んでください。" }),
      wait.meta ? h("div", { class: "cpw-aw-meta", text: wait.meta }) : null,
      wait.reason ? h("div", { class: "cpw-aw-meta", text: wait.reason }) : null, focus);
    document.body.append(wait.el);
  }
  function syncApprovalSurface() {
    const wait = approvalWait; if (!wait) return;
    if (document.visibilityState === "hidden") {
      wait.el?.remove(); wait.el = null;
      if (approvalAlerts) {
        if (wait.surface !== "browser") approvalNotify("start", { key: wait.key, title: "Copilot が承認を待っています", message: [wait.meta, wait.reason].filter(Boolean).join("\n") || "このタブの確認カードで操作を選んでください。" });
        wait.surface = "browser";
      } else {
        if (wait.surface === "browser") approvalNotify("end", { key: wait.key, reason: "alerts-disabled" });
        wait.surface = "";
      }
    } else {
      if (wait.surface === "browser") approvalNotify("end", { key: wait.key, reason: "inline-visible" });
      approvalInline(wait); wait.surface = "inline";
    }
  }
  function showApprovalWait(root, detail, reason) {
    if (!root) return;
    const identity = approvalIdentity(root); if (rememberedApproval(root) || approvalActions.has(identity.key)) return;
    if (approvalWait?.key === identity.key) { approvalWait.root = root; return syncApprovalSurface(); }
    clearApprovalWait("replaced");
    const meta = [detail?.operation && detail.operation !== "識別不能" ? "操作: " + detail.operation : "", detail?.target && detail.target !== "識別不能" ? "対象: " + detail.target : ""].filter(Boolean).join("\n");
    approvalWait = { root, el: null, key: identity.key, detail, meta, reason, surface: "" };
    approvalBeep(); syncApprovalSurface();
  }
  setInterval(() => {
    if (!approvalWait) return;
    const root = approvalWait.root, parts = root?.isConnected ? confirmationStructure(root) : null;
    if (root?.isConnected && hasSubsequentAssistantResponse(root)) { rememberApproval(root, "follow-up-response"); return; }
    const live = !!(root?.isConnected && !root.hasAttribute("data-cpw-confirmation-processed") && (parts ? parts.buttons.some((b) => visibleButton(b) && enabledButton(b)) : unknownApprovalState(root).pending));
    if (!live) clearApprovalWait("card-closed");
  }, 700);
  document.addEventListener("visibilitychange", syncApprovalSurface);
  document.addEventListener("click", (event) => {
    const button = event.target?.closest?.('button,[role="button"],input[type="button"],input[type="submit"]');
    const root = button?.closest?.('div[data-testid="ConfirmationCard"]'); if (!root || !APPROVAL_ACTION_TEXT.test(approvalControlLabel(button))) return;
    // 拡張機能自身の element.click() は confirmationCard() が直前に記録済み。
    // ここでは利用者が標準カードで行った信頼済み操作だけを手動決定として扱う。
    if (!event.isTrusted) return;
    const identity = approvalIdentity(root); approvalActions.add(identity.key);
    // 利用者が標準カードの承認操作を選んだ事実を、ボタンが消えるかどうかとは
    // 独立して記録する。SharePoint MCP は処理後もボタンを履歴に残すため、
    // DOM の無効化待ちにするとスクロール再描画時に誤通知してしまう。
    // 安定したメッセージ ID + カード順序だけを台帳へ保存するので、同じ内容でも
    // 別メッセージの新規カードは別 ID となり、通知対象のままになる。
    rememberApproval(root, exactText(button.getAttribute("aria-label") || button.textContent) || "handled");
  }, true);
  try { chrome.runtime.onMessage.addListener((msg) => {
    if (!msg || msg.type !== "cpw-focus-approval" || !approvalWait) return;
    try { approvalWait.root.scrollIntoView({ block: "center", behavior: "smooth" }); const b = approvalWait.root.querySelector('button:not([disabled])'); (b || approvalWait.root).focus({ preventScroll: true }); } catch (_) {}
  }); } catch (_) {}
  const LOGIC = globalThis.CPW_CONFIRMATION_LOGIC;
  const AUTO_MODES = new Set(["off", "body-match", "own-request"]);
  const normalizeAutoMode = (value) => AUTO_MODES.has(String(value || "")) ? String(value) : "off";
  const autoModeLabel = (value) => ({ off: "オフ", "body-match": "本文一致のときだけ", "own-request": "自分の依頼で出たカードはすべて" }[normalizeAutoMode(value)]);
  let autoApprovalMode = "off";
  try { chrome.storage.local.get({ cpwConfirmationAutoApproveMode: "off" }, (v) => { autoApprovalMode = normalizeAutoMode(v.cpwConfirmationAutoApproveMode); }); } catch (_) {}
  try { chrome.storage.onChanged.addListener((ch, area) => { if (area === "local" && ch.cpwConfirmationAutoApproveMode) autoApprovalMode = normalizeAutoMode(ch.cpwConfirmationAutoApproveMode.newValue); }); } catch (_) {}
  const exactText = (value) => String(value || "").replace(/\s+/g, " ").trim();
  const visibleButton = (b) => { try { if (typeof b.checkVisibility === "function" && !b.checkVisibility({ checkOpacity: true, checkVisibilityCSS: true })) return false; const s = getComputedStyle(b), r = b.getBoundingClientRect(); return s.display !== "none" && s.visibility !== "hidden" && s.visibility !== "collapse" && Number(s.opacity || 1) > 0 && r.width > 0 && r.height > 0; } catch (_) { return false; } };
  const enabledButton = (b) => !!b && !b.disabled && String(b.getAttribute("aria-disabled") || "").toLowerCase() !== "true";
  const CONFIRM_LABEL = /^(?:確認|承認|許可|許可する|今回のみ許可|続行|Confirm|Approve|Allow|Allow once|Continue)$/i;
  const CANCEL_LABEL = /^(?:キャンセル|取消|取り消し|拒否|許可しない|Cancel|Deny)$/i;
  function actionButtonKind(button) {
    if (!button?.matches?.('button.fui-Button[type="button"][role="button"]')) return false;
    const aria = exactText(button.getAttribute("aria-label")), content = exactText(button.querySelector("div.ac-pushButton-content")?.textContent);
    if (!aria || !content || aria.toLocaleLowerCase() !== content.toLocaleLowerCase()) return "";
    if (CONFIRM_LABEL.test(aria)) return "confirm";
    if (CANCEL_LABEL.test(aria)) return "cancel";
    return "";
  }
  function confirmationStructure(root) {
    if (!root?.matches?.('div[data-testid="ConfirmationCard"]')) return null;
    if (!root.closest("div.fui-FluentProvider")) return null;
    const rendered = $("div#renderedAC", root), card = rendered && $("div.ac-container.ac-adaptiveCard", rendered);
    if (!rendered || !card) return null;
    const blocks = $$("div.ac-textBlock", card), separator = $("div.ac-horizontal-separator", card), actionSet = $("div.ac-actionSet", card);
    if (!blocks.length || !separator) return null;
    const headerBlock = blocks[0], bodyBlock = blocks.find((x) => !!(separator.compareDocumentPosition(x) & Node.DOCUMENT_POSITION_FOLLOWING));
    if (!bodyBlock || bodyBlock === headerBlock) return null;
    const buttons = actionSet ? $$('button.fui-Button[type="button"][role="button"]', actionSet) : [];
    const confirm = buttons.filter((b) => actionButtonKind(b) === "confirm"), cancel = buttons.filter((b) => actionButtonKind(b) === "cancel");
    const liveConfirm = confirm.filter((b) => visibleButton(b) && enabledButton(b)), liveCancel = cancel.filter((b) => visibleButton(b) && enabledButton(b));
    return { root, rendered, card, actionSet, buttons, confirm, cancel, liveConfirm, liveCancel,
      header: (headerBlock.innerText || headerBlock.textContent || "").trim(), body: (bodyBlock.innerText || bodyBlock.textContent || "").trim() };
  }
  function recipientFromCard(parts) {
    const text = String(parts && parts.card && (parts.card.innerText || parts.card.textContent) || parts && parts.body || "");
    const m = text.match(/(?:^|\n)\s*(?:宛先|送信先|recipient|to)\s*[:：]\s*([^\n]{1,120})/i);
    return m ? exactText(m[1]) : "";
  }
  function cardDetail(parts) {
    return { tool: "Copilot", operation: "確認カード", target: parts.body, recipient: recipientFromCard(parts), header: parts.header, body: parts.body };
  }
  const shortApprovalText = (value, max = 54) => {
    const text = exactText(value); return text.length > max ? text.slice(0, max - 1) + "…" : text;
  };
  function approvalAssociation(root, promptCtx) {
    if (!promptCtx || !Number.isFinite(Number(promptCtx.at))) return { ok: false, reason: "直前に送信したプロンプトを確認できない" };
    const seenAt = Number(cardFirstSeen.get(root) || 0), promptAt = Number(promptCtx.at);
    if (!seenAt || seenAt < promptAt) return { ok: false, reason: "プロンプト送信前から表示されていた確認カード" };
    if (seenAt - promptAt > 10 * 60 * 1000) return { ok: false, reason: "直前のプロンプトから時間が空きすぎた確認カード" };
    const api = globalThis.__cpwPromptSubmission, pageToken = String(api?.pageToken || ""), contextKey = String(api?.contextKey?.() || "");
    if (!promptCtx.pageToken || !pageToken || promptCtx.pageToken !== pageToken) return { ok: false, reason: "別のタブで送信されたプロンプトに対応する確認カード" };
    if (!promptCtx.contextKey || !contextKey || promptCtx.contextKey !== contextKey) return { ok: false, reason: "別の会話で送信されたプロンプトに対応する確認カード" };
    return { ok: true, reason: "same-request" };
  }
  function notifyAutoApproval(card) {
    const lines = [card.recipient ? "宛先: " + shortApprovalText(card.recipient, 80) : "", "見出し: " + shortApprovalText(card.header, 80), "本文: " + shortApprovalText(card.body, 100)].filter(Boolean);
    try { void chrome.runtime.sendMessage({ type: "cpw-notify", title: "確認カードを自動承認しました", message: lines.join("\n") }).catch(() => {}); } catch (_) {}
  }
  function recordDecision(decision, reason, card, promptCtx, queueCtx, root) {
    const at = new Date().toISOString(), entry = { type: "confirmation", at, decision, reason, mode: autoModeLabel(autoApprovalMode), card, prompt: promptCtx && promptCtx.text || "" };
    const api = globalThis.__cpwQueueApi;
    if (decision === "manual") showApprovalWait(root, card, reason);
    else { if (approvalWait?.root === root) clearApprovalWait("decision-" + decision); if (decision === "confirm") notifyAutoApproval(card); }
    if (queueCtx?.running && api) { if (currentRun) currentRun.autoApprovalMode = entry.mode; api.confirmation(decision, { reason, mode: entry.mode, card, prompt: entry.prompt }); return; }
    if (!feat("runlog")) { refreshOpenPanel(); return; }
    completedRun = { id: "manual-" + Date.now().toString(36), kind: "manual", name: "M365 手動送信", variables: {}, policy: "global", autoApprovalMode: entry.mode, continueOnCancel: false,
      startedAt: promptCtx ? new Date(promptCtx.at).toISOString() : at, finishedAt: at, result: decision === "confirm" ? "confirmed" : "manual-confirmation",
      conditions: { url: location.href, product: "Copilot Chat" }, steps: promptCtx ? [{ id: "manual", sentAt: new Date(promptCtx.at).toISOString(), prompt: promptCtx.text, result: decision === "confirm" ? "confirmed" : "manual-confirmation", answer: "" }] : [], events: [], confirmations: [entry] };
    refreshOpenPanel();
  }
  function waitOrStopCard(root, reason, parts) {
    const tries = (cardWaits.get(root) || 0) + 1; cardWaits.set(root, tries);
    if (tries < 10) { setTimeout(() => scheduleCard(root), 180); return true; }
    cardWaits.delete(root);
    if (!parts) {
      const state = unknownApprovalState(root);
      if (!state.pending) { seenCards.add(root); root.setAttribute("data-cpw-confirmation-processed", state.resolved ? "resolved-native" : "historical-incomplete"); return true; }
      reason = "確認カードの既知の実構造ではないものの、未処理の操作ボタンが有効な";
    }
    seenCards.add(root);
    const api = globalThis.__cpwQueueApi, ctx = api?.context?.() || { running: false, run: null }, promptCtx = globalThis.__cpwPromptSubmission?.recent?.() || null;
    const detail = parts ? cardDetail(parts)
      : { tool: "識別不能", operation: "確認カード", target: "識別不能", recipient: "", header: "", body: "" };
    recordDecision("manual", reason + "ため押していません", detail, promptCtx, ctx, root); return true;
  }
  function waitOrIgnoreInactiveCard(root) {
    const tries = (cardWaits.get(root) || 0) + 1; cardWaits.set(root, tries);
    if (tries < 10) { setTimeout(() => scheduleCard(root), 180); return true; }
    cardWaits.delete(root); seenCards.add(root); root.setAttribute("data-cpw-confirmation-processed", "inactive"); return true;
  }
  function confirmationCard(root) {
    if (!root || root.nodeType !== 1 || seenCards.has(root) || root.hasAttribute("data-cpw-confirmation-processed") || root.closest("#cpw-workflows,#cpw-q,#cpw-chains")) return;
    const identity = approvalIdentity(root);
    if (rememberedApproval(root) || approvalActions.has(identity.key)) { root.setAttribute("data-cpw-confirmation-processed", approvalActions.has(identity.key) ? "action-pending" : "history"); seenCards.add(root); return; }
    if (hasSubsequentAssistantResponse(root)) { rememberApproval(root, "follow-up-response"); return; }
    const parts = confirmationStructure(root);
    if (!parts) return waitOrStopCard(root, "確認カードの実構造を最後まで取得できない");
    if (!parts.actionSet || !parts.buttons.length || !parts.buttons.some((b) => visibleButton(b) && enabledButton(b))) return waitOrIgnoreInactiveCard(root);
    cardWaits.delete(root); seenCards.add(root);
    const api = globalThis.__cpwQueueApi, ctx = api?.context?.() || { running: false, run: null };
    const promptCtx = globalThis.__cpwPromptSubmission?.recent?.() || null;
    const body = promptCtx && LOGIC ? LOGIC.promptContainsBody(parts.body, promptCtx.text) : { ok: false, normalizedBody: "", normalizedPrompt: "" };
    const association = approvalAssociation(root, promptCtx), detail = cardDetail(parts);
    let reason = "";
    if (!parts.confirm.length || !parts.cancel.length) reason = "承認ボタンと取消ボタンの構成を確認できないため押していません";
    else if (parts.liveConfirm.length !== 1) reason = parts.liveConfirm.length > 1 ? "表示中・有効な承認ボタンが複数あるため押していません" : "表示中・有効な承認ボタンがないため押していません";
    else if (parts.liveCancel.length !== 1) reason = "表示中・有効な取消ボタンを一意に確認できないため押していません";
    else if (!feat("tool")) reason = "M365呼び出しがオフのため、確認カードの自動承認も止めています";
    else if (autoApprovalMode === "off") reason = "確認カードの自動承認設定が「オフ」のため押していません";
    else if (!association.ok) reason = association.reason + "のため押していません";
    else if (autoApprovalMode === "body-match" && body.reason === "empty-body") reason = "確認カード本文が空のため押していません";
    else if (autoApprovalMode === "body-match" && body.reason === "body-too-short") reason = `確認カード本文が正規化後 ${body.length} 文字で短すぎるため押していません`;
    else if (autoApprovalMode === "body-match" && !body.ok) reason = `確認カード本文「${shortApprovalText(parts.body)}」が直前のプロンプト「${shortApprovalText(promptCtx && promptCtx.text)}」に含まれないため押していません`;
    if (reason) { recordDecision("manual", reason, detail, promptCtx, ctx, root); return; }
    rememberApproval(root, "confirm");
    parts.liveConfirm[0].click();
    recordDecision("confirm", autoApprovalMode === "body-match"
      ? "カード本文が正規化後の直前のプロンプトに含まれたため［確認］を押しました"
      : "直前のプロンプト送信後に同じタブ・同じ会話へ表示された確認カードのため［確認］を押しました", detail, promptCtx, ctx, root);
  }
  function scheduleCard(root) {
    if (!root || seenCards.has(root) || scheduledCards.has(root) || root.hasAttribute?.("data-cpw-confirmation-processed")) return;
    if (!cardFirstSeen.has(root)) cardFirstSeen.set(root, Date.now());
    scheduledCards.add(root); setTimeout(() => { scheduledCards.delete(root); confirmationCard(root); }, 30);
  }
  function cardsNear(node) {
    const el = node && (node.nodeType === 1 ? node : node.parentElement); if (!el) return;
    if (el.matches?.('div[data-testid="ConfirmationCard"]')) scheduleCard(el);
    $$('div[data-testid="ConfirmationCard"]', el).forEach(scheduleCard);
    for (let p = el.parentElement, i = 0; p && i < 7; p = p.parentElement, i++) {
      const root = p.matches?.('div[data-testid="ConfirmationCard"]') ? p : $('div[data-testid="ConfirmationCard"]', p);
      if (root) scheduleCard(root);
    }
  }
  const cardObserver = new MutationObserver((rs) => { for (const r of rs) { cardsNear(r.target); for (const n of r.addedNodes) cardsNear(n); } });
  const observe = () => {
    if (!document.documentElement) return setTimeout(observe, 300);
    // 属性・文字変化を全ページで監視すると、比較画面などの頻繁な再描画を妨げる。カード描画は childList で拾い、
    // テキストや無効・非表示ボタンの更新はカード単位の短い再試行で確認する。
    cardObserver.observe(document.documentElement, { childList: true, subtree: true });
    $$('div[data-testid="ConfirmationCard"]').forEach(scheduleCard);
  }; observe();

  // ---- UI ----
  let panel = null, panelView = "run", compareState = { mode: "run", a: "", b: "", la: "A", lb: "B", aa: [], ab: [], captureA: null, captureB: null, metricsA: null, metricsB: null, sourceA: null, sourceB: null, tabA: "none", tabB: "none", phaseA: "idle", phaseB: "idle", activeRunId: "", sourceErrorA: "", sourceErrorB: "",
    showTextDiff: false, strikeDiff: false, running: false, error: "", images: [], models: [], catalogLoading: false, catalogRequested: false, catalogError: "" }, chainState = { busy: false, message: "" }, importPreview = null;
  const lum = (c) => { const v = String(c || "").match(/[\d.]+/g)?.slice(0, 3).map(Number) || []; return v.length === 3 ? (0.2126 * v[0] + 0.7152 * v[1] + 0.0722 * v[2]) / 255 : -1; };
  let workflowThemeDiag = null;
  function workflowTheme() {
    const html = document.documentElement, ref = $('[role="textbox"],textarea,main') || document.body;
    let bg = "", color = getComputedStyle(ref).color || "#222";
    for (let el = ref; el && el.nodeType === 1; el = el.parentElement) {
      const c = getComputedStyle(el).backgroundColor, a = c.match(/rgba?\([^)]*(?:,\s*([\d.]+))?\)/);
      if (c && c !== "transparent" && (!a || a[1] == null || Number(a[1]) >= .9)) { bg = c; break; }
    }
    let shared = null;
    try {
      const spo = typeof cpwSharePointChatFromUrl === "function" && cpwSharePointChatFromUrl(location.href);
      const office = (!!document.querySelector("#sessionPaneCloseButton") && !!document.querySelector(".fai-CopilotProvider"))
        || (/(^|\.)resources\.office\.net$/i.test(location.hostname) && /\/index_onenotejs\.html$/i.test(location.pathname));
      if ((spo || office) && typeof globalThis.__cpwResolvedTheme === "function") shared = globalThis.__cpwResolvedTheme();
    } catch (_) {}
    const forcedColors = !!(window.matchMedia && window.matchMedia("(forced-colors: active)").matches);
    if (forcedColors) {
      workflowThemeDiag = { dark: shared && typeof shared.dark === "boolean" ? shared.dark : null, by: "forced-colors", source: "system-colors", forcedColors: true };
      return { bg: "Canvas", color: "CanvasText", stroke: "ButtonText", accent: "Highlight", band: "none", soft: "Highlight" };
    }
    const dark = shared && typeof shared.dark === "boolean" ? shared.dark
      : (bg ? lum(bg) >= 0 && lum(bg) < .3 : !!(window.matchMedia && window.matchMedia("(prefers-color-scheme: dark)").matches));
    const p = html.getAttribute("data-cpw-look") === "custom" && globalThis.CPW_LOOK?.THEMES?.custom ? globalThis.CPW_LOOK.THEMES.custom[dark ? "dark" : "light"] : null;
    workflowThemeDiag = { dark, by: shared?.by || (bg ? "local-background" : "os-fallback"), source: shared ? "shared-chat-theme" : "legacy", forcedColors: false };
    return p ? { bg: p.card, color: p.fg[0], stroke: p.stroke[1], accent: p.brand, band: ACTION_BAND, soft: p.selected }
      : { bg: shared ? (dark ? "#292929" : "#fff") : (bg || (dark ? "#292929" : "#fff")), color: shared ? (dark ? "#f5f5f5" : "#242424") : color, stroke: "rgba(127,127,127,.45)", accent: "#171b4d", band: ACTION_BAND, soft: dark ? "rgba(255,255,255,.09)" : "rgba(15,108,189,.08)" };
  }
  function css() {
    if ($("#cpw-workflow-style")) return; const s = h("style", { id: "cpw-workflow-style" }); s.textContent = `
  #cpw-workflows{position:fixed;z-index:2147483030!important;left:50%;top:4vh;transform:translateX(-50%);width:min(980px,96vw);max-height:92vh;display:flex;flex-direction:column;border:1px solid var(--cpw-wf-stroke,rgba(127,127,127,.55));border-radius:12px;box-shadow:0 14px 45px rgba(0,0,0,.42);font:13px/1.5 "Segoe UI","Yu Gothic UI",sans-serif;background:var(--cpw-wf-bg,#fff);color:var(--cpw-wf-fg,#222);overflow:hidden}
#cpw-workflows .hd,#cpw-workflows .ft{display:flex;gap:7px;align-items:center;padding:9px 13px;border-bottom:1px solid rgba(127,127,127,.25);flex-wrap:wrap}#cpw-workflows .ft{border:0;border-top:1px solid rgba(127,127,127,.25);justify-content:flex-end}
 #cpw-workflows .bd{padding:12px 15px;overflow:auto}#cpw-workflows .tabs{display:flex;gap:6px;flex:1}#cpw-workflows button,#cpw-workflows select{font:inherit;color:inherit}#cpw-workflows button{border:1px solid var(--cpw-wf-stroke,rgba(127,127,127,.45));border-radius:6px;padding:3px 9px;background:transparent;color:inherit;cursor:pointer}#cpw-workflows button:disabled{opacity:.45;cursor:default}#cpw-workflows button.pri{background-color:var(--cpw-wf-accent,#171b4d);background-image:var(--cpw-wf-band,linear-gradient(90deg,#171b4d 0%,#3d1e45 45%,#68213d 75%,#a72631 100%));color:#fff;border-color:transparent;font-weight:600}#cpw-workflows button.pri:hover{filter:brightness(1.08)}#cpw-workflows button.cpw-close{width:28px;height:28px;display:inline-flex;align-items:center;justify-content:center;padding:0;font-size:18px;line-height:1}#cpw-workflows .source-split{position:relative;display:inline-flex}#cpw-workflows .source-split>.source-main{border-radius:6px 0 0 6px}#cpw-workflows .source-split>.source-more{border-left:0;border-radius:0 6px 6px 0;padding-inline:7px}#cpw-workflows .source-menu{position:absolute;z-index:5;left:0;right:auto;top:calc(100% + 4px);box-sizing:border-box;min-width:190px;max-width:calc(100vw - 20px);padding:5px;background:var(--cpw-wf-bg,#fff);border:1px solid var(--cpw-wf-stroke,rgba(127,127,127,.45));border-radius:7px;box-shadow:0 8px 22px rgba(0,0,0,.28)}#cpw-workflows .source-menu[hidden]{display:none}#cpw-workflows .source-menu button{width:100%;text-align:left;border:0;white-space:normal;overflow-wrap:anywhere}#cpw-workflows textarea,#cpw-workflows input[type=text],#cpw-workflows select.model-pick{width:100%;box-sizing:border-box;font:inherit;color:inherit;background:var(--cpw-wf-bg,transparent);border:1px solid var(--cpw-wf-stroke,rgba(127,127,127,.45));border-radius:6px;padding:6px 8px}#cpw-workflows .cols{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1fr);gap:10px}#cpw-workflows .ans{white-space:pre-wrap;word-break:break-word;max-height:42vh;overflow:auto;border:1px solid rgba(127,127,127,.3);border-radius:8px;padding:9px}#cpw-workflows .metrics{margin:8px 0 10px}#cpw-workflows .metrics th{width:150px}#cpw-workflows .diff-controls{display:flex;gap:14px;align-items:center;flex-wrap:wrap;margin:10px 0 6px;padding:7px 9px;border:1px solid rgba(127,127,127,.28);border-radius:8px}#cpw-workflows .diff-controls label{display:flex;gap:5px;align-items:center}#cpw-workflows .diff-grid{display:grid;grid-template-columns:minmax(0,1fr) minmax(0,1fr);border:1px solid rgba(127,127,127,.3);border-radius:8px;overflow:hidden}#cpw-workflows .diff-line{min-height:24px;padding:3px 7px;white-space:pre-wrap;word-break:break-word;border-bottom:1px solid rgba(127,127,127,.16)}#cpw-workflows .diff-line:nth-child(2n){border-left:1px solid rgba(127,127,127,.2)}#cpw-workflows .diff-line.only{background:var(--cpw-wf-soft,rgba(15,108,189,.08))}#cpw-workflows .diff-line.strike .line-text{text-decoration:line-through}#cpw-workflows .only-tag{display:inline-block;margin:0 6px 0 0;padding:0 5px;border:1px solid currentColor;border-radius:8px;font-size:10px;opacity:.72;text-decoration:none!important}#cpw-workflows .artifact-list{display:grid;gap:8px;margin-top:8px}#cpw-workflows .artifact-image{height:220px;border:1px solid rgba(127,127,127,.3);border-radius:8px;display:flex;align-items:center;justify-content:center;overflow:hidden;background:rgba(127,127,127,.06);cursor:zoom-in}#cpw-workflows .artifact-image img{display:block;width:100%;height:100%;object-fit:contain}#cpw-workflows .file-card,#cpw-workflows .artifact-missing{border:1px solid rgba(127,127,127,.3);border-radius:8px;padding:8px;word-break:break-word}#cpw-workflows .file-meta{font-size:12px;opacity:.72;margin:2px 0 6px}#cpw-workflows .note{font-size:12px;opacity:.75;margin:5px 0}#cpw-workflows .warn{color:#d97917;white-space:pre-wrap}#cpw-workflows table{width:100%;border-collapse:collapse}#cpw-workflows th,#cpw-workflows td{border:1px solid rgba(127,127,127,.3);padding:4px;text-align:left;vertical-align:top}@media(forced-colors:active){#cpw-workflows{border-color:CanvasText;box-shadow:none}#cpw-workflows button,#cpw-workflows textarea,#cpw-workflows input[type=text],#cpw-workflows select{border-color:ButtonText}#cpw-workflows button.pri{background:Highlight;color:HighlightText;border-color:Highlight}#cpw-workflows .diff-line.only{background:Highlight;color:HighlightText}}@media(max-width:720px){#cpw-workflows .cols{grid-template-columns:1fr}#cpw-workflows .diff-grid{grid-template-columns:minmax(0,1fr) minmax(0,1fr)}#cpw-workflows .artifact-image{height:170px}}`;
    document.head.append(s);
  }
  function closePanel() {
    const wasOpen = !!panel;
    panel?.remove(); panel = null;
    if (wasOpen) window.dispatchEvent(new CustomEvent("cpw-extension-foreground", { detail: { id: "workflows", open: false } }));
  }
  // 比較・実行記録・再現・チェーン候補は同じ前面ダイアログを使う。
  // Esc は、開いている子メニューを先に閉じ、それ以外ではダイアログ自体を閉じる。
  // Copilot 標準の確認ダイアログが前面にある間は、その標準ダイアログへ Esc を渡す。
  window.addEventListener("keydown", (e) => {
    if (!panel || e.key !== "Escape" || e.isComposing || e.keyCode === 229 || e.ctrlKey || e.altKey || e.metaKey || e.shiftKey) return;
    // prompt-queue.js が、画面内に実在する Copilot 標準モーダルだけに付ける印を共有する。
    // OneNote の Copilot ペイン本体は常設の role=dialog なので、単純な dialog 検索では
    // Esc を誤って標準面へ譲ってしまう。
    if (document.documentElement.hasAttribute("data-cpw-native-modal")) return;
    const menu = panel.querySelector(".source-menu:not([hidden])");
    if (menu) {
      menu.hidden = true;
      menu.parentElement?.querySelector(".source-more")?.setAttribute("aria-expanded", "false");
    } else closePanel();
    e.preventDefault(); e.stopImmediatePropagation();
  }, true);
  function pairsSelect(pairs, index) { const s = h("select", { style: "width:100%" }); s.add(new Option("質問と回答を選ぶ…", "")); pairs.forEach((p, i) => s.add(new Option(`${i + 1}. ${(p.question || p.answer).replace(/\s+/g, " ").slice(0, 70)}`, String(i)))); s.value = index == null ? "" : String(index); return s; }
  function renderRun(body, foot) {
    const r = currentRun || completedRun;
    body.append(h("h3", { text: "実行記録と再現パック" }), h("div", { class: "note", text: "未保存の記録はメモリだけに保持し、次の実行時に破棄します。詳細は README を確認してください。" }));
    if (!r) body.append(h("p", { text: "現在、保存できる実行記録はありません。" }));
    else body.append(h("div", { class: "ans", text: runMarkdown(r) }));
    const file = h("input", { type: "file", accept: ".zip,application/zip", style: "display:none" });
    file.onchange = async () => {
      importPreview = null; const f = file.files && file.files[0]; if (!f) return;
      try {
        if (!globalThis.cpwZip) throw new Error("ZIP読込機能を利用できません");
        const z = await globalThis.cpwZip.extract(await f.arrayBuffer(), { passwords: [], askPassword: async () => null });
        const rp = z.items.find((x) => /(^|\/)replay\.json$/i.test(x.path || x.name)); if (!rp) throw new Error("replay.json がありません");
        const data = JSON.parse(new TextDecoder().decode(rp.data)); if (data.app !== "copilot-chat-toolkit" || data.kind !== "reproduction-pack" || data.schemaVersion !== 1) throw new Error("対応する再現パックではありません");
        importPreview = data; renderPanel();
      } catch (e) { importPreview = { error: String(e.message || e) }; renderPanel(); }
    };
    body.append(h("button", { text: "再現パックZIPを読み込む", onclick: () => file.click() }), file);
    if (importPreview) {
      if (importPreview.error) body.append(h("p", { class: "warn", text: importPreview.error }));
      else {
        const r2 = importPreview.run || {}, atts = (r2.items || []).flatMap((x) => x.attachments || []);
        body.append(h("h4", { text: "読み込み内容の確認" }), h("table", {}, h("tbody", {},
          h("tr", {}, h("th", { text: "内容" }), h("td", { text: `${r2.name || "名称なし"} / ${(r2.items || []).length}手順 / 方針 ${r2.confirmationPolicy || "manual"}` })),
          h("tr", {}, h("th", { text: "必要なモデル" }), h("td", { text: (r2.models || []).map((x) => x.modelName || x).join("、") || "指定なし" })),
          h("tr", {}, h("th", { text: "必要な添付" }), h("td", { text: atts.length ? atts.map((x) => `${x.name} (${x.size == null ? "サイズ不明" : x.size + " bytes"}, ${x.fingerprint || "照合値なし"})`).join("\n") : "なし" })))));
        body.append(h("p", { class: "warn", text: importPreview.notice }), h("button", { class: "pri", text: "利用者の操作で順番待ちへ復元（送信しない）", onclick: () => {
          const x = globalThis.__cpwQueueApi?.replay(r2); if (!x?.ok) alert(x?.error || "復元できませんでした"); else closePanel();
        } }));
      }
    }
    if (r) foot.append(h("button", { text: "Markdownを保存", onclick: saveRunMd }), h("button", { class: "pri", text: "再現パックZIPを保存", onclick: saveRepro }));
  }
  const fmtBytes = (n) => { n = Number(n); if (!Number.isFinite(n) || n < 0) return ""; if (n < 1024) return n + " bytes"; if (n < 1048576) return (n / 1024).toFixed(n < 10240 ? 1 : 0) + " KB"; return (n / 1048576).toFixed(n < 10485760 ? 1 : 0) + " MB"; };
  function openSource(source, artifact) {
    const href = artifact && (artifact.kind === "image" ? (artifact.src || artifact.href) : (artifact.href || artifact.src));
    if (href) { try { window.open(href, "_blank", "noopener"); return; } catch (_) {} }
    if (artifact && artifact.sourceEl && artifact.sourceEl.isConnected) {
      closePanel(); requestAnimationFrame(() => artifact.sourceEl.scrollIntoView({ behavior: "smooth", block: "center" })); return;
    }
    if (source && source.tabId != null) { chrome.runtime.sendMessage({ type: "cpw-activate-tab", tabId: source.tabId }).catch(() => {}); return; }
    if (source && source.url) { try { window.open(source.url, "_blank", "noopener"); } catch (_) {} }
  }
  async function downloadArtifact(artifact, button) {
    const url = String(artifact && (artifact.data || artifact.href || artifact.src) || "");
    const name = String(artifact && (artifact.downloadName || artifact.name) || "artifact");
    if (!url) { openSource(null, artifact); return; }
    const before = button && button.textContent;
    if (button) { button.disabled = true; button.textContent = "ダウンロード準備中…"; }
    try {
      const r = await chrome.runtime.sendMessage({ type: "cpw-artifact-download", url, filename: name });
      if (!r?.ok) throw new Error(r?.error || "ダウンロードを開始できませんでした");
      if (button) button.textContent = "ダウンロード開始済み";
    } catch (e) {
      if (button) { button.textContent = "取得失敗（元タブで確認）"; button.title = String(e && e.message || e); }
    } finally { if (button) setTimeout(() => { if (button.isConnected) { button.disabled = false; button.textContent = before; } }, 1800); }
  }
  function renderArtifacts(host, artifacts, source, capture) {
    const list = Array.isArray(artifacts) ? artifacts : [];
    host.append(h("h5", { text: "画像・ファイル" }));
    if (!list.length) {
      const status = capture && capture.expectedImage
        ? (capture.stage === "image-generation-still-processing" || capture.stage === "image-generation-in-progress" || capture.stage === "image-processing" ? "画像生成は処理中です。青い仮表示は実画像として比較・保存しません。"
          : capture.stage === "image-not-generated-after-automatic-wait" ? "自動待機の終了時点で実画像は生成されていませんでした。"
          : capture.stage === "image-detected-body-unavailable" ? "実画像要素は検出しましたが、画像本体の取得に失敗しました。元のタブで確認してください。"
          : "画像の自動収集結果を確認できませんでした。")
        : "成果物なし";
      host.append(h("div", { class: "artifact-missing note", text: status })); return;
    }
    const box = h("div", { class: "artifact-list" });
    for (const a of list) {
      if (a.kind === "image" && a.available !== false && a.src) {
        const img = h("img", { src: a.src, alt: a.name || "生成画像" });
        const frame = h("button", { type: "button", class: "artifact-image", title: "画像を拡大", onclick: () => openSource(source, a) }, img);
        box.append(frame); continue;
      }
      if (a.kind === "file" && a.available !== false) {
        const meta = [a.format || "", a.size != null && Number.isFinite(Number(a.size)) ? fmtBytes(a.size) : ""].filter(Boolean).join(" / ");
        const card = h("div", { class: "file-card" }, h("b", { text: a.name || "ファイル" }));
        if (meta) card.append(h("div", { class: "file-meta", text: meta }));
        if (a.data || a.href) { const dl = h("button", { type: "button", text: `${a.downloadName || a.name || "成果物"} をダウンロード` }); dl.onclick = () => void downloadArtifact(a, dl); card.append(dl); }
        if (!a.data && (source && (source.tabId != null || source.url) || a.sourceEl)) card.append(h("button", { type: "button", text: "元のチャットで確認", onclick: () => openSource(source, a) }));
        box.append(card); continue;
      }
      const unavailable = a.kind === "file" && a.downloadableInSource ? "元のタブにはダウンロード可能な成果物がありますが、比較画面ではリンクを取得できませんでした" : "成果物はありますが、比較画面では取得できませんでした";
      const miss = h("div", { class: "artifact-missing" }, h("b", { text: a.name || (a.kind === "image" ? "画像" : "ファイル") }), h("div", { class: "file-meta", text: unavailable }));
      miss.append(h("button", { type: "button", text: "元のチャットで確認", onclick: () => openSource(source, a) })); box.append(miss);
    }
    host.append(box);
  }
  const sourceTabChecks = new Set();
  async function refreshSourceTab(which) {
    const source = which === "A" ? compareState.sourceA : compareState.sourceB, key = which === "A" ? "tabA" : "tabB";
    const next = !source || source.tabId == null ? "none" : "checking";
    if (compareState[key] !== next && next === "none") { compareState[key] = next; return; }
    if (next === "none") return;
    if (sourceTabChecks.has(which)) return;
    sourceTabChecks.add(which);
    let state = "closed";
    try { const r = await chrome.runtime.sendMessage({ type: "cpw-tab-status", tabId: source.tabId }); state = r && r.open ? "open" : "closed"; } catch (_) {}
    finally { sourceTabChecks.delete(which); }
    if (compareState[key] !== state) { compareState[key] = state; if (panel && panelView === "compare") renderPanel(); }
  }
  async function activateSourceTab(which) {
    const source = which === "A" ? compareState.sourceA : compareState.sourceB, key = which === "A" ? "tabA" : "tabB";
    if (!source || source.tabId == null) return;
    try { const r = await chrome.runtime.sendMessage({ type: "cpw-activate-tab", tabId: source.tabId }); if (!r || r.ok === false) throw new Error(); compareState[key] = "open"; }
    catch (_) { compareState[key] = "closed"; if (panel) renderPanel(); }
  }
  async function closeSourceTab(which) {
    const source = which === "A" ? compareState.sourceA : compareState.sourceB, key = which === "A" ? "tabA" : "tabB";
    if (!source || source.tabId == null || compareState[key] !== "open") return;
    try {
      const r = await chrome.runtime.sendMessage({ type: "cpw-close-source-tab", tabId: source.tabId });
      if (!r || r.ok === false) throw new Error(r?.error || "閉じられませんでした");
      compareState[key] = "closed";
    } catch (_) { await refreshSourceTab(which); }
    if (panel) renderPanel();
  }
  function placeSourceMenu(split, menu) {
    requestAnimationFrame(() => {
      if (!menu.isConnected || menu.hidden) return;
      const body = panel?.querySelector(".bd"), br = body?.getBoundingClientRect(), sr = split.getBoundingClientRect();
      if (!br) return;
      const leftBound = Math.max(8, br.left + 4), rightBound = Math.min(innerWidth - 8, br.right - 4);
      const width = Math.max(180, Math.min(320, Math.floor(rightBound - leftBound)));
      menu.style.width = width + "px";
      let left = 0;
      if (sr.left + width > rightBound) left = rightBound - width - sr.left;
      if (sr.left + left < leftBound) left = leftBound - sr.left;
      menu.style.left = Math.round(left) + "px";
      menu.style.right = "auto";
    });
  }
  function sourceTabControls(host) {
    const row = h("div", { style: "display:flex;gap:7px;align-items:center;flex-wrap:wrap;margin:7px 0" });
    for (const which of ["A", "B"]) {
      const source = which === "A" ? compareState.sourceA : compareState.sourceB, state = compareState[which === "A" ? "tabA" : "tabB"];
      if ((!source || source.tabId == null) && !compareState.activeRunId) continue;
      const text = state === "preparing" ? `${which}のタブ：準備中`
        : state === "failed" ? `${which}のタブ作成・処理に失敗`
        : state === "closed" ? `${which}のタブは閉じられています`
        : state === "checking" ? `${which}のタブを確認中…` : `${which}の元タブへ切り替え`;
      const split = h("div", { class: "source-split" });
      const main = h("button", { type: "button", class: "source-main", text, disabled: state !== "open" ? "disabled" : null, onclick: () => void activateSourceTab(which) });
      const menu = h("div", { class: "source-menu", role: "menu", hidden: "hidden" },
        h("button", { type: "button", role: "menuitem", text: `${which}の元タブだけを閉じる`, onclick: (ev) => { ev.stopPropagation(); menu.hidden = true; void closeSourceTab(which); } }));
      const more = h("button", { type: "button", class: "source-more", text: "▾", title: `${which}の元タブの関連操作`, "aria-label": `${which}の元タブの関連操作`, "aria-haspopup": "menu", "aria-expanded": "false", disabled: state !== "open" ? "disabled" : null,
        onclick: (ev) => { ev.stopPropagation(); const open = menu.hidden; panel?.querySelectorAll(".source-menu:not([hidden])").forEach((x) => { x.hidden = true; x.parentElement?.querySelector(".source-more")?.setAttribute("aria-expanded", "false"); }); menu.hidden = !open; more.setAttribute("aria-expanded", open ? "true" : "false"); if (open) { placeSourceMenu(split, menu); setTimeout(() => document.addEventListener("click", () => { menu.hidden = true; more.setAttribute("aria-expanded", "false"); }, { once: true }), 0); } } });
      split.append(main, more, menu); row.append(split);
      const error = compareState[which === "A" ? "sourceErrorA" : "sourceErrorB"];
      if (error) row.append(h("span", { class: state === "failed" ? "warn" : "note", text: `${which}: ${error}` }));
    }
    if (row.childNodes.length) host.append(row, h("div", { class: "note", text: "取得完了タブは自動で閉じ、失敗した側だけ確認用に残します。" }));
  }
  const answerChars = (text) => [...String(text || "").replace(/\s/g, "")].length;
  const fmtDuration = (ms) => Number.isFinite(Number(ms)) && Number(ms) > 0
    ? (Number(ms) < 60000 ? (Number(ms) / 1000).toFixed(1) + " 秒" : Math.floor(Number(ms) / 60000) + " 分 " + Math.round((Number(ms) % 60000) / 1000) + " 秒")
    : "未計測";
  function metricValue(metrics, text, kind) {
    if (kind === "chars") { const n = Number.isFinite(Number(metrics?.answerChars)) ? Number(metrics.answerChars) : answerChars(text); return `${n.toLocaleString("ja-JP")} 文字`; }
    if (kind === "answer") return `${fmtDuration(metrics?.answerMs)}（${metrics?.answerRange || "送信開始→回答本文完了"}）`;
    return `${fmtDuration(metrics?.totalMs)}（${metrics?.totalRange || "送信開始→画像・ファイル取得完了"}）`;
  }
  function renderMetrics(host) {
    const table = h("table", { class: "metrics" });
    table.append(h("thead", {}, h("tr", {}, h("th", { text: "指標" }), h("th", { text: compareState.la }), h("th", { text: compareState.lb }))));
    const body = h("tbody");
    body.append(
      h("tr", {}, h("th", { text: "回答文字数（空白・改行を除く）" }), h("td", { text: metricValue(compareState.metricsA, compareState.a, "chars") }), h("td", { text: metricValue(compareState.metricsB, compareState.b, "chars") })),
      h("tr", {}, h("th", { text: "回答処理時間" }), h("td", { text: metricValue(compareState.metricsA, compareState.a, "answer") }), h("td", { text: metricValue(compareState.metricsB, compareState.b, "answer") })),
      h("tr", {}, h("th", { text: "成果物取得込み" }), h("td", { text: metricValue(compareState.metricsA, compareState.a, "total") }), h("td", { text: metricValue(compareState.metricsB, compareState.b, "total") }))
    );
    table.append(body); host.append(h("h4", { text: "回答文字数・処理時間" }), table);
  }
  function renderTextComparison(host) {
    const controls = h("div", { class: "diff-controls" });
    const show = h("input", { type: "checkbox" }); show.checked = !!compareState.showTextDiff;
    const strike = h("input", { type: "checkbox" }); strike.checked = !!compareState.strikeDiff; strike.disabled = !compareState.showTextDiff;
    show.onchange = () => { compareState.showTextDiff = show.checked; if (!show.checked) compareState.strikeDiff = false; renderPanel(); };
    strike.onchange = () => { compareState.strikeDiff = strike.checked; renderPanel(); };
    controls.append(h("label", {}, show, " 文面の差分を表示"), h("label", {}, strike, " 差分行に取り消し線を表示"));
    host.append(controls);
    if (!compareState.showTextDiff) {
      host.append(h("div", { class: "cols" },
        h("div", {}, h("b", { text: compareState.la }), h("div", { class: "ans", text: compareState.a })),
        h("div", {}, h("b", { text: compareState.lb }), h("div", { class: "ans", text: compareState.b }))));
      return;
    }
    host.append(h("div", { class: "note", text: "文面の違いを示しています。回答の正誤・優劣や、追加・削除を示すものではありません。" }));
    const d = lineDiff(compareState.a, compareState.b);
    if (d.truncated) {
      host.append(h("div", { class: "note", text: "回答が長いため行の対応付けは省略し、原文を表示します。" }), h("div", { class: "cols" }, h("div", { class: "ans", text: compareState.a }), h("div", { class: "ans", text: compareState.b })));
      return;
    }
    const grid = h("div", { class: "diff-grid" });
    for (const row of d.rows) {
      if (Object.prototype.hasOwnProperty.call(row, "same")) { grid.append(h("div", { class: "diff-line", text: row.same }), h("div", { class: "diff-line", text: row.same })); continue; }
      const cell = (side, value) => {
        if (value == null) return h("div", { class: "diff-line" });
        const c = h("div", { class: "diff-line only" + (compareState.strikeDiff ? " strike" : "") });
        c.append(h("span", { class: "only-tag", text: side + "のみ" }), h("span", { class: "line-text", text: value })); return c;
      };
      grid.append(cell("A", row.a), cell("B", row.b));
    }
    host.append(h("div", { class: "cols", style: "margin-bottom:4px" }, h("b", { text: compareState.la }), h("b", { text: compareState.lb })), grid);
  }
  const safeSavedHref = (href) => {
    try { const u = new URL(String(href || ""), location.href); return /^(https?:)$/i.test(u.protocol) ? u.href : ""; } catch (_) { return ""; }
  };
  const blobDataUrl = (blob) => new Promise((resolve) => { const r = new FileReader(); r.onload = () => resolve(String(r.result || "")); r.onerror = () => resolve(""); r.readAsDataURL(blob); });
  async function savedImage(a) {
    const src = String(a && (a.src || a.href) || "");
    if (/^data:image\//i.test(src)) return src;
    if (!src || a.available === false) return "";
    try {
      const r = await fetch(src, { credentials: "include" }); if (!r.ok) return "";
      const b = await r.blob(); if (!/^image\//i.test(b.type || "")) return "";
      return await blobDataUrl(b);
    } catch (_) { return ""; }
  }
  async function savedArtifactsHtml(items, label) {
    const list = Array.isArray(items) ? items : [];
    if (!list.length) return `<section><h3>${esc(label)}：画像・ファイル</h3><div class="missing">成果物なし</div></section>`;
    let body = "";
    for (const a of list) {
      if (a.kind === "image") {
        const data = await savedImage(a);
        const state = a.available === false ? "比較画面でも取得不可" : (data ? "HTML内へ保存済み" : "比較画面では存在を確認、HTMLへの取り込み不可");
        body += `<article class="artifact"><b>${esc(a.name || "画像")}</b><div class="meta">${esc(state)}</div>${data ? `<img src="${data}" alt="${esc(a.name || "画像")}">` : `<div class="missing">画像本体はこのHTMLに含まれていません。</div>`}</article>`;
        continue;
      }
      const embedded = /^data:/i.test(String(a.data || "")) ? String(a.data) : "", href = embedded || safeSavedHref(a.href || a.src), meta = [a.format || "", Number.isFinite(Number(a.size)) ? fmtBytes(a.size) : ""].filter(Boolean).join(" / "), downloadName = a.downloadName || a.name || "artifact";
      const state = a.available === false ? "比較画面でも取得不可" : (embedded ? `HTML内へ保存済み（ダウンロード名: ${downloadName}）` : (href ? `元ファイルへのリンクを保存（推奨名: ${downloadName}、本体はHTMLに未収録）` : "結果は存在、ファイル本体と永続リンクは保存不可"));
      body += `<article class="artifact"><b>${esc(a.name || "ファイル")}</b>${meta ? `<div class="meta">${esc(meta)}</div>` : ""}<div class="meta">${esc(state)}</div>${href ? `<a href="${esc(href)}" download="${esc(downloadName)}"${embedded ? "" : ` target="_blank" rel="noopener"`}>${embedded ? esc(downloadName + " をダウンロード") : "元の成果物を開く"}</a>` : ""}</article>`;
    }
    return `<section><h3>${esc(label)}：画像・ファイル</h3><div class="artifacts">${body}</div></section>`;
  }
  async function comparisonHtml() {
    const state = compareState.showTextDiff ? (compareState.strikeDiff ? "文面差分を表示・差分行の取り消し線あり" : "文面差分を表示・取り消し線なし") : "原文を無加工で横並び";
    let textBody = "";
    if (!compareState.showTextDiff) {
      textBody = `<div class="cols"><section><h2>${esc(compareState.la)}</h2><pre>${esc(compareState.a)}</pre></section><section><h2>${esc(compareState.lb)}</h2><pre>${esc(compareState.b)}</pre></section></div>`;
    } else {
      const d = lineDiff(compareState.a, compareState.b);
      if (d.truncated) textBody = `<p class="note">回答が長いため行の対応付けは省略しました。</p><div class="cols"><pre>${esc(compareState.a)}</pre><pre>${esc(compareState.b)}</pre></div>`;
      else textBody = `<table class="diff"><thead><tr><th>${esc(compareState.la)}</th><th>${esc(compareState.lb)}</th></tr></thead><tbody>${d.rows.map((r) => {
        if (Object.prototype.hasOwnProperty.call(r, "same")) return `<tr><td>${esc(r.same)}</td><td>${esc(r.same)}</td></tr>`;
        const cell = (side, value) => value == null ? "<td></td>" : `<td class="only${compareState.strikeDiff ? " strike" : ""}"><span>${side}のみ</span>${esc(value)}</td>`;
        return `<tr>${cell("A", r.a)}${cell("B", r.b)}</tr>`;
      }).join("")}</tbody></table>`;
    }
    const factsHtml = factDiff(compareState.a, compareState.b).map((x) => `<tr><th>${esc(x.kind)}</th><td>${esc(x.left.join("\n") || "—")}</td><td>${esc(x.right.join("\n") || "—")}</td></tr>`).join("");
    const metricsHtml = `<h2>回答文字数・処理時間</h2><table><thead><tr><th>指標</th><th>${esc(compareState.la)}</th><th>${esc(compareState.lb)}</th></tr></thead><tbody>`
      + `<tr><th>回答文字数（空白・改行を除く）</th><td>${esc(metricValue(compareState.metricsA, compareState.a, "chars"))}</td><td>${esc(metricValue(compareState.metricsB, compareState.b, "chars"))}</td></tr>`
      + `<tr><th>回答処理時間</th><td>${esc(metricValue(compareState.metricsA, compareState.a, "answer"))}</td><td>${esc(metricValue(compareState.metricsB, compareState.b, "answer"))}</td></tr>`
      + `<tr><th>成果物取得込み</th><td>${esc(metricValue(compareState.metricsA, compareState.a, "total"))}</td><td>${esc(metricValue(compareState.metricsB, compareState.b, "total"))}</td></tr></tbody></table>`;
    const [aa, ab] = await Promise.all([savedArtifactsHtml(compareState.aa, compareState.la), savedArtifactsHtml(compareState.ab, compareState.lb)]);
    return `<!doctype html><html lang="ja"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>2モデル・回答比較</title><style>
body{margin:0;background:#f5f5f7;color:#242424;font:14px/1.6 "Segoe UI","Yu Gothic UI",sans-serif}main{max-width:1180px;margin:auto;padding:24px}h1{font-size:22px}h2{font-size:16px}.meta,.note{color:#616161}.cols{display:grid;grid-template-columns:1fr 1fr;gap:14px}pre{white-space:pre-wrap;word-break:break-word;background:#fff;border:1px solid #ddd;border-radius:8px;padding:12px}table{width:100%;border-collapse:collapse;background:#fff;margin:10px 0 22px}th,td{border:1px solid #d5d5d5;padding:6px;white-space:pre-wrap;text-align:left;vertical-align:top}.only{background:#eef5ff}.only span{display:inline-block;border:1px solid currentColor;border-radius:9px;padding:0 5px;margin-right:6px;font-size:10px}.strike{text-decoration:line-through}.strike span{text-decoration:none}.artifacts{display:grid;gap:8px}.artifact,.missing{background:#fff;border:1px solid #ddd;border-radius:8px;padding:10px}.artifact img{display:block;max-width:100%;max-height:420px;object-fit:contain;margin-top:8px}.artifact a{color:#0f6cbd}@media(max-width:760px){.cols{grid-template-columns:1fr}}
 </style></head><body><main><h1>2モデル・回答比較</h1><p class="meta">保存日時：${esc(new Date().toLocaleString("ja-JP"))}<br>表示状態：${esc(state)}<br>この保存操作ではモデル実行・再送信・意味比較を行っていません。</p>${metricsHtml}${textBody}<div class="cols">${aa}${ab}</div><h2>数値・日付・引用/リンク</h2><table><thead><tr><th>種類</th><th>${esc(compareState.la)}</th><th>${esc(compareState.lb)}</th></tr></thead><tbody>${factsHtml}</tbody></table></main></body></html>`;
  }
  async function saveComparisonHtml(btn) {
    if (btn) { btn.disabled = true; btn.textContent = "HTMLを作成中…"; }
    try { download(`copilot-comparison-${stamp()}.html`, new Blob([await comparisonHtml()], { type: "text/html;charset=utf-8" })); }
    catch (e) { alert("比較結果を保存できませんでした: " + String(e && e.message || e)); }
    finally { if (btn && btn.isConnected) { btn.disabled = false; btn.textContent = "比較結果をHTMLで保存"; } }
  }
  function showDiff(body) {
    if (!compareState.a && !compareState.b && !compareState.aa.length && !compareState.ab.length) return;
    const save = h("button", { text: "比較結果をHTMLで保存", onclick: () => void saveComparisonHtml(save) });
    body.append(h("h4", { text: "比較結果" }), save, h("div", { class: "note", text: "現在の左右回答・差分表示状態・画像/ファイルの取得状態・数値/日付/引用/リンク比較を保存します。保存だけでは再実行・再送信しません。" }));
    renderMetrics(body);
    renderTextComparison(body);
    body.append(h("div", { class: "cols" },
      (() => { const x = h("div"); renderArtifacts(x, compareState.aa, compareState.sourceA, compareState.captureA); return x; })(),
      (() => { const x = h("div"); renderArtifacts(x, compareState.ab, compareState.sourceB, compareState.captureB); return x; })()));
    const rows = factDiff(compareState.a, compareState.b); body.append(h("h4", { text: "数値・日付・引用/リンク" }), h("table", {}, h("thead", {}, h("tr", {}, h("th", { text: "種類" }), h("th", { text: compareState.la }), h("th", { text: compareState.lb }))), h("tbody", {}, ...rows.map((x) => h("tr", {}, h("th", { text: x.kind }), h("td", { text: x.left.join("\n") || "—" }), h("td", { text: x.right.join("\n") || "—" }))))));
    body.append(h("button", { text: "Copilotに意味の違いを比較させる（明示選択）", onclick: () => {
      globalThis.__cpwQueueApi?.replay({ kind: "queue", name: "意味比較", confirmationPolicy: "manual", items: [{ prompt: `次の2つの回答について、主張、結論、前提、重要な省略の意味上の違いだけを比較してください。事実の正しさは断定せず、差がない点も明記してください。\n\n【回答A】\n${compareState.a}\n\n【回答B】\n${compareState.b}` }] }); closePanel();
    } }), h("div", { class: "note", text: "このボタンを選んだ場合だけ、比較依頼を停止状態の順番待ちへ入れます。自動送信はしません。" }));
  }
  async function loadModelCatalog(force) {
    if (compareState.catalogLoading) return;
    compareState.catalogLoading = true; compareState.catalogError = ""; compareState.catalogRequested = true;
    if (panel && panelView === "compare") renderPanel();
    try {
      const r = await chrome.runtime.sendMessage({ type: "cpw-model-catalog", force: !!force });
      if (!r?.ok || !Array.isArray(r.models) || !r.models.length) throw new Error(r?.error || "候補を取得できませんでした");
      compareState.models = r.models.filter((x) => x && String(x.groupName || "").trim() && String(x.providerName || "").trim() && String(x.modelName || "").trim()).map((x) => ({ groupName: String(x.groupName).trim(), providerName: String(x.providerName).trim(), modelName: String(x.modelName).trim() }));
      if (!compareState.models.length) throw new Error("グループ・提供元・子モデルを一意に確認できる候補がありませんでした");
      const has = (m, g, p) => compareState.models.some((x) => x.modelName === m && x.groupName === g && x.providerName === p);
      if (!has(compareState.m1, compareState.g1, compareState.p1)) { compareState.m1 = ""; compareState.g1 = ""; compareState.p1 = ""; }
      if (!has(compareState.m2, compareState.g2, compareState.p2)) { compareState.m2 = ""; compareState.g2 = ""; compareState.p2 = ""; }
    } catch (e) {
      compareState.models = []; compareState.m1 = compareState.g1 = compareState.p1 = compareState.m2 = compareState.g2 = compareState.p2 = "";
      compareState.catalogError = String(e && e.message || e) + " 候補や提供元は推測せず、実行を止めます。";
    } finally { compareState.catalogLoading = false; if (panel && panelView === "compare") renderPanel(); }
  }
  function modelPick(which) {
    const s = h("select", { class: "model-pick", "aria-label": `モデル${which}` });
    s.add(new Option(compareState.catalogLoading ? "元のモデル選択画面を読み取り中…" : "モデルと提供元を選ぶ…", ""));
    compareState.models.forEach((m, i) => s.add(new Option(`${m.groupName}（${m.providerName}） / ${m.modelName}`, String(i))));
    const nameKey = which === "A" ? "m1" : "m2", groupKey = which === "A" ? "g1" : "g2", providerKey = which === "A" ? "p1" : "p2";
    const cur = compareState.models.findIndex((m) => m.modelName === compareState[nameKey] && m.groupName === compareState[groupKey] && m.providerName === compareState[providerKey]);
    s.value = cur >= 0 ? String(cur) : "";
    s.onchange = () => { const m = compareState.models[Number(s.value)]; compareState[nameKey] = m?.modelName || ""; compareState[groupKey] = m?.groupName || ""; compareState[providerKey] = m?.providerName || ""; };
    return s;
  }
  function renderCompare(body, foot) {
    body.append(h("h3", { text: "2モデル・回答比較" }));
    const modes = h("div", { role: "radiogroup", "aria-label": "比較方法", class: "diff-controls" });
    for (const [value, label] of [["run", "新しい質問を2モデルで実行"], ["existing", "既存の2回答を比較"]]) {
      const radio = h("input", { type: "radio", name: "cpw-compare-mode", value }); radio.checked = compareState.mode === value;
      radio.onchange = () => { if (radio.checked) { compareState.mode = value; compareState.error = ""; renderPanel(); } };
      modes.append(h("label", {}, radio, " " + label));
    }
    body.append(modes);
    if (compareState.mode === "run") {
      const q = h("textarea", { rows: 4, placeholder: "同じ質問" }); q.value = compareState.question || ""; q.oninput = () => { compareState.question = q.value; };
      if (!compareState.catalogRequested) { compareState.catalogRequested = true; setTimeout(() => void loadModelCatalog(false), 0); }
      const m1 = modelPick("A"), m2 = modelPick("B");
      const fi = h("input", { type: "file", accept: "image/*", multiple: "multiple" }); fi.onchange = async () => { compareState.images=[]; for(const f of [...fi.files].slice(0,5)){const data=await new Promise((r)=>{const x=new FileReader();x.onload=()=>r(x.result);x.readAsDataURL(f)});compareState.images.push({name:f.name,data});} };
      body.append(q, h("div", { style: "display:flex;gap:7px;align-items:center;flex-wrap:wrap;margin:7px 0" }, h("button", { text: compareState.catalogLoading ? "読み取り中…" : "元のモデル選択画面から更新", disabled: compareState.catalogLoading ? "disabled" : null, onclick: () => void loadModelCatalog(true) }), h("span", { class: "note", text: compareState.models.length ? `実画面から ${compareState.models.length} 候補を取得` : "モデル名と提供元は実画面からだけ取得します" })));
      if (compareState.catalogError) body.append(h("div", { class: "warn", text: compareState.catalogError }));
      body.append(h("div", { class: "cols", style: "margin-top:7px" }, h("div", {}, h("b", { text: "モデルA" }), m1), h("div", {}, h("b", { text: "モデルB" }), m2)), h("label", {}, "添付（両方に同じ画像） ", fi),
        h("div", { class: "note", text: "各モデルを実画面で確認してから送信します。条件がそろわなければ実行しません。" }));
      const run = h("button", { class: "pri", text: compareState.running ? "実行中…" : "2モデルで実行", onclick: async () => {
      if(compareState.running)return; compareState.error=""; if(!q.value.trim()||!compareState.m1||!compareState.m2){compareState.error="質問と、実画面から取得した2モデルを選んでください";renderPanel();return;}
      if(compareState.m1===compareState.m2&&compareState.g1===compareState.g2&&compareState.p1===compareState.p2){compareState.error="異なる2モデルを選んでください";renderPanel();return;}
       compareState.activeRunId=(globalThis.crypto&&crypto.randomUUID?crypto.randomUUID():Date.now()+"-"+Math.random().toString(16).slice(2));compareState.sourceA={tabId:null,runId:compareState.activeRunId};compareState.sourceB={tabId:null,runId:compareState.activeRunId};compareState.tabA=compareState.tabB="preparing";compareState.phaseA=compareState.phaseB="tab-preparing";compareState.sourceErrorA=compareState.sourceErrorB="";compareState.a=compareState.b="";compareState.aa=[];compareState.ab=[];compareState.captureA=compareState.captureB=null;compareState.metricsA=compareState.metricsB=null;compareState.running=true;renderPanel();
       try{const runId=compareState.activeRunId;const r=await chrome.runtime.sendMessage({type:"cpw-dual-run",runId,question:q.value.trim(),models:[{modelName:compareState.m1,groupName:compareState.g1,providerName:compareState.p1},{modelName:compareState.m2,groupName:compareState.g2,providerName:compareState.p2}],images:compareState.images});
         if(compareState.activeRunId!==runId)return;
        const x=r&&r.results||[]; if(x.length!==2||x.some((z)=>!z.ok)){compareState.error=(x.map((z,i)=>`モデル${i?"B":"A"}: ${z.ok?"完了":z.error}`).join("\n")||r.error||"実行できませんでした");}
        else{compareState.a=x[0].answer;compareState.b=x[1].answer;compareState.aa=Array.isArray(x[0].artifacts)?x[0].artifacts:[];compareState.ab=Array.isArray(x[1].artifacts)?x[1].artifacts:[];compareState.captureA=x[0].artifactCapture||null;compareState.captureB=x[1].artifactCapture||null;compareState.metricsA=x[0].metrics||null;compareState.metricsB=x[1].metrics||null;compareState.sourceA={tabId:x[0].sourceTabId,url:x[0].sourceUrl};compareState.sourceB={tabId:x[1].sourceTabId,url:x[1].sourceUrl};compareState.tabA=x[0].sourceTabId==null?"closed":"checking";compareState.tabB=x[1].sourceTabId==null?"closed":"checking";compareState.sourceErrorA=x[0].recoveryReason||"";compareState.sourceErrorB=x[1].recoveryReason||"";compareState.phaseA=compareState.phaseB="complete";compareState.showTextDiff=false;compareState.strikeDiff=false;compareState.la=(x[0].observedGroup?x[0].observedGroup+" / ":"")+(x[0].observedModel||compareState.m1)+(x[0].observedProvider?`（${x[0].observedProvider}）`:"");compareState.lb=(x[1].observedGroup?x[1].observedGroup+" / ":"")+(x[1].observedModel||compareState.m2)+(x[1].observedProvider?`（${x[1].observedProvider}）`:"");if(x[0].sourceTabId!=null)void refreshSourceTab("A");if(x[1].sourceTabId!=null)void refreshSourceTab("B");}
      }catch(e){compareState.error=String(e.message||e)}finally{compareState.running=false;renderPanel();}
      } }); body.append(run);
      if (compareState.activeRunId) {
        const phaseText = (p) => p === "complete" ? "完了" : p === "artifacts-processing" ? "回答本文完了・画像/ファイル取得中" : p === "answer-complete" ? "回答本文完了" : p === "failed" ? "失敗" : p === "tab-open" ? "回答生成中" : "準備中";
        body.append(h("div", { class: "note", text: compareState.running ? `A: ${phaseText(compareState.phaseA)} / B: ${phaseText(compareState.phaseB)}。本文完了と成果物処理完了を分けて反映します。タブの手動表示・更新は不要です。` : "A/Bの元タブへの移動は任意です。移動だけでは質問を再送信しません。" }));
      }
      sourceTabControls(body);
    } else {
       const pairs=conversationPairs(), sa=pairsSelect(pairs), sb=pairsSelect(pairs); body.append(h("div",{class:"cols"},sa,sb),h("button",{class:"pri",text:"選んだ既存回答を比較",onclick:()=>{const a=pairs[Number(sa.value)],b=pairs[Number(sb.value)];if(!a||!b||a===b){compareState.error="異なる2回答を選んでください";}else{compareState.a=a.answer||"";compareState.b=b.answer||"";compareState.aa=Array.isArray(a.artifacts)?a.artifacts:[];compareState.ab=Array.isArray(b.artifacts)?b.artifacts:[];compareState.captureA=compareState.captureB=null;compareState.metricsA=compareState.metricsB=null;compareState.sourceA=a.source||null;compareState.sourceB=b.source||null;compareState.tabA=compareState.tabB="none";compareState.showTextDiff=false;compareState.strikeDiff=false;compareState.la="既存回答A";compareState.lb="既存回答B";compareState.error="";}renderPanel();}}));
    }
    if (compareState.error) body.append(h("pre",{class:"warn",text:compareState.error}));
    if (compareState.sourceA?.tabId != null) setTimeout(() => void refreshSourceTab("A"), 0);
    if (compareState.sourceB?.tabId != null) setTimeout(() => void refreshSourceTab("B"), 0);
    showDiff(body);
  }
  function renderChain(body) {
    body.append(h("h3", { text: "会話からチェーン候補を作る" }), h("div", { class: "note", text: "選んだ会話から検査済みの下書きを作ります。自動保存・自動実行はしません。" }));
    const pairs = conversationPairs(), sel = pairsSelect(pairs); body.append(sel);
    const btn = h("button", { class: "pri", text: chainState.busy ? "候補を作成中…" : "選択した会話から候補を作る", onclick: async () => {
      const p = pairs[Number(sel.value)]; if (!p || chainState.busy) { chainState.message = "質問と回答を選んでください"; renderPanel(); return; }
      chainState.busy = true; chainState.message = "CopilotのJSON回答を待っています"; renderPanel();
      const prompt = `次の質問と回答を、再利用できるCopilotチェーン候補にしてください。繰り返し使う指示と毎回変わる値を分け、変わる値は {{資料名}} のようにしてください。JSON以外は返さないでください。\n必須JSON: {"name":"名前","variables":[{"name":"資料名","description":"説明"}],"steps":["手順1","手順2"],"tags":["タグ"]}\nvariablesに定義していない {{変数}} をstepsで使わず、定義した変数は必ずstepsで使ってください。\n\n【質問】\n${p.question}\n\n【回答】\n${p.answer}`;
      try { const answer = await batchAsk(prompt), v = validateChain(answer); if (!v.ok) chainState.message = "JSON検査で下書きにできませんでした:\n- " + v.errors.join("\n- "); else { globalThis.__cpwQueueApi?.draftChain(v.value); closePanel(); return; } }
      catch(e){chainState.message="候補を作れませんでした: "+String(e.message||e)} finally {chainState.busy=false; if(panel)renderPanel();}
    } }); body.append(btn); if (chainState.message) body.append(h("pre", { class: chainState.message.includes("できません") ? "warn" : "", text: chainState.message }));
  }
  function renderPanel() {
    const opening = !panel;
    if (opening) window.dispatchEvent(new CustomEvent("cpw-extension-foreground", { detail: { id: "workflows", owner: panelView === "compare" ? "compare" : "queue", open: true } }));
    css(); panel?.remove();
    const titles = { run: "実行記録・再現", compare: "2モデル・回答比較", chain: "会話からチェーン候補" };
    const title = titles[panelView] || titles.run;
    panel = h("div", { id: "cpw-workflows", role: "dialog", "aria-modal": "true", "aria-label": title, tabindex: "-1" });
    const th = workflowTheme(); panel.style.setProperty("--cpw-wf-bg", th.bg); panel.style.setProperty("--cpw-wf-fg", th.color); panel.style.setProperty("--cpw-wf-stroke", th.stroke); panel.style.setProperty("--cpw-wf-accent", th.accent); panel.style.setProperty("--cpw-wf-band", th.band); panel.style.setProperty("--cpw-wf-soft", th.soft);
    const body = h("div", { class: "bd" }), foot = h("div", { class: "ft" });
    // 入口ごとに単機能の画面を開き、実行記録・比較・チェーン候補を相互のタブにしない。
    panel.append(h("div", { class: "hd" }, h("b", { text: title, style: "flex:1" }), h("button", { class: "cpw-close", text: "×", title: "閉じる", "aria-label": "閉じる", onclick: closePanel })), body, foot);
    if (panelView === "compare") renderCompare(body, foot); else if (panelView === "chain") renderChain(body, foot); else renderRun(body, foot);
    document.body.append(panel);
    if (!document.documentElement.hasAttribute("data-cpw-native-modal")) { try { panel.focus({ preventScroll: true }); } catch (_) {} }
  }
  function refreshOpenPanel(){ if(panel && panelView==="run") renderPanel(); }
  window.addEventListener("cpw-open-workflows", (e) => { const v = e.detail && e.detail.view || "run"; if (!viewOn(v)) return; panelView = v; renderPanel(); });
  // オフにした機能の画面が開いていれば閉じる
  try { if (globalThis.cpwFeatures) globalThis.cpwFeatures.subscribe(() => { if (panel && !viewOn(panelView)) closePanel(); }); } catch (_) {}
  let comparisonSourceLink = null, comparisonReturn = null, comparisonLinkQuerying = false;
  function renderComparisonReturn() {
    if (window !== window.top || !comparisonSourceLink) return;
    if (!document.body) { setTimeout(renderComparisonReturn, 200); return; }
    comparisonReturn?.remove();
    const status = h("span", { style: "font-size:12px;opacity:.82" });
    const btn = h("button", { type: "button", text: "比較画面に戻る", style: "font:600 13px/1.4 'Segoe UI','Yu Gothic UI',sans-serif;color:inherit;background:transparent;border:1px solid currentColor;border-radius:7px;padding:5px 10px;cursor:pointer", onclick: async () => {
      btn.disabled = true; status.textContent = "確認中…";
      try { const r = await chrome.runtime.sendMessage({ type: "cpw-return-comparison" }); if (!r || r.ok === false) status.textContent = r?.error || "呼び出し元の比較画面は閉じられています"; else status.textContent = ""; }
      catch (_) { status.textContent = "呼び出し元の比較画面を確認できません"; }
      finally { btn.disabled = false; }
    } });
    comparisonReturn = h("div", { id: "cpw-comparison-return", style: "position:fixed;z-index:2147483010;right:14px;top:54px;display:flex;align-items:center;gap:8px;max-width:min(440px,calc(100vw - 28px));padding:7px 9px;border:1px solid rgba(127,127,127,.55);border-radius:9px;background:Canvas;color:CanvasText;box-shadow:0 6px 20px rgba(0,0,0,.28);font:13px/1.4 'Segoe UI','Yu Gothic UI',sans-serif" }, h("b", { text: `比較用${comparisonSourceLink.side || ""}` }), btn, status);
    document.body.append(comparisonReturn);
  }
  async function refreshComparisonSourceLink() {
    if (window !== window.top || comparisonLinkQuerying) return;
    comparisonLinkQuerying = true;
    try {
      const r = await chrome.runtime.sendMessage({ type: "cpw-comparison-source-link-get" });
      if (r?.linked && Number.isInteger(Number(r.originTabId))) {
        comparisonSourceLink = { originTabId: Number(r.originTabId), side: r.side === "B" ? "B" : "A" };
        if (!comparisonReturn || !comparisonReturn.isConnected) renderComparisonReturn();
      }
    } catch (_) {}
    finally { comparisonLinkQuerying = false; }
  }
  function maintainComparisonReturn() {
    if (window !== window.top) return;
    if (comparisonSourceLink) {
      if (!comparisonReturn || !comparisonReturn.isConnected) renderComparisonReturn();
    } else void refreshComparisonSourceLink();
  }
  try {
    chrome.runtime.onMessage.addListener((msg) => {
      if (!msg || window !== window.top) return;
      if (msg.type === "cpw-dual-source-state" && msg.runId && msg.runId === compareState.activeRunId) {
        const which = msg.side === "B" ? "B" : "A", sourceKey = which === "A" ? "sourceA" : "sourceB", tabKey = which === "A" ? "tabA" : "tabB", phaseKey = which === "A" ? "phaseA" : "phaseB", errorKey = which === "A" ? "sourceErrorA" : "sourceErrorB", answerKey = which === "A" ? "a" : "b", artifactKey = which === "A" ? "aa" : "ab", captureKey = which === "A" ? "captureA" : "captureB", metricsKey = which === "A" ? "metricsA" : "metricsB";
        if (msg.state === "open" && Number.isInteger(Number(msg.tabId))) { compareState[sourceKey] = { tabId: Number(msg.tabId), url: msg.url || "", runId: msg.runId }; compareState[tabKey] = "open"; compareState[phaseKey] = "tab-open"; compareState[errorKey] = ""; }
        else if (["answer-complete", "artifacts-processing", "complete"].includes(msg.state)) {
          if (Number.isInteger(Number(msg.tabId))) { compareState[sourceKey] = { ...(compareState[sourceKey] || {}), tabId: Number(msg.tabId), runId: msg.runId }; compareState[tabKey] = "open"; }
          if (typeof msg.answer === "string") compareState[answerKey] = msg.answer;
          if (Array.isArray(msg.artifacts)) compareState[artifactKey] = msg.artifacts;
          if (msg.artifactCapture) compareState[captureKey] = msg.artifactCapture;
          if (msg.metrics) compareState[metricsKey] = msg.metrics;
          compareState[phaseKey] = msg.state;
        }
        else if (msg.state === "closed") { compareState[sourceKey] = { tabId: null, runId: msg.runId }; compareState[tabKey] = "closed"; compareState[errorKey] = ""; }
        else if (msg.state === "failed") { compareState[sourceKey] = { tabId: null, runId: msg.runId }; compareState[tabKey] = "failed"; compareState[phaseKey] = "failed"; compareState[errorKey] = msg.error || "タブを準備できませんでした"; }
        if (panel && panelView === "compare") renderPanel();
      }
      if (msg.type === "cpw-comparison-source-link" && Number.isInteger(Number(msg.originTabId))) { comparisonSourceLink = { originTabId: Number(msg.originTabId), side: msg.side === "B" ? "B" : "A" }; renderComparisonReturn(); }
    });
    if (window === window.top) {
      // 比較用タブはホームで content script が起動してから会話 URL へ遷移する。
      // background の紐付け保存より先に初回照会が走っても、リンクが見つかるまで再照会する。
      setTimeout(maintainComparisonReturn, 0);
      setInterval(maintainComparisonReturn, 750);
      ["pageshow", "popstate", "hashchange"].forEach((name) => window.addEventListener(name, maintainComparisonReturn));
      document.addEventListener("visibilitychange", maintainComparisonReturn);
      const observeReturn = () => {
        if (!document.documentElement) { setTimeout(observeReturn, 200); return; }
        new MutationObserver(() => { if (comparisonSourceLink && (!comparisonReturn || !comparisonReturn.isConnected)) maintainComparisonReturn(); })
          .observe(document.documentElement, { childList: true, subtree: true });
      };
      observeReturn();
    }
  } catch (_) {}
  globalThis.__cpwWorkflowDiag = () => ({ version: VERSION, currentRun: !!currentRun, completedRun: !!completedRun, panel: !!panel, autoApprovalMode, theme: workflowThemeDiag });
})();
