importScripts("settings.js", "feature-flags.js", "model-background.js", "tool-catalog.js");
chrome.runtime.onInstalled.addListener(async () => {
  const st = await cpwLoad();
  await chrome.storage.sync.set({ cpwSettings: st });
});
chrome.commands.onCommand.addListener(async (cmd, tab) => {
  if (!tab) [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
  if (!tab) return;
  // Alt+Shift+Y：Copilot Chat のチャット履歴の一覧を隠す・出す
  if (cmd === "toggle-history") {
    chrome.tabs.sendMessage(tab.id, { type: "cpw-toggle-history" }, { frameId: 0 }).catch(() => {});
    return;
  }
  // Alt+Shift+M：優先モデルを今すぐ適用 / Alt+Shift+Q：代替モデル(クイック・自動など)を今すぐ適用
  if (cmd === "apply-primary-model" || cmd === "apply-fallback-model") {
    chrome.tabs.sendMessage(tab.id, { type: "copilot-model-apply", which: cmd === "apply-fallback-model" ? "fallback" : "primary" }).catch(() => {});
    return;
  }
  // Alt+Shift+W：今見ている製品で使っている設定の「全幅表示」を切り替える
  if (cmd === "toggle-wide") {
    const p = cpwProductFromTab(tab.url, tab.title);
    const st = await cpwLoad();
    const cur = cpwEffective(st, p);
    await cpwPatch(p, { wide: !cur.wide });
  }
});
// 会話の Markdown をファイルとして保存する
chrome.runtime.onMessage.addListener((msg, sender, reply) => {
  if (!msg || msg.type !== "cpw-download") return;
  const name = (msg.name || "copilot-chat").replace(/[\\/:*?"<>|\u0000-\u001f]/g, "_").replace(/\s+/g, " ").trim().slice(0, 120) || "copilot-chat";
  chrome.downloads.download({
    url: "data:" + (msg.ext === "json" ? "application/json" : "text/markdown") + ";charset=utf-8," + encodeURIComponent(msg.text || ""),
    filename: name + (msg.ext === "json" ? ".json" : ".md"),
    saveAs: false
  }, (id) => reply({ ok: !!id, error: chrome.runtime.lastError && chrome.runtime.lastError.message }));
  return true;
});

// ---- Microsoft 365 の複数タブへ、同じプロンプトを順に実行する ----
const BATCH_PRODUCTS = ["excel", "word", "powerpoint", "onenote", "sharepoint", "chat"];
const BATCH_LABEL = { excel: "Excel", word: "Word", powerpoint: "PowerPoint", onenote: "OneNote", sharepoint: "SharePoint/OneDrive", chat: "Copilot Chat" };
const batchProduct = (item) => {
  if (item && BATCH_PRODUCTS.includes(item.product)) return item.product;
  try { const p = cpwProductFromTab(item && item.url, item && item.title); return BATCH_PRODUCTS.includes(p) ? p : null; } catch (_) { return null; }
};
const batchTargetName = (title) => String(title || "").replace(/ - (Excel|Word|PowerPoint|OneNote).*$/i, "")
  .replace(/\.(xlsx|xlsm|xlsb|xls|csv|docx|docm|doc|pptx|pptm|ppt|one)$/i, "");
const BATCH = { step: "", running: false, cancel: false, log: [], total: 0, index: 0, current: "", results: [] };
const bSleep = (ms) => new Promise((r) => setTimeout(r, ms));
const bLog = (s) => { BATCH.log.push(new Date().toLocaleTimeString("ja-JP") + " " + s); BATCH.log = BATCH.log.slice(-60); };
async function bAll(tabId, func, args) {
  try { return (await chrome.scripting.executeScript({ target: { tabId, allFrames: true }, func, args: args || [] })).filter((r) => r && r.result != null); }
  catch (_) { return []; }
}
async function bPaneFrame(tabId) {
  const rs = await bAll(tabId, () => (window.__cpwBatch ? window.__cpwBatch.probe() : null));
  const hit = rs.find((r) => r.result.composer);
  return hit ? hit.frameId : null;
}
async function bFrameCall(tabId, frameId, method, arg) {
  const r = await chrome.scripting.executeScript({ target: { tabId, frameIds: [frameId] }, func: (m, a) => (window.__cpwBatch ? window.__cpwBatch[m](a) : null), args: [method, arg === undefined ? null : arg] });
  return r && r[0] ? r[0].result : null;
}
async function runBatch(targets, prompt, stopOnError, images, steps, vars, opts) {
  BATCH.running = true; BATCH.cancel = false; BATCH.log = []; BATCH.results = []; BATCH.total = targets.length; BATCH.index = 0;
  const originalTab = (await chrome.tabs.query({ active: true, currentWindow: true }))[0];
  try {
    for (const tg of targets) {
      if (BATCH.cancel) { bLog("中断しました"); break; }
      BATCH.index++;
      let id = tg.tabId;
      if (id == null) {
        // 開いていないファイルは、保存済みの URL から新しいタブで開く
        try {
          bLog("ファイルを開きます: " + (tg.title || tg.url));
          const nt = await chrome.tabs.create({ url: tg.url, active: true }); id = nt.id;
          for (let i = 0; i < 60; i++) { await bSleep(1000); const t = await chrome.tabs.get(id); if (t.status === "complete") break; }
          await bSleep(5000);
        } catch (e) { bLog("  開けませんでした"); BATCH.results.push({ title: tg.title || tg.url, ok: false, note: "ファイルを開けませんでした" }); if (stopOnError) break; continue; }
      }
      let tab; try { tab = await chrome.tabs.get(id); } catch (_) { bLog("タブが見つかりません"); BATCH.results.push({ title: "(閉じられたタブ)", ok: false, note: "タブがありません" }); continue; }
      const title = tab.title || tab.url; BATCH.current = title;
      bLog("開始: " + title);
      const product = batchProduct({ product: tg.product, url: tab.url, title });
      const res = { title, url: tab.url, product, ok: false, note: "", answer: "" };
      try {
        await chrome.windows.update(tab.windowId, { focused: true }); await chrome.tabs.update(id, { active: true });
        await bSleep(800);
        let fid = await bPaneFrame(id);
        if (fid == null) {
          bLog("  Copilot ペインを開きます");
          for (let i = 0; i < 3 && fid == null; i++) {
            const o = await bAll(id, () => (window.__cpwBatch ? window.__cpwBatch.openPane() : null));
            if (!o.some((x) => x.result === "clicked" || x.result === "already")) { await bSleep(1500); continue; }
            for (let t = 0; t < 20 && fid == null && !BATCH.cancel; t++) { await bSleep(1000); fid = await bPaneFrame(id); }
          }
        }
        if (fid == null) throw new Error("Copilot ペインを開けませんでした(手動で開いてください)");
        const plan = (steps && steps.length) ? steps : [{ text: prompt, images: images || [] }];
        const targetName = batchTargetName(res.title);
        const fill = (t) => String(t).replace(/\{\{\s*([^{}]+?)\s*\}\}/g, (m, k) => (k === "ブック名" || k === "対象名") ? targetName : (vars && vars[k] != null ? vars[k] : m));
        res.steps = []; res.targetName = targetName; res.book = targetName; res.texts = plan.map((p) => fill(p.text));
        let allOk = true;
        for (let si = 0; si < plan.length && !BATCH.cancel; si++) {
          BATCH.step = plan.length > 1 ? (si + 1) + "/" + plan.length : "";
          if (plan.length > 1) bLog("  手順 " + (si + 1) + "/" + plan.length);
          const text = fill(plan[si].text);
          await bFrameCall(id, fid, "start", { text, images: plan[si].images || [] });
          let stepOk = false;
          for (let n = 0; n < 1000 && !BATCH.cancel; n++) {
            await bSleep(1500);
            const s = await bFrameCall(id, fid, "state");
            if (!s) throw new Error("ペインの状態を読めなくなりました(手順 " + (si + 1) + ")");
            if (s.phase === "done") { res.steps.push({ prompt: text, answer: s.answer || "" }); stepOk = true; break; }
            if (s.phase === "error") throw new Error("手順 " + (si + 1) + ": " + s.error);
          }
          if (!stepOk) { allOk = false; break; }
        }
        res.ok = allOk && !BATCH.cancel;
        res.answer = res.steps.length ? res.steps[res.steps.length - 1].answer : "";
        if (BATCH.cancel && !res.ok) { try { await bFrameCall(id, fid, "cancel"); } catch (_) {} res.note = "中断"; }
        if (res.ok) bLog("  完了");
      } catch (e) { res.note = String(e.message || e); bLog("  失敗: " + res.note); }
      if (res.ok && res.url) { try {
        const { cpwBatchRecent = [] } = await chrome.storage.local.get("cpwBatchRecent");
        const next = [{ title: batchTargetName(res.title), url: res.url, product: res.product }, ...cpwBatchRecent.filter((x) => x.url !== res.url)].slice(0, 40);
        await chrome.storage.local.set({ cpwBatchRecent: next });
      } catch (_) {} }
      // 更新系の可能性がある手順は、送った内容と回答を日時つきで記録する(実際に送った手順だけ)
      try {
        const done = (res.steps || []).length, ents = [];
        (res.texts || []).forEach((t, i) => {
          const hints = cpwMutationHints(t); if (!hints.length || i > done) return;
          ents.push({ at: new Date().toISOString(), trigger: (opts && opts.trigger) || "manual", schedule: (opts && opts.label) || "", product: res.product, book: res.targetName || res.title,
            prompt: String(t).slice(0, 2000), hints, ok: i < done, note: i < done ? "" : (res.note || ""), answer: i < done ? String(res.steps[i].answer || "").slice(0, 4000) : "" });
        });
        if (ents.length) { const { cpwActionLog = [] } = await chrome.storage.local.get("cpwActionLog"); await chrome.storage.local.set({ cpwActionLog: [...cpwActionLog, ...ents].slice(-300) }); }
      } catch (_) {}
      BATCH.results.push(res);
      if (!res.ok && stopOnError) { bLog("エラーのため止めました"); break; }
    }
    // 結果をまとめて Markdown で保存する
    if (BATCH.results.length) {
      const md = "# 一括実行の結果\n\n## プロンプト\n\n" + prompt + "\n\n" + BATCH.results.map((r) =>
        "---\n\n## " + r.title + "\n\n" + ((r.steps && r.steps.length > 1) ? r.steps.map((s, i) => "### 手順 " + (i + 1) + "\n\n**送信:** " + s.prompt + "\n\n" + s.answer + "\n").join("\n") : (r.ok ? r.answer : "")) + (r.ok ? "" : "\n(失敗: " + r.note + ")") + "\n").join("\n");
      const stamp = new Date().toISOString().slice(0, 16).replace(/[-:T]/g, "");
      chrome.downloads.download({ url: "data:text/markdown;charset=utf-8," + encodeURIComponent(md), filename: "copilot-batch-" + stamp + ".md", saveAs: false });
      bLog("結果を保存しました(ダウンロード)");
    }
  } finally {
    BATCH.running = false; BATCH.current = "";
    if (originalTab) { try { await chrome.tabs.update(originalTab.id, { active: true }); } catch (_) {} }
  }
}
chrome.runtime.onMessage.addListener((msg, sender, reply) => {
  if (!msg || sender.id !== chrome.runtime.id || !/^cpw-batch-/.test(msg.type || "")) return;
  if (msg.type === "cpw-batch-list") {
    const wanted = BATCH_PRODUCTS.includes(msg.product) ? msg.product : "all";
    chrome.tabs.query({}).then((tabs) => reply({ tabs: tabs.map((t) => ({ tab: t, product: cpwProductFromTab(t.url, t.title) }))
      .filter(({ tab: t, product }) => t.id !== (sender.tab && sender.tab.id) && t.url && BATCH_PRODUCTS.includes(product) && (wanted === "all" || product === wanted) && !/^chrome|^edge/.test(t.url))
      .map(({ tab: t, product }) => ({ id: t.id, title: t.title || t.url, url: t.url, product, productLabel: BATCH_LABEL[product], active: t.active })) }));
    return true;
  }
  if (msg.type === "cpw-batch-run") {
    if (globalThis.cpwFeatures && !globalThis.cpwFeatures.on("batch")) { reply({ ok: false, error: "一括実行はオフになっています（設定メニューの［機能］で変えられます）" }); return; }
    if (BATCH.running) { reply({ ok: false, error: "実行中です" }); return; }
    const label = String(msg.prompt || "").slice(0, 40);
    void runBatch(msg.targets || (msg.tabIds || []).map((tabId) => ({ tabId })), String(msg.prompt || ""), !!msg.stopOnError, Array.isArray(msg.images) ? msg.images : [], Array.isArray(msg.steps) ? msg.steps : null, msg.vars || {})
      .then(async () => {
        // 手動で始めた一括実行の完了を、ブラウザの通知で知らせる。スケジュール実行は、別の通知を出す
        const total = BATCH.results.length, okN = BATCH.results.filter((r) => r.ok).length, bad = total - okN;
        const cancelled = BATCH.cancel;
        bNotify("一括実行が" + (cancelled ? "中断されました" : "終わりました"),
          (total ? okN + "/" + total + " 件完了" + (bad ? "(失敗 " + bad + " 件)" : "") : "対象がありませんでした") + (total ? "。結果の Markdown をダウンロードしました。" : "。") + (label ? "\n" + label : ""));
      }).catch(() => {});
    reply({ ok: true }); return;
  }
  if (msg.type === "cpw-batch-cancel") { BATCH.cancel = true; reply({ ok: true }); return; }
  if (msg.type === "cpw-batch-status") { reply({ running: BATCH.running, index: BATCH.index, total: BATCH.total, current: BATCH.current + (BATCH.step ? "(手順 " + BATCH.step + ")" : ""), log: BATCH.log }); return; }
});

// ---- 同じ質問を、別々の新規 Copilot Chat と指定モデルで実行 ----
async function dualWaitReady(tabId) {
  for (let i = 0; i < 90; i++) {
    try { const t = await chrome.tabs.get(tabId); if (t.status === "complete") { const fid = await bPaneFrame(tabId); if (fid != null) return fid; } } catch (_) { break; }
    await bSleep(1000);
  }
  return null;
}
async function dualApplyExact(tabId, model) {
  // モデル選択ボタンを持つフレームだけへ厳密指定を送り、別フレームで黙って失敗しないようにする。
  const probes = await bAll(tabId, () => globalThis.__cpwModelDiag ? globalThis.__cpwModelDiag() : null);
  const targets = probes.filter((row) => row.result && row.result.switcher);
  for (const row of targets) { try { await chrome.tabs.sendMessage(tabId, { type: "copilot-model-apply-exact", model }, { frameId: row.frameId }); } catch (_) {} }
  if (!targets.length) { try { await chrome.tabs.sendMessage(tabId, { type: "copilot-model-apply-exact", model }); } catch (_) {} }
  const want = String(model && model.modelName || "").replace(/\s+/g, " ").trim().toLowerCase();
  const wantGroup = String(model && model.groupName || "").replace(/\s+/g, " ").trim().toLowerCase();
  const wantProvider = String(model && model.providerName || "").replace(/\s+/g, " ").trim().toLowerCase();
  for (let i = 0; i < 20; i++) {
    await bSleep(750);
    const rows = await bAll(tabId, () => globalThis.__cpwModelDiag ? globalThis.__cpwModelDiag() : null);
    for (const row of rows) {
      const d = row.result || {}, sw = d.switcher || {}, shown = ((sw.label || "") + " " + (sw.text || "")).replace(/\s+/g, " ").toLowerCase();
      const group = String(d.groupChoice || "").replace(/\s+/g, " ").trim().toLowerCase();
      const provider = String(d.providerChoice || "").replace(/\s+/g, " ").trim().toLowerCase();
      if (d.state === "selected" && want && shown.includes(want) && (!wantGroup || group === wantGroup) && (!wantProvider || provider === wantProvider)) {
        return { ok: true, observed: (sw.label || sw.text || model.modelName), observedGroup: d.groupChoice || "", observedProvider: d.providerChoice || "" };
      }
    }
  }
  return { ok: false, error: (wantGroup || wantProvider) ? "指定したグループ・提供元・モデルの組み合わせを選択済みと確認できませんでした" : "指定モデルを選択済みと確認できませんでした", requested: model && model.modelName };
}
async function dualCollectArtifacts(tabId, frameId, initial, expectsImage) {
  let artifacts = Array.isArray(initial) ? initial : [];
  let diagnostic = { stage: "not-checked", hidden: true, detectedImages: 0, embeddedImages: 0, unavailableImages: 0, progressPlaceholders: 0 };
  const deadline = Date.now() + (expectsImage ? 120000 : 8000);
  let unchanged = 0, lastSig = "";
  do {
    let fresh = null;
    try { fresh = await bFrameCall(tabId, frameId, "prepareArtifacts", { waitMs: expectsImage ? 4000 : 1000 }); } catch (_) {}
    if (Array.isArray(fresh)) artifacts = fresh;
    else if (fresh && Array.isArray(fresh.artifacts)) { artifacts = fresh.artifacts; diagnostic = { ...diagnostic, ...(fresh.diagnostic || {}) }; }
    const images = artifacts.filter((a) => a && a.kind === "image");
    const embedded = images.filter((a) => a.available !== false && /^data:image\//i.test(a.src || "")).length;
    diagnostic.detectedImages = Math.max(Number(diagnostic.detectedImages) || 0, images.length);
    diagnostic.embeddedImages = Math.max(Number(diagnostic.embeddedImages) || 0, embedded);
    diagnostic.progressPlaceholders = Math.max(Number(diagnostic.progressPlaceholders) || 0, Number(fresh?.diagnostic?.progressPlaceholders) || 0);
    diagnostic.unavailableImages = Math.max(0, diagnostic.detectedImages - diagnostic.embeddedImages);
    const files = artifacts.filter((a) => a && a.kind === "file");
    const fileBodies = files.filter((a) => a.available !== false && /^data:/i.test(a.data || "")).length;
    diagnostic.detectedFiles = Math.max(Number(diagnostic.detectedFiles) || 0, files.length);
    diagnostic.embeddedFiles = Math.max(Number(diagnostic.embeddedFiles) || 0, fileBodies);
    diagnostic.unavailableFiles = Math.max(0, diagnostic.detectedFiles - diagnostic.embeddedFiles);
    // 画像本体を取れても、同じ回答のファイル取得がまだ終わっていれば待つ。
    if (embedded && !diagnostic.unavailableFiles) { diagnostic.stage = "image-body-acquired"; break; }
    const sig = JSON.stringify(artifacts.map((a) => [a.kind, a.name, a.available, (a.src || "").slice(0, 32)]));
    unchanged = sig === lastSig ? unchanged + 1 : 0; lastSig = sig;
    if (!expectsImage && unchanged >= 1) break;
    // 実画像要素はあるのに本体だけ取得できない場合、2分間比較画面を塞がない。
    // 3回再試行後に取得段階を明示して元タブを残す。
    if (expectsImage && diagnostic.detectedImages && !diagnostic.progressPlaceholders && unchanged >= 3) break;
    await bSleep(1000);
  } while (Date.now() < deadline);
  if (expectsImage && diagnostic.stage !== "image-body-acquired") diagnostic.stage = diagnostic.progressPlaceholders ? "image-generation-still-processing" : (diagnostic.detectedImages ? "image-detected-body-unavailable" : "image-not-generated-after-automatic-wait");
  diagnostic.expectedImage = !!expectsImage;
  diagnostic.automatic = true;
  diagnostic.waitedWithoutUserActivation = true;
  const imageReady = !expectsImage || diagnostic.embeddedImages > 0;
  const fileReady = !diagnostic.detectedFiles || diagnostic.unavailableFiles === 0;
  diagnostic.closeSafe = imageReady && fileReady;
  diagnostic.recoveryReason = !imageReady ? "実画像の本体を取得できなかったため元タブを残しました" : (!fileReady ? "ファイル本体を取得できなかったため元タブを残しました" : "");
  return { artifacts, diagnostic };
}

const comparisonCharCount = (text) => [...String(text || "").replace(/\s/g, "")].length;

const COMPARISON_SOURCE_LINKS = "cpwComparisonSourceLinks";
const comparisonStore = () => chrome.storage.session || chrome.storage.local;
let comparisonLinkMutation = Promise.resolve();
async function comparisonLinks() {
  try { return (await comparisonStore().get({ [COMPARISON_SOURCE_LINKS]: {} }))[COMPARISON_SOURCE_LINKS] || {}; } catch (_) { return {}; }
}
function mutateComparisonLinks(change) {
  const run = comparisonLinkMutation.then(async () => {
    const links = await comparisonLinks();
    const next = await change({ ...links }) || links;
    try { await comparisonStore().set({ [COMPARISON_SOURCE_LINKS]: next }); } catch (_) {}
    return next;
  }, async () => {
    const links = await comparisonLinks();
    const next = await change({ ...links }) || links;
    try { await comparisonStore().set({ [COMPARISON_SOURCE_LINKS]: next }); } catch (_) {}
    return next;
  });
  comparisonLinkMutation = run.catch(() => {}); return run;
}
async function registerComparisonSource(sourceTabId, originTabId, side, runId) {
  if (!Number.isInteger(sourceTabId) || !Number.isInteger(originTabId)) return;
  const link = { originTabId, side: side === "B" ? "B" : "A", runId: String(runId || ""), createdAt: Date.now() };
  await mutateComparisonLinks((links) => { links[String(sourceTabId)] = link; return links; });
  try { await chrome.tabs.sendMessage(sourceTabId, { type: "cpw-comparison-source-link", originTabId, side: link.side }); } catch (_) {}
}
async function notifyDualSource(spec, state) {
  if (!Number.isInteger(Number(spec && spec.originTabId)) || !spec.runId) return;
  try { await chrome.tabs.sendMessage(Number(spec.originTabId), { type: "cpw-dual-source-state", runId: spec.runId, side: spec.side === "B" ? "B" : "A", ...state }); } catch (_) {}
}
async function dualOne(spec) {
  let tab;
  try { tab = await chrome.tabs.create({ url: spec.url || "https://m365.cloud.microsoft/chat", active: false }); }
  catch (e) {
    const error = "比較用タブを作成できませんでした: " + String(e && e.message || e);
    await notifyDualSource(spec, { state: "failed", error });
    return { ok: false, side: spec.side, error, sourceTabId: null, artifacts: [], artifactCapture: { stage: "tab-create-failed", automatic: true } };
  }
  const out = { tabId: tab.id, requestedModel: spec.model, answer: "", artifacts: [], sourceUrl: tab.url || "", sourceTabId: null, observedModel: "", error: "", metrics: null, sourceTabClosed: false };
  let keepSourceTab = false;
  let sentAt = 0, answerCompletedAt = 0, artifactsCompletedAt = 0;
  try {
    // タブを作成できた時点で呼び出し元へ通知する。モデル選択・回答・画像収集を待たない。
    out.sourceTabId = tab.id;
    await registerComparisonSource(tab.id, Number(spec.originTabId), spec.side, spec.runId);
    await notifyDualSource(spec, { state: "open", tabId: tab.id, url: tab.url || "" });
    const fid = await dualWaitReady(tab.id);
    if (fid == null) throw new Error("新規 Copilot Chat の入力欄を確認できませんでした");
    const applied = await dualApplyExact(tab.id, spec.model || {});
    if (!applied.ok) throw new Error(applied.error + "（" + (applied.requested || "モデル名なし") + "）");
    out.observedModel = applied.observed; out.observedGroup = applied.observedGroup || ""; out.observedProvider = applied.observedProvider || "";
    sentAt = Date.now();
    await bFrameCall(tab.id, fid, "start", { text: spec.question, images: spec.images || [] });
    for (let i = 0; i < 1000; i++) {
      await bSleep(1000); const st = await bFrameCall(tab.id, fid, "state");
      if (!st) throw new Error("新規チャットの状態を読み取れませんでした");
      if (st.phase === "done") {
        out.answer = st.answer || ""; out.artifacts = Array.isArray(st.artifacts) ? st.artifacts : [];
        answerCompletedAt = Date.now();
        out.metrics = { answerChars: comparisonCharCount(out.answer), sentAt, answerCompletedAt, artifactsCompletedAt: null,
          answerMs: sentAt ? answerCompletedAt - sentAt : null, totalMs: null, answerRange: "送信開始→回答本文完了", totalRange: "送信開始→画像・ファイル取得完了" };
        await notifyDualSource(spec, { state: "answer-complete", tabId: tab.id, answer: out.answer, artifacts: out.artifacts,
          metrics: out.metrics, observedModel: out.observedModel, observedGroup: out.observedGroup || "", observedProvider: out.observedProvider || "" });
        // 回答本文の完了後も、背面タブの最終回答を自動で表示範囲へ運び、遅延画像の
        // DOM 検出・本体取得を待つ。利用者による A/B の前面化や更新は前提にしない。
        const expectsImage = /画像|イラスト|写真|描(?:いて|画)|image|illustration|picture|photo|png|jpe?g/i.test(String(spec.question || "") + "\n" + out.answer);
        await notifyDualSource(spec, { state: "artifacts-processing", tabId: tab.id, answer: out.answer, artifacts: out.artifacts,
          artifactCapture: { stage: expectsImage ? "image-processing" : "artifact-processing", automatic: true } });
        const collected = await dualCollectArtifacts(tab.id, fid, out.artifacts, expectsImage);
        out.artifacts = collected.artifacts; out.artifactCapture = collected.diagnostic;
        artifactsCompletedAt = Date.now();
        out.metrics = { ...(out.metrics || {}), answerChars: comparisonCharCount(out.answer), sentAt, answerCompletedAt: answerCompletedAt || null, artifactsCompletedAt,
          answerMs: sentAt && answerCompletedAt ? answerCompletedAt - sentAt : null, totalMs: sentAt ? artifactsCompletedAt - sentAt : null,
          answerRange: "送信開始→回答本文完了", totalRange: "送信開始→画像・ファイル取得完了" };
        await notifyDualSource(spec, { state: "complete", tabId: tab.id, answer: out.answer, artifacts: out.artifacts, artifactCapture: out.artifactCapture,
          metrics: out.metrics, observedModel: out.observedModel, observedGroup: out.observedGroup || "", observedProvider: out.observedProvider || "" });
        out.ok = true; break;
      }
      if (st.phase === "error") throw new Error(st.error || "回答の取得に失敗しました");
    }
    if (!out.ok) throw new Error("15分以内に回答が完了しませんでした");
    try { const live = await chrome.tabs.get(tab.id); out.sourceUrl = live.url || out.sourceUrl; } catch (_) {}
    // 本文と必要な成果物を取り込めたときだけ、この実行で作った A/B タブを閉じる。
    // 取得に失敗したタブは唯一の復旧経路なので残し、比較画面へ理由を返す。
    keepSourceTab = !(out.artifactCapture && out.artifactCapture.closeSafe === true);
    out.sourceTabId = keepSourceTab ? tab.id : null;
    out.recoveryReason = keepSourceTab ? (out.artifactCapture?.recoveryReason || "必要な結果を取得できなかったため元タブを残しました") : "";
  } catch (e) { out.ok = false; out.error = String(e && e.message || e); }
  finally {
    if (!keepSourceTab) {
      try { await chrome.tabs.remove(tab.id); out.sourceTabClosed = !!out.ok; }
      catch (_) {
        if (out.ok) { out.sourceTabId = tab.id; out.recoveryReason = "必要な結果は取得しましたが、比較用タブの自動終了に失敗したため元タブを残しました"; }
      }
      if (!out.ok) await notifyDualSource(spec, { state: "failed", tabId: tab.id, error: out.error || "比較用タブの処理を完了できませんでした" });
    }
  }
  return out;
}
async function fetchWithTimeout(url, options, timeoutMs) {
  const ctrl = new AbortController(), timer = setTimeout(() => ctrl.abort(), Math.max(1000, Number(timeoutMs) || 12000));
  try { return await fetch(url, { ...(options || {}), signal: ctrl.signal }); }
  finally { clearTimeout(timer); }
}
async function imageDataForComparison(url) {
  const u = new URL(String(url || ""));
  if (!/^https?:$/i.test(u.protocol)) throw new Error("unsupported image URL");
  const r = await fetchWithTimeout(u.href, { credentials: "include", cache: "no-store" }, 12000);
  if (!r.ok) throw new Error("HTTP " + r.status);
  const b = await r.blob(), type = String(b.type || "").toLowerCase();
  if (!type.startsWith("image/")) throw new Error("not an image");
  if (b.size > 20 * 1024 * 1024) throw new Error("image is too large");
  const bytes = new Uint8Array(await b.arrayBuffer()); let binary = "";
  for (let i = 0; i < bytes.length; i += 0x8000) binary += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return `data:${type};base64,${btoa(binary)}`;
}
async function fileDataForComparison(url) {
  const u = new URL(String(url || ""));
  if (!/^https?:$/i.test(u.protocol)) throw new Error("unsupported file URL");
  const r = await fetchWithTimeout(u.href, { credentials: "include", cache: "no-store" }, 12000);
  if (!r.ok) throw new Error("HTTP " + r.status);
  const b = await r.blob();
  if (b.size > 25 * 1024 * 1024) throw new Error("file is too large to embed");
  const bytes = new Uint8Array(await b.arrayBuffer()); let binary = "";
  for (let i = 0; i < bytes.length; i += 0x8000) binary += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  const type = String(b.type || "application/octet-stream").split(";")[0] || "application/octet-stream";
  return { data: `data:${type};base64,${btoa(binary)}`, type, size: b.size };
}
function safeDownloadName(name) {
  const clean = String(name || "artifact").replace(/[\\/:*?"<>|\u0000-\u001f]/g, "_").replace(/[. ]+$/, "").slice(0, 180);
  return clean || "artifact";
}
chrome.runtime.onMessage.addListener((msg, sender, reply) => {
  if (msg && sender.id === chrome.runtime.id && msg.type === "cpw-image-data") {
    void imageDataForComparison(msg.url).then((data) => reply({ ok: true, data })).catch((e) => reply({ ok: false, error: String(e && e.message || e) }));
    return true;
  }
  if (msg && sender.id === chrome.runtime.id && msg.type === "cpw-file-data") {
    void fileDataForComparison(msg.url).then((result) => reply({ ok: true, ...result })).catch((e) => reply({ ok: false, error: String(e && e.message || e) }));
    return true;
  }
  if (msg && sender.id === chrome.runtime.id && msg.type === "cpw-artifact-download") {
    const url = String(msg.url || ""), filename = safeDownloadName(msg.filename);
    if (!/^(?:https?:|data:)/i.test(url)) { reply({ ok: false, error: "ダウンロード元を確認できません" }); return; }
    chrome.downloads.download({ url, filename, saveAs: false, conflictAction: "uniquify" }, (id) => {
      const err = chrome.runtime.lastError; reply(err || id == null ? { ok: false, error: err?.message || "ダウンロードを開始できませんでした" } : { ok: true, downloadId: id, filename });
    });
    return true;
  }
  if (msg && sender.id === chrome.runtime.id && msg.type === "cpw-activate-tab") {
    const id = Number(msg.tabId);
    if (!Number.isInteger(id)) { reply({ ok: false, error: "元のチャットを特定できません" }); return; }
    void chrome.tabs.get(id).then(async (t) => { await chrome.windows.update(t.windowId, { focused: true }); await chrome.tabs.update(id, { active: true }); reply({ ok: true }); })
      .catch((e) => reply({ ok: false, error: String(e && e.message || e) }));
    return true;
  }
  if (msg && sender.id === chrome.runtime.id && msg.type === "cpw-close-source-tab") {
    const id = Number(msg.tabId);
    if (!Number.isInteger(id)) { reply({ ok: false, error: "元のチャットを特定できません" }); return; }
    // 比較の呼び出し元自身は閉じない。指定された A/B の元タブ ID だけを対象にする。
    if (sender.tab && sender.tab.id === id) { reply({ ok: false, error: "比較画面自身は閉じません" }); return; }
    void chrome.tabs.get(id).then(() => chrome.tabs.remove(id)).then(() => reply({ ok: true, closedTabId: id }))
      .catch(() => reply({ ok: true, closedTabId: id, alreadyClosed: true }));
    return true;
  }
  if (msg && sender.id === chrome.runtime.id && msg.type === "cpw-tab-status") {
    const id = Number(msg.tabId);
    if (!Number.isInteger(id)) { reply({ ok: false, open: false }); return; }
    void chrome.tabs.get(id).then(() => reply({ ok: true, open: true })).catch(() => reply({ ok: true, open: false }));
    return true;
  }
  if (msg && sender.id === chrome.runtime.id && msg.type === "cpw-comparison-source-link-get" && sender.tab) {
    void comparisonLinks().then((links) => { const link = links[String(sender.tab.id)] || null; reply({ ok: true, linked: !!link, ...(link || {}) }); }).catch(() => reply({ ok: true, linked: false }));
    return true;
  }
  if (msg && sender.id === chrome.runtime.id && msg.type === "cpw-return-comparison" && sender.tab) {
    void comparisonLinks().then(async (links) => {
      const link = links[String(sender.tab.id)];
      if (!link || !Number.isInteger(Number(link.originTabId))) { reply({ ok: false, open: false, error: "このタブに紐づく比較画面が見つかりません" }); return; }
      try { const t = await chrome.tabs.get(Number(link.originTabId)); await chrome.windows.update(t.windowId, { focused: true }); await chrome.tabs.update(t.id, { active: true }); reply({ ok: true, open: true }); }
      catch (_) { reply({ ok: false, open: false, error: "呼び出し元の比較画面は閉じられています" }); }
    }).catch(() => reply({ ok: false, open: false, error: "呼び出し元の比較画面を確認できません" }));
    return true;
  }
  if (msg && sender.id === chrome.runtime.id && msg.type === "cpw-model-catalog" && sender.tab) {
    void bAll(sender.tab.id, () => globalThis.__cpwModelCatalog ? globalThis.__cpwModelCatalog() : null).then((rows) => {
      const ok = rows.map((row) => ({ frameId: row.frameId, ...(row.result || {}) })).filter((x) => x.ok && Array.isArray(x.models) && x.models.length);
      if (!ok.length) {
        const errors = rows.map((row) => row.result && row.result.error).filter(Boolean);
        reply({ ok: false, error: errors[0] || "元の Copilot Chat のモデル選択画面から候補を取得できませんでした。", models: [] });
        return;
      }
      const seen = new Set(), models = [];
      for (const hit of ok) for (const model of hit.models) {
        const key = String(model.groupName || "") + "\n" + String(model.providerName || "") + "\n" + String(model.modelName || "");
        if (!seen.has(key)) { seen.add(key); models.push({ groupName: String(model.groupName || ""), providerName: String(model.providerName || ""), modelName: String(model.modelName || "") }); }
      }
      reply({ ok: true, models, selected: ok[0].selected || "", source: "copilot-model-menu" });
    }).catch((e) => reply({ ok: false, error: String(e && e.message || e), models: [] }));
    return true;
  }
  if (!msg || sender.id !== chrome.runtime.id || msg.type !== "cpw-dual-run") return;
  const q = String(msg.question || "").trim(), models = Array.isArray(msg.models) ? msg.models.slice(0, 2) : [], runId = String(msg.runId || "");
  if (!q || models.length !== 2) { reply({ ok: false, error: "質問と2つのモデルを指定してください" }); return; }
  const original = sender.tab && sender.tab.id;
  Promise.all(models.map((model, i) => dualOne({ question: q, model, images: Array.isArray(msg.images) ? msg.images : [], url: msg.url, originTabId: original, side: i ? "B" : "A", runId })))
    .then((results) => reply({ ok: results.every((x) => x.ok), runId, results }))
    .catch((e) => reply({ ok: false, error: String(e && e.message || e) }));
  return true;
});
try {
  chrome.tabs.onRemoved.addListener((tabId) => {
    void comparisonLinks().then(async (snapshot) => {
      const link = snapshot[String(tabId)]; if (!link) return;
      await mutateComparisonLinks((links) => { delete links[String(tabId)]; return links; });
      if (Number.isInteger(Number(link.originTabId)) && link.runId) {
        try { await chrome.tabs.sendMessage(Number(link.originTabId), { type: "cpw-dual-source-state", runId: link.runId, side: link.side, state: "closed", tabId }); } catch (_) {}
      }
    });
  });
} catch (_) {}

// ---- スケジュール実行(chrome.alarms)。保存先は cpwSchedules。ブラウザが開いている間だけ動く ----
const SCHED_LATE_MS = 30 * 60 * 1000;
const schedSig = (s) => [s.repeat, s.time, s.date, s.setName, (s.dows || []).join(","), s.dom || ""].join("|");
function nextRun(s, from) {
  const m = /^(\d{1,2}):(\d{2})$/.exec(String(s.time || ""));
  if (!m) return null;
  if (s.repeat === "once") { const d = new Date(s.date + "T" + String(s.time).padStart(5, "0") + ":00"); return isNaN(d) || d.getTime() <= from ? null : d.getTime(); }
  const dows = Array.isArray(s.dows) ? s.dows : [];
  const base = new Date(from);
  for (let add = 0; add < 400; add++) {
    const d = new Date(base.getFullYear(), base.getMonth(), base.getDate() + add, Number(m[1]), Number(m[2]), 0, 0);
    if (d.getTime() <= from + 1000) continue;
    if (s.repeat === "weekdays" && (d.getDay() === 0 || d.getDay() === 6)) continue;
    if (s.repeat === "weekly" && !dows.includes(d.getDay())) continue;
    if (s.repeat === "monthly") {
      const last = new Date(d.getFullYear(), d.getMonth() + 1, 0).getDate();
      // 「月末」、または、その月にない日(29〜31日など)は、その月の最終日に実行する
      const want = s.dom === "last" ? last : Math.min(Number(s.dom) || 1, last);
      if (d.getDate() !== want) continue;
    }
    return d.getTime();
  }
  return null;
}
// 機能のオン・オフ（feature-flags.js）。読み込み前は保存値を待ってから判定する
const featureOn = async (id) => { try { if (!globalThis.cpwFeatures) return true; await globalThis.cpwFeatures.ready; return globalThis.cpwFeatures.on(id); } catch (_) { return true; } };
async function syncAlarms() {
  for (const a of await chrome.alarms.getAll()) if (a.name.startsWith("cpw-sched-")) await chrome.alarms.clear(a.name);
  // スケジュールをオフにしたときは、予約を1つも登録しない（保存済みの予約は消さない）
  if (!(await featureOn("schedule"))) return;
  const { cpwSchedules = [] } = await chrome.storage.local.get("cpwSchedules");
  const now = Date.now(); let changed = false;
  for (const s of cpwSchedules) {
    if (!s.enabled) continue;
    if (s.nextSig !== schedSig(s) || !s.next) { s.next = nextRun(s, now); s.nextSig = schedSig(s); changed = true; if (!s.next) { s.enabled = false; s.lastResult = "予定の時刻を過ぎているため、無効にしました"; continue; } }
    else if (s.next < now - SCHED_LATE_MS) {
      // ブラウザが閉じていたなどで、予定の時刻から30分以上過ぎた分は、実行せずに見送る
      s.lastRun = new Date().toISOString(); s.lastResult = "見送り(予定の時刻から30分以上過ぎていました)";
      s.next = s.repeat === "once" ? null : nextRun(s, now); changed = true;
      if (!s.next) { s.enabled = false; continue; }
    }
    chrome.alarms.create("cpw-sched-" + s.id, { when: Math.max(s.next, now + 1000) });
  }
  if (changed) await chrome.storage.local.set({ cpwSchedules });
}
async function schedFinish(id, result, opts) {
  const { cpwSchedules = [] } = await chrome.storage.local.get("cpwSchedules");
  const s = cpwSchedules.find((x) => x.id === id); if (!s) return;
  s.lastRun = new Date().toISOString(); s.lastResult = result;
  if (opts && opts.keepNext) { /* 手動の「今すぐ試す」は次回の予定を変えない */ }
  else if (opts && opts.postpone) s.next = Date.now() + 5 * 60 * 1000;
  else if (s.repeat === "once") { s.enabled = false; s.next = null; }
  else s.next = nextRun(s, Date.now() + 61000);
  s.nextSig = schedSig(s);
  await chrome.storage.local.set({ cpwSchedules });
}
function bNotify(title, message, options) {
  try {
    const spec = { type: "basic", iconUrl: "icons/icon128.png", title, message, requireInteraction: !!(options && options.requireInteraction), priority: options && options.priority != null ? options.priority : 0 };
    if (options && options.id) chrome.notifications.create(options.id, spec); else chrome.notifications.create(spec);
  } catch (_) {}
}
async function runSchedule(id, manual) {
  if (!(await featureOn("schedule"))) return { ok: false, error: "スケジュールはオフになっています（設定メニューの［機能］で変えられます）" };
  const v = await chrome.storage.local.get(["cpwSchedules", "cpwBatchSets", "cpwChains", "cpwChainVars"]);
  const s = (v.cpwSchedules || []).find((x) => x.id === id);
  if (!s || (!s.enabled && !manual)) return { ok: false, error: "スケジュールが見つかりません" };
  const keep = manual ? { keepNext: true } : null;
  if (BATCH.running) { if (manual) return { ok: false, error: "別の一括実行が動いています" }; await schedFinish(id, "別の実行が動いていたため、5分後に再試行します", { postpone: true }); return { ok: false }; }
  const set = (v.cpwBatchSets || []).find((x) => x.name === s.setName);
  if (!set) { await schedFinish(id, "失敗: セットが見つかりません", keep); return { ok: false, error: "セットが見つかりません" }; }
  const chains = v.cpwChains || [];
  const ch = set.mode === "chain" ? (chains.find((c) => c.name === set.chainName) || chains.find((c) => c.id === set.chainId)) : null;
  if (set.mode === "chain" && !ch) { await schedFinish(id, "失敗: チェーン「" + (set.chainName || "") + "」が見つかりません", keep); return { ok: false, error: "チェーンが見つかりません" }; }
  const steps = ch ? ch.steps.map((t, i) => ({ text: t, images: (ch.images && ch.images[i]) || [] })) : null;
  const texts = ch ? ch.steps : [set.prompt || ""];
  const vars = {}; const last = ch ? ((v.cpwChainVars || {})[ch.id] || {}) : {};
  const need = ch ? [...new Set(ch.steps.join("\n").match(/\{\{\s*[^{}]+?\s*\}\}/g) || [])].map((x) => x.replace(/^\{\{\s*|\s*\}\}$/g, "")).filter((x) => x !== "ブック名" && x !== "対象名") : [];
  for (const k of need) { if (!(k in last)) { await schedFinish(id, "失敗: 変数「" + k + "」が未入力です(一括実行で一度入力してください)", keep); return { ok: false, error: "変数が未入力です" }; } vars[k] = last[k]; }
  if (!s.allowWrite && texts.some((t) => cpwMutationHints(t).length)) {
    await schedFinish(id, "止めました(更新系の可能性がある手順を含み、自動実行が許可されていません)", keep);
    bNotify("Copilot Chat Toolkit", "「" + (s.name || s.setName) + "」は、更新系の可能性がある手順を含むため、自動実行を止めました。");
    return { ok: false, error: "更新系を含むため、自動実行が許可されていません" };
  }
  const tabs = await chrome.tabs.query({});
  const baseOf = (u) => String(u || "").split("#")[0];
  const targets = (set.items || []).map((it) => { const product = batchProduct(it); const t = tabs.find((x) => baseOf(x.url) === baseOf(it.url)); return t ? { tabId: t.id, product } : { url: it.url, title: it.title, product }; });
  void (async () => {
    await runBatch(targets, set.prompt || "", false, ch ? [] : (set.images || []), steps, vars, { trigger: "schedule", label: s.name || s.setName });
    const okN = BATCH.results.filter((r) => r.ok).length, total = BATCH.results.length;
    await schedFinish(id, okN + "/" + total + " 件完了", keep);
    bNotify("Copilot Chat Toolkit", "「" + (s.name || s.setName) + "」を実行しました(" + okN + "/" + total + " 件完了)。結果は Markdown でダウンロードしました。");
  })();
  return { ok: true };
}
chrome.alarms.onAlarm.addListener((a) => { if (a.name.startsWith("cpw-sched-")) void runSchedule(a.name.slice(10), false); });
chrome.storage.onChanged.addListener((ch, area) => { if (area === "local" && ch.cpwSchedules) void syncAlarms().catch(console.error); });
chrome.runtime.onInstalled.addListener(() => { void syncAlarms().catch(console.error); });
chrome.runtime.onStartup.addListener(() => { void syncAlarms().catch(console.error); });
// 機能のオン・オフが変わったら、予約を登録し直す（オフ→すべて外す／オン→保存済みの予約を戻す）
try { if (globalThis.cpwFeatures) globalThis.cpwFeatures.subscribe((now, prev) => { if (!prev || now.schedule !== prev.schedule) void syncAlarms().catch(console.error); }); } catch (_) {}
chrome.runtime.onMessage.addListener((msg, sender, reply) => {
  if (!msg || msg.type !== "cpw-batch-sched-now" || sender.id !== chrome.runtime.id) return;
  void runSchedule(String(msg.id || ""), true).then(reply).catch((e) => reply({ ok: false, error: String(e.message || e) }));
  return true;
});

// 順番待ち・チェーンの完了通知(画面側から依頼される)。許可するのは、この拡張機能の画面だけ
chrome.runtime.onMessage.addListener((msg, sender) => {
  if (!msg || msg.type !== "cpw-notify" || sender.id !== chrome.runtime.id || !sender.tab) return;
  bNotify(String(msg.title || "Copilot Chat Toolkit").slice(0, 80), String(msg.message || "").slice(0, 200));
});

// 確認カードを人が操作する必要がある間だけ、消えないブラウザー通知を出す。
// Copilot Chat のネイティブな「タスク」へは非公開 DOM/API を使って書き込まず、
// 通知クリックで元のタブとフレームへ安全に戻す。
const approvalNotifications = new Map();
const approvalNotificationId = (sender, detail) => {
  const key = String(detail && detail.key || "approval").replace(/[^a-z0-9_-]/gi, "").slice(0, 80);
  return "cpw-approval-" + sender.tab.id + "-" + (sender.frameId || 0) + "-" + key;
};
chrome.runtime.onMessage.addListener((msg, sender, reply) => {
  if (!msg || msg.type !== "cpw-approval-waiting" || sender.id !== chrome.runtime.id || !sender.tab) return;
  const id = approvalNotificationId(sender, msg.detail);
  if (msg.state === "start") {
    const existed = approvalNotifications.has(id);
    approvalNotifications.set(id, { tabId: sender.tab.id, windowId: sender.tab.windowId, frameId: sender.frameId || 0 });
    if (!existed) bNotify(String(msg.detail && msg.detail.title || "Copilot が承認を待っています").slice(0, 80), String(msg.detail && msg.detail.message || "確認カードで操作を選んでください。").slice(0, 200), { id, requireInteraction: true, priority: 2 });
  } else {
    if (approvalNotifications.has(id)) { approvalNotifications.delete(id); try { chrome.notifications.clear(id); } catch (_) {} }
  }
  if (reply) reply({ ok: true });
});
if (chrome.notifications.onClicked) chrome.notifications.onClicked.addListener(async (id) => {
  const target = approvalNotifications.get(id); if (!target) return;
  try { await chrome.windows.update(target.windowId, { focused: true }); await chrome.tabs.update(target.tabId, { active: true }); await chrome.tabs.sendMessage(target.tabId, { type: "cpw-focus-approval" }, { frameId: target.frameId }); } catch (_) {}
});
