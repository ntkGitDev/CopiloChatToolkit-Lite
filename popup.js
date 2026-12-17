const $ = (id) => document.getElementById(id);
let st = null, tabProduct = null, view = "common";
$('openOverview')?.addEventListener('click', () => chrome.tabs.create({ url: chrome.runtime.getURL('documentation.html?doc=overview') }));
$('openChangelog')?.addEventListener('click', () => chrome.tabs.create({ url: chrome.runtime.getURL('documentation.html?doc=changelog') }));
$('openSpec')?.addEventListener('click', () => chrome.tabs.create({ url: chrome.runtime.getURL('documentation.html?doc=spec') }));
function render() {
  const tabs = $("tabs");
  tabs.textContent = "";
  const sel = document.createElement("select");
  sel.id = "viewSelect"; sel.setAttribute("aria-label", "設定する製品");
  for (const k of ["common", ...CPW_PRODUCTS]) {
    const o = document.createElement("option");
    o.value = k;
    o.textContent = CPW_LABEL[k] + (k === tabProduct ? "  ●今開いている画面" : "");
    o.selected = k === view;
    sel.appendChild(o);
  }
  sel.addEventListener("change", () => { view = sel.value; render(); });
  tabs.appendChild(sel);
  const isProd = view !== "common";
  $("commonSections").hidden = isProd;
  $("scopeBox").hidden = !isProd;
  $("scopeBox").style.display = isProd ? "" : "none";
  $("commonNote").style.display = isProd ? "none" : "";
  let values = st.common, editable = true;
  if (isProd) {
    $("ownLabel").textContent = CPW_LABEL[view];
    const useCommon = st[view].useCommon;
    document.querySelector(`input[name=scope][value=${useCommon ? "common" : "own"}]`).checked = true;
    values = useCommon ? st.common : st[view];
    editable = !useCommon;
  }
  $("fields").disabled = !editable;
  // 会話の便利機能はすべての画面で共通の設定なので、「共通」のタブでだけ変えられるようにする
  $("toolsFields").disabled = false;
  document.querySelectorAll("input[name=enterMode]").forEach(r => { r.disabled = isProd; });
  $("toolsNote").style.display = isProd ? "" : "none";
  const chat = view === "chat";
  $("wideLabel").textContent = chat ? "会話の表示幅を変える" : "Copilot を画面いっぱいに広げる";
  $("pctNote").textContent = chat
    ? "チャット画面の会話の部分（左のメニューを除いた幅）に対する割合です。画面上で左右の端をドラッグしても変えられます。"
    : "50% なら左右の余白が 25% ずつになります。画面上で左右の端をドラッグしても変えられます。";
  // SharePoint・OneDrive の Copilot は、「…」のメニューの中のチャット履歴の幅を変える
  $("drawerRow").style.display = chat ? "none" : "";
  $("wideBox").style.display = chat ? "" : "none";
  $("modeRow").style.display = chat ? "none" : "";
  const mode = !values.wide ? "off" : (values.paneMode === "half" ? "half" : "full");
  document.querySelectorAll("input[name=paneMode]").forEach((r) => { r.checked = r.value === mode; });
  const half = !chat && mode === "half";
  $("wide").checked = values.wide;
  const slider0 = $("widthPct");
  slider0.min = half ? 25 : 20; slider0.max = half ? 90 : 100;
  const shownPct = half ? (values.panePct || 50) : values.widthPct;
  slider0.value = shownPct; $("pctv").textContent = shownPct;
  // Width controls are editable only when width mode is enabled and this scope is editable.
  const widthEnabled = editable && !!values.wide;
  const slider = $("widthPct");
  slider.disabled = !widthEnabled;
  const widthRow = slider.closest(".row");
  if (widthRow) {
    const label = widthRow.firstChild;
    if (label && label.nodeType === 3) label.nodeValue = half ? "Copilot の幅（画面に対する割合）：" : (chat ? "拡張表示時の会話幅：" : "会話の幅（画面いっぱいに広げたとき）：");
    widthRow.style.opacity = widthEnabled ? "1" : "0.5";
  }
  if (half && editable) $("pctNote").textContent = "50% なら画面の右半分が Copilot になります。画面上で Copilot の左端をドラッグしても変えられます。";
  if (!editable) {
    $("pctNote").textContent = "\u5171\u901a\u306e\u8a2d\u5b9a\u3092\u4f7f\u7528\u4e2d\u3067\u3059\u3002\u5e45\u3092\u5909\u3048\u308b\u3068\u304d\u306f\u300c\u5171\u901a\u300d\u30bf\u30d6\u3067\u64cd\u4f5c\u3057\u3066\u304f\u3060\u3055\u3044\u3002";
  } else if (!values.wide) {
    $("pctNote").textContent = "\u5e45\u5909\u66f4\u3092 ON \u306b\u3059\u308b\u3068\u8abf\u6574\u3067\u304d\u307e\u3059\u3002\u4fdd\u5b58\u6e08\u307f\u306e\u5272\u5408\u306f\u305d\u306e\u307e\u307e\u6b8b\u308a\u307e\u3059\u3002";
  }

  document.querySelector(`input[name=enterMode][value=${st.common.enterNewline ? "newline" : "send"}]`).checked = true;
  $("dwv").textContent = values.drawerW ? values.drawerW + "px" : (view === "sharepoint" ? "標準（Copilot 既定）" : "標準");
}
async function save(patch) {
  Object.assign(view === "common" ? st.common : st[view], patch);
  await chrome.storage.sync.set({ cpwSettings: st });
  render();
}

// 「画面の半分」「画面いっぱい」：幅変更を ON にして、その幅にする
document.querySelectorAll("input[name=paneMode]").forEach((r) => r.addEventListener("change", (e) => {
  const v = e.target.value;
  save(v === "off" ? { wide: false } : { wide: true, paneMode: v });
}));
chrome.storage.onChanged.addListener((changes,area) => {
});
(async () => {
  st = await cpwLoad();
  const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
  tabProduct = tab ? cpwProductFromTab(tab.url || "", tab.title || "") : null;
  view = tabProduct || "common";
  const { customSelector = "" } = await chrome.storage.sync.get({ customSelector: "" });
  $("customSelector").value = customSelector;
  render();
})();
document.querySelectorAll("input[name=scope]").forEach((r) => r.addEventListener("change", async (e) => {
  const own = e.target.value === "own";
  if (own) Object.assign(st[view], { ...st.common });
  st[view].useCommon = !own;
  await chrome.storage.sync.set({ cpwSettings: st });
  render();
}));
$("wide").addEventListener("change", (e) => save({ wide: e.target.checked }));
$("widthPct").addEventListener("input", (e) => { $("pctv").textContent = e.target.value; });
$("widthPct").addEventListener("change", (e) => {
  const cur = view === "common" ? st.common : st[view];
  const half = view !== "chat" && cur.paneMode === "half";
  save(half ? { panePct: Number(e.target.value) } : { widthPct: Number(e.target.value) });
});
document.querySelectorAll("input[name=enterMode]").forEach((r) => r.addEventListener("change", (e) => {
  const nl = e.target.value === "newline";
  if (view !== "common") return;
  Object.assign(st.common, { enterNewline: nl, ctrlEnterSend: nl });
  chrome.storage.sync.set({ cpwSettings: st }).then(render);
}));
$("resetDrawer").addEventListener("click", () => save({ drawerW: null }));
$("customSelector").addEventListener("change", (e) => chrome.storage.sync.set({ customSelector: e.target.value.trim() }));
async function cpwDiagProbe(tabId) {
  const res = await chrome.scripting.executeScript({
    target: { tabId, allFrames: true },
    func: () => {
      const mainLoaded = typeof window.__cpwDiag === "function";
      const build = typeof window.CPW_BUILD_NAME === "string" ? window.CPW_BUILD_NAME : "Lite_AutoApprFold_204f4f6_20261218";
      return {
        ...(mainLoaded ? window.__cpwDiag() : { href: String(location.href).slice(0, 240), title: String(document.title || "").slice(0, 80), note: "main content diagnostic not registered" }),
        build,
        contentScript: { mainLoaded, settingsLoaded: typeof window.cpwTeamsDiagnostic === "function", chatPageLoaded: typeof window.__cpwChatPageDiag === "function", toolsLoaded: typeof window.__cpwToolsDiag === "function" },
        teams: typeof window.cpwTeamsDiagnostic === "function" ? window.cpwTeamsDiagnostic() : null,
        chatPage: window.__cpwChatPageDiag ? window.__cpwChatPageDiag() : null,
        tools: window.__cpwToolsDiag ? window.__cpwToolsDiag() : null,
        model: window.__cpwModelDiag ? window.__cpwModelDiag() : null,
        look: window.__cpwLookDiag ? window.__cpwLookDiag() : null,
        workflow: window.__cpwWorkflowDiag ? window.__cpwWorkflowDiag() : null
      };
    }
  });
  return res.map((r) => ({ frameId: r.frameId, ...r.result }));
}
const CPW_DIAG_MAX_CHARS = 30000;
const CPW_LOGIN_FRAME_RE = /(?:^|\/\/)(?:login\.live\.com|login\.microsoftonline\.com)(?:\/|$)|TokenFactoryIframe/i;
const cpwDiagString = (v, n = 180) => {
  const s = String(v == null ? "" : v).replace(/\s+/g, " ").trim();
  if (/^data:[^,]+,/i.test(s)) return `[data omitted: ${s.length} chars]`;
  return s.length > n ? s.slice(0, n) + `…[${s.length}]` : s;
};
function cpwThemeLogChanged(row) {
  if (!row || typeof row !== "object") return false;
  if (row.dark && row.dark.before !== row.dark.after) return true;
  try {
    if (JSON.stringify(row.backgrounds && row.backgrounds.before) !== JSON.stringify(row.backgrounds && row.backgrounds.after)) return true;
    if (JSON.stringify(row.style && row.style.before) !== JSON.stringify(row.style && row.style.after)) return true;
  } catch (_) { return true; }
  return false;
}
function cpwCompactDiagnosticValue(value, key = "", depth = 0) {
  if (value == null || typeof value === "number" || typeof value === "boolean") return value;
  if (typeof value === "string") return cpwDiagString(value, /^(?:href|tabUrl|src)$/.test(key) ? 240 : 160);
  if (depth > 8) return Array.isArray(value) ? [] : { summary: "depth omitted" };
  if (Array.isArray(value)) {
    let rows = value;
    if (key === "themeLog") rows = rows.filter(cpwThemeLogChanged).slice(-8);
    else {
      const limit = ({ modelLog: 4, storedCards: 8, cards: 8, stepSamples: 2, probes: 5, rejected: 6, timings: 6, candidates: 8, iframes: 10, entries: 8 }[key] || 12);
      rows = rows.slice(0, limit);
    }
    return rows.map((x) => cpwCompactDiagnosticValue(x, key === "themeLog" ? "themeLogEntry" : key, depth + 1));
  }
  const out = {};
  for (const [k, v] of Object.entries(value)) out[k] = cpwCompactDiagnosticValue(v, k, depth + 1);
  return out;
}
function cpwFrameHasSignal(frame) {
  return !!(frame && (cpwRequiredFrame(frame) || frame.error || frame.note !== "main content diagnostic not registered" && (
    frame.spoFrame || frame.oneNoteWide || frame.pane || frame.drawer || frame.historyOrganizer?.oneNoteNative || frame.chatPage?.active || frame.chatPage?.composer ||
    frame.tools?.active || frame.tools?.composer || frame.model?.switcher || frame.model?.candidates?.length || frame.look?.target || frame.workflow?.panel)));
}
function cpwRequiredFrame(frame) {
  const href = String(frame?.href || "");
  return !!(frame && (frame.frameId === 0 || /m365copilotapp\.svc\.cloud\.microsoft/i.test(href)
    || frame.contentScript?.mainLoaded === false || frame.note === "main content diagnostic not registered" || frame.recovery));
}
function cpwCompactFrame(frame) {
  const raw = { ...frame };
  const label = [raw.href, raw.title, raw.name, raw.label].filter(Boolean).join(" ");
  if (CPW_LOGIN_FRAME_RE.test(label) && !raw.model?.switcher && !raw.model?.candidates?.length) return null;
  if (Array.isArray(raw.iframes)) raw.iframes = raw.iframes.filter((x) => !CPW_LOGIN_FRAME_RE.test([x?.src, x?.title, x?.name, x?.label].filter(Boolean).join(" ")));
  if (Object.prototype.hasOwnProperty.call(raw, "modelLog")) raw.modelLog = [];
  return cpwCompactDiagnosticValue(raw, "frame");
}
function cpwSlimFrame(f) {
  if (!f) return null;
  const tools = f.tools && { version: f.tools.version, active: f.tools.active, chatPage: f.tools.chatPage, officePane: f.tools.officePane, spoPane: f.tools.spoPane,
    composerOnly: f.tools.composerOnly, composer: f.tools.composer, queue: f.tools.queue, spoPins: f.tools.spoPins,
    workCards: f.tools.workCards && { active: f.tools.workCards.active, measured: f.tools.workCards.measured, unmeasured: f.tools.workCards.unmeasured, totalMs: f.tools.workCards.totalMs,
      storedCards: (f.tools.workCards.storedCards || []).slice(-3) }, extras: f.tools.extras };
  const look = f.look && { version: f.look.version, look: f.look.look, applied: f.look.applied, dark: f.look.dark, darkBy: f.look.darkBy, hostDark: f.look.hostDark,
    target: f.look.target, surface: f.look.surface, product: f.look.product, themeLog: (f.look.themeLog || []).slice(-4), themeLogStats: f.look.themeLogStats,
    templates: f.look.templates && { scanned: f.look.templates.scanned, matched: f.look.templates.matched, rejected: f.look.templates.rejected, probes: (f.look.templates.probes || []).slice(0, 2), painted: f.look.templates.painted } };
  return cpwCompactDiagnosticValue({ frameId: f.frameId, version: f.version, build: f.build, href: f.href, title: f.title, note: f.note, error: f.error,
    contentScript: f.contentScript, recovery: f.recovery, teams: f.teams,
    isTop: f.isTop, product: f.product, productBy: f.productBy, spoFrame: f.spoFrame, fileBrowserFrame: f.fileBrowserFrame, pane: f.pane, drawer: f.drawer,
    historyOrganizer: f.historyOrganizer, chatPage: f.chatPage, tools, model: f.model, look, workflow: f.workflow, iframes: [] }, "frame");
}
function cpwLightweightDiagnostic(payload) {
  const sourceFrames = Array.isArray(payload.frames) ? payload.frames : [];
  let frames = sourceFrames.map(cpwCompactFrame).filter(Boolean);
  frames = [...frames.filter(cpwRequiredFrame), ...frames.filter((f) => !cpwRequiredFrame(f))];
  const out = cpwCompactDiagnosticValue({ ...payload, frames, modelLog: (payload.modelLog || []).slice(-4) }, "root");
  const requiredCount = frames.filter(cpwRequiredFrame).length;
  out.diagnosticMeta = { profile: "lightweight", build: "Lite_AutoApprFold_204f4f6_20261218", frameCount: sourceFrames.length, includedFrames: frames.length, omittedFrames: sourceFrames.length - frames.length, requiredFrames: requiredCount, requiredFramesOmitted: 0, maxChars: CPW_DIAG_MAX_CHARS };
  let text = JSON.stringify(out, null, 1);
  if (text.length > CPW_DIAG_MAX_CHARS) {
    const signaled = frames.filter(cpwFrameHasSignal);
    out.frames = (signaled.length ? signaled : frames.slice(0, 6)).map(cpwSlimFrame).filter(Boolean);
    out.diagnosticMeta.includedFrames = out.frames.length;
    out.diagnosticMeta.omittedFrames = sourceFrames.length - out.frames.length;
    text = JSON.stringify(out, null, 1);
  }
  while (text.length > CPW_DIAG_MAX_CHARS && out.frames.length > Math.max(1, requiredCount)) {
    out.frames.pop(); out.diagnosticMeta.includedFrames = out.frames.length; out.diagnosticMeta.omittedFrames = sourceFrames.length - out.frames.length;
    text = JSON.stringify(out, null, 1);
  }
  if (text.length > CPW_DIAG_MAX_CHARS) {
    out.modelLog = (out.modelLog || []).slice(-1);
    out.frames = out.frames.map((f) => ({ frameId: f.frameId, build: f.build, href: f.href, title: f.title, note: f.note, error: f.error, contentScript: f.contentScript, recovery: f.recovery, teams: f.teams, product: f.product,
      spoFrame: f.spoFrame, historyOrganizer: f.historyOrganizer, tools: f.tools && { version: f.tools.version, active: f.tools.active, composer: f.tools.composer, queue: f.tools.queue },
      model: f.model && { version: f.model.version, state: f.model.state, switcher: f.model.switcher, mode: f.model.mode }, look: f.look && { version: f.look.version, dark: f.look.dark, darkBy: f.look.darkBy, target: f.look.target }, workflow: f.workflow }));
    text = JSON.stringify(out, null, 1);
  }
  if (text.length > CPW_DIAG_MAX_CHARS) {
    const must = out.frames.filter(cpwRequiredFrame), other = out.frames.filter((f) => !cpwRequiredFrame(f));
    out.frames = [...must, ...other.slice(0, Math.max(0, 4 - must.length))].map((f) => ({ frameId: f.frameId, build: f.build, href: f.href, title: f.title, note: f.note, error: f.error, contentScript: f.contentScript, recovery: f.recovery, teams: f.teams, product: f.product,
      spoFrame: f.spoFrame, historyOrganizer: f.historyOrganizer, model: f.model && { state: f.model.state, switcher: f.model.switcher },
      look: f.look && { dark: f.look.dark, darkBy: f.look.darkBy, target: f.look.target }, workflow: f.workflow }));
    out.modelLog = [];
    out.diagnosticMeta.includedFrames = out.frames.length;
    out.diagnosticMeta.omittedFrames = sourceFrames.length - out.frames.length;
    text = JSON.stringify(out, null, 1);
  }
  return text;
}
async function cpwRepairMissingContentScripts(tabId, frames) {
  const observed = (frames || []).filter((x) => x && x.contentScript?.mainLoaded === false && Number.isInteger(x.frameId));
  const intentionallyExcluded = observed.filter((x) => x.teams?.insideTeamsFrame && !x.teams?.copilotFrame);
  const missing = observed.filter((x) => !intentionallyExcluded.includes(x));
  const status = { attempted: missing.length > 0, observedMissing: observed.map((x) => x.frameId), missingBefore: missing.map((x) => x.frameId), injected: [], failed: [],
    notEligible: intentionallyExcluded.map((x) => x.frameId), details: intentionallyExcluded.map((x) => ({ frameId: x.frameId, href: cpwDiagString(x.href, 180), execution: "not-attempted", result: "intentionally-excluded", reason: "Teams child frame is not the dedicated m365copilotapp Copilot frame" })) };
  if (!missing.length) return status;
  const groups = (chrome.runtime.getManifest().content_scripts || []).map((x) => x.js || []).filter((x) => x.includes("content.js"));
  for (const f of missing) {
    try {
      // 拡張機能の再読み込みより前から開いていたタブには宣言済み content script が
      // 自動再注入されない。既存の host permission の範囲で同じ宣言ファイルだけを入れ直す。
      for (const files of groups) await chrome.scripting.executeScript({ target: { tabId, frameIds: [f.frameId] }, files });
      status.injected.push(f.frameId);
      status.details.push({ frameId: f.frameId, href: cpwDiagString(f.href, 180), execution: "files-executed", result: "pending-probe" });
    } catch (e) {
      const error = String(e && e.message || e);
      status.failed.push({ frameId: f.frameId, error });
      status.details.push({ frameId: f.frameId, href: cpwDiagString(f.href, 180), execution: "executeScript-rejected", result: "not-injected", reason: error });
    }
  }
  await new Promise((resolve) => setTimeout(resolve, 300));
  return status;
}
// 会話がいちばん多く見つかった画面で書き出す
$("diag").addEventListener("click", async () => {
  const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
  let frames = null, error = null, contentScriptRecovery = null;
  try {
    frames = await cpwDiagProbe(tab.id);
    contentScriptRecovery = await cpwRepairMissingContentScripts(tab.id, frames);
    if (contentScriptRecovery.attempted) {
      frames = await cpwDiagProbe(tab.id);
      const attemptedIds = new Set(contentScriptRecovery.missingBefore || []);
      const left = frames.filter((x) => x && x.contentScript?.mainLoaded === false && attemptedIds.has(x.frameId)).map((x) => x.frameId);
      contentScriptRecovery.missingAfter = left;
      contentScriptRecovery.recovered = contentScriptRecovery.missingBefore.filter((x) => !left.includes(x));
      contentScriptRecovery.details = (contentScriptRecovery.details || []).map((d) => {
        const failed = contentScriptRecovery.failed.find((x) => x.frameId === d.frameId);
        if (failed) return { ...d, result: "not-injected", reason: failed.error };
        if (left.includes(d.frameId)) return { ...d, result: "main-diagnostic-still-missing", reason: "scripts executed, but the main diagnostic was not registered; reload the Teams tab to replace stale frame script state" };
        return { ...d, result: "recovered", reason: null };
      });
      contentScriptRecovery.cause = contentScriptRecovery.recovered.length && !left.length
        ? "extension-reloaded-before-tab-refresh"
        : (left.length ? "main-diagnostic-not-registered-after-injection" : "partially-recovered");
      const recoveryByFrame = new Map(contentScriptRecovery.details.map((x) => [x.frameId, x]));
      frames = frames.map((f) => recoveryByFrame.has(f.frameId) ? { ...f, recovery: recoveryByFrame.get(f.frameId) } : f);
    }
  } catch (err) { error = "このページの中は読めませんでした：" + err.message; }
  // Edge のトップ画面など、中を読めないページでも、モデル自動選択の直近の記録は出す
  const { modelDiagLog = [] } = await chrome.storage.local.get({ modelDiagLog: [] });
  const text = cpwLightweightDiagnostic({ tabUrl: tab && tab.url, error, contentScriptRecovery, frames, modelLog: modelDiagLog });
  // 診断情報はクリップボードではなくテキストファイルに保存する。会話に貼ると吹き出しが長くなり、
  // 履歴の読み込みとスクロールが重くなるため、ファイルとして添付できる形にする。
  const d = new Date(), z = (n) => String(n).padStart(2, "0");
  const name = "CopiloChatToolkit-diagnostic-" + d.getFullYear() + z(d.getMonth() + 1) + z(d.getDate()) + "-" + z(d.getHours()) + z(d.getMinutes()) + z(d.getSeconds()) + ".txt";
  const url = URL.createObjectURL(new Blob([text], { type: "text/plain;charset=utf-8" }));
  try {
    await chrome.downloads.download({ url, filename: name, saveAs: false, conflictAction: "uniquify" });
    $("out").value = "診断情報を「" + name + "」としてダウンロード フォルダーに保存しました（" + text.length.toLocaleString("ja-JP") + " 文字）。\nCopilot には、このファイルを添付して送ってください。";
  } catch (err) {
    $("out").value = "ファイルに保存できませんでした：" + (err && err.message || err) + "\n\n" + text;
  } finally { setTimeout(() => URL.revokeObjectURL(url), 60000); }
});
