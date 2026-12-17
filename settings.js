// 設定の読み書き（content.js・popup.js・background.js で共通に使う）
// cpwSettings = { common:{...}, excel:{useCommon, ...}, word:{...}, powerpoint:{...} }
// OneNote も製品として扱い、共通の設定か OneNote だけの設定を選べる。
var CPW_PRODUCTS = ["excel", "word", "powerpoint", "onenote", "sharepoint", "chat"];
var CPW_LABEL = { common: "共通", excel: "Excel", word: "Word", powerpoint: "PowerPoint", onenote: "OneNote", sharepoint: "SharePoint/OneDrive", chat: "Copilot Chat" };
// 配布 ZIP と実際に読み込まれた content script を診断で照合するための識別子。
// manifest version は既存利用者との互換のため 3.31.5 のまま維持する。
var CPW_BUILD_NAME = "Lite_AutoApprFold_204f4f6_20261218";
try { globalThis.CPW_BUILD_NAME = CPW_BUILD_NAME; } catch (_) {}
// paneMode: "full"＝画面いっぱい（会話は中央寄せ）、"half"＝画面の右側に panePct% の幅で表示
var CPW_BASE = { wide: true, widthPct: 50, paneMode: "full", panePct: 50, enterNewline: true, ctrlEnterSend: true, drawerW: null };
var CPW_KEYS = Object.keys(CPW_BASE);

function cpwNormalize(all) {
  let st = all && all.cpwSettings ? JSON.parse(JSON.stringify(all.cpwSettings)) : null;
  if (!st) {
    // 以前の版の設定を共通の設定として引き継ぐ
    const c = { ...CPW_BASE };
    for (const k of CPW_KEYS) if (all && all[k] !== undefined) c[k] = all[k];
    if (all && all.cpwDrawerW !== undefined) c.drawerW = all.cpwDrawerW;
    st = { common: c };
  }
  st.common = { ...CPW_BASE, ...(st.common || {}) };
  for (const p of CPW_PRODUCTS) st[p] = { useCommon: true, ...st.common, ...(st[p] || {}) };
  return st;
}
function cpwEffective(st, p) {
  const o = p && st[p];
  return !o || o.useCommon ? st.common : o;
}
function cpwScope(st, p) {
  return !p || !st[p] || st[p].useCommon ? "common" : p;
}
async function cpwLoad() {
  return cpwNormalize(await chrome.storage.sync.get(null));
}
// 製品 p で使っている設定（共通か製品別）に値を書き込む
async function cpwPatch(p, patch) {
  const st = await cpwLoad();
  Object.assign(st[cpwScope(st, p)], patch);
  await chrome.storage.sync.set({ cpwSettings: st });
}
// ---- 製品の見分け方（信頼できる順） ----
// 1. Office の編集画面のホスト名（jpc-excel / jpc-word-edit / jpc-powerpoint / jpc-onenote など）
// 2. SharePoint・OneDrive のアドレスの種類（/:x:/ /:w:/ /:p:/）
// 3. 開いているファイルの拡張子（file= の値や、タブのタイトル）
// アドレス全体の文字列から「excel」「word」を探す方法は、別の文字と取り違えるので使わない。
function cpwProductFromHost(h) {
  h = (h || "").toLowerCase();
  if (/(^|[.-])excel([.-]|$)/.test(h)) return "excel";
  if (/(^|[.-])word(-edit|-view)?([.-]|$)/.test(h)) return "word";
  if (/(^|[.-])powerpoint([.-]|$)/.test(h)) return "powerpoint";
  if (/(^|[.-])onenote([.-]|$)/.test(h)) return "onenote";
  return null;
}
function cpwProductFromExt(t) {
  t = (t || "").toLowerCase();
  if (/\.(xlsx|xlsm|xlsb|xls|csv)(\b|$)/.test(t)) return "excel";
  if (/\.(docx|docm|doc)(\b|$)/.test(t)) return "word";
  if (/\.(pptx|pptm|ppt)(\b|$)/.test(t)) return "powerpoint";
  if (/\.one(\b|$)/.test(t)) return "onenote";
  return null;
}
function cpwProductFromUrl(url) {
  let u;
  try { u = new URL(url); } catch (_) { return null; }
  const byHost = cpwProductFromHost(u.hostname);
  if (byHost) return byHost;
  const m = u.pathname.match(/\/:([xwpo]):\//i);
  if (m) return { x: "excel", w: "word", p: "powerpoint", o: "onenote" }[m[1].toLowerCase()];
  let file = "";
  try { file = decodeURIComponent(u.searchParams.get("file") || ""); } catch (_) {}
  const byExt = cpwProductFromExt(file);
  if (byExt) return byExt;
  // OneNote for the web（Doc.aspx の wd=target(...) はノートのページを指す）
  if (/\/_layouts\/15\/(Doc|OneNote)\.aspx$/i.test(u.pathname) && /^target\(/i.test(u.searchParams.get("wd") || "")) return "onenote";
  // 「クラウド ファイルを添付する」で開くファイル選択画面は、SharePoint/OneDrive 本体でも
  // Copilot の作業ウィンドウでもない。ここを sharepoint と判定すると、外側の幅・重なり順の
  // 処理がファイル選択ダイアログに当たり、標準の「アイテムを選択」が後ろへ隠れる。
  if (/(^|\.)sharepoint\.com$/i.test(u.hostname) && /\/_layouts\/15\/FileBrowser\.aspx$/i.test(u.pathname)) return null;
  // SharePoint・OneDrive の画面（サイト、ライブラリ、OneDrive のホーム、その Copilot の chat.aspx）。
  // Office のファイルを開く画面（Doc.aspx など）は、上の判定で決まらなくても SharePoint 扱いにしない
  if (/(^|\.)sharepoint\.com$/i.test(u.hostname) && !/\/_layouts\/15\/(Doc|WopiFrame2?|xlviewer|OneNote|Viewer)\.aspx$/i.test(u.pathname)) return "sharepoint";
  return null;
}
// タブのアドレスとタイトルから（拡張機能のメニュー・ショートカット用）
function cpwProductFromTab(url, title) {
  if (cpwChatFromUrl(url)) return "chat";
  return cpwProductFromUrl(url) || cpwProductFromExt(title);
}
// 以前の版との互換用
function cpwProductFromText(t) { return cpwProductFromUrl(t) || cpwProductFromExt(t); }
// チャット履歴の見出し（「Word 内のチャット」など）から。ほかで決まらないときだけ使う
function cpwProductFromHeading(t) {
  t = t || "";
  if (/powerpoint/i.test(t)) return "powerpoint";
  if (/\bword\b/i.test(t)) return "word";
  if (/excel/i.test(t)) return "excel";
  return null;
}

// Web 版の Copilot Chat の画面か
function cpwChatFromUrl(url) {
  let u;
  try { u = new URL(url); } catch (_) { return false; }
  const h = u.hostname.toLowerCase(), p = u.pathname.toLowerCase();
  if (h === "copilot.cloud.microsoft" || h === "m365copilot.com" || h.endsWith(".m365copilot.com")) return true;
  if (["m365.cloud.microsoft", "www.microsoft365.com", "microsoft365.com", "www.office.com", "office.com"].includes(h) && /^\/chat(\/|$)/.test(p)) return true;
  return false;
}

// Web 版 Teams の右側／全体表示 Copilot。
// Teams の外側 document だけでなく、実画面では m365copilotapp.svc.cloud.microsoft の
// cross-origin iframe に Copilot DOM が描画される。通常チャット、チャネル、予定表などの
// 別 iframe には絶対に広げず、Teams 配下のこの専用 host と、確認済み入力欄の両方を要求する。
function cpwTeamsTopPage() {
  try { return window === window.top && location.hostname.toLowerCase() === "teams.cloud.microsoft"; }
  catch (_) { return false; }
}
function cpwInsideTeamsFrame() {
  try {
    if (window === window.top) return false;
    const ao = location.ancestorOrigins;
    for (let i = 0; ao && i < ao.length; i++) if (new URL(ao[i]).hostname.toLowerCase() === "teams.cloud.microsoft") return true;
  } catch (_) {}
  return false;
}
function cpwTeamsCopilotFrame() {
  try {
    if (!cpwInsideTeamsFrame()) return false;
    // 実画面の URL（2026-12-14 の診断で確認）:
    //   アプリバーの Copilot（全体表示）: /home → 最初のプロンプトを送ると /chat/conversation/<id> へ画面内で移る
    //   チャットの右上の Copilot（右ペイン）: /chat/sessionanchor/<id>
    // /home だけを認めていたため、送信後の会話画面と右ペインで拡張機能が止まっていた。
    return location.hostname.toLowerCase() === "m365copilotapp.svc.cloud.microsoft"
      && /^\/(?:home|chat)(?:\/|$)/i.test(location.pathname);
  } catch (_) { return false; }
}
function cpwTeamsSurface() { return cpwTeamsTopPage() || cpwTeamsCopilotFrame(); }
function cpwTeamsHostApp() {
  try { return cpwTeamsCopilotFrame() ? String(new URL(location.href).searchParams.get("hostApp") || "").slice(0, 40) : null; }
  catch (_) { return null; }
}
function cpwNormalizeCopilotLabel(value) {
  let s = String(value == null ? "" : value);
  try { s = s.normalize("NFKC"); } catch (_) {}
  return s.replace(/[\u200b-\u200d\u2060\ufeff]/g, "").replace(/[\s\u00a0\u3000]+/g, " ").trim();
}
function cpwOpenRoots() {
  const roots = [document];
  if (!document.body || typeof document.createTreeWalker !== "function") return roots;
  const seen = new Set(roots);
  const walk = (root) => {
    try {
      const w = document.createTreeWalker(root, 1);
      for (let n = w.currentNode; n && roots.length < 120; n = w.nextNode()) {
        if (n.shadowRoot && !seen.has(n.shadowRoot)) { seen.add(n.shadowRoot); roots.push(n.shadowRoot); walk(n.shadowRoot); }
      }
    } catch (_) {}
  };
  walk(document.body);
  return roots;
}
function cpwDeepAll(selector) {
  const out = [];
  for (const root of cpwOpenRoots()) { try { out.push(...root.querySelectorAll(selector)); } catch (_) {} }
  return [...new Set(out)];
}
function cpwTeamsComposerInfo() {
  if (!cpwTeamsSurface()) return null;
  const candidates = cpwDeepAll("[role='textbox'][contenteditable][aria-label]");
  for (const composer of candidates) {
    const label = cpwNormalizeCopilotLabel(composer.getAttribute("aria-label"));
    if (!label.startsWith("Copilot に")) continue;
    const r = composer.getBoundingClientRect(), cs = getComputedStyle(composer);
    if (r.width <= 0 || r.height <= 0 || cs.display === "none" || cs.visibility === "hidden") continue;
    const b = composer.closest("div.fai-BebopLiteChatInput__inputWrapper");
    if (b && composer.id === "m365-chat-editor-target-element") {
      let frame = b;
      for (let p = b, i = 0; p && p !== document.body && i < 7; p = p.parentElement, i++) {
        if (p.querySelector("button.fai-SendButton.fai-BebopLiteChatInput__send[aria-label='送信'],button.fai-SendButton.fai-BebopLiteChatInput__send[aria-label='Send' i]")) { frame = p; break; }
      }
      return { mode: "B", composer, frame, inputFrame: b };
    }
    const a = composer.closest("div[data-chat-input-pill]");
    if (a && composer.matches("[data-lexical-editor]")) {
      let frame = a;
      for (let p = a, i = 0; p && p !== document.body && i < 7; p = p.parentElement, i++) {
        if (p.querySelector("div[data-composer-send-slot] button.dFZqQ2Zp[aria-label='送信']")) { frame = p; break; }
      }
      return { mode: "A", composer, frame, inputFrame: a };
    }
  }
  return null;
}
function cpwTeamsCopilotContext() {
  const info = cpwTeamsComposerInfo();
  const markedRoots = cpwDeepAll("[data-cpw-teams-copilot-root]");
  if (!info) { markedRoots.forEach((el) => el.removeAttribute("data-cpw-teams-copilot-root")); return null; }
  const feeds = cpwDeepAll("div[role='feed'][aria-label='チャットの会話'].fui-Virtualizer-Scroll-View-Dynamic__container")
    .filter((feed) => feed.querySelector("[data-testid='m365-chat-llm-web-ui-chat-message'],[role='article'].fai-CopilotMessage,[role='article'].fai-UserMessage"));
  const fr = info.frame.getBoundingClientRect();
  const feed = feeds.sort((x, y) => {
    const xr = x.getBoundingClientRect(), yr = y.getBoundingClientRect();
    const xd = Math.abs((xr.left + xr.right) / 2 - (fr.left + fr.right) / 2);
    const yd = Math.abs((yr.left + yr.right) / 2 - (fr.left + fr.right) / 2);
    return xd - yd;
  })[0] || null;
  let root = null;
  if (feed) {
    root = info.frame;
    while (root && root !== document.body && root !== document.documentElement && !root.contains(feed)) root = root.parentElement;
    if (root === document.body || root === document.documentElement) root = null;
  }
  if (!root) {
    const known = info.frame.closest(".fai-CopilotChat,.fai-CopilotProvider,aside,[role='complementary'],[data-testid*='copilot' i]");
    if (known && known !== document.body && known !== document.documentElement) root = known;
  }
  markedRoots.forEach((el) => { if (el !== root) el.removeAttribute("data-cpw-teams-copilot-root"); });
  if (root && root.getAttribute("data-cpw-teams-copilot-root") !== info.mode) root.setAttribute("data-cpw-teams-copilot-root", info.mode);
  return { ...info, feed, root, active: true, embedded: cpwTeamsCopilotFrame(), hostApp: cpwTeamsHostApp() };
}
function cpwTeamsContains(node) {
  const ctx = cpwTeamsCopilotContext();
  if (!ctx || !node) return false;
  const el = node.nodeType === 1 ? node : node.parentElement;
  return !!(el && ((ctx.root && ctx.root.contains(el)) || ctx.frame.contains(el) || (ctx.feed && ctx.feed.contains(el))));
}
function cpwTeamsDiagnostic() {
  let labels = [];
  try {
    labels = cpwDeepAll("[role='textbox'][contenteditable][aria-label]").slice(0, 8).map((el) => {
      const raw = String(el.getAttribute("aria-label") || "");
      const normalized = cpwNormalizeCopilotLabel(raw);
      const r = el.getBoundingClientRect();
      return { raw: raw.slice(0, 100), normalized: normalized.slice(0, 100), copilotPrefix: normalized.startsWith("Copilot に"), visible: r.width > 0 && r.height > 0 };
    });
  } catch (_) {}
  const ctx = cpwTeamsCopilotContext();
  const surface = cpwTeamsSurface(), prefix = labels.some((x) => x.copilotPrefix && x.visible);
  let reason = null;
  if (!surface) reason = cpwInsideTeamsFrame() ? "teams-non-copilot-frame" : "not-teams-surface";
  else if (!prefix) reason = "copilot-label-not-found";
  else if (!ctx) reason = "copilot-input-structure-unsupported";
  else if (!ctx.root && !ctx.feed) reason = "copilot-region-not-found";
  return {
    build: CPW_BUILD_NAME, topPage: cpwTeamsTopPage(), insideTeamsFrame: cpwInsideTeamsFrame(), copilotFrame: cpwTeamsCopilotFrame(),
    surface, host: (() => { try { return location.hostname; } catch (_) { return null; } })(), hostApp: cpwTeamsHostApp(),
    shadowRoots: Math.max(0, cpwOpenRoots().length - 1), labels, copilotPrefixFound: prefix,
    mode: ctx ? ctx.mode : null, composer: !!ctx, feed: !!ctx?.feed, region: !!ctx?.root, reason,
    features: ctx ? (ctx.mode === "B"
      ? { enabled: ["capsule", "character-count", "markdown-copy", "send-color", "enter-newline"], disabled: ["width", "toc", "minimap", "timing", "heading-fold", "font-scale"] }
      : { enabled: ["full-chat-toolkit"], disabled: [] }) : { enabled: [], disabled: ["no-copilot-context"] }
  };
}

// ---- Copilot 本体の小型ポップオーバー ----
// Fluent UI は、ツールチップ相当の小さな面にも role="dialog" を付けることがある。
// 通常のモーダルと同じ扱いにすると拡張機能の UI がすべて隠れるため、内容と構造が
// 確認できた面だけをここで識別する。各機能で同じ DOM 判定を重複させない。
function cpwShownElement(el) {
  if (!el || !el.isConnected) return false;
  const r = el.getBoundingClientRect(), cs = getComputedStyle(el);
  return r.width > 0 && r.height > 0 && cs.display !== "none" && cs.visibility !== "hidden" && Number(cs.opacity || 1) > 0;
}
function cpwCreditUsagePopover(el) {
  const dlg = el && el.closest ? el.closest("div[role='dialog'].fui-PopoverSurface.fai-bebop") : null;
  if (!dlg || !cpwShownElement(dlg)) return null;
  const labelled = String(dlg.getAttribute("aria-labelledby") || "").startsWith("credit-usage-title_");
  const heading = [...dlg.querySelectorAll("span[role='heading']")].some((x) => (x.textContent || "").trim() === "クレジットの使用状況");
  const positioned = dlg.hasAttribute("data-popper-placement") || /^(absolute|fixed)$/.test(getComputedStyle(dlg).position);
  return labelled && heading && positioned ? dlg : null;
}
function cpwEnterpriseProtectionSeed(el) {
  const link = el && el.closest ? el.closest("a[href]") : null;
  if (!link || !cpwShownElement(link)) return null;
  let href = "";
  try { href = new URL(link.href, location.href).href; } catch (_) { href = link.getAttribute("href") || ""; }
  return /\/fwlink\/p\/\?linkid=2346448(?:&|$)/i.test(href) && (link.textContent || "").trim() === "エンタープライズ データ保護" ? link : null;
}
function cpwNativePopoverSurface(seed) {
  if (!seed) return null;
  let positioned = null;
  for (let p = seed; p && p !== document.body && p !== document.documentElement; p = p.parentElement) {
    if (!cpwShownElement(p)) continue;
    if (p.matches(".fui-PopoverSurface,[data-popper-placement],[role='tooltip']")) return p;
    const cs = getComputedStyle(p), r = p.getBoundingClientRect();
    if (/^(fixed|absolute|sticky)$/.test(cs.position) && r.width >= 120 && r.height >= 28 && r.width < innerWidth * .8 && r.height < innerHeight * .8) positioned = p;
  }
  return positioned;
}
function cpwTransientNativePopover(el) {
  return cpwCreditUsagePopover(el);
}
