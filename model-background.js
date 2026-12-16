// Copilot モデル自動選択（旧 CopilotModelSelector v1.9.8 を統合）のバックグラウンド処理
// background.js から importScripts で読み込む。名前の衝突を避けるため関数の中に閉じ込める。
(() => {
'use strict';
const DEFAULT_SITES = ['m365.cloud.microsoft', '*.cloud.microsoft', '*.office.com', '*.office365.com', '*.microsoft365.com', '*.teams.microsoft.com', '*.powerapps.com', '*.powerautomate.com', 'ntp.msn.com'];
const STATIC_SITES = new Set(DEFAULT_SITES);
const NEW_DEFAULT_SITES = ["*.cloud.microsoft", "*.office.com", "*.office365.com", "*.microsoft365.com", "*.teams.microsoft.com", "*.powerapps.com", "*.powerautomate.com"];
// v1.9.8: Edge new tab page (top page). Added once for existing installs; removal is respected.
const NTP_SITE = 'ntp.msn.com';
const NTP_INTERNAL_RE = /^(?:edge|chrome):\/\/(?:newtab|new-tab-page)(?:\/|$)/i;
const SCRIPT_ID = 'copilot-custom-site-';
// Office web editors render Copilot in trusted, cross-origin Microsoft frames.
// These frames are permitted only when their TOP page matches a user-approved site.
const TRUSTED_EDITOR_FRAMES = ['*.officeapps.live.com', '*.resources.office.net'];
// v3.0.1: Edge のトップ画面に埋め込まれる Copilot の枠。トップ画面（ntp.msn.com）の中に限って許可する。
const NTP_COPILOT_FRAMES = ['*.bing.com', 'copilot.microsoft.com', '*.copilot.microsoft.com', '*.msn.com', 'copilot.cloud.microsoft'];
const HOST_RE = /^(?:[a-z0-9](?:[a-z0-9-]*[a-z0-9])?\.)+[a-z0-9](?:[a-z0-9-]*[a-z0-9])?$/;
function normalizeSite(s) {
  if (typeof s !== 'string') return null;
  const v = s.trim().toLowerCase();
  const wildcard = v.startsWith('*.');
  const host = wildcard ? v.slice(2) : v;
  return HOST_RE.test(host) && host.length <= 253 ? v : null;
}
function matches(host, rule) {
  return rule.startsWith('*.') ? (host === rule.slice(2) || host.endsWith('.' + rule.slice(2))) : host === rule;
}
function pattern(rule) { return `https://${rule}/*`; }
function hostOf(raw) {
  try {
    const u = new URL(raw);
    if (u.protocol !== 'https:' || u.username || u.password || u.port) return null;
    return u.hostname.toLowerCase();
  } catch { return null; }
}
function normalizedSites(value) {
  return Array.isArray(value) ? [...new Set(value.map(normalizeSite).filter(Boolean))] : DEFAULT_SITES;
}
async function sites() {
  const { targetSites, v08DefaultsApplied, v198NtpApplied } = await chrome.storage.local.get(['targetSites', 'v08DefaultsApplied', 'v198NtpApplied']);
  // One-time migrations for existing installations; later user removals are respected.
  if (!v08DefaultsApplied || !v198NtpApplied) {
    const merged = [...new Set([...normalizedSites(targetSites), ...(v08DefaultsApplied ? [] : NEW_DEFAULT_SITES), ...(v198NtpApplied ? [] : [NTP_SITE])])];
    await chrome.storage.local.set({ targetSites: merged, v08DefaultsApplied: true, v198NtpApplied: true });
    return merged;
  }
  return normalizedSites(targetSites);
}
// Resolve the host of the TOP page. Edge shows its new tab page as edge://newtab while the
// content is served from https://ntp.msn.com; both are treated as the "ntp.msn.com" site.
function topHostOf(tabUrl, frameId, topOrigin, senderUrl) {
  const host = hostOf(tabUrl);
  if (host) return host;
  if (typeof tabUrl === 'string' && NTP_INTERNAL_RE.test(tabUrl)) return NTP_SITE;
  // Top frame of the new tab page: tab.url may be hidden, but sender.url is set by the browser.
  if (frameId === 0 && (tabUrl === undefined || tabUrl === '') && hostOf(senderUrl) === NTP_SITE) return NTP_SITE;
  // tab.url can be hidden for internal pages. Accept only the NTP origin reported by a
  // nested frame's location.ancestorOrigins (browser-supplied, read in the isolated world).
  if (tabUrl === undefined && frameId > 0 && topOrigin === 'https://' + NTP_SITE) return NTP_SITE;
  return null;
}
async function allowedTop(host, raw, frameUrl, frameId = 0, origin, documentUrl) {
  const rules = await sites();
  if (!host || !rules.some(rule => matches(host, rule))) return false;
  if (frameId > 0) {
    // about:blank/srcdoc frames can receive an inherited origin and later rewrite their URL.
    // Only accept a reported document URL when its origin is authenticated by Chrome.
    if (!hostOf(frameUrl) && /^(about:blank|about:srcdoc|blob:)/.test(frameUrl || '')) {
      try { if (new URL(documentUrl).origin === origin) frameUrl = documentUrl; } catch {}
    }
    const frameHost = hostOf(frameUrl);
    // Check the panel's own domain too; the outer page alone is insufficient.
    const trusted = host === NTP_SITE ? [...TRUSTED_EDITOR_FRAMES, ...NTP_COPILOT_FRAMES] : TRUSTED_EDITOR_FRAMES;
    if (!frameHost || ![...rules, ...trusted].some(rule => matches(frameHost, rule))) return false;
    return true;
  }
  if (host === NTP_SITE) return true; // Copilot box rendered directly in the Edge new tab page.
  let u; try { u = new URL(raw); } catch { return false; }
  // Keep normal M365 pages chat-only; matching nested panels are checked above.
  return host !== 'm365.cloud.microsoft' || /^\/chat(?:\/|$)/.test(u.pathname);
}
async function syncScripts() {
  const existing = await chrome.scripting.getRegisteredContentScripts();
  const ours = existing.filter(s => s.id.startsWith(SCRIPT_ID));
  if (ours.length) await chrome.scripting.unregisterContentScripts({ ids: ours.map(s => s.id) });
  const requested = (await sites()).filter(rule => !STATIC_SITES.has(rule));
  const scripts = [];
  for (const [index, rule] of requested.entries()) {
    const origin = pattern(rule);
    if (await chrome.permissions.contains({ origins: [origin] })) {
      scripts.push({ id: SCRIPT_ID + index, matches: [origin], js: ['model-config.js', 'model-selector.js'], allFrames: true, matchOriginAsFallback: true, runAt: 'document_idle', persistAcrossSessions: true });
    }
  }
  if (scripts.length) await chrome.scripting.registerContentScripts(scripts);
}
chrome.runtime.onInstalled.addListener(() => { void syncScripts().catch(console.error); });
chrome.runtime.onStartup.addListener(() => { void syncScripts().catch(console.error); });
chrome.permissions.onRemoved.addListener(() => { void syncScripts().catch(console.error); });
const injecting = new Map();
async function refreshFrames(sender) {
  const host = topHostOf(sender.tab?.url, sender.frameId, null, sender.url);
  if (sender.frameId !== 0 || !host || !(await sites()).some(rule => matches(host, rule))) return;
  const id = sender.tab.id;
  if (injecting.has(id)) return injecting.get(id);
  const job = chrome.scripting.executeScript({ target: { tabId: id, allFrames: true }, files: ['model-config.js', 'model-selector.js'] });
  injecting.set(id, job);
  try { await job; } finally { injecting.delete(id); }
}
chrome.runtime.onMessage.addListener((message, sender, reply) => {
  if (message?.type === 'copilot-refresh-frames' && sender.id === chrome.runtime.id && sender.tab) {
    void refreshFrames(sender).then(() => reply({ ok: true })).catch(() => reply({ ok: false }));
    return true;
  }
  if (message?.type === 'copilot-sol-check') {
    if (sender.id !== chrome.runtime.id || !sender.tab) { reply({ allowed: false }); return; }
    let frameUrl = sender.url, frameId = sender.frameId;
    // Resolve the top page before frameId is re-labelled for same-origin embedded documents.
    const topHost = topHostOf(sender.tab.url, sender.frameId, message.topOrigin, sender.url);
    // The top content script can also operate a same-origin iframe document directly.
    if (frameId === 0 && message.embedded === true) {
      try {
        const documentOrigin = new URL(message.documentUrl).origin;
        const tabOrigin = (() => { try { return new URL(sender.tab.url).origin; } catch { return null; } })();
        if (documentOrigin === sender.origin && (documentOrigin === tabOrigin || topHost === NTP_SITE)) {
          frameUrl = message.documentUrl; frameId = 1;
        }
      } catch {}
    }
    void Promise.all([allowedTop(topHost, sender.tab.url, frameUrl, frameId, sender.origin, message.documentUrl), sites()]).then(([allowed, rules]) => reply({
      allowed, backgroundVersion: chrome.runtime.getManifest?.().version || 'unknown',
      topHost, frameHost: hostOf(frameUrl), documentHost: hostOf(message.documentUrl),
      frameId, senderOrigin: sender.origin || null,
      topMatched: rules.some(rule => matches(topHost || '', rule)),
      frameMatched: [...rules, ...TRUSTED_EDITOR_FRAMES].some(rule => matches(hostOf(frameUrl) || '', rule))
    })).catch(error => reply({ allowed: false, error: String(error.message || error) }));
    return true;
  }
  if (message?.type === 'copilot-model-report' && sender.id === chrome.runtime.id && message.report) {
    const entry = { at: new Date().toISOString(), tabUrl: String(sender.tab?.url || '').slice(0, 120), frameId: sender.frameId, ...message.report };
    void chrome.storage.local.get('modelDiagLog').then(({ modelDiagLog }) => {
      const log = Array.isArray(modelDiagLog) ? modelDiagLog : [];
      log.push(entry);
      return chrome.storage.local.set({ modelDiagLog: log.slice(-30) });
    }).catch(() => {});
    reply({ ok: true });
    return false;
  }
  if (message?.type === 'copilot-sync-sites' && sender.id === chrome.runtime.id) {
    void syncScripts().then(() => reply({ ok: true })).catch(e => reply({ ok: false, error: String(e) }));
    return true;
  }
});

})();
