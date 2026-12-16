// Copilot モデル自動選択（旧 CopilotModelSelector v1.9.8 を統合）
(async function start(scope) {
  'use strict';
  scope = scope || globalThis.window;
  const window = scope, document = scope.document, location = scope.location;
  const getComputedStyle = scope.getComputedStyle.bind(scope);
  try { if (typeof scope.cpwInsideTeamsFrame === 'function' && scope.cpwInsideTeamsFrame()
    && !(typeof scope.cpwTeamsCopilotFrame === 'function' && scope.cpwTeamsCopilotFrame())) return; } catch (_) {}
  // Prevent duplicate auto-selection loops when static and dynamic URL patterns overlap.
  if (scope.__copilotModelSelectorStarted === document) return;
  scope.__copilotModelSelectorStarted = document;
  const EXT_VERSION = (() => { try { return chrome.runtime.getManifest().version; } catch { return 'unknown'; } })();
  document.documentElement?.setAttribute('data-copilot-model-selector', EXT_VERSION);
  const norm = value => (value || '').replace(/\s+/g, ' ').trim();
  // 拡張機能を更新・再読み込みした直後は、古いページに残った timer が失効済みの
  // chrome.runtime を同期的に呼び、Promise.catch より前に例外を投げることがある。
  // 全 runtime 送信をこの境界へ集約し、失効後は残存 timer を無害な no-op にする。
  let extensionContextInvalidated = false;
  async function runtimeSend(message) {
    if (extensionContextInvalidated) return null;
    try {
      if (typeof chrome === 'undefined' || typeof chrome.runtime?.sendMessage !== 'function') { extensionContextInvalidated = true; return null; }
      return await chrome.runtime.sendMessage(message);
    } catch (error) {
      if (/Extension context invalidated|context invalidated/i.test(String(error && error.message || error))) extensionContextInvalidated = true;
      return null;
    }
  }
  const nestedFrame = window.top !== window;
  // Work IQ creates blank iframes and fills them later. Bootstrap newly added frames
  // without relying on which page button opened them.
  if (!nestedFrame) {
    let refreshPending = false;
    function scanSameOriginFrames() {
      for (const frame of document.querySelectorAll('iframe')) {
        try {
          const child = frame.contentWindow;
          if (child && child.location.origin === location.origin &&
              child.document.querySelector('#gptModeSwitcher,button[aria-label*="モデルを選択"],button[aria-label*="Selected model:"]')) {
            void start(child);
          }
        } catch { /* Cross-origin frames use the extension's all-frames injection. */ }
      }
    }
    function refreshFrames() {
      scanSameOriginFrames();
      if (refreshPending || !document.querySelector('iframe')) return;
      refreshPending = true;
      setTimeout(() => {
        refreshPending = false;
        void runtimeSend({ type: 'copilot-refresh-frames' });
      }, 500);
    }
    new MutationObserver(records => {
      if (records.some(record => [...record.addedNodes].some(node => node.nodeType === 1 &&
          (node.tagName === 'IFRAME' || node.querySelector?.('iframe'))))) refreshFrames();
    }).observe(document.documentElement, { childList: true, subtree: true });
    document.addEventListener('load', event => { if (event.target?.tagName === 'IFRAME') refreshFrames(); }, true);
    refreshFrames();
    setInterval(scanSameOriginFrames, 1200);
  }
  // ---- 診断：状態をページに残し、バックグラウンドにも記録する（設定メニューの診断で確認） ----
  const diagState = { started: Date.now(), state: 'starting', auth: null, lastReport: '', timings: [], authMs: 0, switcherFoundAt: 0 };
  // v3.1.0: 適用モード。off=自動では選ばない(ショートカットのみ) / once=ページ表示後に1回だけ / always=従来どおり
  let applyMode = 'off', onceDone = false, manualPending = null, manualExact = null, manualExpires = 0;
  const STICKY_MODEL_KEY = 'cpw-user-model-choice';
  let stickyChoice = null, stickyMismatchAt = 0, userModelCaptureUntil = 0, returnedFromHidden = false;
  try {
    const saved = JSON.parse(scope.sessionStorage?.getItem(STICKY_MODEL_KEY) || 'null');
    if (saved && typeof saved.modelName === 'string' && norm(saved.modelName)) stickyChoice = { modelName: norm(saved.modelName), groupName: norm(saved.groupName), providerName: norm(saved.providerName) };
  } catch { /* sessionStorage が使えない埋め込み枠はメモリーだけで保持する */ }
  const validMode = m => (m === 'once' || m === 'always' || m === 'off') ? m : 'off';
  try { chrome.storage.local.get('modelApplyMode').then(v => { applyMode = validMode(v.modelApplyMode); }).catch(() => {}); } catch { /* ignore */ }
  try { chrome.storage.onChanged.addListener((c, area) => { if (area === 'local' && c.modelApplyMode) applyMode = validMode(c.modelApplyMode.newValue); }); } catch { /* ignore */ }
  function candidates() {
    const re = /model|モデル|gpt|claude|opus|sonnet|auto|自動|o\d\b/i;
    return deepAll('button,[role="button"],[role="combobox"]').filter(el => {
      const t = (el.getAttribute('aria-label') || '') + ' ' + (el.getAttribute('data-testid') || '') + ' ' + (el.id || '') + ' ' + norm(el.textContent).slice(0, 60);
      return re.test(t);
    }).slice(0, 12).map(el => ({
      tag: el.tagName, id: el.id || null, label: (el.getAttribute('aria-label') || '').slice(0, 80),
      text: norm(el.textContent).slice(0, 40), popup: el.getAttribute('aria-haspopup'), testid: el.getAttribute('data-testid'),
      visible: visible(el), shadow: !!(el.getRootNode && el.getRootNode() !== document), matched: switcherLike(el)
    }));
  }
  function diag() {
    const html = document.documentElement;
    let sw = null; try { sw = switcher(true); } catch { /* ignore */ }
    return {
      version: EXT_VERSION, href: String(location.href).slice(0, 160), top: !nestedFrame, state: html.getAttribute('data-copilot-model-state') || diagState.state,
      choice: html.getAttribute('data-copilot-model-choice'), groupChoice: html.getAttribute('data-copilot-model-group'), providerChoice: html.getAttribute('data-copilot-model-provider'), auth: html.getAttribute('data-copilot-model-auth'),
      switcher: sw ? { label: (sw.getAttribute('aria-label') || '').slice(0, 80), text: norm(sw.textContent).slice(0, 40), visible: visible(sw) } : null,
      shadowRoots: shadowRoots.length, candidates: candidates(),
      mode: applyMode, manualPending, manualExact, stickyChoice, onceDone, timings: diagState.timings.slice(-6)
    };
  }
  try { if (!nestedFrame || scope === globalThis.window) globalThis.__cpwModelDiag = diag; } catch { /* ignore */ }
  function report(force) {
    try {
      const d = diag();
      // モデルのボタンがない枠（ログイン用の枠、SharePoint・OneDrive の Copilot など）は記録しない
      if (!d.switcher && !d.candidates.length) return;
      const key = d.state + '|' + (d.switcher ? 1 : 0) + '|' + d.candidates.length + '|' + d.timings.length + '|' + d.mode;
      if (!force && key === diagState.lastReport) return;
      diagState.lastReport = key;
      void runtimeSend({ type: 'copilot-model-report', report: d });
    } catch { /* ignore */ }
  }
  setTimeout(() => report(true), 6000);
  setInterval(() => report(false), 8000);
  let config;
  try {
    const stored = await chrome.storage.local.get('modelSettings');
    config = stored.modelSettings === undefined ? globalThis.COPILOT_MODEL_CONFIG : stored.modelSettings;
  } catch {
    console.warn('[Copilot model] 保存設定を読み込めませんでした。対象ページを再読み込みしてください。');
    return;
  }
  const validConfig = !!config && typeof config.modelName === 'string' && !!norm(config.modelName) && typeof config.providerName === 'string';
  if (!validConfig) console.warn('[Copilot model] 拡張アイコンのモデル設定を確認してください。');
  // 設定が未入力でも、実画面のモデル候補を読み取る機能と、2モデル比較からの厳密指定は使えるようにする。
  let primary = validConfig ? { modelName: norm(config.modelName), providerName: norm(config.providerName) } : { modelName: '', providerName: '' };
  let fallback = validConfig && typeof config.fallbackModelName === 'string' && norm(config.fallbackModelName) ?
    { modelName: norm(config.fallbackModelName), providerName: norm(config.fallbackProviderName) } : null;
  let target = primary.modelName;
  let requested = target;
  const visible = el => !!el && el.isConnected && el.getClientRects().length > 0 && getComputedStyle(el).visibility !== 'hidden';
  function frameVisible() {
    if (document.hidden) return false;
    // Same-origin Work IQ panels may be retained while hidden by the host app.
    try {
      let current = window;
      while (current !== current.top) {
        const frame = current.frameElement;
        if (!frame) break; // Cross-origin host; retain local visibility checks.
        if (!frame.isConnected || !frame.getClientRects().length ||
            current.parent.getComputedStyle(frame).visibility === 'hidden') return false;
        current = current.parent;
      }
    } catch { /* Cross-origin boundaries cannot be inspected. */ }
    return true;
  }
  // 2モデル比較は、利用者が明示的に開始した新規タブを背面で準備する。
  // 通常の自動選択は非表示タブで動かさないが、期限付きの厳密指定だけは
  // document.hidden でも同じ選択・確認経路を通す。これがないと、既定モデルAは
  // そのまま確認できても、切替が必要なモデルBだけ処理が始まらない。
  const exactRequestActive = () => manualPending === 'exact' && Date.now() <= manualExpires;
  const operationVisible = () => frameVisible() || exactRequestActive();
  // v3.0.1: Copilot Chat（copilot.cloud.microsoft）や Edge のトップ画面は、モデルのボタンを
  // Shadow DOM の中に置いたり、別の名前（「…、モデル セレクター」など）を付けたりする。
  // 通常の検索で見つからないときだけ、開いている Shadow DOM の中も探す。
  let shadowRoots = [], shadowAt = 0;
  function collectShadowRoots() {
    if (Date.now() - shadowAt < 2500) return shadowRoots;
    shadowAt = Date.now(); shadowRoots = [];
    if (typeof document.createTreeWalker !== 'function' || !document.body) return shadowRoots;
    const walk = root => {
      try {
        const w = document.createTreeWalker(root, 1);
        for (let n = w.currentNode; n; n = w.nextNode()) if (n.shadowRoot && shadowRoots.length < 400) { shadowRoots.push(n.shadowRoot); walk(n.shadowRoot); }
      } catch { /* ignore */ }
    };
    walk(document.body);
    return shadowRoots;
  }
  function deepAll(selector, deep = true) {
    const list = Array.from(document.querySelectorAll(selector));
    if (!deep) return list;
    for (const r of collectShadowRoots()) { try { list.push(...r.querySelectorAll(selector)); } catch { /* ignore */ } }
    return list;
  }
  const MENU_SEL = '[role="menu"],[role="listbox"]';
  const allMenus = () => deepAll(MENU_SEL).filter(visible);
  const SWITCHER_SEL = '#gptModeSwitcher,button[aria-label^="選択したモデル"],button[aria-label^="Selected model"],[role="button"][aria-label^="選択したモデル"],button[aria-haspopup][aria-label],[role="button"][aria-haspopup][aria-label],[role="combobox"][aria-label],button[data-testid*="model" i][aria-haspopup],button[id*="model" i][aria-haspopup]';
  const SWITCHER_LABEL_RE = /^(選択したモデル|モデルを選択|モデルの選択|モデルを変更|モデルの変更|Selected model|Select a model|Choose a model|Change model|Model:)|(モデル\s*(セレクター|ピッカー|の選択)|model\s*(selector|picker|switcher))\s*$/i;
  function switcherLike(el) {
    if (!el || el.nodeType !== 1 || !el.getAttribute) return false;
    if (el.id === 'gptModeSwitcher') return true;
    const label = el.getAttribute('aria-label') || '';
    if (SWITCHER_LABEL_RE.test(label)) return true;
    // id・data-testid で探すのは「model」を含むものだけ。Excel の「モード メニュー（編集／表示）」などを取り違えない
    const tid = (el.getAttribute('data-testid') || '') + ' ' + (el.id || '');
    return /model[-_ ]?(picker|selector|switcher|menu)/i.test(tid) && el.getAttribute('aria-haspopup') !== null;
  }
  function pickSwitcher(list, includeHidden) {
    const found = [...new Set(list)].filter(el => el.isConnected && (includeHidden || visible(el)) && switcherLike(el));
    if (found.length === 1) return found[0];
    const byId = found.filter(el => el.id === 'gptModeSwitcher');
    return byId.length === 1 ? byId[0] : null;
  }
  const switcher = (includeHidden = false) =>
    pickSwitcher(document.querySelectorAll(SWITCHER_SEL), includeHidden) || pickSwitcher(deepAll(SWITCHER_SEL), includeHidden);
  function selected(el, name = requested) {
    if (norm(el.textContent) === name) return true;
    const raw = norm(el.getAttribute('aria-label'));
    if (norm(raw.replace(/[、,]\s*(?:モデル\s*セレクター|model\s*(?:selector|picker))\s*$/i, '')) === name) return true;
    const prefix = /^(?:選択したモデル:|モデルを選択|Selected model:|Select a model)\s*/i;
    if (prefix.test(raw)) return norm(raw.replace(prefix, '').split(/\.\s|[、。]/)[0]) === name;
    if (raw.split(/[、,:：。]|\.\s/).some(part => norm(part) === name)) return true;
    return (el.innerText || '').split('\n').some(line => norm(line) === name);
  }
  function currentModelName(el) {
    if (!el) return '';
    let raw = norm(el.getAttribute('aria-label'));
    raw = norm(raw.replace(/[、,]\s*(?:モデル\s*セレクター|model\s*(?:selector|picker))\s*$/i, ''));
    raw = norm(raw.replace(/^(?:選択したモデル:|Selected model:)\s*/i, ''));
    if (!raw || /^(?:モデルを選択|モデルの選択|Select a model|Choose a model|Change model|Model)$/i.test(raw)) {
      raw = norm((el.innerText || el.textContent || '').split(/\r?\n/)[0]);
    }
    return /^(?:モデルを選択|モデルの選択|Select a model|Choose a model|Change model|Model)$/i.test(raw) ? '' : raw;
  }
  function rememberSticky(setting, source) {
    const modelName = norm(setting && setting.modelName); if (!modelName) return;
    stickyChoice = { modelName, groupName: norm(setting.groupName), providerName: norm(setting.providerName), source: source || 'observed' };
    stickyMismatchAt = 0;
    try { scope.sessionStorage?.setItem(STICKY_MODEL_KEY, JSON.stringify(stickyChoice)); } catch { /* ignore */ }
    document.documentElement.setAttribute('data-copilot-model-sticky', modelName);
  }
  function captureUserModel(revision) {
    if (revision !== userRevision) return;
    let button = null; try { button = switcher(true); } catch { /* ignore */ }
    const modelName = currentModelName(button);
    if (modelName) { rememberSticky({ modelName, groupName: '', providerName: '' }, 'user'); document.documentElement.setAttribute('data-copilot-model-state', 'user-model-remembered'); }
  }
  function items(menus) {
    return [...new Set(menus.flatMap(menu => Array.from(menu.querySelectorAll('[role="menuitem"],[role="menuitemradio"],[role="option"],button'))))].filter(visible);
  }
  const unique = list => list.length === 1 ? list[0] : null;
  const rootMenu = menus => unique(menus.filter(menu => !menus.some(other => other !== menu && other.contains(menu))));
  function labelMatches(el, name) {
    if (!name) return false;
    if (norm(el.textContent) === name || norm(el.getAttribute('aria-label')) === name) return true;
    if ((el.innerText || '').split('\n').some(line => norm(line) === name)) return true;
    return Array.from(el.querySelectorAll('span,div')).some(child => norm(child.textContent) === name);
  }
  function providerMatches(el, name) {
    if (!['menu', 'true'].includes(el.getAttribute('aria-haspopup')) && el.getAttribute('aria-expanded') === null) return false;
    const aliases = /^Claude$/i.test(name) ? [name, 'Anthropic'] : /^GPT$/i.test(name) ? [name, 'OpenAI'] : [name];
    return aliases.some(alias => labelMatches(el, alias));
  }
  function findModel(menus, setting) {
    const matches = items(menus).filter(el => enabled(el) && !['menu', 'true'].includes(el.getAttribute('aria-haspopup')) &&
      el.getAttribute('aria-expanded') === null && labelMatches(el, setting.modelName));
    return unique(matches.filter(el => !matches.some(other => other !== el && el.contains(other))));
  }
  const enabled = el => el.getAttribute('aria-disabled') !== 'true' && !el.hasAttribute('disabled');

  // 2モデル比較の候補は、Copilot 本体のモデル選択メニューに実際に表示された項目だけを返す。
  // 読み取り中にモデル項目はクリックせず、必要なときだけモデルボタンと提供元サブメニューを開閉する。
  const exactItemLabel = el => {
    const lines = String(el.innerText || el.textContent || '').split(/\r?\n/).map(norm).filter(Boolean);
    const aria = norm(el.getAttribute('aria-label'));
    const raw = lines[0] || aria;
    return norm(raw.replace(/\s+(?:選択済み|selected)$/i, ''));
  };
  const itemLabels = el => {
    const labels = String(el.innerText || el.textContent || '').split(/\r?\n/).map(norm).filter(Boolean);
    const aria = norm(el.getAttribute('aria-label'));
    if (aria) labels.push(aria);
    return [...new Set(labels.map(x => norm(x.replace(/\s+(?:選択済み|selected)$/i, ''))).filter(Boolean))];
  };
  const knownProviders = [
    { groupName: 'Claude', providerName: 'Anthropic', labels: ['Claude', 'Anthropic'] },
    { groupName: 'GPT', providerName: 'OpenAI', labels: ['GPT', 'OpenAI'] }
  ];
  function providerDescriptor(el, childLabels) {
    const labels = itemLabels(el), children = new Set((childLabels || []).map(norm));
    for (const known of knownProviders) if (known.labels.some(label => labels.some(x => x.toLowerCase() === label.toLowerCase()))) return { groupName: known.groupName, providerName: known.providerName };
    const groupName = exactItemLabel(el);
    // 選択後の親行が子モデル名へ変わり、安定した提供元ラベルもない場合は推測しない。
    if (!groupName || children.has(groupName)) return null;
    const providerName = labels.find(x => x !== groupName && !children.has(x));
    return { groupName, providerName: providerName || groupName };
  }
  const menuOptions = menu => items([menu]).filter(el => enabled(el) && el.getAttribute('role') !== 'separator' && el.closest('[role="menu"],[role="listbox"]') === menu);
  async function readModelCatalog() {
    if (busy) return { ok: false, error: 'モデル選択の処理中です。終わってから更新してください。', models: [] };
    let button = switcher(false), openedRoot = false, before = '', root = null;
    if (!button) return { ok: false, error: '元の Copilot Chat でモデル選択ボタンを確認できませんでした。', models: [] };
    before = norm((button.getAttribute('aria-label') || '') + ' ' + (button.innerText || button.textContent || ''));
    const wasOpen = button.getAttribute('aria-expanded') === 'true';
    try {
      if (!wasOpen) {
        if (!(await authorized())) return { ok: false, error: 'この画面ではモデル選択メニューを読み取れません。', models: [] };
        const old = new Set(allMenus()); button.click(); openedRoot = true;
        for (let i = 0; i < 30 && !root; i++) { await pause(50); root = rootMenu(allMenus().filter(m => !old.has(m))) || rootMenu(allMenus()); }
      } else root = rootMenu(allMenus());
      if (!root) return { ok: false, error: 'モデル選択メニューの項目を読み取れませんでした。', models: [] };

      const out = [], seen = new Set(), add = (groupName, providerName, modelName) => {
        groupName = norm(groupName); providerName = norm(providerName); modelName = norm(modelName);
        if (!groupName || !providerName || !modelName) return;
        const key = groupName + '\n' + providerName + '\n' + modelName;
        if (!seen.has(key)) { seen.add(key); out.push({ groupName, providerName, modelName }); }
      };
      const rootRows = menuOptions(root);
      const providers = rootRows.filter(el => ['menu', 'true'].includes(el.getAttribute('aria-haspopup')) || el.getAttribute('aria-expanded') !== null);
      for (const provider of providers) {
        const beforeMenus = new Set(allMenus()), beforeRows = new Set(menuOptions(root)), wasExpanded = provider.getAttribute('aria-expanded') === 'true';
        if (!wasExpanded) {
          if (!(await authorized())) continue;
          provider.click();
          for (let i = 0; i < 12; i++) { await pause(50); if (provider.getAttribute('aria-expanded') === 'true' || allMenus().some(m => !beforeMenus.has(m))) break; }
        }
        const menus = allMenus(), nested = menus.filter(m => m !== root && (!beforeMenus.has(m) || provider.getAttribute('aria-expanded') === 'true'));
        let childRows = nested.flatMap(menuOptions);
        // 同じ role=menu 内で展開される実装では、展開操作で新たに見えた行だけを子として扱う。
        if (!childRows.length && provider.getAttribute('aria-expanded') === 'true') childRows = menuOptions(root).filter(row => !beforeRows.has(row));
        childRows = [...new Set(childRows)].filter(row => row !== provider && !['menu', 'true'].includes(row.getAttribute('aria-haspopup')) && row.getAttribute('aria-expanded') === null);
        const childLabels = childRows.map(exactItemLabel).filter(Boolean), descriptor = providerDescriptor(provider, childLabels);
        if (descriptor) for (const modelName of childLabels) add(descriptor.groupName, descriptor.providerName, modelName);
        if (!wasExpanded && provider.getAttribute('aria-expanded') === 'true' && await authorized()) { provider.click(); await pause(60); }
      }
      if (!out.length) return { ok: false, error: 'モデル選択メニューからモデル名と提供元を取得できませんでした。候補は推測しません。', models: [] };
      return { ok: true, models: out, selected: before, source: 'copilot-model-menu' };
    } catch (error) {
      return { ok: false, error: 'モデル選択メニューの読み取りに失敗しました: ' + String(error && error.message || error), models: [] };
    } finally {
      button = switcher(false) || button;
      if (openedRoot && button && button.getAttribute('aria-expanded') === 'true' && await authorized()) { button.click(); await pause(80); }
      const afterButton = switcher(false), after = afterButton ? norm((afterButton.getAttribute('aria-label') || '') + ' ' + (afterButton.innerText || afterButton.textContent || '')) : before;
      if (after && before && after !== before) {
        document.documentElement.setAttribute('data-copilot-model-catalog-error', 'selection-changed');
        throw new Error('候補の読み取り中に元のモデル選択が変わったため、候補を使用しません。');
      }
    }
  }
  try { globalThis.__cpwModelCatalog = readModelCatalog; } catch { /* ignore */ }
  let busy = false, completed = false, route = location.href, absentSince = 0, observedButton = null;
  // Once a model has been confirmed, keep it for this route even if the tab,
  // frame or switcher disappears temporarily. Only navigation or settings
  // changes may unlock the selector.
  let selectionLocked = false;
  let settingsRevision = 0;
  try {
    chrome.storage.onChanged.addListener((changes, area) => {
      if (area !== 'local' || !changes.modelSettings) return;
      const next = changes.modelSettings.newValue;
      if (!next || typeof next.modelName !== 'string' || !norm(next.modelName) || typeof next.providerName !== 'string') return;
      const newPrimary = { modelName: norm(next.modelName), providerName: norm(next.providerName) };
      const newFallback = typeof next.fallbackModelName === 'string' && norm(next.fallbackModelName) ?
        { modelName: norm(next.fallbackModelName), providerName: norm(next.fallbackProviderName) } : null;
      // Re-saving an unchanged configuration must not unlock a completed page.
      if (newPrimary.modelName === primary.modelName && newPrimary.providerName === primary.providerName &&
          newFallback?.modelName === fallback?.modelName && newFallback?.providerName === fallback?.providerName) return;
      primary = newPrimary; fallback = newFallback;
      settingsRevision++; target = primary.modelName; requested = target; completed = false; selectionLocked = false;
      document.documentElement.setAttribute('data-copilot-model-state', 'settings-updated');
    });
  } catch { extensionContextInvalidated = true; }
  let panelIntersecting = !nestedFrame;
  const visibilityObserver = nestedFrame ? new IntersectionObserver(entries => {
    for (const entry of entries) if (entry.target === document.documentElement) {
      panelIntersecting = entry.isIntersecting;
    }
  }) : null;
  visibilityObserver?.observe(document.documentElement);
  const operationIntersecting = () => panelIntersecting || exactRequestActive();
  // The narrow header hides a wrapper, not the model button itself.
  // Only expose the button's local ancestors; never resize or reveal a closed panel.
  function exposeSwitcher(button) {
    const changes = [];
    let node = button;
    for (let depth = 0; node && depth < 5; depth++, node = node.parentElement) {
      if (node.tagName === 'HEADER' || node === document.body || node === document.documentElement) break;
      const computed = getComputedStyle(node);
      for (const [property, value] of [['display', node === button ? 'inline-flex' : 'contents'], ['visibility', 'visible']]) {
        if ((property === 'display' && computed.display === 'none') ||
            (property === 'visibility' && computed.visibility === 'hidden')) {
          changes.push({ node, property, old: node.style.getPropertyValue(property), priority: node.style.getPropertyPriority(property), value });
          node.style.setProperty(property, value, 'important');
        }
      }
    }
    return () => {
      for (const change of changes.reverse()) {
        // Preserve a concurrent change made by the host page.
        if (change.node.style.getPropertyValue(change.property) !== change.value ||
            change.node.style.getPropertyPriority(change.property) !== 'important') continue;
        if (change.old) change.node.style.setProperty(change.property, change.old, change.priority);
        else change.node.style.removeProperty(change.property);
      }
    };
  }
  let userRevision = 0, lastUserAction = 0;
  for (const type of ['pointerdown', 'keydown', 'input']) document.addEventListener(type, event => {
    if (!event.isTrusted) return;
    userRevision++; lastUserAction = Date.now();
    // An explicit user action on the model selector takes precedence for this route.
    // Generic typing/clicking elsewhere should only interrupt the current attempt.
    const node = event.target?.nodeType === 1 ? event.target : event.target?.parentElement;
    const path = typeof event.composedPath === 'function' ? event.composedPath().filter(n => n && n.nodeType === 1) : [];
    const onSwitcher = path.some(switcherLike) || (node?.closest && !!node.closest('#gptModeSwitcher,button[aria-haspopup="menu"][aria-label*="モデル"],button[aria-haspopup="menu"][aria-label*="model" i]'));
    const onMenu = path.some(n => /^(menu|listbox)$/.test(n.getAttribute('role') || '')) || (node?.closest && !!node.closest('[role="menu"],[role="listbox"]'));
    if ((type === 'pointerdown' || type === 'keydown') &&
        (onSwitcher || (onMenu && switcher(nestedFrame)?.getAttribute('aria-expanded') === 'true'))) {
      completed = true; selectionLocked = true;
      userModelCaptureUntil = Date.now() + 1800;
      document.documentElement.setAttribute('data-copilot-model-state', 'user-controlled');
      const revision = userRevision;
      for (const delay of [180, 500, 1100]) setTimeout(() => captureUserModel(revision), delay);
    }
  }, true);
  const pause = ms => new Promise(resolve => setTimeout(resolve, ms));
  // Origin of the top page (e.g. Edge new tab page = https://ntp.msn.com) for embedded frames.
  function topOrigin() {
    try { const a = location.ancestorOrigins; return a && a.length ? a[a.length - 1] : null; } catch { return null; }
  }
  async function authorized() {
    const t0 = Date.now();
    try {
      const response = await runtimeSend({type: 'copilot-sol-check', documentUrl: location.href, embedded: nestedFrame, topOrigin: topOrigin()});
      document.documentElement.setAttribute('data-copilot-model-auth', JSON.stringify(response || { error: 'empty-response' }));
      diagState.authMs += Date.now() - t0;
      return response?.allowed === true;
    }
    catch (error) {
      document.documentElement.setAttribute('data-copilot-model-auth', JSON.stringify({error: String(error.message || error)}));
      diagState.authMs += Date.now() - t0;
      return false;
    }
  }
  function notice(text) {
    document.getElementById('copilot-model-status')?.remove();
    const el = document.createElement('div'); el.id = 'copilot-model-status'; el.setAttribute('role', 'status'); el.textContent = text;
    el.style.cssText = 'position:fixed;bottom:12px;right:12px;z-index:2147483647;background:#174c40;color:white;padding:10px 14px;border-radius:8px;font:13px sans-serif;max-width:280px';
    document.body.append(el); setTimeout(() => el.remove(), 6500);
  }
  const cfgPrimary = () => primary, cfgFallback = () => fallback;
  // v3.1.0: ショートカット(背景から配信)で今すぐ適用する。which: 'primary' | 'fallback'
  try {
    chrome.runtime.onMessage.addListener(message => {
      if (!['copilot-model-apply', 'copilot-model-apply-exact'].includes(message?.type)) return;
      let sw = null; try { sw = switcher(true); } catch { /* ignore */ }
      if (!sw || (!frameVisible() && message.type !== 'copilot-model-apply-exact')) return; // 厳密指定だけは背面の新規タブでも受け付ける
      if (message.type === 'copilot-model-apply-exact') {
        const m = message.model || {};
        if (!norm(m.modelName)) { notice('指定モデルの名前が空です。'); return; }
        manualExact = { modelName: norm(m.modelName), groupName: norm(m.groupName), providerName: norm(m.providerName) };
        manualPending = 'exact';
      } else {
        if (message.which === 'fallback' && !cfgFallback()) { notice('代替モデルが未設定です。拡張アイコンの設定で入力してください。'); return; }
        manualExact = null;
        manualPending = message.which === 'fallback' ? 'fallback' : 'primary';
      }
      manualExpires = Date.now() + 12000;
      completed = false; selectionLocked = false;
      document.documentElement.setAttribute('data-copilot-model-state', 'manual-requested');
      void tick();
    });
  } catch { /* ignore */ }
  async function tick() {
    if (busy) return;
    if (!operationVisible()) { if (document.hidden) returnedFromHidden = true; return; }
    const justReturned = returnedFromHidden; returnedFromHidden = false;
    if (route !== location.href) {
      route = location.href; absentSince = 0;
      const userChoosing = Date.now() < userModelCaptureUntil;
      completed = userChoosing; selectionLocked = userChoosing;
    }
    if (manualPending && Date.now() > manualExpires) {
      manualPending = null; document.documentElement.setAttribute('data-copilot-model-state', 'manual-expired');
    }
    let button = switcher(nestedFrame);
    if (!button) {
      if (!completed && !selectionLocked) diagState.state = 'switcher-not-found';
      if (!absentSince) absentSince = Date.now();
      diagState.switcherFoundAt = 0;
      if (Date.now() - absentSince >= 3000 && !completed) observedButton = null;
      return;
    }
    absentSince = 0;
    if (!diagState.switcherFoundAt) diagState.switcherFoundAt = Date.now();
    if (button !== observedButton) {
      observedButton = button;
      // A switcher redraw must not reset any completed selection or failed attempt.
    }
    if (!operationIntersecting()) return;
    const observedName = currentModelName(button);
    if (!stickyChoice && observedName) rememberSticky({ modelName: observedName, groupName: '', providerName: '' }, 'observed');
    if (selectionLocked && stickyChoice && !manualPending && Date.now() >= userModelCaptureUntil &&
        button.getAttribute('aria-expanded') !== 'true' && observedName && observedName !== stickyChoice.modelName) {
      if (!stickyMismatchAt) stickyMismatchAt = Date.now();
      // 背面タブから戻った直後、または同じ不一致が続いた場合だけ復元する。利用者が
      // モデルメニューを操作している間は上の猶予時間で必ず利用者の選択を優先する。
      if ((justReturned || Date.now() - stickyMismatchAt >= 900) && Date.now() - lastUserAction >= 900) {
        manualExact = { modelName: stickyChoice.modelName, groupName: stickyChoice.groupName || '', providerName: stickyChoice.providerName || '' };
        manualPending = 'exact'; manualExpires = Date.now() + 12000; completed = false; selectionLocked = false; stickyMismatchAt = 0;
        document.documentElement.setAttribute('data-copilot-model-state', 'sticky-restore-requested');
      }
    } else if (!observedName || !stickyChoice || observedName === stickyChoice.modelName) stickyMismatchAt = 0;
    if (selectionLocked) return;
    const isManual = !!manualPending;
    if (!isManual && !norm(cfgPrimary().modelName)) {
      document.documentElement.setAttribute('data-copilot-model-state', 'settings-missing');
      return;
    }
    if (!isManual && !(applyMode === 'always' || (applyMode === 'once' && !onceDone))) {
      document.documentElement.setAttribute('data-copilot-model-state', 'auto-off');
      return;
    }
    // 手動指定時は優先/代替を入れ替えて、以降の処理(従来の選択ロジック)をそのまま使う
    const primary = manualPending === 'exact' ? manualExact : (manualPending === 'fallback' ? cfgFallback() : cfgPrimary());
    // exact は黙って別モデルへ切り替えない。指定モデルだけを確認する。
    const fallback = (manualPending === 'fallback' || manualPending === 'exact') ? null : cfgFallback();
    if (completed) return;
    if (!enabled(button)) return;
    requested = primary.modelName;
    const verifiedGroup = norm(document.documentElement.getAttribute?.('data-copilot-model-group'));
    const verifiedProvider = norm(document.documentElement.getAttribute?.('data-copilot-model-provider'));
    const exactProviderNeedsMenu = manualPending === 'exact' && ((!!primary.groupName && verifiedGroup !== primary.groupName) || (!!primary.providerName && verifiedProvider !== primary.providerName));
    if (selected(button) && !exactProviderNeedsMenu) { rememberSticky(primary, isManual ? 'restored' : 'toolkit'); if (isManual) { manualPending = null; notice(requested + ' はすでに選択されています'); } else onceDone = true; completed = true; selectionLocked = true; document.documentElement.setAttribute('data-copilot-model-state', 'selected'); document.documentElement.setAttribute('data-copilot-model-choice', 'primary'); document.documentElement.setAttribute('data-copilot-model-group', primary.groupName || primary.providerName || ''); document.documentElement.setAttribute('data-copilot-model-provider', primary.providerName || primary.groupName || ''); return; }
    // Do not touch an already-open model menu; unrelated page menus must not block the selector.
    if (button.getAttribute('aria-expanded') === 'true' || (!isManual && Date.now() - lastUserAction < 1800)) return;
    busy = true;
    if (!isManual) onceDone = true;
    const attemptStart = Date.now(); diagState.authMs = 0; let outcome = 'ended';
    const detectMs = diagState.switcherFoundAt ? attemptStart - diagState.switcherFoundAt : null;
    const revision = userRevision, configRevision = settingsRevision, originalRoute = route;
    let opened = false, selecting = false, restoreDisplay = () => {}, deadline = Infinity;
    let fallbackApplied = !!fallback && selected(button, fallback.modelName);
    const uninterrupted = () => userRevision === revision && settingsRevision === configRevision && location.href === originalRoute && operationVisible() && operationIntersecting() &&
      (selecting || (button.isConnected && switcher(nestedFrame) === button));
    const active = () => uninterrupted() && Date.now() < deadline;
    function checkActive() {
      if (!uninterrupted()) throw new Error('interrupted');
      if (Date.now() >= deadline) throw new Error('timeout');
    }
    async function waitFor(fn) {
      while (active()) {
        const result = fn(); if (result) return result;
        await pause(Math.min(60, Math.max(1, deadline - Date.now())));
      }
      checkActive();
    }
    async function guardedClick(el) {
      checkActive();
      if (!visible(el) || !(await authorized())) throw new Error('interrupted');
      checkActive();
      el.click();
    }
    function finish(setting) {
      completed = true; selectionLocked = true; requested = setting.modelName; outcome = setting === primary ? 'selected-primary' : 'selected-fallback';
      rememberSticky(setting, isManual ? 'restored' : 'toolkit');
      document.documentElement.setAttribute('data-copilot-model-state', 'selected');
      document.documentElement.setAttribute('data-copilot-model-choice', setting === primary ? 'primary' : 'fallback');
      document.documentElement.setAttribute('data-copilot-model-group', setting.groupName || setting.providerName || '');
      document.documentElement.setAttribute('data-copilot-model-provider', setting.providerName || setting.groupName || '');
      notice(requested + ' を選択しました' + (setting === fallback ? '（3秒以内に優先モデルを確認できなかったため代替）' : '（優先）'));
    }
    try {
      if (!(await authorized()) || !active()) { outcome = 'auth-denied-or-interrupted'; document.documentElement.setAttribute('data-copilot-model-state', 'waiting-or-outside-sites'); return; }
      if (nestedFrame && !visible(button)) restoreDisplay = exposeSwitcher(button);
      if (!visible(button)) return;
      deadline = Date.now() + (isManual ? 10000 : 3000);
      let root = null;
      async function openRoot() {
        if (root && visible(root) && allMenus().length) return;
        button = switcher(nestedFrame) || button; observedButton = button;
        if (!visible(button) && nestedFrame) {
          const previousRestore = restoreDisplay, restore = exposeSwitcher(button);
          restoreDisplay = () => { restore(); previousRestore(); };
        }
        const before = new Set(allMenus());
        await guardedClick(button); opened = true;
        root = await waitFor(() => rootMenu(allMenus().filter(menu => !before.has(menu))));
      }
      async function scan(setting) {
        await openRoot();
        const scanUntil = Math.min(deadline, Date.now() + 350);
        let provider = null;
        if (setting.groupName || setting.providerName) {
          provider = unique(items([root]).filter(el => enabled(el) &&
            (!setting.groupName || providerMatches(el, setting.groupName)) &&
            (!setting.providerName || providerMatches(el, setting.providerName))));
          if (!provider) return null;
          if (provider.getAttribute('aria-expanded') !== 'true') await guardedClick(provider);
        }
        do {
          checkActive();
          // Provider first, then model. Never select a similarly named option under a different provider.
          const menus = allMenus();
          let candidateMenus = menus;
          if (provider) {
            const nested = menus.filter(menu => menu !== root && !menu.contains(provider));
            candidateMenus = nested.length ? nested : menus.filter(menu => menu !== root);
            // Office web apps sometimes render provider options inside the SAME
            // role=menu instead of a separate submenu. Search that menu only
            // after the provider has explicitly been expanded.
            if (!candidateMenus.length && provider.getAttribute('aria-expanded') === 'true') candidateMenus = [root];
          }
          const option = findModel(candidateMenus, setting);
          if (option) return { option, setting };
          await pause(Math.min(60, Math.max(1, deadline - Date.now())));
        } while (active() && Date.now() < scanUntil);
        return null;
      }
      while (active()) {
        let found = await scan(primary);
        if (!found && !fallbackApplied && fallback) found = await scan(fallback);
        if (found) {
          requested = found.setting.modelName;
          button = switcher(nestedFrame) || button;
          if (!selected(button)) {
            // Mark selection pending before clicking: host UI may synchronously replace the switcher.
            selecting = true; await guardedClick(found.option);
            await waitFor(() => { const el = switcher(nestedFrame); return el && selected(el, found.setting.modelName); });
          }
          if (found.setting === primary) { finish(primary); return; }
          fallbackApplied = true;
          document.documentElement.setAttribute('data-copilot-model-state', 'fallback-checking-primary');
          notice(requested + ' を仮選択しました（代替）。残り時間で優先モデルを確認します。');
          root = null;
          button = switcher(nestedFrame) || button; observedButton = button;
        }
        await pause(Math.min(60, Math.max(1, deadline - Date.now())));
      }
      checkActive();
    } catch (error) {
      outcome = error.message;
      if (error.message === 'timeout') {
        const current = switcher(nestedFrame);
        // A timed-out request may have been interrupted by settings or navigation changes.
        if (settingsRevision !== configRevision || location.href !== originalRoute || userRevision !== revision) return;
        if (current && selected(current, primary.modelName)) finish(primary);
        else if (fallbackApplied && current && selected(current, fallback.modelName)) finish(fallback);
        else { completed = true; document.documentElement.setAttribute('data-copilot-model-state', 'timed-out'); notice(isManual ? '10秒以内にモデルを確認できませんでした。もう一度ショートカットを押してください。' : '3秒以内に設定したモデルを確認できませんでした。現在のモデルを維持します。'); }
      } else if (error.message !== 'interrupted') {
        document.documentElement.setAttribute('data-copilot-model-state', 'model-menu-unavailable');
        completed = true; notice(target + ' を自動選択できませんでした。モデルメニューと設定を確認してください。');
      } else if (userRevision !== revision) completed = true;
    } finally {
      try {
      if (opened && operationVisible() && operationIntersecting() && userRevision === revision && settingsRevision === configRevision && location.href === originalRoute && visible(button) &&
          button.getAttribute('aria-expanded') === 'true' && await authorized() && userRevision === revision && settingsRevision === configRevision &&
          location.href === originalRoute && visible(button)) button.click();
      } finally {
         restoreDisplay(); busy = false; manualPending = null; manualExact = null;
        diagState.timings.push({ at: new Date().toISOString(), trigger: isManual ? 'manual' : 'auto', mode: applyMode, target: primary.modelName,
          outcome, totalMs: Date.now() - attemptStart, authMs: diagState.authMs, detectMs });
        if (diagState.timings.length > 20) diagState.timings.shift();
        report(true);
      }
    }
  }
  setInterval(() => void tick(), 1200);
  void tick();
})();

