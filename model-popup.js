(() => {
  'use strict';
  const DEFAULT_SITES = ['m365.cloud.microsoft', '*.cloud.microsoft', '*.office.com', '*.office365.com', '*.microsoft365.com', '*.teams.microsoft.com', '*.powerapps.com', '*.powerautomate.com', 'ntp.msn.com'];
  const NEW_DEFAULT_SITES = ["*.cloud.microsoft", "*.office.com", "*.office365.com", "*.microsoft365.com", "*.teams.microsoft.com", "*.powerapps.com", "*.powerautomate.com"];
  const form = document.getElementById('ms-settings-form');
  const fields = document.getElementById('ms-fields');
  const model = document.getElementById('model-name');
  const provider = document.getElementById('provider-name');
  const fallbackModel = document.getElementById('fallback-model-name');
  const fallbackProvider = document.getElementById('fallback-provider-name');
  const saveButton = document.getElementById('model-save');
  const saveStatus = document.getElementById('model-save-status');
  let savedSignature = null;
  const settingsValue = () => ({ modelName: norm(model.value), providerName: norm(provider.value),
    fallbackModelName: norm(fallbackModel.value), fallbackProviderName: norm(fallbackProvider.value) });
  function saveState(state, text) {
    saveButton.dataset.state = state;
    saveButton.textContent = ({ saved: '✓ 保存済み', dirty: '変更を保存', saving: '保存中…', error: 'もう一度保存' })[state];
    saveStatus.dataset.state = state; saveStatus.textContent = text;
    saveButton.disabled = state === 'saving';
  }
  for (const input of [model, provider, fallbackModel, fallbackProvider]) input.addEventListener('input', () => {
    const dirty = JSON.stringify(settingsValue()) !== savedSignature;
    saveState(dirty ? 'dirty' : 'saved', dirty ? '未保存の変更があります。' : '保存済みの設定です。');
  });
  const status = document.getElementById('ms-status');
  const siteForm = document.getElementById('site-form');
  const siteInput = document.getElementById('site-input');
  const siteList = document.getElementById('site-list');
  const siteAdd = document.getElementById('site-add');
  let sites = [];
  let editing = false;
  const norm = value => value.replace(/\s+/g, ' ').trim();
  function message(text, error = false) { status.textContent = text; status.dataset.error = String(error); }
  const HOST_RE = /^(?:[a-z0-9](?:[a-z0-9-]*[a-z0-9])?\.)+[a-z0-9](?:[a-z0-9-]*[a-z0-9])?$/i;
  function parseHost(value) {
    const text = value.trim();
    if (!text || /\s/.test(text)) throw new Error('ホスト名・*.ドメイン・HTTPS URLを入力してください。');
    const wildcard = text.startsWith('*.');
    let hostname;
    if (wildcard) {
      hostname = text.slice(2);
      if (hostname.includes('/') || hostname.includes(':') || hostname.includes('*')) throw new Error('ワイルドカードは *.example.com の形式で入力してください。');
    } else {
      let url;
      try { url = new URL(text.includes('://') ? text : `https://${text}`); }
      catch { throw new Error('有効なホスト名またはHTTPS URLを入力してください。'); }
      if (url.protocol !== 'https:' || url.username || url.password || url.port) throw new Error('HTTPSサイトのホスト名を指定してください。');
      hostname = url.hostname;
    }
    if (!HOST_RE.test(hostname) || hostname.length > 253) throw new Error('有効なドメイン名を指定してください。');
    return (wildcard ? '*.' : '') + hostname.toLowerCase();
  }
  function renderSites() {
    siteList.replaceChildren();
    for (const host of sites) {
      const li = document.createElement('li');
      const name = document.createElement('span'); name.className = 'site-host'; name.textContent = host;
      const button = document.createElement('button'); button.type = 'button'; button.className = 'remove'; button.textContent = '削除';
      button.disabled = editing;
      button.addEventListener('click', () => void removeSite(host));
      li.append(name, button); siteList.append(li);
    }
    if (!sites.length) { const li = document.createElement('li'); li.textContent = '登録サイトはありません'; siteList.append(li); }
  }
  async function saveSites(next) {
    await chrome.storage.local.set({ targetSites: next });
    const result = await chrome.runtime.sendMessage({ type: 'copilot-sync-sites' });
    sites = next;
    renderSites();
    if (!result?.ok) throw new Error('サイト設定は保存されましたが、対象ページへの反映に失敗しました。拡張機能を再読み込みし、対象ページも再読み込みしてください。');
  }
  async function removeSite(host) {
    if (editing) return;
    editing = true; renderSites(); siteAdd.disabled = true;
    try { await saveSites(sites.filter(s => s !== host)); message('対象サイトを削除しました。対象ページを再読み込みしてください。'); }
    catch (e) { message(e.message || '削除できませんでした。', true); }
    finally { editing = false; siteAdd.disabled = false; renderSites(); }
  }
  siteForm.addEventListener('submit', async event => {
    event.preventDefault();
    if (editing) return;
    let host;
    try { host = parseHost(siteInput.value); } catch (e) { message(e.message, true); return; }
    if (sites.includes(host)) { message('既に登録されています。', true); return; }
    editing = true; siteAdd.disabled = true; renderSites();
    try {
      // Request the narrow host permission only when the user chooses to add the site.
      if (!DEFAULT_SITES.includes(host)) {
        const granted = await chrome.permissions.request({ origins: [`https://${host}/*`] });
        if (!granted) { message('サイトへのアクセス権限が許可されませんでした。', true); return; }
      }
      await saveSites([...sites, host]);
      siteInput.value = '';
      message('対象サイトを追加しました。対象ページを再読み込みしてください。');
    } catch (e) { message(e.message || '追加できませんでした。', true); }
    finally { editing = false; siteAdd.disabled = false; renderSites(); }
  });
  form.addEventListener('submit', async event => {
    event.preventDefault();
    if (fields.disabled) return;
    const settings = settingsValue();
    if (!settings.modelName) { saveState('error', 'モデル名を入力してください。'); model.focus(); return; }
    fields.disabled = true;
    saveState('saving', 'モデル設定を保存しています…');
    try {
      await chrome.storage.local.set({ modelSettings: settings });
      // chrome.storage.local.set() resolves only after the browser accepts the write.
      // An immediate JSON-string comparison can report a false failure when
      // another popup or an external change updates the value concurrently.
      savedSignature = JSON.stringify(settings);
      saveState('saved', '✓ 保存しました（' + new Date().toLocaleTimeString('ja-JP', { hour: '2-digit', minute: '2-digit', second: '2-digit' }) + '）。対象ページを再読み込みしてください。');
    }
    catch (error) { saveState('error', '保存できませんでした：' + (error.message || String(error))); }
    finally { fields.disabled = false; }
  });
  async function load() {
    try {
      const stored = await chrome.storage.local.get(['modelSettings','targetSites','v08DefaultsApplied','v198NtpApplied']);
      const settings = stored.modelSettings === undefined ? globalThis.COPILOT_MODEL_CONFIG : stored.modelSettings;
      const validSettings = settings && typeof settings.modelName === 'string' && typeof settings.providerName === 'string' && norm(settings.modelName);
      if (validSettings) {
        model.value = settings.modelName; provider.value = settings.providerName;
        fallbackModel.value = typeof settings.fallbackModelName === 'string' ? settings.fallbackModelName : '';
        fallbackProvider.value = typeof settings.fallbackProviderName === 'string' ? settings.fallbackProviderName : '';
      } else { message('モデル設定が不正です。修正して保存してください。', true); }
      sites = stored.targetSites === undefined ? [...DEFAULT_SITES] : stored.targetSites;
      if (!stored.v08DefaultsApplied || !stored.v198NtpApplied) {
        // One-time additions (v0.8 defaults, v1.9.8 Edge new tab page). Later removals are respected.
        sites = [...new Set([...sites, ...(stored.v08DefaultsApplied ? [] : NEW_DEFAULT_SITES), ...(stored.v198NtpApplied ? [] : ['ntp.msn.com'])])];
        await chrome.storage.local.set({ targetSites: sites, v08DefaultsApplied: true, v198NtpApplied: true });
        await chrome.runtime.sendMessage({ type: 'copilot-sync-sites' });
      }
      if (!Array.isArray(sites)) throw new Error('サイト設定が不正です。');
      sites = [...new Set(sites.filter(s => typeof s === 'string').map(s => { try { return parseHost(s); } catch { return null; } }).filter(Boolean))];
      renderSites(); fields.disabled = false; message('');
      if (!validSettings) saveState('error', '保存設定を読み取れませんでした。修正して保存してください。');
      else if (stored.modelSettings === undefined) saveState('dirty', '初期値を表示しています。保存して適用してください。');
      else {
        savedSignature = JSON.stringify(settingsValue());
        saveState('saved', '保存済みの設定を読み込みました。');
      }
    } catch (e) { message(e.message || '設定を読み込めませんでした。', true); siteAdd.disabled = true; }
  }
  void load();

  // v3.1.0: 適用モードの選択(自動では選ばない / ページ表示後に1回 / 常に自動)。変更はすぐ保存される
  (async () => {
    const wrap = document.createElement('div');
    wrap.innerHTML = '<h2>適用モード</h2><label for="apply-mode">モデルを選ぶタイミング</label>' +
      '<select id="apply-mode"><option value="off">自動では選ばない(ショートカットのみ)</option>' +
      '<option value="once">ページ表示後に1回だけ自動で選ぶ</option><option value="always">常に自動で選ぶ(従来の動作)</option></select>' +
      '<p class="hint">Alt+Shift+M：優先モデルを今すぐ適用 ／ Alt+Shift+Q：代替モデルを今すぐ適用。キーは chrome://extensions/shortcuts(Edge は edge://extensions/shortcuts)で変更できます。</p>';
    form.parentNode.insertBefore(wrap, form);
    const sel = wrap.querySelector('#apply-mode');
    try { sel.value = (await chrome.storage.local.get('modelApplyMode')).modelApplyMode || 'off'; } catch { sel.value = 'off'; }
    sel.addEventListener('change', () => { void chrome.storage.local.set({ modelApplyMode: sel.value }); });
  })();
})();
