(() => {
  const $ = (id) => document.getElementById(id);
  const docs = { overview: { file: 'README.md', title: '概要' }, changelog: { file: 'CHANGELOG.md', title: '更新履歴' }, spec: { file: 'SPECIFICATION.md', title: '機能・仕様' } };
  const safeHref = (raw) => {
    if (String(raw || '').startsWith('#')) return String(raw);
    try { const u = new URL(String(raw || ''), location.href); return /^(https?:|mailto:)$/.test(u.protocol) ? u.href : ''; } catch (_) { return ''; }
  };
  function inline(text, host) {
    const re = /(`[^`]+`|\*\*[^*]+\*\*|~~[^~]+~~|\*[^*]+\*|\[[^\]]+\]\([^)]+\))/g;
    let at = 0, m;
    while ((m = re.exec(text))) {
      if (m.index > at) host.append(document.createTextNode(text.slice(at, m.index)));
      const token = m[0];
      if (token[0] === '`') { const el = document.createElement('code'); el.textContent = token.slice(1, -1); host.append(el); }
      else if (token.startsWith('**')) { const el = document.createElement('strong'); inline(token.slice(2, -2), el); host.append(el); }
      else if (token.startsWith('~~')) { const el = document.createElement('del'); inline(token.slice(2, -2), el); host.append(el); }
      else if (token[0] === '*') { const el = document.createElement('em'); inline(token.slice(1, -1), el); host.append(el); }
      else {
        const lm = token.match(/^\[([^\]]+)\]\(([^)]+)\)$/), href = lm && safeHref(lm[2]);
        if (href) { const a = document.createElement('a'); a.textContent = lm[1]; a.href = href; if (!href.startsWith('#')) { a.target = '_blank'; a.rel = 'noopener'; } host.append(a); }
        else host.append(document.createTextNode(lm ? lm[1] : token));
      }
      at = re.lastIndex;
    }
    if (at < text.length) host.append(document.createTextNode(text.slice(at)));
  }
  const tableCells = (line) => line.trim().replace(/^\||\|$/g, '').split('|').map((x) => x.trim());
  const isTableRule = (line) => tableCells(line).every((x) => /^:?-{3,}:?$/.test(x));
  function renderMarkdown(source, root) {
    root.textContent = '';
    const lines = String(source || '').replace(/\r\n?/g, '\n').split('\n');
    for (let i = 0; i < lines.length;) {
      const line = lines[i];
      if (!line.trim()) { i++; continue; }
      if (/^```/.test(line)) {
        const lang = line.slice(3).trim(), body = []; i++;
        while (i < lines.length && !/^```/.test(lines[i])) body.push(lines[i++]);
        if (i < lines.length) i++;
        const pre = document.createElement('pre'), code = document.createElement('code'); if (lang) code.dataset.language = lang; code.textContent = body.join('\n'); pre.append(code); root.append(pre); continue;
      }
      const hm = line.match(/^(#{1,6})\s+(.+)$/);
      if (hm) { const h = document.createElement('h' + hm[1].length); inline(hm[2], h); root.append(h); i++; continue; }
      if (/^\s*(?:---+|___+)\s*$/.test(line)) { root.append(document.createElement('hr')); i++; continue; }
      if (line.includes('|') && i + 1 < lines.length && lines[i + 1].includes('|') && isTableRule(lines[i + 1])) {
        const table = document.createElement('table'), head = document.createElement('thead'), hr = document.createElement('tr');
        tableCells(line).forEach((x) => { const th = document.createElement('th'); inline(x, th); hr.append(th); }); head.append(hr); table.append(head); i += 2;
        const body = document.createElement('tbody');
        while (i < lines.length && lines[i].includes('|') && lines[i].trim()) { const tr = document.createElement('tr'); tableCells(lines[i++]).forEach((x) => { const td = document.createElement('td'); inline(x, td); tr.append(td); }); body.append(tr); }
        table.append(body); root.append(table); continue;
      }
      const lm = line.match(/^\s*([-+*]|\d+\.)\s+(.+)$/);
      if (lm) {
        const ordered = /\d+\./.test(lm[1]), list = document.createElement(ordered ? 'ol' : 'ul');
        while (i < lines.length) { const m = lines[i].match(/^\s*([-+*]|\d+\.)\s+(.+)$/); if (!m || /\d+\./.test(m[1]) !== ordered) break; const li = document.createElement('li'); inline(m[2], li); list.append(li); i++; }
        root.append(list); continue;
      }
      if (/^>\s?/.test(line)) { const q = document.createElement('blockquote'), xs = []; while (i < lines.length && /^>\s?/.test(lines[i])) xs.push(lines[i++].replace(/^>\s?/, '')); inline(xs.join('\n'), q); root.append(q); continue; }
      const p = document.createElement('p'), xs = [line]; i++;
      while (i < lines.length && lines[i].trim() && !/^(#{1,6})\s|^```|^\s*([-+*]|\d+\.)\s+|^>\s?/.test(lines[i]) && !(lines[i].includes('|') && i + 1 < lines.length && isTableRule(lines[i + 1]))) xs.push(lines[i++]);
      inline(xs.join(' '), p); root.append(p);
    }
  }
  async function show(which) {
    const key = docs[which] ? which : 'overview';
    const doc = docs[key];
    Object.keys(docs).forEach((name) => {
      $(name).classList.toggle('on', name === key);
      $(name).setAttribute('aria-pressed', String(name === key));
    });
    $('status').textContent = doc.title + ' を読み込み中…'; $('content').textContent = '';
    try {
      const response = await fetch(chrome.runtime.getURL(doc.file), { cache: 'no-store' });
      if (!response.ok) throw new Error('HTTP ' + response.status);
      renderMarkdown(await response.text(), $('content')); $('status').textContent = doc.title;
      const u = new URL(location.href); u.searchParams.set('doc', key); history.replaceState(null, '', u);
      document.title = doc.title + ' | Copilot Chat Toolkit';
    } catch (error) { $('status').textContent = doc.title + ' を読み込めませんでした。'; $('content').textContent = String(error && error.message || error); }
  }
  Object.keys(docs).forEach((name) => $(name).addEventListener('click', () => show(name)));
  show(new URL(location.href).searchParams.get('doc') || 'overview');
})();
