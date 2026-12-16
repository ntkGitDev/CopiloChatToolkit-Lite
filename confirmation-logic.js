// M365 確認カード本文と直前の送信文を安全に照合する純粋ロジック。
// DOM 構造・ボタン構成の検証とクリックは workflow-tools.js 側で行う。
(() => {
  if (globalThis.CPW_CONFIRMATION_LOGIC) return;
  const VERSION = "3.0.0";
  const MIN_BODY_LENGTH = 3;
  const PLACEHOLDER = /\{\{\s*([^{}]{1,80}?)\s*\}\}/g;
  const canon = (value) => String(value == null ? "" : value).normalize("NFKC")
    .replace(/[\u200b\ufeff]/g, "").replace(/\s+/g, "")
    .replace(/[：﹕]/g, ":").replace(/[，､]/g, ",").replace(/[。｡]/g, ".")
    .replace(/[‐‑‒–—―ー]/g, "-").trim();
  const esc = (value) => String(value).replace(/[.*+?^${}()|[\]\\]/g, "\\$&");

  // 旧 API は、保存済みの実行記録や既存テストとの互換のため残す。
  // 自動承認で項目を特定する条件には使用しない。
  function matchTemplate(template, prompt) {
    const raw = String(template || ""), names = [], statics = [];
    let at = 0, m;
    PLACEHOLDER.lastIndex = 0;
    while ((m = PLACEHOLDER.exec(raw))) {
      statics.push(canon(raw.slice(at, m.index)));
      names.push(String(m[1] || "").trim());
      at = m.index + m[0].length;
    }
    statics.push(canon(raw.slice(at)));
    if (!names.length || names.some((x) => !x)) return null;
    const source = "^" + statics.map((s, i) => esc(s) + (i < names.length ? "(.+?)" : "")).join("") + "$";
    let hit;
    try { hit = new RegExp(source, "u").exec(canon(prompt)); } catch (_) { return null; }
    if (!hit) return null;
    const values = {}, ordered = [];
    for (let i = 0; i < names.length; i++) {
      const value = hit[i + 1];
      if (!value || /\{\{[^{}]+\}\}/.test(value)) return null;
      if (Object.prototype.hasOwnProperty.call(values, names[i]) && canon(values[names[i]]) !== canon(value)) return null;
      values[names[i]] = value;
      ordered.push({ name: names[i], value });
    }
    return { template: raw, values, ordered, staticLength: statics.reduce((n, x) => n + x.length, 0) };
  }

  function matchPrompt(catalog, prompt, hintKey) {
    const candidates = new Map();
    for (const domain of (catalog && Array.isArray(catalog.domains) ? catalog.domains : [])) {
      for (const item of (Array.isArray(domain.items) ? domain.items : [])) {
        if (!item || item.deleted || !Array.isArray(item.prompts)) continue;
        const key = String(domain.id || "") + "/" + String(item.id || "");
        for (const template of item.prompts) {
          const matched = matchTemplate(template, prompt);
          if (!matched) continue;
          const row = { key, domain, item, ...matched };
          const prior = candidates.get(key);
          if (!prior || row.staticLength > prior.staticLength) candidates.set(key, row);
        }
      }
    }
    const rows = [...candidates.values()];
    if (!rows.length) return { status: "unmatched", matches: [] };
    if (hintKey) {
      const hinted = rows.filter((x) => x.key === hintKey);
      if (hinted.length === 1) return { status: "matched", match: hinted[0], matches: rows };
    }
    return rows.length === 1 ? { status: "matched", match: rows[0], matches: rows }
      : { status: "ambiguous", matches: rows };
  }

  const foldKana = (value) => Array.from(String(value || ""), (ch) => {
    const n = ch.codePointAt(0);
    return n >= 0x30a1 && n <= 0x30f6 ? String.fromCodePoint(n - 0x60) : ch;
  }).join("");
  // 本文対応確認用。全角半角・大小文字・ひらがな/カタカナ・空白・改行・句読点・引用符を吸収する。
  // Unicode の句読点は除くが、絵文字など本文そのものになり得る記号は消さない。
  const contentCanon = (value) => foldKana(String(value == null ? "" : value).normalize("NFKC"))
    .toLocaleLowerCase().replace(/[\u200b-\u200d\ufeff\ufe0e\ufe0f]/g, "")
    .replace(/[\s\p{Z}\p{P}]+/gu, "")
    .trim();
  function promptContainsBody(body, prompt) {
    const normalizedBody = contentCanon(body), normalizedPrompt = contentCanon(prompt);
    const length = Array.from(normalizedBody).length;
    const reason = !normalizedBody ? "empty-body" : length < MIN_BODY_LENGTH ? "body-too-short"
      : !normalizedPrompt ? "empty-prompt" : normalizedPrompt.includes(normalizedBody) ? "matched" : "not-contained";
    return { ok: reason === "matched", reason, length, minLength: MIN_BODY_LENGTH, normalizedBody, normalizedPrompt };
  }

  const headerText = (value) => String(value || "").normalize("NFKC").replace(/\s+/g, " ").trim().replace(/[：:]$/, "");
  function headerKind(value) {
    const text = headerText(value);
    if (text === "このメッセージを送信することを確認してください") return "teams-post";
    if (/^Please confirm (?:that )?you want to send this message$/i.test(text)) return "teams-post";
    return "";
  }
  function catalogItem(catalog, key) {
    const wanted = String(key || "");
    for (const domain of (catalog && Array.isArray(catalog.domains) ? catalog.domains : [])) {
      for (const item of (Array.isArray(domain.items) ? domain.items : [])) {
        const rowKey = String(domain.id || "") + "/" + String(item && item.id || "");
        if (rowKey === wanted && item && !item.deleted) return { key: rowKey, domain, item };
      }
    }
    return null;
  }
  function matchesDeclaredHeading(item, header) {
    const patterns = item && item.confirmation && Array.isArray(item.confirmation.headingPatterns) ? item.confirmation.headingPatterns : [];
    const text = headerText(header);
    return patterns.some((pattern) => {
      if (!pattern) return false;
      if (typeof pattern === "string") return headerText(pattern) === text;
      if (pattern && typeof pattern === "object" && typeof pattern.source === "string") {
        try { return new RegExp(pattern.source, pattern.flags || "i").test(text); } catch (_) { return false; }
      }
      return false;
    });
  }
  function identifyCard(catalog, card) {
    const header = card && card.header || "", kind = headerKind(header);
    // 実画面で確認できた Teams 投稿カードの固有見出し。
    if (kind === "teams-post") {
      const match = catalogItem(catalog, "teams/post");
      return match ? { status: "matched", kind, match, source: "known-heading" }
        : { status: "unmatched", kind, matches: [], reason: "catalog-item-missing" };
    }
    // 今後、実画面で確認済みの見出しをカタログへ追加した項目だけを対象にできる拡張口。
    const rows = [];
    for (const domain of (catalog && Array.isArray(catalog.domains) ? catalog.domains : [])) {
      for (const item of (Array.isArray(domain.items) ? domain.items : [])) {
        if (item && !item.deleted && matchesDeclaredHeading(item, header)) rows.push({ key: String(domain.id || "") + "/" + String(item.id || ""), domain, item });
      }
    }
    if (rows.length === 1) return { status: "matched", kind: "catalog-heading", match: rows[0], source: "catalog-heading" };
    return rows.length > 1 ? { status: "ambiguous", kind: "catalog-heading", matches: rows }
      : { status: "unmatched", kind: "", matches: [] };
  }

  // 旧 API は従来どおり、テンプレートから抽出した値との一致を返す。
  // 新しい自動承認経路では promptContainsBody を直接使う。
  function japaneseNumber(value) {
    const text = String(value || "").normalize("NFKC");
    if (/^\d+$/.test(text)) return Number(text);
    const digit = { 〇: 0, 零: 0, 一: 1, 二: 2, 三: 3, 四: 4, 五: 5, 六: 6, 七: 7, 八: 8, 九: 9 };
    if (Object.prototype.hasOwnProperty.call(digit, text)) return digit[text];
    const m = text.match(/^([一二三四五六七八九]?)(十)([一二三四五六七八九]?)$/);
    if (m) return (m[1] ? digit[m[1]] : 1) * 10 + (m[3] ? digit[m[3]] : 0);
    return NaN;
  }
  const unquote = (value) => {
    const s = String(value || "").trim(), m = s.match(/^[「『“\"']([\s\S]*?)[」』”\"']$/);
    return m ? m[1] : s;
  };
  function valueVariants(value) {
    const raw = String(value || "").trim(), out = new Set([canon(raw), canon(unquote(raw))]);
    const m = raw.match(/^([\s\S]+?)という([0-9０-９一二三四五六七八九十]+)文字$/);
    if (m) {
      const inner = unquote(m[1]), count = japaneseNumber(m[2]);
      if (Number.isFinite(count) && Array.from(inner.replace(/\s+/g, "")).length === count) out.add(canon(inner));
    }
    return [...out].filter(Boolean);
  }
  function bodyMatch(body, promptMatch) {
    const bodyValues = new Set(valueVariants(body)), hits = [];
    for (const row of (promptMatch && Array.isArray(promptMatch.ordered) ? promptMatch.ordered : [])) {
      if (valueVariants(row.value).some((v) => bodyValues.has(v))) hits.push({ name: row.name, value: row.value });
    }
    return { ok: hits.length > 0, hits };
  }

  globalThis.CPW_CONFIRMATION_LOGIC = Object.freeze({ VERSION, MIN_BODY_LENGTH, canon, contentCanon, matchTemplate, matchPrompt, promptContainsBody, valueVariants, bodyMatch, headerKind, identifyCard });
})();
