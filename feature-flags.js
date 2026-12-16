// 機能のオン・オフ（カプセル単位・機能単位）と、機能の検索。
// 保存先は chrome.storage.sync の cpwFeatures（{ 機能ID: true/false }）。
// 画面（content script）・設定メニュー（popup）・背景（background）の3か所で同じ定義を使う。
// オフにした機能は、表示を隠すだけでなく、その機能の処理（送信・記録・予約実行など）も止める。
(() => {
  if (globalThis.cpwFeatures) return;
  const KEY = "cpwFeatures";
  // Lite 版：機能を絞った版。ここに挙げた機能は、保存値に関係なく常にオフで、設定画面にも出さない。
  // 外した機能：見た目（テーマ）、予約実行、目次、ミニマップ、先頭・前回の位置・未読へ移動、
  // 会話全体の応答時間の合計、会話全体の文字数の合計（totalChars）。
  const LITE = true;
  const LOCKED_OFF = new Set(["schedule", "toc", "minimap", "jump", "totalTime", "totalChars"]);

  // kind: capsule = 入力欄の上のカプセル / feature = カプセルの中などにある機能
  // def: 初期値。会話全体の応答時間の合計だけ、初期値をオフにする。
  const LIST = [
    { id: "queue", kind: "capsule", label: "⏳ 順番待ち・チェーン", desc: "応答中に Tab で順番待ちに入れ、順に自動で送ります。オフにすると、順番待ちの送信も止まります。",
      keys: ["順番待ち", "キュー", "queue", "tab", "自動送信", "チェーン"] },
    { id: "tool", kind: "capsule", label: "🔎 M365呼び出し", desc: "Copilot でできることの一覧と文例。確認カードの自動承認（実験的機能）もここに含まれ、オフにすると自動承認も止まります。",
      keys: ["m365", "呼び出し", "文例", "カタログ", "ツール", "確認カード", "自動承認", "メール", "予定", "teams", "sharepoint", "onedrive"] },
    { id: "compare", kind: "capsule", label: "⚖ 2モデル・回答比較", desc: "同じ質問を2つのモデルで実行し、回答を比べます。",
      keys: ["比較", "2モデル", "モデル", "compare", "回答比較"] },
    { id: "zip", kind: "capsule", label: "🗜 ZIPツール", desc: "ZIP を構造アップロード・選んで添付します。",
      keys: ["zip", "ジップ", "解凍", "圧縮", "添付", "構造", "アップロード", "選んで添付"] },
    { id: "chain", kind: "feature", parent: "queue", label: "チェーン", desc: "保存した手順をまとめて順に送ります。",
      keys: ["チェーン", "chain", "手順", "連続", "テンプレート"] },
    { id: "batch", kind: "feature", parent: "queue", label: "一括実行", desc: "複数の Microsoft 365 タブへ、同じプロンプトやチェーンを実行します。",
      keys: ["一括", "一括実行", "batch", "複数", "タブ", "更新履歴"] },
    { id: "schedule", kind: "feature", parent: "batch", label: "スケジュール（予約実行）", desc: "保存した一括実行を、決まった時刻に自動で実行します。オフにすると、予約の実行も止まります。",
      keys: ["スケジュール", "予約", "予約実行", "schedule", "定期", "毎日", "毎週", "時刻", "アラーム"] },
    { id: "runlog", kind: "feature", parent: "queue", label: "実行記録・再現", desc: "順番待ち・チェーンの実行を記録し、Markdown や再現パックに保存します。オフにすると、記録も止まります。",
      keys: ["実行記録", "記録", "ログ", "再現", "再現パック", "run", "log"] },
    // 会話の右の列（目次の列）。以前は「目次」「ミニマップ」の2つのチェックで列全体を出し入れしていたため、
    // チェックの名前と実際に消える部品がずれていた。部品ごとに分け、消えるものを説明に書く。
    { id: "toc", kind: "rail", label: "目次", desc: "会話の右に、発言・見出しの目印の列と［前へ］［次へ］のボタンを出します。",
      keys: ["目次", "見出し", "前へ", "次へ", "目印", "移動"] },
    { id: "minimap", kind: "rail", label: "ミニマップ", desc: "会話の右の列に、会話全体を一覧するミニマップのボタンを出します。",
      keys: ["ミニマップ", "一覧", "マップ", "map"] },
    { id: "jump", kind: "rail", label: "先頭・前回の位置・未読へ移動", desc: "会話の右の列に、先頭へ移動・前回の位置へ戻る・未読の位置へ移動のボタンを出します。",
      keys: ["先頭", "上へ", "前回の位置", "未読", "戻る", "移動", "スクロール"] },
    { id: "export", kind: "rail", label: "書き出し（Markdown・HTML）", desc: "会話の右の列に、会話全体を Markdown・HTML で書き出すボタンを出します。",
      keys: ["書き出し", "ダウンロード", "html", "markdown", "保存", "エクスポート"] },
    { id: "totalTime", kind: "rail", label: "会話全体の応答時間の合計", def: false,
      desc: "会話の右の列の上に、読み込んだ会話の応答時間の合計を出します。オフのときは時間の合計を出さず、作業時間の計測も止め、文字数の合計だけを出します（右の列の部品がすべてオフのときは、文字数の合計も出ません）。",
      keys: ["応答時間", "合計", "時間", "集計", "生成時間", "⏱"] },
  ];

  // オン・オフはないが、検索から呼び出せるもの。feature を持つものは、その機能がオフなら呼び出さない。
  // where: page = 入力欄のある画面で開く / popup = 設定メニューの中で開く
  const EXTRA = [
    { id: "zip-structure", feature: "zip", where: "page", open: "zip", mode: "structure", label: "ZIPツール：構造アップロード", keys: ["構造", "アップロード", "onedrive", "再構成", "フォルダー"] },
    { id: "zip-select", feature: "zip", where: "page", open: "zip", mode: "select", label: "ZIPツール：選んで添付", keys: ["選んで添付", "選択", "一部", "チェック", "解凍", "添付", "展開", "すべて"] },
    { id: "actionlog", feature: "batch", where: "page", open: "actionlog", label: "一括実行：更新履歴", keys: ["更新履歴", "更新系", "ログ", "履歴"] },
    { id: "zip-password", where: "popup", page: "toolkit", anchor: "zipPw1", label: "ZIPツールのパスワード", keys: ["パスワード", "zip", "暗号"] },
    { id: "look", where: "popup", page: "look", label: "見た目（テーマ）", keys: ["見た目", "テーマ", "色", "ダーク", "ライト", "custom"] },
    { id: "model", where: "popup", page: "model", label: "モデル自動選択", keys: ["モデル", "自動選択", "gpt", "claude", "優先モデル"] },
    { id: "enter", where: "popup", page: "toolkit", anchor: "toolsFields", label: "Enter キーの動き", keys: ["enter", "改行", "送信", "キー"] },
    { id: "width", where: "popup", page: "toolkit", anchor: "fields", label: "表示幅", keys: ["幅", "全幅", "広げる", "表示幅"] },
    { id: "sound", where: "popup", page: "toolkit", anchor: "tSound", label: "回答が終わったときの音・承認待ちの通知", keys: ["音", "通知", "サウンド", "承認待ち"] },
    { id: "help", where: "popup", page: "help", label: "ヘルプ・診断情報", keys: ["ヘルプ", "readme", "仕様", "更新履歴", "診断"] },
  ];

  for (let i = LIST.length - 1; i >= 0; i--) if (LOCKED_OFF.has(LIST[i].id)) LIST.splice(i, 1);
  for (let i = EXTRA.length - 1; i >= 0; i--) if (EXTRA[i].id === "look") EXTRA.splice(i, 1);
  const DEFAULTS = Object.fromEntries(LIST.map((f) => [f.id, f.def !== false]));
  function normalize(v) {
    const out = { ...DEFAULTS };
    if (v && typeof v === "object") for (const k of Object.keys(DEFAULTS)) if (typeof v[k] === "boolean") out[k] = v[k];
    return out;
  }
  let state = { ...DEFAULTS };
  const listeners = new Set();
  const notify = (prev) => { for (const fn of listeners) { try { fn(state, prev); } catch (_) {} } };
  const hasStorage = () => { try { return !!(globalThis.chrome && chrome.storage && chrome.storage.sync); } catch (_) { return false; } };
  // 旧設定（cpwTools.nav / cpwTools.minimap）からの引き継ぎ。cpwFeatures に値がない項目だけに使う。
  let legacy = {};
  const withLegacy = (v) => {
    const raw = v && typeof v === "object" ? { ...v } : {};
    if (typeof raw.toc !== "boolean" && legacy.nav === false) raw.toc = false;
    if (typeof raw.minimap !== "boolean" && legacy.minimap === false) raw.minimap = false;
    return normalize(raw);
  };
  const ready = new Promise((resolve) => {
    if (!hasStorage()) { resolve(state); return; }
    try {
      chrome.storage.sync.get({ [KEY]: null, cpwTools: null }, (v) => {
        try { if (chrome.runtime && chrome.runtime.lastError) { resolve(state); return; } } catch (_) {}
        legacy = (v && v.cpwTools && typeof v.cpwTools === "object") ? v.cpwTools : {};
        const prev = state; state = withLegacy(v && v[KEY]); resolve(state); notify(prev);
      });
    } catch (_) { resolve(state); }
  });
  try {
    if (hasStorage()) chrome.storage.onChanged.addListener((ch, area) => {
      if (area !== "sync" || !ch[KEY]) return;
      const prev = state; state = withLegacy(ch[KEY].newValue); notify(prev);
    });
  } catch (_) {}

  // 未知の ID はオン扱い（古い保存値や、ほかの機能を巻き込んで止めないため）
  const on = (id) => !LOCKED_OFF.has(id) && (!(id in DEFAULTS) || state[id] !== false);
  async function set(id, value) {
    if (!(id in DEFAULTS)) return false;
    const next = { ...state, [id]: !!value };
    if (!hasStorage()) { const prev = state; state = next; notify(prev); return true; }
    await new Promise((resolve) => { try { chrome.storage.sync.set({ [KEY]: next }, () => resolve()); } catch (_) { resolve(); } });
    return true;
  }
  async function reset() {
    if (!hasStorage()) { const prev = state; state = { ...DEFAULTS }; notify(prev); return; }
    await new Promise((resolve) => { try { chrome.storage.sync.set({ [KEY]: { ...DEFAULTS } }, () => resolve()); } catch (_) { resolve(); } });
  }

  // 検索：全角・半角、大文字・小文字、カタカナ・ひらがなの違いを無視し、空白で区切った語をすべて含むものを出す
  const norm = (s) => String(s || "").normalize("NFKC").toLowerCase().replace(/[\u30a1-\u30f6]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0x60)).replace(/\s+/g, " ").trim();
  function entries() {
    return [
      ...LIST.map((f) => ({ id: f.id, toggle: true, feature: f.id, where: "page", open: f.id, label: f.label, desc: f.desc, keys: f.keys, kind: f.kind })),
      ...EXTRA.map((x) => ({ toggle: false, desc: "", ...x })),
    ];
  }
  function search(query) {
    const q = norm(query);
    const all = entries();
    if (!q) return all;
    const words = q.split(" ").filter(Boolean);
    const scored = [];
    for (const e of all) {
      // 先頭の絵文字（🗜 など）は順位づけに使わない
      const label = norm(e.label).replace(/^[^\p{L}\p{N}]+/u, ""), hay = norm([e.label, e.desc, ...(e.keys || [])].join(" "));
      if (!words.every((w) => hay.includes(w))) continue;
      let score = 0;
      for (const w of words) { if (label.startsWith(w)) score += 3; else if (label.includes(w)) score += 2; else if ((e.keys || []).some((k) => norm(k) === w)) score += 2; else score += 1; }
      if (e.toggle) score += 0.5;
      scored.push({ e, score });
    }
    return scored.sort((a, b) => b.score - a.score).map((x) => x.e);
  }

  globalThis.cpwFeatures = {
    KEY, LITE, LOCKED_OFF, LIST, EXTRA, DEFAULTS, normalize, ready, on, set, reset, search, entries, norm,
    all: () => ({ ...state }),
    subscribe(fn) { listeners.add(fn); return () => listeners.delete(fn); },
  };
})();
