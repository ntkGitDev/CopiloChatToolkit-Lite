// Copilot でできること(ツール辞典)と、更新系の手順を見分ける目安。
// 出典は Microsoft Learn などの公開情報(確認日: 2026-11-21)。content script と background の両方から読む。
(() => {
  const g = typeof globalThis !== "undefined" ? globalThis : self;
  const CATALOG_LOADER_VERSION = "1.3.0";
  const S = {
    agent365: { title: "Agent 365 における MCP サーバーオプションを理解する(Microsoft Learn)", url: "https://learn.microsoft.com/ja-jp/microsoft-agent-365/tooling-servers-overview" },
    workiq: { title: "Work IQ MCP tool reference(Microsoft Learn)", url: "https://learn.microsoft.com/en-us/microsoft-365/copilot/extensibility/work-iq/mcp/tool-reference" },
    demo: { title: "Work IQ MCPs - Interactive Demo(Microsoft)", url: "https://interactivedemo.microsoft.com/work-iq/mcp" },
    spo: { title: "Copilot in SharePoint の使用を開始する(Microsoft Learn)", url: "https://learn.microsoft.com/ja-jp/SharePoint/copilot-in-sharepoint-get-started" },
    planner: { title: "Manage tasks in Planner with the Planner Agent(Microsoft Community Hub)", url: "https://techcommunity.microsoft.com/blog/plannerblog/manage-tasks-in-planner-with-the-planner-agent/4528939" },
    hub: { title: "Microsoft Copilot hub(Microsoft Learn)", url: "https://learn.microsoft.com/en-us/copilot/" },
    listagent: { title: "SharePoint list agent の解説(note・2026年4月の記事)", url: "https://note.com/kagen_shin/n/ne3be05e89c1a" }
  };
  g.CPW_TOOL_CATALOG = {
    retrieved: "2026-11-21",
    notes: [
      "Microsoft Learn などの公開情報から整理した一覧です。実際に使えるかどうかは、テナント、ライセンス、管理者の承認、ポリシーで異なります。",
      "テナントで使えるツールの正式な一覧は、Microsoft 365 管理センターの「ツール」ページ(ツール レジストリ)です。",
      "Work IQ MCP では、更新系の操作(作成・更新・削除・アクション)は既定でブロックされ、管理者がテナントのポリシーで有効にします。",
      "メール・予定表・SharePoint・Teams などアプリ別の MCP ツールは、後方互換のために維持されている位置づけで、新規には Work IQ MCP が推奨されています(Agent 365 のドキュメント)。",
      "SharePoint の Copilot では、高度な作業が Copilot クレジットを消費します。使用量はプロンプトに /cost と入力して確認できます。",
      "各項目の「未確認」ボタンで、自分の環境で使えたか・使えなかったかをメモできます(この端末にだけ保存)。",
      "文例は、この拡張機能の作例です。Microsoft の公式文例ではありません(Planner の例は、公式ブログの例を日本語にしたものです)。"
    ],
    sources: Object.values(S),
    domains: [
      { id: "mail", name: "メール(Outlook)", basis: "Agent 365 のドキュメント:メールの作成、送信、返信、更新、削除。", items: [
        { id: "search", title: "メールの検索・要約", kind: "read", desc: "キーワードや期間でメールを探して要約します(自然言語での検索に対応)。", prompts: ["{{相手や件名}} に関する {{期間}} のメールを探して、要点を3つにまとめて"] },
        { id: "draft", title: "下書きの作成", kind: "write", desc: "メールの下書きを作成します。", prompts: ["{{相手}} 宛てに、{{用件}} についてのメールの下書きを作成して。送信はしないで"] },
        { id: "send", title: "送信・返信", kind: "write", desc: "メールの送信や返信を行います。", prompts: ["{{件名}} のメールに、{{返信内容}} と返信して。送る前に内容を見せて"] },
        { id: "edit", title: "更新・削除", kind: "write", desc: "既存のメールの更新や削除を行います。", prompts: ["{{条件}} に当てはまるメールを一覧にして。削除する前に確認して"] }
      ] },
      { id: "calendar", name: "予定表", basis: "Agent 365 のドキュメント:イベントの作成、取得、更新、キャンセル、招待管理、空き状況確認。", items: [
        { id: "read", title: "予定の取得・空き状況の確認", kind: "read", desc: "予定を一覧にしたり、参加者の空き時間を確認したりします。", prompts: ["{{期間}} の私の予定を一覧にして", "{{参加者}} と {{期間}} で、{{所要時間}} の空いている時間を教えて"] },
        { id: "create", title: "予定の作成・招待", kind: "write", desc: "予定を作成し、参加者を招待します。", prompts: ["{{日時}} に「{{件名}}」の予定を作成して、{{参加者}} を招待して。作成する前に内容を確認させて"] },
        { id: "update", title: "予定の更新・キャンセル", kind: "write", desc: "予定の日時を変更したり、キャンセルしたりします。", prompts: ["「{{件名}}」の予定を {{新しい日時}} に変更して。変更前に確認させて", "「{{件名}}」の予定をキャンセルして。実行する前に確認して"] }
      ] },
      { id: "teams", name: "Teams", basis: "Agent 365 のドキュメント:チャット、チャットメッセージ、チーム、チャンネル、メンバー。", items: [
        { id: "read", title: "チャット・チャンネルの参照", kind: "read", desc: "チャットやチャンネルの内容を読み、要約します。", prompts: ["{{チャンネル名}} チャンネルの直近の議論を要約して"] },
        { id: "post", title: "メッセージの投稿", kind: "write", desc: "チャットやチャンネルにメッセージを投稿します。実行できるかは、テナントのポリシーや承認の設定によります。", prompts: ["{{チャンネル名}} チャンネルに、次のメッセージを投稿して: {{本文}}。投稿する前に確認させて"], confirmation: { headingPatterns: ["このメッセージを送信することを確認してください:", { source: "^Please confirm (?:that )?you want to send this message:?$", flags: "i" }] } }
      ] },
      { id: "sharepoint", name: "SharePoint・Microsoft Lists", basis: "Agent 365 のドキュメント:サイト、リスト、ドキュメントライブラリ、ファイル、フォルダ、共有。Copilot in SharePoint:ページ・ライブラリ・リストの作成と編集、ファイルの名前変更と共有、Office ファイルの作成、ルールや承認の作成。", items: [
        { id: "find", title: "サイト・ファイル・フォルダの検索", kind: "read", desc: "サイト、ドキュメントライブラリ、ファイル、フォルダを探します。", prompts: ["{{サイト名}} サイトで {{キーワード}} に関するファイルを探して、更新日の新しい順に一覧にして"] },
        { id: "listread", title: "リスト項目の参照・絞り込み", kind: "read", desc: "リストの項目を取得し、条件で絞り込みます。", prompts: ["{{リスト名}} リストで、{{条件}} に当てはまる項目を一覧にして"] },
        { id: "listwrite", title: "リストの作成・項目の追加と更新", kind: "write", desc: "リストの作成と編集を行います。リスト作成に特化したエージェントは、既存リストの取得・更新・削除の対象外とされています(2026年4月時点の解説記事)。", prompts: ["{{リスト名}} リストに、次の項目を追加して: {{内容}}", "{{リスト名}} リストの「{{列名}}」が {{条件}} の項目を、{{新しい値}} に更新して。更新する前に対象を一覧にして確認させて"] },
        { id: "file", title: "ファイルの名前変更・共有", kind: "write", desc: "個々のファイルの名前を変更し、共有します。", prompts: ["{{ファイル名}} の名前を {{新しい名前}} に変更して。変更する前に確認させて"] },
        { id: "create", title: "ページ・Office ファイルの作成", kind: "write", desc: "ページ、ライブラリ、リスト、HTML・Word・Excel・PowerPoint のファイルを作成します。", prompts: ["{{サイト名}} サイトに、{{内容}} をまとめたページを作成して"] },
        { id: "rule", title: "ルール・承認・ワークフロー", kind: "write", desc: "シンプルなルール、承認、決まった手順のワークフローを作成します。", prompts: ["{{リスト名}} リストに、{{条件}} のとき {{承認者}} に承認を依頼するワークフローを作成して"] }
      ] },
      { id: "onedrive", name: "OneDrive", basis: "Agent 365 のドキュメント:サインインしたユーザーの OneDrive 内のファイルやフォルダを操作。", items: [
        { id: "read", title: "ファイル・フォルダの検索", kind: "read", desc: "OneDrive のファイルやフォルダを探します。", prompts: ["OneDrive で {{キーワード}} に関するファイルを探して、最近更新した順に一覧にして"] },
        { id: "write", title: "ファイル・フォルダの操作", kind: "write", desc: "OneDrive のファイルやフォルダを操作します。", prompts: ["OneDrive の {{フォルダ名}} フォルダを整理するための移動案を作って。実行する前に確認させて"] }
      ] },
      { id: "word", name: "Word 文書", basis: "Agent 365 のドキュメント:Word 文書の作成・読み取り、コメントの処理。", items: [
        { id: "read", title: "文書の読み取り・コメントの確認", kind: "read", desc: "Word 文書の内容やコメントを読みます。", prompts: ["{{文書名}} のコメントを一覧にして、未対応のものを教えて"] },
        { id: "write", title: "文書の作成・コメントの処理", kind: "write", desc: "Word 文書を作成し、コメントを処理します。", prompts: ["{{内容}} をまとめた Word 文書を作成して"] }
      ] },
      { id: "people", name: "ユーザー・組織", basis: "Agent 365 のドキュメント:プロフィール、マネージャー、直属の部下の取得、ユーザー検索。", items: [
        { id: "read", title: "プロフィール・上長・部下の確認", kind: "read", desc: "ユーザーのプロフィールや、マネージャー、直属の部下を調べます。", prompts: ["{{名前}} さんのプロフィールと、上長を教えて"] }
      ] },
      { id: "planner", name: "Planner", basis: "Planner Agent(公式ブログ):プランとタスクの作成や管理。Planner・Teams の会話・Outlook のメールを横断して緊急の作業を示す。例文は公式ブログの例を日本語にしたものです。", items: [
        { id: "ask", title: "プランの状況確認", kind: "read", desc: "遅れている作業、ブロックされている作業、進捗を確認します。", prompts: ["この計画で、リスクがある作業や期限切れの作業を表示して", "ブロックされている作業や遅れている作業を表示して", "この計画の進捗、ブロッカー、今後の期限を要約して"] },
        { id: "create", title: "プラン・タスクの作成", kind: "write", desc: "新しいプランやタスクを作成し、更新します。", prompts: ["{{テーマ}} のプランを作成して。{{期限}} までのタスクを提案して"] }
      ] },
      { id: "search", name: "横断検索(Copilot)", basis: "Agent 365 のドキュメント:Microsoft 365 のコンテンツから情報を検索して取得(より具体的なツールがないときの、全般向けのツール)。", items: [
        { id: "ask", title: "メール・会議・ファイル・Teams を横断して聞く", kind: "read", desc: "仕事のデータを横断して、質問に答えます。", prompts: ["{{プロジェクト名}} について、最近のメール、会議、Teams の議論から、決まったことと未決のことを整理して", "明日の会議の準備に必要な情報をまとめて", "私が担当している未完了のタスクを一覧にして"] }
      ] },
      { id: "cowork", name: "Cowork(作業の委任)", basis: "Microsoft Copilot hub:資料の作成、会議の設定、ファイルの更新などを、機密性の高い操作は承認つきで任せられる。", items: [
        { id: "delegate", title: "作業をまとめて任せる", kind: "write", desc: "資料の作成、会議のスケジュール、ファイルの更新などを任せます。機密性の高い操作には承認が求められます。", prompts: ["{{資料の内容}} をまとめたスライドを作成して。作成する前にアウトラインを確認させて"] }
      ] },
      { id: "workiq", name: "Work IQ MCP の汎用ツール(開発者向けの参考)", basis: "Work IQ MCP tool reference と公式デモ:11 個の汎用ツール。リソースのパスとスキーマを実行時に発見して使います。文例はありません。", items: [
        { id: "ask", title: "ask", kind: "read", desc: "自然言語で Microsoft 365 Copilot に尋ねます(メール、会議、ファイル、Teams、予定表、人)。", prompts: [] },
        { id: "discovery", title: "search_paths / list_agents / get_schema", kind: "read", desc: "使えるリソースのパス、エージェント、スキーマを発見します(発見系)。", prompts: [] },
        { id: "fetch", title: "fetch / fetch_blob", kind: "read", desc: "リソースのパスを指定して読み取ります。fetch_blob はバイナリ(Office ファイルなど)を取得し、既定の上限は 4 MB です。", prompts: [] },
        { id: "call", title: "call_function", kind: "read", desc: "接続された業務データソース(コネクタ)の読み取りに使います。", prompts: [] },
        { id: "mutate", title: "create_entity / update_entity / delete_entity / do_action", kind: "write", desc: "作成・更新・削除・アクションです。既定でブロックされ、管理者がポリシーで有効にします。接続された業務データソースへの書き込みは do_action を使います。", prompts: [] }
      ] }
    ]
  };
  // content script では同梱 JSON を優先する。service worker など、同期読み込みだけの場所では上の完全なフォールバックを使う。
  // 外部通信は行わず、拡張機能内の tool-catalog.json だけを読む。
  g.CPW_TOOL_CATALOG.loaderVersion = CATALOG_LOADER_VERSION;
  g.cpwToolCatalogReady = (async () => {
    try {
      if (typeof fetch !== "function" || typeof chrome === "undefined" || !chrome.runtime || !chrome.runtime.getURL) return g.CPW_TOOL_CATALOG;
      const r = await fetch(chrome.runtime.getURL("tool-catalog.json"), { cache: "no-store" });
      if (!r.ok) throw new Error("HTTP " + r.status);
      const v = await r.json();
      if (!v || ![1, 2, 3, 4].includes(v.schemaVersion) || !Array.isArray(v.domains) || !v.domains.length) throw new Error("schema");
      g.CPW_TOOL_CATALOG = { ...v, loaderVersion: CATALOG_LOADER_VERSION };
    } catch (_) { /* 同梱 JSON を読めない枠では、上のフォールバックをそのまま使う */ }
    return g.CPW_TOOL_CATALOG;
  })();
  // 更新系の可能性がある語(目安)。「しないで」のような否定は見分けられないので、確認用の目安として使う
  const JP = /更新|変更|修正|書き換|上書き|削除|消去|追加|登録|作成|送信|投稿|返信|転送|共有|移動|リネーム|名前を変|承認|却下|キャンセル|招待|保存|反映|挿入|置換|置き換/g;
  const EN = /\b(update|delete|remove|create|add|insert|send|post|reply|forward|share|move|rename|cancel|approve|reject|overwrite|modify|edit|replace|save)\b/gi;
  g.cpwMutationHints = (text) => {
    const t = String(text || "").replace(/\{\{[^{}]*\}\}/g, "");
    const out = new Set();
    for (const re of [JP, EN]) { re.lastIndex = 0; let m; while ((m = re.exec(t))) out.add(m[0].toLowerCase()); }
    return [...out];
  };
})();
