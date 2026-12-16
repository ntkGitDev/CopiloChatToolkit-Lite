// 回答を、見出しごとに折りたたむ。
// Copilot の回答の中の見出し(h1〜h4)の左に、小さな ▾ ボタンを付ける。押すと、次の同じ階層(以上)の見出しまでを隠す。
// もう一度押すと、元に戻す(たたんだ部分の項目数などの表示は出さない)。Alt を押しながら押すと、その回答の、同じ階層の見出しをまとめて、たたむ/開く。
(() => {
  if (window.__cpwHeadingFold) return; window.__cpwHeadingFold = true;
  try { if (typeof cpwInsideTeamsFrame === "function" && cpwInsideTeamsFrame()
    && !(typeof cpwTeamsCopilotFrame === "function" && cpwTeamsCopilotFrame())) return; } catch (_) {}
  const teamsContext = () => { try { return typeof cpwTeamsCopilotContext === "function" ? cpwTeamsCopilotContext() : null; } catch (_) { return null; } };
  const teamsPage = () => { try { return typeof cpwTeamsSurface === "function" && cpwTeamsSurface(); } catch (_) { return false; } };
  const enabled = () => !teamsPage() || teamsContext()?.mode === "A";
  const scopeRoot = () => { const c = teamsContext(); return c ? (c.root || c.feed || c.frame) : document; };
  const RESP = ".fai-CopilotMessage__content,[class*='CopilotMessage__content'],[data-copilot-response-body='true'],[data-testid='markdown-reply']";
  const HEAD = "h1,h2,h3,h4";
  const lvl = (h) => Number(h.tagName[1]);

  function css() {
    if (document.getElementById("cpw-hfold-style")) return;
    const st = document.createElement("style"); st.id = "cpw-hfold-style";
    st.textContent = `
      [data-cpw-folded-by]{ display:none !important; }
      .cpw-hfold{ all:unset; box-sizing:border-box; display:inline-flex; align-items:center; justify-content:center;
        width:26px; height:26px; margin:0 8px 0 0; vertical-align:middle; border-radius:6px; cursor:pointer;
        border:1.5px solid var(--cpw-accent,#0f6cbd); background:var(--cpw-accent-soft,rgba(15,108,189,.14));
        color:var(--cpw-accent,#0f6cbd); transition:background .12s, box-shadow .12s; }
      /* 山形(V字)は、線で描く(文字の大きさに左右されない) */
      .cpw-hfold::before{ content:""; width:8px; height:8px; margin-top:-4px; border-right:2.5px solid currentColor; border-bottom:2.5px solid currentColor; transform:rotate(45deg); transition:transform .12s; }
      .cpw-hfold:hover, .cpw-hfold:focus-visible{ background:var(--cpw-accent,#0f6cbd); color:#fff; box-shadow:0 0 0 3px var(--cpw-accent-soft,rgba(15,108,189,.25)); }
      .cpw-hfold[aria-expanded="false"]::before{ transform:rotate(-45deg); margin-top:0; margin-left:-4px; }
      .cpw-hfold[aria-expanded="false"]{ background:var(--cpw-accent,#0f6cbd); color:#fff; }
    `;
    (document.head || document.documentElement).appendChild(st);
  }

  // 見出しの下にある部分:同じ親の中で、次の「同じ階層か、それより上の見出し」までの兄弟
  function section(h) {
    const out = [], L = lvl(h);
    for (let n = h.nextElementSibling; n; n = n.nextElementSibling) {
      if (n.matches(HEAD) && lvl(n) <= L) break;
      const inner = n.querySelector && n.querySelector(HEAD);
      if (inner && lvl(inner) <= L) break;
      out.push(n);
    }
    return out;
  }
  let seq = 0;
  function setFold(h, fold) {
    const btn = h.querySelector(":scope > .cpw-hfold"); if (!btn) return;
    const id = h.getAttribute("data-cpw-hid") || String(++seq); h.setAttribute("data-cpw-hid", id);
    const parts = section(h);
    for (const n of parts) {
      if (fold) { if (!n.hasAttribute("data-cpw-folded-by")) n.setAttribute("data-cpw-folded-by", id); }
      else if (n.getAttribute("data-cpw-folded-by") === id) n.removeAttribute("data-cpw-folded-by");
    }
    btn.setAttribute("aria-expanded", fold ? "false" : "true");
    btn.title = fold ? "開く(Alt+クリックで、この回答の同じ階層をまとめて開く)" : "この見出しをたたむ(Alt+クリックで、この回答の同じ階層をまとめてたたむ)";
    h.querySelector(":scope > .cpw-hfold-more")?.remove(); // 以前の版の「… N項目」の表示が残っていたら消す
  }
  // 回答の本文の見出しだけに付ける。ファイルのダウンロードカード・添付・引用・コード・表・リンクやボタンの中の見出しは除く
  const SKIP_CLASS = /file|attach|card|download|citation|reference|artifact|code|table|toolbar|footer|feedback|chip|tile/i;
  function isBodyHeading(h, resp) {
    // 除外するのは、回答の本文の「中」にある箱だけ。回答全体を包む外側の箱(Copilot Chat の role='group' など)は対象にしない
    const box = h.closest("a,button,[role='button'],[role='group'],[role='figure'],[role='toolbar'],figure,pre,table,blockquote,details,summary,li");
    if (box && box !== resp && resp.contains(box)) return false;
    if (h.querySelector("a,button,img,svg,input")) { if (!h.querySelector(":scope > .cpw-hfold") || h.querySelector("a,img,svg:not(.cpw-x),input")) return false; }
    for (let p = h.parentElement; p && p !== resp; p = p.parentElement) {
      if (SKIP_CLASS.test(typeof p.className === "string" ? p.className : "")) return false;
      if (p.hasAttribute && (p.hasAttribute("data-file-name") || p.hasAttribute("data-attachment-id"))) return false;
    }
    if (!(h.textContent || "").replace(/\s+/g, "").length) return false;
    return true;
  }
  function setFoldOpenAll(h) { const id = h.getAttribute("data-cpw-hid"); if (!id) return; document.querySelectorAll('[data-cpw-folded-by="' + id + '"]').forEach((n) => n.removeAttribute("data-cpw-folded-by")); }
  function decorate() {
    if (!enabled()) { document.querySelectorAll(".cpw-hfold").forEach((x) => x.remove()); return; }
    document.querySelectorAll(".cpw-hfold-more").forEach((x) => x.remove());
    const root = scopeRoot();
    const resps = root.querySelectorAll(RESP);
    // すでに付けてしまった、対象外の見出しのボタンは外す
    for (const b of document.querySelectorAll(".cpw-hfold")) {
      const h = b.parentElement, r = h && h.closest(RESP);
      if (!h || !r || !isBodyHeading(h, r)) { if (h) { setFoldOpenAll(h); h.querySelector(":scope > .cpw-hfold-more")?.remove(); } b.remove(); }
    }
    for (const r of resps) {
      for (const h of r.querySelectorAll(HEAD)) {
        if (h.querySelector(":scope > .cpw-hfold")) continue;
        if (!isBodyHeading(h, r)) continue;
        if (!section(h).length) continue;          // 下に何もない見出しには付けない
        const b = document.createElement("button");
        b.type = "button"; b.className = "cpw-hfold"; b.setAttribute("aria-expanded", "true");
        b.setAttribute("aria-label", "見出しをたたむ/開く");
        b.title = "この見出しをたたむ(Alt+クリックで、この回答の同じ階層をまとめてたたむ)";
        b.addEventListener("click", (e) => {
          e.preventDefault(); e.stopPropagation();
          const fold = b.getAttribute("aria-expanded") !== "false";
          if (e.altKey) {
            const resp = h.closest(RESP) || h.parentElement;
            for (const x of resp.querySelectorAll(h.tagName)) setFold(x, fold);
          } else setFold(h, fold);
        });
        h.insertBefore(b, h.firstChild);
      }
    }
  }
  // ---- ショートカット Alt+Shift+F：対象の回答の、すべての見出しをまとめてたたむ・開く ----
  // 1つでも開いている見出しがあればすべてたたむ。すべてたたまれていれば、すべて開く
  // 対象の回答を、次の順で決める
  //  1) フォーカス(カーソル・選択している文字)がある回答
  //  2) フォーカスがなければ、画面に見えている回答(見えている部分がいちばん大きいもの)
  //  3) それも決められなければ、いちばん新しい回答
  const MSG = "[class*='CopilotMessage'],[data-testid*='message' i],[role='article']";
  function respOf(node) {
    const el = node && (node.nodeType === 1 ? node : node.parentElement); if (!el || !el.closest) return null;
    const direct = el.closest(RESP); if (direct) return direct;
    const msg = el.closest(MSG); // 回答の枠(ボタンや脚注など、本文の外)にフォーカスがあるとき
    if (msg) { const inner = msg.matches(RESP) ? msg : msg.querySelector(RESP); if (inner) return inner; }
    return null;
  }
  function allResponses() { return enabled() ? [...scopeRoot().querySelectorAll(RESP)].filter((r) => r.isConnected) : []; }
  function focusedResponse() {
    const list = allResponses(); const ok = (r) => r && list.includes(r) ? r : null;
    let r = ok(respOf(document.activeElement));
    if (r) return r;
    const sel = window.getSelection && window.getSelection();
    if (sel && sel.rangeCount && sel.anchorNode) { r = ok(respOf(sel.anchorNode)); if (r) return r; }
    return null;
  }
  function visibleResponse() {
    const vh = window.innerHeight || document.documentElement.clientHeight, vw = window.innerWidth || document.documentElement.clientWidth;
    let best = null, bestPx = 0;
    for (const r of allResponses()) {
      const b = r.getBoundingClientRect(); if (b.width <= 0 || b.height <= 0) continue;
      const px = Math.min(b.bottom, vh) - Math.max(b.top, 0); if (px <= 0 || b.right <= 0 || b.left >= vw) continue;
      if (px >= bestPx) { best = r; bestPx = px; } // 同じ大きさなら、あとの(新しい)ほう
    }
    return best;
  }
  function lastResponse() {
    const all = allResponses();
    const shown = all.filter((r) => { const b = r.getBoundingClientRect(); return b.width > 0 && b.height > 0; });
    return (shown.length ? shown : all).slice(-1)[0] || null;
  }
  function targetResponse() { return focusedResponse() || visibleResponse() || lastResponse(); }
  function toggleAllInLast() {
    decorate();
    // 見出しのボタンが付いている回答の中から選ぶ。決めた回答に見出しがなければ、順に次の候補へ
    const cands = [focusedResponse(), visibleResponse(), lastResponse()].filter(Boolean);
    const r = cands.find((x) => x.querySelector(".cpw-hfold")); if (!r) return false;
    const heads = [...r.querySelectorAll(HEAD)].filter((x) => x.querySelector(":scope > .cpw-hfold"));
    if (!heads.length) return false;
    const fold = heads.some((x) => x.querySelector(":scope > .cpw-hfold").getAttribute("aria-expanded") !== "false");
    // 上の階層から順にたたみ、開くときは逆順(下の階層から)に開く
    const ordered = fold ? heads : heads.slice().reverse();
    for (const x of ordered) setFold(x, fold);
    const first = heads[0]; try { first.scrollIntoView({ block: "nearest" }); } catch (_) {}
    return true;
  }
  window.addEventListener("keydown", (e) => {
    if (!(e.altKey && e.shiftKey && !e.ctrlKey && !e.metaKey && e.code === "KeyF")) return;
    if (e.isComposing || e.keyCode === 229) return;
    if (toggleAllInLast()) { e.preventDefault(); e.stopPropagation(); }
  }, true);
  // ボタンの文字は CSS で描く(見出しの文字そのものには入れない)。目次・見出しメニュー・Markdown コピーに混ざらないようにするため
  css();
  let queued = false;
  const run = () => { if (queued) return; queued = true; setTimeout(() => { queued = false; try { css(); decorate(); } catch (_) {} }, 400); };
  const start = () => { if (!document.body) return setTimeout(start, 300); run(); new MutationObserver(run).observe(document.body, { childList: true, subtree: true }); };
  start();
  window.__cpwFoldDiag = () => ({ buttons: document.querySelectorAll(".cpw-hfold").length, folded: document.querySelectorAll(".cpw-hfold[aria-expanded='false']").length, hidden: document.querySelectorAll("[data-cpw-folded-by]").length });
})();
