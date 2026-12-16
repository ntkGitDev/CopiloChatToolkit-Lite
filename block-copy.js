// 回答内の表を、1つずつ、または回答内のすべてをまとめてコピーする(全製品共通)
(() => {
  if (window.__cpwBlockCopy) return; window.__cpwBlockCopy = true;
  try { if (typeof cpwInsideTeamsFrame === "function" && cpwInsideTeamsFrame()
    && !(typeof cpwTeamsCopilotFrame === "function" && cpwTeamsCopilotFrame())) return; } catch (_) {}
  const BLOCK_COPY_VERSION = "1.3.1";
  const MSG_SEL = ".fai-CopilotMessage,[class*='CopilotMessage__content'],.copilot-message,[data-copilot-response-body='true'],[data-testid*='message' i],article,[role='article']";
  const teamsContext = () => { try { return typeof cpwTeamsCopilotContext === "function" ? cpwTeamsCopilotContext() : null; } catch (_) { return null; } };
  const scopeRoot = () => { const c = teamsContext(); return c ? (c.root || c.feed || c.frame) : document; };
  const hasMsgs = () => !!scopeRoot().querySelector(".fai-CopilotMessage,[class*='CopilotMessage__content'],.copilot-message,[data-copilot-response-body='true'],[data-testid='markdown-reply']");
  const isChat = () => { try { return !!teamsContext() || (typeof cpwChatFromUrl === "function" && cpwChatFromUrl(location.href)); } catch (_) { return false; } };
  const norm = (s) => (s || "").replace(/\u00a0/g, " ").replace(/\s*\n\s*/g, " ").trim();
  const rowsOf = (t) => t.tagName === "TABLE" ? [...t.querySelectorAll("tr")]
    : [...t.querySelectorAll("[role='row']")].filter((r) => r.closest("[role='table'],[role='grid']") === t);
  const cellsOf = (r) => [...r.children].filter((c) => /^T[DH]$/.test(c.tagName) || /^(cell|gridcell|columnheader|rowheader)$/.test(c.getAttribute("role") || ""));
  const tableRows = (t) => rowsOf(t).map((tr) => cellsOf(tr).map((c) => norm(c.innerText || c.textContent))).filter((r) => r.length);
  const toTSV = (t) => tableRows(t).map((r) => r.join("\t")).join("\n");
  const toMD = (t) => {
    const rows = tableRows(t); if (!rows.length) return "";
    const w = Math.max(...rows.map((r) => r.length)), pad = (r) => { r = r.slice(); while (r.length < w) r.push(""); return "| " + r.map((x) => x.replace(/\|/g, "\\|")).join(" | ") + " |"; };
    return [pad(rows[0]), "| " + Array(w).fill("---").join(" | ") + " |", ...rows.slice(1).map(pad)].join("\n");
  };
  const inUi = (el) => !!el.closest("#cpw-blk-layer,[contenteditable='true'],textarea,input,[role='textbox'],[id^='cpw-'],[class*='cpw-']");
  const CODE_CONTEXT = "blockquote,pre,code,scriptor-component-code-block,[class*='scriptor-component-code-block'],[class*='code-block' i],[data-testid*='code' i]";
  let blockDiag = { version: BLOCK_COPY_VERSION, accepted: [], rejected: [] };
  function tableKind(el) {
    if (el.closest(CODE_CONTEXT)) return { ok: false, reason: "code-or-quote-context" };
    const rows = tableRows(el), cols = rows.reduce((m, r) => Math.max(m, r.length), 0);
    if (el.tagName === "TABLE") return rows.length && cols ? { ok: true, kind: "native-table", rows: rows.length, cols } : { ok: false, reason: "native-table-without-cells" };
    if (!/^(table|grid)$/.test(el.getAttribute("role") || "")) return { ok: false, reason: "not-table-role" };
    return rows.length >= 2 && cols >= 2 ? { ok: true, kind: "aria-" + el.getAttribute("role"), rows: rows.length, cols } : { ok: false, reason: "aria-table-needs-rows-and-columns", rows: rows.length, cols };
  }
  const blockInfo = (el, result) => ({ tag: el.tagName, role: el.getAttribute("role"), cls: String(el.className || "").slice(0, 100), text: norm(el.textContent).slice(0, 80), ...result });
  function visibleBlock(el, msg) {
    const r = el.getBoundingClientRect();
    if (!r.width || !r.height) return { ok: false, reason: "zero-size" };
    let clip = { left: 0, top: 0, right: innerWidth, bottom: innerHeight }, clippedBy = null;
    for (let p = el.parentElement; p && p !== document.body; p = p.parentElement) {
      const cs = getComputedStyle(p);
      if (cs.display === "none" || cs.visibility === "hidden" || p.hidden || p.getAttribute("aria-hidden") === "true") return { ok: false, reason: "hidden-ancestor" };
      if (p.matches("details:not([open])")) return { ok: false, reason: "closed-details" };
      if (/(hidden|clip|auto|scroll)/.test(cs.overflowX + " " + cs.overflowY)) {
        const pr = p.getBoundingClientRect();
        clip = { left: Math.max(clip.left, pr.left), top: Math.max(clip.top, pr.top), right: Math.min(clip.right, pr.right), bottom: Math.min(clip.bottom, pr.bottom) };
        if (r.bottom > clip.bottom + 1 || r.top >= clip.bottom || r.right <= clip.left || r.left >= clip.right) clippedBy = p;
      }
      if (p === msg) break;
    }
    const visibleH = Math.max(0, Math.min(r.bottom, clip.bottom) - Math.max(r.top, clip.top));
    // ボタンはブロックの下端に付けるため、下端が折りたたみ・スクロール領域の外なら出さない。
    if (clippedBy || r.bottom > clip.bottom + 1 || visibleH < Math.min(24, r.height * .25)) {
      return { ok: false, reason: "clipped-or-folded", clippedBy: clippedBy ? String(clippedBy.className || clippedBy.id || clippedBy.tagName).slice(0, 80) : null };
    }
    return { ok: true, rect: r };
  }
  function blocks() {
    const out = [], accepted = [], rejected = [];
    const root = hasMsgs() || isChat() ? scopeRoot() : null; if (!root) return out;
    for (const el of root.querySelectorAll("table,[role='table'],[role='grid']")) {
      if (inUi(el) || el.closest("table") !== (el.tagName === "TABLE" ? el : el.closest("table"))) continue;
      const isTableCandidate = el.tagName === "TABLE" || /^(table|grid)$/.test(el.getAttribute("role") || "");
      if (!isTableCandidate && el.closest("table,[role='table'],[role='grid']")) continue;
      if (isTableCandidate && el.parentElement && el.parentElement.closest("table,[role='table'],[role='grid']")) continue;
      const msg = el.closest(MSG_SEL);
      if (hasMsgs() && !msg) continue;
      const r = el.getBoundingClientRect(); if (!r.width || !r.height) continue;
      if (isTableCandidate) {
        const result = tableKind(el);
        (result.ok ? accepted : rejected).push(blockInfo(el, result));
        if (!result.ok) continue;
        out.push({ el, msg: msg || document.body, kind: "table", tableKind: result.kind, rows: result.rows, cols: result.cols });
      }
    }
    blockDiag = { version: BLOCK_COPY_VERSION, accepted: accepted.slice(0, 20), rejected: rejected.slice(0, 20), tableButtons: out.length, codeButtons: 0 };
    return out;
  }
  let layer = null;
  function ensureLayer() {
    if (layer && layer.isConnected) return layer;
    layer = document.createElement("div"); layer.id = "cpw-blk-layer";
    layer.style.cssText = "position:fixed;inset:0;pointer-events:none;z-index:1";
    const st = document.createElement("style");
    // 既存の小さなカプセルボタン(.cpw-mini)と同じ見た目:半透明の灰色の枠、文字色は継承、角丸
    st.textContent = "#cpw-blk-layer .b{position:fixed;pointer-events:auto;display:flex;gap:4px;font:11px 'Segoe UI','Yu Gothic UI',sans-serif;color:inherit}" +
      "#cpw-blk-layer button{border:1px solid rgba(127,127,127,.45);background:transparent;color:inherit;border-radius:10px;padding:0 7px;font:inherit;font-size:11px;line-height:18px;cursor:pointer;opacity:.75}" +
      "#cpw-blk-layer button:hover{opacity:1;background:rgba(127,127,127,.16)}#cpw-blk-layer button.ok{opacity:1}";
    layer.appendChild(st); (document.body || document.documentElement).appendChild(layer); return layer;
  }
  async function copy(text) {
    try { await navigator.clipboard.writeText(text); return true; } catch (_) {}
    const ta = document.createElement("textarea"); ta.value = text; ta.style.cssText = "position:fixed;left:-9999px;top:0";
    document.body.appendChild(ta); ta.select(); let ok = false; try { ok = document.execCommand("copy"); } catch (_) {} ta.remove(); return ok;
  }
  const textOf = (b, fmt) => fmt === "md" ? toMD(b.el) : toTSV(b.el);
  function btn(wrap, label, title, fn) {
    const b = document.createElement("button"); b.type = "button"; b.textContent = label; b.title = title;
    b.addEventListener("mousedown", (e) => e.preventDefault());
    b.addEventListener("click", async (e) => { e.preventDefault(); e.stopPropagation(); const ok = await fn(); const old = b.textContent; b.textContent = ok ? "✓ コピー済" : "失敗"; b.classList.toggle("ok", ok); setTimeout(() => { b.textContent = old; b.classList.remove("ok"); }, 1300); });
    wrap.appendChild(b);
  }
  let sig = "";
  function draw() {
    const list = blocks(); const vw = innerWidth, vh = innerHeight;
    // 下端が画面内に見えている表・コードだけ(見切れているものには出さない。スクロールして下端が見えると出る)
    const hidden = [];
    const vis = list.filter((b) => {
      const v = visibleBlock(b.el, b.msg); b.__visible = v;
      if (!v.ok) { hidden.push(blockInfo(b.el, { reason: v.reason, clippedBy: v.clippedBy || null })); return false; }
      const r = v.rect; return r.bottom >= 0 && r.bottom + 26 <= vh && r.right > 0 && r.left < vw;
    });
    blockDiag.hidden = hidden.slice(0, 20); blockDiag.visibleButtons = vis.length;
    const key = vis.map((b) => { const r = b.el.getBoundingClientRect(); return [b.kind, Math.round(r.bottom), Math.round(r.right)].join(":"); }).join("|") + "#" + list.length;
    if (key === sig && layer && layer.isConnected) return; sig = key;
    const L = ensureLayer(); [...L.children].forEach((c) => { if (c.tagName !== "STYLE") c.remove(); });
    const byMsg = new Map(); for (const b of list) { if (!byMsg.has(b.msg)) byMsg.set(b.msg, []); byMsg.get(b.msg).push(b); }
    for (const b of vis) {
      const r = b.__visible && b.__visible.rect || b.el.getBoundingClientRect();
      const w = document.createElement("div"); w.className = "b";
      const group = byMsg.get(b.msg);
      btn(w, "表をコピー", "タブ区切り(Excel に貼ると、セルに展開されます)", () => copy(textOf(b, "tsv"))); btn(w, "MD", "Markdown の表でコピー", () => copy(textOf(b, "md")));
      if (group.length > 1 && group[0] === b) {
        btn(w, "回答内の全" + group.length + "表", "この回答の表を Markdown で順にまとめてコピー", () => copy(group.map((g) => toMD(g.el)).join("\n\n")));
      }
      L.appendChild(w);
      w.__host = b.el;
      const ww = w.getBoundingClientRect().width;
      // 表・コードの右下の外側に置く(右上は標準の複製ボタンがあるため)。位置は画面内へ無理に寄せない
      w.style.left = Math.max(2, Math.min(vw - ww - 4, r.right - ww)) + "px"; w.style.top = Math.round(r.bottom + 3) + "px";
      // 入力欄など、ほかの要素がボタンの位置を覆っているときは出さない
      const wr = w.getBoundingClientRect();
      const probe = (x, y) => { w.style.visibility = "hidden"; const e = document.elementFromPoint(x, y); w.style.visibility = ""; return e; };
      const covered = [[wr.left + 4, wr.top + wr.height / 2], [wr.right - 4, wr.top + wr.height / 2]].some(([x, y]) => {
        const e = probe(x, y); return e && !b.el.contains(e) && !e.contains(b.el) && !(e.closest && e.closest(MSG_SEL)) && !(b.msg.contains && b.msg.contains(e));
      });
      if (covered) w.remove();
    }
  }
  setInterval(() => { try { sig = ''; draw(); } catch (_) {} }, 700);
  addEventListener("scroll", () => { try { draw(); } catch (_) {} }, true);
  window.__cpwBlockCopyDiag = () => ({ ...blockDiag });
})();
