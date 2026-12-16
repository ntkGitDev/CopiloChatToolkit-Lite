// ZIP 解凍処理の共通部分（画面の部品は prompt-queue.js、パスワードの設定は zip-popup.js）
// 「ZIP解凍して添付」と「ZIP構造アップロード」は、ここにある同じ解析・復号・パスワード確認処理を使う。
// ・ブラウザーの中だけで解凍する（外部へは送らない）
// ・対応：無圧縮(0)・Deflate(8)、従来の ZIP 暗号(ZipCrypto)・AES 暗号(WinZip AES-128/192/256)、ZIP64、日本語のファイル名(UTF-8・Shift_JIS)
// ・解凍できるのは「ZIP の中にファイルだけが平らに並んでいるもの」だけ。フォルダーを含む ZIP は、階層に意味があり
//   1階層にまとめるとファイル名が重なるおそれがあるので、解凍しない
// ・パスワードが要るときは、登録した3つのパターンを順に試す。パターン中の yyyymmdd は今日の日付(例 20261122)に読み替える
(() => {
  if (globalThis.cpwZip) return;
  const ZIP_VERSION = "2.3.0";

  class ZipError extends Error {
    constructor(code, message, detail) { super(message); this.code = code; this.detail = detail || null; }
  }

  // ---- CRC32 ----
  const CRC_T = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  function crc32(u8) { let c = 0xffffffff; for (let i = 0; i < u8.length; i++) c = CRC_T[(c ^ u8[i]) & 0xff] ^ (c >>> 8); return (c ^ 0xffffffff) >>> 0; }
  const crcByte = (c, b) => (CRC_T[(c ^ b) & 0xff] ^ (c >>> 8)) >>> 0;

  // ---- パスワードのパターン(yyyymmdd → 今日の日付) ----
  function today(d) { d = d || new Date(); return String(d.getFullYear()) + String(d.getMonth() + 1).padStart(2, "0") + String(d.getDate()).padStart(2, "0"); }
  // 日付の書式：yyyy(年4桁)・yy(年2桁)・mm(月2桁)・dd(日2桁)を2つ以上つなげたもの(yyyymmdd・yymmdd・mmdd・yyyymm・ddmmyyyy など)と、yyyy 単独。
  // 間に - _ . / を入れてもよい(yyyy-mm-dd・yyyy_mm など)。大文字・小文字は区別しない。mm は「月」(分ではない)。
  // 「mm」「dd」が1つだけの部分は、ふつうの文字(Summer など)と区別できないので、読み替えない
  const DATE_RE = /(?:yyyy|yy|mm|dd)(?:[-_./]?(?:yyyy|yy|mm|dd))+|yyyy/gi;
  function expandPassword(p, d) {
    d = d || new Date();
    const y = String(d.getFullYear()), m = String(d.getMonth() + 1).padStart(2, "0"), dd = String(d.getDate()).padStart(2, "0");
    const val = { yyyy: y, yy: y.slice(-2), mm: m, dd };
    return String(p == null ? "" : p).replace(DATE_RE, (s) => s.replace(/yyyy|yy|mm|dd/gi, (t) => val[t.toLowerCase()]));
  }
  function passwordCandidates(patterns, d) {
    const out = [];
    for (const p of patterns || []) { if (p == null || p === "") continue; const v = expandPassword(p, d); if (!out.includes(v)) out.push(v); }
    return out;
  }

  // ---- 従来の ZIP 暗号(ZipCrypto) ----
  function zipCryptoKeys(pwBytes) {
    const k = [0x12345678, 0x23456789, 0x34567890];
    for (const b of pwBytes) zcUpdate(k, b);
    return k;
  }
  function zcUpdate(k, b) {
    k[0] = crcByte(k[0], b);
    k[1] = (k[1] + (k[0] & 0xff)) >>> 0;
    k[1] = (Math.imul(k[1], 134775813) + 1) >>> 0;
    k[2] = crcByte(k[2], k[1] >>> 24);
  }
  function zcDecrypt(k, data) {
    const out = new Uint8Array(data.length);
    for (let i = 0; i < data.length; i++) {
      const t = (k[2] | 2) & 0xffff;
      const c = data[i] ^ ((Math.imul(t, t ^ 1) >>> 8) & 0xff);
      zcUpdate(k, c); out[i] = c;
    }
    return out;
  }

  // ---- AES(暗号化方向だけ。WinZip AES は CTR なので、復号にも暗号化の関数を使う) ----
  const AES = (() => {
    const S = new Uint8Array(256), T0 = new Uint32Array(256), T1 = new Uint32Array(256), T2 = new Uint32Array(256), T3 = new Uint32Array(256);
    const xt = (a) => ((a << 1) ^ (a & 0x80 ? 0x1b : 0)) & 0xff;
    // S-box を計算で作る
    let p = 1, q = 1;
    do {
      p = p ^ ((p << 1) & 0xff) ^ (p & 0x80 ? 0x1b : 0);
      q ^= q << 1; q ^= q << 2; q ^= q << 4; q &= 0xff; if (q & 0x80) q ^= 0x09;
      const x = q ^ ((q << 1) | (q >> 7)) & 0xff ^ ((q << 2) | (q >> 6)) & 0xff ^ ((q << 3) | (q >> 5)) & 0xff ^ ((q << 4) | (q >> 4)) & 0xff;
      S[p] = (x ^ 0x63) & 0xff;
    } while (p !== 1);
    S[0] = 0x63;
    for (let i = 0; i < 256; i++) {
      const s = S[i], s2 = xt(s), s3 = s2 ^ s;
      const w = ((s2 << 24) | (s << 16) | (s << 8) | s3) >>> 0;
      T0[i] = w; T1[i] = ((w >>> 8) | (w << 24)) >>> 0; T2[i] = ((w >>> 16) | (w << 16)) >>> 0; T3[i] = ((w >>> 24) | (w << 8)) >>> 0;
    }
    function expand(key) {
      const nk = key.length / 4, nr = nk + 6, w = new Uint32Array(4 * (nr + 1));
      for (let i = 0; i < nk; i++) w[i] = ((key[4 * i] << 24) | (key[4 * i + 1] << 16) | (key[4 * i + 2] << 8) | key[4 * i + 3]) >>> 0;
      let rc = 1;
      for (let i = nk; i < w.length; i++) {
        let t = w[i - 1];
        if (i % nk === 0) {
          t = ((S[(t >>> 16) & 0xff] << 24) | (S[(t >>> 8) & 0xff] << 16) | (S[t & 0xff] << 8) | S[t >>> 24]) ^ (rc << 24);
          rc = xt(rc);
        } else if (nk > 6 && i % nk === 4) {
          t = (S[t >>> 24] << 24) | (S[(t >>> 16) & 0xff] << 16) | (S[(t >>> 8) & 0xff] << 8) | S[t & 0xff];
        }
        w[i] = (w[i - nk] ^ t) >>> 0;
      }
      return { w, nr };
    }
    function encryptBlock(ks, inp, out) {
      const { w, nr } = ks;
      let a = (((inp[0] << 24) | (inp[1] << 16) | (inp[2] << 8) | inp[3]) ^ w[0]) >>> 0;
      let b = (((inp[4] << 24) | (inp[5] << 16) | (inp[6] << 8) | inp[7]) ^ w[1]) >>> 0;
      let c = (((inp[8] << 24) | (inp[9] << 16) | (inp[10] << 8) | inp[11]) ^ w[2]) >>> 0;
      let d = (((inp[12] << 24) | (inp[13] << 16) | (inp[14] << 8) | inp[15]) ^ w[3]) >>> 0;
      let k = 4;
      for (let r = 1; r < nr; r++) {
        const a2 = T0[a >>> 24] ^ T1[(b >>> 16) & 0xff] ^ T2[(c >>> 8) & 0xff] ^ T3[d & 0xff] ^ w[k];
        const b2 = T0[b >>> 24] ^ T1[(c >>> 16) & 0xff] ^ T2[(d >>> 8) & 0xff] ^ T3[a & 0xff] ^ w[k + 1];
        const c2 = T0[c >>> 24] ^ T1[(d >>> 16) & 0xff] ^ T2[(a >>> 8) & 0xff] ^ T3[b & 0xff] ^ w[k + 2];
        const d2 = T0[d >>> 24] ^ T1[(a >>> 16) & 0xff] ^ T2[(b >>> 8) & 0xff] ^ T3[c & 0xff] ^ w[k + 3];
        a = a2 >>> 0; b = b2 >>> 0; c = c2 >>> 0; d = d2 >>> 0; k += 4;
      }
      const fin = (x0, x1, x2, x3, kw) => (((S[x0 >>> 24] << 24) | (S[(x1 >>> 16) & 0xff] << 16) | (S[(x2 >>> 8) & 0xff] << 8) | S[x3 & 0xff]) ^ kw) >>> 0;
      const o0 = fin(a, b, c, d, w[k]), o1 = fin(b, c, d, a, w[k + 1]), o2 = fin(c, d, a, b, w[k + 2]), o3 = fin(d, a, b, c, w[k + 3]);
      out[0] = o0 >>> 24; out[1] = o0 >>> 16; out[2] = o0 >>> 8; out[3] = o0;
      out[4] = o1 >>> 24; out[5] = o1 >>> 16; out[6] = o1 >>> 8; out[7] = o1;
      out[8] = o2 >>> 24; out[9] = o2 >>> 16; out[10] = o2 >>> 8; out[11] = o2;
      out[12] = o3 >>> 24; out[13] = o3 >>> 16; out[14] = o3 >>> 8; out[15] = o3;
    }
    // WinZip AES の CTR：カウンターは 1 から始まり、リトルエンディアンで増える
    function ctrWinZip(key, data) {
      const ks = expand(key), out = new Uint8Array(data.length), ctr = new Uint8Array(16), stream = new Uint8Array(16);
      for (let pos = 0; pos < data.length; pos += 16) {
        for (let j = 0; j < 16; j++) { if (++ctr[j] !== 0) break; }
        encryptBlock(ks, ctr, stream);
        const n = Math.min(16, data.length - pos);
        for (let j = 0; j < n; j++) out[pos + j] = data[pos + j] ^ stream[j];
      }
      return out;
    }
    return { expand, encryptBlock, ctrWinZip };
  })();

  const subtle = () => (globalThis.crypto && globalThis.crypto.subtle) || null;
  async function pbkdf2Sha1(pwBytes, salt, iterations, bytes) {
    const s = subtle(); if (!s) throw new ZipError("nocrypto", "この画面では AES 暗号の ZIP を解凍できません(暗号の機能が使えません)。");
    const key = await s.importKey("raw", pwBytes, "PBKDF2", false, ["deriveBits"]);
    return new Uint8Array(await s.deriveBits({ name: "PBKDF2", hash: "SHA-1", salt, iterations }, key, bytes * 8));
  }
  async function hmacSha1(keyBytes, data) {
    const s = subtle();
    const key = await s.importKey("raw", keyBytes, { name: "HMAC", hash: "SHA-1" }, false, ["sign"]);
    return new Uint8Array(await s.sign("HMAC", key, data));
  }

  // ---- 展開 ----
  async function inflateRaw(u8) {
    if (typeof DecompressionStream !== "function") throw new ZipError("nodeflate", "このブラウザーでは圧縮された ZIP を解凍できません。");
    const ds = new DecompressionStream("deflate-raw");
    const stream = new Blob([u8]).stream().pipeThrough(ds);
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }
  async function decompress(method, u8, name) {
    if (method === 0) return u8;
    if (method === 8) {
      try { return await inflateRaw(u8); } catch (e) { if (e instanceof ZipError) throw e; throw new ZipError("corrupt", "「" + name + "」を展開できませんでした(壊れているか、パスワードが違います)。"); }
    }
    const names = { 9: "Deflate64", 12: "BZIP2", 14: "LZMA", 93: "Zstandard", 95: "XZ", 98: "PPMd" };
    throw new ZipError("method", "「" + name + "」は対応していない圧縮方式(" + (names[method] || "方式 " + method) + ")です。Deflate(標準)で圧縮し直してください。");
  }

  // ---- ファイル名 ----
  function decodeName(bytes, utf8Flag) {
    if (utf8Flag) return new TextDecoder("utf-8").decode(bytes);
    let ascii = true; for (const b of bytes) if (b > 0x7f) { ascii = false; break; }
    if (ascii) return new TextDecoder("utf-8").decode(bytes);
    try { return new TextDecoder("utf-8", { fatal: true }).decode(bytes); } catch (_) {}
    try { return new TextDecoder("shift_jis").decode(bytes); } catch (_) {}
    return new TextDecoder("utf-8").decode(bytes);
  }
  const IGNORE = (n) => /^__MACOSX\//i.test(n) || /(^|\/)\.DS_Store$/i.test(n);

  const MIME = { txt: "text/plain", csv: "text/csv", tsv: "text/tab-separated-values", md: "text/markdown", json: "application/json", xml: "application/xml", html: "text/html", htm: "text/html",
    pdf: "application/pdf", png: "image/png", jpg: "image/jpeg", jpeg: "image/jpeg", gif: "image/gif", webp: "image/webp", bmp: "image/bmp", svg: "image/svg+xml",
    doc: "application/msword", docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    xls: "application/vnd.ms-excel", xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", xlsm: "application/vnd.ms-excel.sheet.macroEnabled.12",
    ppt: "application/vnd.ms-powerpoint", pptx: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    zip: "application/zip", rtf: "application/rtf", vtt: "text/vtt", log: "text/plain", py: "text/plain", js: "text/javascript", css: "text/css", eml: "message/rfc822", msg: "application/vnd.ms-outlook" };
  const mimeOf = (name) => MIME[(name.split(".").pop() || "").toLowerCase()] || "application/octet-stream";

  // ---- 中央ディレクトリ ----
  function parseDirectory(u8) {
    const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    const u16 = (o) => dv.getUint16(o, true), u32 = (o) => dv.getUint32(o, true), u64 = (o) => dv.getUint32(o, true) + dv.getUint32(o + 4, true) * 0x100000000;
    let eocd = -1;
    for (let i = u8.length - 22, stop = Math.max(0, u8.length - 22 - 65535); i >= stop; i--) if (u32(i) === 0x06054b50) { eocd = i; break; }
    if (eocd < 0) throw new ZipError("notzip", "ZIP ファイルとして読み込めませんでした(壊れているか、ZIP 以外の形式です)。");
    if (u16(eocd + 4) !== 0 || u16(eocd + 6) !== 0) throw new ZipError("split", "分割された ZIP は解凍できません。");
    let count = u16(eocd + 10), cdSize = u32(eocd + 12), cdOff = u32(eocd + 16);
    if (count === 0xffff || cdSize === 0xffffffff || cdOff === 0xffffffff) {
      const loc = eocd - 20;
      if (loc >= 0 && u32(loc) === 0x07064b50) {
        const z = u64(loc + 8);
        if (z + 56 <= u8.length && u32(z) === 0x06064b50) { count = u64(z + 32); cdSize = u64(z + 40); cdOff = u64(z + 48); }
      }
    }
    if (cdOff + cdSize > u8.length) throw new ZipError("notzip", "ZIP ファイルの目次が壊れています。");
    const entries = [];
    let p = cdOff;
    for (let n = 0; n < count; n++) {
      if (p + 46 > u8.length || u32(p) !== 0x02014b50) throw new ZipError("notzip", "ZIP ファイルの目次が壊れています。");
      const flags = u16(p + 8);
      let method = u16(p + 10);
      const modTime = u16(p + 12), crc = u32(p + 16);
      let csize = u32(p + 20), usize = u32(p + 24);
      const nlen = u16(p + 28), xlen = u16(p + 30), clen = u16(p + 32);
      let lho = u32(p + 42);
      const nameBytes = u8.subarray(p + 46, p + 46 + nlen);
      let name = decodeName(nameBytes, (flags & 0x800) !== 0);
      let aes = null;
      for (let x = p + 46 + nlen, end = x + xlen; x + 4 <= end;) {
        const id = u16(x), sz = u16(x + 2), d = x + 4;
        if (id === 0x0001) { // ZIP64
          let q = d;
          if (usize === 0xffffffff) { usize = u64(q); q += 8; }
          if (csize === 0xffffffff) { csize = u64(q); q += 8; }
          if (lho === 0xffffffff) { lho = u64(q); q += 8; }
        } else if (id === 0x7075 && sz >= 5) { // Info-ZIP Unicode Path
          try { name = new TextDecoder("utf-8", { fatal: true }).decode(u8.subarray(d + 5, d + sz)); } catch (_) {}
        } else if (id === 0x9901 && sz >= 7) { // WinZip AES
          aes = { version: u16(d), strength: u8[d + 4], method: u16(d + 5) };
        }
        x = d + sz;
      }
      name = name.replace(/\\/g, "/");
      entries.push({ name, flags, method, modTime, crc, csize, usize, lho, aes, encrypted: (flags & 1) !== 0 });
      p += 46 + nlen + xlen + clen;
    }
    return { entries, u16, u32 };
  }

  // 解凍してよい形かを調べる。許すのは次の2つだけ
  //  (1) ファイルだけが平らに並んでいる
  //  (2) いちばん上にフォルダーが1つだけあり、ZIP の直下にはファイルがなく、そのフォルダーの中にファイルだけが並んでいる(フォルダーで包んだ形)
  // それ以外(フォルダーとファイルが同じ階層にある・フォルダーが2つ以上・フォルダーの中にさらにフォルダーがある)は、
  // 階層に意味があり、1か所にまとめるとファイル名が重なるおそれがあるので、解凍しない
  function checkFlat(entries) {
    const rootFiles = [], deep = [], tops = new Set();
    let wrapped = [];
    for (const e of entries) {
      if (IGNORE(e.name)) continue;
      const nm = e.name.replace(/^\.\//, "");
      const isDir = nm.endsWith("/");
      const parts = nm.replace(/\/+$/, "").split("/").filter(Boolean);
      if (!parts.length) continue;
      if (parts.length === 1 && !isDir) { rootFiles.push(e); continue; }
      tops.add(parts[0]);
      if (isDir && parts.length === 1) continue;            // 最上位のフォルダー自身
      if (isDir || parts.length > 2) { deep.push(parts.slice(0, -1).join("/") + "/"); continue; } // その中のフォルダー
      e.name = parts[1]; wrapped.push(e);                    // フォルダー/ファイル
    }
    const bad = (msg, detail) => { throw new ZipError("nested", msg, detail); };
    const note = "階層に意味がある ZIP を1つにまとめると、ファイル名が重なるおそれがあります。解凍できるのは、ファイルだけが平らに並んだ ZIP(または、それを1つのフォルダーで包んだ ZIP)です。";
    if (tops.size && rootFiles.length) bad("この ZIP は、フォルダー(" + [...tops].slice(0, 5).map((t) => t + "/").join("、") + ")と同じ階層にファイルがあるため解凍しません。" + note, { folders: [...tops], files: rootFiles.length });
    if (tops.size > 1) bad("この ZIP はフォルダーを複数含んでいる(" + [...tops].slice(0, 5).map((t) => t + "/").join("、") + ")ため解凍しません。" + note, { folders: [...tops] });
    if (deep.length) { const l = [...new Set(deep)]; bad("この ZIP は、フォルダーの中にさらにフォルダーがある(" + l.slice(0, 5).join("、") + ")ため解凍しません。" + note, { folders: l }); }
    const files = tops.size ? wrapped : rootFiles;
    const seen = new Set();
    for (const e of files) { const k = e.name.toLowerCase(); if (seen.has(k)) throw new ZipError("duplicate", "同じ名前のファイル(" + e.name + ")が複数入っているため解凍しません。"); seen.add(k); }
    if (!files.length) throw new ZipError("empty", "ZIP の中にファイルがありません。");
    files.wrapper = tops.size ? [...tops][0] : null;
    return files;
  }

  // ZIP構造アップロード用。階層は壊さず path に残し、危険なパスだけを除外する。
  // 復号やパスワード確認は、下の extractCore で「ZIP解凍して添付」と共通にする。
  function checkStructure(entries, limit) {
    const files = [];
    const seen = new Set();
    for (const src of entries) {
      if (IGNORE(src.name)) continue;
      let path = String(src.name || "").replace(/\\/g, "/").replace(/^\.\/+/, "").replace(/\/{2,}/g, "/");
      if (!path || path.endsWith("/")) continue;
      const parts = path.split("/");
      if (path.startsWith("/") || /^[a-z]:/i.test(path) || parts.some((p) => !p || p === "." || p === ".." || /[\u0000-\u001f]/.test(p))) {
        throw new ZipError("unsafe", "安全でないパス「" + path + "」があるため解凍しません。");
      }
      const key = path.toLowerCase();
      if (seen.has(key)) throw new ZipError("duplicate-path", "同じパス「" + path + "」が複数あるため解凍しません。");
      seen.add(key);
      files.push({ ...src, name: path, path });
    }
    if (!files.length) throw new ZipError("empty", "ZIP の中にファイルがありません。");
    const max = limit == null ? 200 : limit;
    if (files.length > max) throw new ZipError("toomany", "ZIP の中のファイルが多すぎます(" + files.length + " 個、上限 " + max + " 個)。");
    return files;
  }

  // 1つのファイルを、1つのパスワードで取り出す。パスワードが違うときは null
  async function extractEntry(u8, dir, e, password) {
    const { u16, u32 } = dir;
    if (e.lho + 30 > u8.length || u32(e.lho) !== 0x04034b50) throw new ZipError("notzip", "「" + e.name + "」の位置が壊れています。");
    const start = e.lho + 30 + u16(e.lho + 26) + u16(e.lho + 28);
    if (start + e.csize > u8.length) throw new ZipError("notzip", "「" + e.name + "」のデータが途中で切れています。");
    let data = u8.subarray(start, start + e.csize);
    let method = e.method, checkCrc = true;
    if (e.encrypted) {
      if (e.flags & 0x40) throw new ZipError("method", "「" + e.name + "」は対応していない暗号方式(強力な暗号化)です。");
      const pw = new TextEncoder().encode(password);
      if (method === 99) {
        if (!e.aes) throw new ZipError("method", "「" + e.name + "」の AES 暗号の情報が読み取れません。");
        const kl = { 1: 16, 2: 24, 3: 32 }[e.aes.strength]; if (!kl) throw new ZipError("method", "「" + e.name + "」は対応していない AES の強さです。");
        const sl = kl / 2;
        if (data.length < sl + 2 + 10) throw new ZipError("notzip", "「" + e.name + "」のデータが壊れています。");
        const salt = data.subarray(0, sl), pwv = data.subarray(sl, sl + 2), body = data.subarray(sl + 2, data.length - 10), auth = data.subarray(data.length - 10);
        const dk = await pbkdf2Sha1(pw, salt, 1000, 2 * kl + 2);
        if (dk[2 * kl] !== pwv[0] || dk[2 * kl + 1] !== pwv[1]) return null;
        const mac = await hmacSha1(dk.subarray(kl, 2 * kl), body);
        for (let i = 0; i < 10; i++) if (mac[i] !== auth[i]) return null;
        data = AES.ctrWinZip(dk.subarray(0, kl), body);
        method = e.aes.method;
        checkCrc = e.aes.version !== 2; // AE-2 は CRC を持たない(HMAC で確かめ済み)
      } else {
        if (data.length < 12) throw new ZipError("notzip", "「" + e.name + "」のデータが壊れています。");
        const k = zipCryptoKeys(pw);
        const head = zcDecrypt(k, data.subarray(0, 12));
        const expect = (e.flags & 0x8) ? (e.modTime >>> 8) & 0xff : (e.crc >>> 24) & 0xff;
        if (head[11] !== expect) return null;
        data = zcDecrypt(k, data.subarray(12));
        try { data = await decompress(method, data, e.name); } catch (err) { if (err.code === "corrupt") return null; throw err; }
        if (crc32(data) !== e.crc) return null; // 確認用の1バイトは偶然一致することがあるので、CRC でも確かめる
        return data;
      }
    }
    const out = await decompress(method, data, e.name);
    if (checkCrc && crc32(out) !== e.crc) {
      if (e.encrypted) return null;
      throw new ZipError("crc", "「" + e.name + "」の中身が壊れています(CRC が一致しません)。");
    }
    return out;
  }

  /**
   * ZIP を解凍する
   * @param {ArrayBuffer|Uint8Array} buf
   * @param {{passwords?: string[], askPassword?: (info)=>Promise<string|null>|string|null, date?: Date, maxTotal?: number, onProgress?: (s)=>void}} opt
   * @returns {Promise<{files: File[], items: {name:string,size:number,type:string,data:Uint8Array}[], encrypted: boolean, usedPassword: number|null}>}
   *   usedPassword は、登録したパターンの何番目(1〜3)で開けたか。手で入れたときは 0、暗号なしは null
   */
  async function extractCore(buf, opt, keepStructure) {
    opt = opt || {};
    const u8 = buf instanceof Uint8Array ? buf : new Uint8Array(buf);
    const dir = parseDirectory(u8);
    let files;
    if (opt.only) {
      // 選んで添付：一覧で選んだパスだけを取り出す。階層はパスに残し、添付名は呼び出し側で決める
      const want = new Set([...opt.only].map((x) => String(x).toLowerCase()));
      files = checkStructure(dir.entries, Infinity).filter((e) => want.has(e.path.toLowerCase()));
      if (!files.length) throw new ZipError("noselection", "解凍するファイルが選ばれていません。");
      if (files.length > SELECT_MAX) throw new ZipError("toomany", "選んだファイルが多すぎます(" + files.length + " 個、上限 " + SELECT_MAX + " 個)。");
    } else files = keepStructure ? checkStructure(dir.entries) : checkFlat(dir.entries);
    const maxTotal = opt.maxTotal || 512 * 1024 * 1024;
    const total = files.reduce((s, e) => s + e.usize, 0);
    if (total > maxTotal) throw new ZipError("toolarge", "解凍後の大きさが大きすぎます(" + Math.round(total / 1048576) + " MB)。");

    const patterns = opt.passwords || [];
    const cands = []; // { pw, idx }  idx: 登録した何番目か
    patterns.forEach((p, i) => { if (p == null || p === "") return; const v = expandPassword(p, opt.date); if (!cands.some((c) => c.pw === v)) cands.push({ pw: v, idx: i + 1 }); });
    let good = null, askedCount = 0, anyEnc = false;
    const maxAsk = opt.maxAsk == null ? 3 : opt.maxAsk;
    const items = [];
    for (let i = 0; i < files.length; i++) {
      const e = files[i];
      if (opt.onProgress) opt.onProgress("解凍中 " + (i + 1) + "/" + files.length + "：" + e.name);
      let data = null;
      if (!e.encrypted) data = await extractEntry(u8, dir, e, "");
      else {
        anyEnc = true;
        const order = good ? [good, ...cands.filter((c) => c !== good)] : cands.slice();
        for (const c of order) { data = await extractEntry(u8, dir, e, c.pw); if (data) { good = c; break; } }
        // 登録したパスワードで開けないときは、手入力を最大 maxAsk 回まで求める(キャンセル・空欄で中止)
        while (!data && opt.askPassword && askedCount < maxAsk) {
          askedCount++;
          const pw = await opt.askPassword({ name: e.name, tried: order.length, attempt: askedCount, max: maxAsk, wrong: askedCount > 1 });
          if (!pw) break;
          data = await extractEntry(u8, dir, e, pw);
          if (data) { good = { pw, idx: 0 }; cands.push(good); }
        }
        if (!data) {
          throw new ZipError(cands.length ? "password" : "nopassword",
            askedCount ? "パスワードが合わなかったか、入力が中止されたため、「" + e.name + "」を開けませんでした。"
            : cands.length ? "登録したパスワード(" + cands.length + "パターン)では「" + e.name + "」を開けませんでした。"
              : "パスワード付きの ZIP ですが、パスワードが登録されていません。拡張機能の設定メニューで登録してください。");
        }
      }
      const path = keepStructure || opt.only ? (e.path || e.name) : e.name;
      items.push({ name: path.split("/").pop(), path, size: data.length, type: mimeOf(path), data });
    }
    const fileObjs = typeof File === "function" ? items.map((it) => new File([it.data], it.name, { type: it.type })) : [];
    return { files: fileObjs, items, wrapper: files.wrapper || null, encrypted: anyEnc, usedPassword: anyEnc && good ? good.idx : null };
  }

  async function extract(buf, opt) { return extractCore(buf, opt, false); }
  async function extractStructure(buf, opt) { return extractCore(buf, opt, true); }

  // 選んで添付：ZIP の中のファイルを、フォルダーを問わず平たく一覧にする（解凍はしない。パスワードも不要）
  const SELECT_MAX = 200;
  function listEntries(buf) {
    const u8 = buf instanceof Uint8Array ? buf : new Uint8Array(buf);
    const dir = parseDirectory(u8);
    return checkStructure(dir.entries, Infinity).map((e) => ({ path: e.path, name: e.path.split("/").pop(), folder: e.path.split("/").slice(0, -1).join("/"), size: e.usize, encrypted: !!e.encrypted }));
  }
  // 一覧で選んだパスだけを解凍する。パスワードの扱い（登録3パターン→手入力3回）は、ほかの2つと同じ
  async function extractSelected(buf, paths, opt) { return extractCore(buf, { ...(opt || {}), only: paths || [] }, true); }

  globalThis.cpwZip = { version: ZIP_VERSION, extract, extractStructure, listEntries, extractSelected, SELECT_MAX, expandPassword, passwordCandidates, today, ZipError, _test: { crc32, AES, checkFlat, checkStructure } };
})();
