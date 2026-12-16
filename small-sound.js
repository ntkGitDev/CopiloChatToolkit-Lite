// 小さな音:回答の生成が終わったときに、短い音を1回だけ鳴らす(設定で入にしたときだけ。初期は切)。
// 生成が3秒未満で終わったときは鳴らさない。音は、その場で作る(音声ファイルは使わない)。
(() => {
  if (window.__cpwSmallSound) return; window.__cpwSmallSound = true;
  const KEY = "cpwSound";
  let on = false, ctx = null, lastAt = 0;
  try { chrome.storage.local.get({ [KEY]: false }, (v) => { on = v[KEY] === true; }); } catch (_) {}
  try { chrome.storage.onChanged.addListener((ch, a) => { if (a === "local" && ch[KEY]) { on = ch[KEY].newValue === true; if (on) beep(); } }); } catch (_) {}
  function beep() {
    try {
      ctx = ctx || new (window.AudioContext || window.webkitAudioContext)();
      if (ctx.state === "suspended") ctx.resume();
      const t = ctx.currentTime, g = ctx.createGain();
      g.gain.setValueAtTime(0.0001, t); g.gain.exponentialRampToValueAtTime(0.12, t + 0.02); g.gain.exponentialRampToValueAtTime(0.0001, t + 0.45);
      g.connect(ctx.destination);
      [[880, 0], [1318, 0.12]].forEach(([f, d]) => { const o = ctx.createOscillator(); o.type = "sine"; o.frequency.value = f; o.connect(g); o.start(t + d); o.stop(t + d + 0.3); });
    } catch (_) {}
  }
  window.addEventListener("cpw-gen-done", (e) => {
    if (!on || Date.now() - lastAt < 1500) return;
    if (!(e.detail && e.detail.ms >= 3000)) return;
    lastAt = Date.now(); beep();
  });
  window.__cpwSoundDiag = () => ({ on });
})();
