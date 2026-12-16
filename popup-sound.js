(() => {
  const el = document.getElementById("tSound"); if (!el) return;
  try { chrome.storage.local.get({ cpwSound: false }, (v) => { el.checked = v.cpwSound === true; }); } catch (_) {}
  el.addEventListener("change", () => { try { chrome.storage.local.set({ cpwSound: el.checked }); } catch (_) {} });
  const approval = document.getElementById("tApprovalAlerts");
  if (approval) {
    try { chrome.storage.local.get({ cpwApprovalAlerts: true }, (v) => { approval.checked = v.cpwApprovalAlerts !== false; }); } catch (_) {}
    approval.addEventListener("change", () => { try { chrome.storage.local.set({ cpwApprovalAlerts: approval.checked }); } catch (_) {} });
  }
})();
