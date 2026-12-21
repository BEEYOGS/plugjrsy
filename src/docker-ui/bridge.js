/**
 * in.torma Jersey Studio v3.1 — Multi-Host Bridge
 * Detects automatically:
 *   1. Local Windows COM HTTP Bridge (http://127.0.0.1:47890)
 *   2. WebView2 Host Object (future C# Addon)
 *   3. Offline Browser Simulator (for preview/testing without CorelDRAW)
 */
(function () {
  const API_BASE = window.INTORMA_BRIDGE_URL || 'http://127.0.0.1:47890';
  let liveMode = false;

  async function probeHost() {
    try {
      const ctrl = new AbortController();
      const timer = setTimeout(() => ctrl.abort(), 900);
      const res = await fetch(`${API_BASE}/api/status`, { signal: ctrl.signal });
      clearTimeout(timer);
      if (res.ok) {
        const data = await res.json();
        liveMode = true;
        return { mode: 'LIVE_COM', connected: true, data };
      }
    } catch (_) {}
    if (window.chrome && window.chrome.webview) {
      return { mode: 'WEBVIEW2', connected: true, data: {} };
    }
    liveMode = false;
    return { mode: 'SIMULATOR', connected: false, data: { docName: 'Preview Offline', selCount: 0 } };
  }

  async function invoke(endpoint, payload) {
    if (liveMode) {
      const res = await fetch(`${API_BASE}${endpoint}`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(payload || {}),
      });
      return res.json();
    }
    if (window.chrome && window.chrome.webview) {
      window.chrome.webview.postMessage({ endpoint, payload });
      return { ok: true, code: 'QUEUED', message: `Terkirim ke WebView2: ${endpoint}` };
    }
    // Honest simulation fallback
    return {
      ok: true,
      code: 'SIMULATOR',
      simulated: true,
      message: `Mode preview offline (${endpoint}). Jalankan Start_inTorma_Studio.bat untuk eksekusi live di CorelDRAW.`,
    };
  }

  window.InTormaBridge = {
    probeHost,
    isLive: () => liveMode,
    runPipeline: (cfg) => invoke('/api/run', cfg),
    runSizeQty: (sizeQty, cfg) => invoke('/api/run', Object.assign({}, cfg, { sourceMode: 3, sizeQty })),
    applyTag: (tagName) => invoke('/api/tag', { tagName }),
    preFlight: () => invoke('/api/preflight', {}),
    autoSusun: (rollWidth, gap) => invoke('/api/autosusun', { rollWidth, gap }),
    exportCsv: () => invoke('/api/csv-template', {}),
    undo: () => invoke('/api/undo', {}),
  };
})();
