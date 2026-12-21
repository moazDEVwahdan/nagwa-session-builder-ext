// Nagwa Session Builder - service worker.
// Fetches the core code from GitHub, registers it as a user script (page + relay) and acts as the "Tampermonkey" backend:
// cross-origin requests, values shared between tabs, opening tabs.
const OWNER = 'moazDEVwahdan', REPO = 'nagwa-session-builder-ext', BRANCH = 'main', CORE_PATH = 'core/nsb-core.js';
const CORE_URL = `https://raw.githubusercontent.com/${OWNER}/${REPO}/${BRANCH}/${CORE_PATH}`;
const MATCHES = ['https://content-tools.nagwa.com/session-authoring-tool/*', 'https://qms.nagwa.com/*', 'https://docs.google.com/presentation/d/*'];
const isToolUrl = u => /^https:\/\/(content-tools\.nagwa\.com\/session-authoring-tool\/|qms\.nagwa\.com\/|docs\.google\.com\/presentation\/d\/)/.test(u || '');

// ---------- state ----------
let vals = null;                       // values shared between tabs (GM_setValue / GM_getValue)
const loadVals = async () => vals || (vals = (await chrome.storage.session.get('vals')).vals || {});
const saveVals = () => chrome.storage.session.set({ vals });
const ports = new Set();               // {port, tabId}
const opened = new Map();              // "tab:id" -> opened tab id
let stale = new Set(); let lastAuto = 0;

async function setStale(ids) { stale = new Set(ids); await chrome.storage.session.set({ stale: [...ids] }); badge(); }
async function loadStale() { stale = new Set((await chrome.storage.session.get('stale')).stale || []); }
const badge = () => { chrome.action.setBadgeText({ text: stale.size ? '↑' : '' }); chrome.action.setBadgeBackgroundColor({ color: '#16a34a' }); };
const toolTabs = async () => (await chrome.tabs.query({})).filter(t => isToolUrl(t.url));

// ---------- core code from GitHub ----------
async function fetchCore() {
  const r = await fetch(CORE_URL + '?t=' + Date.now(), { cache: 'no-store' });
  if (!r.ok) throw new Error('GitHub answered HTTP ' + r.status + ' for ' + CORE_PATH);
  const code = await r.text(), m = /NSB-CORE-VERSION\s+([\w.]+)/.exec(code.slice(0, 300));
  if (!m) throw new Error('the file on GitHub is not the core file (no NSB-CORE-VERSION line)');
  const old = (await chrome.storage.local.get('core')).core;
  const changed = !old || old.code !== code;
  await chrome.storage.local.set({ core: { code, version: m[1], fetchedAt: Date.now() } });
  return changed;
}
async function usOk() { try { await chrome.userScripts.getScripts(); return true; } catch (e) { return false; } }
async function register() {
  const { core } = await chrome.storage.local.get('core'); if (!core) return false;
  if (!(await usOk())) return false;
  const token = crypto.randomUUID().replace(/-/g, '');
  const read = f => fetch(chrome.runtime.getURL(f)).then(r => r.text());
  const [shimT, relayT] = await Promise.all([read('gm-shim.js'), read('relay.js')]);
  const snap = JSON.stringify(await loadVals());
  const shim = shimT.replace('"__TOKEN__"', JSON.stringify(token)).replace('__SNAPSHOT__', () => snap).replace('//__CORE__', () => '\n' + core.code + '\n');
  const relay = relayT.replace('"__TOKEN__"', JSON.stringify(token));
  try { await chrome.userScripts.unregister(); } catch (e) {}
  await chrome.userScripts.configureWorld({ messaging: true });
  await chrome.userScripts.register([
    { id: 'nsb-relay', matches: MATCHES, js: [{ code: relay }], runAt: 'document_start', world: 'USER_SCRIPT' },
    { id: 'nsb-main', matches: MATCHES, js: [{ file: 'vendor/jszip.min.js' }, { code: shim }], runAt: 'document_start', world: 'MAIN' }
  ]);
  return true;
}
/** fetch the core; register it when it changed (or when nothing is registered). Returns a status object. */
async function refresh(force) {
  let changed = false, error = '';
  try { changed = await fetchCore(); } catch (e) { error = String(e && e.message || e); }
  try {
    const have = (await usOk()) ? (await chrome.userScripts.getScripts()).length : 0;
    if (changed || force || !have) { const ok = await register(); if (ok && changed) await setStale((await toolTabs()).map(t => t.id)); }
  } catch (e) { error = error || 'register: ' + String(e && e.message || e); }
  await chrome.storage.local.set({ lastError: error });
  return { changed, error };
}
const autoRefresh = () => { if (Date.now() - lastAuto < 60000) return; lastAuto = Date.now(); refresh(false); };

chrome.runtime.onInstalled.addListener(() => { chrome.sidePanel.setPanelBehavior({ openPanelOnActionClick: true }); refresh(true); });
chrome.runtime.onStartup.addListener(() => { chrome.sidePanel.setPanelBehavior({ openPanelOnActionClick: true }); loadStale().then(() => refresh(false)); });
chrome.alarms.create('nsb-poll', { periodInMinutes: 5 });
chrome.alarms.onAlarm.addListener(a => { if (a.name === 'nsb-poll') refresh(false); });
chrome.tabs.onUpdated.addListener((id, ch, tab) => { if (ch.status === 'loading' && isToolUrl(tab.url)) { stale.delete(id); chrome.storage.session.set({ stale: [...stale] }); badge(); autoRefresh(); } });
chrome.tabs.onRemoved.addListener(id => { if (stale.delete(id)) { chrome.storage.session.set({ stale: [...stale] }); badge(); } });

// ---------- Tampermonkey-like backend ----------
const bufToB64 = buf => { const u = new Uint8Array(buf); let s = ''; for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000)); return btoa(s); };
async function doXhr(d) {
  const ctl = new AbortController(), to = setTimeout(() => ctl.abort(), d.timeout || 120000);
  try {
    const r = await fetch(d.url, { method: d.method || 'GET', headers: d.headers || {}, body: ['GET', 'HEAD'].includes((d.method || 'GET').toUpperCase()) ? undefined : d.data, credentials: 'include', redirect: 'follow', signal: ctl.signal });
    const out = { ok: true, status: r.status, statusText: r.statusText, finalUrl: r.url, headers: [...r.headers].map(([k, v]) => k + ': ' + v).join('\r\n') };
    if (d.responseType === 'arraybuffer' || d.responseType === 'blob') out.b64 = bufToB64(await r.arrayBuffer()); else out.text = await r.text();
    return out;
  } catch (e) { return e && e.name === 'AbortError' ? { ok: false, timeout: true, error: 'timeout' } : { ok: false, error: String(e && e.message || e) }; }
  finally { clearTimeout(to); }
}
chrome.runtime.onUserScriptMessage.addListener((m, sender, send) => { if (m && m.t === 'xhr') { doXhr(m.d).then(send); return true; } });
chrome.runtime.onUserScriptConnect.addListener(port => {
  const p = { port, tabId: port.sender && port.sender.tab && port.sender.tab.id }; ports.add(p);
  loadVals().then(v => { try { port.postMessage({ t: 'all', values: v }); } catch (e) {} });
  port.onMessage.addListener(async m => {
    if (m.t === 'set') {
      await loadVals(); if (m.v === undefined) delete vals[m.k]; else vals[m.k] = m.v; saveVals();
      ports.forEach(q => { if (q !== p) { try { q.port.postMessage({ t: 'val', k: m.k, v: m.v }); } catch (e) {} } });
    } else if (m.t === 'open') {
      try { const t = await chrome.tabs.create({ url: m.url, active: !!m.active }); opened.set(p.tabId + ':' + m.id, t.id); } catch (e) {}
    } else if (m.t === 'close-tab') {
      const id = opened.get(p.tabId + ':' + m.id); if (id) { opened.delete(p.tabId + ':' + m.id); chrome.tabs.remove(id).catch(() => {}); }
    }
  });
  port.onDisconnect.addListener(() => ports.delete(p));
});

// ---------- side panel ----------
chrome.runtime.onMessage.addListener((m, sender, send) => {
  if (!m || sender.id !== chrome.runtime.id || sender.tab) return;
  (async () => {
    if (m.t === 'refresh') { const r = await refresh(true); send(Object.assign(r, await status())); }
    else if (m.t === 'reload-tabs') { for (const t of await toolTabs()) chrome.tabs.reload(t.id); send(await status()); }
    else if (m.t === 'open-ext-settings') { chrome.tabs.create({ url: 'chrome://extensions/?id=' + chrome.runtime.id }); send({}); }
    else send(await status());
  })();
  return true;
});
async function status() {
  const { core, lastError } = await chrome.storage.local.get(['core', 'lastError']);
  const tabs = (await toolTabs()).filter(t => /^https:\/\/(content-tools|qms)\.nagwa\.com\//.test(t.url)).map(t => ({ id: t.id, title: t.title, url: t.url, connected: [...ports].some(p => p.tabId === t.id), stale: stale.has(t.id) }));
  return { usOk: await usOk(), version: core && core.version, fetchedAt: core && core.fetchedAt, lastError, source: CORE_URL, tabs, staleCount: stale.size };
}
// make sure everything is in place whenever the worker wakes up
loadStale().then(async () => { if (!(await chrome.storage.local.get('core')).core) refresh(true); });
