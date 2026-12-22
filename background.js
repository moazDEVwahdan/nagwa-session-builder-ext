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
const badge = async () => {
  const { pending, dismissed } = await chrome.storage.local.get(['pending', 'dismissed']);
  const upd = pending && keyOf(pending) !== dismissed;
  chrome.action.setBadgeText({ text: upd ? 'NEW' : stale.size ? '↑' : '' }); chrome.action.setBadgeBackgroundColor({ color: upd ? '#f59e0b' : '#16a34a' });
};
const toolTabs = async () => (await chrome.tabs.query({})).filter(t => isToolUrl(t.url));

// ---------- core code from GitHub ----------
async function fetchRemote() {
  const r = await fetch(CORE_URL + '?t=' + Date.now(), { cache: 'no-store' });
  if (!r.ok) throw new Error('GitHub answered HTTP ' + r.status + ' for ' + CORE_PATH);
  const code = await r.text(), m = /NSB-CORE-VERSION\s+([\w.]+)/.exec(code.slice(0, 300));
  if (!m) throw new Error('the file on GitHub is not the core file (no NSB-CORE-VERSION line)');
  return { code, version: m[1] };
}
const keyOf = p => p ? p.version + ':' + p.code.length : '';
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
/** mode 'apply' = fetch the core and use it now. mode 'check' = fetch it; a newer one is kept as a PENDING update (badge + notification + side panel banner)
 *  and only used when the person says so, unless nothing is installed yet or "update automatically" is on. */
async function refresh(mode) {
  if (mode === true) mode = 'apply'; if (!mode) mode = 'check';
  let changed = false, error = '', remote = null;
  try { remote = await fetchRemote(); } catch (e) { error = String(e && e.message || e); }
  const { core, autoUpdate } = await chrome.storage.local.get(['core', 'autoUpdate']);
  if (remote) {
    const differs = !core || core.code !== remote.code;
    if (!differs) { await chrome.storage.local.remove('pending'); await chrome.storage.local.set({ core: Object.assign({}, core, { fetchedAt: Date.now() }) }); }
    else if (mode === 'apply' || !core || autoUpdate) { await chrome.storage.local.set({ core: { code: remote.code, version: remote.version, fetchedAt: Date.now() } }); await chrome.storage.local.remove('pending'); changed = true; }
    else { await chrome.storage.local.set({ pending: { code: remote.code, version: remote.version, seenAt: Date.now() } }); await announce(remote); }
  }
  try {
    const have = (await usOk()) ? (await chrome.userScripts.getScripts()).length : 0;
    if (changed || mode === 'apply' || !have) { const ok = await register(); if (ok && changed) await setStale((await toolTabs()).map(t => t.id)); }
  } catch (e) { error = error || 'register: ' + String(e && e.message || e); }
  await chrome.storage.local.set({ lastError: error });
  await badge();
  return { changed, error };
}
/** a newer core was found: one notification per version (the buttons apply it or leave it for later) */
async function announce(remote) {
  const k = keyOf(remote), { notified } = await chrome.storage.local.get('notified'); if (notified === k) return;
  await chrome.storage.local.set({ notified: k });
  try {
    chrome.notifications.create('nsb-update', { type: 'basic', iconUrl: chrome.runtime.getURL('icon.png'), title: 'Nagwa Session Builder - \u062a\u062d\u062f\u064a\u062b \u062c\u062f\u064a\u062f v' + remote.version, message: '\u0641\u064a \u0643\u0648\u062f \u062c\u062f\u064a\u062f \u0639\u0644\u0649 GitHub. \u062d\u062f\u0651\u062b \u0627\u0644\u0622\u0646 \u0623\u0648 \u0623\u062c\u0651\u0644\u0647 \u0644\u0645\u0627 \u062a\u062d\u0628.', buttons: [{ title: '\u062a\u062d\u062f\u064a\u062b \u0627\u0644\u0622\u0646' }, { title: '\u0628\u0639\u062f\u064a\u0646' }], requireInteraction: true, priority: 2 });
  } catch (e) {}
}
chrome.notifications.onButtonClicked.addListener((id, i) => { if (id !== 'nsb-update') return; if (i === 0) refresh('apply'); else dismissUpdate(); chrome.notifications.clear(id); });
chrome.notifications.onClicked.addListener(id => { if (id === 'nsb-update') chrome.notifications.clear(id); });
async function dismissUpdate() { const { pending } = await chrome.storage.local.get('pending'); await chrome.storage.local.set({ dismissed: keyOf(pending) }); await badge(); }
const autoRefresh = () => { if (Date.now() - lastAuto < 60000) return; lastAuto = Date.now(); refresh('check'); };

chrome.runtime.onInstalled.addListener(() => { chrome.sidePanel.setPanelBehavior({ openPanelOnActionClick: true }); refresh('apply'); });
chrome.runtime.onStartup.addListener(() => { chrome.sidePanel.setPanelBehavior({ openPanelOnActionClick: true }); loadStale().then(() => refresh('check')); });
chrome.alarms.create('nsb-poll', { periodInMinutes: 5 });
chrome.alarms.onAlarm.addListener(a => { if (a.name === 'nsb-poll') refresh('check'); });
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
    if (m.t === 'refresh' || m.t === 'apply-update') { const r = await refresh('apply'); send(Object.assign(r, await status())); }
    else if (m.t === 'check') { const r = await refresh('check'); send(Object.assign(r, await status())); }
    else if (m.t === 'dismiss-update') { await dismissUpdate(); send(await status()); }
    else if (m.t === 'set-auto') { await chrome.storage.local.set({ autoUpdate: !!m.v }); if (m.v) await refresh('check'); send(await status()); }
    else if (m.t === 'reload-tabs') { for (const t of await toolTabs()) chrome.tabs.reload(t.id); send(await status()); }
    else if (m.t === 'open-ext-settings') { chrome.tabs.create({ url: 'chrome://extensions/?id=' + chrome.runtime.id }); send({}); }
    else send(await status());
  })();
  return true;
});
async function status() {
  const { core, lastError, pending, dismissed, autoUpdate } = await chrome.storage.local.get(['core', 'lastError', 'pending', 'dismissed', 'autoUpdate']);
  const tabs = (await toolTabs()).filter(t => /^https:\/\/(content-tools|qms)\.nagwa\.com\//.test(t.url)).map(t => ({ id: t.id, title: t.title, url: t.url, connected: [...ports].some(p => p.tabId === t.id), stale: stale.has(t.id) }));
  return { usOk: await usOk(), version: core && core.version, fetchedAt: core && core.fetchedAt, lastError, source: CORE_URL, tabs, staleCount: stale.size, pending: pending ? { version: pending.version, dismissed: keyOf(pending) === dismissed } : null, autoUpdate: !!autoUpdate };
}
// make sure everything is in place whenever the worker wakes up
loadStale().then(async () => { if (!(await chrome.storage.local.get('core')).core) refresh('apply'); });
