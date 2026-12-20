// Runs in the PAGE (MAIN world) together with the core. Gives the core the few Tampermonkey functions it uses.
// The token and the stored values are filled in by background.js when the script is registered.
(function () {
  const TOKEN = "__TOKEN__";
  const store = Object.assign({}, __SNAPSHOT__);
  const listeners = new Map(); let lid = 0, xid = 0; const pend = new Map();
  const post = m => window.postMessage(Object.assign({ __nsb: TOKEN, dir: 'up' }, m), '*');
  const clone = v => v === undefined ? undefined : JSON.parse(JSON.stringify(v));
  const b64ToBuf = b => { const s = atob(b), u = new Uint8Array(s.length); for (let i = 0; i < s.length; i++) u[i] = s.charCodeAt(i); return u.buffer; };
  window.addEventListener('message', e => {
    const m = e.data; if (e.source !== window || !m || m.__nsb !== TOKEN || m.dir !== 'down') return;
    if (m.t === 'xhr-res') { const cb = pend.get(m.id); if (cb) { pend.delete(m.id); cb(m); } }
    else if (m.t === 'all') { Object.keys(store).forEach(k => { if (!(k in m.values)) delete store[k]; }); Object.assign(store, m.values); }
    else if (m.t === 'val') {
      const old = store[m.k]; if (m.v === undefined) delete store[m.k]; else store[m.k] = m.v;
      listeners.forEach(l => { if (l.k === m.k) { try { l.fn(m.k, clone(old), clone(m.v), true); } catch (err) { console.error(err); } } });
    }
  });
  const GM_getValue = (k, d) => (k in store) ? clone(store[k]) : d;
  const GM_setValue = (k, v) => { store[k] = clone(v); post({ t: 'set', k, v: clone(v) }); };
  const GM_addValueChangeListener = (k, fn) => { const id = ++lid; listeners.set(id, { k, fn }); return id; };
  const GM_removeValueChangeListener = id => { listeners.delete(id); };
  const GM_openInTab = (url, o) => { const id = ++xid; post({ t: 'open', id, url, active: !(o && o.active === false) }); return { close() { post({ t: 'close-tab', id }); } }; };
  const GM_xmlhttpRequest = d => {
    const id = ++xid;
    const rt = d.responseType === 'arraybuffer' || d.responseType === 'blob' ? d.responseType : 'text';
    pend.set(id, m => {
      if (!m.ok) { (m.timeout ? d.ontimeout : d.onerror) && (m.timeout ? d.ontimeout() : d.onerror({ error: m.error, finalUrl: d.url })); return; }
      const r = { status: m.status, statusText: m.statusText, finalUrl: m.finalUrl, responseHeaders: m.headers, readyState: 4 };
      if (m.b64 !== undefined) { const buf = b64ToBuf(m.b64); r.response = rt === 'blob' ? new Blob([buf]) : buf; r.responseText = ''; }
      else { r.responseText = m.text; r.response = m.text; }
      d.onload && d.onload(r);
    });
    post({ t: 'xhr', id, d: { method: d.method || 'GET', url: d.url, headers: d.headers, data: typeof d.data === 'string' ? d.data : undefined, timeout: d.timeout, responseType: rt } });
    return { abort() { pend.delete(id); } };
  };
  (function (GM_xmlhttpRequest, GM_setValue, GM_getValue, GM_addValueChangeListener, GM_removeValueChangeListener, GM_openInTab, unsafeWindow, JSZip) {
//__CORE__
  })(GM_xmlhttpRequest, GM_setValue, GM_getValue, GM_addValueChangeListener, GM_removeValueChangeListener, GM_openInTab, window, window.JSZip);
})();
