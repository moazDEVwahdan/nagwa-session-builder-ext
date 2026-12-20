// Runs in the extension's isolated "user script" world: passes messages between the page and background.js.
(function () {
  const TOKEN = "__TOKEN__";
  let port = null;
  const down = m => window.postMessage(Object.assign({ __nsb: TOKEN, dir: 'down' }, m), '*');
  function connect() {
    try {
      port = chrome.runtime.connect({ name: 'nsb' });
      port.onMessage.addListener(down);
      port.onDisconnect.addListener(() => { port = null; setTimeout(connect, 500); });
    } catch (e) { port = null; setTimeout(connect, 1500); }
  }
  connect();
  const send = m => { for (let i = 0; i < 2; i++) { try { if (!port) connect(); port.postMessage(m); return; } catch (e) { port = null; } } };
  window.addEventListener('message', e => {
    const m = e.data; if (e.source !== window || !m || m.__nsb !== TOKEN || m.dir !== 'up') return;
    if (m.t === 'xhr') {
      chrome.runtime.sendMessage({ t: 'xhr', d: m.d }).then(r => down(Object.assign({ t: 'xhr-res', id: m.id }, r || { ok: false, error: 'no answer from the extension' })))
        .catch(err => down({ t: 'xhr-res', id: m.id, ok: false, error: String(err && err.message || err) }));
    } else send(m);
  });
})();
