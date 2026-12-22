const $ = id => document.getElementById(id);
const send = m => chrome.runtime.sendMessage(m);
const esc = s => String(s || '').replace(/[&<>]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]));
function show(s) {
  if (!s) return;
  $('us').hidden = s.usOk !== false;
  $('ver').textContent = s.version ? 'v' + s.version : 'لسه ما اتحمّلش';
  $('when').textContent = s.fetchedAt ? new Date(s.fetchedAt).toLocaleTimeString() : '-';
  if (s.source) $('src').href = s.source;
  $('err').hidden = !s.lastError; $('err').textContent = s.lastError || '';
  $('upd').hidden = !(s.pending && !s.pending.dismissed); if (s.pending) $('updv').textContent = 'v' + s.pending.version; $('auto').checked = !!s.autoUpdate;
  $('reload').disabled = !s.staleCount;
  $('hint').hidden = !s.staleCount; $('hint').textContent = s.staleCount ? 'في كود جديد: أعد تحميل تابات الأدوات عشان يشتغل (لو في run شغّال استنى يخلص).' : '';
  $('tabs').innerHTML = (s.tabs || []).map(t => '<li>' + (t.connected ? '<span class="ok">●</span>' : '<span class="bad">●</span>') + ' ' + esc(t.title || t.url) + (t.stale ? ' <b>(نسخة قديمة)</b>' : '') + '</li>').join('') || '<li class="k">مفيش تابات أدوات مفتوحة</li>';
}
async function poll() { try { show(await send({ t: 'status' })); } catch (e) {} }
$('refresh').onclick = async () => { $('refresh').disabled = true; $('refresh').textContent = 'جاري التحديث...'; try { show(await send({ t: 'refresh' })); } finally { $('refresh').disabled = false; $('refresh').textContent = 'تحديث الكود من GitHub'; } };
$('updGo').onclick = async () => { $('updGo').disabled = true; try { show(await send({ t: 'apply-update' })); } finally { $('updGo').disabled = false; } };
$('updLater').onclick = async () => show(await send({ t: 'dismiss-update' }));
$('auto').onchange = async () => show(await send({ t: 'set-auto', v: $('auto').checked }));
$('reload').onclick = async () => show(await send({ t: 'reload-tabs' }));
$('openSet').onclick = () => send({ t: 'open-ext-settings' });
poll(); setInterval(poll, 2000);
send({ t: 'check' }).then(show).catch(() => {});   // every time the panel is opened GitHub is checked (a newer core is only offered, not applied)
