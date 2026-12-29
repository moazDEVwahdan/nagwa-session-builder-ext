// NSB-CORE-VERSION 6.33
// Loaded by the small 'Nagwa Session Builder v2' userscript (nagwa-session-builder.user.js). Do not install this file directly.
let NSB_BR = null;

/* Two jobs:
 *  - in the Session Authoring Tool tab: answers the main script (window.postMessage): "ping", "pptx" (download + unzip a Google Slides deck with YOUR Google login),
 *    "qms" (forward a job to the open QMS tab and wait for the answer).
 *  - in the QMS tab: remembers the request headers the QMS site itself sends to its API (your login), and runs the jobs the tool tab sends (create a section).
 * Nothing is sent anywhere except Google (the deck you point at) and qms-api.nagwa.com.  */
(function () {
  'use strict';
  const W = unsafeWindow;
  const gmReq = o => new Promise((res, rej) => GM_xmlhttpRequest(Object.assign({ onload: res, onerror: e => rej(new Error('network error ' + (o.url || '') + (e && e.error ? ' (' + String(e.error).slice(0, 160) + ')' : '') + (e && e.finalUrl ? ' -> ' + String(e.finalUrl).replace(/[?].*/, '').slice(0, 120) : ''))), ontimeout: () => rej(new Error('timeout ' + (o.url || ''))), timeout: 120000 }, o)));

  // =================== Google Slides tab (opened by the tool tab, same-origin download with your own login) ===================
  if (location.hostname === 'docs.google.com') {
    const m = /[#&]nsb=([\w.-]+)/.exec(location.hash); if (!m) return;
    const job = m[1], idm = /\/presentation\/d\/([\w-]+)/.exec(location.pathname); if (!idm) return;
    (async () => {
      let out;
      try {
        const r = await fetch('/presentation/d/' + idm[1] + '/export/pptx', { credentials: 'include' });
        const buf = await r.arrayBuffer(), h = new Uint8Array(buf).slice(0, 2);
        if (r.status !== 200 || h[0] !== 0x50 || h[1] !== 0x4b) throw new Error('could not download the deck (HTTP ' + r.status + ') - are you signed in to Google in this browser with access to it?');
        const zip = await JSZip.loadAsync(buf), data = {};
        for (const name of Object.keys(zip.files)) if (name === 'ppt/presentation.xml' || name === 'ppt/_rels/presentation.xml.rels' || /^ppt\/slides\/slide\d+\.xml$/.test(name)) data[name] = await zip.files[name].async('string');
        out = { id: job, ok: true, data };
      } catch (e) { out = { id: job, ok: false, error: 'download tab: ' + e.message }; }
      GM_setValue('nsb:pptxres', out);
      setTimeout(() => window.close(), 300);
    })();
    return;
  }

  // =================== QMS tab ===================
  if (location.hostname === 'qms.nagwa.com') {
    let hdrs = null; // headers of the last request the site sent to its API
    const keep = h => { const o = {}; Object.keys(h).forEach(k => { if (!/^(content-length|host|origin|referer|user-agent|accept-encoding|connection|cookie)$/i.test(k)) o[k] = h[k]; }); return o; };
    try {
      const X = W.XMLHttpRequest.prototype, open = X.open, set = X.setRequestHeader, send = X.send;
      X.open = function (m, u) { this.__nsb = { u: String(u), h: {} }; return open.apply(this, arguments); };
      X.setRequestHeader = function (k, v) { if (this.__nsb) this.__nsb.h[k] = v; return set.apply(this, arguments); };
      X.send = function () { if (this.__nsb && /qms-api\.nagwa\.com/.test(this.__nsb.u) && Object.keys(this.__nsb.h).length) hdrs = keep(this.__nsb.h); return send.apply(this, arguments); };
      const f = W.fetch;
      W.fetch = function (i, o) { try { const u = String((i && i.url) || i); if (/qms-api\.nagwa\.com/.test(u)) { const h = {}; const src = (o && o.headers) || (i && i.headers); if (src) { if (typeof src.forEach === 'function' && !Array.isArray(src)) src.forEach((v, k) => { h[k] = v; }); else Object.assign(h, src); } if (Object.keys(h).length) hdrs = keep(h); } } catch (e) {} return f.apply(this, arguments); };
    } catch (e) {}
    const api = async (method, path, body) => {
      if (!hdrs) throw new Error('the QMS tab has not made an API call yet - open https://qms.nagwa.com/sections and wait for the table to load');
      const r = await gmReq({ method, url: 'https://qms-api.nagwa.com/v1' + path, headers: Object.assign({ 'Content-Type': 'application/json', Accept: 'application/json' }, hdrs), data: body ? JSON.stringify(body) : undefined });
      let j = null; try { j = JSON.parse(r.responseText); } catch (e) {}
      if (r.status < 200 || r.status >= 300) throw new Error('QMS ' + r.status + ' ' + String(r.responseText || '').slice(0, 200));
      return j;
    };
    const pick = (j, ...keys) => { const flat = [j, j && j.data, j && j.section, j && j.data && j.data.section].filter(Boolean); for (const o of flat) for (const k of keys) if (o[k] != null) return o[k]; return null; };
    const create = async p => {
        const j = await api('POST', '/sections', { subject_id: p.subjectId, term_code: p.termCode, section_title: p.title, section_is_original: !!p.isOriginal, section_original_section_id: p.originalId || null, section_language_iso_code: p.lang });
      const id = pick(j, 'section_id', 'sectionId', 'id'); if (!id) throw new Error('QMS answered but no section_id was found in: ' + JSON.stringify(j).slice(0, 200));
      return { sectionId: String(id) };
    };
    const run = async job => {
      if (job.type === 'getSection') {
        const j = await api('GET', '/sections/' + encodeURIComponent(job.sectionId));
        return { subjectId: pick(j, 'subject_id', 'subjectId'), termCode: pick(j, 'term_code', 'termCode'), lang: pick(j, 'section_language_iso_code', 'language_iso_code'), title: pick(j, 'section_title', 'title', 'name') };
      }
      if (job.type === 'createSection') {
        // idempotent: the same section (subject + term + lang + title) asked again within 30 min gets the id made before - a retry after a timeout, a double click or a cleared page never creates a second one
        const p = job.payload, sig = [p.subjectId, p.termCode, p.lang, p.title].join('|'), cache = GM_getValue('nsb:made', {}) || {}, now = Date.now();
        for (const k of Object.keys(cache)) if (now - cache[k].t > 1800000) delete cache[k];
        if (cache[sig]) return { sectionId: cache[sig].id, reused: true, ageMin: Math.round((now - cache[sig].t) / 60000) };
        if (W.__nsbCreating && W.__nsbCreating[sig]) return await W.__nsbCreating[sig]; // same request already in flight
        W.__nsbCreating = W.__nsbCreating || {};
        return await (W.__nsbCreating[sig] = (async () => { try { const out = await create(p); const c2 = GM_getValue('nsb:made', {}) || {}; c2[sig] = { id: out.sectionId, t: Date.now() }; GM_setValue('nsb:made', c2); return out; } finally { delete W.__nsbCreating[sig]; } })());
      }
      throw new Error('unknown job ' + job.type);
    };
    const beat = () => GM_setValue('nsb:qms-alive', { t: Date.now(), hasHeaders: !!hdrs });
    setInterval(beat, 2500); beat();
    GM_addValueChangeListener('nsb:job', async (n, o, job) => {
      if (!job || !job.id) return;
      let out; try { out = { id: job.id, ok: true, data: await run(job) }; } catch (e) { out = { id: job.id, ok: false, error: e.message }; }
      GM_setValue('nsb:res', out);
    });
    return;
  }

  // =================== Session Authoring Tool tab ===================
  const files = ['ppt/presentation.xml', 'ppt/_rels/presentation.xml.rels'];
  async function unzipBuf(buf) {
    const zip = await JSZip.loadAsync(buf), out = {};
    for (const name of Object.keys(zip.files)) if (files.includes(name) || /^ppt\/slides\/slide\d+\.xml$/.test(name)) out[name] = await zip.files[name].async('string');
    return out;
  }
  function pptxViaTab(docId) {
    return new Promise((res, rej) => {
      const job = 'p' + Date.now() + Math.random().toString(16).slice(2, 8);
      let tab = null;
      const to = setTimeout(() => { off(); try { tab && tab.close(); } catch (e) {} rej(new Error('the Google Slides tab did not answer in 25s')); }, 25000);
      const lid = GM_addValueChangeListener('nsb:pptxres', (n, o, v) => { if (!v || v.id !== job) return; clearTimeout(to); off(); v.ok ? res(v.data) : rej(new Error(v.error)); });
      const off = () => { try { GM_removeValueChangeListener(lid); } catch (e) {} };
      try { tab = GM_openInTab('https://docs.google.com/presentation/d/' + encodeURIComponent(docId) + '/edit#nsb=' + job, { active: false, insert: true, setParent: true }); } catch (e) { clearTimeout(to); off(); rej(e); }
    });
  }
  async function pptx(docId) {
    try { return await pptxViaTab(docId); } catch (e1) {
      try { return await pptxXhr(docId); } catch (e2) { throw new Error(e1.message + ' | ' + e2.message); }
    }
  }
  async function pptxXhr(docId) {
    const url = 'https://docs.google.com/presentation/d/' + encodeURIComponent(docId) + '/export/pptx';
    const variants = { 'fetch+buf': { fetch: true, responseType: 'arraybuffer' }, 'fetch+blob': { fetch: true, responseType: 'blob' }, 'xhr+buf': { responseType: 'arraybuffer' }, 'xhr+blob': { responseType: 'blob' } };
    const errs = [];
    const one = (name, o) => Promise.race([
      gmReq(Object.assign({ method: 'GET', url, timeout: 15000 }, o)).then(async r => {
        const buf = r.response instanceof Blob ? await r.response.arrayBuffer() : r.response;
        const h = new Uint8Array(buf || new ArrayBuffer(0)).slice(0, 2);
        if (r.status !== 200 || h[0] !== 0x50 || h[1] !== 0x4b) throw new Error('HTTP ' + r.status);
        return buf;
      }),
      new Promise((_, rj) => setTimeout(() => rj(new Error('no answer in 12s')), 12000))
    ]).catch(e => { errs.push(name + ': ' + e.message); throw e; });
    let buf;
    try { buf = await Promise.any(Object.keys(variants).map(k => one(k, variants[k]))); } catch (e) { throw new Error('XHR variants failed [' + errs.join('; ') + ']'); }
    const zip = await JSZip.loadAsync(buf), out = {};
    for (const name of Object.keys(zip.files)) if (files.includes(name) || /^ppt\/slides\/slide\d+\.xml$/.test(name)) out[name] = await zip.files[name].async('string');
    return out;
  }
  let pend = {};
  GM_addValueChangeListener('nsb:res', (n, o, v) => { if (v && pend[v.id]) { pend[v.id](v); delete pend[v.id]; } });
  function qms(job, ms) {
    return new Promise((res, rej) => {
      const alive = GM_getValue('nsb:qms-alive', null);
      if (!alive || Date.now() - alive.t > 9000) return rej(new Error('no QMS tab found - open https://qms.nagwa.com/sections in another tab (signed in) and keep it open'));
      if (!alive.hasHeaders) return rej(new Error('the QMS tab is open but has not loaded data yet - wait for its table to load, then run again'));
      const id = 'j' + Date.now() + Math.random().toString(16).slice(2), to = setTimeout(() => { delete pend[id]; rej(new Error('the QMS tab did not answer in ' + Math.round(ms / 1000) + 's')); }, ms);
      pend[id] = v => { clearTimeout(to); v.ok ? res(v.data) : rej(new Error(v.error)); };
      GM_setValue('nsb:job', Object.assign({ id }, job));
    });
  }
  NSB_BR = async (op, m) => {
    if (op === 'ping') { const a = GM_getValue('nsb:qms-alive', null); return { bridge: 'built-in', qms: !!(a && Date.now() - a.t < 9000), qmsReady: !!(a && Date.now() - a.t < 9000 && a.hasHeaders) }; }
    if (op === 'unzip') return await unzipBuf(m.buf);
    if (op === 'pptx') return await pptx(m.docId);
    if (op === 'qms') return await qms(m.job, m.ms || 60000);
    throw new Error('unknown op ' + op);
  };
})();

// =================== Session Authoring Tool: the builder ===================
if (location.hostname === 'content-tools.nagwa.com') {
  // ---- one session per TAB ----
  // The tool keeps "the open session" in ONE localStorage slot shared by every tab, so a reload of tab 1 shows the session tab 2 opened last.
  // Here that single key is kept per tab (sessionStorage); a new tab still starts from the last session (localStorage = seed). Set localStorage 'nsb:pertab' = '0' to switch it off.
  try {
    const K = 'session-builder.last-active-session-id', TK = 'nsb:tab:' + K, SP = Storage.prototype, g = SP.getItem, st = SP.setItem, rm = SP.removeItem;
    if (localStorage.getItem('nsb:pertab') !== '0' && !SP.__nsbTab) {
      SP.__nsbTab = true;
      SP.getItem = function (k) { if (this === localStorage && k === K) { const v = g.call(sessionStorage, TK); if (v != null) return v; } return g.apply(this, arguments); };
      SP.setItem = function (k, v) { if (this === localStorage && k === K) { try { st.call(sessionStorage, TK, String(v)); } catch (e) {} } return st.apply(this, arguments); };
      SP.removeItem = function (k) { if (this === localStorage && k === K) { try { rm.call(sessionStorage, TK); } catch (e) {} } return rm.apply(this, arguments); };
    }
  } catch (e) {}
  const W = unsafeWindow;
  const startMain = () => {

/* Nagwa Session Builder v2  (Session Authoring Tool)
 * Paste in the console of https://content-tools.nagwa.com/session-authoring-tool/ or install as userscript.
 * Pure parsing helpers are at the top (testable in node); browser automation below.
 */
const NSB_VERSION = '6.33';
const DECK_TEMPLATE_ID = '1DFyJ3snOEDvkjKKWN6e5zpCaAXqOtuXdmVHSVanjv_g'; // the Google Slides template (every slide case, explained in the speaker notes)
const TEMPLATE_ID = '1uyXuIsqVMqb1fYmb_TdFAhtJ2ymKCdnr4AUsLeKHu34'; // the Google Sheet template (Drive) - the link above opens "Make a copy" of its latest version // keep in step with @version above (the panel shows it)
var NS_PURE = (() => {
  const norm = s => String(s == null ? '' : s).toLowerCase().replace(/\s+/g, ' ').trim();
  const ID12 = /^\d{12}$/;
  const idsOf = a => (a || []).join('\n').split(/[\s,]+/).filter(v => ID12.test(v));

  function parseTSV(text) {
    const rows = []; let row = [], cell = '', q = false;
    for (let i = 0; i < text.length; i++) {
      const c = text[i];
      if (q) { if (c === '"') { if (text[i + 1] === '"') { cell += '"'; i++; } else q = false; } else cell += c; }
      else if (c === '"' && cell === '') q = true;
      else if (c === '\t') { row.push(cell); cell = ''; }
      else if (c === '\n' || c === '\r') { if (c === '\r' && text[i + 1] === '\n') i++; row.push(cell); rows.push(row); row = []; cell = ''; }
      else cell += c;
    }
    if (cell !== '' || row.length) { row.push(cell); rows.push(row); }
    return rows;
  }
  // gviz JSON -> rows of strings
  const rowsFromGviz = d => d.table.rows.map(r => (r.c || []).map(c => (c == null ? '' : String(c.f != null ? c.f : (c.v == null ? '' : c.v)))));

  function parseSpecLine(line) {
    const m = line.match(/^\s*(\d+)\s*\(?(.*?)\)?\s*>\s*(\d+|R)\s*$/i); if (!m) return null; // "1(I{*})>1", "1R{*}>1"; destination R = the Recap part of the new session: "1>R" / "OLD_MTID>R" = all recap slides of that old session
    const toRecap = /^R$/i.test(m[3]), out = { x: m[1].length >= 12 ? m[1] : +m[1], y: toRecap ? 'R' : +m[3], toRecap, I: [], R: [], S: [], Istar: false, Rstar: false };
    const re = /([IR])\s*([{\[])\s*([\d\s,*]*)\s*[}\]]/gi; let k;
    while ((k = re.exec(m[2]))) {
      const kind = k[1].toUpperCase();
      if (k[3].includes('*')) { out[kind + 'star'] = true; continue; }
      const nums = k[3].split(/[\s,]+/).filter(Boolean).map(Number);
      if (k[2] === '[') { for (let n = nums[0]; n <= (nums[1] ?? nums[0]); n++) out[kind].push(n); }
      else out[kind].push(...nums);
    }
    // section-scoped picks: "S2{1,3}" / "S2[1,4]" / "S2{*}" = slides numbered INSIDE section 2 of the old session (no I/R letter needed)
    const reS = /S\s*(\d+)\s*([{\[])\s*([\d\s,*]*)\s*[}\]]/gi; let q;
    while ((q = reS.exec(m[2]))) {
      const sec = +q[1], star = q[3].includes('*'), nums = star ? [] : q[3].split(/[\s,]+/).filter(Boolean).map(Number), list = [];
      if (q[2] === '[') { for (let n = nums[0]; n <= (nums[1] ?? nums[0]); n++) list.push(n); } else list.push(...nums);
      out.S.push({ sec, star, nums: [...new Set(list)].sort((a, b) => a - b) });
    }
    out.I = [...new Set(out.I)].sort((a, b) => a - b); out.R = [...new Set(out.R)].sort((a, b) => a - b);
    if (toRecap && !out.Istar && !out.Rstar && !out.I.length && !out.R.length && !out.S.length) out.Rstar = true; // nothing chosen -> every recap slide
    return out;
  }

  /** rows: array of arrays (col 0 = label, col 1.. = values). Returns cfg with .errors / .warnings (nothing is thrown for sheet problems). */
  function buildConfig(rows, lang, bo) {
    bo = bo || {};
    const entries = []; let cur = null;
    for (const r of rows) {
      const label = (r[0] || '').trim();
      const raw = r.slice(1).map(v => String(v).trim()).filter(Boolean);
      if (label) { cur = { label: norm(label), vals: [...raw] }; entries.push(cur); }
      else if (cur) cur.vals.push(...raw);
    }
    const get = prefix => { const e = entries.find(x => x.label.startsWith(norm(prefix))); return e ? e.vals : []; };
    const L = lang === 'AR' ? 'Ar' : 'En';
    const cfg = {
      lang, errors: [], warnings: [],
      type: (get('Session Type')[0] || '').toLowerCase(),
      metasession: idsOf(get(lang + ' Metasession ID'))[0],
      sections: idsOf(get('New ' + L + ' Sections')),
      oldSections: idsOf(get(lang + ' Old Sections ID')),
      oldMeta: idsOf(get('Old ' + lang + ' Metasession')),
      temp: idsOf(get(L + ' Exam Section'))[0] || idsOf(get(L + ' Temp Section'))[0],
      oldCount: (get('Old Sessions #')[0] || '').split(/[\s,]+/).filter(Boolean).length,
      examTitle: (get(lang + ' Session Name')[0] || (lang === 'EN' ? get('Session Name')[0] : '') || '').trim(),
      examDuration: ((get('Exam Duration')[0] || '').match(/\d+/) || [''])[0],
      recap: []
    };
    // session kind (see the question-authoring skill): regular = Regular Session; revision = Regular Revision; final = Final Revision; solving = Solving Questions on Regular/Final Revision
    cfg.deck = ((get('Google Slides')[0] || get('Slides Link')[0] || get('Deck')[0] || '').match(/https?:\/\/\S+|[\w-]{25,}/) || [''])[0];
    cfg.kind = /^\s*solving/.test(cfg.type) ? 'solving' : /final revision/.test(cfg.type) ? 'final' : /revision/.test(cfg.type) ? 'revision' : /regular|session/.test(cfg.type) ? 'regular' : null;
    cfg.kindGuessed = false;
    if (!cfg.kind && !cfg.type) { // no Session Type: understand it from the data in the sheet
      const hasOld = idsOf(get(lang + ' Old Sections ID')).length || idsOf(get('Old ' + lang + ' Metasession')).length, hasNew = idsOf(get('New ' + L + ' Sections')).length || get('New ' + L + ' Section Names').some(Boolean) || !!(get(L + ' Section 1 ID')[0]) || !!cfg.deck, hasExam = idsOf(get(L + ' Exam Section')).length || idsOf(get(L + ' Temp Section')).length;
      cfg.kind = hasOld ? 'final' : (hasExam && !hasNew) ? 'solving' : hasExam ? 'revision' : 'regular'; cfg.kindGuessed = true; cfg.type = cfg.kind;
      cfg.warnings.push('no Session Type in the sheet - understood as: ' + ({ final: 'Final Revision', solving: 'Solving Questions', revision: 'Regular Revision', regular: 'Regular Session' })[cfg.kind]);
    }
    if (!cfg.sections.length) for (let k = 1; k <= 6; k++) { const id = idsOf(get(L + ' Section ' + k + ' ID'))[0]; if (id) cfg.sections.push(id); }
    // names of sections to CREATE in QMS: "New En Section Names" (one per line, same order as the sections) or "En Section k Name"
    cfg.secNames = get('New ' + L + ' Section Names').join('\n').split(/[\n;]+/).map(x => x.trim()).filter(Boolean);
    if (!cfg.secNames.length) { for (let k = 1; k <= 6; k++) cfg.secNames.push((get(L + ' Section ' + k + ' Name')[0] || '').trim()); while (cfg.secNames.length && !cfg.secNames[cfg.secNames.length - 1]) cfg.secNames.pop(); }
    cfg.created = idsOf(get('New ' + L + ' Section ids').concat(get('Created ' + L + ' Section IDs')));   // filled by YOU after a run (the tool prints the ids); never typed by hand
    // per position k: an id typed in "New .. Sections" = existing section; no id = created in QMS from the name (or the deck {section} title)
    const idCell = cfg.sections.slice(), N = Math.max(idCell.length, cfg.secNames.length, bo.placeholders || 0);
    cfg.sections = []; cfg.newIdx = []; cfg.pairs = [];
    for (let k = 0; k < N; k++) { const id = idCell[k], name = cfg.secNames[k]; if (id) { cfg.sections.push(id); if (name) cfg.pairs.push({ k, id, name }); } else { cfg.sections.push('NEW#' + (k + 1)); cfg.newIdx.push(k); } }
    cfg.fromDeck = cfg.newIdx.length > 0;
    const lines = get(lang === 'EN' ? 'English x>y' : 'Arabic x>y').join('\n').split(/\n/).filter(l => l.trim());
    for (const line of lines) {
      const s = parseSpecLine(line);
      if (!s) { cfg.errors.push('cannot read mapping line: ' + line); continue; }
      if (!s.Istar && !s.Rstar && !s.I.length && !s.R.length && !s.S.length) { cfg.errors.push('mapping line selects nothing: ' + line); continue; }
      if (s.S.some(g => g.sec < 1 || (!g.star && (!g.nums.length || g.nums.some(n => n < 1))))) { cfg.errors.push('line "' + line + '": section numbers and slide numbers inside S{..} start from 1'); continue; }
      const byId = typeof s.x === 'string', old = byId ? s.x : cfg.oldMeta[s.x - 1], section = s.toRecap ? '__recap__' : cfg.sections[s.y - 1];
      if (byId && !cfg.oldMeta.includes(old)) cfg.oldMeta.push(old);
      if (!old) { cfg.errors.push('line "' + line + '": there is no old metasession #' + s.x + ' (list has ' + cfg.oldMeta.length + ')'); continue; }
      if (!section) { cfg.errors.push('line "' + line + '": there is no new section #' + s.y + ' (list has ' + cfg.sections.length + ')'); continue; }
      cfg.recap.push(Object.assign({ old, section, line }, s));
    }
    const qv = get('Final CSV for ' + L + ' Question');
    cfg.questions = parseQuestions(qv.some(v => /[\n\t,;]/.test(v)) ? qv.join('\n') : (qv.length > 1 ? qv.join('\t') : (qv[0] || '')));
    // validation
    if (!ID12.test(cfg.metasession || '')) cfg.errors.push('missing / invalid ' + lang + ' Metasession ID');
    if (!cfg.kind) cfg.errors.push('Session Type "' + cfg.type + '" is not known - use one of: Regular Session, Regular Revision, Final Revision, Solving Questions on Regular Revision, Solving Questions on Final Revision');
    if (cfg.kind === 'solving') { cfg.recap = []; cfg.oldMeta = []; cfg.oldCount = 0; if (cfg.sections.length && !cfg.sections.some(x => !/^NEW#/.test(x)) && !cfg.newIdx.length) cfg.sections = []; }  // Solving Questions on Final / Regular Revision: new sections (revision) + old sections (temp) + exam section + CSV; no slides are moved from old sessions
    else if (!cfg.sections.length) cfg.errors.push('no new sections');
    // roles allowed by session type: Regular = example / interactive_example + practice homework; revisions = example / interactive_example + exam homework; solving = interactive_example + exam only
    { const okRoles = cfg.kind === 'regular' ? ['example', 'interactive_example', 'practice'] : cfg.kind === 'solving' ? ['interactive_example', 'exam'] : ['example', 'interactive_example', 'exam'];
      const bad = cfg.questions.rows.filter(r => cfg.kind && !okRoles.includes(r.role)); if (bad.length) cfg.warnings.push(bad.length + ' question row(s) have a role that a "' + cfg.type + '" session does not use (' + [...new Set(bad.map(r => r.role))].join(', ') + '); allowed: ' + okRoles.join(', ')); }
    if (cfg.created.length && !cfg.newIdx.length) cfg.errors.push('the "New ' + L + ' Section ids {created by script}" row has ids but there is no section to create (no names without ids) - clear that row');
    if (cfg.created.length && cfg.created.some(c => idCell.includes(c))) cfg.errors.push('an id is in both "New ' + L + ' Sections" and "New ' + L + ' Section ids {created by script}" - the Created row is only for ids the tool printed');
    if (!cfg.temp && cfg.kind !== 'regular') cfg.errors.push('no ' + L + ' Exam Section id');
    if (cfg.kind === 'final' && !cfg.recap.length && !bo.placeholders) cfg.errors.push('no mapping lines for ' + lang);
    { // old sections: a repeated id is added once; an id that is also a new / exam section is not added as a Temp section
      const seen = new Set(), keep = [], rep = [], inNew = [], used = new Set([...cfg.sections, cfg.temp].filter(Boolean));
      cfg.oldSections.forEach(id => { if (used.has(id)) inNew.push(id); else if (seen.has(id)) rep.push(id); else { seen.add(id); keep.push(id); } });
      if (rep.length) cfg.warnings.push('"' + lang + ' Old Sections ID": repeated id(s) used once: ' + [...new Set(rep)].join(', '));
      if (inNew.length) cfg.warnings.push('"' + lang + ' Old Sections ID": id(s) that are also a new / exam section were left out of the Temp sections: ' + [...new Set(inNew)].join(', '));
      cfg.oldSections = keep;
    }
    const all = [...cfg.sections, cfg.temp, ...cfg.oldSections].filter(Boolean);
    const dup = all.filter((v, i) => all.indexOf(v) !== i);
    if (dup.length) cfg.errors.push('duplicate section ids: ' + [...new Set(dup)].join(', '));
    if (cfg.oldCount && cfg.oldCount !== cfg.oldMeta.length) cfg.warnings.push('"Old Sessions #" has ' + cfg.oldCount + ' numbers but ' + cfg.oldMeta.length + ' old ' + lang + ' metasessions');
    const sameOld = cfg.recap.map(m => m.old).filter((v, i, a) => a.indexOf(v) !== i);
    if (sameOld.length) cfg.warnings.push('same old session used by more than one line: ' + [...new Set(sameOld)].join(', '));
    const unused = cfg.kind === 'solving' ? [] : cfg.oldMeta.filter(o => !cfg.recap.some(m => m.old === o));
    if (unused.length) cfg.warnings.push('old metasession(s) never used by a mapping line: ' + unused.join(', '));
    return cfg;
  }
  const ROLES = { 'example': 'example', 'interactive example': 'interactive_example', 'interactive_example': 'interactive_example', 'practice': 'practice', 'exam': 'exam' };
  /** CSV text -> { rows:[{id,role,section,after}], problems:[] }. Columns: question id, role, section id, (after slide "Item n" - not imported, only used for arranging) */
  const SEC_AFTER = /^\s*(?:after\s*slide\s*)?s\s*(\d+|r)\s*[.\-:\/]\s*(\d+)\s*$/i; // "s2.3" = the 3rd slide INSIDE new section 2 (sR.2 = 2nd slide of the Recap part)
  const afterOf = a => { const m = SEC_AFTER.exec(String(a || '')); return m ? 's' + m[1].toUpperCase() + '.' + m[2] : (String(a || '').match(/\d+/) || [''])[0]; };
  function parseQuestions(text) {
    const out = { rows: [], problems: [] };
    const lines = String(text || '').split(/\r?\n/).map(l => l.trim()).filter(Boolean);
    lines.forEach((line, i) => {
      const c = line.split(/\t|,|;|\s{2,}|(?<=\d)\s+(?=[a-z_]+\s)|(?<=[a-z])\s+(?=\d{12})|(?<=[a-z])\s+(?=[Nn](?:ew|EW)?[#_]?\d)|(?<=\b(?:qsa|clone|none))\s+(?=\d|[sS]\d)|(?<=\d{12})\s+(?=\d)/).map(x => x.trim().replace(/^"|"$/g, '').trim());
      if (i === 0 && !/\d/.test(c[0] || '')) return; // header row
      const [id, roleRaw, sec, c4, c5] = c; const n = out.rows.length + out.problems.length + 1;
      const role = ROLES[norm(roleRaw)];
      if (!id) { out.problems.push('line ' + (i + 1) + ': missing question id'); return; }
      if (!role) { out.problems.push('line ' + (i + 1) + ': unknown role "' + (roleRaw || '') + '"'); return; }
      // 4th column = status (none / qsa / clone), 5th = after slide. Old sheets (4th column = a slide number, no 5th) still work
      let status = '', after = c5;
      if (c4 !== undefined && c5 === undefined && ((/\d/.test(c4) && !/[a-z]/i.test(c4)) || SEC_AFTER.test(c4))) after = c4;
      else if (c4 && !/^(none|empty|-|no)$/i.test(c4)) { if (/^(qsa|clone)$/i.test(c4)) status = c4.toLowerCase(); else { out.problems.push('line ' + (i + 1) + ': status must be empty / none / qsa / clone (got "' + c4 + '")'); return; } }
      const ph = /^N(?:EW)?[#_ ]?(\d{1,2})(?:[#_ ]?ID)?$/i.exec(sec || ''); // N1 / N1_ID / NEW#1 = "the Nth section of the sheet's New Sections list" (its real id is filled in after the sections exist)
      if (/^sR/i.test(afterOf(after))) { out.problems.push('line ' + (i + 1) + ': after slide "' + after + '" - the tool only accepts a slide number or s2.3 (slide inside section 2), not the Recap form'); return; }
      if (ph) { out.rows.push({ id, role, section: 'NEW#' + ph[1], status, after: afterOf(after) }); return; }
      if (!ID12.test(sec || '')) { out.problems.push('line ' + (i + 1) + ': section must be a 12-digit id (got "' + (sec || '') + '")'); return; }
      out.rows.push({ id, role, section: sec, status, after: afterOf(after) }); // "3", "Item 3", "after slide 3" all -> "3"
    });
    return out;
  }
  const fmtSpec = m => ((m.Istar || m.I.length || !(m.S || []).length) ? 'I' + (m.Istar ? '{*}' : '{' + m.I.join(',') + '}') : '') + (m.Rstar || m.R.length ? ' R' + (m.Rstar ? '{*}' : '{' + m.R.join(',') + '}') : '') + (m.S || []).map(g => ' S' + g.sec + (g.star ? '{*}' : '{' + g.nums.join(',') + '}')).join('');
  /** a sheet laid out sideways (row 1 = field names, one session per row) -> the vertical [label, value] rows buildConfig reads. null when the sheet is the vertical layout. rowNo = sheet row of the session (default: the first row with data) */
  const H_LABELS = ['session name', 'session type', 'en metasession id', 'ar metasession id', 'new en sections', 'new ar sections', 'en exam section', 'ar exam section', 'old en metasession', 'old ar metasession', 'en old sections', 'ar old sections', 'english', 'arabic', 'final csv', 'google slides'];
  function horizontalToVertical(rows, rowNo) {
    const h = rows[0] || [];
    if (h.filter(c => { const n = norm(String(c || '')); return n && H_LABELS.some(x => n.startsWith(x)); }).length < 4) return null;
    const filled = r => (r || []).some((c, i) => h[i] && String(c || '').trim());
    let idx = rowNo >= 2 ? rowNo - 1 : rows.findIndex((r, i) => i > 0 && filled(r));
    if (idx < 1 || !rows[idx] || !filled(rows[idx])) return { error: 'the sideways sheet has no session in row ' + (idx + 1) + ' (sessions start at row 2)' };
    const r = rows[idx], out = [];
    h.forEach((c, i) => { if (String(c || '').trim()) out.push([String(c), String(r[i] == null ? '' : r[i])]); });
    return { rows: out, rowNo: idx + 1, name: String((r[h.findIndex(c => norm(String(c || '')).startsWith('session name'))] || '')).trim() };
  }
  return { norm, idsOf, parseTSV, rowsFromGviz, parseSpecLine, buildConfig, fmtSpec, parseQuestions, horizontalToVertical };
})();

/* NS_DECK - Google Slides (PPTX export) -> sections / slides for the Session Authoring Tool. Pure functions (testable in node). */
var NS_DECK = (() => {
  // ---------- tiny XML reader (no DOM needed) ----------
  function xml(str) {
    const root = { n: '#root', a: {}, c: [], t: '' }, st = [root];
    const re = /<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<!\[CDATA\[([\s\S]*?)\]\]>|<\/([^\s>]+)\s*>|<([^\s\/>]+)((?:\s+[^\s=\/>]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|([^<]+)/g;
    const ent = s => s.replace(/&(#x?[0-9a-fA-F]+|lt|gt|amp|quot|apos);/g, (m, e) => e[0] === '#' ? String.fromCodePoint(e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10)) : ({ lt: '<', gt: '>', amp: '&', quot: '"', apos: "'" })[e]);
    let m;
    while ((m = re.exec(str))) {
      if (m[1] !== undefined) { st[st.length - 1].t += m[1]; continue; }
      if (m[2]) { if (st.length > 1) st.pop(); continue; }
      if (m[3]) {
        const a = {}; String(m[4] || '').replace(/([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g, (x, k, v1, v2) => { a[k] = ent(v1 !== undefined ? v1 : v2); return ''; });
        const el = { n: m[3].replace(/^[^:]+:/, ''), a, c: [], t: '' };
        st[st.length - 1].c.push(el);
        if (!m[5]) st.push(el);
        continue;
      }
      if (m[6] !== undefined && st.length) st[st.length - 1].t += ent(m[6]);
    }
    return root;
  }
  const kids = (e, n) => (e ? e.c : []).filter(x => x.n === n);
  const kid = (e, n) => kids(e, n)[0];
  const path = (e, ...ns) => ns.reduce((x, n) => (x ? kid(x, n) : undefined), e);
  const deep = (e, n, out = []) => { if (!e) return out; for (const c of e.c) { if (c.n === n) out.push(c); deep(c, n, out); } return out; };

  // ---------- text of a paragraph / shape ----------
  function runsOf(p) {
    const out = [];
    for (const c of p.c) {
      if (c.n === 'r' || c.n === 'fld') {
        const rp = kid(c, 'rPr') || { a: {} }, t = (kid(c, 't') || { t: '' }).t;
        if (t !== '') out.push({ t, b: rp.a.b === '1', i: rp.a.i === '1', u: rp.a.u && rp.a.u !== 'none' });
      } else if (c.n === 'br') out.push({ t: '\n' });
    }
    return out;
  }
  function paras(txBody) {
    return kids(txBody, 'p').map(p => {
      const pp = kid(p, 'pPr') || { a: {}, c: [] };
      const bullet = !!(kid(pp, 'buChar') || kid(pp, 'buAutoNum')), num = !!kid(pp, 'buAutoNum');
      const runs = runsOf(p); return { runs, text: runs.map(r => r.t).join(''), bullet, num, lvl: +(pp.a.lvl || 0) };
    });
  }
  const frame = e => {
    const x = path(e, 'spPr', 'xfrm', 'off') || path(e, 'xfrm', 'off') || { a: {} };
    const z = path(e, 'spPr', 'xfrm', 'ext') || path(e, 'xfrm', 'ext') || { a: {} };
    return { x: +x.a.x || 0, y: +x.a.y || 0, w: +z.a.cx || 0, h: +z.a.cy || 0 };
  };

  // ---------- one slide -> elements ----------
  const TAG = /^\s*\{\s*([a-z][a-z ]*?)\s*\}\s*/i;
  function parseTag(text) {
    const m = TAG.exec(text); if (!m) return { words: [], rest: text.trim() };
    return { words: m[1].toLowerCase().split(/\s+/), rest: text.slice(m[0].length) };
  }
  const langOf = words => (words.includes('ar') ? 'ar' : words.includes('en') ? 'en' : 'both');
  const norm = s => String(s || '').replace(/\s+/g, ' ').trim();

  function slideElements(slideXml) {
    const tree = xml(slideXml), spTree = path(tree, 'sld', 'cSld', 'spTree'); const out = [], warn = [];
    const walk = parent => {
      for (const e of parent.c) {
        if (e.n === 'grpSp') { walk(e); continue; }
        const f = frame(e), nv = path(e, 'nvSpPr', 'cNvPr') || path(e, 'nvGraphicFramePr', 'cNvPr') || path(e, 'nvPicPr', 'cNvPr') || { a: {} };
        const alt = norm(nv.a.descr);
        if (e.n === 'sp') {
          const tb = kid(e, 'txBody'); if (!tb) continue;
          const ps = paras(tb); if (!ps.some(p => p.text.trim())) continue;
          const am = /^\s*after[_ ]?slide\s*:\s*([^\n]*)/i.exec(ps.map(p => p.text).join('\n').replace(/\u000b/g, '\n'));
          if (am) { out.push({ type: 'after', spec: am[1].trim(), tagged: false, words: [], lang: 'both', paras: [], ...f }); continue; } // "after_slide: 1(I{1})" - where this slide goes (not slide content)
          const tag = parseTag(ps.map(p => p.text).join('\n').replace(/\u000b/g, '\n'));
          // the tag sits at the start of the first paragraph: remove it from there
          const first = ps.findIndex(p => p.text.trim()); const m = TAG.exec(ps[first].text);
          if (m) { let cut = m[0].length; for (const r of ps[first].runs) { if (cut <= 0) break; if (r.t.length <= cut) { cut -= r.t.length; r.t = ''; } else { r.t = r.t.slice(cut); cut = 0; } } ps[first].runs = ps[first].runs.filter(r => r.t !== ''); ps[first].text = ps[first].runs.map(r => r.t).join(''); }
          const kept = ps.filter(p => p.text.trim() !== '' || p.runs.length);
          if (tag.words.includes('image')) { // {image}<link> note : an image placeholder (link -> Image link, the rest -> the note)
            const all = kept.map(p => p.text).join(' '), lk = /https?:\/\/\S+/.exec(all), link = lk ? lk[0] : '';
            out.push({ type: 'image', tagged: m ? true : false, words: tag.words, lang: langOf(tag.words), link, note: norm(all.replace(link, '')), ...f });
          } else
          out.push({ type: tag.words.includes('section') ? 'section' : tag.words.includes('equation') ? 'equation' : 'text', tagged: !!m, words: tag.words, lang: langOf(tag.words), paras: kept, ...f });
        } else if (e.n === 'graphicFrame') {
          const tbl = deep(e, 'tbl')[0]; if (!tbl) continue;
          const rows = kids(tbl, 'tr').map(tr => kids(tr, 'tc').map(tc => paras(kid(tc, 'txBody') || { c: [] }).map(p => p.text).join('\n').trim()));
          const w = alt.toLowerCase().split(/[\s|,]+/).filter(Boolean);
          out.push({ type: 'table', lang: w.includes('ar') ? 'ar' : w.includes('en') ? 'en' : 'both', tagged: w.some(x => /^(en|ar|both)$/.test(x)), rows, ...f });
        } else if (e.n === 'pic') {
          const m = alt.match(/^\s*(en|ar|both)?\s*(https?:\/\/\S+)\s*(.*)$/i);
          out.push({ type: 'image', lang: m && m[1] ? m[1].toLowerCase() : 'both', tagged: !!(m && m[1]), link: m ? m[2] : '', note: m ? m[3].trim() : '', alt, ...f });
        }
      }
    };
    if (spTree) walk(spTree);
    const band = 120000; // EMU (~0.33cm): same row = same y band, then left to right
    out.sort((a, b) => Math.round(a.y / band) - Math.round(b.y / band) || a.x - b.x);
    return out;
  }

  /** files: {path -> string} of an unzipped pptx. Returns { slides:[{n, elements}] } in presentation order. */
  function deckFromFiles(files) {
    const pres = xml(files['ppt/presentation.xml'] || ''), rels = xml(files['ppt/_rels/presentation.xml.rels'] || '');
    const map = {}; deep(rels, 'Relationship').forEach(r => { map[r.a.Id] = r.a.Target; });
    const ids = deep(path(pres, 'presentation', 'sldIdLst') || { c: [] }, 'sldId').map(s => s.a['r:id'] || s.a.id || Object.keys(s.a).map(k => s.a[k]).find(v => map[v]));
    const slides = ids.map((rid, i) => {
      const tgt = (map[rid] || '').replace(/^\//, ''), p = tgt.startsWith('ppt/') ? tgt : 'ppt/' + tgt;
      return { n: i + 1, elements: slideElements(files[p] || '') };
    });
    return { slides };
  }

  // ---------- grouping: a slide that holds a {section} text box starts a new section ----------
  /** -> { sections:[{title, slides:[{n, blocks}]}], errors:[], warnings:[] } for one language ('en'|'ar') */
  /** text of a question slide -> the tool's "Add questions" markup. Google Slides turns "* " / "- " into real bullets (the marker is lost) and "---" into a dash, so choices without a marker become wrong choices and a tick (✓ / ✔ / [x]) marks the right one */
  function fixQuestionLines(lines) {
    const out = []; let ch = false;
    for (let t of lines) {
      t = String(t).replace(/\s+$/, ''); if (!t.trim()) { out.push(''); continue; }
      if (/^\s*(?:[\u2014\u2013\u2012]+|-{2,})\s*$/.test(t)) { out.push('---'); ch = false; continue; }
      const h = /^\s*@(\w+)/.exec(t);
      if (h) ch = h[1].toLowerCase() === 'choices';
      else if (/^\s*type\s*:/i.test(t)) ch = false;
      else if (ch) { const m = /^\s*(?:[\u2713\u2714\u2611]|\[x\])\s*(.*)$/i.exec(t); t = m ? '* ' + m[1] : /^\s*[-*]\s/.test(t) ? t.trim() : '- ' + t.trim(); }
      out.push(t);
    }
    return out.join('\n').replace(/\n{3,}/g, '\n\n').trim();
  }
  function questionMarkup(els) {
    const lines = []; for (const e of els) for (const p of e.paras) for (const t of String(p.text).replace(/\u000b/g, '\n').split('\n')) lines.push(t);
    return fixQuestionLines(lines);
  }
  /** after_slide value: "3" / "slide 3" = after slide 3 of the session (new or old, any kind) | "s2.3" = after slide 3 of section 2 | "0" / "end" = start / end of the section
   *  (the section number can be written: "1.0", "1.end", "s1.0", "s1.end") | legacy for new deck slides only: "1(I{2})" = after old slide 2 of old session 1 */
  function parseAfter(spec) {
    const sp = String(spec || '').trim().toLowerCase().replace(/^(?:slide|item)\s*/, ''); let m;
    if (sp === '' || /^(end|last)$/.test(sp)) return { kind: 'end' };
    if (sp === '0' || sp === 'start') return { kind: 'start' };
    if ((m = /^(\d+)$/.exec(sp))) return { kind: 'n', n: +m[1] };
    if ((m = /^s\s*(\d+)\s*\.\s*(\d+)$/.exec(sp))) return +m[2] ? { kind: 'sn', sec: +m[1], n: +m[2] } : { kind: 'start', sec: +m[1] };
    if ((m = /^s?\s*(\d+)\s*\.\s*(0|start|end|last)$/.exec(sp))) return { kind: /^(0|start)$/.test(m[2]) ? 'start' : 'end', sec: +m[1] };
    if ((m = /^(\d+)\s*\(?\s*([ir])\s*[{\[]\s*(\d+)\s*[}\]]\s*\)?$/.exec(sp))) return { kind: 'slide', x: +m[1], k: m[2].toUpperCase(), n: +m[3] };
    return null;
  }
  const afterLabel = a => !a ? 'end of the section' : a.kind === 'n' ? 'slide ' + a.n : a.kind === 'sn' ? 'slide ' + a.n + ' of section ' + a.sec : a.kind === 'start' ? 'start of ' + (a.sec ? 'section ' + a.sec : 'the section') : a.kind === 'slide' ? 'old slide ' + a.x + '(' + a.k + '{' + a.n + '})' : 'end of ' + (a.sec ? 'section ' + a.sec : 'the section');
  /** a questions .txt file (English part, "@ar", Arabic part; questions separated by ---; "after_slide: x" lines start a group) -> { groups:[{after, items:[{n, markup}]}], errors, warnings } for one language */
  function fileQuestions(text, lang) {
    const errors = [], warnings = [], groups = []; let g = null, stray = false, n = 0;
    for (const ln of String(text || '').replace(/\r/g, '').split('\n')) {
      const m = /^\s*after[_ ]?slide\s*:\s*(.*)$/i.exec(ln);
      if (m) {
        const sp = m[1].trim(), after = parseAfter(sp); let bad = '';
        if (!after) bad = 'cannot read "after_slide: ' + sp + '" (use a slide number 3, a section slide s2.3, or 1.0 / 1.end = start / end of section 1)';
        else if (after.kind === 'slide') bad = '"after_slide: ' + sp + '" - the old-slide form is not used for questions: write the slide number (3) or s2.3';
        else if ((after.kind === 'start' || after.kind === 'end') && !after.sec) bad = '"after_slide: ' + sp + '" - write the section too: 1.0 / 1.end';
        if (bad) errors.push(bad); g = { spec: sp, after: bad ? null : after, raw: [] }; groups.push(g); }
      else if (g) g.raw.push(ln); else if (ln.trim() && !/^\s*#/.test(ln) && !stray) { stray = true; errors.push('the file must start with an "after_slide:" line (text found before it)'); }
    }
    const out = [];
    for (const gr of groups) {
      const items = [];
      for (const chunk of gr.raw.join('\n').split(/^\s*(?:-{3,}|[\u2014\u2013]+)\s*$/m)) {
        if (!chunk.trim()) continue; n++;
        const parts = chunk.split(/^\s*@ar\s*$/im), part = lang === 'ar' ? parts[1] : parts[0];
        if (lang === 'ar' && parts.length < 2) { warnings.push('question ' + n + ' (after_slide: ' + gr.spec + ') has no "@ar" part - skipped in Arabic'); continue; }
        const mk = fixQuestionLines(String(part || '').split('\n'));
        if (!/^\s*type\s*:/mi.test(mk)) { errors.push('question ' + n + ' (after_slide: ' + gr.spec + '): no "type: mcq" (or frq...) line in the ' + lang.toUpperCase() + ' part'); continue; }
        items.push({ n: '#' + n, markup: mk });
      }
      if (gr.after && items.length) out.push({ after: gr.after, spec: gr.spec, items });
      else if (gr.after && !items.length) warnings.push('after_slide: ' + gr.spec + ' has no questions under it');
    }
    return { groups: out, errors, warnings, total: n };
  }
  function sectionsFor(deck, lang) {
    const sections = [], errors = [], warnings = []; let cur = null, tagCount = 0;
    for (const sl of deck.slides) {
      const secEls = sl.elements.filter(e => e.type === 'section');
      const texts = sl.elements.filter(e => e.type === 'text' && e.paras.length);
      // a slide that only says "Section N" = the slides after it go into the N-th section of the session (the sheet's list); it is shared by EN and AR
      if (!secEls.length && texts.length === 1 && sl.elements.every(e => e === texts[0] || e.type === 'after' || (e.type === 'text' && !e.paras.length))) {
        const only = norm(texts[0].paras.map(p => p.text).join(' '));
        if (/^(recap|ملخص)$/i.test(only)) { cur = sections.find(x => x.recap); if (!cur) { cur = { title: null, idx: 0, recap: true, slides: [], fromSlide: sl.n }; sections.push(cur); } continue; } // a slide that only says "Recap": the slides after it go to the Recap part of the session
        const m = /^section\s*(\d+)$/i.exec(only);
        if (m) {
          const n = +m[1]; if (!n) { errors.push('slide ' + sl.n + ': "Section 0" is not valid (start from Section 1)'); cur = null; continue; }
          cur = sections.find(s => s.idx === n); if (!cur) { cur = { title: null, idx: n, slides: [], fromSlide: sl.n }; sections.push(cur); } continue;
        }
      }
      if (secEls.length) {
        const mine = secEls.find(e => e.lang === lang) || secEls.find(e => e.lang === 'both');
        if (!mine) { errors.push('slide ' + sl.n + ': {section} has no ' + lang.toUpperCase() + ' title (use {section en} / {section ar} or {section})'); cur = null; continue; }
        const title = norm(mine.paras.map(p => p.text).join(' '));
        if (!title) { errors.push('slide ' + sl.n + ': the section title is empty'); cur = null; continue; }
        cur = { title, idx: ++tagCount, slides: [], fromSlide: sl.n }; sections.push(cur); continue;
      }
      const content = sl.elements.filter(e => e.type !== 'after' && !(e.type === 'text' && !e.paras.length));
      if (!content.length) continue;
      if (!cur) { errors.push('slide ' + sl.n + ' comes before the first section slide ("Section 1" or {section})'); continue; }
      // every content = 2 slides back to back inside a section: EN then AR. A {en} / {ar} tag anywhere on a slide makes the WHOLE slide EN / AR;
      // a slide with no tag takes its language from that pair order (1st = EN, 2nd = AR, ...). {both} boxes stay in both languages.
      cur.pos = (cur.pos || 0) + 1; const expected = cur.pos % 2 ? 'en' : 'ar';
      const hasBoth = sl.elements.some(e => (e.words || []).includes('both'));
      const langs = new Set(); sl.elements.forEach(e => { if (e.tagged && !(e.words || []).includes('both')) { if ((e.words || []).includes('en') || e.lang === 'en') langs.add('en'); if ((e.words || []).includes('ar') || e.lang === 'ar') langs.add('ar'); } });
      const tagged = langs.size === 1 ? [...langs][0] : null;
      if (!tagged && langs.size === 0 && !hasBoth) warnings.push('slide ' + sl.n + ': no {en}/{ar} tag - taken as ' + expected.toUpperCase() + ' (pair order inside the section)');
      if (tagged && !hasBoth && tagged !== expected) warnings.push('slide ' + sl.n + ': tagged ' + tagged.toUpperCase() + ' but by pair order it should be ' + expected.toUpperCase() + ' (EN slide then AR slide)');
      const slideLang = tagged || (langs.size === 0 && !hasBoth ? expected : null);
      cur.cnt = cur.cnt || { en: 0, ar: 0 }; if (slideLang) cur.cnt[slideLang]++; else { cur.cnt.en++; cur.cnt.ar++; }
      // after_slide (written on the EN slide only; its AR partner follows the same place): 0 = start of the section, end = end (default), x(I{n}) / x(R{n}) = after slide n of old session x
      const afEl = sl.elements.find(e => e.type === 'after'); let after;
      if (afEl) { after = parseAfter(afEl.spec) || undefined;
        if (!after) errors.push('slide ' + sl.n + ': cannot read "after_slide: ' + afEl.spec + '" (use 0, end, a slide number 3, or s2.3 = slide 3 of section 2)'); }
      else if (slideLang === 'ar') after = cur.lastAfter;
      if (slideLang !== 'ar') cur.lastAfter = after;
      if (cur.recap && after && after.kind !== 'end') { warnings.push('slide ' + sl.n + ': after_slide is ignored inside Recap'); after = undefined; }
      if (content.some(e => e.type === 'text' && (e.words || []).some(w => /^questions?$/.test(w)))) { // a question slide: its text is a question (not a slide) - it goes into the session after its after_slide place
        const qels = content.filter(e => e.type === 'text').filter(e => { const l = (e.words || []).includes('both') ? 'both' : (e.tagged && e.lang !== 'both') ? e.lang : (slideLang || e.lang); return l === lang || l === 'both'; });
        if (qels.length) {
          if (cur.recap) warnings.push('slide ' + sl.n + ': a question slide inside Recap is ignored');
          else if (after && after.kind === 'slide') errors.push('slide ' + sl.n + ': the old-slide form 1(I{2}) is not used for questions - write the slide number (3) or s2.3');
          else { const mk = questionMarkup(qels); if (!/^\s*type\s*:/mi.test(mk)) errors.push('slide ' + sl.n + ': a {question} slide must have a "type: mcq" (or frq...) line'); else (cur.questions = cur.questions || []).push({ n: sl.n, markup: mk, after }); }
        }
        continue;
      }
      const eff = e => (e.words || []).includes('both') ? 'both' : (e.tagged && e.lang !== 'both') ? e.lang : (slideLang || e.lang);
      const els = content.filter(e => { const l = eff(e); return l === lang || l === 'both'; });
      if (!els.length) continue; // nothing for this language on this slide
      cur.slides.push({ n: sl.n, blocks: toBlocks(els), after });
    }
    const named = sections.filter(s => s.title !== null).length; if (named && named !== sections.filter(s => !s.recap).length) errors.push('the deck mixes {section} title slides with "Section N" slides - use one style');
    sections.forEach(s => { if (s.cnt && s.cnt.en !== s.cnt.ar) warnings.push((s.recap ? 'Recap' : 'section ' + (s.title ? '"' + s.title + '"' : s.idx)) + ': ' + s.cnt.en + ' EN slide(s) but ' + s.cnt.ar + ' AR slide(s) - they should come in pairs'); });
    sections.forEach(s => { if (!s.slides.length && !(s.questions || []).length) warnings.push((s.recap ? 'Recap' : 'section ' + (s.title ? '"' + s.title + '"' : s.idx)) + ' has no ' + lang.toUpperCase() + ' slides'); });
    return { sections, errors, warnings, count: Math.max(0, ...sections.map(s => s.idx)) };
  }
  const esc = s => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  function paraHtml(p) { return p.runs.map(r => { let h = esc(r.t).replace(/\n/g, '<br>'); if (r.b) h = '<strong>' + h + '</strong>'; if (r.i) h = '<em>' + h + '</em>'; return h; }).join(''); }
  function toBlocks(els) {
    const out = [];
    for (const e of els) {
      const n0 = out.length;
      try {
      if (e.type === 'text') {
        const items = []; let list = null;
        for (const p of e.paras) {
          if (p.bullet) { if (!list || list.num !== p.num) { list = { kind: 'list', num: p.num, items: [] }; items.push(list); } list.items.push(paraHtml(p)); }
          else { list = null; items.push({ kind: 'p', html: paraHtml(p) }); }
        }
        out.push({ type: 'text', items });
      } else if (e.type === 'equation') out.push({ type: 'equation', tex: e.paras.map(p => p.text).join(' ').trim() });
      else if (e.type === 'table') out.push({ type: 'table', rows: e.rows });
      else if (e.type === 'image') out.push({ type: 'image', link: e.link, note: e.note });
      } finally { for (let k = n0; k < out.length; k++) Object.assign(out[k], { x: e.x || 0, y: e.y || 0, w: e.w || 0, h: e.h || 0 }); }
    }
    return out;
  }

  // ---------- LaTeX / canvas for the tool ----------
  const texEsc = s => s.replace(/\\/g, '\\textbackslash{}').replace(/([&%#_{}])/g, '\\$1').replace(/~/g, '\\textasciitilde{}').replace(/\^/g, '\\textasciicircum{}');
  // html (strong/em/br + $math$) -> LaTeX; $..$ stays untouched
  function htmlToTex(html) {
    const parts = html.split(/(\$[^$]+\$)/); // keep inline math
    return parts.map(p => /^\$[^$]+\$$/.test(p) ? p : texEsc(p.replace(/<br>/g, '\u0001').replace(/<\/?strong>/g, m => m[1] === '/' ? '\u0003' : '\u0002').replace(/<\/?em>/g, m => m[1] === '/' ? '\u0005' : '\u0004').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&'))
      .replace(/\u0002/g, '\\textbf{').replace(/\u0003/g, '}').replace(/\u0004/g, '\\textit{').replace(/\u0005/g, '}').replace(/\u0001/g, '\\\\ ')).join('');
  }
  // table cells: plain text (+ $math$); line breaks become spaces in LaTeX (a \\ would end the row)
  const cellHtml = t => esc(String(t == null ? '' : t)).replace(/\n/g, '<br>');
  const tableCols = rows => Math.max(1, ...rows.map(r => r.length));
  function tableTex(rows) {
    const n = tableCols(rows), pad = '(' + (2 * n) + '\\tabcolsep+' + (n + 1) + '\\arrayrulewidth)', w = Math.floor(10000 / n);
    const col = '>{\\raggedright\\arraybackslash}m{\\dimexpr(\\linewidth-' + pad + ')*' + w + '/10000\\relax}';
    const last = '>{\\raggedright\\arraybackslash}m{\\dimexpr\\linewidth-' + pad + (n > 1 ? '-' + Array(n - 1).fill('\\dimexpr(\\linewidth-' + pad + ')*' + w + '/10000\\relax').join('-') : '') + '\\relax}';
    const spec = '|' + Array(n - 1).fill(col).concat([last]).join('|') + '|';
    const body = rows.map(r => { const c = r.slice(); while (c.length < n) c.push(''); return c.map(x => htmlToTex(cellHtml(x).replace(/<br>/g, ' '))).join(' & ') + ' \\\\\n\\hline'; }).join('\n');
    return '\\par\\vskip0pt\n{\\renewcommand{\\arraystretch}{1.2}\n\\begin{tabular}{' + spec + '}\n\\hline\n' + body + '\n\\end{tabular}}';
  }
  function blocksToTex(blocks) {
    const out = [];
    for (const b of blocks) {
      if (b.type === 'text') for (const it of b.items) {
        if (it.kind === 'p') out.push(htmlToTex(it.html));
        else out.push('\\begin{' + (it.num ? 'enumerate' : 'itemize') + '}\n' + it.items.map(h => '\\item' + (it.num ? ' ' : '[\\bullet] ') + htmlToTex(h)).join('\n') + '\n\\end{' + (it.num ? 'enumerate' : 'itemize') + '}');
      } else if (b.type === 'equation') out.push('\\[ ' + b.tex.replace(/^\$+|\$+$/g, '') + ' \\]');
      else if (b.type === 'table') out.push(tableTex(b.rows));
      else if (b.type === 'image') out.push(imageTex());
    }
    return out.join('\n\n');
  }
  // the tool's own TeX for an image placeholder
  const imageTex = () => '\\begin{center}\n    \\fbox{\\parbox{0.400\\linewidth}{\\centering\\includegraphics[width=0.55\\linewidth]{nagwalogo.png}}}\n  \\end{center}';
  /** meta = session.meta (country, subject, language, grade, term, sessionNumber, sessionTitle) */
  function slideTex(meta, sessionId, sectionTitle, blocks, layout) {
    const ar = String(meta.language).toLowerCase() === 'ar', pad = x => String(x).padStart(2, '0');
    return '\\documentclass[Session_Slide, nagwalang = ' + (ar ? 'ar' : 'en') + ', numerals = european, directions = ltr, nagwagrade = high]{nagwa}\n\n\\begin{document}\n' +
      '    \\metasessionID{' + sessionId + '}\n    \\sessioncountry{' + meta.country + '}\n    \\subject{' + meta.subject + '}\n    \\languageofinstruction{' + (ar ? 'ar' : 'en') + '}\n' +
      '    \\grade{' + pad(meta.grade) + '}\n    \\term{' + meta.term + '}\n    \\sessiontitle{Session ' + meta.sessionNumber + ': ' + meta.sessionTitle + '}\n' +
      '    \\slidestandalone{' + texEsc(sectionTitle) + '}{\n\n' + layoutTex(blocks, layout) + '\n\n    }\n\\end{document}\n';
  }
  const uid = () => (typeof crypto !== 'undefined' && crypto.randomUUID ? crypto.randomUUID() : 'w-' + Math.random().toString(16).slice(2) + Date.now().toString(16));
  // ---------- layouts ----------
  // layout = { rows: [ { cols: 1..4, cells: [blockIndex | null, ...cols] } ] } ; cells are in READING order (EN: left to right, AR: right to left)
  const clone = o => JSON.parse(JSON.stringify(o));
  const KINDS = { 1: 'one-column', 2: 'two-columns', 3: 'three-columns', 4: 'four-columns' };
  const MINI = { 2: '0.4800', 3: '0.3067', 4: '0.2200' };
  const isColumnLayout = l => !l || l.rows.every(r => r.cols === 1);
  const singleColumn = n => ({ rows: Array.from({ length: n }, (_, i) => ({ cols: 1, cells: [i] })) });
  const sameShape = (a, b) => a && b && a.rows.length === b.rows.length && a.rows.every((r, i) => r.cols === b.rows[i].cols);
  /** a layout is valid when every block 0..n-1 is placed exactly once */
  function validLayout(l, n) {
    if (!l || !Array.isArray(l.rows)) return false;
    const seen = new Set();
    for (const r of l.rows) { if (!r || ![1, 2, 3, 4].includes(r.cols) || !Array.isArray(r.cells) || r.cells.length !== r.cols) return false; for (const c of r.cells) if (c != null) { if (!Number.isInteger(c) || c < 0 || c >= n || seen.has(c)) return false; seen.add(c); } }
    return seen.size === n;
  }
  /** proposal from the positions of the elements on the slide: stacked = a new row, side by side = columns of one row */
  function proposeLayout(blocks) {
    const n = blocks.length; if (n <= 1) return singleColumn(n);
    if (!blocks.some(b => (b.w || 0) > 0 && (b.h || 0) > 0)) return singleColumn(n);
    const it = blocks.map((b, i) => ({ i, x: b.x || 0, y: b.y || 0, w: b.w || 0, h: b.h || 0 })).sort((a, b) => a.y - b.y || a.x - b.x);
    const ov = (a0, a1, b0, b1) => Math.max(0, Math.min(a1, b1) - Math.max(a0, b0));
    const rows = [];
    for (const e of it) {
      const r = rows.find(r => {
        const v = ov(e.y, e.y + e.h, r.y0, r.y1), vmin = Math.min(e.h, r.hmin);
        if (!(vmin > 0 && v / vmin > 0.5)) return false;
        return r.items.every(c => { const h = ov(e.x, e.x + e.w, c.x, c.x + c.w), wmin = Math.min(e.w, c.w); return !(wmin > 0) || h / wmin < 0.3; });
      });
      if (r) { r.items.push(e); r.y0 = Math.min(r.y0, e.y); r.y1 = Math.max(r.y1, e.y + e.h); r.hmin = Math.min(r.hmin, e.h); }
      else rows.push({ items: [e], y0: e.y, y1: e.y + e.h, hmin: e.h });
    }
    const out = [];
    rows.sort((a, b) => a.y0 - b.y0).forEach(r => {
      const cs = r.items.sort((a, b) => a.x - b.x).map(c => c.i);
      for (let k = 0; k < cs.length; k += 4) { const ch = cs.slice(k, k + 4); out.push({ cols: ch.length, cells: ch }); }
    });
    return { rows: out };
  }
  /** a short name for a block, for the layout screen */
  function blockLabel(b) {
    const strip = h => String(h || '').replace(/<[^>]+>/g, ' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&').replace(/\s+/g, ' ').trim();
    if (b.type === 'table') return 'Table ' + b.rows.length + '×' + tableCols(b.rows);
    if (b.type === 'equation') return 'Equation  ' + String(b.tex).slice(0, 24);
    if (b.type === 'image') return 'Image  ' + (String(b.link || '').replace(/^https?:\/\//, '').slice(0, 24) || '(no link)');
    const it = b.items[0]; const t = it ? strip(it.kind === 'p' ? it.html : it.items[0]) : '';
    return (it && it.kind === 'list' ? '• ' : '') + (t.length > 34 ? t.slice(0, 33) + '…' : t || '(empty text)');
  }
  const CELL = { 2: { x: [6, 52], w: 42 }, 3: { x: [6, 36, 66], w: 28 }, 4: { x: [6, 28.5, 51, 73.5], w: 20.5 } };
  const blockHeight = b => {
    if (b.type === 'table') return 6 + 6 * b.rows.length;
    if (b.type === 'image') return 14;
    const html = b.type === 'equation' ? '$' + b.tex + '$' : b.items.map(it => it.kind === 'p' ? it.html : it.items.join('<li>')).join('<p></p>');
    return 3.6 + 3.7 * Math.max(1, html.split(/<p><\/p>|<br>|<li>/).length);
  };
  const blockHtml = b => b.type === 'equation' ? '$' + b.tex.replace(/^\$+|\$+$/g, '') + '$' : b.items.map(it => it.kind === 'p' ? it.html : (it.num ? '<ol>' : '<ul>') + it.items.map(h => '<li>' + h + '</li>').join('') + (it.num ? '</ol>' : '</ul>')).join('<p></p>');
  /** one block -> one widget of the tool (pos = {x,y,width}, lay = widget.layout or undefined) */
  function widgetOf(b, pos, lay, z) {
    const base = { id: uid(), angle: 0, zIndex: z, locked: false, visible: true, style: {} };
    const h = blockHeight(b), position = { x: pos.x, y: pos.y, width: pos.width, height: h };
    let w;
    if (b.type === 'table') {
      const n = tableCols(b.rows);
      const html = '<table data-source-col-order="tex"><colgroup>' + Array(n).fill('<col style="width: ' + (100 / n).toFixed(4) + '%">').join('') + '</colgroup>' + b.rows.map(r => { const c = r.slice(); while (c.length < n) c.push(''); return '<tr>' + c.map(x => '<td style="vertical-align: middle" tabindex="-1" class="">' + cellHtml(x) + '</td>').join('') + '</tr>'; }).join('') + '</table>';
      w = Object.assign({ type: 'table', position, content: { kind: 'table', html } }, base);
    } else if (b.type === 'image') {
      const id = 'imgq_' + uid(), link = b.link || '', note = b.note || '';
      w = Object.assign({ type: 'image', position, content: { kind: 'image', src: '', alt: note, metadata: { widthValue: 40, widthUnit: '%', alignment: 'center', wrap: 'none', caption: '', altText: note, angle: 0, placement: 'h', lockAspect: true, sourceType: 'image_placeholder', sourceId: id, placeholderId: id, graphicNote: link, sourceLink: link, placeholderStatus: 'pending', assetResolved: false, userAltText: note } } }, base);
    } else w = Object.assign({ type: 'text', position, content: { kind: 'text', html: blockHtml(b) + '<p></p>' } }, base);
    if (lay) w.layout = lay;
    return w;
  }
  /** layout (reading order) -> the canvas of the tool. ar: the first reading column goes to the RIGHT-most column of the editor */
  function slideCanvas(blocks, layout, ar) {
    if (isColumnLayout(layout)) {
      const order = layout ? layout.rows.map(r => r.cells[0]).filter(c => c != null) : blocks.map((_, i) => i);
      let y = 8; const widgets = [];
      for (const i of order) { const b = blocks[i], w = widgetOf(b, { x: 8, y, width: 84 }, null, widgets.length + 1); widgets.push(w); y += w.position.height + 2; }
      return { version: 1, canvasAspect: '16:9', widgets, exportMode: 'flow', layoutKind: 'column' };
    }
    let y = 8; const widgets = [], layoutSections = [];
    for (const r of layout.rows) {
      const sid = uid(); layoutSections.push({ id: sid, kind: KINDS[r.cols] }); let rowH = 0;
      r.cells.forEach((bi, k) => {
        if (bi == null) return;
        const col = ar ? r.cols - 1 - k : k, b = blocks[bi]; let pos, lay;
        if (r.cols === 1) { pos = { x: 8, y, width: 84 }; lay = { sectionId: sid }; }
        else { const g = CELL[r.cols]; pos = { x: g.x[col], y, width: g.w }; lay = r.cols === 2 ? { sectionId: sid, column: col === 0 ? 'left' : 'right' } : { sectionId: sid, columnId: String(col), columnWidthPct: r.cols === 3 ? 30.6667 : 22 }; }
        const w = widgetOf(b, pos, lay, widgets.length + 1); widgets.push(w); rowH = Math.max(rowH, w.position.height);
      });
      y += (rowH || 4) + 4;
    }
    return { version: 1, canvasAspect: '16:9', widgets, exportMode: 'flow', layoutKind: 'custom', layoutSections };
  }
  /** the LaTeX of the body; custom layouts: one block per row, minipages in reading order (the tool writes them that way for both languages) */
  function layoutTex(blocks, layout) {
    if (isColumnLayout(layout)) return blocksToTex(layout ? layout.rows.map(r => r.cells[0]).filter(c => c != null).map(i => blocks[i]) : blocks);
    return layout.rows.map(r => {
      if (r.cols === 1) return r.cells[0] == null ? '' : blocksToTex([blocks[r.cells[0]]]);
      return '\\noindent\n' + r.cells.map(bi => '\\begin{minipage}[t]{' + MINI[r.cols] + '\\textwidth}\n  \\vspace{0pt}\n' + (bi == null ? '' : '  ' + blocksToTex([blocks[bi]]).replace(/\n/g, '\n  ') + '\n') + '\\end{minipage}').join('\n\\hfill\n');
    }).join('\n\n\\vspace*{20pt}\n\n');
  }
  const unsupported = blocks => []; // every block type is built now (images as placeholders)
  return { xml, slideElements, deckFromFiles, sectionsFor, fileQuestions, parseAfter, afterLabel, toBlocks, htmlToTex, blocksToTex, slideTex, slideCanvas, layoutTex, unsupported, proposeLayout, validLayout, blockLabel, isColumnLayout, singleColumn, sameShape, clone };
})();

if (typeof document === 'undefined') { module.exports = Object.assign(NS_PURE, { DECK: NS_DECK }); }
else (function () {
  if (window.top !== window.self) return; // never build the panel inside the tool's preview iframes
  if (window.__nsPanel) { try { window.__nsStop && window.__nsStop(); } catch (e) {} window.__nsPanel.remove(); }
  const { parseTSV, rowsFromGviz, buildConfig, fmtSpec, parseQuestions, horizontalToVertical, norm: normL } = NS_PURE;
  const S = { aborted: false, last: Date.now(), what: '' };
  const sleep = ms => new Promise((res, rej) => { const t0 = Date.now(); (function tick() { if (S.aborted) return rej(new Error('STOPPED')); const left = ms - (Date.now() - t0); if (left <= 0) return res(); setTimeout(tick, Math.min(left, 250)); })(); });
  const $ = (s, r = document) => r.querySelector(s);
  const $$ = (s, r = document) => [...r.querySelectorAll(s)];
  const txt = e => ((e && e.innerText) || '').replace(/\s+/g, ' ').trim();
  const vis = e => e && e.getBoundingClientRect().width > 0;
  const byText = (sel, t, root = document) => $$(sel, root).find(b => vis(b) && txt(b) === t);
  window.confirm = () => true;
  async function waitFor(fn, ms = 30000, what = '', step = 250) {
    S.what = what || fn.toString().slice(0, 60); S.last = Date.now();
    const t = Date.now();
    while (Date.now() - t < ms) { try { const v = fn(); if (v) return v; } catch (e) {} await sleep(step); }
    throw new Error('Timed out waiting for ' + S.what);
  }
  const setVal = (el, v) => {
    Object.getOwnPropertyDescriptor(el.tagName === 'SELECT' ? HTMLSelectElement.prototype : HTMLInputElement.prototype, 'value').set.call(el, v);
    el.dispatchEvent(new Event(el.tagName === 'SELECT' ? 'change' : 'input', { bubbles: true }));
  };

  // ---------- panel (shadow DOM: has its own styles and never mixes with the page's text / queries) ----------
  const panel = document.createElement('div');
  panel.style.cssText = 'all:initial;position:fixed;top:16px;right:16px;z-index:2147483647';
  const root = panel.attachShadow({ mode: 'open' });
  root.innerHTML = `<style>
*{box-sizing:border-box}
.card{width:600px;max-width:calc(100vw - 32px);max-height:94vh;display:flex;flex-direction:column;background:#fff;color:#1f2937;font:13px/1.5 system-ui,-apple-system,'Segoe UI',Tahoma,sans-serif;border-radius:16px;box-shadow:0 18px 50px rgba(30,41,90,.28),0 0 0 1px rgba(99,102,241,.12);overflow:hidden;animation:in .35s cubic-bezier(.2,.9,.3,1.2)}
@keyframes in{from{opacity:0;transform:translateY(-12px) scale(.97)}to{opacity:1;transform:none}}
.head{display:flex;align-items:center;gap:10px;padding:14px 16px;background:linear-gradient(135deg,#4f46e5,#7c3aed 60%,#db2777);color:#fff;cursor:move;user-select:none}
.logo{width:32px;height:32px;border-radius:10px;background:rgba(255,255,255,.2);display:grid;place-items:center;font-size:16px}
.title{flex:1;min-width:0}.title b{display:block;font-size:14px}.title span{font-size:11px;opacity:.8}
.pill{display:inline-flex;align-items:center;gap:7px;padding:4px 11px;border-radius:999px;font-size:11px;font-weight:600;background:rgba(255,255,255,.2);white-space:nowrap}
.pill em{font-style:normal}.dot{width:9px;height:9px;border-radius:50%;background:#a7f3d0}
.pill.running .dot{background:none;border:2px solid #fff;border-top-color:transparent;animation:spin .8s linear infinite}
.pill.error .dot{background:#fecaca}.pill.stopped .dot{background:#fde68a}
@keyframes spin{to{transform:rotate(360deg)}}
.ibtn{border:0;background:rgba(255,255,255,.18);color:#fff;width:28px;height:28px;border-radius:9px;cursor:pointer;font-size:15px;line-height:1;transition:background .15s}
.ibtn:hover{background:rgba(255,255,255,.34)}
.body{padding:12px 14px 12px;display:flex;flex-direction:column;gap:10px;overflow:auto;min-height:0}
.card.min .body{display:none}
.sec{display:flex;flex-direction:column;gap:6px}
.lbl{font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.7px;color:#6b7280}
.row{display:flex;gap:8px}
input{flex:1;min-width:0;padding:10px 12px;border:1.5px solid #e5e7eb;border-radius:10px;font:inherit;outline:0;background:#f9fafb;transition:border-color .15s,box-shadow .15s,background .15s}
textarea{width:100%;box-sizing:border-box;min-height:96px;resize:vertical;padding:9px 11px;border:1.5px solid #e5e7eb;border-radius:10px;font:12px/1.5 ui-monospace,Menlo,Consolas,monospace;outline:0;background:#f9fafb;white-space:pre;overflow:auto;transition:border-color .15s,box-shadow .15s,background .15s}
textarea:focus{border-color:#6366f1;background:#fff;box-shadow:0 0 0 3px rgba(99,102,241,.15)}
.seg{display:grid;grid-template-columns:1fr 1fr;background:#f3f4f6;border-radius:10px;padding:3px;gap:3px}.sg{border:0;background:transparent;border-radius:8px;padding:8px;font:inherit;font-weight:600;color:#6b7280;cursor:pointer;transition:all .15s}.sg.on{background:#fff;color:#4338ca;box-shadow:0 1px 4px rgba(0,0,0,.12)}
.qrow{display:grid;grid-template-columns:1fr 1fr;gap:10px}.qcol{display:flex;flex-direction:column;gap:5px}.qh{font-size:11px;font-weight:700;color:#4b5563;display:flex;justify-content:space-between;align-items:center}.qh a{color:#6366f1;cursor:pointer;font-weight:600}.hint{font-size:11px;color:#9ca3af}
input:focus{border-color:#6366f1;background:#fff;box-shadow:0 0 0 3px rgba(99,102,241,.15)}
button.b{border:0;border-radius:10px;padding:10px 14px;font:inherit;font-weight:600;cursor:pointer;transition:transform .12s,box-shadow .12s,opacity .12s}
button.b:hover:not(:disabled){transform:translateY(-1px);box-shadow:0 6px 14px rgba(0,0,0,.15)}
button.b:active:not(:disabled){transform:scale(.97)}
button.b:disabled{opacity:.4;cursor:not-allowed}
.ghost{background:#eef2ff;color:#4338ca}.dry{background:#f3f4f6;color:#374151}.en{background:#2563eb;color:#fff}.ar{background:#059669;color:#fff}
.both{background:linear-gradient(135deg,#7c3aed,#db2777);color:#fff}.stop{background:#fee2e2;color:#b91c1c;grid-column:span 2}.grid .stop,.grid #cont{grid-column:span 2}
.grid{display:grid;grid-template-columns:repeat(4,1fr);gap:8px}
.steps{display:flex;margin-bottom:4px}
.step{flex:1;text-align:center;font-size:11px;color:#9ca3af;position:relative;padding-top:24px;transition:color .3s}
.step:before{content:'';position:absolute;top:2px;left:50%;width:14px;height:14px;margin-left:-7px;border-radius:50%;background:#e5e7eb;z-index:1;transition:background .3s}
.step:after{content:'';position:absolute;top:8px;right:50%;width:100%;height:2px;background:#e5e7eb;transition:background .3s}
.step:first-child:after{display:none}
.step.done{color:#4338ca}.step.done:before,.step.done:after{background:#6366f1}
.step.on{color:#111;font-weight:700}.step.on:before{background:#fff;border:3px solid #6366f1;animation:pulse 1.3s infinite}.step.on:after{background:#6366f1}
@keyframes pulse{50%{box-shadow:0 0 0 6px rgba(99,102,241,.2)}}
.bar{height:8px;border-radius:99px;background:#eef2ff;overflow:hidden}
.bar i{display:block;height:100%;width:0;border-radius:99px;background:linear-gradient(90deg,#6366f1,#ec4899);transition:width .5s}
.bar.run i{background:linear-gradient(90deg,#6366f1,#ec4899,#6366f1);background-size:200% 100%;animation:sh 1.4s linear infinite}
@keyframes sh{to{background-position:-200% 0}}
.cap{display:flex;justify-content:space-between;font-size:11px;color:#6b7280;min-height:16px}
.guide{max-height:74vh;overflow:auto;padding-left:4px;font-size:12.5px;line-height:1.8;color:#1f2937}
.guide .gh{margin:16px 0 8px;padding:8px 12px;border-radius:10px;color:#fff;font-weight:700;font-size:13px;background:linear-gradient(135deg,#4f46e5,#7c3aed)}.guide .gh:first-child{margin-top:0}
.guide .gt{font-size:15px;font-weight:800;color:#312e81;margin:0 0 2px}.guide .gs{color:#6b7280;margin:0 0 6px}
.guide .gc{margin:0 0 8px;padding:9px 12px 8px;background:#fff;border:1px solid #e5e7eb;border-right:4px solid #6366f1;border-radius:10px;box-shadow:0 1px 3px rgba(15,23,42,.06)}
.guide .gl{display:inline-block;direction:ltr;unicode-bidi:isolate;font:700 11.5px ui-monospace,Menlo,Consolas,monospace;color:#4338ca;background:#eef2ff;border-radius:6px;padding:1px 8px;margin-bottom:4px}
.guide .ln{unicode-bidi:plaintext;text-align:start;padding-right:14px;position:relative}.guide .ln.bl:before{content:'';position:absolute;right:2px;top:.75em;width:5px;height:5px;border-radius:50%;background:#818cf8}
.guide .ln.sub{margin-right:16px;color:#4b5563}.guide .ln.sp{height:6px}
.log{background:#0f172a;color:#cbd5e1;border-radius:12px;padding:12px 14px;max-height:110px;min-height:80px;overflow:auto;font:12px/1.7 ui-monospace,SFMono-Regular,Menlo,monospace}
.log div{padding:2px 0;white-space:pre-wrap;animation:fade .25s}
@keyframes fade{from{opacity:0;transform:translateX(-4px)}}
.log .m{color:#64748b}.log .ok{color:#6ee7b7}.log .w{color:#fcd34d}.log .e{color:#fca5a5;font-weight:700}
.log .h{color:#fff;font-weight:700;margin-top:10px}.log .t{color:#a5b4fc;font-weight:700;margin:12px 0 4px;padding-top:10px;border-top:1px solid #1e293b}
.log div:first-child{margin-top:0;border-top:0;padding-top:2px}
.chks{display:grid;grid-template-columns:repeat(3,1fr);gap:6px}
.chk{display:flex;align-items:center;gap:7px;padding:6px 8px;border:1.5px solid #e5e7eb;border-radius:9px;background:#f9fafb;cursor:pointer;font-size:12px;font-weight:600;color:#374151;user-select:none;transition:all .15s}
.chk.on{border-color:#6366f1;background:#eef2ff;color:#4338ca}
.chk input{flex:none;width:14px;height:14px;min-width:0;padding:0;margin:0;box-shadow:none}
</style>
<div class="card" id="card">
  <div class="head" id="drag">
    <div class="logo">⚙</div>
    <div class="title"><b>Session Builder</b><span id="ver">Nagwa</span></div>
    <span class="pill" id="pill"><i class="dot"></i><em id="ptxt">Ready</em></span>
    <button class="ibtn" id="min" title="Minimize">–</button><button class="ibtn" id="x" title="Close">×</button>
  </div>
  <div class="body">
    <div class="seg"><button class="sg on" id="t_run">Run</button><button class="sg" id="t_guide">Guide</button></div>
    <div id="v_guide" style="display:none"><div class="guide" id="gbody">Loading…</div><div class="hint" style="margin-top:8px"><a id="gopen">Open the guide in Google Sheets</a> · <a id="gdeck2">Open the slides template</a> · <a id="greload">reload</a></div></div>
    <div id="v_run" style="display:flex;flex-direction:column;gap:10px">
    <div class="sec"><div class="qh"><span class="lbl">Data source</span><span class="hint"><a id="gtpl" title="Opens the template sheet - use File > Make a copy">Sheet template</a> · <a id="gdeckt" title="Opens the Google Slides template - use File > Make a copy. Every slide case is explained in its speaker notes">Slides template</a></span></div>
      <div id="p_link"><div class="row"><input id="url" placeholder="Paste the Google Sheet tab link"><input id="rowno" type="number" min="2" placeholder="row" title="Sideways sheet: the row of the session (2 = the first one). Leave empty for the first." style="width:58px;flex:none"><input id="cols" placeholder="sessions: B or B:H" title="Sheet with one session per COLUMN (like the template): which columns to run, one after the other. B = the first session, B:H = B to H, B,D,F = those. Leave empty for the old layout." style="width:96px;flex:none"><button class="b ghost" id="load">Load</button></div></div></div>
    <div class="sec"><div class="qh"><span class="lbl">Question CSV (optional)</span><span class="hint"><a id="csvclr">clear</a></span></div>
      <div class="row"><button class="b ghost" id="csvEN" title="Upload the English question CSV (id, role, section, status, after slide)">EN CSV…</button><button class="b ghost" id="csvAR" title="Upload the Arabic question CSV">AR CSV…</button></div>
      <div class="hint" id="csvhint">Read from the sheet. Upload a file to use it instead of the sheet's CSV cell.</div></div>
    <div class="sec"><div class="qh"><span class="lbl">Steps to run</span><span class="hint"><a id="sall">all</a> · <a id="snone">none</a></span></div>
      <div class="chks" id="chks"></div>
      <div class="row" style="margin-top:6px;align-items:center"><span class="hint" style="white-space:nowrap">New Questions from</span><select id="nqsrc" style="flex:1;min-width:0;padding:5px 6px;border-radius:8px;border:1.5px solid #e5e7eb;font-size:12px"><option value="slides">Google Slides</option><option value="file">Questions file</option></select><button class="b ghost" id="qfile" title="Upload the questions .txt file (after_slide: lines, then the questions - English part, @ar, Arabic part - separated by ---)">File…</button></div>
      <div class="hint" id="qfhint"></div>
      <label class="chk" id="nqfirstl" style="margin-top:6px;font-weight:500;line-height:1.35;align-items:flex-start" title="ON: a new question goes right after its slide, before the questions that are already there. OFF: it goes after those questions"><input type="checkbox" id="nqfirst" style="margin-top:2px">New questions right after the slide (before the ones already there)</label></div>
    <div class="sec"><div class="lbl">Run</div><div class="grid">
      <button class="b dry" id="dry">Dry run</button><button class="b en" id="en">EN</button><button class="b ar" id="ar">AR</button>
      <button class="b both" id="both">Both</button><button class="b stop" id="stop" disabled>■ Stop</button>
      <button class="b both" id="cont" disabled title="After an error: fix the problem, then press this to retry the step that failed (finished work is skipped)">↻ Continue</button></div>
      <label class="hint" style="display:block;margin-top:6px"><input type="checkbox" id="par" checked> Both = EN here + AR in a second window, at the same time</label></div>
    <div class="sec"><div class="lbl">Progress</div><div class="steps" id="steps"></div>
      <div class="bar" id="bar"><i id="fill"></i></div><div class="cap"><span id="cap1"></span><span id="cap2"></span></div></div>
    <div class="sec"><div class="lbl">Log</div><div class="log" id="log"></div></div>
    </div>
  </div>
</div>`;
  document.body.appendChild(panel); window.__nsPanel = panel;
  const R = q => root.querySelector(q);
  R('#ver').textContent = 'v' + NSB_VERSION + ' · Nagwa';
  const STAGES = [['session', 'Session'], ['sections', 'Sections'], ['slides', 'Old Slides'], ['questions', 'Questions'], ['compile', 'Compile'], ['export', 'Export']];
  R('#steps').innerHTML = STAGES.map(([k, t]) => '<div class="step" data-k="' + k + '">' + t + '</div>').join('');
  // ---------- selectable steps (default: all) + what must be ready for them ----------
  const STEPS = [
    ['newsections', 'New Sections', 'Create the new sections in QMS (only the ones without an id) and add them to the session, with the Exam section and their types'],
    ['oldsections', 'Old Sections (Temp)', 'Add the old sections to the session as Temp'],
    ['slides', 'Old Slides', 'Move the slides from the old sessions'],
    ['newslides', 'New slides', 'Create the deck sections in QMS and add the deck slides'],
    ['newquestions', 'New Questions', 'Add the deck slides tagged {question} to the session as questions, each after its after_slide place'],
    ['refresh', 'Refresh', 'Refresh the new sections from QMS'],
    ['exam', 'Exam', 'Create the exam in the Exam section'],
    ['import', 'Import Questions CSV', 'Import Ordered List from the CSV: the tool puts each question after its slide and marks the ones to Clone / QSA (nothing is sent to QMS yet)'],
    ['applyqc', 'Apply QSA / Clone', 'Press the Clone (n) and QSA (n) buttons above the session so the marked questions are sent to QMS (untick it to send them yourself)'],
    ['compile', 'Compile', 'Click Compile on every non-Temp section'],
    ['exportpdf', 'Export PDF', 'Export > Start Export, then Download PDF (OFF by default - Export gives the session new ids and marks it exported)'],
    ['exportdrive', 'Export + Drive', 'Export > Export and Send to Drive (OFF by default)']
  ];
  const EXPORT_STEPS = ['exportpdf', 'exportdrive']; // never ticked by default / by the "all" link
  R('#chks').innerHTML = STEPS.map(([k, t, d]) => '<label class="chk" title="' + d + '"><input type="checkbox" id="st_' + k + '"' + (k.startsWith('export') ? '' : ' checked') + '>' + t + '</label>').join('');
  const lsGet = (k, d) => { try { return JSON.parse(localStorage.getItem(k) || 'null') || d; } catch (e) { return d; } };
  const qFileGet = () => lsGet('nsb:qfile', null), nqSource = () => { try { return localStorage.getItem('nsb:nqsrc') === 'file' ? 'file' : 'slides'; } catch (e) { return 'slides'; } };
  const selSteps = () => STEPS.map(x => x[0]).filter(k => R('#st_' + k).checked);
  const renderNeed = () => {
    root.querySelectorAll('.chk').forEach(l => l.classList.toggle('on', l.querySelector('input').checked));
    try { localStorage.setItem('nsb:steps', JSON.stringify(selSteps())); } catch (e) {}
  };
  try { let sv = JSON.parse(localStorage.getItem('nsb:steps') || 'null'); if (Array.isArray(sv) && sv.includes('sections')) sv = sv.filter(k => k !== 'sections').concat(['newsections', 'oldsections']); if (Array.isArray(sv) && sv.includes('newslides') && !sv.includes('newquestions')) sv = sv.concat(['newquestions']); if (Array.isArray(sv) && sv.includes('import') && !sv.includes('applyqc')) sv = sv.concat(['applyqc']); if (Array.isArray(sv)) STEPS.forEach(([k]) => R('#st_' + k).checked = sv.includes(k)); } catch (e) {}
  R('#chks').addEventListener('change', renderNeed);
  const qfHint = () => { const f = qFileGet(), src = nqSource(); R('#nqsrc').value = src; R('#qfile').style.display = src === 'file' ? '' : 'none'; R('#qfhint').textContent = src === 'file' ? (f ? 'File: ' + f.name + ' (' + f.text.split('\n').length + ' lines) - used for EN and AR, in every session of the queue' : 'No file yet - press "File…"') : 'Question slides ({question en} / {question ar}) are read from the Google Slides deck.'; };
  R('#nqsrc').onchange = () => { try { localStorage.setItem('nsb:nqsrc', R('#nqsrc').value); } catch (e) {} qfHint(); };
  R('#qfile').onclick = () => { const inp = document.createElement('input'); inp.type = 'file'; inp.accept = '.txt,.md,text/plain'; inp.onchange = async () => { const f = inp.files[0]; if (!f) return; const text = await f.text(); const r = NS_DECK.fileQuestions(text, 'en'); lsSet('nsb:qfile', { name: f.name, text }); qfHint(); log('questions file ' + f.name + ': ' + r.total + ' question(s) in ' + r.groups.length + ' place(s)' + (r.errors.length ? ' - ✗ ' + r.errors.join(' | ') : '')); }; inp.click(); };
  qfHint(); R('#nqfirst').checked = (() => { try { return localStorage.getItem('nsb:nqfirst') !== '0'; } catch (e) { return true; } })(); const nqfSync = () => R('#nqfirstl').classList.toggle('on', R('#nqfirst').checked); nqfSync(); R('#nqfirst').onchange = () => { try { localStorage.setItem('nsb:nqfirst', R('#nqfirst').checked ? '1' : '0'); } catch (e) {} nqfSync(); };
  R('#sall').onclick = () => { STEPS.forEach(([k]) => R('#st_' + k).checked = !EXPORT_STEPS.includes(k)); renderNeed(); };
  R('#snone').onclick = () => { STEPS.forEach(([k]) => R('#st_' + k).checked = false); renderNeed(); };
  renderNeed();
  const ui = {
    status(kind, text) { R('#pill').className = 'pill ' + kind; R('#ptxt').textContent = text; },
    busy(b) { b = b || !!S.queueBusy; ['load', 'dry', 'en', 'ar', 'both'].forEach(id => R('#' + id).disabled = b); root.querySelectorAll('.chk input').forEach(i => i.disabled = b); R('#stop').disabled = !b; if (b) R('#cont').disabled = true; R('#bar').classList.toggle('run', b); },
    stage(k) { let hit = false; root.querySelectorAll('.step').forEach(el => { const on = el.dataset.k === k; el.classList.toggle('on', on); el.classList.toggle('done', k === 'done' || (!hit && !on && !!k)); if (on) hit = true; }); },
    progress(d, t, label) { R('#fill').style.width = (t ? Math.round(d / t * 100) : 0) + '%'; R('#cap1').textContent = t ? (label || '') : ''; R('#cap2').textContent = t ? d + ' / ' + t : ''; }
  };
  const logEl = R('#log'), logLines = [];
  const classify = m => { const t = m.trim();
    if (/^===/.test(t)) return 't'; if (/⚠|⏳/.test(t)) return 'w'; if (/^(✗|ERROR|■)/.test(t)) return 'e';
    if (/^(✓|Done|exam saved|sheet loaded|added )/.test(t) || /^compile clicked/.test(t)) return 'ok';
    if (/^chosen|^ready|^plan:/.test(t)) return 'm'; return /^\s/.test(m) ? '' : 'h'; };
  const log = m => { S.last = Date.now(); logLines.push(m); const d = document.createElement('div'); d.dir = 'auto'; d.className = classify(m); d.textContent = m;
    logEl.appendChild(d); while (logEl.childNodes.length > 500) logEl.removeChild(logEl.firstChild); logEl.scrollTop = logEl.scrollHeight; };
  const logCopy = (label, text) => { const b = document.createElement('button'); b.textContent = label; b.style.cssText = 'margin:4px 0;padding:4px 10px;border-radius:8px;border:0;background:#4f46e5;color:#fff;cursor:pointer;font:12px sans-serif';
    b.onclick = async () => { try { await navigator.clipboard.writeText(text); b.textContent = '✓ copied'; } catch (e) { const t = document.createElement('textarea'); t.value = text; document.body.appendChild(t); t.select(); try { document.execCommand('copy'); b.textContent = '✓ copied'; } catch (e2) { b.textContent = 'copy failed - select the ids above'; } t.remove(); } };
    logEl.appendChild(b); logEl.scrollTop = logEl.scrollHeight; };
  window.__nsLog = () => logLines.join('\n');
  window.__nsUI = ui; window.__nsLogLine = log;
  const hb = setInterval(() => { if (S.running && Date.now() - S.last > 90000) { log('  ⏳ still waiting: ' + S.what + ' (' + Math.round((Date.now() - S.last) / 1000) + 's)'); S.last = Date.now() - 45000; } }, 15000);
  window.__nsStop = () => { S.aborted = true; clearInterval(hb); };
  R('#x').onclick = () => { window.__nsStop(); panel.remove(); };
  R('#min').onclick = () => { const c = R('#card'); c.classList.toggle('min'); R('#min').textContent = c.classList.contains('min') ? '+' : '–'; };
  R('#drag').onmousedown = e => { if (e.target.closest('button')) return; const r = panel.getBoundingClientRect(), dx = e.clientX - r.left, dy = e.clientY - r.top;
    const mv = ev => { panel.style.left = Math.max(0, ev.clientX - dx) + 'px'; panel.style.top = Math.max(0, ev.clientY - dy) + 'px'; panel.style.right = 'auto'; };
    const up = () => { document.removeEventListener('mousemove', mv); document.removeEventListener('mouseup', up); };
    document.addEventListener('mousemove', mv); document.addEventListener('mouseup', up); e.preventDefault(); };
  try { R('#url').value = localStorage.getItem('nsb:sheet') || ''; } catch (e) {}

  // ---------- Guide tab (read live from the "How it works" tab of the template sheet) ----------
  const GUIDE_GID = 2026122201; let guideDone = false;
  const esc = t => String(t == null ? '' : t).replace(/[&<>]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]));
  const showTab = g => { R('#t_run').classList.toggle('on', !g); R('#t_guide').classList.toggle('on', g); R('#v_run').style.display = g ? 'none' : 'flex'; R('#v_guide').style.display = g ? '' : 'none'; if (g && !guideDone) loadGuide(); };
  const guideLines = b => String(b || '').split('\n').map(l => { if (!l.trim()) return '<div class="ln sp"></div>'; const sub = /^\s{2,}/.test(l), t = l.trim().replace(/^[•\-]\s*/, ''), bl = /^\s*•/.test(l) || /^\s+-/.test(l); return '<div class="ln' + (bl ? ' bl' : '') + (sub ? ' sub' : '') + '" dir="auto">' + esc(t) + '</div>'; }).join('');
  const guideHtml = rows => rows.filter(r => r.some(c => String(c || '').trim())).map((r, i) => { const a = String(r[0] || '').trim(), b = String(r[1] || '').trim(); if (i === 0) return '<div class="gt" dir="auto">' + esc(a) + '</div>' + (b ? '<div class="gs" dir="auto">' + esc(b) + '</div>' : ''); if (a && !b) return '<div class="gh" dir="auto">' + esc(a) + '</div>'; return '<div class="gc"><span class="gl">' + esc(a) + '</span>' + guideLines(b) + '</div>'; }).join('');
  async function loadGuide() {
    const box = R('#gbody'); const key = 'nsb:guide';
    try { box.textContent = 'Loading…'; const rows = await loadSheet('https://docs.google.com/spreadsheets/d/' + TEMPLATE_ID + '/edit?gid=' + GUIDE_GID, false); const h = guideHtml(rows); box.innerHTML = h; guideDone = true; try { localStorage.setItem(key, h); } catch (e) {} }
    catch (e) { let c = null; try { c = localStorage.getItem(key); } catch (e2) {} box.innerHTML = c || ('<div class="g">Could not load the guide (' + esc(e.message) + '). Use "Open the guide in Google Sheets" below.</div>'); }
  }
  R('#t_run').onclick = () => showTab(false); R('#t_guide').onclick = () => showTab(true);
  R('#gopen').onclick = () => { const u = 'https://docs.google.com/spreadsheets/d/' + TEMPLATE_ID + '/edit?gid=' + GUIDE_GID; try { GM_openInTab(u, { active: true }); } catch (e) { window.open(u, '_blank'); } };
  R('#gdeck2').onclick = () => R('#gdeckt').click();
  R('#greload').onclick = () => { guideDone = false; loadGuide(); };

  // ---------- sheet ----------
  function loadSheet(url, keep) {
    const m = String(url).match(/\/d\/([\w-]+)/); if (!m) throw new Error('not a Google Sheets link');
    const gid = (String(url).match(/gid=(\d+)/) || [])[1] || '0';
    if (keep !== false) { try { localStorage.setItem('nsb:sheet', url); } catch (e) {} }
    return new Promise((resolve, reject) => {
      const cb = '__nsgv' + Date.now(); const s = document.createElement('script');
      const done = () => { delete W[cb]; s.remove(); clearTimeout(t); };
      const t = setTimeout(() => { done(); reject(new Error('sheet did not answer (is it shared / are you signed in to Google?)')); }, 20000);
      W[cb] = d => { done(); if (d.status !== 'ok') return reject(new Error('sheet error: ' + JSON.stringify(d.errors || d.status))); resolve(rowsFromGviz(d)); };
      s.onerror = () => { done(); reject(new Error('could not load the sheet (blocked?)')); };
      s.src = 'https://docs.google.com/spreadsheets/d/' + m[1] + '/gviz/tq?gid=' + gid + '&headers=0&tqx=out:json;responseHandler:' + cb;
      document.head.appendChild(s);
    });
  }

  // ---------- page helpers ----------
  const TITLE_RE = /^(Session \d+|الحصة [^:]+):/;
  const titleEl = () => $$('h1,h2').find(h => TITLE_RE.test(txt(h)));
  async function openTab(name) {
    const t = await waitFor(() => { const b = byText('[role=tab]', name); return b && !b.disabled && b; }, 30000, 'tab ' + name);
    if (t.getAttribute('aria-selected') === 'true') return;
    t.click(); await sleep(1200);
  }
  async function currentSessionIs(id) {
    let q = null;
    for (let i = 0; i < 40; i++) { q = byText('[role=tab]', 'Question Import'); if (q && !q.disabled && !/Opening\.\.\.|Working\.\.\./.test(document.body.innerText)) break; await sleep(1000); }
    if (!q || q.disabled) return false;
    await openTab('Question Import');
    let ok = false;
    for (let i = 0; i < 20 && !ok; i++) { ok = new RegExp('·\\s*' + id).test(document.body.innerText); if (!ok) await sleep(1000); }
    await openTab('Build Session');
    return ok;
  }
  async function openSession(id) {
    await openTab('Build Session');
    const fresh = () => $$('input').find(i => vis(i) && /new metasession/i.test(i.placeholder || ''));
    await waitFor(() => fresh() || byText('button', 'More'), 30000, 'start screen or More button');
    if (!fresh()) {
      byText('button', 'More').click(); await sleep(600);
      const item = await waitFor(() => $$('button,[role=menuitem]').find(e => vis(e) && /^Change session/.test(txt(e))), 8000, 'Change session menu item');
      item.click(); await sleep(800);
    }
    const inp = await waitFor(() => fresh() || $$('input').find(i => vis(i) && /Metasession/i.test((i.closest('div,label') || {}).innerText || '')), 8000, 'metasession input');
    setVal(inp, id); await sleep(400);
    (await waitFor(() => $$('button').find(b => vis(b) && /^Open (\d+ Sessions?|Session)$/.test(txt(b)) && !b.disabled), 15000, 'Open Session button')).click();
    const t0 = Date.now();
    while (Date.now() - t0 < 25000) { const b = byText('button', 'Open This One Only'); if (b) { b.click(); break; } await sleep(400); }
    await waitFor(() => titleEl() && !/Opening\.\.\.|Working\.\.\./.test(document.body.innerText), 240000, 'session ' + id + ' to load');
    await sleep(3000);
    if (!(await currentSessionIs(id))) throw new Error('The opened session is not ' + id + ' - stopped before touching anything');
  }
  // reads the open session's own header ("... · 33 items · 8 sections"); never the source session's count shown on the Insert tab
  const itemsCount = () => { const h = titleEl(); const t = h && h.parentElement ? h.parentElement.innerText : ''; const m = t.match(/(\d+)\s+items?\b/i); return m ? +m[1] : null; };
  const isSaving = () => /\bSaving\b/i.test(document.body.innerText);
  async function waitSaved() {
    const t0 = Date.now();
    while (Date.now() - t0 < 3000 && !isSaving()) await sleep(150);
    while (Date.now() - t0 < 60000 && isSaving()) await sleep(250);
    await sleep(800);
  }
  // quiet = not saving and item count unchanged for `ms`
  async function waitStable(ms = 2000) {
    let last = itemsCount(), since = Date.now(); const t0 = Date.now();
    while (Date.now() - t0 < 30000) {
      await sleep(250); const c = itemsCount();
      if (isSaving() || c !== last) { last = c; since = Date.now(); }
      else if (Date.now() - since >= ms) return;
    }
  }
  const sectionInput = () => $$('input').find(i => vis(i) && /QMS Section ID/i.test(i.placeholder || ''));
  const SEL = 'select.qms-section-card__type-select';
  const cardSelect = id => $$(SEL).find(s => { let p = s.parentElement; while (p && p !== document.body) { if ($$(SEL, p).length > 1) return false; if (txt(p).includes(id)) return true; p = p.parentElement; } return false; });
  async function addSection(id) {
    if (cardSelect(id)) return false;
    // the page clears the id box a moment after a previous "Added ..." - keep re-typing the id until Add is enabled
    let btn = null; const t0 = Date.now();
    while (!btn && Date.now() - t0 < 60000) {
      const inp = sectionInput();
      if (inp && inp.value !== id) { setVal(inp, id); await sleep(500); }
      btn = $$('button').find(b => vis(b) && txt(b) === 'Add' && !b.disabled);
      if (!btn) await sleep(500);
    }
    if (!btn) throw new Error('Add button stayed disabled for section ' + id + ' - is the id correct?');
    S.what = 'section ' + id; btn.click();
    await waitFor(() => cardSelect(id) || /does not match|not found|already/i.test((document.body.innerText.match(/Add by 12-digit[\s\S]{0,200}/) || [''])[0]), 120000, 'section ' + id);
    if (!cardSelect(id)) throw new Error('Section ' + id + ' was rejected');
    await waitSaved(); return true;
  }
  const typesOk = map => Object.entries(map).every(([id, t]) => cardSelect(id) && cardSelect(id).value === t);
  async function ensureTypes(map) {
    if (typesOk(map)) return; // fast path: nothing to do, no waiting
    for (let round = 0; round < 5; round++) {
      for (const [id, type] of Object.entries(map)) {
        const sel = cardSelect(id); if (!sel) throw new Error('section card ' + id + ' is not in this session - add it (New Sections / Old Sections step) first');
        if (sel.value !== type) { setVal(sel, type); await waitSaved(); }
      }
      await waitSaved();
      if (typesOk(map)) return;
    }
    throw new Error('could not keep the section types: ' + Object.entries(map).map(([id, t]) => id + '=' + (cardSelect(id) || {}).value + '(want ' + t + ')').join(' '));
  }
  async function verifyTypesAfterRoundTrip(map) {
    await openTab('Insert old Session'); await openTab('Build Session'); await sleep(1500);
    if (!typesOk(map)) { log('  ⚠ types reverted, fixing again'); await ensureTypes(map); }
  }

  // ---------- source sessions (Insert old Session) ----------
  // The tab now holds several source sessions at once (one tab each, all kept in the DOM, only the active one visible).
  const activePage = () => $$('.insert-session-page').find(vis) || document;
  const srcTab = id => $$('.insert-source-tab').find(t => txt(t).includes(id));
  const pickerInput = () => $$('input').find(i => vis(i) && /12-digit|source metasession/i.test(i.placeholder || ''));
  const loaded = id => { const p = activePage(); return new RegExp('SOURCE SESSION\\s+' + id).test(p.innerText || '') && $$('.insert-slide-section', p).length; };
  // opens every missing old session in ONE go ("Open N Sessions") and waits until all their tabs are ready
  async function openSources(ids) {
    ids = [...new Set(ids)];
    await openTab('Insert old Session');
    const missing = ids.filter(id => !srcTab(id));
    if (missing.length) {
      await waitFor(() => $$('.insert-source-tab').length || pickerInput() || /SOURCE SESSION/i.test(document.body.innerText), 60000, 'Insert tab');
      if (!pickerInput()) { const add = await waitFor(() => $$('button').find(b => vis(b) && /Another session/i.test(txt(b))), 15000, '+ Another session button'); add.click(); await sleep(1000); }
      const inp = await waitFor(pickerInput, 10000, 'source input');
      setVal(inp, missing.join(', ')); await sleep(500);
      (await waitFor(() => $$('button').find(b => vis(b) && /^Open (\d+ Sessions?|Session)$/.test(txt(b)) && !b.disabled), 10000, 'Open Sessions button')).click();
      log('  opening ' + missing.length + ' old session(s) at once...');
    }
    await waitFor(() => ids.every(id => { const t = srcTab(id); return t && /--(ready|error)/.test(t.className); }), 300000, 'old sessions to load');
    const bad = ids.filter(id => /--error/.test(srcTab(id).className));
    if (bad.length) throw new Error('source session ' + bad.join(',') + ' could not be opened (not exported?)');
  }
  // makes one (already opened) old session the visible one
  async function openSource(oldId) {
    await openSources([oldId]);
    const t = srcTab(oldId);
    if (!/--active/.test(t.className) || !loaded(oldId)) { (t.querySelector('.insert-source-tab__main') || t).click(); await sleep(600); }
    await waitFor(() => loaded(oldId), 120000, 'source session ' + oldId);
    await sleep(1000);
  }
  const groups = () => $$('.insert-slide-section', activePage());
  const recapGroup = () => groups().find(s => /^(Recap|ملخص)/.test(txt(s)));
  const dlgOf = () => $$('[role=dialog]').find(d => vis(d) && /Add (\d+ items?|slide)/i.test(txt(d)));
  const cardId = c => (txt(c).match(/\d{12}/) || [''])[0];
  const isAdded = c => /\bAdded\b/.test(txt(c));
  // resolves the spec to cards; never throws - reports missing numbers
  function resolveCards(spec) {
    const rg = recapGroup();
    const lesson = groups().filter(g => g !== rg && !/^No section/i.test(txt(g)));
    const iCards = lesson.flatMap(g => $$('.insert-session-slide-card', g).filter(c => /^Instructional/.test(txt(c))));
    const rAll = rg ? $$('.insert-session-slide-card', rg) : [];
    const rCards = rAll; // every recap slide (the Thank-you slide is no longer in the tool, so nothing is left out)
    const picks = [], missing = [];
    const iNums = spec.Istar ? iCards.map((_, i) => i + 1) : spec.I;
    const rNums = spec.Rstar ? rCards.map((_, i) => i + 1) : spec.R;
    const secTotals = {}; // section-scoped picks: slide numbers count INSIDE that old-session section only
    for (const g of (spec.S || [])) {
      const grp = lesson[g.sec - 1];
      if (!grp) { missing.push('S' + g.sec + ' (no such section)'); continue; }
      const cs = $$('.insert-session-slide-card', grp).filter(c => /^Instructional/.test(txt(c))); secTotals[g.sec] = cs.length;
      for (const n of (g.star ? cs.map((_, i) => i + 1) : g.nums)) cs[n - 1] ? picks.push({ k: 'S' + g.sec + '.' + n, c: cs[n - 1], id: cardId(cs[n - 1]) }) : missing.push('S' + g.sec + '{' + n + '} (section ' + g.sec + ' has only ' + cs.length + ' slide(s))');
    }
    for (const n of iNums) iCards[n - 1] ? picks.push({ k: 'I' + n, c: iCards[n - 1], id: cardId(iCards[n - 1]) }) : missing.push('I' + n);
    for (const n of rNums) rCards[n - 1] ? picks.push({ k: 'R' + n, c: rCards[n - 1], id: cardId(rCards[n - 1]) }) : missing.push('R' + n);
    const seen = new Set(); for (let i = picks.length - 1; i >= 0; i--) { if (picks[i].id && seen.has(picks[i].id)) picks.splice(i, 1); else seen.add(picks[i].id); }
    return { picks, missing, iTotal: iCards.length, rTotal: rCards.length, secTotals, secNames: lesson.map(g => txt(g).slice(0, 40)) };
  }
  async function addSlides(spec, destId, pos) {
    await waitFor(() => groups().length, 20000, 'source groups');
    const r = resolveCards(spec);
    if (r.missing.length) throw new Error('slide(s) ' + r.missing.join(',') + ' do not exist (old session has ' + r.iTotal + ' instruction / ' + r.rTotal + ' usable recap)');
    log('    chosen (' + r.picks.length + '): ' + r.picks.map(p => p.k + '=' + p.id).join(' '));
    const take = r.picks.filter(p => !isAdded(p.c));
    if (!take.length) { log('  ✓ already in the session (' + r.picks.length + ' slide(s)) - skipped'); return 0; }
    if (take.length < r.picks.length) log('  ' + (r.picks.length - take.length) + ' of them already in the session - adding only the missing ' + take.length);
    await waitStable();
    const before = itemsCount();
    for (const p of take) { p.c.scrollIntoView({ block: 'center' }); await sleep(200); p.c.querySelector('.insert-session-slide-card__head').click(); await sleep(250); }
    $$('.insert-session-sidebar button', activePage()).find(b => txt(b) === 'Add Selected').click(); await sleep(1200);
    const d = await waitFor(dlgOf, 8000, 'Add dialog');
    const sel = $$('select', d)[0];
    if (destId === '__recap__') { const o = [...sel.options].find(o => o.value === '__recap__') || [...sel.options].find(o => /^\s*(session )?recap|ملخص/i.test(o.textContent)); if (!o) throw new Error('the Add dialog has no Recap destination (options: ' + [...sel.options].map(o => o.textContent.trim()).join(' | ') + ')'); setVal(sel, o.value); await sleep(500); if (sel.value !== o.value) throw new Error('Recap destination not set'); }
    else { setVal(sel, destId); await sleep(500); if (sel.value !== destId) throw new Error('destination not set'); }
    const want = $$('button', d).find(b => new RegExp(pos === 'begin' ? '^At the beginning' : '^At the end').test(txt(b))); if (want) want.click();
    await sleep(400);
    $$('button', d).find(b => /^Add (Slide|\d+ Items?)$/i.test(txt(b))).click();
    await waitFor(() => !dlgOf() || /No items were added|Session changed/.test(txt(dlgOf())), 60000, 'slides to be added');
    if (dlgOf()) { const m = txt(dlgOf()); const i = Math.max(m.indexOf('No items'), m.indexOf('Session changed')); $$('button', dlgOf()).find(b => txt(b) === 'Cancel')?.click(); throw new Error('add failed: ' + m.slice(i, i + 120)); }
    await waitSaved();
    const after = itemsCount();
    log('  added ' + take.length + ' slide(s)' + (pos === 'begin' ? ' (at beginning)' : '') + (before != null && after != null ? ' [items ' + before + ' → ' + after + (after - before === take.length ? ' ✓' : ' ⚠ expected +' + take.length) + ']' : ''));
    return take.length;
  }

  // ---------- exam + compile ----------
  async function createExam(tempId, title, duration) {
    await openTab('Question Import');
    const dlg = () => $$('[role=dialog]').find(d => vis(d) && /Session Exam/.test(txt(d)));
    for (let attempt = 1; attempt <= 3; attempt++) {
      const ex = await waitFor(() => byText('button', 'Exam'), 20000, 'Exam button'); ex.scrollIntoView({ block: 'center' }); await sleep(200); ex.click(); await sleep(1200);
      const d = await waitFor(dlg, 8000, 'Exam dialog');
      const [sel, , titleIn, durIn] = $$('select,input', d);
      if (sel.value === tempId && titleIn.value === title && (!duration || !durIn || durIn.value === duration)) {
        $$('button', d).find(b => txt(b) === 'Cancel')?.click(); await sleep(400);
        log('  ✓ exam already set ("' + title + '") - skipped'); return 'existing';
      }
      if (sel.value !== tempId) { setVal(sel, tempId); await sleep(600); }
      if (titleIn.value !== title) { setVal(titleIn, title); await sleep(500); }
      if (duration && durIn && durIn.value !== duration) { setVal(durIn, duration); await sleep(250); }
      if (sel.value !== tempId || titleIn.value !== title) throw new Error('exam fields did not stick');
      const save = $$('button', d).find(b => txt(b) === 'Save Exam');
      if (save.disabled) throw new Error('Save Exam is disabled');
      await waitStable(1500);
      save.click();
      try { await waitFor(() => !dlg() || /Session changed before/.test(txt(dlg())), 20000, 'exam dialog to close'); } catch (e) { if (e.message === 'STOPPED') throw e; }
      if (!dlg()) { await waitSaved(); log('  exam saved: "' + title + '" -> ' + tempId); return 'saved'; }
      log('  ⚠ exam save refused (' + txt(dlg()).slice(-90) + ') - retry ' + attempt);
      $$('button', dlg()).find(b => txt(b) === 'Cancel')?.click();
      await sleep(12000);
    }
    throw new Error('exam could not be saved after 3 tries');
  }
  async function clickCompile(ids) {
    await openTab('Build Session'); await sleep(1200);
    let n = 0;
    for (const id of ids) {
      const head = $$('.session-items-scroll *').filter(e => new RegExp('QMS ' + id).test(txt(e)) && txt(e).length < 140 && $$('button', e).some(b => txt(b) === 'Compile Preview All')).pop();
      const b = head && $$('button', head).find(b => txt(b) === 'Compile Preview All');
      if (b && b.disabled) log('  ✓ Compile for section ' + id + ' is disabled (already compiling / compiled) - skipped'); else if (b) { b.click(); n++; await sleep(1500); } else log('  ⚠ Compile button not found for section ' + id);
    }
    return n;
  }

  // ---------- checkpoints (survive a page reload) ----------
  const ckKey = id => 'nsb:ck:' + id;
  const ckGet = id => { try { return JSON.parse(localStorage.getItem(ckKey(id)) || '{}'); } catch (e) { return {}; } };
  const ckSet = (id, o) => { try { localStorage.setItem(ckKey(id), JSON.stringify(o)); } catch (e) {} };

  // ---------- preflight: read-only check of every mapping against the real old sessions ----------
  async function preflight(cfg) {
    const problems = [], rows = [];
    try { await openSources(cfg.recap.map(m => m.old)); } catch (e) { if (e.message === 'STOPPED') throw e; problems.push(e.message); }
    for (const m of cfg.recap) {
      try {
        await openSource(m.old); await waitFor(() => groups().length, 20000, 'source groups');
        const r = resolveCards(m);
        const added = r.picks.filter(p => isAdded(p.c)).length;
        rows.push({ m, total: r.picks.length, added });
        log('  ' + m.old + ': ' + fmtSpec(m) + ' → ' + r.picks.length + ' slide(s)' + (added ? ' (' + added + ' already in session)' : '') + '  [source has ' + r.iTotal + ' instruction, ' + r.rTotal + ' recap]');
        if (r.missing.length) problems.push(m.old + ': slide(s) ' + r.missing.join(',') + ' do not exist (source has ' + r.iTotal + ' instruction / ' + r.rTotal + ' usable recap)');
      } catch (e) { if (e.message === 'STOPPED') throw e; problems.push(m.old + ': ' + e.message); }
    }
    return { problems, rows };
  }

  // ---------- sections: refresh (outside the session) ----------
  const cardEl = id => { let p = cardSelect(id); while (p && p !== document.body) { if ($$(SEL, p).length > 1) return null; if (p.querySelector('[aria-label="Refresh section"]')) return p; p = p.parentElement; } return null; };
  // the refresh opens "Apply QMS Section update? Questions: a → b" - applied unless it would lower the question count
  const updateDlg = () => $$('[role=dialog]').find(d => vis(d) && /Apply QMS Section update\?/.test(txt(d)));
  async function refreshSections(ids) {
    await openTab('Build Session'); await sleep(600); let n = 0;
    for (const id of ids) {
      const el = cardEl(id), b = el && el.querySelector('[aria-label="Refresh section"]');
      if (!b) { log('  ⚠ refresh button not found for section ' + id); continue; }
      b.scrollIntoView({ block: 'center' }); await sleep(200); b.click(); n++;
      await sleep(1200);
      const t0 = Date.now(); let handled = false;
      while (Date.now() - t0 < 60000) {
        const d = updateDlg();
        if (d) {
          const m = txt(d).match(/Questions:\s*(\d+)\s*→\s*(\d+)/);
          if (m && +m[2] < +m[1]) { $$('button', d).find(x => txt(x) === 'Cancel')?.click(); throw new Error('refreshing section ' + id + ' would lower its questions (' + m[1] + ' → ' + m[2] + ') - left unchanged, please check it'); }
          $$('button', d).find(x => txt(x) === 'Apply').click(); handled = true;
          log('  ✓ section ' + id + ' updated' + (m ? ' (questions ' + m[1] + ' → ' + m[2] + ')' : '')); await sleep(800); break;
        }
        if (!b.disabled && Date.now() - t0 > 4000) break; // no update dialog: nothing changed in this section
        await sleep(300);
      }
      if (!handled) log('  ✓ section ' + id + ' is already up to date');
      await waitSaved();
    }
    return n;
  }

  // ---------- questions: Import Ordered List -> Add Prepared ----------
  const importDlg = () => $$('[role=dialog]').find(d => vis(d) && /Ordered QMS import|Question Sheet|Paste from Google Sheets/i.test(txt(d)) && !!d.querySelector('.gsheet__grid, .question-sheet__row'));
  // ---------- import: the tool's "Import Ordered List" now takes status (qsa / clone) and "after slide" itself - the script only pastes the CSV ----------
  /** "Apply QSA / Clone": presses the Clone (n) and QSA (n) buttons the tool shows after an import, confirms the dialog and waits for it to finish */
  async function applyQsaClone() {
    await openTab('Build Session'); await sleep(1000); await waitSaved(); let did = 0;
    for (const mode of ['clone', 'qsa']) {
      const L = mode === 'clone' ? 'Clone' : 'QSA', btn = () => tid('question-jobs-' + mode), b0 = btn();
      if (!b0) { log('  ' + L + ': nothing waiting'); continue; }
      if (b0.disabled) await waitFor(() => btn() && !btn().disabled, 120000, 'the ' + L + ' button to be ready');
      log('  ' + txt(btn()) + ' - applying'); btn().scrollIntoView({ block: 'center' }); btn().click();
      const dlg = await waitFor(() => tid('question-jobs-dialog'), 20000, 'the ' + L + ' dialog'); await sleep(1000);
      const head = txt(tid('question-jobs-headline')), sum = txt(tid('question-jobs-summary')); log('    ' + (head + ' - ' + sum).slice(0, 200));
      ['question-jobs-callout--danger', 'question-jobs-callout--warning', 'question-jobs-qsa-warning', 'question-jobs-arabic-note'].forEach(c => { const e = dlg.querySelector('.' + c) || tid(c); if (e && txt(e)) log('    ⚠ ' + txt(e).slice(0, 200)); });
      const st = tid('question-jobs-start');
      if (!st || st.disabled) { const c = tid('question-jobs-cancel'); if (c) c.click(); await sleep(500); throw new Error(L + ': the dialog cannot start (' + txt(dlg).slice(0, 160) + ')'); }
      st.click();
      await waitFor(() => !tid('question-jobs-dialog') || tid('question-jobs-done') || tid('question-jobs-error'), 600000, 'the ' + L + ' jobs to finish', 2000);
      const d2 = tid('question-jobs-dialog'), res = d2 ? txt(d2).slice(0, 300) : '', er = tid('question-jobs-error');
      if (res) log('    ' + res); if (er && txt(er)) log('    ✗ ' + txt(er).slice(0, 200));
      const dn = tid('question-jobs-done'); if (dn) dn.click(); else { const c = tid('question-jobs-cancel'); if (c) c.click(); }
      await waitFor(() => !tid('question-jobs-dialog'), 20000, 'the ' + L + ' dialog to close').catch(() => {});
      await sleep(1500); await waitSaved(); did++;
    }
    log(did ? '  ✓ QSA / Clone applied' : '  nothing to apply (the CSV had no qsa / clone rows, or they were already applied)');
    return did;
  }
  async function importQuestions(rowsQ) {
    await openTab('Build Session'); await sleep(600); const before = itemsCount();
    await openTab('Question Import');
    (await waitFor(() => byText('button', 'Import Ordered List'), 20000, 'Import Ordered List button')).click();
    const d = await waitFor(importDlg, 10000, 'Import Ordered List dialog');
    const T = String.fromCharCode(9), N = String.fromCharCode(10);
    const dt = new DataTransfer(); dt.setData('text/plain', rowsQ.map(r => [r.id, r.role, r.section, r.status || '', r.role === 'exam' ? '' : (r.after || '')].join(T)).join(N));
    const grid = d.querySelector('.gsheet__grid'); await sleep(300);
    (grid.querySelector('td,th') || grid).dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
    await sleep(600); d.querySelector('.question-sheet__paste-apply').click(); await sleep(1800);
    const rowEls = () => $$('.question-sheet__row', d);
    // the role / section selects are checked (and fixed if the paste did not set them)
    rowEls().forEach((el, i) => { const [roleSel, secSel, stSel] = $$('select', el); const afIn = $$('input', el).pop(); const r = rowsQ[i]; if (!r) return;
      if (roleSel && roleSel.value !== r.role) setVal(roleSel, r.role);
      if (secSel && secSel.value !== r.section) setVal(secSel, r.section);
      if (stSel && stSel.value !== (r.status || '')) setVal(stSel, r.status || '');
      const wantAfter = r.role === 'exam' ? '' : (r.after || ''); if (afIn && afIn.value !== wantAfter) setVal(afIn, wantAfter); });
    await sleep(800);
    const bad = $$('.question-sheet__row--invalid', d).map(el => ((txt(el.querySelector('.question-sheet__row-index,td,th')) || '?') + ': ' + txt(el.querySelector('.question-sheet__errors')))).concat($$('.question-sheet__errors', d).filter(e => !e.closest('.question-sheet__row')).map(e => txt(e)));
    const count = rowEls().length;
    if (count !== rowsQ.length) bad.push('dialog has ' + count + ' row(s) but the CSV has ' + rowsQ.length);
    if (bad.length) {
      log('  ✗ the import list has errors (' + bad.length + ') - nothing imported:'); bad.slice(0, 8).forEach(m => log('      ' + m));
      $$('button', d).find(b => txt(b) === 'Cancel')?.click(); await sleep(500);
      throw new Error('Import Ordered List reported errors - fix the CSV / sections and run again');
    }
    log('  ✓ ' + count + ' row(s) applied, no errors');
    { const tg = $$('.question-sheet__after-target', d).map(x => txt(x)).filter(Boolean); if (tg.length) log('  after slide → ' + tg.slice(0, 6).join(' | ') + (tg.length > 6 ? ' ... (' + tg.length + ' rows)' : '')); const nq = rowsQ.filter(r => r.status === 'qsa').length, nc = rowsQ.filter(r => r.status === 'clone').length; if (nq || nc) log('  status: ' + nc + ' clone, ' + nq + ' QSA - done by the tool during the import'); }
    await waitStable(1000);
    $$('button', d).find(b => txt(b) === 'Import questions').click();
    await waitFor(() => !importDlg(), 60000, 'import dialog to close');
    if (rowsQ.some(r => r.status)) { // the tool only MARKS the rows (Clone (n) / QSA (n) buttons appear above the session); the "Apply QSA / Clone" step presses them
      await sleep(1500); const cb = ['clone', 'qsa'].map(m => tid('question-jobs-' + m)).filter(Boolean).map(txt);
      log('  marked for QMS: ' + (cb.length ? cb.join(' · ') : 'nothing shown yet') + ' - they are sent by the "Apply QSA / Clone" step (or press the buttons yourself)');
    }
    await waitSaved();
    // the import adds the questions straight into the session; "Add Prepared (n)" is only pressed if the page still shows some waiting
    await sleep(1500);
    const prep = () => { const b = $$('button').find(x => vis(x) && /^Add Prepared \(\d+\)/.test(txt(x))); return b ? { b, n: +txt(b).match(/\((\d+)\)/)[1] } : null; };
    const pr = prep();
    if (pr && pr.n > 0) { log('  ' + pr.n + ' question(s) waiting - adding them'); pr.b.click(); await waitFor(() => { const x = prep(); return !x || x.n === 0; }, 90000, 'prepared questions to be added'); await waitSaved(); }
    await openTab('Build Session'); await sleep(800);
    const after = itemsCount();
    log('  ✓ ' + rowsQ.length + ' question(s) imported' + (before != null && after != null ? ' [items ' + before + ' → ' + after + (after - before === rowsQ.length ? ' ✓' : after - before > rowsQ.length ? ' ✓ (multi-part questions add extra items)' : ' ⚠ expected at least +' + rowsQ.length) + ']' : ''));
    return rowsQ.length;
  }

  // ---------- new slides from a Google Slides deck (everything is built in - no separate Bridge userscript) ----------
  const bridge = (op, data, ms) => {
    if (!NSB_BR) return Promise.reject(new Error('the built-in bridge is not ready on this page'));
    return Promise.race([NSB_BR(op, Object.assign({}, data, { ms })), new Promise((_, rej) => setTimeout(() => rej(new Error('no answer (' + op + ')')), (ms || 60000) + 5000))]);
  };
  const pickPptx = () => new Promise((res, rej) => {
    const d = document.createElement('div');
    d.style.cssText = 'position:fixed;inset:0;z-index:2147483647;background:#0008;display:flex;align-items:center;justify-content:center;font:14px sans-serif';
    d.innerHTML = '<div style="background:#fff;color:#111;padding:20px 24px;border-radius:10px;max-width:380px;text-align:center"><p style="margin:0 0 12px">Could not read the deck automatically.<br>Download it from Google Slides as <b>.pptx</b> and choose the file:</p><input type="file" accept=".pptx" style="margin-bottom:12px"><br><button style="padding:6px 14px">Cancel</button></div>';
    document.body.appendChild(d);
    const f = d.querySelector('input'), done = () => d.remove();
    f.onchange = async () => { if (!f.files[0]) return; try { const buf = await f.files[0].arrayBuffer(); done(); res(buf); } catch (e) { done(); rej(e); } };
    d.querySelector('button').onclick = () => { done(); rej(new Error('cancelled - no deck file chosen')); };
  });
  const DECK_FILES = n => n === 'ppt/presentation.xml' || n === 'ppt/_rels/presentation.xml.rels' || /^ppt\/slides\/slide\d+\.xml$/.test(n);
  async function unzipDeck(buf) { const zip = await JSZip.loadAsync(buf), out = {}; for (const n of Object.keys(zip.files)) if (DECK_FILES(n)) out[n] = await zip.files[n].async('string'); return out; }
  const extCall = (op, data, ms) => new Promise((res, rej) => {
    const id = 'e' + Date.now() + Math.random().toString(16).slice(2), off = () => W.removeEventListener('message', h);
    const to = setTimeout(() => { off(); rej(new Error('no answer')); }, ms);
    const h = e => { const m = e.data; if (!m || m.src !== 'nsb-ext' || m.id !== id) return; clearTimeout(to); off(); m.ok ? res(m.data) : rej(new Error(m.error || 'extension error')); };
    W.addEventListener('message', h); W.postMessage(Object.assign({ src: 'nsb-main-ext', id, op }, data), '*');
  });
  // Google Apps Script web app (company account): returns the deck as base64 PPTX with the signed-in user's own access
  const GAS_URL = 'https://script.google.com/a/macros/nagwa.com/s/AKfycbyg_fU5rEa-jIYN6L1i54s-1OiJo5sB3jxABOGGqpJXCo1or4hhZOvKqiF9btyYQqEVHg/exec';
  const gasPptx = id => new Promise((res, rej) => {
    const cb = '__nsgas' + Date.now(), s = document.createElement('script');
    const done = () => { delete W[cb]; s.remove(); clearTimeout(t); };
    const t = setTimeout(() => { done(); rej(new Error('the Apps Script did not answer in 40s')); }, 40000);
    W[cb] = d => { done(); d && d.ok ? res(d.b64) : rej(new Error((d && d.error) || 'Apps Script error')); };
    s.onerror = () => { done(); rej(new Error('NEEDS_AUTH')); };
    s.src = GAS_URL + '?id=' + encodeURIComponent(id) + '&callback=' + cb; document.head.appendChild(s);
  });
  async function loadDeckFiles(id) {
    // 0) the company Apps Script (no extension needed)
    try {
      const b64 = await gasPptx(id), bin = atob(b64), u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i);
      const files = await unzipDeck(u.buffer); log('  ✓ deck downloaded through the Apps Script'); return files;
    } catch (e) {
      if (e.message === 'NEEDS_AUTH') {
        log('  ⚠ the Apps Script needs your permission once: click the button, choose REVIEW PERMISSIONS → Allow, close that tab, then run again.');
        const b = document.createElement('button'); b.textContent = 'Allow the Deck Reader (once)'; b.style.cssText = 'margin:4px 0;padding:4px 10px;border-radius:8px;border:0;background:#16a34a;color:#fff;cursor:pointer;font:12px sans-serif';
        b.onclick = () => { try { GM_openInTab(GAS_URL, { active: true }); } catch (e2) { window.open(GAS_URL, '_blank'); } };
        logEl.appendChild(b); logEl.scrollTop = logEl.scrollHeight;
      } else log('  ⚠ Apps Script: ' + e.message);
    }
    // 1) the "Deck Reader" Chrome extension (most reliable)
    let hasExt = false; try { await extCall('ext-ping', {}, 1500); hasExt = true; } catch (e) {}
    if (hasExt) {
      try { const r = await extCall('ext-pptx', { docId: id }, 60000); const bin = atob(r.b64), u = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i); return await unzipDeck(u.buffer); }
      catch (e) { log('  ⚠ Deck Reader extension: ' + e.message); }
    } else log('  (Deck Reader extension not installed - trying the built-in downloader)');
    // 2) the built-in downloader (Google Slides tab / XHR)
    try { return await bridge('pptx', { docId: id }, 50000); } catch (e) { log('  ⚠ ' + e.message); }
    // 3) last resort: choose the .pptx file by hand
    log('  → choose the deck as a .pptx file (Google Slides: File > Download > Microsoft PowerPoint)');
    return await unzipDeck(await pickPptx());
  }
  const deckIdOf = link => { const m = String(link || '').match(/\/d\/([\w-]{20,})/) || String(link || '').trim().match(/^([\w-]{25,})$/); return m && m[1]; };
  const deckLink = opts => ((opts && opts.deck) || '').trim();
  window.__nsDeckCache = window.__nsDeckCache || {};
  async function loadDeckPlan(link, lang) {
    const id = deckIdOf(link); if (!id) throw new Error('the Google Slides link is not valid (it should contain /presentation/d/<id>)');
    let c = window.__nsDeckCache[id];
    if (!c || Date.now() - c.t > 3 * 60 * 1000) { log('reading the Google Slides deck...'); const files = await loadDeckFiles(id);
      c = window.__nsDeckCache[id] = { t: Date.now(), deck: NS_DECK.deckFromFiles(files) }; }
    const plan = NS_DECK.sectionsFor(c.deck, lang.toLowerCase());
    plan.warnings.forEach(w => log('  ⚠ deck: ' + w));
    if (plan.errors.length) { plan.errors.forEach(e => log('  ✗ deck: ' + e)); throw new Error('the Google Slides deck has ' + plan.errors.length + ' problem(s) - fix them first, nothing was touched'); }
    if (!plan.sections.length) throw new Error('the deck has no section slide for ' + lang + ' (a slide saying "Section 1", or a {section} slide)');
    log('deck: ' + plan.sections.length + ' section(s): ' + plan.sections.map(s => (s.title ? '"' + s.title + '"' : 'Section ' + s.idx) + ' (' + s.slides.length + ' slide' + (s.slides.length === 1 ? '' : 's') + ')').join(' · '));
    const imgs = plan.sections.reduce((a, s) => a + s.slides.reduce((b, sl) => b + sl.blocks.filter(x => x.type === 'image').length, 0), 0);
    if (imgs) log('  deck: ' + imgs + ' image(s) will be created as Image Placeholder widgets (the Drive link goes into "Image link", the note into "Graphic Note") - add the real image from there');
    return plan;
  }
  const lsSet = (k, v) => { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) {} };
  const API = '/session-authoring-tool/api/';
  async function apiJson(path, body, ms) {
    const ctl = new AbortController(), to = setTimeout(() => ctl.abort(), ms || 240000);
    S.what = 'the server (' + path.split('?')[0] + ')'; S.last = Date.now();
    try {
      const r = await fetch(API + path, body === undefined ? { credentials: 'include', signal: ctl.signal } : { method: 'POST', headers: { 'Content-Type': 'application/json' }, credentials: 'include', body: JSON.stringify(body), signal: ctl.signal });
      const t = await r.text(); let j = {}; try { j = JSON.parse(t); } catch (e) {}
      return { st: r.status, j, t };
    } finally { clearTimeout(to); }
  }
  const getSessionJson = async id => { const r = await apiJson('new-session?session_id=' + id); if (r.st !== 200 || !r.j) throw new Error('could not read the session from the server (HTTP ' + r.st + ')'); return r.j.session || r.j; };
  /** dry-run report: deck + QMS tab status (read-only) */
  async function reportDeck(plan, cfg) {
    try { const p = await bridge('ping', {}, 2500); log('bridge: ✓ installed (v' + p.bridge + ') · QMS tab: ' + (p.qmsReady ? '✓ ready' : p.qms ? '⚠ open but not loaded yet' : '✗ not found (open https://qms.nagwa.com/sections)')); }
    catch (e) { log('  ✗ ' + e.message); }
    // every slide of the deck for this language: its blocks and the layout the script would propose
    try {
      plan.sections.slice().sort((a, b) => a.idx - b.idx).forEach(sec => {
        log((sec.recap ? '  Recap (the new session Recap part)' : '  Section ' + sec.idx + (sec.title ? ' "' + sec.title + '"' : '')) + ': ' + sec.slides.length + ' slide(s)' + ((sec.questions || []).length ? ' + ' + sec.questions.length + ' question slide(s)' : ''));
        (sec.questions || []).forEach(q => { const a = q.after || { kind: 'end' }; log('    question slide ' + q.n + ' - after ' + NS_DECK.afterLabel(a) + ' - ' + q.markup.split('\n').filter(Boolean).slice(0, 2).join(' / ').slice(0, 90)); });
        sec.slides.forEach(sl => {
          const lay = NS_DECK.proposeLayout(sl.blocks), rows = lay.rows.map(r => '[' + r.cells.map(c => c == null ? '·' : (c + 1)).join(' | ') + ']').join(' ');
          log('    slide ' + sl.n + ' - ' + sl.blocks.length + ' block(s), layout ' + (NS_DECK.singleColumn && lay.rows.every(r => r.cols === 1) ? 'single column' : rows));
          sl.blocks.forEach((b, i) => log('       ' + (i + 1) + '. ' + NS_DECK.blockLabel(b)));
        });
      });
    } catch (e) { log('  (could not list the slides: ' + e.message + ')'); }
  }
  const sectionTitle = async id => { const r = await bridge('qms', { job: { type: 'getSection', sectionId: id }, ms: 40000 }, 45000); return r && r.title ? String(r.title).trim() : null; };
  const normT = t => String(t || '').replace(/\s+/g, ' ').trim().toLowerCase();
  /** checks (through the open QMS tab) that each id is really the section with the written name; returns the problems */
  async function checkTitles(pairs) {
    const bad = []; let unknown = 0;
    for (const p of pairs) { let t = null; try { t = await sectionTitle(p.id); } catch (e) { bad.push('section ' + p.id + ' could not be read from QMS (' + e.message + ')'); continue; } if (t == null) { unknown++; continue; } if (normT(t) !== normT(p.name)) bad.push('section ' + p.id + ' is called "' + t + '" in QMS but the sheet says "' + p.name + '"'); }
    if (unknown) log('  (QMS did not return the title of ' + unknown + ' section(s) - name check skipped for them)');
    return bad;
  }
  const qmsReadyOrThrow = async () => { const p = await bridge('ping', {}, 2500); if (!p.qmsReady) throw new Error(p.qms ? 'the QMS tab is open but has not loaded yet - wait for its table, then run again' : 'open https://qms.nagwa.com/sections in another tab (signed in) and keep it open, then run again'); };
  /** creates the sections that have a name but no id (grade / term / subject come from the session itself); an Arabic section is linked to the English one in the same position */
  async function createNewSections(cfg, lang, rows, noCreate) {
    const titles = cfg.newTitles, key = 'nsb:newsec:' + cfg.metasession + ':' + lang, L = lang === 'AR' ? 'Ar' : 'En';
    // QMS is contacted ONLY to create a section that does not exist yet - ids already in the sheet are trusted (no title checks)
    let saved = lsGet(key, null); if (!saved || JSON.stringify(saved.titles) !== JSON.stringify(titles)) saved = { titles, ids: [] };
    if (cfg.created.length) {
      if (JSON.stringify(saved.ids) === JSON.stringify(cfg.created)) log('  ✓ "New ' + L + ' Section ids {created by script}" matches what this tool made earlier');
      else if (!saved.ids.length && cfg.created.length === titles.length) {
        saved.ids = cfg.created.slice(); lsSet(key, saved); log('  ✓ "New ' + L + ' Section ids {created by script}" used (no call to QMS)');
      } else throw new Error('"New ' + L + ' Section ids {created by script}" has ids this tool did not create for these names (the tool made ' + (saved.ids.length || 0) + ', the row has ' + cfg.created.length + ') - clear that row, or put the ids in "New ' + L + ' Sections" if the sections already exist');
    }
    if (saved.ids.length < titles.length && noCreate) throw new Error('the new sections have no id yet and the "New Sections" step is not ticked - tick it (it creates them in QMS)');
    if (saved.ids.length < titles.length) {
      if (W.__nsbMaking) throw new Error('sections are already being created by another run on this page - wait for it'); W.__nsbMaking = true;
      try {
      await qmsReadyOrThrow();
      const s0 = await getSessionJson(cfg.metasession); let subjectId = s0.meta.adminSubjectId, term = s0.meta.term ? 't' + s0.meta.term : null;
      if ((!subjectId || !term) && cfg.temp) { const ref = await bridge('qms', { job: { type: 'getSection', sectionId: cfg.temp }, ms: 40000 }, 45000); subjectId = subjectId || ref.subjectId; term = term || ref.termCode; }
      if (!subjectId || !term) throw new Error('could not find the subject / term of the session (subject ' + subjectId + ', term ' + term + ')');
      let enIds = null;
      if (lang === 'AR') { // the English section in the same position is the original
        const enCfg = buildConfig(rows, 'EN'), readEn = () => { const enSaved = lsGet('nsb:newsec:' + enCfg.metasession + ':EN', null); const enNew = enCfg.newIdx.map(k => enCfg.created.length === enCfg.newIdx.length ? enCfg.created[enCfg.newIdx.indexOf(k)] : (enSaved && enSaved.ids[enCfg.newIdx.indexOf(k)])); return enCfg.sections.map((x, k) => /^NEW#/.test(x) ? enNew[enCfg.newIdx.indexOf(k)] : x); };
        enIds = readEn();
        for (let w = 0; S.parWait && cfg.newIdx.some(k => !enIds[k]) && w < 450; w++) { // running next to the EN tab: wait until it has created the English sections
          if (w % 15 === 0) log('  waiting for the EN tab to create the English sections (the Arabic ones are linked to them)...');
          await sleep(2000); if (S.aborted) throw new Error('STOPPED'); enIds = readEn();
        }
        if (cfg.newIdx.some(k => !enIds[k])) throw new Error('the English section(s) in the same position do not exist yet - run EN first (or Both)');
      }
      for (let n = saved.ids.length; n < titles.length; n++) {
        const k = cfg.newIdx[n], orig = enIds ? enIds[k] : null;
        log('  creating section ' + (k + 1) + ' in QMS: "' + titles[n] + '"' + (orig ? ' (translation of ' + orig + ')' : ''));
        const r = await bridge('qms', { job: { type: 'createSection', payload: { subjectId, termCode: term, title: titles[n], lang, isOriginal: !orig, originalId: orig } }, ms: 60000 }, 65000);
        saved.ids.push(r.sectionId); lsSet(key, saved); log('  ✓ ' + titles[n] + ' → ' + r.sectionId + (r.reused ? '  (already created ' + r.ageMin + ' min ago - reused, NOT created again)' : ''));
      }
      } finally { W.__nsbMaking = false; }
    } else log('  ✓ the sections created in an earlier run are used: ' + saved.ids.join(', '));
    cfg.sections = cfg.sections.map(x => { const m = /^NEW#(\d+)$/.exec(x); return m ? saved.ids[cfg.newIdx.indexOf(+m[1] - 1)] : x; });
    cfg.recap.forEach(r => { const m = /^NEW#(\d+)$/.exec(r.section); if (m) r.section = saved.ids[cfg.newIdx.indexOf(+m[1] - 1)]; });
    if (!cfg.created.length || JSON.stringify(saved.ids) !== JSON.stringify(cfg.created)) { // the tool cannot write to the sheet: print the ids to paste
      const txt = saved.ids.join('\n'); log('  ⚠ paste these ids into the sheet, row "New ' + L + ' Section ids {created by script}" (one per line), so the next run knows them:'); log(txt); logCopy('Copy ' + L + ' section ids', txt);
    }
  }
  /** the Layout step: all new slides on one screen, each as a grid (rows of 1-4 columns, one element per cell). Resolves { jobKey -> layout } */
  async function layoutStep(jobs, lang, deckId) {
    const AR = lang === 'AR', store = lsGet('nsb:layouts:' + deckId, {}), L = {}, P = {};
    jobs.forEach(j => {
      const n = j.sl.n, cnt = j.sl.blocks.length; let p = NS_DECK.proposeLayout(j.sl.blocks);
      const prev = store[n - 1]; // the AR slide of a pair copies the layout of the EN slide just before it (same shape of rows / columns)
      if (AR && prev && NS_DECK.validLayout(prev, cnt)) p = NS_DECK.clone(prev);
      P[j.key] = p; L[j.key] = NS_DECK.validLayout(store[n], cnt) ? NS_DECK.clone(store[n]) : NS_DECK.clone(p);
    });
    if (jobs.every(j => NS_DECK.isColumnLayout(L[j.key]))) { log('layout: every new slide is a single column - nothing to choose'); return L; }
    log('layout: choose how the elements of ' + jobs.length + ' new slide(s) are arranged (the screen is open on the page)');
    return await new Promise((resolve, reject) => {
      const host = document.createElement('div'); host.style.cssText = 'all:initial;position:fixed;inset:0;z-index:2147483646';
      const sh = host.attachShadow({ mode: 'open' });
      sh.innerHTML = `<style>
*{box-sizing:border-box}.ov{position:absolute;inset:0;background:rgba(15,23,42,.55);display:grid;place-items:center;font:13px/1.45 system-ui,-apple-system,'Segoe UI',Tahoma,sans-serif;color:#1f2937}
.dlg{width:min(620px,94vw);max-height:92vh;display:flex;flex-direction:column;background:#fff;border-radius:16px;box-shadow:0 24px 70px rgba(15,23,42,.45);overflow:hidden}
.hd{cursor:move;user-select:none;padding:14px 18px;background:linear-gradient(135deg,#4f46e5,#7c3aed 60%,#db2777);color:#fff}.hd b{font-size:15px}.hd div{font-size:12px;opacity:.9;margin-top:2px}
.bd{padding:14px 18px;overflow:auto;display:flex;flex-direction:column;gap:14px;background:#f8fafc}
.sl{background:#fff;border:1px solid #e2e8f0;border-radius:12px;padding:10px 12px}.sl h4{margin:0 0 8px;font-size:12px;color:#475569;display:flex;gap:8px;align-items:center}.sl h4 i{font-style:normal;background:#eef2ff;color:#4338ca;border-radius:999px;padding:1px 8px;font-size:11px}
.row{display:flex;gap:6px;align-items:stretch;margin-bottom:6px}.ctl{display:flex;flex-direction:column;gap:2px;width:66px;flex:none}
.ctl button,.ctl select{font:11px system-ui;border:1px solid #cbd5e1;background:#fff;border-radius:6px;padding:1px 3px;cursor:pointer;height:20px}
.cells{flex:1;display:flex;gap:6px;min-width:0}.cell{flex:1;min-width:0;min-height:44px;border:1.5px dashed #cbd5e1;border-radius:8px;padding:4px;display:flex;align-items:center;background:#f8fafc}
.cell.over{border-color:#6366f1;background:#eef2ff}.cell.empty::before{content:'drop here';color:#94a3b8;font-size:11px;margin:auto}
.chip{flex:1;min-width:0;cursor:grab;background:#fff;border:1px solid #c7d2fe;border-left:4px solid #6366f1;border-radius:7px;padding:5px 8px;font-size:12px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;unicode-bidi:plaintext;box-shadow:0 1px 2px rgba(0,0,0,.06)}
.chip.table{border-left-color:#0ea5e9}.chip.equation{border-left-color:#a855f7}.chip.image{border-left-color:#f59e0b}
.add{font:12px system-ui;border:1px dashed #94a3b8;background:#fff;border-radius:8px;padding:3px 10px;cursor:pointer;color:#475569}
.ft{display:flex;gap:8px;justify-content:flex-end;align-items:center;padding:12px 18px;border-top:1px solid #e2e8f0;background:#fff}.ft span{flex:1;color:#64748b;font-size:12px}
.b{font:600 13px system-ui;border:0;border-radius:10px;padding:9px 16px;cursor:pointer}.b.p{background:#4f46e5;color:#fff}.b.s{background:#eef2ff;color:#4338ca}.b.c{background:#f1f5f9;color:#475569}
</style><div class="ov"><div class="dlg"><div class="hd"><b>Slide layouts</b><div>Drag an element into a cell (drag this header to move the window). Rows go top to bottom; a row can have 1 to 4 columns. ${AR ? 'Arabic slides: the first column is on the RIGHT.' : 'The first column is on the LEFT.'} The script proposed these from the positions on your slides.</div></div><div class="bd"></div><div class="ft"><span></span><button class="b c" id="cancel">Cancel run</button><button class="b s" id="acc">Accept all proposals</button><button class="b p" id="go">Build all</button></div></div></div>`;
      const bd = sh.querySelector('.bd'); let drag = null;
      { const dlg = sh.querySelector('.dlg'), hd = sh.querySelector('.hd'); let ox = 0, oy = 0, sx = 0, sy = 0, on = false;
        hd.addEventListener('mousedown', e => { on = true; sx = e.clientX - ox; sy = e.clientY - oy; e.preventDefault(); });
        window.addEventListener('mousemove', e => { if (!on) return; ox = e.clientX - sx; oy = e.clientY - sy; dlg.style.transform = 'translate(' + ox + 'px,' + oy + 'px)'; });
        window.addEventListener('mouseup', () => { on = false; }); }
      const save = j => { store[j.sl.n] = NS_DECK.clone(L[j.key]); lsSet('nsb:layouts:' + deckId, store); };
      const tidy = j => { L[j.key].rows = L[j.key].rows.filter(r => r.cells.some(c => c != null)); if (!L[j.key].rows.length) L[j.key] = NS_DECK.singleColumn(j.sl.blocks.length); };
      const el = (tag, cls, txt) => { const e = document.createElement(tag); if (cls) e.className = cls; if (txt != null) e.textContent = txt; return e; };
      const card = j => {
        const c = el('div', 'sl'), lay = L[j.key], rerender = () => { const n = card(j); c.replaceWith(n); save(j); };
        const h = el('h4'); h.append(el('span', null, 'Slide ' + j.sl.n + ' · ' + j.title), el('i', null, j.sl.blocks.length + ' element' + (j.sl.blocks.length === 1 ? '' : 's'))); c.append(h);
        lay.rows.forEach((r, ri) => {
          const row = el('div', 'row'), ctl = el('div', 'ctl'), cells = el('div', 'cells'); if (AR) cells.style.direction = 'rtl';
          const sel = el('select'); [1, 2, 3, 4].forEach(k => { const o = el('option', null, k + (k === 1 ? ' col' : ' cols')); o.value = k; if (k === r.cols) o.selected = true; sel.append(o); });
          sel.onchange = () => { const k = +sel.value; if (k < r.cols) { const extra = r.cells.slice(k).filter(x => x != null); r.cells = r.cells.slice(0, k); lay.rows.splice(ri + 1, 0, ...extra.map(x => ({ cols: 1, cells: [x] }))); } else while (r.cells.length < k) r.cells.push(null); r.cols = k; rerender(); };
          const up = el('button', null, '↑'), dn = el('button', null, '↓'); up.disabled = ri === 0; dn.disabled = ri === lay.rows.length - 1;
          up.onclick = () => { [lay.rows[ri - 1], lay.rows[ri]] = [lay.rows[ri], lay.rows[ri - 1]]; rerender(); }; dn.onclick = () => { [lay.rows[ri + 1], lay.rows[ri]] = [lay.rows[ri], lay.rows[ri + 1]]; rerender(); };
          const mv = el('div'); mv.style.cssText = 'display:flex;gap:2px'; mv.append(up, dn); ctl.append(sel, mv);
          r.cells.forEach((bi, ci) => {
            const cell = el('div', 'cell' + (bi == null ? ' empty' : ''));
            if (bi != null) { const b = j.sl.blocks[bi], chip = el('div', 'chip ' + b.type, NS_DECK.blockLabel(b)); chip.title = NS_DECK.blockLabel(b); chip.draggable = true; chip.ondragstart = e => { drag = { ri, ci }; e.dataTransfer.setData('text/plain', 'x'); e.dataTransfer.effectAllowed = 'move'; }; cell.append(chip); }
            cell.ondragover = e => { if (drag) { e.preventDefault(); cell.classList.add('over'); } }; cell.ondragleave = () => cell.classList.remove('over');
            cell.ondrop = e => { e.preventDefault(); if (!drag) return; const s = lay.rows[drag.ri], t = r; const tmp = s.cells[drag.ci]; s.cells[drag.ci] = t.cells[ci]; t.cells[ci] = tmp; drag = null; rerender(); };
            cells.append(cell);
          });
          row.append(ctl, cells); c.append(row);
        });
        const add = el('button', 'add', '+ row'); add.onclick = () => { lay.rows.push({ cols: 1, cells: [null] }); rerender(); }; c.append(add);
        return c;
      };
      jobs.forEach(j => bd.append(card(j)));
      const done = (fn) => { host.remove(); fn(); };
      sh.querySelector('#go').onclick = () => done(() => { jobs.forEach(j => { tidy(j); save(j); }); resolve(L); });
      sh.querySelector('#acc').onclick = () => done(() => { jobs.forEach(j => { L[j.key] = NS_DECK.clone(P[j.key]); save(j); }); resolve(L); });
      sh.querySelector('#cancel').onclick = () => done(() => { S.aborted = true; reject(new Error('STOPPED')); });
      document.body.appendChild(host);
    });
  }

  /** builds every deck slide through the tool's own requests (compile, then save) and adds it to its section */
  async function addDeckSlides(cfg, plan, lang, opts) {
    const S0 = await getSessionJson(cfg.metasession), meta = S0.meta;
    const key = 'nsb:newslides:' + cfg.metasession, done = lsGet(key, {});
    const have = new Set((S0.items || []).filter(i => i.kind === 'slide').map(i => i.slideId));
    const jobs = [];
    const titleOf = id => { const o = (S0.sections || []).find(x => String(x.sectionId) === String(id)); return (o && o.title) || ''; };
    plan.sections.forEach(sec => { const sid = sec.recap ? '__recap__' : cfg.sections[sec.idx - 1]; if (!sid) return; const stitle = sec.recap ? (lang === 'AR' ? 'ملخص' : 'Recap') : (sec.title || titleOf(sid) || cfg.secNames[sec.idx - 1] || ('Section ' + sec.idx)); sec.slides.forEach(sl => jobs.push({ sid, title: stitle, sl, key: sid + '|' + sl.n })); });
    const todo = jobs.filter(j => !(done[j.key] && have.has(done[j.key])));
    log('deck slides: ' + jobs.length + ' in total, ' + (jobs.length - todo.length) + ' already in the session, ' + todo.length + ' to create (about 50 s each)');
    if (!todo.length) return 0;
    const lays = await layoutStep(todo, lang, deckIdOf(deckLink(opts)) || 'deck');
    let n = 0; ui.progress(0, todo.length, 'New slides');
    const base = { sessionId: cfg.metasession, sourceSessionId: cfg.metasession, assets: [], slideTitle: 'Instructional item', slideType: 'instructional', inRecapZone: false, editorKind: 'widget' };
    const mk = (j, blocks, slideId, save) => { const b = Object.assign({}, base, { slideId: slideId || null, sourceSlideId: slideId || null, widgetCanvas: NS_DECK.slideCanvas(blocks, lays[j.key], lang === 'AR'), tex: NS_DECK.slideTex(meta, cfg.metasession, j.title, blocks, lays[j.key]), sectionId: j.sid }); if (j.sid === '__recap__') Object.assign(b, { sectionId: null, inRecapZone: true, preFinalKind: 'recap', destinationKind: 'session_recap' }); if (save) b.addToSession = true; else b.previewOnly = false; return b; };
    const hx = t => String(t == null ? '' : t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\n/g, ' ');
    // tables and images (as Image Placeholder widgets: the link goes into "Image link") are built by request
    const one = async j => {
      const blocks = j.sl.blocks;
      for (let attempt = 1; attempt <= 3; attempt++) {
        if (S.aborted) throw new Error('STOPPED');
        try {
          log('  … building deck slide ' + j.sl.n + ' (' + j.title + ')' + (attempt > 1 ? ' - attempt ' + attempt : ''));
          const c = await apiJson('new-session/slide-widget/compile', mk(j, blocks, null, false));
          if (!c.j.ok) throw new Error('compile ' + c.st + ' ' + (c.j.error || c.t.slice(0, 120)));
          const sv = await apiJson('new-session/slide-widget/save', mk(j, blocks, c.j.slideId, true));
          if (!sv.j.ok) throw new Error('save ' + sv.st + ' ' + (sv.j.error || sv.t.slice(0, 120)));
          done[j.key] = c.j.slideId; lsSet(key, done); n++; ui.progress(n, todo.length, 'New slides'); log('  ✓ deck slide ' + j.sl.n + ' → "' + j.title + '" (' + c.j.slideId + ')'); return;
        } catch (e) {
          // a timeout / error on save may still have worked: look at the server before trying again
          const cur = await getSessionJson(cfg.metasession).catch(() => null);
          if (done[j.key] && cur && (cur.items || []).some(i => i.slideId === done[j.key])) return;
          if (S.aborted || e.message === 'STOPPED') throw new Error('STOPPED');
          log('  ⚠ deck slide ' + j.sl.n + ': ' + (e.name === 'AbortError' ? 'timed out' : e.message) + (attempt < 3 ? ' - trying again in 20 s' : ''));
          if (attempt === 3) throw new Error('could not create deck slide ' + j.sl.n + ' ("' + j.title + '") - run again to continue, the finished ones are kept');
          await sleep(20000);
        }
      }
    };
    // one at a time: the server answers 502 (gateway timeout) when it gets two at once
    const q = [...todo]; const worker = async () => { while (q.length) { const j = q.shift(); try { await one(j); } catch (e) { q.length = 0; throw e; } } };
    await worker();
    try { await placeDeckSlides(cfg, jobs, done); } catch (e) { if (e.message === 'STOPPED') throw e; log('  ⚠ could not place the slides by after_slide: ' + e.message + ' (they stay at the end of their section)'); }
    return n;
  }
  /** slide id behind after = { kind:'n', n } (n-th slide of the session, new or old, lesson sections only) or { kind:'sn', sec, n } (n-th slide of section sec) in the session JSON */
  function slideAnchor(S1, a) {
    const items = S1.items || [];
    if (a.kind === 'n') { const l = items.filter(i => i.kind === 'slide' && i.sectionId); return l[a.n - 1] ? l[a.n - 1].slideId : null; }
    const sid = ((S1.sections || [])[a.sec - 1] || {}).sectionId; if (!sid) return null;
    const l = items.filter(i => i.kind === 'slide' && String(i.sectionId) === String(sid)); return l[a.n - 1] ? l[a.n - 1].slideId : null;
  }
  const nqFirst = () => { try { return localStorage.getItem('nsb:nqfirst') !== '0'; } catch (e) { return true; } };
  const hash32 = str => { let h = 5381; for (let i = 0; i < str.length; i++) h = ((h << 5) + h + str.charCodeAt(i)) | 0; return String(h >>> 0); };
  const nonSlides = S => (S.items || []).filter(i => i.kind !== 'slide').length;
  /** opens the tool's "Add question" dialog at a gap, pastes the markup (several questions = separated by ---), clicks "Add to session" */
  async function addQuestionsAt(gap, markup, n) {
    const g = await waitFor(() => tid('add-question-gap-' + gap), 20000, 'the add-question gap (' + gap + ')'); g.scrollIntoView({ block: 'center' }); await sleep(300);
    g.querySelector('button').click();
    const ifr = await waitFor(() => tid('add-question-editor'), 20000, 'the Add questions dialog');
    const ed = await waitFor(() => { try { const d = ifr.contentDocument, w = ifr.contentWindow, e = d && d.getElementById('questionInput-editor'); return e && w.DataTransfer && w.ClipboardEvent ? { d, w, e } : null; } catch (x) { return null; } }, 20000, 'the question editor');
    const root = () => { const b = tid('add-question-submit'); return b && (b.closest('.add-question') || b.parentElement); };
    const giveUp = async why => { try { const c = tid('add-question-cancel'); if (c) c.click(); await sleep(500); const d = $$('button').find(b => /^discard$/i.test(txt(b))); if (d) d.click(); await sleep(500); } catch (e) {} throw new Error(why); };
    { const rs = tid('add-question-role'); if (rs && rs.value !== 'example') { rs.value = 'example'; rs.dispatchEvent(new Event('change', { bubbles: true })); } } // default role Example (a "role:" line above a question overrides it)
    await sleep(600);
    const dt = new ed.w.DataTransfer(); dt.setData('text/plain', markup); ed.e.focus(); ed.d.execCommand('selectAll'); ed.e.dispatchEvent(new ed.w.ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
    await sleep(1800);
    let info = txt(root()); const err = /(\d+)\s+with errors?/i.exec(info), cnt = /(\d+)\s+questions?\b/i.exec(info);
    if (err && +err[1] > 0) await giveUp('the tool found ' + err[1] + ' error(s) in the question markup (open "Add question" on that spot to see them): ' + markup.split('\n').slice(0, 3).join(' / ').slice(0, 120));
    if (cnt && +cnt[1] !== n) log('  ⚠ the tool counted ' + cnt[1] + ' question(s), the deck has ' + n);
    const sub = tid('add-question-submit'); try { await waitFor(() => !sub.disabled, 10000, 'the Add to session button'); } catch (e) { await giveUp('the "Add to session" button stays disabled for: ' + markup.split('\n')[0]); }
    sub.click();
    await waitFor(() => !tid('add-question-submit'), 120000, 'the dialog to close after "Add to session"');
    await sleep(800); await waitSaved();
  }
  /** "New Questions": jobs = [{ sid (new section id or null), idx (its number, for the log), q: { n, markup, after } }]; every group of jobs at the same place is added with ONE "Add question" dialog */
  async function addQuestionJobs(cfg, jobs, lang) {
    await openTab('Build Session'); await sleep(800); await waitSaved();
    const S1 = await getSessionJson(cfg.metasession), items = S1.items || [], first = nqFirst();
    const gapOf = it => [it.slideId, it.questionId, it.itemId, it.id].filter(Boolean).map(x => 'after-' + x).find(g => tid('add-question-gap-' + g));
    const groupsQ = new Map();
    for (const j of jobs) {
      const a = j.q.after || { kind: 'end' }; let gap = null, how = '', sid = j.sid;
      // right after the slide (before the questions already there) or after those questions
      const gapAfter = idx => { let k = idx; if (!first) while (items[k + 1] && items[k + 1].kind !== 'slide' && items[k + 1].sectionId === items[idx].sectionId) k++; return gapOf(items[k]) || gapOf(items[idx]); };
      if (a.kind === 'start') {
        const inSec = items.filter(i => i.sectionId === sid); const lead = []; for (const it of inSec) { if (it.kind === 'slide') break; lead.push(it); }
        gap = !first && lead.length ? gapOf(lead[lead.length - 1]) : 'start-' + sid; how = 'start of section ' + j.idx;
      } else if (a.kind === 'n' || a.kind === 'sn') {
        const aid = slideAnchor(S1, a), ai = aid ? items.findIndex(i => i.kind === 'slide' && i.slideId === aid) : -1, g0 = ai >= 0 ? gapAfter(ai) : null;
        if (g0) { gap = g0; sid = items[ai].sectionId || sid; how = 'after ' + NS_DECK.afterLabel(a); }
        else if (!sid) { log('  ⚠ question ' + j.q.n + ': there is no ' + NS_DECK.afterLabel(a) + ' in the session - skipped'); continue; }
        else log('  ⚠ question ' + j.q.n + ': there is no ' + NS_DECK.afterLabel(a) + ' in the session - it goes to the end of section ' + j.idx);
      } else if (a.kind === 'slide') { log('  ⚠ question ' + j.q.n + ': the old-slide form is not used for questions - skipped'); continue; }
      if (!gap) { const inSec = items.filter(i => i.sectionId === sid); for (let k = inSec.length - 1; k >= 0 && !gap; k--) gap = gapOf(inSec[k]); how = how || 'end of section ' + j.idx; if (!gap) { gap = 'start-' + sid; how = 'section ' + j.idx + ' (empty)'; } }
      const G = groupsQ.get(gap) || { gap, how, marks: [], ns: [] }; G.marks.push(j.q.markup); G.ns.push(j.q.n); groupsQ.set(gap, G);
    }
    if (!groupsQ.size) return 0;
    const key = 'nsb:newq:' + cfg.metasession + ':' + lang, done = lsGet(key, {}); let added = 0, k = 0;
    ui.progress(0, groupsQ.size, 'New questions');
    for (const G of groupsQ.values()) {
      const markup = G.marks.join('\n\n---\n\n'), n = G.marks.reduce((t, m) => t + (m.split(/^\s*---\s*$/m).length), 0), h = hash32(G.gap + '|' + markup);
      const cur = nonSlides(await getSessionJson(cfg.metasession));
      if (done[h] !== undefined && cur >= done[h]) { log('  ✓ question(s) ' + G.ns.join(',') + ' (' + G.how + '): already added - skipped'); ui.progress(++k, groupsQ.size, 'New questions'); continue; }
      log('  question(s) ' + G.ns.join(',') + ' → ' + n + ' question(s) ' + G.how);
      await addQuestionsAt(G.gap, markup, n);
      const after = nonSlides(await getSessionJson(cfg.metasession));
      if (after - cur < n) log('    ⚠ the session has ' + (after - cur) + ' new question item(s), expected ' + n + ' - check this spot'); else { added += n; done[h] = after; lsSet(key, done); log('    ✓ added'); }
      ui.progress(++k, groupsQ.size, 'New questions');
    }
    log('new questions: ' + added + ' added (they are temporary questions in the session - send them to QMS from the tool when ready)');
    return added;
  }
  /** questions from the deck slides tagged {question} */
  async function addDeckQuestions(cfg, plan, lang) {
    const jobs = [];
    plan.sections.forEach(sec => {
      const qs = sec.questions || []; if (!qs.length) return;
      const sid = sec.recap ? null : cfg.sections[sec.idx - 1]; if (!sid) { log('  ⚠ ' + qs.length + ' question slide(s) in ' + (sec.recap ? 'Recap' : 'section ' + sec.idx) + ' skipped (' + (sec.recap ? 'questions are not placed in Recap' : 'that section is not in the sheet') + ')'); return; }
      qs.forEach(q => jobs.push({ sid, q, idx: sec.idx }));
    });
    if (!jobs.length) { log('new questions: no {question} slides in the deck for ' + lang); return 0; }
    log('new questions: ' + jobs.length + ' question slide(s) in the deck');
    return addQuestionJobs(cfg, jobs, lang);
  }
  /** questions from the uploaded questions file */
  async function addFileQuestions(cfg, lang) {
    const f = qFileGet(); if (!f) throw new Error('"New Questions" is set to File but no questions file is uploaded (press "File…" in the panel)');
    const r = NS_DECK.fileQuestions(f.text, lang.toLowerCase());
    r.warnings.forEach(w => log('  ⚠ ' + w)); if (r.errors.length) { r.errors.forEach(e => log('  ✗ ' + e)); throw new Error('the questions file has ' + r.errors.length + ' problem(s) - fix it and upload again'); }
    const jobs = []; let bad = 0;
    for (const g of r.groups) {
      let sid = null; if (g.after.kind === 'start' || g.after.kind === 'end') { sid = cfg.sections[g.after.sec - 1]; if (!sid) { log('  ✗ after_slide: ' + g.spec + ' - the sheet has no new section ' + g.after.sec); bad++; continue; } }
      g.items.forEach(it => jobs.push({ sid, idx: g.after.sec || '', q: { n: it.n, markup: it.markup, after: g.after } }));
    }
    if (bad) throw new Error('some after_slide values point to a section that is not in the sheet');
    if (!jobs.length) { log('new questions: the file has no questions for ' + lang); return 0; }
    log('new questions: ' + jobs.length + ' question(s) from ' + f.name);
    return addQuestionJobs(cfg, jobs, lang);
  }
  /** after_slide: moves the deck slides that ask for a place (0 = start of the section, x(I{n}) / x(R{n}) = right after that slide taken from old session x) by saving the session order */
  async function placeDeckSlides(cfg, jobs, done) {
    const wanted = jobs.filter(j => j.sl.after && j.sl.after.kind !== 'end' && done[j.key]); if (!wanted.length) return 0;
    log('after_slide: placing ' + wanted.length + ' slide(s)');
    const anchors = {};
    for (const a of [...new Set(wanted.filter(j => j.sl.after.kind === 'slide').map(j => j.sl.after.x + '|' + j.sl.after.k + j.sl.after.n))]) {
      const [x, kn] = a.split('|'), old = cfg.oldMeta[+x - 1];
      if (!old) { log('  ⚠ after_slide ' + x + '(' + kn + '): there is no old metasession #' + x); continue; }
      try { await openSource(old); await waitFor(() => groups().length, 20000, 'source groups'); const r = resolveCards(kn[0] === 'R' ? { R: [+kn.slice(1)] } : { I: [+kn.slice(1)] }); if (r.picks[0]) anchors[a] = r.picks[0].id; else log('  ⚠ after_slide ' + x + '(' + kn[0] + '{' + kn.slice(1) + '}): that slide does not exist in ' + old); }
      catch (e) { if (e.message === 'STOPPED') throw e; log('  ⚠ after_slide ' + x + '(' + kn + '): ' + e.message); }
    }
    await waitSaved();
    const S1 = await getSessionJson(cfg.metasession), items = (S1.items || []).slice(), refs = S1.slideRefs || {}, last = {}; let moved = 0;
    const before = items.map(i => i.slideId).join(), anchN = {}; // slide numbers are read from the order the session has NOW (before anything is moved)
    wanted.forEach(j => { const a = j.sl.after; if (a.kind === 'n' || a.kind === 'sn') anchN[j.key] = slideAnchor(S1, a); });
    for (const j of wanted) {
      const id = done[j.key], from = items.findIndex(i => i.kind === 'slide' && i.slideId === id); if (from < 0) { log('  ⚠ slide ' + id + ' is not in the session'); continue; }
      const a = j.sl.after, ak = a.kind === 'start' ? 'start|' + j.sid : a.kind === 'n' ? 'n' + a.n : a.kind === 'sn' ? 's' + a.sec + '.' + a.n : a.x + '|' + a.k + a.n;
      const [it] = items.splice(from, 1); let at = -1;
      if (last[ak]) { const li = items.findIndex(i => i.kind === 'slide' && i.slideId === last[ak]); if (li >= 0) at = li + 1; }
      else if (a.kind === 'start') { const f = items.findIndex(i => i.sectionId === j.sid); at = f < 0 ? -1 : f; }
      else if (a.kind === 'n' || a.kind === 'sn') { const aid = anchN[j.key], ai = aid && aid !== id ? items.findIndex(i => i.kind === 'slide' && i.slideId === aid) : -1;
        if (ai < 0) log('  ⚠ there is no ' + NS_DECK.afterLabel(a) + ' in the session - slide ' + j.sl.n + ' stays at the end'); else if (items[ai].sectionId !== j.sid) log('  ⚠ ' + NS_DECK.afterLabel(a) + ' is in another section - slide ' + j.sl.n + ' stays at the end of its own'); else at = ai + 1; }
      else { const src = anchors[ak], old = cfg.oldMeta[a.x - 1]; const ai = src ? items.findIndex(i => i.kind === 'slide' && (refs[i.slideId] || {}).sourceSlideId === src && (refs[i.slideId] || {}).sourceSessionId === old) : -1;
        if (ai < 0) log('  ⚠ the slide ' + a.x + '(' + a.k + '{' + a.n + '}) is not in the session - slide ' + j.sl.n + ' stays at the end'); else if (items[ai].sectionId !== j.sid) log('  ⚠ the slide ' + a.x + '(' + a.k + '{' + a.n + '}) is in another section - slide ' + j.sl.n + ' stays at the end of its own'); else at = ai + 1; }
      if (at < 0) { items.splice(from, 0, it); continue; }
      items.splice(at, 0, it); last[ak] = id; moved++;
    }
    if (items.map(i => i.slideId).join() === before) { log('  ✓ already in place'); return 0; }
    S1.items = items;
    const r = await apiJson('new-session/save', { sessionId: cfg.metasession, session: S1 });
    if (r.st !== 200 || (r.j && r.j.ok === false)) throw new Error('save failed (HTTP ' + r.st + ') ' + ((r.j && (r.j.error || (r.j.detail && r.j.detail.userMessage))) || r.t.slice(0, 120)));
    log('  ✓ ' + moved + ' slide(s) placed');
    return moved;
  }

  // ---------- main ----------
  const saveResume = o => { try { sessionStorage.setItem('nsb:resume', JSON.stringify(Object.assign({ t: Date.now(), q: S.qctx || null }, o))); } catch (e) {} };
  // ---------- Export (Export button -> dialog: Start Export / Export and Send to Drive -> Download PDF) ----------
  const tid = id => document.querySelector('[data-testid="' + id + '"]');
  const expDlg = () => tid('export-preflight-dialog');
  /** o = { pdf, drive }. Opens the Export dialog of the open session, starts the export (the "Drive" button when o.drive), waits for it, downloads the PDF when o.pdf, closes the dialog. Never clicks a Google consent screen. */
  async function exportSession(o) {
    await openTab('Build Session'); await sleep(600); await waitSaved();
    if (!expDlg()) {
      const b = await waitFor(() => tid('export-session-button'), 20000, 'Export button');
      if (b.disabled) throw new Error('the Export button is disabled' + (b.title ? ' (' + b.title + ')' : ''));
      b.scrollIntoView({ block: 'center' }); await sleep(200); b.click(); await waitFor(expDlg, 20000, 'Export dialog'); await sleep(1200);
    }
    const dlgTxt = () => expDlg() ? txt(expDlg()) : '';
    const problemText = () => { const e = ['export-preflight-blockers', 'export-preflight-problems', 'export-preflight-error-details'].map(tid).filter(Boolean).map(txt).join(' | '); return (e || dlgTxt()).slice(0, 300); };
    try {
      // 1) wait for the readiness check: Start button (not exported yet) or the download buttons (already exported)
      const t0 = Date.now(); let st = '';
      while (!st) {
        if (!expDlg()) throw new Error('the Export dialog closed by itself');
        if (tid('export-preflight-start') || tid('export-preflight-start-drive')) st = 'start';
        else if (tid('export-preflight-download') || tid('export-preflight-download-pdf')) st = 'done';
        else if (tid('export-preflight-retry') || tid('export-preflight-retry-confirm')) throw new Error('Export is not possible: ' + problemText());
        else if (Date.now() - t0 > 240000) throw new Error('the Export dialog is not ready after 4 minutes: ' + problemText());
        else await sleep(1500);
      }
      if (st === 'start') {
        const sb = o.drive ? tid('export-preflight-start-drive') : tid('export-preflight-start');
        if (!sb) throw new Error('"Export and Send to Drive" is not shown (Drive is not set up in the tool) - untick "Export + Drive" or use "Export PDF"');
        if (sb.disabled) throw new Error('the Export start button is disabled: ' + problemText());
        log('  Export: pressing "' + txt(sb) + '"'); sb.click(); await sleep(2000);
        // 2) wait for the export to finish (download buttons appear) or fail
        const t1 = Date.now();
        for (;;) {
          if (tid('export-preflight-download') || tid('export-preflight-download-pdf')) break;
          if (!expDlg()) throw new Error('the Export dialog closed before the export finished');
          if (tid('export-preflight-retry')) throw new Error('Export failed: ' + problemText());
          if (Date.now() - t1 > 30 * 60 * 1000) throw new Error('the export did not finish in 30 minutes');
          await sleep(2500);
        }
        log('  ✓ export finished');
        if (o.drive) {
          // with the Drive button the tool sends the files itself right after the export; wait for its answer
          const t2 = Date.now(); let said = false;
          for (;;) {
            const d = dlgTxt();
            if (/already exist|conflict|replace/i.test(d) && /drive/i.test(d)) throw new Error('Drive already has files with these names - decide in the Export dialog (the script does not overwrite): ' + d.slice(-200));
            if (/(sending to drive failed|authorization expired|could not (send|upload)|drive.{0,20}(error|failed))/i.test(d)) throw new Error('Send to Drive failed: ' + d.slice(-200));
            if ($$('a', expDlg()).some(a => /drive\.google\.com/.test(a.href)) || /(sent to drive|saved to drive|delivered to drive|uploaded to drive|files? (is|are) in (your )?drive)/i.test(d)) break;
            if (Date.now() - t2 > 8000 && !said) { said = true; log('  waiting for Drive... (if Google asks to approve access, approve it yourself in the popup)'); }
            if (Date.now() - t2 > 15 * 60 * 1000) throw new Error('Drive did not confirm after 15 minutes - check the Export dialog');
            await sleep(2500);
          }
          log('  ✓ sent to Drive');
        }
      } else {
        log('  already exported (the tool still holds the result) - not exporting again');
        if (o.drive) {
          const sd = tid('export-preflight-send-drive'); if (!sd) throw new Error('"Send to Drive" is not shown (Drive is not set up in the tool)');
          log('  Export: pressing "' + txt(sd) + '"'); sd.click();
          const t2 = Date.now();
          for (;;) { const d = dlgTxt(); if (/(sending to drive failed|authorization expired)/i.test(d)) throw new Error('Send to Drive failed: ' + d.slice(-200)); if ($$('a', expDlg()).some(a => /drive\.google\.com/.test(a.href)) || /(sent to drive|saved to drive|delivered to drive|uploaded to drive)/i.test(d)) break; if (Date.now() - t2 > 15 * 60 * 1000) throw new Error('Drive did not confirm after 15 minutes'); await sleep(2500); }
          log('  ✓ sent to Drive');
        }
      }
      if (o.pdf) {
        const pb = await waitFor(() => tid('export-preflight-download-pdf'), 120000, 'the "Download PDF" button');
        log('  Export: pressing "' + txt(pb) + '"'); pb.click(); await sleep(4000);
        log('  ✓ PDF download started (see the browser downloads)');
      }
    } finally {
      const c = tid('export-preflight-close') || tid('export-preflight-dismiss'); if (c) { c.click(); await sleep(600); }
    }
  }

  async function runLang(rows, lang, opts = {}) {
    if (!opts.deck) { try { opts.deck = buildConfig(rows, lang).deck || ''; } catch (e) {} }
    const stepsNow = opts.steps || STEPS.map(x => x[0]).filter(k => !EXPORT_STEPS.includes(k)), needDeck = stepsNow.includes('newslides') || (stepsNow.includes('newquestions') && nqSource() === 'slides');
    const wantDeck = needDeck && !!deckLink(opts);
    if (needDeck && !wantDeck) log('new slides / new questions: no "Google Slides Link" row in the sheet - nothing from the deck');
    // the deck downloads in the background while the session is opened first (the only thing read from the sheet up front is the session id)
    const deckP = wantDeck ? loadDeckPlan(deckLink(opts), lang) : null; if (deckP) deckP.catch(() => {});
    let sessionReady = false;
    if (!opts.dry) {
      const id0 = (() => { try { return buildConfig(rows, lang).metasession; } catch (e) { return null; } })();
      if (id0 && /^\d{12}$/.test(id0)) {
        try {
          ui.stage('session'); log('session ' + id0 + ' (' + lang + ')');
          if (await currentSessionIs(id0)) log('✓ session is already open'); else { log('session is not open - opening it...'); await openSession(id0); log('  ✓ session opened'); }
          sessionReady = true;
        } catch (e) { if (e.message === 'STOPPED') throw e; log('  ⚠ could not open it up front (' + e.message + ') - the normal check follows'); }
      }
    }
    const deckPlan = deckP ? await deckP : null;
    const cfg = buildConfig(rows, lang, deckPlan ? { placeholders: deckPlan.count } : null);
    if (cfg.fromDeck) { // sections without an id are created in QMS: name from the sheet ("New .. Section Names", same position) or, if missing, the deck {section} title
      cfg.newTitles = cfg.newIdx.map(k => { const sec = deckPlan && deckPlan.sections.find(x => x.idx === k + 1), t = cfg.secNames[k] || (sec && sec.title) || ''; if (!t) cfg.errors.push('section ' + (k + 1) + ' has no id and no name - write its id in "New ' + (lang === 'AR' ? 'Ar' : 'En') + ' Sections" or its name in "New ' + (lang === 'AR' ? 'Ar' : 'En') + ' Section Names"'); return t; });
    }
    if (deckPlan && !cfg.fromDeck && cfg.sections.length < deckPlan.count) cfg.errors.push('the deck uses section ' + deckPlan.count + ' but the sheet lists only ' + cfg.sections.length + ' new section id(s)');
    log('=== ' + lang + ' · metasession ' + cfg.metasession + (opts.dry ? ' · DRY RUN (nothing is changed)' : '') + (opts.resume ? ' · continuing after refresh' : '') + ' ===');
    cfg.warnings.forEach(w => log('  ⚠ ' + w));
    if (cfg.errors.length) { cfg.errors.forEach(e => log('  ✗ ' + e)); throw new Error('the sheet has ' + cfg.errors.length + ' problem(s) - fix them first, nothing was touched'); }
    log('plan: ' + cfg.recap.map(m => m.old + ' ' + fmtSpec(m) + ' > ' + (m.section === '__recap__' ? 'RECAP' : 'section ' + m.section)).join(' | '));
    log('sections: ' + cfg.sections.map((x, k) => (k + 1) + (/^NEW#/.test(x) ? '=NEW "' + ((cfg.newTitles || [])[cfg.newIdx.indexOf(k)] || '?') + '" (will be created in QMS)' : '=' + x)).join(' · '));
    if (cfg.created.length) log('  "New ' + (lang === 'AR' ? 'Ar' : 'En') + ' Section ids {created by script}" row: ' + cfg.created.join(', '));
    if (opts.dry && cfg.pairs.length) { try { await qmsReadyOrThrow(); const bad = await checkTitles(cfg.pairs); bad.length ? bad.forEach(b => log('  ✗ ' + b)) : log('  ✓ ' + cfg.pairs.length + ' id/name pair(s) match QMS'); } catch (e) { log('  (id/name check skipped in the dry run: ' + e.message + ')'); } }
    const q = cfg.questions;
    log('questions: ' + (!q.rows.length && !q.problems.length ? 'no CSV - this step will be skipped' : q.problems.length ? q.problems.length + ' problem(s) in the CSV - this step will be skipped' : q.rows.length + ' row(s)'));
    q.problems.forEach(p => log('  ⚠ ' + p));

    // 1) session
    ui.stage('session');
    const open = sessionReady || await currentSessionIs(cfg.metasession);
    if (!open) {
      if (opts.dry) { log('  (the session is not open - dry run checks the sheet only)'); return; }
      log('session is not open - opening it...'); await openSession(cfg.metasession); log('  ✓ session opened');
    } else log('✓ session is already open');
    await openTab('Build Session'); await sleep(600);
    const title = cfg.examTitle || txt(titleEl() || '').replace(/^[^:]*:\s*/, '');

    if (opts.dry && deckPlan) await reportDeck(deckPlan, cfg);
    if (opts.dry && (opts.steps || ['newquestions']).includes('newquestions') && nqSource() === 'file') {
      const f = qFileGet(); if (!f) log('new questions (file): no file uploaded'); else { const r = NS_DECK.fileQuestions(f.text, lang.toLowerCase()); log('new questions (file ' + f.name + ', ' + lang + '): ' + r.groups.reduce((t, g) => t + g.items.length, 0) + ' question(s) in ' + r.groups.length + ' place(s)'); r.groups.forEach(g => log('    after_slide: ' + g.spec + ' → ' + g.items.length + ' question(s): ' + g.items.map(i => i.markup.split('\n')[0]).join(', '))); r.warnings.forEach(w => log('  ⚠ ' + w)); r.errors.forEach(e => log('  ✗ ' + e)); }
    }
    if (opts.dry) {
      log('check old sessions (read-only)');
      const pf = await preflight(cfg);
      if (pf.problems.length) { pf.problems.forEach(p => log('  ✗ ' + p)); throw new Error(pf.problems.length + ' problem(s) found'); }
      log('  ✓ all slides exist. To add: ' + pf.rows.reduce((a, r) => a + (r.total - r.added), 0) + ' of ' + pf.rows.reduce((a, r) => a + r.total, 0));
      log('Dry run finished - nothing was changed.'); return;
    }

    const want = new Set(opts.steps || STEPS.map(x => x[0]).filter(k => !EXPORT_STEPS.includes(k))), has = k => want.has(k);
    log('steps: ' + (STEPS.filter(x => has(x[0])).map(x => x[1]).join(' → ') || 'none') + (want.size < STEPS.length ? '   (the steps left out are assumed to be done already)' : ''));

    if (cfg.fromDeck) { ui.stage('sections'); log('new sections: ' + cfg.newTitles.map((t, i) => (cfg.newIdx[i] + 1) + '="' + t + '"').join(' · ')); await createNewSections(cfg, lang, rows, !has('newsections')); }
    { const bad = []; q.rows.forEach(r => { const m = /^NEW#(\d+)$/.exec(r.section); if (!m) return; const id = cfg.sections[+m[1] - 1]; if (!id || /^NEW#/.test(id)) bad.push('N' + m[1]); else r.section = id; }); // CSV placeholders N1.. -> the real section ids
      if (bad.length) throw new Error('the CSV uses ' + [...new Set(bad)].join(', ') + ' but the sheet has no such section (or it was not created)'); if (q.rows.length) log('  CSV placeholders N1.. replaced by the real section ids'); }

    // 2) sections + types: "New Sections" (QMS-created or with an id; + the Exam section) and "Old Sections (Temp)" are separate steps
    const typeMap = {}; if (cfg.kind === 'regular') cfg.sections.forEach(i => typeMap[i] = 'regular'); else { cfg.sections.forEach(i => typeMap[i] = 'revision'); if (cfg.temp) typeMap[cfg.temp] = 'revision'; } cfg.oldSections.forEach(i => typeMap[i] = 'temp');
    const newIds = Object.keys(typeMap).filter(i => typeMap[i] !== 'temp'), oldIds = Object.keys(typeMap).filter(i => typeMap[i] === 'temp');
    let added = 0, present = 0;
    if (has('newsections') || has('oldsections')) {
      ui.stage('sections');
      const pick = []; if (has('newsections')) pick.push(['new sections', newIds]); if (has('oldsections')) pick.push(['old sections (Temp)', oldIds]);
      const selMap = {};
      for (const [label, ids] of pick) {
        let a0 = 0, p0 = 0; for (const id of ids) { selMap[id] = typeMap[id]; if (await addSection(id)) a0++; else p0++; }
        log(label + ': ' + p0 + ' already in the session, ' + a0 + ' added'); added += a0; present += p0;
      }
      const wrong = Object.entries(selMap).filter(([id, t]) => !cardSelect(id) || cardSelect(id).value !== t).length;
      await ensureTypes(selMap);
      log(wrong ? '  ✓ ' + wrong + ' section type(s) fixed' : '  ✓ all section types already correct');
      if ((added || wrong) && !opts.resume) {
        saveResume({ rows, langs: opts.langsLeft || [lang], steps: opts.steps });
        log('  ↻ refreshing the site so the changes are saved...'); await sleep(800);
        location.reload(); await sleep(60000); throw new Error('the page did not reload');
      }
    }
    { // sections of a group that is NOT ticked must already be in the session when a later step needs them
      const need = new Set();
      if (has('slides')) cfg.sections.forEach(i => need.add(i));
      if (has('refresh') || has('import') || has('compile')) [...cfg.sections, cfg.temp].filter(Boolean).forEach(i => need.add(i));
      if (has('exam') && cfg.temp) need.add(cfg.temp);
      if (has('import')) q.rows.forEach(r => need.add(r.section));
      const skipped = new Set([...(has('newsections') ? [] : newIds), ...(has('oldsections') ? [] : oldIds)]);
      const miss = [...need].filter(id => skipped.has(id) && !cardSelect(id));
      if (!has('newsections') && !has('oldsections')) log('sections: steps "New Sections" and "Old Sections (Temp)" not selected - skipped');
      if (miss.length) throw new Error('these sections are not in the session: ' + miss.join(', ') + ' - tick "New Sections" / "Old Sections (Temp)"');
    }

    // 3) slides: every old session is opened and checked right before anything is moved from it
    await openTab('Build Session'); await sleep(600);
    const base = itemsCount(); let addedTotal = 0;
    if (!has('slides')) log('slides: not selected - skipped'); else if (!cfg.recap.length) log('slides: no old sessions in the sheet - nothing to move, skipped'); else {
    ui.stage('slides'); ui.progress(0, cfg.recap.length, 'Old sessions');
    if (base) log('slides (the session already has ' + base + ' item(s); slides that are already in it are skipped)'); else log('slides');
    // only the target sections of the x>y lines need to be in the session (not the Temp old sections)
    const slideTypes = {}; cfg.recap.forEach(m => { if (m.section !== '__recap__' && typeMap[m.section]) slideTypes[m.section] = typeMap[m.section]; });
    const tryOne = async (m, pos) => {
      log('  ' + m.old + ' -> ' + (m.section === '__recap__' ? 'Recap' : m.section) + (pos === 'begin' ? ' (beginning)' : ''));
      await openTab('Build Session'); await ensureTypes(slideTypes);
      for (let k = 1; ; k++) {
        try { await openSource(m.old); break; } catch (e) { if (e.message === 'STOPPED' || k >= 2 || /could not be opened/.test(e.message)) throw e; log('  ⚠ ' + e.message + ' - trying once more'); }
      }
      return addSlides(m, m.section, pos); // checks that every requested slide exists, then moves
    };
    log('open all old sessions'); await openSources(cfg.recap.map(m => m.old));
    const deferred = []; let doneN = 0;
    for (let i = 0; i < cfg.recap.length; i++) {
      const m = cfg.recap[i];
      try { addedTotal += await tryOne(m, 'end'); ui.progress(++doneN, cfg.recap.length, 'Old sessions'); }
      catch (e) {
        if (e.message === 'STOPPED' || /does not exist|do not exist|could not be opened/.test(e.message)) throw e;
        log('  ⚠ ' + e.message + ' -> deferred, moving to the next one');
        deferred.push({ m, pos: cfg.recap.slice(i + 1).some(x => x.section === m.section) ? 'begin' : 'end' });
      }
    }
    for (let round = 0; round < 3 && deferred.length; round++) {
      await sleep(12000);
      for (const d of [...deferred]) {
        try { addedTotal += await tryOne(d.m, d.pos); deferred.splice(deferred.indexOf(d), 1); ui.progress(++doneN, cfg.recap.length, 'Old sessions'); }
        catch (e) { if (e.message === 'STOPPED') throw e; log('  ⚠ retry failed: ' + e.message); }
      }
    }
    if (deferred.length) throw new Error('could not add slides for: ' + deferred.map(d => d.m.old).join(','));
    }

    // 3b) new slides from the Google Slides deck (built through the tool's own requests); the page is reloaded afterwards so it shows them
    if (deckPlan && has('newslides')) {
      ui.stage('slides'); await openTab('Build Session'); await waitSaved();
      const made = await addDeckSlides(cfg, deckPlan, lang, opts);
      if (made) { saveResume({ rows, langs: opts.langsLeft || [lang], steps: opts.steps, deck: deckLink(opts) }); log('  ↻ refreshing the site so it shows the new slides...'); await sleep(800); location.reload(); await sleep(60000); throw new Error('the page did not reload'); }
    }

    // 3c) new questions from the deck ({question} slides): added through the tool's own "Add question" dialog
    if (has('newquestions') && (nqSource() === 'file' || deckPlan)) {
      ui.stage('questions'); await openTab('Build Session'); await waitSaved();
      if (nqSource() === 'file') await addFileQuestions(cfg, lang); else await addDeckQuestions(cfg, deckPlan, lang);
    }

    // 4) questions
    if (['refresh', 'exam', 'import', 'applyqc', 'newquestions'].some(has)) { ui.stage('questions'); ui.progress(0, 0); }
    const ck = ckGet(cfg.metasession); const nonTemp = [...cfg.sections, cfg.temp].filter(Boolean);
    let qAdded = 0;
    const qOk = q.rows.length && !q.problems.length;
    if (has('refresh') && !qOk) log('refresh: skipped (no valid question CSV)');
    if (qOk && has('refresh')) { log('refresh sections (the Temp ones are left alone)'); const n = await refreshSections(nonTemp); log('  ✓ ' + n + ' section(s) refreshed'); }
    if (has('exam') && cfg.kind === 'regular') log('exam: a Regular Session has no exam section - skipped');
    else if (has('exam')) {
    log('exam');
    if (ck.exam && ck.exam.endsWith('|' + cfg.temp) && !addedTotal) log('  ✓ exam already done in an earlier run - skipped');
    else { let et = title; if (cfg.kind === 'solving') { const sj = await getSessionJson(cfg.metasession).catch(() => null); const o = sj && (sj.sections || []).find(x => String(x.sectionId) === String(cfg.temp)); et = (o && o.title) || await sectionTitle(cfg.temp).catch(() => null) || title; log('  exam title = the exam section name: "' + et + '"'); } await createExam(cfg.temp, et, cfg.examDuration); ck.exam = et + '|' + cfg.temp; ckSet(cfg.metasession, ck); }
    }
    if (qOk && has('import')) {
      const outside = q.rows.filter(r => !typeMap[r.section]); if (outside.length) log('  ⚠ ' + outside.length + ' CSV row(s) use a section that is not in this session - the dialog will report it');
      log('import ordered list');
      qAdded = await importQuestions(q.rows);
    } else if (has('import')) log('import ordered list: skipped (no valid question CSV)');
    if (has('applyqc')) { ui.stage('questions'); log('apply QSA / Clone'); await applyQsaClone(); }

    // 5) compile every section that is not Temp (click only, no waiting)
    if (!has('compile')) log('compile: not selected - skipped'); else {
    ui.stage('compile'); await openTab('Build Session'); await sleep(600);
    const sig = String(itemsCount());
    const todo = nonTemp.filter(sct => addedTotal || qAdded || (ck.compiled || {})[sct] !== sig);
    if (!todo.length) log('compile: ✓ already clicked for the current content - skipped');
    else { const n = await clickCompile(todo); ck.compiled = Object.assign(ck.compiled || {}, Object.fromEntries(todo.map(x => [x, sig]))); ckSet(cfg.metasession, ck); log('compile clicked for ' + n + ' section(s) (not waiting for the result)'); }
    }

    if (has('exportpdf') || has('exportdrive')) {
      ui.stage('export'); log('export');
      if (ck.exported) log('  ✓ already exported by this tool (' + ck.exported + ') - skipped (exporting again would give the session new ids). To export again press Export in the tool yourself.');
      else { await exportSession({ pdf: has('exportpdf'), drive: has('exportdrive') }); ck.exported = new Date().toISOString().slice(0, 16).replace('T', ' '); ckSet(cfg.metasession, ck); }
    }
    await openTab('Build Session'); await sleep(600);
    const bad = Object.entries(typeMap).filter(([id, t]) => !cardSelect(id) || cardSelect(id).value !== t);
    log('report: items ' + (base == null ? '?' : base) + ' → ' + itemsCount() + ' · types ' + (bad.length ? '✗ ' + bad.map(b => b[0]).join(',') : '✓'));
    log('Done ' + lang);
  }

  const orient = raw => {
    let rn = 0; try { rn = +(R('#rowno').value || 0); localStorage.setItem('nsb:rowno', String(rn || '')); } catch (e) {}
    { const mr = raw.find(r => normL(String(r[0] || '')).startsWith('en metasession id')); if (mr && mr.slice(1).filter(c => String(c || '').trim()).length > 1 && !(R('#cols').value || '').trim()) throw new Error('this sheet has several sessions in columns - write which ones in the "sessions" box next to the link (B for the first, B:H for a range)'); }
    const h = horizontalToVertical(raw, rn); if (!h) return raw;
    if (h.error) throw new Error(h.error);
    log('sideways sheet: session in row ' + h.rowNo + (h.name ? ' - "' + h.name + '"' : '')); return h.rows;
  };
  try { const v = localStorage.getItem('nsb:rowno'); if (v) R('#rowno').value = v; } catch (e) {}
  async function getRows0(src) {
    if (Array.isArray(src)) return src;
    if (typeof src === 'string' && src.includes('\t')) return orient(parseTSV(src));
    if (window.__nsRows) return orient(window.__nsRows);
    const url = R('#url').value.trim(); if (!url) throw new Error('put the Google Sheet link first');
    window.__nsRows = await loadSheet(url); log('sheet loaded: ' + window.__nsRows.length + ' rows'); return orient(window.__nsRows);
  }
  // question CSV files uploaded in the panel replace the sheet's "Final CSV" cell for that language
  const CSV_UP = { EN: null, AR: null };
  const cleanCsv = t => String(t || '').replace(/^\uFEFF/, '').replace(/\r/g, '').split('\n').map(l => l.replace(/"/g, '').replace(/[,;]+\s*$/, '').trim()).filter(l => l && (/\d{12}|^new\s*[#_]?\d+/i.test(l))).join('\n');
  const withUploads = rows => { if (S.noUploads) return rows; rows = rows.map(r => r.slice()); for (const L of ['EN', 'AR']) { if (CSV_UP[L] == null) continue; const key = 'final csv for ' + L.toLowerCase(), i = rows.findIndex(r => String(r[0] || '').trim().toLowerCase().startsWith(key)), row = ['Final CSV for ' + (L === 'EN' ? 'En' : 'Ar') + ' Question', CSV_UP[L].text]; if (i >= 0) rows[i] = row; else rows.push(row); } return rows; };
  const getRows = async src => withUploads(await getRows0(src));
  const csvHint = () => { const h = R('#csvhint'); if (!h) return; const a = ['EN', 'AR'].filter(L => CSV_UP[L]).map(L => L + ': ' + CSV_UP[L].name + ' (' + CSV_UP[L].text.split('\n').length + ' lines)'); h.textContent = a.length ? 'Using: ' + a.join(' · ') + ' (instead of the sheet)' : 'Read from the sheet. Upload a file to use it instead of the sheet\'s CSV cell.'; };
  const pickCsv = L => { const inp = document.createElement('input'); inp.type = 'file'; inp.accept = '.csv,.tsv,.txt,text/csv,text/plain'; inp.onchange = async () => { const f = inp.files[0]; if (!f) return; const text = cleanCsv(await f.text()); if (!text) { log('✗ ' + f.name + ': no question lines found (id, role, section ...)'); return; } CSV_UP[L] = { name: f.name, text }; csvHint(); log('question CSV ' + L + ': ' + f.name + ' → ' + text.split('\n').length + ' line(s) (used instead of the sheet)'); }; inp.click(); };
  window.__nsRun = async (src, lang, opts) => {
    opts = opts || {}; S.aborted = false; S.running = true;
    const langs = Array.isArray(lang) ? lang : (lang === 'BOTH' ? ['EN', 'AR'] : [lang]);
    ui.busy(true); ui.stage(null); ui.progress(0, 0); ui.status('running', opts.dry ? 'Dry run' : 'Running ' + langs.join(' + '));
    let kind = 'done', label = opts.dry ? 'Dry run done' : 'Done';
    S.cont = null; let li = 0, errMsg = '';
    try { const rows = await getRows(src); for (li = 0; li < langs.length; li++) { const i = li; await runLang(rows, langs[i], Object.assign({}, opts, { langsLeft: langs.slice(i), resume: opts.resume && i === 0 })); } if (!opts.dry) ui.stage('done'); }
    catch (e) { if (e.message === 'STOPPED') { log('■ stopped'); kind = 'stopped'; label = 'Stopped'; } else { log('ERROR ' + e.message); kind = 'error'; label = 'Error'; errMsg = e.message; } if (kind !== 'done') S.cont = { langs: langs.slice(li), opts: Object.assign({}, opts, { resume: false }) }; }
    finally { S.running = false; ui.busy(false); ui.status(kind, label); if (S.cont && !S.queueBusy) R('#cont').disabled = false; if (opts.parSlave) PAR.send({ t: 'status', pid: opts.parSlave, lang: langs.join('+'), kind, label, err: errMsg }); }
    return kind;
  };
  // ---------- Both = EN in this tab + AR in a second window, in parallel ----------
  // Tabs of the tool talk through a BroadcastChannel (same site). The tab that gets "Both" picks a free tool tab (or opens a new window),
  // sends it the AR job (sheet rows + options), and runs EN itself. The AR run waits by itself for the English sections it needs (see createNewSections).
  const MY = 't' + Math.random().toString(36).slice(2, 8);
  const PAR = { ch: null, send(m) { try { this.ch.postMessage(Object.assign({ from: MY }, m)); } catch (e) {} }, waiters: [] };
  try { PAR.ch = new BroadcastChannel('nsb-par'); } catch (e) {}
  try { const v = localStorage.getItem('nsb:par'); if (v === '0') R('#par').checked = false; R('#par').onchange = () => { try { localStorage.setItem('nsb:par', R('#par').checked ? '1' : '0'); } catch (e) {} }; } catch (e) {}
  const waitMsg = (test, ms) => new Promise(res => { const w = { test, res }; PAR.waiters.push(w); setTimeout(() => { const i = PAR.waiters.indexOf(w); if (i >= 0) { PAR.waiters.splice(i, 1); res(null); } }, ms); });
  if (PAR.ch) PAR.ch.onmessage = async ev => {
    const m = ev.data || {}; if (!m.t || m.from === MY) return;
    for (const w of PAR.waiters.slice()) if (w.test(m)) { PAR.waiters.splice(PAR.waiters.indexOf(w), 1); w.res(m); }
    if (m.t === 'ping' && !S.running && !S.parBusy) PAR.send({ t: 'pong', to: m.from });
    else if (m.t === 'job' && m.to === MY) {
      if (S.running) { PAR.send({ t: 'nack', to: m.from, pid: m.pid }); return; }
      PAR.send({ t: 'ack', to: m.from, pid: m.pid }); S.parWait = true; S.parPid = m.pid;
      log('↯ ' + m.lang + ' run started from the EN tab - this tab works on the ' + m.lang + ' session, in parallel');
      window.__nsRows = null; window.__nsRun(m.rows, [m.lang], Object.assign({}, m.opts, { parSlave: m.pid }));
    }
    else if (m.t === 'stop' && m.pid === S.parPid) { S.aborted = true; ui.status('stopped', 'Stopping…'); log('■ stop requested from the EN tab'); }
    else if (m.t === 'status' && m.pid === S.par) {
      log((m.kind === 'done' ? '✓ ' : m.kind === 'error' ? '✗ ' : '■ ') + m.lang + ' tab: ' + m.label + (m.err ? ' - ' + m.err + ' (open that window and press ↻ Continue there)' : ''));
    }
  };
  async function parRun(opts, rows0) {
    if (!PAR.ch) { log('⚠ this browser has no BroadcastChannel - running EN then AR here'); return window.__nsRun(null, 'BOTH', opts); }
    let rows; try { S.parBusy = true; ui.busy(true); ui.status('running', 'Loading sheet'); rows = rows0 || await getRows(null); }
    catch (e) { S.parBusy = false; ui.busy(false); log('ERROR ' + e.message); ui.status('error', 'Error'); return; }
    const pid = 'p' + Date.now().toString(36); S.par = pid;
    try {
      log('parallel: looking for a free tool tab for AR...');
      const pong = waitMsg(m => m.t === 'pong' && m.to === MY, 900); PAR.send({ t: 'ping' });
      let peer = await pong;
      // the AR window of the previous queue session may still be finishing (e.g. after a page refresh): wait for it instead of opening another window
      for (let w = 0; !peer && S.qctx && sessionStorage.getItem('nsb:parwin') && w < 360; w++) { if (w === 0) log('  waiting for the AR window of the previous session to be free...'); await sleep(5000); const pg = waitMsg(m => m.t === 'pong' && m.to === MY, 900); PAR.send({ t: 'ping' }); peer = await pg; }
      if (!peer) {
        log('  no free tab - opening a new window for AR (allow pop-ups for this site if the browser blocks it)');
        const ready = waitMsg(m => m.t === 'ready', 90000);
        try { sessionStorage.setItem('nsb:parwin', '1'); window.open(location.origin + location.pathname + '#nsb-par=' + pid, '_blank', 'noopener,popup,width=1280,height=900'); } catch (e) {}
        peer = await ready;
      } else log('  using your other open tool tab for AR');
      let ok = false;
      if (peer) { const ack = waitMsg(m => m.to === MY && m.pid === pid && (m.t === 'ack' || m.t === 'nack'), 5000); PAR.send({ t: 'job', to: peer.from, pid, lang: 'AR', rows, opts }); const a = await ack; ok = !!a && a.t === 'ack'; }
      S.parBusy = false; ui.busy(false);
      if (!ok) { log('⚠ the second tab did not start (pop-up blocked or tab busy) - running EN then AR here, one after the other'); S.par = null; return window.__nsRun(rows, ['EN', 'AR'], opts); }
      log('✓ AR is running in the other window. This tab runs EN now.');
      const arDone = waitMsg(m => m.t === 'status' && m.pid === pid, 12 * 3600 * 1000);
      const kEn = await window.__nsRun(rows, ['EN'], opts);
      if (S.qctx) { // in a queue the next session starts only when AR has finished too
        if (kEn !== 'done') return kEn;
        log('  EN done - waiting for the AR window to finish this session...'); const m = await Promise.race([arDone, (async () => { while (!S.aborted) await sleep(1000); return { kind: 'stopped' }; })()]);
        return m && m.kind === 'done' ? 'done' : (m && m.kind) || 'error';
      }
      return kEn;
    } finally { S.parBusy = false; }
  }
  if (/[#&]nsb-par=/.test(location.hash)) { let n = 0; const iv = setInterval(() => { PAR.send({ t: 'ready' }); if (++n > 90 || S.running) clearInterval(iv); }, 1000); log('second window: waiting for the job from the EN tab...'); }
  // ---------- queue: several sessions (columns of the sheet), one after the other, same steps / options ----------
  const colIdx = L => L.toUpperCase().split('').reduce((a, c) => a * 26 + c.charCodeAt(0) - 64, 0) - 1;
  const colName = i => { let s = '', n = i + 1; while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); } return s; };
  /** "B" / "B:H" / "B,D,F" / "B:D,F" -> [1, 2, ...] (0-based column numbers, A = 0, never A itself) */
  const parseCols = str => { const out = []; for (const part of String(str || '').split(/[\s,;]+/).filter(Boolean)) { const m = /^([a-z]{1,2})(?:[:\-]([a-z]{1,2}))?$/i.exec(part); if (!m) throw new Error('cannot read "' + part + '" in Sessions (use B or B:H or B,D,F)'); const a = colIdx(m[1]), b = m[2] ? colIdx(m[2]) : a; if (a < 1 || b < a) throw new Error('"' + part + '": sessions start at column B, and a range goes left to right'); for (let i = a; i <= b; i++) if (!out.includes(i)) out.push(i); } return out; };
  const colRows = (raw, ci) => raw.map(r => [r[0], r[ci] == null ? '' : r[ci]]);
  const cellOf = (rows, label) => { const r = rows.find(x => normL(String(x[0] || '')).startsWith(label)); return r ? String(r[1] || '').trim() : ''; };
  async function loadRaw() { if (window.__nsRows) return window.__nsRows; const url = R('#url').value.trim(); if (!url) throw new Error('put the Google Sheet link first'); window.__nsRows = await loadSheet(url); log('sheet loaded: ' + window.__nsRows.length + ' rows'); return window.__nsRows; }
  function listSessions(raw, cols) { return cols.map(ci => { const rows = colRows(raw, ci); return { ci, name: colName(ci), rows, title: cellOf(rows, 'session name'), en: cellOf(rows, 'en metasession id'), ar: cellOf(rows, 'ar metasession id') }; }); }
  async function runQueue(cols, lang, opts, from) {
    from = from || 0; S.queueBusy = true; S.noUploads = cols.length > 1; ui.busy(true);
    const results = [];
    try {
      const raw = await loadRaw(), list = listSessions(raw, cols);
      if (cols.length > 1 && (CSV_UP.EN || CSV_UP.AR)) log('⚠ the uploaded question CSV files are ignored when several sessions run - each session reads its own "Final CSV" cell');
      log('queue: ' + list.length + ' session(s)' + (from ? ' (continuing from #' + (from + 1) + ')' : '') + ' - steps: ' + ((opts.steps || []).join(', ') || 'default') + ' - ' + lang + (lang === 'BOTH' && !opts.dry && R('#par').checked ? ' (EN here + AR in a second window)' : ''));
      list.forEach((x, i) => log('  ' + (i + 1) + '. column ' + x.name + ': ' + (x.title || '(no name)') + ' · EN ' + (x.en || '-') + ' · AR ' + (x.ar || '-')));
      for (let i = from; i < list.length; i++) {
        const x = list[i], needEn = lang !== 'AR', needAr = lang !== 'EN';
        log('');
        if ((needEn && !/^\d{12}$/.test(x.en)) || (needAr && !/^\d{12}$/.test(x.ar))) { log('⚠ queue ' + (i + 1) + '/' + list.length + ' column ' + x.name + ': no valid ' + (needEn && !/^\d{12}$/.test(x.en) ? 'EN' : 'AR') + ' Metasession ID - skipped'); results.push([x, 'skipped']); continue; }
        log('═══ queue ' + (i + 1) + '/' + list.length + ' · column ' + x.name + ' · ' + (x.title || x.en || x.ar) + ' ═══');
        S.qctx = { cols, lang, opts, idx: i };
        let k;
        if (lang === 'BOTH' && !opts.dry && R('#par').checked) k = await parRun(opts, x.rows);
        else k = await window.__nsRun(x.rows, lang === 'BOTH' ? ['EN', 'AR'] : [lang], opts);
        results.push([x, k]);
        if (k !== 'done') { log('■ the queue stopped at column ' + x.name + ' (' + k + '). Fix it, then press ↻ Continue - it restarts this session (finished work is skipped) and goes on with the rest.'); S.cont = { queue: { cols: cols.slice(cols.indexOf(x.ci)), lang, opts: Object.assign({}, opts, { resume: false }) } }; break; }
      }
      log('');
      log('queue summary: ' + results.map(([x, k]) => x.name + (k === 'done' ? ' ✓' : k === 'skipped' ? ' (skipped)' : ' ✗ ' + k)).join(' · '));
      if (!S.cont) { ui.status('done', opts.dry ? 'Queue dry run done' : 'Queue done'); }
    } catch (e) { log('ERROR ' + e.message); ui.status('error', 'Error'); }
    finally { S.queueBusy = false; S.qctx = null; S.noUploads = false; ui.busy(false); if (S.cont) R('#cont').disabled = false; }
  }
  try { const v = localStorage.getItem('nsb:cols'); if (v) R('#cols').value = v; } catch (e) {}
  const go = (lang, opts) => { opts = opts || {}; const st = selSteps(); if (!opts.dry && !st.length) { log('✗ tick at least one step first'); ui.status('error', 'No step'); return; } window.__nsRows = null; let cols = []; try { cols = parseCols(R('#cols').value); localStorage.setItem('nsb:cols', R('#cols').value.trim()); } catch (e) { log('✗ ' + e.message); ui.status('error', 'Sessions'); return; }
    if (cols.length) { S.cont = null; return runQueue(cols, lang, Object.assign({ steps: st }, opts)); }
    if (lang === 'BOTH' && !opts.dry && R('#par').checked) return parRun(Object.assign({ steps: st }, opts)); window.__nsRun(null, lang, Object.assign({ steps: st }, opts)); };
  R('#load').onclick = async () => { try { window.__nsRows = null; ui.status('running', 'Loading sheet'); if (R('#cols').value.trim()) { const raw = await loadRaw(); listSessions(raw, parseCols(R('#cols').value)).forEach(x => log('  column ' + x.name + ': ' + (x.title || '(no name)') + ' · EN ' + (x.en || '-') + ' · AR ' + (x.ar || '-'))); ui.status('done', 'Sheet loaded'); return; } await getRows(); ui.status('done', 'Sheet loaded'); } catch (e) { log('ERROR ' + e.message); ui.status('error', 'Error'); } };
  R('#gdeckt').onclick = () => { const u = 'https://docs.google.com/presentation/d/' + DECK_TEMPLATE_ID + '/edit'; try { GM_openInTab(u, { active: true }); } catch (e) { window.open(u, '_blank'); } };
  R('#gtpl').onclick = () => { try { GM_openInTab('https://docs.google.com/spreadsheets/d/' + TEMPLATE_ID + '/edit', { active: true }); } catch (e) { window.open('https://docs.google.com/spreadsheets/d/' + TEMPLATE_ID + '/edit', '_blank'); } };
  R('#csvEN').onclick = () => pickCsv('EN'); R('#csvAR').onclick = () => pickCsv('AR'); R('#csvclr').onclick = () => { CSV_UP.EN = CSV_UP.AR = null; csvHint(); };
  R('#dry').onclick = () => go('BOTH', { dry: true });
  R('#en').onclick = () => go('EN'); R('#ar').onclick = () => go('AR'); R('#both').onclick = () => go('BOTH');
  R('#cont').onclick = () => { if (!S.cont || S.running || S.queueBusy) return; const c = S.cont; if (c.queue) { log('↻ Continue: re-reading the sheet and restarting the queue at the session that stopped'); window.__nsRows = null; S.cont = null; R('#cont').disabled = true; return runQueue(c.queue.cols, c.queue.lang, c.queue.opts); } log('↻ Continue: reading the sheet again and retrying from the step that failed (' + c.langs.join(' + ') + ')'); window.__nsRows = null; window.__nsRun(null, c.langs, c.opts); };
  R('#stop').onclick = () => { S.aborted = true; if (S.par) PAR.send({ t: 'stop', pid: S.par }); ui.status('stopped', 'Stopping…'); };
  log('ready (v' + NSB_VERSION + '). Paste the Sheet link, then Dry run / EN / AR. The Guide tab explains everything.');
  // continue automatically after the site refresh that follows the sections step (Tampermonkey re-loads this script)
  try {
    const r = JSON.parse(sessionStorage.getItem('nsb:resume') || 'null'); sessionStorage.removeItem('nsb:resume');
    if (r && Date.now() - r.t < 10 * 60 * 1000) { log('↻ the site was refreshed - continuing the run'); setTimeout(async () => { const k = await window.__nsRun(r.rows, r.langs, { resume: true, steps: r.steps, deck: r.deck }); if (r.q && k === 'done') { log('↻ queue: continuing with the next session'); runQueue(r.q.cols, r.q.lang, r.q.opts, r.q.idx + 1); } }, 2500); }
  } catch (e) {}
})();

  };
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', startMain); else startMain();
}
