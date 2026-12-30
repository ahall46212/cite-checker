{
const $ = s => document.querySelector(s);
const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const KEY = 'cc:';
const st = { briefName: '', blocks: [], cites: [], fnNum: {}, srcs: {}, list: [], stats: {}, sel: -1, marks: {}, extra: {}, walks: new Map(), skipped: [], records: [], recIndex: [], need: [], loading: '', focus: null, zoom: { mode: 'width', f: 1 } };
try { const z = JSON.parse(localStorage.getItem(KEY + 'zoom') || 'null'); if (z && z.mode) st.zoom = z; } catch (e) {}

/* ---------- saved marks (this browser only) ---------- */
// A checkmark belongs to a cite in its own sentence: its text, the words it supports, and what an Id. refers to.
function sentenceOf(c) {
  const s = c.text + '|' + c.context.toLowerCase().replace(/[^a-z0-9]/g, '') + '|' + (c.idOf ? c.key || c.idOf : '');
  let a = 0xdeadbeef, b = 0x41c6ce57;
  for (let i = 0; i < s.length; i++) { const x = s.charCodeAt(i); a = Math.imul(a ^ x, 2654435761); b = Math.imul(b ^ x, 1597334677); }
  return (a >>> 0).toString(36) + (b >>> 0).toString(36);
}
const loadMarks = () => {
  let old = {};
  try { old = JSON.parse(localStorage.getItem(KEY + st.briefName) || '{}'); } catch (e) {}
  st.marks = {};
  const bySent = {}, seen = {}, byOld = {}, byId = {};
  st.cites.forEach(c => {
    c.x = sentenceOf(c); (bySent[c.x] = bySent[c.x] || []).push(c); byId[c.id] = c;
    if (c.oldText) { const k = c.oldText.replace(/\s+/g, ' '); seen[k] = (seen[k] || 0) + 1; byOld[k + '#' + seen[k]] = c; }
  });
  const taken = new Set(), left = [];
  Object.entries(old).forEach(([id, m]) => {
    // saved before checkmarks were tied to sentences: find the cite the old way, once
    if (!m.x) { const c = byOld[id]; if (c && !taken.has(c)) { taken.add(c); st.marks[c.id] = { ...m, x: c.x }; } else left.push([id, m]); return; }
    const same = (bySent[m.x] || []).filter(c => !taken.has(c)), c = same.find(c => c.id === id) || same[0];
    if (c) { taken.add(c); st.marks[c.id] = m; } else left.push([id, m]);
  });
  // the sentence was edited: keep a flag or note where the cite still stands, but never carry "verified" over
  left.forEach(([id, m]) => {
    const c = byId[id]; if (!c || taken.has(c)) return;
    taken.add(c);
    st.marks[c.id] = { ...m, s: m.s === 'ok' ? undefined : m.s, stale: m.s === 'ok' || m.stale, x: c.x };
  });
  if (Object.keys(old).length) saveMarks();
};
const saveMarks = () => { try { localStorage.setItem(KEY + st.briefName, JSON.stringify(st.marks)); } catch (e) {} };

/* ---------- loading files ---------- */
const PDFJS = 'lib/';
const loadScript = src => new Promise((ok, no) => { const s = document.createElement('script'); s.src = src; s.onload = ok; s.onerror = no; document.head.appendChild(s); });
let pdfReady = null;
const pdfLib = () => pdfReady = pdfReady || loadScript(PDFJS + 'pdf.min.js').then(() => {
  window.pdfjsLib.GlobalWorkerOptions.workerSrc = PDFJS + 'pdf.worker.min.js';
  return window.pdfjsLib;
});
const say = msg => { const el = $('#status'); if (el) el.textContent = msg || ''; };
function busy(msg) {
  st.loading = msg;
  say('Reading ' + msg);
  const w = $('#loadmsg');
  if (w) w.textContent = 'Reading ' + msg;
  else if (st.sel < 0) $('#src').innerHTML = `<div class="empty"><h2>Reading files…</h2><p id="loadmsg">Reading ${esc(msg)}</p></div>`;
}
/* PDFs the panel could not use on its own, and what the person told it about them */
const fileSet = name => { try { return JSON.parse(localStorage.getItem(KEY + 'file:' + name) || 'null') || {}; } catch (e) { return (st.fileSets || {})[name] || {}; } };
function saveFileSet(name, v) { (st.fileSets = st.fileSets || {})[name] = v; try { localStorage.setItem(KEY + 'file:' + name, JSON.stringify(v)); } catch (e) {} }
const RECS = [['RT', 'RT'], ['CT', 'CT'], ['ART', 'ART'], ['ACT', 'ACT'], ['SCT', 'SCT'], ['SRT', 'SRT'], ['ER', 'ER'], ['SER', 'SER']];
function needHTML() {
  if (!st.need.length) return '';
  const one = (q, k) => `<div class="need" data-k="${k}"><b>${esc(q.name)}</b><br>${esc(q.why)}
    ${q.rec ? '' : `<div class="more">${RECS.map(([v, l]) => `<button class="chip" data-rec="${v}">${l}</button>`).join('')}</div>`}
    ${q.rec ? `<div class="setnum">Open the PDF and pick a page that shows its ${esc(q.rec)} number.  The setting is used up to the next volume.<br>PDF page <input id="np-${k}" inputmode="numeric" size="5" aria-label="PDF page"> is ${esc(q.rec)} page <input id="nn-${k}" inputmode="numeric" size="5" aria-label="Printed page number"> <button class="chip" data-num="1">Use</button><details><summary>What the panel reads at the page edges</summary>${[0.2, 0.5, 0.8].map(f => { const p = q.pd[Math.floor(q.pd.length * f)], t = CC.edgeText(p); return `<p class="note">PDF page ${p.index}. Top: ${esc(t.top || 'nothing')}. Bottom: ${esc(t.bottom || 'nothing')}.</p>`; }).join('')}</details></div>` : ''}</div>`;
  const known = st.need.filter(q => q.rec), other = st.need.filter(q => !q.rec);
  return (known.length ? `<div class="alert">${known.map(q => one(q, st.need.indexOf(q))).join('')}</div>` : '') +
    (other.length ? `<details class="needs"${other.length < 3 ? ' open' : ''}><summary>${other.length} PDF${other.length > 1 ? 's' : ''} not used yet. If one is part of the record, pick which part.</summary>${other.map(q => one(q, st.need.indexOf(q))).join('')}</details>` : '');
}
function needClick(e) {
  const b = e.target.closest('.need button'); if (!b) return false;
  const k = +b.closest('.need').dataset.k, q = st.need[k], set = fileSet(q.name);
  if (b.dataset.rec) set.rec = b.dataset.rec;
  else {
    const a = parseInt($('#np-' + k).value, 10), n = parseInt($('#nn-' + k).value, 10);
    if (!(a > 0 && n > 0)) { $('#np-' + k).focus(); return true; }
    set.rec = q.rec; delete set.off; set.marks = (set.marks || []).filter(x => x[0] !== a).concat([[a, n]]);
  }
  saveFileSet(q.name, set);
  st.need.splice(k, 1);
  takeRecord(q.name, finishRecord(q.name, q.pd, q.pdf));
  st.walks.clear(); renderAll();
  return true;
}

async function addRecord(f) {
  if (/\.txt$/i.test(f.name)) return CC.parseRecordText(f.name, await f.text());
  const lib = await pdfLib();
  const pdf = await lib.getDocument({ data: new Uint8Array(await f.arrayBuffer()) }).promise;
  const pd = [];
  for (let i = 1; i <= pdf.numPages; i++) {
    if (i % 10 === 1) busy(`${f.name}: page ${i} of ${pdf.numPages}`);
    const pg = await pdf.getPage(i);
    const vp = pg.getViewport({ scale: 1 });
    const tc = await pg.getTextContent();
    // page headers and stamps may sit in a layer of annotations over the page
    let notes = [];
    try { if ((await pg.getAnnotations()).some(x => x.hasAppearance && !/^(Link|Highlight|Underline|StrikeOut|Squiggly|Ink|Popup)$/.test(x.subtype))) notes = CC.layerText(await pg.getOperatorList(), lib.OPS, vp); } catch (e) {}
    pd.push({ ...CC.pdfPageText(tc.items, vp.width, vp), notes, index: i, w: vp.width, h: vp.height });
    pg.cleanup();
  }
  return finishRecord(f.name, pd, pdf);
}
function finishRecord(name, pd, pdf) {
  const set = fileSet(name), r = CC.parseRecordPdf(name, pd, set);
  if (r) { r.pdf = pdf; return r; }
  const rec = CC.recFor(name, pd, set);
  const scan = pd.filter(p => p.raw.trim().length < 20).length > pd.length / 2;
  const why = !rec ? 'Its name does not say which part of the record it is.' : scan ? 'This is a scan with no readable text. In Acrobat, run Scan & OCR and add it again, or set the numbering here (quotes will not be checked).' : 'The panel could not read its page numbers, so it does not know which page is which.';
  return { need: { name, pd, pdf, rec, why } };
}
function takeRecord(name, r) {
  st.records = st.records.filter(x => x.file !== name);
  st.need = st.need.filter(x => x.name !== name);
  if (r.need) st.need.push(r.need); else st.records.push(r);
  st.recIndex = st.records.filter(x => /ER$/.test(x.rec)).flatMap(x => CC.recordIndex(x).map(e => ({ ...e, rec: x.rec }))).sort((p, q) => p.start - q.start);
}

async function addFiles(files, mode) {
  let briefSet = false;
  st.skipped = st.skipped.filter(s => ![...files].some(f => s.startsWith(f.name)));
  for (const f of files) {
    if (/^\.|^~\$/.test(f.name)) continue;
    if (/\.(pdf|txt)$/i.test(f.name)) {
      let r = null;
      busy(f.name);
      try { r = await addRecord(f); } catch (e) { st.skipped.push(f.name + ' (could not be opened: ' + (e && e.message || e) + ')'); continue; }
      if (!r) { st.skipped.push(f.name + ' (no record pages found)'); continue; }
      takeRecord(f.name, r);
      if (st.sel >= 0) renderSource();
      continue;
    }
    if (!/\.docx$/i.test(f.name)) { st.skipped.push(f.name); continue; }
    let doc;
    try { doc = await CC.readDocx(JSZip, await f.arrayBuffer()); } catch (e) { st.skipped.push(f.name); continue; }
    const lexis = doc.paras.some(p => p.trim() === 'Reporter');
    const asBrief = false && mode === 'brief' || (mode === 'auto' && !lexis && !CC.citeInName(f.name) && !CC.statKey(f.name.replace(/_/g, ' ')) && !briefSet && (/brief/i.test(f.name) || (!st.briefName && files.length === 1)));
    if (asBrief) { setBrief(f.name, doc); briefSet = true; continue; }
    if (!lexis) {
      const ss = CC.parseStatute(f.name, doc);
      if (ss) { st.stats[ss.key] = ss; continue; }
    }
    const s = CC.parseSource(f.name, doc);
    if (s.kind === 'other') { st.skipped.push(f.name); continue; }
    st.list = st.list.filter(x => x.file !== f.name);
    st.list.push(s);
    s.cites.forEach(c => { st.srcs[c.key] = s; });
  }
  st.loading = ''; say('');
  st.walks.clear();
  renderAll();
}

function setBrief(name, doc) {
  st.briefName = name.replace(/^[0-9a-f]{8}-/, '');
  const { blocks } = CC.briefBlocks(doc);
  st.blocks = blocks;
  st.cites = CC.findCites(blocks).map((c, i) => ({ ...c, i }));
  // footnote numbers in order of reference
  st.fnNum = {}; let n = 0;
  blocks.forEach(b => { if (b.kind === 'p') for (const m of b.text.matchAll(/\u0001(\d+)\u0002/g)) st.fnNum[m[1]] = st.fnNum[m[1]] || ++n; });
  // stable ids: cite text plus occurrence number
  const seen = {};
  st.cites.forEach(c => { const k = c.text.replace(/\s+/g, ' '); seen[k] = (seen[k] || 0) + 1; c.id = k + '#' + seen[k]; });
  st.sel = -1; st.extra = {};
  loadMarks();
}

/* ---------- helpers ---------- */
function srcFor(c) {
  if (!c.rep && !c.key) return null;
  if (c.key && st.srcs[c.key]) return st.srcs[c.key];
  if (c.vol && c.rep) {
    const rk = CC.repKey(c.rep), pg = c.pin && c.pin.page;
    let best = null;
    st.list.forEach(s => s.cites.forEach(x => { if (x.vol === c.vol && CC.repKey(x.rep) === rk && (!pg || x.first <= pg) && (!best || x.first > best.x.first)) best = { s, x }; }));
    if (best) return best.s;
  }
  return null;
}
// record pages: same set (ER, SER, RT, CT, ART, ACT), the cited volume's file first
// supplemental and augmented transcripts usually each start at page 1, so page 33 of the first is never a stand-in for page 33 of the third
const isSupp = c => /^[SA][CR]T$/.test(c.rec || '');
const setsFor = c => st.records.filter(r => r.rec === (c.rec || 'ER') && !(isSupp(c) && c.vol && r.vol && r.vol !== c.vol));
function recPageFor(c, n) {
  const sets = setsFor(c), pref = c.vol ? sets.filter(r => r.vol === c.vol) : [], order = [...pref, ...sets];
  if (c.vol) for (const r of order) { const p = r.byVol && r.byVol[c.vol] && r.byVol[c.vol][n]; if (p) return { r, p }; }
  for (const r of order) if (r.pages[n]) return { r, p: r.pages[n] };
  // a number inside a block the reporter put on one page ("Page 1113-1165")
  for (const r of order) for (const p of r.blocks || []) if (n > p.num && n <= p.through) return { r, p, block: true };
  return null;
}
const recDoc = (c, n) => /ER$/.test(c.rec || 'ER') ? st.recIndex.filter(e => e.rec === (c.rec || 'ER') && e.start <= n).slice(-1)[0] : null;
const recLab = (c, n) => { const g = /ER$/.test(c.rec || 'ER') ? null : recPageFor(c, n); return CC.recLabel(c.rec || 'ER', (g && g.p.vol) || c.vol, n); };
function statFor(c) {
  if (!c.key) return null;
  if (st.stats[c.key]) return st.stats[c.key];
  if (/^cir/.test(c.key)) {
    let best = null;
    for (const k in st.stats) if ((c.key.startsWith(k + '.') || c.key.startsWith(k + '-')) && (!best || k.length > best.length)) best = k;
    return best ? st.stats[best] : null;
  }
  return null;
}
const hasSource = c => c.type === 'record' ? !!(c.pin && recPageFor(c, c.pin.page)) : c.type === 'statute' ? !!statFor(c) : !!srcFor(c);
function walkFor(s, L) {
  const k = s.file + '|' + L;
  if (!st.walks.has(k)) st.walks.set(k, CC.pageWalk(s, L));
  return st.walks.get(k);
}
const mark = c => st.marks[c.id] || {};
function citeClass(c) {
  const m = mark(c), out = [];
  if (c.type === 'record' && !st.records.length) out.push('rec');
  else if (!hasSource(c)) out.push('nosrc');
  if (m.s === 'ok') out.push('ok');
  if (m.s === 'flag') out.push('flag');
  if (c.i === st.sel) out.push('sel');
  if (!inFilter(c)) out.push('dim');
  return out.join(' ');
}
function inFilter(c) {
  const f = $('#filter').value, m = mark(c);
  if (f === 'law') return hasSource(c);
  if (f === 'todo') return m.s !== 'ok';
  if (f === 'flag') return m.s === 'flag';
  if (f === 'rec') return c.type === 'record';
  return true;
}
const isLexisRep = r => /LEXIS|WL/.test(r || '');
const pgLabel = (c, p) => (isLexisRep(c.rep) ? '*' : '') + p;
function briefText(t) {
  return esc(t).replace(/\u0001(\d+)\u0002/g, (m, id) => `<sup>${st.fnNum[id] || ''}</sup>`).replace(/\t/g, '  ');
}

/* ---------- source pane ---------- */
function windows(c, s, walk) {
  const extra = st.extra[c.i] || { b: 0, a: 0 };
  let rs = (c.pin && c.pin.ranges && c.pin.ranges.length ? c.pin.ranges : [[c.first, c.first]]).map(([a, b]) => [a - 1, b + 1]);
  rs.sort((x, y) => x[0] - y[0]);
  const merged = [];
  rs.forEach(r => { const l = merged[merged.length - 1]; if (l && r[0] <= l[1] + 1) l[1] = Math.max(l[1], r[1]); else merged.push([...r]); });
  merged[0][0] -= extra.b; merged[merged.length - 1][1] += extra.a;
  return merged;
}

function textWithMarks(raw, from, to, marks, fm) {
  // raw slice [from,to) with quote highlights and the source's italics, bold and underlining
  // (both as absolute offsets), and Lexis tokens cleaned up
  fm = fm || [];
  let h = '', cur = null;
  const close = () => { if (cur) h += cur.m ? '</mark>' : '</span>'; cur = null; };
  for (let j = from; j < to; j++) {
    const ch = raw[j];
    if (ch === '\u0001') {
      const e = raw.indexOf('\u0002', j);
      const id = raw.slice(j + 1, e);
      h += `<sup>${esc(st.curSrc ? CC.noteNum(st.curSrc, id) : id)}</sup>`;
      j = e; continue;
    }
    if (ch === 'H' || ch === '[') { const t = raw.slice(j, j + 16).match(/^(?:HN\d+\[\[\]\]|\[\*+\d+\]\s?)/); if (t) { j += t[0].length - 1; continue; } }
    const m = marks.some(([a, b]) => j >= a && j < b);
    let f = 0; for (const [a, b, x] of fm) if (j >= a && j < b) f |= x;
    if (!cur || cur.m !== m || cur.f !== f) {
      close(); cur = { m, f };
      const cls = [f & 1 ? 'fi' : '', f & 2 ? 'fb' : '', f & 4 ? 'fu' : ''].filter(Boolean).join(' ');
      h += (m ? '<mark' : '<span') + (cls ? ` class="${cls}"` : '') + '>';
    }
    h += esc(ch);
  }
  close();
  return h;
}

function renderWindow(c, s, walk, lo, hi, pins, frags) {
  const ps = [], notesHere = [];
  let started = false;
  walk.forEach((pcs, pi) => {
    if (!pcs) return;
    const live = pcs.some(x => (x.t && x.t.trim() && x.page >= lo && x.page <= hi) || (x.marker >= lo && x.marker <= hi));
    if (!live) return;
    let raw = '';
    pcs.forEach(x => { if (x.t != null) { x.o = raw.length; raw += x.t; } });
    const marks = CC.marksIn(raw, frags);
    // the source paragraph's formatting, moved onto this joined text
    const fm = [];
    ((s.fmt && s.fmt[pi]) || []).forEach(([a, b, f]) => pcs.forEach(x => {
      if (x.t == null || x.po == null) return;
      const s0 = Math.max(a, x.po), e0 = Math.min(b, x.po + x.t.length);
      if (s0 < e0) fm.push([s0 - x.po + x.o, e0 - x.po + x.o, f]);
    }));
    let h = '';
    pcs.forEach(x => {
      if (x.marker != null) { h += `<span data-pg="${x.marker}" class="pg${pins(x.marker) ? ' pin' : ''}">p. ${esc(pgLabel(c, x.marker))}</span>`; if (x.marker >= lo) started = true; return; }
      if (!x.t) return;
      if (!started && x.t.trim() && x.page >= lo) { h += `<span class="pg${pins(x.page) ? ' pin' : ''}">p. ${esc(pgLabel(c, x.page))}${x.page === walk.firstPage ? '' : ', cont.'}</span>`; started = true; }
      const cls = x.page < lo || x.page > hi ? 'out' : pins(x.page) ? 'on' : 'near';
      h += `<span class="${cls}">${textWithMarks(raw, x.o, x.o + x.t.length, marks, fm)}</span>`;
      if (x.page >= lo && x.page <= hi) for (const m of x.t.matchAll(/\u0001(\d+)\u0002/g)) notesHere.push(m[1]);
    });
    ps.push(`<p>${h}</p>`);
  });
  const fn = notesHere.map(id => {
    const raw = (s.notes[id] || []).join('\n');
    const fm = []; let off = 0;
    (s.notes[id] || []).forEach((p, k) => { (((s.notesFmt || {})[id] || [])[k] || []).forEach(([a, b, f]) => fm.push([a + off, b + off, f])); off += p.length + 1; });
    return `<p>${textWithMarks(raw, 0, raw.length, CC.marksIn(raw, frags), fm).replace(/\n/g, '<br>')}</p>`;
  }).join('');
  return ps.join('') + (fn ? `<div class="fns"><div class="wtitle">Footnotes on these pages</div>${fn}</div>` : '');
}

function quoteReport(c, s, walk, inPin) {
  if (!c.quotes.length) return '';
  const lead = st.cites.find(x => x.group === c.group && x.i < c.i && x.key !== c.key);
  const res = CC.locateQuotes(s, walk, c.quotes);
  const rows = res.map(r => {
    const missing = r.frags.filter(f => !f.where.length);
    const pages = [...new Set(r.frags.flatMap(f => f.pages))].sort((a, b) => a - b);
    const notes = [...new Set(r.frags.flatMap(f => f.where.filter(w => w.note).map(w => w.note)))];
    const off = r.frags.filter(f => f.where.length && !f.pages.some(inPin));
    let tag, msg;
    if (!r.frags.length) { tag = '<span class="tag warn">Check</span>'; msg = 'Too short to match automatically.'; }
    else if (missing.length === r.frags.length && lead) { tag = '<span class="tag warn">Not here</span>'; msg = `Not in this case. The quote comes before a string of cites, so check it at the first one, ${esc(lead.name || lead.text)}.`; }
    else if (missing.length === r.frags.length) { tag = '<span class="tag bad">Not found</span>'; msg = 'Not found word for word in this case.'; }
    else if (missing.length) { tag = '<span class="tag bad">Partly found</span>'; msg = 'Not found word for word: ' + missing.map(f => `“${esc(f.frag)}”`).join(', ') + '.'; }
    else if (off.length) { tag = '<span class="tag warn">Other page</span>'; msg = `Found on p. ${pages.map(p => esc(pgLabel(c, p))).join(', ')}, not the cited page.`; }
    else { tag = '<span class="tag good">On page</span>'; msg = `Found on p. ${pages.filter(inPin).map(p => esc(pgLabel(c, p))).join(', ')}.`; }
    if (notes.length) msg += ` Appears in footnote ${notes.map(esc).join(', ')}.`;
    return `<div class="q">${tag}<div><i>“${esc(r.quote)}”</i><br><span class="note">${msg}</span></div></div>`;
  });
  return `<div class="box"><h3>Quoted language</h3>${rows.join('')}</div>`;
}

function propHTML(c) {
  const t = c.context.replace(/^[\s.,;:)\]]+/, '').replace(/[\s(]+$/, '').trim();
  if (!t) return '<p class="prop note">String cite: the proposition is the one stated before the earlier cite in this sentence.</p>';
  return `<p class="prop">${esc(t.length > 900 ? '…' + t.slice(-900) : t).replace(/([“"])([^“”"]{6,}?)([”"])/g, '$1<mark>$2</mark>$3')}</p>`;
}

function renderSource() {
  const c = st.cites[st.sel];
  if (!c) return;
  const m = mark(c);
  const s = c.type === 'record' || c.type === 'statute' ? null : srcFor(c);
  st.curSrc = s;
  const doc = c.type === 'record' && c.pin ? recDoc(c, c.pin.page) : null;
  const ss = c.type === 'statute' ? statFor(c) : null;
  const recName = { RT: "Reporter's Transcript", CT: "Clerk's Transcript", ART: "Augmented Reporter's Transcript", ACT: "Augmented Clerk's Transcript", SCT: "Supplemental Clerk's Transcript", SRT: "Supplemental Reporter's Transcript", SER: 'Supplemental Excerpts of Record', ER: 'Excerpts of Record' };
  const name = (s && s.caseName) || c.name || (c.type === 'record' ? (doc ? doc.title : (recName[c.rec] || 'Record') + (c.vol ? (isSupp(c) ? ` ${c.vol}` : `, Volume ${c.vol}`) : '')) : c.type === 'statute' ? (ss ? ss.title : c.text) : 'Citation');
  let h = `<div class="card"><h2>${esc(name)}</h2><p class="citeline">${esc(c.text)}${c.fn ? ` <span class="note">(brief n.${c.fn})</span>` : ''}</p>`;
  if (s) h += `<p class="file">${esc(s.file.replace(/^[0-9a-f]{8}-/, ''))}</p>`;
  else if (doc) h += `<p class="file">${esc(recLab(c, doc.start))}${doc.end > doc.start ? '–' + doc.end : ''} · filed ${esc(doc.date)} · Dkt. ${esc(doc.dkt)}</p>`;
  else if (ss) h += `<p class="file">${esc(ss.file.replace(/^[0-9a-f]{8}-/, ''))}</p>`;
  else if (c.type === 'record' && setsFor(c).length) h += `<p class="file">${esc(setsFor(c).filter(r => !c.vol || !r.vol || r.vol === c.vol).map(r => r.file).join(', '))}</p>`;
  else h += '<p class="file">&nbsp;</p>';
  h += `<div class="actions">
    <button class="btn${m.s === 'ok' ? ' on' : ''}" id="b-ok">${m.s === 'ok' ? '✓ Verified' : 'Mark verified'}</button>
    <button class="btn flag${m.s === 'flag' ? ' on' : ''}" id="b-flag">${m.s === 'flag' ? '⚑ Flagged' : 'Flag'}</button>
    <button class="btn" id="b-next">Next ›</button>
    <span class="kbd">V verify · F flag · J next · K back</span></div>`;
  if (m.s === 'flag' || m.note) h += `<textarea id="note" placeholder="What needs fixing?">${esc(m.note || '')}</textarea>`;
  if (m.stale) h += `<div class="alert"><b>Check this one again.</b> It was marked verified, but the sentence around it has changed since then.</div>`;
  if (c.also) h += `<div class="alert"><b>More than one case goes by this name.</b> This is read as ${esc(c.name)}. The brief also cites ${c.also.map(esc).join('; ')}.</div>`;
  if (c.idOf) h += `<div class="alert" style="background:var(--okbg);border-color:var(--ink)"><b>Id.</b> is read as referring to <b>${esc(c.idOf)}</b>. Confirm that is the immediately preceding authority.</div>`;
  h += `<div class="box"><h3>What the brief says</h3>${propHTML(c)}</div>`;

  if (c.type === 'record') {
    h += recordView(c);
  } else if (c.type === 'statute') {
    h += statuteView(c, ss);
  } else if (c.noFull) {
    h += `<div class="alert"><b>No full cite found before this one.</b> The brief does not give a full cite to this source earlier, so there is nothing to open. If it is not a case, check it by hand.</div>`;
  } else if (!s) {
    const want = c.vol && c.rep ? `${c.vol} ${c.rep}${c.first ? ' ' + c.first : ''}` : c.text;
    h += `<div class="alert">No file loaded for <b>${esc(want)}</b>. Add the Lexis Word file for this case and it will open here.</div>`;
  } else {
    const L = CC.levelFor(s, c), walk = walkFor(s, L);
    const allPages = new Set(); walk.forEach(p => p && p.forEach(x => { if (x.t && x.t.trim()) allPages.add(x.page); if (x.marker) allPages.add(x.marker); }));
    const pr = [...allPages].filter(x => x != null).sort((a, b) => a - b);
    walk.firstPage = pr[0];
    const ranges = c.pin && c.pin.ranges && c.pin.ranges.length ? c.pin.ranges : [[c.first, c.first]];
    const inPin = p => ranges.some(([a, b]) => p >= a && p <= b);
    const badPins = ranges.flatMap(([a, b]) => { const o = []; for (let p = a; p <= b; p++) if (!allPages.has(p)) o.push(p); return o; });
    if (badPins.length && !(c.pin && c.pin.firstOnly)) h += `<div class="alert"><b>Page ${badPins.map(p => esc(pgLabel(c, p))).join(', ')} is not in this file.</b> The opinion in this file runs from p. ${esc(pgLabel(c, pr[0]))} to p. ${esc(pgLabel(c, pr[pr.length - 1]))}.</div>`;
    if (c.pin && c.pin.note) h += `<div class="alert">The cite points to footnote ${c.pin.note}. The footnotes on these pages are listed below the text.</div>`;
    if (c.pin && c.pin.firstOnly) h += `<p class="note">No pin cite. Showing the opening pages.</p>`;
    h += quoteReport(c, s, walk, inPin);
    const frags = c.quotes.flatMap(CC.fragments);
    const ws = windows(c, s, walk);
    ws.forEach((w, k) => {
      h += `<div class="wtitle">${k ? '<span>⋯</span>' : ''}Pages ${esc(pgLabel(c, Math.max(w[0], pr[0])))}–${esc(pgLabel(c, Math.min(w[1], pr[pr.length - 1])))}${ranges.length ? ` · cited: ${ranges.map(([a, b]) => esc(pgLabel(c, a) + (b > a ? '–' + b : ''))).join(', ')}` : ''}</div>`;
      if (k === 0) h += `<div class="more"><button class="chip" id="b-before">Show an earlier page</button></div>`;
      h += `<div class="text">${renderWindow(c, s, walk, w[0], w[1], inPin, frags)}</div>`;
    });
    h += `<div class="more"><button class="chip" id="b-after">Show a later page</button></div>`;
  }
  h += '</div>';
  $('#src').innerHTML = h;
  paintPdfPages();
  $('#src').scrollTop = 0;
  if ($('#src .pdfpage')) return; // PDF pages handle their own scrolling once sized
  const firstPin = (st.focus && $(`#src .text [data-pg="${st.focus}"]`)) || $('#src .stat mark') || $('#subtarget') || $('#src .text mark') || $('#src .rectext:not(.near)') || $('#src .text .pg.pin') || $('#src .wtitle .pg.pin') || $('#src .text .on');
  if (firstPin) firstPin.scrollIntoView({ block: 'center' });
  $('#src').scrollTop = Math.max(0, $('#src').scrollTop - 40);
}

/* ---------- statutes, rules, constitutions ---------- */
function statuteView(c, s) {
  if (!c.key) return `<div class="alert">This section number has no code in front of it, and the brief does not say which code bare section numbers refer to.</div>`;
  if (!s) return `<div class="alert">No file loaded for <b>${esc(c.text)}</b>. Add the Lexis Word file for it and it will open here.</div>`;
  let h = '';
  if (s.current) h += `<p class="note">${esc(s.current)} Check that this is the version that applies to the case.</p>`;
  if (s.key !== c.key) h += `<div class="alert">This file is ${esc(s.title)}. The cite is to a part of it.</div>`;
  if (c.bare) h += `<p class="note">Read as ${esc(s.title)}, from the code cited before it in the brief or the brief's statement of which code it refers to.</p>`;
  const range = c.sub ? CC.subRange(s, c.sub) : null;
  if (c.sub && !range) h += `<div class="alert">Subdivision ${esc(c.sub)} was not found in this file. Showing the whole provision.</div>`;
  const frags = c.quotes.flatMap(CC.fragments);
  if (c.quotes.length) {
    const body = s.paras.slice(s.from, s.to).map(p => CC.cleanMap(p).clean);
    const sub = range ? s.paras.slice(range[0], range[1]).map(p => CC.cleanMap(p).clean) : body;
    h += `<div class="box"><h3>Quoted language</h3>${c.quotes.map(q => {
      const fs = CC.fragments(q);
      const inSub = fs.every(f => sub.some(t => t.includes(f))), inBody = fs.every(f => body.some(t => t.includes(f)));
      const some = fs.some(f => body.some(t => t.includes(f)));
      let tag, msg;
      if (!fs.length) { tag = 'warn">Check'; msg = 'Too short to match automatically.'; }
      else if (inSub) { tag = 'good">Found'; msg = range ? `Found in ${esc(c.sub)}.` : 'Found in this provision.'; }
      else if (inBody) { tag = 'warn">Other part'; msg = `Found in this provision, but not in ${esc(c.sub)}.`; }
      else if (some) { tag = 'bad">Partly found'; msg = 'Not all of it is found word for word.'; }
      else { tag = 'bad">Not found'; msg = 'Not found word for word in this file.'; }
      return `<div class="q"><span class="tag ${tag}</span><div><i>“${esc(q)}”</i><br><span class="note">${msg}</span></div></div>`;
    }).join('')}</div>`;
  }
  h += '<div class="text stat">';
  for (let i = s.from; i < s.to; i++) {
    const p = s.paras[i]; if (!p.trim()) continue;
    const on = range && i >= range[0] && i < range[1];
    h += `<p class="${range ? (on ? 'on' : 'near') : 'on'}"${range && i === range[0] ? ' id="subtarget"' : ''}>${textWithMarks(p, 0, p.length, CC.marksIn(p, frags), s.fmt && s.fmt[i])}</p>`;
  }
  h += '</div>';
  if (s.to < s.paras.length) h += '<p class="note">Lexis history and notes are not shown.</p>';
  return h;
}

/* ---------- record pages ---------- */
function zoomBar() {
  const z = st.zoom;
  const lab = z.mode === 'page' ? 'Whole page' : z.mode === 'width' ? 'Fit width' : Math.round(z.f * 100) + '%';
  return `<div class="zoombar"><button class="chip" id="z-out" title="Zoom out (−)">−</button><span class="zl">${lab}</span><button class="chip" id="z-in" title="Zoom in (+)">+</button><button class="chip${z.mode === 'page' ? ' on' : ''}" id="z-page" title="Whole page (0)">Whole page</button><button class="chip${z.mode === 'width' ? ' on' : ''}" id="z-width">Fit width</button></div>`;
}
function zoom(id) {
  const z = st.zoom, f = st.lastRatio || 1;
  if (id === 'z-page') st.zoom = { mode: 'page', f };
  else if (id === 'z-width') st.zoom = { mode: 'width', f: 1 };
  else {
    const nf = Math.min(3, Math.max(0.3, (z.mode === 'factor' ? z.f : f) * (id === 'z-in' ? 1.15 : 1 / 1.15)));
    st.zoom = { mode: 'factor', f: Math.round(nf * 100) / 100 };
  }
  try { localStorage.setItem(KEY + 'zoom', JSON.stringify(st.zoom)); } catch (e) {}
  renderSource();
}
function renumber() {
  const c = st.cites[st.sel], r = setsFor(c).find(x => x.manual); if (!r) return;
  saveFileSet(r.file, { rec: r.rec });
  const pd = r.all;
  st.records = st.records.filter(x => x !== r);
  st.need.push({ name: r.file, pd, pdf: r.pdf, rec: r.rec, why: 'Set the numbering again.' });
  renderSource();
}
function recordView(c) {
  const sets = setsFor(c);
  const what = { RT: "reporter's transcript", CT: "clerk's transcript", ART: "augmented reporter's transcript", ACT: "augmented clerk's transcript", SCT: "supplemental clerk's transcript", SRT: "supplemental reporter's transcript", SER: 'supplemental excerpts', ER: 'excerpts of record' }[c.rec] || 'record';
  const needs = st.need.some(q => !q.rec || q.rec === c.rec) ? needHTML() : '';
  if (!sets.length && st.loading) return `<div class="alert"><b>Still reading files.</b> This cite will open as soon as the ${what} is ready.<br><span id="loadmsg">Reading ${esc(st.loading)}</span></div>`;
  const notRead = st.skipped.length ? `<p class="note">Not read: ${st.skipped.map(esc).join(', ')}</p>` : '';
  if (!sets.length && st.need.some(q => q.rec === c.rec)) return needs + notRead;
  const others = isSupp(c) ? st.records.filter(r => r.rec === c.rec) : [];
  if (!sets.length && isSupp(c)) return needs + `<div class="alert"><b>${c.vol ? `${c.vol}${c.rec} is not loaded.` : `No ${what} loaded.`}</b> Add it as its own PDF, named like ${c.vol || '3'}${c.rec}.pdf, and ${esc(c.text)} will open to that page.${others.length ? ` Loaded so far: ${others.map(r => esc(r.file)).join(', ')}.` : ''}</div>${notRead}`;
  if (!sets.length) return needs + `<div class="alert">No ${what} loaded. Add it as a PDF${/ER$/.test(c.rec) ? '' : `, named like ${c.vol ? c.vol : '2'}${c.rec}.pdf, or one file with all volumes named ${c.rec}.pdf`}, and ${esc(c.text)} will open to that page.</div>${notRead}`;
  const ranges = c.pin.ranges && c.pin.ranges.length ? c.pin.ranges : [[c.pin.page, c.pin.end]];
  const inPin = p => ranges.some(([a, b]) => p >= a && p <= b);
  const sibs = st.cites.filter(x => x.group === c.group && x.type === 'record' && x !== c && x.rec === c.rec);
  const inSib = p => sibs.some(x => (x.pin.ranges || [[x.pin.page, x.pin.end]]).some(([a, b]) => p >= a && p <= b));
  let h = '';
  const missing = []; ranges.forEach(([a, b]) => { for (let p = a; p <= b && missing.length < 40; p++) if (!recPageFor(c, p)) missing.push(p); });
  if (missing.length) h += `<div class="alert"><b>${missing.map(p => esc(recLab(c, p))).join(', ')} ${missing.length > 1 ? 'are' : 'is'} not in the loaded files.</b> Loaded: ${sets.map(r => esc(CC.recLabel(r.rec, r.vol, r.lo)) + '–' + r.hi + (r.gaps && r.gaps.length && r.gaps.length < 9 ? ' (no page numbered ' + r.gaps.map(([a, b]) => a === b ? a : a + '–' + b).join(', ') + ')' : '')).join(', ')}.</div>`;
  if (c.vol && sets.length && !sets.some(r => r.vol === c.vol || (r.byVol && r.byVol[c.vol])) && sets.some(r => r.vol)) h += `<div class="alert">No file for volume ${esc(c.vol)} is loaded. Pages were looked up in the other volumes.</div>`;
  const hits = []; ranges.forEach(([a, b]) => { for (let n = a; n <= b && hits.length < 200; n++) { const g = recPageFor(c, n); if (g) hits.push({ n, ...g }); } });
  if (isSupp(c) && !c.vol && sets.filter(r => r.pages[c.pin.page]).length > 1) h += `<div class="alert"><b>More than one ${what} has a page ${c.pin.page}.</b> The cite does not say which one. This is ${esc((recPageFor(c, c.pin.page) || { r: sets[0] }).r.file)}.</div>`;
  const cnt = c.vol && isSupp(c) && hits.find(x => x.r.counted && x.p.vol === c.vol);
  if (cnt) h += `<p class="note">${esc(cnt.r.file)} holds ${cnt.r.counted} transcripts whose covers do not number them apart. This is number ${esc(c.vol)} counting from the front of the file. Check its cover.</p>`;
  const wrongVol = c.vol && hits.find(x => x.p.vol && x.p.vol !== c.vol);
  if (wrongVol) h += `<div class="alert"><b>Page ${wrongVol.n} ${isSupp(c) ? `shown here is from ${esc(wrongVol.p.vol)}${c.rec}, not ${esc(c.vol)}${c.rec}` : `is in Volume ${esc(wrongVol.p.vol)}, not Volume ${esc(c.vol)}`}.</b> Check the ${isSupp(c) ? '' : 'volume '}number in the cite.</div>`;
  const blk = hits.find(x => x.block);
  if (blk) h += `<div class="alert">There is no separate page ${blk.n}. The transcript puts one page in place of ${blk.p.num}–${blk.p.through}, shown here.</div>`;
  const dupSet = sets.find(r => r.restart);
  if (dupSet && !(c.vol && dupSet.byVol && dupSet.byVol[c.vol])) h += `<div class="alert">${esc(dupSet.file)} uses the same page numbers more than once, so its volumes probably restart at page 1.${c.vol ? '' : ' This cite gives no volume number, so check that this is the right one.'}</div>`;
  const docs = [...new Set(ranges.flatMap(([a, b]) => [recDoc(c, a), recDoc(c, b)]).filter(Boolean))];
  if (docs.length > 1) h += `<div class="alert">This cite runs across more than one document: ${docs.map(d => esc(d.title)).join('; ')}.</div>`;
  const man = sets.find(r => r.manual);
  if (man) h += `<p class="note">Some pages of ${esc(man.file)} are numbered by your setting, not by reading them. Check the number printed on the page. <button class="chip" id="b-renum">Change</button></p>`;
  if (c.lines) h += `<p class="note">The cite gives line numbers. Check the lines on the page; the highlight shows quoted words only.</p>`;
  if (c.quotes.length) {
    const pref = c.vol ? sets.filter(r => r.vol === c.vol) : [];
    const scan = (pref.length ? pref : sets).every(r => r.noText);
    const res = CC.locateRecordQuotes(pref.length ? pref : sets, c.quotes, c.vol);
    const lab = ps => ps.map(p => esc(recLab(c, p))).join(', ');
    h += `<div class="box"><h3>Quoted language</h3>${res.map(r => {
      const pages = [...new Set(r.frags.flatMap(f => f.pages))].sort((x, y) => x - y);
      const miss = r.frags.filter(f => !f.where.length);
      let tag, msg;
      if (scan) { tag = 'warn">Check'; msg = 'This file is a scan with no readable text, so the quote could not be checked.'; }
      else if (!r.frags.length) { tag = 'warn">Check'; msg = 'Too short to match automatically.'; }
      else if (miss.length === r.frags.length) { tag = 'bad">Not found'; msg = `Not found word for word in the loaded ${what}.`; }
      else if (miss.length) { tag = 'bad">Partly found'; msg = 'Not found word for word: ' + miss.map(f => `“${esc(f.frag)}”`).join(', ') + '.'; }
      else if (r.frags.every(f => f.pages.some(inPin))) { tag = 'good">On page'; msg = `Found on ${lab(pages.filter(inPin))}.`; }
      else if (r.frags.every(f => f.pages.some(p => inPin(p) || inSib(p)))) { tag = 'warn">Other cited page'; msg = `Not on ${esc(c.text)}. Found on ${lab(pages.filter(inSib))}, which is also cited here.`; }
      else { tag = 'warn">Other page'; msg = `Found on ${lab(pages.slice(0, 8))}${pages.length > 8 ? ' and others' : ''}, not the cited page.`; }
      if (r.frags.some(f => f.where.some(w => w.spans))) msg += ' Runs over the page break.';
      return `<div class="q"><span class="tag ${tag}</span><div><i>“${esc(r.quote)}”</i><br><span class="note">${msg}</span></div></div>`;
    }).join('')}</div>`;
  }
  const extra = st.extra[c.i] || { b: 0, a: 0 };
  const frags = c.quotes.flatMap(CC.fragments);
  if (sets.some(r => r.pdf)) h += zoomBar();
  h += `<div class="more"><button class="chip" id="b-before">Show an earlier page</button></div>`;
  // the cited pages, and the pages next to them in the file, whatever their numbers
  const runs = [];
  hits.forEach(x => {
    const list = CC.pageList(x.r), i = list.indexOf(x.p), l = runs[runs.length - 1];
    if (l && l.r === x.r && i <= l.b + 3 && i >= l.a) { l.b = Math.max(l.b, i); l.on.add(i); }
    else runs.push({ r: x.r, list, a: i, b: i, on: new Set([i]) });
  });
  const near = { near: 'its own number could not be read, so it is placed by the pages around it', cover: 'placed by the page range on the volume cover', set: 'placed by your setting' };
  st.view = [];
  runs.forEach((run, k) => {
    const from = Math.max(0, run.a - 1 - (k ? 0 : extra.b)), to = Math.min(run.list.length - 1, run.b + 1 + (k === runs.length - 1 ? extra.a : 0));
    // stay inside the file for this volume, but reach into the next file for the neighbouring page
    const show = []; for (let i = from; i <= to; i++) show.push({ r: run.r, p: run.list[i], on: run.on.has(i) });
    const first = run.list[run.a].num, last = run.list[run.b].num;
    if (run.a === 0) { const g = first > 1 && recPageFor({ rec: c.rec }, first - 1); if (g && g.r !== run.r) show.unshift({ ...g, on: false }); }
    if (run.b === run.list.length - 1) { const g = recPageFor({ rec: c.rec }, last + 1); if (g && g.r !== run.r) show.push({ ...g, on: false }); }
    show.forEach((x, i) => {
      const p = x.p, marks = frags.length ? CC.recordMarks(p, show[i - 1] && show[i - 1].p, show[i + 1] && show[i + 1].p, frags) : [];
      const v = st.view.push(x) - 1, d = p.num != null && recDoc(c, p.num);
      const label = p.num != null ? CC.recLabel(c.rec || 'ER', p.vol || x.r.vol || (x.on ? c.vol : null), p.num) + (p.through ? '–' + p.through : '') : p.extra ? `${c.rec} ${p.extra}` : 'Unnumbered page';
      const why = p.clash ? 'the panel placed this page here, but the number printed on it looks different' : p.how ? near[p.how] : '';
      const note = [d ? d.title : '', why, p.headOff || (p.num == null && p.head && !p.extra) ? `its header reads “${p.head}”` : ''].filter(Boolean).join('; ');
      h += `<div class="wtitle"><span class="pg${x.on ? ' pin' : ''}">${esc(label)}</span>${esc(note)}</div>`;
      if (x.r.pdf) h += `<div class="pdfwrap"><div class="pdfpage${x.on ? ' cited' : ''}" data-v="${v}" data-marks="${esc(JSON.stringify(marks))}"><div class="note" style="padding:12px">Loading page…</div></div></div>`;
      else h += `<div class="text rectext${x.on ? '' : ' near'}">${recText(p, marks)}</div>`;
    });
  });
  h += `<div class="more"><button class="chip" id="b-after">Show a later page</button></div>`;
  return h;
}
function recText(p, marks) {
  const t = CC.recPage(p).v.text;
  let h = '', open = false;
  for (let j = 0; j < t.length; j++) {
    const m = marks.some(([a, b]) => j >= a && j < b);
    if (m !== open) { h += m ? '<mark>' : '</mark>'; open = m; }
    h += t[j] === '\n' ? '<br>' : esc(t[j]);
  }
  return h + (open ? '</mark>' : '');
}
let paintToken = 0;
async function paintPdfPages() {
  const token = ++paintToken;
  const els = [...document.querySelectorAll('#src .pdfpage')];
  if (!els.length) return;
  // 1. Size every page box first, so nothing moves after we scroll.
  const jobs = [];
  const c = st.cites[st.sel];
  const paneH = $('#src').clientHeight || 700;
  for (const el of els) {
    const got = st.view[+el.dataset.v]; if (!got) continue;
    const page = await got.r.pdf.getPage(got.p.index);
    if (token !== paintToken) return;
    const base = page.getViewport({ scale: 1 });
    const avail = (el.parentElement.clientWidth || 700) - 2;
    const fitW = avail / base.width, fitP = Math.min(fitW, (paneH - 125) / base.height);
    const scale = st.zoom.mode === 'page' ? fitP : st.zoom.mode === 'width' ? fitW : fitW * st.zoom.f;
    st.lastRatio = scale / fitW;
    const vp = page.getViewport({ scale: Math.max(0.2, scale) });
    el.style.height = vp.height + 'px'; el.style.width = vp.width + 'px';
    jobs.push({ el, got, page, vp });
  }
  // 2. Land on the first cited page, with its ER label just in view.
  const pane = $('#src');
  const onFocus = x => { const v = st.view[+x.dataset.v]; return v.on && v.p.num != null && st.focus >= v.p.num && st.focus <= (v.p.through || v.p.num); };
  const target = (st.focus && els.find(onFocus)) || els.find(x => x.classList.contains('cited'));
  const label = target && target.parentElement.previousElementSibling;
  const keep = st.keepScroll; st.keepScroll = null;
  if (keep === 'top') pane.scrollTop = 0;
  else if (typeof keep === 'number') pane.scrollTop = keep;
  else if (label) { const zb = $('#src .zoombar'); pane.scrollTop += label.getBoundingClientRect().top - pane.getBoundingClientRect().top - 12 - (zb ? zb.offsetHeight : 0); }
  // 3. Paint the cited pages first, then the pages around them.
  jobs.sort((x, y) => y.el.classList.contains('cited') - x.el.classList.contains('cited'));
  let moved = false;
  for (const { el, got, page, vp } of jobs) {
    const dpr = Math.min(window.devicePixelRatio || 1, 2);
    const cv = document.createElement('canvas');
    cv.width = Math.floor(vp.width * dpr); cv.height = Math.floor(vp.height * dpr);
    cv.style.width = vp.width + 'px'; cv.style.height = vp.height + 'px';
    await page.render({ canvasContext: cv.getContext('2d'), viewport: vp, transform: dpr !== 1 ? [dpr, 0, 0, dpr, 0, 0] : null }).promise;
    if (token !== paintToken) return;
    el.innerHTML = ''; el.appendChild(cv);
    // highlight boxes: readable-text offsets -> raw offsets -> text items on the page
    const p = CC.recPage(got.p), marks = JSON.parse(el.dataset.marks || '[]');
    marks.forEach(([a, b]) => {
      const ra = p.v.map[a], rb = p.v.map[Math.max(a, b - 1)] + 1;
      p.items.forEach(it => {
        if (it.e <= ra || it.s >= rb || it.e === it.s) return;
        const s0 = Math.max(ra, it.s) - it.s, s1 = Math.min(rb, it.e) - it.s, n = it.e - it.s;
        const x0 = it.t[4] + it.w * s0 / n, x1 = it.t[4] + it.w * s1 / n, y = it.t[5];
        const [l, t2, r, b2] = vp.convertToViewportRectangle([x0, y - it.h * 0.25, x1, y + it.h * 0.9]);
        const box = document.createElement('div');
        box.className = 'hlbox';
        box.style.cssText = `left:${Math.min(l, r)}px;top:${Math.min(t2, b2)}px;width:${Math.abs(r - l)}px;height:${Math.abs(b2 - t2)}px`;
        el.appendChild(box);
      });
    });
    // If the quote sits low on the first cited page, bring it into view.
    if (!moved && el === target && keep == null) {
      moved = true;
      const box = el.querySelector('.hlbox');
      if (box && st.zoom.mode !== 'page') {
        const pr = pane.getBoundingClientRect(), br = box.getBoundingClientRect();
        if (br.bottom > pr.bottom - 40) pane.scrollTop += br.top - pr.top - pr.height / 3;
      }
    }
  }
}

/* ---------- Word panel: brief comes from the open document ---------- */
const P = { docKey: '', lastBlock: -1, rereadAt: 0, busy: false, onSelTimer: null, navUntil: 0 };
const status = msg => { $('#status').textContent = msg || ''; };

// "…/Palomares Opening Brief Draft v21.docx" -> "Palomares Opening Brief Draft" (marks carry over across versions)
function docKeyFrom(url) {
  const base = decodeURIComponent(String(url || '').split(/[\\/]/).pop() || 'Current document');
  return base.replace(/\.docx?$/i, '').replace(/[ _-]+v\d+$/i, '').trim() || 'Current document';
}

function wordFileBytes() {
  return new Promise((ok, no) => {
    Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize: 4194304 }, r => {
      if (r.status !== 'succeeded') return no(r.error);
      const f = r.value, n = f.sliceCount, parts = [];
      const next = i => f.getSliceAsync(i, s => {
        if (s.status !== 'succeeded') { f.closeAsync(); return no(s.error); }
        parts[i] = s.value.data;
        if (i + 1 < n) return next(i + 1);
        f.closeAsync();
        const len = parts.reduce((a, p) => a + p.length, 0), u = new Uint8Array(len);
        let o = 0; parts.forEach(p => { u.set(p, o); o += p.length; });
        ok(u);
      });
      next(0);
    });
  });
}

async function readBrief() {
  status('Reading the brief…');
  const doc = await CC.readDocx(JSZip, await wordFileBytes());
  const keepSel = st.cites[st.sel] && st.cites[st.sel].id;
  setBrief(P.docKey, doc);
  // letters-only keys for matching Word's paragraph text to ours
  st.blocks.forEach(b => { const t = b.text.replace(/\u0001\d+\u0002/g, ''); b.key = letters(t); b.akey = alnum(t); });
  if (keepSel) { const c = st.cites.find(x => x.id === keepSel); if (c) st.sel = c.i; }
  P.rereadAt = Date.now();
  status('');
  refreshStats();
}
const letters = t => t.toLowerCase().replace(/[^a-z]/g, '');
const alnum = t => t.toLowerCase().replace(/[^a-z0-9]/g, '');

/* Where is the cursor? Paragraph text and the offset of the cursor in it. */
function cursor() {
  return Word.run(async ctx => {
    const sel = ctx.document.getSelection();
    const para = sel.paragraphs.getFirst();
    const pre = para.getRange('Start').expandTo(sel.getRange('Start'));
    para.load('text'); pre.load('text');
    await ctx.sync();
    return { para: para.text, off: pre.text.length };
  });
}

/* Map Word's paragraph text and cursor offset onto our blocks by counting letters. */
function findBlock(paraText, off) {
  const key = letters(paraText.replace(/[\u0000-\u0008\u000b-\u001f]/g, ''));
  if (!key) return null;
  // match on letters and digits first (tells "ER-223." from "ER-247."), then on letters alone
  // in case Word's text carries footnote numbers that ours does not
  const akey = alnum(paraText.replace(/[\u0000-\u0008\u000b-\u001f]/g, ''));
  let hits = [];
  st.blocks.forEach((b, i) => { if (b.kind !== 'front' && b.akey === akey) hits.push(i); });
  if (!hits.length) st.blocks.forEach((b, i) => { if (b.kind !== 'front' && b.key === key) hits.push(i); });
  if (!hits.length) return null;
  const bi = hits.sort((a, b) => Math.abs(a - P.lastBlock) - Math.abs(b - P.lastBlock))[0];
  const want = letters(paraText.slice(0, off)).length;
  const t = st.blocks[bi].text;
  let n = 0, j = 0;
  for (; j < t.length && n < want; j++) {
    if (t[j] === '\u0001') { j = t.indexOf('\u0002', j); continue; }
    if (/[a-z]/i.test(t[j])) n++;
  }
  // step over the non-letters between the last letter and the cursor, skipping footnote marks on both sides
  const trail = paraText.slice(0, off).match(/[^A-Za-z]*$/)[0].replace(/[\u0000-\u0008\u000b-\u001f]/g, '');
  let k = 0;
  while (k < trail.length && j < t.length) {
    if (t[j] === '\u0001') { j = t.indexOf('\u0002', j) + 1; continue; }
    j++; k++;
  }
  return { bi, off: Math.min(t.length, j) };
}

async function onSel() {
  if (P.busy) return;
  P.busy = true;
  try {
    if (!st.blocks.length) return;
    if (Date.now() < P.navUntil) { P.navUntil = 0; return; }
    const cur = await cursor();
    let hit = findBlock(cur.para, cur.off);
    if (!hit && Date.now() - P.rereadAt > 3000) { await readBrief(); hit = findBlock(cur.para, cur.off); }
    if (!hit) { status('This paragraph has changed since the panel read the brief. Click ↻ to re-read it.'); return; }
    P.lastBlock = hit.bi;
    const inside = st.cites.filter(c => c.block === hit.bi && (c.from ?? c.s) <= hit.off && hit.off <= c.e).sort((a, b) => (a.e - a.s) - (b.e - b.s));
    if (!inside.length) { status(st.sel >= 0 ? 'Cursor is not in a cite. Showing the last one.' : 'Put the cursor in a cite.'); return; }
    status('');
    const f = CC.pageAt(inside[0], hit.off - inside[0].s);
    if (inside[0].i !== st.sel || f !== st.focus) { st.focus = f; select(inside[0].i, false, true); }
  } catch (e) {
    status('Could not read the cursor position: ' + (e && e.message || e));
  } finally { P.busy = false; }
}

/* Find a cite in the Word document (body or footnote) and return its range in ctx. */
async function rangeOf(ctx, c) {
  const b = st.blocks[c.block];
  const text = c.text.slice(0, 250);
  // which occurrence of this text, counting from the start of the same story
  let occ = 0;
  for (let i = 0; i <= c.block; i++) {
    const x = st.blocks[i];
    if ((b.kind === 'fn') !== (x.kind === 'fn') || (b.kind === 'fn' && x.fnId !== b.fnId)) continue;
    const t = x.text.replace(/\u0001\d+\u0002/g, '');
    const upto = i === c.block ? x.text.slice(0, c.s).replace(/\u0001\d+\u0002/g, '') : t;
    let k = upto.indexOf(text);
    while (k >= 0) { occ++; k = upto.indexOf(text, k + 1); }
  }
  let scope;
  if (b.kind === 'fn') {
    const notes = ctx.document.body.footnotes;
    notes.load('items');
    await ctx.sync();
    const note = notes.items[(st.fnNum[b.fnId] || 1) - 1];
    if (!note) throw new Error('footnote not found');
    scope = note.body;
  } else scope = ctx.document.body;
  const found = scope.search(text, { matchCase: true });
  found.load('items');
  await ctx.sync();
  return found.items[occ] || found.items[found.items.length - 1] || null;
}

async function selectInWord(c) {
  try {
    await Word.run(async ctx => {
      const r = await rangeOf(ctx, c);
      if (r) { r.select(); await ctx.sync(); }
    });
  } catch (e) { status('Could not move the cursor to that cite in Word. Click it in the brief.'); }
}

async function commentInWord(c, note) {
  try {
    await Word.run(async ctx => {
      const r = await rangeOf(ctx, c);
      if (!r) throw new Error('not found');
      r.insertComment('Cite check: ' + (note || 'flagged'));
      await ctx.sync();
    });
    status('Comment added in the brief.');
  } catch (e) { status('Could not add a Word comment here. Your note is still saved in the panel.'); }
}

/* ---------- panel rendering ---------- */
function headerButtons() {
  const c = st.cites[st.sel], m = c ? mark(c) : {};
  const hv = $('#hv'), hf = $('#hflag');
  if (!hv) return;
  hv.disabled = hf.disabled = !c;
  hv.textContent = m.s === 'ok' ? '✓ Verified' : 'Mark verified';
  hv.classList.toggle('on', m.s === 'ok');
  hf.textContent = m.s === 'flag' ? '⚑ Flagged' : 'Flag';
  hf.classList.toggle('on', m.s === 'flag');
  $('#hcite').textContent = c ? c.text : 'No cite selected';
}
function refreshStats() {
  headerButtons();
  const total = st.cites.length, ok = st.cites.filter(c => mark(c).s === 'ok').length, fl = st.cites.filter(c => mark(c).s === 'flag').length;
  $('#n-ok').textContent = ok; $('#n-all').textContent = total;
  $('#bar').style.width = (total ? 100 * ok / total : 0) + '%';
  $('#n-flag').textContent = fl ? ` · ${fl} flagged` : '';
  const have = st.list.length, ns = Object.keys(st.stats).length;
  $('#loaded').textContent = [have ? `${have} case${have > 1 ? 's' : ''}` : 'no cases', ns ? `${ns} statute${ns > 1 ? 's' : ''}/rule${ns > 1 ? 's' : ''}` : '', st.records.length ? st.records.map(r => CC.recLabel(r.rec, r.vol, r.lo) + '–' + r.hi).join(', ') : 'no record'].filter(Boolean).join(' · ');
}

function renderEmptySource() {
  if (st.sel >= 0) return;
  const keys = {};
  st.cites.forEach(c => { if (c.type === 'full' && !srcFor(c)) keys[c.key] = keys[c.key] || c; });
  const miss = Object.values(keys);
  const sk = {}; st.cites.forEach(c => { if (c.type === 'statute' && c.key && !c.bare && !statFor(c)) sk[c.key] = sk[c.key] || c; });
  const missS = Object.values(sk);
  $('#src').innerHTML = `<div class="empty">
    ${needHTML()}
    <h2>Put the cursor in a cite.</h2>
    <p>The cited page shows here, with the page before and after and the quoted words highlighted. ${st.cites.length} cites found in this brief.</p>
    <ol class="steps">
      <li>Add the Lexis Word files and the ER PDF with the buttons above. The panel remembers them for this brief.</li>
      <li>Click into any cite in the brief.</li>
      <li>Mark it verified or flag it, then Next › moves the cursor to the next cite.</li>
    </ol>
    ${st.skipped.length ? `<p class="note">Not read: ${st.skipped.map(esc).join(', ')}</p>` : ''}
    ${miss.length ? `<details><summary>${miss.length} cited cases with no file yet</summary><ul class="missing">${miss.map(c => `<li>${esc(c.name || '')}${c.name ? ', ' : ''}${esc(c.vol + ' ' + c.rep + ' ' + c.first)}</li>`).join('')}</ul></details>` : ''}
    ${missS.length ? `<details><summary>${missS.length} cited statutes and rules with no file yet</summary><ul class="missing">${missS.map(c => `<li>${esc(c.text)}</li>`).join('')}</ul></details>` : ''}
    <p class="note">Files are read inside this panel on your Mac. Nothing is uploaded.</p></div>`;
}

function renderAll() {
  refreshStats();
  if (st.sel >= 0) renderSource(); else renderEmptySource();
}

/* ---------- actions ---------- */
function select(i, scroll, keepFocus) {
  st.sel = i;
  if (!keepFocus) st.focus = null;
  refreshStats();
  renderSource();
  // panel-only extras on the card
  const c = st.cites[i], m = mark(c);
  if (m.s === 'flag') {
    const ta = $('#note');
    if (ta && !$('#b-comment')) ta.insertAdjacentHTML('afterend', '<div class="more"><button class="chip" id="b-comment">Put this note in a Word comment</button></div>');
  }
}
function step(d) {
  if (!st.cites.length) return;
  let i = st.sel;
  for (let n = 0; n < st.cites.length; n++) {
    i += d;
    if (i < 0 || i >= st.cites.length) return;
    if (inFilter(st.cites[i])) { select(i); P.navUntil = Date.now() + 1500; selectInWord(st.cites[i]); return; }
  }
}
function setMark(s) {
  const c = st.cites[st.sel]; if (!c) return;
  const m = st.marks[c.id] || {};
  m.s = m.s === s ? undefined : s; m.at = Date.now(); m.x = c.x; delete m.stale;
  if (!m.s && !m.note) delete st.marks[c.id]; else st.marks[c.id] = m;
  saveMarks(); select(st.sel);
  if (s === 'flag' && m.s === 'flag') { const n = $('#note'); if (n) n.focus(); }
}

/* ---------- remembered source files (IndexedDB, this Mac only) ---------- */
const idb = () => new Promise((ok, no) => {
  const r = indexedDB.open('cite-checker', 1);
  r.onupgradeneeded = () => r.result.createObjectStore('files');
  r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error);
});
async function idbDo(mode, fn) {
  const db = await idb();
  return new Promise((ok, no) => {
    const tx = db.transaction('files', mode), store = tx.objectStore('files');
    const out = fn(store);
    tx.oncomplete = () => ok(out && out.result); tx.onerror = () => no(tx.error);
  });
}
async function rememberFiles(files) {
  try {
    const list = (await idbDo('readonly', s => s.get(P.docKey))) || [];
    for (const f of files) {
      if (!/\.(docx|pdf|txt)$/i.test(f.name) || /^\.|^~\$/.test(f.name)) continue;
      const data = await f.arrayBuffer();
      const k = list.findIndex(x => x.name === f.name);
      if (k >= 0) list[k] = { name: f.name, data }; else list.push({ name: f.name, data });
    }
    await idbDo('readwrite', s => s.put(list, P.docKey));
    return true;
  } catch (e) { return false; }
}
async function restoreFiles() {
  try {
    const list = (await idbDo('readonly', s => s.get(P.docKey))) || [];
    if (list.length) { status(`Loading ${list.length} saved file${list.length > 1 ? 's' : ''}…`); await addFiles(list.map(x => new File([x.data], x.name)), 'source'); status(''); }
  } catch (e) { status(''); }
}
async function forgetFiles() {
  try { await idbDo('readwrite', s => s.delete(P.docKey)); } catch (e) {}
  st.list = []; st.srcs = {}; st.stats = {}; st.records = []; st.recIndex = []; st.walks.clear(); st.skipped = []; st.need = [];
  renderAll();
  status('Saved files cleared for this brief.');
}

/* ---------- wiring ---------- */
$('#src').addEventListener('click', e => {
  const id = e.target.closest('button')?.id;
  if (needClick(e)) return;
  if (id === 'b-renum') return renumber();
  if (id && /^z-/.test(id)) return zoom(id);
  if (id === 'b-ok') setMark('ok');
  else if (id === 'b-flag') setMark('flag');
  else if (id === 'b-next') step(1);
  else if (id === 'b-comment') { const c = st.cites[st.sel]; commentInWord(c, mark(c).note); }
  else if (id === 'b-before' || id === 'b-after') {
    const x = st.extra[st.sel] = st.extra[st.sel] || { b: 0, a: 0 };
    if (id === 'b-before') x.b++; else x.a++;
    const top = $('#src').scrollTop;
    if ($('#src .pdfpage')) st.keepScroll = id === 'b-before' ? 'top' : top;
    renderSource();
    if (id === 'b-after') { $('#src').scrollTop = top; } else { $('#src').scrollTop = 0; }
  }
});
$('#src').addEventListener('input', e => {
  if (e.target.id !== 'note') return;
  const c = st.cites[st.sel]; const m = st.marks[c.id] = st.marks[c.id] || {};
  m.x = c.x; m.note = e.target.value; saveMarks();
});
$('#prev').onclick = () => step(-1);
if ($('#hv')) { $('#hv').onclick = () => setMark('ok'); $('#hflag').onclick = () => setMark('flag'); $('#hnext').onclick = () => step(1); }
$('#next').onclick = () => step(1);
$('#filter').onchange = () => refreshStats();
$('#reload').onclick = async () => { await readBrief(); renderAll(); onSel(); };
$('#forget').onclick = () => forgetFiles();
document.addEventListener('keydown', e => {
  if (/TEXTAREA|INPUT|SELECT/.test(e.target.tagName) || e.metaKey || e.ctrlKey || e.altKey) return;
  const k = e.key.toLowerCase();
  if (k === 'j' || k === 'n') { e.preventDefault(); step(1); }
  else if (k === 'k' || k === 'p') { e.preventDefault(); step(-1); }
  else if (k === 'v') { e.preventDefault(); setMark('ok'); }
  else if (k === 'f') { e.preventDefault(); setMark('flag'); }
  else if ((k === '-' || k === '=' || k === '+' || k === '0') && $('#src .pdfpage')) { e.preventDefault(); zoom(k === '-' ? 'z-out' : k === '0' ? 'z-page' : 'z-in'); }
});
const takeFiles = async (files) => {
  await addFiles(files, 'source');
  if (!await rememberFiles(files)) status('These files work now, but were too large to save. Add them again next time you open the panel.');
};
$('#in-src').onchange = e => { takeFiles([...e.target.files]); e.target.value = ''; };
$('#in-dir').onchange = e => { takeFiles([...e.target.files]); e.target.value = ''; };
document.addEventListener('dragover', e => e.preventDefault());
document.addEventListener('drop', e => { e.preventDefault(); takeFiles([...e.dataTransfer.files]); });
let rz; window.addEventListener('resize', () => { clearTimeout(rz); rz = setTimeout(() => { if (document.querySelector('#src .pdfpage')) renderSource(); }, 250); });

Office.onReady(async info => {
  if (info.host !== Office.HostType.Word) { status('Open this panel inside Word.'); return; }
  P.docKey = docKeyFrom(Office.context.document.url);
  $('#docname').textContent = P.docKey;
  try { await readBrief(); } catch (e) { status('Could not read the brief: ' + (e && e.message || e)); return; }
  await restoreFiles();
  renderAll();
  Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, () => {
    clearTimeout(P.onSelTimer); P.onSelTimer = setTimeout(onSel, 120);
  });
  onSel();
});
window.__cc = { st, addFiles, P, findBlock };

}
