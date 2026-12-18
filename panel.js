{
const $ = s => document.querySelector(s);
const esc = s => String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const st = { briefName: '', blocks: [], cites: [], fnNum: {}, srcs: {}, list: [], sel: -1, marks: {}, extra: {}, walks: new Map(), skipped: [], records: [], recIndex: [] };

/* ---------- saved marks (this browser only) ---------- */
const loadMarks = () => { try { st.marks = JSON.parse(localStorage.getItem('cc:' + st.briefName) || '{}'); } catch (e) { st.marks = {}; } };
const saveMarks = () => { try { localStorage.setItem('cc:' + st.briefName, JSON.stringify(st.marks)); } catch (e) {} };

/* ---------- loading files ---------- */
const PDFJS = 'lib/';
const loadScript = src => new Promise((ok, no) => { const s = document.createElement('script'); s.src = src; s.onload = ok; s.onerror = no; document.head.appendChild(s); });
let pdfReady = null;
const pdfLib = () => pdfReady = pdfReady || loadScript(PDFJS + 'pdf.min.js').then(() => {
  window.pdfjsLib.GlobalWorkerOptions.workerSrc = PDFJS + 'pdf.worker.min.js';
  return window.pdfjsLib;
});
function busy(msg) { $('#src').innerHTML = `<div class="empty"><h2>Reading files…</h2><p>${esc(msg)}</p></div>`; }

async function addRecord(f) {
  if (/\.txt$/i.test(f.name)) return CC.parseRecordText(f.name, await f.text());
  const lib = await pdfLib();
  const pdf = await lib.getDocument({ data: new Uint8Array(await f.arrayBuffer()) }).promise;
  const pd = [];
  for (let i = 1; i <= pdf.numPages; i++) {
    if (i % 10 === 1) busy(`${f.name}: page ${i} of ${pdf.numPages}`);
    const pg = await pdf.getPage(i);
    const tc = await pg.getTextContent();
    pd.push({ ...CC.pdfPageText(tc.items), index: i });
  }
  const r = CC.parseRecordPdf(f.name, pd);
  if (r) r.pdf = pdf;
  return r;
}

async function addFiles(files, mode) {
  let briefSet = false;
  for (const f of files) {
    if (/^\.|^~\$/.test(f.name)) continue;
    if (/\.(pdf|txt)$/i.test(f.name)) {
      let r = null;
      try { busy(f.name); r = await addRecord(f); } catch (e) { r = null; }
      if (!r) { st.skipped.push(f.name + (/\.pdf$/i.test(f.name) ? ' (no ER page stamps found)' : '')); continue; }
      st.records = st.records.filter(x => x.file !== f.name);
      st.records.push(r);
      st.recIndex = st.records.flatMap(x => CC.recordIndex(x)).sort((p, q) => p.start - q.start);
      continue;
    }
    if (!/\.docx$/i.test(f.name)) { st.skipped.push(f.name); continue; }
    let doc;
    try { doc = await CC.readDocx(JSZip, await f.arrayBuffer()); } catch (e) { st.skipped.push(f.name); continue; }
    const lexis = doc.paras.some(p => p.trim() === 'Reporter');
    const asBrief = false && mode === 'brief' || (mode === 'auto' && !lexis && !CC.citeInName(f.name) && !briefSet && (/brief/i.test(f.name) || (!st.briefName && files.length === 1)));
    if (asBrief) { setBrief(f.name, doc); briefSet = true; continue; }
    const s = CC.parseSource(f.name, doc);
    if (s.kind === 'other') { st.skipped.push(f.name); continue; }
    st.list = st.list.filter(x => x.file !== f.name);
    st.list.push(s);
    s.cites.forEach(c => { st.srcs[c.key] = s; });
  }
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
  return;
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
function recPageFor(n) {
  for (const r of st.records) if (r.pages[n]) return { r, p: r.pages[n] };
  return null;
}
const recDoc = n => st.recIndex.filter(e => e.start <= n).slice(-1)[0];
const hasSource = c => c.type === 'record' ? !!recPageFor(c.pin && c.pin.page) : c.type !== 'statute' && !!srcFor(c);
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

function textWithMarks(raw, from, to, marks) {
  // raw slice [from,to) with highlight ranges (absolute offsets) and Lexis tokens cleaned up
  let h = '', open = false;
  for (let j = from; j < to; j++) {
    const inM = marks.some(([a, b]) => j >= a && j < b);
    if (inM !== open) { h += inM ? '<mark>' : '</mark>'; open = inM; }
    const ch = raw[j];
    if (ch === '\u0001') {
      const e = raw.indexOf('\u0002', j);
      const id = raw.slice(j + 1, e);
      h += `<sup>${esc(st.curSrc ? CC.noteNum(st.curSrc, id) : id)}</sup>`;
      j = e; continue;
    }
    if (ch === 'H' || ch === '[') { const t = raw.slice(j, j + 16).match(/^(?:HN\d+\[\[\]\]|\[\*+\d+\]\s?)/); if (t) { j += t[0].length - 1; continue; } }
    h += esc(ch);
  }
  if (open) h += '</mark>';
  return h;
}

function renderWindow(c, s, walk, lo, hi, pins, frags) {
  const ps = [], notesHere = [];
  let started = false;
  walk.forEach(pcs => {
    if (!pcs) return;
    const live = pcs.some(x => (x.t && x.t.trim() && x.page >= lo && x.page <= hi) || (x.marker >= lo && x.marker <= hi));
    if (!live) return;
    let raw = '';
    pcs.forEach(x => { if (x.t != null) { x.o = raw.length; raw += x.t; } });
    const marks = CC.marksIn(raw, frags);
    let h = '';
    pcs.forEach(x => {
      if (x.marker != null) { h += `<span class="pg${pins(x.marker) ? ' pin' : ''}">p. ${esc(pgLabel(c, x.marker))}</span>`; if (x.marker >= lo) started = true; return; }
      if (!x.t) return;
      if (!started && x.t.trim() && x.page >= lo) { h += `<span class="pg${pins(x.page) ? ' pin' : ''}">p. ${esc(pgLabel(c, x.page))}${x.page === walk.firstPage ? '' : ', cont.'}</span>`; started = true; }
      const cls = x.page < lo || x.page > hi ? 'out' : pins(x.page) ? 'on' : 'near';
      h += `<span class="${cls}">${textWithMarks(raw, x.o, x.o + x.t.length, marks)}</span>`;
      if (x.page >= lo && x.page <= hi) for (const m of x.t.matchAll(/\u0001(\d+)\u0002/g)) notesHere.push(m[1]);
    });
    ps.push(`<p>${h}</p>`);
  });
  const fn = notesHere.map(id => {
    const raw = (s.notes[id] || []).join('\n');
    return `<p>${textWithMarks(raw, 0, raw.length, CC.marksIn(raw, frags)).replace(/\n/g, '<br>')}</p>`;
  }).join('');
  return ps.join('') + (fn ? `<div class="fns"><div class="wtitle">Footnotes on these pages</div>${fn}</div>` : '');
}

function quoteReport(c, s, walk, inPin) {
  if (!c.quotes.length) return '';
  const res = CC.locateQuotes(s, walk, c.quotes);
  const rows = res.map(r => {
    const missing = r.frags.filter(f => !f.where.length);
    const pages = [...new Set(r.frags.flatMap(f => f.pages))].sort((a, b) => a - b);
    const notes = [...new Set(r.frags.flatMap(f => f.where.filter(w => w.note).map(w => w.note)))];
    const off = r.frags.filter(f => f.where.length && !f.pages.some(inPin));
    let tag, msg;
    if (!r.frags.length) { tag = '<span class="tag warn">Check</span>'; msg = 'Too short to match automatically.'; }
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
  const doc = c.type === 'record' && c.pin ? recDoc(c.pin.page) : null;
  const name = (s && s.caseName) || c.name || (c.type === 'record' ? (doc ? doc.title : 'Record citation') : c.type === 'statute' ? 'Statute' : 'Citation');
  let h = `<div class="card"><h2>${esc(name)}</h2><p class="citeline">${esc(c.text)}${c.fn ? ` <span class="note">(brief n.${c.fn})</span>` : ''}</p>`;
  if (s) h += `<p class="file">${esc(s.file.replace(/^[0-9a-f]{8}-/, ''))}</p>`;
  else if (doc) h += `<p class="file">ER-${doc.start}${doc.end > doc.start ? '–' + doc.end : ''} · filed ${esc(doc.date)} · Dkt. ${esc(doc.dkt)}</p>`;
  else h += '<p class="file">&nbsp;</p>';
  h += `<div class="actions">
    <button class="btn${m.s === 'ok' ? ' on' : ''}" id="b-ok">${m.s === 'ok' ? '✓ Verified' : 'Mark verified'}</button>
    <button class="btn flag${m.s === 'flag' ? ' on' : ''}" id="b-flag">${m.s === 'flag' ? '⚑ Flagged' : 'Flag'}</button>
    <button class="btn" id="b-next">Next ›</button>
    <span class="kbd">V verify · F flag · J next · K back</span></div>`;
  if (m.s === 'flag' || m.note) h += `<textarea id="note" placeholder="What needs fixing?">${esc(m.note || '')}</textarea>`;
  if (c.idOf) h += `<div class="alert" style="background:var(--okbg);border-color:var(--ink)"><b>Id.</b> is read as referring to <b>${esc(c.idOf)}</b>. Confirm that is the immediately preceding authority.</div>`;
  h += `<div class="box"><h3>What the brief says</h3>${propHTML(c)}</div>`;

  if (c.type === 'record') {
    h += recordView(c);
  } else if (c.type === 'statute') {
    h += `<div class="alert">Statute files are not matched yet. Send a sample Lexis statute file and this will open to the section.</div>`;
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
  const firstPin = $('#src .text mark') || $('#src .rectext:not(.near)') || $('#src .text .pg.pin') || $('#src .wtitle .pg.pin') || $('#src .text .on');
  if (firstPin) firstPin.scrollIntoView({ block: 'center' });
  $('#src').scrollTop = Math.max(0, $('#src').scrollTop - 40);
}

/* ---------- record pages ---------- */
function recordView(c) {
  if (!st.records.length) return `<div class="alert">No excerpts of record loaded. Add the ER as a PDF and ${esc(c.text)} will open to that page.</div>`;
  const ranges = c.pin.ranges && c.pin.ranges.length ? c.pin.ranges : [[c.pin.page, c.pin.end]];
  const inPin = p => ranges.some(([a, b]) => p >= a && p <= b);
  const sibs = st.cites.filter(x => x.group === c.group && x.type === 'record' && x !== c);
  const inSib = p => sibs.some(x => (x.pin.ranges || [[x.pin.page, x.pin.end]]).some(([a, b]) => p >= a && p <= b));
  let h = '';
  const missing = []; ranges.forEach(([a, b]) => { for (let p = a; p <= b; p++) if (!recPageFor(p)) missing.push(p); });
  if (missing.length) h += `<div class="alert"><b>ER-${missing.join(', ER-')} is not in the loaded record.</b> Loaded: ${st.records.map(r => `ER-${r.lo}–${r.hi}`).join(', ')}.</div>`;
  // a cited range that crosses into another document
  const docs = [...new Set(ranges.flatMap(([a, b]) => [recDoc(a), recDoc(b)]).filter(Boolean))];
  if (docs.length > 1) h += `<div class="alert">This cite runs across more than one document: ${docs.map(d => esc(d.title)).join('; ')}.</div>`;
  if (c.quotes.length) {
    const res = CC.locateRecordQuotes(st.records, c.quotes);
    const lab = ps => ps.map(p => 'ER-' + p).join(', ');
    h += `<div class="box"><h3>Quoted language</h3>${res.map(r => {
      const pages = [...new Set(r.frags.flatMap(f => f.pages))].sort((x, y) => x - y);
      const miss = r.frags.filter(f => !f.where.length);
      let tag, msg;
      if (!r.frags.length) { tag = 'warn">Check'; msg = 'Too short to match automatically.'; }
      else if (miss.length === r.frags.length) { tag = 'bad">Not found'; msg = 'Not found word for word in the loaded record.'; }
      else if (miss.length) { tag = 'bad">Partly found'; msg = 'Not found word for word: ' + miss.map(f => `“${esc(f.frag)}”`).join(', ') + '.'; }
      else if (r.frags.every(f => f.pages.some(inPin))) { tag = 'good">On page'; msg = `Found on ${lab(pages.filter(inPin))}.`; }
      else if (r.frags.every(f => f.pages.some(p => inPin(p) || inSib(p)))) { tag = 'warn">Other cited page'; msg = `Not on ${esc(c.text)}. Found on ${lab(pages.filter(inSib))}, which is also cited here.`; }
      else { tag = 'warn">Other page'; msg = `Found on ${lab(pages.slice(0, 8))}${pages.length > 8 ? ' and others' : ''}, not the cited page.`; }
      if (r.frags.some(f => f.where.some(w => w.spans))) msg += ' Runs over the page break.';
      return `<div class="q"><span class="tag ${tag}</span><div><i>“${esc(r.quote)}”</i><br><span class="note">${msg}</span></div></div>`;
    }).join('')}</div>`;
  }
  const extra = st.extra[c.i] || { b: 0, a: 0 };
  const lo = Math.min(...ranges.map(r => r[0])) - 1 - extra.b, hi = Math.max(...ranges.map(r => r[1])) + 1 + extra.a;
  const frags = c.quotes.flatMap(CC.fragments);
  h += `<div class="more"><button class="chip" id="b-before">Show an earlier page</button></div>`;
  for (let n = lo; n <= hi; n++) {
    const got = recPageFor(n); if (!got) continue;
    const marks = frags.length ? CC.recordMarks(got.p, recPageFor(n - 1)?.p, recPageFor(n + 1)?.p, frags) : [];
    const d = recDoc(n);
    h += `<div class="wtitle"><span class="pg${inPin(n) ? ' pin' : ''}">ER-${n}</span>${d ? esc(d.title) : ''}</div>`;
    if (got.r.pdf) h += `<div class="pdfpage${inPin(n) ? ' cited' : ''}" data-n="${n}" data-marks="${esc(JSON.stringify(marks))}"><div class="note" style="padding:12px">Loading page…</div></div>`;
    else h += `<div class="text rectext${inPin(n) ? '' : ' near'}">${recText(got.p, marks)}</div>`;
  }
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
  for (const el of els) {
    const got = recPageFor(+el.dataset.n); if (!got) continue;
    const page = await got.r.pdf.getPage(got.p.index);
    if (token !== paintToken) return;
    const base = page.getViewport({ scale: 1 });
    const vp = page.getViewport({ scale: Math.max(0.5, (el.clientWidth || 700) / base.width) });
    el.style.height = vp.height + 'px';
    jobs.push({ el, got, page, vp });
  }
  // 2. Land on the first cited page, with its ER label just in view.
  const pane = $('#src');
  const target = els.find(x => x.classList.contains('cited'));
  const label = target && target.previousElementSibling;
  const keep = st.keepScroll; st.keepScroll = null;
  if (keep === 'top') pane.scrollTop = 0;
  else if (typeof keep === 'number') pane.scrollTop = keep;
  else if (label) pane.scrollTop += label.getBoundingClientRect().top - pane.getBoundingClientRect().top - 12;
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
      if (box) {
        const pr = pane.getBoundingClientRect(), br = box.getBoundingClientRect();
        if (br.bottom > pr.bottom - 40) pane.scrollTop += br.top - pr.top - pr.height / 3;
      }
    }
  }
}

/* ---------- Word panel: brief comes from the open document ---------- */
const P = { docKey: '', lastBlock: -1, rereadAt: 0, busy: false, onSelTimer: null };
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
  st.blocks.forEach(b => { b.key = letters(b.text.replace(/\u0001\d+\u0002/g, '')); });
  if (keepSel) { const c = st.cites.find(x => x.id === keepSel); if (c) st.sel = c.i; }
  P.rereadAt = Date.now();
  status('');
  refreshStats();
}
const letters = t => t.toLowerCase().replace(/[^a-z]/g, '');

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
  const hits = [];
  st.blocks.forEach((b, i) => { if (b.kind !== 'front' && b.key === key) hits.push(i); });
  if (!hits.length) return null;
  const bi = hits.sort((a, b) => Math.abs(a - P.lastBlock) - Math.abs(b - P.lastBlock))[0];
  const want = letters(paraText.slice(0, off)).length;
  const t = st.blocks[bi].text;
  let n = 0, j = 0;
  for (; j < t.length && n < want; j++) {
    if (t[j] === '\u0001') { j = t.indexOf('\u0002', j); continue; }
    if (/[a-z]/i.test(t[j])) n++;
  }
  // step over any non-letters right after the last counted letter only if the cursor was past them
  const trail = paraText.slice(0, off).match(/[^A-Za-z]*$/)[0].length;
  return { bi, off: Math.min(t.length, j + trail) };
}

async function onSel() {
  if (P.busy) return;
  P.busy = true;
  try {
    if (!st.blocks.length) return;
    const cur = await cursor();
    let hit = findBlock(cur.para, cur.off);
    if (!hit && Date.now() - P.rereadAt > 3000) { await readBrief(); hit = findBlock(cur.para, cur.off); }
    if (!hit) { status('This paragraph has changed since the panel read the brief. Click ↻ to re-read it.'); return; }
    P.lastBlock = hit.bi;
    const inside = st.cites.filter(c => c.block === hit.bi && c.s <= hit.off && hit.off <= c.e).sort((a, b) => (a.e - a.s) - (b.e - b.s));
    if (!inside.length) { status(st.sel >= 0 ? 'Cursor is not in a cite. Showing the last one.' : 'Put the cursor in a cite.'); return; }
    status('');
    if (inside[0].i !== st.sel) select(inside[0].i);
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
function refreshStats() {
  const total = st.cites.length, ok = st.cites.filter(c => mark(c).s === 'ok').length, fl = st.cites.filter(c => mark(c).s === 'flag').length;
  $('#n-ok').textContent = ok; $('#n-all').textContent = total;
  $('#bar').style.width = (total ? 100 * ok / total : 0) + '%';
  $('#n-flag').textContent = fl ? ` · ${fl} flagged` : '';
  const have = st.list.length;
  $('#loaded').textContent = [have ? `${have} case${have > 1 ? 's' : ''}` : 'no cases', st.records.length ? st.records.map(r => `ER-${r.lo}–${r.hi}`).join(', ') : 'no ER'].join(' · ');
}

function renderEmptySource() {
  if (st.sel >= 0) return;
  const keys = {};
  st.cites.forEach(c => { if (c.type === 'full' && !srcFor(c)) keys[c.key] = keys[c.key] || c; });
  const miss = Object.values(keys);
  $('#src').innerHTML = `<div class="empty">
    <h2>Put the cursor in a cite.</h2>
    <p>The cited page shows here, with the page before and after and the quoted words highlighted. ${st.cites.length} cites found in this brief.</p>
    <ol class="steps">
      <li>Add the Lexis Word files and the ER PDF with the buttons above. The panel remembers them for this brief.</li>
      <li>Click into any cite in the brief.</li>
      <li>Mark it verified or flag it, then Next › moves the cursor to the next cite.</li>
    </ol>
    ${st.skipped.length ? `<p class="note">Not read: ${st.skipped.map(esc).join(', ')}</p>` : ''}
    ${miss.length ? `<details><summary>${miss.length} cited cases with no file yet</summary><ul class="missing">${miss.map(c => `<li>${esc(c.name || '')}${c.name ? ', ' : ''}${esc(c.vol + ' ' + c.rep + ' ' + c.first)}</li>`).join('')}</ul></details>` : ''}
    <p class="note">Files are read inside this panel on your Mac. Nothing is uploaded.</p></div>`;
}

function renderAll() {
  refreshStats();
  if (st.sel >= 0) renderSource(); else renderEmptySource();
}

/* ---------- actions ---------- */
function select(i) {
  st.sel = i;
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
    if (inFilter(st.cites[i])) { select(i); selectInWord(st.cites[i]); return; }
  }
}
function setMark(s) {
  const c = st.cites[st.sel]; if (!c) return;
  const m = st.marks[c.id] || {};
  m.s = m.s === s ? undefined : s; m.at = Date.now();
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
  } catch (e) { /* remembering is a convenience only */ }
}
async function restoreFiles() {
  try {
    const list = (await idbDo('readonly', s => s.get(P.docKey))) || [];
    if (list.length) { status(`Loading ${list.length} saved file${list.length > 1 ? 's' : ''}…`); await addFiles(list.map(x => new File([x.data], x.name)), 'source'); status(''); }
  } catch (e) { status(''); }
}
async function forgetFiles() {
  try { await idbDo('readwrite', s => s.delete(P.docKey)); } catch (e) {}
  st.list = []; st.srcs = {}; st.records = []; st.recIndex = []; st.walks.clear(); st.skipped = [];
  renderAll();
  status('Saved files cleared for this brief.');
}

/* ---------- wiring ---------- */
$('#src').addEventListener('click', e => {
  const id = e.target.closest('button')?.id;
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
  m.note = e.target.value; saveMarks();
});
$('#prev').onclick = () => step(-1);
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
});
const takeFiles = async (files) => { await rememberFiles(files); await addFiles(files, 'source'); };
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
