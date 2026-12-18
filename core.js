/* Cite checker engine: reads .docx files, finds citations in a brief,
   maps pin cites to Lexis star pages, and matches quoted language. */
const CC = (() => {
  const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
  const dec = s => s.replace(/&(#x?[0-9a-f]+|\w+);/gi, (m, e) => {
    if (e[0] === '#') return String.fromCodePoint(e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10));
    return ENT[e] ?? m;
  });

  /* Paragraph text from WordprocessingML. Footnote references become \u0001id\u0002. */
  function paras(xml) {
    const out = [];
    const re = /<w:p\b[^>]*?(?:\/>|>([\s\S]*?)<\/w:p>)/g;
    let m;
    while ((m = re.exec(xml))) {
      const body = m[1] || '';
      let t = '';
      const tr = /<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>|<w:(tab|br|cr)\b[^>]*\/>|<w:footnoteReference\b[^>]*w:id="(\d+)"[^>]*\/>|<w:noBreakHyphen\/>/g;
      let k, skipMark = false;
      while ((k = tr.exec(body))) {
        if (k[1] !== undefined) { if (skipMark) { skipMark = false; continue; } t += dec(k[1]); }
        else if (k[2]) t += k[2] === 'tab' ? '\t' : ' ';
        else if (k[3]) { t += '\u0001' + k[3] + '\u0002'; skipMark = /customMarkFollows="(1|true)"/.test(k[0]); }
        else t += '-';
      }
      out.push(t);
    }
    return out;
  }

  function footnotes(xml) {
    const map = {};
    if (!xml) return map;
    const re = /<w:footnote\b([^>]*)>([\s\S]*?)<\/w:footnote>/g;
    let m;
    while ((m = re.exec(xml))) {
      const id = (m[1].match(/w:id="(-?\d+)"/) || [])[1];
      if (/w:type="(separator|continuationSeparator|continuationNotice)"/.test(m[1])) continue;
      map[id] = paras(m[2]).filter(p => p.trim());
    }
    return map;
  }

  async function readDocx(JSZip, buf) {
    const zip = await JSZip.loadAsync(buf);
    const get = n => zip.file(n) ? zip.file(n).async('string') : Promise.resolve(null);
    const [doc, fn] = await Promise.all([get('word/document.xml'), get('word/footnotes.xml')]);
    if (!doc) throw new Error('Not a Word document');
    return { paras: paras(doc), notes: footnotes(fn) };
  }

  /* ---------- Reporters ---------- */
  const REP = [
    "U\\.\\s?S\\.", "S\\.\\s?Ct\\.", "L\\.\\s?Ed\\.\\s?2d", "L\\.\\s?Ed\\.",
    "F\\.\\s?(?:2d|3d|4th)", "F\\.\\s?Supp\\.\\s?(?:2d|3d)?", "F\\.\\s?App[’']x", "F\\.",
    "Cal\\.\\s?App\\.\\s?(?:2d|3d|4th|5th)", "Cal\\.\\s?App\\.", "Cal\\.\\s?(?:2d|3d|4th|5th)", "Cal\\.",
    "Cal\\.\\s?Rptr\\.\\s?(?:2d|3d)?", "P\\.\\s?(?:2d|3d)", "So\\.\\s?(?:2d|3d)", "B\\.R\\.", "F\\.R\\.D\\.",
    "U\\.S\\.\\s?App\\.\\s?LEXIS", "U\\.S\\.\\s?Dist\\.\\s?LEXIS", "Cal\\.\\s?App\\.\\s?(?:Unpub\\.\\s?)?LEXIS", "Cal\\.\\s?LEXIS", "U\\.S\\.\\s?LEXIS", "WL"
  ];
  const REPX = '(?:' + REP.join('|') + ')';
  const RNG = '\\*?\\d+(?:\\s*[–-]\\s*\\*?\\d+)?(?:\\s*(?:&\\s*)?nn?\\.\\s?\\d+(?:\\s*[–-]\\s*\\d+)?)?';
  const PIN = '(?:at\\s+)?' + RNG + '(?:(?:,|\\s*&|\\s+and)\\s*' + RNG + '(?![\\d.]*\\s*(?:' + 'U\\.|F\\.|S\\.|Cal|P\\.|WL|L\\.)))*';
  const repKey = r => r.replace(/[\s.’']/g, '').toLowerCase();
  const caseKey = (v, r, p) => v + ' ' + repKey(r) + ' ' + p;

  const RX = {
    full: new RegExp('\\b(\\d{1,4})\\s+(' + REPX + ')\\s+(\\d{1,7})(?:,\\s*(' + PIN + '))?', 'g'),
    short: new RegExp('\\b(\\d{1,4})\\s+(' + REPX + ')\\s+at\\s+(' + PIN.replace('(?:at\\s+)?', '') + ')', 'g'),
    id: /\b([Ii]d\.)(?:,?\s+at\s+(\*?\d+(?:\s*[–-]\s*\*?\d+)?(?:\s*nn?\.\s?\d+)?))?/g,
    er: /\b(?:(\d{1,2})-)?(ER|SER|FER|CR|RT|CT|AOB)[-\s]?(\d{1,5})(?:\s*[–-]\s*(\d{1,5}))?\b/g,
    stat: /\b(\d{1,2})\s+U\.\s?S\.\s?C\.\s+(?:§§?|sections?)\s*(\d+[A-Za-z]*(?:[.-]\d+[A-Za-z]*)*(?:\([\w]+\))*)/g
  };

  function parsePin(s) {
    if (!s) return null;
    s = s.replace(/^at\s+/, '');
    const ranges = [];
    let note = null;
    s.split(/,|&|\band\b/).forEach(part => {
      const fn = part.match(/nn?\.\s?(\d+)/);
      if (fn && note === null) note = +fn[1];
      const nums = (part.replace(/nn?\.\s?[\d–-]+/, '').match(/\d+/g) || []).map(Number);
      if (!nums.length) return;
      let a = nums[0], b = nums[1] ?? a;
      if (nums[1] !== undefined && b < a) { const d = String(b).length; b = +(String(a).slice(0, -d) + String(b)); }
      ranges.push([a, Math.max(a, b)]);
    });
    if (!ranges.length) return note !== null ? { page: null, end: null, note, ranges } : null;
    return { page: ranges[0][0], end: ranges[0][1], note, ranges, raw: s };
  }

  /* ---------- Brief: find body start, then cites ---------- */
  function bodyStart(ps) {
    const clean = ps.map(p => p.replace(/[\u0001\u0002\d]+/g, '').trim());
    const toa = clean.findIndex(t => /^TABLE OF AUTHORITIES$/i.test(t));
    if (toa < 0) return 0;
    for (let i = toa + 1; i < ps.length; i++) {
      const t = clean[i];
      if (t && t === t.toUpperCase() && /[A-Z]{4}/.test(t) && !t.includes('\t') &&
          !/^(CASES|STATUTES|RULES|STATUTES AND RULES|CONSTITUTIONAL PROVISIONS|OTHER AUTHORITIES|FEDERAL CASES|STATE CASES|CALIFORNIA CASES|REGULATIONS|TREATISES|SECONDARY SOURCES)/.test(t)) {
        const nx = ps.slice(i + 1, i + 4).find(p => p.trim());
        if (nx && nx.length > 120 && !nx.includes('\t')) return i;
      }
    }
    return 0;
  }

  /* Each brief block: {kind:'p'|'fn', text, fnId?}. Footnotes follow the paragraph that calls them. */
  function briefBlocks(doc) {
    const start = bodyStart(doc.paras);
    const blocks = [];
    doc.paras.forEach((p, i) => {
      blocks.push({ kind: i < start ? 'front' : 'p', text: p, idx: i });
      if (i >= start) for (const m of p.matchAll(/\u0001(\d+)\u0002/g)) {
        const fp = doc.notes[m[1]];
        if (fp) fp.forEach((t, j) => blocks.push({ kind: 'fn', text: t, fnId: m[1], first: j === 0 }));
      }
    });
    return { blocks, start };
  }

  function findCites(blocks) {
    const cites = [];
    let last = null;          // last authority (for Id.)
    const fulls = {};         // vol+rep -> [{first,key,name}]
    let fnNum = 0, fnMap = {};
    blocks.forEach((b, bi) => {
      if (b.kind === 'front') return;
      if (b.kind === 'fn' && b.first) fnMap[b.fnId] = fnMap[b.fnId] || ++fnNum;
      const t = b.text;
      const hits = [];
      const push = (m, o) => {
        // skip overlaps
        const s = m.index, e = m.index + m[0].length;
        if (hits.some(h => s < h.e && e > h.s)) return;
        hits.push({ s, e, ...o });
      };
      for (const m of t.matchAll(RX.short)) push(m, { type: 'short', vol: m[1], rep: m[2], pin: parsePin(m[3]) });
      for (const m of t.matchAll(RX.full)) push(m, { type: 'full', vol: m[1], rep: m[2], first: +m[3], pin: parsePin(m[4]) });
      for (const m of t.matchAll(RX.id)) push(m, { type: 'id', pin: parsePin(m[2]) });
      for (const m of t.matchAll(RX.er)) push(m, { type: 'record', vol: m[1] || null, rec: m[2], pin: { page: +m[3], end: m[4] ? +m[4] : +m[3] } });
      for (const m of t.matchAll(RX.stat)) push(m, { type: 'statute', title: m[1], sec: m[2].replace(/[.,]$/, '') });
      hits.sort((a, b) => a.s - b.s);
      // "at" short cites written as "Mejia, 69 F.3d at 318" are caught above; extend full cites over "(9th Cir. 1995)".
      hits.forEach((h, k) => {
        if (h.type === 'full') {
          const after = t.slice(h.e).match(/^\s*\([^()]*?\d{4}\)/);
          if (after) h.e += after[0].length;
          // case name before the cite: text back to the previous cite or sentence start
          const prevEnd = k ? hits[k - 1].e : 0;
          const before = t.slice(prevEnd, h.s).replace(/,\s*$/, '');
          const nm = before.match(/((?:[A-Z][\w.'’&-]*|v\.|of|the|and|ex rel\.|in re|In re|de|la|del)(?:\s+(?:[A-Z][\w.'’&-]*|v\.|of|the|and|ex rel\.|de|la|del|for|on|by))*)\s*$/);
          h.name = nm && /v\.|In re/.test(nm[1]) ? nm[1].replace(/^(?:(?:See|Cf\.|But|Accord|E\.g\.|Relying on|Relying|In|Under|Citing|Like|Unlike|And|Also|Compare|With|Following)\s+)+(?=\S+\s+v\.|re\b)/, '').trim() : null;
        }
      });
      hits.forEach(h => {
        let j = h.e, tail = '';
        while (true) {
          const m = t.slice(j).match(/^\s*\(/);
          if (!m) break;
          let d = 0, q = j + m[0].length - 1;
          for (; q < t.length; q++) { if (t[q] === '(') d++; else if (t[q] === ')' && --d === 0) break; }
          tail += t.slice(j, q + 1); j = q + 1;
        }
        h.tail = tail; h.tailEnd = j;
      });
      hits.forEach((h, k) => {
        const c = { block: bi, s: h.s, e: h.e, text: t.slice(h.s, h.e), type: h.type, pin: h.pin, fn: b.kind === 'fn' ? fnMap[b.fnId] : null };
        if (h.type === 'full') {
          c.vol = h.vol; c.rep = h.rep; c.first = h.first; c.key = caseKey(h.vol, h.rep, h.first); c.name = h.name;
          const vk = h.vol + ' ' + repKey(h.rep);
          (fulls[vk] = fulls[vk] || []).some(x => x.key === c.key) || fulls[vk].push({ first: h.first, key: c.key, name: h.name });
          if (!c.pin) c.pin = { page: h.first, end: h.first, note: null, ranges: [[h.first, h.first]], firstOnly: true };
          last = c;
        } else if (h.type === 'short') {
          const vk = h.vol + ' ' + repKey(h.rep);
          const cand = (fulls[vk] || []).filter(x => !h.pin || !h.pin.page || x.first <= h.pin.page).sort((a, b) => b.first - a.first)[0];
          c.vol = h.vol; c.rep = h.rep;
          if (cand) { c.key = cand.key; c.first = cand.first; c.name = cand.name; }
          else c.unresolvedVol = vk;
          last = c;
        } else if (h.type === 'id') {
          if (last) {
            Object.assign(c, { ref: last.type, key: last.key, first: last.first, name: last.name, vol: last.vol, rep: last.rep, rec: last.rec, title: last.title, sec: last.sec });
            if (!c.pin) c.pin = last.pin;
            c.idOf = last.text;
            c.type = last.type === 'record' ? 'record' : last.type === 'statute' ? 'statute' : 'id';
            if (last.type === 'record') c.vol = last.vol;
          }
        } else if (h.type === 'record') {
          c.rec = h.rec; c.vol = h.vol; c.pin.ranges = [[c.pin.page, c.pin.end]]; last = c;
        } else if (h.type === 'statute') {
          c.title = h.title; c.sec = h.sec; last = c;
        }
        // context: the proposition before the cite (shared by a string of cites), plus this cite's own parentheticals
        const prevEnd = k ? Math.max(hits[k - 1].e, hits[k - 1].tailEnd) : 0;
        const nested = k && h.s < hits[k - 1].tailEnd;
        const between = nested ? '' : t.slice(prevEnd, h.s);
        if (k && (nested || !hasWords(between))) { h.group = hits[k - 1].group; h.lead = hits[k - 1].lead; }
        else { h.group = bi + ':' + k; h.lead = between; }
        c.group = h.group;
        c.context = (h.lead + h.tail).replace(/[\u0001\u0002]\d*/g, '');
        c.quotes = quotesIn(c.context);
        cites.push(c);
      });
    });
    return cites;
  }

  // Does the text between two cites state anything, or is it just signals and a case name?
  function hasWords(s) {
    const x = s.replace(/[\u0001\u0002]\d*/g, ' ')
      .replace(/\b(?:see|also|cf|accord|e\.g|but|compare|with|and|citing|quoting|id|at|supra|infra|ex|rel|of|the|in|re|for|on|by|de|la|del|v|nn?)\b\.?/gi, ' ')
      .replace(/\b[A-Z][\w’'.&-]*/g, ' ');
    return /[a-z]{3,}/.test(x);
  }

  function quotesIn(s) {
    const out = [];
    for (const m of s.matchAll(/[“"]([^“”"]{6,}?)[”"]/g)) {
      const q = m[1].trim();
      if (q.split(/\s+/).length >= 2) out.push(q);
    }
    return out;
  }

  /* ---------- Lexis source ---------- */
  function cleanForMatch(s) {
    return s.toLowerCase()
      .replace(/\[\*+\d+\]/g, ' ').replace(/HN\d+\[\[\]\]/gi, ' ').replace(/\u0001\d+\u0002/g, ' ')
      .replace(/[“”"‘’'`]/g, '').replace(/[–—‑-]/g, '-').replace(/\s+/g, ' ');
  }
  function fragments(q) {
    // "[e]ventually" -> "eventually"; other brackets and ellipses split the quote, and a word
    // cut by a bracket ("tend[ed]") is dropped from the piece.
    q = q.replace(/\s*\[sic\]/gi, '').replace(/\[([A-Za-z])\](?=[a-z])/g, '$1');
    const parts = q.split(/(\[[^\]]*\]|\s*(?:\.\s){2,}\.?|…|\.\.\.)/);
    const out = [];
    for (let i = 0; i < parts.length; i += 2) {
      let x = parts[i];
      if (i + 1 < parts.length && /^\[[A-Za-z]/.test(parts[i + 1]) && /[A-Za-z]$/.test(x)) x = x.replace(/\S+$/, '');
      if (i > 0 && /^\[[A-Za-z]/.test(parts[i - 1]) && /^[A-Za-z]/.test(x)) x = x.replace(/^\S+/, '');
      x = cleanForMatch(x).trim().replace(/^[,.;:]+|[,.;:]+$/g, '').trim();
      if (x.split(' ').length >= 2 || x.length >= 10) out.push(x);
    }
    return out;
  }

  function parseSource(name, doc) {
    const ps = doc.paras;
    const src = { file: name, paras: ps, notes: doc.notes, cites: [], levels: {}, caseName: null, kind: 'case' };
    const ri = ps.findIndex(p => p.trim() === 'Reporter');
    if (ri >= 0) {
      const line = (ps.slice(ri + 1).find(p => p.trim()) || '');
      line.split(';').forEach(seg => {
        const m = seg.trim().match(new RegExp('^(\\d{1,4})\\s+(' + REPX + ')\\s+(\\d+)\\s*(\\*+)?'));
        if (m) {
          const c = { vol: m[1], rep: m[2], first: +m[3], stars: m[4] ? m[4].length : 0, key: caseKey(m[1], m[2], m[3]) };
          src.cites.push(c);
          if (c.stars) src.levels[c.stars] = c;
        }
      });
      src.caseName = (ps.slice(0, ri).map(p => p.trim()).filter(p => p && !/As of:/.test(p))[0]) || null;
    }
    if (!src.cites.length) {
      // fall back on the file name, e.g. "United States v. Mejia_ 69 F.3d 309.docx"
      const m = name.replace(/_/g, ' ').match(new RegExp('(\\d{1,4})\\s+(' + REPX + ')\\s+(\\d+)'));
      if (m) { const c = { vol: m[1], rep: m[2], first: +m[3], stars: 1, key: caseKey(m[1], m[2], m[3]) }; src.cites.push(c); src.levels[1] = c; }
      else src.kind = 'other';
      src.caseName = src.caseName || name.replace(/[_ ]*\d{1,4}\s.*$/, '').replace(/\.docx$/i, '').replace(/^[0-9a-f]{8}-/, '').replace(/_/g, ' ');
    }
    // start of the opinion material (skip Lexis headnotes and summaries)
    src.bodyFrom = Math.max(0, ps.findIndex(p => /^(Counsel:|Judges:|Opinion by:|Opinion$)/.test(p.trim())));
    return src;
  }

  /* Split a paragraph into pieces tagged with the current page for star level L. */
  function pageWalk(src, L) {
    const first = src.levels[L] ? src.levels[L].first : null;
    const mk = new RegExp('\\[(\\*{' + L + '})(\\d+)\\]', 'g');
    // first marker to estimate the page before it
    let firstMarker = null;
    for (let i = src.bodyFrom; i < src.paras.length && firstMarker === null; i++) {
      const m = src.paras[i].match(new RegExp('\\[\\*{' + L + '}(\\d+)\\]'));
      if (m) firstMarker = +m[1];
    }
    let page = firstMarker !== null ? Math.max(first ?? firstMarker - 1, firstMarker - 1) : first;
    const out = [];
    src.paras.forEach((p, i) => {
      if (i < src.bodyFrom) { out.push(null); return; }
      const pieces = [];
      let last = 0, m;
      mk.lastIndex = 0;
      while ((m = mk.exec(p))) {
        // exact star count only
        if (p[m.index + 1 + m[1].length] === '*') continue;
        if (m.index > last) pieces.push({ t: p.slice(last, m.index), page });
        page = +m[2];
        pieces.push({ marker: page });
        last = m.index + m[0].length;
      }
      if (last < p.length) pieces.push({ t: p.slice(last), page });
      out.push(pieces);
    });
    return out;
  }

  function levelFor(src, c) {
    if (!c.rep) return 1;
    const k = repKey(c.rep);
    const hit = Object.entries(src.levels).find(([L, x]) => repKey(x.rep) === k && x.vol === c.vol);
    return hit ? +hit[0] : 1;
  }

  /* Clean text for matching, keeping a map back to raw offsets. */
  function cleanMap(raw) {
    let clean = '', sp = true;
    const map = [];
    const skip = new Uint8Array(raw.length);
    for (const m of raw.matchAll(/HN\d+\[\[\]\]|\u0001\d+\u0002|\[\*+\d+\]/g)) skip.fill(1, m.index, m.index + m[0].length);
    for (let j = 0; j < raw.length; j++) {
      if (skip[j]) continue;
      let ch = raw[j];
      if (/[“”"‘’'`]/.test(ch)) continue;
      if (/\s/.test(ch)) { if (!sp) { clean += ' '; map.push(j); sp = true; } continue; }
      if (/[–—‑]/.test(ch)) ch = '-';
      clean += ch.toLowerCase(); map.push(j); sp = false;
    }
    return { clean, map };
  }

  /* Page on which each Lexis footnote is called. */
  function notePages(walk) {
    const np = {};
    walk.forEach(pcs => pcs && pcs.forEach(x => { if (x.t) for (const m of x.t.matchAll(/\u0001(\d+)\u0002/g)) np[m[1]] = x.page; }));
    return np;
  }
  const noteNum = (src, id) => ((src.notes[id] || [''])[0].match(/^\s*(\d+|\*+)/) || [])[1] || id;

  /* Locate each quotation fragment in the source. */
  function locateQuotes(src, walk, quotes) {
    const ps = walk.map(pcs => {
      if (!pcs) return null;
      let raw = ''; const starts = [];
      pcs.forEach(x => { if (x.t != null) { starts.push([raw.length, x.page]); raw += x.t; } });
      return { starts, ...cleanMap(raw) };
    });
    const np = notePages(walk);
    const notes = Object.entries(src.notes).map(([id, n]) => ({ id, num: noteNum(src, id), c: cleanMap(n.join(' ')).clean }));
    return quotes.map(q => ({
      quote: q,
      frags: fragments(q).map(f => {
        const where = [];
        ps.forEach((p, i) => {
          if (!p) return;
          let at = p.clean.indexOf(f);
          while (at >= 0) {
            const r = p.map[at]; let pg = null;
            for (const [o, x] of p.starts) { if (o <= r) pg = x; else break; }
            where.push({ para: i, page: pg });
            at = p.clean.indexOf(f, at + 1);
          }
        });
        notes.forEach(n => { if (n.c.includes(f)) where.push({ note: n.num, page: np[n.id] ?? null }); });
        return { frag: f, where, pages: [...new Set(where.map(w => w.page).filter(x => x != null))] };
      })
    }));
  }

  /* Raw ranges to highlight in one raw string. */
  function marksIn(raw, frags) {
    const { clean, map } = cleanMap(raw);
    const out = [];
    frags.forEach(f => {
      let at = clean.indexOf(f);
      while (at >= 0) { out.push([map[at], map[at + f.length - 1] + 1]); at = clean.indexOf(f, at + 1); }
    });
    return out;
  }

  const citeInName = name => new RegExp('(\\d{1,4})\\s+(' + REPX + ')\\s+(\\d+)').test(name.replace(/_/g, ' '));


  /* ---------- Record (ER) ---------- */
  const STAMP = /^\s*(?:\d{1,2}-)?(ER|SER|FER)-(\d+)\s*$/;
  // Text export: each page ends with its stamp alone on a line, e.g. "ER-223".
  function parseRecordText(name, text) {
    const pages = {};
    let buf = [];
    text.split(/\r?\n/).forEach(l => {
      const m = l.match(STAMP);
      if (m) { pages[+m[2]] = { raw: buf.join('\n') }; buf = []; }
      else buf.push(l);
    });
    return recordFrom(name, pages);
  }
  // PDF: pageData = [{raw, items:[{s,e,...}], index}] from pdf.js; ER number read from each page's stamp.
  function parseRecordPdf(name, pageData) {
    const nums = stampPages(pageData.map(p => p.raw));
    const pages = {};
    pageData.forEach((p, i) => { if (nums[i] != null && !pages[nums[i]]) pages[nums[i]] = p; });
    return recordFrom(name, pages);
  }
  // Build page text from pdf.js text items, breaking lines where the baseline moves.
  function pdfPageText(items) {
    let raw = '', lastY = null, lastX = null;
    const out = [];
    items.forEach(it => {
      if (!it.str && !it.hasEOL) return;
      const x = it.transform[4], y = it.transform[5], h = Math.abs(it.transform[3]) || 10;
      if (lastY !== null) {
        if (Math.abs(y - lastY) > h * 0.5) { if (!raw.endsWith('\n')) raw += '\n'; }
        else if (lastX !== null && x - lastX > h * 0.15 && !/\s$/.test(raw) && !/^\s/.test(it.str)) raw += ' ';
      }
      const s = raw.length; raw += it.str;
      out.push({ s, e: raw.length, t: it.transform, w: it.width, h });
      lastY = y; lastX = x + it.width;
      if (it.hasEOL) { raw += '\n'; lastX = null; }
    });
    return { raw, items: out };
  }
  function recordFrom(name, pages) {
    const nums = Object.keys(pages).map(Number);
    if (!nums.length) return null;
    return { kind: 'record', rec: 'ER', file: name, pages, lo: Math.min(...nums), hi: Math.max(...nums) };
  }
  function stampPages(pageTexts) {
    let prev = null;
    return pageTexts.map(t => {
      const cands = [...t.matchAll(/(?:^|[^\w-])(?:\d{1,2}-)?(?:ER|SER|FER)-(\d{1,5})\b/g)].map(m => +m[1]);
      let n = null;
      if (prev !== null && cands.includes(prev + 1)) n = prev + 1;
      else if (cands.length === 1) n = cands[0];
      else if (cands.length) n = cands[cands.length - 1];
      else if (prev !== null) n = prev + 1;
      if (n !== null) prev = n;
      return n;
    });
  }
  // Readable text of a record page with a map back to raw offsets: drops ECF headers,
  // pleading line numbers, page numbers, reporter timestamps, the reporter's line and the ER stamp.
  const NOISE = /^(?:\d{1,3}|-\s*\d+\s*-|\d\d:\d\d:\d\d|#:\s*\d+|Page ID(?:\s*#:?\s*\d+)?|Case \d:\d\d-\w\w-\d+.*|(?:\d{1,2}-)?(?:ER|SER|FER)-\d+|.*OFFICIAL COURT REPORTER.*)$/i;
  function recordView(raw) {
    let text = '', off = 0;
    const map = [];
    raw.split('\n').forEach(line => {
      const s = line.trim();
      if (s && !NOISE.test(s)) {
        let a = 0, z = line.length;
        const lead = line.match(/^\s*(?:[1-9]|1\d|2[0-8])\s+(?=[a-z])/); if (lead) a = lead[0].length;
        const trail = line.match(/\s+(?:[1-9]|1\d|2[0-8])\s*$/); if (trail && trail.index > a) z = trail.index;
        for (let i = a; i < z; i++) { text += line[i]; map.push(off + i); }
        text += '\n'; map.push(off + z);
      }
      off += line.length + 1;
    });
    return { text, map };
  }
  function recPage(p) {
    if (!p.v) { p.v = recordView(p.raw); const cm = cleanMap(p.v.text); p.c = cm.clean.replace(/ $/, ''); p.cm = cm.map.slice(0, p.c.length); }
    return p;
  }
  // Read the ER index so each page can be tied to its document.
  function recordIndex(rec) {
    const out = [];
    for (let n = rec.lo; n < rec.lo + 15 && n <= rec.hi; n++) {
      const p = rec.pages[n]; if (!p) continue;
      let pending = [], found = 0;
      recPage(p).v.text.split('\n').forEach(l => {
        const s = l.trim();
        if (!s || /^(Document Title|Filing\/?|Court Date|Date|Docket|No\.|Page|INDEX OF EXCERPTS OF RECORD)$/i.test(s) || /^Document Title/i.test(s)) return;
        const m = s.match(/^(.*?)\s*(\d{1,2}\/\d{1,2}\/\d{2,4})\s+(\S+)\s+(?:\d+-)?(?:ER|SER|FER)-(\d+)$/);
        if (m) { out.push({ title: (pending.join(' ') + ' ' + m[1]).replace(/\s+/g, ' ').trim(), date: m[2], dkt: m[3], start: +m[4] }); pending = []; found++; }
        else pending.push(s);
      });
      if (!found && out.length) break;
    }
    out.sort((a, b) => a.start - b.start);
    out.forEach((e, i) => { e.end = i + 1 < out.length ? out[i + 1].start - 1 : rec.hi; });
    return out;
  }
  function recordMatchText(raw) { return recordView(raw).text; }

  function locateRecordQuotes(recs, quotes) {
    const pages = {};
    recs.forEach(r => Object.entries(r.pages).forEach(([n, p]) => { pages[+n] = recPage(p).c; }));
    const nums = Object.keys(pages).map(Number).sort((a, b) => a - b);
    return quotes.map(q => ({
      quote: q,
      frags: fragments(q).map(f => {
        const where = [];
        nums.forEach(n => {
          if (pages[n].includes(f)) where.push({ page: n });
          else if (pages[n + 1] !== undefined) {
            const j = (pages[n] + ' ' + pages[n + 1]).indexOf(f);
            if (j >= 0 && j < pages[n].length) where.push({ page: n, spans: n + 1 });
          }
        });
        return { frag: f, where, pages: where.map(w => w.page) };
      })
    }));
  }
  // Highlight ranges, as offsets into the page's readable text, including quotes that run over a page break.
  function recordMarks(p, prev, next, frags) {
    recPage(p); if (prev) recPage(prev); if (next) recPage(next);
    const out = [], L = p.c.length;
    const toText = (a, b) => [p.cm[a], p.cm[b - 1] + 1];
    frags.forEach(f => {
      let at = p.c.indexOf(f);
      while (at >= 0) { out.push(toText(at, at + f.length)); at = p.c.indexOf(f, at + 1); }
      if (next) { const j = (p.c + ' ' + next.c).indexOf(f); if (j >= 0 && j < L && j + f.length > L) out.push(toText(j, L)); }
      if (prev) { const P = prev.c.length; const j = (prev.c + ' ' + p.c).indexOf(f); if (j >= 0 && j < P && j + f.length > P + 1) out.push(toText(0, j + f.length - P - 1)); }
    });
    return out;
  }

  return { recordIndex, pdfPageText, recordMatchText, parseRecordText, parseRecordPdf, stampPages, locateRecordQuotes, recordMarks, recPage, recordView, readDocx, briefBlocks, findCites, parseSource, pageWalk, levelFor, locateQuotes, fragments, cleanForMatch, cleanMap, marksIn, notePages, noteNum, caseKey, repKey, parsePin, citeInName };
})();
if (typeof module !== 'undefined') module.exports = CC;
