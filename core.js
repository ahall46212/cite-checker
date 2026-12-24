/* Cite checker engine: reads .docx files, finds citations in a brief,
   maps pin cites to Lexis star pages, and matches quoted language. */
const CC = (() => {
  const ENT = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
  const dec = s => s.replace(/&(#x?[0-9a-f]+|\w+);/gi, (m, e) => {
    if (e[0] === '#') return String.fromCodePoint(e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10));
    return ENT[e] ?? m;
  });

  /* Paragraph text from WordprocessingML. Footnote references become \u0001id\u0002. */
  /* Paragraph text from WordprocessingML. Footnote references become \u0001id\u0002.
     With fmtOut, also collects each paragraph's italic (1), bold (2) and underlined (4) stretches as [start, end, flags]. */
  function paras(xml, fmtOut) {
    const out = [];
    const re = /<w:p\b[^>]*?(?:\/>|>([\s\S]*?)<\/w:p>)/g;
    let m;
    while ((m = re.exec(xml))) {
      const body = m[1] || '';
      let t = '', skipMark = false;
      const fmt = [];
      const runs = /<w:r\b(?:\s[^>]*)?>([\s\S]*?)<\/w:r>/g;
      let r;
      while ((r = runs.exec(body))) {
        const run = r[1];
        const pr = (run.match(/<w:rPr>([\s\S]*?)<\/w:rPr>/) || [])[1] || '';
        const on = tag => { const x = pr.match(new RegExp('<w:' + tag + '\\b([^>]*?)\\/?>')); return !!x && !/w:val="(0|false|off|none)"/.test(x[1]); };
        const f = (on('i') ? 1 : 0) | (on('b') ? 2 : 0) | (on('u') ? 4 : 0);
        const start = t.length;
        const tr = /<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>|<w:(tab|br|cr)\b[^>]*\/>|<w:footnoteReference\b[^>]*w:id="(\d+)"[^>]*\/>|<w:noBreakHyphen\s*\/>/g;
        let k;
        while ((k = tr.exec(run))) {
          if (k[1] !== undefined) { if (skipMark) { skipMark = false; continue; } t += dec(k[1]); }
          else if (k[2]) t += k[2] === 'tab' ? '\t' : ' ';
          else if (k[3]) { t += '\u0001' + k[3] + '\u0002'; skipMark = /customMarkFollows="(1|true)"/.test(k[0]); }
          else t += '-';
        }
        if (f && t.length > start) fmt.push([start, t.length, f]);
      }
      out.push(t);
      if (fmtOut) fmtOut.push(fmt);
    }
    return out;
  }

  function footnotes(xml, fmtMap) {
    const map = {};
    if (!xml) return map;
    const re = /<w:footnote\b([^>]*)>([\s\S]*?)<\/w:footnote>/g;
    let m;
    while ((m = re.exec(xml))) {
      const id = (m[1].match(/w:id="(-?\d+)"/) || [])[1];
      if (/w:type="(separator|continuationSeparator|continuationNotice)"/.test(m[1])) continue;
      const fm = [];
      const ps = paras(m[2], fm);
      map[id] = ps.filter(p => p.trim());
      if (fmtMap) fmtMap[id] = fm.filter((x, i) => ps[i].trim());
    }
    return map;
  }

  async function readDocx(JSZip, buf) {
    const zip = await JSZip.loadAsync(buf);
    const get = n => zip.file(n) ? zip.file(n).async('string') : Promise.resolve(null);
    const [doc, fn] = await Promise.all([get('word/document.xml'), get('word/footnotes.xml')]);
    if (!doc) throw new Error('Not a Word document');
    const fmt = [], notesFmt = {};
    return { paras: paras(doc, fmt), notes: footnotes(fn, notesFmt), fmt, notesFmt };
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

  const RECPG = '\\d{1,5}(?!\\d)(?::\\d{1,2}(?:\\s*[–-]\\s*\\d{1,2})?)?(?:\\s*[–-]\\s*\\d{1,5}(?!\\d)(?::\\d{1,2})?)?(?!\\s?-?\\s?(?:SER|FER|ER|ART|ACT|RT|CT)\\b)';
  const RX = {
    full: new RegExp('\\b(\\d{1,4})\\s+(' + REPX + ')\\s+(\\d{1,7})(?:,\\s*(' + PIN + '))?', 'g'),
    short: new RegExp('\\b(\\d{1,4})\\s+(' + REPX + ')\\s+at\\s+(' + PIN.replace('(?:at\\s+)?', '') + ')', 'g'),
    id: /\b([Ii]d\.)(?:,?\s+at\s+(\*?\d+(?:\s*[–-]\s*\*?\d+)?(?:\s*nn?\.\s?\d+)?))?/g,
    er: new RegExp('(?<![\\w-])(?:(\\d{1,2})\\s?-?\\s?)?(SER|FER|ER|ART|ACT|RT|CT)(?:-|\\s+)?(' + RECPG + '(?:,\\s*' + RECPG + ')*)', 'g')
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
    let lastStat = null;      // last statute (for bare section numbers)
    const defCode = defaultCode(blocks);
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
      for (const m of t.matchAll(RX.er)) {
        // drop line numbers ("379:5-10") before reading the pages
        const pin = parsePin(m[3].replace(/:\d{1,2}(?:\s*[–-]\s*\d{1,2})?/g, ''));
        if (pin) push(m, { type: 'record', vol: m[1] || null, rec: m[2], pin, lines: /:\d/.test(m[3]) });
      }
      statHits(t).forEach(h => { if (!hits.some(x => h.s < x.e && h.e > x.s)) hits.push(h); });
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
            Object.assign(c, { ref: last.type, key: last.key, first: last.first, name: last.name, vol: last.vol, rep: last.rep, rec: last.rec, sub: last.sub });
            if (last.type === 'statute') { c.pin = null; const sm = t.slice(h.e).match(new RegExp('^' + SUB)); if (sm && sm[1]) { c.sub = sm[1].replace(/^[^(]*/, ''); } }
            else if (!c.pin) c.pin = last.pin;
            c.idOf = last.text;
            c.type = last.type === 'record' ? 'record' : last.type === 'statute' ? 'statute' : 'id';
            if (last.type === 'record') c.vol = last.vol;
          }
        } else if (h.type === 'record') {
          c.rec = h.rec; c.vol = h.vol; c.lines = h.lines; last = c;
        } else if (h.type === 'statute') {
          if (h.bare) {
            // a bare section number takes the code of the last statute cited, else the brief's stated default
            const lastBase = lastStat && lastStat.key.replace(/[^:]+$/, '');
            const near = lastStat && (lastStat.block === bi || (lastStat.key.split(':').pop().split(/[.(]/)[0] === h.bare.split(/[.(]/)[0]));
            const base = defCode && !near ? defCode : (lastBase || defCode);
            c.key = base ? base + h.bare : null; c.bare = true;
            if (!base) c.unresolvedStat = h.bare;
          } else c.key = h.key;
          c.sub = h.sub || ''; c.pin = null;
          last = c; if (c.key) lastStat = c;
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
    const src = { file: name, paras: ps, notes: doc.notes, fmt: doc.fmt || [], notesFmt: doc.notesFmt || {}, cites: [], levels: {}, caseName: null, kind: 'case' };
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
        if (m.index > last) pieces.push({ t: p.slice(last, m.index), page, po: last });
        page = +m[2];
        pieces.push({ marker: page });
        last = m.index + m[0].length;
      }
      if (last < p.length) pieces.push({ t: p.slice(last), page, po: last });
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



  /* ---------- Statutes, rules, constitutions ---------- */
  // Canonical keys: usc:18:3231, cal:pen:1538.5, frcrp:11, frap:28, fre:403, frcp:12, crc:8.204,
  // cir9:30-1.6, ussg:2d1.1, uscon:amend:4, uscon:art:3:2, calcon:art:1:13
  const ROMAN = { i: 1, v: 5, x: 10, l: 50 };
  const roman = s => { s = s.toLowerCase(); if (/^\d+$/.test(s)) return +s; let n = 0; for (let i = 0; i < s.length; i++) { const a = ROMAN[s[i]], b = ROMAN[s[i + 1]] || 0; n += a < b ? -a : a; } return n; };
  const ORD = { first: 1, second: 2, third: 3, fourth: 4, fifth: 5, sixth: 6, seventh: 7, eighth: 8, ninth: 9, tenth: 10, eleventh: 11, twelfth: 12, thirteenth: 13, fourteenth: 14, fifteenth: 15 };
  const CAL = [
    ['ccp', 'Code\\s+(?:of\\s+)?Civ(?:il|\\.)?\\s*Proc(?:edure|\\.)?', true],
    ['hs', 'Health\\s*(?:&|and)\\s*Saf(?:ety|\\.)?'], ['wi', 'Welf(?:are|\\.)?\\s*(?:&|and)\\s*Inst(?:itutions|\\.)?'],
    ['bp', 'Bus(?:iness|\\.)?\\s*(?:&|and)\\s*Prof(?:essions|\\.)?'], ['rt', 'Rev(?:enue|\\.)?\\s*(?:&|and)\\s*Tax(?:ation|\\.)?'],
    ['fg', 'Fish\\s*(?:&|and)\\s*G(?:ame|\\.)'], ['sh', 'S(?:ts|treets)\\.?\\s*(?:&|and)\\s*H(?:y|ighways)\\.?'],
    ['pen', 'Pen(?:al|\\.)?'], ['evid', 'Evid(?:ence|\\.)?'], ['veh', 'Veh(?:icle|\\.)?'], ['gov', 'Gov(?:ernment|t?\\.)?'],
    ['fam', 'Fam(?:ily|\\.)?'], ['prob', 'Prob(?:ate|\\.)?'], ['lab', 'Lab(?:or|\\.)?'], ['ins', 'Ins(?:urance|\\.)?'],
    ['corp', 'Corp(?:orations|\\.)?'], ['educ', 'Educ?(?:ation|\\.)?'], ['elec', 'Elec(?:tions|\\.)?'], ['wat', 'Wat(?:er|\\.)?'],
    ['com', 'Com(?:mercial|\\.)?'], ['civ', 'Civ(?:il|\\.)?']
  ];
  const SEC = '(\\d+[A-Za-z]?(?:[.-]\\d+[A-Za-z]?)*)';
  const SUB = '((?:,?\\s*(?:subd(?:ivision|s?\\.)?|para(?:graph|\\.)?|subsec(?:tion|\\.)?|cl(?:ause|\\.)?)\\s*)?(?:\\([A-Za-z0-9]{1,5}\\))+)?';
  const SIGN = '(?:§§?|[Ss]ections?|[Ss]ecs?\\.)';
  const calName = CAL.map(([k, p, own]) => `(?<${k}>${p}${own ? '' : '\\s+Code'})`).join('|');
  const STAT = [
    { k: 'usc', re: `\\b(\\d{1,2})\\s+U\\.?\\s?S\\.?\\s?C\\.?(?:S\\.?|\\s?A\\.?)?,?\\s*${SIGN}\\s*${SEC}${SUB}`, key: m => `usc:${m[1]}:${m[2].toLowerCase()}`, sub: m => m[3] },
    { k: 'cal', re: `(?:\\bCal(?:ifornia)?\\.?\\s+)?(?:${calName}),?\\s*${SIGN}\\s*${SEC}${SUB}`, key: m => `cal:${Object.keys(m.groups).find(g => m.groups[g])}:${m[m.length - 2].toLowerCase()}`, sub: m => m[m.length - 1] },
    { k: 'calrev', re: `\\b${SIGN}\\s*${SEC}${SUB}\\s+of\\s+the\\s+(?:${calName})`, key: m => `cal:${Object.keys(m.groups).find(g => m.groups[g])}:${m[1].toLowerCase()}`, sub: m => m[2] },
    { k: 'frcrp', re: `\\bFed(?:eral|\\.)?\\s*R(?:ules?|\\.)?\\s*(?:of\\s+)?Crim(?:inal|\\.)?\\s*P(?:roc(?:edure|\\.)?|\\.)?,?\\s*(?:R(?:ule|\\.)?\\s*)?(\\d+(?:\\.\\d+)?)${SUB}`, key: m => `frcrp:${m[1]}`, sub: m => m[2] },
    { k: 'frap', re: `\\bFed(?:eral|\\.)?\\s*R(?:ules?|\\.)?\\s*(?:of\\s+)?App(?:ellate|\\.)?\\s*P(?:roc(?:edure|\\.)?|\\.)?,?\\s*(?:R(?:ule|\\.)?\\s*)?(\\d+(?:\\.\\d+)?)${SUB}`, key: m => `frap:${m[1]}`, sub: m => m[2] },
    { k: 'fre', re: `\\bFed(?:eral|\\.)?\\s*R(?:ules?|\\.)?\\s*(?:of\\s+)?Evid(?:ence|\\.)?,?\\s*(?:R(?:ule|\\.)?\\s*)?(\\d+(?:\\.\\d+)?)${SUB}`, key: m => `fre:${m[1]}`, sub: m => m[2] },
    { k: 'frcp', re: `\\bFed(?:eral|\\.)?\\s*R(?:ules?|\\.)?\\s*(?:of\\s+)?Civ(?:il|\\.)?\\s*P(?:roc(?:edure|\\.)?|\\.)?,?\\s*(?:R(?:ule|\\.)?\\s*)?(\\d+(?:\\.\\d+)?)${SUB}`, key: m => `frcp:${m[1]}`, sub: m => m[2] },
    { k: 'crc', re: `\\bCal(?:ifornia)?\\.?\\s+Rules\\s+of\\s+Court,?\\s*[Rr]ules?\\s*(\\d{1,2}\\.\\d{1,4})${SUB}`, key: m => `crc:${m[1]}`, sub: m => m[2] },
    { k: 'crcbare', re: `\\b[Rr]ule\\s+(\\d{1,2}\\.\\d{3,4})${SUB}`, key: m => `crc:${m[1]}`, sub: m => m[2] },
    { k: 'cir', re: `\\b(?:(\\d{1,2})(?:st|nd|rd|th)|Ninth|First|Second|Third|Fourth|Fifth|Sixth|Seventh|Eighth|Tenth|Eleventh)\\s+Cir(?:cuit|\\.)?\\s*R(?:ule|\\.)?\\s*(\\d+(?:-\\d+)*(?:\\.\\d+)*)`, key: m => `cir${m[1] || ORD[m[0].split(/\s/)[0].toLowerCase()]}:${m[2]}`, sub: () => '' },
    { k: 'ussg', re: `\\bU\\.?\\s?S\\.?\\s?S\\.?\\s?G\\.?(?:\\s+Manual)?,?\\s*§\\s*(\\d[A-Za-z]\\d\\.\\d+)${SUB}`, key: m => `ussg:${m[1].toLowerCase()}`, sub: m => m[2] },
    { k: 'usamend', re: `\\bU(?:\\.\\s?S\\.?|SCS)\\s+Const(?:itution|\\.)?,?\\s*(?:[Aa]mend(?:ment|\\.)?\\s*([IVXL]+|\\d+)|([IVXL]+|\\d+)(?:st|nd|rd|th)?\\s+Amend(?:ment|\\.)?)`, key: m => `uscon:amend:${roman(m[1] || m[2])}`, sub: () => '' },
    { k: 'usamend2', re: `\\b(First|Second|Third|Fourth|Fifth|Sixth|Seventh|Eighth|Ninth|Tenth|Eleventh|Twelfth|Thirteenth|Fourteenth|Fifteenth)\\s+Amendment\\s+to\\s+the\\s+(?:United\\s+States|U\\.S\\.|federal)\\s+Constitution`, key: m => `uscon:amend:${ORD[m[1].toLowerCase()]}`, sub: () => '' },
    { k: 'usart', re: `\\bU(?:\\.\\s?S\\.?|SCS)\\s+Const(?:itution|\\.)?,?\\s*[Aa]rt(?:icle|\\.)?\\s*([IVXL]+|\\d+),?\\s*§\\s*(\\d+)`, key: m => `uscon:art:${roman(m[1])}:${m[2]}`, sub: () => '' },
    { k: 'calcon', re: `\\bCal(?:ifornia)?\\.?\\s+Const(?:itution|\\.)?,?\\s*[Aa]rt(?:icle|\\.)?\\s*([IVXL]+|\\d+),?\\s*§\\s*(\\d+(?:\\.\\d+)?)${SUB}`, key: m => `calcon:art:${roman(m[1])}:${m[2]}`, sub: m => m[3] }
  ].map(x => ({ ...x, rx: new RegExp(x.re, 'g') }));
  // bare "§ 1538.5" / "section 1538.5": filled in from the last code cited or the brief's default code
  const BARE = new RegExp(`(?<![\\w.])${SIGN}\\s*(\\d+(?:\\.\\d+)*[a-z]?)${SUB}`, 'g');
  // "§§ 841(a)(1), 846": the later sections of a list
  const MORE = new RegExp(`^,?\\s*(?:and\\s+)?(\\d+[A-Za-z]?(?:[.-]\\d+[A-Za-z]?)*)${SUB}`);

  function statKey(text) {
    for (const S of STAT) { S.rx.lastIndex = 0; const m = S.rx.exec(text); if (m) return { key: S.key(m), sub: (S.sub(m) || '').replace(/^[^(]*/, ''), at: m.index, len: m[0].length, k: S.k }; }
    return null;
  }
  function statHits(t, ctx) {
    const out = [];
    STAT.forEach(S => {
      S.rx.lastIndex = 0;
      for (const m of t.matchAll(S.rx)) {
        const key = S.key(m), sub = (S.sub(m) || '').replace(/^[^(]*/, '');
        out.push({ s: m.index, e: m.index + m[0].length, type: 'statute', key, sub, multi: /§§|sections/.test(m[0]) });
      }
    });
    out.sort((a, b) => a.s - b.s);
    // list continuations
    out.slice().forEach(h => {
      if (!h.multi) return;
      let j = h.e, base = h.key.replace(/[^:]+$/, '');
      for (let n = 0; n < 12; n++) {
        const m = t.slice(j).match(MORE); if (!m || !m[1]) break;
        const lead = m[0].indexOf(m[1]);
        out.push({ s: j + lead, e: j + m[0].length, type: 'statute', key: base + m[1].toLowerCase(), sub: (m[2] || '').replace(/^[^(]*/, '') });
        j += m[0].length;
      }
    });
    // bare section numbers
    for (const m of t.matchAll(BARE)) {
      const s = m.index, e = s + m[0].length;
      if (out.some(h => s < h.e && e > h.s)) continue;
      out.push({ s, e, type: 'statute', bare: m[1].toLowerCase(), sub: (m[2] || '').replace(/^[^(]*/, '') });
    }
    return out;
  }
  // "Unless otherwise indicated, all statutory references are to the Penal Code."
  function defaultCode(blocks) {
    for (const b of blocks) {
      const m = b.text.match(/(?:statutory|further|section)\s+references\s+(?:are|will\s+be)\s+to\s+the\s+([A-Z][\w.&\s]+?Code|United States Code|Title\s+(\d+))/i);
      if (m) {
        if (/United States Code/i.test(m[1])) return null;
        if (m[2]) return `usc:${m[2]}:`;
        const k = statKey(m[1] + ' § 1');
        if (k) return k.key.replace(/[^:]+$/, '');
      }
    }
    return null;
  }

  // A Lexis statute, rule or constitution file: find its key from the title lines or the file name.
  function parseStatute(name, doc) {
    const ps = doc.paras;
    const head = ps.slice(0, 25).map(p => p.trim()).filter(Boolean);
    let hit = null;
    for (const p of head) { hit = statKey(p); if (hit) break; }
    if (!hit) hit = statKey(name.replace(/_/g, ' ').replace(/\.docx$/i, ''));
    if (!hit) return null;
    const current = head.find(p => /current through|current with|are current/i.test(p) && p.length < 300) || '';
    const title = head.find(p => statKey(p)) || name;
    // body: from the section heading to the history and notes
    const secTail = hit.key.split(':').pop();
    let from = ps.findIndex(p => new RegExp('^\\s*(?:§+\\s*|Rule\\s+|Amendment\\s+|Sec(?:tion|\\.)\\s*)' + secTail.replace(/[.]/g, '\\.') + '\\b', 'i').test(p));
    if (from < 0) from = Math.max(0, ps.findIndex(p => p.trim() === title) + 1);
    let to = ps.findIndex((p, i) => i > from && /^(History|Annotations|Notes|Notes to Decisions|Case Notes|Research References|Notes, Comments, and Annotations|Prior Law|Amendments|Derivation|Historical and Statutory Notes|Advisory Committee Notes|Editor'?s Notes|Commentary|Law Revision Commission Comments)\b/i.test(p.trim()));
    if (to < 0) to = ps.length;
    return { kind: 'statute', file: name, key: hit.key, title, current, paras: ps, notes: doc.notes, fmt: doc.fmt || [], from, to };
  }
  // Which paragraphs hold the cited subdivision, e.g. "(f)(1)"?
  function subRange(src, sub) {
    const parts = (sub.match(/\([A-Za-z0-9]+\)/g) || []);
    if (!parts.length) return null;
    const ps = src.paras;
    let i = src.from, end = src.to, found = -1;
    const lvl = s => /^\(\d+\)$/.test(s) ? 2 : /^\([a-z]{1,2}\)$/.test(s) && !/^\((?:ii|iii|iv|vi|vii|viii|ix|xi)\)$/.test(s) ? 1 : /^\([A-Z]+\)$/.test(s) ? 3 : 4;
    for (let k = 0; k < parts.length; k++) {
      const want = parts.slice(k).join('');
      let hitAt = -1;
      for (let j = i; j < end; j++) {
        const t = ps[j].trim();
        if (t.startsWith(want) || t.startsWith(parts[k])) { hitAt = j; break; }
      }
      if (hitAt < 0) break;
      found = hitAt; i = hitAt;
      if (ps[hitAt].trim().startsWith(want)) break;
      // narrow the search to this subdivision
      const L = lvl(parts[k]);
      let j = hitAt + 1;
      for (; j < end; j++) { const m = ps[j].trim().match(/^\([A-Za-z0-9]+\)/); if (m && lvl(m[0]) <= L) break; }
      end = j; i = hitAt + 1;
    }
    if (found < 0) return null;
    // the subdivision runs until the next marker at the same or a higher level
    const L = lvl(parts[parts.length - 1]);
    let stop = found + 1;
    for (; stop < src.to; stop++) { const m = src.paras[stop].trim().match(/^\([A-Za-z0-9]+\)/); if (m && lvl(m[0]) <= L) break; }
    return [found, stop];
  }

  /* ---------- Record (ER) ---------- */
  const STAMP = /^\s*(?:\d{1,2}-)?(ER|SER|FER)-(\d+)\s*$/;
  // Text export: each page ends with its stamp alone on a line, e.g. "ER-223".
  // What record set does a file hold? "2RT.pdf", "1 ACT.pdf", "Reporter's Transcript Vol 2.pdf", "Palomares ER.pdf"
  function recFromName(name) {
    const n = name.replace(/_/g, ' ').replace(/[’‘]/g, "'").replace(/\.(pdf|txt)$/i, '').replace(/\bR\.T\.?(?=\W|$)/g, 'RT').replace(/\bC\.T\.?(?=\W|$)/g, 'CT');
    const bare = n.replace(/\d+\s*(?:-|–|to|through|&|and)\s*\d+\s*(?=A?[RC]Ts?\b)/, ' ');
    const range = /\d\s*(?:-|–|to|through|&|and)\s*\d{1,2}\s*A?[RC]Ts?\b/i.test(n) || /vols?(?:umes?)?\.?\s*\d{1,2}\s*(?:-|–|to|through|&|and)\s*\d/i.test(n);
    const said = (n.match(/vol(?:ume)?\.?\s*(\d{1,2})\b/i) || [])[1] || null;
    const vol = v => range ? null : v ? String(+v) : said ? String(+said) : null;
    let m = bare.match(/(?:^|[^A-Za-z0-9])(?:(?<![\d-])(\d{1,2})\s*-?\s*)?(SER|FER|ER|ART|ACT|RT|CT)s?(?![A-Za-z])/);
    if (m) return { rec: m[2], vol: vol(/^[^A-Za-z]*\d{4}-\d\d-\d\d/.test(n) ? null : m[1]) };
    // "SmithRT", "CombinedRT", and lower-case "rt" standing alone
    m = n.match(/[a-z](RT|CT|ART|ACT)s?(?![A-Za-z])/) || n.match(/(?:^|[^A-Za-z])(rt|art|act|ct)s?(?=$|[\s\d-])/);
    if (m && !(/^(?:art|act|ct)$/.test(m[1]) && n.trim().toLowerCase() !== m[1])) return { rec: m[1].toUpperCase(), vol: vol(null) };
    const aug = /augment/i.test(n);
    if (/reporter'?s?'?\s+transcript/i.test(n)) return { rec: aug ? 'ART' : 'RT', vol: vol(null) };
    if (/clerk'?s?'?\s+transcript/i.test(n)) return { rec: aug ? 'ACT' : 'CT', vol: vol(null) };
    if (/supplemental\s+excerpts/i.test(n)) return { rec: 'SER', vol: vol(null) };
    if (/excerpts?\s+of\s+(?:the\s+)?record/i.test(n)) return { rec: 'ER', vol: vol(null) };
    return null;
  }
  // The name says nothing: look for the title on the first pages.
  function recFromText(pageData) {
    const t = pageData.slice(0, 4).map(p => p.raw).join('\n').replace(/[’‘]/g, "'").replace(/\s+/g, ' ');
    const aug = /AUGMENTED/.test(t) || /Augmented (?:Reporter|Clerk)/.test(t);
    if (/REPORTER'?S'? TRANSCRIPT|Reporter'?s'? Transcript (?:on Appeal|of)/.test(t)) return { rec: aug ? 'ART' : 'RT', vol: null };
    if (/CLERK'?S'? TRANSCRIPT|Clerk'?s'? Transcript on Appeal/.test(t)) return { rec: aug ? 'ACT' : 'CT', vol: null };
    return null;
  }
  function parseRecordText(name, text) {
    const pages = {};
    let buf = [];
    text.split(/\r?\n/).forEach(l => {
      const m = l.match(STAMP);
      if (m) { pages[+m[2]] = { raw: buf.join('\n') }; buf = []; }
      else buf.push(l);
    });
    const nm = recFromName(name) || {};
    const stamp = (text.match(STAMP_ANY) || [])[1];
    return recordFrom(name, pages, stamp || nm.rec || 'ER', nm.vol || null);
  }
  const STAMP_ANY = /(?:^|\n)\s*(?:\d{1,2}-)?(SER|FER|ER)-\d+\s*(?:\n|$)/;
  // PDF: pageData = [{raw, items:[{s,e,...}], index}] from pdf.js; ER number read from each page's stamp.
  // set: what the person told the panel about this file, { rec, off } (off: printed number minus PDF page)
  function parseRecordPdf(name, pageData, set) {
    set = set || {};
    const nm = recFromName(name) || recFromText(pageData) || {};
    if (set.rec) { if (set.rec !== nm.rec) nm.vol = null; nm.rec = set.rec; }
    // ER-style stamps ("ER-223") if the file has them, otherwise the transcript's printed page numbers
    const stamped = pageData.filter(p => /(?:^|[^\w-])(?:\d{1,2}-)?(?:SER|FER|ER)-\d{1,5}\b/.test(p.raw)).length;
    const useStamps = set.off == null && stamped >= Math.max(2, pageData.length * 0.5);
    let rec = nm.rec;
    if (useStamps) { const m = pageData.map(p => p.raw.match(/(?:^|[^\w-])(?:\d{1,2}-)?(SER|FER|ER)-\d{1,5}\b/)).find(Boolean); rec = rec || (m && m[1]) || 'ER'; }
    if (!rec) return null;
    const nums = set.off != null ? pageData.map((p, i) => i + 1 + set.off > 0 ? i + 1 + set.off : null) : useStamps ? stampPages(pageData.map(p => p.raw), rec) : printedPages(pageData);
    const pages = {};
    let dups = 0;
    pageData.forEach((p, i) => { const n = nums[i]; if (n == null) return; if (pages[n]) dups++; else pages[n] = p; });
    const r = recordFrom(name, pages, rec, nm.vol || null);
    if (r) { r.manual = set.off != null; r.noText = pageData.filter(p => p.raw.trim().length < 20).length > pageData.length / 2; r.dups = dups; r.unnumbered = nums.filter(n => n == null).length; }
    return r;
  }
  // Transcript page numbers. Every number standing alone in the top or bottom margin is a candidate.  Documents
  // inside a clerk's transcript carry their own page numbers too, so the numbering chosen is the one that
  // explains the most pages in a row across the whole file, not whatever number comes first.
  function pageNumbersOn(p, whole) {
    const w = p.w || 612, h = p.h || 792, its = p.items || [], out = [];
    let k = 0;
    for (const m of p.raw.matchAll(/(?<![\d.,:\/§$#])(\d{1,6})(?![\d:\/]|[.,]\d)/g)) {
      const n = +m[1]; if (!n || n > 99999) continue;
      while (k < its.length && its[k].e <= m.index) k++;
      const it = its[k]; if (!it) break;
      const [x, y] = it.u || [it.t[4], h - it.t[5]];
      if (!whole && !(y < h * 0.17 || y > h * 0.87)) continue;
      out.push({ n, lab: /(?:[CR]\.?T\.?|page|p\.)[\s-]*$/i.test(p.raw.slice(Math.max(0, m.index - 6), m.index)) });
    }
    return out;
  }
  function printedPages(pageData) {
    const need = Math.max(1, pageData.length * 0.4);
    for (const whole of [false, true]) {
      const r = numberPages(pageData, whole);
      if (r.read >= need) { r.inferred.forEach(i => { pageData[i].inferred = true; }); return r.nums; }
    }
    return pageData.map(() => null);
  }
  function numberPages(pageData, whole) {
    const N = pageData.length, C = pageData.map(p => pageNumbersOn(p, whole)), inferred = [];
    const count = {};
    C.forEach((cs, i) => new Set(cs.map(c => c.n - i)).forEach(o => { count[o] = (count[o] || 0) + 1; }));
    const offs = Object.keys(count).map(Number).filter(o => count[o] >= Math.min(3, N)).sort((a, b) => count[b] - count[a]).slice(0, 60);
    if (!offs.length) return { nums: C.map(() => null), read: 0, inferred };
    const cost = (i, o) => { const c = C[i].filter(x => x.n - i === o); return c.length ? (c.some(x => x.lab) ? -0.5 : 0) : 1; };
    let best = offs.map(o => cost(0, o)); const back = [];
    for (let i = 1; i < N; i++) {
      const m = best.indexOf(Math.min(...best)), from = [];
      best = offs.map((o, k) => { const sw = best[m] + 2.5; from[k] = sw < best[k] ? m : k; return Math.min(best[k], sw) + cost(i, o); });
      back.push(from);
    }
    let k = best.indexOf(Math.min(...best)); const path = [k];
    for (let i = N - 2; i >= 0; i--) { k = back[i][k]; path.unshift(k); }
    const hit = (i, kk) => C[i].some(x => x.n - i === offs[kk]);
    // a page whose own number could not be read takes its place in the sequence only between two pages that were read
    let read = 0;
    const nums = path.map((kk, i) => {
      if (hit(i, kk)) { read++; return i + offs[kk]; }
      let a = i, b = i;
      while (a >= 0 && path[a] === kk && !hit(a, kk)) a--;
      while (b < N && path[b] === kk && !hit(b, kk)) b++;
      if (a < 0 || b >= N || path[a] !== kk || path[b] !== kk) return null;
      inferred.push(i);
      return i + offs[kk];
    });
    return { nums, read, inferred };
  }
  // Build page text from pdf.js text items, breaking lines where the baseline moves.
  function pdfPageText(items, pageW, vp) {
    let raw = '', lastY = null, lastX = null;
    const out = [];
    items.forEach(it => {
      if (!it.str && !it.hasEOL) return;
      const x = it.transform[4], y = it.transform[5], h = Math.abs(it.transform[3]) || Math.hypot(it.transform[0], it.transform[1]) || 10;
      const u = vp ? vp.convertToViewportPoint(x, y) : null;
      // leave out the line-number gutter and reporters' timestamps in the left margin
      if (pageW) {
        const s = it.str.trim();
        if (/^\d{1,2}$/.test(s) && +s <= 28 && (u ? u[0] : x) < pageW * 0.13) return;
        if (/^\d\d:\d\d:\d\d$/.test(s) && (u ? u[0] : x) < pageW * 0.22) return;
      }
      if (lastY !== null) {
        if (Math.abs(y - lastY) > h * 0.5) { if (!raw.endsWith('\n')) raw += '\n'; }
        else if (lastX !== null && x - lastX > h * 0.15 && !/\s$/.test(raw) && !/^\s/.test(it.str)) raw += ' ';
      }
      const s = raw.length; raw += it.str;
      out.push({ s, e: raw.length, t: it.transform, w: it.width, h, u });
      lastY = y; lastX = x + it.width;
      if (it.hasEOL) { raw += '\n'; lastX = null; }
    });
    return { raw, items: out };
  }
  function recordFrom(name, pages, rec, vol) {
    const nums = Object.keys(pages).map(Number);
    if (!nums.length) return null;
    return { kind: 'record', rec: rec || 'ER', vol: vol || null, file: name, pages, lo: Math.min(...nums), hi: Math.max(...nums) };
  }
  function stampPages(pageTexts, rec) {
    let prev = null;
    const re = new RegExp('(?:^|[^\\w-])(?:\\d{1,2}-)?' + (rec || '(?:ER|SER|FER)') + '-(\\d{1,5})\\b', 'g');
    return pageTexts.map(t => {
      const cands = [...t.matchAll(re)].map(m => +m[1]);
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
  // "ER-223", "2 RT 379", "ACT 12"
  const recLabel = (rec, vol, n) => /ER$/.test(rec) ? `${vol ? vol + '-' : ''}${rec}-${n}` : `${vol ? vol + ' ' : ''}${rec} ${n}`;
  function recordIndex(rec) {
    const out = [];
    for (let n = rec.lo; n < rec.lo + 15 && n <= rec.hi; n++) {
      const p = rec.pages[n]; if (!p) continue;
      let pending = [], found = 0;
      recPage(p).v.text.split('\n').forEach(l => {
        const s = l.trim();
        if (!s || /^(Document Title|Filing\/?|Court Date|Date|Docket|No\.|Page|INDEX OF EXCERPTS OF RECORD)$/i.test(s) || /^Document Title/i.test(s)) return;
        const m = s.match(/^(.*?)\s*(\d{1,2}\/\d{1,2}\/\d{2,4})\s+(\S+)\s+(?:\d+-)?(?:ER|SER|FER)-(\d+)$/);
        if (m && !/ER$/.test(rec.rec)) return;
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

  return { recFromText, recFromName, printedPages, recLabel, statKey, parseStatute, subRange, defaultCode, recordIndex, pdfPageText, recordMatchText, parseRecordText, parseRecordPdf, stampPages, locateRecordQuotes, recordMarks, recPage, recordView, readDocx, briefBlocks, findCites, parseSource, pageWalk, levelFor, locateQuotes, fragments, cleanForMatch, cleanMap, marksIn, notePages, noteNum, caseKey, repKey, parsePin, citeInName };
})();
if (typeof module !== 'undefined') module.exports = CC;
