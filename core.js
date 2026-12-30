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
  const RNG0 = '\\*?\\d+(?:\\s*[–-]\\s*\\*?\\d+)?(?:\\s*(?:&\\s*)?nn?\\.\\s?\\d+(?:\\s*[–-]\\s*\\d+)?)?';
  const PIN0 = '(?:at\\s+)?' + RNG0 + '(?:(?:,|\\s*&|\\s+and)\\s*' + RNG0 + '(?![\\d.]*\\s*(?:' + 'U\\.|F\\.|S\\.|Cal|P\\.|WL|L\\.)))*';
  // pages, with footnotes in either style: "318 n.4", "482–484", "484, fn. 10", "482 & fn. 9"
  const NUM = '\\*?\\d+(?:\\s*[–-]\\s*\\*?\\d+)?', NOTE = '(?:nn?|fns?)\\.\\s?\\d+(?:\\s*[–-]\\s*\\d+)?';
  const RNG = NUM + '(?:,?\\s*(?:&\\s*|and\\s+)?' + NOTE + ')?(?![\\d.]*\\s*(?:U\\.|F\\.|S\\.|Cal|P\\.|WL|L\\.|So\\.|B\\.R))';
  const PIN = RNG + '(?:(?:,(?:\\s*(?:and|&))?|\\s*&|\\s+and)\\s*' + RNG + ')*';
  const AT = 'at\\s+(?:pp?\\.\\s*)?';                    // "at 482" or "at p. 482"
  const repKey = r => r.replace(/[\s.’']/g, '').toLowerCase();
  const caseKey = (v, r, p) => v + ' ' + repKey(r) + ' ' + p;

  // Record names: "2CT", "3SCT", and the longer forms "3 Supp. CT", "1 Aug. RT", "2 C.T."
  const REC = 'SER|FER|ER|SCT|SRT|ART|ACT|RT|CT', RECWORD = '(?:[Ss]upp(?:l(?:emental)?)?|[Aa]ug(?:mented)?)\\.?\\s?[CR]\\.?\\s?T(?:\\.|\\b)|[CR]\\.\\s?T\\.';
  const ORDSFX = '(?:st|nd|rd|d|th)';
  const recTok = new RegExp('(?:' + REC + '|' + RECWORD + ')');
  const recOf = s => { const k = s.toUpperCase().replace(/[.\s]/g, ''); return /^SUPP/.test(k) ? 'S' + k.slice(-2) : /^AUG/.test(k) ? 'A' + k.slice(-2) : k; };
  const recPg = stop => '\\d{1,5}(?!\\d)(?::\\d{1,2}(?:\\s*[–-]\\s*\\d{1,2})?)?(?:\\s*[–-]\\s*\\d{1,5}(?!\\d)(?::\\d{1,2})?)?(?!' + stop + ')';
  const RECPG = recPg('\\s?-?\\s?(?:(?:' + REC + ')\\b|' + RECWORD + ')|' + ORDSFX + '\\b'), RECPG0 = recPg('\\s?-?\\s?(?:SER|FER|ER|ART|ACT|RT|CT)\\b');
  const RX = {
    full: new RegExp('\\b(\\d{1,4})\\s+(' + REPX + ')\\s+(\\d{1,7})(?!\\d)(?:,\\s*(?:' + AT + ')?(' + PIN + '))?', 'g'),
    short: new RegExp('\\b(\\d{1,4})\\s+(' + REPX + '),?\\s+' + AT + '(' + PIN + ')', 'g'),
    id: new RegExp('\\b([Ii]d\\.|[Ii]bid\\.)(?:,?\\s+' + AT + '(' + PIN + '))?', 'g'),
    // "Gaston, at p. 482", "Gaston, supra, at pp. 482–484"
    named: new RegExp('((?:[A-Z][\\w.\'’&-]*)(?:\\s+(?:[A-Z&][\\w.\'’&-]*|of|the|v\\.|and|for|re|de|la|del))*)(,?\\s+supra)?,?\\s+' + AT + '(' + PIN + ')', 'g'),
    // the same cites as earlier versions read them, to find checkmarks saved then
    fullOld: new RegExp('^\\d{1,4}\\s+' + REPX + '\\s+\\d{1,7}(?:,\\s*' + PIN0 + ')?'),
    shortOld: new RegExp('^\\d{1,4}\\s+' + REPX + '\\s+at\\s+' + PIN0.replace('(?:at\\s+)?', '')),
    idOld: /^[Ii]d\.(?:,?\s+at\s+\*?\d+(?:\s*[–-]\s*\*?\d+)?(?:\s*nn?\.\s?\d+)?)?/,
    er: new RegExp('(?<![\\w-])(?:(\\d{1,2})' + ORDSFX + '?\\s?-?\\s?)?(' + REC + '|' + RECWORD + ')(?:-|\\s+)?(' + RECPG + '(?:,\\s*' + RECPG + ')*)', 'g'),
    erOld: new RegExp('(?<![\\w-])(?:(\\d{1,2})\\s?-?\\s?)?(SER|FER|ER|ART|ACT|RT|CT)(?:-|\\s+)?(' + RECPG0 + '(?:,\\s*' + RECPG0 + ')*)', 'g')
  };

  function parsePin(s) {
    if (!s) return null;
    s = s.replace(/^at\s+(?:pp?\.\s*)?/, '');
    const ranges = [];
    let note = null;
    s.split(/,|&|\band\b/).forEach(part => {
      const fn = part.match(/(?:nn?|fns?)\.\s?(\d+)/);
      if (fn && note === null) note = +fn[1];
      const nums = (part.replace(/(?:nn?|fns?)\.\s?\d+(?:\s*[–-]\s*\d+)?/, '').match(/\d+/g) || []).map(Number);
      if (!nums.length) return;
      let a = nums[0], b = nums[1] ?? a;
      if (nums[1] !== undefined && b < a) { const d = String(b).length; b = +(String(a).slice(0, -d) + String(b)); }
      ranges.push([a, Math.max(a, b)]);
    });
    if (!ranges.length) return note !== null ? { page: null, end: null, note, ranges } : null;
    return { page: ranges[0][0], end: ranges[0][1], note, ranges, raw: s };
  }

  // The cited page nearest a spot inside a cite: in "2CT 455–457, 526–528", a click on 526 means 526.
  function pageAt(c, off) {
    if (!c.pin || !c.pin.ranges || !c.pin.ranges.length || c.pin.firstOnly) return null;
    let from;
    if (c.type === 'record' && !/^[Ii]d\./.test(c.text)) { const m = c.text.match(recTok); from = m ? m.index + m[0].length : 0; }
    else { from = c.pin.raw ? c.text.lastIndexOf(c.pin.raw) : -1; if (from < 0) { const m = c.text.match(/\bat\s/); if (!m) return null; from = m.index; } }
    const to = c.type === 'record' || !c.pin.raw ? c.text.length : from + c.pin.raw.length;
    const toks = [];
    let last = null;
    for (const m of c.text.slice(from, to).matchAll(/((?:nn?|fns?)\.\s?|:)?(\d+)/g)) {
      if (m[1]) continue;                                        // note and line numbers
      if (/:\d+\s*[–-]\s*$/.test(c.text.slice(from, from + m.index))) continue; // second half of "12:4-9"
      let n = +m[2];
      if (last !== null && n < last && /[–-]\s*\*?$/.test(c.text.slice(from, from + m.index))) n = +(String(last).slice(0, -m[2].length) + m[2]);
      toks.push({ n, s: from + m.index }); last = n;
    }
    if (!toks.length) return null;
    const hit = toks.filter(x => x.s <= off).pop() || toks[0];
    return hit.n === toks[0].n || !c.pin.ranges.some(([a, b]) => hit.n >= a && hit.n <= b) ? null : hit.n;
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
    let lastPin = null;       // page of the cite just before (for Ibid. and a bare Id.)
    let lastStat = null;      // last statute (for bare section numbers)
    const defCode = defaultCode(blocks);
    const fulls = {};         // vol+rep -> [{first,key,name}]
    const names = {};         // short case name -> cases cited so far under it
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
      for (const m of t.matchAll(RX.short)) { const o = t.slice(m.index).match(RX.shortOld); push(m, { type: 'short', vol: m[1], rep: m[2], pin: parsePin(m[3]), oldText: o && o[0], added: !o }); }
      for (const m of t.matchAll(RX.full)) push(m, { type: 'full', vol: m[1], rep: m[2], first: +m[3], pin: parsePin(m[4]), oldText: t.slice(m.index).match(RX.fullOld)[0] });
      for (const m of t.matchAll(RX.id)) push(m, { type: 'id', pin: parsePin(m[2]), oldText: (m[0].match(RX.idOld) || [null])[0], added: /^[Ii]b/.test(m[0]) });
      const erWas = [...t.matchAll(RX.erOld)];
      for (const m of t.matchAll(RX.er)) {
        // drop line numbers ("379:5-10") before reading the pages
        const pin = parsePin(m[3].replace(/:\d{1,2}(?:\s*[–-]\s*\d{1,2})?/g, ''));
        const was = erWas.find(o => o.index >= m.index && o.index < m.index + m[0].length);
        if (pin) push(m, { type: 'record', vol: m[1] || null, rec: recOf(m[2]), pin, lines: /:\d/.test(m[3]), oldText: was && was[0], added: !was });
      }
      statHits(t).forEach(h => { if (!hits.some(x => h.s < x.e && h.e > x.s)) hits.push(h); });
      hits.sort((a, b) => a.s - b.s);
      // California parallel cites, "[142 Cal.Rptr. 681, 573 P.2d 423]", belong to the cite before them
      for (let k = 0; k < hits.length; k++) {
        if (hits[k].type !== 'full') continue;
        const br = t.slice(hits[k].e).match(/^\s*\[[^\[\]]*\]/);
        if (!br) continue;
        const end = hits[k].e + br[0].length;
        if (!hits.some(h => h.type === 'full' && h.s >= hits[k].e && h.e <= end)) continue;
        for (let j = hits.length - 1; j > k; j--) if (hits[j].s < end) hits.splice(j, 1);
        hits[k].br = end;
      }
      // "at" short cites written as "Mejia, 69 F.3d at 318" are caught above; extend full cites over "(9th Cir. 1995)".
      hits.forEach((h, k) => {
        const prevEnd = k ? hits[k - 1].br || hits[k - 1].e : 0;
        if (h.type === 'full') {
          const yr = /^\s*\([^()]*?\d{4}\)/, was = t.slice(h.s + h.oldText.length).match(yr);
          if (was) h.oldText += was[0];
          const after = t.slice(h.e).match(yr);
          if (after) h.e += after[0].length;
          // case name before the cite: text back to the previous cite or sentence start, past "(1978)" and "(Zamudio)"
          const yrs = t.slice(prevEnd, h.s).replace(/,?\s*$/, '').replace(/\s*\((?:[^()]*\s)?\d{4}\)$/, '');
          const inner = yrs.match(/\s*\(([A-Z][^()]*)\)$/);
          const before = inner ? yrs.slice(0, inner.index) : yrs;
          const nm = before.match(/((?:[A-Z][\w.'’&-]*|v\.|of|the|and|ex rel\.|in re|In re|de|la|del)(?:\s+(?:[A-Z][\w.'’&-]*|v\.|of|the|and|ex rel\.|re|de|la|del|for|on|by))*)\s*$/);
          h.name = nm && /v\.|In re/.test(nm[1]) ? nm[1].replace(/^(?:(?:See|Cf\.|But|Accord|E\.g\.|Relying on|Relying|In|Under|Citing|Like|Unlike|And|Also|Compare|With|Following)\s+)+(?=(?:\S+\s+)+v\.|re\b)/, '').trim() : null;
          if (h.name && /^re\s/.test(h.name)) h.name = 'In ' + h.name;
          if (h.name) {
            h.from = prevEnd + before.lastIndexOf(h.name);
            const key = caseKey(h.vol, h.rep, h.first), def = t.slice(h.br || h.e).match(/^\s*\((?:hereafter|hereinafter)?\s*[“"]?([A-Z][^()“”"\d]{1,60}?)[”"]?\)/);
            nameForms(h.name).concat(inner ? [inner[1]] : [], def ? [def[1]] : []).forEach((f, q) => { const x = nameKey(f); if (x) (names[x] = names[x] || []).push({ key, first: h.first, vol: h.vol, rep: h.rep, name: h.name, bi, at: h.s }); });
          }
        } else if (h.type === 'short') {
          const pre = t.slice(prevEnd, h.s).match(/((?:[A-Z][\w.'’&-]*)(?:\s+(?:[A-Z&][\w.'’&-]*|of|the|v\.|and|for|re))*)(?:,?\s+supra)?,?\s*$/);
          if (pre && /supra/.test(pre[0])) h.from = prevEnd + pre.index;
        }
      });
      // cites by name alone: "Gaston, at p. 482", "Gaston, supra, at pp. 482–484"
      for (const m of t.matchAll(RX.named)) {
        const words = m[1].split(/\s+/);
        for (let w = 0; w < words.length; w++) {
          const nm = words.slice(w).join(' '), s = m.index + m[1].length - m[1].split(/(\s+)/).slice(w * 2).join('').length, e = m.index + m[0].length;
          const seen = (names[nameKey(nm)] || []).filter(x => x.bi < bi || x.at < s);
          if (!seen.length || hits.some(h => s < h.e && e > h.s)) continue;
          const pin = parsePin(m[3]), keys = [...new Map(seen.map(x => [x.key, x])).values()];
          // the same short name for two cases: take the one whose pages can include this page, the latest cited first
          const hit = keys.slice().reverse().sort((a, b) => (pin.page >= b.first) - (pin.page >= a.first))[0];
          hits.push({ s, e, type: 'named', pin, added: true, to: hit, also: keys.filter(x => x !== hit).map(x => x.name) });
          break;
        }
        // "supra" with no full cite before it: still a cite, but there is nothing to open
        const s = m.index, e = s + m[0].length;
        if (m[2] && !hits.some(h => s < h.e && e > h.s)) hits.push({ s, e, type: 'named', pin: parsePin(m[3]), added: true, to: null });
      }
      hits.sort((a, b) => a.s - b.s);
      hits.forEach(h => {
        let j = h.br || h.e, tail = '';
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
        // how earlier versions read this cite, so checkmarks saved then still find it
        c.oldText = h.added ? null : h.oldText || c.text;
        if (h.from != null && h.from < h.s) c.from = h.from;   // where a click on the case name counts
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
        } else if (h.type === 'named') {
          c.type = 'short';
          if (h.to) Object.assign(c, { key: h.to.key, first: h.to.first, vol: h.to.vol, rep: h.to.rep, name: h.to.name, also: h.also.length ? h.also : null });
          else c.noFull = true;
          last = c;
        } else if (h.type === 'id') {
          if (last) {
            Object.assign(c, { ref: last.type, key: last.key, first: last.first, name: last.name, vol: last.vol, rep: last.rep, rec: last.rec, sub: last.sub });
            if (last.type === 'statute') { c.pin = null; const sm = t.slice(h.e).match(new RegExp('^' + SUB)); if (sm && sm[1]) { c.sub = sm[1].replace(/^[^(]*/, ''); } }
            else if (!c.pin) c.pin = lastPin || last.pin;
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
        lastPin = c.pin;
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

  // Names a case may go by later: "People v. Gaston" -> Gaston; "In re Steven B." -> Steven B.
  const COMMON = /^(?:the )?(?:people|united states|united states of america|us|state|commonwealth|california|superior court|state of california|government|in re)$/;
  const nameKey = s => s.toLowerCase().replace(/[’‘']/g, '').replace(/[.,]/g, '').replace(/\s+/g, ' ').trim();
  function nameForms(name) {
    const out = [name], parts = name.replace(/^In re\s+/i, '').split(/\s+v\.\s+/);
    parts.forEach(p => { const k = nameKey(p); if (k.length > 1 && !COMMON.test(k)) { out.push(p); const w = p.split(/\s+/); if (w.length > 1 && w[0].length > 3 && !/^(?:People|United|State|City|County|Board|Estate|Matter|Department|Bank|First|American|National|California)$/.test(w[0])) out.push(w[0]); } });
    return out;
  }

  // Does the text between two cites state anything, or is it just signals and a case name?
  function hasWords(s) {
    const x = s.replace(/[\u0001\u0002]\d*/g, ' ')
      .replace(/\b(?:italics|emphasis|boldface|underscoring|internal|quotation|marks|citations?|brackets?|fns?|footnotes?|omitted|added|removed|deleted|original|alterations?|capitalization|ibid|hereafter|hereinafter|pp?)\b\.?/gi, ' ')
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
      x = cleanMap(x).clean.trim().replace(/^[,.;:—]+|[,.;:—]+$/g, '').trim();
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
      if (/[\s·]/.test(ch)) { if (!sp) { clean += ' '; map.push(j); sp = true; } continue; }
      // an em dash and "--" match each other, with or without spaces around them
      if (ch === '—' || ((ch === '-' || ch === '–') && /[-–]/.test(raw[j + 1] || ''))) {
        const at = j;
        while (/[-–—]/.test(raw[j + 1] || '')) j++;
        if (clean.endsWith(' ')) { clean = clean.slice(0, -1); map.pop(); }
        if (!clean.endsWith('—')) { clean += '—'; map.push(at); }
        sp = true; continue;
      }
      if (/[–‑]/.test(ch)) ch = '-';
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
    { k: 'crcbare', re: `\\b[Rr]ules?\\s+(\\d{1,2}\\.\\d{3,4})${SUB}`, key: m => `crc:${m[1]}`, sub: m => m[2] },
    { k: 'cir', re: `\\b(?:(\\d{1,2})(?:st|nd|rd|th)|Ninth|First|Second|Third|Fourth|Fifth|Sixth|Seventh|Eighth|Tenth|Eleventh)\\s+Cir(?:cuit|\\.)?\\s*R(?:ule|\\.)?\\s*(\\d+(?:-\\d+)*(?:\\.\\d+)*)`, key: m => `cir${m[1] || ORD[m[0].split(/\s/)[0].toLowerCase()]}:${m[2]}`, sub: () => '' },
    { k: 'ussg', re: `\\bU\\.?\\s?S\\.?\\s?S\\.?\\s?G\\.?(?:\\s+Manual)?,?\\s*§\\s*(\\d[A-Za-z]\\d\\.\\d+)${SUB}`, key: m => `ussg:${m[1].toLowerCase()}`, sub: m => m[2] },
    { k: 'usamend', re: `\\bU(?:\\.\\s?S\\.?|SCS)\\s+Const(?:itution|\\.)?,?\\s*(?:[Aa]mend(?:ment|\\.)?\\s*([IVXL]+|\\d+)|([IVXL]+|\\d+)(?:st|nd|rd|th)?\\s+Amend(?:ment|\\.)?)`, key: m => `uscon:amend:${roman(m[1] || m[2])}`, sub: () => '' },
    { k: 'usamend2', re: `\\b(First|Second|Third|Fourth|Fifth|Sixth|Seventh|Eighth|Ninth|Tenth|Eleventh|Twelfth|Thirteenth|Fourteenth|Fifteenth)\\s+Amendment\\s+to\\s+the\\s+(?:United\\s+States|U\\.S\\.|federal)\\s+Constitution`, key: m => `uscon:amend:${ORD[m[1].toLowerCase()]}`, sub: () => '' },
    { k: 'usart', re: `\\bU(?:\\.\\s?S\\.?|SCS)\\s+Const(?:itution|\\.)?,?\\s*[Aa]rt(?:icle|\\.)?\\s*([IVXL]+|\\d+),?\\s*§\\s*(\\d+)`, key: m => `uscon:art:${roman(m[1])}:${m[2]}`, sub: () => '' },
    { k: 'calcon', re: `\\bCal(?:ifornia)?\\.?\\s+Const(?:itution|\\.)?,?\\s*[Aa]rt(?:icle|\\.)?\\s*([IVXL]+|\\d+),?\\s*§\\s*(\\d+(?:\\.\\d+)?)${SUB}`, key: m => `calcon:art:${roman(m[1])}:${m[2]}`, sub: m => m[3] }
  ].map(x => ({ ...x, rx: new RegExp(x.re, 'g') }));
  // bare "§ 1538.5" / "section 1538.5": filled in from the last code cited or the brief's default code
  const BARE = new RegExp(`(?<![\\w.])${SIGN}\\s*(\\d+(?:\\.\\d+)*[a-z]?)${SUB}`, 'g');
  // the later items of a list: "§§ 841(a)(1), 846", "rules 8.155(a), 8.224(d), and 8.340(c)".
  // A number that starts another cite ("69 F.3d", "2RT 14") does not belong to the list.
  const MORE = new RegExp(`^(?:,\\s*(?:and\\s+|or\\s+|&\\s*)?|\\s+(?:and|or|&)\\s+)(?:(?:§§?|[Rr]ules?|[Ss]ections?)\\s*)?(\\d+[A-Za-z]?(?:[.-]\\d+[A-Za-z]?)*)(?![\\w.]\\w)${SUB}(?!\\s*(?:(?:SER|FER|ER|SCT|SRT|ART|ACT|RT|CT|Supp|Aug)\\b|U\\.|F\\.|S\\.|L\\.|P\\.|B\\.R|Cal\\.|WL\\b|C\\.F\\.R|So\\.|[Yy]ears?|[Dd]ays?|[Mm]onths?))`);
  // which numbers can continue a list of each kind
  const fits = key => /^crc:/.test(key) ? n => /^\d{1,2}\.\d{1,4}$/.test(n) : /^fre:/.test(key) ? n => /^\d{3,4}$/.test(n) && +n <= 1103 : /^(?:frcrp|frap|frcp):/.test(key) ? n => /^\d{1,2}(?:\.\d)?$/.test(n) : /^(?:cir|uscon|calcon|ussg)/.test(key) ? () => false : () => true;
  const ofCode = new RegExp(`^\\s+of\\s+the\\s+(?:${calName})`);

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
        out.push({ s: m.index, e: m.index + m[0].length, type: 'statute', key, sub, added: S.k === 'crcbare' && /^[Rr]ules/.test(m[0]), oldMulti: /§§|sections/.test(m[0]), multi: /§§|[Ss]ections|[Rr]ules?\s*\d/.test(m[0]) || /^(?:frcrp|frap|fre|frcp):/.test(key) });
      }
    });
    out.sort((a, b) => a.s - b.s);
    // list continuations
    const rest = (from, ok, each) => {
      let j = from;
      for (let n = 0; n < 20; n++) {
        const m = t.slice(j).match(MORE); if (!m || !ok(m[1])) break;
        const s = j + m[0].indexOf(m[1]), e = j + m[0].length;
        if (out.some(h => s < h.e && e > h.s)) break;
        each({ s, e, type: 'statute', sub: (m[2] || '').replace(/^[^(]*/, '') }, m[1].toLowerCase()); j = e;
      }
      return j;
    };
    out.slice().forEach(h => {
      if (!h.multi) return;
      const base = h.key.replace(/[^:]+$/, ''); let prev = h.e; const loose = /^(?:frcrp|frap|fre|frcp):/.test(h.key) && !/[Rr]ules\s/.test(t.slice(h.s, h.e));
      const good = fits(h.key);
      let was = h.oldMulti && !h.added;
      rest(h.e, good, (x, n) => { was = was && /^,?\s*(?:and\s+)?$/.test(t.slice(prev, x.s)); prev = x.e; x.added = !was; if (!loose || /^\s*(?:[,;.)\]]|and\b|or\b|&|$)/.test(t.slice(x.e))) out.push({ ...x, key: base + n }); });
    });
    // bare section numbers, and lists of them ("sections 187 and 189 of the Penal Code")
    for (const m of [...t.matchAll(BARE)]) {
      const s = m.index, e = s + m[0].length;
      if (out.some(h => s < h.e && e > h.s)) continue;
      const list = [{ s, e, type: 'statute', bare: m[1].toLowerCase(), sub: (m[2] || '').replace(/^[^(]*/, '') }];
      const end = /^(?:§§|[Ss]ections|[Ss]ecs\.)/.test(m[0]) ? rest(e, () => true, (x, n) => list.push({ ...x, bare: n, added: true })) : e;
      const of = list.length > 1 && t.slice(end).match(ofCode);
      if (of) {
        const base = 'cal:' + Object.keys(of.groups).find(g => of.groups[g]) + ':', l = list[list.length - 1];
        list.forEach(x => { x.key = base + x.bare; delete x.bare; }); l.e += of[0].length;
      }
      out.push(...list);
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
  const ORDWORD = ['first', 'second', 'third', 'fourth', 'fifth', 'sixth', 'seventh', 'eighth', 'ninth', 'tenth'];
  const SUPCOVER = new RegExp('(?:\\b(' + ORDWORD.join('|') + '|\\d{1,2}(?:ST|ND|RD|D|TH))\\s+)?\\b(?:SUPPLEMENTAL|AUGMENTED)\\s+(CLERK|REPORTER)|\\b(CLERK|REPORTER)\'?S?\'?\\s+SUPPLEMENTAL\\s+TRANSCRIPT', 'i');
  // What record set does a file hold? "2RT.pdf", "1 ACT.pdf", "Reporter's Transcript Vol 2.pdf", "Palomares ER.pdf"
  function recFromName(name) {
    const n = name.replace(/_/g, ' ').replace(/[’‘]/g, "'").replace(/\.(pdf|txt)$/i, '').replace(/\bR\.T\.?(?=\W|$)/g, 'RT').replace(/\bC\.T\.?(?=\W|$)/g, 'CT');
    const bare = n.replace(/\d+\s*(?:-|–|to|through|&|and)\s*\d+\s*(?=[AS]?[RC]Ts?\b)/, ' ');
    const range = /\d\s*(?:-|–|to|through|&|and)\s*\d{1,2}\s*[AS]?[RC]Ts?\b/i.test(n) || /vols?(?:umes?)?\.?\s*\d{1,2}\s*(?:-|–|to|through|&|and)\s*\d/i.test(n);
    const said = (n.match(/vol(?:ume)?\.?\s*(\d{1,2})\b/i) || [])[1] || null;
    const vol = v => range ? null : v ? String(+v) : said ? String(+said) : null;
    // supplemental transcripts: "3SCT", "SCT 3", "Third Supplemental CT", "Supplemental Clerk's Transcript 3"
    const dated = /^[^A-Za-z]*\d{4}-\d\d-\d\d/.test(n);
    const st = n.match(/(?<![A-Z])([SA])([CR])Ts?(?![A-Za-z])/) || n.match(/(?:^|[^A-Za-z])(s)([cr])ts?(?![A-Za-z])/);
    // "Aug" alone may be the month, so it counts only right next to RT or CT
    const sw = !st && (n.match(/supp(?:l(?:emental)?)?(?![a-z])/i) || n.match(/augment(?:ed|ation)?(?![a-z])/i) || n.match(/aug(?=\.?\s*[CR]T)/i));
    const of = sw && (n.match(/([CR])Ts?(?![A-Za-z])/) || n.match(/\b(c)lerk/i) || n.match(/\b(r)eporter/i));
    if (st || of) {
      const at = (st || sw).index, pre = n.slice(0, at + (st ? st[0].search(/[a-z]/i) : 0)), post = n.slice(pre.length);
      const b = !dated && pre.match(/(?:^|[^\d-])(\d{1,2})(?:st|nd|rd|d|th)?\s*-?\s*$/i), w = pre.match(new RegExp('\\b(' + ORDWORD.join('|') + ')\\s*$', 'i'));
      const p = post.match(/^(?:[SA][CR]Ts?|(?:supp|aug)[a-z]*?\.?\s*(?:[CR]Ts?(?![A-Za-z])|(?:clerk|reporter)\S*(?:\s+transcripts?)?))[\s-]*(?:no\.?\s*)?(\d{1,2})(?!\d|\s+\d|\s*(?:-|–|to|through|&|and)\s*\d)/i);
      return { rec: (st ? st[1] : sw[0][0]).toUpperCase() + (st ? st[2] : of[1]).toUpperCase() + 'T', vol: range ? null : b ? String(+b[1]) : w ? String(ORDWORD.indexOf(w[1].toLowerCase()) + 1) : said ? String(+said) : p ? String(+p[1]) : null };
    }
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
    const sup = t.match(SUPCOVER);
    if (sup && /SUPPLEMENTAL/i.test(sup[0]) && /TRANSCRIPT/i.test(t)) return { rec: /^c/i.test(sup[2] || sup[3]) ? 'SCT' : 'SRT', vol: null };
    const aug = /AUGMENT(?:ED|ATION)/.test(t) || /Augmented (?:Reporter|Clerk)/.test(t);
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
  // A file named "3SCT" that was set to plain CT when the panel offered nothing closer
  const outdated = (nm, set) => !!nm && /^[SA][CR]T$/.test(nm.rec || '') && set.rec === nm.rec.slice(1);
  const recFor = (name, pd, set) => { const nm = recFromName(name) || recFromText(pd); return (set.rec && !outdated(nm, set) ? set.rec : nm && nm.rec) || null; };
  // PDF: pageData = [{raw, items:[{s,e,...}], index}] from pdf.js; ER number read from each page's stamp.
  // set: what the person told the panel about this file, { rec, marks: [[pdfPage, printedPage], ...] }
  function parseRecordPdf(name, pageData, set) {
    set = set || {};
    const marks = (set.marks || []).slice().sort((a, b) => a[0] - b[0]);
    const nm = recFromName(name) || recFromText(pageData) || {};
    if (set.rec && !outdated(nm, set)) { if (set.rec !== nm.rec) nm.vol = null; nm.rec = set.rec; }
    // ER-style stamps ("ER-223") if the file has them, otherwise the transcript's printed page numbers
    const stamped = pageData.filter(p => /(?:^|[^\w-])(?:\d{1,2}-)?(?:SER|FER|ER)-\d{1,5}\b/.test(withLayer(p))).length;
    const useStamps = !marks.length && stamped >= Math.max(2, pageData.length * 0.5);
    let rec = nm.rec;
    if (useStamps) { const m = pageData.map(p => withLayer(p).match(/(?:^|[^\w-])(?:\d{1,2}-)?(SER|FER|ER)-\d{1,5}\b/)).find(Boolean); rec = rec || (m && m[1]) || 'ER'; }
    if (!rec) return null;
    pageData.forEach(p => { p.how = null; p.vol = null; });
    let nums, counted = 0;
    if (useStamps) nums = stampPages(pageData.map(withLayer), rec);
    else {
      findVolumes(pageData, nm.vol);
      if (/^[SA][CR]T$/.test(rec)) findSupps(pageData, nm.vol);
      nums = printedPages(pageData, marks);
      if (/^[SA][CR]T$/.test(rec) && !nm.vol) counted = countParts(pageData, nums);
    }
    // pages still unplaced between two placed ones: use the page's own label if it fits there, or the only number left
    if (!useStamps) for (let i = 0; i < nums.length; i++) {
      if (nums[i] != null) continue;
      let e = i; while (e < nums.length && nums[e] == null) e++;
      const a = i ? nums[i - 1] : null, b = e < nums.length ? nums[e] : null;
      for (let j = i, low = a; a != null && b != null && b > a && j < e; j++) {
        const hd = headOf(pageData[j]);
        if (hd && !(hd.to && hd.to < hd.n) && hd.n > low && hd.n < b) low = nums[j] = hd.n;
        else if (b - a - 1 === e - i) { nums[j] = a + 1 + j - i; pageData[j].how = 'near'; low = nums[j]; }
      }
      i = e;
    }
    pageData.forEach((p, i) => {
      const hd = headOf(p); p.through = null; p.extra = null; p.head = hd ? 'Page ' + hd.n + (hd.to ? '-' + hd.to : '') : null;
      if (hd && hd.to && hd.to < hd.n && !p.how) { nums[i] = null; p.extra = hd.n + '-' + hd.to; }
      else if (hd && hd.to > hd.n && nums[i] === hd.n) { const nx = nums.slice(i + 1, i + 4).find(n => n != null); if (nx === undefined || nx > hd.to) p.through = hd.to; }
      p.headOff = !!hd && nums[i] != null && hd.n !== nums[i];
      p.num = nums[i];
    });
    const pages = {}, byVol = {};
    let dups = 0;
    pageData.forEach((p, i) => {
      const n = nums[i]; if (n == null) return;
      if (p.vol) { const v = byVol[p.vol] = byVol[p.vol] || {}; if (!v[n]) v[n] = p; }
      // a page whose own number was read outranks one placed by its neighbours
      if (pages[n]) { dups++; if (pages[n].how && !p.how) pages[n] = p; } else pages[n] = p;
    });
    const r = recordFrom(name, pages, rec, nm.vol || null);
    if (!r) return null;
    r.all = pageData; r.dups = dups; r.restart = dups > Math.max(5, pageData.length * 0.02); r.byVol = byVol; r.blocks = pageData.filter(p => p.through); r.total = pageData.length; r.stamped = useStamps; r.counted = counted;
    r.manual = pageData.some(p => p.how === 'set');
    r.noText = pageData.filter(p => p.raw.trim().length < 20).length > pageData.length / 2;
    r.unplaced = nums.filter(n => n == null).length;
    r.map = describeMap(pageData, nums);
    r.gaps = []; let prev = null;
    Object.keys(pages).map(Number).sort((a, b) => a - b).forEach(n => { if (prev !== null && n > prev + 1) r.gaps.push([prev + 1, n - 1]); prev = Math.max(n, pages[n].through || n); });
    return r;
  }
  // Stretches of consecutive pages, in file order: PDF pages, the numbers they carry, and the volume.
  function describeMap(pd, nums) {
    const out = [];
    pd.forEach((p, i) => {
      const n = nums[i], l = out[out.length - 1];
      if (l && l.vol === p.vol && (n == null ? l.from == null : l.from != null && l.to + 1 === n)) { l.b = i + 1; l.to = n; if (p.how) l.how[p.how] = (l.how[p.how] || 0) + 1; }
      else out.push({ a: i + 1, b: i + 1, from: n, to: n, vol: p.vol, how: p.how ? { [p.how]: 1 } : {} });
    });
    return out;
  }
  /* Volume covers: "VOLUME 15", often with "PAGES 1106 TO 1215". */
  const WORDNUM = ['zero', 'one', 'two', 'three', 'four', 'five', 'six', 'seven', 'eight', 'nine', 'ten', 'eleven', 'twelve', 'thirteen', 'fourteen', 'fifteen', 'sixteen', 'seventeen', 'eighteen', 'nineteen', 'twenty'];
  function volNumber(s) {
    s = s.toLowerCase();
    if (/^\d+$/.test(s)) return +s;
    if (WORDNUM.includes(s)) return WORDNUM.indexOf(s);
    const m = s.match(/^(twenty|thirty)[- ](\w+)$/);
    if (m) return (m[1] === 'twenty' ? 20 : 30) + Math.max(0, WORDNUM.indexOf(m[2]));
    if (s === 'thirty') return 30;
    return /^[ivxl]+$/.test(s) ? roman(s) : null;
  }
  // Supplemental transcripts go by number ("THIRD SUPPLEMENTAL CLERK'S TRANSCRIPT"), whatever volume each one says it is.
  function findSupps(pd, fileVol) {
    if (fileVol) { pd.forEach(p => { p.vol = fileVol; }); return; }
    const nums = pd.map(p => { const t = p.raw.replace(/[’‘]/g, "'").replace(/\s+/g, ' '), m = /TRANSCRIPT/i.test(t) && t.match(SUPCOVER); return m && m[1] ? ORDWORD.indexOf(m[1].toLowerCase()) + 1 || parseInt(m[1], 10) || null : null; });
    if (!nums.some(Boolean)) return;
    let v = null;
    pd.forEach((p, i) => { p.cover = !!nums[i] && String(nums[i]) !== v; if (nums[i]) v = String(nums[i]); p.vol = v; });
  }
  // Several transcripts in one file, each starting again at page 1 and each calling itself "Volume 1" (or giving
  // no number): count them in file order. Returns how many there are, or 0 if their own numbers can be used.
  function countParts(pd, nums) {
    const cuts = []; let prev = null, pi = 0, sound = true;
    nums.forEach((n, i) => {
      if (n == null) return;
      if (prev != null && n <= 5 && n < prev && nums.slice(i + 1, i + 4).some(x => x > n && x <= n + 3)) {
        let s = i; while (s - 1 > pi && nums[s - 1] == null) s--;
        cuts.push(s);
        if (!(+pd[i].vol > +pd[pi].vol)) sound = false;
      }
      prev = n; pi = i;
    });
    if (!cuts.length || sound) return 0;
    let k = 1; pd.forEach((p, i) => { if (cuts.includes(i)) k++; p.vol = String(k); });
    return k;
  }
  function findVolumes(pd, fileVol) {
    const hv = pd.map(headVol);
    if (hv.filter(Boolean).length > pd.length * 0.5) {
      let v = null;
      pd.forEach((p, i) => { const nv = hv[i] || v; p.cover = nv !== v; p.vol = v = nv; p.range = null; });
      return;
    }
    let vol = fileVol || null;
    pd.forEach(p => {
      p.cover = false; p.range = null;
      const t = p.raw.replace(/\s+/g, ' ');
      const vs = [...t.matchAll(/\bVOL(?:UME|\.)?\s*(?:NO\.?\s*)?(\d{1,2}|(?:twenty|thirty)[- ]\w+|[A-Za-z]+)\b/gi)].map(m => volNumber(m[1])).filter(v => v > 0 && v < 90);
      if (new Set(vs).size === 1 && /TRANSCRIPT|COURT OF APPEAL|SUPERIOR COURT/i.test(t) && !/^\s*(?:Q|A)\.?\s/m.test(p.raw)) {
        const m = t.match(/\bPAGES?:?\s*(\d{1,5})\s*(?:-|–|—|TO|THROUGH|THRU)\s*(\d{1,5})\b/i);
        // a second sheet of the same cover does not start a new volume
        if (String(vs[0]) !== vol || !pd.some(q => q.cover && q.vol === vol)) p.cover = true;
        if (m && +m[2] > +m[1]) p.range = [+m[1], +m[2]];
        vol = String(vs[0]);
      }
      p.vol = vol;
    });
  }
  // Numbers printed on a page. By default only those in the top and bottom margins.
  function pageNumbersOn(p, whole) {
    const h = p.h || 792, its = p.items || [], out = [];
    const ok = y => y != null && (whole || y < h * 0.17 || y > h * 0.87);
    // the line-number column (1, 2, 3 ... down the left side) is never a page number
    const gutter = new Set(); { let off = 0, want = 1; const g = []; p.raw.split('\n').forEach(l => { const m = l.match(/^[\s·]*(\d{1,2})(?=[\s·]|$)/); if (m && +m[1] === want) { g.push(off + m[0].length - m[1].length); want++; } off += l.length + 1; }); if (want > 6) g.forEach(x => gutter.add(x)); }
    const scan = (raw, at) => {
      // plain numbers, "1,175", and numbers a scan misread ("l175", "3O2")
      for (const m of raw.matchAll(/(?<![A-Za-z0-9.,:\/§$#])(?:(?:[SA]?[RC]T|page|p)[ -]?)?((?:\d{1,2},\d{3})|[\dlIO|]{1,7})(?![A-Za-z0-9:\/]|[.,]\d)/g)) {
        if (!/\d/.test(m[1])) continue;
        if (raw === p.raw && gutter.has(m.index)) continue;
        const n = +m[1].replace(/,/g, '').replace(/[lI|]/g, '1').replace(/O/g, '0');
        if (!n || n > 99999 || !ok(at(m.index))) continue;
        out.push({ n, lab: /(?:[CR]\.?T\.?|page|p\.)[\s-]*\S*$/i.test(raw.slice(Math.max(0, m.index - 6), m.index + m[0].length)) });
      }
      // digits printed apart ("1 1 7 5")
      for (const m of raw.matchAll(/(?<![A-Za-z0-9.,])\d(?: \d){1,4}(?![A-Za-z0-9]|[.,]\d)/g)) if (ok(at(m.index))) out.push({ n: +m[0].replace(/ /g, ''), lab: false });
    };
    const at = i => { let a = 0, b = its.length; while (a < b) { const q = (a + b) >> 1; if (its[q].e <= i) a = q + 1; else b = q; } const it = its[a]; return !it ? null : it.u ? it.u[1] : h - it.t[5]; };
    scan(p.raw, at);
    (p.notes || []).forEach(x => scan(x.t, () => x.u[1]));
    return out;
  }
  // A printed label: "Page 89", "Page 1113-1165" (one page standing for a block of numbers), "Page 2875-1" (an extra page).
  function headOf(p) {
    const h = p.h || 792, edge = y => y < h * 0.17 || y > h * 0.87;
    const lines = (p.notes || []).filter(x => edge(x.u[1])).map(x => x.t).concat((p.items || []).filter(it => edge(it.u ? it.u[1] : h - it.t[5])).map(it => p.raw.slice(it.s, it.e)));
    for (const t of lines) { const m = t.match(/^\W*Page\s+(\d{1,5})(?:\s*[-–]\s*(\d{1,5}))?\W*$/i); if (m) return { n: +m[1], to: m[2] ? +m[2] : null }; }
    return null;
  }
  const headVol = p => { const v = [...new Set((p.notes || []).flatMap(x => [...x.t.matchAll(/\bVol(?:ume|\.)?\s*(\d{1,2})\b/gi)].map(m => String(+m[1]))))]; return v.length === 1 ? v[0] : null; };
  function printedPages(pd, marks) {
    const a = numberPages(pd, false), b = a.read >= pd.length * 0.6 ? a : numberPages(pd, true);
    const best = a.read >= b.read * 0.8 ? a : b;
    const nums = best.nums;
    best.inferred.forEach(i => { pd[i].how = 'near'; });
    // blocks between volume covers
    const cov = pd.map((p, i) => p.cover ? i : -1).filter(i => i >= 0);
    const blocks = cov.map((s, k) => [s, k + 1 < cov.length ? cov[k + 1] : pd.length]);
    if (!cov.length || cov[0] > 0) blocks.unshift([0, cov.length ? cov[0] : pd.length]);
    // a volume whose numbers could not be read, but whose cover states its pages: count back from its last page
    blocks.forEach(([s, e]) => {
      const R = pd[s].range; if (!R) return;
      const read = nums.slice(s, e).filter(n => n != null).length, len = R[1] - R[0] + 1;
      if (read > (e - s) * 0.2 || e - s - 1 < len || e - s > len + 12) return;
      for (let i = s; i < e; i++) { const n = R[1] - (e - 1 - i); nums[i] = n >= R[0] && i > s ? n : null; pd[i].how = nums[i] == null ? null : 'cover'; }
    });
    // page numbers the person entered: each holds for its own volume, or up to the next one entered
    marks.forEach(([pg, n], k) => {
      const i = pg - 1; if (i < 0 || i >= pd.length) return;
      const [s, e] = blocks.find(([s, e]) => i >= s && i < e);
      const inBlk = marks.filter(([q]) => q - 1 >= s && q - 1 < e), me = inBlk.findIndex(x => x[0] === pg);
      const from = me <= 0 ? s : i, to = me + 1 < inBlk.length ? inBlk[me + 1][0] - 1 : e;
      for (let j = from; j < to; j++) {
        if (nums[j] != null && !pd[j].how) continue;       // its own number was read
        const v = n + (j - i);
        if (v < 1 || pd[j].cover) { nums[j] = null; pd[j].how = null; } else { nums[j] = v; pd[j].how = 'set'; }
      }
    });
    // a page placed by neighbours, cover or setting whose own margin plainly shows other numbers gets a caution
    pd.forEach((p, i) => { p.clash = false; if (p.how && p.how !== 'near') { const c = pageNumbersOn(p, false).map(x => x.n).filter(x => x > 28); p.clash = c.length > 0 && !c.includes(nums[i]); } });
    return nums;
  }
  /* Each page keeps the number printed on it.  The run of numbers chosen is the one that explains the most pages in
     a row; runs may start anywhere, so volumes can be missing or out of order.  Long unreadable stretches stay unplaced. */
  function numberPages(pd, whole) {
    const N = pd.length, C = pd.map(p => pageNumbersOn(p, whole)), inferred = [];
    const count = new Map();
    C.forEach((cs, i) => new Set(cs.map(c => c.n - i)).forEach(o => count.set(o, (count.get(o) || 0) + 1)));
    const offs = [...count.keys()].filter(o => count.get(o) >= Math.min(3, N)).sort((a, b) => count.get(b) - count.get(a)).slice(0, 250);
    if (!offs.length) return { nums: C.map(() => null), read: 0, inferred };
    const K = offs.length, idx = new Map(offs.map((o, k) => [o, k]));   // state K: unplaced
    const has = C.map((cs, i) => { const m = new Map(); cs.forEach(c => { const k = idx.get(c.n - i); if (k !== undefined) m.set(k, m.get(k) || c.lab); }); return m; });
    const cost = (i, k) => k === K ? 0.6 : has[i].has(k) ? (has[i].get(k) ? -0.5 : 0) : 1;
    let best = new Float64Array(K + 1); for (let k = 0; k <= K; k++) best[k] = cost(0, k);
    const back = [];
    for (let i = 1; i < N; i++) {
      let m = 0; for (let k = 1; k <= K; k++) if (best[k] < best[m]) m = k;
      const from = new Int16Array(K + 1), nx = new Float64Array(K + 1), sw = best[m] + (pd[i].cover ? 0.5 : 2.5);
      for (let k = 0; k <= K; k++) { if (sw < best[k]) { from[k] = m; nx[k] = sw + cost(i, k); } else { from[k] = k; nx[k] = best[k] + cost(i, k); } }
      best = nx; back.push(from);
    }
    let k = 0; for (let j = 1; j <= K; j++) if (best[j] < best[k]) k = j;
    const path = new Int16Array(N); path[N - 1] = k;
    for (let i = N - 2; i >= 0; i--) { k = back[i][k]; path[i] = k; }
    const nums = Array(N).fill(null); let read = 0;
    for (let s = 0; s < N;) {
      let e = s; while (e < N && path[e] === path[s]) e++;
      const kk = path[s];
      if (kk !== K) {
        const hit = []; for (let i = s; i < e; i++) if (has[i].has(kk)) hit.push(i);
        if (hit.length >= Math.min(3, N) && hit.length >= (e - s) * 0.4) {
          for (let i = hit[0]; i <= hit[hit.length - 1]; i++) { nums[i] = i + offs[kk]; if (has[i].has(kk)) read++; else if (pd[i].cover) nums[i] = null; else inferred.push(i); }
        }
      }
      s = e;
    }
    return { nums, read, inferred };
  }
  // What is printed at the edges of a page, for working out why numbers could not be read.
  function edgeText(p) {
    const h = p.h || 792;
    const y = it => it.u ? it.u[1] : h - it.t[5], g = f => (p.items || []).filter(it => f(y(it))).map(it => p.raw.slice(it.s, it.e)).join(' ').replace(/\s+/g, ' ').trim();
    return { top: g(v => v < h * 0.17).slice(0, 110), bottom: g(v => v > h * 0.87).slice(-110) };
  }
  // Headers, footers and stamps are often annotations laid over the page, which the page text leaves out.
  // Read them from the drawing instructions: [{ t, u: [x, y] }] with y measured from the top.
  function layerText(ol, OPS, vp) {
    const out = [], mul = (a, b) => [a[0] * b[0] + a[2] * b[1], a[1] * b[0] + a[3] * b[1], a[0] * b[2] + a[2] * b[3], a[1] * b[2] + a[3] * b[3], a[0] * b[4] + a[2] * b[5] + a[4], a[1] * b[4] + a[3] * b[5] + a[5]];
    const I = [1, 0, 0, 1, 0, 0];
    let inA = false, m = I, tm = I, lx = 0, ly = 0, stack = [];
    const arr = x => x && x.length >= 6 ? Array.from(x).slice(0, 6) : I;
    ol.fnArray.forEach((f, i) => {
      const a = ol.argsArray[i];
      if (f === OPS.beginAnnotation) { inA = true; stack = []; m = mul(arr(a[2]), arr(a[3])); tm = I; return; }
      if (f === OPS.endAnnotation) { inA = false; return; }
      if (!inA) return;
      if (f === OPS.save) stack.push(m);
      else if (f === OPS.restore) m = stack.pop() || m;
      else if (f === OPS.transform) m = mul(m, arr(a));
      else if (f === OPS.paintFormXObjectBegin) { stack.push(m); if (a && a[0]) m = mul(m, arr(a[0])); }
      else if (f === OPS.paintFormXObjectEnd) m = stack.pop() || m;
      else if (f === OPS.beginText) { tm = I; lx = ly = 0; }
      else if (f === OPS.setTextMatrix) { tm = arr(a.length === 1 ? a[0] : a); lx = ly = 0; }
      else if (f === OPS.moveText) { lx += a[0]; ly += a[1]; }
      else if (f === OPS.showText) {
        const t = (a[0] || []).map(g => g && typeof g === 'object' ? g.unicode || '' : typeof g === 'number' && g < -200 ? ' ' : '').join('');
        if (!t.trim()) return;
        const q = mul(mul(m, tm), [1, 0, 0, 1, lx, ly]), u = vp.convertToViewportPoint(q[4], q[5]);
        out.push({ t, u });
      }
    });
    // the same header is often stored twice
    return out.filter((x, i) => !out.slice(0, i).some(y => y.t === x.t && Math.abs(y.u[0] - x.u[0]) < 2 && Math.abs(y.u[1] - x.u[1]) < 2));
  }
  const withLayer = p => p.notes && p.notes.length ? p.raw + '\n' + p.notes.map(x => x.t).join('\n') : p.raw;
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
    const map = [], lines = raw.split('\n'), gut = [];
    // the column 1, 2, 3 ... down the left side, counted in order so testimony that opens with a number is kept
    let want = 1;
    lines.forEach((l, i) => { const m = l.match(/^[\s·]*(\d{1,2})(?=[\s·]|$)/); if (m && +m[1] === want) { gut[i] = m[0].length; want++; } });
    const col = want > 8;
    lines.forEach((line, i) => {
      const s = line.replace(/·/g, ' ').trim();
      const inCol = col && gut[i] !== undefined;
      if (s && (inCol ? line.slice(gut[i]).replace(/[·\s]/g, '') : !NOISE.test(s))) {
        let a = 0, z = line.length;
        if (inCol) a = gut[i];
        else {
          const lead = line.match(/^\s*(?:[1-9]|1\d|2[0-8])\s+(?=[a-z])/); if (lead) a = lead[0].length;
          if (!col) { const trail = line.match(/\s+(?:[1-9]|1\d|2[0-8])\s*$/); if (trail && trail.index > a) z = trail.index; }
        }
        for (let k = a; k < z; k++) { text += line[k]; map.push(off + k); }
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

  const pageList = r => r.all || (r.all = Object.keys(r.pages).map(Number).sort((a, b) => a - b).map(n => { r.pages[n].num = n; return r.pages[n]; }));
  function locateRecordQuotes(recs, quotes, vol) {
    const seqs = recs.map(r => pageList(r).filter(p => !(r.restart && vol && p.vol) || p.vol === vol).map(recPage));
    return quotes.map(q => ({
      quote: q,
      frags: fragments(q).map(f => {
        const where = [];
        seqs.forEach(seq => seq.forEach((p, i) => {
          const nx = seq[i + 1];
          if (p.c.includes(f)) where.push({ page: p.num ?? null });
          else if (nx) {
            const j = (p.c.slice(-f.length - 1) + ' ' + nx.c.slice(0, f.length + 1)).indexOf(f), L = Math.min(p.c.length, f.length + 1);
            if (j >= 0 && j < L) where.push({ page: p.num ?? null, spans: nx.num ?? null });
          }
        }));
        return { frag: f, where, pages: where.map(w => w.page).filter(n => n != null) };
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

  return { pageAt, pageList, layerText, edgeText, recFromText, recFor, recFromName, printedPages, recLabel, statKey, parseStatute, subRange, defaultCode, recordIndex, pdfPageText, recordMatchText, parseRecordText, parseRecordPdf, stampPages, locateRecordQuotes, recordMarks, recPage, recordView, readDocx, briefBlocks, findCites, parseSource, pageWalk, levelFor, locateQuotes, fragments, cleanForMatch, cleanMap, marksIn, notePages, noteNum, caseKey, repKey, parsePin, citeInName };
})();
if (typeof module !== 'undefined') module.exports = CC;
