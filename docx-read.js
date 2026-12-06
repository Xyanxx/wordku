/* Wordku — Pembaca DOCX (offline, tanpa Mammoth).
   Mempertahankan: gaya (styles.xml + basedOn), format run (font/ukuran/warna/sorotan/dll), paragraf (rata, spasi, indent, border, shading),
   daftar bernomor/bullet bertingkat (numbering.xml), tabel (lebar kolom, gabung sel, border, shading, gaya tabel), gambar (inline/float),
   tautan & bookmark, kotak teks, field halaman, catatan kaki, header/footer, bagian (ukuran/orientasi/margin/kolom) dan perubahan terlacak (diterima). */
(function (g) {
  'use strict';
  const NS_W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const LH = 1.2; // faktor: line spacing Word 'auto 240' == CSS line-height 1.2 (dipakai juga oleh penulis DOCX)
  const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const kids = (el, n) => el ? Array.prototype.filter.call(el.childNodes, c => c.nodeType === 1 && c.localName === n) : [];
  const kid = (el, n) => { if (!el) return null; for (const c of el.childNodes) if (c.nodeType === 1 && c.localName === n) return c; return null; };
  const wa = (el, n) => { if (!el) return null; const v = el.getAttributeNS(NS_W, n); return v !== null && v !== '' ? v : el.getAttribute('w:' + n); };
  const ra = (el, n) => { if (!el) return null; const v = el.getAttributeNS(NS_R, n); return v !== null && v !== '' ? v : el.getAttribute('r:' + n); };
  const on = c => { const v = wa(c, 'val'); return !(v === '0' || v === 'false' || v === 'off'); };
  const num = v => (v === null || v === undefined || v === '' || isNaN(+v)) ? undefined : +v;
  const parseXml = s => { const d = new DOMParser().parseFromString(s, 'application/xml'); if (d.getElementsByTagName('parsererror').length) throw new Error('XML dalam DOCX tidak valid'); return d; };
  const dirname = p => p.includes('/') ? p.slice(0, p.lastIndexOf('/')) : '';
  const norm = p => { const out = []; for (const s of p.split('/')) { if (s === '..') out.pop(); else if (s && s !== '.') out.push(s); } return out.join('/'); };

  const HL = { yellow: '#ffff00', green: '#00ff00', cyan: '#00ffff', magenta: '#ff00ff', blue: '#0000ff', red: '#ff0000', darkBlue: '#000080', darkCyan: '#008080', darkGreen: '#008000', darkMagenta: '#800080', darkRed: '#800000', darkYellow: '#808000', darkGray: '#808080', lightGray: '#c0c0c0', black: '#000000', white: '#ffffff' };
  const THEME_CLR = { text1: 'dk1', dark1: 'dk1', background1: 'lt1', light1: 'lt1', text2: 'dk2', dark2: 'dk2', background2: 'lt2', light2: 'lt2', accent1: 'accent1', accent2: 'accent2', accent3: 'accent3', accent4: 'accent4', accent5: 'accent5', accent6: 'accent6', hyperlink: 'hlink', followedHyperlink: 'folHlink' };
  const FONT_ALIAS = { 'calibri': "Calibri,Carlito", 'cambria': "Cambria,Caladea", 'arial': "Arial,'Liberation Sans',Helvetica", 'times new roman': "'Times New Roman','Liberation Serif',Times", 'courier new': "'Courier New','Liberation Mono'", 'aptos': "Aptos,Calibri,Carlito", 'aptos display': "'Aptos Display',Calibri,Carlito", 'calibri light': "'Calibri Light',Calibri,Carlito", 'segoe ui': "'Segoe UI',Roboto" };
  const SERIF = /times|cambria|georgia|garamond|palatino|book|serif|minion|century|constantia/i, MONO = /courier|consolas|mono|menlo|lucida console/i;
  function fontCss(name) {
    const k = name.toLowerCase(); const generic = MONO.test(name) ? 'monospace' : (SERIF.test(name) && !/sans/i.test(name)) ? 'serif' : 'sans-serif';
    return (FONT_ALIAS[k] || ("'" + name.replace(/['"]/g, '') + "'")) + ',' + generic;
  }

  /* ---------- warna ---------- */
  function hex2rgb(h) { return [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16)]; }
  function rgb2hex(a) { return '#' + a.map(x => Math.max(0, Math.min(255, Math.round(x))).toString(16).padStart(2, '0')).join(''); }
  function colorOf(c, T, attr) {
    const val = wa(c, attr || 'val');
    if (val && /^[0-9a-fA-F]{6}$/.test(val)) return '#' + val.toLowerCase(); // Word menyimpan hasil akhir (sudah termasuk tint/shade) di atribut literal
    const tc = attr ? wa(c, attr === 'fill' ? 'themeFill' : 'themeColor') : wa(c, 'themeColor');
    if (tc && T.colors[THEME_CLR[tc] || tc]) {
      let rgb = hex2rgb(T.colors[THEME_CLR[tc] || tc]);
      const shade = wa(c, 'themeShade'), tint = wa(c, 'themeTint');
      if (shade) { const f = parseInt(shade, 16) / 255; rgb = rgb.map(x => x * f); }
      if (tint) { const f = parseInt(tint, 16) / 255; rgb = rgb.map(x => x * f + 255 * (1 - f)); }
      return rgb2hex(rgb);
    }
    return val === 'auto' ? 'auto' : null;
  }

  /* ---------- properti ---------- */
  function fontOf(c, T) {
    const th = wa(c, 'asciiTheme') || wa(c, 'hAnsiTheme');
    if (th) { const f = /^major/i.test(th) ? T.major : T.minor; if (f) return f; }
    return wa(c, 'ascii') || wa(c, 'hAnsi') || null;
  }
  function parseRPr(rPr, T) {
    const r = {}; if (!rPr) return r;
    for (const c of rPr.childNodes) {
      if (c.nodeType !== 1) continue; const v = wa(c, 'val');
      switch (c.localName) {
        case 'b': r.b = on(c); break; case 'i': r.i = on(c); break;
        case 'strike': case 'dstrike': r.strike = on(c); break;
        case 'caps': r.caps = on(c); break; case 'smallCaps': r.smallCaps = on(c); break;
        case 'vanish': r.vanish = on(c); break;
        case 'u': r.u = (v && v !== 'none') ? v : false; break;
        case 'color': { const k = colorOf(c, T); if (k) r.color = k; break; }
        case 'sz': { const n = num(v); if (n) r.sz = n / 2; break; }
        case 'rFonts': { const f = fontOf(c, T); if (f) r.font = f; break; }
        case 'highlight': r.hl = v === 'none' ? 'none' : (HL[v] || null); break;
        case 'shd': { const f = colorOf(c, T, 'fill'); if (f && f !== 'auto') r.shd = f; break; }
        case 'vertAlign': r.va = v; break;
        case 'spacing': { const n = num(v); if (n !== undefined) r.spc = n / 20; break; }
        case 'rStyle': r.rStyle = v; break;
      }
    }
    return r;
  }
  function parseBorder(c, T) {
    const v = wa(c, 'val'); if (!v) return null;
    if (v === 'nil' || v === 'none') return { none: true };
    const col = colorOf(c, T, 'color');
    return { style: v, sz: (num(wa(c, 'sz')) || 4) / 8, color: (col && col !== 'auto') ? col : '#000000', space: num(wa(c, 'space')) || 0 };
  }
  function parseBorders(el, T) { const o = {}; if (!el) return o; for (const c of el.childNodes) if (c.nodeType === 1) { const b = parseBorder(c, T); if (b) o[c.localName === 'start' ? 'left' : c.localName === 'end' ? 'right' : c.localName] = b; } return o; }
  function parsePPr(pPr, T) {
    const p = {}; if (!pPr) return p;
    for (const c of pPr.childNodes) {
      if (c.nodeType !== 1) continue; const v = wa(c, 'val');
      switch (c.localName) {
        case 'pStyle': p.style = v; break;
        case 'jc': p.jc = v; break;
        case 'spacing': { const b = num(wa(c, 'before')), a = num(wa(c, 'after')), l = num(wa(c, 'line')); if (b !== undefined) p.before = b / 20; if (a !== undefined) p.after = a / 20; if (l !== undefined) { p.line = l; p.lineRule = wa(c, 'lineRule') || 'auto'; } break; }
        case 'ind': { const l = num(wa(c, 'left') ?? wa(c, 'start')), r = num(wa(c, 'right') ?? wa(c, 'end')), f = num(wa(c, 'firstLine')), h = num(wa(c, 'hanging')); if (l !== undefined) p.left = l / 20; if (r !== undefined) p.right = r / 20; if (f !== undefined) { p.first = f / 20; } if (h !== undefined) { p.first = -h / 20; } break; }
        case 'pageBreakBefore': p.pbb = on(c); break;
        case 'contextualSpacing': p.ctxSp = on(c); break;
        case 'numPr': { const ni = kid(c, 'numId'), il = kid(c, 'ilvl'); if (ni) p.numId = num(wa(ni, 'val')); if (il) p.ilvl = num(wa(il, 'val')); break; }
        case 'outlineLvl': p.outline = num(v); break;
        case 'pBdr': p.bdr = parseBorders(c, T); break;
        case 'shd': { const f = colorOf(c, T, 'fill'); if (f && f !== 'auto') p.shd = f; break; }
        case 'sectPr': p.sectPr = c; break;
      }
    }
    return p;
  }
  function mergeInto(t, s) {
    for (const k in s) { if (s[k] === undefined) continue; if (k === 'bdr') t.bdr = Object.assign({}, t.bdr, s.bdr); else t[k] = s[k]; }
    return t;
  }

  /* ---------- tema, gaya, penomoran ---------- */
  function parseTheme(xml) {
    const T = { colors: {}, major: null, minor: null }; if (!xml) return T;
    const d = parseXml(xml), cs = d.getElementsByTagNameNS('*', 'clrScheme')[0];
    if (cs) for (const c of cs.childNodes) if (c.nodeType === 1 && c.firstElementChild) { const e = c.firstElementChild; T.colors[c.localName] = (e.getAttribute('val') || e.getAttribute('lastClr') || '000000').toLowerCase(); }
    const mj = d.getElementsByTagNameNS('*', 'majorFont')[0], mn = d.getElementsByTagNameNS('*', 'minorFont')[0];
    const lat = e => { const l = e && e.getElementsByTagNameNS('*', 'latin')[0]; const f = l && l.getAttribute('typeface'); return f && !f.startsWith('+') ? f : null; };
    T.major = lat(mj); T.minor = lat(mn); return T;
  }
  function parseStyles(xml, T) {
    const S = { docR: {}, docP: {}, map: {}, defP: null, defTbl: null };
    if (!xml) return S;
    const d = parseXml(xml), root = d.documentElement, dd = kid(root, 'docDefaults');
    if (dd) { S.docR = parseRPr(kid(kid(dd, 'rPrDefault'), 'rPr'), T); S.docP = parsePPr(kid(kid(dd, 'pPrDefault'), 'pPr'), T); }
    for (const s of kids(root, 'style')) {
      const id = wa(s, 'styleId'), type = wa(s, 'type'), st = { id, type, name: (wa(kid(s, 'name'), 'val') || '').toLowerCase(), basedOn: wa(kid(s, 'basedOn'), 'val'), p: parsePPr(kid(s, 'pPr'), T), r: parseRPr(kid(s, 'rPr'), T) };
      if (type === 'paragraph' && wa(s, 'default') === '1') S.defP = id;
      if (type === 'table') {
        if (wa(s, 'default') === '1') S.defTbl = id;
        const tp = kid(s, 'tblPr'); st.tbl = { borders: parseBorders(kid(tp, 'tblBorders'), T), cellMar: parseCellMar(kid(tp, 'tblCellMar')), cond: {} };
        const tcp = kid(s, 'tcPr'); st.tbl.whole = { tc: parseTcPr(tcp, T) };
        for (const sp of kids(s, 'tblStylePr')) st.tbl.cond[wa(sp, 'type')] = { p: parsePPr(kid(sp, 'pPr'), T), r: parseRPr(kid(sp, 'rPr'), T), tc: parseTcPr(kid(sp, 'tcPr'), T) };
      }
      S.map[id] = st;
    }
    return S;
  }
  function chain(S, id, kind) { // gabungan p / r sepanjang rantai basedOn
    const list = []; const seen = new Set();
    while (id && S.map[id] && !seen.has(id)) { seen.add(id); list.unshift(S.map[id]); id = S.map[id].basedOn; }
    const out = {}; list.forEach(s => mergeInto(out, s[kind])); return out;
  }
  function parseCellMar(el) {
    if (!el) return null; const o = {};
    for (const c of el.childNodes) if (c.nodeType === 1) { const n = num(wa(c, 'w')); if (n !== undefined) o[({ start: 'left', end: 'right' })[c.localName] || c.localName] = n / 20; }
    return o;
  }
  function parseTcPr(tcPr, T) {
    const o = {}; if (!tcPr) return o;
    const w = kid(tcPr, 'tcW'); if (w) { o.wType = wa(w, 'type'); o.w = num(wa(w, 'w')); }
    const gs = kid(tcPr, 'gridSpan'); if (gs) o.span = num(wa(gs, 'val')) || 1;
    const vm = kid(tcPr, 'vMerge'); if (vm) o.vm = wa(vm, 'val') === 'restart' ? 'restart' : 'cont';
    o.borders = parseBorders(kid(tcPr, 'tcBorders'), T);
    const sh = kid(tcPr, 'shd'); if (sh) { const f = colorOf(sh, T, 'fill'); if (f && f !== 'auto') o.shd = f; }
    const va = kid(tcPr, 'vAlign'); if (va) o.va = wa(va, 'val');
    o.mar = parseCellMar(kid(tcPr, 'tcMar'));
    return o;
  }
  function parseNumbering(xml, T) {
    const N = { abs: {}, num: {} }; if (!xml) return N;
    const root = parseXml(xml).documentElement;
    for (const a of kids(root, 'abstractNum')) {
      const lv = {};
      for (const l of kids(a, 'lvl')) {
        const il = num(wa(l, 'ilvl')) || 0, ppr = parsePPr(kid(l, 'pPr'), T);
        lv[il] = { fmt: wa(kid(l, 'numFmt'), 'val') || 'decimal', text: wa(kid(l, 'lvlText'), 'val') || '', start: num(wa(kid(l, 'start'), 'val')) ?? 1, left: ppr.left, first: ppr.first, pStyle: wa(kid(l, 'pStyle'), 'val') };
      }
      N.abs[wa(a, 'abstractNumId')] = lv;
    }
    for (const n of kids(root, 'num')) {
      const o = { abs: wa(kid(n, 'abstractNumId'), 'val'), ovr: {} };
      for (const ov of kids(n, 'lvlOverride')) { const so = kid(ov, 'startOverride'); if (so) o.ovr[num(wa(ov, 'ilvl')) || 0] = num(wa(so, 'val')); }
      N.num[wa(n, 'numId')] = o;
    }
    return N;
  }
  function lvlInfo(N, numId, ilvl) {
    const n = N.num[numId]; if (!n) return { fmt: 'bullet', text: '•', start: 1, left: 36 * (ilvl + 1) / 2 + 18 * ilvl };
    const lv = N.abs[n.abs] || {}, l = Object.assign({}, lv[ilvl] || lv[0] || { fmt: 'decimal', text: '%1.', start: 1 });
    if (n.ovr[ilvl] !== undefined) l.start = n.ovr[ilvl];
    if (l.left === undefined) l.left = 36 * (ilvl + 1);
    return l;
  }
  function listType(l) {
    if (l.fmt === 'bullet' || l.fmt === 'none') {
      const ch = l.text ? l.text.charCodeAt(0) : 0x2022, t = l.text || '';
      if (t === 'o' || ch === 0xF06F) return { tag: 'ul', css: 'circle' };
      if (ch === 0xF0A7 || ch === 0x25AA || ch === 0x25A0 || ch === 0xF0A8) return { tag: 'ul', css: 'square' };
      if (ch === 0x2013 || ch === 0x2014 || t === '-') return { tag: 'ul', css: '"– "' };
      return { tag: 'ul', css: 'disc' };
    }
    const m = { decimal: 'decimal', lowerLetter: 'lower-alpha', upperLetter: 'upper-alpha', lowerRoman: 'lower-roman', upperRoman: 'upper-roman', decimalZero: 'decimal-leading-zero' };
    return { tag: 'ol', css: m[l.fmt] || 'decimal' };
  }

  /* ---------- util gambar ---------- */
  const MIME = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', svg: 'image/svg+xml', webp: 'image/webp', tif: 'image/tiff', tiff: 'image/tiff' };
  function b64(u8) { let s = ''; for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000)); return btoa(s); }

  /* ====================================================================== */
  async function readDocx(buf, fileName) {
    const files = await WZip.read(buf), txt = n => files.has(n) ? WZip.text(files.get(n)) : null;
    if (!files.has('[Content_Types].xml') && !files.has('word/document.xml')) throw new Error('File ini bukan dokumen Word (.docx) yang valid.');
    // dokumen utama
    let mainPath = 'word/document.xml'; const rr = txt('_rels/.rels');
    if (rr) for (const r of parseXml(rr).documentElement.childNodes) if (r.nodeType === 1 && /officeDocument$/.test(r.getAttribute('Type') || '')) mainPath = norm((r.getAttribute('Target') || '').replace(/^\//, ''));
    if (!files.has(mainPath)) throw new Error('Isi dokumen (document.xml) tidak ditemukan.');
    const base = dirname(mainPath);
    const loadRels = part => {
      const m = new Map(), rp = dirname(part) + '/_rels/' + part.split('/').pop() + '.rels', x = txt(rp.replace(/^\//, ''));
      if (x) for (const r of parseXml(x).documentElement.childNodes) if (r.nodeType === 1) m.set(r.getAttribute('Id'), { target: r.getAttribute('Target'), type: r.getAttribute('Type') || '', ext: r.getAttribute('TargetMode') === 'External' });
      return m;
    };
    const mainRels = loadRels(mainPath);
    const relOfType = (re) => { for (const [, v] of mainRels) if (re.test(v.type)) return norm(base + '/' + v.target); return null; };
    const T = parseTheme(txt(relOfType(/\/theme$/) || 'word/theme/theme1.xml'));
    const S = parseStyles(txt(relOfType(/\/styles$/) || 'word/styles.xml'), T);
    const N = parseNumbering(txt(relOfType(/\/numbering$/) || 'word/numbering.xml'), T);
    const warnings = new Set();

    // font dasar dokumen
    const baseFont = S.docR.font || T.minor || 'Calibri', baseSize = S.docR.sz || 10;
    const normalP = S.defP ? chain(S, S.defP, 'p') : {};
    const normalR = S.defP ? chain(S, S.defP, 'r') : {};
    const docBaseR = mergeInto(mergeInto({}, S.docR), normalR);
    const docBaseP = mergeInto(mergeInto({}, S.docP), normalP);
    const bFont = docBaseR.font || baseFont, bSize = docBaseR.sz || baseSize;

    const fnState = { refs: [], notes: {} };
    // footnotes
    const fnPath = relOfType(/\/footnotes$/) || (files.has('word/footnotes.xml') ? 'word/footnotes.xml' : null);
    const fnDoc = fnPath && txt(fnPath) ? parseXml(txt(fnPath)).documentElement : null;
    const fnRels = fnPath ? loadRels(fnPath) : new Map();

    function ctxFor(part, rels) { return { part, rels, dir: dirname(part), cell: null, fld: [] }; }

    function imgSrc(ctx, rid) {
      const rel = ctx.rels.get(rid); if (!rel || rel.ext) return null;
      const path = rel.target.startsWith('/') ? norm(rel.target) : norm(ctx.dir + '/' + rel.target), data = files.get(path);
      if (!data) return null; const ext = path.split('.').pop().toLowerCase();
      if (ext === 'emf' || ext === 'wmf' || ext === 'wdp') { warnings.add('Gambar format ' + ext.toUpperCase() + ' tidak dapat ditampilkan.'); return 'unsupported'; }
      return 'data:' + (MIME[ext] || 'image/png') + ';base64,' + b64(data);
    }

    /* ----- inline ----- */
    const TAB = '<span class="tab" style="display:inline-block;width:36pt"> </span>';
    function wrapFor(eff, tag, ctx) {
      const css = [], isH = /^h\d$/.test(tag);
      if (eff.font && eff.font !== bFont) css.push('font-family:' + fontCss(eff.font));
      const defSz = isH ? ({ h1: 20, h2: 16, h3: 13 }[tag] || 12) : bSize;
      if (eff.sz && Math.abs(eff.sz - defSz) > 0.01) css.push('font-size:' + eff.sz + 'pt');
      if (eff.color && eff.color !== 'auto' && eff.color !== '#000000') css.push('color:' + eff.color);
      const bg = eff.hl && eff.hl !== 'none' ? eff.hl : (eff.hl === 'none' ? null : eff.shd);
      if (bg) css.push('background-color:' + bg);
      if (eff.caps) css.push('text-transform:uppercase');
      if (eff.smallCaps) css.push('font-variant:small-caps');
      if (eff.spc) css.push('letter-spacing:' + eff.spc + 'pt');
      if (isH && !eff.b) css.push('font-weight:400');
      if (eff.u && eff.u !== 'single' && eff.u !== true) css.push('text-decoration-style:' + (/double/.test(eff.u) ? 'double' : /dot/.test(eff.u) ? 'dotted' : /dash/.test(eff.u) ? 'dashed' : /wave/.test(eff.u) ? 'wavy' : 'solid'));
      let o = css.length ? '<span style="' + css.join(';') + '">' : '', c = css.length ? '</span>' : '';
      if (!isH && eff.b) { o += '<b>'; c = '</b>' + c; }
      if (eff.i) { o += '<i>'; c = '</i>' + c; }
      if (eff.u) { o += '<u>'; c = '</u>' + c; }
      if (eff.strike) { o += '<s>'; c = '</s>' + c; }
      if (eff.va === 'superscript') { o += '<sup>'; c = '</sup>' + c; } else if (eff.va === 'subscript') { o += '<sub>'; c = '</sub>' + c; }
      return { o, c };
    }

    function inlineOf(p, ctx, base, tag, st) { // -> segs
      const segs = [];
      const link = () => { for (let i = ctx.fld.length - 1; i >= 0; i--) if (ctx.fld[i].link) return ctx.fld[i].link; return st.link || null; };
      const dead = () => ctx.fld.some(f => f.phase === 'instr' || f.phase === 'drop');
      const emit = s => { if (dead()) return; s.link = link(); segs.push(s); };
      const fieldAtom = (instr) => {
        const w = (instr.trim().split(/\s+/)[0] || '').toUpperCase();
        if (w === 'PAGE' || w === 'NUMPAGES' || w === 'SECTIONPAGES') { segs.push({ k: 'h', html: '<span class="fld" data-field="' + (w === 'PAGE' ? 'PAGE' : 'NUMPAGES') + '" contenteditable="false">#</span>', link: null }); return 'drop'; }
        if (w === 'HYPERLINK') { const m = instr.match(/"([^"]*)"/), l = instr.match(/\\l\s+"([^"]*)"/); return { link: l ? '#' + l[1] : (m ? m[1] : null) }; }
        return 'pass';
      };
      const doRun = r => {
        const rPr = parseRPr(kid(r, 'rPr'), T), rs = rPr.rStyle ? chain(S, rPr.rStyle, 'r') : {};
        const eff = mergeInto(mergeInto(mergeInto({}, base), rs), rPr); if (eff.vanish) return;
        const w = wrapFor(eff, tag, ctx);
        for (const c of r.childNodes) {
          if (c.nodeType !== 1) continue;
          switch (c.localName) {
            case 't': if (c.textContent) emit({ k: 't', o: w.o, c: w.c, text: esc(c.textContent) }); break;
            case 'tab': emit({ k: 't', o: '', c: '', text: TAB, raw: true }); break;
            case 'br': { const ty = wa(c, 'type'); if (ty === 'page') emit({ k: 'pb' }); else emit({ k: 'h', html: '<br>' }); break; }
            case 'cr': emit({ k: 'h', html: '<br>' }); break;
            case 'noBreakHyphen': emit({ k: 't', o: w.o, c: w.c, text: '\u2011' }); break;
            case 'sym': { const ch = wa(c, 'char'); if (ch) { const cc = parseInt(ch, 16); emit({ k: 't', o: w.o, c: w.c, text: esc(String.fromCharCode(cc > 0xF000 ? cc - 0xF000 : cc)) }); } break; }
            case 'footnoteReference': { const id = wa(c, 'id'); fnState.refs.push(id); emit({ k: 'h', html: '<sup class="fnref" data-fn="' + esc(id) + '">' + fnState.refs.length + '</sup>' }); break; }
            case 'fldChar': {
              const ty = wa(c, 'fldCharType');
              if (ty === 'begin') ctx.fld.push({ phase: 'instr', instr: '', link: null });
              else if (ty === 'separate') { const f = ctx.fld[ctx.fld.length - 1]; if (f && f.phase === 'instr') { const res = fieldAtom(f.instr); f.phase = res === 'drop' ? 'drop' : 'pass'; if (res && res.link) f.link = res.link; } }
              else if (ty === 'end') { const f = ctx.fld.pop(); if (f && f.phase === 'instr') fieldAtom(f.instr); }
              break;
            }
            case 'instrText': { const f = ctx.fld[ctx.fld.length - 1]; if (f && f.phase === 'instr') f.instr += c.textContent; break; }
            case 'drawing': case 'pict': case 'object': drawing(c, ctx, st, emit); break;
            case 'AlternateContent': { const ch = kid(c, 'Choice'); if (ch) for (const x of ch.childNodes) if (x.nodeType === 1 && x.localName === 'drawing') drawing(x, ctx, st, emit); break; }
          }
        }
      };
      const walk = parent => {
        for (const c of parent.childNodes) {
          if (c.nodeType !== 1) continue;
          switch (c.localName) {
            case 'r': doRun(c); break;
            case 'hyperlink': {
              const rid = ra(c, 'id'), an = wa(c, 'anchor'); let href = null;
              if (rid && ctx.rels.get(rid)) href = ctx.rels.get(rid).target; else if (an) href = '#' + an;
              const prev = st.link; if (href) st.link = href; walk(c); st.link = prev; break;
            }
            case 'ins': case 'smartTag': case 'customXml': case 'sdt': case 'dir': case 'bdo': case 'moveTo': walk(c.localName === 'sdt' ? (kid(c, 'sdtContent') || c) : c); break;
            case 'sdtContent': walk(c); break;
            case 'fldSimple': {
              const instr = wa(c, 'instr') || '', res = fieldAtom(instr);
              if (res === 'drop') break;
              const prev = st.link; if (res && res.link) st.link = res.link; walk(c); st.link = prev; break;
            }
            case 'bookmarkStart': { const nm = wa(c, 'name'); if (nm && !dead()) segs.push({ k: 'h', html: '<a id="' + esc(nm) + '" data-bm="1"></a>', link: null }); break; }
            case 'oMath': case 'oMathPara': { const t = Array.from(c.getElementsByTagNameNS('*', 't')).map(x => x.textContent).join(''); if (t) emit({ k: 'h', html: '<span class="math" style="font-family:\'Cambria Math\',Cambria,serif;font-style:italic">' + esc(t) + '</span>' }); break; }
            // del, moveFrom, proofErr, commentRange*, dll. diabaikan
          }
        }
      };
      walk(p);
      return segs;
    }

    function drawing(d, ctx, st, emit) {
      const extent = d.getElementsByTagNameNS('*', 'extent')[0], dp = d.getElementsByTagNameNS('*', 'docPr')[0];
      const anchor = d.getElementsByTagNameNS('*', 'anchor')[0];
      if (anchor && anchor.getAttribute('behindDoc') === '1') { warnings.add('Gambar latar/watermark (di belakang teks) tidak ditampilkan.'); return; }
      const tx = d.getElementsByTagNameNS('*', 'txbxContent')[0];
      if (tx) { const inner = blocks(tx, ctx, null); st.after.push('<div class="textbox" style="border:1px solid #999;padding:6px;margin:4px 0">' + (inner || '<p><br></p>') + '</div>'); return; }
      const blips = d.getElementsByTagNameNS('*', 'blip');
      let src = null, w = null, alt = dp ? (dp.getAttribute('descr') || dp.getAttribute('name') || '') : '';
      if (blips.length) { const rid = blips[0].getAttributeNS(NS_R, 'embed') || blips[0].getAttribute('r:embed') || blips[0].getAttributeNS(NS_R, 'link'); src = rid ? imgSrc(ctx, rid) : null; }
      else { const im = d.getElementsByTagNameNS('*', 'imagedata')[0]; if (im) { const rid = im.getAttributeNS(NS_R, 'id') || im.getAttribute('r:id'); src = rid ? imgSrc(ctx, rid) : null; const sh = d.getElementsByTagNameNS('*', 'shape')[0], sty = sh && sh.getAttribute('style') || '', m = sty.match(/width:([\d.]+)(pt|px)/); if (m) w = Math.round(+m[1] * (m[2] === 'pt' ? 96 / 72 : 1)); } }
      if (extent) { const cx = +extent.getAttribute('cx'); if (cx) w = Math.round(cx / 9525); }
      if (src === 'unsupported') { emit({ k: 'h', html: '<span style="color:#888">[gambar tidak didukung]</span>' }); return; }
      if (!src) return;
      let css = 'max-width:100%;height:auto;' + (w ? 'width:' + w + 'px;' : '');
      if (anchor) {
        const ph = anchor.getElementsByTagNameNS('*', 'positionH')[0], al = ph && ph.getElementsByTagNameNS('*', 'align')[0], wrapNone = anchor.getElementsByTagNameNS('*', 'wrapNone').length;
        if (!wrapNone && al && /left|right/.test(al.textContent)) css += 'float:' + al.textContent.trim() + ';margin:4px 10px;';
      }
      emit({ k: 'h', html: '<img src="' + src + '" alt="' + esc(alt) + '" style="' + css + '">' });
    }

    function renderSegs(segs) {
      const plain = list => {
        let html = '', i = 0;
        while (i < list.length) {
          const s = list[i];
          if (s.k === 't') { let j = i, t = ''; while (j < list.length && list[j].k === 't' && list[j].o === s.o && list[j].c === s.c) { t += list[j].text; j++; } html += s.o + t + s.c; i = j; }
          else { html += s.html || ''; i++; }
        }
        return html;
      };
      let html = '', i = 0;
      while (i < segs.length) {
        const l = segs[i].link; let j = i; while (j < segs.length && segs[j].link === l) j++;
        const part = plain(segs.slice(i, j).filter(s => s.k !== 'pb'));
        html += l ? '<a href="' + esc(l) + '">' + part + '</a>' : part; i = j;
      }
      return html;
    }

    /* ----- paragraf ----- */
    function paraItems(p, ctx) { // -> {items:[], sect}
      const direct = parsePPr(kid(p, 'pPr'), T);
      const sid = direct.style || S.defP, sty = sid ? chain(S, sid, 'p') : {}, styR = sid ? chain(S, sid, 'r') : {};
      const eff = mergeInto(mergeInto(mergeInto(mergeInto({}, docBaseP), ctx.cell ? ctx.cell.p : {}), sty), direct);
      const base = mergeInto(mergeInto(mergeInto({}, docBaseR), ctx.cell ? ctx.cell.r : {}), styR);
      const st = S.map[sid] || {}, nm = st.name || '';
      let tag = 'p', m;
      if ((m = nm.match(/^heading (\d)/)) || (m = (sid || '').match(/^Heading(\d)$/i))) tag = 'h' + Math.min(6, +m[1]);
      else if (nm === 'title') tag = 'h1';
      else if (eff.outline !== undefined && eff.outline < 6 && /heading/.test(nm)) tag = 'h' + (eff.outline + 1);
      // penomoran
      let numId = direct.numId, ilvl = direct.ilvl;
      if (numId === undefined && sty.numId !== undefined) { numId = sty.numId; if (ilvl === undefined) ilvl = sty.ilvl; }
      const isList = numId !== undefined && numId !== 0 && ctx.part.indexOf('footnotes') < 0 && !!N.num[numId];
      if (isList && ilvl === undefined) { ilvl = 0; const n = N.num[numId], lv = N.abs[n.abs] || {}; for (const k in lv) if (lv[k].pStyle && lv[k].pStyle === sid) ilvl = +k; }
      // CSS paragraf
      const css = [];
      const al = { left: 'left', start: 'left', center: 'center', right: 'right', end: 'right', both: 'justify', distribute: 'justify', justify: 'justify' }[eff.jc];
      if (al) css.push('text-align:' + al);
      if (isList && eff.ctxSp) css.push('margin-top:0pt', 'margin-bottom:0pt'); else css.push('margin-top:' + (eff.before || 0) + 'pt', 'margin-bottom:' + (eff.after || 0) + 'pt');
      if (!isList) {
        if (eff.left) css.push('margin-left:' + eff.left + 'pt'); if (eff.right) css.push('margin-right:' + eff.right + 'pt');
        if (eff.first) css.push('text-indent:' + eff.first + 'pt');
      }
      if (eff.line) { if (eff.lineRule === 'exact') css.push('line-height:' + (eff.line / 20) + 'pt'); else if (eff.lineRule === 'atLeast') css.push('line-height:' + Math.max(eff.line / 20, 0) + 'pt'); else css.push('line-height:' + (+(eff.line / 240 * LH).toFixed(3))); }
      if (eff.bdr) for (const sd of ['top', 'bottom', 'left', 'right']) { const b = eff.bdr[sd]; if (b) css.push('border-' + sd + ':' + (b.none ? 'none' : Math.max(1, Math.round(b.sz * 96 / 72)) + 'px ' + (/double/.test(b.style) ? 'double' : /dot/.test(b.style) ? 'dotted' : /dash/.test(b.style) ? 'dashed' : 'solid') + ' ' + b.color)); if (b && !b.none && b.space) css.push('padding-' + sd + ':' + b.space + 'pt'); }
      if (eff.shd) css.push('background-color:' + eff.shd);
      const stt = { link: null, after: [] };
      // pecah di page break
      const segs = inlineOf(p, ctx, base, tag, stt), items = [];
      if (eff.pbb && !isList) items.push({ t: 'h', html: '<div class="page-break"></div>' });
      const cls = nm === 'title' ? ' class="doc-title"' : '';
      const mk = (list, first) => {
        const inner = renderSegs(list).replace(/(<br>)+$/, m => m) || '<br>';
        if (isList && first) return { t: 'li', inner, css: css.filter(c => !/^(margin-left|margin-right|text-indent)/.test(c)).join(';'), numId, ilvl, ctxSp: !!eff.ctxSp, mt: eff.before || 0, mb: eff.after || 0 };
        return { t: 'h', html: '<' + tag + cls + ' style="' + css.join(';') + '">' + inner + '</' + tag + '>' };
      };
      let cur = [], first = true, broke = false;
      for (const s of segs) {
        if (s.k === 'pb') { if (cur.length) { items.push(mk(cur, first)); first = false; } items.push({ t: 'h', html: '<div class="page-break"></div>' }); cur = []; broke = true; }
        else cur.push(s);
      }
      if (cur.length || (first && !broke)) items.push(mk(cur, first));
      stt.after.forEach(h => items.push({ t: 'h', html: h }));
      return { items, sect: direct.sectPr || null };
    }

    /* ----- tabel ----- */
    function tableHtml(tbl, ctx) {
      const pr = kid(tbl, 'tblPr'), sid = wa(kid(pr, 'tblStyle'), 'val') || S.defTbl, ts = (S.map[sid] && S.map[sid].tbl) || { borders: {}, cond: {}, whole: { tc: {} }, cellMar: null };
      const wholeP = sid ? chain(S, sid, 'p') : {}, wholeR = sid ? chain(S, sid, 'r') : {};
      // gabungkan rantai basedOn untuk gaya tabel
      let tsm = { borders: {}, cond: {}, whole: { tc: {} }, cellMar: null };
      { const ids = []; let id = sid; const seen = new Set(); while (id && S.map[id] && !seen.has(id)) { seen.add(id); ids.unshift(id); id = S.map[id].basedOn; } for (const i of ids) { const t = S.map[i].tbl; if (!t) continue; Object.assign(tsm.borders, t.borders); if (t.cellMar) tsm.cellMar = Object.assign({}, tsm.cellMar, t.cellMar); for (const k in t.cond) tsm.cond[k] = t.cond[k]; } }
      const direct = { borders: parseBorders(kid(pr, 'tblBorders'), T), mar: parseCellMar(kid(pr, 'tblCellMar')) };
      const tw = kid(pr, 'tblW'), jc = wa(kid(pr, 'jc'), 'val'), ind = num(wa(kid(pr, 'tblInd'), 'w'));
      const look = kid(pr, 'tblLook'); let lk = { firstRow: true, lastRow: false, firstCol: true, lastCol: false, noHBand: false, noVBand: false };
      if (look) {
        const hx = wa(look, 'val'); if (hx) { const n = parseInt(hx, 16); lk = { firstRow: !!(n & 0x20), lastRow: !!(n & 0x40), firstCol: !!(n & 0x80), lastCol: !!(n & 0x100), noHBand: !!(n & 0x200), noVBand: !!(n & 0x400) }; }
        for (const k of Object.keys(lk)) { const v = wa(look, k); if (v !== null) lk[k] = v === '1' || v === 'true'; }
      }
      const grid = kids(kid(tbl, 'tblGrid'), 'gridCol').map(c => num(wa(c, 'w')) || 0);
      const rows = kids(tbl, 'tr'), R = [];
      rows.forEach((tr, ri) => {
        const trPr = kid(tr, 'trPr'); let col = 0; const gb = num(wa(kid(trPr, 'gridBefore'), 'val')) || 0; col += gb;
        const cells = [];
        for (const tc of kids(tr, 'tc')) { const pr2 = parseTcPr(kid(tc, 'tcPr'), T), span = pr2.span || 1; cells.push({ tc, pr: pr2, col, span, skip: false, rowspan: 1 }); col += span; }
        R.push({ tr, cells, hdr: !!kid(trPr, 'tblHeader'), h: num(wa(kid(trPr, 'trHeight'), 'val')) });
        if (col > grid.length) while (grid.length < col) grid.push(grid.length ? grid[grid.length - 1] : 1500);
      });
      R.forEach((row, ri) => row.cells.forEach(c => { if (c.pr.vm === 'restart') { for (let r2 = ri + 1; r2 < R.length; r2++) { const x = R[r2].cells.find(y => y.col === c.col && y.pr.vm === 'cont'); if (!x) break; x.skip = true; c.rowspan++; } } }));
      const nCols = grid.length, nRows = R.length, sumGrid = grid.reduce((a, b) => a + b, 0) || 1;
      const defMar = Object.assign({ left: 5.4, right: 5.4, top: 0, bottom: 0 }, tsm.cellMar, direct.mar);
      const bcss = b => !b ? null : b.none ? 'none' : Math.max(1, Math.round(b.sz * 96 / 72)) + 'px ' + (/double/.test(b.style) ? 'double' : /dot/.test(b.style) ? 'dotted' : /dash/.test(b.style) ? 'dashed' : 'solid') + ' ' + b.color;
      let wcss;
      if (tw && wa(tw, 'type') === 'dxa' && num(wa(tw, 'w'))) wcss = Math.round(num(wa(tw, 'w')) / 15) + 'px';
      else if (tw && wa(tw, 'type') === 'pct' && num(wa(tw, 'w'))) { const v = num(wa(tw, 'w')); wcss = (/%/.test(wa(tw, 'w')) ? parseFloat(wa(tw, 'w')) : v / 50) + '%'; }
      else wcss = Math.round(sumGrid / 15) + 'px';
      let tcss = 'border-collapse:collapse;table-layout:fixed;max-width:100%;width:' + wcss;
      if (jc === 'center') tcss += ';margin-left:auto;margin-right:auto'; else if (jc === 'right' || jc === 'end') tcss += ';margin-left:auto'; else if (ind) tcss += ';margin-left:' + Math.round(ind / 15) + 'px';
      let html = '<table style="' + tcss + '"><colgroup>' + grid.map(w => '<col style="width:' + (w / sumGrid * 100).toFixed(3) + '%">').join('') + '</colgroup><tbody>';
      R.forEach((row, ri) => {
        html += '<tr' + (row.hdr ? ' data-hdr="1"' : '') + (row.h ? ' style="height:' + Math.round(row.h / 15) + 'px"' : '') + '>';
        const band = (ri - (lk.firstRow ? 1 : 0));
        row.cells.forEach(c => {
          if (c.skip) return;
          // gaya kondisional
          const conds = ['wholeTable'];
          if (!lk.noHBand && !(lk.firstRow && ri === 0) && !(lk.lastRow && ri === nRows - 1)) conds.push(band % 2 === 0 ? 'band1Horz' : 'band2Horz');
          if (lk.firstCol && c.col === 0) conds.push('firstCol'); if (lk.lastCol && c.col + c.span >= nCols) conds.push('lastCol');
          if (lk.firstRow && ri === 0) conds.push('firstRow'); if (lk.lastRow && ri + c.rowspan >= nRows) conds.push('lastRow');
          const cb = { p: mergeInto({}, wholeP), r: mergeInto({}, wholeR) }; let shd = null, cbd = {};
          conds.forEach(k => { const cd = tsm.cond[k]; if (!cd) return; mergeInto(cb.p, cd.p); mergeInto(cb.r, cd.r); if (cd.tc.shd) shd = cd.tc.shd; if (cd.tc.borders) Object.assign(cbd, cd.tc.borders); });
          if (c.pr.shd) shd = c.pr.shd;
          const css = [];
          const top = ri === 0 ? 'top' : 'insideH', bot = ri + c.rowspan >= nRows ? 'bottom' : 'insideH', lef = c.col === 0 ? 'left' : 'insideV', rig = c.col + c.span >= nCols ? 'right' : 'insideV';
          const pick = (side, edge) => (c.pr.borders && c.pr.borders[side]) || cbd[side] || cbd[edge] || direct.borders[edge] || tsm.borders[edge] || null;
          [['top', top], ['bottom', bot], ['left', lef], ['right', rig]].forEach(([side, edge]) => { const v = bcss(pick(side, edge)); css.push('border-' + side + ':' + (v || 'none')); });
          if (shd) css.push('background-color:' + shd);
          if (c.pr.va) css.push('vertical-align:' + (c.pr.va === 'center' ? 'middle' : c.pr.va === 'bottom' ? 'bottom' : 'top')); else css.push('vertical-align:top');
          const mar = Object.assign({}, defMar, c.pr.mar || {}); css.push('padding:' + [mar.top || 0, mar.right, mar.bottom || 0, mar.left].join('pt ') + 'pt');
          const sub = Object.assign({}, ctx, { cell: { p: mergeInto(mergeInto({}, ctx.cell ? ctx.cell.p : {}), cb.p), r: mergeInto(mergeInto({}, ctx.cell ? ctx.cell.r : {}), cb.r) } });
          let inner = blocks(c.tc, sub, null); if (!inner) inner = '<p><br></p>';
          html += '<td' + (c.span > 1 ? ' colspan="' + c.span + '"' : '') + (c.rowspan > 1 ? ' rowspan="' + c.rowspan + '"' : '') + ' style="' + css.join(';') + '">' + inner + '</td>';
        });
        html += '</tr>';
      });
      return html + '</tbody></table>';
    }

    /* ----- blok & daftar ----- */
    function blocks(parent, ctx, onSect) {
      let out = '';
      const st = []; const cnt = {};
      const closeAll = () => { while (st.length) out += '</li></' + st.pop().tag + '>'; };
      const addLi = it => {
        const { numId, ilvl } = it, L = lvlInfo(N, numId, ilvl), ty = listType(L);
        while (st.length && st[st.length - 1].ilvl > ilvl) out += '</li></' + st.pop().tag + '>';
        let top = st[st.length - 1];
        if (top && top.ilvl === ilvl && top.numId === numId) out += '</li>';
        else {
          if (top && top.ilvl === ilvl) { out += '</li></' + st.pop().tag + '>'; top = st[st.length - 1]; }
          const key = numId + '|' + ilvl; let start = L.start; if (ty.tag === 'ol' && cnt[key] !== undefined) start = cnt[key] + 1;
          const parentLeft = top ? lvlInfo(N, top.numId, top.ilvl).left : 0; let pad = (L.left || 0) - (parentLeft || 0); if (pad <= 0) pad = 18;
          const lm = (!top && it.ctxSp) ? 'margin:' + it.mt + 'pt 0 ' + it.mb + 'pt' : 'margin:0';
          out += '<' + ty.tag + (ty.tag === 'ol' && start !== 1 ? ' start="' + start + '"' : '') + ' style="list-style-type:' + ty.css + ';padding-left:' + pad + 'pt;' + lm + '" data-numfmt="' + esc(L.fmt) + '" data-lvltext="' + esc(L.text) + '" data-ilvl="' + ilvl + '">';
          st.push({ tag: ty.tag, numId, ilvl });
        }
        const key = numId + '|' + ilvl; cnt[key] = (cnt[key] === undefined ? (L.start - 1) : cnt[key]) + 1;
        if (ty.tag === 'ol' && st.length) { /* nomor lanjutan ditangani lewat start pada pembukaan daftar */ }
        for (const k in cnt) { const [n, l] = k.split('|'); if (+n === numId && +l > ilvl) delete cnt[k]; }
        out += '<li' + (it.css ? ' style="' + it.css + '"' : '') + '>' + it.inner;
      };
      for (const el of parent.childNodes) {
        if (el.nodeType !== 1) continue;
        switch (el.localName) {
          case 'p': {
            const r = paraItems(el, ctx);
            for (const it of r.items) { if (it.t === 'li') addLi(it); else { closeAll(); out += it.html; } }
            if (r.sect && onSect) { closeAll(); out = onSect(r.sect, out); }
            break;
          }
          case 'tbl': closeAll(); out += tableHtml(el, ctx); break;
          case 'sdt': { const c = kid(el, 'sdtContent'); if (c) { closeAll(); const inner = blocks(c, ctx, onSect ? ((s, h) => { const r = onSect(s, out + h); out = ''; return r; }) : null); out += inner; } break; }
          case 'sdtContent': case 'customXml': case 'ins': closeAll(); out += blocks(el, ctx, null); break;
          case 'bookmarkStart': { const nm = wa(el, 'name'); if (nm) { closeAll(); out += '<a id="' + esc(nm) + '" data-bm="1"></a>'; } break; }
        }
      }
      closeAll();
      return out;
    }

    /* ----- bagian (section) ----- */
    const mainCtx = ctxFor(mainPath, mainRels);
    const doc = parseXml(txt(mainPath)), body = kid(doc.documentElement, 'body');
    if (!body) throw new Error('Isi dokumen kosong atau rusak.');
    const sections = [];
    const rest = blocks(body, mainCtx, (sect, html) => { sections.push({ sect, html }); return ''; });
    const finalSect = kid(body, 'sectPr');
    if (rest || !sections.length) sections.push({ sect: finalSect, html: rest || '<p><br></p>' });
    else if (finalSect) sections[sections.length - 1].sect = sections[sections.length - 1].sect || finalSect;

    const hfCache = {};
    function hfHtml(sect, kind, prev) {
      if (!sect) return prev;
      const refs = kids(sect, kind + 'Reference'), r = refs.find(x => wa(x, 'type') === 'default') || null;
      if (!r) return prev;
      const rid = ra(r, 'id'), rel = mainRels.get(rid); if (!rel) return prev;
      const path = norm(base + '/' + rel.target); if (hfCache[path] !== undefined) return hfCache[path];
      let h = ''; const x = txt(path);
      if (x) { const c = ctxFor(path, loadRels(path)); h = blocks(parseXml(x).documentElement, c, null); }
      hfCache[path] = h; return h;
    }

    // footnotes
    const fnHtml = () => {
      if (!fnState.refs.length || !fnDoc) return '';
      const fctx = ctxFor(fnPath, fnRels); let out = '<div class="footnotes">';
      fnState.refs.forEach((id, i) => {
        const fn = kids(fnDoc, 'footnote').find(f => wa(f, 'id') === id); if (!fn) return;
        let h = blocks(fn, fctx, null) || '<p><br></p>';
        h = h.replace(/^(<p[^>]*>)/, '$1<sup class="fnnum" contenteditable="false">' + (i + 1) + '</sup> ');
        out += '<div class="fn" data-fn="' + esc(id) + '">' + h + '</div>';
      });
      return out + '</div>';
    };

    const pgDefault = { w: 11906, h: 16838, t: 1440, r: 1440, b: 1440, l: 1440, hd: 720, fd: 720 };
    let prevHead = '', prevFoot = '', papers = '';
    sections.forEach((s, idx) => {
      let g2 = Object.assign({}, pgDefault), cols = 1, border = false, orient = 'portrait';
      if (s.sect) {
        const sz = kid(s.sect, 'pgSz'), mar = kid(s.sect, 'pgMar'), cl = kid(s.sect, 'cols');
        if (sz) { g2.w = num(wa(sz, 'w')) || g2.w; g2.h = num(wa(sz, 'h')) || g2.h; if (wa(sz, 'orient') === 'landscape' && g2.w < g2.h) { const t = g2.w; g2.w = g2.h; g2.h = t; } }
        if (mar) { for (const [k, a] of [['t', 'top'], ['r', 'right'], ['b', 'bottom'], ['l', 'left'], ['hd', 'header'], ['fd', 'footer']]) { const v = num(wa(mar, a)); if (v !== undefined) g2[k] = Math.abs(v); } }
        if (cl) cols = num(wa(cl, 'num')) || 1;
        if (kid(s.sect, 'pgBorders')) border = true;
      }
      if (g2.w > g2.h) orient = 'landscape';
      const head = hfHtml(s.sect, 'header', prevHead), foot = hfHtml(s.sect, 'footer', prevFoot); prevHead = head; prevFoot = foot;
      const last = idx === sections.length - 1;
      const hfStyle = 'font-family:' + fontCss(bFont) + ';font-size:' + bSize + 'pt;color:#000';
      const edStyle = 'font-family:' + fontCss(bFont) + ';font-size:' + bSize + 'pt' + (cols > 1 ? ';column-count:' + cols : '');
      papers += '<section class="paper" data-pw="' + g2.w + '" data-ph="' + g2.h + '" data-mt="' + g2.t + '" data-mr="' + g2.r + '" data-mb="' + g2.b + '" data-ml="' + g2.l + '" data-hd="' + g2.hd + '" data-fd="' + g2.fd + '" data-orient="' + orient + '"' + (border ? ' data-border="1"' : '') +
        ' style="width:' + Math.round(g2.w / 15) + 'px;min-height:' + Math.round(g2.h / 15) + 'px;padding:' + Math.round(g2.t / 15) + 'px ' + Math.round(g2.r / 15) + 'px ' + Math.round(g2.b / 15) + 'px ' + Math.round(g2.l / 15) + 'px' + (border ? ';outline:2px solid #555;outline-offset:-24px' : '') + '">' +
        '<div class="pagehead" contenteditable="true" style="' + hfStyle + '">' + head + '</div><article class="editor" contenteditable="true" style="' + edStyle + '">' + s.html + (last ? fnHtml() : '') + '</article><div class="pagefoot" contenteditable="true">' + foot + '</div></section>';
    });

    // judul
    let title = (fileName || 'Dokumen').replace(/\.docx$/i, '');
    const core = txt('docProps/core.xml'); if (core) { const t = parseXml(core).getElementsByTagNameNS('*', 'title')[0]; if (t && t.textContent.trim()) title = t.textContent.trim(); }
    const stats = { sections: sections.length, images: (papers.match(/<img /g) || []).length, tables: (papers.match(/<table /g) || []).length, footnotes: fnState.refs.length };
    return { html: papers, title, warnings: Array.from(warnings), stats };
  }

  g.WDocx = Object.assign(g.WDocx || {}, { read: readDocx, LH });
})(typeof window !== 'undefined' ? window : globalThis);
