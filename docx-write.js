/* Wordku — Penulis DOCX (offline, tanpa docx.js).
   Membaca tampilan nyata editor (getComputedStyle / ukuran elemen) lalu menulis OOXML valid:
   gaya paragraf/heading, format run, daftar bertingkat, tabel (lebar kolom, gabung sel, border, shading), gambar, tautan, bookmark,
   field halaman, catatan kaki, header/footer, beberapa bagian (ukuran, orientasi, margin, kolom, bingkai). */
(function (g) {
  'use strict';
  const LH = 1.2;
  const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
  const xe = s => String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const BLOCK = /^(P|H[1-6]|UL|OL|TABLE|DIV|HR|BLOCKQUOTE|PRE|SECTION|ARTICLE|HEADER|FOOTER|FIGURE|DL|ADDRESS)$/;
  const HLMAP = { '#ffff00': 'yellow', '#00ff00': 'green', '#00ffff': 'cyan', '#ff00ff': 'magenta', '#0000ff': 'blue', '#ff0000': 'red', '#000080': 'darkBlue', '#008080': 'darkCyan', '#008000': 'darkGreen', '#800080': 'darkMagenta', '#800000': 'darkRed', '#808000': 'darkYellow', '#808080': 'darkGray', '#c0c0c0': 'lightGray', '#000000': 'black', '#ffffff': 'white' };

  const cssCache = new Map();
  const cs = el => { let c = cssCache.get(el); if (!c) { c = getComputedStyle(el); cssCache.set(el, c); } return c; };
  function rgb(str) { // 'rgb(a,b,c)' | 'rgba(a,b,c,d)' -> '#rrggbb' | null (transparan)
    const m = /rgba?\(\s*(\d+)[,\s]+(\d+)[,\s]+(\d+)(?:[,\s/]+([\d.]+))?/.exec(str || ''); if (!m) return null;
    if (m[4] !== undefined && +m[4] === 0) return null;
    return '#' + [m[1], m[2], m[3]].map(x => (+x).toString(16).padStart(2, '0')).join('');
  }
  const px = v => parseFloat(v) || 0;
  const tw = pxv => Math.round(pxv * 15);

  function Numbering() {
    this.lists = []; // {id, ordered, levels:{}}
    this.newList = function (ordered) { const l = { id: this.lists.length + 1, ordered, levels: {} }; this.lists.push(l); return l; };
    const fmtMap = { decimal: 'decimal', 'lower-alpha': 'lowerLetter', 'lower-latin': 'lowerLetter', 'upper-alpha': 'upperLetter', 'upper-latin': 'upperLetter', 'lower-roman': 'lowerRoman', 'upper-roman': 'upperRoman', 'decimal-leading-zero': 'decimalZero' };
    this.fmtOf = (css) => fmtMap[css] || 'decimal';
    this.xml = function () {
      let abs = '', nums = '';
      this.lists.forEach(l => {
        abs += '<w:abstractNum w:abstractNumId="' + l.id + '"><w:multiLevelType w:val="hybridMultilevel"/>';
        for (let i = 0; i < 9; i++) {
          let d = l.levels[i];
          if (!d) { d = l.ordered ? { fmt: ['decimal', 'lowerLetter', 'lowerRoman'][i % 3], text: '%' + (i + 1) + '.', start: 1 } : { fmt: 'bullet', text: ['•', 'o', '▪'][i % 3] }; d.left = 720 + 360 * i; }
          const bullet = d.fmt === 'bullet';
          abs += '<w:lvl w:ilvl="' + i + '"><w:start w:val="' + (d.start || 1) + '"/><w:numFmt w:val="' + d.fmt + '"/><w:lvlText w:val="' + xe(d.text) + '"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="' + d.left + '" w:hanging="360"/></w:pPr>' +
            (bullet ? '<w:rPr><w:rFonts w:ascii="' + (d.text === 'o' ? 'Courier New' : 'Arial') + '" w:hAnsi="' + (d.text === 'o' ? 'Courier New' : 'Arial') + '" w:cs="' + (d.text === 'o' ? 'Courier New' : 'Arial') + '" w:hint="default"/></w:rPr>' : '') + '</w:lvl>';
        }
        abs += '</w:abstractNum>';
        nums += '<w:num w:numId="' + l.id + '"><w:abstractNumId w:val="' + l.id + '"/></w:num>';
      });
      return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering ' + NS + '>' + abs + nums + '</w:numbering>';
    };
  }

  /* ====================================================================== */
  async function writeDocx(rootEl, opts) {
    opts = opts || {};
    const papers = Array.from(rootEl.querySelectorAll('.paper'));
    if (!papers.length) throw new Error('Tidak ada isi dokumen.');
    cssCache.clear();
    const savedZoom = papers.map(p => p.style.zoom); papers.forEach(p => { p.style.zoom = ''; });
    try { return await build(rootEl, papers, opts); }
    finally { papers.forEach((p, i) => { p.style.zoom = savedZoom[i]; }); cssCache.clear(); }
  }

  async function build(rootEl, papers, opts) {
    const firstEd = papers[0].querySelector('.editor'), baseCS = cs(firstEd);
    const famOf = c => { const f = (c.fontFamily || '').split(',')[0].replace(/["']/g, '').trim(); return (!f || /^(sans-serif|serif|monospace|system-ui)$/i.test(f)) ? (f === 'serif' ? 'Times New Roman' : f === 'monospace' ? 'Courier New' : 'Arial') : f; };
    const baseFont = famOf(baseCS), baseSz = Math.round(px(baseCS.fontSize) * 1.5);

    const media = new Map(), mediaFiles = [], numbering = new Numbering(), footnotes = [], fnMap = new Map(), warnings = new Set();
    let docPrId = 1, bmId = 1;
    const C = { rels: [], relSeq: 10, textW: 9000, pendingPB: false, prefix: null, numbering };
    const addRel = (type, target, ext) => { const id = 'rId' + (C.relSeq++); C.rels.push({ id, type, target, ext }); return id; };

    /* ---------- run ---------- */
    function decor(el, blk) {
      let u = null, s = false, bg = null, va = null;
      for (let n = el; n && n.nodeType === 1; n = n.parentElement) {
        const c = cs(n), dl = c.textDecorationLine || c.textDecoration || '';
        if (/underline/.test(dl) && !u) u = /double/.test(c.textDecorationStyle) ? 'double' : /dotted/.test(c.textDecorationStyle) ? 'dotted' : /dashed/.test(c.textDecorationStyle) ? 'dash' : /wavy/.test(c.textDecorationStyle) ? 'wave' : 'single';
        if (/line-through/.test(dl)) s = true;
        if (!bg && n !== blk) bg = rgb(c.backgroundColor);
        if (!va) { if (n.tagName === 'SUP') va = 'superscript'; else if (n.tagName === 'SUB') va = 'subscript'; }
        if (n === blk) break;
      }
      return { u, s, bg, va };
    }
    function rPrOf(el, blk, extra) {
      const c = cs(el), d = decor(el, blk), o = [], isH = /^H[1-6]$/.test(blk.tagName);
      const f = famOf(c); if (extra && extra.font) { o.push('<w:rFonts w:ascii="' + extra.font + '" w:hAnsi="' + extra.font + '" w:cs="' + extra.font + '"/>'); }
      else if (f !== baseFont) o.push('<w:rFonts w:ascii="' + xe(f) + '" w:hAnsi="' + xe(f) + '" w:eastAsia="' + xe(f) + '" w:cs="' + xe(f) + '"/>');
      const bold = parseInt(c.fontWeight) >= 600 || c.fontWeight === 'bold';
      if (bold) o.push('<w:b/><w:bCs/>'); else if (isH) o.push('<w:b w:val="0"/><w:bCs w:val="0"/>');
      if (c.fontStyle === 'italic' || c.fontStyle === 'oblique' || (extra && extra.italic)) o.push('<w:i/><w:iCs/>');
      if (c.textTransform === 'uppercase') o.push('<w:caps/>'); if (/small-caps/.test(c.fontVariantCaps || c.fontVariant)) o.push('<w:smallCaps/>');
      if (d.s) o.push('<w:strike/>');
      const col = rgb(c.color); if (col && col !== '#000000') o.push('<w:color w:val="' + col.slice(1).toUpperCase() + '"/>');
      const ls = px(c.letterSpacing); if (c.letterSpacing !== 'normal' && ls) o.push('<w:spacing w:val="' + Math.round(ls * 15) + '"/>');
      const sz = Math.round(px(c.fontSize) * 1.5); if (sz !== baseSz && sz > 0) o.push('<w:sz w:val="' + sz + '"/><w:szCs w:val="' + sz + '"/>');
      if (d.bg && HLMAP[d.bg]) o.push('<w:highlight w:val="' + HLMAP[d.bg] + '"/>');
      if (d.u) o.push('<w:u w:val="' + d.u + '"/>');
      if (d.bg && !HLMAP[d.bg]) o.push('<w:shd w:val="clear" w:color="auto" w:fill="' + d.bg.slice(1).toUpperCase() + '"/>');
      if (d.va) o.push('<w:vertAlign w:val="' + d.va + '"/>');
      return o.length ? '<w:rPr>' + o.join('') + '</w:rPr>' : '';
    }
    const tok = (rpr, x) => ({ rpr, x });
    const T_ = (rpr, text) => tok(rpr, '<w:t xml:space="preserve">' + xe(text) + '</w:t>');
    function tokensXml(tokens) {
      let out = '', i = 0;
      while (i < tokens.length) {
        const t = tokens[i];
        if (t.raw !== undefined) { out += t.raw; i++; continue; }
        let j = i, inner = ''; while (j < tokens.length && tokens[j].raw === undefined && tokens[j].rpr === t.rpr) { inner += tokens[j].x; j++; }
        out += '<w:r>' + t.rpr + inner + '</w:r>'; i = j;
      }
      return out;
    }

    /* ---------- gambar ---------- */
    function imageToken(img, blk) {
      let src = img.getAttribute('src') || '', mime = null, bytes = null;
      try {
        const m = /^data:([^;,]+)(;base64)?,(.*)$/s.exec(src);
        if (m && /^image\/(png|jpeg|jpg|gif|bmp)$/i.test(m[1]) && m[2]) { mime = m[1].toLowerCase().replace('jpg', 'jpeg'); const bin = atob(m[3]); bytes = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i); }
        else {
          const cv = document.createElement('canvas'); cv.width = img.naturalWidth || img.width || 300; cv.height = img.naturalHeight || img.height || 150;
          cv.getContext('2d').drawImage(img, 0, 0, cv.width, cv.height);
          const d = cv.toDataURL('image/png').split(',')[1], bin = atob(d); bytes = new Uint8Array(bin.length); for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i); mime = 'image/png';
        }
      } catch (e) { warnings.add('Sebagian gambar tidak dapat diekspor.'); return T_('', '[' + (img.alt || 'gambar') + ']'); }
      const ext = mime === 'image/jpeg' ? 'jpeg' : mime.split('/')[1];
      let file = media.get(src);
      if (!file) { file = 'media/image' + (mediaFiles.length + 1) + '.' + ext; media.set(src, file); mediaFiles.push({ name: 'word/' + file, data: bytes }); }
      const r = img.getBoundingClientRect(); let w = r.width || img.naturalWidth || 200, h = r.height || img.naturalHeight || 100;
      let cx = Math.round(w * 9525), cy = Math.round(h * 9525); const maxW = C.textW * 635;
      if (cx > maxW && maxW > 0) { cy = Math.round(cy * maxW / cx); cx = Math.round(maxW); }
      const rid = addRel(REL + 'image', file), id = docPrId++, nm = 'Gambar ' + id;
      const xml = '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="' + cx + '" cy="' + cy + '"/><wp:docPr id="' + id + '" name="' + nm + '" descr="' + xe(img.alt || '') + '"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="' + id + '" name="' + nm + '"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="' + rid + '"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>';
      return tok('', xml);
    }

    /* ---------- inline ---------- */
    function fieldTokens(kind, rpr) {
      const r = x => '<w:r>' + rpr + x + '</w:r>';
      return { raw: r('<w:fldChar w:fldCharType="begin"/>') + r('<w:instrText xml:space="preserve"> ' + kind + ' </w:instrText>') + r('<w:fldChar w:fldCharType="separate"/>') + r('<w:t>1</w:t>') + r('<w:fldChar w:fldCharType="end"/>') };
    }
    function inlineTokens(nodes, blk) {
      const out = [];
      const walk = n => {
        if (n.nodeType === 3) {
          const parent = n.parentElement || blk, rpr = rPrOf(parent, blk);
          const text = n.nodeValue.replace(/[\u200B\u200C\u200D\uFEFF]/g, '');
          if (!text) return;
          const parts = text.split(/(\t|\r?\n)/);
          for (const p of parts) { if (p === '') continue; if (p === '\t') out.push(tok(rpr, '<w:tab/>')); else if (/^\r?\n$/.test(p)) out.push(tok(rpr, '<w:br/>')); else out.push(T_(rpr, p)); }
          return;
        }
        if (n.nodeType !== 1) return;
        const tag = n.tagName, cl = n.classList;
        if (tag === 'BR') { out.push(tok(rPrOf(n.parentElement || blk, blk), '<w:br/>')); return; }
        if (tag === 'IMG') { out.push(imageToken(n, blk)); return; }
        if (cl.contains('fnnum')) return;
        if (tag === 'SPAN' && cl.contains('tab')) { out.push(tok(rPrOf(n, blk), '<w:tab/>')); return; }
        if (tag === 'SPAN' && cl.contains('fld') && n.dataset.field) { out.push(fieldTokens(n.dataset.field === 'NUMPAGES' ? 'NUMPAGES' : 'PAGE', rPrOf(n.parentElement || blk, blk))); return; }
        if (tag === 'SUP' && cl.contains('fnref')) {
          const id = n.dataset.fn, src = id && rootEl.querySelector('.fn[data-fn="' + String(id).replace(/"/g, '') + '"]');
          if (!src) { out.push(T_(rPrOf(n, blk), '[' + n.textContent + ']')); return; }
          let nid = fnMap.get(id); if (!nid) { nid = footnotes.length + 1; fnMap.set(id, nid); footnotes.push({ id: nid, src }); }
          out.push({ raw: '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteReference w:id="' + nid + '"/></w:r>' }); return;
        }
        if (tag === 'SPAN' && cl.contains('math')) { out.push(T_(rPrOf(n, blk, { font: 'Cambria Math', italic: true }), n.textContent)); return; }
        if (tag === 'A') {
          const href = n.getAttribute('href');
          if (href) {
            const inner = []; const saved = out.splice(0); Array.from(n.childNodes).forEach(walk); inner.push(...out.splice(0)); out.push(...saved);
            let attr; if (href.startsWith('#')) attr = 'w:anchor="' + xe(href.slice(1)) + '"'; else attr = 'r:id="' + addRel(REL + 'hyperlink', href, true) + '"';
            out.push({ raw: '<w:hyperlink ' + attr + ' w:history="1">' + tokensXml(inner) + '</w:hyperlink>' }); return;
          }
          if (n.id && !n.textContent) { const id = bmId++; out.push({ raw: '<w:bookmarkStart w:id="' + id + '" w:name="' + xe(n.id) + '"/><w:bookmarkEnd w:id="' + id + '"/>' }); return; }
        }
        Array.from(n.childNodes).forEach(walk);
      };
      nodes.forEach(walk);
      return out;
    }

    /* ---------- paragraf ---------- */
    function borderXml(c, side) {
      const w = px(c['border' + side + 'Width']), st = c['border' + side + 'Style']; if (!w || st === 'none' || st === 'hidden') return '';
      const col = rgb(c['border' + side + 'Color']) || '#000000', v = st === 'double' ? 'double' : st === 'dotted' ? 'dotted' : st === 'dashed' ? 'dashed' : 'single';
      return [v, Math.max(2, Math.min(96, Math.round(w * 6))), col.slice(1).toUpperCase()];
    }
    function pBdrXml(el) {
      const c = cs(el); let o = '';
      for (const s of ['Top', 'Left', 'Bottom', 'Right']) { const b = borderXml(c, s); if (b) o += '<w:' + s.toLowerCase() + ' w:val="' + b[0] + '" w:sz="' + b[1] + '" w:space="' + Math.round(px(c['padding' + s]) * 0.75) + '" w:color="' + b[2] + '"/>'; }
      return o ? '<w:pBdr>' + o + '</w:pBdr>' : '';
    }
    function paraXml(el, nodes, opt) {
      opt = opt || {}; const blk = el || opt.ctxEl, c = cs(blk), tag = blk.tagName;
      let p = '';
      let style = opt.style; const hm = /^H([1-6])$/.exec(tag);
      if (!style) { if (hm) style = (hm[1] === '1' && blk.classList.contains('doc-title')) ? 'Title' : 'Heading' + hm[1]; }
      if (style) p += '<w:pStyle w:val="' + style + '"/>';
      if (hm) p += '<w:keepNext/>';
      if (C.pendingPB) { p += '<w:pageBreakBefore/>'; C.pendingPB = false; }
      if (opt.num) p += '<w:numPr><w:ilvl w:val="' + opt.num.ilvl + '"/><w:numId w:val="' + opt.num.id + '"/></w:numPr>';
      if (el) p += pBdrXml(el);
      const bg = el && rgb(c.backgroundColor); if (bg) p += '<w:shd w:val="clear" w:color="auto" w:fill="' + bg.slice(1).toUpperCase() + '"/>';
      // spasi
      const fs = px(c.fontSize) || 16, before = tw(px(c.marginTop)), after = tw(px(c.marginBottom));
      let line = '', inl = blk.style && blk.style.lineHeight;
      if (inl && /(pt|px)$/.test(inl)) { const pts = /pt$/.test(inl) ? parseFloat(inl) : parseFloat(inl) * 0.75; line = ' w:line="' + Math.round(pts * 20) + '" w:lineRule="exact"'; }
      else if (c.lineHeight && c.lineHeight !== 'normal') line = ' w:line="' + Math.round(px(c.lineHeight) / fs / LH * 240) + '" w:lineRule="auto"';
      else line = ' w:line="240" w:lineRule="auto"';
      p += '<w:spacing w:before="' + before + '" w:after="' + after + '"' + line + '/>';
      if (!opt.num) {
        const ml = tw(px(c.marginLeft)), mr = tw(px(c.marginRight)), ti = tw(px(c.textIndent));
        if (ml || mr || ti) p += '<w:ind' + (ml ? ' w:left="' + ml + '"' : '') + (mr ? ' w:right="' + mr + '"' : '') + (ti > 0 ? ' w:firstLine="' + ti + '"' : ti < 0 ? ' w:hanging="' + (-ti) + '"' : '') + '/>';
      }
      const ta = c.textAlign; const jc = ta === 'center' ? 'center' : (ta === 'right' || ta === 'end') ? 'right' : ta === 'justify' ? 'both' : '';
      if (jc) p += '<w:jc w:val="' + jc + '"/>';
      let list = nodes.slice(); while (list.length && list[list.length - 1].nodeType === 1 && list[list.length - 1].tagName === 'BR') list.pop();
      const tokens = inlineTokens(list, blk);
      let pre = ''; if (C.prefix) { pre = C.prefix; C.prefix = null; }
      return '<w:p>' + (p ? '<w:pPr>' + p + '</w:pPr>' : '') + pre + tokensXml(tokens) + '</w:p>';
    }
    const meaningful = n => n.nodeType === 3 ? /[^\s]|\u00a0/.test(n.nodeValue) : (n.nodeType === 1 && (!!n.textContent.trim() || n.tagName === 'IMG' || n.tagName === 'BR' || !!n.querySelector('img,br') || n.classList.contains('fld') || (n.tagName === 'A' && !!n.id)));
    const hasBlockChild = el => Array.from(el.children).some(ch => BLOCK.test(ch.tagName));

    /* ---------- blok ---------- */
    function blocksXml(cont) { return blocksOfNodes(Array.from(cont.childNodes), cont); }
    function blocksOfNodes(nodes, cont) {
      const out = []; let buf = [];
      const flush = () => { if (buf.some(meaningful)) out.push(paraXml(null, buf, { ctxEl: cont })); buf = []; };
      for (const n of nodes) {
        if (n.nodeType === 3 || (n.nodeType === 1 && !BLOCK.test(n.tagName))) { buf.push(n); continue; }
        if (n.nodeType !== 1) continue;
        flush();
        const tag = n.tagName;
        if (tag === 'UL' || tag === 'OL') { listXml(n, 0, null, out); continue; }
        if (tag === 'TABLE') { if (C.pendingPB) { out.push('<w:p><w:r><w:br w:type="page"/></w:r></w:p>'); C.pendingPB = false; } out.push(tableXml(n)); continue; }
        if (tag === 'HR') { out.push('<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="808080"/></w:pBdr><w:spacing w:before="120" w:after="120"/></w:pPr></w:p>'); continue; }
        if (tag === 'DIV') {
          const cl = n.classList;
          if (cl.contains('page-break')) { C.pendingPB = true; continue; }
          if (cl.contains('footnotes') || cl.contains('fn')) continue;
          if (cl.contains('textbox')) { out.push(textboxXml(n)); continue; }
          if (hasBlockChild(n)) { out.push(...blocksXml(n)); continue; }
          out.push(paraXml(n, Array.from(n.childNodes), {})); continue;
        }
        if (hasBlockChild(n)) { out.push(...blocksXml(n)); continue; }
        out.push(paraXml(n, Array.from(n.childNodes), {}));
      }
      flush();
      return out;
    }

    /* ---------- daftar ---------- */
    function listXml(el, depth, parent, out) {
      const ordered = el.tagName === 'OL', c = cs(el);
      let ref;
      if (parent && parent.ordered === ordered) ref = parent; else ref = numbering.newList(ordered);
      if (!ref.levels[depth]) {
        let ltype = c.listStyleType || (ordered ? 'decimal' : 'disc'), d;
        let left = 0; for (let n = el; n; n = n.parentElement) { if (n.tagName === 'UL' || n.tagName === 'OL') left += px(cs(n).paddingLeft); if (n.classList && n.classList.contains('editor')) break; }
        left = Math.max(tw(left), 360);
        if (ordered) { const nf = el.dataset.numfmt, nt = el.dataset.lvltext; d = { fmt: nf && nf !== 'bullet' ? nf : numbering.fmtOf(ltype), text: nt && /%\d/.test(nt) ? nt : '%' + (depth + 1) + '.', start: parseInt(el.getAttribute('start')) || 1 }; }
        else d = { fmt: 'bullet', text: ltype === 'circle' ? 'o' : ltype === 'square' ? '▪' : /["']/.test(ltype) ? '–' : '•' };
        d.left = left; ref.levels[depth] = d;
      }
      const ilvl = Math.min(depth, 8), startIdx = out.length;
      for (const li of Array.from(el.children)) {
        if (li.tagName !== 'LI') { if (li.tagName === 'UL' || li.tagName === 'OL') listXml(li, depth + 1, ref, out); continue; }
        let buf = [], first = true;
        const flush = () => { if (buf.some(meaningful) || first) { out.push(paraXml(li, buf, { num: { id: ref.id, ilvl }, style: 'ListParagraph', ctxSpacing: true })); first = false; } buf = []; };
        for (const n of Array.from(li.childNodes)) {
          if (n.nodeType === 1 && (n.tagName === 'UL' || n.tagName === 'OL')) { flush(); listXml(n, depth + 1, ref, out); }
          else if (n.nodeType === 1 && BLOCK.test(n.tagName) && n.tagName !== 'TABLE') { flush(); if (n.tagName === 'P' || n.tagName === 'DIV') { if (meaningful(n)) { out.push(paraXml(li, Array.from(n.childNodes), { num: { id: ref.id, ilvl }, style: 'ListParagraph', ctxSpacing: true })); first = false; } } else out.push(...blocksOfNodes([n], li)); }
          else buf.push(n);
        }
        flush();
      }
      if (depth === 0 && out.length > startIdx) { // margin daftar -> spasi sebelum/sesudah daftar
        const mt = tw(px(c.marginTop)), mb = tw(px(c.marginBottom)), li = out.length - 1;
        if (mt && /^<w:p>/.test(out[startIdx])) out[startIdx] = out[startIdx].replace('w:before="0"', 'w:before="' + mt + '"');
        if (mb && /^<w:p>/.test(out[li])) out[li] = out[li].replace('w:after="0"', 'w:after="' + mb + '"');
      }
    }

    /* ---------- tabel ---------- */
    function cellBorders(td) {
      const c = cs(td); let o = '';
      for (const [s, t] of [['Top', 'top'], ['Left', 'left'], ['Bottom', 'bottom'], ['Right', 'right']]) { const b = borderXml(c, s); o += b ? '<w:' + t + ' w:val="' + b[0] + '" w:sz="' + b[1] + '" w:space="0" w:color="' + b[2] + '"/>' : '<w:' + t + ' w:val="nil"/>'; }
      return '<w:tcBorders>' + o + '</w:tcBorders>';
    }
    function tableXml(tbl) {
      const rows = Array.from(tbl.rows); if (!rows.length) return '<w:p/>';
      const tr0 = tbl.getBoundingClientRect(), cells = [];
      rows.forEach((tr, ri) => Array.from(tr.cells).forEach(td => { const r = td.getBoundingClientRect(); cells.push({ td, ri, x0: r.left - tr0.left, x1: r.right - tr0.left, rs: Math.max(1, td.rowSpan || 1) }); }));
      if (!cells.length) return '<w:p/>';
      let edges = [0]; cells.forEach(c => { edges.push(c.x0, c.x1); }); edges.sort((a, b) => a - b);
      const ue = []; edges.forEach(e => { if (!ue.length || e - ue[ue.length - 1] > 2) ue.push(e); }); if (ue.length < 2) ue.push(ue[0] + 100);
      const idxOf = x => { let bi = 0, bd = 1e9; ue.forEach((e, i) => { const d = Math.abs(e - x); if (d < bd) { bd = d; bi = i; } }); return bi; };
      let cols = []; for (let i = 1; i < ue.length; i++) cols.push(Math.max(1, Math.round((ue[i] - ue[i - 1]) * 15)));
      let total = cols.reduce((a, b) => a + b, 0); const maxW = Math.max(C.textW, 720);
      if (total > maxW) { const f = maxW / total; cols = cols.map(w => Math.max(1, Math.floor(w * f))); total = cols.reduce((a, b) => a + b, 0); }
      const rowCells = rows.map(() => []);
      cells.forEach(c => {
        const s = idxOf(c.x0), e = Math.max(s + 1, idxOf(c.x1)), span = e - s;
        rowCells[c.ri].push({ start: s, span, c, merge: false });
        for (let k = 1; k < c.rs && c.ri + k < rows.length; k++) rowCells[c.ri + k].push({ start: s, span, c, merge: true });
      });
      const cellW = (s, sp) => cols.slice(s, s + sp).reduce((a, b) => a + b, 0);
      const c0 = cs(cells[0].td), mar = { t: tw(px(c0.paddingTop)), r: tw(px(c0.paddingRight)), b: tw(px(c0.paddingBottom)), l: tw(px(c0.paddingLeft)) };
      let tblPr = '<w:tblW w:w="' + total + '" w:type="dxa"/>';
      const mlS = tbl.style.marginLeft, mrS = tbl.style.marginRight;
      if (mlS === 'auto' && mrS === 'auto') tblPr += '<w:jc w:val="center"/>'; else if (mlS === 'auto') tblPr += '<w:jc w:val="right"/>';
      else { const ind = tw(px(cs(tbl).marginLeft)); if (ind) tblPr += '<w:tblInd w:w="' + ind + '" w:type="dxa"/>'; }
      tblPr += '<w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="' + mar.t + '" w:type="dxa"/><w:left w:w="' + mar.l + '" w:type="dxa"/><w:bottom w:w="' + mar.b + '" w:type="dxa"/><w:right w:w="' + mar.r + '" w:type="dxa"/></w:tblCellMar>';
      let xml = '<w:tbl><w:tblPr>' + tblPr + '</w:tblPr><w:tblGrid>' + cols.map(w => '<w:gridCol w:w="' + w + '"/>').join('') + '</w:tblGrid>';
      const savedW = C.textW;
      rows.forEach((tr, ri) => {
        const list = rowCells[ri].sort((a, b) => a.start - b.start); let pos = 0, trx = '';
        const hdr = tr.dataset.hdr || (tr.parentElement && tr.parentElement.tagName === 'THEAD') || (ri === 0 && Array.from(tr.cells).length && Array.from(tr.cells).every(x => x.tagName === 'TH'));
        const hpx = tr.style && tr.style.height ? px(tr.style.height) : 0;
        const trPr = (hpx ? '<w:trHeight w:val="' + tw(hpx) + '" w:hRule="atLeast"/>' : '') + (hdr ? '<w:tblHeader/>' : '');
        const emitEmpty = (s, sp) => '<w:tc><w:tcPr><w:tcW w:w="' + cellW(s, sp) + '" w:type="dxa"/>' + (sp > 1 ? '<w:gridSpan w:val="' + sp + '"/>' : '') + '</w:tcPr><w:p/></w:tc>';
        for (const it of list) {
          if (it.start < pos) continue;
          if (it.start > pos) trx += emitEmpty(pos, it.start - pos);
          const w = cellW(it.start, it.span);
          if (it.merge) trx += '<w:tc><w:tcPr><w:tcW w:w="' + w + '" w:type="dxa"/>' + (it.span > 1 ? '<w:gridSpan w:val="' + it.span + '"/>' : '') + '<w:vMerge/></w:tcPr><w:p/></w:tc>';
          else {
            const td = it.c.td, c = cs(td); let pr = '<w:tcW w:w="' + w + '" w:type="dxa"/>';
            if (it.span > 1) pr += '<w:gridSpan w:val="' + it.span + '"/>'; if (it.c.rs > 1) pr += '<w:vMerge w:val="restart"/>';
            pr += cellBorders(td); const bg = rgb(c.backgroundColor); if (bg) pr += '<w:shd w:val="clear" w:color="auto" w:fill="' + bg.slice(1).toUpperCase() + '"/>';
            const pl = tw(px(c.paddingLeft)), pr2 = tw(px(c.paddingRight)), pt = tw(px(c.paddingTop)), pb = tw(px(c.paddingBottom));
            if (pl !== mar.l || pr2 !== mar.r || pt !== mar.t || pb !== mar.b) pr += '<w:tcMar><w:top w:w="' + pt + '" w:type="dxa"/><w:left w:w="' + pl + '" w:type="dxa"/><w:bottom w:w="' + pb + '" w:type="dxa"/><w:right w:w="' + pr2 + '" w:type="dxa"/></w:tcMar>';
            const va = c.verticalAlign; if (va === 'middle') pr += '<w:vAlign w:val="center"/>'; else if (va === 'bottom') pr += '<w:vAlign w:val="bottom"/>';
            C.textW = Math.max(200, w - pl - pr2);
            let inner = blocksXml(td); if (!inner.length || /^<w:tbl>/.test(inner[inner.length - 1])) inner.push('<w:p/>');
            trx += '<w:tc><w:tcPr>' + pr + '</w:tcPr>' + inner.join('') + '</w:tc>';
            C.textW = savedW;
          }
          pos = it.start + it.span;
        }
        if (pos < cols.length) trx += emitEmpty(pos, cols.length - pos);
        xml += '<w:tr>' + (trPr ? '<w:trPr>' + trPr + '</w:trPr>' : '') + trx + '</w:tr>';
      });
      return xml + '</w:tbl>';
    }
    function textboxXml(div) {
      const w = C.textW; const inner = blocksXml(div); if (!inner.length || /^<w:tbl>/.test(inner[inner.length - 1])) inner.push('<w:p/>');
      const b = ['top', 'left', 'bottom', 'right'].map(s => '<w:' + s + ' w:val="single" w:sz="4" w:space="0" w:color="999999"/>').join('');
      return '<w:tbl><w:tblPr><w:tblW w:w="' + w + '" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="' + w + '"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="' + w + '" w:type="dxa"/><w:tcBorders>' + b + '</w:tcBorders></w:tcPr>' + inner.join('') + '</w:tc></w:tr></w:tbl>';
    }

    /* ---------- bagian ---------- */
    const parts = [], docRels = []; // header/footer
    let hfSeq = 0; const ctApp = [];
    function readPaper(p) {
      const ds = p.dataset, pc = cs(p);
      const wpx = px(p.style.width) || p.getBoundingClientRect().width, hpx = px(p.style.minHeight) || 1123;
      let w = +ds.pw || tw(wpx), h = +ds.ph || tw(hpx);
      const mt = +ds.mt || tw(px(pc.paddingTop)), mr = +ds.mr || tw(px(pc.paddingRight)), mb = +ds.mb || tw(px(pc.paddingBottom)), ml = +ds.ml || tw(px(pc.paddingLeft));
      const ed = p.querySelector('.editor'), cc = parseInt(cs(ed).columnCount) || 1;
      return { w, h, mt, mr, mb, ml, hd: +ds.hd || 720, fd: +ds.fd || 720, cols: cc, border: ds.border === '1' };
    }
    const isEmptyHF = el => !el || (!el.textContent.trim() && !el.querySelector('img,.fld'));
    function sectionXml(g2, hf) {
      const land = g2.w > g2.h, W = land ? g2.h : g2.w, H = land ? g2.w : g2.h; // docx: w/h potret + orient
      return '<w:sectPr>' + (hf.head ? '<w:headerReference w:type="default" r:id="' + hf.head + '"/>' : '') + (hf.foot ? '<w:footerReference w:type="default" r:id="' + hf.foot + '"/>' : '') +
        '<w:type w:val="nextPage"/><w:pgSz w:w="' + g2.w + '" w:h="' + g2.h + '"' + (land ? ' w:orient="landscape"' : '') + '/>' +
        '<w:pgMar w:top="' + g2.mt + '" w:right="' + g2.mr + '" w:bottom="' + g2.mb + '" w:left="' + g2.ml + '" w:header="' + g2.hd + '" w:footer="' + g2.fd + '" w:gutter="0"/>' +
        (g2.border ? '<w:pgBorders w:offsetFrom="page">' + ['top', 'left', 'bottom', 'right'].map(s => '<w:' + s + ' w:val="single" w:sz="12" w:space="24" w:color="555555"/>').join('') + '</w:pgBorders>' : '') +
        '<w:cols w:num="' + Math.max(1, g2.cols) + '" w:space="720"/></w:sectPr>';
    }
    function hfPart(el, kind, g2) {
      const saved = { rels: C.rels, seq: C.relSeq, textW: C.textW };
      C.rels = []; C.relSeq = 1; C.textW = g2.w - g2.ml - g2.mr;
      let body = isEmptyHF(el) ? [] : blocksXml(el); if (!body.length || /^<w:tbl>/.test(body[body.length - 1])) body.push('<w:p/>');
      const n = ++hfSeq, name = kind + n + '.xml', rels = C.rels;
      parts.push({ name: 'word/' + name, data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:' + (kind === 'header' ? 'hdr' : 'ftr') + ' ' + NS + '>' + body.join('') + '</w:' + (kind === 'header' ? 'hdr' : 'ftr') + '>' });
      if (rels.length) parts.push({ name: 'word/_rels/' + name + '.rels', data: relsXml(rels) });
      ctApp.push({ part: '/word/' + name, type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.' + kind + '+xml' });
      C.rels = saved.rels; C.relSeq = saved.seq; C.textW = saved.textW;
      return addRel(REL + kind, name);
    }
    const relsXml = list => '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + list.map(r => '<Relationship Id="' + r.id + '" Type="' + r.type + '" Target="' + xe(r.target) + '"' + (r.ext ? ' TargetMode="External"' : '') + '/>').join('') + '</Relationships>';

    let bodyXml = '', prevHead = null, prevFoot = null;
    papers.forEach((p, i) => {
      const g2 = readPaper(p), ed = p.querySelector('.editor'), head = p.querySelector('.pagehead'), foot = p.querySelector('.pagefoot');
      C.textW = g2.w - g2.ml - g2.mr; C.pendingPB = false;
      let blocks = blocksXml(ed);
      const hh = isEmptyHF(head) ? '' : head.innerHTML, fh = isEmptyHF(foot) ? '' : foot.innerHTML, hf = {};
      if (i === 0 ? hh : hh !== prevHead) hf.head = hfPart(head, 'header', g2);
      if (i === 0 ? fh : fh !== prevFoot) hf.foot = hfPart(foot, 'footer', g2);
      prevHead = hh; prevFoot = fh;
      const sx = sectionXml(g2, hf), last = i === papers.length - 1;
      if (last) { if (!blocks.length || /^<w:tbl>/.test(blocks[blocks.length - 1])) blocks.push('<w:p/>'); bodyXml += blocks.join('') + sx; }
      else {
        if (!blocks.length || /^<w:tbl>/.test(blocks[blocks.length - 1])) blocks.push('<w:p><w:pPr>' + sx + '</w:pPr></w:p>');
        else { const lastB = blocks[blocks.length - 1]; blocks[blocks.length - 1] = /^<w:p><w:pPr>/.test(lastB) ? lastB.replace('</w:pPr>', sx + '</w:pPr>') : lastB.replace(/^<w:p>/, '<w:p><w:pPr>' + sx + '</w:pPr>'); }
        bodyXml += blocks.join('');
      }
    });

    /* ---------- catatan kaki ---------- */
    let fnXml = '';
    if (footnotes.length) {
      const savedW = C.textW; fnXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes ' + NS + '><w:footnote w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>';
      const savedRels = C.rels, savedSeq = C.relSeq; C.rels = []; C.relSeq = 1; // relasi milik bagian footnotes
      for (const f of footnotes) {
        C.prefix = '<w:r><w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr><w:footnoteRef/></w:r><w:r><w:t xml:space="preserve"> </w:t></w:r>';
        let b = blocksXml(f.src); if (!b.length) b = [paraXml(null, [], { ctxEl: f.src })]; C.prefix = null;
        b = b.map((x, i) => i === 0 ? x.replace(/^<w:p>(<w:pPr>)?/, (m, a) => a ? '<w:p><w:pPr><w:pStyle w:val="FootnoteText"/>' : '<w:p><w:pPr><w:pStyle w:val="FootnoteText"/></w:pPr>') : x);
        fnXml += '<w:footnote w:id="' + f.id + '">' + b.join('') + '</w:footnote>';
      }
      fnXml += '</w:footnotes>'; C.textW = savedW; var fnRels = C.rels; C.rels = savedRels; C.relSeq = savedSeq;
    }

    /* ---------- styles ---------- */
    const hS = [[20, 480, 120], [16, 360, 80], [13, 240, 80], [12, 240, 40], [12, 240, 40], [12, 240, 40]];
    let styles = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles ' + NS + '><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="' + xe(baseFont) + '" w:hAnsi="' + xe(baseFont) + '" w:eastAsia="' + xe(baseFont) + '" w:cs="' + xe(baseFont) + '"/><w:sz w:val="' + baseSz + '"/><w:szCs w:val="' + baseSz + '"/><w:lang w:val="id-ID" w:eastAsia="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
      '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
      '<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/><w:uiPriority w:val="1"/><w:semiHidden/><w:unhideWhenUsed/></w:style>' +
      '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>' +
      '<w:style w:type="numbering" w:default="1" w:styleId="NoList"><w:name w:val="No List"/><w:uiPriority w:val="99"/><w:semiHidden/><w:unhideWhenUsed/></w:style>';
    hS.forEach((h, i) => { styles += '<w:style w:type="paragraph" w:styleId="Heading' + (i + 1) + '"><w:name w:val="heading ' + (i + 1) + '"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="' + h[1] + '" w:after="' + h[2] + '"/><w:outlineLvl w:val="' + i + '"/></w:pPr><w:rPr><w:b/><w:bCs/><w:sz w:val="' + h[0] * 2 + '"/><w:szCs w:val="' + h[0] * 2 + '"/></w:rPr></w:style>'; });
    styles += '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="10"/><w:qFormat/><w:pPr><w:spacing w:after="120"/></w:pPr><w:rPr><w:b/><w:bCs/><w:sz w:val="40"/><w:szCs w:val="40"/></w:rPr></w:style>' +
      '<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="34"/><w:qFormat/><w:pPr><w:ind w:left="720"/></w:pPr></w:style>' +
      '<w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/><w:basedOn w:val="Normal"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:rPr><w:sz w:val="20"/><w:szCs w:val="20"/></w:rPr></w:style>' +
      '<w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="footnote reference"/><w:basedOn w:val="DefaultParagraphFont"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style></w:styles>';

    /* ---------- paket ---------- */
    const title = opts.title || 'Dokumen', now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
    const docRelList = [{ id: 'rId1', type: REL + 'styles', target: 'styles.xml' }, { id: 'rId2', type: REL + 'numbering', target: 'numbering.xml' }, { id: 'rId3', type: REL + 'settings', target: 'settings.xml' }];
    if (footnotes.length) docRelList.push({ id: 'rId4', type: REL + 'footnotes', target: 'footnotes.xml' });
    const allRels = docRelList.concat(C.rels);
    const exts = new Set(mediaFiles.map(m => m.name.split('.').pop()));
    const extCT = { png: 'image/png', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp' };
    const ct = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
      Array.from(exts).map(e => '<Default Extension="' + e + '" ContentType="' + extCT[e] + '"/>').join('') +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>' +
      (footnotes.length ? '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>' : '') +
      ctApp.map(a => '<Override PartName="' + a.part + '" ContentType="' + a.type + '"/>').join('') +
      '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/><Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/></Types>';
    const settings = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings ' + NS + '><w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/><w:characterSpacingControl w:val="doNotCompress"/>' + (footnotes.length ? '<w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>' : '') + '<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>';
    const entries = [
      { name: '[Content_Types].xml', data: ct },
      { name: '_rels/.rels', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="' + REL + 'officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/><Relationship Id="rId3" Type="' + REL + 'extended-properties" Target="docProps/app.xml"/></Relationships>' },
      { name: 'docProps/core.xml', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>' + xe(title) + '</dc:title><dc:creator>Wordku</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">' + now + '</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">' + now + '</dcterms:modified></cp:coreProperties>' },
      { name: 'docProps/app.xml', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Wordku</Application></Properties>' },
      { name: 'word/document.xml', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ' + NS + '><w:body>' + bodyXml + '</w:body></w:document>' },
      { name: 'word/_rels/document.xml.rels', data: relsXml(allRels) },
      { name: 'word/styles.xml', data: styles },
      { name: 'word/numbering.xml', data: numbering.xml() },
      { name: 'word/settings.xml', data: settings }
    ];
    if (footnotes.length) { entries.push({ name: 'word/footnotes.xml', data: fnXml }); if (fnRels && fnRels.length) entries.push({ name: 'word/_rels/footnotes.xml.rels', data: relsXml(fnRels) }); }
    entries.push(...parts, ...mediaFiles);
    // media dari bagian footnotes menumpang pada daftar media global (sudah di mediaFiles)
    return { blob: await WZip.write(entries), warnings: Array.from(warnings) };
  }

  g.WDocx = Object.assign(g.WDocx || {}, { write: writeDocx });
})(typeof window !== 'undefined' ? window : globalThis);
