/* Wordku V4 — pengolah dokumen offline. DOCX dibaca/ditulis oleh zip.js + docx-read.js + docx-write.js (tanpa CDN). */
const $ = id => document.getElementById(id);
const qs = (s, r = document) => r.querySelector(s);
const qsa = (s, r = document) => Array.from(r.querySelectorAll(s));
const pages = $('pages');
let activeEditor = null, lastRange = null, saveTimer = null, layoutTimer = null, caps = false, shift = false, ctrl = false, dirty = false;

/* ---------- Penyimpanan lokal (IndexedDB, cadangan localStorage) ---------- */
const DB = {
  _db: null,
  open() {
    if (this._db) return this._db;
    this._db = new Promise((res, rej) => {
      try {
        const r = indexedDB.open('wordku', 1);
        r.onupgradeneeded = () => r.result.createObjectStore('kv');
        r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
      } catch (e) { rej(e); }
    });
    return this._db;
  },
  async get(k) { try { const db = await this.open(); return await new Promise((res, rej) => { const q = db.transaction('kv').objectStore('kv').get(k); q.onsuccess = () => res(q.result); q.onerror = () => rej(q.error); }); } catch (e) { try { return JSON.parse(localStorage.getItem('wordku_kv_' + k)); } catch (_) { return null; } } },
  async set(k, v) { try { const db = await this.open(); await new Promise((res, rej) => { const tx = db.transaction('kv', 'readwrite'); tx.objectStore('kv').put(v, k); tx.oncomplete = res; tx.onerror = () => rej(tx.error); tx.onabort = () => rej(tx.error); }); } catch (e) { localStorage.setItem('wordku_kv_' + k, JSON.stringify(v)); } }
};

/* ---------- Util ---------- */
const escHtml = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
function setStatus(s) { $('saveState').textContent = s; }
let toastT = null;
function toast(msg, ms = 4200) { const t = $('toast'); t.textContent = msg; t.classList.add('show'); clearTimeout(toastT); toastT = setTimeout(() => t.classList.remove('show'), ms); }
function safeName() { return ($('docName').value || 'dokumen').trim().replace(/[\\/:*?"<>|]+/g, '_') || 'dokumen'; }
function download(data, name, type) { const a = document.createElement('a'), u = URL.createObjectURL(data instanceof Blob ? data : new Blob([data], { type })); a.href = u; a.download = name; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(u), 4000); }

/* ---------- Bagian halaman (section) ---------- */
const PAPERS = { A4: [11906, 16838], Letter: [12240, 15840], Legal: [12240, 20160], A3: [16838, 23811], A5: [8391, 11906] };
const MARGINS = { normal: [1440, 1440, 1440, 1440], narrow: [720, 720, 720, 720], wide: [1440, 2880, 1440, 2880] }; // t r b l
function ensurePaper(p) {
  const d = p.dataset;
  if (!d.pw) { d.pw = 11906; d.ph = 16838; d.mt = d.mb = 1440; d.mr = d.ml = 1440; d.hd = d.fd = 720; }
  if (!d.hd) d.hd = 720; if (!d.fd) d.fd = 720;
  if (!qs('.pagehead', p)) p.insertAdjacentHTML('afterbegin', '<div class="pagehead" contenteditable="true"></div>');
  if (!qs('.pagefoot', p)) p.insertAdjacentHTML('beforeend', '<div class="pagefoot" contenteditable="true"></div>');
}
function applyPaper(p) {
  ensurePaper(p); const d = p.dataset, k = 1 / 15;
  p.style.width = Math.round(d.pw * k) + 'px'; p.style.minHeight = Math.round(d.ph * k) + 'px';
  p.style.padding = [d.mt, d.mr, d.mb, d.ml].map(v => Math.round(v * k) + 'px').join(' ');
  p.style.setProperty('--ml', Math.round(d.ml * k) + 'px'); p.style.setProperty('--mr', Math.round(d.mr * k) + 'px');
  p.style.setProperty('--hd', Math.round(d.hd * k) + 'px'); p.style.setProperty('--fd', Math.round(d.fd * k) + 'px');
  p.style.outline = d.border === '1' ? '2px solid #555' : ''; p.style.outlineOffset = d.border === '1' ? '-24px' : '';
  fitPaper(p);
}
function fitPaper(p) { // header/footer berada di area margin; dorong isi bila lebih tinggi dari margin
  const d = p.dataset, k = 1 / 15, h = qs('.pagehead', p), f = qs('.pagefoot', p), ed = qs('.editor', p); if (!ed || !h || !f) return;
  const hp = Math.max(0, d.hd * k + h.offsetHeight - d.mt * k), fp = Math.max(0, d.fd * k + f.offsetHeight - d.mb * k);
  ed.style.marginTop = hp ? hp + 'px' : ''; ed.style.marginBottom = fp ? fp + 'px' : '';
}
function paginate() { // posisikan pemisah halaman eksplisit & hitung jumlah halaman
  let total = 0;
  qsa('.paper').forEach(p => {
    const ph = p.dataset.ph / 15, mt = p.dataset.mt / 15; if (!ph) return;
    qsa('.page-break', p).forEach(b => { b.style.height = '0px'; });
    qsa('.page-break', p).forEach(b => {
      let top = 0, n = b; while (n && n !== p) { top += n.offsetTop; n = n.offsetParent; }
      const next = (Math.floor((top - mt + 1) / ph) + 1) * ph + mt;
      b.style.height = Math.max(0, Math.round(next - top)) + 'px';
    });
    total += Math.max(1, Math.ceil((p.scrollHeight - 2) / ph));
  });
  $('pagesCount').textContent = 'Halaman ' + total;
}
function relayout() { qsa('.paper').forEach(fitPaper); paginate(); }
function scheduleLayout() { clearTimeout(layoutTimer); layoutTimer = setTimeout(relayout, 250); }
function curPaper() { const e = (activeEditor && document.contains(activeEditor)) ? activeEditor : qs('.editor'); return (e && e.closest('.paper')) || qs('.paper'); }
function layoutTargets() { const all = qsa('.paper'); return all.length === 1 ? all : [curPaper()]; }
function syncLayoutControls() {
  const p = curPaper(); if (!p) return; const d = p.dataset;
  let name = 'A4'; for (const k in PAPERS) { const [w, h] = PAPERS[k]; if ((+d.pw === w && +d.ph === h) || (+d.pw === h && +d.ph === w)) name = k; }
  $('paper').value = name; $('orientation').value = +d.pw > +d.ph ? 'landscape' : 'portrait';
  let m = 'normal'; for (const k in MARGINS) { const [t, r, b, l] = MARGINS[k]; if (+d.mt === t && +d.mr === r && +d.mb === b && +d.ml === l) m = k; }
  $('margin').value = m;
  const secs = qsa('.paper'); $('cursorInfo').textContent = 'Bagian ' + (secs.indexOf(p) + 1) + '/' + secs.length + ' • ' + name + (+d.pw > +d.ph ? ' lanskap' : '');
}
function setPaperSize() {
  const [w, h] = PAPERS[$('paper').value] || PAPERS.A4, land = $('orientation').value === 'landscape';
  layoutTargets().forEach(p => { p.dataset.pw = land ? h : w; p.dataset.ph = land ? w : h; applyPaper(p); }); relayout(); autosave(); syncLayoutControls();
}
$('paper').onchange = setPaperSize; $('orientation').onchange = setPaperSize;
$('margin').onchange = e => { const [t, r, b, l] = MARGINS[e.target.value]; layoutTargets().forEach(p => { Object.assign(p.dataset, { mt: t, mr: r, mb: b, ml: l }); applyPaper(p); }); relayout(); autosave(); };
$('pageBorder').onclick = () => { const p = curPaper(); if (p.dataset.border === '1') delete p.dataset.border; else p.dataset.border = '1'; applyPaper(p); autosave(); };
$('columns').onclick = () => { const e = focusEditor(); if (e && e.classList.contains('editor')) { e.style.columnCount = e.style.columnCount === '2' ? '' : '2'; relayout(); autosave(); } };
$('addSection').onclick = () => {
  const p = curPaper(), c = p.cloneNode(false); c.removeAttribute('style');
  c.innerHTML = '<div class="pagehead" contenteditable="true">' + qs('.pagehead', p).innerHTML + '</div><article class="editor" contenteditable="true" style="' + (qs('.editor', p).getAttribute('style') || '').replace(/column-count:[^;]*;?/, '') + '"><p><br></p></article><div class="pagefoot" contenteditable="true">' + qs('.pagefoot', p).innerHTML + '</div>';
  p.after(c); applyPaper(c); bindEditors(); setZoom(+$('zoom').value); relayout(); autosave(); activeEditor = qs('.editor', c); activeEditor.focus(); toast('Bagian baru ditambahkan (mulai di halaman baru).');
};

/* ---------- Fokus & perintah ---------- */
function inEditable(n) { const el = n && (n.nodeType === 1 ? n : n.parentElement); return el && el.closest('.editor,.pagehead,.pagefoot'); }
document.addEventListener('selectionchange', () => {
  const s = getSelection(); if (!s.rangeCount) return;
  const host = inEditable(s.anchorNode); if (host && pages.contains(host)) { lastRange = s.getRangeAt(0).cloneRange(); activeEditor = host; syncToolbar(); }
});
function focusEditor() {
  const e = activeEditor && document.contains(activeEditor) ? activeEditor : qs('.editor'); if (!e) return null;
  if (document.activeElement !== e) e.focus();
  if (lastRange && e.contains(lastRange.startContainer)) { const s = getSelection(); s.removeAllRanges(); s.addRange(lastRange); }
  return e;
}
function cmd(c, v = null) { const e = focusEditor(); if (e) { document.execCommand(c, false, v); autosave(); counts(); } }
function insertHTML(h) { const e = focusEditor(); if (e) { document.execCommand('insertHTML', false, h); autosave(); counts(); } }
function insertTextAtCursor(t) { const e = focusEditor(); if (e) { document.execCommand('insertText', false, t); autosave(); counts(); } }
const TAB_HTML = '<span class="tab" style="display:inline-block;width:36pt"> </span>';
qsa('.ribbon button,.laptop-panel button,.shortcutrow button').forEach(b => b.addEventListener('mousedown', e => e.preventDefault()));

function syncToolbar() {
  try {
    ['bold', 'italic', 'underline', 'strikeThrough', 'justifyLeft', 'justifyCenter', 'justifyRight', 'justifyFull', 'insertUnorderedList', 'insertOrderedList'].forEach(c => { const b = qs('[data-cmd="' + c + '"]'); if (b) b.classList.toggle('on', document.queryCommandState(c)); });
    const s = getSelection(), n = s.anchorNode, el = n && (n.nodeType === 1 ? n : n.parentElement); if (!el) return;
    const c = getComputedStyle(el), fam = (c.fontFamily.split(',')[0] || '').replace(/["']/g, '').trim(), sel = $('font');
    if (fam && !Array.from(sel.options).some(o => o.value === fam)) sel.add(new Option(fam, fam));
    if (fam) sel.value = fam; $('size').value = Math.round(parseFloat(c.fontSize) * 0.75 * 2) / 2;
    const blk = el.closest('h1,h2,h3,h4,h5,h6,p,li,td'); const t = blk ? blk.tagName : 'P'; $('style').value = /^H[1-3]$/.test(t) ? t : 'P';
    syncLayoutControls();
  } catch (e) { /* abaikan */ }
}
qsa('.tab').forEach(b => b.onclick = () => { qsa('.tab').forEach(x => x.classList.toggle('active', x === b)); qsa('.tools').forEach(x => x.classList.toggle('active', x.id === 'tools-' + b.dataset.tab)); });
qsa('[data-cmd]').forEach(b => b.onclick = () => cmd(b.dataset.cmd));
$('font').onchange = e => cmd('fontName', e.target.value);
$('color').oninput = e => cmd('foreColor', e.target.value);
$('style').onchange = e => cmd('formatBlock', e.target.value);
$('size').onchange = e => {
  const z = Math.max(6, Math.min(96, +e.target.value || 12)), ed = focusEditor(); if (!ed) return;
  document.execCommand('fontSize', false, '7');
  qsa('font[size="7"]', ed).forEach(n => { n.removeAttribute('size'); n.style.fontSize = z + 'pt'; });
  autosave(); counts();
};

function bindEditors() {
  qsa('.editor,.pagehead,.pagefoot', pages).forEach(e => {
    e.onfocus = () => { activeEditor = e; syncLayoutControls(); };
    e.onclick = () => { activeEditor = e; };
    e.oninput = () => { autosave(); counts(); scheduleLayout(); };
    e.onpaste = onPaste;
    e.setAttribute('contenteditable', 'true');
  });
}
function onPaste(ev) {
  const cd = ev.clipboardData; if (!cd) return;
  const img = Array.from(cd.files || []).find(f => /^image\//.test(f.type));
  if (img) { ev.preventDefault(); const r = new FileReader(); r.onload = () => insertHTML('<img src="' + r.result + '" style="max-width:100%;height:auto">'); r.readAsDataURL(img); return; }
  const html = cd.getData('text/html');
  if (html && /mso-|urn:schemas-microsoft-com|<o:p>|MsoNormal/.test(html)) { ev.preventDefault(); insertTextAtCursor(cd.getData('text/plain')); }
}
document.addEventListener('keydown', e => {
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') { e.preventDefault(); save(); return; }
  if (e.key === 'Tab' && e.target.closest && e.target.closest('.editor')) {
    e.preventDefault(); const s = getSelection(), el = s.anchorNode && (s.anchorNode.nodeType === 1 ? s.anchorNode : s.anchorNode.parentElement), inLi = el && el.closest('li');
    if (inLi) document.execCommand(e.shiftKey ? 'outdent' : 'indent'); else insertHTML(TAB_HTML);
  }
});

/* ---------- Sisipkan ---------- */
$('addTable').onclick = () => {
  let r = +prompt('Jumlah baris', '3') || 3, c = +prompt('Jumlah kolom', '3') || 3; r = Math.min(30, Math.max(1, r)); c = Math.min(12, Math.max(1, c));
  const w = (100 / c).toFixed(2); let h = '<table style="border-collapse:collapse;table-layout:fixed;width:100%"><colgroup>' + ('<col style="width:' + w + '%">').repeat(c) + '</colgroup><tbody>';
  for (let i = 0; i < r; i++) { h += '<tr>'; for (let j = 0; j < c; j++) h += '<td style="border:1px solid #333;padding:0 5.4pt;vertical-align:top"><p style="margin:0">&nbsp;</p></td>'; h += '</tr>'; }
  insertHTML(h + '</tbody></table><p><br></p>');
};
$('addImage').onclick = () => $('imageFile').click();
$('imageFile').onchange = e => { const f = e.target.files[0]; if (!f) return; const r = new FileReader(); r.onload = () => insertHTML('<img src="' + r.result + '" alt="' + escHtml(f.name) + '" style="max-width:100%;height:auto">'); r.readAsDataURL(f); e.target.value = ''; };
$('addLink').onclick = () => { const u = prompt('Alamat tautan (contoh: https://contoh.com)'); if (u) cmd('createLink', u); };
$('addBreak').onclick = () => { insertHTML('<div class="page-break"></div><p><br></p>'); relayout(); };
$('addDate').onclick = () => cmd('insertText', new Date().toLocaleDateString('id-ID', { day: 'numeric', month: 'long', year: 'numeric' }));
$('addPageNum').onclick = () => insertHTML('<span class="fld" data-field="PAGE" contenteditable="false">#</span>');
$('addPageCount').onclick = () => insertHTML('<span class="fld" data-field="NUMPAGES" contenteditable="false">#</span>');
function focusHF(sel, text) {
  const p = curPaper(), el = qs(sel, p); activeEditor = el; el.focus();
  const r = document.createRange();
  if (!el.textContent.trim() && !qs('.fld,img', el)) { el.innerHTML = '<p style="margin:0;text-align:center">' + text + '</p>'; r.selectNodeContents(el.firstChild); } // teks contoh terpilih: langsung diganti saat mengetik
  else { r.selectNodeContents(el); r.collapse(false); } const s = getSelection(); s.removeAllRanges(); s.addRange(r); lastRange = r.cloneRange(); fitPaper(p);
  toast('Ketik di area ' + (sel === '.pagehead' ? 'header' : 'footer') + ' bagian ini; akan menjadi header/footer di DOCX.');
}
$('addHeader').onclick = () => focusHF('.pagehead', 'Header dokumen'); $('addFooter').onclick = () => focusHF('.pagefoot', 'Footer dokumen');
$('addFormula').onclick = () => $('formulaModal').classList.add('open'); $('addSymbol').onclick = () => $('symbolModal').classList.add('open');
qsa('[data-close]').forEach(b => b.onclick = () => $(b.dataset.close).classList.remove('open'));
const MATH_STYLE = 'font-family:\'Cambria Math\',Cambria,serif;font-style:italic;font-size:14pt';
qsa('[data-formula]').forEach(b => b.onclick = () => { insertHTML('<span class="math" style="' + MATH_STYLE + '">' + escHtml(b.dataset.formula) + '</span>&nbsp;'); $('formulaModal').classList.remove('open'); });
$('insertCustom').onclick = () => { const s = $('customFormula').value.trim(); if (s) { insertHTML('<span class="math" style="' + MATH_STYLE + '">' + escHtml(s) + '</span>&nbsp;'); $('formulaModal').classList.remove('open'); $('customFormula').value = ''; } };
'±×÷√∑∫∆π∞≤≥≠≈°µΩαβγθλρσφω²³₁₂₃→←↑↓∈∩∪'.split('').forEach(ch => { const b = document.createElement('button'); b.textContent = ch; b.onclick = () => { insertHTML(ch); }; qs('.symbols').appendChild(b); });

/* ---------- Referensi: hitung kata, catatan kaki ---------- */
function counts() {
  const t = qsa('.editor').map(e => e.innerText).join(' ').trim();
  $('words').textContent = (t ? t.split(/\s+/).length : 0) + ' kata';
}
$('wordCountBtn').onclick = () => { const t = qsa('.editor').map(e => e.innerText).join(' ').trim(); alert((t ? t.split(/\s+/).length : 0) + ' kata\n' + t.length + ' karakter\n' + $('pagesCount').textContent); };
$('spellBtn').onclick = () => { qsa('.editor').forEach(e => { e.spellcheck = true; }); toast('Pemeriksaan ejaan browser aktif (garis merah pada kata salah).'); };
function ensureFootnoteBox() {
  let box = qs('.footnotes', pages); if (box) return box;
  const eds = qsa('.editor', pages), last = eds[eds.length - 1]; last.insertAdjacentHTML('beforeend', '<div class="footnotes"></div>'); return qs('.footnotes', pages);
}
function renumberFootnotes() {
  const refs = qsa('sup.fnref', pages), box0 = qs('.footnotes', pages);
  if (!refs.length) { if (box0) box0.remove(); return; }
  const box = ensureFootnoteBox(), notes = {}; qsa('.fn', pages).forEach(n => { notes[n.dataset.fn] = n; });
  refs.forEach((r, i) => { r.textContent = i + 1; const n = notes[r.dataset.fn]; if (n) { const sup = qs('sup.fnnum', n); if (sup) sup.textContent = i + 1; box.appendChild(n); } });
  Object.keys(notes).forEach(k => { if (!refs.some(r => r.dataset.fn === k)) notes[k].remove(); });
}
$('footnoteBtn').onclick = () => {
  const text = prompt('Isi catatan kaki:'); if (!text) return; const id = 'n' + Date.now().toString(36);
  insertHTML('<sup class="fnref" data-fn="' + id + '">0</sup>');
  ensureFootnoteBox().insertAdjacentHTML('beforeend', '<div class="fn" data-fn="' + id + '"><p style="margin:0"><sup class="fnnum" contenteditable="false">0</sup> ' + escHtml(text) + '</p></div>');
  renumberFootnotes(); autosave(); relayout();
};
$('citationBtn').onclick = () => insertHTML('<h2>Daftar Pustaka</h2><p>Nama penulis. (Tahun). <i>Judul sumber</i>. Penerbit.</p>');

/* ---------- Tampilan ---------- */
function setZoom(v) { v = Math.max(30, Math.min(150, Math.round(v))); $('zoom').value = v; $('zoomLabel').textContent = v + '%'; qsa('.paper').forEach(p => { p.style.zoom = v / 100; }); }
$('zoom').oninput = e => setZoom(+e.target.value);
function fitZoom() { const p = qs('.paper'); if (!p) return; const w = +p.dataset.pw / 15 || 794; setZoom(Math.min(100, (($('workarea').clientWidth - 16) / w) * 100)); }
$('fitBtn').onclick = fitZoom;
$('focusMode').onclick = () => document.body.classList.toggle('focus');
$('laptopMode').onclick = () => { document.body.classList.add('laptop'); $('laptopPanel').classList.add('show'); $('laptopMode').classList.add('active'); focusEditor(); };
$('hideKeyboard').onclick = () => { document.body.classList.remove('laptop'); $('laptopPanel').classList.remove('show'); $('laptopMode').classList.remove('active'); };
function drawer(v) { $('drawer').classList.toggle('open', v); $('backdrop').classList.toggle('show', v); }
$('menuBtn').onclick = () => drawer(true); $('backdrop').onclick = () => drawer(false);

/* ---------- Simpan lokal ---------- */
function stamp() { return new Date().toLocaleTimeString('id-ID', { hour: '2-digit', minute: '2-digit' }); }
async function save() {
  clearTimeout(saveTimer); renumberFootnotes();
  try { await DB.set('doc', { name: $('docName').value, html: pages.innerHTML, t: Date.now() }); dirty = false; setStatus('Tersimpan di perangkat ' + stamp()); }
  catch (e) { setStatus('Gagal menyimpan — ekspor dokumen sebagai DOCX'); }
}
function autosave() { dirty = true; setStatus('Menyimpan…'); clearTimeout(saveTimer); saveTimer = setTimeout(save, 700); }
$('docName').oninput = autosave;
document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'hidden' && dirty) save(); });
window.addEventListener('pagehide', () => { if (dirty) save(); });

/* ---------- Dokumen baru ---------- */
function newPaperHtml(inner, d) {
  d = Object.assign({ pw: 11906, ph: 16838, mt: 1440, mr: 1440, mb: 1440, ml: 1440, hd: 720, fd: 720 }, d || {});
  return '<section class="paper" data-pw="' + d.pw + '" data-ph="' + d.ph + '" data-mt="' + d.mt + '" data-mr="' + d.mr + '" data-mb="' + d.mb + '" data-ml="' + d.ml + '" data-hd="' + d.hd + '" data-fd="' + d.fd + '"><div class="pagehead" contenteditable="true"></div><article class="editor" contenteditable="true">' + inner + '</article><div class="pagefoot" contenteditable="true"></div></section>';
}
function loadPagesHtml(html, name) {
  pages.innerHTML = html; if (name !== undefined) $('docName').value = name;
  const ed = qs('.editor'); activeEditor = ed || null; lastRange = null;
  qsa('.paper', pages).forEach(applyPaper); bindEditors(); renumberFootnotes(); counts(); fitZoom(); relayout(); syncLayoutControls();
}
function hasContent() { return qsa('.editor').some(e => e.textContent.trim() || qs('img,table', e)); }
function newDoc() { loadPagesHtml(newPaperHtml('<p><br></p>'), 'Dokumen tanpa judul'); save(); drawer(false); const e = qs('.editor'); if (e) e.focus(); }
$('newDoc').onclick = $('drawerNew').onclick = () => { if (!hasContent() || confirm('Buat dokumen baru? Dokumen saat ini akan diganti.')) newDoc(); };

/* ---------- Ekspor ---------- */
function cleanClone() { const c = pages.cloneNode(true); qsa('[contenteditable]', c).forEach(n => n.removeAttribute('contenteditable')); qsa('.paper', c).forEach(p => { p.style.zoom = ''; }); return c; }
function exportHtml() {
  const html = '<!doctype html><html lang="id"><head><meta charset="utf-8"><title>' + escHtml($('docName').value) + '</title><style>body{margin:0;background:#e9edf3;font:12pt Arial}.pages{display:flex;flex-direction:column;align-items:center;gap:18px;padding:18px 0}.paper{background:#fff;position:relative;box-sizing:border-box;box-shadow:0 2px 12px #0002}.pagehead,.pagefoot{position:absolute;left:var(--ml);right:var(--mr);font-size:10pt;color:#666}.pagehead{top:var(--hd)}.pagefoot{bottom:var(--fd)}.editor{white-space:pre-wrap;line-height:1.3}.editor table{border-collapse:collapse}.editor img{max-width:100%}.page-break{border-top:2px dashed #aaa}.footnotes{border-top:1px solid #999;margin-top:24px;padding-top:6px;font-size:10pt}@media print{body{background:#fff}.pages{display:block;padding:0}.paper{box-shadow:none;break-after:page}.page-break{break-after:page;border:0}}</style></head><body>' + cleanClone().outerHTML + '</body></html>';
  download(html, safeName() + '.html', 'text/html'); setStatus('HTML diekspor');
}
function exportTxt() { download(qsa('.editor').map(e => e.innerText).join('\n\n'), safeName() + '.txt', 'text/plain'); setStatus('TXT diekspor'); }
async function exportDocx() {
  if (!window.WDocx || !WDocx.write || !window.WZip) { alert('Modul DOCX tidak termuat. Muat ulang aplikasi.'); return null; }
  try {
    setStatus('Membuat DOCX…'); await save(); relayout();
    const r = await WDocx.write(pages, { title: $('docName').value || 'Dokumen' });
    download(r.blob, safeName() + '.docx'); setStatus('DOCX diekspor ' + stamp());
    toast('DOCX tersimpan ke folder Download: ' + safeName() + '.docx' + (r.warnings.length ? ' • ' + r.warnings.join(' ') : ''));
    return r;
  } catch (err) { console.error(err); setStatus('Ekspor DOCX gagal'); alert('Ekspor DOCX gagal: ' + err.message); return null; }
}
$('exportBtn').onclick = () => { drawer(false); $('exportModal').classList.add('open'); };
qsa('[data-export]').forEach(b => b.onclick = () => { $('exportModal').classList.remove('open'); ({ docx: exportDocx, html: exportHtml, txt: exportTxt, print: () => window.print() })[b.dataset.export](); });
$('saveBtn').onclick = async () => { await save(); toast('Tersimpan di perangkat. Gunakan Ekspor → DOCX untuk membuat file.'); };
$('drawerSave').onclick = async () => { await save(); drawer(false); };
$('drawerExport').onclick = () => { drawer(false); $('exportModal').classList.add('open'); };
$('exportDocx').onclick = exportDocx; $('drawerDocx').onclick = () => { drawer(false); exportDocx(); };

/* ---------- Buka file ---------- */
function sanitize(root) {
  qsa('script,iframe,object,embed,link,meta,base,form', root).forEach(n => n.remove());
  qsa('*', root).forEach(n => { Array.from(n.attributes).forEach(a => { if (/^on/i.test(a.name) || (/^(href|src)$/i.test(a.name) && /^\s*javascript:/i.test(a.value))) n.removeAttribute(a.name); }); });
}
async function importDocxFile(f, skipConfirm) {
  if (!window.WDocx || !WDocx.read) { alert('Modul pembaca DOCX tidak termuat. Muat ulang aplikasi.'); return; }
  if (!skipConfirm && hasContent() && !confirm('Membuka "' + f.name + '" akan mengganti dokumen yang sedang dibuka. Lanjutkan?')) return;
  try {
    setStatus('Membaca DOCX…'); const t0 = performance.now();
    const r = await WDocx.read(await f.arrayBuffer(), f.name);
    loadPagesHtml(r.html, r.title); await save(); drawer(false);
    const s = r.stats; setStatus('DOCX dibuka'); toast('DOCX dibuka (' + Math.round(performance.now() - t0) + ' ms): ' + s.sections + ' bagian, ' + s.tables + ' tabel, ' + s.images + ' gambar, ' + s.footnotes + ' catatan kaki.' + (r.warnings.length ? ' Catatan: ' + r.warnings.join(' ') : ''), r.warnings.length ? 9000 : 5000);
    return r;
  } catch (err) { console.error(err); setStatus('Gagal membuka DOCX'); alert('File DOCX tidak dapat dibaca: ' + err.message); }
}
async function openAnyFile(f) {
  if (!f) return;
  if (/\.docx$/i.test(f.name) || f.type === 'application/vnd.openxmlformats-officedocument.wordprocessingml.document') return importDocxFile(f);
  if (/\.doc$/i.test(f.name)) { alert('Format .doc (Word lama) belum dapat dibaca. Buka di Word/LibreOffice lalu "Simpan sebagai" .docx.'); return; }
  const text = await f.text(), name = f.name.replace(/\.[^.]+$/, '');
  if (/\.html?$/i.test(f.name)) {
    const d = new DOMParser().parseFromString(text, 'text/html'); sanitize(d); const src = qs('#pages', d) || d.body;
    let html = src.innerHTML.replace(/\n\s*/g, ' '); if (!qs('.paper', src)) html = newPaperHtml(html);
    loadPagesHtml(html, name);
  } else loadPagesHtml(newPaperHtml(text.split(/\r?\n/).map(l => '<p>' + (escHtml(l) || '<br>') + '</p>').join('')), name);
  autosave();
}
$('importDocx').onclick = () => $('docxFile').click();
$('docxFile').onchange = e => { const f = e.target.files[0]; e.target.value = ''; importDocxFile(f); };
$('openDoc').onclick = () => $('openFile').click(); $('drawerOpen').onclick = () => { drawer(false); $('openFile').click(); };
$('openFile').onchange = e => { const f = e.target.files[0]; e.target.value = ''; openAnyFile(f); };
['dragover', 'drop'].forEach(ev => $('workarea').addEventListener(ev, e => { if (!e.dataTransfer || !Array.from(e.dataTransfer.types || []).includes('Files')) return; e.preventDefault(); if (ev === 'drop') openAnyFile(e.dataTransfer.files[0]); }));

/* ---------- Keyboard & touchpad virtual ---------- */
function handleKey(k) {
  const e = focusEditor(); if (!e) return;
  if (k === 'Shift') { shift = !shift; return; } if (k === 'Control') { ctrl = !ctrl; return; } if (k === 'CapsLock') { caps = !caps; return; }
  if (k === 'Enter') document.execCommand('insertParagraph');
  else if (k === 'Backspace') document.execCommand('delete'); else if (k === 'Delete') document.execCommand('forwardDelete');
  else if (k === 'Tab') insertHTML(TAB_HTML);
  else if (k.startsWith('Arrow')) { const sel = getSelection(); if (sel && sel.modify) sel.modify(shift ? 'extend' : 'move', k === 'ArrowLeft' ? 'left' : k === 'ArrowRight' ? 'right' : k === 'ArrowUp' ? 'backward' : 'forward', k === 'ArrowUp' || k === 'ArrowDown' ? 'line' : 'character'); }
  else if (k === 'Escape') $('hideKeyboard').click();
  autosave(); counts();
}
const SHIFT_MAP = { '1': '!', '2': '@', '3': '#', '4': '$', '5': '%', '6': '^', '7': '&', '8': '*', '9': '(', '0': ')', '-': '_', '=': '+', '[': '{', ']': '}', ';': ':', "'": '"', ',': '<', '.': '>', '/': '?', '`': '~' };
qsa('[data-char]').forEach(b => b.onclick = () => {
  let ch = b.dataset.char; if (ch === ' ') { insertTextAtCursor(' '); return; }
  if (ctrl) { const m = { a: 'selectAll', b: 'bold', i: 'italic', u: 'underline', z: 'undo', y: 'redo' }[ch]; ctrl = false; if (ch === 's') save(); else if (m) cmd(m); return; }
  if (/[a-z]/.test(ch)) { if (shift !== caps) ch = ch.toUpperCase(); } else if (shift) ch = SHIFT_MAP[ch] || ch;
  insertTextAtCursor(ch); shift = false;
});
qsa('[data-key]').forEach(b => b.onclick = () => handleKey(b.dataset.key));
qsa('[data-shortcut]').forEach(b => b.onclick = () => {
  const a = b.dataset.shortcut;
  if (a === 'save') save(); else if (a === 'selectAll') cmd('selectAll');
  else if (a === 'copy') { focusEditor(); if (!document.execCommand('copy')) toast('Salin: gunakan tekan-lama pada teks terpilih.'); }
  else if (a === 'paste') { focusEditor(); if (navigator.clipboard && navigator.clipboard.readText) navigator.clipboard.readText().then(t => insertTextAtCursor(t)).catch(() => toast('Izinkan akses clipboard atau gunakan tekan-lama → Tempel.')); else toast('Gunakan tekan-lama → Tempel.'); }
  else cmd(a);
});
{
  const pad = qs('.touchpad'); let last = null; // V3: $('.touchpad') mengembalikan null dan menghentikan seluruh skrip
  pad.addEventListener('pointerdown', e => { last = { x: e.clientX, y: e.clientY }; pad.setPointerCapture(e.pointerId); });
  pad.addEventListener('pointermove', e => {
    if (!last) return; const dx = e.clientX - last.x, dy = e.clientY - last.y, s = getSelection();
    if (s && s.modify) { if (Math.abs(dx) > 3) { s.modify('move', dx > 0 ? 'right' : 'left', 'character'); last.x = e.clientX; } if (Math.abs(dy) > 8) { s.modify('move', dy > 0 ? 'forward' : 'backward', 'line'); last.y = e.clientY; } }
  });
  pad.addEventListener('pointerup', () => { last = null; });
}
$('mouseLeft').onclick = () => focusEditor(); $('mouseRight').onclick = () => toast('Menu konteks: tekan lama pada teks.');
$('wheelUp').onclick = () => $('workarea').scrollBy(0, -220); $('wheelDown').onclick = () => $('workarea').scrollBy(0, 220);

/* ---------- Mulai ---------- */
(async function init() {
  let d = null; try { d = await DB.get('doc'); } catch (e) { /* abaikan */ }
  if (!d) { try { const old = JSON.parse(localStorage.getItem('wordku_v2') || 'null'); if (old && old.html) d = old; } catch (e) { /* abaikan */ } }
  if (d && d.html) { loadPagesHtml(d.html, d.name || 'Dokumen tanpa judul'); setStatus('Dokumen dipulihkan'); }
  else loadPagesHtml(pages.innerHTML);
  window.__wordkuReady = true;
})();
/* ---------- Status koneksi & kesiapan offline ---------- */
function updateConnectionStatus() {
  const el = $('cursorInfo');
  if (!el) return;
  if (!navigator.onLine) el.textContent = 'Offline • dokumen tersimpan di perangkat';
  else if (navigator.serviceWorker && navigator.serviceWorker.controller) el.textContent = 'Online • mode offline siap';
  else el.textContent = 'Online • siapkan cache offline';
}
window.addEventListener('online', updateConnectionStatus);
window.addEventListener('offline', updateConnectionStatus);
if ('serviceWorker' in navigator && location.protocol !== 'file:') {
  window.addEventListener('load', async () => {
    try {
      await navigator.serviceWorker.register('./sw.js', { scope: './' });
      updateConnectionStatus();
      navigator.serviceWorker.addEventListener('controllerchange', updateConnectionStatus);
    } catch (error) {
      console.warn('Wordku: service worker tidak dapat didaftarkan.', error);
      const el = $('cursorInfo');
      if (el) el.textContent = 'Offline belum aktif • buka melalui GitHub Pages';
    }
  });
}
updateConnectionStatus();
