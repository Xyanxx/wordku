/* Wordku — ZIP minimal (baca & tulis), 100% offline, tanpa pustaka eksternal.
   Baca : metode 0 (store) dan 8 (deflate). Deflate memakai DecompressionStream bila ada, jika tidak memakai inflate bawaan.
   Tulis: deflate via CompressionStream bila ada, jika tidak "store". */
(function (g) {
  'use strict';
  const enc = new TextEncoder(), dec = new TextDecoder('utf-8');

  /* ---------- CRC32 ---------- */
  const CRC_T = (() => { const t = new Uint32Array(256); for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
  function crc32(u8) { let c = 0xFFFFFFFF; for (let i = 0; i < u8.length; i++) c = CRC_T[(c ^ u8[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }

  /* ---------- Inflate (RFC1951) cadangan ---------- */
  const LBASE = [3,4,5,6,7,8,9,10,11,13,15,17,19,23,27,31,35,43,51,59,67,83,99,115,131,163,195,227,258];
  const LEXT = [0,0,0,0,0,0,0,0,1,1,1,1,2,2,2,2,3,3,3,3,4,4,4,4,5,5,5,5,0];
  const DBASE = [1,2,3,4,5,7,9,13,17,25,33,49,65,97,129,193,257,385,513,769,1025,1537,2049,3073,4097,6145,8193,12289,16385,24577];
  const DEXT = [0,0,0,0,1,1,2,2,3,3,4,4,5,5,6,6,7,7,8,8,9,9,10,10,11,11,12,12,13,13];
  const CLORD = [16,17,18,0,8,7,9,6,10,5,11,4,12,3,13,2,14,1,15];
  function huff(lengths, n) {
    const count = new Uint16Array(16), symbol = new Uint16Array(n), offs = new Uint16Array(16);
    for (let i = 0; i < n; i++) count[lengths[i]]++;
    for (let i = 1; i < 15; i++) offs[i + 1] = offs[i] + count[i];
    for (let i = 0; i < n; i++) if (lengths[i]) symbol[offs[lengths[i]]++] = i;
    return { count, symbol };
  }
  function inflateRaw(data, sizeHint) {
    let p = 0, bb = 0, bc = 0, o = 0, out = new Uint8Array(Math.max(1024, sizeHint || data.length * 4));
    const grow = n => { if (o + n > out.length) { const t = new Uint8Array(Math.max(out.length * 2, o + n)); t.set(out.subarray(0, o)); out = t; } };
    const bits = n => { while (bc < n) { bb |= (data[p++] || 0) << bc; bc += 8; } const v = bb & ((1 << n) - 1); bb >>>= n; bc -= n; return v; };
    const decode = h => { let code = 0, first = 0, index = 0; for (let len = 1; len <= 15; len++) { code |= bits(1); const c = h.count[len]; if (code - c < first) return h.symbol[index + (code - first)]; index += c; first += c; first <<= 1; code <<= 1; } throw new Error('Data ZIP rusak (inflate)'); };
    let fixedL, fixedD;
    for (let last = 0; !last;) {
      last = bits(1); const type = bits(2);
      if (type === 0) {
        bb = 0; bc = 0; const len = data[p] | (data[p + 1] << 8); p += 4; grow(len); out.set(data.subarray(p, p + len), o); o += len; p += len;
      } else if (type === 1 || type === 2) {
        let hl, hd;
        if (type === 1) {
          if (!fixedL) { const l = new Uint8Array(288); for (let i = 0; i < 144; i++) l[i] = 8; for (let i = 144; i < 256; i++) l[i] = 9; for (let i = 256; i < 280; i++) l[i] = 7; for (let i = 280; i < 288; i++) l[i] = 8; fixedL = huff(l, 288); fixedD = huff(new Uint8Array(30).fill(5), 30); }
          hl = fixedL; hd = fixedD;
        } else {
          const nlen = bits(5) + 257, ndist = bits(5) + 1, ncode = bits(4) + 4, cl = new Uint8Array(19);
          for (let i = 0; i < ncode; i++) cl[CLORD[i]] = bits(3);
          const hc = huff(cl, 19), lens = new Uint8Array(nlen + ndist);
          for (let i = 0; i < nlen + ndist;) {
            const s = decode(hc);
            if (s < 16) lens[i++] = s;
            else { let prev = 0, rep; if (s === 16) { prev = lens[i - 1]; rep = 3 + bits(2); } else if (s === 17) rep = 3 + bits(3); else rep = 11 + bits(7); while (rep--) lens[i++] = prev; }
          }
          hl = huff(lens.subarray(0, nlen), nlen); hd = huff(lens.subarray(nlen), ndist);
        }
        for (;;) {
          const s = decode(hl);
          if (s < 256) { grow(1); out[o++] = s; }
          else if (s === 256) break;
          else {
            const si = s - 257, len = LBASE[si] + bits(LEXT[si]), ds = decode(hd), dist = DBASE[ds] + bits(DEXT[ds]);
            grow(len); for (let i = 0; i < len; i++, o++) out[o] = out[o - dist];
          }
        }
      } else throw new Error('Data ZIP rusak (tipe blok)');
    }
    return out.subarray(0, o);
  }

  async function runStream(Ctor, fmt, u8) {
    const stream = new Blob([u8]).stream().pipeThrough(new Ctor(fmt));
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }
  async function inflate(u8, size) {
    if (typeof DecompressionStream === 'function') { try { return await runStream(DecompressionStream, 'deflate-raw', u8); } catch (e) { /* jatuh ke cadangan */ } }
    return inflateRaw(u8, size);
  }
  async function deflate(u8) {
    if (typeof CompressionStream === 'function') { try { return await runStream(CompressionStream, 'deflate-raw', u8); } catch (e) { /* store */ } }
    return null;
  }

  /* ---------- Baca ---------- */
  async function read(buf) {
    const u8 = buf instanceof Uint8Array ? buf : new Uint8Array(buf), dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    let e = -1;
    for (let i = u8.length - 22; i >= Math.max(0, u8.length - 65557); i--) if (dv.getUint32(i, true) === 0x06054b50) { e = i; break; }
    if (e < 0) throw new Error('Bukan file ZIP/DOCX yang valid');
    const total = dv.getUint16(e + 10, true); let p = dv.getUint32(e + 16, true);
    const files = new Map();
    for (let i = 0; i < total; i++) {
      if (dv.getUint32(p, true) !== 0x02014b50) throw new Error('Direktori ZIP rusak');
      const method = dv.getUint16(p + 10, true), csize = dv.getUint32(p + 20, true), usize = dv.getUint32(p + 24, true);
      const nl = dv.getUint16(p + 28, true), xl = dv.getUint16(p + 30, true), cl = dv.getUint16(p + 32, true), lo = dv.getUint32(p + 42, true);
      const name = dec.decode(u8.subarray(p + 46, p + 46 + nl));
      p += 46 + nl + xl + cl;
      if (name.endsWith('/')) continue;
      const lnl = dv.getUint16(lo + 26, true), lxl = dv.getUint16(lo + 28, true), ds = lo + 30 + lnl + lxl;
      const raw = u8.subarray(ds, ds + csize);
      files.set(name, method === 0 ? raw.slice() : method === 8 ? await inflate(raw, usize) : (() => { throw new Error('Metode kompresi ZIP tidak didukung: ' + method); })());
    }
    return files;
  }

  /* ---------- Tulis ---------- */
  async function write(entries) { // entries: [{name, data: string|Uint8Array}]
    const parts = [], central = []; let offset = 0;
    const now = new Date(), dt = ((now.getFullYear() - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate(), tm = (now.getHours() << 11) | (now.getMinutes() << 5) | (now.getSeconds() >> 1);
    for (const f of entries) {
      const name = enc.encode(f.name), data = typeof f.data === 'string' ? enc.encode(f.data) : f.data;
      const crc = crc32(data); let comp = await deflate(data), method = 8;
      if (!comp || comp.length >= data.length) { comp = data; method = 0; }
      const lh = new Uint8Array(30 + name.length), l = new DataView(lh.buffer);
      l.setUint32(0, 0x04034b50, true); l.setUint16(4, 20, true); l.setUint16(6, 0x0800, true); l.setUint16(8, method, true);
      l.setUint16(10, tm, true); l.setUint16(12, dt, true); l.setUint32(14, crc, true); l.setUint32(18, comp.length, true); l.setUint32(22, data.length, true); l.setUint16(26, name.length, true);
      lh.set(name, 30);
      const ch = new Uint8Array(46 + name.length), c = new DataView(ch.buffer);
      c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true); c.setUint16(8, 0x0800, true); c.setUint16(10, method, true);
      c.setUint16(12, tm, true); c.setUint16(14, dt, true); c.setUint32(16, crc, true); c.setUint32(20, comp.length, true); c.setUint32(24, data.length, true); c.setUint16(28, name.length, true); c.setUint32(42, offset, true);
      ch.set(name, 46);
      parts.push(lh, comp); central.push(ch); offset += lh.length + comp.length;
    }
    const csize = central.reduce((a, b) => a + b.length, 0), end = new Uint8Array(22), ev = new DataView(end.buffer);
    ev.setUint32(0, 0x06054b50, true); ev.setUint16(8, entries.length, true); ev.setUint16(10, entries.length, true); ev.setUint32(12, csize, true); ev.setUint32(16, offset, true);
    return new Blob([...parts, ...central, end], { type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' });
  }

  g.WZip = { read, write, crc32, inflateRaw, text: u8 => dec.decode(u8), bytes: s => enc.encode(s) };
})(typeof window !== 'undefined' ? window : globalThis);
