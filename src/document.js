// Reading a PDF file into an object table: cross-reference tables and
// streams (with incremental updates and hybrid files), object streams, and
// a rebuild by scanning the file when the cross-reference data is broken.

import { inflate, InflateLimitError, MAX_INFLATE, sizeText } from './inflate.js';
import {
  Lexer, ParseError, PDFDict, PDFName, PDFRef, PDFStream, PDFString, WorkLimitError, bytesToBinary, isName, parseValue,
} from './objects.js';

export class PDFError extends Error {}

// A stream unpacks to more than the reader's limit.
export class PDFLimitError extends PDFError {
  constructor(message) {
    super(message);
    this.name = 'PDFLimitError';
  }
}

// Errors that end the whole read. The reader skips damaged objects and
// streams, but not these: skipping them would only start the same work again.
export const isLimitError = (err) => err instanceof PDFLimitError || err instanceof WorkLimitError;
const rethrowLimit = (err) => {
  if (isLimitError(err)) throw err;
};

// How much lexing a file may take: a few passes over every byte (and over
// every decoded object stream) plus a fixed allowance. A sound file needs
// about one pass.
const WORK_PASSES = 4;
const WORK_BASE = 16 * 1024 * 1024;

// ---------------------------------------------------------------- filters

function unpredictPNG(data, colors, bpc, columns) {
  const bpp = Math.max(1, Math.ceil((colors * bpc) / 8));
  const row = Math.ceil((colors * bpc * columns) / 8);
  const line = row + 1;
  const rows = Math.floor(data.length / line);
  const out = new Uint8Array(rows * row);
  for (let r = 0; r < rows; r++) {
    const type = data[r * line];
    const o = r * row;
    for (let i = 0; i < row; i++) {
      const x = data[r * line + 1 + i];
      const a = i >= bpp ? out[o + i - bpp] : 0;
      const b = r ? out[o - row + i] : 0;
      const c = i >= bpp && r ? out[o - row + i - bpp] : 0;
      let v;
      if (type === 0) v = x;
      else if (type === 1) v = x + a;
      else if (type === 2) v = x + b;
      else if (type === 3) v = x + ((a + b) >> 1);
      else if (type === 4) {
        const p = a + b - c;
        const pa = Math.abs(p - a), pb = Math.abs(p - b), pc = Math.abs(p - c);
        v = x + (pa <= pb && pa <= pc ? a : pb <= pc ? b : c);
      } else throw new PDFError(`unknown PNG predictor ${type}`);
      out[o + i] = v & 0xff;
    }
  }
  return out;
}

// Both filters write into a typed array of the most they can produce:
// plain arrays of numbers take eight times the memory or more.
function asciiHex(data) {
  const out = new Uint8Array((data.length + 1) >> 1);
  let n = 0;
  let hi = -1;
  for (const c of data) {
    if (c === 0x3e) break;
    const h = c >= 0x30 && c <= 0x39 ? c - 0x30 : c >= 0x41 && c <= 0x46 ? c - 55 : c >= 0x61 && c <= 0x66 ? c - 87 : -1;
    if (h < 0) continue;
    if (hi < 0) hi = h;
    else {
      out[n++] = (hi << 4) | h;
      hi = -1;
    }
  }
  if (hi >= 0) out[n++] = hi << 4;
  return out.slice(0, n);
}

// Each 'z' stands for four zero bytes, so the output can be four times the
// input: `max` bounds it like the Flate limit.
function ascii85(data, max) {
  let size = 0;
  for (let i = 0; i < data.length && data[i] !== 0x7e; i++) size += data[i] === 0x7a ? 4 : 1;
  if (size > max) throw new InflateLimitError(max);
  const out = new Uint8Array(size);
  let n = 0;
  const group = [];
  for (let i = 0; i < data.length; i++) {
    const c = data[i];
    if (c === 0x7e) break; // ~>
    if (c <= 0x20) continue;
    if (c === 0x7a && group.length === 0) {
      n += 4; // already zero
      continue;
    }
    group.push(c - 33);
    if (group.length === 5) {
      let v = 0;
      for (const g of group) v = v * 85 + g;
      out[n++] = (v >>> 24) & 255;
      out[n++] = (v >>> 16) & 255;
      out[n++] = (v >>> 8) & 255;
      out[n++] = v & 255;
      group.length = 0;
    }
  }
  if (group.length > 1) {
    const k = group.length;
    while (group.length < 5) group.push(84);
    let v = 0;
    for (const g of group) v = v * 85 + g;
    const bytes = [(v >>> 24) & 255, (v >>> 16) & 255, (v >>> 8) & 255, v & 255];
    for (let j = 0; j < k - 1; j++) out[n++] = bytes[j];
  }
  return out.slice(0, n);
}

// ---------------------------------------------------------------- document

export class PDFDocument {
  // options: { maxInflate } the most one stream may unpack to, in bytes.
  constructor(bytes, { maxInflate = MAX_INFLATE } = {}) {
    if (!(bytes instanceof Uint8Array)) bytes = new Uint8Array(bytes);
    this.bytes = bytes;
    this.maxInflate = maxInflate;
    this.meter = { left: WORK_BASE + WORK_PASSES * bytes.length };
    this.headerIndex = null; // num -> offset of its last `num gen obj`, built on first need
    this.src = bytesToBinary(bytes);
    this.cache = new Map();
    this.objStms = new Map();
    this.xref = new Map(); // num -> { type: 'n', offset, gen } | { type: 'c', stm, idx } | { type: 'f' }
    this.trailer = null;
    this.repaired = false;
    this.revisions = 0;
    this.sections = []; // xref sections, newest first: { entries, trailer }
    const h = /%PDF-(\d+\.\d+)/.exec(this.src.slice(0, 1024));
    this.headerVersion = h ? h[1] : null;
    if (!h) throw new PDFError('not a PDF file (no %PDF header)');
    this.load();
  }

  load() {
    try {
      this.readXRefChain();
      const root = this.resolve(this.trailer?.get('Root'));
      if (!(root instanceof PDFDict)) throw new PDFError('no catalog');
    } catch (err) {
      if (isLimitError(err) || this.trailer?.has('Encrypt')) throw err;
      this.rebuild();
    }
  }

  // ---- cross-reference sections

  readXRefChain() {
    const tail = this.src.slice(-2048);
    const m = /startxref\s+(\d+)\s*(?:%%EOF)?\s*$/.exec(tail) ?? [...tail.matchAll(/startxref\s+(\d+)/g)].pop();
    if (!m) throw new PDFError('no startxref');
    let at = +m[1];
    const seen = new Set();
    const pending = [];
    this.xref = new Map();
    this.trailer = null;
    while (at != null) {
      if (seen.has(at) || at >= this.bytes.length) throw new PDFError('bad xref offset');
      seen.add(at);
      let sec;
      const lx = new Lexer(this.bytes, at, this.meter);
      lx.skipWS();
      if (this.src.startsWith('xref', lx.pos)) {
        sec = this.readTable(lx.pos);
        const stm = sec.trailer.get('XRefStm');
        if (typeof stm === 'number') {
          // Hybrid file: the table wins, the stream fills what it lacks.
          const extra = this.readXRefStream(stm);
          for (const [num, e] of extra.entries) {
            const t = sec.entries.get(num);
            if (!t || t.type === 'f') sec.entries.set(num, e);
          }
        }
      } else sec = this.readXRefStream(at);
      pending.push(sec);
      const prev = sec.trailer.get('Prev');
      // A linearized file's first-page table points forward, to the main
      // table at the end: the two are one revision, not an update.
      if (typeof prev === 'number' && prev > at) sec.firstPage = true;
      at = typeof prev === 'number' ? prev : null;
      if (pending.length > 1000) throw new PDFError('xref chain too long');
    }
    // Newest section first: its entries and trailer win.
    for (const sec of pending) {
      for (const [num, e] of sec.entries) if (!this.xref.has(num)) this.xref.set(num, e);
    }
    this.trailer = pending[0].trailer;
    if (!this.trailer.has('Root')) {
      const withRoot = pending.find((s) => s.trailer.has('Root'));
      if (withRoot) this.trailer.set('Root', withRoot.trailer.get('Root'));
    }
    if (!this.trailer.has('Encrypt')) {
      const enc = pending.find((s) => s.trailer.has('Encrypt'));
      if (enc) this.trailer.set('Encrypt', enc.trailer.get('Encrypt'));
    }
    this.revisions = pending.filter((s) => !s.firstPage).length;
    this.sections = pending;
  }

  readTable(at) {
    const lx = new Lexer(this.bytes, at + 4, this.meter);
    const entries = new Map();
    for (;;) {
      const t = lx.next();
      if (t.t === 'kw' && t.v === 'trailer') break;
      if (t.t !== 'num') throw new PDFError('bad xref table');
      const count = lx.next();
      if (count.t !== 'num') throw new PDFError('bad xref subsection');
      for (let k = 0; k < count.v; k++) {
        const off = lx.next();
        const gen = lx.next();
        const kind = lx.next();
        if (off.t !== 'num' || gen.t !== 'num' || kind.t !== 'kw') throw new PDFError('bad xref entry');
        const num = t.v + k;
        if (entries.has(num)) continue; // pdf.js keeps the first
        if (kind.v === 'n') entries.set(num, { type: 'n', offset: off.v, gen: gen.v });
        else if (kind.v === 'f') entries.set(num, { type: 'f' });
        else throw new PDFError('bad xref entry type');
      }
    }
    const trailer = parseValue(lx);
    if (!(trailer instanceof PDFDict)) throw new PDFError('bad trailer');
    return { entries, trailer };
  }

  readXRefStream(at) {
    const obj = this.parseIndirectAt(at);
    if (!obj || !(obj.value instanceof PDFStream)) throw new PDFError('no xref stream');
    const { dict } = obj.value;
    if (!isName(dict.get('Type'), 'XRef')) throw new PDFError('not an xref stream');
    const data = this.decodeStream(obj.value);
    const w = dict.get('W');
    const size = dict.get('Size');
    if (!Array.isArray(w) || w.length < 3 || typeof size !== 'number') throw new PDFError('bad xref stream');
    const [w0, w1, w2] = w;
    // A row of zero bytes would make /Size (or /Index) entries out of nothing.
    if (![w0, w1, w2].every((x) => Number.isInteger(x) && x >= 0 && x <= 8) || w0 + w1 + w2 === 0) throw new PDFError('bad xref stream /W');
    const rowLen = w0 + w1 + w2;
    const index = Array.isArray(dict.get('Index')) ? dict.get('Index') : [0, size];
    const field = (p, n, dflt) => {
      if (!n) return dflt;
      let v = 0;
      for (let k = 0; k < n; k++) v = v * 256 + data[p + k];
      return v;
    };
    const entries = new Map();
    let p = 0;
    for (let i = 0; i + 1 < index.length; i += 2) {
      for (let k = 0; k < index[i + 1]; k++, p += rowLen) {
        if (p + rowLen > data.length) break;
        const type = field(p, w0, 1);
        const a = field(p + w0, w1, 0);
        const b = field(p + w0 + w1, w2, 0);
        const num = index[i] + k;
        if (entries.has(num)) continue;
        if (type === 0) entries.set(num, { type: 'f' });
        else if (type === 1) entries.set(num, { type: 'n', offset: a, gen: b });
        else if (type === 2) entries.set(num, { type: 'c', stm: a, idx: b });
      }
    }
    return { entries, trailer: dict };
  }

  // Rebuild the table by scanning for `n g obj` (the last one wins) and
  // taking the last trailer that names a catalog.
  rebuild() {
    this.repaired = true;
    this.sections = [];
    this.xref = new Map();
    this.cache.clear();
    this.objStms.clear();
    for (const [num, h] of this.headers()) this.xref.set(num, { type: 'n', offset: h.offset, gen: h.gen });
    let trailer = null;
    for (const t of this.src.matchAll(/trailer[\0\t\n\f\r ]*<</g)) {
      try {
        const d = parseValue(new Lexer(this.bytes, t.index + 7, this.meter));
        if (d instanceof PDFDict && d.has('Root')) trailer = d;
      } catch (err) {
        rethrowLimit(err); // otherwise ignore a broken trailer
      }
    }
    // Objects packed in object streams, and xref streams as trailers.
    const direct = new Set(this.xref.keys());
    for (const [num, e] of [...this.xref]) {
      let v;
      try {
        v = this.getObject(num, e.gen);
      } catch (err) {
        rethrowLimit(err);
        continue;
      }
      if (!(v instanceof PDFStream)) continue;
      if (isName(v.dict.get('Type'), 'XRef') && v.dict.has('Root')) trailer = v.dict;
      if (isName(v.dict.get('Type'), 'ObjStm')) {
        let objs;
        try {
          objs = this.objectStream(num);
        } catch (err) {
          rethrowLimit(err);
          continue;
        }
        objs.forEach((o, idx) => {
          if (!direct.has(o.num)) this.xref.set(o.num, { type: 'c', stm: num, idx });
        });
      }
    }
    if (!trailer) {
      // Last resort: find the catalog itself.
      for (const [num, e] of this.xref) {
        try {
          const v = this.getObject(num, e.gen);
          if (v instanceof PDFDict && isName(v.get('Type'), 'Catalog')) {
            trailer = new PDFDict().set('Root', new PDFRef(num, e.type === 'n' ? e.gen : 0));
          }
        } catch (err) {
          rethrowLimit(err); // otherwise skip
        }
      }
    }
    if (!trailer) throw new PDFError('could not find the document catalog');
    this.trailer = trailer;
    this.revisions = Math.max(1, (this.src.match(/%%EOF/g) || []).length);
  }

  // ---- objects

  // `n g obj value [stream ... endstream]` at byte offset `at`:
  // { num, gen, value } or null when there is no object header there.
  parseIndirectAt(at) {
    const lx = new Lexer(this.bytes, at, this.meter);
    const a = lx.next();
    const b = lx.next();
    const c = lx.next();
    if (a.t !== 'num' || b.t !== 'num' || c.t !== 'kw' || c.v !== 'obj') return null;
    let value = parseValue(lx);
    const save = lx.pos;
    const k = lx.next();
    if (value instanceof PDFDict && k.t === 'kw' && k.v === 'stream') {
      value = new PDFStream(value, this.streamData(lx.pos, value, a.v));
    } else lx.pos = save;
    return { num: a.v, gen: b.v, value };
  }

  streamData(afterKeyword, dict, num) {
    const b = this.bytes;
    let start = afterKeyword;
    if (b[start] === 13 && b[start + 1] === 10) start += 2;
    else if (b[start] === 10 || b[start] === 13) start++;
    let len = dict.get('Length');
    if (len instanceof PDFRef) {
      try {
        len = len.num === num ? null : this.getObject(len.num, len.gen);
      } catch (err) {
        rethrowLimit(err);
        len = null;
      }
    }
    if (typeof len === 'number' && len >= 0 && start + len <= b.length) {
      const lx = new Lexer(b, start + len);
      lx.skipWS();
      if (this.src.startsWith('endstream', lx.pos)) return b.subarray(start, start + len);
    }
    // /Length is wrong or missing: end at `endstream`.
    let end = this.src.indexOf('endstream', start);
    this.charge((end < 0 ? b.length : end) - start);
    if (end < 0) throw new ParseError('stream without endstream');
    if (b[end - 1] === 10) end--;
    if (b[end - 1] === 13) end--;
    return b.subarray(start, Math.max(start, end));
  }

  // The value of object `num`. Missing or free objects are null.
  getObject(num, gen) {
    if (this.cache.has(num)) return this.cache.get(num);
    const e = this.xref.get(num);
    let value = null;
    if (e && e.type === 'n') {
      let obj = null;
      try {
        obj = this.parseIndirectAt(e.offset);
      } catch (err) {
        rethrowLimit(err);
        obj = null;
      }
      if (!obj || obj.num !== num) {
        // The offset is off: look the object up by scanning.
        obj = this.scanFor(num);
      }
      value = obj ? obj.value : null;
    } else if (e && e.type === 'c') {
      const objs = this.objectStream(e.stm);
      const o = objs[e.idx]?.num === num ? objs[e.idx] : objs.find((x) => x.num === num);
      value = o ? o.value : null;
    }
    this.cache.set(num, value);
    return value;
  }

  // Charge `n` bytes of work that did not go through a Lexer.
  charge(n) {
    if ((this.meter.left -= Math.max(1, n)) < 0) throw new WorkLimitError();
  }

  // Every `num gen obj` header in the file: num -> { offset, gen }, the
  // last one winning. One scan, kept: scanning once per misplaced object
  // would take minutes on a file whose offsets are all off.
  headers() {
    if (!this.headerIndex) {
      this.headerIndex = new Map();
      const re = /(?<![0-9])(\d{1,10})[\0\t\n\f\r ]+(\d{1,5})[\0\t\n\f\r ]+obj(?![A-Za-z])/g;
      let m;
      while ((m = re.exec(this.src))) this.headerIndex.set(+m[1], { offset: m.index, gen: +m[2] });
    }
    return this.headerIndex;
  }

  scanFor(num) {
    const h = this.headers().get(num);
    if (!h) return null;
    try {
      return this.parseIndirectAt(h.offset);
    } catch (err) {
      rethrowLimit(err);
      return null;
    }
  }

  // Objects of object stream `num`: [{ num, value }].
  objectStream(num) {
    if (this.objStms.has(num)) return this.objStms.get(num);
    this.objStms.set(num, []); // guards against a stream that contains itself
    const stm = this.getObject(num);
    if (!(stm instanceof PDFStream) || !isName(stm.dict.get('Type'), 'ObjStm')) throw new PDFError(`object ${num} is not an object stream`);
    const objs = this.objectsIn(stm.dict, this.decodeStream(stm));
    this.objStms.set(num, objs);
    return objs;
  }

  // Objects in an object stream's unpacked data, given its dictionary:
  // [{ num, value }].
  objectsIn(dict, data) {
    // Unpacked bytes are new bytes to read: they get their share of the work limit.
    this.meter.left += WORK_PASSES * data.length;
    const n = dict.get('N');
    const first = dict.get('First');
    if (typeof n !== 'number' || typeof first !== 'number') throw new PDFError('bad object stream');
    const lx = new Lexer(data, 0, this.meter);
    const heads = [];
    for (let i = 0; i < n; i++) {
      const a = lx.next();
      const b = lx.next();
      if (a.t !== 'num' || b.t !== 'num') break;
      heads.push([a.v, b.v]);
    }
    return heads.map(([onum, off]) => {
      const vl = new Lexer(data, first + off, this.meter);
      let value;
      try {
        value = parseValue(vl);
      } catch (err) {
        rethrowLimit(err);
        value = null;
      }
      return { num: onum, value };
    });
  }

  resolve(v, depth = 0) {
    while (v instanceof PDFRef && depth++ < 32) v = this.getObject(v.num, v.gen);
    return v;
  }

  // Decoded data of a stream: FlateDecode (with PNG predictors),
  // ASCIIHexDecode, ASCII85Decode or none. Throws for anything else.
  // options.max: the most it may unpack to (the reader's limit by default).
  // options.tally: { bytes }, for a caller with an allowance across streams:
  // every filter's output is added to bytes as it is made, even when a later
  // filter fails, and all of them together may come to max at most.
  decodeStream(stream, { max = this.maxInflate, tally = null } = {}) {
    const d = stream.dict;
    let filters = this.resolve(d.get('Filter'));
    let parms = this.resolve(d.get('DecodeParms') ?? d.get('DP'));
    // No filter, or an empty list of them: the bytes as stored, which count
    // all the same.
    if (!filters || (Array.isArray(filters) && !filters.length)) {
      if (tally) tally.bytes += stream.data.length;
      return stream.data;
    }
    if (!Array.isArray(filters)) {
      filters = [filters];
      parms = [parms];
    } else if (!Array.isArray(parms)) parms = filters.map(() => parms);
    let data = stream.data;
    const tooBig = () => new PDFLimitError(`A compressed stream in this PDF unpacks to more than ${sizeText(max)}, more than metaset will hold in memory.`);
    filters.forEach((f, i) => {
      f = this.resolve(f);
      const name = f instanceof PDFName ? f.name : '';
      const room = tally ? max - tally.bytes : max;
      if (room <= 0) throw tooBig();
      if (name === 'FlateDecode' || name === 'Fl') {
        try {
          data = inflate(data, { max: room });
        } catch (err) {
          if (err instanceof InflateLimitError) throw tooBig();
          throw err;
        }
        // Counted before the predictor, which can still fail.
        if (tally && (tally.bytes += data.length) > max) throw tooBig();
        const p = this.resolve(parms[i]);
        if (p instanceof PDFDict) {
          const pred = p.get('Predictor') ?? 1;
          if (pred >= 10) data = unpredictPNG(data, p.get('Colors') ?? 1, p.get('BitsPerComponent') ?? 8, p.get('Columns') ?? 1);
          else if (pred !== 1) throw new PDFError(`predictor ${pred} not supported`);
        }
      } else if (name === 'ASCIIHexDecode' || name === 'AHx') data = asciiHex(data);
      else if (name === 'ASCII85Decode' || name === 'A85') {
        try {
          data = ascii85(data, room);
        } catch (err) {
          if (err instanceof InflateLimitError) throw tooBig();
          throw err;
        }
      }
      else throw new PDFError(`filter ${name || '?'} not supported`);
      if (tally && name !== 'FlateDecode' && name !== 'Fl' && (tally.bytes += data.length) > max) throw tooBig();
    });
    return data;
  }

  get catalog() {
    return this.resolve(this.trailer.get('Root'));
  }

  get encrypted() {
    return this.trailer.has('Encrypt');
  }
}

export { PDFString };
