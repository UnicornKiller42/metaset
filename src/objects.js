// PDF object model, a lenient parser for PDF syntax, and a serializer.
//
// Values map to JS like this:
//   null -> null, true/false -> boolean, numbers -> number,
//   name -> PDFName, string -> PDFString (raw bytes), array -> Array,
//   dictionary -> PDFDict, indirect reference -> PDFRef,
//   stream -> PDFStream (dict + raw, still encoded data).

export class PDFName {
  constructor(name) {
    this.name = name; // decoded (#xx resolved), one char per byte
  }
  toString() {
    return `/${this.name}`;
  }
}

export class PDFString {
  constructor(bytes, hex = false) {
    this.bytes = bytes; // Uint8Array
    this.hex = hex;
  }
}

export class PDFRef {
  constructor(num, gen = 0) {
    this.num = num;
    this.gen = gen;
  }
  get key() {
    return `${this.num} ${this.gen}`;
  }
}

export class PDFDict {
  constructor(map = new Map()) {
    this.map = map; // key name (string, without slash) -> value
  }
  get(key) {
    return this.map.get(key);
  }
  set(key, v) {
    this.map.set(key, v);
    return this;
  }
  has(key) {
    return this.map.has(key);
  }
  delete(key) {
    return this.map.delete(key);
  }
  keys() {
    return [...this.map.keys()];
  }
  // The value of key if it is a name, else undefined.
  nameOf(key) {
    const v = this.map.get(key);
    return v instanceof PDFName ? v.name : undefined;
  }
}

export class PDFStream {
  constructor(dict, data) {
    this.dict = dict; // PDFDict
    this.data = data; // Uint8Array, encoded as /Filter says
  }
}

export const isName = (v, name) => v instanceof PDFName && (name === undefined || v.name === name);

// ---------------------------------------------------------------- bytes

// Bytes as a string with one char per byte (true Latin-1, unlike
// TextDecoder('latin1'), which is windows-1252).
export function bytesToBinary(bytes) {
  let s = '';
  const CHUNK = 0x8000;
  for (let i = 0; i < bytes.length; i += CHUNK) s += String.fromCharCode.apply(null, bytes.subarray(i, i + CHUNK));
  return s;
}

export function binaryToBytes(s) {
  const out = new Uint8Array(s.length);
  for (let i = 0; i < s.length; i++) out[i] = s.charCodeAt(i) & 0xff;
  return out;
}

// ---------------------------------------------------------------- lexer

const WS = new Uint8Array(256);
for (const c of [0, 9, 10, 12, 13, 32]) WS[c] = 1;
const DELIM = new Uint8Array(256);
for (const c of '()<>[]{}/%') DELIM[c.charCodeAt(0)] = 1;
const isRegular = (c) => c !== undefined && !WS[c] && !DELIM[c];

export class ParseError extends Error {}

// The reader's work limit ran out (see Lexer's meter). Unlike ParseError,
// readers must not swallow it: it ends the whole read.
export class WorkLimitError extends Error {
  constructor() {
    super('This PDF is too damaged to read: making sense of its structure took far more work than its size calls for, so metaset stopped.');
    this.name = 'WorkLimitError';
  }
}

const ESCAPES = { 110: 10, 114: 13, 116: 9, 98: 8, 102: 12, 40: 40, 41: 41, 92: 92 };

// A lexer over a byte array. `pos` moves as tokens are read. An optional
// meter ({ left }) is charged for every byte read; when it runs out the lexer
// throws WorkLimitError. A damaged file can make a reader parse the same
// bytes again and again (an unclosed string read to the end of the file once
// per object), and the meter keeps that from going on for minutes.
export class Lexer {
  constructor(bytes, pos = 0, meter = null) {
    this.b = bytes;
    this.pos = pos;
    this.meter = meter;
  }

  next() {
    const from = this.pos;
    const tk = this.token();
    if (this.meter && (this.meter.left -= Math.max(1, this.pos - from)) < 0) throw new WorkLimitError();
    return tk;
  }

  skipWS() {
    const b = this.b;
    for (;;) {
      while (this.pos < b.length && WS[b[this.pos]]) this.pos++;
      if (b[this.pos] === 0x25) {
        // % comment to end of line
        while (this.pos < b.length && b[this.pos] !== 10 && b[this.pos] !== 13) this.pos++;
      } else return;
    }
  }

  // Next token: { t: 'num'|'name'|'str'|'kw'|'<<'|'>>'|'['|']'|'eof', v }
  token() {
    this.skipWS();
    const b = this.b;
    const start = this.pos;
    if (start >= b.length) return { t: 'eof' };
    const c = b[start];
    if (c === 0x28) return { t: 'str', v: this.literalString() };
    if (c === 0x3c) {
      if (b[start + 1] === 0x3c) {
        this.pos += 2;
        return { t: '<<' };
      }
      return { t: 'str', v: this.hexString() };
    }
    if (c === 0x3e) {
      this.pos += b[start + 1] === 0x3e ? 2 : 1;
      return { t: '>>' };
    }
    if (c === 0x5b) {
      this.pos++;
      return { t: '[' };
    }
    if (c === 0x5d) {
      this.pos++;
      return { t: ']' };
    }
    if (c === 0x7b || c === 0x7d || c === 0x29) {
      this.pos++;
      return { t: 'kw', v: String.fromCharCode(c) };
    }
    if (c === 0x2f) {
      let i = start + 1;
      let name = '';
      while (isRegular(b[i])) {
        if (b[i] === 0x23 && isHex(b[i + 1]) && isHex(b[i + 2])) {
          name += String.fromCharCode(parseInt(String.fromCharCode(b[i + 1], b[i + 2]), 16));
          i += 3;
        } else name += String.fromCharCode(b[i++]);
      }
      this.pos = i;
      return { t: 'name', v: name };
    }
    let i = start;
    while (isRegular(b[i])) i++;
    const word = bytesToBinary(b.subarray(start, i));
    this.pos = i;
    if (/^[+-]*(\d+\.?\d*|\.\d+)/.test(word) && /^[+\-.\d]+$/.test(word)) {
      // Lenient like pdf.js: doubled signs and extra dots are tolerated.
      const m = /^([+-])?[+-]*(\d*\.?\d*)/.exec(word);
      const v = parseFloat((m[1] || '') + m[2]);
      return { t: 'num', v: Number.isFinite(v) ? v : 0, int: /^[+-]?\d+$/.test(word) };
    }
    return { t: 'kw', v: word };
  }

  literalString() {
    const b = this.b;
    const out = [];
    let i = this.pos + 1;
    let depth = 1;
    while (i < b.length) {
      const c = b[i++];
      if (c === 0x5c) {
        const d = b[i++];
        if (d === undefined) break;
        if (ESCAPES[d] !== undefined) out.push(ESCAPES[d]);
        else if (d >= 0x30 && d <= 0x37) {
          let v = d - 0x30;
          for (let k = 0; k < 2 && b[i] >= 0x30 && b[i] <= 0x37; k++) v = v * 8 + (b[i++] - 0x30);
          out.push(v & 0xff);
        } else if (d === 13) {
          if (b[i] === 10) i++;
        } else if (d !== 10) out.push(d);
      } else if (c === 0x28) {
        depth++;
        out.push(c);
      } else if (c === 0x29) {
        if (--depth === 0) break;
        out.push(c);
      } else if (c === 13) {
        // An end of line in a string is read as \n.
        if (b[i] === 10) i++;
        out.push(10);
      } else out.push(c);
    }
    this.pos = i;
    return new PDFString(Uint8Array.from(out), false);
  }

  hexString() {
    const b = this.b;
    let i = this.pos + 1;
    const out = [];
    let hi = -1;
    while (i < b.length && b[i] !== 0x3e) {
      const c = b[i++];
      if (!isHex(c)) continue;
      const v = parseInt(String.fromCharCode(c), 16);
      if (hi < 0) hi = v;
      else {
        out.push((hi << 4) | v);
        hi = -1;
      }
    }
    if (hi >= 0) out.push(hi << 4);
    this.pos = i + 1;
    return new PDFString(Uint8Array.from(out), true);
  }
}

function isHex(c) {
  return (c >= 0x30 && c <= 0x39) || (c >= 0x41 && c <= 0x46) || (c >= 0x61 && c <= 0x66);
}

// ---------------------------------------------------------------- parser

export const MAX_NESTING = 256;

// Keywords that cannot be inside an array or dictionary: meeting one means
// the array or dictionary was never closed.
const ENDS_VALUE = new Set(['obj', 'endobj', 'stream', 'endstream', 'xref', 'trailer', 'startxref']);

// Parse one value at the lexer's position. References `n g R` are
// recognised by looking ahead. Throws ParseError on structural problems.
export function parseValue(lx, depth = 0) {
  const tk = lx.next();
  return valueFrom(lx, tk, depth);
}

function valueFrom(lx, tk, depth) {
  if (depth > MAX_NESTING) throw new ParseError(`arrays and dictionaries nested more than ${MAX_NESTING} levels deep`);
  switch (tk.t) {
    case 'num': {
      if (tk.int && tk.v >= 0) {
        const save = lx.pos;
        const t2 = lx.next();
        if (t2.t === 'num' && t2.int && t2.v >= 0) {
          const t3 = lx.next();
          if (t3.t === 'kw' && t3.v === 'R') return new PDFRef(tk.v, t2.v);
        }
        lx.pos = save;
      }
      return tk.v;
    }
    case 'name':
      return new PDFName(tk.v);
    case 'str':
      return tk.v;
    case '[': {
      const arr = [];
      for (;;) {
        const t = lx.next();
        if (t.t === ']') return arr;
        if (t.t === 'eof') throw new ParseError('unterminated array');
        if (t.t === 'kw' && ENDS_VALUE.has(t.v)) throw new ParseError('unterminated array');
        arr.push(valueFrom(lx, t, depth + 1));
      }
    }
    case '<<': {
      const dict = new PDFDict();
      for (;;) {
        const t = lx.next();
        if (t.t === '>>') return dict;
        if (t.t === 'eof') throw new ParseError('unterminated dictionary');
        if (t.t !== 'name') {
          if (t.t === 'kw' && ENDS_VALUE.has(t.v)) throw new ParseError('unterminated dictionary');
          continue; // junk inside a dictionary: skip it, as readers do
        }
        const vt = lx.next();
        if (vt.t === '>>') return dict; // key without a value
        const v = valueFrom(lx, vt, depth + 1);
        // A null value is the same as the key being absent.
        if (v !== null) dict.set(t.v, v);
      }
    }
    case 'kw':
      if (tk.v === 'true') return true;
      if (tk.v === 'false') return false;
      if (tk.v === 'null') return null;
      throw new ParseError(`unexpected keyword ${tk.v}`);
    case 'eof':
      throw new ParseError('unexpected end of data');
    default:
      throw new ParseError(`unexpected token ${tk.t}`);
  }
}

// ---------------------------------------------------------------- serializer

const NAME_OK = new Uint8Array(256);
for (let c = 0x21; c <= 0x7e; c++) NAME_OK[c] = 1;
for (const c of '()<>[]{}/%#') NAME_OK[c.charCodeAt(0)] = 0;

export function nameToString(name) {
  let s = '/';
  for (let i = 0; i < name.length; i++) {
    const c = name.charCodeAt(i) & 0xff;
    s += NAME_OK[c] ? String.fromCharCode(c) : `#${c.toString(16).padStart(2, '0').toUpperCase()}`;
  }
  return s;
}

export function numberToString(n) {
  if (!Number.isFinite(n)) return '0';
  if (Number.isInteger(n)) return String(n);
  let s = String(n);
  if (/e/i.test(s)) s = n.toFixed(12).replace(/0+$/, '').replace(/\.$/, '');
  return s.replace(/^(-?)0\./, '$1.');
}

export function stringToSyntax(str) {
  const b = str.bytes;
  if (str.hex) {
    let s = '<';
    for (let i = 0; i < b.length; i++) s += b[i].toString(16).padStart(2, '0').toUpperCase();
    return `${s}>`;
  }
  let s = '(';
  for (let i = 0; i < b.length; i++) {
    const c = b[i];
    if (c === 0x28 || c === 0x29 || c === 0x5c) s += `\\${String.fromCharCode(c)}`;
    else if (c === 10) s += '\\n';
    else if (c === 13) s += '\\r';
    else if (c === 9) s += '\\t';
    else if (c === 8) s += '\\b';
    else if (c === 12) s += '\\f';
    else if (c < 0x20 || c === 0x7f) s += `\\${c.toString(8).padStart(3, '0')}`;
    else s += String.fromCharCode(c);
  }
  return `${s})`;
}

// Serialize a value to PDF syntax as a binary string (one char per byte).
// mapRef(ref) returns the PDFRef to write (or null to write `null`).
export function serialize(v, mapRef = (r) => r) {
  if (v === null || v === undefined) return 'null';
  if (v === true) return 'true';
  if (v === false) return 'false';
  if (typeof v === 'number') return numberToString(v);
  if (v instanceof PDFName) return nameToString(v.name);
  if (v instanceof PDFString) return stringToSyntax(v);
  if (v instanceof PDFRef) {
    const r = mapRef(v);
    return r ? `${r.num} ${r.gen} R` : 'null';
  }
  if (Array.isArray(v)) return `[${v.map((x) => serialize(x, mapRef)).join(' ')}]`;
  if (v instanceof PDFDict) {
    let s = '<<';
    for (const [k, x] of v.map) {
      if (x === null || x === undefined) continue;
      s += `${nameToString(k)} ${serialize(x, mapRef)}`;
      s += ' ';
    }
    return `${s.trimEnd()}>>`;
  }
  if (v instanceof PDFStream) throw new Error('streams must be indirect objects');
  throw new Error(`cannot serialize ${typeof v}`);
}
