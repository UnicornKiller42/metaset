// After saving: look for old metadata values anywhere in the new file's
// bytes, including inside compressed PDF streams and inside the parts of
// an Office (zip) file. Works the same in the browser and in Node.
//
//   textForms(value)                 -> every byte form a string can take
//   haystacks(bytes)                 -> the file and its decompressed parts, as binary strings
//   findValue(bytes, value, hay?)    -> the forms that were found ([] when none)
//   checkGone(bytes, values)         -> [{ value, found: [forms] }]

import { inflate } from './inflate.js';

// Bytes as a binary string (one char per byte), in chunks so large files
// don't overflow the argument limit of String.fromCharCode.
export function binary(bytes) {
  let s = '';
  for (let i = 0; i < bytes.length; i += 0x8000) {
    s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  }
  return s;
}

const hex = (s) => {
  let out = '';
  for (let i = 0; i < s.length; i++) out += s.charCodeAt(i).toString(16).padStart(2, '0');
  return out;
};

const utf8 = (value) => binary(new TextEncoder().encode(value));

function utf16be(value) {
  let s = '';
  for (let i = 0; i < value.length; i++) {
    const c = value.charCodeAt(i);
    s += String.fromCharCode(c >> 8, c & 0xff);
  }
  return s;
}

const xmlEscape = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

// Every way a string can sit in a PDF or Office file: Latin-1, UTF-8,
// UTF-16BE, each of those as hex (either case), and XML-escaped text.
// Forms shorter than 3 characters are left out: they match by chance.
export function textForms(value) {
  value = String(value);
  const out = new Set();
  const encs = [utf16be(value), utf8(value)];
  if (/^[\x00-\xff]*$/.test(value)) encs.push(value); // Latin-1 only when it fits
  for (const b of encs) {
    out.add(b);
    out.add(hex(b));
    out.add(hex(b).toUpperCase());
  }
  if (/[&<>"]/.test(value)) out.add(utf8(xmlEscape(value)));
  return [...out].filter((s) => s.length >= 3);
}

// The data of every stream in a PDF, inflated where it is Flate data.
export function pdfStreams(bytes, src = binary(bytes)) {
  const out = [];
  const re = /stream\r?\n/g;
  let m;
  while ((m = re.exec(src))) {
    if (src.slice(m.index - 3, m.index) === 'end') continue;
    const start = m.index + m[0].length;
    const end = src.indexOf('endstream', start);
    if (end < 0) break;
    try {
      out.push(binary(inflate(bytes.subarray(start, end))));
    } catch {
      // not Flate data
    }
    re.lastIndex = end + 9;
  }
  return out;
}

// The content of every entry in a zip file, read from the central
// directory; deflated entries are inflated.
export function zipEntries(bytes) {
  const out = [];
  const v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let eocd = -1;
  for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 22 - 0xffff); i--) {
    if (v.getUint32(i, true) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) return out;
  const count = v.getUint16(eocd + 10, true);
  let p = v.getUint32(eocd + 16, true);
  for (let n = 0; n < count && p + 46 <= bytes.length; n++) {
    if (v.getUint32(p, true) !== 0x02014b50) break;
    const method = v.getUint16(p + 10, true);
    const size = v.getUint32(p + 20, true);
    const nameLen = v.getUint16(p + 28, true);
    const extraLen = v.getUint16(p + 30, true);
    const commentLen = v.getUint16(p + 32, true);
    const local = v.getUint32(p + 42, true);
    p += 46 + nameLen + extraLen + commentLen;
    if (local + 30 > bytes.length || v.getUint32(local, true) !== 0x04034b50) continue;
    const start = local + 30 + v.getUint16(local + 26, true) + v.getUint16(local + 28, true);
    const data = bytes.subarray(start, Math.min(bytes.length, start + size));
    try {
      out.push(binary(method === 8 ? inflate(data) : data));
    } catch {
      // damaged entry
    }
  }
  return out;
}

const isZip = (b) => b.length >= 4 && b[0] === 0x50 && b[1] === 0x4b && b[2] === 0x03 && b[3] === 0x04;

// The file itself plus everything decompressed from it.
export function haystacks(bytes) {
  if (!(bytes instanceof Uint8Array)) bytes = new Uint8Array(bytes);
  const src = binary(bytes);
  return [src, ...(isZip(bytes) ? zipEntries(bytes) : pdfStreams(bytes, src))];
}

export function findValue(bytes, value, hay = haystacks(bytes)) {
  const hits = [];
  for (const f of textForms(value)) if (hay.some((h) => h.includes(f))) hits.push(f);
  return hits;
}

// For each old value: where it was found (an empty list means nowhere).
export function checkGone(bytes, values) {
  const hay = haystacks(bytes);
  return values.map((value) => ({ value, found: findValue(bytes, value, hay) }));
}
