// After saving: look for old metadata values anywhere in the new file's
// bytes, including inside compressed PDF streams and inside the parts of
// an Office (zip) file. Works the same in the browser and in Node.
//
//   textForms(value)                 -> every byte form a string can take
//   haystacks(bytes)                 -> the file and its decompressed parts, as binary strings
//   eachHaystack(bytes)              -> the same, one at a time (what the searches use)
//   findValue(bytes, value, hay?)    -> the forms that were found ([] when none)
//   checkGone(bytes, values, limits?, report?) -> [{ value, found: [forms] }];
//                                       report.partial: parts searched only at their start

import { inflate, InflateLimitError, sizeText } from './inflate.js';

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

// Windows writes UTF-16LE: XPAuthor and the other XP tags in EXIF, and the
// property sets of older Office files embedded as OLE objects.
function utf16le(value) {
  let s = '';
  for (let i = 0; i < value.length; i++) {
    const c = value.charCodeAt(i);
    s += String.fromCharCode(c & 0xff, c >> 8);
  }
  return s;
}

const xmlEscape = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');

// Every way a string can sit in a PDF or Office file: Latin-1, UTF-8,
// UTF-16BE, UTF-16LE, each of those as hex (either case), and XML-escaped text.
// Forms shorter than 3 characters are left out: they match by chance.
export function textForms(value) {
  value = String(value);
  const out = new Set();
  const encs = [utf16be(value), utf16le(value), utf8(value)];
  if (/^[\x00-\xff]*$/.test(value)) encs.push(value); // Latin-1 only when it fits
  for (const b of encs) {
    out.add(b);
    out.add(hex(b));
    out.add(hex(b).toUpperCase());
  }
  if (/[&<>"]/.test(value)) out.add(utf8(xmlEscape(value)));
  return [...out].filter((s) => s.length >= 3);
}

// How much the search will unpack: per stream or part, and for the whole
// file. A real file stays far below both; a crafted one (many small streams
// that each unpack to hundreds of MB) would otherwise fill the tab's memory
// and keep it busy for minutes. The total grows with the file: 128 times its
// size, at least 128 MB and at most 1 GB. Real files unpack to up to ~64
// times their size (flat screenshots and icons); a 7 MB manual with
// screenshots unpacks to 34 times, past the old 32.
// A part that unpacks to more than maxPart (a long video, say) is searched
// in its first headSize bytes only, and named in report.partial, so one big
// part does not stop the whole search. Metadata in pictures, sound and video
// files sits at their start; in Office parts it is the XML, which is small.
export const VERIFY_LIMITS = {
  maxPart: 256 * 1024 * 1024, maxTotal: 1024 * 1024 * 1024, minTotal: 128 * 1024 * 1024, perByte: 128, headSize: 1024 * 1024,
};
const totalFor = (fileSize, l) => Math.min(l.maxTotal, Math.max(l.minTotal, l.perByte * fileSize));

export class VerifyLimitError extends Error {
  constructor(message) {
    super(message);
    this.name = 'VerifyLimitError';
  }
}

function unpacker(fileSize, limits, report) {
  const l = { ...VERIFY_LIMITS, ...limits };
  const { maxPart, headSize } = l;
  const maxTotal = totalFor(fileSize, l);
  let left = maxTotal;
  const tooMuch = () => new VerifyLimitError(`The saved file unpacks to more than ${sizeText(maxTotal)}, too much to search in the browser.`);
  // The first headSize bytes of a part too big to search whole.
  const head = (data, label) => {
    if (left < headSize) throw tooMuch();
    // A stored deflate block writes up to 65535 bytes at once.
    const out = inflate(data, { max: headSize + 65535, partial: true }).subarray(0, headSize);
    left -= out.length;
    (report.partial ??= []).push(label);
    return out;
  };
  return (data, declared, label) => {
    if (declared != null && declared > maxPart) return head(data, label);
    const max = Math.min(maxPart, declared ?? Infinity, left);
    let out;
    try {
      out = inflate(data, { max, size: declared ?? 0 });
    } catch (err) {
      if (!(err instanceof InflateLimitError)) throw err;
      if (max === left) throw tooMuch();
      if (max === maxPart) return head(data, label);
      throw err; // more than a zip entry declares: a damaged entry
    }
    left -= out.length;
    return out;
  };
}

// The data of every stream in a PDF, inflated where it is Flate data.
export function* eachPdfStream(bytes, src = binary(bytes), limits = {}, report = {}) {
  const unpack = unpacker(bytes.length, limits, report);
  const re = /stream\r?\n/g;
  let m;
  while ((m = re.exec(src))) {
    if (src.slice(m.index - 3, m.index) === 'end') continue;
    const start = m.index + m[0].length;
    const end = src.indexOf('endstream', start);
    if (end < 0) break;
    let data = null;
    try {
      data = unpack(bytes.subarray(start, end), undefined, `the stream at byte ${start}`);
    } catch (err) {
      if (err instanceof VerifyLimitError) throw err;
      // not Flate data
    }
    if (data) yield binary(data);
    re.lastIndex = end + 9;
  }
}

export const pdfStreams = (bytes, src, limits) => [...eachPdfStream(bytes, src, limits)];

// The content of every entry in a zip file, read from the central
// directory; deflated entries are inflated.
export function* eachZipEntry(bytes, limits = {}, report = {}) {
  const unpack = unpacker(bytes.length, limits, report);
  const v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  let eocd = -1;
  for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 22 - 0xffff); i--) {
    if (v.getUint32(i, true) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) return;
  let count = v.getUint16(eocd + 10, true);
  let p = v.getUint32(eocd + 16, true);
  // ZIP64 (65,535 entries or more, as metaset writes then too): the count and
  // the central directory's offset are in the ZIP64 end record.
  if (eocd >= 20 && v.getUint32(eocd - 20, true) === 0x07064b50) {
    const z = Number(v.getBigUint64(eocd - 12, true));
    if (z + 56 <= bytes.length && v.getUint32(z, true) === 0x06064b50) {
      count = Number(v.getBigUint64(z + 32, true));
      p = Number(v.getBigUint64(z + 48, true));
    }
  }
  for (let n = 0; n < count && p + 46 <= bytes.length; n++) {
    if (v.getUint32(p, true) !== 0x02014b50) break;
    const method = v.getUint16(p + 10, true);
    let size = v.getUint32(p + 20, true);
    let usize = v.getUint32(p + 24, true);
    const nameLen = v.getUint16(p + 28, true);
    const extraLen = v.getUint16(p + 30, true);
    const commentLen = v.getUint16(p + 32, true);
    const name = new TextDecoder().decode(bytes.subarray(p + 46, p + 46 + nameLen));
    let local = v.getUint32(p + 42, true);
    // The ZIP64 extra field holds, in this order, each of these that is 0xFFFFFFFF above.
    for (let x = p + 46 + nameLen, xEnd = Math.min(bytes.length, x + extraLen); x + 4 <= xEnd;) {
      const id = v.getUint16(x, true);
      const len = v.getUint16(x + 2, true);
      if (id === 0x0001) {
        let q = x + 4;
        const big = () => {
          if (q + 8 > Math.min(xEnd, x + 4 + len)) return null;
          const n64 = Number(v.getBigUint64(q, true));
          q += 8;
          return n64;
        };
        if (usize === 0xffffffff) usize = big() ?? usize;
        if (size === 0xffffffff) size = big() ?? size;
        if (local === 0xffffffff) local = big() ?? local;
        break;
      }
      x += 4 + len;
    }
    p += 46 + nameLen + extraLen + commentLen;
    if (local + 30 > bytes.length || v.getUint32(local, true) !== 0x04034b50) continue;
    const start = local + 30 + v.getUint16(local + 26, true) + v.getUint16(local + 28, true);
    const data = bytes.subarray(start, Math.min(bytes.length, start + size));
    let out = null;
    try {
      // A ZIP64 entry declares 0xFFFFFFFF here: no bound but the limits.
      out = method === 8 ? unpack(data, usize === 0xffffffff ? undefined : usize, name) : data;
    } catch (err) {
      if (err instanceof VerifyLimitError) throw err;
      // damaged entry
    }
    if (out) yield binary(out);
  }
}

export const zipEntries = (bytes, limits) => [...eachZipEntry(bytes, limits)];

const isZip = (b) => b.length >= 4 && b[0] === 0x50 && b[1] === 0x4b && b[2] === 0x03 && b[3] === 0x04;

// The file itself plus everything decompressed from it, one at a time, so
// only one unpacked part is in memory at once.
// report.partial: the parts searched only at their start (see VERIFY_LIMITS).
export function* eachHaystack(bytes, limits = {}, report = {}) {
  if (!(bytes instanceof Uint8Array)) bytes = new Uint8Array(bytes);
  const src = binary(bytes);
  yield src;
  yield* isZip(bytes) ? eachZipEntry(bytes, limits, report) : eachPdfStream(bytes, src, limits, report);
}

export const haystacks = (bytes, limits) => [...eachHaystack(bytes, limits)];

export function findValue(bytes, value, hay = eachHaystack(bytes)) {
  const forms = textForms(value);
  const hits = new Set();
  for (const h of hay) {
    for (const f of forms) if (!hits.has(f) && h.includes(f)) hits.add(f);
    if (hits.size === forms.length) break;
  }
  return forms.filter((f) => hits.has(f));
}

// For each old value: where it was found (an empty list means nowhere).
// Throws VerifyLimitError when the file unpacks to more than the limits.
// report.partial lists the parts that were searched only at their start.
export function checkGone(bytes, values, limits = {}, report = {}) {
  const forms = values.map((value) => textForms(value));
  const hits = values.map(() => new Set());
  for (const h of eachHaystack(bytes, limits, report)) {
    forms.forEach((fs, i) => {
      for (const f of fs) if (!hits[i].has(f) && h.includes(f)) hits[i].add(f);
    });
  }
  return values.map((value, i) => ({ value, found: forms[i].filter((f) => hits[i].has(f)) }));
}
