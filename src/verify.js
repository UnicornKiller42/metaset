// After saving: look for old metadata values anywhere in the new file's
// bytes, including inside compressed PDF streams and inside the parts of
// an Office (zip) file. Works the same in the browser and in Node.
//
//   textForms(value)                 -> every byte form a string can take
//   haystacks(bytes)                 -> the file and its decompressed parts, as binary strings
//   eachHaystack(bytes)              -> the same, one at a time (what the searches use)
//   findValue(bytes, value, hay?)    -> the forms that were found ([] when none)
//   checkGone(bytes, values, limits?, report?) -> [{ value, found: [forms], where? }];
//                                       where: ['page' | 'text' | 'font' | 'icc'] when found only there;
//                                       report.partial: parts searched only at their start

import { inflate, InflateLimitError, sizeText } from './inflate.js';
import { PDFDOC_DIFF } from './text.js';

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

// The ways XML writers escape text: & and < always; > as &gt; or as it is;
// " as &quot; (LibreOffice, .NET), &#34; (Go's encoding/xml) or as it is;
// ' as &apos; (LibreOffice), &#39; (ExifTool, Go) or as it is.
function xmlEscapes(value) {
  const base = value.replace(/&/g, '&amp;').replace(/</g, '&lt;');
  const out = [];
  for (const gt of ['>', '&gt;']) {
    for (const q of ['"', '&quot;', '&#34;']) {
      for (const a of ["'", '&apos;', '&#39;']) out.push(base.replace(/>/g, gt).replace(/"/g, q).replace(/'/g, a));
    }
  }
  return out;
}

// PDFDocEncoding: Latin-1 except for typographic marks such as ’ and –.
const PDFDOC_BYTE = Object.fromEntries(Object.entries(PDFDOC_DIFF).map(([b, c]) => [c, Number(b)]));
function pdfDoc(value) {
  let s = '';
  for (const ch of value) {
    const c = ch.charCodeAt(0);
    const b = PDFDOC_BYTE[c] ?? (c <= 0xff && !(c in PDFDOC_DIFF) ? c : -1);
    if (b < 0 || ch.length > 1) return null;
    s += String.fromCharCode(b);
  }
  return s;
}

// The ways PDF writers put bytes in a literal string: ( ) and \ escaped as
// \( \) \\, only \ escaped (balanced parentheses may stand as they are), or
// as octal \050 \051 \134; each with the other bytes as they are, with
// control bytes escaped (\n, or octal: \000E\000r as metaset itself writes
// a kept UTF-16BE string), or with those outside printable ASCII as octal
// (Ghostscript's \376\377\000A...). Nine forms at most.
const PDF_ESC = { 0x28: ['\\(', '(', '\\050'], 0x29: ['\\)', ')', '\\051'], 0x5c: ['\\\\', '\\\\', '\\134'] };
const PDF_NAMED = { 8: '\\b', 9: '\\t', 10: '\\n', 12: '\\f', 13: '\\r' };
function pdfLiterals(b) {
  const out = [];
  for (let k = 0; k < 3; k++) {
    let plain = '';
    let low = '';
    let oct = '';
    for (let i = 0; i < b.length; i++) {
      const c = b.charCodeAt(i);
      const e = PDF_ESC[c];
      const o = `\\${c.toString(8).padStart(3, '0')}`;
      plain += e ? e[k] : b[i];
      low += e ? e[k] : PDF_NAMED[c] ?? (c < 0x20 || c === 0x7f ? o : b[i]);
      oct += e ? e[k] : c < 0x20 || c > 0x7e ? o : b[i];
    }
    out.push(plain, low, oct);
  }
  return out;
}

// Every way a string can sit in a PDF or Office file: Latin-1,
// PDFDocEncoding, UTF-8, UTF-16BE, UTF-16LE, each of those as hex (either
// case), XML-escaped text in each way writers escape it, and PDF literal
// strings with their escapes.
// Forms shorter than 3 characters are left out: they match by chance.
export function textForms(value) {
  value = String(value);
  const out = new Set();
  const encs = [utf16be(value), utf16le(value), utf8(value)];
  if (/^[\x00-\xff]*$/.test(value)) encs.push(value); // Latin-1 only when it fits
  const doc = pdfDoc(value);
  if (doc !== null && doc !== value) encs.push(doc);
  for (const b of encs) {
    out.add(b);
    out.add(hex(b));
    out.add(hex(b).toUpperCase());
  }
  // A value of one or two characters would match any entity in the file.
  if (value.length >= 3 && /[&<>"']/.test(value)) for (const x of xmlEscapes(value)) out.add(utf8(x));
  // Literal-string escapes, for the byte forms a PDF text string takes.
  // As short a value would match any escape. Plain ASCII too: as UTF-16BE
  // it has a zero byte before each character, written \000 (after it in
  // UTF-16LE, which some writers use and metaset copies as it is).
  if (value.length >= 3) {
    const lits = [utf16be(value), utf16le(value)];
    if (/^[\x00-\xff]*$/.test(value)) lits.push(value);
    if (doc !== null && doc !== value) lits.push(doc);
    for (const b of lits) for (const x of pdfLiterals(b)) out.add(x);
  }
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
  const head = (data, label, used) => {
    if (left < headSize) throw tooMuch();
    used.head = true;
    // A stored deflate block writes up to 65535 bytes at once.
    const out = inflate(data, { max: headSize + 65535, partial: true }).subarray(0, headSize);
    left -= out.length;
    (report.partial ??= []).push(label);
    return out;
  };
  return (data, declared, label, used = {}) => {
    if (declared != null && declared > maxPart) return head(data, label, used);
    const max = Math.min(maxPart, declared ?? Infinity, left);
    let out;
    try {
      out = inflate(data, { max, size: declared ?? 0, used });
    } catch (err) {
      if (!(err instanceof InflateLimitError)) throw err;
      if (max === left) throw tooMuch();
      if (max === maxPart) return head(data, label, used);
      throw err; // more than a zip entry declares: a damaged entry
    }
    left -= out.length;
    return out;
  };
}

// Where each stream's data sits in a PDF: [{ at, start, end }], `at` being
// the place of its "stream" keyword.
function pdfStreamRanges(src) {
  const out = [];
  const re = /stream\r?\n/g;
  let m;
  while ((m = re.exec(src))) {
    if (src.slice(m.index - 3, m.index) === 'end') continue;
    const start = m.index + m[0].length;
    const end = src.indexOf('endstream', start);
    if (end < 0) break;
    out.push({ at: m.index, start, end });
    re.lastIndex = end + 9;
  }
  return out;
}

// The data of each of the ranges, inflated where it is Flate data, with the range.
function* inflatedStreams(bytes, ranges, limits, report) {
  const unpack = unpacker(bytes.length, limits, report);
  for (const r of ranges) {
    let data = null;
    try {
      data = unpack(bytes.subarray(r.start, r.end), undefined, `the stream at byte ${r.start}`);
    } catch (err) {
      if (err instanceof VerifyLimitError) throw err;
      // not Flate data
    }
    if (data) yield [binary(data), r];
  }
}

// The data of every stream in a PDF, inflated where it is Flate data.
export function* eachPdfStream(bytes, src = binary(bytes), limits = {}, report = {}) {
  for (const [s] of inflatedStreams(bytes, pdfStreamRanges(src), limits, report)) yield s;
}

// What some streams of a PDF are, by the references to them: 'page' for a
// page's content (the text it shows), 'font' for an embedded font program,
// 'icc' for an ICC colour profile (an ICCBased colour space or an output
// intent's profile). A map from object number to kind. metaset writes no
// object streams, so every reference stands in the file's plain bytes.
const REF = /(\d+)\s+\d+\s+R/g;
export function pdfStreamKinds(src) {
  const kinds = new Map();
  const tag = (re, kind) => {
    for (const m of src.matchAll(re)) for (const r of m[1].matchAll(REF)) if (!kinds.has(+r[1])) kinds.set(+r[1], kind);
  };
  tag(/\/Contents\s*(\d+\s+\d+\s+R|\[[\d\sR]*\])/g, 'page');
  tag(/\/FontFile[23]?\s*(\d+\s+\d+\s+R)/g, 'font');
  tag(/\/(?:ICCBased|DestOutputProfile)\s*(\d+\s+\d+\s+R)/g, 'icc');
  return kinds;
}

// The number of the object whose stream keyword is at `at`, or null.
const OBJ_WINDOW = 4096;
function objectNumber(src, at) {
  const back = src.slice(Math.max(0, at - OBJ_WINDOW), at);
  let num = null;
  let after = -1;
  for (const m of back.matchAll(/(?<![0-9])(\d+)\s+\d+\s+obj(?![A-Za-z])/g)) {
    num = +m[1];
    after = m.index;
  }
  return num != null && back.indexOf('endobj', after) < 0 ? num : null;
}

export const pdfStreams = (bytes, src, limits) => [...eachPdfStream(bytes, src, limits)];

// The content of every entry in a zip file, read from the central
// directory; deflated entries are inflated.
export function* eachZipEntry(bytes, limits = {}, report = {}) {
  for (const e of zipParts(bytes, limits, report)) if (e.text != null) yield e.text;
}

// The same, each as { name, text, start, end, rest }: [start, end) is where
// the entry's data stands in the zip file; text is null when it cannot be
// unpacked. rest, when there is one, is the raw data that text may not hold:
// all of a deflated entry that is damaged, or what follows the end of its
// deflate stream. With read false, only the names and places, nothing unpacked.
function* zipParts(bytes, limits = {}, report = {}, read = true) {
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
    if (!read) {
      yield { name, start, end: start + data.length };
      continue;
    }
    let out = null;
    const used = {};
    try {
      // A ZIP64 entry declares 0xFFFFFFFF here: no bound but the limits.
      out = method === 8 ? unpack(data, usize === 0xffffffff ? undefined : usize, name, used) : data;
    } catch (err) {
      if (err instanceof VerifyLimitError) throw err;
      // damaged entry
    }
    const end = start + data.length;
    if (!out) {
      yield { name, text: null, start, end, rest: binary(data) };
      continue;
    }
    // A part searched only at its start (used.head) is in report.partial.
    const rest = method !== 8 || used.head || used.end >= data.length ? null : binary(data.subarray(used.end ?? 0));
    yield { name, text: binary(out), start, end, rest };
  }
}

// What a zip entry of an Office file is, by its name: the body of the
// document ('text': what the document itself says, in Word's main part,
// headers, footers, footnotes and endnotes, Excel's cells and PowerPoint's
// slides and notes, and the slide, notes and handout masters and layouts
// whose text shows on them), an embedded font ('font'), or null for anything else
// (comments, people, docProps, customXml, relationships and the like).
const OFFICE_TEXT = /^(?:word\/(?:document|header\d*|footer\d*|footnotes|endnotes)\.xml|xl\/sharedStrings\.xml|xl\/worksheets\/[^/]+\.xml|ppt\/(?:slides\/slide|notesSlides\/notesSlide|slideMasters\/slideMaster|slideLayouts\/slideLayout|notesMasters\/notesMaster|handoutMasters\/handoutMaster)\d*\.xml)$/i;
const OFFICE_FONT = /^(?:word\/fonts\/[^/]+|ppt\/fonts\/[^/]+|.+\.odttf)$/i;
const zipKind = (name) => (OFFICE_TEXT.test(name) ? 'text' : OFFICE_FONT.test(name) ? 'font' : null);

// A body part as [markup, text]: its tags (with the attribute values in
// them, such as a tracked change's author or a picture's alt text) and its
// character data, each tag replaced by '<', which the text itself never
// holds. Only the text is what the document says. null for a part in
// UTF-16, where a '<' byte can be half of a character: it stays whole.
// One pass each, with no list of pieces, as a worksheet can be very large.
function splitMarkup(s) {
  if (/^(?:\xff\xfe|\xfe\xff)|\x00/.test(s.slice(0, 64))) return null;
  return [s.replace(/(^|>)[^<]+/g, '$1'), s.replace(/<[^>]*>?/g, '<')];
}

export const zipEntries = (bytes, limits) => [...eachZipEntry(bytes, limits)];

const isZip = (b) => b.length >= 4 && b[0] === 0x50 && b[1] === 0x4b && b[2] === 0x03 && b[3] === 0x04;

// The hex digits of the file IDs in a PDF's trailer and in cross-reference
// stream dictionaries, as [start, end) ranges of src. The writer makes these
// up at random each save, so a short old value ("123", or its hex 313233)
// can turn up in them by chance; they are not left over from the original.
// A dictionary that carries an ID is searched in its first ID_WINDOW bytes.
const ID_WINDOW = 4096;
const ID_ARRAY = /\/ID\s*\[\s*<([0-9A-Fa-f\s]*)>\s*<([0-9A-Fa-f\s]*)>\s*\]/y;
export function pdfIdRanges(src) {
  const ranges = [];
  let done = 0; // scanned up to here; windows never overlap, so this stays linear
  const scan = (from, to) => {
    from = Math.max(from, done);
    to = Math.min(to, from + ID_WINDOW);
    for (let i = src.indexOf('/ID', from); i >= 0 && i < to; i = src.indexOf('/ID', i + 3)) {
      ID_ARRAY.lastIndex = i;
      const m = ID_ARRAY.exec(src);
      if (!m || ID_ARRAY.lastIndex > to) continue;
      const a = src.indexOf('<', i) + 1;
      const b = src.indexOf('<', a + m[1].length) + 1;
      ranges.push([a, a + m[1].length], [b, b + m[2].length]);
    }
    done = Math.max(done, to);
  };
  // The next place a word is found at or after `at`, remembered so a file of
  // many trailers is not searched to its end again for each.
  const finder = (word) => {
    let pos = -2;
    return (at) => {
      if (pos !== -1 && pos < at) pos = src.indexOf(word, at);
      return pos;
    };
  };
  // A trailer dictionary runs to its startxref.
  const startxref = finder('startxref');
  for (let t = src.indexOf('trailer'); t >= 0; t = src.indexOf('trailer', Math.max(t + 7, done))) {
    const end = startxref(t);
    scan(t, end < 0 ? src.length : end);
  }
  // An xref stream's dictionary: from its "obj" to its "stream".
  done = 0;
  const stream = finder('stream');
  const re = /\/Type\s*\/XRef(?![A-Za-z0-9])/g;
  let m;
  while ((m = re.exec(src))) {
    const back = src.slice(Math.max(0, m.index - ID_WINDOW), m.index);
    const obj = back.lastIndexOf('obj');
    const to = stream(m.index);
    if (obj < 0 || to < 0) continue;
    scan(m.index - back.length + obj, to);
  }
  return ranges.sort((x, y) => x[0] - y[0]);
}

// src without the ranges, as the pieces between them.
function* without(src, ranges) {
  let at = 0;
  for (const [a, b] of ranges) {
    if (a < at) continue;
    yield src.slice(at, a);
    at = b;
  }
  yield src.slice(at);
}

// The IDs the writer made up at random for a saved file (the new XMP's
// xmpMM:DocumentID and InstanceID), by the bytes it returned. A short old
// value can turn up in them by chance, as in the trailer ID; they are left
// out of the search wherever they stand, compressed streams included.
const freshIds = new WeakMap();
export const markFresh = (bytes, ids) => {
  if (ids.length) freshIds.set(bytes, ids);
};

// Each place one of the ids stands in s, as [start, end) ranges.
function idRanges(s, ids) {
  const ranges = [];
  for (const id of ids) for (let i = s.indexOf(id); i >= 0; i = s.indexOf(id, i + id.length)) ranges.push([i, i + id.length]);
  return ranges.sort((x, y) => x[0] - y[0]);
}

// The file itself plus everything decompressed from it, one at a time, so
// only one unpacked part is in memory at once, each as [text, kind]: kind is
// what pdfStreamKinds says the part is, or null. A PDF's page content, font
// and colour profile streams are cut out of the file's own bytes and given
// as parts of their own, so a value in them is not counted as anywhere else;
// so are an Office file's body and font entries (see zipKind).
// In a PDF the file IDs' hex digits are left out (see pdfIdRanges), and in
// any file the IDs the writer just made (see markFresh): the file is
// searched in the pieces around them.
// report.partial: the parts searched only at their start (see VERIFY_LIMITS).
function* eachPart(bytes, limits = {}, report = {}) {
  const ids = freshIds.get(bytes) ?? [];
  if (!(bytes instanceof Uint8Array)) bytes = new Uint8Array(bytes);
  const src = binary(bytes);
  const cut = function* (parts, kind = null) {
    for (const s of parts) for (const p of ids.length ? without(s, idRanges(s, ids)) : [s]) yield [p, kind];
  };
  if (isZip(bytes)) {
    // The tagged entries' data is left out of the file's own bytes (a
    // stored entry's data is its text), found by a pass that unpacks nothing.
    const tagged = [...zipParts(bytes, {}, {}, false)].filter((e) => zipKind(e.name));
    yield* cut(without(src, tagged.map((e) => [e.start, e.end]).sort((x, y) => x[0] - y[0])));
    // Raw bytes of a tagged entry that its text does not hold (a damaged
    // entry, bytes after its deflate stream) count as anywhere else.
    // A body part's markup counts as anywhere else, its text as 'text'.
    for (const e of zipParts(bytes, limits, report)) {
      const split = e.text != null && zipKind(e.name) === 'text' ? splitMarkup(e.text) : null;
      if (split) {
        yield* cut([split[0]]);
        yield* cut([split[1]], 'text');
      } else if (e.text != null) yield* cut([e.text], zipKind(e.name));
      if (e.rest && zipKind(e.name)) yield* cut([e.rest]);
    }
    return;
  }
  const ranges = pdfStreamRanges(src);
  const kinds = pdfStreamKinds(src);
  for (const r of ranges) r.kind = kinds.size ? kinds.get(objectNumber(src, r.at)) ?? null : null;
  const tagged = ranges.filter((r) => r.kind);
  const skip = [...pdfIdRanges(src), ...tagged.map((r) => [r.start, r.end])].sort((x, y) => x[0] - y[0]);
  yield* cut(without(src, skip));
  for (const r of tagged) yield* cut([src.slice(r.start, r.end)], r.kind);
  for (const [s, r] of inflatedStreams(bytes, ranges, limits, report)) yield* cut([s], r.kind);
}

export function* eachHaystack(bytes, limits = {}, report = {}) {
  for (const [s] of eachPart(bytes, limits, report)) yield s;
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
// When every place it was found is a page's content, an Office document's
// body text, an embedded font or a colour profile, `where` names those, in
// the order of KINDS ('page', 'text', 'font', 'icc'): the value is part of
// what the document shows, not metadata.
// Throws VerifyLimitError when the file unpacks to more than the limits.
// report.partial lists the parts that were searched only at their start.
const KINDS = ['page', 'text', 'font', 'icc'];
export function checkGone(bytes, values, limits = {}, report = {}) {
  const forms = values.map((value) => textForms(value));
  const hits = values.map(() => new Set());
  const kinds = values.map(() => new Set()); // null: found somewhere else
  for (const [h, kind] of eachPart(bytes, limits, report)) {
    forms.forEach((fs, i) => {
      // Once found somewhere else, only the forms not yet found matter.
      const every = !kinds[i].has(null);
      for (const f of fs) {
        if ((every || !hits[i].has(f)) && h.includes(f)) {
          hits[i].add(f);
          kinds[i].add(kind);
        }
      }
    });
  }
  return values.map((value, i) => {
    const found = forms[i].filter((f) => hits[i].has(f));
    if (!found.length || kinds[i].has(null)) return { value, found };
    return { value, found, where: KINDS.filter((k) => kinds[i].has(k)) };
  });
}
