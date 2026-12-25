// metaset PDF core: read a PDF's metadata, and write a fresh copy of the
// file with new metadata.
//
//   readMetadata(bytes)            -> { info, raw, xmp, xmpFields, xmpOnly, encrypted, signed, pdfVersion, pageCount, revisions, older, repaired, cutOff, warnings }
//
// info holds the Info dictionary's values, and the standard ones only the
// XMP packet holds (their keys in xmpOnly); a save keeps those in both.
//
// warnings: [{ type, message, names, count }] for what else in the file can
// name people (comment authors, attachments...), see pdf-warnings.js.
//   writeMetadata(bytes, changes)  -> Uint8Array
//
// The writer never appends an incremental update. It writes a new file
// holding only the objects reachable from the new trailer, so earlier
// revisions, the old Info dictionary and the old XMP packet are not in it.
// A rewrite breaks any digital signature, so the copy leaves signatures out:
// the signer's name, place, reason, contact, time and certificate go with
// them (the signature field stays, unsigned).

import { PDFDocument, PDFError, PDFLimitError, isLimitError } from './document.js';
import {
  PDFDict, PDFName, PDFRef, PDFStream, PDFString, binaryToBytes, bytesToBinary, isName, nameToString, numberToString, serialize,
} from './objects.js';
import { DATE_STYLES, decodeText, encodeText, isOddPdfDate, parsePdfDate, partsToIso, partsToPdf, toDateParts } from './text.js';
import { buildXmp, decodeXmpBytes, parseXmp, uuid } from './xmp.js';
import { markFresh } from './verify.js';
import { FILESPEC_KEYS, MARKUP, PATH_ACTIONS, cleanInline, imagePayload, isLocalPdfPath, pageDicts, pdfWarnings, shortWinArgs, unquote, xfaXmp } from './pdf-warnings.js';
import { isLocalTarget, shortTarget } from './local-paths.js';
import { stripImageData } from './image-meta.js';

export { PDFError };
export { DATE_STYLES, decodeText, encodeText, parsePdfDate, pdfDateToIso, partsToIso, partsToPdf, toDateParts } from './text.js';
export { parseXmp, buildXmp } from './xmp.js';

export class EncryptedPDFError extends PDFError {
  constructor() {
    super('This PDF is encrypted. metaset cannot rewrite encrypted files; remove the password protection first (for example by printing to a new PDF), then try again.');
    this.name = 'EncryptedPDFError';
    this.code = 'ENCRYPTED';
  }
}

export const STANDARD_KEYS = ['Title', 'Author', 'Subject', 'Keywords', 'Creator', 'Producer', 'CreationDate', 'ModDate', 'Trapped'];
export const DATE_KEYS = new Set(['CreationDate', 'ModDate']);

// A reference that already carries its number in the new file.
class NewRef extends PDFRef {}

const toBytes = (b) => (b instanceof Uint8Array ? b : new Uint8Array(b));

// ---------------------------------------------------------------- reading

function infoDict(doc) {
  const info = doc.resolve(doc.trailer.get('Info'));
  return info instanceof PDFDict ? info : null;
}

// An Info key as readMetadata shows it. A PDF name is a run of bytes (one
// char per byte here), which PDF 1.7 says to read as UTF-8: LibreOffice
// writes a property named Prüfer as /Pr#C3#BCfer. A name that isn't UTF-8
// is shown byte for byte. A byte order mark stays: without it, a key
// /#EF#BB#BFTitle would show as Title.
const UTF8 = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });
function keyText(name) {
  if (!/[\x80-\xff]/.test(name)) return name;
  try {
    return UTF8.decode(binaryToBytes(name));
  } catch {
    return name;
  }
}

// An Info value as a string: text strings decoded, names without the
// slash, numbers and booleans as written. null for anything else.
function infoValueText(doc, v) {
  v = doc.resolve(v);
  if (v instanceof PDFString) return decodeText(v.bytes);
  if (v instanceof PDFName) return v.name;
  if (typeof v === 'number' || typeof v === 'boolean') return String(v);
  return null;
}

// Earlier object streams olderInfo reads at most, and the most they may
// unpack to in all.
const OLDER_OBJSTMS = 32;
const OLDER_OBJSTM_BYTES = 32 * 1024 * 1024;
// The most earlier revisions' XMP packets may unpack to in all.
const OLDER_XMP_BYTES = 32 * 1024 * 1024;
// The most values olderInfo reads from earlier Info dictionaries in all.
const OLDER_INFO_VALUES = 100000;
// Struct properties of earlier XMP packets whose people, tools and paths
// olderInfo reports, each under the property's name: a placed file's own
// packet (Pantry), the file a copy came from (DerivedFrom), the files placed
// in it (Ingredients, and Manifest as Illustrator and InDesign list them),
// the programs that saved it (History). Their IDs, dates and fixed words are
// left out, and each packet gives at most OLDER_STRUCT_VALUES of a
// property's values.
const OLDER_STRUCTS = ['xmpMM:Pantry', 'xmpMM:DerivedFrom', 'xmpMM:Ingredients', 'xmpMM:Manifest', 'xmpMM:History'];
const OLDER_STRUCT_FIELD = /(?:^|[:#/])(?:creator|CreatorTool|Producer|title|softwareAgent|filePath)$/;
const OLDER_STRUCT_VALUES = 100;

// Info values that only an earlier revision still holds: an incremental
// update replaced them, but the old bytes are still in the file and any
// PDF tool can read them. The earlier revisions' XMP packets count too: a
// file without Info (PDF 2.0) changes its title or author there alone.
// [{ key, raw, value, revision }], oldest last; revision 1 is the one just
// before the current one. An XMP value has its Info key (dc:creator is
// Author) and its raw text as XMP writes it; each of several authors is one
// entry. A value in one of the OLDER_STRUCTS is keyed by that property, and
// counts as seen when the current packet's property holds it.
function olderInfo(doc, current, currentXmp = {}) {
  const out = [];
  const sections = doc.sections ?? [];
  // A value as it is compared: dates as written, except that the two ways of
  // writing UTC (Z and +00:00) are the same. Other zones stay apart even when
  // they name the same moment: the zone says where the author was.
  const norm = (key, text) => {
    const parts = DATE_KEYS.has(key) ? parsePdfDate(text) ?? toDateParts(text) : null;
    if (!parts) return text;
    return partsToIso(parts.tz && /^[+-]00:00$/.test(parts.tz) ? { ...parts, tz: 'Z' } : parts);
  };
  // Several authors are one value in Info ("A; B") and one each in XMP: each
  // name counts as seen on its own.
  const names = (key, text) => (key === 'Author' ? text.split('; ').map((n) => n.trim()).filter(Boolean) : []);
  const seen = new Set();
  const see = (key, text) => {
    seen.add(`${key}\n${norm(key, text)}`);
    for (const name of names(key, text)) seen.add(`${key}\n${name}`);
  };
  for (const [key, text] of Object.entries(current)) see(key, text);
  for (const key of OLDER_STRUCTS) for (const text of [currentXmp[key] ?? []].flat()) if (typeof text === 'string') see(key, text.trim());
  const add = (key, text, revision) => {
    if (text == null || text === '') return;
    const parts = DATE_KEYS.has(key) ? parsePdfDate(text) ?? toDateParts(text) : null;
    const value = parts ? partsToIso(parts) : text;
    const n = names(key, text);
    if (seen.has(`${key}\n${norm(key, text)}`) || (n.length && n.every((name) => seen.has(`${key}\n${name}`)))) return;
    see(key, text);
    out.push({ key, raw: text, value, revision });
  };
  // The xref entry revision i used for object num: the newest at or before it.
  // The sections that list each object, newest first, are indexed once: a
  // look through every section for every object took minutes on a file with
  // a thousand updates.
  let listedIn = null; // num -> [section index], ascending
  const entryAsOf = (i, num) => {
    if (!listedIn) {
      listedIn = new Map();
      sections.forEach((s, k) => {
        for (const n of s.entries.keys()) {
          if (!listedIn.has(n)) listedIn.set(n, []);
          listedIn.get(n).push(k);
        }
      });
    }
    const ks = listedIn.get(num);
    if (!ks) return null;
    let lo = 0;
    let hi = ks.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (ks[mid] < i) lo = mid + 1;
      else hi = mid;
    }
    return lo < ks.length ? sections[ks[lo]].entries.get(num) : null;
  };
  // Two entries for the same bytes: the same entry, or the same offset (a
  // writer that lists every object again in each update).
  const sameEntry = (a, b) => a === b || (a?.type === 'n' && b?.type === 'n' && a.offset === b.offset);
  // Objects read at an offset, by offset: each is read once, however many
  // revisions share it (an Info dictionary no update touched).
  const atOffset = new Map(); // offset -> { num, value } | null
  const parsedAt = (offset) => {
    if (!atOffset.has(offset)) {
      let o = null;
      try {
        o = doc.parseIndirectAt(offset);
      } catch (err) {
        if (isLimitError(err)) throw err; // otherwise broken: not read again
      }
      atOffset.set(offset, o ? { num: o.num, value: o.value } : null);
    }
    return atOffset.get(offset);
  };
  // Object num at offset: { num, value } or null. An offset a few bytes off
  // (into the number, or onto the end of the object before) is common, and
  // readers fix it up: the nearest `num g obj` within NEAR bytes counts. An
  // offset where some other object starts, further off, holds nothing for it.
  // Only a header where one can stand counts: after the end of the object
  // before (endobj, or endstream when that is missing), after a comment line
  // (the file's header, %%EOF before an update), or at the start of the file.
  // The same text inside a string or a stream's data is not an object.
  const NEAR = 64;
  // What comes before is read backwards, at most BACK bytes: any run of white
  // space (blank lines, NUL padding) and comments, which may stand after
  // endobj on its line or be indented. endobj may follow a delimiter
  // (`>>endobj`); endstream may follow the data with no EOL before it.
  const BACK = 1 << 16;
  const LINE = 1024;
  const src = doc.src;
  const ws = (c) => c === 0 || c === 9 || c === 10 || c === 12 || c === 13 || c === 32;
  const eol = (c) => c === 10 || c === 13;
  const starts = new Map(); // offset -> boolean
  // The file's header, which may follow up to 1 KB of other bytes, as the
  // reader finds it.
  const head = src.slice(0, 1024).search(/%PDF-\d+\.\d+/);
  const canStartAt = (at) => {
    if (starts.has(at)) return starts.get(at);
    const lo = Math.max(0, at - BACK);
    let ok = false;
    let pos = at;
    let newLine = false; // an EOL lies between pos and the header
    for (;;) {
      while (pos > lo && ws(src.charCodeAt(pos - 1))) if (eol(src.charCodeAt(--pos))) newLine = true;
      if (pos === 0) { ok = true; break; }
      if (pos === lo) break;
      if (/(?:^|[\0\t\n\f\r )>\]}])endobj$|endstream$/.test(src.slice(Math.max(0, pos - 10), pos))) { ok = true; break; }
      // A comment runs to the end of its line: the header must start a new one.
      // A line longer than LINE is not looked through for one.
      const top = Math.max(lo, pos - LINE);
      let ls = pos;
      while (ls > top && !eol(src.charCodeAt(ls - 1))) ls--;
      if (ls === top && ls > 0 && !eol(src.charCodeAt(ls - 1))) break;
      const line = src.slice(ls, pos);
      const c = line.indexOf('%');
      if (c < 0 || !newLine) break;
      pos = ls + c;
      newLine = false;
      // The file's header and %%EOF end what came before as endobj does:
      // the first object of the file or of an update follows them.
      if (pos === head || src.startsWith('%%EOF', pos)) { ok = true; break; }
    }
    starts.set(at, ok);
    return ok;
  };
  // Any `n g obj` header; the number is compared after. One pattern for
  // all: a new one built for each number was compiled on its first use,
  // about 150 us each, which made thousands of such offsets take seconds.
  const HEADER = /(?<![0-9])(\d+)[\0\t\n\f\r ]+\d{1,5}[\0\t\n\f\r ]+obj(?![A-Za-z])/g;
  const nearby = new Map(); // `${offset} ${num}` -> { num, value } | null
  const objectAt = (offset, num) => {
    const o = parsedAt(offset);
    if (o?.num === num) return o;
    const key = `${offset} ${num}`;
    if (!nearby.has(key)) {
      const from = Math.max(0, offset - NEAR);
      const text = doc.src.slice(from, offset + NEAR + 32);
      let best = null;
      for (const m of text.matchAll(HEADER)) {
        if (+m[1] !== num) continue;
        const at = from + m.index;
        if (Math.abs(at - offset) <= NEAR && canStartAt(at) && (best == null || Math.abs(at - offset) < Math.abs(best - offset))) best = at;
      }
      const p = best == null ? null : parsedAt(best);
      nearby.set(key, p?.num === num ? p : null);
    }
    return nearby.get(key);
  };
  // An object stream's objects by number, the first of each, built once: a
  // member whose entry gives the wrong index is otherwise looked for through
  // the whole stream, for each of thousands of values.
  const byNum = new WeakMap(); // objs -> Map(num -> { num, value })
  const memberOf = (objs, idx, num) => {
    if (objs[idx]?.num === num) return objs[idx];
    if (!byNum.has(objs)) {
      const m = new Map();
      for (const x of objs) if (!m.has(x.num)) m.set(x.num, x);
      byNum.set(objs, m);
    }
    return byNum.get(objs).get(num) ?? null;
  };
  // Object ref as revision i saw it: the newest entry at or before it.
  const asOf = (i, ref) => {
    if (!(ref instanceof PDFRef)) return null;
    const entry = entryAsOf(i, ref.num);
    if (!entry || entry.type === 'f') return null;
    try {
      if (entry.type === 'n') return objectAt(entry.offset, ref.num)?.value ?? null;
      // In an object stream: that stream as revision i saw it.
      return memberOf(objectStreamAsOf(i, entry.stm), entry.idx, ref.num)?.value ?? null;
    } catch (err) {
      if (isLimitError(err)) throw err;
      return null;
    }
  };
  // A value as revision i saw it: references followed through the objects
  // that revision held, not the current ones. A string an update replaced on
  // its own, under the same Info dictionary, is an older value too.
  const valueAsOf = (i, v) => {
    for (let depth = 0; v instanceof PDFRef && depth < 32; depth++) v = asOf(i, v);
    return v instanceof PDFRef ? null : v;
  };
  // Object stream num as revision i saw it: [{ num, value }]. One the reader
  // has already unpacked for the current objects is taken from it. Any other
  // (replaced by a later revision, or no longer used by any current object)
  // is read from its bytes here, at most OLDER_OBJSTMS of them and
  // OLDER_OBJSTM_BYTES unpacked in all. One past either limit, or broken,
  // holds nothing.
  const olderStms = new Map(); // offset -> objects
  let stmBytesLeft = OLDER_OBJSTM_BYTES;
  const objectStreamAsOf = (i, num) => {
    const entry = entryAsOf(i, num);
    if (!entry || entry.type !== 'n') return [];
    // The same entry, or one at the same offset (a writer that lists every
    // object again in each update): the stream the reader already unpacked.
    if (sameEntry(entry, doc.xref.get(num)) && doc.objStms.has(num)) return doc.objectStream(num);
    if (olderStms.has(entry.offset)) return olderStms.get(entry.offset);
    let objs = [];
    if (olderStms.size < OLDER_OBJSTMS && stmBytesLeft > 0) {
      // What it unpacked counts even when a later filter failed.
      const tally = { bytes: 0 };
      try {
        const stm = objectAt(entry.offset, num);
        if (stm?.num === num && stm.value instanceof PDFStream && isName(stm.value.dict.get('Type'), 'ObjStm')) {
          const data = doc.decodeStream(stm.value, { max: Math.min(stmBytesLeft, doc.maxInflate), tally });
          stmBytesLeft -= Math.max(1, tally.bytes);
          tally.bytes = 0;
          objs = doc.objectsIn(stm.value.dict, data);
        }
      } catch (err) {
        // Past the allowance: no older object stream is read after this one.
        if (err instanceof PDFLimitError) stmBytesLeft = 0;
        else if (isLimitError(err)) throw err;
        else stmBytesLeft -= tally.bytes;
      }
    }
    olderStms.set(entry.offset, objs);
    return objs;
  };
  const currentCatalog = doc.catalog;
  const currentMetaRef = currentCatalog instanceof PDFDict ? currentCatalog.get('Metadata') : null;
  // Earlier XMP packets share one allowance, as earlier object streams do:
  // OLDER_XMP_BYTES unpacked in all. A packet past it, and any after, is skipped.
  let xmpBytesLeft = OLDER_XMP_BYTES;
  // Packets already read: one that several earlier revisions share is read,
  // and counted against the allowance, once.
  const packetsRead = new Set();
  // Info dictionaries already read whose values are all direct: one that
  // several revisions share says the same in each, and is read once.
  const directDictsRead = new Set();
  let infoValuesLeft = OLDER_INFO_VALUES;
  for (let i = 1; i < sections.length; i++) {
    const trailer = (k) => sections[i].trailer.get(k) ?? sections[0].trailer.get(k);
    const dict = valueAsOf(i, trailer('Info'));
    if (dict instanceof PDFDict && !directDictsRead.has(dict)) {
      let direct = true;
      for (const key of dict.keys()) {
        if (infoValuesLeft-- <= 0) break;
        const v = dict.get(key);
        if (v instanceof PDFRef) direct = false;
        add(keyText(key), infoValueText(doc, valueAsOf(i, v)), i);
      }
      if (direct) directDictsRead.add(dict);
    }
    const catalog = valueAsOf(i, trailer('Root'));
    const metaRef = catalog instanceof PDFDict ? catalog.get('Metadata') : null;
    // The packet the current catalog points at, unchanged since: not an older one.
    if (metaRef instanceof PDFRef && metaRef.num === currentMetaRef?.num && sameEntry(entryAsOf(i, metaRef.num), entryAsOf(0, metaRef.num))) continue;
    const meta = catalog instanceof PDFDict ? valueAsOf(i, metaRef) : null;
    if (!(meta instanceof PDFStream) || xmpBytesLeft <= 0 || packetsRead.has(meta)) continue;
    packetsRead.add(meta);
    let fields;
    const named = {};
    // What it unpacked counts even when a later filter failed.
    const tally = { bytes: 0 };
    try {
      const data = doc.decodeStream(meta, { max: Math.min(xmpBytesLeft, doc.maxInflate), tally });
      xmpBytesLeft -= Math.max(1, tally.bytes);
      tally.bytes = 0;
      fields = parseXmp(decodeXmpBytes(data), named);
    } catch (err) {
      // Past the allowance: no older packet is read after this one.
      if (err instanceof PDFLimitError) xmpBytesLeft = 0;
      else if (isLimitError(err)) throw err;
      else xmpBytesLeft -= tally.bytes;
      continue;
    }
    for (const [key, q] of Object.entries(XMP_FOR_INFO)) {
      for (let v of [fields[q]].flat()) {
        v = typeof v === 'string' ? v.trim() : '';
        if (v && (!DATE_KEYS.has(key) || toDateParts(v))) add(key, v, i);
      }
    }
    for (const key of OLDER_STRUCTS) {
      const vals = (named[key] ?? []).filter(([f, v]) => OLDER_STRUCT_FIELD.test(f) || isLocalTarget(v.trim())).map(([, v]) => v.trim());
      for (const v of [...new Set(vals)].slice(0, OLDER_STRUCT_VALUES)) add(key, v, i);
    }
  }
  return out;
}

function readXmpText(doc) {
  const cat = doc.catalog;
  const m = cat instanceof PDFDict ? doc.resolve(cat.get('Metadata')) : null;
  if (!(m instanceof PDFStream)) return null;
  try {
    return decodeXmpBytes(doc.decodeStream(m));
  } catch (err) {
    if (isLimitError(err)) throw err;
    return null;
  }
}

// Where the XMP packet keeps each standard Info value. A file can hold a value
// in XMP alone: PDF 2.0 deprecates the Info dictionary, and some tools update
// only one of the two.
const XMP_FOR_INFO = {
  Title: 'dc:title', Author: 'dc:creator', Subject: 'dc:description', Keywords: 'pdf:Keywords',
  Creator: 'xmp:CreatorTool', Producer: 'pdf:Producer', CreationDate: 'xmp:CreateDate', ModDate: 'xmp:ModifyDate',
};

// The standard values only the XMP fields hold (has(key): Info has it), as
// { key: text }; several dc:creator names are joined with "; ", as Acrobat
// shows them. Dates stay as XMP writes them (ISO 8601); unreadable ones are left out.
function xmpOnlyValues(fields, has) {
  const out = {};
  for (const [key, q] of Object.entries(XMP_FOR_INFO)) {
    if (has(key)) continue;
    let v = fields[q];
    if (Array.isArray(v)) v = v.map((x) => x.trim()).filter(Boolean).join('; ');
    if (typeof v !== 'string' || !v.trim()) continue;
    if (DATE_KEYS.has(key) && !toDateParts(v.trim())) continue;
    out[key] = DATE_KEYS.has(key) ? v.trim() : v;
  }
  return out;
}

function pdfVersionOf(doc) {
  let v = doc.headerVersion;
  const cat = doc.catalog;
  const cv = cat instanceof PDFDict ? doc.resolve(cat.get('Version')) : null;
  if (cv instanceof PDFName && /^\d+\.\d+$/.test(cv.name) && (!v || +cv.name > +v)) v = cv.name;
  return v;
}

// A signature that saving would break: a signature field with a value
// (/V), or document permissions (/Perms: DocMDP, UR3) in the catalog.
function isSigned(doc) {
  const cat = doc.catalog;
  if (!(cat instanceof PDFDict)) return false;
  const perms = doc.resolve(cat.get('Perms'));
  if (perms instanceof PDFDict && perms.keys().length) return true;
  const form = doc.resolve(cat.get('AcroForm'));
  if (!(form instanceof PDFDict)) return false;
  const seen = new Set();
  const visit = (fields, inheritedFT, depth) => {
    if (!Array.isArray(fields) || depth > 32) return false;
    for (const ref of fields) {
      if (ref instanceof PDFRef) {
        if (seen.has(ref.key)) continue;
        seen.add(ref.key);
      }
      const f = doc.resolve(ref);
      if (!(f instanceof PDFDict)) continue;
      const ft = f.nameOf('FT') ?? inheritedFT;
      if (ft === 'Sig' && doc.resolve(f.get('V')) instanceof PDFDict) return true;
      if (visit(doc.resolve(f.get('Kids')), ft, depth + 1)) return true;
    }
    return false;
  };
  try {
    return visit(doc.resolve(form.get('Fields')), undefined, 0);
  } catch (err) {
    if (isLimitError(err)) throw err;
    return false;
  }
}

function pageCountOf(doc) {
  const cat = doc.catalog;
  const pages = cat instanceof PDFDict ? doc.resolve(cat.get('Pages')) : null;
  const n = pages instanceof PDFDict ? doc.resolve(pages.get('Count')) : null;
  // A count that is no whole number of pages (1e+21, -3, 2.5) is not shown.
  return Number.isSafeInteger(n) && n >= 0 ? n : null;
}

// A file cut off before its end, as after a download that did not finish:
// its table had to be rebuilt, no %%EOF follows its last object, and
// something the document uses is not there (or ends mid-object). A copy of
// it would lose those parts without a word. Only a %%EOF after the last
// object counts, wherever padding puts it: a linearized file has one near
// its start, and a complete file may point at objects it never had.
function isCutOff(doc) {
  if (!doc.repaired) return false;
  let lastObj = -1;
  for (const h of doc.headers().values()) lastObj = Math.max(lastObj, h.offset);
  if (doc.src.lastIndexOf('%%EOF') > lastObj) return false;
  const seen = new Set();
  const todo = [doc.trailer?.get('Root')];
  while (todo.length) {
    const v = todo.pop();
    if (v instanceof PDFRef) {
      if (seen.has(v.num)) continue;
      seen.add(v.num);
      const target = doc.getObject(v.num, v.gen);
      if (target === null || target === undefined) return true;
      todo.push(target);
    } else if (Array.isArray(v)) todo.push(...v);
    else if (v instanceof PDFDict) todo.push(...v.map.values());
    else if (v instanceof PDFStream) todo.push(v.dict);
  }
  return false;
}

export function readMetadata(bytes) {
  const doc = new PDFDocument(toBytes(bytes));
  return readFromDocument(doc);
}

function readFromDocument(doc) {
  const encrypted = doc.encrypted;
  const info = {};
  const raw = {};
  if (!encrypted) {
    const dict = infoDict(doc);
    for (const key of dict ? dict.keys() : []) {
      const text = infoValueText(doc, dict.get(key));
      if (text == null) continue;
      const shown = keyText(key);
      raw[shown] = text;
      const parts = DATE_KEYS.has(key) ? parsePdfDate(text) : null;
      info[shown] = parts ? partsToIso(parts) : text;
    }
  }
  const xmp = encrypted ? null : readXmpText(doc);
  const xmpFields = xmp ? parseXmp(xmp) : {};
  // Values only XMP holds are the file's values too: readers show them.
  const xmpOnly = Object.entries(xmpOnlyValues(xmpFields, (key) => key in raw));
  for (const [key, v] of xmpOnly) {
    raw[key] = v;
    info[key] = DATE_KEYS.has(key) ? partsToIso(toDateParts(v)) : v;
  }
  let signed = false;
  let pageCount = null;
  let warnings = [];
  let cutOff = false;
  try {
    signed = isSigned(doc);
    pageCount = pageCountOf(doc);
    cutOff = !encrypted && isCutOff(doc);
  } catch (err) {
    if (isLimitError(err)) throw err;
    // encrypted or damaged: leave the defaults
  }
  if (!encrypted) {
    try {
      warnings = pdfWarnings(doc);
    } catch (err) {
      if (isLimitError(err)) throw err;
      // damaged: report nothing rather than fail to open the file
    }
  }
  return {
    info,
    raw,
    xmp,
    xmpFields,
    xmpOnly: xmpOnly.map(([key]) => key),
    encrypted,
    signed,
    pdfVersion: pdfVersionOf(doc),
    pageCount,
    revisions: doc.revisions,
    older: encrypted ? [] : olderInfo(doc, raw, xmpFields),
    repaired: doc.repaired,
    cutOff,
    warnings,
  };
}

// ---------------------------------------------------------------- writing

// The Info value to write for key, from what the caller passed.
function encodeInfoValue(key, v, dateStyle = 'standard') {
  if (DATE_KEYS.has(key)) {
    const parts = toDateParts(v);
    if (!parts) throw new TypeError(`${key}: not a date: ${v}`);
    return new PDFString(binaryToBytes(partsToPdf(parts, dateStyle)), false);
  }
  if (key === 'Trapped' && /^(True|False|Unknown)$/.test(String(v))) return new PDFName(String(v));
  if (typeof v === 'boolean' || typeof v === 'number') v = String(v);
  if (typeof v !== 'string') throw new TypeError(`${key}: expected a string`);
  return encodeText(v);
}

// xmpMM:DocumentID and InstanceID as each app writes them.
function xmpIdsFor(style) {
  if (style === 'none') return {};
  if (style === 'word') {
    const id = `uuid:${uuid().toUpperCase()}`;
    return { documentId: id, instanceId: id };
  }
  return { documentId: `uuid:${uuid()}`, instanceId: `uuid:${uuid()}` };
}

// A value laid out as macOS Quartz PDFContext writes it: "<< /Key value >>"
// and "[ a b ]" with spaces around every token, but a newline instead of the
// space once the line is 73 bytes or longer (seen in system PDFs from Mac OS X
// 10.8 to macOS 26; 10.3/10.4 wrapped earlier). A reference ("8 0 R") is one
// token, a rectangle is one compact token ("/MediaBox [0 0 612 792]"), reals
// keep their leading zero ("0.5"); { raw } is written as is.
const QUARTZ_RECTS = new Set(['MediaBox', 'CropBox', 'BleedBox', 'TrimBox', 'ArtBox', 'Rect', 'FontBBox', 'BBox']);
const quartzNumber = (n) => numberToString(n).replace(/^(-?)\./, (_, sign) => `${sign}0.`);
// Quartz's key order for these dictionaries, as every fresh Quartz file on
// this Mac has it (macOS 10.15 to 26.6.1); keys not listed follow in the
// source's order. Fonts only for the TrueType and Type1 fonts seen there.
const QUARTZ_KEYS = {
  Page: ['Type', 'Parent', 'Resources', 'Contents', 'MediaBox', 'Annots'],
  Pages: ['Type', 'Parent', 'MediaBox', 'Count', 'Kids'],
  Catalog: ['Type', 'Pages', 'Version', 'MarkInfo', 'StructTreeRoot'],
  Resources: ['ProcSet', 'ColorSpace', 'ExtGState', 'Font'],
  Font: ['Type', 'Subtype', 'BaseFont', 'FontDescriptor', 'Encoding', 'ToUnicode', 'FirstChar', 'LastChar', 'Widths'],
};
function quartzKind(d) {
  const type = d.nameOf('Type');
  if (type === 'Font') return ['TrueType', 'Type1'].includes(d.nameOf('Subtype')) ? 'Font' : null;
  return type === 'Page' || type === 'Pages' || type === 'Catalog' ? type : null;
}
function quartzEntries(d, kind = quartzKind(d)) {
  const keys = QUARTZ_KEYS[kind];
  if (!keys) return [...d.map];
  return [...keys.filter((k) => d.map.has(k)).map((k) => [k, d.map.get(k)]), ...[...d.map].filter(([k]) => !keys.includes(k))];
}

// kind: 'Resources' for an indirect Resources dictionary (others are found
// from their /Type).
function serializeQuartz(v, mapRef, kind) {
  const tokens = [];
  const walk = (x, as) => {
    if (x instanceof PDFDict) {
      tokens.push('<<');
      const k0 = as ?? quartzKind(x);
      for (const [k, y] of quartzEntries(x, k0)) {
        if (y === null || y === undefined) continue;
        tokens.push(nameToString(k));
        if (QUARTZ_RECTS.has(k) && Array.isArray(y) && y.length === 4 && y.every((n) => typeof n === 'number')) {
          tokens.push(`[${y.map(quartzNumber).join(' ')}]`);
        } else walk(y, k === 'Resources' && (k0 === 'Page' || k0 === 'Pages') ? 'Resources' : undefined);
      }
      tokens.push('>>');
    } else if (typeof x === 'number') tokens.push(quartzNumber(x));
    else if (Array.isArray(x)) {
      tokens.push('[');
      x.forEach((y) => walk(y));
      tokens.push(']');
    } else tokens.push(typeof x?.raw === 'string' ? x.raw : serialize(x, mapRef));
  };
  walk(v, kind);
  let out = tokens[0];
  let col = out.length;
  for (const t of tokens.slice(1)) {
    const sep = col >= 73 ? '\n' : ' ';
    out += sep + t;
    col = sep === '\n' ? t.length : col + 1 + t.length;
  }
  return out;
}

// Object numbers and write order as Quartz PDFContext has them in the fresh
// system files (one page and many): the first Page is 1 and Pages 2; each
// page numbers itself, its content stream(s), its Resources and what those
// name directly (fonts too), and is written as content, Page, Resources and
// the page's other objects. Then the rest reachable from the catalog, the
// Pages tree, the catalog, and last the fonts with their descriptors and font
// files. Info (not part of the plan) comes after all of it. values: key ->
// value, references still under their old keys; '#xmp' is the new XMP.
function quartzPlan(values, rootKey) {
  const keyOf = (r) => (r instanceof PDFRef && !(r instanceof NewRef) && values.has(r.key) ? r.key : null);
  const refs = (v, out = []) => {
    if (v instanceof PDFStream) return refs(v.dict, out);
    if (v instanceof PDFDict) for (const [, x] of quartzEntries(v)) refs(x, out);
    else if (Array.isArray(v)) for (const x of v) refs(x, out);
    else if (keyOf(v)) out.push(keyOf(v));
    return out;
  };
  const deref = (v) => (keyOf(v) ? values.get(keyOf(v)) : v);

  const pages = [];
  const nodes = [];
  const seen = new Set();
  const visit = (key) => {
    if (!key || seen.has(key)) return;
    seen.add(key);
    const d = values.get(key);
    if (!(d instanceof PDFDict)) return;
    if (d.nameOf('Type') === 'Pages' || (d.nameOf('Type') !== 'Page' && d.has('Kids'))) {
      nodes.push(key);
      const kids = deref(d.get('Kids'));
      if (Array.isArray(kids)) for (const k of kids) visit(keyOf(k));
    } else pages.push(key);
  };
  const catalog = values.get(rootKey);
  if (catalog instanceof PDFDict) visit(keyOf(catalog.get('Pages')));

  const numbered = [];
  const isNumbered = new Set();
  const number = (key) => {
    if (key && !isNumbered.has(key)) {
      isNumbered.add(key);
      numbered.push(key);
    }
  };
  const written = [];
  const done = new Set();
  const emit = (key) => {
    if (key && !done.has(key)) {
      done.add(key);
      number(key);
      written.push(key);
    }
  };
  const fonts = [];
  const fenced = new Set([rootKey, '#xmp', '#info', ...pages, ...nodes]);
  const expanded = new Set();
  // Write what start reaches, breadth first, without passing a fenced object.
  const emitReachable = (start) => {
    const queue = [start];
    for (let qi = 0; qi < queue.length; qi++) {
      const key = queue[qi];
      if (expanded.has(key)) continue;
      expanded.add(key);
      for (const k of refs(values.get(key))) {
        if (fenced.has(k)) continue;
        emit(k);
        queue.push(k);
      }
    }
  };

  const resources = [];
  pages.forEach((key, i) => {
    const page = values.get(key);
    number(key);
    if (i === 0) number(nodes[0]);
    const contents = page.get('Contents');
    const streams = (Array.isArray(contents) ? contents : [contents]).map(keyOf).filter(Boolean);
    streams.forEach(number);
    const resKey = keyOf(page.get('Resources'));
    if (resKey) {
      number(resKey);
      resources.push(resKey);
    }
    const res = deref(page.get('Resources'));
    if (res instanceof PDFDict) {
      for (const [name, sub] of quartzEntries(res, 'Resources')) {
        number(keyOf(sub));
        const d = deref(sub);
        if (!(d instanceof PDFDict)) continue;
        for (const [, r] of d.map) {
          const k = keyOf(r);
          number(k);
          if (name === 'Font' && k && !fenced.has(k)) {
            fenced.add(k);
            fonts.push(k);
          }
        }
      }
    }
    streams.forEach(emit);
    emit(key);
    emit(resKey);
    emitReachable(key);
  });
  emitReachable(rootKey);
  for (const key of nodes) {
    emit(key);
    emitReachable(key);
  }
  if (values.has('#xmp')) emit('#xmp');
  emit(rootKey);
  for (const key of fonts) {
    emit(key);
    emitReachable(key);
  }
  for (const key of values.keys()) if (key !== '#info') emit(key);
  return { numbered, written, resources };
}

const randomHex = (n) => {
  const b = new Uint8Array(n);
  globalThis.crypto.getRandomValues(b);
  return b;
};

/**
 * Write a new copy of the PDF with changed metadata.
 *
 * changes = {
 *   info: { Title: 'x', Author: null, CreationDate: Date|ISO|'D:...', MyKey: 'v' },
 *          // a string sets the key, null or '' removes it, undefined leaves it
 *   removeAll: false,      // start from no metadata at all (Info and XMP)
 *   keepNestedXmp: false,  // keep /Metadata streams on pages, images, fonts...,
 *                          // the /PTEX.InfoDict, /PTEX.FileName pdfTeX and
 *                          // LuaTeX copy from an included PDF figure, and the
 *                          // EXIF, XMP, Photoshop and comment segments inside
 *                          // JPEG images (XML and UUID boxes in JPEG 2000)
 *                          // and the xmpmeta packet of an XFA form
 *   keepPieceInfo: false,  // keep /PieceInfo (app private data, e.g. Illustrator's
 *                          // editing copy) and /LastModified on pages and forms,
 *                          // the file links of placed images and forms
 *                          // (/OPI, /Ref, /ID), which can hold folder paths,
 *                          // the app a layer names (/Usage /CreatorInfo) and
 *                          // Acrobat's Web Capture data (/SpiderInfo, the /IDS and
 *                          // /URLS name trees), with the addresses captured
 *   xmp: true,             // write an XMP packet that matches Info; false: no /Metadata at all
 *   xmpIds: 'random',      // xmpMM IDs: 'random' (two lowercase uuids), 'word' (one
 *                          // uppercase GUID for both, as Word writes) or 'none'
 *   (signatures: always left out. A signed field keeps its place but loses its
 *   value (/V, the signature dictionary with /Name, /Location, /Reason,
 *   /ContactInfo, /M and the certificate in /Contents); /Perms (DocMDP, UR3),
 *   the /DSS validation data and the AcroForm /SigFlags go too.)
 *   pdfVersion: '1.3',     // the %PDF- header (default: the file's own); a higher
 *                          // catalog /Version is dropped so readers see this one
 *   dateStyle: 'standard', // how dates are written, see DATE_STYLES in text.js;
 *                          // applied to every date in Info, kept ones included
 *   binaryComment: '%\xc4\xe5…', // the second line, as latin1 (default %\xe2\xe3\xcf\xd3)
 *   infoOrder: ['Title', 'Producer', ...], // these Info keys first, in this order
 *   trailerId: true,       // the trailer /ID: true (upper hex), 'lower', or false (none)
 *   syntax: 'standard',    // 'quartz': lay out every object, the xref and trailer as
 *                          // macOS Quartz PDFContext does (spaces, line breaks at 73
 *                          // columns, compact rectangles, "/ID [ <a>\n<a> ]", xref
 *                          // lines ending " \n", catalog and Info last)
 *
 *   // Opt-in fixes for what pdf-warnings.js reports (all off by default):
 *   annotationAuthors: 'replace' | 'remove', // the author (/T) of comments, markups and
 *                          // their popups: set to annotationAuthorName, or taken off. Their
 *                          // dates (/M, /CreationDate) become the new ModDate, or go when
 *                          // there is none. What the comments say is kept.
 *   annotationAuthorName,  // for 'replace' (default: the new Author; empty: taken off)
 *   removeEmbeddedFiles: false, // drop the EmbeddedFiles name tree, file attachment
 *                          // annotations (and their popups), /AF, /Collection and the
 *                          // file data (/EF) and related files (/RF) of any file
 *                          // specification
 *   removeJavaScript: false, // drop Names/JavaScript, the catalog /AA, and JavaScript
 *                          // actions anywhere (/OpenAction, /A, /AA entries, /Next)
 * }
 */
export function writeMetadata(bytes, changes = {}) {
  const doc = new PDFDocument(toBytes(bytes));
  if (doc.encrypted) throw new EncryptedPDFError();
  const {
    info: set = {}, removeAll = false, keepNestedXmp = false, keepPieceInfo = false, xmp: wantXmp = true,
    xmpIds = 'random', pdfVersion, dateStyle = 'standard', binaryComment, infoOrder, trailerId = true, syntax = 'standard',
    annotationAuthors, annotationAuthorName, removeEmbeddedFiles = false, removeJavaScript = false,
  } = changes;
  if (annotationAuthors != null && annotationAuthors !== 'replace' && annotationAuthors !== 'remove') {
    throw new TypeError(`annotationAuthors: 'replace' or 'remove', not ${annotationAuthors}`);
  }
  if (annotationAuthorName != null && typeof annotationAuthorName !== 'string') throw new TypeError('annotationAuthorName: expected a string');
  if (syntax !== 'standard' && syntax !== 'quartz') throw new TypeError(`syntax: 'standard' or 'quartz', not ${syntax}`);
  const quartz = syntax === 'quartz';
  if (!DATE_STYLES.includes(dateStyle)) throw new TypeError(`dateStyle: unknown style ${dateStyle}`);
  if (pdfVersion !== undefined && !/^[12]\.\d$/.test(String(pdfVersion))) throw new TypeError(`pdfVersion: not a PDF version: ${pdfVersion}`);
  if (binaryComment !== undefined && !/^%[^\r\n]*$/.test(binaryComment)) throw new TypeError('binaryComment: one line starting with %');
  const catalog = doc.catalog;
  if (!(catalog instanceof PDFDict)) throw new PDFError('the document catalog is missing');

  // ---- the new Info dictionary (direct values only)
  const info = new Map();
  const oldInfo = infoDict(doc);
  if (!removeAll && oldInfo) {
    for (const key of oldInfo.keys()) {
      const v = doc.resolve(oldInfo.get(key));
      if (v instanceof PDFString || v instanceof PDFName || typeof v === 'number' || typeof v === 'boolean') info.set(key, v);
    }
  }
  // A value only the old XMP held is kept unless changed, as readMetadata shows it.
  const oldXmp = removeAll ? {} : parseXmp(readXmpText(doc));
  for (const [key, v] of Object.entries(xmpOnlyValues(oldXmp, (k) => info.has(k)))) info.set(key, encodeInfoValue(key, v, dateStyle));
  // A key as readMetadata shows it: the file's keys that show as it (a name
  // in Latin-1 and the same name in UTF-8 both do), or else a new one in UTF-8.
  const infoKeys = (key) => [...info.keys()].filter((k) => k === key || keyText(k) === key);
  for (const [key, v] of Object.entries(set)) {
    if (v === undefined) continue;
    const keys = infoKeys(key);
    // A changed value is kept once, under the first of them.
    for (const k of v === null || v === '' ? keys : keys.slice(1)) info.delete(k);
    if (v !== null && v !== '') info.set(keys[0] ?? bytesToBinary(new TextEncoder().encode(key)), encodeInfoValue(key, v, dateStyle));
  }
  // Dates kept from the file are written in the same style as new ones, and
  // one in a mistaken form (a fraction of a second, old Acrobat's year 2000
  // problem) the standard way, as other readers show it wrong.
  for (const key of DATE_KEYS) {
    const v = info.get(key);
    if (!(v instanceof PDFString)) continue;
    const raw = decodeText(v.bytes);
    if (dateStyle === 'standard' && !isOddPdfDate(raw)) continue;
    const parts = parsePdfDate(raw);
    if (parts) info.set(key, new PDFString(binaryToBytes(partsToPdf(parts, dateStyle)), false));
  }
  if (Array.isArray(infoOrder)) {
    const ordered = new Map();
    for (const key of infoOrder) if (info.has(key)) ordered.set(key, info.get(key));
    for (const [key, v] of info) if (!ordered.has(key)) ordered.set(key, v);
    info.clear();
    for (const [key, v] of ordered) info.set(key, v);
  }

  // ---- the new XMP packet, from the new Info
  const text = (key) => (info.has(key) ? infoValueText(doc, info.get(key)) : undefined);
  const iso = (key) => {
    const p = info.has(key) ? parsePdfDate(text(key)) : null;
    return p ? partsToIso(p) : undefined;
  };
  const custom = {};
  for (const key of info.keys()) if (!STANDARD_KEYS.includes(key)) custom[key] = text(key);
  // A PDF/A or PDF/UA claim stays, Remove everything included: it says
  // which standard the file meets, nothing about who made it. PDF/UA asks
  // for a title in the XMP, so its claim goes when the copy has none.
  const idXmp = removeAll ? parseXmp(readXmpText(doc)) : oldXmp;
  const claim = (prefix, keys) => {
    const out = {};
    for (const k of keys) {
      const v = idXmp[`${prefix}:${k}`];
      if (typeof v === 'string' && v.trim()) out[k] = v.trim();
    }
    return out.part ? out : null;
  };
  const pdfaid = claim('pdfaid', ['part', 'conformance', 'rev', 'amd']);
  const pdfuaid = text('Title') ? claim('pdfuaid', ['part', 'rev', 'amd']) : null;
  // Made here so verify can leave them out (see markFresh).
  const xmpIdValues = wantXmp && (info.size || pdfaid) ? xmpIdsFor(xmpIds) : {};
  const xmpText = wantXmp && (info.size || pdfaid)
    ? buildXmp({
        title: text('Title'),
        author: text('Author'),
        subject: text('Subject'),
        keywords: text('Keywords'),
        producer: text('Producer'),
        creatorTool: text('Creator'),
        trapped: info.get('Trapped') instanceof PDFName ? info.get('Trapped').name : undefined,
        createDate: iso('CreationDate'),
        modifyDate: iso('ModDate'),
        metadataDate: iso('ModDate'),
        ...xmpIdValues,
        // PDF/A takes XMP properties only from its own schemas or described
        // extensions: custom keys stay in Info alone, which PDF/A allows.
        custom: pdfaid ? {} : custom,
        pdfaid,
        pdfuaid,
      })
    : null;

  // ---- opt-in fixes for comments, attachments and scripts
  let annotName = null; // the new /T, or null to take it off
  if (annotationAuthors === 'replace') {
    const name = annotationAuthorName ?? text('Author') ?? '';
    annotName = name ? encodeText(name) : null;
  }
  const annotDate = info.get('ModDate') instanceof PDFString ? info.get('ModDate') : null;
  const isAnnot = (d) => d instanceof PDFDict && d.has('Rect') && (!d.has('Type') || isName(d.get('Type'), 'Annot'));
  const isMarkup = (d) => isAnnot(d) && (MARKUP.has(d.nameOf('Subtype')) || d.nameOf('Subtype') === 'Popup');
  // A file attachment annotation, or the popup that belongs to one.
  const isAttachment = (d) => {
    if (!isAnnot(d)) return false;
    if (d.nameOf('Subtype') === 'FileAttachment') return true;
    const parent = d.nameOf('Subtype') === 'Popup' ? doc.resolve(d.get('Parent')) : null;
    return isAnnot(parent) && parent.nameOf('Subtype') === 'FileAttachment';
  };
  const isScript = (v) => {
    const d = doc.resolve(v);
    return d instanceof PDFDict && d.nameOf('S') === 'JavaScript';
  };
  // A signature field: /FT /Sig, on the field or inherited from a parent.
  const isSigField = (d) => {
    for (let i = 0; d instanceof PDFDict && i < 32; i++) {
      if (d.has('FT')) return d.nameOf('FT') === 'Sig';
      d = doc.resolve(d.get('Parent'));
    }
    return false;
  };

  // Article threads (/Threads in the catalog). Each can carry its own
  // information dictionary (/I) with the same keys as Info: Acrobat fills in
  // the author and dates. Only the thread's title stays, unless removeAll.
  const threadList = doc.resolve(catalog.get('Threads'));
  const threads = new Set(Array.isArray(threadList) ? threadList.map((t) => doc.resolve(t)) : []);
  const isThread = (d) => threads.has(d) || isName(d.get('Type'), 'Thread');
  const threadInfo = (x) => {
    const i = doc.resolve(x);
    const title = !removeAll && i instanceof PDFDict ? doc.resolve(i.get('Title')) : null;
    return title instanceof PDFString ? new PDFDict().set('Title', title) : null;
  };

  // Layers (optional content groups, in /OCProperties /OCGs or marked
  // /Type /OCG where content uses them): /Usage /CreatorInfo names the app
  // and version that made each one. It goes with the app private data;
  // /Usage /User, the people or organisation a layer is meant for, goes
  // with Remove everything. The rest of /Usage (Print, View, Export...)
  // says how the layer shows, and the layer's /Name is what readers show.
  const ocProps = doc.resolve(catalog.get('OCProperties'));
  const ocgList = ocProps instanceof PDFDict ? doc.resolve(ocProps.get('OCGs')) : null;
  const ocgs = new Set(Array.isArray(ocgList) ? ocgList.map((g) => doc.resolve(g)) : []);
  const isOCG = (d) => ocgs.has(d) || isName(d.get('Type'), 'OCG');
  // An XFA form's xmpmeta packet, a copy of the document's XMP: it goes
  // with the other nested XMP, its name with it; the other packets stay.
  const acroForm = doc.resolve(catalog.get('AcroForm'));
  const xfaDrop = keepNestedXmp ? null : xfaXmp(doc, catalog)?.drop;

  // ---- objects reachable from the new catalog
  const dropped = new Set();
  const oldMeta = catalog.get('Metadata');
  if (oldMeta instanceof PDFRef) dropped.add(oldMeta.key);
  const oldInfoRef = doc.trailer.get('Info');
  if (oldInfoRef instanceof PDFRef) dropped.add(oldInfoRef.key);

  const newNum = new Map(); // old ref key -> new number
  const order = []; // [old ref, value]
  let next = 1;
  const catalogRef = doc.trailer.get('Root');
  const rootKey = catalogRef instanceof PDFRef ? catalogRef.key : '#root';
  newNum.set(rootKey, next++);
  order.push([rootKey, null]);

  // Remove everything: a link to a file on the author's computer (a file:
  // URI, the file specification of a Launch, GoToR or ImportData action, or
  // the name of an attached file) keeps only the file name, as in Office
  // files. pathSpecs: the file
  // specifications such actions name, shortened when they are copied.
  // winParams: a Launch action's Windows parameters, whose /P (the file to
  // open) is shortened too and whose /D (the folder to start in) goes: a
  // folder has no file name, and its last part can be the user's name.
  // Both may be in the double quotes of a command line (quoted), which the
  // file name keeps; /P may also hold arguments with paths among them,
  // quoted or not, each shortened (in its quotes), the arguments kept.
  // A string without a byte order mark keeps its own bytes when shortened:
  // a URI or a file name is bytes (UTF-8, or the system's code page), and
  // written as UTF-16 a link to Prüfung.docx would no longer open.
  const pathSpecs = new Set();
  const winParams = new Set();
  // keyNames: the old key (as text) -> the new key of each attached file
  // whose key in the EmbeddedFiles name tree is shortened (below). A link
  // to an attached file of this document (a GoToE action without /F, whose
  // target /T names the file by key in /N) and the file a portfolio opens
  // with (/Collection /D) follow the new key.
  const keyNames = new Map();
  const embedTargets = new Set();
  const collection = doc.resolve(catalog.get('Collection'));
  // The catalog's /URI dictionary: its /Base (Acrobat's "Base URL") is what
  // relative URI links resolve against. A local one goes, as a Launch
  // action's start folder does: a base is a folder, with no file name to
  // keep, and "." is no base URL. Relative links then resolve next to the
  // document, where the shortened links point. A web base stays, as web
  // links do.
  const uriBase = doc.resolve(catalog.get('URI'));
  const marked = (b) => (b[0] === 0xfe && b[1] === 0xff) || (b[0] === 0xff && b[1] === 0xfe) || (b[0] === 0xef && b[1] === 0xbb && b[2] === 0xbf);
  const textOf = (v) => (marked(v.bytes) ? decodeText(v.bytes) : bytesToBinary(v.bytes)).replace(/\0+$/, '').trim();
  const sameForm = (v, t) => (marked(v.bytes) ? encodeText(t) : new PDFString(binaryToBytes(t), false));
  const shortPath = (x, uri, quoted = false) => {
    const v = doc.resolve(x);
    if (!(v instanceof PDFString)) return null;
    const t = textOf(v);
    const p = quoted ? unquote(t) : t;
    const q = p === t ? '' : '"';
    return p && (uri ? isLocalTarget(p) : isLocalPdfPath(p)) ? sameForm(v, `${q}${shortTarget(p, uri)}${q}`) : null;
  };
  const shortPaths = (v) => {
    const out = new Map();
    const set = (k, x, uri, quoted) => {
      const n = shortPath(x, uri, quoted);
      if (n) out.set(k, n);
    };
    const s = v.nameOf('S');
    if (s === 'URI') set('URI', v.get('URI'), true);
    else if (PATH_ACTIONS.has(s)) {
      const f = doc.resolve(v.get('F'));
      if (f instanceof PDFString) set('F', f, false);
      else if (f instanceof PDFDict) pathSpecs.add(f);
      const win = doc.resolve(v.get('Win'));
      if (win instanceof PDFDict) {
        pathSpecs.add(win);
        winParams.add(win);
      }
    }
    if (s === 'GoToE' && !v.has('F')) {
      const target = doc.resolve(v.get('T'));
      if (target instanceof PDFDict) embedTargets.add(target);
    }
    const rekey = (k) => {
      const x = doc.resolve(v.get(k));
      const n = x instanceof PDFString && keyNames.get(textOf(x));
      if (n) out.set(k, n);
    };
    if (embedTargets.has(v) && v.nameOf('R') === 'C') rekey('N');
    if (v === collection) rekey('D');
    // A file specification: that of an action, an attached file (/EF) or
    // any other. Its file names (/UF, /F and the others) can be the path
    // the file had on the author's computer, and its description too, where
    // some apps put the path.
    const fileSpec = pathSpecs.has(v) || isName(v.get('Type'), 'Filespec') || v.has('EF');
    if (fileSpec) for (const k of FILESPEC_KEYS) set(k, v.get(k), false);
    if (winParams.has(v)) {
      const p = doc.resolve(v.get('P'));
      const t = p instanceof PDFString ? textOf(p) : '';
      const n = shortWinArgs(t, (x) => shortTarget(x, false));
      if (n !== t) out.set('P', sameForm(p, n));
      if (shortPath(v.get('D'), false, true)) out.set('D', null);
    }
    if (fileSpec && v.has('Desc')) set('Desc', v.get('Desc'), false);
    if (v === uriBase && shortPath(v.get('Base'), true)) out.set('Base', null);
    return out;
  };
  // The keys of the EmbeddedFiles name tree name the attached files too,
  // often by the same path as /UF and /F. A name tree must stay sorted by
  // key (as bytes) with no key twice, and its leaves' /Limits must match,
  // so when a key is shortened the whole tree becomes one node: every
  // entry in one sorted /Names array, with no /Kids and so no /Limits. A
  // shortened key that would repeat a key already there gets " (2)", " (3)"
  // and so on before its extension (q3 (2).xlsx), in the tree's order, the
  // keys that are not paths keeping theirs. null when no key is a path, or
  // when the tree is malformed, loops or is too large or deep to walk in
  // full: it then stays as it is, and the note still lists its paths.
  const shortKeys = (root) => {
    const pairs = [];
    const seen = new Set();
    const walk = (node, depth) => {
      if (depth > 64 || pairs.length > 100000) return false;
      if (node instanceof PDFRef) {
        if (seen.has(node.key)) return false;
        seen.add(node.key);
      }
      const d = doc.resolve(node);
      if (!(d instanceof PDFDict)) return false;
      const names = doc.resolve(d.get('Names'));
      const kids = doc.resolve(d.get('Kids'));
      if (names != null) {
        if (!Array.isArray(names) || names.length % 2) return false;
        for (let i = 0; i < names.length; i += 2) {
          const k = doc.resolve(names[i]);
          if (!(k instanceof PDFString)) return false;
          pairs.push([k, names[i + 1]]);
        }
      }
      return kids == null || (Array.isArray(kids) && kids.every((k) => walk(k, depth + 1)));
    };
    if (!walk(root, 0)) return null;
    const shorts = pairs.map(([k]) => shortPath(k, false));
    if (!shorts.some(Boolean)) return null;
    const taken = new Set(pairs.filter((_, i) => !shorts[i]).map(([k]) => textOf(k)));
    // The number to try next for each name, so that thousands of keys with
    // the same file name don't each count up from 2 again: taken only
    // grows, so every number below it is still taken.
    const nextNumber = new Map();
    const entries = pairs.map(([k, v], i) => {
      if (!shorts[i]) return [k, v];
      let t = textOf(shorts[i]);
      if (taken.has(t)) {
        const dot = t.lastIndexOf('.');
        const [stem, ext] = dot > 0 ? [t.slice(0, dot), t.slice(dot)] : [t, ''];
        let n = nextNumber.get(t) ?? 2;
        while (taken.has(`${stem} (${n})${ext}`)) n++;
        nextNumber.set(t, n + 1);
        t = `${stem} (${n})${ext}`;
      }
      taken.add(t);
      const key = sameForm(k, t);
      keyNames.set(textOf(k), key);
      return [key, v];
    });
    const byBytes = ([{ bytes: a }], [{ bytes: b }]) => {
      for (let i = 0; i < a.length && i < b.length; i++) if (a[i] !== b[i]) return a[i] - b[i];
      return a.length - b.length;
    };
    return new PDFDict(new Map([['Names', entries.sort(byBytes).flat()]]));
  };

  // Copy a value, dropping nested /Metadata (and /PieceInfo, /LastModified,
  // a layer's /CreatorInfo, metadata inside images) and noting the
  // references it makes. xobject: v is the dictionary of an image or form
  // XObject.
  const queue = [];
  // Page content streams, where a JPEG picture can sit inline (form
  // XObjects are content streams too, known by their /Subtype).
  const contentKeys = new Set();
  if (!keepNestedXmp) {
    for (const p of pageDicts(doc, catalog)) {
      const c = p.get('Contents');
      const list = doc.resolve(c);
      for (const r of Array.isArray(list) ? list : [c]) if (r instanceof PDFRef) contentKeys.add(r.key);
    }
  }
  const prune = (v, depth = 0, xobject = false, content = false) => {
    if (depth > 256) throw new PDFError('object graph too deep');
    if (v instanceof PDFRef) {
      if (dropped.has(v.key) || v.key === rootKey) return v;
      if (!newNum.has(v.key)) {
        const target = doc.getObject(v.num, v.gen);
        if (target === null || target === undefined) return null;
        if (target instanceof PDFStream && (isName(target.dict.get('Type'), 'XRef') || isName(target.dict.get('Type'), 'ObjStm'))) return null;
        if (removeEmbeddedFiles && isAttachment(target)) return null;
        newNum.set(v.key, next++);
        order.push([v.key, null]);
        queue.push([v.key, target]);
      }
      return v;
    }
    if (Array.isArray(v)) return v.map((x) => prune(x, depth + 1));
    if (v instanceof PDFDict) {
      const out = new PDFDict();
      const markup = annotationAuthors && isMarkup(v);
      const shortened = removeAll ? shortPaths(v) : null;
      for (const [k, x] of v.map) {
        if (shortened?.has(k)) {
          if (shortened.get(k)) out.set(k, shortened.get(k)); // null: left out
          continue;
        }
        if (k === 'Metadata' && !keepNestedXmp) continue;
        if (k === 'XFA' && v === acroForm && xfaDrop?.size) {
          out.set(k, prune(doc.resolve(x).filter((_, i) => !xfaDrop.has(i)), depth + 1));
          continue;
        }
        // pdfTeX/LuaTeX: an included PDF figure's own Info and file name
        if (k.startsWith('PTEX.') && !keepNestedXmp) continue;
        if ((k === 'PieceInfo' || k === 'LastModified') && !keepPieceInfo) continue;
        if (k === 'I' && !keepNestedXmp && isThread(v)) {
          const kept = threadInfo(x);
          if (kept) out.set(k, kept);
          continue;
        }
        // Links to the files an image or form was placed from (OPI, reference
        // XObjects, Web Capture IDs): not drawn, often a folder path.
        if (xobject && (k === 'OPI' || k === 'Ref' || k === 'ID') && !keepPieceInfo) continue;
        if (k === 'Usage' && (!keepPieceInfo || removeAll) && isOCG(v)) {
          const usage = doc.resolve(x);
          if (usage instanceof PDFDict) {
            const gone = (key) => (key === 'CreatorInfo' && !keepPieceInfo) || (key === 'User' && removeAll);
            const kept = new PDFDict(new Map([...usage.map].filter(([key]) => !gone(key))));
            if (kept.keys().length) out.set(k, prune(kept, depth + 1));
            continue;
          }
        }
        if (removeEmbeddedFiles) {
          if (k === 'EF' || k === 'AF') continue;
          // Related files (a Mac file's resource fork, say): more embedded file streams.
          if (k === 'RF' && (v.has('EF') || isName(v.get('Type'), 'Filespec'))) continue;
          if (k === 'Annots') {
            const list = doc.resolve(x);
            if (Array.isArray(list)) {
              out.set(k, prune(list.filter((a) => !isAttachment(doc.resolve(a))), depth + 1));
              continue;
            }
          }
        }
        if (removeJavaScript) {
          if ((k === 'A' || k === 'OpenAction' || k === 'Next') && isScript(x)) continue;
          if (k === 'Next' && Array.isArray(doc.resolve(x))) {
            out.set(k, prune(doc.resolve(x).filter((a) => !isScript(a)), depth + 1));
            continue;
          }
          if (k === 'AA') {
            const aa = doc.resolve(x);
            if (aa instanceof PDFDict) {
              const kept = new PDFDict(new Map([...aa.map].filter(([, a]) => !isScript(a))));
              if (kept.keys().length) out.set(k, prune(kept, depth + 1));
              continue;
            }
          }
        }
        // The copy is not signed: a signature field loses its value (the
        // signature dictionary), and the form its signature flags.
        if (k === 'V' && isSigField(v)) continue;
        if (k === 'SigFlags' && v.has('Fields')) continue;
        if (markup && k === 'T') {
          if (annotName) out.set(k, annotName);
          continue;
        }
        if (markup && (k === 'M' || k === 'CreationDate')) {
          if (annotDate) out.set(k, annotDate);
          continue;
        }
        out.set(k, prune(x, depth + 1));
      }
      return out;
    }
    if (v instanceof PDFStream) {
      const sub = v.dict.nameOf('Subtype');
      // /Length is set below; an indirect one would leave its number object behind.
      const map = new Map([...v.dict.map].filter(([k]) => k !== 'Length'));
      let data = v.data;
      if (!keepNestedXmp) {
        // EXIF and the like inside JPEG and JPEG 2000 data; thumbnails have no /Subtype.
        // A picture wrapped in ASCII85, ASCIIHex or Flate is written unwrapped,
        // under its own filter alone (and its own /DecodeParms), when
        // something comes out of it.
        const pic = sub === undefined || sub === 'Image' ? imagePayload(doc, v) : null;
        const clean = pic ? stripImageData(pic.codec, pic.data) : null;
        if (clean) {
          data = clean;
          if (pic.wrapped) {
            map.set('Filter', new PDFName(pic.codec === 'jpeg' ? 'DCTDecode' : 'JPXDecode'));
            map.delete('DecodeParms');
            map.delete('DP');
            if (pic.parms != null) map.set('DecodeParms', pic.parms);
          }
        }
        // JPEG pictures inline in a content stream: the content is written
        // unfiltered when one of them loses something, else copied as it is.
        if (content || sub === 'Form') {
          let decoded = null;
          try {
            decoded = doc.decodeStream(v);
          } catch {
            decoded = null; // unreadable or too large: copied as it is
          }
          const inline = decoded ? cleanInline(doc, decoded).out : null;
          if (inline) {
            data = inline;
            for (const k of ['Filter', 'DecodeParms', 'DP', 'DL']) map.delete(k);
          }
        }
      }
      const d = prune(new PDFDict(map), depth + 1, sub === 'Image' || sub === 'Form');
      d.set('Length', data.length);
      return new PDFStream(d, data);
    }
    return v;
  };

  const values = new Map();
  const catalogIn = new PDFDict(new Map(catalog.map));
  const oldNames = doc.resolve(catalog.get('Names'));
  // Acrobat Web Capture: /IDS and /URLS hold the content sets, with the
  // address each page came from and when (/SpiderInfo goes below).
  const webCapture = !keepPieceInfo && oldNames instanceof PDFDict && (oldNames.has('IDS') || oldNames.has('URLS'));
  const embeddedFiles = removeAll && !removeEmbeddedFiles && oldNames instanceof PDFDict ? shortKeys(oldNames.get('EmbeddedFiles')) : null;
  if ((removeEmbeddedFiles || removeJavaScript || webCapture || embeddedFiles) && oldNames instanceof PDFDict) {
    const names = new PDFDict(new Map(oldNames.map));
    if (removeEmbeddedFiles) names.delete('EmbeddedFiles');
    if (embeddedFiles) names.set('EmbeddedFiles', embeddedFiles);
    if (removeJavaScript) names.delete('JavaScript');
    if (webCapture) {
      names.delete('IDS');
      names.delete('URLS');
    }
    if (names.keys().length) catalogIn.set('Names', names);
    else catalogIn.delete('Names');
  }
  if (removeEmbeddedFiles) catalogIn.delete('Collection'); // a portfolio of the attached files
  if (removeJavaScript) catalogIn.delete('AA');
  // Acrobat Web Capture: the commands a capture ran, each with the address
  // (or local folder) it started from and its settings. App private data.
  if (!keepPieceInfo) catalogIn.delete('SpiderInfo');
  // Signature permissions and validation data (certificates, revocation
  // answers) belong to signatures the copy no longer has.
  catalogIn.delete('Perms');
  catalogIn.delete('DSS');
  const newCatalog = prune(catalogIn);
  newCatalog.delete('Metadata');
  if (pdfVersion !== undefined) {
    const cv = doc.resolve(newCatalog.get('Version'));
    if (cv instanceof PDFName && +cv.name > +pdfVersion) newCatalog.delete('Version');
  }
  values.set(rootKey, newCatalog);
  // An index, not queue.shift(): shifting a long array is linear, and a file
  // with 100,000 objects would take seconds.
  for (let qi = 0; qi < queue.length; qi++) {
    const [key, target] = queue[qi];
    values.set(key, prune(target, 0, false, contentKeys.has(key)));
  }

  let infoNum = null;
  if (info.size) {
    infoNum = next++;
    order.push(['#info', null]);
    values.set('#info', new PDFDict(new Map(info)));
  }
  if (xmpText) {
    const xmpNum = next++;
    order.push(['#xmp', null]);
    const data = new TextEncoder().encode(xmpText);
    values.set('#xmp', new PDFStream(new PDFDict().set('Type', new PDFName('Metadata')).set('Subtype', new PDFName('XML')).set('Length', data.length), data));
    newCatalog.set('Metadata', new NewRef(xmpNum, 0));
    newNum.set('#xmp', xmpNum);
  }

  const mapOut = (r) => {
    if (r instanceof NewRef) return r;
    const n = newNum.get(r.key);
    return n && !dropped.has(r.key) ? new PDFRef(n, 0) : null;
  };

  const resourceKeys = new Set(); // indirect Resources dictionaries of pages
  if (quartz) {
    const plan = quartzPlan(values, rootKey);
    plan.numbered.forEach((key, i) => newNum.set(key, i + 1));
    if (infoNum) infoNum = plan.numbered.length + 1;
    if (newNum.has('#xmp')) newCatalog.set('Metadata', new NewRef(newNum.get('#xmp'), 0));
    // Not splice(...list): a spread of 100,000 objects overflows the stack.
    order.length = 0;
    for (const key of plan.written) order.push([key, null]);
    if (infoNum) order.push(['#info', null]);
    plan.resources.forEach((key) => resourceKeys.add(key));
  }
  const write = (v, key) => (quartz ? serializeQuartz(v, mapOut, resourceKeys.has(key) ? 'Resources' : undefined) : serialize(v, mapOut));

  // ---- serialize
  const chunks = [];
  let size = 0;
  const push = (x) => {
    const b = typeof x === 'string' ? binaryToBytes(x) : x;
    chunks.push(b);
    size += b.length;
  };
  const version = pdfVersion ?? doc.headerVersion ?? '1.7';
  push(`%PDF-${version}\n${binaryComment ?? '%\xe2\xe3\xcf\xd3'}\n`);
  const offsets = [];
  for (const [key] of order) {
    const num = key === '#info' ? infoNum : newNum.get(key);
    const v = values.get(key);
    offsets[num] = size;
    if (v instanceof PDFStream) {
      push(`${num} 0 obj\n${write(v.dict)}\nstream\n`);
      push(v.data);
      push('\nendstream\nendobj\n');
    } else push(`${num} 0 obj\n${write(v, key)}\nendobj\n`);
  }
  const xrefAt = size;
  const count = next;
  const eol = quartz ? ' \n' : '\r\n'; // both two bytes, as the xref table needs
  let xref = `xref\n0 ${count}\n0000000000 65535 f${eol}`;
  for (let n = 1; n < count; n++) xref += `${String(offsets[n]).padStart(10, '0')} 00000 n${eol}`;
  const trailer = new PDFDict().set('Size', count).set('Root', new NewRef(newNum.get(rootKey), 0));
  if (infoNum) trailer.set('Info', new NewRef(infoNum, 0));
  let trailerText;
  if (trailerId) {
    // Both halves the same, as a freshly made file has (Quartz writes lowercase hex).
    let hex = [...randomHex(16)].map((x) => x.toString(16).padStart(2, '0')).join('');
    hex = trailerId === 'lower' ? hex : hex.toUpperCase();
    if (quartz) trailerText = serializeQuartz(trailer.set('ID', [{ raw: `<${hex}>` }, { raw: `<${hex}>` }]), mapOut);
    else trailerText = serialize(trailer, mapOut).replace(/>>\s*$/, ` /ID [<${hex}> <${hex}>] >>`);
  } else trailerText = write(trailer);
  push(`${xref}trailer\n${trailerText}\nstartxref\n${xrefAt}\n%%EOF\n`);

  const out = new Uint8Array(size);
  let p = 0;
  for (const c of chunks) {
    out.set(c, p);
    p += c.length;
  }
  markFresh(out, [...new Set(Object.values(xmpIdValues))]);
  return out;
}
